# @wt-part {"id":"workplan","title":"작업계획서","icon":59557,"order":10,"keyPrefix":["plan:"],"styles":["Document"],"settings":true}
# WorkTool 새 버전(WPF) — workflows/workplan 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\workflows\workplan\Workplan.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.Workplan' -ScriptBlock {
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
    $script:undo.Clear(); $script:redo.Clear()
    Sync-WtPlanSession $base $entry.Item
    Clear-WtPlanStaleRaw $before $script:plan
    $inside = (Get-WtPlanForm).Root.IsKeyboardFocusWithin
    if (-not [object]::ReferenceEquals($before, $script:plan)) { try { Update-WtPlanScreen -All } catch { Show-WtError $_ '작업계획서 화면' } }
    if ($inside) { Restore-WtPlanFocus '' }   # 포커스가 있던 행이나 단계를 바깥에서 지웠으면
}
function Remove-WtPlanRowFrom($Plan, [string]$Key) {
    $part = $Key.Split('/')
    Set-WtPlanTable $Plan $part[0] @((Get-WtPlanRowsOf $Plan $part[0]) | Where-Object { $_.id -cne $part[1] })
}
function Clear-WtPlanStaleRaw($Old, $New) {
    $raw = $script:rawTexts[$script:planId]
    if (-not $raw) { return }
    foreach ($key in @($raw.Keys)) { if (Get-WtPlanChange (Get-WtPlanValueAt $Old $key) (Get-WtPlanValueAt $New $key)) { $raw.Remove($key) } }
}
function Copy-WtPlanAsNew($Plan) { $copy = $Plan.PSObject.Copy(); Set-WtField $copy 'id' (New-WtId); $copy }
function Set-WtPlanAsNew($Plan) {
    if ($script:rawTexts.ContainsKey($script:planId)) { $script:rawTexts[[string]$Plan.id] = $script:rawTexts[$script:planId] }
    $script:plan = $Plan; $script:base = $Plan; $script:planId = [string]$Plan.id; $script:dirty = $true
    $script:undo.Clear(); $script:redo.Clear()
    Set-WtPlanFormPlan $Plan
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
    $label = Get-WtPlanFieldLabel $Field
    if ($label) { $label } else { $Field }
}

function Show-WtPlanOverwrite([string]$Key, $Value, $Last) {
    $now = Get-WtPlanValueAt $script:plan $Key
    if (-not (Get-WtPlanChange $Last $now) -or -not (Get-WtPlanChange $now $Value)) { return }
    $part = $Key.Split('/')
    $name = if ($part[0] -ceq 'steps') { Get-WtPlanPlaceName $script:plan $part[1] '' } else { Get-WtPlanPlaceName $script:plan $null $part[-1] }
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
    Set-WtPlanFormPlan $script:plan
    $script:dirty = $true
    Add-WtPlanCheck $draft.Key
    if ($draft.Key -ceq 'title') { Update-WtPlanHead } elseif ($draft.Key -clike 'steps/*/title') { Update-WtPlanOutline $script:plan (Get-WtPlanForm).Current }
    $true
}

function Save-WtPlanDraft {
    if (-not $script:plan) { return }
    if ($script:timers.Save) { $script:timers.Save.Stop() }
    [void](Use-WtPlanDraft)
    if ($script:dirty) { [void](Save-WtPlanNow) } else { Update-WtPlanStatus }
    $done = Use-WtPlanDateBehind
    if (-not $done) { return }
    if (-not $done.Wait) { Complete-WtPlanCell $done.Key $done.Value $done.Opened $done.Last }
    elseif ($script:timers.Save) { $script:timers.Save.Start() }
}

function Save-WtPlanHidden {
    Save-WtPlanPlace
    if (Test-WtPlanDateOpen) { Close-WtPlanCell }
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
    if ($script:plan -and (Test-WtPlanDateOpen) -and (Test-WtPlanDateReady)) { Close-WtPlanCell }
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
function Set-WtPlanTable($Plan, [string]$Table, [object[]]$Rows) {
    $next = $Plan.PSObject.Copy()
    if ($Table -ceq 'custom') { $extra = $Plan.extra.PSObject.Copy(); Set-WtField $extra 'custom' @($Rows); Set-WtField $next 'extra' $extra } else { Set-WtField $next $Table @($Rows) }
    $next
}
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

function Set-WtPlan($Plan, $Before, [string[]]$Keys) {
    if ($null -ne $Before) { Add-WtPlanUndo $Before }
    Clear-WtPlanStaleRaw $script:plan $Plan
    $script:plan = $Plan
    $script:dirty = $true
    $script:typing = $false
    try { Update-WtPlanKeys $Keys } finally { [void](Save-WtPlanNow) }
}
function Update-WtPlanKeys([string[]]$Keys) { if ($Keys -and -not @($Keys | Where-Object { $_.StartsWith('schedule/') }).Count) { Update-WtPlanScreen -Keys $Keys } else { Update-WtPlanScreen -All } }

function Update-WtPlanScreen([string[]]$Keys, [switch]$All) {
    if (-not $script:ui.Count -or -not $script:plan) { return }
    Request-WtPlanFind
    if ($All) { Update-WtPlanForm $script:plan; Add-WtPlanCheck -All } else { Update-WtPlanForm $script:plan -Only $Keys; foreach ($key in $Keys) { Add-WtPlanCheck $key } }
    if ($All -or $Keys -ccontains 'title') { Update-WtPlanHead }
    if ($All -or @($Keys | Where-Object { $_ -clike 'steps/*/title' -or $_ -clike 'steps/*/phase' }).Count) { Update-WtPlanOutline $script:plan (Get-WtPlanForm).Current }
}

function Complete-WtPlanCell([string]$Key, $Value, $Opened, $Last) {
    $next = $script:plan
    if (Get-WtPlanChange $Last $Value) { Show-WtPlanOverwrite $Key $Value $Last; $next = Set-WtPlanCellValue $script:plan $Key $Value }
    $before = if (Get-WtPlanChange $Value $Opened) { Set-WtPlanCellValue $next $Key $Opened }
    if (-not [object]::ReferenceEquals($next, $script:plan)) { Set-WtPlan $next $before @($Key); return }
    if ($null -ne $before) { Add-WtPlanUndo $before }
    Update-WtPlanKeys @($Key)
}
function Undo-WtPlanCell([string]$Key, $Opened, $Value, $Last, $Base) {
    $next = if (Get-WtPlanChange $Last $Opened) { Set-WtPlanCellValue $script:plan $Key $Opened } else { $script:plan }
    $before = if ($null -ne $Value -and (Get-WtPlanChange $Base $Value)) { Set-WtPlanCellValue $next $Key $Value }
    if (Find-WtPlanDifference $script:plan $next) { Set-WtPlan $next $before @($Key) } elseif ($before -and -not [object]::ReferenceEquals($before, $script:plan)) { Add-WtPlanUndo $before }
}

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
function Invoke-WtPlanAct([string]$What, $Arg) {
    if (-not $script:plan -or $script:readOnly) { return }
    Close-WtPlanCell
    $before = $script:plan
    $numbers = Get-WtWorkplanNumbers $before
    $target = switch ($What) { { $_ -in 'shift', 'moveBefore' } { [string]$Arg[0] } 'remove' { [string]$Arg } }
    if ($target -and -not $numbers.ContainsKey($target)) { return }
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
            if ($result.Shifted) { Show-WtPlanNotice "$([int]$at + 1)단계를 넣었습니다.$(Format-WtPlanShift $result '뒤 ')" @{ Kind = 'plan'; Before = $before; After = $next; Step = $id } }
            [void](Open-WtPlanCell "steps/$id/title")
        }
        'shift' {
            $at = $numbers[$Arg[0]] - 1 + $Arg[1]
            if ($at -lt 0 -or $at -ge $before.steps.Count) { return }
            Move-WtPlanStepTo $before $Arg[0] $at
            Show-WtPlanStep $Arg[0] -NoFocus
        }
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
        'set' {
            $now = Get-WtPlanValueAt $before $Arg.Key
            if ($null -eq $now -or $now -ceq [string]$Arg.Value) { return }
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
        'command' {
            $lines = Get-WtPlanValueAt $before $Arg.Key
            if ($null -eq $lines -or $Arg.Line -ge $lines.Count -or [string]$lines[$Arg.Line].text -cne $Arg.Text) { return }
            $copy = @(Copy-WtItem @($lines))
            Set-WtPlanLineCommand $copy[$Arg.Line] $Arg.Command
            Set-WtPlan (Set-WtPlanCellValue $before $Arg.Key $copy) $before @($Arg.Key)
        }
    }
}
function Join-WtPlanTable($Before, $After, [string]$Table) { Set-WtPlanTable $Before $Table (Get-WtPlanRowsOf $After $Table) }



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


# ---- 확인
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
            $kept = @($script:issues | Where-Object { -not $script:checkScopes.Contains("$($_.Step)") })
            $order = @{}; $i = 0
            foreach ($check in (Get-WtWorkplanChecks)) { $order[$check.Name] = $i++ }
            $numbers = Get-WtWorkplanNumbers $script:plan
            $script:issues = @(@($kept) + @($fresh) | Sort-Object -Stable -Property { $order[$_.Check] }, { if ($_.Step) { if ($numbers.ContainsKey($_.Step)) { $numbers[$_.Step] } else { [int]::MaxValue } } elseif ($_.Tab -ceq 'impact') { [int]::MaxValue } else { 0 } })
        }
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
    (Get-WtPlanForm).Room = [Math]::Max(44, $script:ui.Notice.ActualHeight + 8)   # 커서 줄이 알림 줄에 가리지 않게
    if ($script:timers.Notice) { $script:timers.Notice.Stop(); if (-not $Stay) { $script:timers.Notice.Start() } }
}
function Hide-WtPlanNotice {
    $script:notice = $null
    if ($script:timers.Notice) { $script:timers.Notice.Stop() }
    if ($script:ui.Count) { $script:ui.Notice.Visibility = 'Collapsed'; (Get-WtPlanForm).Room = 8 }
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
    if ($place) { [void](Show-WtPlanTarget $place -Look) }
    Restore-WtPlanFocus $place
}

# ---- docx 내보내기
function Get-WtPlanOutFolder {
    $folder = ([string](Get-WtSetting 'workplan.outFolder')).Trim()
    if ($folder) { $folder } else { [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), '작업계획서') }
}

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

function Invoke-WtPlanExport([string]$FormatId) {
    if ($script:making -or -not $script:plan) { return }
    Close-WtPlanCell
    if ($script:timers.Save) { $script:timers.Save.Stop() }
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
        $making.Work = Start-WtOutputFile -Folder (Get-WtPlanOutFolder) -Stem $name.Stem -Extension '.docx' -After $name.After -Bytes $bytes -Context $making -OnDone { param($result) Complete-WtPlanDocx $result }
    } catch { $script:making = $null; Show-WtPlanNotice "docx를 만들지 못했습니다. $($making.Format.Name): $($_.Exception.Message)" -Stay }
}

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
    $Menu.Items.Insert(0, $redoItem)
    $Menu.Items.Insert(0, $undoItem)
}

function Get-WtPlanShortcut([string]$Id, [string]$Title) { [pscustomobject]@{ Page = 'workflows'; Key = "plan:$Id"; Title = $Title; Sub = '작업계획서'; Icon = 0xE8A5 } }

# ---- 열기, 만들기, 삭제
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
    Set-WtPlanForm $null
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
function Set-WtPlanHeadTitle([string]$Text) {
    $ui = $script:ui
    $title = if ($Text.Trim()) { $Text.Trim() } elseif ($script:plan) { '제목 없음' } else { '' }
    if ($ui.Title.Text -cne $title) { $ui.Title.Text = $title; $ui.Title.ToolTip = $title }
    Set-WtResource $ui.Title Foreground $(if ($Text.Trim()) { 'B.Text.Primary' } else { 'B.Text.Tertiary' })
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
    $grid.Add_IsVisibleChanged({ param($s, $e) if (-not $s.IsVisible) { try { Save-WtPlanHidden } catch { Show-WtError $_ '작업계획서 저장' } } else { Update-WtPlanDay; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]{ Restore-WtPlanPlace }) } })

    $script:ui = @{ Root = $grid; Card = $card; Head = $head; Title = $title; StatusKey = $null; Status = $status; StatusIcon = $statusIcon; StatusText = $statusText; Docx = $docx; Find = $search; More = $more; StateButton = $null
        Form = $form; State = $state; Notice = $notice; NoticeText = $noticeText; NoticeUndo = $undo; NoticeOpen = $open; NoticeReveal = $reveal; Side = $side }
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
    if ($script:plan) { Add-WtPlanCheck -All; Invoke-WtPlanCheck }
}

function Invoke-WtPlanKey($Key, $Modifiers) {
    if ($Key -in 'F', 'H', 'F3', 'Escape') {
        $focus = [Windows.Input.Keyboard]::FocusedElement
        $cellKey = Get-WtPlanFocusKey
        $picked = if ($cellKey -and $focus -is [Windows.Controls.TextBox] -and $focus.SelectedText -and $focus.SelectedText -notmatch '[\r\n{]') { $focus.SelectedText } else { '' }
        if (-not ($Key -eq 'Escape' -and (Get-WtPlanForm).Edit) -and (Invoke-WtPlanFindKey $Key $Modifiers $picked $cellKey)) { return $true }
    }
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Control) { return $false }
    if ($Key -in 'Z', 'Y') { $focus = [Windows.Input.Keyboard]::FocusedElement; if ($focus -is [Windows.Controls.TextBox] -and -not (Get-WtPlanFocusKey) -and $focus.CanUndo) { return $false } }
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

# ---- 항목 열기, 끝내기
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
    if ($script:making -and -not $script:making.Work) { if ($script:making.Build) { while (Step-WtWorkplanDocxBuild $script:making.Build 1000) { } }; Step-WtPlanDocx }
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
        @{ Group = '작업계획서'; Label = '쓰지 않을 기호'; Control = $bad; Note = '계획서에 이 기호가 있으면 확인 탭에서 알려 줍니다. 비우면 확인하지 않습니다.' }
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
    -Help @('작업계획서를 기본 정보, 작업 절차, 영향 및 원복 세 탭에서 씁니다. 단계를 끼우거나 옮기면 번호와 참조가 따라 바뀝니다.', '틀린 날짜, 끊긴 참조, 빈칸을 오른쪽 확인에 모아 보입니다. 누르면 그 칸으로 갑니다.', 'Ctrl+F와 Ctrl+H로 계획서의 모든 탭에서 찾고 바꿉니다. 자리표는 건드리지 않고, 모두 바꾸기는 한 번에 되돌립니다.', 'docx 내보내기는 고른 양식으로 저장 폴더(기본은 문서\작업계획서)에 새 파일을 만듭니다. Word를 켜지 않고, 있는 파일을 덮어쓰지 않습니다. 추가 양식은 양식 폴더에 모듈 파일을 두면 메뉴에 나옵니다.') `
    -Shortcuts @(
        @('Ctrl + N', '빈 계획서 만들기'), @('Ctrl + S', '저장'), @('Ctrl + Z / Ctrl + Y', '계획서 실행 취소 / 다시 실행'),
        @('Ctrl + F / Ctrl + H / F3', '계획서에서 찾기 / 바꾸기 / 다음 찾기'), @('Alt + C / Alt + R', '찾기 막대에서 대소문자 구분 / 정규식'), @('Tab / Shift + Tab', '다음 / 앞 칸'), @('Enter', '표의 다음 칸, 단계 제목에서 상세 내용으로'), @('Ctrl + Enter', '여러 줄 칸 닫기'), @('Esc', '칸을 열 때로 되돌리기'),
        @('@', '칸 안에서 단계, 작업일, 현장 빈칸 넣기'), @('Alt + 아래 / F4', '달력, 구분 고르기'), @('Alt + 위 / 아래', '단계 옮기기'), @('Delete', '목차에서 고른 단계, 목록에서 고른 계획서 삭제')
    )

Export-ModuleMember -Function @()
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\Workplan.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanData.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanData' -ScriptBlock {
<#
.SYNOPSIS
    작업계획서의 저장, 일정, 단계, 자리표, 확인과 찾아 바꾸기를 처리한다.
.DESCRIPTION
    Records와 Storage를 먼저 불러온다. 저장소는 workplans, schema 2다.
    편집 함수는 기존 계획서를 바꾸지 않는다. 시각은 Get-WtStamp 형식을 쓴다.
.EXAMPLE
    $plan = New-WtWorkplan -At (Get-WtStamp)
    Find-WtWorkplanIssues -Plan $plan -Today ([datetime]::Today)
#>
#Requires -Version 7.0

$ErrorActionPreference = 'Stop'
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:phases = @('사전', '작업', '사후')
$script:fieldDefaults = [ordered]@{
    target = ''; summary = ''; purpose = ''; kind = ''; kindText = ''; status = '계획'; env = ''
    number = '[   ]'; version = 'v1.0'; author = ''; reviewer = ''; dept = '[   ]'; prepare = '[   ]'
    risk = '[   ]'; externalImpact = ''; notes = ''; criteria = '[   ]'; deadline = '[   ]'; notify = '[   ]'
}
$script:extraDefaults = [ordered]@{
    downtime = ''; downtimeText = ''; location = ''; locationText = ''; backup = ''; requestNo = ''; contacts = ''
}
$script:rowFields = [ordered]@{
    people = 'role','name'
    impacts = 'system','detail'
    tests = 'item','expected'
    custom = 'key','value'
}
$script:choices = @{
    kind = '', '정기', '긴급', '기타'
    status = '', '계획', '완료'
    downtime = '', '무중단', '부분 중단', '전체 중단'
    location = '', '원격', '현장', '병행'
    phase = $script:phases
}
$script:weekdays = @('일', '월', '화', '수', '목', '금', '토')
$script:checkNames = @('작업 일시', '요일', '글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜',
    '단계 참조', '글로 적은 단계 번호', '빈칸', '쓰지 않는 기호', '단계 날짜 모호', '단계 시간 범위 밖', '사용자 항목 중복')
$script:allowable = @('글로 적은 작업 일자', '지난 계획서 날짜', '다른 날짜', '글로 적은 단계 번호', '쓰지 않는 기호',
    '단계 날짜 모호', '단계 시간 범위 밖', '사용자 항목 중복')
$script:maskedLines = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
$script:lineBreaks = [char[]]"`r`n"

$script:stepId = [regex]::new('\A[a-z0-9]{4,12}\z')
$brace = '(?<!\$)(?!(?<=\{)\{[^{}]*\}\})\{'
$token = "${brace}(?:(?<dateToken>작업일8?|작업년|작업월일|요일|종료일8?|사전작업일8?)|단계:(?<stepId>[a-z0-9]{4,12})|(?<site>현장))\}"
$draft = "${brace}(?:(?<draftNumber>[0-9]+)단계|없는 단계:(?<draftId>[a-z0-9]{4,12}))\}"
$blank = '(?<blank>\[[^\S\r\n]+\])'
$weekday = ' ?(?<weekdaySuffix>\((?<weekday>[일월화수목금토])(?:요일)?\))'
$gap = '[^\S\r\n]*'
$literal = @(
    '(?<compact>(?<!\p{Nd})(?!(?<=[a-fA-F])[0-9]{8}[a-fA-F])(?<year>20[0-9]{2})(?<month>[0-9]{2})(?<day>[0-9]{2})(?!\p{Nd}))'
    '(?<separated>(?<!\p{Nd})(?:(?<year>20[0-9]{2})(?<separator>[-/])(?<month>[0-9]{1,2})\k<separator>(?<day>[0-9]{1,2})(?!\p{Nd})|(?<!\p{Nd}\.)(?<year>20[0-9]{2})\.(?<month>[0-9]{1,2})\.(?<day>[0-9]{1,2})(?!\p{Nd})(?!\.\p{Nd})))'
    "(?<koreanYear>(?<!\p{Nd})(?<year>[0-9]{4}|[0-9]{2})년$gap(?<month>[0-9]{1,2})월$gap(?<day>[0-9]{1,2})일)"
    "(?<koreanMonth>(?<!\p{Nd})(?<month>[0-9]{1,2})월$gap(?<day>[0-9]{1,2})일)"
    '(?<shortClock>(?<![\d./-])(?<month>[0-9]{1,2})[-/.](?<day>[0-9]{1,2})(?=\s+(?:[01]?\d|2[0-3]):[0-5]\d(?!\d)))'
    "(?<shortSlash>(?<![\p{Nd}/])(?<!\p{Nd}\.)(?<month>[0-9]{1,2})/(?<day>[0-9]{1,2})(?=$weekday))"
) -join '|'
$script:tokens = [regex]::new($token)
$script:pieces = [regex]::new("$token|$blank")
$script:stepTokens = [regex]::new("${brace}단계:([a-z0-9]{4,12})\}")
$script:editTokens = [regex]::new($draft)
$script:anyTokens = [regex]::new("$token|$draft")
$script:editPieces = [regex]::new("${brace}(?:(?<dateToken>작업일8?|작업년|작업월일|요일|종료일8?|사전작업일8?)|(?<site>현장)|(?<draftNumber>[0-9]+)단계|없는 단계:(?<draftId>[a-z0-9]{4,12}))\}|$blank")
$script:dateInput = [regex]::new('\A(?:(?<year>[0-9]{4})(?:(?<month>[0-9]{2})(?<day>[0-9]{2})|(?<sep>[-/.])(?<month>[0-9]{1,2})\k<sep>(?<day>[0-9]{1,2}))|(?<month>[0-9]{1,2})[-/.](?<day>[0-9]{1,2})|(?<month>[0-9]{2})(?<day>[0-9]{2}))\z')
$script:commandContent = [regex]::new('\S')
$script:hangul = [regex]::new('[\u1100-\u11FF\u3130-\u318F\uA960-\uA97F\uAC00-\uD7FF\uFFA0-\uFFDC]')
$script:scan = [regex]::new(
    "$token(?=$weekday)?|$draft|(?<literal>$literal)(?=$weekday)?|(?<!\p{Nd})(?<number>[0-9]{1,3})단계|$blank",
    [Text.RegularExpressions.RegexOptions]::Compiled)
# ---- 자료와 저장
function Assert-WtWorkplanStamp([string]$At) {
    $stamp = ConvertFrom-WtStamp $At
    if ($null -eq $stamp) { throw '앱 시각은 시간대를 포함한 공통 형식으로 주어야 합니다.' }
    $stamp
}

function New-WtWorkplanSchedule {
    [pscustomobject]@{ startDate = $null; startTime = ''; endDate = $null; endTime = ''; preDate = $null }
}

function New-WtWorkplan([string]$Author = '', [string]$Owner = '', [string]$At = (Get-WtStamp)) {
    $null = Assert-WtWorkplanStamp $At
    $fields = [pscustomobject]$script:fieldDefaults
    $fields.author = $Author
    $extra = [pscustomobject]$script:extraDefaults
    Set-WtField $extra 'custom' @()
    $first = (New-WtId).Substring(0,6)
    do { $second = (New-WtId).Substring(0,6) } while ($first -ceq $second)
    [pscustomobject][ordered]@{
        id = New-WtId; created = $At; updated = $At; rev = 0; deleted = $null
        title = ''; schedule = New-WtWorkplanSchedule; fields = $fields
        people = @(
            [pscustomobject]@{ id = $first; role = '내부 담당'; name = $Owner }
            [pscustomobject]@{ id = $second; role = '협력업체'; name = '' }
        )
        steps = @(); impacts = @(); tests = @(); extra = $extra
        copiedFrom = $null; allowed = @(); builds = @()
    }
}

$script:sourceSchedules = @{}
function Get-WtWorkplanSourceDates($Schedule) {
    if ($Schedule.preDate) { $Schedule.preDate }
    $first = ConvertFrom-WtDateText $Schedule.startDate
    if (!$first) { return }
    $last = ConvertFrom-WtDateText $Schedule.endDate
    $count = if ($last -gt $first) { [Math]::Min(60, ($last - $first).Days + 1) } else { 1 }
    for ($i = 0; $i -lt $count; $i++) { ConvertTo-WtDateText $first.AddDays($i) }
}

function Copy-WtWorkplan($Plan, [string]$At = (Get-WtStamp)) {
    $null = Assert-WtWorkplanStamp $At
    $copy = Copy-WtItem $Plan
    $dates = [Collections.Generic.List[string]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $all = @(
        Get-WtWorkplanSourceDates $Plan.schedule
        foreach ($step in $Plan.steps) {
            foreach ($match in $script:stepDates.Matches([string]$step.time)) {
                $value = (ConvertFrom-WtWorkplanDateInput $match.Groups['date'].Value -Today ([datetimeoffset]$At).Date -AnchorDate $Plan.schedule.startDate).Date
                if ($value) { ConvertTo-WtDateText $value }
            }
        }
        $Plan.copiedFrom.dates
    )
    foreach ($text in $all) { if ($text -and $seen.Add($text)) { $dates.Add($text) } }
    $copy.copiedFrom = [pscustomobject]@{ id = $Plan.id; dates = $dates.ToArray() }
    $copy.id = New-WtId
    $script:sourceSchedules[$copy.id] = @{ Id=$Plan.id; Schedule=$copy.schedule }
    $copy.created = $copy.updated = $At
    $copy.rev = 0
    $copy.deleted = $null
    $copy.schedule = New-WtWorkplanSchedule
    $copy.fields.number = '[   ]'
    $copy.fields.status = '계획'
    $copy.extra.requestNo = ''
    Reset-WtWorkplanDowntime $copy
    $copy.allowed = @()
    $copy.builds = @()
    $copy
}

function Get-WtWorkplanProblem($Item) {
    if ($Item.id -isnot [string] -or $Item.id -cnotmatch '\A[a-f0-9]{12}\z') { return '계획서 id 모양이 틀렸습니다' }
    $problem = Get-WtRecordProblem $Item
    if ($problem) { return $problem }
    if ($null -eq $Item.rev -or (Get-WtItemRevision $Item) -lt 0) { return 'rev는 0 이상 정수여야 합니다' }
    foreach ($name in 'created', 'updated') {
        $at = Get-WtField $Item $name
        if ($at -isnot [string] -or $null -eq (ConvertFrom-WtStamp $at)) { return "$name 시각을 읽지 못했습니다" }
    }
    if ($Item.title -isnot [string] -or !(Test-WtRecordObject $Item.schedule)) { return '제목 또는 일정이 잘못되었습니다' }
    foreach ($name in 'startDate','endDate','preDate') {
        $value = $Item.schedule.$name
        if ($null -ne $value -and ($value -isnot [string] -or !(ConvertFrom-WtDateText $value))) { return "$name 날짜가 잘못되었습니다" }
    }
    foreach ($name in 'startTime','endTime') {
        $value = $Item.schedule.$name
        if ($value -isnot [string] -or ($value -and $null -eq (ConvertFrom-WtTimeText $value))) { return "$name 시각이 잘못되었습니다" }
    }
    foreach ($name in $script:fieldDefaults.Keys) {
        if ($Item.fields.$name -isnot [string]) { return "'$name' 기본 칸에는 글을 넣어야 합니다" }
    }
    foreach ($name in $script:extraDefaults.Keys) {
        if ($Item.extra.$name -isnot [string]) { return "'$name' 확장 칸에는 글을 넣어야 합니다" }
    }
    foreach ($group in $script:rowFields.Keys) {
        $parent = if ($group -eq 'custom') { $Item.extra } else { $Item }
        if ($parent.$group -isnot [array]) { return "$group 표는 목록이어야 합니다" }
        $ids = @{}
        foreach ($row in $parent.$group) {
            if ($row.id -isnot [string] -or $row.id -cnotmatch '\A[a-z0-9]{6}\z' -or $ids.ContainsKey($row.id)) { return "$group 행 id가 잘못되거나 겹칩니다" }
            $ids[$row.id] = $true
            foreach ($key in $script:rowFields[$group]) { if ($row.$key -isnot [string]) { return "$group 행의 '$key' 칸에는 글을 넣어야 합니다" } }
        }
    }
    if ($Item.steps -isnot [array] -or $Item.allowed -isnot [array] -or $Item.builds -isnot [array]) { return '단계, 괜찮음, 만든 문서는 목록이어야 합니다' }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($step in $Item.steps) {
        if ($null -eq $step -or $step -is [string] -or $step -is [ValueType] -or $step -is [array] -or
            $step.id -isnot [string] -or -not $script:stepId.IsMatch($step.id) -or -not $seen.Add($step.id)) {
            return '단계의 id 모양이 틀렸거나 겹칩니다'
        }
        $lines = $step.lines
        if ($step.phase -isnot [string] -or $lines -isnot [array]) { return '단계 구간 또는 줄 목록 모양이 틀렸습니다' }
        foreach ($key in 'time', 'title', 'who') {
            $value = $step.$key
            if ($value -isnot [string]) { return "단계의 '$key' 칸에는 글을 넣어야 합니다" }
        }
        foreach ($line in $lines) {
            if ($null -eq $line -or $line -is [string] -or $line -is [ValueType] -or $line -is [array]) { return '단계 줄의 모양이 틀렸습니다' }
            $value = $line.text
            if ($value -isnot [string]) { return '단계 줄의 모양이 틀렸습니다' }
            $value = $line.command
            if ($value -is [bool]) { continue }
            $hasCommand = if ($line -is [Collections.IDictionary]) { $line.Contains('command') } else { $null -ne $line.PSObject.Properties['command'] }
            if ($hasCommand) { return '줄의 명령 표시는 참 또는 거짓이어야 합니다' }
        }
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
            $allowed.scope -isnot [string] -or ($null -ne $allowed.rowId -and $allowed.rowId -isnot [string]) -or $allowed.field -isnot [string] -or
            $allowed.text -isnot [string] -or $allowed.match -isnot [string]) { return '괜찮음 기록의 모양이 틀렸습니다' }
    }
    foreach ($build in $Item.builds) {
        if (-not (Test-WtRecordObject $build) -or $build.path -isnot [string] -or ![IO.Path]::IsPathFullyQualified($build.path) -or
            $build.formatId -isnot [string] -or !$build.formatId -or $build.formatName -isnot [string] -or !$build.formatName -or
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

    foreach ($key in 'kind', 'status', 'downtime', 'location') {
        $value = if ($script:fieldDefaults.Contains($key)) { $Item.fields.$key } else { $Item.extra.$key }
        if ($value -is [string] -and $value -cnotin $script:choices[$key]) {
            $entry.State = 'readonly'; $entry.Problem = "새 버전의 $key 값입니다."; return $entry
        }
    }
    if ($Item.steps -is [array]) {
        foreach ($step in $Item.steps) {
            if ($step.phase -is [string] -and $step.phase -cnotin $script:phases) {
                $entry.State = 'readonly'; $entry.Problem = "새 버전의 단계 구간입니다: '$($step.phase)'"; return $entry
            }
        }
    }
    $entry.Problem = Get-WtWorkplanProblem $Item
    if (-not $entry.Problem) {
        $entry.State = 'ok'
        if ($Item.extra.downtime -ceq '무중단' -and $Item.extra.downtimeText) {
            $entry.Item = Copy-WtItem $Item
            Reset-WtWorkplanDowntime $entry.Item
        }
    }
    $entry
}

function Get-WtWorkplanStore {
    $store = Open-WtStore -Name 'workplans' -Schema 2
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $entries = @(foreach ($item in $store.Items) {
        $entry = Read-WtWorkplanItem $item
        if ($entry.Id -and -not $seen.Add($entry.Id) -and $entry.State -ne 'deleted') {
            $entry.State = 'broken'
            $entry.Problem = "id가 앞 항목과 겹칩니다: '$($entry.Id)'"
        }
        $entry
    })
    $byId = @{}
    foreach ($entry in $entries) {
        if ($entry.State -ceq 'ok') { $byId[$entry.Id] = $entry.Item.schedule }
    }
    foreach ($entry in $entries) {
        if ($entry.State -cne 'ok' -or !$entry.Item.copiedFrom) { continue }
        $origin = $byId[$entry.Item.copiedFrom.id]
        if ($origin -and !$script:sourceSchedules.ContainsKey($entry.Id)) {
            $script:sourceSchedules[$entry.Id] = @{ Id=$entry.Item.copiedFrom.id; Schedule=(Copy-WtItem $origin) }
        }
    }
    [pscustomobject]@{ Store = $store; Items = $store.Items; Entries = $entries; Error = $store.Error }
}

function Get-WtWorkplanStoreIndex($Store, [string]$Id) {
    if ($Store.Name -cne 'workplans' -or $Store.Schema -ne 2) { throw '작업계획서 저장소 핸들이 아닙니다.' }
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
        $old = Read-WtWorkplanItem $items[$index]
        if ($old.State -ne 'ok') { throw '읽기 전용, 깨진, 지운 계획서는 저장할 수 없습니다.' }
        Set-WtField $copy 'created' $old.Item.created
        Set-WtField $copy 'rev' (Get-WtItemRevision $old.Item)
        Set-WtItemEdited $copy $At
        $items[$index] = $copy
    } else {
        Set-WtField $copy 'rev' 0
        Set-WtField $copy 'updated' $At
        $items += , $copy
    }
    Reset-WtWorkplanDowntime $copy
    $entry = Read-WtWorkplanItem $copy
    if ($entry.State -ne 'ok') { throw "저장할 계획서를 확인하세요. $($entry.Problem)" }
    Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems $items -Now $now) -Background:$Background
}

function Remove-WtWorkplan($Store, [string]$Id, [Parameter(Mandatory)][string]$At, [switch]$Background) {
    $now = Assert-WtWorkplanStamp $At
    $index = Get-WtWorkplanStoreIndex $Store $Id
    if ($index -lt 0) { throw '지울 계획서가 없습니다.' }
    $items = $Store.Items.Clone()
    $entry = Read-WtWorkplanItem $items[$index]
    if ($entry.State -ne 'ok') { throw '읽기 전용, 깨진, 지운 계획서는 지울 수 없습니다.' }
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
    Reset-WtWorkplanDowntime $copy
    $entry = Read-WtWorkplanItem $copy
    if ($entry.State -ne 'ok') { throw "되살릴 수 없는 계획서입니다. $($entry.Problem)" }
    $items[$index] = $copy
    Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems $items -Now $now) -Background:$Background
}

function Reset-WtWorkplanDowntime($Plan) {
    if ($Plan.extra.downtime -ceq '무중단' -and $Plan.extra.downtimeText) {
        $Plan.extra = Copy-WtItem $Plan.extra
        $Plan.extra.downtimeText = ''
    }
}

function Get-WtWorkplanScheduleInfo($Plan, [datetime]$Today = [datetime]::Today) {
    $s = $Plan.schedule
    $start = ConvertFrom-WtDateText $s.startDate
    $end = if ($s.endDate) { ConvertFrom-WtDateText $s.endDate } else { $start }
    $pre = ConvertFrom-WtDateText $s.preDate
    $from = ConvertFrom-WtTimeText $s.startTime
    $to = ConvertFrom-WtTimeText $s.endTime
    $begin = if ($start -and $null -ne $from) { $start.Add($from) }
    $finish = if ($end -and $null -ne $to) { $end.Add($to) }
    $errors = @(
        if (!$start) { @{ Field='startDate'; Text='작업 시작일을 입력하세요.' } }
        if ($s.endDate -and !$end) { @{ Field='endDate'; Text='종료일을 확인하세요.' } }
        if ($s.preDate -and !$pre) { @{ Field='preDate'; Text='사전 작업일을 확인하세요.' } }
        if ($s.startTime -and $null -eq $from) { @{ Field='startTime'; Text='시작 시각을 확인하세요.' } }
        if ($s.endTime -and $null -eq $to) { @{ Field='endTime'; Text='종료 시각을 확인하세요.' } }
        if ($start -and $end -and $end -lt $start) { @{ Field='endDate'; Text='종료일이 시작일보다 빠릅니다.' } }
        elseif ($begin -and $finish -and $finish -lt $begin) { @{ Field='endTime'; Text='종료 시각이 시작보다 빠릅니다. 종료일을 확인하세요.' } }
        if ($pre -and $start -and $pre -gt $start) { @{ Field='preDate'; Text='사전 작업일이 시작일보다 늦습니다.' } }
    )
    $state = if (!$s.startDate) { 'missing' } elseif ($errors.Count) { 'invalid' }
        elseif ($start -gt $Today.Date) { 'upcoming' } elseif ($end -lt $Today.Date) { 'past' } else { 'active' }
    [pscustomobject]@{
        State=$state; StartDate=$start; EffectiveEndDate=$end; PreDate=$pre
        StartDateTime=$begin; EndDateTime=$finish; Errors=$errors
    }
}

function Get-WtWorkplanGroup($Plan, [datetime]$Today = [datetime]::Today) {
    $info = Get-WtWorkplanScheduleInfo $Plan $Today
    if ($info.State -ceq 'past' -and $Plan.builds.Count) { 'past' } else { 'upcoming' }
}

function ConvertFrom-WtWorkplanDateInput([string]$Text, [datetime]$Today = [datetime]::Today, $AnchorDate) {
    $clean = $Text.Trim()
    $result = [pscustomobject]@{ Empty = -not $clean.Length; Date = $null; Shaped = $false }   # Shaped: 꼴은 날짜다(없는 날이면 Date가 없다)
    $match = $script:dateInput.Match($clean)
    if (-not $match.Success) { return $result }
    $result.Shaped = $true
    $on = { param($year) ConvertFrom-WtDateText ('{0:0000}-{1:00}-{2:00}' -f $year, [int]$match.Groups['month'].Value, [int]$match.Groups['day'].Value) }
    if ($match.Groups['year'].Success) { $result.Date = & $on ([int]$match.Groups['year'].Value); return $result }
    if ($AnchorDate) {
        $anchor = if ($AnchorDate -is [datetime]) { $AnchorDate.Date } else { ConvertFrom-WtDateText $AnchorDate }
        if ($anchor) {
            foreach ($year in $anchor.Year, ($anchor.Year - 1), ($anchor.Year + 1)) {
                $candidate = & $on $year
                if ($candidate -and (!$result.Date -or ($candidate - $anchor).Duration() -lt ($result.Date - $anchor).Duration())) {
                    $result.Date = $candidate
                }
            }
            return $result
        }
    }
    $result.Date = & $on $Today.Year
    if ($null -eq $result.Date -or $result.Date -lt $Today.Date) {
        $next = & $on ($Today.Year + 1)
        if ($null -ne $next -and ($next - $Today.Date).Days -le 90) { $result.Date = $next }
    }
    $result
}

function Test-WtWorkplanDateWhole([string]$Text, [datetime]$Today = [datetime]::Today, $AnchorDate) {
    $clean = $Text.Trim()
    if ($null -eq (ConvertFrom-WtWorkplanDateInput $clean $Today $AnchorDate).Date) { return $false }
    foreach ($digit in 0..9) { if ($null -ne (ConvertFrom-WtWorkplanDateInput "$clean$digit" $Today $AnchorDate).Date) { return $false } }
    $true
}


function ConvertFrom-WtWorkplanTimeInput([string]$Text) { ConvertFrom-WtTimeInput $Text }

$script:stepDates = [regex]::new('(?<![\d./-])(?<date>(?:\d{4}[-/.])?\d{1,2}[-/.]\d{1,2}|\d{8})(?![\d./-])')
$script:stepClock = [regex]::new('(?<!\d)(?<clock>(?:[01]?\d|2[0-3]):[0-5]\d)(?!\d)')

function Resolve-WtWorkplanStepTime($Plan, $Step, $Info = (Get-WtWorkplanScheduleInfo $Plan)) {
    $raw = [string]$Step.time
    $result = [pscustomobject]@{
        Kind='free'; Text=$raw; Date=$null; Time=''; Explicit=$false; Ambiguous=$false; OutOfRange=$false
    }
    $clock = $script:stepClock.Match($raw)
    if (!$clock.Success) { return $result }
    $result.Time = ConvertFrom-WtWorkplanTimeInput $clock.Value
    $result.Kind = 'time'
    $prefix = $raw.Substring(0, $clock.Index).TrimEnd()
    $dateMatch = $script:stepDates.Match($prefix)
    $first = $Info.StartDate
    $last = $Info.EffectiveEndDate
    $pre = $Step.phase -ceq '사전'
    if ($dateMatch.Success) {
        $result.Explicit = $true
        $result.Kind = 'explicit'
        $result.Date = (ConvertFrom-WtWorkplanDateInput $dateMatch.Value -AnchorDate $first).Date
        if (!$result.Date) { $result.OutOfRange = $true; return $result }
    } elseif ($prefix -cmatch '\{(작업일8?|종료일8?|사전작업일8?)\}$' -and $script:tokens.IsMatch($prefix)) {
        $result.Kind = 'explicit'
        $result.Explicit = $true
        $result.Date = if ($Matches[1].StartsWith('사전')) { $Info.PreDate } elseif ($Matches[1].StartsWith('종료')) { $last } else { $first }
        if (!$result.Date) { return $result }
    } elseif ($pre -and $Info.PreDate) {
        $result.Date = $Info.PreDate
        return $result
    }
    if (!$first -or !$last -or $last -lt $first) { return $result }
    $time = ConvertFrom-WtTimeText $result.Time
    $sameDayPrep = $pre -and $first -eq $last
    if ($Info.StartDateTime -and !$sameDayPrep -and $time -lt $Info.StartDateTime.TimeOfDay) { $first = $first.AddDays(1) }
    if (!$sameDayPrep -and $Info.EndDateTime -and $time -gt $Info.EndDateTime.TimeOfDay) { $last = $last.AddDays(-1) }
    if ($result.Explicit) {
        $result.OutOfRange = ($result.Date -lt $first -or $result.Date -gt $last) -and !($pre -and $result.Date -eq $Info.PreDate)
    } elseif ($first -gt $last) { $result.OutOfRange = $true }
    elseif ($first -eq $last) { $result.Date = $first }
    else { $result.Ambiguous = $true }
    $result
}

# ---- 두 칸짜리 표
function Edit-WtWorkplanRow($Plan, [string]$Table, [string]$Id, $Values, [string]$Action) {
    if (!$script:rowFields.Contains($Table)) { throw '지원하지 않는 표입니다.' }
    $copy = Copy-WtItem $Plan
    $node = if ($Table -eq 'custom') { $copy.extra } else { $copy }
    $rows = $node.$Table
    if ($Action -eq 'add') {
        do { $Id = (New-WtId).Substring(0,6) } while ($Id -cin $rows.id)
        $row = [pscustomobject]@{ id = $Id }
        foreach ($key in $script:rowFields[$Table]) { Set-WtField $row $key '' }
        $node.$Table += $row
    } else {
        $row = $rows | Where-Object id -CEQ $Id
        if (!$row) { throw '지정한 행을 찾지 못했습니다.' }
        if ($Action -eq 'remove') { $node.$Table = @($rows | Where-Object id -CNE $Id); return $copy }
    }
    if ($Values) {
        $names = if ($Values -is [Collections.IDictionary]) { $Values.psbase.Keys } else { $Values.PSObject.Properties.Name }
        foreach ($name in $names) {
            if ($name -cnotin $script:rowFields[$Table]) { throw "수정할 수 없는 칸입니다. ($name)" }
            $row.$name = [string]$Values.$name
        }
    }
    $copy
}

function Add-WtWorkplanRow($Plan, [Alias('Scope','Group','Kind')][ValidateSet('people','impacts','tests','custom')][string]$Table, [Alias('Row')]$Values) {
    Edit-WtWorkplanRow $Plan $Table '' $Values add
}
function Remove-WtWorkplanRow($Plan, [Alias('Scope','Group','Kind')][ValidateSet('people','impacts','tests','custom')][string]$Table, [Alias('RowId')][string]$Id) {
    Edit-WtWorkplanRow $Plan $Table $Id $null remove
}
function Set-WtWorkplanRow($Plan, [Alias('Scope','Group','Kind')][ValidateSet('people','impacts','tests','custom')][string]$Table, [Alias('RowId')][string]$Id, $Field, [string]$Value, [Alias('Row')]$Values) {
    if ($Field -is [string] -and $Field) { $Values = @{ $Field = $Value } }
    elseif ($Field) { $Values = $Field }
    Edit-WtWorkplanRow $Plan $Table $Id $Values set
}

function Get-WtWorkplanTestPresets {
    [pscustomobject]@{ item='데이터 이관 확인'; expected='이관 전후 건수와 표본 데이터 일치' }
    [pscustomobject]@{ item='시스템 성능 확인'; expected='CPU, 메모리 사용률과 응답 시간이 평소 범위 이내' }
    [pscustomobject]@{ item='이벤트 로그 확인'; expected='작업 이후 새 오류 없음' }
    [pscustomobject]@{ item='백업 확인'; expected='백업 정상 완료 및 복구 지점 확인' }
    [pscustomobject]@{ item='모니터링 확인'; expected='대상 지표 정상 수집 및 신규 경보 없음' }
}

function Add-WtWorkplanTestPresets($Plan) {
    $copy = Copy-WtItem $Plan
    foreach ($preset in Get-WtWorkplanTestPresets) {
        $key = $preset.item -replace '\s',''
        $found = $false
        foreach ($row in $copy.tests) {
            if (($row.item -replace '\s','') -cne $key) { continue }
            $found = $true
            if ([string]::IsNullOrWhiteSpace($row.expected)) { $row.expected = $preset.expected }
        }
        if (!$found) { $copy = Add-WtWorkplanRow $copy tests $preset }
    }
    $copy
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


function Get-WtWorkplanCells($Plan, [string]$Scope = '*') {
    $cover = $Scope -cin '*',''
    $cells = {
        param($tab, $section, $group, $node, $names, $id)
        foreach ($name in $names) {
            $key = if ($id) { "$group/$id/$name" } elseif ($group -eq 'extra') { "extra/$name" } else { $name }
            @{
                Tab=$tab; Section=$section; Scope=$group; Field=$name; Key=$key; Node=$node
                Step=if ($group -eq 'steps') { $id }
                RowId=if ($group -ne 'steps') { $id }
                Plain=($group -eq 'plan' -or $name -eq 'who')
            }
        }
    }
    if ($cover) {
        & $cells info basic plan $Plan title
        & $cells info basic fields $Plan.fields target
        foreach ($row in $Plan.people) { & $cells info basic people $row $script:rowFields.people $row.id }
        & $cells info basic fields $Plan.fields @('summary','purpose')
        & $cells info detail fields $Plan.fields @('kind','kindText','status','env','number','version','author','reviewer','dept','prepare')
    }
    foreach ($step in $Plan.steps) {
        if ($Scope -ceq '*' -or $step.id -ceq $Scope) { & $cells steps steps steps $step @('phase','title','time','who','lines') $step.id }
    }
    if (!$cover) { return }
    foreach ($group in 'impacts','tests') {
        foreach ($row in $Plan.$group) { & $cells impact impact $group $row $script:rowFields[$group] $row.id }
    }
    & $cells impact impact fields $Plan.fields @('risk','externalImpact','notes','criteria','deadline','notify')
    & $cells impact extra extra $Plan.extra $script:extraDefaults.Keys
    foreach ($row in $Plan.extra.custom) { & $cells impact extra custom $row $script:rowFields.custom $row.id }
}

function Get-WtWorkplanLines($Plan, [string]$Scope = '*') {
    foreach ($cell in Get-WtWorkplanCells $Plan $Scope) {
        $value = $cell.Node.($cell.Field)
        if ($cell.Field -eq 'lines') {
            $parts = @(foreach ($part in $value) { [string]$part.text })
        } else { $parts = ([string]$value).Split("`n") }
        for ($i = 0; $i -lt $parts.Length; $i++) {
            $line = $cell.Clone()
            $line.Line = $i
            $line.Text = $parts[$i]
            $line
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

function Split-WtWorkplanText([string]$Text, $Plan, $Numbers, [ValidateSet('Number','Title')][string]$StepStyle = 'Number') {
    $found = $script:pieces.Matches($Text)
    if (-not $found.Count) {
        if ($Text.Length) { [pscustomobject]@{ Kind = 'text'; Text = $Text; Raw = $Text } }
        return
    }
    if ($null -eq $Numbers) { $Numbers = Get-WtWorkplanNumbers $Plan }   # 여러 줄을 나눌 때는 한 번 만든 것을 받는다
    $start = ConvertFrom-WtDateText $Plan.schedule.startDate
    $end = if ($start -and $Plan.schedule.endDate) { ConvertFrom-WtDateText $Plan.schedule.endDate } else { $start }
    $pre = ConvertFrom-WtDateText $Plan.schedule.preDate
    $at = 0
    foreach ($match in $found) {
        if ($match.Index -gt $at) {
            $plain = $Text.Substring($at, $match.Index - $at)
            [pscustomobject]@{ Kind = 'text'; Text = $plain; Raw = $plain }
        }
        $raw = $match.Value
        $tokenName = $match.Groups['dateToken'].Value
        $date = if ($tokenName.StartsWith('종료')) { $end } elseif ($tokenName.StartsWith('사전')) { $pre } else { $start }
        $kind, $visible = if ($match.Groups['blank'].Success) { 'blank', $raw }
        elseif ($match.Groups['site'].Success) { 'site', '[      ]' }
        elseif ($match.Groups['stepId'].Success) {
            $id = $match.Groups['stepId'].Value
            if ($Numbers.ContainsKey($id)) {
                $label = [string]$Plan.steps[$Numbers[$id] - 1].title
                'step'
                if ($StepStyle -eq 'Title' -and $label.Trim()) { $label } else { "$($Numbers[$id])단계" }
            } else { 'missing', '[없는 단계]' }
        } elseif (!$date -and $tokenName.StartsWith('사전')) { 'missing', '[사전 작업일]'
        } elseif ($null -eq $date) { 'missing', '[작업 일자]' }
        else {
            'date'
            switch ($match.Groups['dateToken'].Value) {
                 { $_ -in '작업일','종료일','사전작업일' } { $date.ToString('yyyy-MM-dd', $script:inv) }
                { $_ -in '작업일8','종료일8','사전작업일8' } { $date.ToString('yyyyMMdd', $script:inv) }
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
  Offset, Removed, Added: 바뀐 자리(앞 글에서의 시작, 지운 글자 수, 넣은 글자 수). 줄 나눔은 LF로 센다(CR LF도 됨)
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

function Get-WtWorkplanAllowedKey($Item) {
    $id = if ($Item.Step) { $Item.Step } else { $Item.RowId }
    [ValueTuple[string,string,string,string,string,string]]::new($Item.Check,$Item.Scope,$Item.Field,$id,$Item.Text,$Item.Match)
}

function Merge-WtWorkplan($Base, $Mine, $Theirs) {
    $Base = Copy-WtItem $Base
    $Mine = Copy-WtItem $Mine
    $Theirs = Copy-WtItem $Theirs
    $group = 'plan'
    $location = {
        param($rowKey, $column)
        [pscustomobject]@{ Scope=$group; Step=if ($group -eq 'steps') { $rowKey }; RowId=if ($group -ne 'steps') { $rowKey }; Field=$column }
    }
    $conflicts = [Collections.Generic.List[object]]::new()
    $pick = {
        param($original, $localValue, $remoteValue, $step, $field)
        if (Test-WtWorkplanEqual $localValue $original) { return @{ Value = $remoteValue } }
        if (-not (Test-WtWorkplanEqual $remoteValue $original) -and -not (Test-WtWorkplanEqual $remoteValue $localValue)) { $conflicts.Add((& $location $step $field)) }
        @{ Value = $localValue }
    }
    $mergeFields = {
        param($original, $localValue, $remoteValue, $step, [string[]]$skip)
        $copy = Copy-WtItem $remoteValue
        $names = [Collections.Generic.List[string]]::new()
        foreach ($source in $localValue, $remoteValue) { foreach ($p in $source.PSObject.Properties) { if ($p.Name -cnotin $skip -and -not $names.Contains($p.Name)) { $names.Add($p.Name) } } }
        foreach ($name in $names) {
            $value = (& $pick (Get-WtField $original $name) (Get-WtField $localValue $name) (Get-WtField $remoteValue $name) $step $name).Value
            if ($null -eq $value -and $null -eq $localValue.PSObject.Properties[$name] -and $null -ne $remoteValue.PSObject.Properties[$name]) { $copy.PSObject.Properties.Remove($name); continue }
            if ($value -is [Collections.IList]) { $value = @(Copy-WtItem $value) } elseif (Test-WtRecordObject $value) { $value = Copy-WtItem $value }
            Set-WtField $copy $name $value
        }
        $copy
    }
    $plan = & $mergeFields $Base $Mine $Theirs $null @('id', 'created', 'updated', 'rev', 'deleted', 'fields', 'schedule', 'extra', 'people', 'impacts', 'tests', 'steps', 'builds', 'allowed')
    foreach ($group in 'fields','schedule','extra') {
        $plan.$group = & $mergeFields $Base.$group $Mine.$group $Theirs.$group $null @('custom')
    }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $plan.builds = @(foreach ($one in @($Theirs.builds) + @($Mine.builds)) {
        if ($seen.Add("$($one.formatId)|$($one.n)|$($one.path)")) { $one }
    })
    $sets = foreach ($source in $Base, $Mine, $Theirs) {
        $keys = [Collections.Generic.HashSet[object]]::new()
        foreach ($one in $source.allowed) { [void]$keys.Add((Get-WtWorkplanAllowedKey $one)) }
        , $keys
    }
    $unique = [Collections.Generic.HashSet[object]]::new()
    $plan.allowed = @(foreach ($one in @($Theirs.allowed) + @($Mine.allowed)) {
        $key = Get-WtWorkplanAllowedKey $one
        if ($sets[0].Contains($key) -and !($sets[1].Contains($key) -and $sets[2].Contains($key))) { continue }
        if ($unique.Add($key)) { $one }
    })
    $index = {
        param($list)
        $byId = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($step in $list) { $byId[$step.id] = $step }
        , $byId
    }
    foreach ($group in 'steps','people','impacts','tests','custom') {
        $oldNode, $myNode, $theirNode, $target = if ($group -ceq 'custom') {
            $Base.extra, $Mine.extra, $Theirs.extra, $plan.extra
        } else { $Base, $Mine, $Theirs, $plan }
        $b = & $index $oldNode.$group; $m = & $index $myNode.$group; $t = & $index $theirNode.$group
        $baseOrder = @($oldNode.$group | ForEach-Object id); $mineOrder = @($myNode.$group | ForEach-Object id); $theirOrder = @($theirNode.$group | ForEach-Object id)
        $kept = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)
        foreach ($id in @($theirOrder) + @($mineOrder)) {
            if ($kept.ContainsKey($id)) { continue }
            if ($m.ContainsKey($id) -and $t.ContainsKey($id)) {
                $from = if ($b.ContainsKey($id)) { $b[$id] } else { $t[$id] }
                $kept[$id] = & $mergeFields $from $m[$id] $t[$id] $id @('id')
                continue
            }
            $one = if ($m.ContainsKey($id)) { $m[$id] } else { $t[$id] }
            if (-not $b.ContainsKey($id)) { $kept[$id] = Copy-WtItem $one; continue }        # 한쪽이 새로 넣은 행
            if (Test-WtWorkplanEqual $one $b[$id]) { continue }                          # 다른 쪽이 지웠고 이쪽은 고치지 않았다
            $kept[$id] = Copy-WtItem $one
            $conflicts.Add((& $location $id ''))
        }
        $moved = { param($from, $to) ((@($from | Where-Object { $_ -cin $to }) -join ' ') -cne (@($to | Where-Object { $_ -cin $from }) -join ' ')) }
        $mineMoved = & $moved $baseOrder $mineOrder; $theirsMoved = & $moved $baseOrder $theirOrder
        $first, $second = if ($mineMoved) { $mineOrder, $theirOrder } else { $theirOrder, $mineOrder }
        if ($mineMoved -and $theirsMoved -and (& $moved $theirOrder $mineOrder)) { $conflicts.Add((& $location $null $group)) }
        $order = [Collections.Generic.List[string]]::new()
        foreach ($id in $first) { if ($kept.ContainsKey($id)) { $order.Add($id) } }
        for ($i = 0; $i -lt $second.Count; $i++) {
            $id = $second[$i]
            if (-not $kept.ContainsKey($id) -or $order.Contains($id)) { continue }
            $at = 0
            for ($k = $i - 1; $k -ge 0; $k--) { $found = $order.IndexOf($second[$k]); if ($found -ge 0) { $at = $found + 1; break } }
            $order.Insert($at, $id)
        }
        $target.$group = @(foreach ($id in $order) { $kept[$id] })
    }
    Reset-WtWorkplanDowntime $plan
    [pscustomobject]@{ Plan = $plan; Changed = -not (Test-WtWorkplanEqual $plan $Mine); Conflicts = $conflicts.ToArray() }
}

# ---- 확인
function Get-WtWorkplanScheduleMessages($Plan, $Info, [datetime]$Today, [scriptblock]$IsDayOff) {
    foreach ($errorInfo in $Info.Errors) { $errorInfo.Level = 'error'; $errorInfo }
    $s = $Plan.schedule
    if (!$s.startDate -and $s.endDate) { @{ Field='endDate'; Text='종료일만 입력했습니다.' } }
    if ([bool]$s.startTime -xor [bool]$s.endTime) {
        @{ Field=if ($s.startTime) { 'endTime' } else { 'startTime' }; Text='시작과 종료 중 한쪽 시각만 입력했습니다.' }
    }
    if ($Info.StartDateTime -and $Info.StartDateTime -eq $Info.EndDateTime) { @{ Field='endTime'; Text='시작과 종료 일시가 같습니다.' } }
    if (!$Info.StartDate) { return }
    $days = ($Info.StartDate - $Today.Date).Days
    if ($days -gt 90) { @{ Field='startDate'; Text="작업 시작일이 $($days)일 뒤입니다." } }
    if ($Info.State -ceq 'past' -and !$Plan.builds.Count) {
        @{ Field=if ($s.endDate) { 'endDate' } else { 'startDate' }; Level='error'; Text="작업 종료일이 $(($Today.Date - $Info.EffectiveEndDate).Days)일 지났습니다." }
    }
    $off = 0
    for ($day = $Info.StartDate; $day -le $Info.EffectiveEndDate -and ($day - $Info.StartDate).Days -lt 31; $day = $day.AddDays(1)) {
        if ($day.DayOfWeek -in 'Saturday','Sunday' -or ($IsDayOff -and (& $IsDayOff $day))) { $off++ }
    }
    if ($off) { @{ Field='startDate'; Text="휴무일 포함 $($off)일" } }
}

function Get-WtWorkplanDateRole($Schedule, $Date) {
    if (!$Date) { return '' }
    $key = ConvertTo-WtDateText $Date
    if ($key -ceq $Schedule.startDate) { return '작업일' }
    if ($key -ceq $Schedule.endDate) { return '종료일' }
    if ($key -ceq $Schedule.preDate) { return '사전작업일' }
    ''
}

function Get-WtWorkplanLiteral($Groups, $Info, $History, $Plan, $Source) {
    $month = [int]$Groups['month'].Value
    $day = [int]$Groups['day'].Value
    $year = [int]$Groups['year'].Value
    if ($Groups['year'].Length -eq 2) { $year += 2000 }
    if ($month -lt 1 -or $month -gt 12 -or $day -lt 1 -or $day -gt 31) { return }
    $first = $Info.StartDate
    $last = $Info.EffectiveEndDate
    $pre = $Info.PreDate
    $literalDate = $null
    $ambiguous = $false
    if ($Groups['year'].Success) {
        if ($year -lt 1 -or $day -gt [datetime]::DaysInMonth($year, $month)) { return }
        $literalDate = [datetime]::new($year, $month, $day)
    } else {
        if ($first) {
            for ($y = $first.Year; $y -le [Math]::Max([int]$last.Year, $first.Year); $y++) {
                if ($day -gt [datetime]::DaysInMonth($y, $month)) { continue }
                $candidate = [datetime]::new($y, $month, $day)
                if ($candidate -eq $first -or ($candidate -ge $first -and $candidate -le $last)) {
                    if ($literalDate) { $ambiguous = $true; break }
                    $literalDate = $candidate
                }
            }
        }
        if (!$literalDate -and $pre -and $pre.Month -eq $month -and $pre.Day -eq $day) { $literalDate = $pre }
        if (!$literalDate) {
            foreach ($old in $History) {
                if ($old.Month -ne $month -or $old.Day -ne $day) { continue }
                if ($literalDate) { $ambiguous = $true; break }
                $literalDate = $old
            }
        }
        if (!$literalDate -and $first -and $day -le [datetime]::DaysInMonth($first.Year, $month)) {
            $literalDate = [datetime]::new($first.Year, $month, $day)
        }
        if (!$literalDate) { return }
    }
    $check = -1
    $role = ''
    if ($literalDate -eq $pre -or $literalDate -eq $first -or ($first -and $literalDate -ge $first -and $literalDate -le $last)) {
        $role = Get-WtWorkplanDateRole $Plan.schedule $literalDate
        if ($role) { $check = 2 }
    } elseif ($History.Contains($literalDate)) {
        $check = 3
        $role = Get-WtWorkplanDateRole $Source $literalDate
    } elseif ($first) { $check = 4 }
    if ($ambiguous) { $role = ''; $literalDate = $null }
    @{ Check=$check; Role=$role; Date=$literalDate }
}

function Find-WtWorkplanIssues($Plan, [datetime]$Today = [datetime]::Today, [scriptblock]$IsDayOff,
    [string]$BadChars = ([char]183 + '→…–—'), [string]$Scope = '*') {
    $info = Get-WtWorkplanScheduleInfo $Plan $Today
    $buckets = @(foreach ($name in $script:checkNames) { , [Collections.Generic.List[object]]::new() })
    $allowed = [Collections.Generic.HashSet[object]]::new()
    foreach ($one in $Plan.allowed) { [void]$allowed.Add((Get-WtWorkplanAllowedKey $one)) }
    $emit = {
        param($position, $index, $offset, $size, $piece, $severity = 'warning', $dateRole = '')
        $issue = [pscustomobject]@{
            Check=$script:checkNames[$index]; Level=$severity; Tab=$position.Tab; Section=$position.Section
            Step=$position.Step; RowId=$position.RowId; Field=$position.Field; Line=$position.Line
            Start=$offset; Length=$size; Match=$piece; Text=$position.Text; Scope=$position.Scope
            Key=$position.Key; DateRole=$dateRole
        }
        if ($allowed.Count -and $issue.Check -cin $script:allowable -and $allowed.Contains((Get-WtWorkplanAllowedKey $issue))) { return }
        $buckets[$index].Add($issue)
    }
    if ($Scope -cin '*','') {
        foreach ($message in Get-WtWorkplanScheduleMessages $Plan $info $Today $IsDayOff) {
            $position = @{ Tab='info'; Section='basic'; Scope='schedule'; Field=$message.Field; Text=$message.Text; Key="schedule/$($message.Field)" }
            & $emit $position 0 $null 0 ([string]$Plan.schedule.($message.Field)) ($message.Level ?? 'warning')
        }
    }
    $snapshot = $script:sourceSchedules[$Plan.id]
    $source = if ($snapshot -and $snapshot.Id -ceq $Plan.copiedFrom.id) { $snapshot.Schedule }
    $history = [Collections.Generic.HashSet[datetime]]::new()
    foreach ($old in $Plan.copiedFrom.dates) {
        $oldDate = ConvertFrom-WtDateText $old
        if ($oldDate) { [void]$history.Add($oldDate) }
    }
    if ($source) {
        $expected = @(Get-WtWorkplanSourceDates $source | Select-Object -Unique)
        if (!$expected.Count -or ($expected -join ',') -cne (@($Plan.copiedFrom.dates | Select-Object -First $expected.Count) -join ',')) { $source = $null }
    }
    $numbers = Get-WtWorkplanNumbers $Plan
    $customKeys = @{}
    $bad = @([regex]::Matches($BadChars, '[\uD800-\uDBFF][\uDC00-\uDFFF]|.') | ForEach-Object { [regex]::Escape($_.ToString()) })
    $symbols = if ($bad.Count) { [regex]::new(($bad -join '|')) }
    foreach ($row in Get-WtWorkplanLines $Plan $Scope) {
        $text = $row.Text
        if ($row.RowId -and !$row.Line) {
            $names = $script:rowFields[$row.Scope]
            $other = if ($row.Field -eq $names[0]) { $names[1] } else { $names[0] }
            if (!([string]$row.Node.($row.Field)).Trim() -and ([string]$row.Node.$other).Trim()) { & $emit $row 7 0 0 '' }
            if ($row.Scope -ceq 'custom' -and $row.Field -ceq 'key') {
                $key = $row.Node.key -replace '\s',''
                if ($key -and $customKeys.ContainsKey($key)) { & $emit $row 11 0 $text.Length $text }
                $customKeys[$key] = $true
            }
        }
        if (!$text.Length) { continue }
        if ($row.Step -and $row.Field -eq 'time' -and !$row.Line) {
            $when = Resolve-WtWorkplanStepTime $Plan $row.Node $info
            if ($when.Ambiguous) { & $emit $row 9 0 $text.Length $text }
            if ($when.OutOfRange) { & $emit $row 10 0 $text.Length $text }
        }
        foreach ($match in $script:scan.Matches($text)) {
            $groups = $match.Groups
            if ($row.Plain -and $match.Value.StartsWith('{')) { continue }
            $check = -1
            $role = ''
            $length = $match.Length
            $start = $match.Index
            $weekday = $groups['weekday']
            $weekdayDate = $null
            if ($groups['dateToken'].Success) {
                $name = $groups['dateToken'].Value
                $weekdayDate = if ($name.StartsWith('종료')) { $info.EffectiveEndDate } elseif ($name.StartsWith('사전')) { $info.PreDate } else { $info.StartDate }
            } elseif ($groups['literal'].Success) {
                $literal = Get-WtWorkplanLiteral $groups $info $history $Plan $source
                if (!$literal) { continue }
                $check = $literal.Check
                $role = $literal.Role
                $weekdayDate = $literal.Date
                if ($weekday.Success) { $length = $groups['weekdaySuffix'].Index + $groups['weekdaySuffix'].Length - $start }
            } elseif ($groups['stepId'].Success) {
                if (!$numbers.ContainsKey($groups['stepId'].Value)) { $check = 5 }
            } elseif ($groups['draftNumber'].Success -or $groups['draftId'].Success) { $check = 5 }
            elseif ($groups['number'].Success) { $check = 6 }
            elseif ($groups['blank'].Success) { $check = 7 }

            if ($weekday.Success -and $weekdayDate -and $weekday.Value -cne $script:weekdays[[int]$weekdayDate.DayOfWeek]) {
                $suffix = $groups['weekdaySuffix']
                & $emit $row 1 $suffix.Index $suffix.Length $suffix.Value error
            }
            if ($check -lt 0) { continue }
            $level = if ($check -in 3,5) { 'error' } else { 'warning' }
            & $emit $row $check $start $length $text.Substring($start, $length) $level $role
        }
        if ($symbols) {
            $visible = if ($row.Plain) { $text } else { Get-WtWorkplanMasked $text }
            foreach ($match in $symbols.Matches($visible)) { & $emit $row 8 $match.Index $match.Length $match.Value }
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
    $keys = [Collections.Generic.HashSet[object]]::new()
    foreach ($old in $Plan.allowed) { [void]$keys.Add((Get-WtWorkplanAllowedKey $old)) }
    $new = @(foreach ($one in $Issue) {
        if ($one.Check -cnotin $script:allowable) { continue }
        if ($keys.Add((Get-WtWorkplanAllowedKey $one))) {
            [pscustomobject]@{ check=$one.Check; scope=$one.Scope; field=$one.Field
                rowId=($one.Step ?? $one.RowId); text=$one.Text; match=$one.Match }
        }
    })
    $copy.allowed += $new
    $copy
}

function Get-WtWorkplanReplacement($Issue, [string[]]$Ids) {
    $raw = [string]$Issue.Match
    if ($Issue.DateRole -and $raw -cmatch '^\d{1,2}[-/.]\d{1,2}$') { return "{$($Issue.DateRole)}" }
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
    if (!$Issue.DateRole) { return }
    if ($Issue.DateRole -cne '작업일') {
        $compact = if ($groups['compact'].Success) { '8' } else { '' }
        return "{$($Issue.DateRole)$compact}"
    }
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

function Get-WtWorkplanConversions($Plan, [object[]]$Issue) {
    $requested = @{}
    foreach ($one in $Issue) {
        if ($one.Check -cnotin '글로 적은 작업 일자','지난 계획서 날짜','글로 적은 단계 번호') { continue }
        if ($one.Field -cin 'number','who' -or ($one.Scope -ceq 'plan')) { continue }
        $requested["$($one.Key)/$($one.Line)/$($one.Start)/$($one.Check)"] = $one.Match
    }
    if (!$requested.Count) { return }
    $ids = @(foreach ($step in $Plan.steps) { $step.id })
    foreach ($one in Find-WtWorkplanIssues $Plan -BadChars '') {
        $key = "$($one.Key)/$($one.Line)/$($one.Start)/$($one.Check)"
        if (!$requested.ContainsKey($key) -or $requested[$key] -cne $one.Match) { continue }
        $insert = Get-WtWorkplanReplacement $one $ids
        if ($insert) { @{ Hit=$one; Insert=$insert } }
    }
}

function Test-WtWorkplanConvert($Plan, [object[]]$Issue) {
    foreach ($change in Get-WtWorkplanConversions $Plan $Issue) {
        $one = $change.Hit
        if (Test-WtWorkplanInsert $one.Text $one.Start $one.Length $change.Insert) { return $true }
    }
    $false
}

function Convert-WtWorkplanIssue($Plan, [object[]]$Issue) {
    $changes = @(Get-WtWorkplanConversions $Plan $Issue)
    Set-WtWorkplanChanges $Plan $changes -Convert
}

function Get-WtWorkplanFindKeys($Plan) {
    foreach ($cell in Get-WtWorkplanCells $Plan) { $cell.Key }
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
    if (-not $Query.Length -or (!$RegexMode -and $Query.IndexOfAny($script:lineBreaks) -ge 0)) { return , $hits }
    $regex = $null
    if ($RegexMode) {
        $options = if ($CaseSensitive) { [Text.RegularExpressions.RegexOptions]::None } else { [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        $regex = [regex]::new($Query, $options, [timespan]::FromMilliseconds($Milliseconds))
    }
    $comparison = if ($CaseSensitive) { [StringComparison]::Ordinal } else { [StringComparison]::OrdinalIgnoreCase }
    $rows = Get-WtWorkplanLines $Plan
    $add = {
        param($position,$offset,$size,$found)
        $hit = $position.Clone()
        $hit.Remove('Node')
        $hit.Start = $offset
        $hit.Length = $size
        $hit.Match = $found
        $hits.Add([pscustomobject]$hit)
    }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    foreach ($row in $rows) {
        $text = $row.Text
        if (!$text.Length) { continue }
        if ($regex) {
            if (!$row.Plain -and $text.Contains('{')) { $text = Get-WtWorkplanMasked $text }
            $match = $regex.Match($text)
            while ($match.Success) {
                if ($match.Length -and -not $match.Value.Contains("`n")) { & $add $row $match.Index $match.Length $match }
                if ($watch.ElapsedMilliseconds -ge $Milliseconds) { throw [Text.RegularExpressions.RegexMatchTimeoutException]::new($text, $Query, $regex.MatchTimeout) }
                $match = $match.NextMatch()
            }
            if ($watch.ElapsedMilliseconds -ge $Milliseconds) { throw [Text.RegularExpressions.RegexMatchTimeoutException]::new($text, $Query, $regex.MatchTimeout) }
            continue
        }
        $at = $text.IndexOf($Query, $comparison)
        if ($at -lt 0) { continue }
        if (!$row.Plain -and $text.Contains('{')) { $text = Get-WtWorkplanMasked $text; $at = $text.IndexOf($Query, $comparison) }
        while ($at -ge 0) {
            & $add $row $at $Query.Length $null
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


function Test-WtWorkplanInsert([string]$Line, [int]$Start, [int]$Length, [string]$Insert) {
    $next = $Line.Remove($Start, $Length).Insert($Start, $Insert)
    $before = Get-WtWorkplanTokenSign $Line.Substring(0,$Start)
    $after = Get-WtWorkplanTokenSign $Line.Substring($Start + $Length)
    (Get-WtWorkplanTokenSign $next) -ceq ($before + (Get-WtWorkplanTokenSign $Insert) + $after)
}

function Set-WtWorkplanChanges($Plan, [object[]]$Changes, [switch]$Convert) {
    $result = [pscustomobject]@{ Plan=$Plan; Keys=@(); Changed=0; Skipped=0 }
    if (!$Changes.Count) { return $result }
    $copy = Copy-WtItem $Plan
    $cells = @{}
    foreach ($cell in Get-WtWorkplanCells $copy) { $cells[$cell.Key] = $cell }
    foreach ($group in ($Changes | Group-Object -CaseSensitive { $_.Hit.Key })) {
        $cell = $cells[$group.Name]
        if (!$cell) { $result.Skipped += $group.Count; continue }
        $field = $cell.Field
        $node = $cell.Node
        $isBody = $field -ceq 'lines'
        $parts = if ($isBody) { , @($node.lines | ForEach-Object text) } else { , ([string]$node.$field).Split("`n") }
        $count = 0
        foreach ($block in ($group.Group | Group-Object { $_.Hit.Line })) {
            $index = [int]$block.Name
            if ($index -lt 0 -or $index -ge $parts.Count) { $result.Skipped += $block.Count; continue }
            $old = $parts[$index]
            $line = $old
            $limit = $old.Length
            foreach ($change in ($block.Group | Sort-Object { $_.Hit.Start } -Descending)) {
                $hit = $change.Hit
                if ($hit.Text -cne $old -or $hit.Start -lt 0 -or $hit.Length -lt 1 -or $hit.Start + $hit.Length -gt $limit) {
                    $result.Skipped++; continue
                }
                $insert = $change.Insert
                $next = $line.Remove($hit.Start,$hit.Length).Insert($hit.Start,$insert)
                if ($next -ceq $line) { continue }
                if ($Convert) {
                    if (!(Test-WtWorkplanInsert $line $hit.Start $hit.Length $insert)) { $result.Skipped++; continue }
                } elseif (!$cell.Plain -and (Get-WtWorkplanTokenSign $next) -cne (Get-WtWorkplanTokenSign $line)) {
                    $result.Skipped++; continue
                }
                $line = $next
                $limit = $hit.Start
                $count++
            }
            if ($old -cne $line) {
                $parts[$index] = $line
                if ($isBody) {
                    $node.lines[$index].text = $line
                    if ($Convert) { Remove-WtWorkplanRedundantCommand $node.lines[$index] }
                }
            }
        }
        if (!$count) { continue }
        if (!$isBody) {
            $value = $parts -join "`n"
            if ($script:choices.ContainsKey($field) -and $value -cnotin $script:choices[$field]) { $result.Skipped += $count; continue }
            $node.$field = $value
        }
        $result.Keys += $cell.Key
        $result.Changed += $count
    }
    if ($result.Changed) {
        Reset-WtWorkplanDowntime $copy
        $result.Plan = $copy
    }
    $result
}

function Set-WtWorkplanText($Plan, [object[]]$Hits, [AllowEmptyString()][string]$Text, [switch]$RegexMode) {
    $changes = @(foreach ($hit in $Hits) {
        $insert = if ($RegexMode) { $hit.Match.Result($Text) } else { $Text }
        @{ Hit=$hit; Insert=($insert -replace '\r\n?|\n',' ') }
    })
    Set-WtWorkplanChanges $Plan $changes
}

Export-ModuleMember -Function New-WtWorkplan, Copy-WtWorkplan, Get-WtWorkplanStore, Save-WtWorkplan, Remove-WtWorkplan, Restore-WtWorkplan,
    Get-WtWorkplanGroup, Get-WtWorkplanNumbers, Add-WtWorkplanStep, Move-WtWorkplanStep, Remove-WtWorkplanStep,
    Split-WtWorkplanText, Test-WtWorkplanCommand, ConvertTo-WtWorkplanEdit, ConvertFrom-WtWorkplanEdit, Find-WtWorkplanEditTokens,
    ConvertTo-WtWorkplanEditOffset, Get-WtWorkplanEditMoves, Move-WtWorkplanEditObjects, ConvertFrom-WtWorkplanDateInput, Test-WtWorkplanDateWhole, Merge-WtWorkplan, Find-WtWorkplanIssues,
    Get-WtWorkplanChecks, Get-WtWorkplanCounts, Get-WtWorkplanReferences,
    Set-WtWorkplanAllowed, Test-WtWorkplanConvert, Convert-WtWorkplanIssue, Get-WtWorkplanFindKeys, Find-WtWorkplanText, Set-WtWorkplanText,
    Get-WtWorkplanScheduleInfo, ConvertFrom-WtWorkplanTimeInput, Resolve-WtWorkplanStepTime,
    Add-WtWorkplanRow, Remove-WtWorkplanRow, Set-WtWorkplanRow, Get-WtWorkplanTestPresets, Add-WtWorkplanTestPresets
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanData.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanDocx.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanDocx' -ScriptBlock {
<#
.SYNOPSIS
    작업계획서를 docx(Word 문서)의 바이트로 만든다. 화면, 파일, 설정, 시계를 보지 않는다.

.DESCRIPTION
    Word를 켜지 않고 .NET의 zip과 XML 글만 쓴다(업무 PC에서는 Word 자동화가 안 된다). 파일로 쓰는 것은 코어 Storage의 Start-WtOutputFile이다.
    - 같은 계획서면 같은 바이트다: zip의 시각을 고정하고 문서 속성에 시각을 넣지 않는다.
    - 문서 속성의 만든 이는 WorkTool이다. 컴퓨터 이름, 계정 이름, 경로는 넣지 않는다.
    - 글은 WorkplanData의 Split-WtWorkplanText가 나눈 조각 그대로다(화면과 같은 번호, 날짜). 빈칸, 현장 빈칸은 굵게, 명령 줄은 Consolas.
    - XML에 못 쓰는 글자는 뺀다(제어 문자). 짝 없는 서로게이트는 U+FFFD로 바꾼다.
    크기의 단위: 폭, 여백, 간격은 1/20pt, 글자 크기(sz)는 1/2pt, 선(sz)은 1/8pt. 값은 설계 「docx 서식」에 있다.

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

function New-WtDocxRuns($Context, [string]$Text, [bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono, [bool]$Plain, [string]$StepStyle = 'Number') {
    if (-not $Text.Length) { return '' }
    if ($Plain -or ($Text.IndexOf('{') -lt 0 -and $Text.IndexOf('[') -lt 0)) { return New-WtDocxRun $Text $Bold $Size $Color $Mono }   # 자리표, 빈칸이 없는 줄이 대부분이다
    $out = [Text.StringBuilder]::new()
    foreach ($piece in (Split-WtWorkplanText $Text ($Context.Plan ?? $Context) $Context.Numbers -StepStyle $StepStyle)) {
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

function New-WtDocxLines($Context, [string]$Text, [string]$Align, [int]$Size, [bool]$Bold, [bool]$Plain, [string]$StepStyle = 'Number') {
    $out = [Text.StringBuilder]::new()
    foreach ($line in (Split-WtDocxLines $Text)) { [void]$out.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $line $Bold $Size '' $false $Plain $StepStyle) $Align $false)) }
    $out.ToString()
}

function New-WtDocxGap([int]$Height) {
    "<w:p><w:pPr><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"$Height`" w:lineRule=`"exact`"/><w:rPr><w:sz w:val=`"2`"/><w:szCs w:val=`"2`"/></w:rPr></w:pPr></w:p>"
}

function New-WtDocxHeading([string]$Text) {
    "<w:p><w:pPr><w:pStyle w:val=`"Heading1`"/></w:pPr>$(New-WtDocxRun $Text $false 0 '' $false)</w:p>"
}

# ---- 표
function New-WtDocxCell([int]$Width, [string]$Content, [string]$Fill, [string]$Merge, [int]$ColSpan=1, [string]$VAlign='center') {
    if (!$VAlign) { $VAlign = 'center' }
    if ($VAlign -cnotin 'center','top','bottom' -or $Merge -cnotin '','restart','continue') { throw '표의 세로 맞춤이나 병합 값을 확인하세요.' }
    if ($Fill -and $Fill -notmatch '^[a-f0-9]{6}$') { throw '칸의 바탕색을 확인하세요.' }
    $props = "<w:tcW w:w=`"$Width`" w:type=`"dxa`"/>"
    if ($ColSpan -gt 1) { $props += "<w:gridSpan w:val=`"$ColSpan`"/>" }
    if ($Merge) { $props += "<w:vMerge w:val=`"$Merge`"/>" }
    if ($Fill) { $props += "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$Fill`"/>" }
    if (!$Content) { $Content = '<w:p/>' }
    "<w:tc><w:tcPr>$props<w:vAlign w:val=`"$VAlign`"/></w:tcPr>$Content</w:tc>"
}

function New-WtDocxLabel([int]$Width, [string]$Text, [string]$Fill, [int]$ColSpan=1, [string]$RowMerge='') {
    New-WtDocxCell $Width (New-WtDocxLines $null $Text 'center' 18 $true $true) $Fill $RowMerge $ColSpan
}

function New-WtDocxRow([string]$Cells, [int]$Height, [bool]$Head, [bool]$CantSplit) {
    $props = $(if ($Head -or $CantSplit) { '<w:cantSplit/>' }) + $(if ($Height) { "<w:trHeight w:val=`"$Height`" w:hRule=`"atLeast`"/>" }) + $(if ($Head) { '<w:tblHeader/>' })
    "<w:tr>$(if ($props) { "<w:trPr>$props</w:trPr>" })$Cells</w:tr>"
}

function New-WtDocxTable([int[]]$Widths, [string]$Rows, [string]$BorderOuter, [string]$BorderInner) {
    if (!$BorderOuter) { $BorderOuter = '666666' }
    if (!$BorderInner) { $BorderInner = 'A6A6A6' }
    if ($BorderOuter -notmatch '^[a-f0-9]{6}$' -or $BorderInner -notmatch '^[a-f0-9]{6}$') { throw '표의 선 색을 확인하세요.' }
    $xml = [xml]"<w:tbl $($script:docxNs)>$Rows</w:tbl>"
    $ns = [Xml.XmlNamespaceManager]::new($xml.NameTable)
    $ns.AddNamespace('w', $xml.DocumentElement.NamespaceURI)
    $index = 0
    foreach ($row in $xml.DocumentElement.SelectNodes('w:tr',$ns)) {
        $index++
        $sum = 0
        foreach ($cell in $row.SelectNodes('w:tc',$ns)) {
            $span = $cell.SelectSingleNode('w:tcPr/w:gridSpan/@w:val',$ns)
            $sum += if ($span) { [int]$span.Value } else { 1 }
        }
        if ($sum -ne $Widths.Count) { throw "표 $($index)행의 열 수가 다릅니다. gridSpan 합 $sum, 기준 $($Widths.Count)." }
    }
    $total = 0; foreach ($width in $Widths) { $total += $width }
    $borders = (@('top', 'left', 'bottom', 'right') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"6`" w:space=`"0`" w:color=`"$BorderOuter`"/>" }) -join ''
    $borders += (@('insideH', 'insideV') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"4`" w:space=`"0`" w:color=`"$BorderInner`"/>" }) -join ''
    $grid = (@($Widths | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" })) -join ''
    "<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/><w:jc w:val=`"center`"/><w:tblBorders>$borders</w:tblBorders><w:tblLayout w:type=`"fixed`"/>" +
    '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    "<w:tblGrid>$grid</w:tblGrid>$Rows</w:tbl>"
}

function New-WtDocxPairs($Context, [object[]]$Rows, [string]$Fill) {
    $out = [Text.StringBuilder]::new()
    foreach ($row in $Rows) {
        $caption = Get-WtDocxTerm $Context.Terms $row[0] $row[0]
        $label = if ($Fill) { New-WtDocxLabel 1304 $caption $Fill } else { New-WtDocxCell 1304 (New-WtDocxLines $null $caption 'center' 0 $false $true) '' '' }
        [void]$out.Append((New-WtDocxRow ($label + (New-WtDocxCell 8787 $row[1] '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 8787) $out.ToString()
}

# ---- 문서
function New-WtDocxTitle($Context) {
    $head = (New-WtDocxCell 6009 (New-WtDocxParagraph (New-WtDocxRun (Get-WtDocxTerm $Context.Terms '작업계획서' '작업계획서') $true 38 '' $false) '' $false) '' 'restart') + (New-WtDocxLabel 2041 (Get-WtDocxTerm $Context.Terms '담당자' '담당자') 'EEEEEE') + (New-WtDocxLabel 2041 (Get-WtDocxTerm $Context.Terms 'PM' 'PM') 'EEEEEE')
    $sign = (New-WtDocxCell 6009 '<w:p/>' '' 'continue') + (New-WtDocxCell 2041 '<w:p/>' '' '') + (New-WtDocxCell 2041 '<w:p/>' '' '')
    New-WtDocxTable @(6009, 2041, 2041) ((New-WtDocxRow $head 0 $false) + (New-WtDocxRow $sign 454 $false))
}

function New-WtDocxInfo($Context) {
    $f = $Context.Plan.fields
    $s = $Context.Plan.schedule
    $info = Get-WtWorkplanScheduleInfo $Context.Plan
    $dates = @($info.StartDate, $info.EffectiveEndDate | Where-Object { $_ } | Select-Object -Unique)
    $day = @(foreach ($date in $dates) { "$(ConvertTo-WtDateText $date) ($('일월화수목금토'[[int]$date.DayOfWeek]))" }) -join ' ~ '
    $time = if ($s.startTime -and $s.endTime) { "$($s.startTime) ~ $($s.endTime)" }
        elseif ($s.startTime) { "$($s.startTime) 시작" } elseif ($s.endTime) { "$($s.endTime) 종료" } else { '' }
    $owners = [Collections.Generic.List[string]]::new()
    $vendors = [Collections.Generic.List[string]]::new()
    foreach ($person in $Context.Plan.people) {
        if ([string]::IsNullOrWhiteSpace($person.name)) { continue }
        $role = ([string]$person.role).Trim()
        if ($role -ceq '협력업체') { $vendors.Add($person.name) }
        elseif (!$role -or $role -ceq '내부 담당') { $owners.Add($person.name) }
        else { $owners.Add("($role) $($person.name)") }
    }
    $out = [Text.StringBuilder]::new()
    foreach ($row in @('작업 제목', [string]$Context.Plan.title, $true, '작성자', [string]$f.author), @('작업 일자', $day, $true, '작업 담당', ($owners -join "`n")),
        @('작업 시간', $time, $false, '협력업체', ($vendors -join "`n")), @('대상 장비', [string]$f.target, $false, '요청 부서', [string]$f.dept)) {
        [void]$out.Append((New-WtDocxRow ((New-WtDocxLabel 1304 (Get-WtDocxTerm $Context.Terms $row[0] $row[0]) 'EEEEEE') + (New-WtDocxCell 4762 (New-WtDocxLines $Context $row[1] '' 0 $false $row[2]) '' '') +
                    (New-WtDocxLabel 1304 (Get-WtDocxTerm $Context.Terms $row[3] $row[3]) 'EEEEEE') + (New-WtDocxCell 2721 (New-WtDocxLines $Context $row[4] '' 0 $false $false) '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 4762, 1304, 2721) $out.ToString()
}

function New-WtDocxKind($Context) {
    $f = $Context.Plan.fields
    $out = [Text.StringBuilder]::new()
    foreach ($kind in '정기', '긴급', '기타') {
        $kindLabel = Get-WtDocxTerm $Context.Terms $kind $kind
        $on = [string]$f.kind -ceq $kind
        [void]$out.Append((New-WtDocxRun "$(if ($on) { '■' } else { '□' }) $kindLabel" $false 0 '' $false))
        if ($kind -cne '기타') { [void]$out.Append((New-WtDocxRun '  ' $false 0 '' $false)) }
        elseif ($on -and [string]$f.kindText) { [void]$out.Append((New-WtDocxRun ': ' $false 0 '' $false)).Append((New-WtDocxRuns $Context ([string]$f.kindText) $false 0 '' $false $false)) }
    }
    foreach ($pair in @(((Get-WtDocxTerm $Context.Terms '작업 번호' '작업 번호') + ': '), [string]$f.number), @(((Get-WtDocxTerm $Context.Terms '계획' '계획') + ' '), [string]$f.version)) {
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
    New-WtDocxRow ((New-WtDocxCell $widths[0] (New-WtDocxLines $Context "$Number`n$((Get-WtDocxTerm $Context.Terms $Step.phase $Step.phase))" 'center' 0 $false $true) 'F2F2F2' '') +
        (New-WtDocxCell $widths[1] (New-WtDocxLines $Context ([string]$Step.time) 'center' 0 $false $false) '' '') +
        (New-WtDocxCell $widths[2] $detail.ToString() '' '') +
        (New-WtDocxCell $widths[3] (New-WtDocxLines $Context ([string]$Step.who) 'center' 0 $false $true) '' '')) 0 $false
}

function New-WtDocxFront($Context) {
    $f = $Context.Plan.fields
    $reason = @($f.summary, $f.purpose | Where-Object { ![string]::IsNullOrWhiteSpace($_) }) -join "`n"
    $impact = @(foreach ($row in $Context.Plan.impacts) {
        $parts = @($row.system, $row.detail | Where-Object { ![string]::IsNullOrWhiteSpace($_) })
        if ($parts.Count) { $parts -join ': ' }
    }) -join "`n"
    (New-WtDocxTitle $Context) + (New-WtDocxGap 80) + (New-WtDocxInfo $Context) + (New-WtDocxGap 80) +
    (New-WtDocxPairs $Context @(@('작업 구분', (New-WtDocxKind $Context)), @('작업 이유', (New-WtDocxLines $Context $reason '' 0 $false $false)), @('서비스 영향', (New-WtDocxLines $Context $impact '' 0 $false $false))) '') + (New-WtDocxGap 80) +
    (New-WtDocxPairs $Context @(, @('사전 준비', (New-WtDocxLines $Context ([string]$f.prepare) '' 0 $false $false))) 'EEEEEE') + (New-WtDocxGap 120) + (New-WtDocxHeading (Get-WtDocxTerm $Context.Terms '작업 계획' '작업 계획'))
}

function New-WtDocxBack($Context) {
    $f = $Context.Plan.fields
    $rows = foreach ($pair in @('판단 기준', 'criteria'), @('결정 시한', 'deadline'), @('복구 절차', 'risk'), @('협조 및 통보', 'notify')) { , @($pair[0], (New-WtDocxLines $Context ([string]$f.($pair[1])) '' 0 $false $false)) }
    (New-WtDocxGap 120) + (New-WtDocxHeading (Get-WtDocxTerm $Context.Terms '중단 및 원복 계획' '중단 및 원복 계획')) + (New-WtDocxPairs $Context $rows 'EEEEEE') + (New-WtDocxGap 20)
}

function New-WtDocxParts([string]$Body, [string]$HeaderText, [int]$PageWidth, [int]$PageHeight, $Margins) {
    $margin = @{ top=850; right=907; bottom=850; left=907; header=397; footer=397; gutter=0 }
    foreach ($key in @($margin.Keys)) {
        if ($null -ne $Margins.$key) { $margin[$key] = [int]$Margins.$key }
    }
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
        'word/document.xml' = "<w:document $($script:docxNs) xmlns:r=`"$rel`"><w:body>$Body<w:sectPr><w:headerReference w:type=`"default`" r:id=`"rId3`"/><w:footerReference w:type=`"default`" r:id=`"rId4`"/><w:pgSz w:w=`"$PageWidth`" w:h=`"$PageHeight`"/><w:pgMar w:top=`"$($margin.top)`" w:right=`"$($margin.right)`" w:bottom=`"$($margin.bottom)`" w:left=`"$($margin.left)`" w:header=`"$($margin.header)`" w:footer=`"$($margin.footer)`" w:gutter=`"$($margin.gutter)`"/></w:sectPr></w:body></w:document>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/header`" Target=`"header1.xml`"/><Relationship Id=`"rId4`" Type=`"$rel/footer`" Target=`"footer1.xml`"/></Relationships>"
        'word/styles.xml' = "<w:styles $($script:docxNs)><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"$font`" w:hAnsi=`"$font`" w:eastAsia=`"$font`" w:cs=`"$font`"/><w:color w:val=`"000000`"/><w:sz w:val=`"19`"/><w:szCs w:val=`"19`"/><w:lang w:val=`"en-US`" w:eastAsia=`"ko-KR`" w:bidi=`"ar-SA`"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:autoSpaceDE w:val=`"0`"/><w:autoSpaceDN w:val=`"0`"/><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"240`" w:lineRule=`"auto`"/></w:pPr></w:pPrDefault></w:docDefaults>" +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
        '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="40"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style></w:styles>'
        'word/settings.xml' = "<w:settings $($script:docxNs)><w:defaultTabStop w:val=`"800`"/><w:characterSpacingControl w:val=`"doNotCompress`"/><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat><w:themeFontLang w:val=`"en-US`" w:eastAsia=`"ko-KR`"/></w:settings>"
        'word/header1.xml' = "<w:hdr $($script:docxNs)>$(New-WtDocxParagraph (& $small $HeaderText) 'left' $false)</w:hdr>"
        'word/footer1.xml' = "<w:ftr $($script:docxNs)>$(New-WtDocxParagraph ((& $field 'PAGE') + (& $small ' / ') + (& $field 'NUMPAGES')) 'right' $false)</w:ftr>"
        'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>WorkTool</dc:creator><cp:lastModifiedBy>WorkTool</cp:lastModifiedBy></cp:coreProperties>'
        'docProps/app.xml' = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>WorkTool</Application></Properties>'
    }
}

function New-WtWorkplanDocxBuild([Parameter(Mandatory)]$Plan, $Terms=@{}) {
    @{ Context = @{ Terms = $Terms; Plan = $Plan; Numbers = (Get-WtWorkplanNumbers $Plan) }; Out = [Text.StringBuilder]::new(); Front = $false; Next = 0 }
}
function Step-WtWorkplanDocxBuild($Build, [int]$Milliseconds) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $steps = $Build.Context.Plan.steps
    if (-not $Build.Front) { $Build.Front = $true; [void]$Build.Out.Append((New-WtDocxFront $Build.Context)) }
    $rows = if ($Build.Rows) { $Build.Rows } else { $Build.Rows = [Text.StringBuilder]::new(); $Build.Rows }
    $initial = $Build.Next
    while ($Build.Next -lt $steps.Count) {
        if ($Build.Next -gt $initial -and $watch.ElapsedMilliseconds -ge $Milliseconds) { return $true }
        [void]$rows.Append((New-WtDocxStep $Build.Context $steps[$Build.Next] ($Build.Next + 1)))
        $Build.Next++
    }
    $false
}
function Complete-WtWorkplanDocxBuild($Build) {
    while (Step-WtWorkplanDocxBuild $Build 1000) { }
    $Context = $Build.Context
    $widths = $script:docxStepWidths
    $head = New-WtDocxRow ((New-WtDocxLabel $widths[0] (Get-WtDocxTerm $Context.Terms '단계' '단계') 'E8E8E8') + (New-WtDocxLabel $widths[1] (Get-WtDocxTerm $Context.Terms '예정 구간, 소요' "예정 구간`n소요") 'E8E8E8') + (New-WtDocxLabel $widths[2] (Get-WtDocxTerm $Context.Terms '상세 작업 내용 및 정상 확인' '상세 작업 내용 및 정상 확인') 'E8E8E8') + (New-WtDocxLabel $widths[3] (Get-WtDocxTerm $Context.Terms '담당' '담당') 'E8E8E8')) 0 $true
    [void]$Build.Out.Append((New-WtDocxTable $widths ($head + $Build.Rows.ToString()))).Append((New-WtDocxBack $Build.Context))
    New-WtDocxPackage $Build.Out.ToString() (Get-WtDocxTerm $Context.Terms '작업계획서' '작업계획서') 11906 16838 @{}
}

function New-WtDocxPackage([string]$BodyXml, [string]$HeaderText, [int]$PageWidth=11906, [int]$PageHeight=16838, $Margins) {
    $memory = [IO.MemoryStream]::new()
    try {
        $archive = [IO.Compression.ZipArchive]::new($memory, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($part in (New-WtDocxParts $BodyXml $HeaderText $PageWidth $PageHeight $Margins).GetEnumerator()) {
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

function ConvertTo-WtWorkplanDocx([Parameter(Mandatory)]$Plan, $Terms=@{}) { Complete-WtWorkplanDocxBuild (New-WtWorkplanDocxBuild $Plan $Terms) }

function New-WtDocxBlock([string]$Runs, [string]$Align, [int]$SpaceBefore, [int]$SpaceAfter, [int]$Line, [int]$IndentLeft, [int]$Hanging) {
    if ($Align -cnotin '','left','center','right','both') { throw '문단 맞춤 값을 확인하세요.' }
    $spacing = "w:before=`"$SpaceBefore`" w:after=`"$SpaceAfter`""
    if ($Line) { $spacing += " w:line=`"$Line`" w:lineRule=`"auto`"" }
    $indent = if ($IndentLeft -or $Hanging) { "<w:ind w:left=`"$IndentLeft`" w:hanging=`"$Hanging`"/>" }
    $alignXml = if ($Align) { "<w:jc w:val=`"$Align`"/>" }
    "<w:p><w:pPr><w:spacing $spacing/>$indent$alignXml</w:pPr>$Runs</w:p>"
}

function New-WtDocxBullets($Context, $Items, [string]$Prefix='-', [int]$IndentLeft=360, [string]$StepStyle='Number') {
    $out = [Text.StringBuilder]::new()
    $index = 0
    foreach ($item in $Items) {
        foreach ($line in Split-WtDocxLines $item) {
            if (!$line.Trim()) { continue }
            $index++
            $mark = if ($Prefix.Trim() -in '1)','number','{0})') { "$index)" } else { $Prefix.TrimEnd() }
            $runs = (New-WtDocxRun "$mark " $false 0 '' $false) + (New-WtDocxRuns $Context $line $false 0 '' $false $false $StepStyle)
            [void]$out.Append((New-WtDocxBlock $runs '' 0 20 252 $IndentLeft 240))
        }
    }
    $out.ToString()
}

function Get-WtDocxTerm($Terms, [string]$Key, [string]$Default) {
    $value = Get-WtField $Terms $Key
    if ($value -is [string]) { $value } else { $Default }
}

function New-WtWorkplanDocxHelper {
    $helper = [pscustomobject]@{}
    $methods = @{
        Escape = { ConvertTo-WtDocxText @args }
        Run = { New-WtDocxRun @args }
        Runs = { New-WtDocxRuns @args }
        Paragraph = { New-WtDocxBlock @args }
        Lines = { New-WtDocxLines @args }
        Bullets = { New-WtDocxBullets @args }
        Gap = { New-WtDocxGap @args }
        Heading = { New-WtDocxHeading @args }
        Cell = {
            param($Width,$Content,$Fill,$ColSpan=1,$RowMerge='',$VAlign='center')
            New-WtDocxCell $Width ($Content -join '') $Fill $RowMerge $ColSpan $VAlign
        }
        Label = { New-WtDocxLabel @args }
        Row = {
            param($Cells,$Height,$Head,$CantSplit)
            New-WtDocxRow ($Cells -join '') $Height ([bool]$Head) ([bool]$CantSplit)
        }
        Table = {
            param($Widths,$Rows,$BorderOuter,$BorderInner)
            New-WtDocxTable $Widths ($Rows -join '') $BorderOuter $BorderInner
        }
        Term = { Get-WtDocxTerm @args }
        BuildDocx = { New-WtDocxPackage @args }
    }
    foreach ($item in $methods.GetEnumerator()) {
        $helper | Add-Member -MemberType ScriptMethod -Name $item.Key -Value $item.Value
    }
    $helper
}

Export-ModuleMember -Function ConvertTo-WtWorkplanDocx, New-WtWorkplanDocxBuild, Step-WtWorkplanDocxBuild, Complete-WtWorkplanDocxBuild, New-WtWorkplanDocxHelper
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanDocx.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanDocxTemplate.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanDocxTemplate' -ScriptBlock {
<#
.SYNOPSIS
    Word 양식의 자리표를 채운 새 docx 바이트를 만든다. 원본은 읽기만 한다.
.DESCRIPTION
    WorkplanData의 계획서 자리표를 먼저 해석한다. 양식에서는 {{title}} 같은 값,
    {{purposeLines}} 문단, {{people.name}} 표 행과 셀 안의 {{#pre}} 구간을 쓴다.
    XML로 구조를 판별하고 원문 구간을 복제해 서식과 나머지 부분의 바이트를 보존한다.
.EXAMPLE
    $bytes = ConvertTo-WtWorkplanTemplateDocx -TemplatePath $path -Plan $plan
#>
#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$script:tplTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
$script:tplWord = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'
$script:tplParts = [regex]::new('\A(?:word/(?:document|header[^/]*|footer[^/]*)|docProps/core)\.xml\z')
$script:tplToken = [regex]::new('\{\{([^{}\r\n]+)\}\}')
$script:tplControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:tplSurrogate = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:tplReader = [Xml.XmlReaderSettings]::new()
$script:tplReader.DtdProcessing = 'Prohibit'
$script:tplReader.XmlResolver = $null

function Test-WtWorkplanDocxTemplate([string]$Path) {
    $reason = '일반 docx 파일을 선택하세요.'
    try {
        if ([IO.Path]::GetExtension($Path) -ine '.docx') { throw $reason }
        $reason = '양식 파일을 읽을 수 없습니다. 파일과 읽기 권한을 확인하세요.'
        $stream = [IO.File]::OpenRead($Path)
        try {
            $reason = '일반 ZIP 문서가 아닙니다. DRM, 암호 설정 또는 파일 손상을 확인하세요.'
            $zip = [IO.Compression.ZipArchive]::new($stream, 'Read', $true)
            try {
                if (!$zip.GetEntry('word/document.xml')) { $reason = 'word/document.xml이 없는 docx 파일입니다.'; throw $reason }
                foreach ($entry in $zip.Entries) {
                    if ($entry.IsEncrypted) { $reason = '암호화된 docx 양식은 사용할 수 없습니다.'; throw $reason }
                    if (!$script:tplParts.IsMatch($entry.FullName)) { continue }
                    $reason = 'docx 내부 XML이 손상되었거나 지원하지 않는 형식입니다.'
                    $part = $entry.Open()
                    try {
                        $reader = [Xml.XmlReader]::Create($part, $script:tplReader)
                        try {
                            [void]$reader.MoveToContent()
                            if ($entry.FullName -ceq 'word/document.xml' -and
                                ($reader.LocalName -cne 'document' -or $reader.NamespaceURI -cnotin $script:tplWord)) { throw $reason }
                            while ($reader.Read()) { }
                        } finally { $reader.Dispose() }
                    } finally { $part.Dispose() }
                }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }
        [pscustomobject]@{ Ok=$true; Error='' }
    } catch {
        [pscustomobject]@{ Ok=$false; Error=$reason }
    }
}

function Get-WtTemplateValue($Context, [string]$Text) {
    if ($Text.Contains('{')) {
        $parts = Split-WtWorkplanText $Text $Context.Plan $Context.Numbers -StepStyle Title
        $Text = $parts.Text -join ''
    }
    $script:tplSurrogate.Replace($script:tplControl.Replace($Text, ''), [string][char]0xFFFD)
}

function Get-WtTemplateTerm($Context, [string]$Key, [string]$Default) {
    $value = Get-WtField $Context.Terms $Key
    if ($value -isnot [string]) { $value = $Default }
    Get-WtTemplateValue $Context $value
}

function Set-WtTemplateDates($Plan, $Values) {
    $info = Get-WtWorkplanScheduleInfo $Plan
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $created = ConvertFrom-WtStamp $Plan.created
    if (!$created) { $created = ConvertFrom-WtDateText $Plan.created }
    if (!$created) { $created = [datetime]::Today }
    $Values.today = $Values.createdDate = $created.ToString('yyyy-MM-dd', $culture)
    $Values.todayDot = $created.ToString('yyyy.MM.dd', $culture)
    $dates = @{ startDate=$info.StartDate; endDate=$info.EffectiveEndDate; preDate=$info.PreDate }
    $range = foreach ($key in 'startDate','endDate','preDate') {
        $date = $dates[$key]
        $Values[$key] = $Values[$key + 'Dot'] = ''
        if (!$date) { continue }
        $Values[$key] = $date.ToString('yyyy-MM-dd', $culture)
        $Values[$key + 'Dot'] = $date.ToString('yyyy.MM.dd', $culture)
        $day = "$($Values[$key + 'Dot'])($('일월화수목금토'[[int]$date.DayOfWeek]))"
        if ($key -eq 'preDate') { $Values.preDateWeekday = $day }
        elseif ($key -eq 'startDate' -or $date -ne $info.StartDate) { $day }
    }
    $Values.workDateRangeWeekday = $range -join ' ~ '
    $times = @(
        if ($info.StartDateTime) { $info.StartDateTime.ToString('yyyy-MM-dd HH:mm', $culture) }
        elseif ($info.StartDate) { $Values.startDate }
        if ($info.EndDateTime) { $info.EndDateTime.ToString('yyyy-MM-dd HH:mm', $culture) }
    )
    $Values.scheduleDash = $times -join ' ~ '
    $Values.schedule = $Values.scheduleDash.Replace('-', '.')
}

function New-WtTemplateData($Plan, $Terms) {
    $ctx = @{ Plan=$Plan; Terms=$Terms; Numbers=(Get-WtWorkplanNumbers $Plan) }
    $values = @{ title=(Get-WtTemplateValue $ctx $Plan.title); preDateWeekday=''; '#pre'=''; '/pre'='' }
    Set-WtTemplateDates $Plan $values
    $fields = $Plan.fields
    foreach ($key in 'number','version','author','reviewer','env','target','summary','dept','prepare','criteria','deadline','notify') {
        $values[$key] = Get-WtTemplateValue $ctx $fields.$key
    }
    $values.versionNumber = $values.version -replace '^[vV]', ''
    $suffix = Get-WtTemplateTerm $ctx 'reviewerSuffix' ''
    if ($values.reviewer.Trim() -and $suffix) { $values.reviewer += " $suffix" }
    $values.status = Get-WtTemplateTerm $ctx $fields.status $fields.status
    foreach ($key in 'backup','requestNo','contacts','downtime','location') {
        $values[$key] = Get-WtTemplateValue $ctx $Plan.extra.$key
        if ($key -in 'downtime','location') {
            $more = Get-WtTemplateValue $ctx $Plan.extra.($key + 'Text')
            if ($more.Trim()) { $values[$key] = ($values[$key] + ' ' + $more).Trim() }
        }
    }

    $rows = @{}
    $rows.people = @(foreach ($person in $Plan.people) {
        $name = (Get-WtTemplateValue $ctx $person.name).Trim()
        if (!$name) { continue }
        $role = ([string]$person.role).Trim()
        if ($role) { $role = Get-WtTemplateTerm $ctx $role $role }
        $line = if ($role) { "($role) $name" } else { $name }
        @{ role=$role; name=$name; line=$line }
    })
    $pairs = @{ impacts='system','detail'; tests='item','expected'; custom='key','value' }
    foreach ($group in $pairs.Keys) {
        $source = if ($group -eq 'custom') { $Plan.extra.custom } else { $Plan.$group }
        $left, $right = $pairs[$group]
        $rows[$group] = @(foreach ($item in $source) {
            $a = Get-WtTemplateValue $ctx $item.$left
            $b = Get-WtTemplateValue $ctx $item.$right
            if (!$a.Trim() -and !$b.Trim()) { continue }
            if ($group -eq 'custom') {
                $lookup = 'custom:' + ($a -replace '\s','')
                if (!$values.ContainsKey($lookup)) { $values[$lookup] = $b }
            }
            @{ $left=$a; $right=$b }
        })
    }
    $index = 0
    $rows.steps = @(foreach ($step in $Plan.steps) {
        $index++
        @{ no=[string]$index; phase=(Get-WtTemplateValue $ctx $step.phase); title=(Get-WtTemplateValue $ctx $step.title)
            time=(Get-WtTemplateValue $ctx $step.time); who=(Get-WtTemplateValue $ctx $step.who) }
    })

    $lines = @{ peopleLines=@(foreach ($person in $rows.people) { $person.line }) }
    foreach ($key in 'purpose','target','risk','externalImpact','notes') {
        $text = Get-WtTemplateValue $ctx $fields.$key
        $items = @(foreach ($piece in ($text -split '\r\n?|\n')) { if ($piece.Trim()) { $piece.Trim() } })
        if (!$items.Count -and $key -in 'externalImpact','notes') { $items = @(Get-WtTemplateTerm $ctx 'none' '없음') }
        if ($key -eq 'target') { $lines.preTargetLines = $lines.workTargetLines = $items }
        else { $lines[$key + 'Lines'] = $items }
    }
    $phases = @{ pre='사전'; work='작업'; post='사후' }
    $hasPre = [bool]$values.preDate
    foreach ($kind in $phases.Keys) {
        $steps = @($rows.steps.Where({ $_.phase -ceq $phases[$kind] }))
        if ($kind -eq 'pre' -and $steps.Count) { $hasPre = $true }
        $lines[$kind + 'TaskLines'] = @(foreach ($step in $steps) { if ($step.title.Trim()) { $step.title.Trim() } })
        if ($kind -eq 'post') { continue }
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $workers = @(foreach ($step in $steps) {
            foreach ($who in ($step.who -split '[\r\n,]+')) {
                if ($who.Trim() -and $seen.Add($who.Trim())) { $who.Trim() }
            }
        })
        if (!$workers.Count) { $workers = $lines.peopleLines }
        $lines[$kind + 'WorkerLines'] = $workers
    }
    $pairs.people = 'role','name','line'
    $pairs.steps = 'no','phase','time','title','who'
    @{ Values=$values; Lines=$lines; Rows=$rows; Columns=$pairs; HasPre=$hasPre }
}

function Get-WtTemplateSpans($Document, [string]$Source) {
    $offsets = [Collections.Generic.List[int]]::new()
    $offsets.Add(0)
    foreach ($newline in [regex]::Matches($Source, '\r\n?|\n')) { $offsets.Add($newline.Index + $newline.Length) }
    $nodes = $Document.GetElementsByTagName('*').GetEnumerator()
    $spans = @{}
    $open = @{}
    $tag = [regex]::new('(?:[^>"'']|"[^"]*"|''[^'']*'')*>')
    $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($Source), $script:tplReader)
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -eq 'Element') {
                if (!$nodes.MoveNext() -or $nodes.Current.psbase.Name -cne $reader.Name) { throw 'XML 요소 위치가 일치하지 않습니다.' }
                if ($reader.LocalName -cnotin 'p','t','tr','tc','tcPr','vMerge','creator','lastModifiedBy') { continue }
                $start = $offsets[$reader.LineNumber - 1] + $reader.LinePosition - 2
                $span = @{ Start=$start; End=0 }
                $spans[$nodes.Current] = $span
                if ($reader.IsEmptyElement) { $span.End = $start + $tag.Match($Source, $start).Length }
                else {
                    if ($reader.LocalName -cin 't','creator','lastModifiedBy') { $span.OpenTag = $tag.Match($Source, $start).Value }
                    $open[$reader.Depth] = $span
                }
            } elseif ($reader.NodeType -eq 'EndElement' -and $open.ContainsKey($reader.Depth)) {
                $pos = $offsets[$reader.LineNumber - 1] + $reader.LinePosition - 1
                $span = $open[$reader.Depth]
                $span.End = $Source.IndexOf('>', $pos) + 1
                if ($span.OpenTag) { $span.CloseTag = $Source.Substring($pos - 2, $span.End - $pos + 2) }
                $open.Remove($reader.Depth)
            }
        }
    } finally { $reader.Dispose() }
    $spans
}

function Get-WtTemplateRuns($Paragraph, $Ns) {
    $group = $null
    foreach ($run in $Paragraph.SelectNodes('.//w:r[not(ancestor::w:r)]', $Ns)) {
        if ($run.SelectSingleNode('*[not(self::w:rPr or self::w:t)]', $Ns)) {
            $group = $null
            continue
        }
        foreach ($node in $run.SelectNodes('w:t', $Ns)) {
            $text = $node.InnerText
            if (!$text.Length) { continue }
            if (!$group) {
                $group = @{ Text=[Text.StringBuilder]::new(); Nodes=[Collections.Generic.List[object]]::new() }
                $group
            }
            $group.Nodes.Add(@{ Node=$node; Start=$group.Text.Length; Text=$text })
            [void]$group.Text.Append($text)
        }
    }
}

function Get-WtTemplateOmissions($Document, $Ns, $Groups, [bool]$HasPre) {
    $omit = @{}
    foreach ($cell in $Document.SelectNodes('//w:tc[not(ancestor::w:r)]', $Ns)) {
        $paras = $cell.SelectNodes('w:p', $Ns)
        $from = -1
        for ($i = 0; $i -lt $paras.Count; $i++) {
            $para = $paras[$i]
            foreach ($group in $Groups[$para]) {
                $text = $group.Text.ToString()
                if (!$text.Contains('{{#pre}}') -and !$text.Contains('{{/pre}}')) { continue }
                if ($HasPre) {
                    if ($para.InnerText.Trim() -cin '{{#pre}}','{{/pre}}' -and
                        !$para.SelectSingleNode('.//w:r/*[not(self::w:rPr or self::w:t)]', $Ns)) { $omit[$para] = $true }
                    continue
                }
                if ($text.Contains('{{#pre}}')) { $from = $i }
                if ($from -ge 0 -and $text.Contains('{{/pre}}')) {
                    for ($j = $from; $j -le $i; $j++) { $omit[$paras[$j]] = $true }
                    $from = -1
                }
            }
        }
    }
    $omit
}

function Add-WtTemplateSlots($Block, $Groups, $Data, $Spans, $Row) {
    foreach ($group in $Groups) {
        $text = $group.Text.ToString()
        $slots = [Collections.Generic.List[object]]::new()
        $number = [regex]::Match($text, '^\s*(1)[.)]\s*\{\{postTaskLines\}\}')
        if ($number.Success) { $slots.Add(@{ Match=$number.Groups[1]; Kind='number' }) }
        foreach ($token in $script:tplToken.Matches($text)) {
            $key = $token.Groups[1].Value
            if ($key.StartsWith('custom:', [StringComparison]::Ordinal)) { $key = $key -replace '\s','' }
            if ($Data.Values.ContainsKey($key) -or $key.StartsWith('custom:', [StringComparison]::Ordinal)) {
                $slots.Add(@{ Match=$token; Kind='value'; Text=[string]$Data.Values[$key] })
            } elseif ($Data.Lines.ContainsKey($key)) {
                $items = $Data.Lines[$key]
                $Block.Copies = [Math]::Max($Block.Copies, $items.Count)
                $slots.Add(@{ Match=$token; Kind='line'; Items=$items })
            } elseif ($Row -and $key.Contains('.')) {
                $table, $field = $key.Split('.', 2)
                if ($field -notin $Data.Columns[$table]) { continue }
                $items = $Data.Rows[$table]
                $Row.Copies = [Math]::Max($Row.Copies, $items.Count)
                $slots.Add(@{ Match=$token; Kind='row'; Items=$items; Field=$field })
            }
        }

        $at = 0
        foreach ($segment in $group.Nodes) {
            if ($at -ge $slots.Count) { break }
            $end = $segment.Start + $segment.Text.Length
            $edits = [Collections.Generic.List[object]]::new()
            while ($at -lt $slots.Count -and $slots[$at].Match.Index -lt $end) {
                $slot = $slots[$at]
                $start = $slot.Match.Index - $segment.Start
                $stop = $start + $slot.Match.Length
                $edits.Add(@{ Start=[Math]::Max(0, $start); End=[Math]::Min($segment.Text.Length, $stop)
                    Slot=if ($start -ge 0) { $slot } })
                if ($stop -gt $segment.Text.Length) { break }
                $at++
            }
            if ($edits.Count) {
                $part = $Spans[$segment.Node]
                $part.Node = $segment.Node
                $part.Edits = $edits
                $Block.Children.Add($part)
            }
        }
    }
}

function New-WtTemplateEmptyTag($Parent, [string]$Tag) {
    if ($Parent.Prefix) { "<$($Parent.Prefix):$Tag/>" } else { "<$Tag/>" }
}

function ConvertTo-WtTemplateTextXml($Part, [int]$RowIndex, [int]$LineIndex) {
    $original = $Part.Node.InnerText
    $out = [Text.StringBuilder]::new()
    $pos = 0
    foreach ($edit in $Part.Edits) {
        [void]$out.Append($original, $pos, ($edit.Start - $pos))
        $slot = $edit.Slot
        switch ($slot.Kind) {
            'value'  { [void]$out.Append($slot.Text) }
            'number' { [void]$out.Append($LineIndex + 1) }
            'line'   { [void]$out.Append([string]$slot.Items[$LineIndex]) }
            'row'    { [void]$out.Append([string]$slot.Items[$RowIndex].($slot.Field)) }
        }
        $pos = $edit.End
    }
    [void]$out.Append($original.Substring($pos))
    $node = $Part.Node
    $result = [Text.StringBuilder]::new()
    foreach ($piece in ($out.ToString() -split '(\r\n?|\n|\t)')) {
        if ($piece -match '^[\r\n\t]') {
            $tag = if ($piece -eq [string][char]9) { 'tab' } else { 'br' }
            [void]$result.Append((New-WtTemplateEmptyTag $node.ParentNode $tag))
        } else {
            $open = $Part.OpenTag
            if ($piece -match '^\s|\s$' -and $node.GetAttribute('xml:space') -cne 'preserve') {
                if ($node.HasAttribute('xml:space')) {
                    $open = $open -creplace '\sxml:space\s*=\s*("default"|''default'')', ' xml:space="preserve"'
                } else { $open = $open.Insert($open.Length - 1, ' xml:space="preserve"') }
            }
            $escaped = $node.OwnerDocument.CreateTextNode($piece).OuterXml
            [void]$result.Append($open).Append($escaped).Append($Part.CloseTag)
        }
    }
    $result.ToString()
}

function New-WtTemplateLayout($Document, [string]$Source, $Data) {
    $spans = Get-WtTemplateSpans $Document $Source
    $root = @{ Start=0; End=$Source.Length; Children=[Collections.Generic.List[object]]::new(); Copies=1 }
    if ($Document.DocumentElement.NamespaceURI -cnotin $script:tplWord) { return $root }
    $ns = [Xml.XmlNamespaceManager]::new($Document.NameTable)
    $ns.AddNamespace('w', $Document.DocumentElement.NamespaceURI)
    $groups = @{}
    foreach ($para in $Document.SelectNodes('//w:p[not(ancestor::w:r)]', $ns)) {
        if ($para.InnerText.Contains('{{')) { $groups[$para] = @(Get-WtTemplateRuns $para $ns) }
    }
    $omit = Get-WtTemplateOmissions $Document $ns $groups $Data.HasPre

    $nodes = $Document.SelectNodes('//*[self::w:tr or self::w:tc or self::w:p][not(ancestor::w:r)]', $ns)
    foreach ($node in $nodes) {
        $kind = $node.LocalName
        if ($kind -ceq 'p' -and !$groups.ContainsKey($node) -and !$omit.ContainsKey($node)) { continue }
        $ancestor = $node.SelectSingleNode('ancestor::*[self::w:tr or self::w:tc][1]', $ns)
        $parent = if ($ancestor) { $spans[$ancestor] } else { $root }
        $block = $spans[$node]
        $block.Kind = $kind
        $block.Children = [Collections.Generic.List[object]]::new()
        $block.Copies = 1
        $parent.Children.Add($block)
        if ($kind -ceq 'p') {
            if ($omit.ContainsKey($node)) { $block.Copies = 0; continue }
            $row = $node.SelectSingleNode('ancestor::w:tr[1]', $ns)
            $rowBlock = if ($row) { $spans[$row] }
            Add-WtTemplateSlots $block $groups[$node] $Data $spans $rowBlock
        } elseif ($kind -ceq 'tc') {
            $merge = $node.SelectSingleNode('w:tcPr/w:vMerge[@w:val="restart"]', $ns)
            $missing = !$node.SelectNodes('w:p', $ns).Where({ !$omit.ContainsKey($_) }, 'First').Count
            if (!$merge -and !$missing) { continue }
            if ($node.IsEmpty) {
                $copy = $node.CloneNode($false)
                [void]$copy.AppendChild($Document.CreateElement($node.Prefix, 'p', $node.NamespaceURI))
                $block.Fixed = $copy.OuterXml
                continue
            }
            $empty = New-WtTemplateEmptyTag $node 'p'
            $close = $Source.LastIndexOf('</', $block.End - 1, [StringComparison]::Ordinal)
            if ($missing) { $block.Insert = $close; $block.Empty = $empty }
            if ($merge) {
                $mark = $spans[$merge]
                $properties = $spans[$merge.ParentNode]
                $next = New-WtTemplateEmptyTag $merge.ParentNode 'vMerge'
                $block.Continuation = $Source.Substring($block.Start, $mark.Start - $block.Start) +
                    $next + $Source.Substring($mark.End, $properties.End - $mark.End) +
                    $empty + $Source.Substring($close, $block.End - $close)
            }
        }
    }
    $root
}

function Write-WtTemplateBlock($Block, [string]$Source, $Output, [int]$RowIndex) {
    if ($Block.Fixed) { [void]$Output.Append($Block.Fixed); return }
    if ($RowIndex -gt 0 -and $Block.Continuation) { [void]$Output.Append($Block.Continuation); return }
    for ($i = 0; $i -lt $Block.Copies; $i++) {
        if ($Block.Kind -ceq 'tr') { $RowIndex = $i }
        $pos = $Block.Start
        foreach ($child in $Block.Children) {
            [void]$Output.Append($Source, $pos, ($child.Start - $pos))
            if ($child.Edits) {
                [void]$Output.Append((ConvertTo-WtTemplateTextXml $child $RowIndex $i))
            } else {
                Write-WtTemplateBlock $child $Source $Output $RowIndex
            }
            $pos = $child.End
        }
        if ($Block.Empty) {
            [void]$Output.Append($Source, $pos, ($Block.Insert - $pos)).Append($Block.Empty)
            $pos = $Block.Insert
        }
        [void]$Output.Append($Source, $pos, ($Block.End - $pos))
    }
}

function ConvertTo-WtTemplatePart([byte[]]$Bytes, $Data, [bool]$Metadata) {
    $encoding = [Text.UTF8Encoding]::new($false, $true)
    if ($Bytes[0] -eq 255 -or ($Bytes[0] -eq 60 -and $Bytes[1] -eq 0)) { $encoding = [Text.Encoding]::Unicode }
    elseif ($Bytes[0] -eq 254 -or $Bytes[0] -eq 0) { $encoding = [Text.Encoding]::BigEndianUnicode }
    $raw = $encoding.GetString($Bytes)
    $source = $raw.TrimStart([char]0xFEFF)
    $doc = [Xml.XmlDocument]::new()
    $doc.PreserveWhitespace = $true
    $doc.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($source), $script:tplReader)
    try { $doc.Load($reader) } finally { $reader.Dispose() }
    $output = [Text.StringBuilder]::new()
    [void]$output.Append($raw, 0, ($raw.Length - $source.Length))
    if ($Metadata) {
        $spans = Get-WtTemplateSpans $doc $source
        $pos = 0
        foreach ($node in $doc.SelectNodes('/*/*[local-name()="creator" or local-name()="lastModifiedBy"]')) {
            $span = $spans[$node]
            [void]$output.Append($source, $pos, ($span.Start - $pos))
            if ($node.IsEmpty) {
                $node.InnerText = 'WorkTool'
                [void]$output.Append($node.OuterXml)
            } else { [void]$output.Append($span.OpenTag).Append('WorkTool').Append($span.CloseTag) }
            $pos = $span.End
        }
        [void]$output.Append($source.Substring($pos))
    } else {
        $layout = New-WtTemplateLayout $doc $source $Data
        Write-WtTemplateBlock $layout $source $output 0
    }
    , $encoding.GetBytes($output.ToString())
}

function ConvertTo-WtWorkplanTemplateDocx([Parameter(Mandatory)][string]$TemplatePath, [Parameter(Mandatory)]$Plan, $Terms=@{}) {
    $data = New-WtTemplateData $Plan $Terms
    $memory = [IO.MemoryStream]::new()
    try {
        $file = [IO.File]::OpenRead($TemplatePath)
        try {
            $zip = [IO.Compression.ZipArchive]::new($file, 'Read', $true)
            try {
                if (!$zip.GetEntry('word/document.xml')) { throw 'word/document.xml이 없습니다.' }
                $target = [IO.Compression.ZipArchive]::new($memory, 'Create', $true)
                try {
                    foreach ($entry in $zip.Entries) {
                        $copy = $target.CreateEntry($entry.FullName)
                        $copy.LastWriteTime = $script:tplTime
                        $copy.ExternalAttributes = $entry.ExternalAttributes
                        $from = $entry.Open()
                        try {
                            $to = $copy.Open()
                            try {
                                if ($script:tplParts.IsMatch($entry.FullName)) {
                                    $part = [IO.MemoryStream]::new()
                                    try {
                                        $from.CopyTo($part)
                                        $bytes = ConvertTo-WtTemplatePart $part.ToArray() $data ($entry.FullName -ceq 'docProps/core.xml')
                                        $to.Write($bytes, 0, $bytes.Length)
                                    } finally { $part.Dispose() }
                                } else { $from.CopyTo($to) }
                            } finally { $to.Dispose() }
                        } finally { $from.Dispose() }
                    }
                } finally { $target.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $file.Dispose() }
        , $memory.ToArray()
    } finally { $memory.Dispose() }
}

Export-ModuleMember -Function Test-WtWorkplanDocxTemplate, ConvertTo-WtWorkplanTemplateDocx
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanDocxTemplate.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanFind.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanFind' -ScriptBlock {
# 작업계획서의 찾아 바꾸기 막대: 지금 계획서의 모든 칸(3개 탭, 표, 접힌 확장 항목)에서 찾고 하나씩, 모두 바꾼다.
# 찾기와 바꾸기 계산은 WorkplanData.psm1(저장한 글 기준, 자리표 안은 건드리지 않는다), 찾은 자리를 칠하고 그 자리로 가는 것은 WorkplanForm.psm1(Show-WtPlanTarget),
# 계획서를 바꾸는 것은 Workplan.psm1이 한다(On). 막대의 모양은 메모와 같은 것(Ui.psm1의 New-WtFindBar)을 쓴다.
#   New-WtPlanFind -On @{ Plan { 지금 계획서 }, Blocked { 바꿀 수 없는 이유 }, Close { 열린 칸을 닫고 저장 }, Apply { param($Result, $Text) }, Toggle { param($Open) } }
#   Open-WtPlanFind [-Replace] [-Text] [-Key], Close-WtPlanFind, Move-WtPlanFind [-Back], Request-WtPlanFind, Invoke-WtPlanFindKey
# 찾는 동안 칸은 열지 않고 보기만 한다. 열린 칸이 있으면 먼저 닫아 저장한다(찾은 자리는 저장한 글의 자리다).
# 계획서가 바뀌면 찾은 자리는 옛것이다: 다시 찾고, 바꾸기 직전에도 지금 계획서로 찾은 것인지 본다.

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
    $find.Hits = @(); $find.At = -1        # 찾은 자리와 지금 자리(-1이면 없음)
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
    if ($opened) { Invoke-WtPlanFindOn 'Toggle' $true }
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
    Set-WtPlanFormFound @() -1
    Invoke-WtPlanFindOn 'Toggle' $false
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
        $find.Count.Text = if (-not $find.Query.Text) { '' } elseif ($Text) { $Text } elseif (-not $find.Total) { '0개' } elseif ($find.At -ge 0) { "$($find.At + 1) / $($find.Total)" } else { "$($find.Total)개" }
    }
    Set-WtPlanFormFound $find.Hits $find.At
    if ($Scroll -and $find.At -ge 0) { $hit = $find.Hits[$find.At]; [void](Show-WtPlanTarget $hit.Key -At @{ Line = $hit.Line; Offset = $hit.Start } -Look) }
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
            Set-WtPlanFormFound @() -1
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

# ---- addons\workflows\workplan\WorkplanForm.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanForm' -ScriptBlock {
# 작업계획서의 입력 화면: 상단 나눔 단추 3탭(기본 정보, 작업 절차, 영향 및 원복).
# 저장, 실행 취소, 확인, 목록은 Workplan.psm1이 한다. 여기는 화면 하나만 맡고 계획서를 고치지 않는다(바뀐 값을 On으로 알린다).
#
# 쓰는 법 (Workplan.psm1)
#   $root = New-WtPlanForm -On @{ ... }            화면 요소(3탭 줄 + 본문)
#   Set-WtPlanForm $plan [-ReadOnly] [-Raw $글]    다른 계획서를 보인다. Raw는 읽지 못한 날짜와 시각의 원문(칸 이름 → 글)이고 여기서 고친다
#   Update-WtPlanForm $plan [-Only $keys]          같은 계획서가 바뀌었다. 달라진 칸만 다시 그린다
#   Set-WtPlanFormIssues $issues                   오류 바탕, 틀린 칸의 선, 탭의 오류 점
#   Show-WtPlanTarget $key [-At …] [-Look]         그 칸으로 간다: 탭 전환 → 접힌 확장 항목 펼침 → 스크롤 → 칸을 열고 그 글을 고름(-Look이면 보이기만).
#                                                  확인 줄, 단계 목차, 찾기, 실행 취소가 모두 이것을 쓴다
#   Open-WtPlanCell, Close-WtPlanCell              칸 하나를 열고 닫는다
#   Get-WtPlanDraft                                열린 칸에서 앞서 넣은 뒤로 바뀐 것 @{ Key; Value; Last }. 칸, 커서, 조합을 건드리지 않는다.
#                                                  날짜와 시각은 닫을 때 넣는다(치다 만 값이 저장되지 않게). 창이 뒤로 갔을 때만 Use-WtPlanDateBehind가 다 친 것을 준다
#   Sync-WtPlanSession $old $new                   바깥에서 바뀐 것을 합쳤다: Esc와 실행 취소가 되돌릴 값을 바깥 값으로
#
# On (모두 선택): Commit { param($Key, $Value, $Opened, $Last) } 칸을 닫았고 값이 바뀌었다, Cancel { param($Key, $Opened, $Value, $Last, $Base) } Esc
#   Draft { param($Key, $Text) } 열린 칸의 글이 바뀌었다, Closed { } 칸을 닫았다, Save { param($ByUser) } 저장, Raw { } 못 읽은 원문이 바뀌었다
#   Act { param($What, $Arg) } 단계와 표 다루기, Step { param($Id) } 지금 단계가 바뀌었다
#
# 칸의 이름(키)은 WorkplanData와 같다: title, 기본 칸 이름, schedule/칸, extra/칸, 표/행 id/칸, steps/단계 id/칸.
#
# 칸
#   - 한 줄 칸(one, date, time)은 늘 있는 글 상자다. 치기 시작하면 세션(form.Edit)이 생기고, 떠나거나 Enter면 닫혀 값을 넣는다.
#   - 여러 줄 칸(many)과 단계 상세(lines)는 볼 때 자리표가 값으로, 명령 줄이 코드 글꼴로 보이고 누르면 그 자리에서 글 상자로 바뀐다.
#   - 자리표는 고치는 동안 {작업일8}, {1단계}, {현장} 글자로 보이고, 글 뒤에 옅은 바탕을 그린다. {1단계}는 단계 id로 저장한다.
#   - 한글 조합 중에는 글과 커서를 건드리지 않는다. 조합 중에 온 키의 일은 확정된 뒤(Background)에 한다.
#   - 단계 상세의 명령 표시는 줄마다 들고(Objects) 글을 고치는 대로 따라 옮긴다.
# 처리기는 칸마다 달지 않고 화면 맨 위 한 곳에서 받는다(60단계면 글 상자가 180개다).

$ErrorActionPreference = 'Stop'

$script:form = $null
$script:firstRows = 8          # 첫 화면에 바로 그리는 단계 수. 나머지는 한가할 때 나눠 그린다
$script:imePending = $null     # 조합 중에 온 키의 뒤처리 @{ Session; Kind }
$script:styles = $null         # 공통 스타일 사전. 칸 안의 글 조각은 많아서 이름(자원)으로 찾지 않고 바로 건다
$script:commands = [Collections.Generic.Dictionary[string, bool]]::new([StringComparer]::Ordinal)   # 줄의 글 → 명령인지 (자동 판정)
$script:phases = @('사전', '작업', '사후')
$script:roles = @('내부 담당', '협력업체', 'DB', '네트워크')   # 골라 넣는 보기이고 다른 말도 칠 수 있다
$script:onlyBlank = [regex]::new('\A\[ +\]\z')
$script:stepRef = [regex]::new('\{단계:([a-z0-9]{4,12})\}')
$script:draftRef = [regex]::new('\{(?:[0-9]+단계|없는 단계:[a-z0-9]{4,12})\}')
$script:suggestQuery = [regex]::new('(?<![\p{L}\p{Nd}])@([^@{}\r\n]{0,30})\z')   # 바로 앞이 글자나 숫자면 메일 주소와 명령의 @(user@host)다
$script:modifierKeys = @('LeftShift', 'RightShift', 'LeftCtrl', 'RightCtrl', 'LeftAlt', 'RightAlt', 'LWin', 'RWin', 'CapsLock', 'HangulMode', 'HanjaMode', 'ImeConvert', 'ImeNonConvert', 'ImeModeChange')

$script:specs = [ordered]@{
    'title' = @{ Label = '작업 제목'; Kind = 'one'; Plain = $true }
    'schedule/startDate' = @{ Label = '시작 날짜'; Kind = 'date'; Plain = $true; Hint = '시작 날짜' }
    'schedule/startTime' = @{ Label = '시작 시각'; Kind = 'time'; Plain = $true; Hint = '시각' }
    'schedule/endDate' = @{ Label = '종료 날짜'; Kind = 'date'; Plain = $true; Hint = '종료 날짜' }
    'schedule/endTime' = @{ Label = '종료 시각'; Kind = 'time'; Plain = $true; Hint = '시각' }
    'schedule/preDate' = @{ Label = '사전 작업일'; Kind = 'date'; Plain = $true }
    'target' = @{ Label = '대상 시스템'; Kind = 'one'; Hint = '예: SRV-01 (10.0.0.10)' }
    'summary' = @{ Label = '작업 개요'; Kind = 'one' }
    'purpose' = @{ Label = '작업 목적'; Kind = 'many' }
    'kind' = @{ Label = '작업 구분'; Kind = 'choice'; Options = @('정기', '긴급', '기타') }
    'kindText' = @{ Label = '기타 내용'; Kind = 'one'; Hint = '기타 내용' }
    'status' = @{ Label = '진행 상태'; Kind = 'choice'; Options = @('계획', '완료'); Keep = $true }
    'env' = @{ Label = '작업 환경'; Kind = 'one' }
    'number' = @{ Label = '문서 번호'; Kind = 'one' }
    'version' = @{ Label = '문서 버전'; Kind = 'one' }
    'author' = @{ Label = '작성자'; Kind = 'one' }
    'reviewer' = @{ Label = '확인자'; Kind = 'one' }
    'dept' = @{ Label = '요청 부서'; Kind = 'one' }
    'prepare' = @{ Label = '사전 준비'; Kind = 'many' }
    'risk' = @{ Label = '위험 및 복구 방안'; Kind = 'many' }
    'externalImpact' = @{ Label = '대외 영향'; Kind = 'one'; Hint = '없음' }
    'notes' = @{ Label = '특이 사항'; Kind = 'one'; Hint = '없음' }
    'criteria' = @{ Label = '중단 판단 기준'; Kind = 'many' }
    'deadline' = @{ Label = '결정 시한'; Kind = 'one' }
    'notify' = @{ Label = '협조 및 통보'; Kind = 'many' }
    'extra/downtime' = @{ Label = '서비스 중단'; Kind = 'choice'; Options = @('무중단', '부분 중단', '전체 중단') }
    'extra/downtimeText' = @{ Label = '예상 중단 시간'; Kind = 'one'; Hint = '예상 중단 시간' }
    'extra/location' = @{ Label = '작업 위치'; Kind = 'choice'; Options = @('원격', '현장', '병행') }
    'extra/locationText' = @{ Label = '상세 위치, 접속 방법'; Kind = 'one'; Hint = '상세 위치, 접속 방법' }
    'extra/backup' = @{ Label = '백업 대상'; Kind = 'one' }
    'extra/requestNo' = @{ Label = '관련 요청'; Kind = 'one' }
    'extra/contacts' = @{ Label = '긴급 연락처'; Kind = 'one' }
}
$script:tables = [ordered]@{
    people = @{ Tab = 'info'; Label = '참여 인원'; Fields = @('role', 'name'); Heads = @('구분', '소속 및 이름'); Add = '인원 추가' }
    impacts = @{ Tab = 'impact'; Label = '변경 영향범위'; Fields = @('system', 'detail'); Heads = @('영향 받는 시스템', '영향 내용'); Add = '행 추가' }
    tests = @{ Tab = 'impact'; Label = '테스트 시나리오'; Fields = @('item', 'expected'); Heads = @('테스트 항목', '예상 결과'); Add = '행 추가' }
    custom = @{ Tab = 'impact'; Label = '사용자 항목'; Fields = @('key', 'value'); Heads = @('항목 이름', '값'); Add = '항목 추가' }
}
$script:stepSpecs = @{
    title = @{ Label = '제목'; Kind = 'one'; Hint = '단계 제목' }
    time = @{ Label = '예정 구간과 소요'; Kind = 'one'; Hint = '17:00, 30분' }
    who = @{ Label = '담당'; Kind = 'one'; Plain = $true; Hint = '담당' }
    lines = @{ Label = '상세 내용과 명령어'; Kind = 'lines'; Hint = '내용, 명령어' }
}
$script:tabNames = [ordered]@{ info = '기본 정보'; steps = '작업 절차'; impact = '영향 및 원복' }
$script:infoFields = @('title', 'target', 'summary', 'purpose', 'kind', 'kindText', 'status', 'env', 'number', 'version', 'author', 'reviewer', 'dept', 'prepare')

function Get-WtPlanFieldLabel([string]$Field) {
    foreach ($key in $Field, "schedule/$Field", "extra/$Field") { if ($script:specs.Contains($key)) { return $script:specs[$key].Label } }
    if ($script:tables.Contains($Field)) { return $script:tables[$Field].Label }
    if ($Field -ceq 'steps') { return '단계 순서' }
    foreach ($table in $script:tables.Values) { $at = [array]::IndexOf($table.Fields, $Field); if ($at -ge 0) { return $table.Heads[$at] } }
}
function Get-WtPlanForm { $script:form }

function Get-WtPlanFormToday { [datetime]::Today }

function Set-WtPlanPopup($Popup, [bool]$Open) { if ($Popup.IsOpen -ne $Open) { $Popup.IsOpen = $Open } }

function Invoke-WtPlanOn([string]$Name, [object[]]$Arguments = @()) {
    $handler = $script:form.On[$Name]
    if ($handler) { & $handler @Arguments }
}

function Get-WtPlanPlaceOf([string]$Key) {
    $root = $Key.Split('/')[0]
    $tab = if ($root -ceq 'steps') { 'steps' } elseif ($root -cin 'schedule', 'people' -or $root -cin $script:infoFields) { 'info' } else { 'impact' }
    @{ Tab = $tab; Extra = $root -cin 'extra', 'custom' }
}

# ---- 저장한 값
function Get-WtPlanRowsOf($Plan, [string]$Table) { if ($Table -ceq 'custom') { , $Plan.extra.custom } else { , $Plan.$Table } }
function Get-WtPlanValueAt($Plan, [string]$Key) {
    $part = $Key.Split('/')
    if ($part.Length -eq 1) { if ($Key -ceq 'title') { return [string]$Plan.title }; return [string]$Plan.fields.$Key }
    if ($part.Length -eq 2) { if ($part[0] -ceq 'schedule') { return [string]$Plan.schedule.($part[1]) }; return [string]$Plan.extra.($part[1]) }
    foreach ($row in (Get-WtPlanRowsOf $Plan $part[0])) {
        if ($row.id -cne $part[1]) { continue }
        if ($part[2] -ceq 'lines') { return , @($row.lines) }
        return [string]$row.($part[2])
    }
}
function Get-WtPlanValueKey($Value) { if ($null -eq $Value -or $Value -is [string]) { return [string]$Value }; ConvertTo-Json -InputObject @($Value) -Depth 8 -Compress }
function Get-WtPlanChange($From, $To) { if ((Get-WtPlanValueKey $From) -cne (Get-WtPlanValueKey $To)) { @{ Value = $To } } }

function Test-WtPlanCommandLine($Line, [string]$Text) {
    if ($null -ne $Line -and $Line.command -is [bool]) { return $Line.command }
    $known = $false
    if ($script:commands.TryGetValue($Text, [ref]$known)) { return $known }
    if ($script:commands.Count -gt 5000) { $script:commands.Clear() }
    $known = [bool](Test-WtWorkplanCommand $Text)
    $script:commands[$Text] = $known
    $known
}
function Set-WtPlanLineCommand($Line, [bool]$Command) {
    if ((Test-WtWorkplanCommand ([string]$Line.text)) -eq $Command) { $Line.PSObject.Properties.Remove('command') } else { Set-WtField $Line 'command' $Command }
}

# ---- 만들기
function New-WtPlanForm([hashtable]$On) {
    $script:styles = Get-WtStyleDictionary Document
    $root = [Windows.Controls.Grid]::new(); $root.Background = [Windows.Media.Brushes]::Transparent   # 칸 사이 빈 자리를 눌러도 여기까지 온다(열린 칸을 닫는다)
    foreach ($height in 'Auto', '1*') { $line = [Windows.Controls.RowDefinition]::new(); $line.Height = $height; $root.RowDefinitions.Add($line) }
    $strip = [Windows.Controls.Border]::new(); Set-WtStyle $strip 'Plan.Tabs'
    $bar = [Windows.Controls.DockPanel]::new(); $bar.LastChildFill = $false; $strip.Child = $bar
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box 'Seg.Box'
    $row = New-WtStack Horizontal; $box.Child = $row
    [Windows.Automation.AutomationProperties]::SetName($box, '작업계획서 구역')
    $addStep = New-WtButton '단계 추가' -Icon 0xE710; Set-WtStyle $addStep 'Plan.AddStep'; $addStep.VerticalAlignment = 'Center'; $addStep.Visibility = 'Collapsed'
    $addStep.ToolTip = '고른 단계 아래에 단계 추가'
    $addStep.Add_Click({ Add-WtPlanStepHere })
    [Windows.Controls.DockPanel]::SetDock($addStep, 'Right')
    foreach ($x in $addStep, $box) { [void]$bar.Children.Add($x) }
    $spareHost = [Windows.Controls.Canvas]::new(); Set-WtStyle $spareHost 'Plan.Spare'
    $sheet = [Windows.Controls.Grid]::new(); [Windows.Controls.Grid]::SetRow($sheet, 1)
    foreach ($x in $spareHost, $strip, $sheet) { [void]$root.Children.Add($x) }

    $ordinal = [StringComparer]::Ordinal
    $script:form = @{
        Root = $root; Strip = $strip; Sheet = $sheet; AddStep = $addStep; On = $(if ($On) { $On } else { @{} }); Plan = $null; Numbers = $null; Ids = @(); ReadOnly = $false; Raw = @{}
        Tab = 'info'; Tabs = @{}; Cells = [Collections.Generic.Dictionary[string, object]]::new($ordinal); Tables = @{}; Rows = [Collections.Generic.Dictionary[string, object]]::new($ordinal)
        Steps = $null; NoSteps = $null; Built = 0; Building = $false; ShownNumbers = $null; ShownDates = ''; Current = ''
        Fold = $null; FoldBody = $null; FoldOpen = $false; Edit = $null; Quiet = $false; Filling = $false; Draws = 0; Room = 8
        Bad = @{}; Wrong = @{}; Found = @{}; Errors = @{}; MarkWait = [Collections.Generic.HashSet[string]]::new($ordinal); MarksAsked = $false
        Suggest = $null; Picker = $null; BoxMenu = $null; StepMenu = $null; SpareHost = $spareHost; Spares = @{}; SpareAsked = $false; At = $null; Left = $null
    }
    foreach ($id in $script:tabNames.Keys) {
        $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.Focusable = $false; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'
        $scroll.Visibility = if ($id -ceq 'info') { 'Visible' } else { 'Collapsed' }
        $panel = [Windows.Controls.StackPanel]::new(); Set-WtStyle $panel 'Plan.Sheet'
        $scroll.Content = $panel
        [void]$sheet.Children.Add($scroll)
        $button = New-WtPlanTabButton $id
        $script:form.Tabs[$id] = @{ Id = $id; Scroll = $scroll; Panel = $panel; Ready = $false; Button = $button.Root; Count = $button.Count; Dot = $button.Dot }
        [void]$row.Children.Add($button.Root)
        $scroll.Add_PreviewMouseWheel({ param($s, $e) Invoke-WtPlanWheel $s $e })
        $scroll.Add_ScrollChanged({ param($s, $e) if ($e.VerticalChange -and [object]::ReferenceEquals($e.OriginalSource, $s)) { Move-WtPlanSuggest } })
    }
    $script:form.Tabs['info'].Button.IsChecked = $true
    Set-WtPlanColumns $root
    if (-not $script:scaleHandler) {
        $script:scaleHandler = $true
        Register-WtSettingHandler { param($key, $value) if ($key -eq 'ui.fontScale' -and $script:form) { Set-WtPlanColumns $script:form.Root } }
    }
    Add-WtPlanHandlers $root
    Initialize-WtPlanMenus
    Initialize-WtPlanTab 'info'
    $root
}

function New-WtPlanTabButton([string]$Id) {
    $tab = [Windows.Controls.RadioButton]::new(); Set-WtStyle $tab 'Plan.Tab'
    $tab.GroupName = 'PlanTabs'; $tab.Tag = $Id
    $content = [Windows.Controls.Grid]::new()
    $line = New-WtStack Horizontal
    $name = [Windows.Controls.Grid]::new()
    foreach ($bold in $false, $true) {
        $label = [Windows.Controls.TextBlock]::new(); $label.Text = $script:tabNames[$Id]; $label.HorizontalAlignment = 'Center'
        if ($bold) { Set-WtResource $label FontWeight 'F.BodyStrong.Weight'; $label.Visibility = 'Hidden' }
        [void]$name.Children.Add($label)
    }
    $count = New-WtText '' 'Plan.SideTabCount'; if ($Id -cne 'steps') { $count.Visibility = 'Collapsed' }
    foreach ($x in $name, $count) { [void]$line.Children.Add($x) }
    $dot = [Windows.Shapes.Ellipse]::new(); Set-WtStyle $dot 'Plan.TabDot'
    foreach ($x in $line, $dot) { [void]$content.Children.Add($x) }
    $tab.Content = $content
    [Windows.Automation.AutomationProperties]::SetName($tab, $script:tabNames[$Id])
    $tab.Add_Checked({ param($s, $e) Show-WtPlanTab ([string]$s.Tag) })
    @{ Root = $tab; Count = $count; Dot = $dot }
}

function Show-WtPlanTab([string]$Id) {
    $form = $script:form
    if ($form.Tab -ceq $Id) { return }
    if ($form.Edit -and (Get-WtPlanPlaceOf $form.Edit.Cell.Key).Tab -cne $Id) { Close-WtPlanCell }
    $form.Tab = $Id
    Initialize-WtPlanTab $Id
    foreach ($tab in $form.Tabs.Values) { $tab.Scroll.Visibility = if ($tab.Id -ceq $Id) { 'Visible' } else { 'Collapsed' } }
    if ($form.Tabs[$Id].Button.IsChecked -ne $true) { $form.Tabs[$Id].Button.IsChecked = $true }
    $form.AddStep.Visibility = if ($Id -ceq 'steps') { 'Visible' } else { 'Collapsed' }
    Update-WtPlanTabDots
    Request-WtPlanMarks
}

function Initialize-WtPlanTab([string]$Id) {
    $form = $script:form
    $tab = $form.Tabs[$Id]
    if ($tab.Ready) { return }
    $tab.Ready = $true
    switch ($Id) {
        'info' {
            $basic = New-WtPlanFields
            Add-WtPlanFieldRow $basic '작업 제목' (New-WtPlanField 'title')
            $when = [Windows.Controls.WrapPanel]::new()
            foreach ($key in 'schedule/startDate', 'schedule/startTime', '~', 'schedule/endDate', 'schedule/endTime') {
                $element = if ($key -ceq '~') { New-WtText '~' 'Plan.Tilde' } else { New-WtPlanField $key }
                if ($key -cne '~') { $element.Margin = [Windows.Thickness]::new($(if ($key.EndsWith('Time')) { 4 } else { 0 }), 0, 0, 4) }   # 좁아서 두 줄이 되어도 붙지 않는다
                [void]$when.Children.Add($element)
            }
            Add-WtPlanFieldRow $basic '작업 일시' $when
            $when.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
            $pre = New-WtPlanField 'schedule/preDate'; $pre.HorizontalAlignment = 'Left'
            Add-WtPlanFieldRow $basic '사전 작업일' $pre
            Add-WtPlanFieldRow $basic '대상 시스템' (New-WtPlanField 'target')
            Add-WtPlanFieldRow $basic '참여 인원' (New-WtPlanTable 'people')
            Add-WtPlanFieldRow $basic '작업 개요' (New-WtPlanField 'summary')
            Add-WtPlanFieldRow $basic '작업 목적' (New-WtPlanField 'purpose')
            $detail = New-WtPlanFields
            $kind = [Windows.Controls.DockPanel]::new()
            $choice = New-WtPlanField 'kind'; [Windows.Controls.DockPanel]::SetDock($choice, 'Left')
            $other = New-WtPlanField 'kindText'; $other.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
            foreach ($x in $choice, $other) { [void]$kind.Children.Add($x) }
            Add-WtPlanFieldRow $detail '작업 구분' $kind
            Add-WtPlanFieldRow $detail '진행 상태' (New-WtPlanTwo 'status' '작업 환경' 'env')
            Add-WtPlanFieldRow $detail '문서 번호' (New-WtPlanTwo 'number' '문서 버전' 'version')
            Add-WtPlanFieldRow $detail '작성자' (New-WtPlanTwo 'author' '확인자' 'reviewer')
            Add-WtPlanFieldRow $detail '요청 부서' (New-WtPlanTwo 'dept' '' '')
            Add-WtPlanFieldRow $detail '사전 준비' (New-WtPlanField 'prepare')
            Add-WtPlanSection $tab.Panel '' @($basic) -First
            Add-WtPlanSection $tab.Panel '문서 세부 항목' @($detail)
        }
        'steps' {
            $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Plan.TableHead'
            $grid = New-WtPlanGrid @('Plan.Col.Label', '1*', 'Plan.Col.Time', 'Plan.Col.Who')
            $at = 0
            foreach ($name in '단계', '제목', '예정 구간, 소요', '담당') {
                $label = New-WtText $name 'Plan.TableHeadText'
                if (-not $at) { $label.Margin = [Windows.Thickness]::new(0) } elseif ($at -gt 1) { $label.Margin = [Windows.Thickness]::new(14, 0, 0, 0) }
                [Windows.Controls.Grid]::SetColumn($label, $at++); [void]$grid.Children.Add($label)
            }
            $head.Child = $grid
            $form.Steps = [Windows.Controls.StackPanel]::new()
            $form.NoSteps = New-WtText '단계가 없습니다.' 'T.Sub'; $form.NoSteps.Margin = [Windows.Thickness]::new(0, 12, 0, 12)
            $form.StepEnd = New-WtPlanAddButton '단계 추가' { Invoke-WtPlanOn 'Act' 'insert', $script:form.Plan.steps.Count }
            [Windows.Controls.Grid]::SetColumn($form.StepEnd, 1)
            $foot = New-WtPlanGrid @('Plan.Col.Label', '1*'); $foot.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
            [void]$foot.Children.Add($form.StepEnd)
            Add-WtPlanSection $tab.Panel '' @($head, $form.Steps, $form.NoSteps, $foot) -First
            $form.Steps.ContextMenu = $form.StepMenu
        }
        'impact' {
            $main = New-WtPlanFields
            Add-WtPlanFieldRow $main '변경 영향범위' (New-WtPlanTable 'impacts')
            Add-WtPlanFieldRow $main '테스트 시나리오' (New-WtPlanTable 'tests')
            Add-WtPlanFieldRow $main "위험 및`n복구 방안" (New-WtPlanField 'risk')
            Add-WtPlanFieldRow $main '대외 영향' (New-WtPlanField 'externalImpact')
            Add-WtPlanFieldRow $main '특이 사항' (New-WtPlanField 'notes')
            $stop = New-WtPlanFields
            foreach ($key in 'criteria', 'deadline', 'notify') { Add-WtPlanFieldRow $stop $script:specs[$key].Label (New-WtPlanField $key) }
            $extra = New-WtPlanFields
            Add-WtPlanFieldRow $extra '서비스 중단' (New-WtPlanPair 'extra/downtime' 'extra/downtimeText')
            Add-WtPlanFieldRow $extra '작업 위치' (New-WtPlanPair 'extra/location' 'extra/locationText')
            foreach ($key in 'extra/backup', 'extra/requestNo', 'extra/contacts') { Add-WtPlanFieldRow $extra $script:specs[$key].Label (New-WtPlanField $key) }
            Add-WtPlanFieldRow $extra '사용자 항목' (New-WtPlanTable 'custom')
            $form.FoldBody = $extra
            $form.Fold = New-WtPlanFold '확장 항목'
            Add-WtPlanSection $tab.Panel '' @($main) -First
            Add-WtPlanSection $tab.Panel '중단 기준 및 통보' @($stop)
            Add-WtPlanSection $tab.Panel '' @($form.Fold.Root, $extra)
        }
    }
    if ($form.Plan) { Update-WtPlanTab $Id }
}

function New-WtPlanGrid([object[]]$Columns) {
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in $Columns) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        if ($width -is [string] -and $width.StartsWith('Plan.')) { $column.SetResourceReference([Windows.Controls.ColumnDefinition]::WidthProperty, $width) } else { $column.Width = $width }
        $grid.ColumnDefinitions.Add($column)
    }
    $grid
}
function New-WtPlanFields { $grid = New-WtPlanGrid @('Plan.Col.Label', '1*'); $grid.ColumnDefinitions[1].MaxWidth = 852; $grid }
function Add-WtPlanFieldRow($Grid, [string]$Label, $Element) {
    $at = $Grid.RowDefinitions.Count
    $line = [Windows.Controls.RowDefinition]::new(); $line.Height = 'Auto'; $Grid.RowDefinitions.Add($line)
    $text = New-WtText $Label 'Plan.FieldLabel'
    $m = $Element.Margin
    $Element.Margin = [Windows.Thickness]::new($m.Left, $m.Top, $m.Right, 8)
    [Windows.Controls.Grid]::SetRow($text, $at); [Windows.Controls.Grid]::SetRow($Element, $at); [Windows.Controls.Grid]::SetColumn($Element, 1)
    foreach ($x in $text, $Element) { [void]$Grid.Children.Add($x) }
}
function Add-WtPlanSection($Panel, [string]$Title, [object[]]$Content, [switch]$First) {
    $border = [Windows.Controls.Border]::new(); Set-WtStyle $border $(if ($First) { 'Plan.SectionFirst' } else { 'Plan.Section' })
    $stack = [Windows.Controls.StackPanel]::new()
    if ($Title) { [void]$stack.Children.Add((New-WtText $Title 'Plan.SectionTitle')) }
    foreach ($x in $Content) { [void]$stack.Children.Add($x) }
    $border.Child = $stack
    [void]$Panel.Children.Add($border)
}
function New-WtPlanTwo([string]$Left, [string]$Label, [string]$Right) {
    $grid = New-WtPlanGrid @('1*', 'Plan.Col.Side', '1*')
    [void]$grid.Children.Add((New-WtPlanField $Left))
    if ($Right) {
        $text = New-WtText $Label 'Plan.SideLabel'; [Windows.Controls.Grid]::SetColumn($text, 1)
        $element = New-WtPlanField $Right; [Windows.Controls.Grid]::SetColumn($element, 2)
        foreach ($x in $text, $element) { [void]$grid.Children.Add($x) }
    }
    $grid
}
function New-WtPlanPair([string]$Choice, [string]$Text) {
    $grid = New-WtPlanGrid @('Plan.Col.Pair', '1*')
    $element = New-WtPlanField $Text; [Windows.Controls.Grid]::SetColumn($element, 1)
    foreach ($x in (New-WtPlanField $Choice), $element) { [void]$grid.Children.Add($x) }
    $grid
}
function New-WtPlanAddButton([string]$Text, [scriptblock]$OnClick) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.AddRow'
    $line = New-WtStack Horizontal 8
    $icon = New-WtIcon 0xE710; Set-WtStyle $icon 'Plan.SmallGlyph'
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.VerticalAlignment = 'Center'
    foreach ($x in $icon, $label) { [void](Add-WtChild $line $x) }
    $button.Content = $line
    [Windows.Automation.AutomationProperties]::SetName($button, $Text)
    if ($OnClick) { $button.Add_Click($OnClick) }
    $button
}

function New-WtPlanField([string]$Key) {
    $spec = $script:specs[$Key]
    $cell = New-WtPlanCell $Key $spec
    switch ($spec.Kind) {
        { $_ -in 'one', 'time' } { $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box $(if ($spec.Kind -eq 'time') { 'Plan.Input.Clock' } else { 'Plan.Input' }); Set-WtPlanCellBox $cell $box; $cell.Root = $box }
        'date' {
            $cell.Root = $script:styles['Plan.DateBox'].LoadContent()
            Set-WtPlanCellBox $cell $cell.Root.FindName('Box')
            $cell.Weekday = $cell.Root.FindName('Weekday')
            $pick = $cell.Root.FindName('Pick'); $pick.Tag = $cell
            [Windows.Automation.AutomationProperties]::SetName($pick, "$($spec.Label) 달력")
            $pick.Add_Click({ param($s, $e) if (-not $script:form.ReadOnly) { Open-WtPlanPicker $s.Tag } })
        }
        'many' { Set-WtPlanCellView $cell ([Windows.Controls.Border]::new()) 'Plan.View' }
        'choice' {
            $border = [Windows.Controls.Border]::new(); Set-WtStyle $border 'Seg.Box'; $border.HorizontalAlignment = 'Left'
            [Windows.Automation.AutomationProperties]::SetName($border, $spec.Label)
            $line = New-WtStack Horizontal; $border.Child = $line
            $cell.Choice = @(foreach ($option in $spec.Options) {
                    $button = [Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Seg'
                    $button.GroupName = "Plan-$Key"; $button.Content = $option; $button.Tag = @{ Cell = $cell; Value = $option }
                    [Windows.Automation.AutomationProperties]::SetName($button, "$($spec.Label) $option")
                    $button.Add_Click({ param($s, $e) Select-WtPlanChoice $s.Tag.Cell $s.Tag.Value })
                    [void]$line.Children.Add($button)
                    $button
                })
            $cell.Root = $border
        }
    }
    $cell.Root
}
function New-WtPlanCell([string]$Key, $Spec) {
    $part = $Key.Split('/')
    $cell = @{ Key = $Key; Kind = $Spec.Kind; Tokens = -not $Spec.Plain; Keep = [bool]$Spec.Keep; Label = $Spec.Label; Hint = [string]$Spec.Hint; Step = ''; Row = ''; Field = $part[-1]
        Root = $null; Box = $null; Marks = $null; Weekday = $null; Slot = $null; View = $null; Choice = @(); Button = $null; Sign = $null; HasRef = $false; HasDate = $false; Marked = $false; Range = $null }
    if ($part.Length -eq 3) { if ($part[0] -ceq 'steps') { $cell.Step = $part[1] } else { $cell.Row = $part[1] } }
    $script:form.Cells[$Key] = $cell
    $cell
}
function Set-WtPlanCellBox($Cell, $Box) {
    $Cell.Box = $Box; $Cell.Marks = $null
    $Box.Tag = $Cell
    if ($Cell.Hint) { [Windows.Automation.AutomationProperties]::SetHelpText($Box, $Cell.Hint) }
    [Windows.Automation.AutomationProperties]::SetName($Box, $Cell.Label)
    if ($Cell.Tokens) { $Box.ContextMenu = $script:form.BoxMenu }
}
function Set-WtPlanCellView($Cell, $Slot, [string]$Style) {
    $view = [Windows.Controls.Button]::new(); $view.Style = $script:styles[$Style]
    $view.Tag = $Cell
    [Windows.Automation.AutomationProperties]::SetName($view, $Cell.Label)
    $Slot.Child = $view
    $Cell.Slot = $Slot; $Cell.View = $view; $Cell.Root = $Slot
}

# ---- 두 칸짜리 표
function New-WtPlanTable([string]$Name) {
    $spec = $script:tables[$Name]
    $columns = if ($Name -ceq 'people') { @('Plan.Col.Role', '1*', '28') } else { @('2*', '3*', '28') }
    $root = [Windows.Controls.StackPanel]::new()
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Plan.TableHead'
    $grid = New-WtPlanGrid $columns
    for ($i = 0; $i -lt 2; $i++) { $label = New-WtText $spec.Heads[$i] 'Plan.TableHeadText'; [Windows.Controls.Grid]::SetColumn($label, $i); [void]$grid.Children.Add($label) }
    $action = $null
    if ($Name -ceq 'tests') {
        $action = New-WtButton '기본 프리셋 넣기' -Kind Link; Set-WtStyle $action 'Plan.TableAction'
        [Windows.Controls.Grid]::SetColumn($action, 1); [Windows.Controls.Grid]::SetColumnSpan($action, 2)
        $action.Add_Click({ Invoke-WtPlanOn 'Act' 'preset', $null })
        [void]$grid.Children.Add($action)
    }
    $head.Child = $grid
    $rows = [Windows.Controls.StackPanel]::new()
    $add = New-WtPlanAddButton $spec.Add
    $add.Tag = $Name
    $add.Add_Click({ param($s, $e) Add-WtPlanTableRow ([string]$s.Tag) })
    foreach ($x in $head, $rows, $add) { [void]$root.Children.Add($x) }
    $script:form.Tables[$Name] = @{ Name = $Name; Spec = $spec; Columns = $columns; Root = $root; Rows = $rows; Add = $add; Action = $action; ById = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal) }
    $root
}
function New-WtPlanTableRow($Table, $Row) {
    $border = [Windows.Controls.Border]::new(); $border.Style = $script:styles['Plan.TableRow']
    $grid = New-WtPlanGrid $Table.Columns
    $keys = @()
    for ($i = 0; $i -lt 2; $i++) {
        $key = "$($Table.Name)/$($Row.id)/$($Table.Spec.Fields[$i])"; $keys += $key
        $cell = New-WtPlanCell $key @{ Label = $Table.Spec.Heads[$i]; Kind = 'one' }
        $box = [Windows.Controls.TextBox]::new()
        $role = $Table.Name -ceq 'people' -and -not $i
        $box.Style = $script:styles[$(if ($role) { 'Plan.Quiet.Role' } else { 'Plan.Quiet' })]
        Set-WtPlanCellBox $cell $box
        $element = $box
        if ($role) {
            $element = [Windows.Controls.Grid]::new()
            $pick = [Windows.Controls.Button]::new(); $pick.Style = $script:styles['Plan.RoleButton']; $pick.Tag = $cell; $pick.ToolTip = '구분 고르기 (F4)'
            $glyph = New-WtIcon 0xE70D; $glyph.Style = $script:styles['Plan.Chevron']; $pick.Content = $glyph
            $pick.Add_Click({ param($s, $e) Open-WtPlanRoleMenu $s.Tag })
            $cell.Button = $pick
            foreach ($x in $box, $pick) { [void]$element.Children.Add($x) }
        }
        $cell.Root = $element
        [Windows.Controls.Grid]::SetColumn($element, $i); [void]$grid.Children.Add($element)
    }
    $remove = [Windows.Controls.Button]::new(); $remove.Style = $script:styles['Plan.RowButton']; $remove.ToolTip = '행 삭제'; $remove.Tag = @{ Table = $Table.Name; Id = [string]$Row.id }
    $mark = New-WtIcon 0xE711; $mark.Style = $script:styles['Plan.SmallGlyph']; $remove.Content = $mark
    $remove.Add_Click({ param($s, $e) Remove-WtPlanTableRow $s.Tag.Table $s.Tag.Id })
    [Windows.Controls.Grid]::SetColumn($remove, 2); [void]$grid.Children.Add($remove)
    $border.Child = $grid
    $made = @{ Id = [string]$Row.id; Root = $border; Keys = $keys; Remove = $remove }
    $Table.ById[$made.Id] = $made
    $made
}
function Update-WtPlanTable([string]$Name) {
    $form = $script:form
    $table = $form.Tables[$Name]
    if (-not $table) { return }
    $source = Get-WtPlanRowsOf $form.Plan $Name
    $ids = [Collections.Generic.HashSet[string]]::new([string[]]@($source | ForEach-Object { [string]$_.id }), [StringComparer]::Ordinal)
    foreach ($id in @($table.ById.Keys)) {
        if ($ids.Contains($id)) { continue }
        $table.Rows.Children.Remove($table.ById[$id].Root)
        foreach ($key in $table.ById[$id].Keys) { [void]$form.Cells.Remove($key) }
        [void]$table.ById.Remove($id)
    }
    for ($i = 0; $i -lt $source.Count; $i++) {
        $row = $null
        if (-not $table.ById.TryGetValue($source[$i].id, [ref]$row)) { $row = New-WtPlanTableRow $table $source[$i] }
        $now = $table.Rows.Children.IndexOf($row.Root)
        if ($now -ne $i) { if ($now -ge 0) { $table.Rows.Children.RemoveAt($now) }; $table.Rows.Children.Insert($i, $row.Root) }
        for ($k = 0; $k -lt 2; $k++) { [Windows.Automation.AutomationProperties]::SetName($form.Cells[$row.Keys[$k]].Box, "$($table.Spec.Heads[$k]) $($i + 1)") }
        [Windows.Automation.AutomationProperties]::SetName($row.Remove, "$($i + 1)행 삭제")
        $row.Remove.Visibility = if ($form.ReadOnly) { 'Hidden' } else { 'Visible' }
    }
    $table.Add.Visibility = if ($form.ReadOnly) { 'Collapsed' } else { 'Visible' }
    if ($Name -ceq 'tests') { Update-WtPlanPreset }
}
function Update-WtPlanPreset {
    $form = $script:form
    $table = $form.Tables['tests']
    if (-not $table -or -not $form.Plan) { return }
    $missing = $false
    foreach ($preset in (Get-WtWorkplanTestPresets)) {
        $name = $preset.item -replace '\s', ''
        $same = @($form.Plan.tests | Where-Object { ([string]$_.item -replace '\s', '') -ceq $name })
        if (-not $same.Count -or @($same | Where-Object { [string]::IsNullOrWhiteSpace($_.expected) }).Count) { $missing = $true; break }
    }
    $table.Action.IsEnabled = $missing -and -not $form.ReadOnly
    $table.Action.ToolTip = if ($form.ReadOnly) { '읽기 전용 계획서입니다.' } elseif (-not $missing) { '기본 프리셋이 모두 들어 있습니다.' } else { $null }
}
function Add-WtPlanTableRow([string]$Name) {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Plan) { return }
    Invoke-WtPlanOn 'Act' 'rowAdd', $Name
    $rows = Get-WtPlanRowsOf $form.Plan $Name
    if ($rows.Count) { [void](Open-WtPlanCell "$Name/$($rows[$rows.Count - 1].id)/$($script:tables[$Name].Fields[0])") }
}
function Remove-WtPlanTableRow([string]$Name, [string]$Id) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $at = [array]::IndexOf(@((Get-WtPlanRowsOf $form.Plan $Name) | ForEach-Object { [string]$_.id }), $Id)
    Invoke-WtPlanOn 'Act' 'rowRemove', @{ Table = $Name; Id = $Id }
    $rows = Get-WtPlanRowsOf $form.Plan $Name
    if ($rows.Count) { [void](Open-WtPlanCell "$Name/$($rows[[Math]::Min([Math]::Max(0, $at), $rows.Count - 1)].id)/$($script:tables[$Name].Fields[0])") } else { [void]$form.Tables[$Name].Add.Focus() }
}
function Open-WtPlanRoleMenu($Cell) {
    if ($script:form.ReadOnly) { return }
    $now = if ($Cell.Box) { $Cell.Box.Text } else { '' }
    $menu = New-WtHomePinContextMenu
    foreach ($name in $script:roles) {
        [void]$menu.Items.Add((New-WtMenuItem $name {
                    param($v)
                    Invoke-WtPlanOn 'Act' 'set', @{ Key = $v.Key; Value = $v.Name }
                    [void](Open-WtPlanCell ($v.Key -replace '/role$', '/name'))
                } @{ Key = $Cell.Key; Name = $name } -Checked:($now -ceq $name)))
    }
    $Cell.Button.ContextMenu = $menu
    Open-WtButtonMenu $Cell.Button -Right
}

# ---- 고르기
function Select-WtPlanChoice($Cell, [string]$Value) {
    $form = $script:form
    $now = Get-WtPlanValueAt $form.Plan $Cell.Key
    $want = if ($now -ceq $Value -and -not $Cell.Keep) { '' } else { $Value }
    if ($form.ReadOnly -or $want -ceq $now) { Update-WtPlanCell $Cell; return }
    Invoke-WtPlanOn 'Act' 'set', @{ Key = $Cell.Key; Value = $want }
    if ($Cell.Key -ceq 'kind' -and $want -ceq '기타') { [void](Open-WtPlanCell 'kindText') }
    elseif ($Cell.Key -ceq 'extra/downtime' -and $want -and $want -cne '무중단' -and -not $form.Plan.extra.downtimeText) { [void](Open-WtPlanCell 'extra/downtimeText') }
}

# ---- 접힘 구역
function New-WtPlanFold([string]$Title) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.Fold'
    $grid = New-WtPlanGrid @('12', 'Plan.Col.Label', '1*', 'Auto'); $grid.MinHeight = 32
    $glyph = New-WtIcon 0xE76C; Set-WtStyle $glyph 'Plan.SmallGlyph'
    $name = New-WtText $Title 'Plan.FoldTitle'; [Windows.Controls.Grid]::SetColumn($name, 1)
    $sum = New-WtText '' 'Plan.FoldSum'; [Windows.Controls.Grid]::SetColumn($sum, 2)
    $bad = New-WtIcon 0xEB90; Set-WtStyle $bad 'Plan.StateIcon'; $bad.Margin = [Windows.Thickness]::new(0, 0, 12, 0); $bad.Visibility = 'Collapsed'; [Windows.Controls.Grid]::SetColumn($bad, 3)
    [Windows.Automation.AutomationProperties]::SetName($bad, '오류')
    foreach ($x in $glyph, $name, $sum, $bad) { [void]$grid.Children.Add($x) }
    $button.Content = $grid
    $button.Add_Click({ Set-WtPlanFold (-not $script:form.FoldOpen) -Scroll })
    @{ Root = $button; Title = $Title; Glyph = $glyph; Sum = $sum; Bad = $bad }
}
function Set-WtPlanFold([bool]$Open, [switch]$Scroll) {
    $form = $script:form
    if (-not $Open -and $form.Edit -and (Get-WtPlanPlaceOf $form.Edit.Cell.Key).Extra) { Close-WtPlanCell }
    $form.FoldOpen = $Open
    Update-WtPlanFold
    if (-not $Open) { return }
    Request-WtPlanMarks
    if (-not $Scroll) { return }
    $view = $form.Tabs['impact'].Scroll
    $view.UpdateLayout()
    $under = $form.FoldBody.TranslatePoint([Windows.Point]::new(0, $form.FoldBody.ActualHeight), $view).Y + 8 - $view.ViewportHeight
    if ($under -gt 0) { $view.ScrollToVerticalOffset($view.VerticalOffset + [Math]::Min($under, $form.Fold.Root.TranslatePoint([Windows.Point]::new(0, 0), $view).Y - 8)) }
}
function Update-WtPlanFold {
    $form = $script:form
    if (-not $form.Fold) { return }
    $open = $form.FoldOpen
    $form.FoldBody.Visibility = if ($open) { 'Visible' } else { 'Collapsed' }
    $form.Fold.Glyph.Text = [string][char]$(if ($open) { 0xE70D } else { 0xE76C })
    $form.Fold.Sum.Text = if ($open -or -not $form.Plan) { '' } else { Get-WtPlanExtraSummary $form.Plan }
    $errors = [int]$form.Errors['extra']
    $form.Fold.Bad.Visibility = if (-not $open -and $errors) { 'Visible' } else { 'Collapsed' }
    [Windows.Automation.AutomationProperties]::SetName($form.Fold.Root, "$($form.Fold.Title), $(if ($open) { '펼침' } else { '접힘' })$(if ($errors) { ", 오류 $errors" })")
}
function Get-WtPlanExtraSummary($Plan) {
    $extra = $Plan.extra
    $down = if ($extra.downtime -ceq '무중단') { '무중단' } else { "$(if ($extra.downtime) { $extra.downtime } elseif ($extra.downtimeText) { '중단' }) $($extra.downtimeText)".Trim() }
    $all = @(@($down, $(if ($extra.location) { $extra.location } else { $extra.locationText }), $(if ($extra.backup) { '백업 대상' }), $extra.requestNo, $(if ($extra.contacts) { '긴급 연락처' })) +
        @($extra.custom | ForEach-Object { if ($_.key) { $_.key } else { $_.value } }) | Where-Object { $_ -and ([string]$_).Trim() })
    ($all | Select-Object -First 3) -join ', ' | ForEach-Object { if ($all.Count -gt 3) { "$_ 외 $($all.Count - 3)건" } else { $_ } }
}

# ---- 계획서를 보인다
function Set-WtPlanForm($Plan, [switch]$ReadOnly, [hashtable]$Raw) {
    $form = $script:form
    if ($form.Edit) {
        $old = $form.Edit
        $old.Closed = $true; $old.Canceled = $true; $form.Edit = $null
        Hide-WtPlanSuggest
        if ($old.Cell.View) { $old.Cell.Box = $null; $old.Cell.Slot.Child = $old.Cell.View }
    }
    $form.ReadOnly = [bool]$ReadOnly
    $form.Raw = if ($Raw) { $Raw } else { @{} }
    $form.Bad = @{}; $form.Wrong = @{}; $form.Found = @{}; $form.Errors = @{}; $form.MarkWait.Clear(); $form.Current = ''; $form.Building = $false; $form.Built = 0; $form.ShownNumbers = $null; $form.ShownDates = ''
    if ($form.Steps) { $form.Steps.Children.Clear() }
    foreach ($id in @($form.Rows.Keys)) { foreach ($part in 'phase', 'title', 'time', 'who', 'lines') { [void]$form.Cells.Remove("steps/$id/$part") } }
    $form.Rows.Clear()
    foreach ($tab in $form.Tabs.Values) { $tab.Scroll.ScrollToTop(); $tab.Dot.Visibility = 'Collapsed' }
    $form.Plan = $Plan
    $form.AddStep.IsEnabled = $Plan -and -not $ReadOnly
    if ($null -eq $Plan) { $form.Tabs['steps'].Count.Text = ''; return }
    if (-not $ReadOnly) { Request-WtPlanEditor }
    Set-WtPlanFormPlan $Plan
    foreach ($id in 'info', 'steps', 'impact') { if ($form.Tabs[$id].Ready) { Update-WtPlanTab $id } }
}
function Set-WtPlanFormPlan($Plan) {
    $form = $script:form
    $form.Plan = $Plan
    $form.Numbers = Get-WtWorkplanNumbers $Plan
    $form.Ids = @(foreach ($step in $Plan.steps) { $step.id })
    $form.Tabs['steps'].Count.Text = [string]$Plan.steps.Count
}
function Update-WtPlanTab([string]$Id) {
    $form = $script:form
    if ($Id -ceq 'steps') { Update-WtPlanSteps; return }
    foreach ($name in $script:tables.Keys) { if ($script:tables[$name].Tab -ceq $Id) { Update-WtPlanTable $name } }
    foreach ($key in @($form.Cells.Keys)) { if ((Get-WtPlanPlaceOf $key).Tab -ceq $Id) { Update-WtPlanCell $form.Cells[$key] } }
    if ($Id -ceq 'impact') { Update-WtPlanFold }
}

function Update-WtPlanForm($Plan, [string[]]$Only) {
    $form = $script:form
    if ($Only) {
        Set-WtPlanFormPlan $Plan
        foreach ($key in $Only) {
            $cell = $null
            if ($form.Cells.TryGetValue($key, [ref]$cell)) {
                Update-WtPlanCell $cell
                if ($cell.Step) { $form.Rows[$cell.Step].Step = $Plan.steps[$form.Numbers[$cell.Step] - 1] }
            }
            if ($key.StartsWith('tests/')) { Update-WtPlanPreset } elseif ((Get-WtPlanPlaceOf $key).Extra) { Update-WtPlanFold }
        }
        if ($Only -ccontains 'kind' -or $Only -ccontains 'kindText') { Update-WtPlanHidden }
        return
    }
    if ($form.Edit -and $null -eq (Get-WtPlanValueAt $Plan $form.Edit.Cell.Key)) { Close-WtPlanCell -Silent }
    Set-WtPlanFormPlan $Plan
    foreach ($id in 'info', 'impact', 'steps') { if ($form.Tabs[$id].Ready) { Update-WtPlanTab $id } }
    if ($form.Current -and -not $form.Numbers.ContainsKey($form.Current)) { Set-WtPlanCurrent '' }
    if ($form.Edit) { Update-WtPlanSessionNumbers $form.Edit }
}

function Update-WtPlanHidden {
    $form = $script:form
    $plan = $form.Plan
    foreach ($pair in @('kindText', ($plan.fields.kind -ceq '기타' -or [string]$plan.fields.kindText)), @('extra/downtimeText', ($plan.extra.downtime -cne '무중단'))) {
        if ($form.Cells.ContainsKey($pair[0])) { $form.Cells[$pair[0]].Root.Visibility = if ($pair[1]) { 'Visible' } else { 'Collapsed' } }
    }
}

# ---- 단계 줄
function New-WtPlanStepRow($Step) {
    $form = $script:form
    $root = $script:styles['Plan.StepRow'].LoadContent()
    $row = @{ Id = [string]$Step.id; Root = $root; Step = $null; Text = ''; Ops = $root.FindName('Ops'); Command = $null; OpsReady = $false; Up = $null; Down = $null
        Mark = $root.FindName('Mark'); Turn = $root.FindName('Turn'); Number = $root.FindName('Number'); Phase = $root.FindName('Phase') }
    $root.Tag = $row
    $form.Rows[$row.Id] = $row
    $phase = New-WtPlanCell "steps/$($row.Id)/phase" @{ Label = '구간'; Kind = 'phase'; Plain = $true }
    $phase.Button = $row.Phase; $phase.Root = $row.Phase; $row.Phase.Tag = $phase
    $row.Phase.Add_Click({ param($s, $e) Open-WtPlanPhaseMenu $s.Tag })
    foreach ($part in 'title', 'time', 'who') {
        $cell = New-WtPlanCell "steps/$($row.Id)/$part" $script:stepSpecs[$part]
        $box = $root.FindName([string][char]::ToUpperInvariant($part[0]) + $part.Substring(1))
        Set-WtPlanCellBox $cell $box; $cell.Root = $box
    }
    $body = New-WtPlanCell "steps/$($row.Id)/lines" $script:stepSpecs['lines']
    Set-WtPlanCellView $body $root.FindName('Body') 'Plan.View.Quiet'
    $root.Add_MouseEnter({ param($s, $e) Initialize-WtPlanOps $s.Tag })
    $row
}
function Initialize-WtPlanOps($Row) {
    if ($Row.OpsReady -or $script:form.ReadOnly) { return }
    $Row.OpsReady = $true
    $panel = [Windows.Controls.Primitives.UniformGrid]::new(); $panel.Columns = 3
    foreach ($spec in @('up', 0xE74A, '위로 (Alt+↑)'), @('down', 0xE74B, '아래로 (Alt+↓)'), @('remove', 0xE74D, '단계 삭제'), @('command', 0xE756, '명령어 줄로 바꾸기'), @('insert', 0xE910, '자리표 (@)'), @('add', 0xE710, '아래에 단계 추가')) {
        $button = [Windows.Controls.Button]::new(); $button.Style = $script:styles['Plan.StepButton']
        $glyph = New-WtIcon $spec[1]; $glyph.Style = $script:styles['Plan.CellGlyph']; $button.Content = $glyph
        $button.ToolTip = $spec[2]; [Windows.Automation.AutomationProperties]::SetName($button, $spec[2]); $button.Tag = @{ Id = $Row.Id; What = $spec[0] }
        $button.Add_Click({ param($s, $e) Invoke-WtPlanStepButton $s $s.Tag.Id $s.Tag.What })
        [void]$panel.Children.Add($button)
        switch ($spec[0]) { 'up' { $Row.Up = $button } 'down' { $Row.Down = $button } 'command' { $Row.Command = $button } }
    }
    $Row.Ops.Child = $panel
    Update-WtPlanOps $Row
}
function Update-WtPlanOps($Row) {
    if (-not $Row.OpsReady) { return }
    $number = $script:form.Numbers[$Row.Id]
    $Row.Up.IsEnabled = $number -gt 1
    $Row.Down.IsEnabled = $number -lt $script:form.Plan.steps.Count
}
function Invoke-WtPlanStepButton($Button, [string]$Id, [string]$What) {
    switch ($What) {
        'up' { Invoke-WtPlanOn 'Act' 'shift', @($Id, -1) }
        'down' { Invoke-WtPlanOn 'Act' 'shift', @($Id, 1) }
        'remove' { Invoke-WtPlanOn 'Act' 'remove', $Id }
        'add' { Invoke-WtPlanOn 'Act' 'insert', @{ After = $Id } }
        { $_ -in 'command', 'insert' } {
            $edit = $script:form.Edit
            $key = "steps/$Id/lines"
            if (-not $edit -or ($edit.Cell.Key -cne $key -and -not ($What -eq 'insert' -and $edit.Cell.Step -ceq $Id -and $edit.Cell.Tokens))) { if (-not (Open-WtPlanCell $key)) { return } }
            if ($What -eq 'command') { Switch-WtPlanLineCommand } else { Open-WtPlanInsertMenu $Button }
        }
    }
}

function Update-WtPlanSteps {
    $form = $script:form
    $plan = $form.Plan
    foreach ($id in @($form.Rows.Keys)) {
        if ($form.Numbers.ContainsKey($id)) { continue }
        $form.Steps.Children.Remove($form.Rows[$id].Root)
        [void]$form.Rows.Remove($id)
        foreach ($part in 'phase', 'title', 'time', 'who', 'lines') { [void]$form.Cells.Remove("steps/$id/$part") }
    }
    $form.NoSteps.Visibility = if ($plan.steps.Count) { 'Collapsed' } else { 'Visible' }
    $form.StepEnd.Visibility = if ($form.ReadOnly) { 'Collapsed' } else { 'Visible' }
    $first = -not $form.Rows.Count
    $limit = if ($first) { [Math]::Min($script:firstRows, $plan.steps.Count) } else { $plan.steps.Count }
    $dates = "$($plan.schedule.startDate)|$($plan.schedule.endDate)|$($plan.schedule.preDate)"
    $datesMoved = $form.ShownDates -cne $dates
    $was = $form.ShownNumbers
    $numbersMoved = -not $was -or $was.Count -ne $form.Numbers.Count
    if (-not $numbersMoved) { foreach ($id in $form.Numbers.Keys) { if (-not $was.ContainsKey($id) -or $was[$id] -ne $form.Numbers[$id]) { $numbersMoved = $true; break } } }
    for ($i = 0; $i -lt $limit; $i++) {
        $step = $plan.steps[$i]
        $row = $null
        if (-not $form.Rows.TryGetValue($step.id, [ref]$row)) { $row = New-WtPlanStepRow $step }
        $now = $form.Steps.Children.IndexOf($row.Root)
        if ($now -gt $i -and $form.Edit -and $form.Edit.Cell.Step -ceq $step.id) {
            while (-not [object]::ReferenceEquals($form.Steps.Children[$i], $row.Root)) { $form.Steps.Children.RemoveAt($i) }
        } elseif ($now -ne $i) {
            if ($now -ge 0) { $form.Steps.Children.RemoveAt($now) }
            $form.Steps.Children.Insert($i, $row.Root)
        }
        Update-WtPlanStepHead $row $step $i
        $same = [object]::ReferenceEquals($row.Step, $step)
        foreach ($part in 'title', 'time', 'who', 'lines') {
            $cell = $form.Cells["steps/$($step.id)/$part"]
            if (-not $same -or ($numbersMoved -and $cell.HasRef) -or ($datesMoved -and $cell.HasDate)) { Update-WtPlanCell $cell }
        }
        $row.Step = $step
    }
    $form.Built = $limit
    $form.ShownNumbers = $form.Numbers; $form.ShownDates = $dates
    $form.Building = $limit -lt $plan.steps.Count
    if ($form.Building) { Request-WtPlanBuild }
}
function Update-WtPlanStepHead($Row, $Step, [int]$Index) {
    $turn = $Index -gt 0 -and $script:form.Plan.steps[$Index - 1].phase -cne $Step.phase
    $text = "$($Index + 1) $($Step.phase) $turn"
    if ($Row.Text -cne $text) {
        $Row.Text = $text
        $Row.Number.Text = [string]($Index + 1)
        $Row.Phase.Content = $Step.phase
        $Row.Turn.Visibility = if ($turn) { 'Visible' } else { 'Collapsed' }
        [Windows.Automation.AutomationProperties]::SetName($Row.Phase, "$($Index + 1)단계 구간 $($Step.phase)")
        foreach ($part in 'title', 'time', 'who', 'lines') {
            $cell = $script:form.Cells["steps/$($Step.id)/$part"]
            foreach ($element in $cell.Box, $cell.View) { if ($element) { [Windows.Automation.AutomationProperties]::SetName($element, "$($Index + 1)단계 $($cell.Label)") } }
        }
    }
    $Row.Phase.IsEnabled = -not $script:form.ReadOnly
    Update-WtPlanOps $Row
}
function Request-WtPlanBuild { [void]$script:form.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Step-WtPlanBuild }) }
function Add-WtPlanNextStep {
    $form = $script:form
    $step = $form.Plan.steps[$form.Built]
    $row = New-WtPlanStepRow $step
    Update-WtPlanStepHead $row $step $form.Built
    foreach ($part in 'title', 'time', 'who', 'lines') { Update-WtPlanCell $form.Cells["steps/$($step.id)/$part"] }
    $row.Step = $step
    [void]$form.Steps.Children.Add($row.Root)
    $form.Built++
}
function Step-WtPlanBuild {
    $form = $script:form
    if (-not $form.Building -or $null -eq $form.Plan) { return }
    $budget = Get-WtUiWorkBudget
    $watch = [Diagnostics.Stopwatch]::StartNew()
    do {
        if ($form.Built -ge $form.Plan.steps.Count) { $form.Building = $false; return }
        Add-WtPlanNextStep
    } while ($watch.ElapsedMilliseconds -lt $budget.Milliseconds)
    Request-WtPlanBuild
}
function Complete-WtPlanBuild {
    $form = $script:form
    if ($null -eq $form.Plan) { return }
    Initialize-WtPlanTab 'steps'
    while ($form.Building -and $form.Built -lt $form.Plan.steps.Count) { Add-WtPlanNextStep }
    $form.Building = $false
}
function Get-WtPlanCell([string]$Key) {
    $form = $script:form
    if (-not $Key -or $null -eq $form.Plan) { return }
    $cell = $null
    if ($form.Cells.TryGetValue($Key, [ref]$cell)) { return $cell }
    $tab = (Get-WtPlanPlaceOf $Key).Tab
    Initialize-WtPlanTab $tab
    if ($tab -ceq 'steps') { Complete-WtPlanBuild }
    if ($form.Cells.TryGetValue($Key, [ref]$cell)) { $cell }
}

# ---- 칸 그리기
function Get-WtPlanBoxText($Cell) {
    $form = $script:form
    if ($Cell.Kind -in 'date', 'time' -and $form.Raw.ContainsKey($Cell.Key)) { return [string]$form.Raw[$Cell.Key] }
    $value = Get-WtPlanValueAt $form.Plan $Cell.Key
    if ($Cell.Kind -eq 'lines') { $value = @($value | ForEach-Object { [string]$_.text }) -join "`n" }
    if ($Cell.Tokens -and $value.Contains('{단계:')) { return (ConvertTo-WtWorkplanEdit -Plan $form.Plan -Text $value).Text }
    [string]$value
}
function Update-WtPlanCell($Cell) {
    $form = $script:form
    if ($form.Edit -and [object]::ReferenceEquals($form.Edit.Cell, $Cell)) { return }
    switch ($Cell.Kind) {
        'phase' { return }
        'choice' {
            $value = Get-WtPlanValueAt $form.Plan $Cell.Key
            foreach ($button in $Cell.Choice) { $button.IsChecked = $button.Tag.Value -ceq $value; $button.IsEnabled = -not $form.ReadOnly }
            Update-WtPlanHidden
            return
        }
        { $_ -in 'many', 'lines' } { Update-WtPlanView $Cell; return }
    }
    $text = Get-WtPlanBoxText $Cell
    $Cell.HasRef = $Cell.Tokens -and $text.Contains('단계}')
    $Cell.HasDate = $false
    if ($Cell.Box.IsReadOnly -ne $form.ReadOnly) { $Cell.Box.IsReadOnly = $form.ReadOnly }
    if ($Cell.Box.Text.Replace("`r`n", "`n") -cne $text) { Set-WtPlanBoxText $Cell.Box $text }
    if ($Cell.Weekday) { Update-WtPlanWeekday $Cell }
    if ($Cell.Kind -in 'date', 'time') { Update-WtPlanBoxError $Cell } else { $Cell.Box.ToolTip = if ($text.Length -gt 8) { $text } else { $null } }   # 칸보다 길 때만 열린다
    if ($Cell.Key -ceq 'kindText') { Update-WtPlanHidden }
    Request-WtPlanMarks $Cell
}
function Set-WtPlanBoxText($Box, [string]$Text) {
    $form = $script:form
    $form.Filling = $true
    try { $Box.IsUndoEnabled = $false; $Box.Text = $Text.Replace("`n", "`r`n"); $Box.IsUndoEnabled = $true } finally { $form.Filling = $false }
    $form.Draws++
}

function Get-WtPlanStoredLines($Cell) {
    $value = Get-WtPlanValueAt $script:form.Plan $Cell.Key
    if ($Cell.Kind -eq 'lines') { return , @($value | ForEach-Object { [string]$_.text }) }
    , ([string]$value).Split("`n")
}
function Update-WtPlanView($Cell) {
    $form = $script:form
    $Cell.View.Focusable = -not $form.ReadOnly
    $lines = Get-WtPlanStoredLines $Cell
    $text = $lines -join "`n"
    $source = if ($Cell.Kind -eq 'lines') { Get-WtPlanValueAt $form.Plan $Cell.Key }
    $Cell.HasRef = $text.Contains('{단계:')
    $Cell.HasDate = $text.Contains('일}') -or $text.Contains('일8}') -or $text.Contains('년}') -or $text.Contains('{요일}')
    $sign = $text
    if ($Cell.HasDate) { $sign += "|$($form.Plan.schedule.startDate),$($form.Plan.schedule.endDate),$($form.Plan.schedule.preDate)" }
    if ($Cell.HasRef) { foreach ($match in $script:stepRef.Matches($text)) { $id = $match.Groups[1].Value; $sign += "|$(if ($form.Numbers.ContainsKey($id)) { $form.Numbers[$id] } else { '-' })" } }
    foreach ($line in $source) { if ($line.command -is [bool]) { $sign += "|$($line.text.Length)$($line.command)" } }
    foreach ($range in @($form.Bad[$Cell.Key]) + @($form.Found[$Cell.Key])) { if ($range) { $sign += "|$($range -join ':')" } }
    if ($Cell.Sign -ceq $sign) { return }
    $Cell.Sign = $sign
    $form.Draws++
    if (-not $text.Length) {
        $hint = [Windows.Controls.TextBlock]::new(); $hint.Style = $script:styles['Plan.Empty']; $hint.Text = $Cell.Hint
        $Cell.View.Content = $hint
        return
    }
    $panel = [Windows.Controls.StackPanel]::new()
    $block = $null; $mode = ''
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $want = if ($Cell.Kind -eq 'lines' -and (Test-WtPlanCommandLine $source[$i] $lines[$i])) { 'Plan.Code' } else { 'Plan.Text' }
        if ($want -cne $mode) {
            $mode = $want
            $block = [Windows.Controls.TextBlock]::new(); $block.Style = $script:styles[$want]
            if ($want -ceq 'Plan.Code') { $box = [Windows.Controls.Border]::new(); $box.Style = $script:styles['Plan.Command']; $box.Child = $block; [void]$panel.Children.Add($box) } else { [void]$panel.Children.Add($block) }
        } else { [void]$block.Inlines.Add([Windows.Documents.LineBreak]::new()) }
        Add-WtPlanRuns $block $lines[$i] $Cell $i
    }
    $Cell.View.Content = $panel
}
function Add-WtPlanRuns($Block, [string]$Text, $Cell, [int]$Line) {
    $form = $script:form
    $marks = @(foreach ($range in $form.Bad[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), 'Plan.Run.Bad') } })
    $marks += @(foreach ($range in $form.Found[$Cell.Key]) { if ($range[0] -eq $Line) { , @($range[1], ($range[1] + $range[2]), $(if ($range[3]) { 'Plan.Run.FoundNow' } else { 'Plan.Run.Found' })) } })
    $pieces = if ($Text.Contains('{') -or $Text.Contains('[')) { Split-WtWorkplanText $Text $form.Plan $form.Numbers } else { [pscustomobject]@{ Kind = 'text'; Text = $Text; Raw = $Text } }
    $at = 0
    foreach ($piece in $pieces) {
        $end = $at + $piece.Raw.Length
        if ($piece.Kind -cnotin 'text', 'blank') {
            $run = [Windows.Documents.Run]::new($piece.Text)
            $run.Style = $script:styles[$(switch ($piece.Kind) { 'site' { 'Plan.Run.Site' } 'missing' { 'Plan.Run.Bad' } default { 'Plan.Run.Chip' } })]
            $run.Tag = @($Line, $at, $piece.Raw.Length, $piece.Kind)
            [void]$Block.Inlines.Add($run)
        } else {
            $from = $at
            if ($from -eq $end) { $run = [Windows.Documents.Run]::new(''); $run.Tag = @($Line, 0, 0, 'text'); [void]$Block.Inlines.Add($run) }
            while ($from -lt $end) {
                $to = $end; $style = if ($piece.Kind -ceq 'blank') { 'Plan.Run.Blank' } else { '' }
                foreach ($mark in $marks) {
                    if ($mark[1] -le $from -or $mark[0] -ge $end) { continue }
                    if ($mark[0] -gt $from) { $to = [Math]::Min($to, $mark[0]); continue }
                    $style = $mark[2]; $to = [Math]::Min($to, $mark[1])
                }
                $run = [Windows.Documents.Run]::new($Text.Substring($from, $to - $from))
                if ($style) { $run.Style = $script:styles[$style] }
                $run.Tag = if ($piece.Kind -ceq 'blank') { @($Line, $at, $piece.Raw.Length, 'blank') } else { @($Line, $from, ($to - $from), 'text') }
                [void]$Block.Inlines.Add($run)
                $from = $to
            }
        }
        $at = $end
    }
}

# ---- 날짜와 시각
function Get-WtPlanAnchor([string]$Key) { if ($Key -cne 'schedule/startDate') { $script:form.Plan.schedule.startDate } }
function Read-WtPlanWhen($Cell, [string]$Text, [datetime]$Today = (Get-WtPlanFormToday)) {
    if ($Cell.Kind -eq 'date') {
        $read = ConvertFrom-WtWorkplanDateInput $Text $Today (Get-WtPlanAnchor $Cell.Key)
        return @{ Empty = $read.Empty; Value = $(if ($null -ne $read.Date) { ConvertTo-WtDateText $read.Date }); Shaped = $read.Shaped; Date = $read.Date }
    }
    $clean = $Text.Trim()
    @{ Empty = -not $clean.Length; Value = $(if ($clean.Length) { ConvertFrom-WtWorkplanTimeInput $clean }); Shaped = $false; Date = $null }
}
function Get-WtPlanWhenProblem($Cell, [string]$Text) {
    if ($Cell.Kind -eq 'time') { return '시각은 09:00처럼 입력하세요.' }
    if ((ConvertFrom-WtWorkplanDateInput $Text (Get-WtPlanFormToday)).Shaped) { '없는 날짜입니다.' } else { '날짜가 아닙니다. 예: 2026-12-29' }
}
function Update-WtPlanWeekday($Cell) {
    $day = (Read-WtPlanWhen $Cell $Cell.Box.Text).Date
    $Cell.Weekday.Text = if ($null -ne $day) { "($(Format-WtDate $day 'ddd'))" } else { '' }
}
function Update-WtPlanBoxError($Cell, [string]$Problem = '') {
    $form = $script:form
    if (-not $Problem) { $Problem = if ($form.Raw.ContainsKey($Cell.Key)) { Get-WtPlanWhenProblem $Cell $form.Raw[$Cell.Key] } else { [string]$form.Wrong[$Cell.Key] } }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Cell.Box, $(if ($Problem) { '오류' } else { '' }))
    $Cell.Box.ToolTip = if ($Problem) { $Problem } else { $null }
}

# ---- 확인과 찾기의 표시
function Set-WtPlanFormIssues([object[]]$Issues) {
    $form = $script:form
    if (-not $form.Plan) { return }
    $bad = @{}; $wrong = @{}; $errors = @{ info = $form.Raw.Count; steps = 0; impact = 0; extra = 0 }
    foreach ($issue in $Issues) {
        if ($issue.Level -cne 'error') { continue }
        $errors[[string]$issue.Tab]++
        if ($issue.Section -ceq 'extra') { $errors['extra']++ }
        if ($null -eq $issue.Start) { if (Get-WtPlanValueAt $form.Plan $issue.Key) { $wrong[[string]$issue.Key] = [string]$issue.Text }; continue }
        if ($issue.Length -le 0) { continue }
        if (-not $bad.ContainsKey($issue.Key)) { $bad[$issue.Key] = [Collections.Generic.List[object]]::new() }
        $bad[$issue.Key].Add(@([int]$issue.Line, [int]$issue.Start, [int]$issue.Length))
    }
    foreach ($key in @($bad.Keys)) { $bad[$key] = @($bad[$key] | Sort-Object { $_[0] }, { $_[1] }) }
    $old = @($form.Bad.Keys) + @($form.Wrong.Keys)
    $form.Bad = $bad; $form.Wrong = $wrong; $form.Errors = $errors
    foreach ($key in @($old + @($bad.Keys) + @($wrong.Keys) | Sort-Object -Unique)) { $cell = $null; if ($form.Cells.TryGetValue($key, [ref]$cell)) { Update-WtPlanCell $cell } }
    Update-WtPlanTabDots
    Update-WtPlanFold
}
function Update-WtPlanTabDots {
    $form = $script:form
    foreach ($id in $script:tabNames.Keys) {
        $count = [int]$form.Errors[$id]
        $shown = $form.Plan -and $count -and $form.Tab -cne $id
        $form.Tabs[$id].Dot.Visibility = if ($shown) { 'Visible' } else { 'Collapsed' }
        $form.Tabs[$id].Button.ToolTip = if ($shown) { "오류 ${count}건" } else { $null }
        [Windows.Automation.AutomationProperties]::SetName($form.Tabs[$id].Button, "$($script:tabNames[$id])$(if ($shown) { ", 오류 ${count}건" })")
    }
}

function Set-WtPlanFormFound([object[]]$Hits, [int]$At) {
    $form = $script:form
    $found = @{}
    for ($i = 0; $i -lt $Hits.Count; $i++) {
        $hit = $Hits[$i]
        if (-not $found.ContainsKey($hit.Key)) { $found[$hit.Key] = [Collections.Generic.List[object]]::new() }
        $list = $found[$hit.Key]
        $last = $null
        if ($list.Count) { $last = $list[$list.Count - 1] }
        if ($i -ne $At -and $last -and -not $last[3] -and $last[0] -eq $hit.Line -and $last[1] + $last[2] -eq $hit.Start) { $last[2] += $hit.Length; continue }
        $list.Add(@([int]$hit.Line, [int]$hit.Start, [int]$hit.Length, ($i -eq $At)))
    }
    $keys = @(@($form.Found.Keys) + @($found.Keys) | Sort-Object -Unique)
    $form.Found = $found
    foreach ($key in $keys) {
        $cell = $null
        if (-not $form.Cells.TryGetValue($key, [ref]$cell)) { continue }
        switch ($cell.Kind) {
            { $_ -in 'choice', 'phase' } {
                $style = if (-not $found.ContainsKey($key)) { '' } elseif (@($found[$key] | Where-Object { $_[3] }).Count) { 'Doc.FoundNow' } else { 'Doc.Found' }
                $part = if ($cell.Kind -eq 'phase') { [Windows.Controls.Control]::BackgroundProperty } else { [Windows.Controls.Border]::BackgroundProperty }
                if ($style) { $cell.Root.SetResourceReference($part, $style) } else { $cell.Root.ClearValue($part) }
            }
            { $_ -in 'many', 'lines' } { Update-WtPlanCell $cell }
            default { Request-WtPlanMarks $cell }
        }
    }
}

# ---- 글 뒤의 바탕(Marks): 자리표, 빈칸, 오류, 찾은 자리, 고치는 상세 내용의 명령 줄
function Request-WtPlanMarks($Cell) {
    $form = $script:form
    if ($Cell) {
        if (-not $Cell.Box) { return }
        $text = $Cell.Box.Text
        if (-not $Cell.Marked -and -not $form.Bad.ContainsKey($Cell.Key) -and -not $form.Found.ContainsKey($Cell.Key) -and $Cell.Kind -ne 'lines' -and -not ($Cell.Tokens -and ($text.Contains('{') -or $text.Contains('[')))) { return }
        [void]$form.MarkWait.Add($Cell.Key)
    }
    if ($form.MarksAsked -or -not $form.MarkWait.Count) { return }
    $form.MarksAsked = $true
    $priority = if ($form.Edit -and $form.Edit.Composing) { [Windows.Threading.DispatcherPriority]::Loaded } else { [Windows.Threading.DispatcherPriority]::DataBind }
    [void]$form.Root.Dispatcher.BeginInvoke($priority, [Action]{ Complete-WtPlanMarks })
}
function Complete-WtPlanMarks {
    $form = $script:form
    $form.MarksAsked = $false
    if (-not $form.Root.IsVisible -or -not $form.Plan) { return }
    if (-not ($form.Edit -and $form.Edit.Composing)) { $form.Root.UpdateLayout() }
    foreach ($key in @($form.MarkWait)) {
        $cell = $null
        if (-not $form.Cells.TryGetValue($key, [ref]$cell) -or -not $cell.Box) { [void]$form.MarkWait.Remove($key); continue }
        if (-not $cell.Box.IsVisible) { continue }
        [void]$form.MarkWait.Remove($key)
        Update-WtPlanMarks $cell
    }
}
function Update-WtPlanMarks($Cell) {
    $form = $script:form
    $box = $Cell.Box
    if (-not $Cell.Marks) { $Cell.Marks = $box.Template.FindName('Marks', $box) }
    $canvas = $Cell.Marks
    if (-not $canvas) { return }
    $session = if ($form.Edit -and [object]::ReferenceEquals($form.Edit.Cell, $Cell)) { $form.Edit }
    $text = $box.Text
    $ranges = [Collections.Generic.List[object]]::new()
    $used = 0
    try {
        if ($Cell.Kind -eq 'lines' -and $session) { $used = Update-WtPlanCommandMarks $session $canvas }
        if ($Cell.Tokens -and ($text.Contains('{') -or $text.Contains('['))) {
            $edit = if ($session -and $session.Edit) { $session.Edit } else { [pscustomobject]@{ Ids = $form.Ids } }
            foreach ($token in (Find-WtWorkplanEditTokens $edit $text)) {
                $ranges.Add(@($token.Start, $token.Length, $(switch ($token.Kind) { 'blank' { 'Plan.Mark.Blank' } 'site' { 'Plan.Mark.Site' } 'missing' { 'Plan.Mark.Bad' } default { 'Plan.Mark.Chip' } })))
            }
        }
        if (-not $session -or -not $session.Touched) {
            foreach ($range in $form.Bad[$Cell.Key]) { $from = Get-WtPlanBoxIndex $Cell $range[0] $range[1]; $ranges.Add(@($from, ((Get-WtPlanBoxIndex $Cell $range[0] ($range[1] + $range[2]) -After) - $from), 'Plan.Mark.Bad')) }
            foreach ($range in $form.Found[$Cell.Key]) { $from = Get-WtPlanBoxIndex $Cell $range[0] $range[1]; $ranges.Add(@($from, ((Get-WtPlanBoxIndex $Cell $range[0] ($range[1] + $range[2]) -After) - $from), $(if ($range[3]) { 'Plan.Mark.FoundNow' } else { 'Plan.Mark.Found' }))) }
        }
        foreach ($range in $ranges) {
            $from = $range[0]; $end = $range[0] + $range[1]
            while ($from -lt $end) {
                $line = $box.GetLineIndexFromCharacterIndex($from)
                $stop = [Math]::Min($end, $box.GetCharacterIndexFromLineIndex($line) + $box.GetLineLength($line))
                if ($stop -le $from) { break }
                $left = $box.GetRectFromCharacterIndex($from)
                $right = $box.GetRectFromCharacterIndex($stop - 1, $true)
                if ($left.IsEmpty -or $right.IsEmpty) { $used = 0; $ranges.Clear(); break }
                $x = [Math]::Max(2, $left.X - 1)
                $wide = [Math]::Min($box.ActualWidth - 2, $right.X + 1) - $x
                if ($wide -gt 0) { Set-WtPlanMark $canvas $used $range[2] $x $left.Y $wide $left.Height; $used++ }
                $from = $stop
            }
            if (-not $ranges.Count) { break }
        }
    } catch { $used = 0 }
    if ($used -lt $canvas.Children.Count) { $canvas.Children.RemoveRange($used, $canvas.Children.Count - $used) }
    $Cell.Marked = $used -gt 0
}
function Set-WtPlanMark($Canvas, [int]$Index, [string]$Style, [double]$X, [double]$Y, [double]$Width, [double]$Height) {
    $mark = if ($Index -lt $Canvas.Children.Count) { $Canvas.Children[$Index] } else { $fresh = [Windows.Controls.Border]::new(); [void]$Canvas.Children.Add($fresh); $fresh }
    $mark.Style = $script:styles[$Style]
    $mark.Width = $Width; $mark.Height = $Height
    [Windows.Controls.Canvas]::SetLeft($mark, $X); [Windows.Controls.Canvas]::SetTop($mark, $Y)
}
function Update-WtPlanCommandMarks($Session, $Canvas) {
    $box = $Session.Box
    $used = 0; $at = 0; $top = -1.0; $bottom = 0.0; $index = 0
    foreach ($line in $box.Text.Split("`n")) {
        $clean = $line.TrimEnd("`r")
        $isCommand = Test-WtPlanSessionCommand $Session $index $clean
        if ($isCommand) {
            $head = $box.GetRectFromCharacterIndex($at); $tail = $box.GetRectFromCharacterIndex($at + $clean.Length)
            if (-not $head.IsEmpty -and -not $tail.IsEmpty) { if ($top -lt 0) { $top = $head.Y }; $bottom = $tail.Bottom }
        } elseif ($top -ge 0) { Set-WtPlanMark $Canvas $used 'Plan.Mark.Command' 4 $top ([Math]::Max(0, $box.ActualWidth - 8)) ($bottom - $top); $used++; $top = -1.0 }
        $at += $line.Length + 1; $index++
    }
    if ($top -ge 0) { Set-WtPlanMark $Canvas $used 'Plan.Mark.Command' 4 $top ([Math]::Max(0, $box.ActualWidth - 8)) ($bottom - $top); $used++ }
    $used
}
function Test-WtPlanSessionCommand($Session, [int]$Index, [string]$Text) {
    $source = if ($Index -lt $Session.Objects.Count) { $Session.Objects[$Index] }
    Test-WtPlanCommandLine $source $(if ($Text.Contains('{')) { $script:draftRef.Replace($Text, ' ') } else { $Text })
}

# ---- 글의 자리
function Get-WtPlanBoxIndex($Cell, [int]$Line, [int]$Offset, [switch]$After) {
    $stored = if ($Cell.Kind -in 'date', 'time') { , $Cell.Box.Text } else { Get-WtPlanStoredLines $Cell }
    $shown = $Cell.Box.Text -split "`r`n"
    $row = [Math]::Max(0, [Math]::Min($Line, $shown.Count - 1))
    $index = 0
    for ($i = 0; $i -lt $row; $i++) { $index += $shown[$i].Length + 2 }
    $inLine = if ($row -lt $stored.Count -and $Cell.Tokens) { ConvertTo-WtWorkplanEditOffset $stored[$row] $Offset $script:form.Numbers -After:$After } else { $Offset }
    $index + [Math]::Max(0, [Math]::Min($inLine, $shown[$row].Length))
}
function Get-WtPlanHit($Cell, [Windows.Point]$Point) {
    if ($Cell.View.Content -isnot [Windows.Controls.Panel]) { return }
    $best = $null; $bestGap = [double]::PositiveInfinity
    foreach ($child in $Cell.View.Content.Children) {
        $block = if ($child -is [Windows.Controls.Border]) { $child.Child } else { $child }
        try { $at = $Cell.View.TranslatePoint($Point, $block) } catch { return }
        $gap = if ($at.Y -lt 0) { - $at.Y } elseif ($at.Y -gt $block.ActualHeight) { $at.Y - $block.ActualHeight } else { 0 }
        if ($gap -lt $bestGap) { $best = @{ Block = $block; Point = $at }; $bestGap = $gap }
    }
    if (-not $best) { return }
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

# ---- 요소 찾기
function Get-WtPlanParent($Node) {
    $parent = if ($Node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($Node) }
    if (-not $parent -and $Node -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($Node) }
    $parent
}
function Find-WtPlanStepId($Element) {
    $node = $Element
    while ($node) {
        if ($node -is [Windows.Controls.Border] -and $node.Tag -is [hashtable] -and $node.Tag.ContainsKey('Phase')) { return [string]$node.Tag.Id }
        $node = Get-WtPlanParent $node
    }
    ''
}
function Find-WtPlanCell($Element) {
    $node = $Element
    while ($node) {
        if (($node -is [Windows.Controls.TextBox] -or $node -is [Windows.Controls.Button]) -and $node.Tag -is [hashtable]) {
            if ($node.Tag.ContainsKey('Kind')) { return $node.Tag }
            if ($node.Tag.ContainsKey('Cell') -and $node.Tag.ContainsKey('Box')) { return $node.Tag.Cell }
        }
        $node = Get-WtPlanParent $node
    }
}
function Get-WtPlanBoxSession($Box) {
    if ($Box -isnot [Windows.Controls.TextBox] -or $Box.Tag -isnot [hashtable]) { return }
    if ($Box.Tag.ContainsKey('Box') -and $Box.Tag.ContainsKey('Cell')) { return $Box.Tag }
    $edit = $script:form.Edit
    if ($edit -and [object]::ReferenceEquals($edit.Box, $Box)) { $edit }
}
function Test-WtPlanOwnBox($Element) { $Element -is [Windows.Controls.TextBox] -and $Element.Tag -is [hashtable] -and ($Element.Tag.ContainsKey('Kind') -or $Element.Tag.ContainsKey('Cell')) }

function Set-WtPlanCurrent([string]$Id) {
    $form = $script:form
    if ($form.Current -ceq $Id) { return }
    foreach ($pair in @($form.Current, 'Collapsed'), @($Id, 'Visible')) { if ($pair[0] -and $form.Rows.ContainsKey($pair[0])) { $form.Rows[$pair[0]].Mark.Visibility = $pair[1] } }
    $form.Current = $Id
    if ($Id -and $form.Rows.ContainsKey($Id)) { Initialize-WtPlanOps $form.Rows[$Id] }
    Invoke-WtPlanOn 'Step' $Id
}
function Add-WtPlanStepHere {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Plan) { return }
    Invoke-WtPlanOn 'Act' 'insert', $(if ($form.Current -and $form.Numbers.ContainsKey($form.Current)) { @{ After = $form.Current } } else { $form.Plan.steps.Count })
}

# ---- 가기
<#
그 칸으로 간다. 확인 줄, 단계 목차, 찾기, 실행 취소, 끝내기 묻기가 모두 이 함수를 쓴다.
탭 전환 → 접힌 확장 항목 펼침 → 스크롤 → 칸을 열고 그 자리의 글을 고른다. 갔으면 $true
  -At: @{ Line; Offset; Select } 저장한 글의 자리(Select만큼 고름), 'all' 모두 고름, 없으면 글 끝에 커서
  -Look: 보이게만 하고 포커스는 그대로 둔다 (찾기)
#>
function Show-WtPlanTarget([string]$Key, $At, [switch]$Look) {
    $form = $script:form
    if ($null -eq $form.Plan) { return $false }
    if ($script:tables.Contains($Key)) {
        Show-WtPlanTab $script:tables[$Key].Tab
        if ($Key -ceq 'custom' -and -not $form.FoldOpen) { Set-WtPlanFold $true }
        Show-WtPlanElement $form.Tables[$Key].Add
        if (-not $Look) { [void]$form.Tables[$Key].Add.Focus() }
        return $true
    }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { return $false }
    if (-not $Look -and -not $form.ReadOnly) { return Open-WtPlanCell $Key -At $At }
    Show-WtPlanPlace $cell $At
    if (-not $Look) { $element = if ($cell.Box) { $cell.Box } elseif ($cell.View) { $cell.View }; if ($element) { [void]$element.Focus() } }
    $true
}
function Show-WtPlanPlace($Cell, $At) {
    $form = $script:form
    $place = Get-WtPlanPlaceOf $Cell.Key
    Show-WtPlanTab $place.Tab
    if ($place.Extra -and -not $form.FoldOpen) { Set-WtPlanFold $true }
    if ($Cell.Step) { Set-WtPlanCurrent $Cell.Step }
    $element = $Cell.Root
    $range = $null
    if ($Cell.View -and -not $Cell.Box -and $At -is [hashtable]) {
        $form.Root.UpdateLayout()
        $range = Get-WtPlanRunRect $Cell ([int]$At.Line) ([int]$At.Offset)
    }
    Show-WtPlanElement $element $range
}
function Get-WtPlanRunRect($Cell, [int]$Line, [int]$Offset) {
    if ($Cell.View.Content -isnot [Windows.Controls.Panel]) { return }
    foreach ($child in $Cell.View.Content.Children) {
        $block = if ($child -is [Windows.Controls.Border]) { $child.Child } else { $child }
        foreach ($run in $block.Inlines) {
            if ($run -isnot [Windows.Documents.Run] -or $run.Tag[0] -ne $Line -or $Offset -ge $run.Tag[1] + [Math]::Max(1, $run.Tag[2])) { continue }
            $rect = $run.ContentStart.GetCharacterRect('Forward')
            if ($rect.IsEmpty) { return }
            return [Windows.Rect]::new($block.TranslatePoint($rect.TopLeft, $Cell.Root), $rect.Size)
        }
    }
}
function Show-WtPlanElement($Element, $Rect) {
    $form = $script:form
    $scroll = $form.Tabs[$form.Tab].Scroll
    $scroll.UpdateLayout()
    try { $top = $Element.TranslatePoint([Windows.Point]::new(0, 0), $scroll).Y } catch { return }
    $height = $Element.ActualHeight
    if ($Rect) { $top += $Rect.Y; $height = $Rect.Height }
    $view = $scroll.ViewportHeight
    if ($view -le 0 -or ($top -ge 8 -and $top + $height -le $view - $form.Room - 8)) { return }
    $scroll.ScrollToVerticalOffset($scroll.VerticalOffset + $top - $(if ($height -gt $view - 60) { 12 } else { ($view - $height) / 3 }))
    $scroll.UpdateLayout()
}
function Show-WtPlanStep([string]$Id, [switch]$NoFocus) {
    if (-not (Get-WtPlanCell "steps/$Id/title")) { return }
    if ($NoFocus) { Show-WtPlanPlace $script:form.Cells["steps/$Id/title"] } else { [void](Show-WtPlanTarget "steps/$Id/title") }
}

# ---- 칸 열기, 닫기
<#
칸을 연다. 열려 있던 칸은 먼저 닫는다. 열었으면 $true
  -At: @{ Line; Offset } 저장한 글에서의 자리에 커서, @{ Line; Offset; Select } 그만큼 고름, 'all' 모두 고름, 없으면 글 끝
#>
function Open-WtPlanCell([string]$Key, $At, [switch]$NoFocus) {
    $form = $script:form
    if ($null -eq $form.Plan -or $form.ReadOnly) { return $false }
    if ($form.Edit) {
        if ($form.Edit.Cell.Key -ceq $Key -and $null -eq $At) { Show-WtPlanPlace $form.Edit.Cell; if (-not $NoFocus) { [void]$form.Edit.Box.Focus() }; return $true }
        Close-WtPlanCell
    }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { return $false }
    if ($Key -ceq 'kindText' -or $Key -ceq 'extra/downtimeText') { if ($cell.Root.Visibility -ne 'Visible') { return $false } }
    Show-WtPlanPlace $cell $At
    switch ($cell.Kind) {
        'phase' { return $cell.Button.Focus() }
        'choice' { $target = @($cell.Choice | Where-Object IsChecked)[0]; if (-not $target) { $target = $cell.Choice[0] }; return $target.Focus() }
        { $_ -in 'many', 'lines' } {
            $box = Get-WtPlanEditor $cell.Kind
            Set-WtPlanCellBox $cell $box
            [Windows.Automation.AutomationProperties]::SetName($box, [Windows.Automation.AutomationProperties]::GetName($cell.View))
            Set-WtPlanBoxText $box (Get-WtPlanBoxText $cell)
            $session = Start-WtPlanSession $cell $box
            $box.Tag = $session
            $cell.Slot.Child = $box
            Set-WtPlanBoxCaret $cell $At
            if (-not $NoFocus) {
                if (-not $box.IsVisible) { $form.Root.UpdateLayout() }   # 화면이 막 보이게 된 때는 배치해야 포커스를 받는다
                [void]$box.Focus()
            }
            Request-WtPlanMarks $cell
            Request-WtPlanCaret $session
            Request-WtPlanEditor
            Update-WtPlanCommandState
            return $true
        }
    }
    if (-not $NoFocus) { if (-not $cell.Box.IsVisible) { $form.Root.UpdateLayout() }; [void]$cell.Box.Focus() }
    Set-WtPlanBoxCaret $cell $At
    $true
}
function Request-WtPlanEditor {
    $form = $script:form
    if ($form.SpareAsked -or $form.Spares.Count -eq 2) { return }
    $form.SpareAsked = $true
    [void]$form.Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ContextIdle, [Action]{
            $form = $script:form
            $form.SpareAsked = $false
            foreach ($kind in 'many', 'lines') { if (-not $form.Spares.ContainsKey($kind)) { $form.Spares[$kind] = New-WtPlanEditor $kind; [void]$form.SpareHost.Children.Add($form.Spares[$kind]) } }
        })
}
function New-WtPlanEditor([string]$Kind) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box $(if ($Kind -eq 'lines') { 'Plan.Area.Step' } else { 'Plan.Area' })
    $box.Add_TextChanged({ param($s, $e) if ($s.Tag -is [hashtable] -and $s.Tag.Closed) { Invoke-WtPlanBoxChanged $s $e } })
    $box
}
function Get-WtPlanEditor([string]$Kind) {
    $form = $script:form
    $spare = $form.Spares[$Kind]
    if (-not $spare) { return New-WtPlanEditor $Kind }
    [void]$form.Spares.Remove($Kind)
    $form.SpareHost.Children.Remove($spare)
    $spare
}

function Start-WtPlanSession($Cell, $Box) {
    $form = $script:form
    $value = Get-WtPlanValueAt $form.Plan $Cell.Key
    $session = @{ Cell = $Cell; Box = $Box; Edit = $null; Objects = @(); Before = $Box.Text; Base = $value; Opened = $value; Last = $value; OpenedText = (Get-WtPlanBoxText $Cell).Replace("`n", "`r`n")
        Composing = $false; Refilter = $false; Renumber = $false; Renumbering = $false; Canceled = $false; Picking = $false; Touched = $false; Closing = $false; Closed = $false; Final = $null
        Today = (Get-WtPlanFormToday).Date; TypedAt = 0L; Dismissed = -1; CaretQueued = $false; CaretCall = $false }
    if ($Cell.Kind -eq 'lines') { $session.Edit = ConvertTo-WtWorkplanEdit -Plan $form.Plan -Lines @($value); $session.Objects = [object[]]@($session.Edit.Lines) }
    elseif ($Cell.Tokens) { $session.Edit = ConvertTo-WtWorkplanEdit -Plan $form.Plan -Text $value }
    $form.Edit = $session
    $session
}
function ConvertFrom-WtPlanBox($Session, [string]$BoxText) {
    $text = $BoxText.Replace("`r`n", "`n").Replace("`r", "`n")
    switch ($Session.Cell.Kind) {
        { $_ -in 'date', 'time' } { $read = Read-WtPlanWhen $Session.Cell $text $Session.Today; if ($read.Empty) { return '' }; return $read.Value }
        'lines' { $lines = ConvertFrom-WtWorkplanEdit $Session.Edit $text $Session.Objects; return , @($lines) }
        'one' { if (-not $Session.OpenedText.Contains("`n")) { $text = $text.Replace("`n", ' ') } }   # 저장된 글이 여러 줄이면 그대로 둔다
    }
    if ($Session.Edit) { return ConvertFrom-WtWorkplanEdit $Session.Edit $text }
    $text
}

function Get-WtPlanDraft {
    $session = $script:form.Edit
    if (-not $session -or $session.Closing -or -not $session.Touched -or $session.Cell.Kind -in 'date', 'time') { return }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    if (-not (Get-WtPlanChange $session.Last $value)) { return }
    $last = $session.Last
    $session.Last = $value
    @{ Key = $session.Cell.Key; Value = $value; Last = $last }
}
function Test-WtPlanDateOpen { [bool]($script:form.Edit -and $script:form.Edit.Cell.Kind -in 'date', 'time') }
function Test-WtPlanDateTyping {
    $session = $script:form.Edit
    if (-not (Test-WtPlanDateOpen) -or $session.Box.Text -ceq $session.OpenedText) { return $false }
    $value = ConvertFrom-WtPlanBox $session $session.Box.Text
    $null -eq $value -or $value -cne $session.Last
}
function Test-WtPlanDateBroken { (Test-WtPlanDateTyping) -and $null -eq (ConvertFrom-WtPlanBox $script:form.Edit $script:form.Edit.Box.Text) }

<#
창이 뒤로 갔다(포커스가 아무 데도 없음): 날짜와 시각 칸은 열어 둔 채, 다 친 것이면 닫은 것처럼 넣을 것 @{ Key; Value; Opened; Last }을 준다.
  다 친 것: 더 이어 칠 수 없고(2026-12-3, 12/1은 치는 중일 수 있다) 마지막으로 친 지 1초가 지난 것. 아직 1초 전이면 @{ Wait = $true }
#>
function Use-WtPlanDateBehind {
    $session = $script:form.Edit
    if ($null -ne [Windows.Input.Keyboard]::FocusedElement -or -not (Test-WtPlanDateTyping)) { return }
    $text = $session.Box.Text
    $whole = if ($session.Cell.Kind -eq 'date') { Test-WtWorkplanDateWhole $text $session.Today (Get-WtPlanAnchor $session.Cell.Key) } else { $text.Trim() -cmatch '\A[0-9]{2}:?[0-9]{2}\z' -and $null -ne (ConvertFrom-WtPlanBox $session $text) }
    if (-not $whole) { return }
    if ([Environment]::TickCount64 - $session.TypedAt -lt 1000) { return @{ Wait = $true } }
    $done = @{ Wait = $false; Key = $session.Cell.Key; Value = (ConvertFrom-WtPlanBox $session $text); Opened = $session.Opened; Last = $session.Last }
    $session.Base = $done.Value; $session.Opened = $done.Value; $session.Last = $done.Value
    $session.OpenedText = $text
    Set-WtPlanRaw $session.Cell.Key ''
    $done
}
function Set-WtPlanRaw([string]$Key, [string]$Text) {
    $form = $script:form
    if ([string]$form.Raw[$Key] -ceq $Text) { return }
    if ($Text) { $form.Raw[$Key] = $Text } else { [void]$form.Raw.Remove($Key) }
    Invoke-WtPlanOn 'Raw'
}

function Get-WtPlanOpenCell {
    $session = $script:form.Edit
    if (-not $session) { return }
    $touched = if ($session.Composing) { $true } elseif (Test-WtPlanDateOpen) { Test-WtPlanDateTyping } else { [bool](Get-WtPlanChange $session.Base (ConvertFrom-WtPlanBox $session $session.Box.Text)) }
    @{ Key = $session.Cell.Key; Step = $session.Cell.Step; Row = $session.Cell.Row; Kind = $session.Cell.Kind; Base = $session.Base; Touched = $touched }
}
function Sync-WtPlanSession($Old, $New) {
    $session = $script:form.Edit
    if (-not $session) { return }
    $was = Get-WtPlanValueAt $Old $session.Cell.Key; $now = Get-WtPlanValueAt $New $session.Cell.Key
    if ($null -ne $was -and $null -ne $now -and (Get-WtPlanChange $was $now)) { $session.Opened = $now }
}

function Update-WtPlanSessionNumbers($Session) {
    $form = $script:form
    if ($Session.Closed -or -not $Session.Edit) { return }
    if (($Session.Edit.Ids -join ' ') -ceq ($form.Ids -join ' ')) { $Session.Renumber = $false; return }
    if ($Session.Composing) { $Session.Renumber = $true; return }
    $Session.Renumber = $false
    $box = $Session.Box
    $moves = @(Get-WtWorkplanEditMoves $Session.Edit $box.Text $form.Plan)
    $Session.Edit.Ids = $form.Ids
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
    if ($form.Suggest -and $form.Suggest.Open) { Update-WtPlanSuggest $Session }
    Request-WtPlanMarks $Session.Cell
}

<#
열린 칸을 닫는다. 값이 바뀌었으면 On.Commit, Esc(-Cancel)면 On.Cancel로 열 때의 값과 버린 값을 알린다.
  한 줄 칸은 포커스를 그대로 둔다(다시 치면 새 세션). 여러 줄 칸은 보는 모양으로 돌아가고, 포커스가 있었으면 그 단추에 둔다
  -Silent: 값을 알리지 않는다(바깥에서 없앤 행의 열어만 둔 칸)
#>
function Close-WtPlanCell([switch]$Cancel, [switch]$Silent) {
    $form = $script:form
    $session = $form.Edit
    if (-not $session -or $session.Closing) { return }
    $session.Closing = $true
    $cell = $session.Cell; $box = $session.Box
    $swap = [bool]$cell.View
    Hide-WtPlanSuggest
    $hadFocus = $box.IsKeyboardFocused
    if ($hadFocus -and ($swap -or $session.Composing)) { [Windows.Input.Keyboard]::ClearFocus() }   # 한글 조합을 먼저 끝낸다
    $text = $box.Text
    $session.Final = $text
    $session.Canceled = [bool]($Cancel -or $Silent)
    $form.Edit = $null
    $session.Closed = $true
    $value = ConvertFrom-WtPlanBox $session $text
    if ($cell.Kind -in 'date', 'time' -and -not $Silent) { Set-WtPlanRaw $cell.Key $(if ($null -eq $value -and -not $Cancel) { $text.Trim() } else { '' }) }
    if ($swap) { $cell.Box = $null; $cell.Marks = $null; $cell.Marked = $false; if ([object]::ReferenceEquals($cell.Slot.Child, $box)) { $cell.Slot.Child = $cell.View } }
    try {
        if (-not $Silent -and ($Cancel -or $null -ne $value)) {
            $last = $session.Last
            $typed = $null -ne $value -and (Get-WtPlanChange $session.Base $value)
            if ($Cancel) { if ($typed -or (Get-WtPlanChange $last $session.Opened)) { Invoke-WtPlanOn 'Cancel' @($cell.Key, $session.Opened, $value, $last, $session.Base) } }
            elseif ($typed -or (Get-WtPlanChange $last $value)) { $session.Last = $value; Invoke-WtPlanOn 'Commit' @($cell.Key, $value, $session.Opened, $last) }
        }
        $here = $null
        if ($form.Cells.TryGetValue($cell.Key, [ref]$here) -and [object]::ReferenceEquals($here, $cell)) {
            Update-WtPlanCell $cell
            if ($cell.Step -and $form.Rows.ContainsKey($cell.Step) -and $form.Rows[$cell.Step].Command) { $form.Rows[$cell.Step].Command.Style = $script:styles['Plan.StepButton'] }
            if ($hadFocus -and $null -eq [Windows.Input.Keyboard]::FocusedElement) {
                $form.Quiet = $true   # Tab으로 닫는 중이어도 다시 열지 않는다
                try { $target = if ($swap) { $cell.View } else { $box }; if ($target.IsVisible) { [void]$target.Focus() } } finally { $form.Quiet = $false }
            }
        }
    } finally { Invoke-WtPlanOn 'Closed' }
}
function Complete-WtPlanLateText($Session) {
    $form = $script:form
    $cell = $Session.Cell
    $here = $null
    if (-not $Session.Closed -or $Session.Canceled -or $Session.Box.Text -ceq $Session.Final -or -not $form.Cells.TryGetValue($cell.Key, [ref]$here) -or -not [object]::ReferenceEquals($here, $cell)) { return }
    if ($form.Edit -and $form.Edit.Cell.Key -ceq $cell.Key) { return }
    $before = ConvertFrom-WtPlanBox $Session $Session.Final
    $Session.Final = $Session.Box.Text
    $value = ConvertFrom-WtPlanBox $Session $Session.Final
    if ($null -eq $value -or (Get-WtPlanChange $before (Get-WtPlanValueAt $form.Plan $cell.Key))) { return }
    $last = $Session.Last
    $Session.Last = $value
    Invoke-WtPlanOn 'Commit' @($cell.Key, $value, $Session.Opened, $last)
    Update-WtPlanCell $cell
}

function Set-WtPlanBoxCaret($Cell, $At) {
    $box = $Cell.Box
    if ($script:onlyBlank.IsMatch($box.Text)) { $box.SelectAll(); return }
    if ($At -is [hashtable] -and $At.Kind -ceq 'blank' -and $At.Over) { $At = @{ Line = $At.Line; Offset = $At.Start; Select = $At.Length } }
    if ($At -is [string] -and $At -ceq 'all') { if ($Cell.Kind -in 'many', 'lines') { $box.CaretIndex = $box.Text.Length } else { $box.SelectAll() }; return }
    if ($At -isnot [hashtable] -or $Cell.Kind -in 'date', 'time') { $box.CaretIndex = $box.Text.Length; return }
    $start = Get-WtPlanBoxIndex $Cell $At.Line $At.Offset
    if ($At.ContainsKey('Select')) { $end = Get-WtPlanBoxIndex $Cell $At.Line ($At.Offset + $At.Select) -After; $box.Select($start, [Math]::Max(0, $end - $start)) } else { $box.Select($start, 0) }
}
function Request-WtPlanCaret($Session) {
    if ($Session.CaretQueued -or $Session.Closed -or -not $Session.Cell.View) { return }
    $Session.CaretQueued = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{ $edit = $script:form.Edit; if ($edit -and $edit.CaretQueued) { Show-WtPlanCaret $edit } })
}
function Show-WtPlanCaret($Session) {
    $Session.CaretQueued = $false
    $Session.CaretCall = $true
    try {
        $rect = $Session.Box.GetRectFromCharacterIndex($Session.Box.CaretIndex)
        if (-not $rect.IsEmpty) { $Session.Box.BringIntoView([Windows.Rect]::new($rect.X, $rect.Y - 8, [Math]::Max(1, $rect.Width), $rect.Height + 8 + $script:form.Room)) }
    } catch { } finally { $Session.CaretCall = $false }
}

# ---- 입력. 처리기는 화면 맨 위 한 곳에 달고, 글 상자의 Tag로 칸을 안다
function Add-WtPlanHandlers($Root) {
    $compose = [Windows.Input.TextCompositionManager]
    $Root.Add_PreviewKeyDown({ param($s, $e) Invoke-WtPlanKeyDown $e })
    $Root.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) if (Test-WtPlanOwnBox $e.OriginalSource) { Invoke-WtPlanBoxChanged $e.OriginalSource $e } })
    $Root.AddHandler([Windows.Controls.Primitives.TextBoxBase]::SelectionChangedEvent, [Windows.RoutedEventHandler]{
            param($s, $e)
            $edit = $script:form.Edit
            if (-not $edit -or $edit.Composing -or -not [object]::ReferenceEquals($edit.Box, $e.OriginalSource)) { return }
            if ($script:form.Suggest -and $script:form.Suggest.Open) { Update-WtPlanSuggest $edit }
            Update-WtPlanCommandState
        })
    $compose::AddPreviewTextInputStartHandler($Root, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Open-WtPlanTyping $e.OriginalSource; if ($session) { $session.Composing = $true } })
    $compose::AddPreviewTextInputUpdateHandler($Root, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Open-WtPlanTyping $e.OriginalSource; if (-not $session) { return }; if ($e.TextComposition.CompositionText.Length) { $session.Composing = $true } else { Stop-WtPlanComposing $session } })
    $Root.AddHandler($compose::PreviewTextInputEvent, [Windows.Input.TextCompositionEventHandler]{ param($s, $e) $session = Get-WtPlanBoxSession $e.OriginalSource; if ($session) { Stop-WtPlanComposing $session } }, $true)
    $Root.Add_GotKeyboardFocus({ param($s, $e) Invoke-WtPlanEnterFocus $e.NewFocus })
    $Root.Add_LostKeyboardFocus({ param($s, $e) $session = Get-WtPlanBoxSession $e.OldFocus; if ($session) { $session.Composing = $false; Invoke-WtPlanBoxLeave $session $e.NewFocus } })
    $Root.Add_PreviewMouseLeftButtonDown({ param($s, $e) Invoke-WtPlanPress $e })
    $Root.Add_MouseDown({ param($s, $e) if ($script:form.Edit -and -not (Test-WtPlanInside $e.OriginalSource $script:form.Edit)) { Close-WtPlanCell } })
    $Root.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) $source = $e.OriginalSource; if ($source -is [Windows.Controls.Button] -and $source.Tag -is [hashtable] -and $source.Tag.ContainsKey('View') -and [object]::ReferenceEquals($source.Tag.View, $source)) { [void](Open-WtPlanCell $source.Tag.Key) } })
    $Root.AddHandler([Windows.FrameworkElement]::RequestBringIntoViewEvent, [Windows.RequestBringIntoViewEventHandler]{
            param($s, $e)
            $edit = $script:form.Edit
            if (-not $edit -or -not $edit.Cell.View -or $edit.CaretCall -or $e.OriginalSource -isnot [Windows.Media.Visual]) { return }
            if ([object]::ReferenceEquals($e.OriginalSource, $edit.Box) -or $edit.Box.IsAncestorOf($e.OriginalSource)) { $e.Handled = $true; Request-WtPlanCaret $edit }
        })
    $Root.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource.TemplatedParent
            if (-not (Test-WtPlanOwnBox $box) -or -not ($e.HorizontalChange -or $e.ViewportWidthChange -or $e.ExtentHeightChange)) { return }
            $cell = if ($box.Tag.ContainsKey('Box') -and $box.Tag.ContainsKey('Cell')) { $box.Tag.Cell } else { $box.Tag }
            if ($cell.Marked -or $cell.Kind -eq 'lines') { Request-WtPlanMarks $cell }
        })
    $Root.AddHandler([Windows.FrameworkElement]::ToolTipOpeningEvent, [Windows.Controls.ToolTipEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource
            if ((Test-WtPlanOwnBox $box) -and $box.Tag.ContainsKey('Kind') -and $box.Tag.Kind -eq 'one' -and $box.ExtentWidth -le $box.ViewportWidth) { $e.Handled = $true }
        })
    [Windows.DataObject]::AddPastingHandler($Root, [Windows.DataObjectPastingEventHandler]{
            param($s, $e)
            $box = $e.OriginalSource
            if (-not (Test-WtPlanOwnBox $box) -or $box.AcceptsReturn) { return }
            $clip = $e.DataObject.GetData([Windows.DataFormats]::UnicodeText) -as [string]
            if (-not $clip -or $clip -notmatch '[\r\n]') { return }
            $e.CancelCommand()
            $box.SelectedText = ($clip.Trim("`r", "`n") -replace '\r\n|\r|\n', ' ')
            $box.Select($box.SelectionStart + $box.SelectionLength, 0)
        })
}
function Invoke-WtPlanWheel($Scroll, $WheelArgs) {
    $source = $WheelArgs.OriginalSource
    if ($source -is [Windows.Media.Visual] -and -not [object]::ReferenceEquals([Windows.PresentationSource]::FromVisual($source), [Windows.PresentationSource]::FromVisual($Scroll))) { return }
    $WheelArgs.Handled = $true
    $Scroll.ScrollToVerticalOffset($Scroll.VerticalOffset - $WheelArgs.Delta / 120 * 48)
}

function Open-WtPlanTyping($Box) {
    if (-not (Test-WtPlanOwnBox $Box)) { return }
    $session = Get-WtPlanBoxSession $Box
    if ($session) { return $session }
    $form = $script:form
    if ($form.ReadOnly -or -not $Box.Tag.ContainsKey('Kind')) { return }
    $here = $null
    if (-not $form.Cells.TryGetValue($Box.Tag.Key, [ref]$here) -or -not [object]::ReferenceEquals($here, $Box.Tag)) { return }   # 이미 없어진 행
    if ($form.Edit) { Close-WtPlanCell }
    Start-WtPlanSession $Box.Tag $Box
}

function Invoke-WtPlanPress($MouseArgs) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $cell = Find-WtPlanCell $MouseArgs.OriginalSource
    if (-not $cell) { return }
    if ($cell.View -and -not $cell.Box) {
        $MouseArgs.Handled = $true
        [void](Open-WtPlanCell $cell.Key -At (Get-WtPlanHit $cell ($MouseArgs.GetPosition($cell.View))))
    } elseif ($cell.Box -and -not $cell.View -and -not $cell.Box.IsKeyboardFocused -and $script:onlyBlank.IsMatch($cell.Box.Text) -and $cell.Box.IsAncestorOf($MouseArgs.OriginalSource)) {
        $MouseArgs.Handled = $true
        [void]$cell.Box.Focus(); $cell.Box.SelectAll()
    }
}

function Test-WtPlanTabbed { [Windows.Input.Keyboard]::IsKeyDown([Windows.Input.Key]::Tab) -and -not ([int](Get-WtKeyModifiers) -band -bnot [int][Windows.Input.ModifierKeys]::Shift) }

function Invoke-WtPlanEnterFocus($Element) {
    $form = $script:form
    if ($null -eq $form.Plan) { return }
    $id = Find-WtPlanStepId $Element
    if ($id) { Set-WtPlanCurrent $id }
    if ($Element -is [Windows.Controls.Button] -and $Element.Tag -is [hashtable] -and $Element.Tag.ContainsKey('View') -and [object]::ReferenceEquals($Element.Tag.View, $Element)) {
        if (-not $form.ReadOnly -and -not $form.Quiet -and -not $form.Edit -and (Test-WtPlanTabbed)) { [void](Open-WtPlanCell $Element.Tag.Key -At 'all') }
        return
    }
    if ((Test-WtPlanOwnBox $Element) -and (Test-WtPlanTabbed) -and $script:onlyBlank.IsMatch($Element.Text)) { $Element.SelectAll() }
    if ($form.Room -gt 8 -and $Element -is [Windows.FrameworkElement] -and [Windows.Input.InputManager]::Current.MostRecentInputDevice -is [Windows.Input.KeyboardDevice]) {
        $scroll = $form.Tabs[$form.Tab].Scroll
        try { $bottom = $Element.TranslatePoint([Windows.Point]::new(0, [Math]::Min($Element.ActualHeight, 60)), $scroll).Y } catch { return }
        if ($bottom -gt $scroll.ViewportHeight - $form.Room) { $scroll.ScrollToVerticalOffset($scroll.VerticalOffset + $bottom - $scroll.ViewportHeight + $form.Room) }
    }
}

function Test-WtPlanInside($Element, $Session) {
    $form = $script:form
    if ($Element -is [Windows.Controls.Primitives.MenuBase] -or $Element -is [Windows.Controls.MenuItem]) { return $true }
    $node = $Element
    while ($node) {
        if ([object]::ReferenceEquals($node, $Session.Box) -or [object]::ReferenceEquals($node, $Session.Cell.Root)) { return $true }
        if ($form.Suggest -and [object]::ReferenceEquals($node, $form.Suggest.Popup.Child)) { return $true }
        if ($form.Picker -and [object]::ReferenceEquals($node, $form.Picker.Popup.Child)) { return $true }
        if ($node -is [Windows.Controls.ContextMenu]) { return $true }
        $node = Get-WtPlanParent $node
    }
    $false
}
function Invoke-WtPlanBoxLeave($Session, $NewFocus) {
    $form = $script:form
    if ($Session.Closing -or $Session.Closed -or $Session.Picking -or -not [object]::ReferenceEquals($form.Edit, $Session)) { return }
    if ($null -eq $NewFocus -or (Test-WtPlanInside $NewFocus $Session)) { if ($Session.Renumber) { Update-WtPlanSessionNumbers $Session }; Invoke-WtPlanOn 'Save' $false; return }
    $form.Left = @{ Plan = [string]$form.Plan.id; Key = $Session.Cell.Key; Caret = $Session.Box.CaretIndex; Tick = [Environment]::TickCount64 }
    Close-WtPlanCell
}

function Invoke-WtPlanBoxChanged($Box, $Change) {
    $form = $script:form
    if ($form.Filling) { return }
    $session = Open-WtPlanTyping $Box
    if (-not $session) { return }
    Update-WtPlanBoxObjects $session $Change
    if ($session.Closed) { Complete-WtPlanLateText $session; return }
    if ($session.Dismissed -ge 0) { foreach ($c in $Change.Changes) { if ($c.Offset -le $session.Dismissed) { $session.Dismissed += $c.AddedLength - $c.RemovedLength } } }
    if ($session.Renumbering) { return }   # 번호만 다시 쓴 것은 고친 것이 아니다
    $session.Touched = $true
    $cell = $session.Cell
    if ($cell.Kind -in 'date', 'time') {
        $session.Today = (Get-WtPlanFormToday).Date; $session.TypedAt = [Environment]::TickCount64
        if ($cell.Weekday) { Update-WtPlanWeekday $cell }
        [Windows.Automation.AutomationProperties]::SetItemStatus($Box, ''); $Box.ToolTip = $null   # 치는 동안은 틀렸다고 하지 않는다
    } else {
        Request-WtPlanMarks $cell
        Request-WtPlanCaret $session
        $added = @($Change.Changes | ForEach-Object AddedLength | Measure-Object -Maximum).Maximum
        if (-not $session.Composing -and $cell.Tokens) { Update-WtPlanSuggest $session -Typed:($added -le 2) }
    }
    Invoke-WtPlanOn 'Draft' @($cell.Key, $Box.Text)
    if (-not $Box.IsKeyboardFocused -and -not $cell.View -and $null -ne [Windows.Input.Keyboard]::FocusedElement -and -not (Test-WtPlanInside ([Windows.Input.Keyboard]::FocusedElement) $session)) { Close-WtPlanCell }
}
function Update-WtPlanBoxObjects($Session, $Change) {
    $before = $Session.Before; $after = $Session.Box.Text
    $Session.Before = $after
    if ($Session.Cell.Kind -ne 'lines' -or $Session.Renumbering) { return }   # 번호만 다시 쓰면 줄은 그대로다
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

function Stop-WtPlanComposing($Session) {
    $Session.Composing = $false
    $Session.Refilter = $true
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanComposition })
}
function Complete-WtPlanComposition {
    $session = $script:form.Edit
    if (-not $session -or $session.Composing) { return }
    $session.Refilter = $false
    if ($session.Cell.Kind -in 'date', 'time') { return }
    if ($session.Renumber) { Update-WtPlanSessionNumbers $session }
    Request-WtPlanMarks $session.Cell
    if ($session.Cell.Tokens) { Update-WtPlanSuggest $session -Typed }
}
function Add-WtPlanImePending($Session, [string]$Kind, $Key) {
    $script:imePending = @{ Session = $Session; Kind = $Kind; Key = $Key; Text = $Session.Box.Text }
    [void]$Session.Box.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtPlanImePending })
}
function Complete-WtPlanImePending {
    $p = $script:imePending
    $script:imePending = $null
    if (-not $p -or -not [object]::ReferenceEquals($script:form.Edit, $p.Session)) { return }
    $session = $p.Session
    switch ($p.Kind) {
        'close' { Invoke-WtPlanEnter $session.Cell }
        'next' { [void]$session.Box.MoveFocus([Windows.Input.TraversalRequest]::new('Next')) }
        'prev' { [void]$session.Box.MoveFocus([Windows.Input.TraversalRequest]::new('Previous')) }
        'save' { Invoke-WtPlanOn 'Save' $true }
        { $_ -in 'Up', 'Down' } { Complete-WtPlanComposition; if ($script:form.Suggest -and $script:form.Suggest.Open) { [void](Invoke-WtPlanSuggestKey $session $p.Key $false $false $false) } }
        'suggest' {
            $box = $session.Box
            $i = $box.CaretIndex
            $cut = if ($box.Text.Length -le $p.Text.Length) { 0 } elseif ($i -ge 2 -and $box.Text.Substring($i - 2, 2) -ceq "`r`n") { 2 } elseif ($i -ge 1 -and $box.Text[$i - 1] -eq "`t") { 1 } else { 0 }
            $context = Get-WtPlanSuggestContext $session ($i - $cut)
            $items = if ($cut -and $context -and $context.Start -ne $session.Dismissed) { Get-WtPlanInsertItems $session.Edit.Ids $session.Cell.Step $context.Query }
            if ($items) { $box.Select($i - $cut, $cut); $box.SelectedText = ''; $box.Select($i - $cut, 0) }
            Complete-WtPlanComposition
            if ($script:form.Suggest -and $script:form.Suggest.Open) { Complete-WtPlanSuggest $session $script:form.Suggest.List.SelectedItem }
        }
    }
}

function Invoke-WtPlanKeyDown($KeyArgs) {
    $form = $script:form
    if ($KeyArgs.Handled -or $null -eq $form.Plan) { return }
    $source = $KeyArgs.OriginalSource
    if (Test-WtPlanOwnBox $source) { Invoke-WtPlanBoxKey $source $KeyArgs; return }
    if ($KeyArgs.Key -eq 'System' -and $KeyArgs.SystemKey -in 'Up', 'Down' -and (Get-WtKeyModifiers) -eq [Windows.Input.ModifierKeys]::Alt) { if (Move-WtPlanStepKey $source $KeyArgs.SystemKey) { $KeyArgs.Handled = $true } }
}
function Move-WtPlanStepKey($Source, $Key) {
    $form = $script:form
    $id = Find-WtPlanStepId $Source
    if (-not $id -or $form.ReadOnly) { return $false }
    $cell = Find-WtPlanCell $Source
    $caret = if ($form.Edit) { $form.Edit.Box.CaretIndex } elseif ($Source -is [Windows.Controls.TextBox]) { $Source.CaretIndex } else { -1 }
    Invoke-WtPlanOn 'Act' 'shift', @($id, $(if ($Key -eq 'Up') { -1 } else { 1 }))
    if ($cell -and $cell.Kind -ne 'phase' -and (Open-WtPlanCell $cell.Key) -and $caret -ge 0) { $box = $form.Cells[$cell.Key].Box; if ($box) { $box.Select([Math]::Min($caret, $box.Text.Length), 0) } }
    elseif ($cell -and $cell.Kind -eq 'phase') { [void]$cell.Button.Focus() }
    $true
}
function Invoke-WtPlanBoxKey($Box, $KeyArgs) {
    $form = $script:form
    if ($form.ReadOnly) { return }
    $session = Get-WtPlanBoxSession $Box
    if ($session -and $session.Closed) { return }
    $cell = if ($session) { $session.Cell } else { $Box.Tag }
    $mods = Get-WtKeyModifiers
    $ctrl = [bool]($mods -band [Windows.Input.ModifierKeys]::Control)
    $shift = [bool]($mods -band [Windows.Input.ModifierKeys]::Shift)
    $alt = [bool]($mods -band [Windows.Input.ModifierKeys]::Alt)
    $many = $cell.Kind -in 'many', 'lines'
    $open = $session -and $form.Suggest -and $form.Suggest.Open
    if ($KeyArgs.Key -eq 'ImeProcessed') {
        if (-not $session) { return }
        $imeKey = $KeyArgs.ImeProcessedKey
        switch ($imeKey) {
            'Return' {
                if ($alt) { }
                elseif ($open -and -not $ctrl -and -not $shift) { Add-WtPlanImePending $session 'suggest' $imeKey }
                elseif ($ctrl -or (-not $many -and -not $shift)) { Add-WtPlanImePending $session 'close' $imeKey }
            }
            'Tab' { if (-not $ctrl -and -not $alt) { Add-WtPlanImePending $session $(if ($open -and -not $shift) { 'suggest' } elseif ($shift) { 'prev' } else { 'next' }) $imeKey } }
            { $_ -in 'Up', 'Down' } { if ($open -and -not $ctrl -and -not $alt -and -not $shift) { Add-WtPlanImePending $session ([string]$imeKey) $imeKey } }
            'S' { if ($ctrl -and -not $alt) { Add-WtPlanImePending $session 'save' $imeKey } }
        }
        return
    }
    $key = if ($KeyArgs.Key -eq 'System') { $KeyArgs.SystemKey } else { $KeyArgs.Key }
    if ($session -and [string]$key -cnotin $script:modifierKeys) {
        if ($session.Composing -and -not $ctrl -and -not $alt) { $session.Composing = $false; $session.Refilter = $true }
        if ($session.Refilter) { Complete-WtPlanComposition }
        if ($script:imePending -and [object]::ReferenceEquals($script:imePending.Session, $session) -and $script:imePending.Key -eq $key) { $script:imePending = $null }
        $open = $form.Suggest -and $form.Suggest.Open
        if ($open -and (Invoke-WtPlanSuggestKey $session $KeyArgs.Key $ctrl $shift $alt)) { $KeyArgs.Handled = $true; return }
    }
    if (-not $ctrl -and -not $shift -and (($key -eq 'Down' -and $alt) -or ($key -eq 'F4' -and -not $alt))) {
        if ($cell.Kind -eq 'date') { $KeyArgs.Handled = $true; Open-WtPlanPicker $cell; return }
        if ($cell.Button) { $KeyArgs.Handled = $true; Open-WtPlanRoleMenu $cell; return }
    }
    if ($alt -and -not $ctrl -and -not $shift -and $key -in 'Up', 'Down' -and (Move-WtPlanStepKey $Box $key)) { $KeyArgs.Handled = $true; return }
    switch ($KeyArgs.Key) {
        'Escape' { if (-not $ctrl -and -not $alt -and $session) { $KeyArgs.Handled = $true; Close-WtPlanCell -Cancel } }
        'Return' {
            if ($alt -or ($many -and -not $ctrl) -or (-not $many -and $shift)) { return }
            $KeyArgs.Handled = $true
            Invoke-WtPlanEnter $cell
        }
        'S' { if ($ctrl -and -not $shift -and -not $alt) { $KeyArgs.Handled = $true; Invoke-WtPlanOn 'Save' $true } }
    }
}
<#
한 줄 칸의 Enter(여러 줄 칸은 Ctrl+Enter): 넣고 다음으로 간다.
  단계 제목 → 상세 내용, 표의 첫 칸 → 둘째 칸 → 다음 행의 첫 칸(마지막 행이면 새 행, 빈 행이면 표 밖으로), 나머지는 넣고 그 칸에 있는다
#>
function Invoke-WtPlanEnter($Cell) {
    $form = $script:form
    if (-not (Test-WtPlanDateReady)) { return }
    Close-WtPlanCell
    if ($Cell.Step) { if ($Cell.Field -ceq 'title') { [void](Open-WtPlanCell "steps/$($Cell.Step)/lines") }; return }
    if (-not $Cell.Row) { if ($Cell.Box -and -not $Cell.View) { $Cell.Box.SelectAll() }; return }
    $name = $Cell.Key.Split('/')[0]
    $fields = $script:tables[$name].Fields
    if ($Cell.Field -ceq $fields[0]) { [void](Open-WtPlanCell "$name/$($Cell.Row)/$($fields[1])" -At 'all'); return }
    $rows = Get-WtPlanRowsOf $form.Plan $name
    $ids = @($rows | ForEach-Object { [string]$_.id })
    $at = [array]::IndexOf($ids, $Cell.Row)
    if ($at -lt 0) { return }
    if ($at -lt $ids.Count - 1) { [void](Open-WtPlanCell "$name/$($ids[$at + 1])/$($fields[0])" -At 'all'); return }
    if ([string]::IsNullOrWhiteSpace("$($rows[$at].($fields[0]))$($rows[$at].($fields[1]))")) { [void]$form.Tables[$name].Add.Focus(); return }
    Add-WtPlanTableRow $name
}
function Test-WtPlanDateReady {
    if (-not (Test-WtPlanDateBroken)) { return $true }
    $session = $script:form.Edit
    Update-WtPlanBoxError $session.Cell (Get-WtPlanWhenProblem $session.Cell $session.Box.Text)
    $session.Box.SelectAll()
    $false
}
function Restore-WtPlanPickerFocus {
    $cell = $script:form.Picker.Cell
    if ($cell -and $cell.Box.IsVisible -and (Test-WtPlanFocusLost)) { [void]$cell.Box.Focus() }
}
function Open-WtPlanPicker($Cell) {
    $form = $script:form
    if (-not $form.Picker) {
        $popup = [Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen = $false; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.VerticalOffset = 4; $popup.PopupAnimation = 'None'
        [void]$form.Root.Children.Add($popup)   # 화면 안에 두어야 테마 자원을 찾는다
        $form.Picker = @{ Popup = $popup; Cell = $null; Days = $null }
        $form.Picker.Days = New-WtDayPicker $popup {
            param($day)
            $cell = $script:form.Picker.Cell
            $cell.Box.Text = ConvertTo-WtDateText $day
            Close-WtPlanCell
            [void]$cell.Box.Focus()
        }
        $popup.Add_Closed({ Restore-WtPlanPickerFocus })
    }
    $form.Picker.Cell = $Cell
    $form.Picker.Popup.PlacementTarget = $Cell.Root
    $now = (Read-WtPlanWhen $Cell $Cell.Box.Text).Date
    if ($null -eq $now) { $now = ConvertFrom-WtDateText (Get-WtPlanAnchor $Cell.Key) }
    Open-WtDayPicker $form.Picker.Days $now (Get-WtPlanFormToday)
}

# ---- 명령 줄
function Get-WtPlanCaretLine($Session) {
    if (-not $Session -or $Session.Cell.Kind -ne 'lines') { return }
    $text = $Session.Box.Text
    $before = $text.Substring(0, [Math]::Min($Session.Box.CaretIndex, $text.Length)).Split("`n")
    $index = $before.Length - 1
    $line = $text.Split("`n")[$index].TrimEnd("`r")
    @{ Index = $index; Text = $line; Command = (Test-WtPlanSessionCommand $Session $index $line) }
}
function Update-WtPlanCommandState {
    $form = $script:form
    $session = $form.Edit
    if (-not $session -or $session.Cell.Kind -ne 'lines' -or -not $form.Rows.ContainsKey($session.Cell.Step)) { return }
    $button = $form.Rows[$session.Cell.Step].Command
    if (-not $button) { return }
    $line = Get-WtPlanCaretLine $session
    $button.Style = $script:styles[$(if ($line.Command) { 'Plan.StepButton.On' } else { 'Plan.StepButton' })]
    $button.ToolTip = if ($line.Command) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }
}
function Switch-WtPlanLineCommand {
    $session = $script:form.Edit
    $line = Get-WtPlanCaretLine $session
    if (-not $line -or -not $line.Text.Trim()) { return }
    $lines = ConvertFrom-WtPlanBox $session $session.Box.Text
    $marked = Copy-WtItem $lines[$line.Index]
    Set-WtField $marked 'command' (-not $line.Command)
    $objects = [object[]]::new([Math]::Max($session.Objects.Count, $lines.Count))
    [Array]::Copy([object[]]$session.Objects, $objects, $session.Objects.Count)
    $source = $objects[$line.Index]
    if ($null -ne $source) { $session.Edit.Lines = @($session.Edit.Lines | Where-Object { -not [object]::ReferenceEquals($_, $source) }) }
    $objects[$line.Index] = $marked
    $session.Objects = $objects
    $session.Touched = $true
    Request-WtPlanMarks $session.Cell
    Update-WtPlanCommandState
    Invoke-WtPlanOn 'Draft' @($session.Cell.Key, $session.Box.Text)
}

# ---- @ 메뉴와 자리표 넣기
function Get-WtPlanSuggestContext($Session, [int]$Caret = $Session.Box.CaretIndex) {
    $box = $Session.Box
    if ($box.SelectionLength -or -not $Session.Edit) { return }
    $from = if ($Caret -gt 0) { $box.Text.LastIndexOf("`n", $Caret - 1) + 1 } else { 0 }
    $match = $script:suggestQuery.Match($box.Text.Substring($from, $Caret - $from))
    if ($match.Success) { @{ Start = $from + $match.Index; Query = $match.Groups[1].Value } }
}
function Get-WtPlanInsertItems([object[]]$Ids, [string]$Own, [string]$Query = '') {
    $form = $script:form
    $show = { param($raw) @(Split-WtWorkplanText $raw $form.Plan $form.Numbers | ForEach-Object Text) -join '' }
    $byId = @{}
    foreach ($step in $form.Plan.steps) { $byId[$step.id] = $step }
    $schedule = $form.Plan.schedule
    $items = @(
        for ($i = 0; $i -lt $Ids.Count; $i++) {
            $step = $byId[$Ids[$i]]
            if (-not $step -or $step.id -ceq $Own) { continue }
            $name = if ([string]$step.title) { & $show ([string]$step.title) } else { '제목 없음' }
            [pscustomobject]@{ Label = "{$($i + 1)단계}"; Note = $name; Id = $step.id; Insert = ''; Line = $false; Fixed = $false }
        }
        foreach ($spec in @('{작업일}', $schedule.startDate, '작업 일시 없음'), @('{작업일8}', $schedule.startDate, '작업 일시 없음'), @('{작업월일} ({요일})', $schedule.startDate, '작업 일시 없음'), @('{종료일}', $schedule.startDate, '작업 일시 없음'), @('{사전작업일}', $schedule.preDate, '사전 작업일 없음')) {
            [pscustomobject]@{ Label = $spec[0]; Note = $(if ($spec[1]) { & $show $spec[0] } else { $spec[2] }); Id = ''; Insert = $spec[0]; Line = $false; Fixed = $true }
        }
        [pscustomobject]@{ Label = '{현장}'; Note = '현장에서 적을 빈칸'; Id = ''; Insert = '{현장}'; Line = $false; Fixed = $true }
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
    $form = $script:form
    $isOpen = $form.Suggest -and $form.Suggest.Open
    if (-not $isOpen -and (-not $Typed -or -not $Session.Box.Text.Contains('@'))) { return }
    $context = Get-WtPlanSuggestContext $Session
    if (-not $context -or $context.Start -eq $Session.Dismissed) { Hide-WtPlanSuggest; return }
    $items = Get-WtPlanInsertItems $Session.Edit.Ids $Session.Cell.Step $context.Query
    if (-not $items.Count) { Hide-WtPlanSuggest; return }
    $ui = Get-WtPlanSuggestUi
    $sign = @($items | ForEach-Object { "$($_.Id)$($_.Label)=$($_.Note)" }) -join "`n"
    if (-not $isOpen -or $ui.Sign -cne $sign) {
        $ui.Sign = $sign
        $ui.List.ItemsSource = $items
        $ui.List.SelectedIndex = 0
        $ui.List.ScrollIntoView($items[0])
    }
    # @ 글자 아래 4에 연다. 화면 아래가 모자라면 위로 뒤집혀 고치는 줄을 가리지 않는다
    $rect = $Session.Box.GetRectFromCharacterIndex($context.Start)
    $ui.Popup.PlacementTarget = $Session.Box
    $ui.Popup.PlacementRectangle = if ($rect.IsEmpty) { [Windows.Rect]::Empty } else { [Windows.Rect]::new($rect.X, $rect.Y - 4, 1, $rect.Height + 8) }
    $ui.Open = $true
    Set-WtPlanPopup $ui.Popup $true
}
function Hide-WtPlanSuggest {
    $ui = $script:form.Suggest
    if (-not $ui -or -not $ui.Open) { return }
    $ui.Open = $false
    Set-WtPlanPopup $ui.Popup $false
}
function Move-WtPlanSuggest {
    $form = $script:form
    if (-not $form.Edit -or -not $form.Suggest -or -not $form.Suggest.Open) { return }
    $scroll = $form.Tabs[$form.Tab].Scroll
    $context = Get-WtPlanSuggestContext $form.Edit
    if ($context) {
        $rect = $form.Edit.Box.GetRectFromCharacterIndex($context.Start)
        try { $top = $form.Edit.Box.TranslatePoint([Windows.Point]::new(0, $rect.Y), $scroll).Y } catch { $top = -1000 }
        if (-not $rect.IsEmpty -and $top + $rect.Height -gt 0 -and $top -lt $scroll.ViewportHeight) {
            $popup = $form.Suggest.Popup
            $popup.HorizontalOffset += 0.5; $popup.HorizontalOffset -= 0.5
            return
        }
    }
    Hide-WtPlanSuggest
}
function Get-WtPlanSuggestUi {
    $form = $script:form
    if ($form.Suggest) { return $form.Suggest }
    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $true; $popup.AllowsTransparency = $true; $popup.Placement = 'Bottom'; $popup.HorizontalOffset = -12
    $border = [Windows.Controls.Border]::new(); Set-WtStyle $border 'Plan.Suggest'
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Plan.SuggestList'
    $list.Focusable = $false
    [Windows.Automation.AutomationProperties]::SetName($list, '넣을 자리표 고르기')
    $list.Add_PreviewMouseLeftButtonUp({
            param($s, $e)
            $item = [Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            if ($item -and $script:form.Edit) { $e.Handled = $true; Select-WtPlanSuggest $script:form.Edit $item.DataContext }
        })
    $border.Child = $list
    $popup.Child = $border
    [void]$form.Root.Children.Add($popup)
    $form.Suggest = @{ Popup = $popup; List = $list; Open = $false; Sign = '' }
    $form.Suggest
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
    Hide-WtPlanSuggest
    if (-not $Item -or $Session.Closed) { return }
    $context = Get-WtPlanSuggestContext $Session
    if ($context) { Set-WtPlanInserted $Session $Item $context.Start ($Session.Box.CaretIndex - $context.Start) }
}
function Set-WtPlanInserted($Session, $Item, [int]$Start, [int]$Length) {
    $insert = $Item.Insert
    if ($Item.Id) { $number = [array]::IndexOf([object[]]$Session.Edit.Ids, $Item.Id) + 1; if (-not $number) { return }; $insert = "{${number}단계}" }
    $box = $Session.Box
    $box.BeginChange()
    try {
        $box.Select($Start, $Length)
        $box.SelectedText = $insert
        $box.Select($Start + $insert.Length, 0)
    } finally { $box.EndChange() }
    [void]$box.Focus()
}
function Add-WtPlanInsert($Box, $Item) {
    $session = Open-WtPlanTyping $Box
    if (-not $session -or $session.Closed -or -not $session.Edit) { return }
    Hide-WtPlanSuggest
    $start = $Box.SelectionStart; $end = $start + $Box.SelectionLength
    $token = Get-WtPlanBoxToken $Box
    if ($token -and ($end -gt $start -or ($start -gt $token.Start -and $end -lt $token.Start + $token.Length))) { $start = $token.Start; $end = $start + $token.Length }
    Set-WtPlanInserted $session $Item $start ($end - $start)
}
function New-WtPlanInsertEntries($Box) {
    $cell = if ($Box.Tag.ContainsKey('Kind')) { $Box.Tag } else { $Box.Tag.Cell }
    $session = Get-WtPlanBoxSession $Box
    $ids = if ($session -and $session.Edit) { $session.Edit.Ids } else { $script:form.Ids }
    foreach ($one in (Get-WtPlanInsertItems $ids $cell.Step)) {
        if ($one.Line) { [Windows.Controls.Separator]::new() }
        $entry = New-WtMenuItem $one.Label { param($v) Add-WtPlanInsert $v.Box $v.Item } @{ Box = $Box; Item = $one }
        $entry.InputGestureText = if ($one.Note.Length -gt 24) { $one.Note.Substring(0, 23) + [char]0x2026 } else { $one.Note }
        $entry
    }
}
function Open-WtPlanInsertMenu($Button) {
    $edit = $script:form.Edit
    if (-not $edit) { return }
    $menu = New-WtHomePinContextMenu
    foreach ($entry in (New-WtPlanInsertEntries $edit.Box)) { [void]$menu.Items.Add($entry) }
    $Button.ContextMenu = $menu
    Open-WtButtonMenu $Button
}
function Invoke-WtPlanSuggestKey($Session, $Key, [bool]$Ctrl, [bool]$Shift, [bool]$Alt) {
    if ($Ctrl -or $Alt) { return $false }
    $list = $script:form.Suggest.List
    $count = $list.Items.Count
    switch ($Key) {
        'Down' { $list.SelectedIndex = ($list.SelectedIndex + 1) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Up' { $list.SelectedIndex = ($list.SelectedIndex - 1 + $count) % $count; $list.ScrollIntoView($list.SelectedItem); return $true }
        'Escape' {
            $context = Get-WtPlanSuggestContext $Session
            $Session.Dismissed = if ($context) { $context.Start } else { -1 }
            Hide-WtPlanSuggest
            return $true
        }
    }
    if ($Key -in 'Return', 'Tab' -and -not $Shift) { Complete-WtPlanSuggest $Session $list.SelectedItem; return $true }
    $false
}

# ---- 우클릭 메뉴
function Initialize-WtPlanMenus {
    $form = $script:form
    $form.BoxMenu = New-WtHomePinContextMenu
    $form.StepMenu = New-WtHomePinContextMenu
    $form.Root.Add_ContextMenuOpening({
            param($s, $e)
            $box = $e.OriginalSource
            while ($box -and $box -isnot [Windows.Controls.TextBox]) { $box = Get-WtPlanParent $box; if ([object]::ReferenceEquals($box, $s)) { $box = $null } }
            if ($box) { if ([object]::ReferenceEquals($box.ContextMenu, $script:form.BoxMenu)) { Hide-WtPlanSuggest; Update-WtPlanBoxMenu $box } ; return }
            $id = Find-WtPlanStepId $e.OriginalSource
            if ($id -and $script:form.Steps) {
                $hit = $null
                $cell = Find-WtPlanCell $e.OriginalSource
                if ($cell -and $cell.View -and $e.CursorLeft -ge 0) { $hit = Get-WtPlanHit $cell ([Windows.Input.Mouse]::GetPosition($cell.View)) }
                Update-WtPlanStepMenu $id $hit
                if (-not $script:form.StepMenu.Items.Count) { $e.Handled = $true }
            }
        })
}
function Get-WtPlanBoxToken($Box) {
    $session = Get-WtPlanBoxSession $Box
    $edit = if ($session -and $session.Edit) { $session.Edit } else { [pscustomobject]@{ Ids = $script:form.Ids } }
    $from = $Box.SelectionStart; $to = $from + $Box.SelectionLength
    foreach ($token in (Find-WtWorkplanEditTokens $edit $Box.Text)) { if ($from -ge $token.Start -and $to -le $token.Start + $token.Length) { return $token } }
}
function Update-WtPlanBoxMenu($Box) {
    $form = $script:form
    $menu = $form.BoxMenu
    $menu.Items.Clear()
    $session = Get-WtPlanBoxSession $Box
    $line = Get-WtPlanCaretLine $session
    $token = Get-WtPlanBoxToken $Box
    $clip = $false
    try { $clip = [Windows.Clipboard]::ContainsText() } catch { }
    if (-not $form.ReadOnly) {
        if ($line) { [void]$menu.Items.Add((New-WtMenuItem $(if ($line.Command) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }) { Switch-WtPlanLineCommand })) }
        [void]$menu.Items.Add((New-WtSubmenuItem '자리표 넣기' -Fill { param($v) New-WtPlanInsertEntries $v } -Value $Box))
        if ($token -and $token.Kind -in 'blank', 'site') { [void]$menu.Items.Add((New-WtMenuItem $(if ($token.Kind -eq 'blank') { '현장 빈칸으로 바꾸기' } else { '빈칸으로 바꾸기' }) { param($v) Switch-WtPlanBlank $v } $Box)) }
        [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    }
    foreach ($spec in @('Cut', '잘라내기', 'Ctrl+X'), @('Copy', '복사', 'Ctrl+C'), @('Paste', '붙여넣기', 'Ctrl+V'), $null, @('SelectAll', '모두 선택', 'Ctrl+A')) {
        if (-not $spec) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()); continue }
        $why = switch ($spec[0]) {
            { $_ -in 'Cut', 'Paste' } { if ($form.ReadOnly) { '읽기만 할 수 있습니다' } }
            { $_ -in 'Cut', 'Copy' } { if (-not $Box.SelectionLength) { '글을 먼저 선택하세요' } }
            'Paste' { if (-not $clip) { '붙여넣을 글이 없습니다' } }
        }
        $item = New-WtMenuItem $spec[1] { param($v) $target = $v.Box; [void]$target.Focus(); switch ($v.What) { 'Cut' { $target.Cut() } 'Copy' { $target.Copy() } 'Paste' { $target.Paste() } 'SelectAll' { $target.SelectAll() } } } @{ Box = $Box; What = $spec[0] }
        $item.InputGestureText = $spec[2]
        $item.IsEnabled = -not $why
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        if ($why) { $item.ToolTip = @($why)[0] }
        [void]$menu.Items.Add($item)
    }
}
function Switch-WtPlanBlank($Box) {
    $token = Get-WtPlanBoxToken $Box
    if (-not $token -or $token.Kind -notin 'blank', 'site') { return }
    $Box.BeginChange()
    try { $Box.Select($token.Start, $token.Length); $Box.SelectedText = if ($token.Kind -eq 'blank') { '{현장}' } else { '[   ]' }; $Box.Select($Box.SelectionStart + $Box.SelectionLength, 0) } finally { $Box.EndChange() }
}
function Update-WtPlanStepMenu([string]$Id, $Hit) {
    $form = $script:form
    $menu = $form.StepMenu
    $menu.Items.Clear()
    if ($form.ReadOnly -or -not $form.Numbers.ContainsKey($Id)) { return }
    $index = $form.Numbers[$Id] - 1
    $step = $form.Plan.steps[$index]
    $act = { param($v) Invoke-WtPlanOn 'Act' $v.What, $v.Arg }
    if ($Hit -and $Hit.Line -lt $step.lines.Count) {
        $line = $step.lines[$Hit.Line]
        if (([string]$line.text).Trim()) {
            $isCommand = [bool](Test-WtWorkplanCommand $line)
            [void]$menu.Items.Add((New-WtMenuItem $(if ($isCommand) { '글로 바꾸기' } else { '명령어 줄로 바꾸기' }) $act @{ What = 'command'; Arg = @{ Key = "steps/$Id/lines"; Line = $Hit.Line; Command = -not $isCommand; Text = [string]$line.text } } -Icon 0xE756))
            [void]$menu.Items.Add([Windows.Controls.Separator]::new())
        }
    }
    [void]$menu.Items.Add((New-WtMenuItem '위에 단계 추가' $act @{ What = 'insert'; Arg = @{ Before = $Id } } -Icon 0xE710))
    [void]$menu.Items.Add((New-WtMenuItem '아래에 단계 추가' $act @{ What = 'insert'; Arg = @{ After = $Id } } -Icon 0xE710))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    $up = New-WtMenuItem '위로' $act @{ What = 'shift'; Arg = @($Id, -1) } -Icon 0xE74A; $up.InputGestureText = 'Alt+↑'
    $down = New-WtMenuItem '아래로' $act @{ What = 'shift'; Arg = @($Id, 1) } -Icon 0xE74B; $down.InputGestureText = 'Alt+↓'
    foreach ($pair in @($up, ($index -gt 0), '맨 위 단계입니다.'), @($down, ($index -lt $form.Plan.steps.Count - 1), '맨 아래 단계입니다.')) {
        $pair[0].IsEnabled = $pair[1]
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($pair[0], $true)
        if (-not $pair[1]) { $pair[0].ToolTip = $pair[2] }
        [void]$menu.Items.Add($pair[0])
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '삭제' $act @{ What = 'remove'; Arg = $Id } -Icon 0xE74D -Danger))
}
function Open-WtPlanPhaseMenu($Cell) {
    $form = $script:form
    if ($form.ReadOnly -or -not $form.Numbers.ContainsKey($Cell.Step)) { return }
    $now = $form.Plan.steps[$form.Numbers[$Cell.Step] - 1].phase
    $menu = New-WtHomePinContextMenu
    foreach ($name in $script:phases) { [void]$menu.Items.Add((New-WtMenuItem $name { param($v) Invoke-WtPlanOn 'Act' 'set', $v } @{ Key = $Cell.Key; Value = $name } -Checked:($now -ceq $name))) }
    $menu.Tag = $Cell.Button
    $menu.Add_Closed({ param($s, $e) $s.Tag.ContextMenu = $null })   # 남겨 두면 다음 우클릭이 옛 메뉴를 연다
    $Cell.Button.ContextMenu = $menu
    Open-WtButtonMenu $Cell.Button
}

# ---- 포커스와 보던 자리
function Get-WtPlanFocusKey { $cell = Find-WtPlanCell ([Windows.Input.Keyboard]::FocusedElement); if ($cell) { $cell.Key } else { '' } }
function Test-WtPlanFocusLost {
    $element = [Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $element -or $element -is [Windows.Window]) { return $true }
    if ($element -isnot [Windows.UIElement]) { return $false }
    $source = [Windows.PresentationSource]::FromVisual($element)
    -not $element.IsVisible -or -not $source -or [object]::ReferenceEquals($source.RootVisual, $element)
}
function Set-WtPlanCellFocus([string]$Key) {
    $form = $script:form
    if (-not $form.Plan) { return }
    $cell = Get-WtPlanCell $Key
    if (-not $cell) { $cell = switch ($form.Tab) { 'info' { $form.Cells['title'] } 'impact' { $form.Cells['risk'] } }; if (-not $cell) { if ($form.StepEnd) { [void]$form.StepEnd.Focus() }; return } }
    Show-WtPlanPlace $cell
    $form.Quiet = $true
    try { $target = if ($cell.Box) { $cell.Box } elseif ($cell.View) { $cell.View } elseif ($cell.Button) { $cell.Button } else { $cell.Choice[0] }; [void]$target.Focus() } finally { $form.Quiet = $false }
}
function Restore-WtPlanFocus([string]$Key) {
    $form = $script:form
    if (-not (Test-WtPlanFocusLost) -or $form.Edit -or -not $form.Root.IsVisible) { return }
    Set-WtPlanCellFocus $Key
}
function Save-WtPlanPlace {
    $form = $script:form
    if ($form.Edit) { $form.At = @{ Plan = [string]$form.Plan.id; Key = $form.Edit.Cell.Key; Caret = $form.Edit.Box.CaretIndex }; return }
    $form.At = if ($form.Left -and $form.Plan -and $form.Left.Plan -ceq $form.Plan.id -and [Environment]::TickCount64 - $form.Left.Tick -lt 1500) { $form.Left } else { $null }
}
function Restore-WtPlanPlace {
    $form = $script:form
    $at = $form.At; $form.At = $null
    if (-not $at -or -not $form.Plan -or $form.Plan.id -cne $at.Plan -or $form.ReadOnly -or -not $form.Root.IsVisible) { return }
    $focus = [Windows.Input.Keyboard]::FocusedElement
    if ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and $focus.IsVisible) { return }
    if (Open-WtPlanCell $at.Key) { $box = $form.Cells[$at.Key].Box; if ($box) { $box.Select([Math]::Min($at.Caret, $box.Text.Length), 0) } }
}

Export-ModuleMember -Function New-WtPlanForm, Get-WtPlanForm, Set-WtPlanForm, Set-WtPlanFormPlan, Update-WtPlanForm, Set-WtPlanFormIssues, Set-WtPlanFormFound, Show-WtPlanTarget, Show-WtPlanStep, Set-WtPlanCellFocus, Get-WtPlanFocusKey,
    Open-WtPlanCell, Close-WtPlanCell, Get-WtPlanDraft, Get-WtPlanOpenCell, Test-WtPlanDateOpen, Test-WtPlanDateTyping, Test-WtPlanDateBroken, Test-WtPlanDateReady, Use-WtPlanDateBehind, Set-WtPlanRaw, Sync-WtPlanSession,
    Get-WtPlanValueAt, Get-WtPlanRowsOf, Get-WtPlanChange, Test-WtPlanFocusLost, Get-WtPlanFieldLabel, Set-WtPlanLineCommand, Restore-WtPlanFocus, Save-WtPlanPlace, Restore-WtPlanPlace, Complete-WtPlanBuild
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanForm.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanFormats.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanFormats' -ScriptBlock {
<#
.SYNOPSIS
    작업계획서 출력 양식을 찾고 선택한 양식의 확인과 문서 생성을 호출한다.
.DESCRIPTION
    모듈 범위는 이름 충돌을 막는다. 같은 프로세스에서 실행하므로 신뢰하는 모듈만 둔다.
    문서 저장과 실제 번호 부여는 호출자가 Start-WtOutputFile로 처리한다.
.EXAMPLE
    Get-WtWorkplanFormats -Refresh
    $bytes = ConvertTo-WtWorkplanFormatDocx -Plan $plan -FormatId detail
#>
#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$script:formatCache = $null
$script:invalidFileChar = [regex]::new('[<>:"/\\|?*\x00-\x1F\s]')
$script:fileVersion = [regex]::new('\A([0-9]+)\.docx\z', [Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant')

function Get-WtWorkplanFormatFolder([switch]$Create) {
    Get-WtDataFolder 'workplan-formats' -Create:$Create
}

function Import-WtWorkplanFormat($File) {
    $zone = Get-Item -LiteralPath $File.FullName -Stream Zone.Identifier -ErrorAction SilentlyContinue
    if ($zone) { throw 'Zone.Identifier가 있는 양식은 불러오지 않습니다.' }
    $module = New-Module -ArgumentList $File.FullName -ScriptBlock {
        param($Path)
        $ErrorActionPreference = 'Stop'
        $loaded = Import-Module -Name $Path -PassThru -Scope Local -Force -DisableNameChecking -ErrorAction Stop
        $factory = $loaded.ExportedCommands['Get-WtWorkplanFormat']
        if (!$factory) { throw 'Get-WtWorkplanFormat을 내보내야 합니다.' }
        $script:definition = & $factory
        Export-ModuleMember -Function @()
    }
    $format = & $module { $script:definition }
    if (!(Test-WtRecordObject $format)) { throw '양식 정의 하나를 반환해야 합니다.' }
    foreach ($key in 'Id','Name','FileSuffix') {
        if ($format.$key -isnot [string] -or [string]::IsNullOrWhiteSpace($format.$key)) { throw "양식의 $key 값이 없습니다." }
    }
    if ($format.Id -ieq 'detail') { throw 'detail은 내장 양식 전용입니다.' }
    if ($format.Id -cnotmatch '\A[a-zA-Z0-9][a-zA-Z0-9_-]*\z') { throw '양식 Id에는 영문, 숫자, 붙임표와 밑줄을 쓰세요.' }
    if ($format.FileSuffix -match '[<>:"/\\|?*\x00-\x1F]') { throw 'FileSuffix에 파일 이름으로 쓸 수 없는 글자가 있습니다.' }
    if ($format.Terms -isnot [Collections.IDictionary] -and $format.Terms -isnot [pscustomobject]) { throw '양식에 Terms 사전이 필요합니다.' }
    if ($format.Render -isnot [scriptblock]) { throw '양식에 Render 함수가 필요합니다.' }
    if ($null -ne $format.Validate -and $format.Validate -isnot [scriptblock]) { throw 'Validate는 스크립트 블록이어야 합니다.' }
    $format
}

function New-WtWorkplanTemplateFormat($File, $Known) {
    $path = $File.FullName
    $check = Test-WtWorkplanDocxTemplate -Path $path
    if (!$check.Ok) { throw $check.Error }
    $name = [IO.Path]::GetFileNameWithoutExtension($path)
    $suffix = $name -replace '[<>:"/\\|?*\x00-\x1F]', ''
    if ([string]::IsNullOrWhiteSpace($suffix)) { throw '확장자 앞에 양식 이름을 입력하세요.' }
    $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($name))
    $hex = [Convert]::ToHexString($hash).ToLowerInvariant()
    for ($length = 8; $length -le $hex.Length; $length += 4) {
        $id = 'tpl-' + $hex.Substring(0, $length)
        if (!$Known.ContainsKey($id)) { break }
    }
    $convert = Get-Command ConvertTo-WtWorkplanTemplateDocx -CommandType Function
    @{
        Id=$id; Name=$name; FileSuffix=$suffix; Terms=@{}
        Render={
            param($PlanCopy, $Helper, $MergedTerms)
            & $convert -TemplatePath $path -Plan $PlanCopy -Terms $MergedTerms
        }.GetNewClosure()
    }
}

function New-WtWorkplanFormatEntry($Definition, [string]$Source, $Overrides) {
    $terms = @{}
    $byName = if ([IO.Path]::GetExtension($Source) -ieq '.docx') { $Overrides[$Definition.Name] }
    foreach ($map in $Definition.Terms, $Overrides['*'], $Overrides[$Definition.Id], $byName) {
        if (!$map) { continue }
        $keys = if ($map -is [Collections.IDictionary]) { $map.psbase.Keys } else { $map.PSObject.Properties.Name }
        foreach ($key in $keys) {
            if ($map.$key -is [string]) { $terms[$key] = $map.$key }
        }
    }
    [pscustomobject]@{
        Id=$Definition.Id; Name=$Definition.Name; FileSuffix=$Definition.FileSuffix
        Source=$Source; State='ok'; Error=''; Terms=$terms
        Validate=$Definition.Validate; Render=$Definition.Render
    }
}

function New-WtWorkplanFormatError([string]$Source, [string]$Reason) {
    [pscustomobject]@{
        Id=''; Name=[IO.Path]::GetFileName($Source); FileSuffix=''; Terms=@{}
        Source=$Source; State='error'; Error=$Reason; Render=$null; Validate=$null
    }
}

function Get-WtWorkplanFormats([switch]$Refresh) {
    $builtin = @{ Id='detail'; Name='상세 작업계획서'; FileSuffix=''; Terms=@{} }
    $overrides = @{}
    $files = @()
    $problem = $null
    try {
        $folder = Get-WtWorkplanFormatFolder
        $dir = [IO.DirectoryInfo]::new($folder)
        $files = @(if ($dir.Exists) {
            $dir.GetFiles('*.psm1') | Sort-Object Name
            $dir.GetFiles('*.docx') | Where-Object { !$_.Name.StartsWith('~$') } | Sort-Object Name
        })
        $termsFile = [IO.FileInfo]::new((Join-Path $folder 'terms.json'))
        $stamp = @(
            $folder
            $dir.LastWriteTimeUtc.Ticks
            foreach ($file in $files) { $file.Name; $file.LastWriteTimeUtc.Ticks; $file.Length }
            if ($termsFile.Exists) { $termsFile.LastWriteTimeUtc.Ticks; $termsFile.Length }
        ) -join '|'
        if (!$Refresh -and $script:formatCache.Stamp -ceq $stamp) {
            $script:formatCache.Entries
            return
        }
        if ($termsFile.Exists) {
            try {
                $maps = [IO.File]::ReadAllText($termsFile.FullName) | ConvertFrom-Json -AsHashtable -DateKind String -Depth 10
                if ($maps -is [Collections.IDictionary]) {
                    foreach ($id in $maps.psbase.Keys) {
                        if ($maps[$id] -is [Collections.IDictionary]) { $overrides[$id] = $maps[$id] }
                    }
                }
            } catch { $overrides = @{} }
        }
    } catch {
        $problem = New-WtWorkplanFormatError 'workplan-formats' $_.Exception.Message
    }
    $known = @{ detail=$true }
    $entries = @(
        New-WtWorkplanFormatEntry $builtin builtin $overrides
        if ($problem) { $problem }
        foreach ($file in $files) {
            try {
                $definition = if ($file.Extension -ieq '.docx') {
                    New-WtWorkplanTemplateFormat $file $known
                } else { Import-WtWorkplanFormat $file }
                if ($known.ContainsKey($definition.Id)) { throw "이미 등록된 양식 Id입니다. ($($definition.Id))" }
                New-WtWorkplanFormatEntry $definition $file.FullName $overrides
                $known[$definition.Id] = $true
            } catch {
                New-WtWorkplanFormatError $file.FullName $_.Exception.Message
            }
        }
    )
    if (!$problem) { $script:formatCache = @{ Stamp=$stamp; Entries=$entries } }
    $entries
}

function Get-WtWorkplanSelectedFormat([string]$FormatId) {
    foreach ($item in Get-WtWorkplanFormats) {
        if ($item.State -ceq 'ok' -and $item.Id -ceq $FormatId) { return $item }
    }
    throw "사용할 수 없는 출력 양식입니다. ($FormatId)"
}

function Invoke-WtWorkplanFormatValidate($Plan, [string]$FormatId='detail') {
    $format = Get-WtWorkplanSelectedFormat $FormatId
    if ($format.Validate) {
        $snapshot = Copy-WtItem $Plan
        & $format.Validate $snapshot (New-WtWorkplanDocxHelper) $format.Terms.Clone()
    }
}

function ConvertTo-WtWorkplanFormatDocx($Plan, [string]$FormatId='detail') {
    $format = Get-WtWorkplanSelectedFormat $FormatId
    $snapshot = Copy-WtItem $Plan
    $bytes = if ($FormatId -ceq 'detail') {
        ConvertTo-WtWorkplanDocx $snapshot -Terms $format.Terms
    } else {
        & $format.Render $snapshot (New-WtWorkplanDocxHelper) $format.Terms.Clone()
    }
    if ($bytes -is [object[]] -and $bytes.Count -and !($bytes.Where({ $_ -isnot [byte] },'First').Count)) { $bytes = [byte[]]$bytes }
    if ($bytes -isnot [byte[]] -or $bytes.Length -lt 4 -or $bytes[0] -ne 80 -or $bytes[1] -ne 75 -or $bytes[2] -ne 3 -or $bytes[3] -ne 4) {
        throw "양식이 올바른 docx 바이트를 반환하지 않았습니다. ($FormatId)"
    }
    , $bytes
}

function Get-WtWorkplanFileName($Plan, [string]$FormatId='detail', [string[]]$Existing) {
    $date = ConvertFrom-WtDateText $Plan.schedule.startDate
    if ($null -eq $date) { throw '파일 이름을 만들려면 작업 일자가 필요합니다.' }
    $title = if ([string]::IsNullOrWhiteSpace($Plan.title)) { '제목없음' } else { $script:invalidFileChar.Replace($Plan.title, '_') }
    if ($title.Length -gt 60) { $title = $title.Substring(0, $(if ([char]::IsHighSurrogate($title[59])) { 59 } else { 60 })) }
    $suffix = if ($FormatId -ceq 'detail') { '' } else { '_' + (Get-WtWorkplanSelectedFormat $FormatId).FileSuffix }
    $prefix = "작업계획서_${title}_$($date.ToString('yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture))${suffix}_v"
    $max = 0L
    foreach ($build in $Plan.builds) {
        if ($build.formatId -cne $FormatId) { continue }
        $n = ConvertFrom-WtWhole $build.n 1 ([long]::MaxValue)
        if ($null -ne $n -and $n -gt $max) { $max = $n }
    }
    foreach ($name in $Existing) {
        $name = [IO.Path]::GetFileName($name)
        if (-not $name -or -not $name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
        $match = $script:fileVersion.Match($name.Substring($prefix.Length))
        $n = 0L
        if ($match.Success -and [long]::TryParse($match.Groups[1].Value, [ref]$n) -and $n -gt $max) { $max = $n }
    }
    if ($max -eq [long]::MaxValue) { throw '다음 파일 판 번호를 만들 수 없습니다.' }
    $n = $max + 1L
    [pscustomobject]@{ Name = "$prefix$($n.ToString([Globalization.CultureInfo]::InvariantCulture)).docx"; N = $n; Stem = $prefix; After = $max }
}

Export-ModuleMember -Function Get-WtWorkplanFormatFolder, Get-WtWorkplanFormats, Invoke-WtWorkplanFormatValidate,
    ConvertTo-WtWorkplanFormatDocx, Get-WtWorkplanFileName
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanFormats.psm1 끝 ----

# ---- addons\workflows\workplan\WorkplanSide.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.workplan.WorkplanSide' -ScriptBlock {
# 작업계획서의 오른쪽 카드: 확인(내기 전에 찾은 잘못과 빠진 것, 만든 파일)과 단계(목차)를 오간다.
# 그리기만 한다. 누른 것은 On으로 알리고, 그 자리로 가는 것과 계획서를 고치는 일은 Workplan.psm1이 한다.
#   New-WtPlanSide -On @{ Issue { param($Issue) }, Date { }, Allow { param($Issues) }, Convert { param($Check) }, Go { param($Id) }, Act { param($What, $Arg) }, File { param($What, $Path) } }
#   Update-WtPlanChecks, Update-WtPlanOutline, Set-WtPlanOutlineCurrent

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

function Get-WtPlanIssuePlace($Issue) {
    if ($Issue.Step) { return "$($script:side.Numbers[$Issue.Step])단계" }
    switch ([string]$Issue.Scope) { 'impacts' { return '영향' } 'tests' { return '테스트' } { $_ -in 'extra', 'custom' } { return '확장' } }
    if ($Issue.Tab -ceq 'impact') { '원복' } else { '기본' }
}
function Get-WtPlanIssueText($Issue) {
    $side = $script:side
    if ($Issue.Check -ceq '빈칸' -and (-not $Issue.Length -or (-not $Issue.Step -and ([string]$Issue.Text).Trim() -ceq $Issue.Match))) { return Get-WtPlanFieldLabel $Issue.Field }
    $raw = [string]$Issue.Text
    $plain = $Issue.Scope -ceq 'plan' -or $Issue.Field -ceq 'who'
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

function Add-WtPlanCheckHead([string]$Level, [string]$Title, [string]$Count, [string]$Tip, [scriptblock]$OnClick) {
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Plan.CheckHead'
    $icon = New-WtIcon $(switch ($Level) { 'error' { 0xEB90 } 'warning' { 0xE814 } default { 0xEC61 } })
    Set-WtStyle $icon $(if ($Level -in 'error', 'warning') { "Plan.CheckIcon.$Level" } else { 'Plan.CheckIcon' })
    [Windows.Automation.AutomationProperties]::SetName($icon, $(switch ($Level) { 'error' { '오류' } 'warning' { '경고' } default { '정상' } }))
    $number = New-WtText $Count 'Plan.CheckCount'
    [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [Windows.Controls.DockPanel]::SetDock($number, 'Right')
    foreach ($x in $icon, $number, (New-WtText $Title 'Plan.CheckTitle')) { [void]$head.Children.Add($x) }
    if ($Tip) { $head.ToolTip = $Tip }
    if (-not $OnClick) { [void]$script:side.Checks.Children.Add($head); return }
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Plan.CheckHeadButton'
    $button.Content = $head
    [Windows.Automation.AutomationProperties]::SetName($button, "$Title $Count")
    $button.Add_Click($OnClick)
    [void]$script:side.Checks.Children.Add($button)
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
맨 위는 늘 작업 일시 줄, 그다음 걸린 확인(차례대로), 끝에 깨끗한 단계 참조와 날짜, 만든 파일
#>
function Update-WtPlanChecks($Plan, [object[]]$Issues, $Counts, [datetime]$Today, [bool]$ReadOnly) {
    $side = $script:side
    $side.Plan = $Plan; $side.ReadOnly = $ReadOnly
    $side.Numbers = if ($Plan) { Get-WtWorkplanNumbers $Plan }
    $side.Counts['checks'].Text = if ($Plan) { [string]$Issues.Count } else { '' }
    $list = @(foreach ($issue in $Issues) { @{ Issue = $issue; Place = (Get-WtPlanIssuePlace $issue); Text = $(if ($null -eq $issue.Start) { [string]$issue.Text } else { Get-WtPlanIssueText $issue }) } })
    $convert = @{}
    if ($Plan -and -not $ReadOnly) { foreach ($check in (Get-WtWorkplanChecks)) { if ($check.Convert) { $convert[$check.Name] = Test-WtWorkplanConvert $Plan @($Issues | Where-Object Check -CEQ $check.Name) } } }
    $sign = if ($Plan) {
        "$(@($convert.Keys | Sort-Object | ForEach-Object { "$_$($convert[$_])" }) -join ',')|$($Plan.schedule.startDate)|$($Plan.schedule.endDate)|$($Today.Ticks)|$ReadOnly|$($Counts.Dates),$($Counts.Refs),$($Counts.Sites)|$(@($Plan.builds | ForEach-Object { "$($_.formatId)$($_.n)@$($_.at)" }) -join ';')|$(@($side.More) -join ',')|" +
        (@($list | ForEach-Object { "$($_.Issue.Check)/$($_.Issue.Level)/$($_.Issue.Key)/$($_.Issue.Line)/$($_.Issue.Start)/$($_.Issue.Length)/$($_.Place)/$($_.Text)" }) -join "`n")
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

    $info = Get-WtWorkplanScheduleInfo $Plan $Today
    $dateIssues = @($list | Where-Object { $_.Issue.Check -ceq '작업 일시' })
    $level = if (@($dateIssues | Where-Object { $_.Issue.Level -ceq 'error' }).Count) { 'error' } elseif ($dateIssues.Count) { 'warning' } else { '' }
    if ($null -eq $info.StartDate) { Add-WtPlanCheckHead $level '작업 일시 없음' '' '' { Invoke-WtPlanSideOn 'Date' } }
    else {
        $gap = switch ($info.State) { 'active' { '진행 중' } 'past' { Format-WtPlanGap $info.EffectiveEndDate $Today } default { Format-WtPlanGap $info.StartDate $Today } }
        Add-WtPlanCheckHead $level (Format-WtDate $info.StartDate -Kind text -End $info.EffectiveEndDate) $gap (Format-WtDate $info.StartDate 'yyyy-MM-dd (ddd)') { Invoke-WtPlanSideOn 'Date' }
    }
    foreach ($one in $dateIssues) { if ($null -ne $info.StartDate -or $one.Issue.Field -cne 'startDate') { Add-WtPlanIndexedRow $list $one $false } }

    foreach ($check in (Get-WtWorkplanChecks)) {
        if ($check.Name -ceq '작업 일시') { continue }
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
                $all = New-WtButton $(if ($check.Convert -ceq 'date') { '모두 작업일로' } else { '모두 잇기' }); Set-WtStyle $all 'Plan.CheckAll'; $all.Tag = $check.Name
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
    Add-WtPlanCheckLine
    [void]$side.Checks.Children.Add((New-WtText "만든 파일$(if ($Plan.builds.Count) { " $($Plan.builds.Count)" })" 'Plan.BuildTitle'))
    if ($Plan.builds.Count) { foreach ($build in (Get-WtPlanBuildOrder $Plan)) { Add-WtPlanBuildRow $build $Today } }
    else { [void]$side.Checks.Children.Add((New-WtText '만든 파일이 없습니다.' 'T.CaptionMuted')) }
    Test-WtPlanBuilds
    if ($focusAt -ge 0 -and $side.Rows.Count) { [void]$side.Rows[[Math]::Min($focusAt, $side.Rows.Count - 1)].Button.Focus() }
    elseif ($inside) { [void]$side.Tabs['checks'].Focus() }
}
function Get-WtPlanBuildOrder($Plan) { $builds = @($Plan.builds); foreach ($i in (0..($builds.Count - 1) | Sort-Object -Descending { (ConvertFrom-WtStamp $builds[$_].at).UtcTicks }, { $_ })) { $builds[$i] } }
function Add-WtPlanBuildRow($Build, [datetime]$Today) {
    $path = [string]$Build.path
    $at = (ConvertFrom-WtStamp $Build.at).LocalDateTime
    $when = if ($at.Date -eq $Today.Date) { "오늘 $($at.ToString('HH:mm'))" } else { Format-WtDate $at -Kind table -Time -Today $Today }
    $name = New-WtText ([string]$Build.formatName) 'T.Body'; $name.TextWrapping = 'NoWrap'; $name.TextTrimming = 'CharacterEllipsis'
    $version = New-WtText "v$($Build.n)" 'Plan.CheckCount'; $time = New-WtText $when 'T.CaptionMuted'
    $top = [Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($version, 'Right')
    foreach ($x in $version, $name) { [void]$top.Children.Add($x) }
    $col = New-WtStack
    foreach ($x in $top, $time) { [void]$col.Children.Add($x) }
    $row = [Windows.Controls.Button]::new(); Set-WtStyle $row 'Plan.BuildRow'
    $row.Content = $col; $row.Tag = $path
    [Windows.Automation.AutomationProperties]::SetName($row, "$($name.Text) $($version.Text) $($time.Text) 열기")
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($row, $true)
    $row.Add_Click({ param($s, $e) Invoke-WtPlanSideOn 'File' @('open', [string]$s.Tag) })
    $row.ContextMenu = New-WtHomePinContextMenu
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '열기' { param($v) Invoke-WtPlanSideOn 'File' @('open', $v) } $path -Icon 0xE8A5))
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '폴더에서 보기' { param($v) Invoke-WtPlanSideOn 'File' @('reveal', $v) } $path -Icon 0xE838))
    [void]$row.ContextMenu.Items.Add((New-WtMenuItem '경로 복사' { param($v) Invoke-WtPlanSideOn 'File' @('copy', $v) } $path -Icon 0xE8C8))
    [void]$script:side.Checks.Children.Add($row)
    $script:side.Builds.Add(@{ Path = $path; Row = $row; Texts = @(@($name, 'B.Text.Primary'), @($version, 'B.Text.Tertiary'), @($time, 'B.Text.Tertiary')) })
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
        if ($faint) { $name = '제목 없음' }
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

Export-ModuleMember -Function New-WtPlanSide, Test-WtPlanBuilds, Update-WtPlanChecks, Update-WtPlanOutline, Set-WtPlanOutlineCurrent, Set-WtPlanOutlineFocus, Set-WtPlanSideTab, Hide-WtPlanSideOverlay, Format-WtPlanGap, Get-WtPlanBuildOrder
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\workplan\WorkplanSide.psm1 끝 ----

Export-ModuleMember -Function @()
