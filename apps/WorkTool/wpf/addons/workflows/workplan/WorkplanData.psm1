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

# 자리표로 보지 않는 것: 바로 앞이 $인 것, 양쪽이 함께 겹친 {{ }}. 셸의 {a,b} 안에서는 자리표로 본다.
# 여러 확인에서 쓰는 무늬는 불러올 때 한 번 만든다.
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

# 날짜 목록 자체에는 역할이 없다. 복사 당시 일정 또는 저장소의 원본 일정만 근거로 쓴다.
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
    # id가 겹치면 읽을 때처럼 첫 항목이 그 계획서다(뒤의 것은 고칠 항목으로 그대로 둔다)
    for ($i = 0; $i -lt $Store.Items.Count; $i++) {
        $item = $Store.Items[$i]
        if ((Test-WtRecordObject $item) -and $item.id -is [string] -and [string]::Equals($item.id, $Id, [StringComparison]::Ordinal)) { return $i }
    }
    -1
}

# -Owned: 부르는 쪽이 이 계획서와 그 안의 객체를 다시 고치지 않는다. 통째로 복사하지 않고 같이 쓴다(화면이 자주 저장할 때)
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

# 지운 것을 실행 취소한다. 내용이 비워진(90일 지난) 항목은 되살리지 않는다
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

# 작업 일자 칸에 친 글 → 날짜. 2026-12-04, 20261204, 12/4, 12-4, 1204 (구분 글자는 - / . 중 하나). 해가 없으면 $Today의 해이고,
# 그 날이 이미 지났고 내년의 그 날이 오늘부터 90일 안이면 내년이다(12월에 친 1/5). 빈 글이면 Empty, 읽지 못하면 Date가 $null이다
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

# 다 친 날짜 글인지: 읽히고, 뒤에 숫자를 하나 더 쳐도 다른 날짜가 되지 않는다(2026-12-3, 12/1은 2026-12-30, 12/15를 치는 중일 수 있다)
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
    # 양 끝에서 시각이 맞지 않는 날만 제외하면 남는 후보는 연속이다.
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


# 확인, 찾아 바꾸기, 참조 계산의 공통 순서. 표와 단계는 순서 대신 id로 찾는다.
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

# Objects(줄 목록 칸): 줄 차례대로 그 줄이 이어받을 저장한 줄(없으면 $null). 글을 고치는 동안 Move-WtWorkplanEditObjects로 옮긴 것이다.
# 주지 않거나 $null인 줄은 같은 글의 남은 줄에서 명령 표시와 모르는 칸을 잇는다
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

    # 같은 글이 되풀이돼도 앞 줄의 명령 표시와 모르는 칸부터 한 번씩 잇는다.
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
        # 이어받을 것(명령 표시, 모르는 칸)이 없는 줄이 대부분이라 복사하지 않고 새로 만든다 (치는 동안 자주 부른다)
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
        # 이어진 한 줄: 앞에 남은 글이 있으면 앞 줄, 없으면 뒤에 남은 글의 줄
        $next.Add($(if ($atStart -and -not $atEnd) { & $one ($first + $gone) } else { & $one $first }))
    } else {
        $next.Add($(if (-not $atStart) { & $one $first }))
        for ($i = 1; $i -lt $new; $i++) { $next.Add($null) }
        $next.Add($(if (-not $atEnd -and ($atStart -or $gone)) { & $one ($first + $gone) }))
    }
    for ($i = $first + $gone + 1; $i -lt $Objects.Count; $i++) { $next.Add($Objects[$i]) }
    , $next.ToArray()
}

# 단계 순서가 바뀐 계획서에서, 열린 글의 {n단계}를 같은 단계의 새 번호로 바꿀 자리들 @{ Start; Length; Text }. $Edit.Ids는 글이 쓰는 옛 순서다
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

# 고치는 칸의 글에서 자리표, 빈칸의 자리를 찾는다 (옅은 바탕을 그리는 데 쓴다). Kind는 Split과 같다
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

# 저장한 글 한 줄의 자리($Offset) → 고치는 칸에서 그 줄의 자리. 자리표 한가운데면 자리표 앞(-After면 뒤)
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

# 3자 병합. 양쪽이 같은 칸을 다르게 바꾸면 내 값을 남기고 위치를 돌려준다.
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
    # 칸 하나: 고친 쪽의 값. 둘 다 다르게 고쳤으면 내 값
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
        # 순서: 나만 바꿨으면 내 순서, 아니면 파일의 순서. 거기 없는 행는 자기 쪽에서 바로 앞에 있던 행 뒤에 끼운다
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

# 연도 없는 월일은 기간 안의 실제 연도, 사전일, 복사 이력 순으로 판정한다.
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

# 확인의 차례, 한꺼번에 바꾸기(Convert: date, step, ''), 괜찮음을 받는지(Allow)
function Get-WtWorkplanChecks {
    foreach ($name in $script:checkNames) {
        [pscustomobject]@{ Name = $name; Allow = $name -cin $script:allowable
            Convert = if ($name -cin '글로 적은 작업 일자', '지난 계획서 날짜') { 'date' } elseif ($name -ceq '글로 적은 단계 번호') { 'step' } else { '' } }
    }
}

# 자리표 수: 날짜, 이어진 단계 참조, 현장 빈칸. 자리표를 쓰지 않는 칸(작업 제목, 담당)은 세지 않는다
# Scope는 Find-WtWorkplanIssues와 같다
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

# 이 단계를 가리키는 참조 수 (단계를 지우기 전에 센다). 그 단계 안의 것은 세지 않는다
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

# 이전 검사 이후 바뀐 값, 허용한 값, 더 이상 같은 자리에서 검출되지 않는 값은 제외한다.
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

# 자리표를 같은 길이의 줄바꿈으로 가린 글(같은 줄은 앞서 본 것을 쓴다). 한 줄의 글에는 없는 글자라 찾을 글이 걸리지 않고, 식의 .도 넘지 못한다
function Get-WtWorkplanMasked([string]$Text) {
    $masked = $null
    if ($script:maskedLines.TryGetValue($Text, [ref]$masked)) { return $masked }
    if ($script:maskedLines.Count -gt 5000) { $script:maskedLines.Clear() }
    $masked = $Text
    foreach ($token in $script:tokens.Matches($Text)) { $masked = $masked.Remove($token.Index, $token.Length).Insert($token.Index, "`n" * $token.Length) }
    $script:maskedLines[$Text] = $masked
    $masked
}

# 찾은 자리를 화면 순서로: @{ Key; Line; Start; Length; Match }. 저장한 글의 한 줄 안에서만 찾고, 자리표와 겹치는 자리, 길이 0인 일치는 뺀다.
# 식이 틀리거나 시간 한도를 넘으면 .NET 오류를 그대로 올린다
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

# 글에 든 자리표를 차례로 이은 글(칸에서 고치면 자리표가 되는 글도). 바꾸기 앞뒤가 같아야 한다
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

# 위치를 현재 계획서의 id로 다시 찾고, 한 줄에서는 뒤에서부터 바꾼다.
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
