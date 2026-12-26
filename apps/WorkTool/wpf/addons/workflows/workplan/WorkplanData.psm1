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

# 찾아 바꾸기가 보는 표지의 칸. 화면 순서다(단계는 둘 사이)
$script:findHead = @('title', 'author', 'owner', 'time', 'vendor', 'target', 'dept', 'kindText', 'number', 'version', 'reason', 'impact', 'prepare')
$script:maskedLines = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)
$script:lineBreaks = [char[]]"`r`n"
$script:findTail = @('criteria', 'procedure', 'notify', 'deadline')

# 자리표로 보지 않는 것: 바로 앞이 $인 것, 양쪽이 함께 겹친 {{ }}. 셸의 {a,b} 안에서는 자리표로 본다.
# 여러 확인에서 쓰는 무늬는 불러올 때 한 번 만든다.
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

    # 저장할 때마다 단계 · 줄을 모두 보므로(60단계 600줄) 이 안에서는 함수를 부르지 않는다
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $known = $null
    foreach ($step in $Item.steps) {
        # 앞서 본 단계 객체(저장한 뒤에는 고치지 않는다)는 id만 다시 본다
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

    # 모르는 값은 날짜 등 다른 칸에 문제가 있어도 더 새 판에서 읽게 그대로 둔다.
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
        # 앞서 저장할 때 본 항목(핸들의 항목은 고치지 않는다)은 다시 보지 않는다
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

# 지운 것을 실행 취소한다. 내용이 비워진(90일 지난) 항목은 되살리지 않는다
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

# 저장한 줄을 화면 순서로 돌려준다. 검사와 번호가 바뀐 참조 수를 셀 때 함께 쓴다.
# Scope: '*' 모두 · '' 표지의 칸만 · 단계 id면 그 단계만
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
        # 이어받을 것(명령 표시 · 모르는 칸)이 없는 줄이 대부분이라 복사하지 않고 새로 만든다 (치는 동안 자주 부른다)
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

# 고치는 칸의 글에서 자리표 · 빈칸의 자리를 찾는다 (옅은 바탕을 그리는 데 쓴다). Kind는 Split과 같다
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

# 작업 일자 칸에 친 글 → 날짜. 2026-12-04 · 20261204 · 12/4 · 12-4 · 1204 (구분 글자는 - / . 중 하나). 해가 없으면 $Today의 해이고,
# 그 날이 이미 지났고 내년의 그 날이 오늘부터 90일 안이면 내년이다(12월에 친 1/5). 빈 글이면 Empty, 읽지 못하면 Date가 $null이다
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

# 다 친 날짜 글인지: 읽히고, 뒤에 숫자를 하나 더 쳐도 다른 날짜가 되지 않는다(2026-12-3 · 12/1은 2026-12-30 · 12/15를 치는 중일 수 있다)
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
    # 칸 하나: 고친 쪽의 값. 둘 다 다르게 고쳤으면 내 값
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
    # 순서: 나만 바꿨으면 내 순서, 아니면 파일의 순서. 거기 없는 단계는 자기 쪽에서 바로 앞에 있던 단계 뒤에 끼운다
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

# Scope를 주면 그 칸들만 본다('' 표지 · 단계 id). 치는 동안 고치는 단계만 다시 볼 때 쓰고, 결과의 차례는 확인 → 화면 순서 그대로다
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
                    # 작업 일자의 해에 없는 날(평년 2월 29일)은 지난 계획서 날짜일 때만 본다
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

# 확인의 차례 · 한꺼번에 바꾸기(Convert: date · step · '') · 괜찮음을 받는지(Allow)
function Get-WtWorkplanChecks {
    foreach ($name in $script:checkNames) {
        [pscustomobject]@{ Name = $name; Allow = $name -cin $script:allowable
            Convert = if ($name -cin '글로 적은 작업 일자', '지난 계획서 날짜') { 'date' } elseif ($name -ceq '글로 적은 단계 번호') { 'step' } else { '' } }
    }
}

# 자리표 수: 날짜 · 이어진 단계 참조 · 현장 빈칸. 자리표를 쓰지 않는 칸(작업 제목 · 담당)은 세지 않는다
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

# 걸린 글 하나를 바꾼 줄. 지금 줄에서도 같은 자리가 통째로 걸리지 않거나(앞뒤 글자가 바뀌어 다른 값이 된 자리), 바꿔도 자리표가 되지 못하면 $null
function Get-WtWorkplanConverted([string]$Line, $One, [string[]]$Ids, $Alive) {
    $start = $One.Start; $length = $One.Length
    if ($null -eq $start -or $start -lt 0 -or $length -le 0 -or $start + $length -gt $Line.Length -or
        -not [string]::Equals($Line.Substring($start, $length), $One.Match, [StringComparison]::Ordinal)) { return }
    $replacement = Get-WtWorkplanReplacement $One $Ids
    if (-not $replacement -or -not $Alive.Contains("$start+$length")) { return }
    $next = $Line.Remove($start, $length).Insert($start, $replacement)
    # $나 겹친 중괄호에 붙어 자리표가 되지 못하는 자리는 그대로 둔다
    $real = @($script:tokens.Matches($next) | Where-Object { $_.Index -ge $start -and $_.Index -lt $start + $replacement.Length }).Count
    if ($real -eq $script:tokens.Matches($replacement).Count) { $next }
}
# 줄에서 통째로 걸리는 자리들
function Get-WtWorkplanAlive([string]$Line) {
    $alive = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($match in $script:scan.Matches($Line)) {
        $suffix = $match.Groups['weekdaySuffix']
        $end = if ($suffix.Success) { $suffix.Index + $suffix.Length } else { $match.Index + $match.Length }
        [void]$alive.Add("$($match.Index)+$($end - $match.Index)")
    }
    , $alive
}

# 방금 찾은 확인 결과 중 한꺼번에 바꿀 수 있는 것이 하나라도 있는지. 치는 동안 자주 부르므로 계획서를 복사하지 않는다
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
# 찾아 바꾸기가 보는 칸의 키를 화면 순서로
function Get-WtWorkplanFindKeys($Plan) {
    foreach ($field in $script:findHead) { if ($field -cne 'kindText' -or [string]$Plan.fields.kind -ceq '기타') { $field } }
    foreach ($step in $Plan.steps) { foreach ($part in 'time', 'body', 'who') { "$($step.id)/$part" } }
    $script:findTail
}

# 찾는 줄을 화면 순서로: @(칸의 키, 줄 번호, 글, 자리표를 쓰는지). 키는 화면의 칸(title · 칸 이름 · <단계 id>/time · /body · /who)이고 body의 0번째 줄은 단계 이름이다.
# 작업 일자와, 기타가 아닐 때의 기타 내용은 뺀다. 빈 줄도 뺀다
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

# 찾은 자리를 화면 순서로: @{ Key; Line; Start; Length; Match }. 저장한 글의 한 줄 안에서만 찾고, 자리표와 겹치는 자리 · 길이 0인 일치는 뺀다.
# 식이 틀리거나 시간 한도를 넘으면 .NET 오류를 그대로 올린다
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

# 글에 든 자리표를 차례로 이은 글(칸에서 고치면 자리표가 되는 글도). 바꾸기 앞뒤가 같아야 한다
function Get-WtWorkplanTokenSign([string]$Text) {
    if (-not $Text.Contains('{')) { return '' }
    $sign = ''
    foreach ($token in $script:anyTokens.Matches($Text)) { $sign += $token.Value }
    $sign
}

# 글의 자리들(차례대로)을 바꿀 글로 갈아 넣은 글
function Join-WtWorkplanReplaced([string]$Text, $List) {
    $sb = [Text.StringBuilder]::new(); $from = 0
    foreach ($one in $List) { [void]$sb.Append($Text, $from, $one.Start - $from).Append($one.Text); $from = $one.Start + $one.Length }
    $sb.Append($Text, $from, $Text.Length - $from).ToString()
}

# 찾은 자리(Find-WtWorkplanText, 화면 순서)를 바꾼다: @{ Plan; Keys(바뀐 칸); Changed(바꾼 곳 수); Skipped }.
# 바꾸면 자리표가 새로 생기거나 깨지는 곳은 그대로 둔다(Skipped). 바꿀 글의 줄바꿈은 빈칸으로 잇는다. 계획서는 바뀐 부분만 새 객체다.
# -RegexMode면 Text는 .NET 바꾸기 표기다($1 · ${이름} · $$)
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
                    # 하나씩 보아 자리표를 건드리는 자리만 뺀다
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
            # 명령 표시 · 모르는 칸은 줄에 그대로 남는다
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
    # 60자까지. 글자 쌍(이모지 등)이 걸리면 그 글자를 뺀다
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
