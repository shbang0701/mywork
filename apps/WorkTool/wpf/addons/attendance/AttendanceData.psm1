# 근태 데이터 (화면 없음): 형식 검사 · schema 1 → 2 이전 · 예전 CSV 가져오기(합치기) · 월 요약 규칙. 화면은 Attendance.psm1.
# 형식과 규칙 전체: docs/plans/schedule-attendance-design.md 「근태 형식」. 공통 틀은 core\Records.psm1, 휴무일은 core\Calendar.psm1
# 저장소 attendance.json (schema 2). 항목:
#   id       한 번 정하면 바꾸지 않는다. 예전 CSV의 id는 그대로
#   kind     work 출근 · 퇴근 / overtime 업무외시간 · 출동 / trip 출장 / leave 휴가 / leave-grant 휴가 발생(대휴) / other 기타(보이기만, 계산에서 뺌)
#            모르는 값이면 읽기 전용 (2차 후보: oncall 대기 · month-close 월 마감)
#   start    { date, time }. time = null이면 날짜만 (출장 · 휴가 · 휴가 발생). 오전 · 오후 반차만 그날만 다른 시각을 적을 수 있다(설계 15.2)
#   end      { date, time } 또는 null. 끝 날짜는 그날 포함. 밤을 넘기거나 24시간이 넘어도 끝 날짜를 그대로 적는다
#            work의 end = null이면 「퇴근 기록 없음」(0시간이 아니라 모름). overtime의 end = null이면 「끝 시각 없음」
#            시작과 끝은 둘 다 시각이 있거나 둘 다 없다
#   place · note   글 (비면 ""). place: 출장지 · 현장
#   tags     [ 글 ]
#   overtime { how: "remote" 원격 · "onsite" 현장 · null, ref: 관련 번호(작업 · 변경 · 장애 번호, 글) }   kind = overtime일 때
#   travel   { out, back } 선택 이동 분. 각각 정수 0~1440, 업무외에만 쓰며 없으면 이동 없음.
#   leave    { type, days }   kind = leave일 때
#            type annual 연차 · half 반차 · half-am 오전 반차 · half-pm 오후 반차 · sick 병가 · family 경조사 · comp 대휴(대체 휴가) · other 기타
#            days null = 규칙대로 센다(아래), 숫자 = 사람이 정한 차감 일수(회사가 정한 사실이라 저장한다)
#            kind = leave-grant일 때는 { type: comp, days: 생긴 일수(0.5 단위) }. 다른 type은 읽기 전용(설계 15.3)
#   rev · created · updated · deleted · origin   일정과 같다 (core\Records.psm1, ScheduleData.psm1 맨 위)
#   범위: 출근 · 업무외 기록 하나는 31일까지, leave.days는 0~366 (밖이면 그 항목만 고칠 항목). 저장은 저장소 핸들로만 한다(Save-WtAttendanceItems)
# 하루 근무 시간 · 월 합계 같은 계산 값은 저장하지 않는다. 계산 규칙은 이 파일의 Get-WtAttendanceSummary 하나에 모으고 이름(att-3)을 붙인다.
# 읽기 규칙: 모르는 칸 · 맨 위 키는 그대로 둔다. 모르는 kind · leave.type · overtime.how가 든 항목은 읽기 전용(계산에서 뺌),
#   날짜 · 시각을 못 읽는 항목은 「고칠 항목」. 두 경우 모두 저장할 때 그대로 쓴다.

$ErrorActionPreference = 'Stop'

$script:schema = 2
$script:rule = 'att-3'
$script:kinds = @('work', 'overtime', 'trip', 'leave', 'leave-grant', 'other')
$script:leaveTypes = @('annual', 'half', 'half-am', 'half-pm', 'sick', 'family', 'comp', 'other')
$script:halfTypes = @('half', 'half-am', 'half-pm')
$script:halfDayTypes = @('half-am', 'half-pm')   # 오전 · 오후를 아는 반차. 휴가 구간을 정규 구간에서 뺀다
$script:grantTypes = @('comp')                     # 휴가 발생(leave-grant)이 아는 type
# 휴가 종류의 화면 이름. 근태 표 · 폼과 달력 칩이 같이 쓴다(저장 값은 영문 코드)
$script:leaveNames = @{ annual = '연차'; half = '반차'; 'half-am' = '오전 반차'; 'half-pm' = '오후 반차'; sick = '병가'; family = '경조사'; comp = '대휴'; other = '휴가' }
$script:hows = @('remote', 'onsite')
$script:typeMap = @{ '출근' = 'work'; '업무외시간 근무' = 'overtime'; '출장' = 'trip'; '휴가' = 'leave' }
$script:leaveMap = @{ '연차' = 'annual'; '오전 반차' = 'half-am'; '오후 반차' = 'half-pm'; '병가' = 'sick'; '경조사' = 'family'; '대체 휴무' = 'comp' }
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:cache = $null
$script:lastImport = $null
# 숫자 칸 · 길이의 범위 (형식 계약. 밖이면 그 항목만 고칠 항목). 해석은 core\Records.psm1의 ConvertFrom-WtWhole · ConvertFrom-WtNumber 하나로 한다
$script:maxSpanDays = 31            # 출근 · 업무외 기록 하나의 길이 (31일까지)
$script:maxLeaveDays = 366          # 사람이 정한 휴가 일수
<#
예전 attendance.csv의 칸 하나가 정하는 항목 칸 (다시 가져올 때 이 경로만 기존 항목에 옮긴다. 나머지 칸은 건드리지 않는다).
업무외 끝 날짜는 시작 날짜 · 시각에 따라 정해지므로 StartDate · StartTime도 end.date를 정한다. 종류(Type)가 바뀌면 종류별 칸을 통째로 다시 맞춘다.
목록 칸 tags는 CSV가 소유하지 않는다
#>
$script:csvOwned = @{
    Type = @('kind', 'start.time', 'end', 'overtime', 'leave', 'note', 'place')
    StartDate = @('start.date', 'end.date'); StartTime = @('start.time', 'end.date'); EndDate = @('end.date'); EndTime = @('end.time', 'end.date')
    Place = @('place'); Detail = @('note', 'leave.type')
}

# 월 요약 규칙의 고를 수 있는 값 (설정 화면은 2단계)
Register-WtSettingDefault 'attendance.tripDays' 'all'   # 출장 일수: all = 걸친 날 모두 · workdays = 주말 · 휴무일 빼고
Register-WtSettingDefault 'attendance.places' @('작업장', '원격')
Register-WtSettingDefault 'attendance.defaultPlace' '작업장'

# ---- 근무지 설정
function Get-WtAttendancePlaces {
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $list = [Collections.Generic.List[string]]::new()
    foreach ($raw in @(Get-WtSetting 'attendance.places')) {
        if ($null -eq $raw) { continue }
        $placeName = ([string]$raw).Trim()
        if (-not $placeName -or $placeName -ceq '—') { continue }
        if ($seen.Add($placeName)) { $list.Add($placeName) }
    }
    if (-not $list.Count) { return @('작업장', '원격') }
    $list.ToArray()
}

function Get-WtAttendanceDefaultPlace {
    $places = @(Get-WtAttendancePlaces)
    $defaultPlace = [string](Get-WtSetting 'attendance.defaultPlace')
    if ($places -ccontains $defaultPlace) { return $defaultPlace }
    $places[0]
}

function Add-WtAttendancePlace([string]$Name) {
    $trimmed = if ($null -eq $Name) { '' } else { $Name.Trim() }
    if (-not $trimmed) { throw [ArgumentException]::new('근무지 이름을 입력하세요.') }
    if ($trimmed -ceq '—') { throw [ArgumentException]::new('사용할 수 없는 이름입니다.') }
    if ($trimmed.Length -gt 30) { throw [ArgumentException]::new('근무지 이름은 30자 이내로 입력하세요.') }
    $places = @(Get-WtAttendancePlaces)
    if ($places -ccontains $trimmed) { throw [ArgumentException]::new('이미 있는 근무지입니다.') }
    $next = @($places) + @($trimmed)
    Set-WtSetting 'attendance.places' $next
}

function Remove-WtAttendancePlace([string]$Name) {
    $places = @(Get-WtAttendancePlaces)
    if ($places.Count -le 1) { throw [ArgumentException]::new('근무지는 하나 이상 남겨 두세요.') }
    if ($places -cnotcontains $Name) { throw [ArgumentException]::new('없는 근무지입니다.') }
    $next = @($places | Where-Object { $_ -cne $Name })
    Set-WtSetting 'attendance.places' $next
    $currentDefault = [string](Get-WtSetting 'attendance.defaultPlace')
    if ($currentDefault -ceq $Name -or $next -cnotcontains $currentDefault) {
        Set-WtSetting 'attendance.defaultPlace' $next[0]
    }
}

function Set-WtAttendanceDefaultPlace([string]$Name) {
    $places = @(Get-WtAttendancePlaces)
    if ($places -cnotcontains $Name) { throw [ArgumentException]::new('등록된 근무지 중에서 고르세요.') }
    Set-WtSetting 'attendance.defaultPlace' $Name
}

# ---- 읽기 · 쓰기
# 저장소 핸들 (core\Storage.psm1 Open-WtStore). schema 1 파일이면 2로 올려 읽는다. 읽지 못하면 State = error
function Open-WtAttendanceStore {
    Open-WtStore -Name 'attendance' -Schema $script:schema -Migrate { param($doc, $from) Update-WtAttendanceSchema $doc $from }
}

# 항목을 저장한다. 읽은 핸들(Get-WtAttendanceData의 Store)과 그 핸들의 Items를 고친 목록을 넘긴다 (Save-WtScheduleItems와 같은 약속)
function Save-WtAttendanceItems($Store, [object[]]$Items) {
    [void](Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems @($Items)))
    $script:cache = $null
}

# 화면 · 홈 카드가 같이 쓰는 읽은 결과 @{ Stamp; Store; Items; Entries; Error }. 못 읽어도 예외를 올리지 않는다 (ScheduleData.psm1과 같은 약속)
function Get-WtAttendanceData {
    Get-WtConvertedStore -Name 'attendance' -Schema $script:schema -Convert ${function:ConvertFrom-WtAttendanceItem} -Cache ([ref]$script:cache) -Migrate ${function:Update-WtAttendanceSchema}
}

# ---- 항목 하나 읽기
function Test-WtAttObject($Value) { $null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType] -and $Value -isnot [array] }

function Read-WtAttPoint($Point, [string]$What) {
    if (-not (Test-WtAttObject $Point)) { return @{ Problem = "${What} 모양이 틀렸습니다" } }
    $d = ConvertFrom-WtDateText ([string]$Point.date)
    if ($null -eq $d) { return @{ Problem = "${What} 날짜를 읽지 못했습니다: '$($Point.date)'" } }
    $t = $null
    if ($null -ne $Point.time) {
        $t = ConvertFrom-WtTimeText ([string]$Point.time)
        if ($null -eq $t) { return @{ Problem = "${What} 시각을 읽지 못했습니다: '$($Point.time)'" } }
    }
    @{ Date = $d; Time = $t; Problem = '' }
}

<#
저장된 항목 하나 → 화면 · 계산용 값. 저장 파일은 바꾸지 않는다(Item에 원래 객체가 그대로 있다).
State: ok · readonly(새 버전의 값) · broken(고칠 항목) · deleted
나머지: Id · Kind · StartDate · EndDate(그날 포함) · Start · End([datetime], 시각이 없으면 날짜 0시) · HasTime · HasEnd
        Minutes(시작~끝 분, 시각이 없거나 끝이 없으면 $null) · Place · Note · How · Ref · LeaveType · LeaveDays(사람이 정한 일수 | $null) · Problem
#>
function ConvertFrom-WtAttendanceItem($Item) {
    $e = [ordered]@{ Id = ''; Item = $Item; State = 'ok'; Problem = ''; Kind = ''; StartDate = $null; EndDate = $null; Start = $null; End = $null
        HasTime = $false; HasEnd = $false; Minutes = $null; Place = ''; Note = ''; How = $null; Ref = ''; LeaveType = $null; LeaveDays = $null
        TravelOut = 0; TravelBack = 0; Travel = 0 }
    if (Test-WtDeleted $Item) { $e.Id = [string]$Item.id; $e.State = 'deleted'; return [pscustomobject]$e }
    if (-not (Test-WtAttObject $Item)) { $e.State = 'broken'; $e.Problem = '항목 모양이 틀렸습니다'; return [pscustomobject]$e }
    $e.Id = [string]$Item.id; $e.Kind = [string]$Item.kind; $e.Place = [string]$Item.place; $e.Note = [string]$Item.note
    $problem = ''
    $s = Read-WtAttPoint $Item.start '시작'
    if ($s.Problem) { $problem = $s.Problem }
    else {
        $e.StartDate = $s.Date; $e.HasTime = $null -ne $s.Time
        $e.Start = if ($e.HasTime) { $s.Date + $s.Time } else { $s.Date }
        $e.EndDate = $s.Date; $e.End = $e.Start
        if ($null -ne $Item.end) {
            $f = Read-WtAttPoint $Item.end '끝'
            if ($f.Problem) { $problem = $f.Problem }
            elseif (($null -ne $f.Time) -ne $e.HasTime) { $problem = '시작과 끝 중 한쪽에만 시각이 있습니다' }
            else {
                $e.HasEnd = $true; $e.EndDate = $f.Date
                $e.End = if ($e.HasTime) { $f.Date + $f.Time } else { $f.Date }
                if ($e.End -lt $e.Start) { $problem = '끝이 시작보다 이릅니다' }
                elseif ($e.Kind -in 'work', 'overtime' -and ($e.End - $e.Start).TotalDays -gt $script:maxSpanDays) { $problem = "기록 하나가 $($script:maxSpanDays)일을 넘습니다" }
                elseif ($e.HasTime) { $e.Minutes = [int]($e.End - $e.Start).TotalMinutes }
            }
        }
    }
    # 새 버전의 값은 고칠 항목이 아니다. 더 새 앱에서는 맞는 값이라 읽기 전용으로만 둔다
    if ($script:kinds -cnotcontains $e.Kind) { $e.State = 'readonly'; $e.Problem = "새 버전의 근태 종류입니다: '$($e.Kind)'"; return [pscustomobject]$e }
    if ($e.Kind -eq 'overtime') {
        $travel = Get-WtField $Item 'travel'
        $hasTravel = if ($Item -is [Collections.IDictionary]) { $Item.Contains('travel') } else { $null -ne $Item.PSObject.Properties['travel'] }
        if ($hasTravel) {
            if (-not (Test-WtRecordObject $travel)) { if (-not $problem) { $problem = '이동은 가는 길 · 오는 길 분을 적으세요.' } }
            else {
                foreach ($part in 'out', 'back') {
                    $minutes = ConvertFrom-WtWhole (Get-WtField $travel $part) 0 1440
                    if ($null -eq $minutes) { if (-not $problem) { $problem = '이동은 0~1440의 정수 분으로 입력하세요.' } }
                    elseif ($part -ceq 'out') { $e.TravelOut = [int]$minutes } else { $e.TravelBack = [int]$minutes }
                }
                $e.Travel = $e.TravelOut + $e.TravelBack
            }
        }
        $o = $Item.overtime
        if ($null -ne $o) {
            if (-not (Test-WtAttObject $o)) { if (-not $problem) { $problem = '업무외 정보(overtime) 모양이 틀렸습니다' } }
            else {
                $e.Ref = [string]$o.ref
                if ($null -ne $o.how) {
                    if ($script:hows -cnotcontains [string]$o.how) { $e.State = 'readonly'; $e.Problem = "새 버전의 업무외 방식입니다: '$($o.how)'"; return [pscustomobject]$e }
                    $e.How = [string]$o.how
                }
            }
        }
    }
    if ($e.Kind -in 'leave', 'leave-grant') {
        $l = $Item.leave
        if (-not (Test-WtAttObject $l) -or $null -eq $l.type) { if (-not $problem) { $problem = '휴가 종류가 없습니다' } }
        else {
            $known = if ($e.Kind -eq 'leave') { $script:leaveTypes } else { $script:grantTypes }
            if ($known -cnotcontains [string]$l.type) {
                $what = if ($e.Kind -eq 'leave') { '휴가 종류' } else { '휴가 발생 종류' }
                $e.State = 'readonly'; $e.Problem = "새 버전의 ${what}입니다: '$($l.type)'"; return [pscustomobject]$e
            }
            $e.LeaveType = [string]$l.type
            $days = Get-WtField $l 'days'
            if ($null -ne $days) {
                $v = ConvertFrom-WtNumber $days 0 $script:maxLeaveDays
                if ($null -eq $v) { if (-not $problem) { $problem = "휴가 일수를 읽지 못했습니다(0~$($script:maxLeaveDays)): '$days'" } }
                else { $e.LeaveDays = $v }
            }
        }
        # 휴가 발생: 날짜 하나 + 생긴 일수(0.5 단위, 0보다 큼). 설계 15.3
        if ($e.Kind -eq 'leave-grant' -and -not $problem) {
            if ($null -eq $e.LeaveDays -or $e.LeaveDays -le 0 -or $e.LeaveDays * 2 -ne [math]::Floor($e.LeaveDays * 2)) { $problem = '생긴 일수는 0.5일 단위로 적으세요' }
            elseif ($e.HasTime -or $null -ne $Item.end) { $problem = '휴가 발생은 날짜 하나만 적습니다' }
        }
        # 시각은 오전 · 오후 반차에만, 같은 날 시작 < 끝(그날만 다른 반차). 설계 15.2
        if ($e.Kind -eq 'leave' -and $e.HasTime -and -not $problem) {
            if ($script:halfDayTypes -cnotcontains $e.LeaveType) { $problem = '시각은 오전 · 오후 반차에만 적습니다' }
            elseif (-not $e.HasEnd -or $e.EndDate -ne $e.StartDate -or $e.End -le $e.Start) { $problem = '반차 시각은 같은 날 시작 ~ 끝으로 적습니다' }
        }
    }
    if (-not $e.Id -and -not $problem) { $problem = 'id가 없습니다' }
    $common = Get-WtRecordProblem $Item
    if ($common -and -not $problem) { $problem = $common }
    if ($problem) { $e.State = 'broken'; $e.Problem = $problem }
    [pscustomobject]$e
}

# ---- 월 요약 (규칙 att-2)
function Test-WtAttWorkday([datetime]$Day, $DayOff) {
    $Day.DayOfWeek -ne [DayOfWeek]::Saturday -and $Day.DayOfWeek -ne [DayOfWeek]::Sunday -and
        -not ($DayOff -and $DayOff.Contains((ConvertTo-WtDateText $Day)))
}

# 휴가 종류의 화면 이름(연차 · 오전 반차 · 대휴 …). 모르는 값은 그대로
function Get-WtLeaveTypeName([string]$Type) { if ($script:leaveNames.ContainsKey($Type)) { $script:leaveNames[$Type] } else { $Type } }

<#
반차의 휴가 구간 @([datetime]시작, [datetime]끝). 설계 15.2
  시각이 적힌 기록은 그 시각(그날만 다른 반차). 없으면 그날 업무시간 규칙(core\Settings.psm1, 설계 15.1):
  오전 반차 = 시작 ~ 반차 나누는 시각, 오후 반차 = 반차 나누는 시각 ~ 끝. 반차가 아니거나 오전 · 오후를 모르는 반차(half)는 $null
#>
function Get-WtLeaveRange($Entry) {
    if ($Entry.Kind -cne 'leave' -or $script:halfDayTypes -cnotcontains $Entry.LeaveType) { return $null }
    if ($Entry.HasTime) { return , @($Entry.Start, $Entry.End) }
    $hours = Get-WtWorkHours -Date $Entry.StartDate
    $split = $Entry.StartDate + (ConvertFrom-WtTimeText (Get-WtHalfDaySplit $hours))
    if ($Entry.LeaveType -ceq 'half-am') { return , @(($Entry.StartDate + (ConvertFrom-WtTimeText $hours['work.start'])), $split) }
    , @($split, ($Entry.StartDate + (ConvertFrom-WtTimeText $hours['work.end'])))
}

<#
대휴 남은 일수(전체 기간, 설계 15.3). 상태가 ok인 기록만 센다.
  Granted = 휴가 발생(leave-grant, comp) 일수 합, Used = 대휴(comp) 휴가가 쓰는 일수 합(앞으로 쓸 것 포함, Get-WtLeaveDays 규칙), Left = Granted − Used
#>
function Get-WtCompBalance([object[]]$Entries) {
    $granted = 0.0; $used = 0.0
    $comp = [Collections.Generic.List[object]]::new()
    $first = $null; $last = $null
    foreach ($e in @($Entries)) {
        if (-not $e -or $e.State -cne 'ok' -or $e.LeaveType -cne 'comp') { continue }
        if ($e.Kind -ceq 'leave-grant') { $granted += $e.LeaveDays }
        elseif ($e.Kind -ceq 'leave') {
            $comp.Add($e)
            if ($null -eq $first -or $e.StartDate -lt $first) { $first = $e.StartDate }
            if ($null -eq $last -or $e.EndDate -gt $last) { $last = $e.EndDate }
        }
    }
    if ($comp.Count) {
        $dayOff = Get-WtHolidayDates $first $last
        foreach ($e in $comp) { $used += Get-WtLeaveDays $e $e.StartDate $e.EndDate $dayOff }
    }
    [pscustomobject]@{ Granted = $granted; Used = $used; Left = $granted - $used }
}

# 쉬는 날: 그날 업무시간 규칙의 근무 요일이 아님 · 휴무일 · 하루 종일 휴가(반차 날은 일하는 날). 「오늘 안 찍음」 점이 쓴다
function Test-WtAttRestDay([datetime]$Date, [object[]]$Entries) {
    $day = $Date.Date
    $weekday = (([int]$day.DayOfWeek + 6) % 7) + 1
    if ($weekday -notin @((Get-WtWorkHours -Date $day)['work.days'])) { return $true }
    if ((Get-WtHolidayDates $day $day).Contains((ConvertTo-WtDateText $day))) { return $true }
    foreach ($entry in $Entries) {
        if ($entry -and $entry.State -ceq 'ok' -and $entry.Kind -ceq 'leave' -and $entry.LeaveType -cnotin $script:halfTypes -and
            $entry.StartDate -le $day -and $entry.EndDate -ge $day) { return $true }
    }
    $false
}

# 휴가 한 건이 그 달에 쓰는 일수. 사람이 정한 days가 있으면 시작한 달에 그 값을 센다.
# 없으면 그 달에 걸친 날 중 근무일(주말 · 휴무일 빼고) 수, 반차 종류는 그 × 0.5
function Get-WtLeaveDays($Entry, [datetime]$First, [datetime]$Last, $DayOff) {
    if ($null -ne $Entry.LeaveDays) { if ($Entry.StartDate -ge $First -and $Entry.StartDate -le $Last) { return $Entry.LeaveDays } else { return 0.0 } }
    $a = if ($Entry.StartDate -lt $First) { $First } else { $Entry.StartDate }
    $b = if ($Entry.EndDate -gt $Last) { $Last } else { $Entry.EndDate }
    $n = 0
    for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { if (Test-WtAttWorkday $d $DayOff) { $n++ } }
    if ($script:halfTypes -contains $Entry.LeaveType) { $n * 0.5 } else { [double]$n }
}

<#
그 달 요약 (규칙 att-2). 계산할 수 있는 항목(State ok)만 쓴다. 저장하지 않고 열 때마다 계산한다.
  출근   WorkDays 출근한 날 수(같은 날 여러 번은 하루) · WorkMinutes 퇴근까지 적힌 근무 분 · WorkOpen 퇴근 기록 없는 출근 수
  업무외 시작한 날이 그 달인 기록. OverMinutes 분 합계 · OverCount 건수 · OverOpen 끝 시각 없는 건수(분에 넣지 않음)
  출장   그 달에 걸친 기록. TripCount 건수 · TripDays 일수($TripDays: all = 걸친 날 모두, workdays = 근무일만)
  휴가   LeaveDays: Get-WtLeaveDays 합계 (근무일 = 토 · 일 · 휴무일이 아닌 날)
         = LeaveFixed(사람이 정한 days, 확정) + LeaveEstimated(days가 null이라 지금 규칙 · 휴무일로 센 잠정 값)
  초과 OvertimeSite · OvertimeRemote · OvertimeUnknown 분(작업장 → 원격 → 장소 없음 우선). Travel 이동 분은 별도.
       NoLeaveDays 퇴근 없는 날 수. 지난 날만 센다(오늘은 아직 근무 중일 수 있다, 11-24 실사용: 출근 직후 「퇴근 기록 없음 1일」)
  Skipped 계산에서 뺀 항목 수(읽기 전용 · 고칠 항목). other(기타)는 셈에 넣지 않는다
$DayOff: 휴무일 날짜 모음(yyyy-MM-dd). 주지 않으면 core\Calendar.psm1의 휴무일을 쓴다
$Today: 퇴근 없는 날을 이날 전까지만 센다. 주지 않으면 오늘
#>
function Get-WtAttendanceSummary([datetime]$Month, [object[]]$Entries, $DayOff, [string]$TripDays, [datetime]$Today = [datetime]::Today) {
    $first = [datetime]::new($Month.Year, $Month.Month, 1)
    $last = $first.AddMonths(1).AddDays(-1)
    if ($null -eq $DayOff) { $DayOff = Get-WtHolidayDates $first $last }
    if (-not $TripDays) { $TripDays = [string](Get-WtSetting 'attendance.tripDays') }
    $r = [ordered]@{ Rule = $script:rule; Month = $first; WorkDays = 0; WorkMinutes = 0; WorkOpen = 0; OverMinutes = 0; OverCount = 0; OverOpen = 0
        TripCount = 0; TripDays = 0; LeaveDays = 0.0; LeaveFixed = 0.0; LeaveEstimated = 0.0; Skipped = 0
        OvertimeSite = 0; OvertimeRemote = 0; OvertimeUnknown = 0; Travel = 0; NoLeaveDays = 0 }
    $workDates = [Collections.Generic.HashSet[datetime]]::new()
    foreach ($e in @($Entries)) {
        if ($null -eq $e -or $e.State -eq 'deleted') { continue }
        if ($e.State -ne 'ok') { $r.Skipped++; continue }
        switch ($e.Kind) {
            'work' {
                if ($e.StartDate -lt $first -or $e.StartDate -gt $last) { break }
                [void]$workDates.Add($e.StartDate)
                if ($null -ne $e.Minutes) { $r.WorkMinutes += $e.Minutes } else { $r.WorkOpen++ }
            }
            'overtime' {
                if ($e.StartDate -lt $first -or $e.StartDate -gt $last) { break }
                $r.OverCount++
                if ($null -ne $e.Minutes) { $r.OverMinutes += $e.Minutes } else { $r.OverOpen++ }
            }
            'trip' {
                if ($e.EndDate -lt $first -or $e.StartDate -gt $last) { break }
                $r.TripCount++
                $a = if ($e.StartDate -lt $first) { $first } else { $e.StartDate }
                $b = if ($e.EndDate -gt $last) { $last } else { $e.EndDate }
                for ($d = $a; $d -le $b; $d = $d.AddDays(1)) { if ($TripDays -ne 'workdays' -or (Test-WtAttWorkday $d $DayOff)) { $r.TripDays++ } }
            }
            'leave' {
                if ($e.EndDate -lt $first -or $e.StartDate -gt $last) { break }
                $n = Get-WtLeaveDays $e $first $last $DayOff
                $r.LeaveDays += $n
                if ($null -ne $e.LeaveDays) { $r.LeaveFixed += $n } else { $r.LeaveEstimated += $n }
            }
        }
    }
    $r.WorkDays = $workDates.Count
    # 기존 칸은 그대로 두고, 초과근무만 업무시간 설정을 적용한다. att-3: 그날 적용되는 업무시간 규칙(설계 15.1) + 반차 구간 빼기(15.4)
    $missing = [Collections.Generic.HashSet[datetime]]::new()
    $startedByDay = [Collections.Generic.Dictionary[long, Collections.Generic.List[object]]]::new()
    $leavesByStart = [Collections.Generic.Dictionary[long, Collections.Generic.List[object]]]::new()
    $monthFullLeaves = [Collections.Generic.List[object]]::new()
    foreach ($e in @($Entries)) {
        if (-not $e -or $e.State -cne 'ok') { continue }
        if (($e.Kind -ceq 'work' -or $e.Kind -ceq 'overtime') -and $e.StartDate -ge $first -and $e.StartDate -le $last) {
            $k = $e.StartDate.Ticks
            if (-not $startedByDay.ContainsKey($k)) { $startedByDay[$k] = [Collections.Generic.List[object]]::new() }
            $startedByDay[$k].Add($e)
        } elseif ($e.Kind -ceq 'leave') {
            if ($e.StartDate -ge $first -and $e.StartDate -le $last) {
                $k = $e.StartDate.Ticks
                if (-not $leavesByStart.ContainsKey($k)) { $leavesByStart[$k] = [Collections.Generic.List[object]]::new() }
                $leavesByStart[$k].Add($e)
            }
            if ($e.LeaveType -cnotin $script:halfTypes -and $e.StartDate -le $last -and $e.EndDate -ge $first) {
                $monthFullLeaves.Add($e)
            }
        }
    }
    foreach ($dayPair in $startedByDay.GetEnumerator()) {
        $dayEntries = $dayPair.Value
        $day = $dayEntries[0].StartDate
        $hours = Get-WtWorkHours -Date $day
        $workStart = ConvertFrom-WtTimeText $hours['work.start']; $workEnd = ConvertFrom-WtTimeText $hours['work.end']
        $lunchStart = ConvertFrom-WtTimeText $hours['work.lunchStart']; $lunchEnd = ConvertFrom-WtTimeText $hours['work.lunchEnd']
        # 반차 구간은 정규 구간에서 뺀다. 그 구간에 일한 것은 초과근무다(하루 휴가 날과 같은 규칙)
        $leaveRanges = [Collections.Generic.List[object]]::new()
        if ($leavesByStart.ContainsKey($dayPair.Key)) {
            foreach ($l in $leavesByStart[$dayPair.Key]) {
                $lr = Get-WtLeaveRange $l
                if ($lr) { $leaveRanges.Add(@($lr[0].Ticks, $lr[1].Ticks)) }
            }
        }
        $weekday = if ([int]$day.DayOfWeek -eq 0) { 7 } else { [int]$day.DayOfWeek }
        $fullLeave = $false
        foreach ($fl in $monthFullLeaves) { if ($fl.StartDate -le $day -and $fl.EndDate -ge $day) { $fullLeave = $true; break } }
        $working = $weekday -in $hours['work.days'] -and -not $DayOff.Contains((ConvertTo-WtDateText $day)) -and -not $fullLeave
        $ranges = [Collections.Generic.List[object]]::new()
        $cuts = [Collections.Generic.SortedSet[long]]::new()
        foreach ($entry in $dayEntries) {
            if ($entry.Kind -ceq 'overtime') { $r.Travel += $entry.Travel }
            if ($entry.Kind -ceq 'work' -and -not $entry.HasEnd -and $day -lt $Today.Date) { [void]$missing.Add($day) }
            if (-not $entry.HasTime -or -not $entry.HasEnd -or $entry.End -le $entry.Start) { continue }
            $rank = if ($entry.Kind -ceq 'work') { if ($entry.Place -ceq '원격') { 1 } else { 0 } } elseif ($entry.How -ceq 'onsite') { 0 } elseif ($entry.How -ceq 'remote') { 1 } else { 2 }
            $ranges.Add(@{ A = $entry.Start.Ticks; B = $entry.End.Ticks; Rank = $rank })
            [void]$cuts.Add($entry.Start.Ticks); [void]$cuts.Add($entry.End.Ticks)
        }
        if ($working) {
            $regularA = ($day + $workStart).Ticks; $regularB = ($day + $workEnd).Ticks
            $lunchA = ($day + $lunchStart).Ticks; $lunchB = ($day + $lunchEnd).Ticks
            foreach ($tick in $regularA, $regularB, $lunchA, $lunchB) { [void]$cuts.Add($tick) }
            foreach ($lr in $leaveRanges) { [void]$cuts.Add($lr[0]); [void]$cuts.Add($lr[1]) }
        }
        $points = @($cuts)
        for ($index = 0; $index -lt $points.Count - 1; $index++) {
            $a = $points[$index]; $b = $points[$index + 1]
            $onLeave = $false
            foreach ($lr in $leaveRanges) { if ($a -ge $lr[0] -and $a -lt $lr[1]) { $onLeave = $true; break } }
            if ($working -and ((-not $onLeave -and $a -ge $regularA -and $a -lt $regularB) -or ($a -ge $lunchA -and $a -lt $lunchB))) { continue }
            $winner = 3
            foreach ($range in $ranges) { if ($range.A -le $a -and $range.B -ge $b -and $range.Rank -lt $winner) { $winner = $range.Rank } }
            $length = [int](($b - $a) / [timespan]::TicksPerMinute)
            switch ($winner) { 0 { $r.OvertimeSite += $length }; 1 { $r.OvertimeRemote += $length }; 2 { $r.OvertimeUnknown += $length } }
        }
    }
    $r.NoLeaveDays = $missing.Count
    [pscustomobject]$r
}

# ---- 예전 데이터
function ConvertFrom-WtAttPoint([string]$Date, [string]$Time) {
    $d = ConvertFrom-WtLegacyDate $Date
    $rawTime = $Time.Trim()
    $t = $null
    if ($rawTime) { $t = ConvertFrom-WtLegacyTime $rawTime; if (-not $t) { $t = $rawTime } }
    [ordered]@{ date = $(if ($d) { $d } else { $Date.Trim() }); time = $t }
}

<#
예전 WinForms attendance.csv 줄 하나 → schema 2 항목. 못 읽는 날짜 · 시각은 원래 글을 그 칸에 두어 「고칠 항목」이 되게 하고, 줄 전체는 origin.row에 남긴다.
  Type: 출근 → work, 업무외시간 근무 → overtime, 출장 → trip, 휴가 → leave, 모르는 글 → other(원래 글은 note 앞과 origin.row에)
  업무외시간 근무의 끝: EndTime ≤ StartTime이면 다음 날로 본다(예전 앱의 규칙. 가져올 때 한 번만 추측한다). EndTime이 없으면 end = null
  휴가 Detail: 연차 · 오전 반차 · 오후 반차 · 병가 · 경조사 · 대체 휴무 → 코드, 그 밖에 「반차」가 든 글 → half, 나머지 → other(글은 note에)
  휴가 days는 null(규칙대로 센다). 예전 앱의 규칙(주말 빼기, 반차 × 0.5)과 같은 값이 나온다
#>
function ConvertFrom-WtAttendanceRow($Row, [string]$At) {
    $id = ([string]$Row.Id).Trim()
    if (-not $id) {
        $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Get-WtRowKey $Row)))
        $id = 'csv-' + [Convert]::ToHexString($hash).Substring(0, 12).ToLowerInvariant()
    }
    $type = ([string]$Row.Type).Trim()
    $kind = $script:typeMap[$type]
    if (-not $kind) { $kind = 'other' }
    $detail = [string]$Row.Detail
    $start = ConvertFrom-WtAttPoint ([string]$Row.StartDate) ([string]$Row.StartTime)
    $endDateText = if (([string]$Row.EndDate).Trim()) { [string]$Row.EndDate } else { [string]$Row.StartDate }
    $item = [ordered]@{ id = $id; kind = $kind; start = $start; end = $null; place = [string]$Row.Place; note = $detail; tags = @(); rev = 0 }
    switch ($kind) {
        { $_ -in 'work', 'overtime' } {
            # 끝 날짜는 StartDate(예전 앱의 출근 · 업무외 EndDate는 늘 StartDate와 같다). EndTime ≤ StartTime이면 다음 날로 한 번만 추측한다.
            # 예전 앱의 출근에는 퇴근 시각이 없어서 보통 end = null이다(EndTime이 있으면 버리지 않고 퇴근으로 쓴다)
            if (([string]$Row.EndTime).Trim()) {
                $end = ConvertFrom-WtAttPoint ([string]$Row.StartDate) ([string]$Row.EndTime)
                $a = ConvertFrom-WtTimeText ([string]$start.time)
                $b = ConvertFrom-WtTimeText ([string]$end.time)
                $sd = ConvertFrom-WtDateText ([string]$start.date)
                if ($null -ne $a -and $null -ne $b -and $sd -and $b -le $a) { $end.date = ConvertTo-WtDateText $sd.AddDays(1) }
                $item.end = $end
            }
            if ($kind -eq 'overtime') { $item.overtime = [ordered]@{ how = $null; ref = '' } }
        }
        'leave' {
            $lt = $script:leaveMap[$detail.Trim()]
            if (-not $lt) { $lt = if ($detail -like '*반차*') { 'half' } else { 'other' } }
            $end = ConvertFrom-WtAttPoint $endDateText ''
            if ($end.date -ne $start.date) { $item.end = $end }
            $item.leave = [ordered]@{ type = $lt; days = $null }
            if ($script:leaveMap[$detail.Trim()]) { $item.note = '' }
        }
        default {
            # trip · other: 날짜 기간. other는 원래 종류 이름을 note 앞에 둔다
            $end = ConvertFrom-WtAttPoint $endDateText ([string]$Row.EndTime)
            if ($null -ne $start.time -and $null -eq $end.time) { $end = $null }
            elseif ($null -eq $start.time) { $end.time = $null }
            if ($end -and ($end.date -ne $start.date -or $end.time -ne $start.time)) { $item.end = $end }
            if ($kind -eq 'other' -and $type) { $item.note = if ($detail) { "${type}: $detail" } else { $type } }
        }
    }
    $item.created = $null; $item.updated = $At; $item.deleted = $null
    $item.origin = [ordered]@{ from = 'winforms-csv'; at = $At; rev = 0; row = $Row }
    [pscustomobject]$item
}

<#
schema 1(1단계 WPF) → 2. 1단계 WPF는 예전 CSV를 칸 이름만 바꿔 옮긴 것이라, 예전 CSV 줄로 되돌린 뒤 같은 길(ConvertFrom-WtAttendanceRow)로 바꾼다.
못 읽는 날짜 · 시각은 원래 글 그대로 「고칠 항목」이 된다. 옮기기 전 항목 전체는 origin.prev에 남기고, 모르는 칸도 옮긴다. null · 모양이 틀린 항목도 같은 자리에 둔다
#>
function Update-WtAttendanceSchema($Doc, [int]$From) {
    if ($From -ne 1) { throw "근태 schema $From에서 올리는 방법이 없습니다." }
    $at = Get-WtStamp
    $known = @('id', 'type', 'startDate', 'endDate', 'startTime', 'endTime', 'place', 'detail', 'updated')
    $list = [Collections.Generic.List[object]]::new()
    foreach ($old in @($Doc.items)) {
        if (-not (Test-WtAttObject $old)) { $list.Add($old); continue }
        $row = [pscustomobject][ordered]@{
            Id = [string]$old.id; Type = [string]$old.type; StartDate = [string]$old.startDate; EndDate = [string]$old.endDate
            StartTime = [string]$old.startTime; EndTime = [string]$old.endTime; Place = [string]$old.place; Detail = [string]$old.detail; Updated = [string]$old.updated
        }
        $new = ConvertFrom-WtAttendanceRow $row $at
        $new.origin['via'] = 'schema1'
        $new.origin['prev'] = Copy-WtItem $old
        foreach ($p in @($old.PSObject.Properties)) {
            if ($known -notcontains $p.Name -and -not $new.PSObject.Properties[$p.Name]) { Set-WtField $new $p.Name $p.Value }
        }
        $list.Add($new)
    }
    Set-WtField $Doc 'items' $list.ToArray()
    $Doc
}

# 예전 WinForms attendance.csv를 가져온다. 덮어쓰지 않고 합친다 (Import-WtScheduleLegacy와 같은 약속). 가져온 개수(더함 + 바꿈)를 돌려준다
function Import-WtAttendanceLegacy([string]$Folder) {
    $csv = Read-WtLegacyCsv $Folder 'attendance'
    if ($null -eq $csv) { return $null }
    $store = Open-WtAttendanceStore
    if ($store.State -eq 'error') { throw $store.Error }
    $at = Get-WtStamp
    $incoming = @(Copy-WtItem @(foreach ($r in $csv.Rows) { ConvertFrom-WtAttendanceRow $r $at }))
    $m = Merge-WtLegacyItems -Items $store.Items -Incoming $incoming -Owned $script:csvOwned
    $legacy = [ordered]@{ file = $csv.File; sha256 = $csv.Sha256; encoding = $csv.Encoding; rows = $csv.Rows.Count; at = $at }
    [void](Save-WtStore -Store $store -Items @(Compress-WtDeletedItems @($m.Items)) -Extra @{ importedFrom = $Folder; legacy = $legacy })
    $script:cache = $null
    $script:lastImport = $m
    $m.Added + $m.Updated
}

function Get-WtAttendanceLastImport { $script:lastImport }

# ---- 편집 · 지금 기록
# Patch: kind · start · end · place · note · tags · overtime · leave · travel. Id 없으면 새 기록.
# ClockPoint는 지금 기록 함수 전용(벽시계와 at을 함께 찍음). 직접 고친 점에서는 at을 지운다.
function Save-WtAttendanceItem($Store, $Patch, [string]$Id, [string]$At = (Get-WtStamp), [string]$ClockPoint = '') {
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Id = $Id; Store = $Store }
    $now = ConvertFrom-WtStamp $At
    if ($Store.Name -cne 'attendance') { $fail.Reason = '근태 저장소 핸들이 아닙니다'; return $fail }
    if (-not $now) { $fail.Reason = '앱 시각을 읽지 못했습니다'; return $fail }
    if (-not (Test-WtRecordObject $Patch)) { $fail.Reason = '바꿀 칸은 객체여야 합니다'; return $fail }
    $names = if ($Patch -is [Collections.IDictionary]) { @($Patch.Keys) } else { @($Patch.PSObject.Properties.Name) }
    if (@($names | Where-Object { $_ -cnotin @('kind', 'start', 'end', 'place', 'note', 'tags', 'overtime', 'leave', 'travel') }).Count) {
        $fail.Reason = '편집할 수 없는 칸입니다'; return $fail
    }
    if ($ClockPoint -cnotin @('', 'start', 'end')) { $fail.Reason = '찍을 점을 확인하세요'; return $fail }
    $edit = Get-WtRecordEdit $Store $Id
    if (-not $edit.Success) { $fail.Reason = $edit.Reason; return $fail }
    $old = Copy-WtItem $edit.Item
    if ($Id) {
        if ((ConvertFrom-WtAttendanceItem $old).State -in 'readonly', 'deleted') { $fail.Reason = '읽기 전용 · 지운 항목은 편집할 수 없습니다'; return $fail }
    } else {
        $edit.Item = [pscustomobject][ordered]@{ id = New-WtId; kind = ''; start = $null; end = $null; place = ''; note = ''; tags = @()
            rev = 0; created = $At; updated = $At; deleted = $null; origin = $null }
    }
    Merge-WtRecordPatch $edit.Item $Patch
    foreach ($pointName in 'start', 'end') {
        $point = Get-WtField $edit.Item $pointName
        if (-not (Test-WtRecordObject $point)) { continue }
        $oldPoint = Get-WtField $old $pointName
        if ($ClockPoint -ceq $pointName) {
            if ($point.date -cne (ConvertTo-WtDateText $now.DateTime) -or $point.time -cne $now.ToString('HH:mm', $script:inv)) {
                $fail.Reason = '찍은 시각과 벽시계가 다릅니다'; return $fail
            }
            Set-WtField $point 'at' $At
        } elseif ($oldPoint -and $point.date -ceq $oldPoint.date -and $point.time -ceq $oldPoint.time -and $null -ne $oldPoint.at) {
            Set-WtField $point 'at' $oldPoint.at
        } else { $point.PSObject.Properties.Remove('at') }
    }
    $entry = ConvertFrom-WtAttendanceItem $edit.Item
    if ($entry.State -ne 'ok') { $fail.Reason = $entry.Problem; return $fail }
    # 휴가의 시각(반차만)은 읽기 규칙이 검사한다(설계 15.2)
    if (($entry.Kind -in 'work', 'overtime' -and -not $entry.HasTime) -or ($entry.Kind -in 'trip', 'leave-grant' -and $entry.HasTime)) {
        $fail.Reason = '출근 · 업무외는 시각, 출장 · 휴가는 날짜만 적으세요'; return $fail
    }
    foreach ($field in 'place', 'note') { Set-WtField $edit.Item $field ([string](Get-WtField $edit.Item $field)) }
    if ($Id) { Set-WtItemEdited $edit.Item $At } else { $edit.Items += , $edit.Item }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now $now)
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $edit.Item.id; Store = $next }
}

function Set-WtAttendanceDeleted($Store, [string]$Id, [bool]$Deleted = $true, [string]$At = (Get-WtStamp)) {
    $edit = Get-WtRecordEdit $Store $Id
    $reason = $edit.Reason
    if ($Store.Name -cne 'attendance') { $reason = '근태 저장소 핸들이 아닙니다' }
    if (-not $Id) { $reason = 'id를 고르세요' }
    if (-not $reason -and (ConvertFrom-WtAttendanceItem $edit.Item).State -eq 'readonly') { $reason = '읽기 전용 항목입니다' }
    if (-not $reason) { $reason = Set-WtRecordDeleted $edit.Item $Deleted $At }
    if (-not $reason -and -not $Deleted -and (ConvertFrom-WtAttendanceItem $edit.Item).State -ne 'ok') { $reason = '내용을 복구할 수 없는 항목입니다' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:cache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Id = $Id; Store = $next }
}

# Kind work = 지금 출근, overtime = 업무외 시작. 열린 기록이 있거나 오늘 출근을 이미 찍었으면 이유로 돌려준다.
function Start-WtAttendanceRecord($Store, [string]$Kind = 'work', [string]$How = '', [string]$Ref = '', [string]$Place = '', [string]$Note = '', [string]$At = (Get-WtStamp)) {
    $now = ConvertFrom-WtStamp $At
    $reason = ''
    if (-not $now -or $Kind -cnotin @('work', 'overtime')) { $reason = '시각 · 기록 종류를 확인하세요' }
    $entries = @(foreach ($i in @($Store.Items)) { ConvertFrom-WtAttendanceItem $i })
    $open = @($entries | Where-Object { $_.State -eq 'ok' -and $_.Kind -ceq $Kind -and -not $_.HasEnd -and ($Kind -ceq 'overtime' -or $_.StartDate -eq $now.Date) })
    if ($open.Count) { $reason = '끝 시각 없는 기록을 먼저 마치거나 고치세요' }
    if ($now -and $Kind -ceq 'work' -and @($entries | Where-Object { $_.State -eq 'ok' -and $_.Kind -ceq 'work' -and $_.StartDate -eq $now.Date }).Count) {
        $reason = '오늘 출근 기록이 이미 있습니다'
    }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = ''; Store = $Store } }
    $patch = @{ kind = $Kind; start = @{ date = ConvertTo-WtDateText $now.DateTime; time = $now.ToString('HH:mm', $script:inv) }; end = $null; place = $Place; note = $Note }
    if ($Kind -ceq 'overtime') { $patch.overtime = @{ how = $(if ($How) { $How } else { $null }); ref = $Ref } }
    Save-WtAttendanceItem $Store $patch -At $At -ClockPoint start
}

# Kind work = 지금 퇴근, overtime = 업무외 끝. 여러 열린 기록은 Id를 골라야 한다(추측하지 않음).
function Stop-WtAttendanceRecord($Store, [string]$Kind = 'work', [string]$Id, [string]$At = (Get-WtStamp)) {
    $now = ConvertFrom-WtStamp $At
    $reason = ''
    if (-not $now -or $Kind -cnotin @('work', 'overtime')) { $reason = '시각 · 기록 종류를 확인하세요' }
    $open = @(foreach ($i in @($Store.Items)) {
        $e = ConvertFrom-WtAttendanceItem $i
        if ($e.State -eq 'ok' -and $e.Kind -ceq $Kind -and -not $e.HasEnd -and (-not $Id -or $e.Id -ceq $Id)) { $e }
    })
    if ($open.Count -ne 1) { $reason = '끝낼 기록 하나를 고르세요' }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Id = $Id; Store = $Store } }
    Save-WtAttendanceItem $Store @{ end = @{ date = ConvertTo-WtDateText $now.DateTime; time = $now.ToString('HH:mm', $script:inv) } } -Id $open[0].Id -At $At -ClockPoint end
}

# ---- 달력 · 월 보고
# 날짜 범위 안의 표시 항목. 출근은 시작한 날, 업무외는 실제 걸친 날(끝 0시는 앞날까지), 휴가 · 출장은 기간의 날마다.
# 휴가 글은 휴가 종류(연차 · 오전 반차 · 대휴 …). 반차는 하루의 일부라 AllDay = $false, Time = 휴가 구간의 시작(설계 15.5).
# 휴가 발생(leave-grant)은 날의 일이 아니라 보이지 않는다
function Get-WtAttendanceCalendarItems([datetime]$From, [datetime]$To, [object[]]$Entries) {
    foreach ($e in @($Entries)) {
        if ($e.State -ne 'ok' -or $e.Kind -cnotin @('work', 'leave', 'trip', 'overtime')) { continue }
        $last = $e.EndDate
        if ($e.Kind -eq 'work') { $last = $e.StartDate }
        elseif ($e.Kind -eq 'overtime' -and $e.HasEnd -and $e.End -gt $e.Start -and $e.End.TimeOfDay -eq [timespan]::Zero) { $last = $last.AddDays(-1) }
        $a = if ($e.StartDate -lt $From.Date) { $From.Date } else { $e.StartDate }
        $b = if ($last -gt $To.Date) { $To.Date } else { $last }
        $label = switch ($e.Kind) { work { '근무' }; leave { Get-WtLeaveTypeName $e.LeaveType }; trip { '출장' }; overtime { '업무외' } }
        $style = switch ($e.Kind) { work { 'Att.Work' }; leave { 'Att.Leave' }; trip { 'Att.Trip' }; overtime { 'Att.Over' } }
        # 반차의 표시 시각: 휴가 구간의 시작. 오전 · 오후를 모르는 반차(half)는 그날 업무 시작 시각
        $partTime = $null
        if ($e.Kind -ceq 'leave' -and $e.LeaveType -cin $script:halfTypes) {
            $range = Get-WtLeaveRange $e
            $partTime = if ($range) { $range[0].ToString('HH:mm', $script:inv) } else { [string](Get-WtWorkHours -Date $e.StartDate)['work.start'] }
        }
        for ($day = $a; $day -le $b; $day = $day.AddDays(1)) {
            if ($partTime) {
                [pscustomobject]@{ Date = $day; Kind = $e.Kind; Text = $label; Style = $style; AllDay = $false; Time = $partTime; Id = $e.Id; Page = 'attendance' }
                continue
            }
            $time = if ($e.HasTime -and $day -eq $e.StartDate) { $e.Start.ToString('HH:mm', $script:inv) } else { $null }
            $text = if ($time) { "$label $time" } else { $label }
            if ($e.Kind -ceq 'work' -and $time -and $e.HasEnd) { $text += '–' + $e.End.ToString('HH:mm', $script:inv) }
            [pscustomobject]@{ Date = $day; Kind = $e.Kind; Text = $text; Style = $style
                AllDay = $null -eq $time; Time = $time; Id = $e.Id; Page = 'attendance' }
        }
    }
}

# Excel 붙여 넣기용 글만 만든다. 탭 · 줄바꿈은 공백으로, 수식처럼 보이는 자유 글은 작은따옴표로 막는다.
function ConvertTo-WtAttReportCell($Value) {
    $text = ([string]$Value) -replace '[\t\r\n]+', ' '
    if ($text -match '^\s*[=+@-]') { $text = "'$text" }
    $text
}

# 열: 종류 · 시작일 · 시작시각 · 종료일 · 종료시각 · 분 · 휴가일수 · 산정 · 장소 · 방식 · 관련번호 · 메모 · 상태.
# 출근/업무외는 시작한 달, 출장/휴가는 걸친 달. 휴가 일수만 월 몫이며 원래 기간은 그대로 적는다.
function Get-WtAttendanceReport([datetime]$Month, [object[]]$Entries, $DayOff, [string]$TripDays) {
    $first = [datetime]::new($Month.Year, $Month.Month, 1)
    $last = $first.AddMonths(1).AddDays(-1)
    if ($null -eq $DayOff) { $DayOff = Get-WtHolidayDates $first $last }
    $summary = Get-WtAttendanceSummary $Month $Entries $DayOff $TripDays
    $lines = [Collections.Generic.List[string]]::new()
    $lines.Add("종류`t시작일`t시작시각`t종료일`t종료시각`t분`t휴가일수`t산정`t장소`t방식`t관련번호`t메모`t상태")
    $rows = @($Entries | Where-Object {
        $_.State -eq 'ok' -and $(if ($_.Kind -in 'work', 'overtime') { $_.StartDate -ge $first -and $_.StartDate -le $last }
            else { $_.StartDate -le $last -and $_.EndDate -ge $first })
    } | Sort-Object Start, Id -Culture 'ko-KR')
    foreach ($e in $rows) {
        $kindName = switch ($e.Kind) { work { '출근' }; overtime { '업무외' }; trip { '출장' }; leave { Get-WtLeaveTypeName $e.LeaveType }; 'leave-grant' { '대휴 발생' }; default { '기타' } }
        $days = ''; $basis = ''; $status = ''
        if ($e.Kind -eq 'leave') {
            $days = (Get-WtLeaveDays $e $first $last $DayOff).ToString('0.##', $script:inv)
            $basis = if ($null -ne $e.LeaveDays) { '확정' } else { '잠정' }
        } elseif ($e.Kind -eq 'leave-grant') { $days = $e.LeaveDays.ToString('0.##', $script:inv); $basis = '발생' }
        if ($e.Kind -in 'work', 'overtime' -and -not $e.HasEnd) { $status = if ($e.Kind -eq 'work') { '퇴근 기록 없음' } else { '끝 시각 없음' } }
        $howName = switch ($e.How) { remote { '원격' }; onsite { '현장' }; default { '' } }
        $cells = @($kindName, (ConvertTo-WtDateText $e.StartDate), $(if ($e.HasTime) { $e.Start.ToString('HH:mm', $script:inv) } else { '' }),
            $(if ($e.HasEnd) { ConvertTo-WtDateText $e.EndDate } else { '' }), $(if ($e.HasEnd -and $e.HasTime) { $e.End.ToString('HH:mm', $script:inv) } else { '' }),
            $(if ($null -ne $e.Minutes) { $e.Minutes.ToString($script:inv) } else { '' }), $days, $basis, $e.Place, $howName, $e.Ref, $e.Note, $status)
        $lines.Add((@($cells | ForEach-Object { ConvertTo-WtAttReportCell $_ }) -join "`t"))
    }
    [pscustomobject]@{ Success = $true; Reason = ''; Text = ($lines -join "`r`n"); Rows = $rows.Count; Skipped = $summary.Skipped; Summary = $summary }
}

Export-ModuleMember -Function Open-WtAttendanceStore, Save-WtAttendanceItems, Get-WtAttendanceData, ConvertFrom-WtAttendanceItem,
    Get-WtLeaveDays, Get-WtAttendanceSummary, ConvertFrom-WtAttendanceRow, Update-WtAttendanceSchema, Import-WtAttendanceLegacy, Get-WtAttendanceLastImport,
    Save-WtAttendanceItem, Set-WtAttendanceDeleted, Start-WtAttendanceRecord, Stop-WtAttendanceRecord, Get-WtAttendanceCalendarItems, Get-WtAttendanceReport,
    Get-WtLeaveTypeName, Get-WtLeaveRange, Get-WtCompBalance, Test-WtAttRestDay,
    Get-WtAttendancePlaces, Get-WtAttendanceDefaultPlace, Add-WtAttendancePlace, Remove-WtAttendancePlace, Set-WtAttendanceDefaultPlace
