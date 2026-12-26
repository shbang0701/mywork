<#
.SYNOPSIS
    근태 탭을 임시 데이터로 검사한다: 형식 · schema 이전 · 모르는 값 보존 · 예전 데이터 가져오기(합치기) · 월 요약 규칙(att-3) · 화면.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    근태 표시 색의 대비는 테마 값이라 tests\Test-Core.ps1이 검사한다.
    고정 시험 자료(fixtures\)는 더하기만 하고 고치지 않는다. 형식을 바꾸면 옛 자료는 그대로 두고 새 자료를 더한다.
    그래야 예전에 쓴 파일이 계속 읽히는지 늘 확인된다. 모두 가짜 값이다.
      legacy.csv      예전 WinForms attendance.csv (BOM 붙은 UTF-8). Excel이 바꾼 날짜 · 시각, 자정 넘김, 모르는 종류, 깨진 줄
      v1.json         1단계 WPF가 쓴 schema 1
      v2.json         schema 2 대표 예 (퇴근 · 밤샘 근무 · 원격 · 현장 출동 · 하루 넘는 업무외 · 휴가 종류 · 사람이 정한 일수 · 달 넘김)
      v2-future.json  더 새 앱이 쓴 schema 2 흉내 (모르는 맨 위 키 · 칸 · kind · leave.type · overtime.how)
      v2-travel.json  이동 · 겹침 우선순위 · 초과근무 고정 예 (11월 작업장 1200 · 원격 390 · 장소 없음 120 · 이동 116분.
                      att-3: 11/23 오전 반차 날 08~19 근무는 반차 구간 09~14도 초과라 작업장 360분, att-2에서는 120분이었다)
      v2-edge.json    null 항목 · 31일 넘는 기록 · 범위 밖 휴가 일수(BigInteger · 음수) · 확정 일수 0.5 · 2199년 뒤 날짜 · rev (2026-10-26 검토 반례)
    휴무일은 tests\fixtures\holidays.json(코어 고정 시험 자료)을 쓴다: 10/3 · 10/9 공휴일, 10/8 개인 휴무, 11/20 회사 휴무.
    월 합계 기대 값은 여기에 못 박아 둔다. 규칙(att-3)을 바꿔 값이 바뀌면 이 파일을 일부러 고쳐야 한다.

.EXAMPLE
    pwsh -NoProfile -File apps/WorkTool/wpf/addons/attendance/Test-Attendance.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'AttendanceData.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'Attendance.psm1') -Force -DisableNameChecking
# 고친 폼을 떠날 때 묻는 창(core Read-WtSaveChoice)은 띄우지 않는다. 근태 모듈 안의 같은 이름 함수가 먼저 불린다.
# 답을 넣지 않으면 「저장 안 함」(전에 말없이 버리던 것과 같은 결과라 다른 검사는 그대로 돈다). 넣으면 그 순서대로 답한다
& (Get-Module Attendance) {
    $script:saveAsked = [System.Collections.Generic.List[string]]::new()
    $script:saveAnswers = [System.Collections.Generic.Queue[string]]::new()
    function script:Read-WtSaveChoice { param([string]$Text) $script:saveAsked.Add($Text); if ($null -ne $global:wtExitTrace) { $global:wtExitTrace.Add('탭') }; if ($script:saveAnswers.Count) { $script:saveAnswers.Dequeue() } else { 'discard' } }
}
$fixtures = Join-Path $PSScriptRoot 'fixtures'
$holidayFixture = Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/fixtures/holidays.json'
$d = { param($t) [datetime]::ParseExact($t, 'yyyy-MM-dd', [System.Globalization.CultureInfo]::InvariantCulture) }
$tests = [System.Collections.Generic.List[object]]::new()

function Copy-WtTestFixture([string]$Name) { [System.IO.File]::Copy((Join-Path $fixtures $Name), (Get-WtStorePath 'attendance'), $true) }
function Copy-WtTestHolidays { [System.IO.File]::Copy($holidayFixture, (Get-WtStorePath 'holidays'), $true) }
function Read-WtTestDoc { [System.IO.File]::ReadAllText((Get-WtStorePath 'attendance')) | ConvertFrom-Json -Depth 20 -DateKind String }
function Get-WtTestJson($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }
function Get-WtTestById($Entries) { $m = @{}; foreach ($e in @($Entries)) { if ($e.Id -and -not $m.ContainsKey($e.Id)) { $m[$e.Id] = $e } }; $m }
function Format-WtTestSummary($Summary) {
    'work {0}/{1}/{2} · over {3}/{4}/{5} · trip {6}/{7} · leave {8} · skip {9}' -f $Summary.WorkDays, $Summary.WorkMinutes, $Summary.WorkOpen,
        $Summary.OverMinutes, $Summary.OverCount, $Summary.OverOpen, $Summary.TripDays, $Summary.TripCount, $Summary.LeaveDays.ToString([System.Globalization.CultureInfo]::InvariantCulture), $Summary.Skipped
}

try {
    # ---- 예전 CSV (legacy.csv) ----
    $test = New-WtTestData 'attendance'; $tests.Add($test)
    Copy-WtTestHolidays
    [void][System.IO.Directory]::CreateDirectory($test.Legacy)
    [System.IO.File]::Copy((Join-Path $fixtures 'legacy.csv'), (Join-Path $test.Legacy 'attendance.csv'))
    $r = Import-WtLegacyData
    Assert-WtTest '근태: 예전 CSV를 가져온다 (모르는 종류 · 깨진 줄도 버리지 않음)' ($r.Count -eq 13 -and $r.Tabs.Count -eq 1) "($($r.Count) / $($r.Tabs -join ', '))"
    $data = Get-WtAttendanceData
    $byId = Get-WtTestById $data.Entries
    $doc = Read-WtTestDoc
    Assert-WtTest '근태: 저장 값은 영문 코드, 원본 줄은 origin에' ($doc.schema -eq 2 -and (($doc.items | ForEach-Object kind) -join ',') -eq 'work,work,overtime,overtime,trip,leave,leave,work,leave,overtime,leave,other,work' -and
        $doc.items[5].leave.type -eq 'half-pm' -and $doc.items[5].origin.row.Detail -eq '오후 반차' -and $doc.legacy.rows -eq 13)
    Assert-WtTest '근태: 출근은 퇴근 기록 없음(0시간이 아니라 모름)' ($byId.t1.State -eq 'ok' -and -not $byId.t1.HasEnd -and $null -eq $byId.t1.Minutes -and $byId.t1.Start -eq (& $d '2026-10-21').AddMinutes(527))
    Assert-WtTest '근태: 업무외 끝이 시작보다 이르면 가져올 때 한 번만 다음 날로 (끝 날짜를 적는다)' (
        $byId.t4.Item.end.date -eq '2026-10-14' -and $byId.t4.Minutes -eq 120 -and $byId.t3.Minutes -eq 150 -and $byId.t10.State -eq 'ok' -and $null -eq $byId.t10.Item.end)
    Assert-WtTest '근태: Excel이 바꾼 날짜(2026/10/5)와 9:00을 읽는다' ($byId.t9.Item.start.date -eq '2026-10-05' -and $byId.t9.Item.end.date -eq '2026-10-09' -and $byId.t10.Item.start.time -eq '09:00')
    Assert-WtTest '근태: 휴가 글 → 코드 (연차 · 오후 반차 · 반차), 출장지 · 메모' (
        $byId.t7.LeaveType -eq 'annual' -and $byId.t6.LeaveType -eq 'half-pm' -and $byId.t11.LeaveType -eq 'half' -and $byId.t11.Note -eq '반차' -and $byId.t7.Note -eq '' -and
        $byId.t5.Kind -eq 'trip' -and $byId.t5.Place -eq '데이터센터' -and $byId.t5.EndDate -eq (& $d '2026-10-17') -and $byId.t5.Note -eq '점검')
    Assert-WtTest '근태: 모르는 종류는 기타(원래 이름을 메모에), 깨진 날짜는 고칠 항목' ($byId.t12.Kind -eq 'other' -and $byId.t12.Note -eq '재택: 예전 앱이 모르는 종류' -and
        $byId.t13.State -eq 'broken' -and $byId.t13.Item.start.date -eq '2026-13-01')
    $sum = Get-WtAttendanceSummary (& $d '2026-10-01') $data.Entries
    $text = Format-WtTestSummary $sum
    Assert-WtTest '근태 att-3 10월: 출근 날 수 · 업무외(자정 넘김) · 출장 일수와 건수 · 휴가(주말 · 휴무일 빼기, 반차 0.5) · 뺀 항목' (
        $text -eq 'work 1/0/2 · over 270/3/1 · trip 2/1 · leave 5.5 · skip 1' -and $sum.Rule -eq 'att-3') $text
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-10-01') $data.Entries ([System.Collections.Generic.HashSet[string]]::new()))
    Assert-WtTest '근태 att-3: 휴무일이 없으면 휴가 일수가 예전 앱 규칙(주말 빼기 · 반차 × 0.5)과 같다' ($text -like '* leave 7.5 *') $text
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-10-01') $data.Entries $null 'workdays')
    Assert-WtTest '근태 att-3: 출장 일수를 근무일만 세는 설정 (지운 휴무는 휴무가 아님)' ($text -like '* trip 1/1 *') $text
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-09-01') $data.Entries)
    Assert-WtTest '근태 att-3 9월: 달을 넘긴 휴가는 그 달에 걸친 날만' ($text -eq 'work 1/0/1 · over 0/0/0 · trip 0/0 · leave 1 · skip 1') $text

    Assert-WtTest '장소 없는 예전 CSV: 작업장 0 · 원격 0 · 장소 없음 270분 (원자료 null 그대로)' ($sum.OvertimeSite -eq 0 -and $sum.OvertimeRemote -eq 0 -and $sum.OvertimeUnknown -eq 270 -and $null -eq $byId.t3.Item.overtime.how)

    # ---- 다시 가져오기: 덮어쓰지 않고 합친다 ----
    $r2 = Import-WtLegacyData -Force
    Assert-WtTest '근태 합치기: 그대로인 CSV는 아무것도 바꾸지 않는다' ($r2.Count -eq 0 -and (Get-WtAttendanceLastImport).Unchanged -eq 13)
    $data = Get-WtAttendanceData
    $items = @($data.Items)
    foreach ($i in $items) {
        # 가져온 같은 초에 고쳐도 rev로 「이 앱에서 고침」을 알아본다
        if ($i.id -eq 't1') { Set-WtField $i 'end' ([pscustomobject]@{ date = '2026-10-21'; time = '18:10' }); Set-WtItemEdited $i $i.origin.at }
        if ($i.id -eq 't2') { $i.deleted = Get-WtStamp; Set-WtItemEdited $i }
        if ($i.id -eq 't3') { $i | Add-Member -NotePropertyName approved -NotePropertyValue '모르는 칸'; $i.start | Add-Member -NotePropertyName zone -NotePropertyValue 'Asia/Seoul' }
    }
    Save-WtAttendanceItems $data.Store $items
    $csv = [System.IO.File]::ReadAllText((Join-Path $fixtures 'legacy.csv'))
    $csv = $csv.Replace('"t1","출근","2026-10-21","2026-10-21","08:47"', '"t1","출근","2026-10-21","2026-10-21","08:40"')
    $csv = $csv.Replace('"t3","업무외시간 근무","2026-10-20","2026-10-20","19:00","21:30"', '"t3","업무외시간 근무","2026-10-20","2026-10-20","19:00","22:00"')
    Write-WtTestLegacyCsv $test 'attendance' $csv
    $r3 = Import-WtLegacyData -Force
    $m = Get-WtAttendanceLastImport
    $after = Get-WtTestById (Get-WtAttendanceData).Entries
    Assert-WtTest '근태 합치기: 예전 앱에서만 바뀐 기록은 새 값, 이 앱에서 고친 기록(퇴근)은 그대로 · 충돌로, 지운 기록은 되살리지 않는다' (
        $r3.Count -eq 1 -and $after.t3.Minutes -eq 180 -and $after.t1.HasEnd -and $after.t1.Start -eq (& $d '2026-10-21').AddMinutes(527) -and ($m.Conflicts -join ',') -eq 't1' -and
        $after.t2.State -eq 'deleted' -and $m.KeptDeleted -eq 1) "($($r3.Count) · 충돌 $($m.Conflicts -join ','))"
    Assert-WtTest '근태 합치기: 바뀐 예전 칸(EndTime)이 정하는 경로(end.time · end.date)만 옮기고, 모르는 칸 · 중첩 칸(start.zone)은 그대로' (
        $after.t3.Item.approved -eq '모르는 칸' -and $after.t3.Item.start.zone -eq 'Asia/Seoul' -and $after.t3.Item.end.time -eq '22:00' -and $after.t3.Item.rev -eq 0 -and $after.t3.Note -eq '패치')

    # ---- 1단계 WPF 파일 (v1.json) → schema 2 ----
    $test = New-WtTestData 'attendance-v1'; $tests.Add($test)
    Copy-WtTestFixture 'v1.json'
    $original = [System.IO.File]::ReadAllBytes((Get-WtStorePath 'attendance'))
    $data = Get-WtAttendanceData
    $byId = Get-WtTestById $data.Entries
    $doc = Read-WtTestDoc
    $backups = @(Get-ChildItem -LiteralPath $test.Data -Filter 'attendance.json.schema1.*.bak')
    Assert-WtTest '근태 이전: schema 1 → 2, 맨 위 키 · 모르는 칸을 잃지 않는다' (-not $data.Error -and $doc.schema -eq 2 -and $doc.importedFrom -eq 'C:\WorkTool\data' -and $doc._fixture -like '고정 시험 자료*' -and
        @($data.Entries | Where-Object State -eq 'ok').Count -eq 5 -and $byId.t7.Item.approved -eq '모르는 칸' -and $byId.t7.Item.origin.via -eq 'schema1') "$($data.Error)"
    Assert-WtTest '근태 이전: 바꾸기 전 원본을 날짜 붙은 백업으로 그대로 남긴다' ($backups.Count -eq 1 -and
        [Convert]::ToHexString([System.IO.File]::ReadAllBytes($backups[0].FullName)) -eq [Convert]::ToHexString($original))
    Assert-WtTest '근태 이전: 한글 종류 → 코드, 자정 넘김 끝 날짜, 반차 · 연차' ($byId.t1.Kind -eq 'work' -and $byId.t4.Kind -eq 'overtime' -and $byId.t4.Item.end.date -eq '2026-10-14' -and
        $byId.t6.LeaveType -eq 'half-pm' -and $byId.t7.LeaveType -eq 'annual' -and $byId.t5.Kind -eq 'trip')

    # ---- schema 2 대표 예 (v2.json) ----
    $test = New-WtTestData 'attendance-v2'; $tests.Add($test)
    Copy-WtTestHolidays
    Copy-WtTestFixture 'v2.json'
    $original = [System.IO.File]::ReadAllBytes((Get-WtStorePath 'attendance'))
    $data = Get-WtAttendanceData
    $byId = Get-WtTestById $data.Entries
    $states = (@($data.Entries) | ForEach-Object { $_.State } | Group-Object | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join ' '
    Assert-WtTest '근태 v2: 모두 읽힌다, 읽기만 해서는 파일을 바꾸지 않는다' ($states -eq 'deleted=2 ok=11' -and
        [Convert]::ToHexString([System.IO.File]::ReadAllBytes((Get-WtStorePath 'attendance'))) -eq [Convert]::ToHexString($original)) $states
    Assert-WtTest '근태 v2: 밤샘 근무 · 하루 넘는 출동은 끝 날짜까지 센다' ($byId.w2a2b3c4d5e6.Minutes -eq 570 -and $byId.o2a2b3c4d5e6.Minutes -eq 1560 -and
        $byId.o2a2b3c4d5e6.How -eq 'onsite' -and $byId.o2a2b3c4d5e6.Ref -eq 'INC-0002' -and $byId.o1a2b3c4d5e6.How -eq 'remote')
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-11-01') $data.Entries)
    Assert-WtTest '근태 att-3 11월: 퇴근 · 밤샘 · 출동 · 출장 · 휴가(회사 휴무 빼기 · 오전 반차 · 사람이 정한 일수 · 달 넘김)' ($text -eq 'work 3/1140/1 · over 1710/2/0 · trip 3/1 · leave 4.5 · skip 0') $text
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-12-01') $data.Entries)
    Assert-WtTest '근태 att-3 12월: 달을 넘긴 병가는 12월 몫만' ($text -eq 'work 0/0/0 · over 0/0/0 · trip 0/0 · leave 1 · skip 0') $text

    # ---- 더 새 앱이 쓴 파일 (v2-future.json) ----
    $test = New-WtTestData 'attendance-future'; $tests.Add($test)
    Copy-WtTestFixture 'v2-future.json'
    $before = [System.IO.File]::ReadAllText((Get-WtStorePath 'attendance')) | ConvertFrom-Json -Depth 20 -DateKind String
    $data = Get-WtAttendanceData
    $byId = Get-WtTestById $data.Entries
    $ro = (@($data.Entries | Where-Object State -eq 'readonly') | ForEach-Object { $_.Id.Substring(0, 2) }) -join ','
    Assert-WtTest '근태 새 버전: 모르는 kind(leave-grant · month-close · oncall) · 휴가 종류 · 업무외 방식은 읽기 전용' ($ro -eq 'g1,m1,n1,l9,o9' -and
        $byId.w9a2b3c4d5e6.State -eq 'ok' -and $byId.w9a2b3c4d5e6.Minutes -eq 540 -and $byId.r9a2b3c4d5e6.State -eq 'ok') $ro
    $text = Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-11-01') $data.Entries ([System.Collections.Generic.HashSet[string]]::new()))
    Assert-WtTest '근태 새 버전: 읽기 전용 기록은 합계에서 빠진다' ($text -eq 'work 1/540/0 · over 0/0/0 · trip 2/1 · leave 0 · skip 5') $text
    $items = @($data.Items)
    $items[0].note = '이 앱에서 고친 메모'; Set-WtItemEdited $items[0]
    Save-WtAttendanceItems $data.Store $items
    $saved = Read-WtTestDoc
    $sameOthers = $true
    for ($i = 1; $i -lt $before.items.Count; $i++) { if ((Get-WtTestJson $before.items[$i]) -cne (Get-WtTestJson $saved.items[$i])) { $sameOthers = $false } }
    Assert-WtTest '근태 새 버전: 한 기록을 고쳐 저장해도 모르는 맨 위 키 · 칸 · 기록이 그대로' (
        (Get-WtTestJson $saved.contract) -ceq (Get-WtTestJson $before.contract) -and $sameOthers -and $saved.items[0].note -eq '이 앱에서 고친 메모' -and
        (Get-WtTestJson $saved.items[0].breaks) -ceq (Get-WtTestJson $before.items[0].breaks) -and $saved.items[0].geo.site -eq '본사' -and $saved.items[0].start.zone -eq 'Asia/Seoul')

    # ---- 경계 값 (v2-edge.json, 2026-10-26 검토 반례) ----
    $test = New-WtTestData 'attendance-edge'; $tests.Add($test)
    Copy-WtTestFixture 'v2-edge.json'
    $before = [System.IO.File]::ReadAllText((Get-WtStorePath 'attendance')) | ConvertFrom-Json -Depth 20 -DateKind String
    $data = Get-WtAttendanceData
    $states = (@($data.Entries) | ForEach-Object { $_.State }) -join ','
    Assert-WtTest '근태 경계 값: null 항목 · 31일 넘는 기록 · 범위 밖 휴가 일수 · 2199년 뒤 날짜는 그 항목만 고칠 항목 (예외 없음)' (
        -not $data.Error -and $states -eq 'ok,broken,broken,broken,broken,ok,broken') $states
    $sum = Get-WtAttendanceSummary (& $d '2026-11-01') $data.Entries ([System.Collections.Generic.HashSet[string]]::new())
    Assert-WtTest '근태 att-3: 휴가 일수는 확정(days 숫자)과 잠정(규칙으로 셈)을 나눠 돌려준다' ($sum.LeaveDays -eq 0.5 -and $sum.LeaveFixed -eq 0.5 -and $sum.LeaveEstimated -eq 0 -and $sum.Skipped -eq 5)
    $items = @($data.Items)
    $items[0].note = '고친 메모'; Set-WtItemEdited $items[0]
    Save-WtAttendanceItems $data.Store $items
    $saved = Read-WtTestDoc
    $same = $true
    for ($i = 1; $i -lt $before.items.Count; $i++) { if ((Get-WtTestJson $before.items[$i]) -cne (Get-WtTestJson $saved.items[$i])) { $same = $false } }
    Assert-WtTest '근태 경계 값: 한 기록을 고쳐 저장해도 null · 깨진 기록이 같은 자리에 같은 값, rev는 1 오른다' ($same -and @($saved.items).Count -eq 7 -and $null -eq $saved.items[1] -and $saved.items[0].rev -eq 3)
    [System.IO.File]::WriteAllText((Get-WtStorePath 'attendance'), '', [System.Text.UTF8Encoding]::new($false))
    $data = Get-WtAttendanceData
    $saveError = $null; try { Save-WtAttendanceItems $data.Store @() } catch { $saveError = $_.Exception.Message }
    Assert-WtTest '근태 저장 거부: 빈 파일은 깨진 파일로 알리고 저장하지 않는다' ($data.Error -like '*비어 있습니다*' -and $saveError -and [System.IO.File]::ReadAllText((Get-WtStorePath 'attendance')) -eq '')

    # ---- 규칙 하나씩 ----
    $base = '"id": "x", "place": "", "note": "", "tags": []'
    $cases = [ordered]@{
        '끝이 시작보다 이름' = "{ $base, ""kind"": ""work"", ""start"": { ""date"": ""2026-10-02"", ""time"": ""09:00"" }, ""end"": { ""date"": ""2026-10-01"", ""time"": ""18:00"" } }"
        '한쪽에만 시각' = "{ $base, ""kind"": ""work"", ""start"": { ""date"": ""2026-10-01"", ""time"": ""09:00"" }, ""end"": { ""date"": ""2026-10-01"", ""time"": null } }"
        '휴가 종류 없음' = "{ $base, ""kind"": ""leave"", ""start"": { ""date"": ""2026-10-01"", ""time"": null }, ""end"": null }"
        '휴가 일수가 글' = "{ $base, ""kind"": ""leave"", ""start"": { ""date"": ""2026-10-01"", ""time"": null }, ""end"": null, ""leave"": { ""type"": ""annual"", ""days"": ""1"" } }"
        '없는 시각' = "{ $base, ""kind"": ""work"", ""start"": { ""date"": ""2026-10-01"", ""time"": ""9:00"" }, ""end"": null }"
    }
    $wrong = @(foreach ($k in $cases.Keys) { $e = ConvertFrom-WtAttendanceItem ($cases[$k] | ConvertFrom-Json -DateKind String); if ($e.State -ne 'broken') { "$k=$($e.State)" } })
    Assert-WtTest '근태 규칙: 틀린 값은 고칠 항목' (-not $wrong.Count) ($wrong -join ', ')

    # ---- 근태 4: 못 박은 분 단위 기대 값. 규칙을 복제해서 기대 값을 만들지 않는다. ----
    $travelDoc = Get-Content (Join-Path $fixtures 'v2-travel.json') -Raw | ConvertFrom-Json -Depth 30 -DateKind String
    $travelBefore = Get-WtTestJson $travelDoc
    $travelEntries = @(foreach ($item in $travelDoc.items) { ConvertFrom-WtAttendanceItem $item })
    $travelOff = [Collections.Generic.HashSet[string]]::new([string[]]@('2026-11-20'))
    $november = & $d '2026-11-01'
    $travelSum = Get-WtAttendanceSummary $november $travelEntries $travelOff
    Assert-WtTest '초과 합계: 작업장 1200 · 원격 390 · 장소 없음 120 · 이동 116 · 퇴근 없는 날 1' ($travelSum.OvertimeSite -eq 1200 -and $travelSum.OvertimeRemote -eq 390 -and $travelSum.OvertimeUnknown -eq 120 -and $travelSum.Travel -eq 116 -and $travelSum.NoLeaveDays -eq 1) ($travelSum | ConvertTo-Json -Compress)
    $dayCases = @(
        @('2026-11-02',120,0,0,0,0), @('2026-11-03',0,0,0,0,0), @('2026-11-04',0,0,0,11,1),
        @('2026-11-05',0,150,0,0,0), @('2026-11-07',240,120,120,105,0), @('2026-11-18',180,0,0,0,0),
        @('2026-11-20',300,0,0,0,0), @('2026-11-23',360,0,0,0,0), @('2026-11-30',0,120,0,0,0))
    foreach ($case in $dayCases) {
        $dayEntries = @($travelEntries | Where-Object { $_.StartDate -eq (& $d $case[0]) })
        $got = Get-WtAttendanceSummary $november $dayEntries $travelOff
        Assert-WtTest "초과 $($case[0]): 작업장 $($case[1]) · 원격 $($case[2]) · 장소 없음 $($case[3]) · 이동 $($case[4]) · 미퇴근 $($case[5])" ($got.OvertimeSite -eq $case[1] -and $got.OvertimeRemote -eq $case[2] -and $got.OvertimeUnknown -eq $case[3] -and $got.Travel -eq $case[4] -and $got.NoLeaveDays -eq $case[5])
    }
    $decemberSum = Get-WtAttendanceSummary (& $d '2026-12-01') $travelEntries $travelOff
    Assert-WtTest '자정·달 넘김은 통째 시작한 달: 12월 초과와 이동 0' ($decemberSum.OvertimeSite -eq 0 -and $decemberSum.OvertimeRemote -eq 0 -and $decemberSum.OvertimeUnknown -eq 0 -and $decemberSum.Travel -eq 0)
    $savedHours = Get-WtWorkHours
    try {
        Set-WtSetting 'work.days' @(6,7)
        $mon = Get-WtAttendanceSummary $november @($travelEntries | Where-Object Id -ceq 'early-late') $travelOff
        $sat = Get-WtAttendanceSummary $november @($travelEntries | Where-Object { $_.StartDate -eq (& $d '2026-11-07') }) $travelOff
        Assert-WtTest 'work.days=토·일: 월요일 660분 · 토요일 정규시간 안 0분 (점심 포함 정규시간 제외)' ($mon.OvertimeSite -eq 660 -and $sat.OvertimeSite -eq 0 -and $sat.OvertimeRemote -eq 0 -and $sat.OvertimeUnknown -eq 0 -and $sat.Travel -eq 105)
        Set-WtWorkHours @{ 'work.days'=@(1,2,3,4,5); 'work.start'='10:00'; 'work.end'='17:00'; 'work.lunchStart'='12:30'; 'work.lunchEnd'='13:30' }
        $shift = Get-WtAttendanceSummary $november @($travelEntries | Where-Object Id -ceq 'early-late') $travelOff
        Assert-WtTest '업무시간 설정 변경: 08~19에서 10~17 제외 = 작업장 240분' ($shift.OvertimeSite -eq 240)
    } finally { Set-WtWorkHours $savedHours }
    $thread = [Threading.Thread]::CurrentThread; $oldCulture = $thread.CurrentCulture
    try {
        foreach ($culture in 'ko-KR','en-US','th-TH','ar-SA','de-DE') {
            $thread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($culture)
            $got = Get-WtAttendanceSummary $november $travelEntries $travelOff
            Assert-WtTest "초과 5개 문화권 $culture : 1200 / 390 / 120 / 116 / 1" ($got.OvertimeSite -eq 1200 -and $got.OvertimeRemote -eq 390 -and $got.OvertimeUnknown -eq 120 -and $got.Travel -eq 116 -and $got.NoLeaveDays -eq 1)
        }
    } finally { $thread.CurrentCulture = $oldCulture }
    Assert-WtTest '조회·계산은 travel·how 등 원자료를 바꾸지 않음' ((Get-WtTestJson $travelDoc) -ceq $travelBefore)
    $travelItem = @($travelDoc.items | Where-Object id -ceq 'weekend-site')[0]
    foreach ($badTravel in @(@{out=-1;back=0}, @{out=0;back=1441}, @{out=0.5;back=0}, @{out='1';back=0}, @{out=$true;back=0}, @{out=0}, '틀린 모양', $null)) {
        $bad = Copy-WtItem $travelItem; $bad.travel = $badTravel
        Assert-WtTest 'travel 범위·형식 검사: 잘못된 값은 고칠 항목' ((ConvertFrom-WtAttendanceItem $bad).State -ceq 'broken')
    }
    $edgeTravel = Copy-WtItem $travelItem; $edgeTravel.travel = @{out=0;back=1440}
    Assert-WtTest 'travel 끝값 0·1440 허용' ((ConvertFrom-WtAttendanceItem $edgeTravel).Travel -eq 1440)

    # ---- 문화권이 달라도 같은 결과 ----
    $rows = (Read-WtLegacyCsv $fixtures 'legacy').Rows
    $v2 = (Get-Content -LiteralPath (Join-Path $fixtures 'v2.json') -Raw -Encoding utf8 | ConvertFrom-Json -Depth 20 -DateKind String).items
    $off = [System.Collections.Generic.HashSet[string]]::new([string[]]@('2026-11-20'))
    $snapshot = {
        $converted = Get-WtTestJson @(foreach ($row in $rows) { ConvertFrom-WtAttendanceRow $row '2026-10-26T09:00:00+09:00' })
        $entries = @(foreach ($i in $v2) { ConvertFrom-WtAttendanceItem $i })
        "$converted|$(Format-WtTestSummary (Get-WtAttendanceSummary (& $d '2026-11-01') $entries $off 'all'))"
    }
    $thread = [System.Threading.Thread]::CurrentThread
    $oldCulture = $thread.CurrentCulture
    $results = @{}
    try {
        foreach ($c in 'en-US', 'ko-KR', 'th-TH', 'ar-SA', 'de-DE') { $thread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo($c); $results[$c] = & $snapshot }
    } finally { $thread.CurrentCulture = $oldCulture }
    Assert-WtTest '근태: 문화권(en-US · ko-KR · th-TH · ar-SA · de-DE 소수점 쉼표)이 달라도 가져오기 · 합계가 같다' (@($results.Values | Sort-Object -Unique).Count -eq 1)

    # 같은 캐시 핸들을 받은 두 곳 중 먼저 저장한 내용은 뒤의 옛 목록으로 덮지 않는다
    $test = New-WtTestData 'attendance-shared'; $tests.Add($test)
    Copy-WtTestFixture 'v2.json'
    $data = Get-WtAttendanceData; $other = Get-WtAttendanceData
    $a = @(Copy-WtItem @($data.Items)); $a[0].note = 'A가 고침'
    $b = @(Copy-WtItem @($other.Items)); $b[0].place = 'B의 옛 목록'
    Save-WtAttendanceItems $data.Store $a
    $lateError = $null; try { Save-WtAttendanceItems $other.Store $b } catch { $lateError = $_.Exception.Message }
    Assert-WtTest '근태 저장 거부: 공유 캐시의 옛 핸들은 먼저 저장한 내용을 덮지 않는다 (낙관적 잠금)' (
        [object]::ReferenceEquals($data.Store, $other.Store) -and $lateError -like '*바뀌었습니다*' -and
        (Read-WtTestDoc).items[0].note -eq 'A가 고침' -and (Read-WtTestDoc).items[0].place -eq '') $lateError

    # ---- 읽을 수 없는 파일 ----
    $test = New-WtTestData 'attendance-bad'; $tests.Add($test)
    [System.IO.File]::WriteAllText((Get-WtStorePath 'attendance'), '{ "schema": 3, "items": [] }', [System.Text.UTF8Encoding]::new($false))
    $data = Get-WtAttendanceData
    Assert-WtTest '근태 못 읽는 파일: 오류로 알리고 파일은 그대로' ($data.Error -like '*더 새 버전*' -and [System.IO.File]::ReadAllText((Get-WtStorePath 'attendance')) -ceq '{ "schema": 3, "items": [] }')

    # ---- 2a 지금 기록 · 직접 편집 · 보고 글 ----
    $test = New-WtTestData 'attendance-edit'; $tests.Add($test)
    $store = Open-WtAttendanceStore
    $r = Start-WtAttendanceRecord $store -At '2026-11-02T08:47:12+09:00'
    $workId = $r.Id
    $duplicate = Start-WtAttendanceRecord $r.Store -At '2026-11-02T08:48:00+09:00'
    Assert-WtTest '지금 출근: 벽시계 · at 증거 · 원래 핸들 보존, 같은 날 두 번 누르면 이유로 거부' ($r.Success -and $r.Store.Items[0].start.date -ceq '2026-11-02' -and
        $r.Store.Items[0].start.time -ceq '08:47' -and $r.Store.Items[0].start.at -ceq '2026-11-02T08:47:12+09:00' -and $store.Items.Count -eq 0 -and -not $duplicate.Success -and $duplicate.Reason)
    $r = Stop-WtAttendanceRecord $r.Store -At '2026-11-02T18:10:24+09:00'
    $e = ConvertFrom-WtAttendanceItem $r.Store.Items[0]
    Assert-WtTest '지금 퇴근: 분 계산 · end.at · rev 증가' ($r.Success -and $e.Minutes -eq 563 -and $e.Item.end.at -ceq '2026-11-02T18:10:24+09:00' -and $e.Item.rev -eq 1) $r.Reason
    $r = Save-WtAttendanceItem $r.Store @{ start = @{ time = '09:00'; zone = '남길 칸' }; note = '직접 고침' } -Id $workId -At '2026-11-03T09:00:00+09:00'
    Assert-WtTest '근태 직접 편집: 바꾼 점의 at 삭제 · 안 바꾼 끝의 증거 보존' ($r.Success -and -not $r.Store.Items[0].start.PSObject.Properties['at'] -and
        $r.Store.Items[0].end.at -ceq '2026-11-02T18:10:24+09:00' -and $r.Store.Items[0].start.zone -ceq '남길 칸') $r.Reason
    $r = Save-WtAttendanceItem $r.Store @{ kind = 'work'; start = @{ date = '2026-11-02'; time = '20:00' } } -At '2026-11-03T09:00:00+09:00'
    $entries = @(foreach ($i in $r.Store.Items) { ConvertFrom-WtAttendanceItem $i })
    $s = Get-WtAttendanceSummary (& $d '2026-11-01') $entries
    Assert-WtTest '근태 요약: 같은 날 출근 두 기록도 하루 · 퇴근 없는 기록은 0분 대신 미완료 수' ($r.Success -and $s.WorkDays -eq 1 -and $s.WorkMinutes -eq 550 -and $s.WorkOpen -eq 1)
    $r = Start-WtAttendanceRecord $r.Store -Kind overtime -How onsite -Ref 'INC-0001' -Place '시험 현장' -At '2026-11-30T23:30:12+09:00'
    $overId = $r.Id
    $r = Stop-WtAttendanceRecord $r.Store -Kind overtime -At '2026-12-01T01:00:25+09:00'
    $over = @($r.Store.Items | Where-Object id -ceq $overId)[0]
    Assert-WtTest '업무외 두 번 기록: 자정 · 달 넘김 · 원격/현장 · 관련번호 · 양쪽 증거' ($r.Success -and $over.end.date -ceq '2026-12-01' -and
        $over.overtime.how -ceq 'onsite' -and $over.overtime.ref -ceq 'INC-0001' -and $over.start.at -ceq '2026-11-30T23:30:12+09:00' -and $over.end.at -ceq '2026-12-01T01:00:25+09:00') $r.Reason
    $entries = @(foreach ($i in $r.Store.Items) { ConvertFrom-WtAttendanceItem $i })
    $nov = Get-WtAttendanceSummary (& $d '2026-11-01') $entries
    $dec = Get-WtAttendanceSummary (& $d '2026-12-01') $entries
    Assert-WtTest '업무외 월 귀속: 90분 전부 시작한 11월, 12월은 0건' ($nov.OverMinutes -eq 90 -and $nov.OverCount -eq 1 -and $dec.OverCount -eq 0)
    $r = Save-WtAttendanceItem $r.Store @{ kind = 'overtime'; start = @{ date = '2026-11-10'; time = '09:00' }; overtime = @{ how = 'remote'; ref = 'CHG-0001' } } -At '2026-12-02T09:00:00+09:00'
    $r = Save-WtAttendanceItem $r.Store @{ kind = 'overtime'; start = @{ date = '2026-11-11'; time = '09:00' } } -At '2026-12-02T09:00:00+09:00'
    $ambiguous = Stop-WtAttendanceRecord $r.Store -Kind overtime -At '2026-11-11T10:00:00+09:00'
    $earlier = Stop-WtAttendanceRecord $r.Store -Kind overtime -Id $r.Id -At '2026-11-10T10:00:00+09:00'
    $tooLong = Save-WtAttendanceItem $r.Store @{ end = @{ date = '2026-12-13'; time = '09:00' } } -Id $r.Id -At '2026-12-13T09:00:00+09:00'
    Assert-WtTest '업무외 입력 거부: 열린 두 기록 선택 · 끝 역행 · 31일 초과는 이유로' (-not $ambiguous.Success -and $ambiguous.Reason -and -not $earlier.Success -and $earlier.Reason -and -not $tooLong.Success -and $tooLong.Reason)
    $r = Stop-WtAttendanceRecord $r.Store -Kind overtime -Id $r.Id -At '2026-11-11T10:00:00+09:00'
    Assert-WtTest '업무외 끝: Id를 고르면 그 기록 하나만 닫음' ($r.Success -and @($r.Store.Items | Where-Object { $_.kind -eq 'overtime' -and $null -eq $_.end }).Count -eq 1) $r.Reason
    $r = Set-WtAttendanceDeleted $r.Store $r.Id -At '2026-12-02T09:00:00+09:00'
    $r = Set-WtAttendanceDeleted $r.Store $r.Id -Deleted $false -At '2026-12-03T09:00:00+09:00'
    Assert-WtTest '근태 편집: 지운 표시 · 되살리기' ($r.Success -and -not (Test-WtDeleted @($r.Store.Items | Where-Object id -ceq $r.Id)[0])) $r.Reason
    $calendar = Get-WtAttendanceCalendarItems (& $d '2026-11-30') (& $d '2026-12-01') @(foreach ($i in $r.Store.Items) { ConvertFrom-WtAttendanceItem $i })
    Assert-WtTest '근태 달력: 월을 넘는 업무외는 두 날, 스타일은 쓰임새 이름' (((@($calendar).Date | ForEach-Object { ConvertTo-WtDateText $_ }) -join ',') -eq '2026-11-30,2026-12-01' -and
        @($calendar | Where-Object Style -cne 'Att.Over').Count -eq 0)
    $workCalendarEntries = @(foreach ($json in @(
        '{"id":"work-closed","kind":"work","start":{"date":"2026-10-27","time":"09:02"},"end":{"date":"2026-10-27","time":"18:10"}}',
        '{"id":"work-open","kind":"work","start":{"date":"2026-10-27","time":"09:02"},"end":null}')) {
        ConvertFrom-WtAttendanceItem ($json | ConvertFrom-Json -DateKind String)
    })
    $workCalendar = @(Get-WtAttendanceCalendarItems (& $d '2026-10-27') (& $d '2026-10-27') $workCalendarEntries)
    Assert-WtTest '근태 달력 퇴근 있음: 근무 시작–끝(en dash) · 다른 칸 유지' ($workCalendar.Count -eq 2 -and
        $workCalendar[0].Text -ceq '근무 09:02–18:10' -and $workCalendar[0].Date -eq (& $d '2026-10-27') -and
        $workCalendar[0].Kind -ceq 'work' -and $workCalendar[0].Style -ceq 'Att.Work' -and -not $workCalendar[0].AllDay -and
        $workCalendar[0].Time -ceq '09:02' -and $workCalendar[0].Id -ceq 'work-closed' -and $workCalendar[0].Page -ceq 'attendance')
    Assert-WtTest '근태 달력 퇴근 없음: 근무 시작만 · 다른 칸 유지' ($workCalendar[1].Text -ceq '근무 09:02' -and
        $workCalendar[1].Date -eq (& $d '2026-10-27') -and $workCalendar[1].Kind -ceq 'work' -and
        $workCalendar[1].Style -ceq 'Att.Work' -and -not $workCalendar[1].AllDay -and $workCalendar[1].Time -ceq '09:02' -and
        $workCalendar[1].Id -ceq 'work-open' -and $workCalendar[1].Page -ceq 'attendance')

    $reportItems = @(
        '{"id":"w","kind":"work","start":{"date":"2028-02-29","time":"08:00"},"end":null,"note":"미완료"}',
        '{"id":"o","kind":"overtime","start":{"date":"2028-02-29","time":"23:30"},"end":{"date":"2028-03-01","time":"01:00"},"overtime":{"how":"remote","ref":"INC-0002"},"note":"=1+1\n두 줄"}',
        '{"id":"l","kind":"leave","start":{"date":"2028-02-25","time":null},"end":{"date":"2028-02-29","time":null},"leave":{"type":"half-am","days":null}}',
        '{"id":"f","kind":"leave","start":{"date":"2028-02-28","time":null},"leave":{"type":"half-pm","days":1.25}}',
        '{"id":"t","kind":"trip","start":{"date":"2028-02-26","time":null},"end":{"date":"2028-02-29","time":null},"place":"시험 출장지"}'
    ) | ForEach-Object { $_ | ConvertFrom-Json -DateKind String }
    $reportEntries = @(foreach ($i in $reportItems) { ConvertFrom-WtAttendanceItem $i })
    $reportOff = [Collections.Generic.HashSet[string]]::new([string[]]@('2028-02-28', '2028-02-29'))
    $expectedReport = @(
        "종류`t시작일`t시작시각`t종료일`t종료시각`t분`t휴가일수`t산정`t장소`t방식`t관련번호`t메모`t상태",
        "오전 반차`t2028-02-25`t`t2028-02-29`t`t`t0.5`t잠정`t`t`t`t`t",
        "출장`t2028-02-26`t`t2028-02-29`t`t`t`t`t시험 출장지`t`t`t`t",
        "오후 반차`t2028-02-28`t`t`t`t`t1.25`t확정`t`t`t`t`t",
        "출근`t2028-02-29`t08:00`t`t`t`t`t`t`t`t`t미완료`t퇴근 기록 없음",
        "업무외`t2028-02-29`t23:30`t2028-03-01`t01:00`t90`t`t`t`t원격`tINC-0002`t'=1+1 두 줄`t"
    ) -join "`r`n"
    $thread = [Threading.Thread]::CurrentThread; $oldCulture = $thread.CurrentCulture
    $snapshots = @()
    try {
        foreach ($culture in 'ko-KR', 'en-US', 'th-TH', 'ar-SA', 'ja-JP') {
            $thread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($culture)
            $report = Get-WtAttendanceReport (& $d '2028-02-01') $reportEntries $reportOff 'workdays'
            $snapshots += $report.Text
            Assert-WtTest "근태 2a $culture : 윤일 · 반차와 휴무일 · 확정 일수 · 출장 건수/근무일 규칙" ($report.Summary.LeaveEstimated -eq 0.5 -and
                $report.Summary.LeaveFixed -eq 1.25 -and $report.Summary.TripCount -eq 1 -and $report.Summary.TripDays -eq 0 -and $report.Summary.OverMinutes -eq 90)
        }
    } finally { $thread.CurrentCulture = $oldCulture }
    Assert-WtTest '월 보고: 5개 문화권 모두 못 박은 탭 구분 글 (CRLF · 빈 칸 · 미완료 · 수식 방지)과 정확히 같음' (@($snapshots | Where-Object { $_ -cne $expectedReport }).Count -eq 0) $snapshots[0]
    $march = Get-WtAttendanceReport (& $d '2028-03-01') $reportEntries $reportOff
    Assert-WtTest '월 보고: 달 넘는 업무외는 시작 달에만, 다음 달 빈 보고는 제목 한 줄' ($march.Rows -eq 0 -and $march.Text -ceq ($expectedReport -split "`r`n")[0])
    $onlyHoliday = ConvertFrom-WtAttendanceItem ('{"id":"h","kind":"leave","start":{"date":"2028-02-29","time":null},"leave":{"type":"half-pm","days":null}}' | ConvertFrom-Json -DateKind String)
    Assert-WtTest '휴가: 휴무일 하루의 반차는 0일' ((Get-WtAttendanceSummary (& $d '2028-02-01') @($onlyHoliday) $reportOff).LeaveDays -eq 0)
    $calendarResult = Get-WtCalendarItems (& $d '2026-11-30') (& $d '2026-12-01')
    Assert-WtTest '근태 달력 등록: 코어 목록만 조회해도 근태 출처의 두 날짜를 받음' ($calendarResult.Success -and @($calendarResult.Items | Where-Object Page -ceq 'attendance').Count -eq 2) $calendarResult.Reason

    # ---- 4단계(설계 15장): 업무시간 기간 · 반차 구간(att-3) · 대휴 발생 · 대휴 잔여 · 달력 표시 · 쉬는 날 ----
    $test = New-WtTestData 'attendance-p4'; $tests.Add($test)
    Copy-WtTestHolidays
    $noOff = [Collections.Generic.HashSet[string]]::new()
    $p4 = { param([string]$Json) ConvertFrom-WtAttendanceItem ($Json | ConvertFrom-Json -DateKind String) }
    $work = { param([string]$Id, [string]$Day, [string]$From, [string]$To) & $p4 "{`"id`":`"$Id`",`"kind`":`"work`",`"start`":{`"date`":`"$Day`",`"time`":`"$From`"},`"end`":{`"date`":`"$Day`",`"time`":`"$To`"}}" }
    $leaveDay = { param([string]$Id, [string]$Day, [string]$Type) & $p4 "{`"id`":`"$Id`",`"kind`":`"leave`",`"start`":{`"date`":`"$Day`",`"time`":null},`"end`":null,`"leave`":{`"type`":`"$Type`",`"days`":null}}" }
    $overSite = { param([object[]]$Entries) (Get-WtAttendanceSummary (& $d '2026-11-01') $Entries $noOff).OvertimeSite }
    Assert-WtTest '4단계 att-3: 시각 없는 오전 반차(그날 규칙 09~14) 뒤 14~19 근무 → 초과 60분, 규칙 이름 att-3' (
        (& $overSite @((& $work 'w1' '2026-11-23' '14:00' '19:00'), (& $leaveDay 'l1' '2026-11-23' 'half-am'))) -eq 60 -and
        (Get-WtAttendanceSummary (& $d '2026-11-01') @() $noOff).Rule -ceq 'att-3')
    Assert-WtTest '4단계 att-3: 오후 반차(14~18) 날 08~14 근무 → 초과 60분(08~09)' ((& $overSite @((& $work 'w1' '2026-11-23' '08:00' '14:00'), (& $leaveDay 'l1' '2026-11-23' 'half-pm'))) -eq 60)
    $override = & $p4 '{"id":"l2","kind":"leave","start":{"date":"2026-11-23","time":"10:00"},"end":{"date":"2026-11-23","time":"15:00"},"leave":{"type":"half-am","days":null}}'
    Assert-WtTest '4단계 att-3: 그날만 다른 반차 10~15 → 14~15 · 18~19 초과 120분' ($override.State -ceq 'ok' -and (& $overSite @((& $work 'w1' '2026-11-23' '14:00' '19:00'), $override)) -eq 120) $override.Problem
    Assert-WtTest '4단계 att-3: 반차 구간(09~14)에 일한 것도 초과, 점심은 늘 뺀다(12~19 근무 → 120분)' ((& $overSite @((& $work 'w1' '2026-11-23' '12:00' '19:00'), (& $leaveDay 'l1' '2026-11-23' 'half-am'))) -eq 120)
    $savedP4 = Get-WtWorkHours -From ''
    try {
        Set-WtWorkHours @{ 'work.halfDay' = '13:00' }
        Assert-WtTest '4단계 반차 나누는 시각 13:00: 오전 반차 09~13 → 12~19 근무 초과 60분' ((& $overSite @((& $work 'w1' '2026-11-23' '12:00' '19:00'), (& $leaveDay 'l1' '2026-11-23' 'half-am'))) -eq 60)
        Set-WtWorkHours @{ 'work.halfDay' = '' }
        Add-WtWorkPeriod '2026-12-01'
        Set-WtWorkHours @{ 'work.start' = '07:00'; 'work.end' = '16:00'; 'work.lunchStart' = '11:00'; 'work.lunchEnd' = '12:00' } -From '2026-12-01'
        $decSum = Get-WtAttendanceSummary (& $d '2026-12-01') @((& $work 'w2' '2026-12-01' '08:00' '18:00')) $noOff
        $novSum = Get-WtAttendanceSummary (& $d '2026-11-01') @((& $work 'w3' '2026-11-30' '08:00' '18:00')) $noOff
        Assert-WtTest '4단계 업무시간 기간: 12/1부터 07~16 규칙(초과 120분), 그 전날은 처음부터 규칙 09~18(초과 60분)' ($decSum.OvertimeSite -eq 120 -and $novSum.OvertimeSite -eq 60) "$($decSum.OvertimeSite)/$($novSum.OvertimeSite)"
        $decHalf = Get-WtLeaveRange (& $leaveDay 'l3' '2026-12-02' 'half-am')
        # 정규 8시간의 절반 4시간이 점심(11:00) 전에 끝나므로 반차 나누는 시각은 11:00
        Assert-WtTest '4단계 반차 구간도 그날 기간 규칙: 07~16 · 점심 11~12 → 오전 반차 07:00~11:00' ($decHalf[0].ToString('HH:mm') -ceq '07:00' -and $decHalf[1].ToString('HH:mm') -ceq '11:00') "$($decHalf[0]) $($decHalf[1])"
    } finally { foreach ($p in @(Get-WtWorkPeriods)) { Remove-WtWorkPeriod $p.From }; Set-WtWorkHours $savedP4 }
    $badLeave = @{
        annualTime = '{"id":"b1","kind":"leave","start":{"date":"2026-11-23","time":"09:00"},"end":{"date":"2026-11-23","time":"18:00"},"leave":{"type":"annual","days":null}}'
        halfTwoDays = '{"id":"b2","kind":"leave","start":{"date":"2026-11-23","time":"09:00"},"end":{"date":"2026-11-24","time":"14:00"},"leave":{"type":"half-am","days":null}}'
        halfBackwards = '{"id":"b3","kind":"leave","start":{"date":"2026-11-23","time":"14:00"},"end":{"date":"2026-11-23","time":"14:00"},"leave":{"type":"half-pm","days":null}}'
        grantStep = '{"id":"b4","kind":"leave-grant","start":{"date":"2026-11-01","time":null},"end":null,"leave":{"type":"comp","days":0.3}}'
        grantNoDays = '{"id":"b5","kind":"leave-grant","start":{"date":"2026-11-01","time":null},"end":null,"leave":{"type":"comp","days":null}}'
        grantEnd = '{"id":"b6","kind":"leave-grant","start":{"date":"2026-11-01","time":null},"end":{"date":"2026-11-02","time":null},"leave":{"type":"comp","days":1}}'
    }
    $wrongP4 = @(foreach ($k in $badLeave.Keys) { $e = & $p4 $badLeave[$k]; if ($e.State -ne 'broken') { "$k=$($e.State)" } })
    $grantAnnual = & $p4 '{"id":"g2","kind":"leave-grant","start":{"date":"2026-11-01","time":null},"end":null,"leave":{"type":"annual","days":1}}'
    Assert-WtTest '4단계 형식: 연차 · 이틀 · 거꾸로인 반차 시각, 0.5일 단위가 아닌 · 일수 없는 · 끝 날짜 있는 대휴 발생은 고칠 항목, 모르는 발생 종류는 읽기 전용' (
        -not $wrongP4.Count -and $grantAnnual.State -ceq 'readonly') ($wrongP4 -join ', ')
    $grants = @(
        (& $p4 '{"id":"g1","kind":"leave-grant","start":{"date":"2026-11-01","time":null},"end":null,"leave":{"type":"comp","days":2}}')
        (& $p4 '{"id":"g3","kind":"leave-grant","start":{"date":"2026-10-10","time":null},"end":null,"leave":{"type":"comp","days":0.5}}')
    )
    $compUsed = @((& $leaveDay 'c1' '2026-11-13' 'comp'), (& $leaveDay 'c2' '2026-11-20' 'comp'))   # 11/20은 회사 휴무(0일)
    $balance = Get-WtCompBalance (@($grants) + @($compUsed) + @(& $leaveDay 'a1' '2026-11-19' 'annual'))
    Assert-WtTest '4단계 대휴 잔여: 발생 2.5 · 사용 1(휴무일은 0) · 남음 1.5, 연차는 셈에 없음' ($balance.Granted -eq 2.5 -and $balance.Used -eq 1 -and $balance.Left -eq 1.5) "$($balance.Granted)/$($balance.Used)/$($balance.Left)"
    $novWithGrant = Get-WtAttendanceSummary (& $d '2026-11-01') (@($grants) + @($compUsed)) (Get-WtHolidayDates)
    Assert-WtTest '4단계 월 요약: 대휴 발생은 휴가 일수에 들지 않고, 쓴 대휴만 센다' ($novWithGrant.LeaveDays -eq 1 -and $novWithGrant.Skipped -eq 0) "$($novWithGrant.LeaveDays) $($novWithGrant.Skipped)"
    $calP4 = @(Get-WtAttendanceCalendarItems (& $d '2026-11-01') (& $d '2026-11-30') (@($grants) + @($compUsed) + @((& $leaveDay 'h1' '2026-11-23' 'half-am'), (& $leaveDay 'h2' '2026-11-24' 'half-pm'), (& $leaveDay 'h3' '2026-11-25' 'half'))))
    $calText = (@($calP4 | Sort-Object Date | ForEach-Object { "$($_.Date.Day):$($_.Text):$($_.AllDay):$($_.Time)" }) -join ',')
    Assert-WtTest '4단계 달력: 휴가 종류 이름, 반차는 하루의 일부(AllDay false · 휴가 구간 시작), 오전 · 오후 모르는 반차는 업무 시작, 대휴 발생은 안 보임' (
        $calText -ceq '13:대휴:True:,20:대휴:True:,23:오전 반차:False:09:00,24:오후 반차:False:14:00,25:반차:False:09:00') $calText
    $restEntries = @((& $leaveDay 'r1' '2026-11-13' 'comp'), (& $leaveDay 'r2' '2026-11-23' 'half-am'))
    Assert-WtTest '4단계 쉬는 날: 토요일 · 휴무일 · 하루 종일 휴가는 쉬는 날, 반차 날과 평일은 아님' (
        (Test-WtAttRestDay (& $d '2026-11-21') $restEntries) -and (Test-WtAttRestDay (& $d '2026-11-20') $restEntries) -and (Test-WtAttRestDay (& $d '2026-11-13') $restEntries) -and
        -not (Test-WtAttRestDay (& $d '2026-11-23') $restEntries) -and -not (Test-WtAttRestDay (& $d '2026-11-24') $restEntries))
    $grantReport = Get-WtAttendanceReport (& $d '2026-11-01') @($grants[0]) $noOff
    Assert-WtTest '4단계 월 보고: 대휴 발생 줄(종류 · 일수 · 산정 「발생」)' (($grantReport.Text -split "`r`n")[1] -ceq "대휴 발생`t2026-11-01`t`t`t`t`t2`t발생`t`t`t`t`t") ($grantReport.Text -split "`r`n")[1]

    if (Test-WtTestWpf) {
        $test = New-WtTestData 'attendance-view'; $tests.Add($test)
        Copy-WtTestFixture 'v2-travel.json'; Copy-WtTestHolidays
        $module = Get-Module Attendance
        & $module { $script:month = [datetime]::new(2026,11,1) }
        $view = New-WtTestView 'attendance'
        $view.Measure([Windows.Size]::new(1080,616)); $view.Arrange([Windows.Rect]::new(0,0,1080,616)); $view.UpdateLayout()
        & $module { Update-WtAttendanceView; $script:testFirst = $script:table.ItemsSource; Update-WtAttendanceView }
        $view.UpdateLayout()
        # 열은 시각 트리 밖이라 DynamicResource로 준 스타일이 조용히 안 먹는다
        $columns = & $module { $c = $script:table.Columns; @{ Text = $null -ne $c[0].ElementStyle; Right = [string](@($c[6].ElementStyle.Setters; $c[6].ElementStyle.BasedOn.Setters) | Where-Object { $_.Property.Name -eq 'TextAlignment' } | Select-Object -First 1).Value; Head = [string](@($c[6].HeaderStyle.Setters) | Where-Object { $_.Property.Name -eq 'HorizontalContentAlignment' } | Select-Object -First 1).Value } }
        Assert-WtTest '근태 표: 열 스타일이 들어가고 이동 · 시간은 머리까지 오른쪽 맞춤' ($columns.Text -and $columns.Right -ceq 'Right' -and $columns.Head -ceq 'Right') "$($columns.Text)/$($columns.Right)/$($columns.Head)"
        Assert-WtTest '근태 화면: 같은 월과 데이터는 표 재사용' (& $module { [object]::ReferenceEquals($script:testFirst, $script:table.ItemsSource) })
        Assert-WtTest '근태 표: 날짜순 8열·U14 폭·행 32·— 장소' (& $module {
            ($script:table.Columns | ForEach-Object Header) -join ',' -ceq '날짜,종류,시작,끝,장소,이동,시간,메모' -and
            ($script:table.Columns | Select-Object -First 7 | ForEach-Object { $_.Width.Value }) -join ',' -ceq '112,88,64,64,104,56,64' -and
            $script:table.RowHeight -eq 32 -and @($script:table.ItemsSource | Where-Object { $_.Entry.Id -ceq 'weekend-unknown' -and $_.Place -ceq '—' }).Count -eq 1
        })
        Assert-WtTest '근태 요약: 장소 없음·퇴근 기록 없음 표시, 기존 홈 카드 등록 없음' ((Get-WtTestTexts $view) -contains '장소 없음' -and (Get-WtTestTexts $view) -contains '퇴근 기록 없음' -and -not (Get-WtAddon -Id attendance).HomeCard)
        & $module { $entry = @($script:data.Entries | Where-Object Id -ceq 'weekend-unknown')[0]; Show-WtAttForm $entry; $script:form.Fields.note.Text = '메모만 변경'; Save-WtAttForm }
        $unknown = @((Get-WtAttendanceData).Items | Where-Object id -ceq 'weekend-unknown')[0]
        Assert-WtTest '편집: 메모만 고치면 how=null·기존 이동 보존' ($null -eq $unknown.overtime.how -and $unknown.travel.out -eq 20 -and $unknown.travel.back -eq 5)
        & $module { $entry = @($script:data.Entries | Where-Object Id -ceq 'weekend-unknown')[0]; Show-WtAttForm $entry; $script:form.Fields.place.SelectedItem = '원격'; Save-WtAttForm }
        $changed = Get-WtAttendanceSummary $november (Get-WtAttendanceData).Entries $travelOff
        Assert-WtTest '편집: 장소 선택은 해당 기록만 원격으로 재분류 (Unknown 0 · Remote 510)' ($changed.OvertimeUnknown -eq 0 -and $changed.OvertimeRemote -eq 510)
        Assert-WtTest '요약: 장소 없음 0이면 숨김' ((Get-WtTestTexts $view) -notcontains '장소 없음')
        Assert-WtTest '표: 취소 후 같은 선택 행을 다시 클릭해도 편집 폼을 연다' (& $module {
            $script:table.SelectedItem = $script:table.ItemsSource[0]; Show-WtAttSummary
            $script:view.Root.UpdateLayout()
            $row = $script:table.ItemContainerGenerator.ContainerFromIndex(0)
            $mouse = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left)
            $mouse.RoutedEvent = [Windows.Input.Mouse]::PreviewMouseUpEvent
            $row.RaiseEvent($mouse)
            $script:form -and $script:form.Entry.Id -ceq $script:table.ItemsSource[0].Entry.Id
        })
        Assert-WtTest '직접 입력: 선택 달의 1일과 빈 시작·끝·이동·메모로 연다' (& $module {
            Show-WtAttForm
            # 이번 달을 보고 있으면 오늘, 다른 달이면 그 달 1일이다. 검사를 돌리는 날짜와 상관없게 앱 규칙대로 기대값을 계산한다
            $today = [datetime]::Today
            $expected = if ($script:month.Year -eq $today.Year -and $script:month.Month -eq $today.Month) { $today } else { $script:month }
            $script:form.Fields.date.Text -ceq $expected.ToString('yyyy-MM-dd') -and $script:form.Fields.start.Text -ceq '' -and $script:form.Fields.end.Text -ceq '' -and
                $script:form.Fields.out.Text -ceq '' -and $script:form.Fields.back.Text -ceq '' -and $script:form.Fields.note.Text -ceq ''
        })
        $beforeBad = [IO.File]::ReadAllText((Get-WtStorePath 'attendance'))
        & $module { Show-WtAttForm; $script:form.Fields.date.Text = '2026-11-12'; $script:form.Fields.start.Text = '18:00'; $script:form.Fields.end.Text = '09:00'; Save-WtAttForm }
        Assert-WtTest '폼: 이른 끝은 해당 칸 아래 오류·저장 안 함' ((Get-WtTestTexts $view) -contains '끝이 시작보다 이릅니다.' -and (& $module { [Windows.Controls.Validation]::GetHasError($script:form.Fields.end) }) -and [IO.File]::ReadAllText((Get-WtStorePath 'attendance')) -ceq $beforeBad)
        & $module { $script:form.Fields.next.IsChecked = $true; Save-WtAttForm }
        Assert-WtTest '폼: 다음 날 체크로 밤샘 직접 입력 저장' (@((Get-WtAttendanceData).Entries | Where-Object { $_.StartDate -eq [datetime]::new(2026,11,12) -and $_.Minutes -eq 900 }).Count -eq 1)
        # 직접 입력(+) 폼은 「새 기록」이고 앞에 고른 줄의 선택을 푼다. 고치는 폼은 「기록 편집」이고 [삭제]는 다른 탭과 같은 Btn.Danger(11-22 실사용 보고 23 · 19)
        $formLook = & $module {
            Show-WtAttSummary
            $script:table.SelectedItem = @($script:table.ItemsSource | Where-Object { $_.Entry.State -ceq 'ok' })[0]
            $r = @{ EditTitle = $script:side.Title.Text; EditSelected = $null -ne $script:table.SelectedItem; Delete = $script:detail.Content.Children[0].Children[0] }
            $r.Danger = $r.Delete.Style -eq (Get-WtStyleDictionary)['Btn.Danger']; $r.DeleteText = [string]$r.Delete.Content
            $script:view.new.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
            $r.NewTitle = $script:side.Title.Text; $r.NewSelected = $script:table.SelectedItem; $r.IsNew = $script:form -and -not $script:form.Entry
            $r
        }
        Assert-WtTest '근태 폼: 고칠 때는 「기록 편집」 · [삭제] Btn.Danger, 직접 입력(+)은 「새 기록」이고 표 선택을 푼다' (
            $formLook.EditTitle -ceq '기록 편집' -and $formLook.EditSelected -and $formLook.Danger -and $formLook.DeleteText -ceq '삭제' -and
            $formLook.NewTitle -ceq '새 기록' -and $null -eq $formLook.NewSelected -and $formLook.IsNew) "편집 $($formLook.EditTitle) 위험 $($formLook.Danger) / 새 $($formLook.NewTitle) 선택 $($null -ne $formLook.NewSelected)"
        # 이동 칸은 옆 시간 칸 · 사이드바 합계와 같은 h:mm (가는 길 20 + 오는 길 5 = 0:25)
        $travel = & $module { @($script:table.ItemsSource | Where-Object { $_.Travel } | ForEach-Object { "$($_.Entry.Id)=$($_.Travel)" }) }
        Assert-WtTest '근태 표: 이동 칸은 h:mm (사이드바 「이동」과 같은 표기)' (
            $travel.Count -gt 0 -and -not @($travel | Where-Object { $_ -notmatch '=\d+:\d\d$' }).Count -and $travel -contains 'weekend-unknown=0:25') ($travel -join ' · ')
        & $module { $script:month = $script:month.AddMonths(-1); $script:form = $null; Update-WtAttendanceView }
        Assert-WtTest '근태 화면: 달 이동 후 이전 달 자료·0인 미퇴근 줄 숨김' ((Get-WtTestTexts $view) -notcontains '퇴근 기록 없음' -and (& $module { $script:table.ItemsSource.Count -eq 1 }))
        [IO.File]::WriteAllText((Get-WtStorePath 'attendance'), '{ "schema": 3, "items": [] }', [Text.UTF8Encoding]::new($false))
        & $module { $script:viewKey = $null; Update-WtAttendanceView }
        Assert-WtTest '못 읽는 파일: 쓰기 버튼 비활성·이유 툴팁, 빈 화면 유지' (& $module { -not $script:view.new.IsEnabled -and $script:table.ToolTip -like '*더 새 버전*' })
    }

    # ---- 숫자 열 머리글: 숨김 호스트(WindowStyle=0, 창을 띄우지 않음)에 놓고 머리 글자 끝과 값 글자 끝을 실제 배치로 잰다 ----
    # 스타일 값(HorizontalContentAlignment)이 아니라 글자 자리(TextPointer)를 표 기준 x로 옮겨 비교한다
    if (Test-WtTestWpf) {
        $test = New-WtTestData 'attendance-layout'; $tests.Add($test)
        Copy-WtTestFixture 'v2-travel.json'; Copy-WtTestHolidays
        function Find-WtTestVisual($Node, [type]$Type) {
            if ($Node -is $Type) { $Node }
            for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Node); $i++) { Find-WtTestVisual ([Windows.Media.VisualTreeHelper]::GetChild($Node, $i)) $Type }
        }
        # 글자 끝(-Start면 시작) x. 값 칸 TextBlock은 칸 폭만큼 늘어나 있어 상자 끝은 맞춤과 상관없다
        function Get-WtTestTextX($Text, $Table, [switch]$Start) {
            $at = if ($Start) { $Text.ContentStart.GetCharacterRect('Forward') } else { $Text.ContentEnd.GetCharacterRect('Backward') }
            $Text.TransformToAncestor($Table).Transform([Windows.Point]::new($at.X, 0)).X
        }
        function Get-WtTestNumberLayout($Table) {
            $heads = @{}
            foreach ($h in @(Find-WtTestVisual $Table ([Windows.Controls.Primitives.DataGridColumnHeader]) | Where-Object Column)) { $heads[[string]$h.Content] = Get-WtVisualChild $h ([Windows.Controls.TextBlock]) }
            $cells = @(foreach ($row in @(Find-WtTestVisual $Table ([Windows.Controls.DataGridRow]))) {
                $c = @{}; foreach ($cell in @(Find-WtTestVisual $row ([Windows.Controls.DataGridCell]))) { $c[[string]$cell.Column.Header] = Get-WtVisualChild $cell ([Windows.Controls.TextBlock]) }; $c
            })
            $r = @{ Laid = $heads.Count -eq 8 -and $cells.Count -gt 0; Detail = [Collections.Generic.List[string]]::new() }
            $r.Ok = $r.Laid
            foreach ($name in '이동', '시간') {
                $head = Get-WtTestTextX $heads[$name] $Table
                $ends = @(foreach ($c in $cells) { if ($c[$name].Text) { Get-WtTestTextX $c[$name] $Table } })
                $r.Ok = $r.Ok -and $ends.Count -gt 0 -and -not @($ends | Where-Object { [Math]::Abs($_ - $head) -gt 1 }).Count
                $r.Detail.Add("$name 머리 끝 $head · 값 끝 $(@($ends | Sort-Object -Unique) -join ',')")
            }
            # 메모: 시간 값 끝에서 12 띄워 시작하고, 머리 글자 시작이 값 글자 시작과 같다
            $gaps = @(foreach ($c in $cells) { if ($c['시간'].Text -and $c['메모'].Text) { (Get-WtTestTextX $c['메모'] $Table -Start) - (Get-WtTestTextX $c['시간'] $Table) } })
            $noteHead = Get-WtTestTextX $heads['메모'] $Table -Start
            $noteStarts = @(foreach ($c in $cells) { if ($c['메모'].Text) { Get-WtTestTextX $c['메모'] $Table -Start } })
            $r.Ok = $r.Ok -and $gaps.Count -gt 0 -and -not @($gaps | Where-Object { [Math]::Abs($_ - 12) -gt 1 }).Count -and -not @($noteStarts | Where-Object { [Math]::Abs($_ - $noteHead) -gt 1 }).Count
            $r.Detail.Add("메모 사이 $(@($gaps | Sort-Object -Unique) -join ',') · 메모 머리 시작 $noteHead · 값 시작 $(@($noteStarts | Sort-Object -Unique) -join ',')")
            $r
        }
        $module = Get-Module Attendance
        & $module { $script:month = [datetime]::new(2026,11,1); $script:form = $null; $script:viewKey = $null }
        $view = New-WtTestView 'attendance'
        $layoutParams = [Windows.Interop.HwndSourceParameters]::new('Attendance layout test')
        $layoutParams.WindowStyle = 0; $layoutParams.Width = 1080; $layoutParams.Height = 616
        $layoutHost = [Windows.Interop.HwndSource]::new($layoutParams)
        try {
            $layoutHost.RootVisual = $view
            $place = {
                for ($pass = 0; $pass -lt 2; $pass++) {
                    $view.Measure([Windows.Size]::new(1080,616)); $view.Arrange([Windows.Rect]::new(0,0,1080,616)); $view.UpdateLayout()
                    [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
                }
            }
            & $place; & $module { Update-WtAttendanceView }; & $place
            $table = & $module { $script:table }
            $numbers = Get-WtTestNumberLayout $table
            Assert-WtTest '근태 숫자 열 숨김 배치: 이동 · 시간 머리 글자 끝 = 값 글자 끝(±1), 메모는 시간 값 끝에서 12 · 머리 시작 = 값 시작' $numbers.Ok ($numbers.Detail -join ' / ')
            # 고장 대조군: 숫자 열 머리를 왼쪽 맞춤(Task.Header)으로 돌리면 같은 검사가 어긋남을 잡아야 한다
            foreach ($i in 5, 6) { $table.Columns[$i].HeaderStyle = (Get-WtStyleDictionary)['Task.Header'] }
            & $place
            $control = Get-WtTestNumberLayout $table
            Assert-WtTest '근태 숫자 열 고장 대조군: 왼쪽 맞춤 머리면 배치 검사=False' ($control.Laid -and -not $control.Ok) ($control.Detail -join ' / ')
            Write-Host "대조군 왼쪽 맞춤 머리: $($control.Detail -join ' / ')"
            # 줄을 눌러 칸에 키보드 포커스가 가도 칸에 굵은 테두리를 그리지 않는다(줄 선택만, 11-22 실사용 보고 23). 키보드로 옮긴 포커스는 칸 안쪽 표시(Focus.Inside)
            $table.SelectedIndex = 0; & $place
            $cell = @(Find-WtTestVisual $table ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq '시간' })[0]
            [void]$cell.Focus(); & $place
            $cellBorder = Get-WtVisualChild $cell ([Windows.Controls.Border])
            Assert-WtTest '근태 표 숨김 배치: 줄을 눌러 칸에 포커스가 가도 칸 테두리 0(줄 선택만) · 키보드 포커스 표시는 Focus.Inside' (
                $cell.IsKeyboardFocusWithin -and $cell.BorderThickness -eq [Windows.Thickness]::new(0) -and $cellBorder.BorderThickness -eq [Windows.Thickness]::new(0) -and
                $cell.FocusVisualStyle -eq (Get-WtStyleDictionary)['Focus.Inside']) "포커스 $($cell.IsKeyboardFocusWithin) · 칸 테두리 $($cell.BorderThickness) / $($cellBorder.BorderThickness)"
            # 말풍선: 문제 없는 줄 · 표는 $null(빈 글이면 빈 상자가 뜬다), 칸은 글이 말줄임됐을 때만 연다. 열림을 막아도 ToolTip 값은 그대로다
            $openTip = { param($text) $tipEvent = [Activator]::CreateInstance([Windows.Controls.ToolTipEventArgs], [Reflection.BindingFlags]'NonPublic,Instance', $null, [object[]]@($true), $null); $text.RaiseEvent($tipEvent); -not $tipEvent.Handled }
            $rowsNow = @($table.ItemsSource); $fineRow = @($rowsNow | Where-Object { $null -eq $_.Problem })[0]
            $fineContainer = $table.ItemContainerGenerator.ContainerFromItem($fineRow)
            $shortText = @(Find-WtTestVisual $fineContainer ([Windows.Controls.TextBlock]) | Where-Object { $_.Text -ceq $fineRow.Date })[0]
            $noteText = @(Find-WtTestVisual $fineContainer ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq '메모' } | ForEach-Object { Get-WtVisualChild $_ ([Windows.Controls.TextBlock]) })[0]
            $tipShort = & $openTip $shortText; $noteBinding = $noteText.GetBindingExpression([Windows.Controls.TextBlock]::TextProperty).ParentBinding
            $noteText.Text = '긴 메모 ' * 60; & $place; $tipLong = & $openTip $noteText; $tipValue = [string]$noteText.ToolTip
            $noteText.Text = "첫 줄`n둘째 줄"; & $place; $tipLines = & $openTip $noteText
            [void]$noteText.SetBinding([Windows.Controls.TextBlock]::TextProperty, $noteBinding); & $place
            Assert-WtTest '근태 말풍선: 문제 없는 줄과 표는 $null, 다 보이는 칸은 열지 않고 말줄임된 메모 · 여러 줄 메모만 연다' (
                -not @($rowsNow | Where-Object { $_.Problem -is [string] -and $_.Problem -ceq '' }).Count -and $null -eq $fineRow.Problem -and $null -eq $fineContainer.ToolTip -and $null -eq $table.ToolTip -and
                -not $tipShort -and $tipLong -and $tipLines -and $tipValue.StartsWith('긴 메모')) "줄=$($null -eq $fineRow.Problem) 표=$($null -eq $table.ToolTip) 짧은 칸=$tipShort 긴 칸=$tipLong 여러 줄=$tipLines"
            # 종류 칸: 휴가 · 업무외만 배지(연한 바탕 + 종류 글자색 · F.Caption), 근무 · 출장은 보통 글자. 글 시작 x는 줄마다 같다
            $kinds = @(foreach ($row in $rowsNow) {
                    $kindCell = @(Find-WtTestVisual $table.ItemContainerGenerator.ContainerFromItem($row) ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq '종류' })[0]
                    $badge = @(Find-WtTestVisual $kindCell ([Windows.Controls.Border]) | Where-Object { $_.Child -is [Windows.Controls.TextBlock] })[0]
                    [pscustomobject]@{ Group = $row.KindGroup; Kind = $row.Entry.Kind; Text = $badge.Child.Text; Name = [Windows.Automation.AutomationProperties]::GetName($kindCell); Size = $badge.Child.FontSize
                        Fore = $badge.Child.Foreground.Color; Back = $badge.Background.Color; Height = $badge.ActualHeight; X = [Math]::Round($badge.Child.TransformToAncestor($table).Transform([Windows.Point]::new(0, 0)).X, 1) }
                })
            $brush = { param($key) $view.FindResource("B.$key").Color }
            $wrongKinds = @($kinds | Where-Object {
                    $want = if ($_.Kind -cin 'leave', 'leave-grant') { @('leave', 'Cal.Leave.Text', 'Cal.Leave.Bg') } elseif ($_.Kind -ceq 'overtime') { @('overtime', 'Cal.Overtime.Text', 'Cal.Overtime.Bg') } else { $null }
                    -not ($_.Name -ceq $_.Text -and $(if ($want) { $_.Group -ceq $want[0] -and $_.Fore -eq (& $brush $want[1]) -and $_.Back -eq (& $brush $want[2]) -and $_.Size -eq 12 -and $_.Height -eq 20 }
                            else { $_.Group -ceq 'plain' -and $_.Fore -eq (& $brush 'Text.Primary') -and $_.Back.A -eq 0 -and $_.Size -eq 14 })) })
            Assert-WtTest '근태 종류 칸: 휴가 · 업무외만 배지(높이 20 · F.Caption · 종류 색), 나머지는 보통 글자, 글 시작이 같은 자리 · 복사하면 종류 글' (
                -not $wrongKinds.Count -and @($kinds | Where-Object Group -CEQ 'overtime').Count -and @($kinds.X | Sort-Object -Unique).Count -eq 1 -and $table.Columns[1].ClipboardContentBinding.Path.Path -ceq 'Kind') (($kinds | ForEach-Object { "$($_.Text):$($_.Group):$($_.X)" }) -join ' ')
            # 날짜 칸: 하루 「12-22 (화)」, 날짜로만 적은 여러 날(휴가 · 출장) 「12-02 ~ 12-05」, 자정을 넘긴 근무 · 업무외는 시작 날. 해는 머리줄에 있어 다른 해도 쓰지 않는다
            $dateTexts = & $module {
                foreach ($json in @(
                    '{"id":"d1","kind":"work","start":{"date":"2026-12-22","time":"09:00"},"end":{"date":"2026-12-22","time":"18:00"}}'
                    '{"id":"d2","kind":"leave","start":{"date":"2026-12-02","time":null},"end":{"date":"2026-12-05","time":null},"leave":{"type":"annual","days":null}}'
                    '{"id":"d3","kind":"trip","start":{"date":"2025-12-30","time":null},"end":{"date":"2026-01-02","time":null}}'
                    '{"id":"d4","kind":"overtime","start":{"date":"2026-12-21","time":"22:00"},"end":{"date":"2026-12-22","time":"02:00"},"overtime":{"how":"onsite","ref":""}}'
                    '{"id":"d5","kind":"leave","start":{"date":"2025-12-22","time":null},"end":null,"leave":{"type":"annual","days":null}}')) {
                    $entry = ConvertFrom-WtAttendanceItem ($json | ConvertFrom-Json -DateKind String)
                    (New-WtAttTableRow $entry ([datetime]::new($entry.StartDate.Year, $entry.StartDate.Month, 1)) $null).Date
                }
            }
            Assert-WtTest '근태 날짜 칸: 하루 · 여러 날 · 밤 넘김 · 다른 해' (($dateTexts -join '|') -ceq '12-22 (화)|12-02 ~ 12-05|12-30 ~ 01-02|12-21 (월)|12-22 (월)') ($dateTexts -join '|')
            # 가장 긴 날짜 글이 보통 · 크게 어느 쪽에서도 날짜 열(칸 좌우 여백 12씩)에 다 들어간다
            $dateFit = @(foreach ($scale in 'm', 'l') {
                    $fontWas = Get-WtSetting 'ui.fontScale'
                    try {
                        Set-WtSetting 'ui.fontScale' $scale; & $place; & $module { $script:viewKey = $null; Update-WtAttendanceView }; & $place
                        $dateText = @(Find-WtTestVisual $table ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq '날짜' } | ForEach-Object { Get-WtVisualChild $_ ([Windows.Controls.TextBlock]) })[0]
                        $probe = [Windows.Controls.TextBlock]::new(); $probe.Text = '12-02 ~ 12-05'; $probe.FontFamily = $dateText.FontFamily; $probe.FontSize = $dateText.FontSize
                        $probe.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
                        [pscustomobject]@{ Need = $probe.DesiredSize.Width; Room = $table.Columns[0].ActualWidth - 24 }
                    } finally { Set-WtSetting 'ui.fontScale' $fontWas; & $place; & $module { $script:viewKey = $null; Update-WtAttendanceView }; & $place }
                })
            Assert-WtTest '근태 날짜 열: 「12-02 ~ 12-05」가 보통 · 크게에서 잘리지 않는다' ($dateFit.Count -eq 2 -and -not @($dateFit | Where-Object { $_.Need -gt $_.Room }).Count) (($dateFit | ForEach-Object { "$($_.Need) / $($_.Room)" }) -join ', ')
            # 글자 「크게」(1.12)면 고정 폭 열도 같은 비율로 넓어져 「오전 반차」가 잘리지 않는다(디자인 5절, 11-22 실사용 보고 14)
            $fontBefore = Get-WtSetting 'ui.fontScale'
            try {
                Set-WtSetting 'ui.fontScale' 'l'; & $place; & $module { $script:viewKey = $null; Update-WtAttendanceView }; & $place
                $kindText = @(Find-WtTestVisual $table ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq '종류' } |
                        ForEach-Object { Get-WtVisualChild $_ ([Windows.Controls.TextBlock]) } | Where-Object { $_.Text -ceq '오전 반차' })[0]
                $large = @{ Widths = @($table.Columns | Select-Object -First 7 | ForEach-Object { $_.Width.Value }) -join ','; Need = [double]::PositiveInfinity; Shown = 0; Size = 0 }
                if ($kindText) {
                    $probe = [Windows.Controls.TextBlock]::new(); $probe.Text = '오전 반차'
                    $probe.FontFamily = $kindText.FontFamily; $probe.FontSize = $kindText.FontSize; $probe.FontWeight = $kindText.FontWeight
                    $probe.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
                    $large.Need = $probe.DesiredSize.Width; $large.Shown = $kindText.ActualWidth; $large.Size = $kindText.FontSize
                }
            } finally { Set-WtSetting 'ui.fontScale' $fontBefore; & $place }
            $normal = @($table.Columns | Select-Object -First 7 | ForEach-Object { $_.Width.Value }) -join ','
            Assert-WtTest '근태 표 숨김 배치: 글자 크게면 고정 폭 열이 1.12배(종류 99)라 「오전 반차」가 잘리지 않고, 보통으로 돌리면 원래 폭' (
                $large.Size -eq 13.4 -and $large.Widths -ceq '125,99,72,72,116,63,72' -and $large.Shown -ge $large.Need - 0.5 -and $normal -ceq '112,88,64,64,104,56,64') "크게 $($large.Widths) · 글자 $($large.Need) / 보임 $($large.Shown) · 보통 $normal"
        } finally { $layoutHost.RootVisual = $null; $layoutHost.Dispose() }
    }

    # ---- 4단계 화면: 휴가 종류 · 반차 시각 · 대휴 발생 폼, 표 · 사이드바 대휴, 다른 탭 날짜 메뉴 · 근태 열기 ----
    if (Test-WtTestWpf) {
        $test = New-WtTestData 'attendance-p4-view'; $tests.Add($test)
        Copy-WtTestHolidays
        $module = Get-Module Attendance
        & $module { $script:month = [datetime]::new(2026,11,1); $script:form = $null; $script:viewKey = $null }
        $view = New-WtTestView 'attendance'
        $view.Measure([Windows.Size]::new(1080,616)); $view.Arrange([Windows.Rect]::new(0,0,1080,616)); $view.UpdateLayout()
        & $module { $script:viewKey = $null; Update-WtAttendanceView }
        & $module {
            Show-WtAttForm; $f = $script:form.Fields
            $f.date.Text = '2026-11-23'; $f.kind.SelectedItem = '휴가'; $f.leaveType.SelectedItem = '오전 반차'
            $script:testHalf = @($f.start.Text, $f.end.Text, $script:form.Rows.end.Children[0].Text, [string]$script:form.Rows.start.Visibility, [string]$script:form.Rows.next.Visibility) -join '|'
            Save-WtAttForm
        }
        $half = @((Get-WtAttendanceData).Items | Where-Object { $_.kind -ceq 'leave' -and $_.leave.type -ceq 'half-am' })
        Assert-WtTest '4단계 폼: 오전 반차를 고르면 그날 규칙 09:00 ~ 14:00으로 채우고(다음 날 숨김), 같은 시각이면 시각 없이 저장' (
            (& $module { $script:testHalf }) -ceq '09:00|14:00|끝|Visible|Collapsed' -and $half.Count -eq 1 -and $null -eq $half[0].start.time -and $null -eq $half[0].end) (& $module { $script:testHalf })
        & $module {
            Show-WtAttForm; $f = $script:form.Fields
            $f.date.Text = '2026-11-24'; $f.kind.SelectedItem = '휴가'; $f.leaveType.SelectedItem = '오후 반차'; $f.start.Text = '15:00'
            Save-WtAttForm
        }
        $pm = @((Get-WtAttendanceData).Items | Where-Object { $_.kind -ceq 'leave' -and $_.leave.type -ceq 'half-pm' })
        Assert-WtTest '4단계 폼: 그날만 다른 반차(15:00 ~ 18:00)는 시각을 기록에 남긴다' ($pm.Count -eq 1 -and $pm[0].start.time -ceq '15:00' -and $pm[0].end.time -ceq '18:00' -and $pm[0].end.date -ceq '2026-11-24')
        & $module {
            Show-WtAttForm; $f = $script:form.Fields
            $f.kind.SelectedItem = '휴가'; $f.leaveType.SelectedItem = '연차'
            $script:testAnnual = @([string]$script:form.Rows.start.Visibility, $script:form.Rows.end.Children[0].Text, [string]$script:form.Rows.leaveType.Visibility) -join '|'
            $f.kind.SelectedItem = '대휴 발생'
            $script:testGrantRows = @([string]$script:form.Rows.days.Visibility, [string]$script:form.Rows.end.Visibility, [string]$script:form.Rows.leaveType.Visibility) -join '|'
            $f.date.Text = '2026-11-01'; $f.days.Text = '0.3'; Save-WtAttForm
            $script:testGrantError = [string]$script:form.Errors.days.Text
            $f.days.Text = '1.5'; $f.note.Text = '주말 출동'; Save-WtAttForm
        }
        $grantItems = @((Get-WtAttendanceData).Items | Where-Object { $_.kind -ceq 'leave-grant' })
        Assert-WtTest '4단계 폼: 연차는 끝 날짜만, 대휴 발생은 일수만 보이고 0.5일 단위가 아니면 오류 · 1.5일은 저장' (
            (& $module { $script:testAnnual }) -ceq 'Collapsed|끝 날짜|Visible' -and (& $module { $script:testGrantRows }) -ceq 'Visible|Collapsed|Collapsed' -and
            (& $module { $script:testGrantError }) -ceq '일수는 0.5일 단위로 적으세요.' -and $grantItems.Count -eq 1 -and $grantItems[0].leave.type -ceq 'comp' -and
            $grantItems[0].leave.days -eq 1.5 -and $null -eq $grantItems[0].start.time -and $grantItems[0].note -ceq '주말 출동') "$(& $module { $script:testAnnual }) / $(& $module { $script:testGrantRows }) / $(& $module { $script:testGrantError })"
        & $module { $script:viewKey = $null; $script:form = $null; Update-WtAttendanceView }
        $rows = & $module { @($script:table.ItemsSource | ForEach-Object { "$($_.Kind)|$($_.Start)|$($_.End)|$($_.Duration)" }) -join ',' }
        Assert-WtTest '4단계 표: 종류 칸에 휴가 종류 · 대휴 발생, 반차는 휴가 구간, 시간 칸은 일수' ($rows -ceq '대휴 발생|||+1.5일,오전 반차|09:00|14:00|0.5일,오후 반차|15:00|18:00|0.5일') $rows
        $p4Texts = Get-WtTestTexts $view
        Assert-WtTest '4단계 사이드바: 대휴 남음 · 발생 · 사용' ($p4Texts -contains '대휴 남음' -and $p4Texts -contains '발생' -and $p4Texts -contains '사용' -and $p4Texts -contains '1.5일')
        $menu = & (Get-WtAddon -Id attendance).DateMenu ([datetime]::new(2026,11,26))
        $menuText = "$($menu.Header):" + (@($menu.Items | ForEach-Object { if ($_ -is [string]) { $_ } else { $_.Header } }) -join ',')
        Assert-WtTest '4단계 날짜 메뉴: 휴가 없는 날은 「휴가 넣기 ›」 연차 · 오전 반차 · 오후 반차 · 대휴 · 여러 날' ($menuText -ceq '휴가 넣기:연차,오전 반차,오후 반차,대휴,-,여러 날 · 다른 종류…') $menuText
        $quick = @($menu.Items | Where-Object { $_ -isnot [string] -and $_.Header -ceq '대휴' })[0]
        & $quick.Action $quick.Arg
        $again = & (Get-WtAddon -Id attendance).DateMenu ([datetime]::new(2026,11,26))
        $quickSaved = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'leave' -and $_.StartDate -eq [datetime]::new(2026,11,26) })
        Assert-WtTest '4단계 날짜 메뉴: 바로 넣은 대휴가 저장되고, 그날 메뉴는 「휴가 보기 · 대휴」' ($quickSaved.Count -eq 1 -and $quickSaved[0].LeaveType -ceq 'comp' -and $again.Header -ceq '휴가 보기 · 대휴' -and $again.Arg.Id -ceq $quickSaved[0].Id) $again.Header
        & $module { param($a) Open-WtAttArgs $a } @{ NewLeave = '2026-12-03' }
        $opened = & $module { "$($script:month.ToString('yyyy-MM'))|$($script:form.Fields.date.Text)|$($script:form.Fields.kind.SelectedItem)|$($script:form.Fields.leaveType.SelectedItem)" }
        & $module { param($a) Open-WtAttArgs $a } @{ Id = $quickSaved[0].Id }
        $openedId = & $module { "$($script:month.ToString('yyyy-MM'))|$($script:form.Entry.Id)" }
        Assert-WtTest '4단계 근태 열기: NewLeave는 그 달 · 그날 휴가 새 폼, Id는 그 기록 편집 폼' ($opened -ceq '2026-12|2026-12-03|휴가|연차' -and $openedId -ceq "2026-11|$($quickSaved[0].Id)") "$opened / $openedId"
        $dateItems = @(Get-WtDateMenuItems ([datetime]::new(2026,11,27)) -Exclude 'schedule' | Where-Object Page -CEQ 'attendance')
        Assert-WtTest '4단계 코어 날짜 메뉴: 근태가 등록한 항목이 다른 탭 메뉴에 나온다' ($dateItems.Count -eq 1 -and $dateItems[0].Item.Header -ceq '휴가 넣기' -and -not $dateItems[0].Error)
    }

    # ---- 11-22 실사용 보고(일관성): 근태 폼도 고친 채 떠나면 일정 폼과 같이 묻는다(core Read-WtSaveChoice · 셸 끝내기 등록 ConfirmExit) ----
    # 숨김 호스트(WindowStyle=0인 HwndSource, 창을 띄우지 않음)에 실제로 배치하고 단추는 누름 이벤트로 누른다. 묻는 창은 위의 가짜 답
    if (Test-WtTestWpf) {
        $test = New-WtTestData 'attendance-leave'; $tests.Add($test)
        Copy-WtTestFixture 'v2-travel.json'; Copy-WtTestHolidays
        $module = Get-Module Attendance
        & $module { $script:month = [datetime]::new(2026,11,1); $script:form = $null; $script:viewKey = $null }
        $view = New-WtTestView 'attendance'
        $leaveParams = [Windows.Interop.HwndSourceParameters]::new('Attendance leave test'); $leaveParams.WindowStyle = 0; $leaveParams.Width = 1224; $leaveParams.Height = 736
        $leaveHost = [Windows.Interop.HwndSource]::new($leaveParams)
        $placeAtt = { for ($pass = 0; $pass -lt 2; $pass++) { $view.Measure([Windows.Size]::new(1224,736)); $view.Arrange([Windows.Rect]::new(0,0,1224,736)); $view.UpdateLayout(); [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle) } }
        $pressAtt = { param($Element) $Element.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
        $answerAtt = { param([string]$Choice) & $module { param($c) $script:saveAsked.Clear(); $script:saveAnswers.Clear(); if ($c) { $script:saveAnswers.Enqueue($c) } } $Choice }
        $attState = { & $module { "$($null -ne $script:form)|$(if ($script:form) { $script:form.Fields.note.Text })|$($script:month.ToString('yyyy-MM'))|$($script:saveAsked.Count)" } }
        $toNovember = { & $module { $script:month = [datetime]::new(2026,11,1); $script:viewKey = $null; Update-WtAttendanceView } }
        $shell = Get-Module Shell
        try {
            $leaveHost.RootVisual = $view
            & $module { Update-WtAttendanceView }; & $placeAtt
            $rows = @(& $module { @($script:table.ItemsSource) })
            $first = $rows[0].Entry; $second = $rows[1].Entry
            # 표 줄을 고르면 그 기록 폼이 열린다(사용자가 줄을 누를 때와 같은 선택 변경 길)
            $openFirst = { & $module { param($id) $script:refreshing = $true; $script:table.SelectedItem = $null; $script:refreshing = $false; $script:table.SelectedItem = @($script:table.ItemsSource | Where-Object { $_.Entry.Id -ceq $id })[0] } $first.Id }
            $noteOf = { param($Id) [string]@((Get-WtAttendanceData).Entries | Where-Object Id -ceq $Id)[0].Note }
            $firstNote = & $noteOf $first.Id
            $prevButton = & $module { $script:view.Nav.Children[0] }
            $navRoute = Test-WtTestInputPath -View $view -Element $prevButton -Target $prevButton
            # 안 고친 폼은 달 이동에 묻지 않는다
            & $answerAtt ''; & $openFirst; & $pressAtt $prevButton
            $quiet = & $attState
            & $toNovember
            # 고친 폼: 달 이동 · 다른 행 · 직접 입력 · 업무외 시작 · 다른 탭에서 열기 → 각각 [취소]로 한 번만 묻고 폼 · 고친 글 · 달 · 표 선택 그대로, 찍지 않음
            & $answerAtt ''; & $openFirst; & $module { $script:form.Fields.note.Text = '근태 고침' }
            $overBefore = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'overtime' }).Count
            $paths = [ordered]@{
                '달 이동' = { & $pressAtt (& $module { $script:view.Nav.Children[0] }) }
                '다른 행' = { & $module { param($id) $script:table.SelectedItem = @($script:table.ItemsSource | Where-Object { $_.Entry.Id -ceq $id })[0] } $second.Id }
                '직접 입력' = { & $pressAtt (& $module { $script:view.new }) }
                '업무외 시작' = { & $pressAtt (& $module { $script:view.over }) }
                '다른 탭에서 열기' = { & $module { param($a) Open-WtAttArgs $a } @{ Id = $second.Id } }
            }
            $pathStates = @(foreach ($name in $paths.Keys) { & $answerAtt 'cancel'; & $paths[$name]; "$name=$(& $attState)|$(& $module { if ($script:table.SelectedItem) { $script:table.SelectedItem.Entry.Id } })" })
            $pathBad = @($pathStates | Where-Object { $_ -cnotlike "*=True|근태 고침|2026-11|1|$($first.Id)" })
            $overAfter = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'overtime' }).Count
            $asked = & $module { $script:saveAsked[0] }
            $askedWant = & $module { param($e) "「$(Format-WtDate $e.StartDate -Kind text) $(Get-WtAttKindName $e)」 기록에서 고친 내용이 저장되지 않았습니다." } $first
            # 떠나지 않는 길(사이드바 접기 · 펴기)은 묻지 않고 폼과 고친 글을 그대로 둔다
            & $answerAtt ''
            $sideRoot = & $module { $script:side.Root }
            & $pressAtt $sideRoot.FindName('Collapse'); & $placeAtt; & $pressAtt $sideRoot.FindName('Open'); & $placeAtt
            $stay = & $attState
            Assert-WtTest '근태 폼 떠날 때: 달 이동(좌표 경로) — 안 고치면 안 묻고, 고치면 달 이동 · 다른 행 · 직접 입력 · 업무외 시작 · 다른 탭에서 열기 모두 한 번만 묻고 [취소]면 폼 · 고친 글 · 달 · 표 선택 그대로 · 찍지 않음, 사이드바 접기는 묻지 않음' (
                $navRoute.Ok -and $quiet -ceq 'False||2026-10|0' -and -not $pathBad.Count -and $overAfter -eq $overBefore -and $asked -ceq $askedWant -and $stay -ceq 'True|근태 고침|2026-11|0') (
                "$($navRoute.Path) / $quiet / $($pathStates -join ' / ') / 업무외 $overBefore→$overAfter / $asked / $stay")
            # [저장 안 함]은 버리고 옮김, [저장]은 저장하고 옮김, [저장]이 틀리면 옮기지 않고 칸 오류(공통 표시), 폼의 [취소] 단추는 묻지 않고 닫음
            & $answerAtt 'discard'; & $pressAtt $prevButton
            $dropped = "$(& $attState)|$(& $noteOf $first.Id)"
            & $toNovember
            & $answerAtt ''; & $openFirst; & $module { $script:form.Fields.note.Text = '근태 저장' }
            & $answerAtt 'save'; & $pressAtt $prevButton
            Wait-WtTestWrites
            $saved = "$(& $attState)|$(& $noteOf $first.Id)"
            & $toNovember
            & $answerAtt ''; & $openFirst; & $module { $script:form.Fields.date.Text = '잘못된 날' }
            & $answerAtt 'save'; & $pressAtt $prevButton
            & $placeAtt
            $badBox = & $module { if ($script:form) { $script:form.Fields.date } }
            $badIcon = if ($badBox) { $badBox.Template.FindName('ErrorIcon', $badBox) }
            $bad = "$(& $attState)|$(& $module { if ($script:form) { $script:form.Errors.date.Text } })|$(if ($badBox) { [Windows.Controls.Validation]::GetHasError($badBox) })|$(if ($badIcon) { $badIcon.Visibility })"
            & $answerAtt ''
            $cancelButton = & $module { if ($script:form) { $script:detail.Content.Children[0].Children[1].Children[1] } }
            if ($cancelButton) { & $pressAtt $cancelButton }
            $closed = & $attState
            Assert-WtTest '근태 폼 떠날 때: [저장 안 함]은 버리고 옮기고, [저장]은 저장하고 옮기며, [저장]이 틀리면 옮기지 않고 칸 오류(빨간 선 · 아이콘), 폼의 [취소] 단추는 묻지 않고 닫는다' (
                $dropped -ceq "False||2026-10|1|$firstNote" -and $saved -ceq 'False||2026-10|1|근태 저장' -and
                $bad -ceq 'True|근태 저장|2026-11|1|날짜는 yyyy-MM-dd 형식으로 입력하세요.|True|Visible' -and $closed -ceq 'False||2026-11|0') "$dropped / $saved / $bad / $closed"
            # [저장]하고 옮기면 표를 새로 그린다: 다른 행은 앞 기록을 저장하고 고른 줄의 폼 · 선택, 다른 탭에서 같은 기록을 열면 저장한 뒤 값으로 연다
            & $answerAtt ''; & $openFirst; & $module { $script:form.Fields.note.Text = '행 옮길 때 저장' }
            & $answerAtt 'save'; & $module { param($id) $script:table.SelectedItem = @($script:table.ItemsSource | Where-Object { $_.Entry.Id -ceq $id })[0] } $second.Id
            Wait-WtTestWrites
            $rowSaved = "$(& $noteOf $first.Id)|$(& $module { "$($script:form.Entry.Id)|$(if ($script:table.SelectedItem) { $script:table.SelectedItem.Entry.Id })" })"
            & $module { $script:form.Fields.note.Text = '같은 기록 다시' }
            & $answerAtt 'save'; & $module { param($a) Open-WtAttArgs $a } @{ Id = $second.Id }
            Wait-WtTestWrites
            $sameSaved = "$(& $noteOf $second.Id)|$(& $module { "$($script:form.Entry.Id)|$($script:form.Fields.note.Text)|$(Test-WtAttFormDirty)" })"
            Assert-WtTest '근태 폼 떠날 때 [저장]: 다른 행은 앞 기록을 저장하고 고른 줄의 폼 · 선택, 다른 탭에서 같은 기록을 열면 저장한 뒤 값으로 연다' (
                $rowSaved -ceq "행 옮길 때 저장|$($second.Id)|$($second.Id)" -and $sameSaved -ceq "같은 기록 다시|$($second.Id)|같은 기록 다시|False") "$rowSaved / $sameSaved"
            # 앱 끝내기(셸 Stop-WtApp)도 같다: 고친 것이 없으면 묻지 않고, [취소]면 끝내지 않고 폼 그대로 · 뒤 단계 확인 창 없음, [저장 안 함]은 끝냄
            $global:wtExitTrace = [System.Collections.Generic.List[string]]::new()
            & $shell {
                $script:exitTestPending = (Get-Item function:Show-WtPendingChoice).ScriptBlock; $script:exitTestWriting = (Get-Item function:Show-WtWritingChoice).ScriptBlock
                function script:Show-WtPendingChoice { param($Purpose, $Title) $global:wtExitTrace.Add("셸:$Purpose"); 'cancel' }
                function script:Show-WtWritingChoice { param($Purpose, [switch]$NoCancel) $global:wtExitTrace.Add("셸쓰기:$Purpose"); $w = [Diagnostics.Stopwatch]::StartNew(); while ((Test-WtDataWriting) -and $w.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }; if (Test-WtDataWriting) { 'proceed' } else { 'done' } }
            }
            $exitRun = {
                $global:wtExitTrace.Clear()
                $allowed = & $shell { $script:exiting = $false; $script:frame = $null; Stop-WtApp }
                & $shell { $script:exiting = $false }
                "$allowed|$($global:wtExitTrace -join ',')"
            }
            try {
                & $answerAtt ''
                $exitClean = & $exitRun
                & $openFirst; & $module { $script:form.Fields.note.Text = '끝낼 때 고침' }; & $answerAtt 'cancel'
                $exitCancel = "$(& $exitRun)|$(& $attState)"
                & $answerAtt 'discard'
                $exitDrop = "$(& $exitRun)|$(& $noteOf $first.Id)"
            } finally {
                & $shell { Set-Item function:script:Show-WtPendingChoice $script:exitTestPending; Set-Item function:script:Show-WtWritingChoice $script:exitTestWriting; $script:exiting = $false }
                Remove-Variable wtExitTrace -Scope Global -ErrorAction SilentlyContinue
            }
            Assert-WtTest '근태 폼 끝내기: 고친 것이 없으면 묻지 않고 끝냄, [취소]면 끝내지 않고 폼 그대로 · 뒤 단계 확인 창 없음, [저장 안 함]은 버리고 끝냄' (
                $exitClean -ceq 'True|' -and $exitCancel -ceq 'False|탭|True|끝낼 때 고침|2026-11|1' -and $exitDrop -ceq 'True|탭|행 옮길 때 저장') "$exitClean / $exitCancel / $exitDrop"
        } finally { $leaveHost.RootVisual = $null; $leaveHost.Dispose(); & $module { $script:form = $null } }
    }

    # ---- 11-24 실사용 보고(근태, 그림 02 · 03 · live 246 · 247) ----
    # 5: 퇴근 없는 근무는 지난 날만 센다. 오늘 · 앞날은 아직 근무 중이라 세지 않는다(출근 직후 「퇴근 기록 없음 1일」)
    $test = New-WtTestData 'attendance-1124'; $tests.Add($test)
    Copy-WtTestHolidays
    $openWork = { param([string]$Id, [string]$Day) ConvertFrom-WtAttendanceItem ("{`"id`":`"$Id`",`"kind`":`"work`",`"start`":{`"date`":`"$Day`",`"time`":`"09:00`"},`"end`":null}" | ConvertFrom-Json -DateKind String) }
    $openDays = @((& $openWork 'o1' '2026-11-20'), (& $openWork 'o2' '2026-11-24'), (& $openWork 'o3' '2026-11-25'))
    $noLeaveSum = Get-WtAttendanceSummary (& $d '2026-11-01') $openDays ([Collections.Generic.HashSet[string]]::new()) -Today (& $d '2026-11-24')
    $noLeaveLater = Get-WtAttendanceSummary (& $d '2026-11-01') $openDays ([Collections.Generic.HashSet[string]]::new()) -Today (& $d '2026-12-01')
    Assert-WtTest '근태 요약(그림 03 ②): 퇴근 기록 없음은 지난 날만 센다(11/24 기준 11/20 하루, 오늘 · 앞날 뺌 · 다음 달이면 셋 다), 출근 수는 그대로' (
        $noLeaveSum.NoLeaveDays -eq 1 -and $noLeaveSum.WorkOpen -eq 3 -and $noLeaveLater.NoLeaveDays -eq 3) "$($noLeaveSum.NoLeaveDays) / $($noLeaveSum.WorkOpen) / $($noLeaveLater.NoLeaveDays)"
    # 화면: 숨김 호스트(WindowStyle=0인 HwndSource, 창을 띄우지 않음)에 1280 × 800 창의 내용 크기로 배치한다. 키는 입력 관리자에 넣는 실제 키 경로이고
    # 키보드 상태(Ctrl)만 core\Ui의 검사용 값으로 바꾼다. 메뉴 점 갱신은 근태 모듈 안 Update-WtNavBadges를 가로채 그때 등록한 배지 값을 남긴다
    if (Test-WtTestWpf) {
        $module = Get-Module Attendance
        $now = [datetime]::Today
        Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5, 6, 7); 'work.start' = '09:00'; 'work.end' = '18:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '' }
        $otherDay = if ($now.Day -gt 1) { $now.AddDays(-1) } else { $now.AddDays(1) }   # 같은 달 다른 날(표 둘째 줄)
        [void](Save-WtAttendanceItem (Open-WtAttendanceStore) @{ kind = 'work'; start = @{ date = ConvertTo-WtDateText $otherDay; time = '08:00' }; end = @{ date = ConvertTo-WtDateText $otherDay; time = '17:00' }; note = '다른 날' })
        & $module { param($m) $script:month = $m; $script:form = $null; $script:viewKey = $null } ([datetime]::new($now.Year, $now.Month, 1))
        $view = New-WtTestView 'attendance'
        $hostParams = [Windows.Interop.HwndSourceParameters]::new('Attendance 1124 test'); $hostParams.WindowStyle = 0; $hostParams.Width = 1224; $hostParams.Height = 736
        $hostAtt = [Windows.Interop.HwndSource]::new($hostParams)
        $placeNow = { for ($pass = 0; $pass -lt 2; $pass++) { $view.Measure([Windows.Size]::new(1224,736)); $view.Arrange([Windows.Rect]::new(0,0,1224,736)); $view.UpdateLayout(); [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle) } }
        $pressNow = { param($Element) $Element.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
        $sendKeyNow = { param([string]$Key) $a = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hostAtt, 0, [Windows.Input.Key]$Key); $a.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent; [void][Windows.Input.InputManager]::Current.ProcessInput($a) }
        $typeNow = {
            param([string]$Text)
            $target = [Windows.Input.Keyboard]::FocusedElement
            foreach ($ev in [Windows.Input.TextCompositionManager]::PreviewTextInputEvent, [Windows.Input.TextCompositionManager]::TextInputEvent) {
                $composition = [Windows.Input.TextComposition]::new([Windows.Input.InputManager]::Current, $target, $Text)
                $textArgs = [Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $composition); $textArgs.RoutedEvent = $ev
                $target.RaiseEvent($textArgs); if ($textArgs.Handled) { break }
            }
        }
        # 표 칸: 그 줄 · 그 열 칸의 글(TextBlock)과 칸. 마우스 누름은 표가 줄을 고르는 것과 같은 선택 변경 → 칸 글 자리에서 뗌(PreviewMouseUp)
        $cellOf = {
            param($Item, [string]$Header)
            $table = & $module { $script:table }
            $table.ScrollIntoView($Item); & $placeNow
            $rowBox = $table.ItemContainerGenerator.ContainerFromItem($Item)
            $cell = @(Find-WtTestVisual $rowBox ([Windows.Controls.DataGridCell]) | Where-Object { [string]$_.Column.Header -ceq $Header })[0]
            @{ Cell = $cell; Text = (Get-WtVisualChild $cell ([Windows.Controls.TextBlock])) }
        }
        $clickCell = {
            param($Item, [string]$Header)
            $at = & $cellOf $Item $Header
            $route = Test-WtTestInputPath -View $view -Element $at.Text -Target $at.Cell
            & $module { param($i) $script:table.SelectedItem = $i } $Item
            $up = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left); $up.RoutedEvent = [Windows.Input.Mouse]::PreviewMouseUpEvent
            $at.Text.RaiseEvent($up); & $placeNow
            $route
        }
        $rowFor = { param([datetime]$Day) @(& $module { @($script:table.ItemsSource) } | Where-Object { $_.Entry.StartDate -eq $Day.Date })[0] }
        $uiModule = Get-Module Ui
        & $uiModule { $script:realMods = (Get-Item function:Get-WtKeyModifiers).ScriptBlock; $script:testMods = [Windows.Input.ModifierKeys]::None; function script:Get-WtKeyModifiers { $script:testMods } }
        & $module {
            $script:badgeProbe = [System.Collections.Generic.List[string]]::new()
            function script:Update-WtNavBadges { $script:badgeProbe.Add([string](& (Get-WtAddon -Id attendance).Badge)) }
        }
        try {
            $hostAtt.RootVisual = $view
            & $module { Update-WtAttendanceView }; & $placeNow
            # 5 · 6(그림 03): [출근]을 누르면 사이드바에 「퇴근 기록 없음」이 없고, 메뉴 점(오늘 안 찍음)을 바로 다시 그려 꺼진다
            $dotBefore = [string](& (Get-WtAddon -Id attendance).Badge)
            & $pressNow (& $module { $script:view['work-start'] }); & $placeNow
            $probe = @(& $module { $script:badgeProbe })
            $clockState = "$($probe.Count -ge 1)|$(if ($probe.Count) { $probe[-1] })|$((Get-WtTestTexts $view) -contains '퇴근 기록 없음')"
            $restToday = Test-WtAttRestDay $now @()   # 시험 휴무일(고정 자료)에 돌리면 찍기 전에도 점이 없다
            Assert-WtTest '근태 출근(그림 03 ② ③): 출근 직후 「퇴근 기록 없음」이 없고, 메뉴 점을 바로 다시 그려(찍기 전 점 → 찍은 뒤 없음) 1분 타이머 · 마우스 올림을 기다리지 않는다' (
                $dotBefore -ceq $(if ($restToday) { '' } else { 'dot' }) -and $clockState -ceq 'True||False') "찍기 전 [$dotBefore] / $clockState"
            # 7(live 246 · 247): 표의 시작 칸(좌표 경로)을 마우스로 누르면 폼의 시작 칸으로 포커스 + 글 전체 선택이라 바로 친 0900이 들어가고,
            # 2 · 3: 0900은 09:00으로 바꿔 한 줄 칸 Enter로 저장한다
            $todayRow = & $rowFor $now
            $startRoute = & $clickCell $todayRow '시작'
            $startBox = & $module { $script:form.Fields.start }
            $cellFocus = "$($startBox.IsKeyboardFocused)|$($startBox.SelectionLength -eq $startBox.Text.Length -and $startBox.Text.Length -gt 0)"
            & $typeNow '0900'; $typedStart = $startBox.Text
            & $sendKeyNow Return; Wait-WtTestWrites
            $savedStart = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'work' -and $_.StartDate -eq $now })[0]
            $enterState = "$(& $module { $null -eq $script:form })|$($savedStart.Item.start.time)|$($probe.Count -lt @(& $module { $script:badgeProbe }).Count)"
            # 키보드로 표 줄을 옮기면(칸 포커스에서 ↓, 실제 키 경로) 폼은 열리지만 포커스는 표에 남는다
            $todayRow = & $rowFor $now; $otherRow = & $rowFor $otherDay
            $first = @(& $module { @($script:table.ItemsSource) })[0]
            $firstCell = (& $cellOf $first '날짜').Cell
            [void]$firstCell.Focus(); & $sendKeyNow Down; & $placeNow
            $keyState = & $module { "$($null -ne $script:form)|$($script:table.IsKeyboardFocusWithin)|$(if ($script:form) { $script:form.Fields.date.IsKeyboardFocused })" }
            # 근무의 장소 칸을 누르면 폼의 장소 고르기 칸으로 포커스가 가고, 그 종류에 없는 칸(근무의 이동)을 누르면 표에 남는다
            $placeRoute = & $clickCell $otherRow '장소'
            $placeFocusState = & $module { "$($script:form.Entry.Note)|$($script:form.Fields.place.IsKeyboardFocusWithin)" }
            $otherFirstCell = (& $cellOf $otherRow '날짜').Cell
            [void]$otherFirstCell.Focus(); & $placeNow
            $travelRoute = & $clickCell $otherRow '이동'
            $travelState = & $module { "$($script:form.Entry.Note)|$($script:table.IsKeyboardFocusWithin)" }
            Assert-WtTest '근태 표 칸 누름(live 246 · 247): 시작 칸(좌표 경로)을 누르면 폼 시작 칸에 포커스 + 전체 선택, 바로 친 0900 → Enter로 09:00 저장 · 메뉴 점 다시 그림, 키보드로 줄을 옮기면 표에 남고 근무 장소는 폼 장소로 · 없는 칸(근무 이동)은 표에 남음' (
                $startRoute.Ok -and $cellFocus -ceq 'True|True' -and $typedStart -ceq '0900' -and $enterState -ceq 'True|09:00|True' -and
                $keyState -ceq 'True|True|False' -and $placeRoute.Ok -and $placeFocusState -ceq '다른 날|True' -and
                $travelRoute.Ok -and $travelState -ceq '다른 날|True') "$($startRoute.Path) / $cellFocus / $typedStart / $enterState / $keyState / $placeFocusState / $($travelRoute.Path) / $travelState"
            # 2 · 4(그림 02): 못 읽는 시각은 사람 말 오류, 틀린 칸이 여럿이면 폼 순서의 첫 칸(시작)으로 포커스 + 전체 선택([저장] 단추로 눌러도).
            # 3: Ctrl+S는 고르기 칸에 포커스가 있어도, 메모(여러 줄) 칸의 Enter는 줄 바꿈이고 저장하지 않는다
            $todayRow = & $rowFor $now
            & $module { param($r) Show-WtAttForm $r.Entry } $todayRow; & $placeNow
            $form = & $module { $script:form }
            $form.Fields.start.Text = '9시'; $form.Fields.end.Text = '25:00'
            [void]$form.Save.Focus(); & $pressNow $form.Save
            $badState = "$($form.Errors.start.Text)|$($form.Errors.end.Text)|$($form.Fields.start.IsKeyboardFocused)|$($form.Fields.start.SelectedText)"
            $form.Fields.note.Text = '메모'; $form.Fields.note.CaretIndex = 2; [void]$form.Fields.note.Focus(); & $sendKeyNow Return
            $noteState = "$(& $module { $null -ne $script:form })|$($form.Fields.note.Text -match "`n")"
            $form.Fields.start.Text = '9'; $form.Fields.end.Text = '1830'
            & $uiModule { $script:testMods = [Windows.Input.ModifierKeys]::Control }
            [void]$form.Fields.kind.Focus(); & $sendKeyNow S
            & $uiModule { $script:testMods = [Windows.Input.ModifierKeys]::None }
            Wait-WtTestWrites
            $savedBoth = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'work' -and $_.StartDate -eq $now })[0]
            $ctrlState = "$(& $module { $null -eq $script:form })|$($savedBoth.Item.start.time)|$($savedBoth.Item.end.time)"
            Assert-WtTest '근태 폼(그림 02): 9시 · 25:00은 「시각은 09:00처럼 입력하세요.」 · 첫 틀린 칸(시작)에 포커스 + 전체 선택, 메모 칸 Enter는 줄 바꿈, Ctrl+S(종류 칸)로 9 · 1830을 09:00 · 18:30 저장' (
                $badState -ceq '시각은 09:00처럼 입력하세요.|시각은 09:00처럼 입력하세요.|True|9시' -and $noteState -ceq 'True|True' -and $ctrlState -ceq 'True|09:00|18:30') "$badState / $noteState / $ctrlState"
        } finally {
            $hostAtt.RootVisual = $null; $hostAtt.Dispose()
            & $uiModule { Set-Item function:script:Get-WtKeyModifiers $script:realMods }
            & $module { Remove-Item function:script:Update-WtNavBadges -ErrorAction Ignore; $script:form = $null }
        }
    }

    # ---- 근무지 설정 · 기본 근무지 · 원격 초과근무(att-3) · 출장 장소 ----
    $test = New-WtTestData 'attendance-workplace'; $tests.Add($test)
    Copy-WtTestHolidays
    $defaultPlaces = @(Get-WtAttendancePlaces)
    Assert-WtTest '근무지 기본값: 작업장 · 원격, 기본 근무지는 작업장' (
        ($defaultPlaces -join ',') -ceq '작업장,원격' -and (Get-WtAttendanceDefaultPlace) -ceq '작업장') ($defaultPlaces -join ',')
    Add-WtAttendancePlace '  본사  '
    Add-WtAttendancePlace '데이터센터'
    Assert-WtTest '근무지 추가: 앞뒤 공백 정리 후 순서대로 추가' ((@(Get-WtAttendancePlaces) -join ',') -ceq '작업장,원격,본사,데이터센터')
    $placeBad = @(foreach ($case in @(
        @('', '근무지 이름을 입력하세요.'),
        @('   ', '근무지 이름을 입력하세요.'),
        @('—', '사용할 수 없는 이름입니다.'),
        @(('가' * 31), '근무지 이름은 30자 이내로 입력하세요.'),
        @('본사', '이미 있는 근무지입니다.')
    )) {
        $msg = ''
        try { Add-WtAttendancePlace $case[0] } catch [System.ArgumentException] { $msg = $_.Exception.Message }
        if ($msg -cne $case[1]) { "$($case[0]) → [$msg]" }
    })
    Assert-WtTest '근무지 추가 거부: 빈 글 · — · 30자 초과 · 중복은 ArgumentException' (-not $placeBad.Count) ($placeBad -join ' | ')
    Set-WtAttendanceDefaultPlace '본사'
    $badDefault = ''
    try { Set-WtAttendanceDefaultPlace '없는 곳' } catch [System.ArgumentException] { $badDefault = $_.Exception.Message }
    Assert-WtTest '기본 근무지 설정: 등록된 근무지는 저장, 없는 근무지는 거부' (
        (Get-WtAttendanceDefaultPlace) -ceq '본사' -and $badDefault -ceq '등록된 근무지 중에서 고르세요.') $badDefault
    Remove-WtAttendancePlace '본사'
    Assert-WtTest '근무지 삭제: 기본 근무지를 지우면 첫 근무지로 자동 전환' (
        (@(Get-WtAttendancePlaces) -join ',') -ceq '작업장,원격,데이터센터' -and (Get-WtAttendanceDefaultPlace) -ceq '작업장')
    $missingRemove = ''
    try { Remove-WtAttendancePlace '없는 곳' } catch [System.ArgumentException] { $missingRemove = $_.Exception.Message }
    Remove-WtAttendancePlace '데이터센터'
    Remove-WtAttendancePlace '작업장'
    $lastRemove = ''
    try { Remove-WtAttendancePlace '원격' } catch [System.ArgumentException] { $lastRemove = $_.Exception.Message }
    Assert-WtTest '근무지 삭제 거부: 없는 근무지 · 마지막 하나 남은 근무지 거부, 마지막 하나가 기본 근무지' (
        $missingRemove -ceq '없는 근무지입니다.' -and $lastRemove -ceq '근무지는 하나 이상 남겨 두세요.' -and
        (@(Get-WtAttendancePlaces) -join ',') -ceq '원격' -and (Get-WtAttendanceDefaultPlace) -ceq '원격') "$missingRemove / $lastRemove"
    # settings.json에 빈 글 · '—' · 중복 · 잘못된 기본값이 있어도 정리해 읽는다
    Set-WtSetting 'attendance.places' @('', ' — ', '—', 'A', ' A ', 'a', 'B')
    Set-WtSetting 'attendance.defaultPlace' '사라진곳'
    $cleanedPlaces = @(Get-WtAttendancePlaces)
    $cleanedDefault = Get-WtAttendanceDefaultPlace
    Set-WtSetting 'attendance.places' @('', '—')
    $fallbackPlaces = @(Get-WtAttendancePlaces)
    Assert-WtTest '근무지 정리: 빈 글 · — 제외, 대소문자 구분 중복 제거, 비면 기본값 복구, 없는 기본값은 첫 항목' (
        ($cleanedPlaces -join ',') -ceq 'A,a,B' -and $cleanedDefault -ceq 'A' -and ($fallbackPlaces -join ',') -ceq '작업장,원격') "$($cleanedPlaces -join ',') / $cleanedDefault / $($fallbackPlaces -join ',')"

    # att-3 원격 근무 초과근무 분류: place='원격'인 work는 OvertimeRemote, 나머지(빈 값 · 작업장 · 본사)는 OvertimeSite
    $noOffWp = [Collections.Generic.HashSet[string]]::new()
    $wpEntries = @(
        (ConvertFrom-WtAttendanceItem ('{"id":"w-remote","kind":"work","start":{"date":"2026-11-02","time":"08:00"},"end":{"date":"2026-11-02","time":"19:00"},"place":"원격"}' | ConvertFrom-Json -DateKind String)),
        (ConvertFrom-WtAttendanceItem ('{"id":"w-site","kind":"work","start":{"date":"2026-11-03","time":"08:00"},"end":{"date":"2026-11-03","time":"19:00"},"place":"데이터센터"}' | ConvertFrom-Json -DateKind String)),
        (ConvertFrom-WtAttendanceItem ('{"id":"w-empty","kind":"work","start":{"date":"2026-11-04","time":"08:00"},"end":{"date":"2026-11-04","time":"19:00"},"place":""}' | ConvertFrom-Json -DateKind String))
    )
    $wpSum = Get-WtAttendanceSummary (& $d '2026-11-01') $wpEntries $noOffWp
    Assert-WtTest 'att-3 원격 근무 초과근무: place=원격은 OvertimeRemote(120), 데이터센터 · 빈 place는 OvertimeSite(240)' (
        $wpSum.OvertimeRemote -eq 120 -and $wpSum.OvertimeSite -eq 240 -and $wpSum.OvertimeUnknown -eq 0) "$($wpSum.OvertimeSite)/$($wpSum.OvertimeRemote)/$($wpSum.OvertimeUnknown)"

    if (Test-WtTestWpf) {
        $test = New-WtTestData 'attendance-workplace-ui'; $tests.Add($test)
        Copy-WtTestHolidays
        $module = Get-Module Attendance
        $findByAutoId = {
            param($Root, [string]$Id)
            $queue = [System.Collections.Generic.Queue[object]]::new(); $queue.Enqueue($Root)
            while ($queue.Count) {
                $cur = $queue.Dequeue()
                if ($cur -is [Windows.DependencyObject] -and [Windows.Automation.AutomationProperties]::GetAutomationId($cur) -ceq $Id) { return $cur }
                foreach ($ch in [Windows.LogicalTreeHelper]::GetChildren($cur)) { if ($ch -is [Windows.DependencyObject]) { $queue.Enqueue($ch) } }
            }
            $null
        }
        # 설정 → 기능 → 근태에 근무지 묶음이 나타나고 추가 · 삭제 · 기본 근무지 변경이 동작한다
        $settingsPage = New-WtSettingsPage
        Select-WtPageTab $settingsPage '기능'
        & (Get-Module Pages) { Show-WtFeature 'attendance' }
        $workTab = $settingsPage.Tag.Tabs.SelectedItem
        $workTexts = @(Get-WtTestTexts $workTab.Content)
        $defCombo = & $findByAutoId $workTab.Content 'Settings-AttendanceDefaultPlace'
        $placeInput = & $findByAutoId $workTab.Content 'Settings-AttendancePlaceInput'
        $placeErr = & $findByAutoId $workTab.Content 'Settings-AttendancePlaceError'
        $placeList = & $findByAutoId $workTab.Content 'Settings-AttendancePlaceList'
        Assert-WtTest '설정 → 기능 → 근태: 근무지 묶음 · 기본 근무지 · 근무지 목록(칩 뒤에 입력칸) · 출장 일수가 생성된다' (
            $workTexts -contains '근무지' -and $workTexts -contains '기본 근무지' -and $workTexts -contains '근무지 목록' -and $workTexts -contains '출장 일수' -and
            $null -ne $defCombo -and $null -ne $placeInput -and $null -ne $placeErr -and $null -ne $placeList -and
            (@($defCombo.Items) -join ',') -ceq '작업장,원격' -and [string]$defCombo.SelectedItem -ceq '작업장' -and $placeList.Children.Count -eq 3 -and [object]::ReferenceEquals($placeInput.Parent, $placeList.Children[2]))
        # Enter 키로 추가 (WindowStyle=0 숨김 호스트, 창을 띄우지 않음)
        $enterParams = [Windows.Interop.HwndSourceParameters]::new('att-enter'); $enterParams.WindowStyle = 0
        $enterSource = [Windows.Interop.HwndSource]::new($enterParams)
        try {
            $enterPlace = {
                param([string]$Text)
                $placeInput.Text = $Text
                $enterEvent = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $enterSource, 0, [Windows.Input.Key]::Return)
                $enterEvent.RoutedEvent = [Windows.Input.Keyboard]::KeyDownEvent
                $placeInput.RaiseEvent($enterEvent)
                $enterEvent.Handled
            }
            $afterAdd = "$(& $enterPlace '데이터센터')|$(@(Get-WtAttendancePlaces) -join ',')|$($placeInput.Text)|$(@($defCombo.Items) -join ',')|$($placeList.Children.Count)"
            $afterEnter = "$(& $enterPlace '고객사')|$(@(Get-WtAttendancePlaces) -join ',')|$($placeInput.Text)"
            Remove-WtAttendancePlace '고객사'
            [void](& $enterPlace '데이터센터')
            $dupErr = "$($placeErr.Visibility)|$($placeErr.Text)"
        } finally { $enterSource.Dispose() }
        $defCombo.SelectedItem = '데이터센터'
        $defSaved = Get-WtAttendanceDefaultPlace
        # 칩 삭제 버튼으로 데이터센터 · 원격을 삭제하면 마지막 하나(작업장)의 삭제 버튼은 비활성 + 툴팁
        $findRemove = {
            param([string]$Place)
            foreach ($chip in $placeList.Children) {
                if ($chip -isnot [Windows.Controls.Border]) { continue }   # 맨 뒤는 입력칸
                $b = $chip.Child.Children[1]
                if ([Windows.Automation.AutomationProperties]::GetName($b) -ceq "$Place 삭제") { return $b }
            }
            $null
        }
        (& $findRemove '데이터센터').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        $afterRemoveDef = Get-WtAttendanceDefaultPlace
        (& $findRemove '원격').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        $lastBtn = & $findRemove '작업장'
        $lastBtnState = "$($lastBtn.IsEnabled)|$($lastBtn.ToolTip)|$([Windows.Controls.ToolTipService]::GetShowOnDisabled($lastBtn))"
        Assert-WtTest '설정 근무지 UI: Enter로 추가 · 중복 오류 · 기본 근무지 변경 · 칩 삭제 · 마지막 1개 삭제 버튼 비활성 + 툴팁' (
            $afterAdd -ceq 'True|작업장,원격,데이터센터||작업장,원격,데이터센터|4' -and
            $afterEnter -ceq 'True|작업장,원격,데이터센터,고객사|' -and
            $dupErr -ceq 'Visible|이미 있는 근무지입니다.' -and
            $defSaved -ceq '데이터센터' -and $afterRemoveDef -ceq '작업장' -and $lastBtnState -ceq 'False|근무지는 하나 이상 남겨 두세요.|True') "$afterAdd / $afterEnter / $dupErr / $defSaved / $afterRemoveDef / $lastBtnState"
        # 근태를 끄면 설정 → 기능 → 근태에서 근무지 묶음이 사라지고, 업무시간 갈래와 첫 설정(-FirstSetup)에는 원래 없다
        Set-WtSetting 'addons.disabled' @('attendance')
        $disabledPage = New-WtSettingsPage
        Select-WtPageTab $disabledPage '기능'
        & (Get-Module Pages) { Show-WtFeature 'attendance' }
        $disabledWorkTab = $disabledPage.Tag.Tabs.SelectedItem
        $disabledHasPlace = (Get-WtTestTexts $disabledWorkTab.Content) -contains '근무지'
        Set-WtSetting 'addons.disabled' @()
        $firstSetupRoot = & (Get-Module Pages) { (New-WtWorkHoursForm -FirstSetup).Root }
        $firstHasPlace = (Get-WtTestTexts $firstSetupRoot) -contains '근무지'
        Assert-WtTest '설정 근무지 노출 제어: 근태 탭 비활성 시 숨김 · 첫 설정(-FirstSetup)에는 미포함' (-not $disabledHasPlace -and -not $firstHasPlace)

        # 근태 화면 UI: 헤더 근무지 고르기 칸 · 설정 변경 동기화 · 출근 기록 · 삭제된 과거 근무지 보존 · 출장 장소 편집/표시
        Set-WtSetting 'attendance.places' @('작업장', '원격', '본사')
        Set-WtSetting 'attendance.defaultPlace' '본사'
        $todayWp = [datetime]::Today
        & $module { param($m) $script:month = $m; $script:form = $null; $script:viewKey = $null } ([datetime]::new($todayWp.Year, $todayWp.Month, 1))
        $viewWp = New-WtTestView 'attendance'
        $viewWp.Measure([Windows.Size]::new(1080,616)); $viewWp.Arrange([Windows.Rect]::new(0,0,1080,616)); $viewWp.UpdateLayout()
        & $module { Update-WtAttendanceView }
        $clockCombo = & $findByAutoId $viewWp 'Attendance-ClockPlace'
        $clockInit = "$([string]$clockCombo.SelectedItem)|$(@($clockCombo.Items) -join ',')|$($clockCombo.IsEnabled)"
        # 설정에서 근무지 추가 시 선택 유지, 현재 고른 근무지 삭제 시 기본 근무지로 복구, 기본 근무지 변경 시 선택 갱신
        $clockCombo.SelectedItem = '원격'
        Add-WtAttendancePlace '임시현장'
        $keepOnAdd = "$([string]$clockCombo.SelectedItem)|$(@($clockCombo.Items) -join ',')"
        $clockCombo.SelectedItem = '임시현장'
        Remove-WtAttendancePlace '임시현장'
        $fallbackOnRemove = [string]$clockCombo.SelectedItem
        Set-WtAttendanceDefaultPlace '작업장'
        $followDefault = [string]$clockCombo.SelectedItem
        Set-WtAttendanceDefaultPlace '본사'
        Assert-WtTest '근태 헤더 근무지 동기화: 목록 추가 시 선택 유지, 선택한 항목 삭제 시 기본 근무지로 복구, 기본 근무지 변경 시 반영' (
            $keepOnAdd -ceq '원격|작업장,원격,본사,임시현장' -and $fallbackOnRemove -ceq '본사' -and $followDefault -ceq '작업장' -and [string]$clockCombo.SelectedItem -ceq '본사') "$keepOnAdd / $fallbackOnRemove / $followDefault"
        # 헤더에서 원격 선택 후 출근 → 원격으로 저장되고 고르기 칸 비활성 + 툴팁
        $clockCombo.SelectedItem = '원격'
        & $module { $script:view['work-start'].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
        $clockedEntry = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'work' -and $_.StartDate -eq $todayWp })[0]
        $clockedRow = @(& $module { @($script:table.ItemsSource) } | Where-Object { $_.Entry.Id -ceq $clockedEntry.Id })[0]
        $clockAfter = "$($clockedEntry.Place)|$($clockedRow.Place)|$($clockCombo.IsEnabled)|$($clockCombo.ToolTip)|$([Windows.Controls.ToolTipService]::GetShowOnDisabled($clockCombo))"
        Assert-WtTest '근태 헤더 근무지: 기본값 반영, 원격 골라 출근하면 원격 저장·표시 후 비활성 + 안내 툴팁' (
            $clockInit -ceq '본사|작업장,원격,본사|True' -and
            $clockAfter -ceq '원격|원격|False|오늘 출근 기록이 이미 있습니다. 기록을 눌러 장소를 바꿀 수 있습니다.|True') "$clockInit / $clockAfter"
        # 삭제된 근무지(구사옥)를 가진 과거 근무 기록을 편집할 때 폼에 구사옥이 보존된다
        $otherWpDay = if ($todayWp.Day -gt 1) { $todayWp.AddDays(-1) } else { $todayWp.AddDays(1) }
        $legacyRes = Save-WtAttendanceItem (Open-WtAttendanceStore) @{ kind = 'work'; start = @{ date = ConvertTo-WtDateText $otherWpDay; time = '09:00' }; end = @{ date = ConvertTo-WtDateText $otherWpDay; time = '18:00' }; place = '구사옥'; note = '과거' }
        $emptyLegacyRes = Save-WtAttendanceItem $legacyRes.Store @{ kind = 'work'; start = @{ date = ConvertTo-WtDateText $otherWpDay; time = '09:30' }; end = @{ date = ConvertTo-WtDateText $otherWpDay; time = '18:30' }; place = ''; note = '빈장소' }
        & $module { $script:viewKey = $null; Update-WtAttendanceView }
        $legacyCheck = & $module {
            param($legacyId, $emptyId)
            $e1 = @($script:data.Entries | Where-Object Id -ceq $legacyId)[0]
            Show-WtAttForm $e1
            $items1 = @($script:form.Fields.place.Items) -join ','
            $sel1 = [string]$script:form.Fields.place.SelectedItem
            $dirty1 = Test-WtAttFormDirty
            $script:form.Fields.note.Text = '과거 수정'; Save-WtAttForm
            $e2 = @($script:data.Entries | Where-Object Id -ceq $emptyId)[0]
            Show-WtAttForm $e2
            $sel2 = [string]$script:form.Fields.place.SelectedItem
            $script:form.Fields.note.Text = '빈장소 수정'; Save-WtAttForm
            "$items1|$sel1|$dirty1|$sel2"
        } $legacyRes.Id $emptyLegacyRes.Id
        $legacyAfter = @((Get-WtAttendanceData).Items | Where-Object id -ceq $legacyRes.Id)[0]
        $emptyAfter = @((Get-WtAttendanceData).Items | Where-Object id -ceq $emptyLegacyRes.Id)[0]
        Assert-WtTest '근무 폼 장소: 삭제된 과거 근무지(구사옥) 포함 · 보존, 빈 place 기록은 메모만 고쳐도 빈 문자열 유지' (
            $legacyCheck -ceq '작업장,원격,본사,구사옥|구사옥|False|작업장' -and $legacyAfter.place -ceq '구사옥' -and $emptyAfter.place -ceq '') "$legacyCheck / $($legacyAfter.place) / [$($emptyAfter.place)]"
        # 출장 폼: tripPlace 입력칸 노출 및 저장 · 표 표시
        $tripDayText = ConvertTo-WtDateText $otherWpDay
        $tripUi = & $module {
            param($dayText)
            Show-WtAttForm
            $f = $script:form.Fields
            $f.date.Text = $dayText
            $f.kind.SelectedItem = '출장'
            $vis = "$($script:form.Rows.place.Visibility)|$($script:form.Rows.tripPlace.Visibility)"
            $f.tripPlace.Text = '  고객사 DC  '
            $f.note.Text = '장비 설치'
            Save-WtAttForm
            $vis
        } $tripDayText
        $tripSaved = @((Get-WtAttendanceData).Entries | Where-Object { $_.Kind -ceq 'trip' -and $_.Note -ceq '장비 설치' })[0]
        $tripRow = @(& $module { @($script:table.ItemsSource) } | Where-Object { $_.Entry.Id -ceq $tripSaved.Id })[0]
        Assert-WtTest '출장 폼 장소: place 숨김 · tripPlace 노출, 공백 정리 후 저장 · 표 장소 열 표시' (
            $tripUi -ceq 'Collapsed|Visible' -and $tripSaved.Place -ceq '고객사 DC' -and $tripRow.Place -ceq '고객사 DC') "$tripUi / $($tripSaved.Place) / $($tripRow.Place)"
        Wait-WtTestWrites
        & $module { param($entry) Show-WtAttForm $entry; $script:form.Fields.note.Text = '입력 유지' } $tripSaved
        $path = Get-WtStorePath 'attendance'
        $at = [IO.File]::GetLastWriteTimeUtc($path)
        $outside = [IO.File]::ReadAllText($path).Replace('장비 설치','장비 점검')
        [IO.File]::WriteAllText($path, $outside)
        [IO.File]::SetLastWriteTimeUtc($path,$at)
        & $module { Save-WtAttForm }
        Wait-WtTestWrites
        Assert-WtTest '근태 폼은 같은 크기와 시각의 외부 수정을 덮지 않고 편집한 글도 남긴다' (
            $outside.Contains('장비 점검') -and [IO.File]::ReadAllText($path) -ceq $outside -and
            (& $module { $script:form.Fields.note.Text -ceq '입력 유지' -and $script:form.Errors.note.Text -like '*바뀌었습니다*' }))
        & $module { $script:form = $null }
    }
} finally {
    foreach ($t in $tests) { Remove-WtTestData $t }
}
