<#
.SYNOPSIS
    작업계획서의 형식, 저장, 단계, 자리표, 확인을 고정 자료로 검사한다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 창을 띄우지 않는다.
    저장은 임시 데이터 폴더의 실제 파일로 검사하고, 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    고정 시험 자료(fixtures\)는 더하기만 하고 고치지 않는다. 모두 가짜 값이다.

.EXAMPLE
    pwsh -NoProfile -File apps/WorkTool/wpf/addons/workflows/workplan/Test-Workplan.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'WorkplanFormats.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'WorkplanData.psm1') -Force -DisableNameChecking

$fixtures = Join-Path $PSScriptRoot 'fixtures'
$at = '2026-11-29T09:00:00+09:00'
$later = '2026-11-29T09:00:01+09:00'
$today = [datetime]::new(2026, 11, 29)
$baseJson = [IO.File]::ReadAllText((Join-Path $fixtures 'workplans-v2.json'))
$base = ($baseJson | ConvertFrom-Json -DateKind String).items[0]

function Get-WtTestWorkplanJson($Item) { ConvertTo-Json -InputObject $Item -Depth 20 -Compress }
function Assert-WtTestWorkplanThrows([string]$Name, [scriptblock]$Action, [string]$Message) {
    $actual = ''
    try { $null = & $Action } catch { $actual = $_.Exception.Message }
    Assert-WtTest $Name ($actual -like "*$Message*") $actual
}

# ---- 새 계획서, 자리표, 명령 줄 --------------------------------------------------------------

$new = New-WtWorkplan -Author '예시 A' -Owner '예시 A' -At $at
Assert-WtTest '새 계획서: 기본값, 시각, 목록' (
    $new.id -cmatch '^[a-f0-9]{12}$' -and $new.created -ceq $at -and $new.updated -ceq $at -and $new.rev -eq 0 -and
    $null -eq $new.schedule.startDate -and $new.fields.author -ceq '예시 A' -and $new.people[0].name -ceq '예시 A' -and $new.fields.number -ceq '[   ]' -and
    $new.fields.version -ceq 'v1.0' -and $new.steps -is [array] -and -not $new.steps.Count -and -not $new.builds.Count)
# 파일에서 읽은 중첩 확장 칸도 3자 병합에서 값의 타입과 대소문자를 구분한다.
$mergeBase = Copy-WtItem $base
Set-WtField $mergeBase.fields 'extra' ([pscustomobject]@{ rows = @('Ab', 0, $false, '', $null) })
foreach ($case in @(@(0, 'ab'), @(1, $false), @(2, ''), @(3, $null), @(4, 0))) {
    $mine = Copy-WtItem $mergeBase
    $theirs = Copy-WtItem $mergeBase
    $theirs.fields.extra.rows[$case[0]] = $case[1]
    $merge = Merge-WtWorkplan $mergeBase $mine $theirs
    Assert-WtTest "중첩 배열 값 $($case[0]): 한쪽 변경을 타입까지 보존" (
        $merge.Changed -and -not $merge.Conflicts.Count -and [object]::Equals($merge.Plan.fields.extra.rows[$case[0]], $case[1]))
    $mine.fields.extra.rows[$case[0]] = 'mine'
    $merge = Merge-WtWorkplan $mergeBase $mine $theirs
    Assert-WtTest "중첩 배열 값 $($case[0]): 양쪽 변경 충돌은 내 값 유지" (
        $merge.Conflicts.Count -eq 1 -and $merge.Conflicts[0].Field -ceq 'extra' -and $merge.Plan.fields.extra.rows[$case[0]] -ceq 'mine')
}
$mine = Copy-WtItem $mergeBase
$theirs = Copy-WtItem $mergeBase
$list = [Collections.Generic.List[object]]::new()
$list.Add('same')
$mine.fields.extra = [ordered]@{ second = [int]1; first = $list }
$theirs.fields.extra = [pscustomobject]@{ first = @('same'); second = [long]1 }
$merge = Merge-WtWorkplan $mergeBase $mine $theirs
Assert-WtTest '중첩 객체: 사전 키 순서, 목록 구현, int/long이 달라도 같은 값' (-not $merge.Conflicts.Count -and -not $merge.Changed)
$theirs.fields.extra = [pscustomobject]@{ FIRST = @('same'); second = 1 }
$merge = Merge-WtWorkplan $mergeBase $mine $theirs
Assert-WtTest '중첩 객체: 칸 이름의 대소문자가 다르면 충돌' ($merge.Conflicts.Count -eq 1 -and $merge.Conflicts[0].Field -ceq 'extra')
$raw = '{작업일}{작업일8}{작업년}{작업월일}{요일}{단계:3f9a}{현장}'
$pieces = @(Split-WtWorkplanText $raw $base)
Assert-WtTest '자리표 일곱 가지: 값, 종류, 원문' (
    ($pieces.Kind -join ',') -ceq 'date,date,date,date,date,step,site' -and ($pieces.Raw -join '') -ceq $raw -and
    ($pieces.Text -join '|') -ceq '2026-12-04|20261204|2026|12월 4일|금|1단계|[      ]')
$shell = 'awk ''{print $1}'' ${VAR} {1..3} {작업} ${요일} {{현장}}'
$pieces = @(Split-WtWorkplanText "$shell [   ] [] [다른 위치]" $base)
Assert-WtTest '중괄호 명령을 보존하고 공백이 있는 대괄호만 빈칸으로 본다' (
    ($pieces.Kind -join ',') -ceq 'text,blank,text' -and $pieces[0].Raw -ceq "$shell " -and $pieces[2].Text -ceq ' [] [다른 위치]')
$withoutDate = Copy-WtItem $new
$withoutDate.fields.target = '{작업일} {작업월일} ({요일}) 2026-12-04 (월) 12/4 (월)'
$pieces = @(Split-WtWorkplanText $raw $withoutDate)
$missing = @(Find-WtWorkplanIssues $withoutDate -Today $today | Where-Object Check -ne '빈칸')
Assert-WtTest '작업 일자가 없으면 날짜 자리표는 같은 안내로 보이고 일자 오류 하나를 낸다' (
    @($pieces | Where-Object { $_.Kind -eq 'missing' -and $_.Text -ceq '[작업 일자]' }).Count -eq 5 -and
    ($missing.Check -join ',') -ceq '작업 일시,요일' -and $missing[1].Match -ceq '(월)' -and $missing[0].Level -ceq 'error' -and
    $null -eq $missing[0].Step -and $null -eq $missing[0].Line -and $missing[0].Field -ceq 'startDate')
Assert-WtTest '명령 판정: 비거나 자리표와 빈칸만 있으면 글' (
    -not (Test-WtWorkplanCommand '') -and -not (Test-WtWorkplanCommand '  {작업일}{단계:3f9a} [ ] {현장}') -and
    (Test-WtWorkplanCommand 'awk ''{print $1}'' ${VAR} {1..3}'))
Assert-WtTest '명령 판정: 한글을 가려내고 참과 거짓 뒤집기를 따른다' (
    -not (Test-WtWorkplanCommand 'echo 점검') -and -not (Test-WtWorkplanCommand 'echo ㄱ') -and
    (Test-WtWorkplanCommand $base.steps[0].lines[1]) -and -not (Test-WtWorkplanCommand $base.steps[0].lines[2]))

# ---- 날짜와 확인 순서 --------------------------------------------------------------------------

$plan = Copy-WtItem $base
$plan.fields.target = '20261204 | 2026-12-04 | 2026.12.4 | 2026/12/04 | 2026년12월 4일 | 12월4일 | 12/4 (금요일)'
$plan.fields.summary = '20261340 19721770 a20261204F 9920261204 2026120499 12/4 1/2 2026.12/04 2025년2월29일 13/4 (금)'
$dates = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -like '*날짜*')
$written = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '글로 적은 작업 일자')
Assert-WtTest '날짜 다섯 꼴: 같은 구분자, 긴 날짜 우선, 요일이 붙은 짧은 날짜' (
    $written.Count -eq 7 -and ($written.Match -join ' | ') -ceq $plan.fields.target)
Assert-WtTest '없는 날짜와 숫자, 16진 일련번호, 요일 없는 분수는 건너뛴다' (-not $dates.Count -and $written.Field -cnotcontains 'summary')

$plan = Copy-WtItem $base
$plan.copiedFrom = [pscustomobject]@{ id = 'c1b2c3d4e5f6'; dates = @('2026-12-04', '2025-09-04') }
$plan.title = '😀 2026-12-04 (목요일)'
$plan.fields.env = '{작업일} (수)'
$plan.fields.target = "점검`n09월 04일 2025-09-04 2026-09-04 2026.12.4"
$plan.steps[0].time = '2026-12-04'
$plan.steps[0].title = '2026-12-04'
$plan.steps[0].lines[0].text = 'echo 2026-12-04'
$plan.steps[0].who = '예시 A 2026-12-04'
$issues = @(Find-WtWorkplanIssues $plan -Today $today)
$weekday = @($issues | Where-Object Check -eq '요일')
$prior = @($issues | Where-Object Check -eq '지난 계획서 날짜')
$other = @($issues | Where-Object Check -eq '다른 날짜')
$same = @($issues | Where-Object Check -eq '글로 적은 작업 일자')
Assert-WtTest '요일 오류: 일반 날짜와 날짜 자리표 바로 뒤의 괄호를 찾는다' (
    ($weekday.Match -join ',') -ceq '(목요일),(수)' -and $weekday[0].Start -eq 14 -and $weekday[0].Length -eq 5 -and
    $weekday[1].Field -ceq 'env' -and $weekday[1].Start -eq 6)
Assert-WtTest '날짜 하나는 세 확인 중 처음 맞는 하나에만 걸린다' (
    ($prior.Match -join ',') -ceq '09월 04일,2025-09-04' -and ($other.Match -join ',') -ceq '2026-09-04' -and $same.Count -eq 6)
Assert-WtTest '결과 순서: 확인, 표지, 단계 칸과 저장한 줄의 UTF-16 자리' (
    $issues[0].Check -ceq '요일' -and $issues[2].Check -ceq '글로 적은 작업 일자' -and
    ($same.Field -join ',') -ceq 'title,target,title,time,who,lines' -and $same[0].Start -eq 3 -and
    $same[1].Line -eq 1 -and $same[1].Text -ceq $plan.fields.target.Split("`n")[1] -and $same[5].Line -eq 0 -and
    $same[4].Step -ceq '3f9a' -and $prior[0].Level -ceq 'error' -and $other[0].Level -ceq 'warning')

$plan = Copy-WtItem $new
$plan.fields.env = '{작업일} (금)'
$plan.schedule.startDate = '2026-09-04'
$dateIssue = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -in '작업 일시', '요일')
$plan.schedule.startDate = '2026-12-04'
$corrected = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -in '작업 일시', '요일')
Assert-WtTest '두 날짜가 금요일이어도 9월 날짜는 지난 날짜로 잡는다' (
    $dateIssue.Count -eq 1 -and $dateIssue[0].Check -ceq '작업 일시' -and $dateIssue[0].Text -like '*86일*' -and -not $corrected.Count)
$past = Copy-WtItem $base
$past.schedule.startDate = '2026-09-04'
Assert-WtTest '분류: docx를 만든 지난 일정은 past, 일자 없음과 오늘은 upcoming' (
    (Get-WtWorkplanGroup $past -Today $today) -ceq 'past' -and
    (Get-WtWorkplanGroup $base -Today ([datetime]::new(2026, 12, 4))) -ceq 'upcoming' -and
    (Get-WtWorkplanGroup $new -Today $today) -ceq 'upcoming' -and
    -not @(Find-WtWorkplanIssues $past -Today $today | Where-Object Check -eq '작업 일시').Count)
$plan.schedule.startDate = '2026-12-05'
$weekend = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '작업 일시')
$plan.schedule.startDate = '2026-12-04'
$dayOff = @(Find-WtWorkplanIssues $plan -Today $today -IsDayOff { param($day) $day.Day -eq 4 } | Where-Object Check -eq '작업 일시')
$near = @(Find-WtWorkplanIssues $plan -Today ([datetime]::new(2026, 9, 5)) | Where-Object Check -eq '작업 일시')
$far = @(Find-WtWorkplanIssues $plan -Today ([datetime]::new(2026, 9, 4)) | Where-Object Check -eq '작업 일시')
Assert-WtTest '쉬는 날과 90일: 주말, 지정 휴무일, 91일은 경고, 90일은 범위 안' (
    $weekend.Count -eq 1 -and $weekend[0].Level -ceq 'warning' -and $dayOff[0].Text -like '*휴무일 포함 1일*' -and
    -not $near.Count -and $far.Count -eq 1 -and $far[0].Text -like '*91일*')

# ---- 단계, 번호, 고치는 칸 -------------------------------------------------------------------

$plan = Copy-WtItem $base
$plan.fields.risk = '{단계:4b2c} {단계:c3d4}'
$before = Get-WtTestWorkplanJson $plan
$insertFirst = Add-WtWorkplanStep $new
$insertTop = Add-WtWorkplanStep $plan -Index 0
$insert = Add-WtWorkplanStep $plan -Index 1
$numbers = Get-WtWorkplanNumbers $insert.Plan
Assert-WtTest '단계 추가: 첫 구간과 양옆 구간, 여섯 자리 id, 바뀐 번호와 참조 수' (
    $insertFirst.Plan.steps[0].phase -ceq '작업' -and $insertTop.Plan.steps[0].phase -ceq '사전' -and
    $insert.Plan.steps[1].phase -ceq '사전' -and $insert.Plan.steps[1].id -cmatch '^[a-f0-9]{6}$' -and
    $insert.Shifted -eq 2 -and $insert.Refs -eq 2 -and $numbers['4b2c'] -eq 3 -and $numbers['c3d4'] -eq 4)
$move = Move-WtWorkplanStep $plan -Id '3f9a' -Index 2
$numbers = Get-WtWorkplanNumbers $move.Plan
Assert-WtTest '단계 옮기기: 구간과 id는 유지하며 번호만 다시 센다' (
    ($move.Plan.steps.phase -join ',') -ceq '작업,사후,사전' -and $numbers['3f9a'] -eq 3 -and $move.Shifted -eq 3 -and $move.Refs -eq 4 -and
    ((Split-WtWorkplanText '{단계:3f9a}' $move.Plan).Text -ceq '3단계'))
$remove = Remove-WtWorkplanStep $plan -Id '3f9a'
$refs = @(Find-WtWorkplanIssues $remove.Plan -Today $today | Where-Object Check -eq '단계 참조')
Assert-WtTest '단계 삭제: 남은 번호와 참조 수, 지운 id는 원문에 남겨 오류로 센다' (
    $remove.Shifted -eq 2 -and $remove.Refs -eq 2 -and (Get-WtWorkplanNumbers $remove.Plan)['4b2c'] -eq 1 -and
    ($refs.Field -join ',') -ceq 'prepare,title' -and ($refs.Match -join ',') -ceq '{단계:3f9a},{단계:3f9a}' -and
    (Split-WtWorkplanText '{단계:3f9a}' $remove.Plan).Text -ceq '[없는 단계]')
Assert-WtTest '추가, 옮기기, 삭제는 받은 계획서를 고치지 않는다' ((Get-WtTestWorkplanJson $plan) -ceq $before)

$inputText = "{단계:3f9a} {단계:dead} {9단계} $shell"
$edit = ConvertTo-WtWorkplanEdit -Plan $plan -Text $inputText
$saved = ConvertFrom-WtWorkplanEdit $edit ($edit.Text + ' {2단계}')
$plan.fields.env = $saved
$badRefs = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '단계 참조')
Assert-WtTest '고치는 칸 왕복: 지운 단계와 범위 밖 번호, 중괄호 명령과 열 때의 번호' (
    $edit.Text -ceq "{1단계} {없는 단계:dead} {9단계} $shell" -and $saved -ceq "$inputText {단계:4b2c}" -and
    ($badRefs.Match -join ',') -ceq '{단계:dead},{9단계}')
$lines = @([pscustomobject]@{ text = 'echo 점검'; command = $true; extra = '처음' },
    [pscustomobject]@{ text = 'echo 점검'; command = $false; extra = '두 번째' },
    [pscustomobject]@{ text = 'ping SRV-01'; command = $false; extra = '세 번째' },
    [pscustomobject]@{ text = '이을 짝이 없음'; extra = '이을 짝이 없음' })
$edit = ConvertTo-WtWorkplanEdit $plan -Lines $lines
$savedLines = ConvertFrom-WtWorkplanEdit $edit "ping SRV-01`necho 점검`n새 줄`necho 점검"
$empty = ConvertFrom-WtWorkplanEdit (ConvertTo-WtWorkplanEdit $plan -Lines @()) ''
Assert-WtTest '고치는 줄: 같은 글끼리 순서대로 표시와 모르는 값을 잇는다' (
    $savedLines -is [array] -and $savedLines.Count -eq 4 -and $savedLines[0].command -eq $false -and $savedLines[1].command -eq $true -and
    $savedLines[0].extra -ceq '세 번째' -and $savedLines[1].extra -ceq '처음' -and $savedLines[3].extra -ceq '두 번째' -and
    $null -eq $savedLines[2].extra -and $null -eq $savedLines[3].PSObject.Properties['command'] -and
    $lines[1].PSObject.Properties['command'].Value -eq $false -and $empty -is [array] -and -not $empty.Count)

# ---- 괜찮음, 여러 곳 바꾸기, 파일 이름 --------------------------------------------------------

$plan = Copy-WtItem $base
$plan.steps[0].lines[0].text = '2단계 2단계'
$plan.steps[1].lines[0].text = '2단계 2단계'
$warnings = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '글로 적은 단계 번호')
$allowed = Set-WtWorkplanAllowed $plan -Issue @($warnings[0], $warnings[1])
$moved = (Move-WtWorkplanStep $allowed -Id '3f9a' -Index 2).Plan
$afterMove = @(Find-WtWorkplanIssues $moved -Today $today | Where-Object Check -eq '글로 적은 단계 번호')
$moved.steps[2].lines[0].text += ' 확인'
$afterEdit = @(Find-WtWorkplanIssues $moved -Today $today | Where-Object Check -eq '글로 적은 단계 번호')
Assert-WtTest '괜찮음: 같은 줄의 같은 글은 함께 넘기고, 단계 이동은 유지하며 줄 편집은 풀린다' (
    $allowed.allowed.Count -eq 1 -and $afterMove.Count -eq 2 -and $afterMove[0].Step -ceq '4b2c' -and
    $afterEdit.Count -eq 4 -and $afterEdit[2].Step -ceq '3f9a' -and -not $plan.allowed.Count)
$plan.fields.env = '😀 {작업일}…→'
$symbols = @(Find-WtWorkplanIssues $plan -Today $today -BadChars '작😀…→' | Where-Object { $_.Check -eq '쓰지 않는 기호' -and $_.Field -eq 'env' })
Assert-WtTest '쓰지 않는 기호: 설정 글자, 자리표 제외, 두 자리 기호' (
    ($symbols.Match -join '') -ceq '😀…→' -and $symbols[0].Start -eq 0 -and $symbols[0].Length -eq 2 -and $symbols[1].Start -eq 8)

$plan = Copy-WtItem $base
$plan.fields.target = "장비`n20261204 2026-12-04(목) 2026.12.4 2026/12/04 2026년12월4일 12월 4일 12/4 (금요일) 2026-12-06"
$plan.title = '2026-12-04 점검'
$plan.steps[0].who = '예시 A 2026-12-04'
$plan.copiedFrom = [pscustomobject]@{ id = 'aaaa1111'; dates = @('2026-12-03') }
$plan.fields.summary = '2026-12-03 (목요일)'
$all = @(Find-WtWorkplanIssues $plan -Today $today)
$result = Convert-WtWorkplanIssue $plan -Issue $all
Assert-WtTest '모두 작업 일자로: 다섯 꼴과 요일을 원래 줄에 바꾸고 다른 날짜는 둔다' (
    $result.Changed -eq 7 -and $result.Plan.fields.target -ceq "장비`n{작업일8} {작업일}({요일}) {작업일} {작업일} {작업년}년 {작업월일} {작업월일} {작업월일} ({요일}) 2026-12-06" -and
    $result.Plan.fields.summary -ceq '2026-12-03 (목요일)' -and $result.Plan.title -ceq $plan.title -and $result.Plan.steps[0].who -ceq $plan.steps[0].who)
$changedInput = Copy-WtItem $plan
$changedInput.fields.target = $plan.fields.target.Replace('2026.12.4', '2026.12.5')
$result = Convert-WtWorkplanIssue $changedInput -Issue $all
Assert-WtTest '고친 글과 Match가 어긋난 항목만 건너뛰고 뒤에서부터 적용한다' (
    $result.Changed -eq 6 -and $result.Plan.fields.target -like '*2026.12.5*' -and $plan.fields.target -like '*2026.12.4*' -and
    ($result.Plan.fields.target.Split("`n")[0] -ceq '장비'))
$plan.steps[0].lines[0].text = '1단계 9단계 003단계 1000단계 {9단계} {단계:4b2c}'
$all = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '글로 적은 단계 번호')
$result = Convert-WtWorkplanIssue $plan -Issue $all
Assert-WtTest '모두 잇기: 맞는 1~3자리 번호만 id로 잇는다' (
    ($all.Match -join ',') -ceq '1단계,9단계,003단계' -and $result.Changed -eq 2 -and
    $result.Plan.steps[0].lines[0].text -ceq '{단계:3f9a} 9단계 {단계:c3d4} 1000단계 {9단계} {단계:4b2c}' -and
    $plan.steps[0].lines[0].text.StartsWith('1단계', [StringComparison]::Ordinal))
$plan.steps[0].lines[0] = [pscustomobject]@{ text = 'echo 1단계'; command = $true; extra = '증적' }
$all = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object Check -eq '글로 적은 단계 번호')
$result = Convert-WtWorkplanIssue $plan -Issue $all
$changedLine = $result.Plan.steps[0].lines[0]
Assert-WtTest '일괄 변환: 자동 판정과 같아진 명령 표시만 지우고 모르는 칸을 남긴다' (
    $changedLine.text -ceq 'echo {단계:3f9a}' -and (Test-WtWorkplanCommand $changedLine) -and
    $null -eq $changedLine.PSObject.Properties['command'] -and $changedLine.extra -ceq '증적' -and $plan.steps[0].lines[0].command)

$plan.title = '점검:A/B? C*'
$next = Get-WtWorkplanFileName $plan -Existing @('작업계획서_점검_A_B__C__20261204_v4.docx',
    '작업계획서_점검_A_B__C__20261204_V6.DOCX', '작업계획서_점검_A_B__C__20261204_v99.docx.bak', '작업계획서_다른_20261204_v33.docx')
$plan.title = ' '
$longTitle = Copy-WtItem $plan; $longTitle.builds = @()
$longNames = foreach ($title in ('가' * 60), ('가' * 61), ('가' * 59 + [char]::ConvertFromUtf32(0x1F600) + '뒤'), ('가' * 58 + [char]::ConvertFromUtf32(0x1F600) + '뒤')) { $longTitle.title = $title; (Get-WtWorkplanFileName $longTitle).Stem.Substring('작업계획서_'.Length) -replace '_20261204_v$', '' }
Assert-WtTest '파일 이름: 긴 제목은 60자까지, 글자 쌍을 쪼개지 않는다' (
    $longNames[0] -ceq '가' * 60 -and $longNames[1] -ceq '가' * 60 -and $longNames[2] -ceq '가' * 59 -and $longNames[3] -ceq ('가' * 58 + [char]::ConvertFromUtf32(0x1F600))) (($longNames | ForEach-Object Length) -join ',')
$fromBuilds = Get-WtWorkplanFileName $plan -Existing @('작업계획서_제목없음_20261204_v1.docx')
Assert-WtTest '파일 이름: 못 쓰는 글자와 공백, 빈 제목, 만든 판과 기존 판 중 큰 수' (
    $next.N -eq 7 -and $next.Name -ceq '작업계획서_점검_A_B__C__20261204_v7.docx' -and
    $fromBuilds.N -eq 3 -and $fromBuilds.Name -ceq '작업계획서_제목없음_20261204_v3.docx')

# ---- 검토에서 더한 것 ---------------------------------------------------------------------------

$plan = Copy-WtItem $base
$plan.fields.target = 'fw 1503.2.1 | 2026.1.2.3 | kernel 10.2026.1.2 | backup-2026-12-03-01'
$found = @(Find-WtWorkplanIssues $plan -Today $today | Where-Object { $_.Field -ceq 'target' -and $_.Check -ceq '다른 날짜' })
Assert-WtTest '날짜가 아님: 버전 번호, 점으로 더 이어지는 숫자 (붙임표 뒤 번호가 있는 날짜는 날짜)' (($found.Match -join ',') -ceq '2026-12-03') ($found.Match -join ',')
$lines = @([pscustomobject]@{ text = '확인' }, [pscustomobject]@{ text = 'df -h'; command = $false })
$edit = ConvertTo-WtWorkplanEdit $base -Lines $lines
$back = ConvertFrom-WtWorkplanEdit $edit "확인`r`ndf -h`r`n새 줄"
Assert-WtTest '고치는 칸: CR LF를 줄로 나누고 표시를 잇는다' (($back.text -join '|') -ceq '확인|df -h|새 줄' -and $back[1].command -eq $false)
$back = ConvertFrom-WtWorkplanEdit $edit ''
Assert-WtTest '고치는 칸: 다 지우면 줄이 없다' ($back -is [array] -and -not $back.Count)
$text = ConvertFrom-WtWorkplanEdit (ConvertTo-WtWorkplanEdit $base '첫 줄') "첫 줄`r`n둘째"
Assert-WtTest '고치는 칸: 글 칸의 줄바꿈도 LF 하나다' ($text -ceq "첫 줄`n둘째")

function New-WtTestWorkplan([string]$Date = '2026-12-04') { $p = New-WtWorkplan -At $at; $p.schedule.startDate = $Date; (Add-WtWorkplanStep $p).Plan }
function Get-WtTestWorkplanField($Plan, [string]$Field) { @(Find-WtWorkplanIssues $Plan -Today $today | Where-Object Field -ceq $Field) }
$got = @(foreach ($command in 'cp -a /etc/sysctl.conf{,.20261204}', 'ls {20261204_a,20261204_b}', 'echo $20261204', 'x {20261204}') {
    $plan = New-WtTestWorkplan
    $plan.steps[0].lines = @([pscustomobject]@{ text = $command })
    $result = Convert-WtWorkplanIssue $plan (Find-WtWorkplanIssues $plan -Today $today)
    '{0}|{1}' -f $result.Changed, ((Split-WtWorkplanText $result.Plan.steps[0].lines[0].text $result.Plan).Text -join '')
})
Assert-WtTest '모두 작업 일자로: 셸 중괄호 속 날짜는 바꿔도 같은 명령, $와 겹친 중괄호에 붙은 날짜는 그대로' (
    ($got -join "`n") -ceq ('1|cp -a /etc/sysctl.conf{,.20261204}', '2|ls {20261204_a,20261204_b}', '0|echo $20261204', '0|x {20261204}' -join "`n")) ($got -join ' / ')
$plan = New-WtTestWorkplan
$plan.fields.target = '25년 12월 4일 (목) | 26년 12월 4일 (금)'
$plan.fields.summary = '13/4 (목) | 2025년2월29일 (월) | 2월 29일 (화) | 2/29 (화)'
Assert-WtTest '날짜: 두 자리 해를 읽고, 없는 날짜와 평년 2월 29일은 요일까지 건너뛴다' (
    ((Get-WtTestWorkplanField $plan 'target').Check -join ',') -ceq '글로 적은 작업 일자,다른 날짜' -and -not (Get-WtTestWorkplanField $plan 'summary').Count)
$edit = ConvertTo-WtWorkplanEdit $plan -Text '{2단계} {없는 단계}'
$plan.fields.prepare = ConvertFrom-WtWorkplanEdit $edit $edit.Text
$plan = (Add-WtWorkplanStep $plan).Plan
Assert-WtTest '단계 참조: 글로 남은 {2단계}는 나중에 단계가 생겨도 오류다' (((Get-WtTestWorkplanField $plan 'prepare').Check -join ',') -ceq '단계 참조')
$plan.fields.prepare = '{1단계 확인 {1단계, 2단계}'
Assert-WtTest '글로 적은 단계 번호: 닫지 않았거나 묶은 중괄호 안도 센다' (((Get-WtTestWorkplanField $plan 'prepare').Match -join ',') -ceq '1단계,1단계,2단계')
$copy = Copy-WtWorkplan (New-WtTestWorkplan '2026-11-04') -At $at
$copy.schedule.startDate = '2026-12-04'
$copy.fields.prepare = 'tar SRV-01.2026-11-04.tgz app.log.2026-11-04.1 fw 10.2026.11.4'
Assert-WtTest '지난 계획서 날짜: 점 옆에 붙은 붙임표 날짜는 찾고 점 판 번호는 뺀다' (
    @(Get-WtTestWorkplanField $copy 'prepare' | Where-Object Check -ceq '지난 계획서 날짜').Count -eq 2)
$edit = ConvertTo-WtWorkplanEdit $plan -Lines @([pscustomobject]@{ text = ''; extra = '보존' })
$back = ConvertFrom-WtWorkplanEdit $edit $edit.Text
$edit = ConvertTo-WtWorkplanEdit $plan -Lines @([pscustomobject]@{ extra = '앞' }, [pscustomobject]@{ text = '뒤' })
$gap = ConvertFrom-WtWorkplanEdit $edit $edit.Text
Assert-WtTest '고치는 칸: 빈 줄과 글 칸이 없는 줄을 그대로 닫으면 모르는 칸이 남는다' (
    @($back).Count -eq 1 -and $back[0].extra -ceq '보존' -and $gap.Count -eq 2 -and $gap[0].extra -ceq '앞')
$plan.fields.prepare = '   2026.12.4 /  1단계'
$stale = @(Find-WtWorkplanIssues $plan -Today $today)
$plan.fields.prepare = '10.2026.12.4 / 21단계'
Assert-WtTest '모두 바꾸기: 앞 글자가 바뀌어 다른 값이 된 자리는 건너뛴다' ((Convert-WtWorkplanIssue $plan $stale).Plan.fields.prepare -ceq '10.2026.12.4 / 21단계')
$plan.title = '{작업일}'
Assert-WtTest '제목에는 자리표가 없다: 중괄호 글도 보통 글로 본다' (
    @(Find-WtWorkplanIssues $plan -Today $today -BadChars '작' | Where-Object Field -ceq 'title').Count -eq 1)
$culture = [Globalization.CultureInfo]::CurrentCulture
try {
    $seen = foreach ($name in 'ko-KR', 'th-TH', 'ar-SA', 'tr-TR') {
        [Globalization.CultureInfo]::CurrentCulture = [Globalization.CultureInfo]::new($name)
        $one = New-WtTestWorkplan
        $one.fields.target = '2026-12-04 (목) 12월 3일'
        '{0}/{1}/{2}' -f ((Split-WtWorkplanText '{작업일} {작업월일} {작업년}' $one).Text -join ''), ((Get-WtTestWorkplanField $one 'target').Check -join ','), (Get-WtWorkplanFileName $one -Existing @()).Name
    }
} finally { [Globalization.CultureInfo]::CurrentCulture = $culture }
Assert-WtTest '문화권이 달라도 날짜와 파일 이름이 같다' (@($seen | Select-Object -Unique).Count -eq 1 -and $seen[0].StartsWith('2026-12-04 12월 4일 2026/')) ($seen -join ' | ')

# ---- 저장소를 읽고 다시 저장 -------------------------------------------------------------------

$test = New-WtTestData 'workplan'
$storePath = Get-WtStorePath 'workplans'
function Set-WtTestWorkplanFile([string]$Text) {
    Wait-WtTestWrites
    [void][IO.Directory]::CreateDirectory((Split-Path $storePath -Parent))
    [IO.File]::WriteAllText($storePath, $Text)
}
function Get-WtTestWorkplanFile { Wait-WtTestWrites; [IO.File]::ReadAllText($storePath) }
try {
$data = Get-WtWorkplanStore
$handle = Save-WtWorkplan $data.Store $new -At $later
Assert-WtTest '첫 실행: 파일이 없어도 저장하고 저장 시각을 남긴다' (
    $data.Store.State -ceq 'missing' -and $handle.Items.Count -eq 1 -and $handle.Items[0].updated -ceq $later -and $handle.Items[0].created -ceq $at)
$twice = (Get-WtTestWorkplanFile) | ConvertFrom-Json -Depth 20 -DateKind String
$twice.items += [pscustomobject]@{ id = $new.id; deleted = '2026-11-27T09:00:00+09:00' }
Set-WtTestWorkplanFile (ConvertTo-Json -InputObject $twice -Depth 20)
$data = Get-WtWorkplanStore
$plan = Copy-WtItem $data.Entries[0].Item
$plan.title = '겹친 첫 항목'
$handle = Save-WtWorkplan $data.Store $plan -At $later
Assert-WtTest 'id가 겹치면 첫 항목을 저장하고 뒤 항목은 그대로 둔다' (
    $data.Entries[0].State -ceq 'ok' -and $handle.Items[0].title -ceq '겹친 첫 항목' -and $handle.Items.Count -eq 2 -and $handle.Items[1].deleted)
Set-WtTestWorkplanFile $baseJson
$data = Get-WtWorkplanStore
Assert-WtTest '저장소 판 2: 정상 항목과 지운 표시를 순서대로 읽는다' (
    $data.Store.Schema -eq 2 -and $data.Store.State -ceq 'ok' -and ($data.Entries.State -join ',') -ceq 'ok,deleted')
$sample = Copy-WtItem $base
$sample.rev = 3
$sample.title = '장비 점검'
Set-WtField $sample 'extraPlan' @('보존')
Set-WtField $sample.fields 'extraField' @('유지')
$older = [pscustomobject]@{id='123412341234'; deleted='2026-01-01T09:00:00+09:00'; title='지운 항목'}
$futureJson = Get-WtTestWorkplanJson @{
    schema=2; extraTop='보존'
    items=@($sample,$null,@{id='abcd';steps=@(@{phase='새 단계'})},@{id='abce';fields=@{kind='새 구분'}},
        @{id='abcf'},42,@(),@{id='abc1'},@{id='abc2';deleted=$at},$older)
}
Set-WtTestWorkplanFile $futureJson
$data = Get-WtWorkplanStore
$future = $futureJson | ConvertFrom-Json -DateKind String
Assert-WtTest '저장소: 모르는 구간과 구분은 읽기 전용, 깨진 자료와 null은 위치를 유지한다' (
    ($data.Entries.State -join ',') -ceq 'ok,broken,readonly,readonly,broken,broken,broken,broken,deleted,deleted' -and $null -eq $data.Items[1])
Assert-WtTestWorkplanThrows '읽기 전용 계획서를 고쳐 저장할 수 없다' { Save-WtWorkplan $data.Store $data.Items[2] -At $later } '읽기 전용'
$plan = Copy-WtItem $data.Items[0]
$plan.title = '제목 수정'
$snapshot = Get-WtTestWorkplanJson $plan
$handle = Save-WtWorkplan $data.Store $plan -At $later
$rawSaved = Get-WtTestWorkplanFile
$roundtrip = $rawSaved | ConvertFrom-Json -DateKind String
Assert-WtTest '저장 왕복: 맨 위와 하위의 모르는 칸, null, 깨진 항목을 그대로 쓴다' (
    (Get-WtTestWorkplanJson $roundtrip.extraTop) -ceq (Get-WtTestWorkplanJson $future.extraTop) -and
    (Get-WtTestWorkplanJson $roundtrip.items[0].extraPlan) -ceq (Get-WtTestWorkplanJson $future.items[0].extraPlan) -and
    (Get-WtTestWorkplanJson $roundtrip.items[0].fields.extraField) -ceq (Get-WtTestWorkplanJson $future.items[0].fields.extraField) -and
    (Get-WtTestWorkplanJson $roundtrip.items[0].steps) -ceq (Get-WtTestWorkplanJson $future.items[0].steps) -and
    (Get-WtTestWorkplanJson $roundtrip.items[1..8]) -ceq (Get-WtTestWorkplanJson $future.items[1..8]) -and
    $roundtrip.items[6] -is [array] -and $roundtrip.items[6].Count -eq 0)
Assert-WtTest '저장 왕복: 이전 자료는 그대로 두고 rev와 시각을 바꿔 저장한다' (
    (Get-WtTestWorkplanJson $plan) -ceq $snapshot -and $data.Items[0].title -ceq '장비 점검' -and
    $roundtrip.items[0].title -ceq '제목 수정' -and $roundtrip.items[0].rev -eq 4 -and $roundtrip.items[0].updated -ceq $later -and
    $roundtrip.items[0].created -ceq $future.items[0].created -and ($roundtrip.items[9].PSObject.Properties.Name -join ',') -ceq 'id,deleted')
Assert-WtTestWorkplanThrows '저장에 쓴 옛 핸들은 다음 저장에 못 쓴다' { Save-WtWorkplan $data.Store $plan -At $later } '다시 읽은 뒤 저장'
$handle = Remove-WtWorkplan $handle -Id $plan.id -At $later
$afterDelete = Get-WtWorkplanStore
Assert-WtTest '삭제 저장: 지운 시각과 rev를 쓰고, 받은 핸들 자료는 그대로 둔다' (
    $afterDelete.Entries[0].State -ceq 'deleted' -and $afterDelete.Items[0].rev -eq 5 -and $afterDelete.Items[0].deleted -ceq $later -and
    $afterDelete.Items[0].title -ceq '제목 수정' -and $null -eq $data.Items[0].deleted)
$handle = Restore-WtWorkplan $afterDelete.Store -Id $plan.id -At $later
$afterRestore = Get-WtWorkplanStore
Assert-WtTest '되살리기: 지운 표시만 풀고 rev를 올린다' (
    $afterRestore.Entries[0].State -ceq 'ok' -and $afterRestore.Items[0].rev -eq 6 -and $null -eq $afterRestore.Items[0].deleted -and
    $afterRestore.Items[0].title -ceq '제목 수정')
Assert-WtTestWorkplanThrows '되살리기: 지우지 않은 계획서는 거부한다' { Restore-WtWorkplan $afterRestore.Store -Id $plan.id -At $later } '되살릴'
Assert-WtTest '저장한 파일: 디스크에 쓴 글을 다시 읽으면 같다' (
    (Get-WtTestWorkplanJson ((Get-WtTestWorkplanFile) | ConvertFrom-Json -Depth 20 -DateKind String).items[0]) -ceq (Get-WtTestWorkplanJson $afterRestore.Items[0]))
$higher = $baseJson.Replace('"schema": 2', '"schema": 3')
Set-WtTestWorkplanFile $higher
$data = Get-WtWorkplanStore
Assert-WtTestWorkplanThrows '높은 schema 파일은 읽기를 거부하고 덮어쓰지 않는다' { Save-WtWorkplan $data.Store $new -At $later } '읽지 못해서'
Assert-WtTest '읽기 거부: 원문을 그대로 보존한다' (
    $data.Store.State -ceq 'error' -and $data.Error -like '*schema 3*' -and (Get-WtTestWorkplanFile) -ceq $higher)
Set-WtTestWorkplanFile '{"schema":2,"items":[]}'
$data = Get-WtWorkplanStore
$handle = Save-WtWorkplan $data.Store $new -At $later
Assert-WtTest '빈 저장소에 새 계획서를 rev 0으로 더한다' (
    $handle.Items.Count -eq 1 -and $handle.Items[0].id -ceq $new.id -and $handle.Items[0].rev -eq 0)

} finally { Remove-WtTestData $test }

# ---- 찾아 바꾸기 --------------------------------------------------------------------------------

$findPlan = Copy-WtItem $new
$findPlan.title = 'SRV-01 교체 {작업일}'; $findPlan.schedule.startDate = '2026-12-04'
$findPlan.fields.author = '예시 A'; $findPlan.fields.target = "SRV-01 / 예시-10`n`nsrv-01-mgmt"; $findPlan.fields.kindText = 'SRV-01'; $findPlan.fields.summary = '{작업일}SRV-01{단계:a1b2} 뒤'
$findPlan.fields.criteria = 'SRV-01 미기동'; $findPlan.fields.deadline = '{현장}'
$findPlan.steps = @(
    [pscustomobject]@{ id = 'a1b2'; phase = '작업'; time = '18:00 SRV-01'; title = 'SRV-01 백업'; who = "SRV-01 담당`n{작업일} 담당"; note = '모르는 칸'
        lines = @([pscustomobject]@{ text = 'ssh SRV-01 "tar {작업일8} SRV-01"'; command = $false; memo = '모르는 줄 칸' }, [pscustomobject]@{ text = '확인' }, [pscustomobject]@{ text = '' }, [pscustomobject]@{ text = 'SRV-01.예시-10' }) },
    [pscustomobject]@{ id = 'b2c3'; phase = '작업'; time = ''; title = ''; who = ''; lines = @() })
$findPlan = Copy-WtItem $findPlan
$show = { param($hits) (@(foreach ($h in $hits) { "$($h.Key):$($h.Line):$($h.Start)+$($h.Length)" }) -join ' ') }
$hits = Find-WtWorkplanText $findPlan 'srv-01'
Assert-WtTest '찾기 순서, 여러 줄과 자리표 제외' (
    ($hits.Field -join ',') -ceq 'title,target,target,summary,kindText,title,time,who,lines,lines,lines,criteria' -and
    (& $show (Find-WtWorkplanText $findPlan 'SRV-01' -CaseSensitive)) -cnotlike '*target:2*' -and
    (& $show (Find-WtWorkplanText $findPlan '작업일')) -ceq 'title:0:11+3 steps/a1b2/who:1:1+3' -and
    (Find-WtWorkplanText $findPlan '단계').Count -eq 0 -and (Find-WtWorkplanText $findPlan '').Count -eq 0) (& $show $hits)
Assert-WtTest '정규식의 빈 일치와 자리표를 넘는 일치는 제외한다' (
    (Find-WtWorkplanText $findPlan 'x*' -RegexMode).Count -eq 0 -and
    (& $show ((Find-WtWorkplanText $findPlan 'SRV-01.*' -RegexMode) | Where-Object Key -CEQ 'summary')) -ceq 'summary:0:5+6' -and
    (& $show ((Find-WtWorkplanText $findPlan 'SRV-01[\s\S]*' -RegexMode) | Where-Object Key -CEQ 'summary')) -ceq '')
Assert-WtTestWorkplanThrows '찾기: 틀린 식은 .NET 오류를 그대로 올린다' { Find-WtWorkplanText $findPlan '(' -RegexMode } 'Not enough )'
$slow = Copy-WtItem $findPlan; $slow.steps[0].lines[0].text = 'a' * 40 + '!'
$timedOut = $false
try { [void](Find-WtWorkplanText $slow '(a+)+$' -RegexMode -Milliseconds 100) } catch { $inner = $_.Exception; while ($inner.InnerException) { $inner = $inner.InnerException }; $timedOut = $inner -is [Text.RegularExpressions.RegexMatchTimeoutException] }
Assert-WtTest '찾기: 오래 걸리는 식은 시간 한도에서 멈춘다' $timedOut
$beforeJson = Get-WtTestWorkplanJson $findPlan
$done = Set-WtWorkplanText $findPlan $hits 'SRV-010'
$doneStep = $done.Plan.steps[0]
Assert-WtTest '바꾸기는 명령 표시, 모르는 칸과 원본을 보존한다' (
    $done.Changed -eq 12 -and $done.Skipped -eq 0 -and $done.Plan.fields.kindText -ceq 'SRV-010' -and
    $doneStep.title -ceq 'SRV-010 백업' -and $doneStep.time -ceq '18:00 SRV-010' -and $doneStep.who -ceq "SRV-010 담당`n{작업일} 담당" -and $doneStep.note -ceq '모르는 칸' -and
    $doneStep.lines[0].text -ceq 'ssh SRV-010 "tar {작업일8} SRV-010"' -and $doneStep.lines[0].command -eq $false -and $doneStep.lines[0].memo -ceq '모르는 줄 칸' -and
    (Get-WtTestWorkplanJson $findPlan) -ceq $beforeJson -and (Set-WtWorkplanText $done.Plan (Find-WtWorkplanText $done.Plan 'SRV-010') 'SRV-01').Plan.title -ceq 'SRV-01 교체 {작업일}') "$($done.Changed)/$($done.Skipped)/$($done.Keys -join ' ')"
$regexDone = Set-WtWorkplanText $findPlan (Find-WtWorkplanText $findPlan '예시-(\d+)' -RegexMode) '변경-$1' -RegexMode
$deleted = Set-WtWorkplanText $findPlan (Find-WtWorkplanText $findPlan 'SRV-01' -CaseSensitive) ''
$same = Set-WtWorkplanText $findPlan (Find-WtWorkplanText $findPlan 'srv-01') 'SRV-01'
$none = Set-WtWorkplanText $findPlan (Find-WtWorkplanText $findPlan 'SRV-01' -CaseSensitive) 'SRV-01'
$broken = Set-WtWorkplanText $findPlan (Find-WtWorkplanText $findPlan '확인') "가`r`n나"
Assert-WtTest '바꾸기: 정규식 그룹, 빈 글, 바꿀 글의 줄바꿈(빈칸으로 잇기), 이미 같은 글은 세지 않는다' (
    $regexDone.Changed -eq 2 -and $regexDone.Plan.fields.target -ceq "SRV-01 / 변경-10`n`nsrv-01-mgmt" -and $regexDone.Plan.steps[0].lines[3].text -ceq 'SRV-01.변경-10' -and
    $deleted.Plan.title -ceq ' 교체 {작업일}' -and $same.Changed -eq 1 -and $same.Plan.fields.target -ceq "SRV-01 / 예시-10`n`nSRV-01-mgmt" -and $none.Changed -eq 0 -and [object]::ReferenceEquals($none.Plan, $findPlan) -and -not $none.Keys.Count -and
    $broken.Plan.steps[0].lines[1].text -ceq '가 나') "$($regexDone.Changed)|$($same.Changed)|$($none.Changed)|$($broken.Plan.steps[0].lines[1].text)"
# 자리표가 새로 생기거나 깨지는 곳은 그대로 둔다
$risky = Copy-WtItem $findPlan
$risky.fields.summary = 'X X'; $risky.fields.purpose = 'Y{작업일} Y 뒤'; $risky.fields.prepare = '작업일8} 값'; $risky.title = 'X'
$made = Set-WtWorkplanText $risky (Find-WtWorkplanText $risky 'X' -CaseSensitive) '{작업일}'
$draft = Set-WtWorkplanText $risky (Find-WtWorkplanText $risky 'X' -CaseSensitive) '{1단계}'
$hurt = Set-WtWorkplanText $risky (Find-WtWorkplanText $risky 'Y' -CaseSensitive) '$'
$edge = Set-WtWorkplanText $risky (Find-WtWorkplanText $risky '작업일8') '{작업일8'
Assert-WtTest '바꾸기: 자리표(고치는 칸의 {n단계}도)가 새로 생기거나 깨지는 곳은 그대로 두고 수를 알린다. 자리표를 쓰지 않는 제목은 바꾼다' (
    $made.Changed -eq 1 -and $made.Skipped -eq 2 -and $made.Plan.fields.summary -ceq 'X X' -and $made.Plan.title -ceq '{작업일}' -and ($made.Keys -join ' ') -ceq 'title' -and
    $draft.Skipped -eq 2 -and $draft.Plan.fields.summary -ceq 'X X' -and
    $hurt.Changed -eq 1 -and $hurt.Skipped -eq 1 -and $hurt.Plan.fields.purpose -ceq 'Y{작업일} $ 뒤' -and $edge.Skipped -eq 1 -and $edge.Changed -eq 0) "$($made.Changed)/$($made.Skipped) $($draft.Skipped) $($hurt.Changed)/$($hurt.Skipped)/$($hurt.Plan.fields.purpose) $($edge.Skipped)/$($edge.Changed)"

# ---- 크기 기준 --------------------------------------------------------------------------------

$large = Copy-WtItem $new
$large.schedule.startDate = '2026-12-04'
$sample = @('ssh SRV-01', 'awk ''{print $1}''', '작업 자료 2026-12-04 (목)', '장비 {현장}', '2단계 확인',
    '확인 [   ]', '명령어 {단계:000001}', '조치 → 확인', '파일 job_{작업일8}.log', '확인 2026년 12월 3일')
$large.steps = @(for ($i = 1; $i -le 60; $i++) {
    [pscustomobject]@{ id = $i.ToString('x6'); phase = '작업'; time = ''; title = '장비 점검'; who = '예시 A'
        lines = @(foreach ($text in $sample) { [pscustomobject]@{ text = $text } }) }
})
$issues = @(Find-WtWorkplanIssues $large -Today $today)
$hits = Find-WtWorkplanText $large 'SRV-01'
$regexHits = Find-WtWorkplanText $large 'SRV-\d+' -RegexMode
Assert-WtTest '60단계 600줄에서 전체 검사와 찾기' (
    $issues.Count -eq 368 -and $hits.Count -eq 60 -and $regexHits.Count -eq 60) "$($issues.Count)"

# ---- 일정, 동적 표와 복사 이력
Assert-WtTest '두 참여 행과 빈 확장 항목' (
    $new.people.Count -eq 2 -and ($new.people.role -join '|') -ceq '내부 담당|협력업체' -and $new.fields.status -ceq '계획' -and
    !$new.fields.externalImpact -and !$new.extra.custom.Count -and !$new.impacts.Count -and !$new.tests.Count)
$day = [datetime]'2026-12-31'
Assert-WtTest '연도 생략, 시작일과 가까운 이전 해, 다음 해' (
    (ConvertFrom-WtWorkplanDateInput '1/1' $day).Date.Year -eq 2027 -and
    (ConvertFrom-WtWorkplanDateInput '12-30' -AnchorDate '2027-01-02').Date.Year -eq 2026 -and
    (ConvertFrom-WtWorkplanDateInput '0101' -AnchorDate $day).Date.Year -eq 2027 -and
    !(ConvertFrom-WtWorkplanDateInput '20260229' $day).Date)
$clocks = @(foreach ($raw in '9','900','0900','9:00','09:00','00:00','23:59') { ConvertFrom-WtWorkplanTimeInput $raw })
Assert-WtTest '시각 정규화와 범위' (
    ($clocks -join ',') -ceq '09:00,09:00,09:00,09:00,09:00,00:00,23:59' -and
    !@(foreach ($raw in '9:','24:59','25:00','23:60','2400') { if ($null -ne (ConvertFrom-WtWorkplanTimeInput $raw)) { $raw } }).Count)
$plan = Copy-WtItem $base
$plan.schedule = [pscustomobject]@{startDate='2026-12-26';startTime='22:00';endDate='2026-12-27';endTime='06:00';preDate='2026-12-25'}
$when = Get-WtWorkplanScheduleInfo $plan '2026-12-27'
Assert-WtTest '진행 중인 다일 작업은 종료일까지 예정에 남는다' (
    $when.State -eq 'active' -and $when.EffectiveEndDate -eq [datetime]'2026-12-27' -and
    (Get-WtWorkplanGroup $plan '2026-12-27') -eq 'upcoming' -and (Get-WtWorkplanGroup $plan '2026-12-28') -eq 'past' -and
    (Get-WtWorkplanScheduleInfo $plan '2026-12-25').State -eq 'upcoming')
$match = @(Find-WtWorkplanIssues $plan '2026-12-26' | Where-Object Check -eq '작업 일시')
Assert-WtTest '주말을 경고 하나로 요약' ($match.Count -eq 1 -and $match[0].Text -ceq '휴무일 포함 2일')
$step = $plan.steps[1]
$step.time = '00:30, 20분'
$overnight = Resolve-WtWorkplanStepTime $plan $step
$step.time = '18:00, 10분'
$outside = @(Find-WtWorkplanIssues $plan $today | Where-Object Check -eq '단계 시간 범위 밖')
$step.time = '재부팅 직후, 10분'
$free = Resolve-WtWorkplanStepTime $plan $step
Assert-WtTest '자정 뒤 자동 확정, 기간 밖 경고, 자유 글과 사전 작업일' (
    $overnight.Date -eq [datetime]'2026-12-27' -and !$overnight.Explicit -and $outside.Count -eq 1 -and
    $outside[0].Step -ceq $step.id -and $outside[0].Tab -ceq 'steps' -and $free.Kind -ceq 'free' -and $free.Text -ceq $step.time -and
    (Resolve-WtWorkplanStepTime $plan $plan.steps[0]).Date -eq [datetime]'2026-12-25')
$plan.schedule.endDate = $null
$when = Get-WtWorkplanScheduleInfo $plan $today
Assert-WtTest '같은 날 역전과 종료일 기본값' ($when.State -eq 'invalid' -and $when.EffectiveEndDate -eq $when.StartDate -and $when.Errors[0].Field -eq 'endTime')
$plan.schedule.endTime = '22:00'
$plan.schedule.preDate = '2026-12-28'
$issues = @(Find-WtWorkplanIssues $plan $today | Where-Object Check -eq '작업 일시')
Assert-WtTest '같은 시각 경고, 사전일 역전 오류' ($issues[0].Field -eq 'preDate' -and $issues[0].Level -eq 'error' -and $issues[1].Field -eq 'endTime' -and $issues[1].Level -eq 'warning')
$plan.schedule.startDate = $null
$plan.schedule.endDate = '2026-12-29'
$plan.schedule.endTime = ''
$issues = @(Find-WtWorkplanIssues $plan $today | Where-Object Check -eq '작업 일시')
Assert-WtTest '시작일 누락과 한쪽만 적은 일시' (($issues.Field -join ',') -ceq 'startDate,endDate,endTime' -and (Get-WtWorkplanScheduleInfo $plan).State -eq 'missing')
$plan.schedule = [pscustomobject]@{startDate='2026-12-29';startTime='10:00';endDate='2027-01-01';endTime='22:00';preDate='2026-12-28'}
$step.time = '14:00, 20분'
$ambiguous = @(Find-WtWorkplanIssues $plan $today | Where-Object Check -eq '단계 날짜 모호')
Assert-WtTest '후보가 여러 날이면 단계 하나에 경고 하나' ($ambiguous.Count -eq 1 -and $ambiguous[0].Field -eq 'time')
foreach ($raw in '12-29 14:00, 30분','2026-12-29 14:00 ~ 14:30','12/30 00:30') {
    $step.time = $raw
    $resolved = Resolve-WtWorkplanStepTime $plan $step
    Assert-WtTest "명시 일시 $raw" ($resolved.Explicit -and !$resolved.Ambiguous -and !$resolved.OutOfRange -and $resolved.Date.Year -eq 2026)
}
$tokens = '{작업일} {종료일} {종료일8} {사전작업일} {사전작업일8} {단계:3f9a} $' + '{종료일} {{사전작업일}}'
Assert-WtTest '날짜별 자리표와 제목 참조, 이스케이프' (
    ((Split-WtWorkplanText $tokens $plan -StepStyle Title).Text -join '') -ceq ('2026-12-29 2027-01-01 20270101 2026-12-28 20261228 증적 확인 $'+'{종료일} {{사전작업일}}') -and
    ((Split-WtWorkplanText '{종료일}{사전작업일}' $new).Text -join '') -ceq '[작업 일자][사전 작업일]')
$plan.fields.target = '2026-12-28 2026-12-29 2026-12-30 2026-12-31 1월 1일(금)'
$plan.copiedFrom = @{id='abcdef123456';dates=@('2026-12-30','2027-01-01','2025-02-12')}
$issues = @(Find-WtWorkplanIssues $plan $today | Where-Object Field -eq target)
Assert-WtTest '연말 연초의 요일과 이력 중복, 중간 날짜 제외' (
    !@($issues | Where-Object Check -in '요일','다른 날짜','지난 계획서 날짜').Count -and
    (Convert-WtWorkplanIssue $plan $issues).Plan.fields.target -ceq '{사전작업일} {작업일} 2026-12-30 2026-12-31 {종료일}')
$plan.fields.status = '완료'
$plan.extra.requestNo = 'R1'
$step.time = '2027-01-03 12:00'
$child = Copy-WtWorkplan $plan -At $later
Assert-WtTest '복사 이력에 사전일, 전 기간, 명시 단계 날짜, 이전 이력을 한 번씩 보존' (
    ($child.copiedFrom.dates -join ',') -ceq '2026-12-28,2026-12-29,2026-12-30,2026-12-31,2027-01-01,2027-01-03,2025-02-12' -and
    (Get-WtTestWorkplanJson $child.schedule) -ceq (Get-WtTestWorkplanJson $new.schedule) -and $child.fields.status -eq '계획' -and !$child.extra.requestNo -and
    $child.fields.number -ceq '[   ]' -and !$child.builds.Count -and !$child.allowed.Count)
$child.schedule.startDate = '2027-02-01'
$child.fields.number = '2026-12-29 1단계'
$child.fields.target = '20261228 2026-12-29 2026-12-30 20270101'
$issues = @(Find-WtWorkplanIssues $child $today)
$allowed = Set-WtWorkplanAllowed $child @($issues | Where-Object { $_.Field -eq 'target' -and $_.Match -eq '2026-12-29' })
$result = Convert-WtWorkplanIssue $allowed $issues
Assert-WtTest '복사 당시 역할을 지키고 허용, 문서 번호, 중간 날짜는 건너뛴다' (
    $result.Plan.fields.target -ceq '{사전작업일8} 2026-12-29 2026-12-30 {종료일8}' -and $result.Plan.fields.number -ceq $child.fields.number)
$plan.schedule.endDate='2027-08-01'
$plan.steps=@(); $plan.copiedFrom=$null
Assert-WtTest '기간 이력은 60일까지, 사전일 별도' ((Copy-WtWorkplan $plan -At $at).copiedFrom.dates.Count -eq 61)

$rows = Add-WtWorkplanRow $base custom @{key=' 분 류 '; value='표시'}
$added = Add-WtWorkplanRow $rows impacts @{system='표시'}
$edited = Set-WtWorkplanRow $added impacts $added.impacts[-1].id detail '표시'
$removed = Remove-WtWorkplanRow $edited impacts $edited.impacts[-1].id
Assert-WtTest '행 추가, 수정, 삭제는 id를 지키고 원본을 바꾸지 않는다' (
    $added.impacts[-1].id -cmatch '^[0-9a-f]{6}$' -and $added.impacts.Count -eq 2 -and $rows.impacts.Count -eq 1 -and
    !$added.impacts[-1].detail -and $edited.impacts[-1].detail -ceq '표시' -and $removed.impacts.Count -eq 1)
$added = Add-WtWorkplanRow $added tests @{expected='표시'}
$added = Add-WtWorkplanRow $added people @{name='표시'}
$added = Add-WtWorkplanRow $added custom @{value='표시'}
$added = Add-WtWorkplanRow $added tests
$issues = @(Find-WtWorkplanIssues $added $today)
$half = @($issues | Where-Object { $_.Check -eq '빈칸' -and $_.RowId })
Assert-WtTest '정확히 한 칸이 빈 행과 중복 키만 표시한다' (
    ($half.Field -join ',') -ceq 'role,detail,item,key' -and $half[-1].Section -eq 'extra' -and
    !$issues.Where({ $_.Field -in 'externalImpact','notes','contacts' }).Count -and
    $issues.Where({ $_.Check -eq '사용자 항목 중복' }).Count -eq 1)
$added.fields.target='표시'
$added.fields.env='표시'
$added.steps[0].title='표시'
$added.extra.locationText='표시'
$added.fields.criteria='표시'
$hits = Find-WtWorkplanText $added '표시'
$swapped = Copy-WtItem $added
[array]::Reverse($swapped.people)
$done = Set-WtWorkplanText $swapped $hits '변경'
Assert-WtTest '찾기와 바꾸기는 탭 순서와 행 id를 따른다' (
    ($hits.Field -join ',') -eq 'target,name,env,title,system,expected,criteria,locationText,value,value' -and
    $hits[1].RowId -ceq $added.people[-1].id -and $hits[3].Step -ceq $added.steps[0].id -and
    $done.Changed -eq 10 -and $done.Plan.people[0].name -ceq '변경' -and $done.Plan.extra.custom[-1].value -ceq '변경')
$added.tests[0].item = '백업 확인'
$added.tests[1].item = '  데이터  이관 확인 '
$added.tests[1].expected = ' '
$presets = Add-WtWorkplanTestPresets (Add-WtWorkplanTestPresets $added)
Assert-WtTest '기본 항목 중복 방지와 예상 결과 보완' (
    @(Get-WtWorkplanTestPresets).Count -eq 5 -and $presets.tests.Count -eq 6 -and
    $presets.tests[0].expected -ceq '정상 응답' -and $presets.tests[1].expected.Contains('건수') -and $added.tests[1].expected -ceq ' ')
$mine = Copy-WtItem $base
$theirs = Copy-WtItem $base
$mine.people[0].name='새 이름'; $theirs.people[0].role='업무'
$mine.impacts[0].system='새 대상'; $theirs.impacts[0].detail='새 영향'
$mine.tests[0].item='새 테스트'; $theirs.tests[0].expected='새 결과'
$mine.extra.custom[0].key='새 이름'; $theirs.extra.custom[0].value='새 값'
$mine.extra.downtime='무중단'; $theirs.extra.downtimeText='20분'
$mine.steps[0].title='새 단계'; $theirs.steps[0].who='지원'
$mine.builds=@(@{formatId='other'; n=2; path=$base.builds[0].path})
$mine.allowed=@(@{check='다른 날짜';scope='people';field='name';rowId='000001';text='같음';match='같음'})
$theirs.allowed=@(Copy-WtItem $mine.allowed)
$theirs.allowed[0].rowId='000002'
$merged = Merge-WtWorkplan $base $mine $theirs
$both = $merged.Plan
Assert-WtTest '동적 표별 동시 수정과 허용, 출력 이력 합집합' (
    !$merged.Conflicts.Count -and $both.builds.Count -eq 2 -and $both.allowed.Count -eq 2 -and
    $both.people[0].name -ceq '새 이름' -and $both.people[0].role -ceq '업무' -and
    $both.impacts[0].system -ceq '새 대상' -and $both.impacts[0].detail -ceq '새 영향' -and
    $both.tests[0].item -ceq '새 테스트' -and $both.tests[0].expected -ceq '새 결과' -and
    $both.extra.custom[0].key -ceq '새 이름' -and $both.extra.custom[0].value -ceq '새 값' -and !$both.extra.downtimeText -and
    $both.steps[0].title -ceq '새 단계' -and $both.steps[0].who -ceq '지원')
$theirs.tests = @()
$merged = Merge-WtWorkplan $base $mine $theirs
Assert-WtTest '행 삭제와 수정 충돌 시 수정한 행을 남긴다' (
    $merged.Conflicts[0].RowId -ceq '000004' -and $merged.Plan.tests[0].item -ceq '새 테스트')

$short = Copy-WtItem $base
$short.schedule.endDate = '2026-12-05'
$short.steps[1].time = '12/05 00:30, 20분'
$next = Copy-WtWorkplan $short -At $at
$next.schedule.startDate = '2026-12-12'
$old = @(Find-WtWorkplanIssues $next $today | Where-Object Check -ceq '지난 계획서 날짜')
Assert-WtTest '연도 없이 쓴 단계 날짜도 이력과 대조하고 종료일로 잇는다' (
    $old.Count -eq 1 -and $old[0].Match -ceq '12/05' -and
    (Convert-WtWorkplanIssue $next $old).Plan.steps[1].time -ceq '{종료일} 00:30, 20분')
$next.schedule.endDate = '2026-12-11'
Assert-WtTest '역전된 날짜는 종료일로 안내한다' (
    (Get-WtWorkplanScheduleInfo $next $today).Errors[0].Field -ceq 'endDate')
$next.schedule.endDate = '2027-03-01'
$off = @(Find-WtWorkplanIssues $next $today -IsDayOff { $true } | Where-Object Check -ceq '작업 일시')
Assert-WtTest '긴 기간의 휴무일은 31일까지만 센다' ($off.Count -eq 1 -and $off[0].Text -ceq '휴무일 포함 31일')
$plan = Add-WtWorkplanRow $base tests @{ item='2025-10-02';expected='정상' }
$plan.tests[0].item = '2025-10-02'
$issues = @(Find-WtWorkplanIssues $plan $today | Where-Object Check -ceq '다른 날짜')
$ok = Set-WtWorkplanAllowed $plan $issues[0]
[array]::Reverse($ok.tests)
$remaining = @(Find-WtWorkplanIssues $ok $today | Where-Object Check -ceq '다른 날짜')
Assert-WtTest '동일 문구를 허용한 행만 순서에 관계없이 제외' (
    $remaining.Count -eq 1 -and $remaining[0].RowId -ceq $ok.tests[0].id -and $ok.allowed[0].rowId -ceq $plan.tests[0].id)
$test = New-WtTestData 'workplan-roundtrip'
try {
    $ok.extra.downtime = '무중단'
    $ok.extra.downtimeText = '기존 시간'
    $handle = Save-WtWorkplan (Get-WtWorkplanStore).Store $ok -At $later -Owned
    $readBack = (Get-WtWorkplanStore).Entries[0]
    Assert-WtTest '허용 키와 출력 이력 왕복, 무중단의 숨은 시간 정리와 원본 보존' (
        $readBack.State -eq 'ok' -and !$readBack.Item.extra.downtimeText -and $ok.extra.downtimeText -ceq '기존 시간' -and
        $readBack.Item.allowed[0].rowId -ceq $plan.tests[0].id -and $readBack.Item.builds[0].formatName -ceq '상세 작업계획서')
    $bad = Copy-WtItem $readBack.Item
    $bad.builds[0].path='relative.docx'
    Assert-WtTestWorkplanThrows '출력 경로는 절대 경로만 기록한다' { Save-WtWorkplan (Get-WtWorkplanStore).Store $bad -At $later } '만든 문서'
} finally { Remove-WtTestData $test }
