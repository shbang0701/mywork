<#
.SYNOPSIS
    셸 · 저장의 안정성을 임시 데이터로 검사한다: 중복 실행 차단 · 설정 저장 실패 · 저장 실패 때 묻는 흐름 · 끝내기 전 탭이 묻기(순서 · 겹침 없음) · 예전 WinForms 종료 저장.

.DESCRIPTION
    묻는 흐름은 가짜 탭을 등록해서 본다. 탭마다의 저장 실패 · 조회 취소는 그 탭 폴더의 검사(addons\<이름>\Test-*.ps1)가 맡는다.
    tests\Test-Core.ps1이 돌린다. 혼자 돌려도 된다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/tests/Test-Reliability.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot 'TestKit.ps1')
Import-WtTestCore
$test = New-WtTestData 'reliability'
# 저장 모듈의 알림 창은 처음부터 바꿔 둔다 (쓰기 실패 검사가 실제 알림 창을 띄우지 않게). 알린 글만 모은다
& (Get-Module Storage) { $script:testTold = [System.Collections.Generic.List[string]]::new(); function script:Show-WtMessage { param($Text, $Title, $Icon) $script:testTold.Add($Text) } }
$held = $null; $instance = $null; $legacyForm = $null
$shellModule = Get-Module Shell

try {
    # 다른 프로세스도 같은 데이터 폴더를 열 수 없어야 한다.
    $child = Join-Path $test.Root 'lock-child.ps1'
    @'
param($Source, $App)
Import-Module (Join-Path (Split-Path $Source) 'Work.psm1') -Force -DisableNameChecking
Import-Module $Source -Force -DisableNameChecking
Set-WtAppRoot $App
try { [void](Get-WtDataRoot) } catch { exit 5 }
try { $lease = Open-WtDataLock; $lease.Dispose(); exit 0 } catch { exit 23 }
'@ | Set-Content -LiteralPath $child -Encoding utf8
    $instance = Open-WtDataLock
    & pwsh -NoProfile -NonInteractive -File $child (Join-Path $root 'core/Storage.psm1') $test.App
    Assert-WtTest '안정성: 다른 프로세스의 같은 데이터 폴더 실행을 막는다' ($LASTEXITCODE -eq 23)
    $instance.Dispose(); $instance = $null
    & pwsh -NoProfile -NonInteractive -File $child (Join-Path $root 'core/Storage.psm1') $test.App
    Assert-WtTest '안정성: 잠금 파일이 남아도 종료 뒤 다시 실행할 수 있다' ($LASTEXITCODE -eq 0)

    Set-WtSetting 'test.mode' 'edit'
    $held = [System.IO.File]::Open((Get-WtSettingsPath), 'Open', 'Read', 'Read')
    # 바로 실패해도 늦은 실패와 같은 길: 예외 없이 그 값을 앱이 가지고 있고(다시 읽어도 나온다), 쓰지 못한 내용으로 남는다
    $threw = $false
    try { Set-WtSetting 'test.mode' 'preview' } catch { $threw = $true }
    Initialize-WtSettings
    Assert-WtTest '안정성: 설정을 바로 저장하지 못해도 그 값을 앱이 가지고 있고(다시 읽어도 나옴) 쓰지 못한 내용으로 남는다' (
        -not $threw -and (Get-WtSetting 'test.mode') -eq 'preview' -and @(Get-WtDataUnsaved).Count -eq 1 -and (Get-WtDataWriteStatus (Get-WtSettingsPath)).State -eq 'failed')
    $held.Dispose(); $held = $null
    Resume-WtDataWrites
    Assert-WtTest '안정성: 잠금이 풀린 뒤 다시 쓰면 파일에 남고 쓰지 못한 내용이 없어진다' (
        ([System.IO.File]::ReadAllText((Get-WtSettingsPath)) | ConvertFrom-Json).values.'test.mode' -eq 'preview' -and -not @(Get-WtDataUnsaved).Count)

    $copy = Join-Path (Get-WtDataRoot) "backup/$([datetime]::Today.ToString('dd'))일/settings.json"
    [System.IO.File]::SetLastWriteTime($copy, [datetime]::Today.AddMonths(-1))
    $before = [System.IO.File]::ReadAllText((Get-WtSettingsPath))
    foreach ($n in 1, 2) { Set-WtSetting 'test.backup' $n; Wait-WtTestWrites }
    Assert-WtTest '안정성: 그날 첫 저장 직전 내용이 날짜 폴더에 한 벌 남고(지난달 것은 덮음) 둘째 저장은 그대로 둔다' ([System.IO.File]::ReadAllText($copy) -ceq $before)
    Write-WtErrorLog '시험' '첫 줄'; Write-WtErrorLog '시험' '둘째 줄'
    Assert-WtTest '안정성: 오류 기록은 때와 자리를 적어 덧붙인다' ([System.IO.File]::ReadAllText((Join-Path (Get-WtDataRoot) 'logs/error.log')) -match '(?s)\d\d:\d\d:\d\d \[시험\]\s+첫 줄.+\[시험\]\s+둘째 줄')

    # 데이터 폴더가 늦게 답하는 저장 (응답 없는 공유 폴더): 실제 쓰기(Write-WtDataFile) 앞에 기다림만 끼운다. 통로 · 상태 바꾸기는 그대로 돈다.
    # 화면은 정한 시간만 기다리고 돌아온다. 그 내용은 받아들인 것이다: 통로가 끝까지 맡고, 그동안 읽으면 그 내용이 나온다.
    # 저장 상태는 시간이 아니라 버전으로 정한다 (받아들인 내용이 파일에 쓰였는지)
    $storage = Get-Module Storage
    $filePath = Get-WtStorePath 'hang-test'
    Write-WtStore -Name 'hang-test' -Items @([ordered]@{ id = 'h0' })
    $gate = New-WtTestGate
    try {
        & $storage {
            $script:testJob = $script:writeJob; $script:testSlow = $script:writeSlowMs
            $script:writeJob = { param($p, $json) $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne(); Write-WtDataFile $p $json }
        }
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $writeError = $null; try { Write-WtStore -Name 'hang-test' -Items @([ordered]@{ id = 'h1' }) } catch { $writeError = $_.Exception }
        $writeMs = $watch.ElapsedMilliseconds
        Set-WtSetting 'test.mode' 'hang'   # 설정은 통로에 맡기고 바로 돌아온다 (앞 쓰기 뒤 차례)
        $state = Get-WtDataWriteState
        Assert-WtTest "안정성: 저장이 늦으면 화면은 잠깐만 기다리고(${writeMs}ms) 실패 없이 돌아오며, 상태는 「쓰는 중」이다" (
            $gate.Entered.WaitOne(0) -and -not $writeError -and (Get-WtDataWriteStatus $filePath).State -eq 'writing' -and $writeMs -lt 1500 -and (Test-WtDataWriting) -and $state.Count -eq 2 -and -not $state.Slow)
        Assert-WtTest '안정성: 저장 중인 파일을 읽으면 저장 중인 내용이 나오고, 표식도 다 쓴 뒤와 같다' (
            (Get-WtStoreItems 'hang-test')[0].id -eq 'h1' -and (Get-WtSetting 'test.mode') -eq 'hang' -and (Test-WtStore 'hang-test') -and
            [System.IO.File]::ReadAllText($filePath) -match '"h0"')
        $firstPendingStamp = Get-WtStoreStamp 'hang-test'
        Assert-WtTest '안정성: 저장 대기 중인 같은 버전의 표식은 반복해서 같고 경로 대소문자는 유지한다' (
            $firstPendingStamp -ceq (Get-WtStoreStamp 'hang-test') -and
            (Get-WtStoreStamp 'HANG-TEST') -ceq $firstPendingStamp.Replace('hang-test.json', 'HANG-TEST.json'))
        # 오래 걸리면(검사에서는 300ms) 「응답 없음」으로 보이지만 실패로 정하지 않는다. 같은 파일을 또 저장해도 바로 돌아온다
        & $storage { $script:writeSlowMs = 300 }
        Start-Sleep -Milliseconds 350; Update-WtWork
        $watch.Restart()
        $againError = $null; try { Write-WtStore -Name 'hang-test' -Items @([ordered]@{ id = 'h2' }) } catch { $againError = $_.Exception }
        $againMs = $watch.ElapsedMilliseconds
        $pendingStamp = Get-WtStoreStamp 'hang-test'
        Assert-WtTest '안정성: 같은 크기의 다음 저장 버전은 새 표식을 쓰며 반복 조회도 같다' (
            $pendingStamp -cne $firstPendingStamp -and $pendingStamp -ceq (Get-WtStoreStamp 'hang-test'))
        $slow = Get-WtDataWriteState
        Assert-WtTest "안정성: 「응답 없음」이 돼도 실패로 정하지 않고, 그동안 저장은 기다리지 않는다 (${againMs}ms)" (
            $slow.Slow -and $slow.Count -eq 3 -and -not $againError -and (Get-WtDataWriteStatus $filePath).State -eq 'writing' -and $againMs -lt 150 -and (Get-WtStoreItems 'hang-test')[0].id -eq 'h2')
        # 답이 오면 통로가 차례대로 마저 쓴다: 마지막 내용이 남고, 늦게 끝났다고 실패로 바뀌지 않는다
        [void]$gate.Gate.Set()
        $watch.Restart()
        while ((Test-WtDataWriting) -and $watch.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        $doc = [System.IO.File]::ReadAllText($filePath) | ConvertFrom-Json
        $settings = [System.IO.File]::ReadAllText((Get-WtSettingsPath)) | ConvertFrom-Json
        Assert-WtTest '안정성: 답이 오면 저장 통로가 마저 써서 마지막 내용이 파일에 남고, 상태는 「저장됨」이다' (
            -not (Test-WtDataWriting) -and $doc.items[0].id -eq 'h2' -and $settings.values.'test.mode' -eq 'hang' -and (Get-WtDataWriteStatus $filePath).State -eq 'saved' -and -not @(Get-WtDataUnsaved).Count)
        Assert-WtTest '안정성: 저장 중에 잰 표식은 다 쓴 뒤 파일에서 잰 표식과 같다 (화면이 괜히 다시 읽지 않게)' ($pendingStamp -eq (Get-WtStoreStamp 'hang-test'))
    } finally {
        & $storage { $script:writeJob = $script:testJob; $script:writeSlowMs = $script:testSlow }
        Remove-WtTestGate $gate
    }
    # 모든 쓰기가 0.6초씩 걸리고 성공하는 폴더 (늦지만 잘 됨): 화면이 기다리는 시간(0.4초)보다 길어도 한 번 쓰이면 「저장됨」이다.
    # 같은 내용을 되풀이해 쓰지 않는다 (시간으로 상태를 정하지 않으므로)
    $slowWrites = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
    [AppDomain]::CurrentDomain.SetData('WtTestWrites', $slowWrites)
    try {
        & $storage { $script:writeJob = { param($p, $json) [System.Threading.Thread]::Sleep(600); [void][AppDomain]::CurrentDomain.GetData('WtTestWrites').Add($p); Write-WtDataFile $p $json } }
        $slowPath = Get-WtStorePath 'slow-test'
        Write-WtStore -Name 'slow-test' -Items @([ordered]@{ id = 's1' })
        $during = (Get-WtDataWriteStatus $slowPath).State
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ($watch.ElapsedMilliseconds -lt 2000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        Assert-WtTest '안정성: 모든 쓰기가 0.6초씩 걸려도 한 번 쓰이면 「저장됨」이고, 같은 내용을 되풀이해 쓰지 않는다' (
            $during -eq 'writing' -and (Get-WtDataWriteStatus $slowPath).State -eq 'saved' -and $slowWrites.Count -eq 1 -and [System.IO.File]::ReadAllText($slowPath) -match '"s1"') "($during → $((Get-WtDataWriteStatus $slowPath).State) · 쓰기 $($slowWrites.Count)번)"
    } finally { & $storage { $script:writeJob = $script:testJob }; [AppDomain]::CurrentDomain.SetData('WtTestWrites', $null) }
    # 저장은 읽기와 다른 통로다: 답 없는 읽기가 작업 수 한도를 채워도 저장은 막히지 않는다
    $gate = New-WtTestGate
    try {
        $max = & (Get-Module Work) { $script:maxJobs }
        $hung = @(for ($i = 0; $i -lt $max; $i++) { Start-WtWork $wtTestHang -Key 'path:\\wt-test\read' -OnDone { } })
        $blocked = $null; try { [void](Start-WtWork { 1 } -OnDone { }) } catch { $blocked = $_.Exception }
        $writeError = $null; try { Write-WtStore -Name 'hang-test' -Items @([ordered]@{ id = 'h3' }) } catch { $writeError = $_.Exception }
        Assert-WtTest "안정성: 답 없는 읽기 ${max}개가 작업 한도를 채워도 저장은 바로 끝난다" (
            $blocked -is [System.InvalidOperationException] -and -not $writeError -and ([System.IO.File]::ReadAllText($filePath) -match '"h3"'))
        Stop-WtWork $hung
    } finally { Remove-WtTestGate $gate }

    # ---- 결과 파일(Start-WtOutputFile): 새 파일만 만들고 있는 파일은 덮지 않는다 ----
    $out = Join-Path $test.Root '결과\작업계획서'
    $outDone = [System.Collections.Generic.List[object]]::new()
    $outEnd = { param($result) $outDone.Add($result) }.GetNewClosure()
    $outBytes = { param([string]$Text) , [System.Text.Encoding]::UTF8.GetBytes($Text) }
    $outWait = { param([int]$Count) $limit = [datetime]::UtcNow.AddSeconds(15); while ($outDone.Count -lt $Count -and [datetime]::UtcNow -lt $limit) { Update-WtWork; Start-Sleep -Milliseconds 10 } }
    [void](Start-WtOutputFile -Folder $out -Stem '작업계획서_점검_20261204_v' -Extension '.docx' -Bytes (& $outBytes '하나') -Context 'a' -WaitMs 5000 -OnDone $outEnd)
    $first = $outDone[0]
    Assert-WtTest '결과 파일: 폴더가 없으면 만들고, 1번으로 다 쓴 뒤 임시 파일 없이 경로 · 번호를 알린다' ($first.Error -ceq '' -and $first.Number -eq 1 -and $first.Context -ceq 'a' -and $first.Path -ceq (Join-Path $out '작업계획서_점검_20261204_v1.docx') -and
        [System.IO.File]::ReadAllText($first.Path) -ceq '하나' -and @(Get-ChildItem -LiteralPath $out -Force).Count -eq 1) "$($first.Error) $($first.Path)"
    foreach ($name in '작업계획서_점검_20261204_v7.DOCX', '작업계획서_점검_20261204_v99.docx.bak', '작업계획서_점검_20261204_v12x.docx', '작업계획서_점검_20261204_v.docx', '작업계획서_다른_20261204_v50.docx') { [System.IO.File]::WriteAllText((Join-Path $out $name), '남의 것') }
    [void][System.IO.Directory]::CreateDirectory((Join-Path $out '작업계획서_점검_20261204_v8.docx'))   # 같은 이름의 폴더도 덮지 않는다
    $outDone.Clear()
    [void](Start-WtOutputFile -Folder $out -Stem '작업계획서_점검_20261204_v' -Extension '.docx' -After 3 -Bytes (& $outBytes '둘') -WaitMs 5000 -OnDone $outEnd)
    [void](Start-WtOutputFile -Folder $out -Stem '작업계획서_점검_20261204_v' -Extension '.docx' -After 20 -Bytes (& $outBytes '셋') -WaitMs 5000 -OnDone $outEnd)
    $others = @(Get-ChildItem -LiteralPath $out -File -Force | Where-Object { $_.Name -notin '작업계획서_점검_20261204_v1.docx', '작업계획서_점검_20261204_v9.docx', '작업계획서_점검_20261204_v21.docx' } | ForEach-Object { [System.IO.File]::ReadAllText($_.FullName) } | Sort-Object -Unique)
    Assert-WtTest '결과 파일: 번호는 폴더의 같은 이름과 이미 쓴 번호 중 큰 것 + 1이고(대소문자 무시, 닮은 이름은 아님), 있는 파일 · 폴더는 그대로다' (
        ($outDone | ForEach-Object Number | Join-String -Separator ',') -ceq '9,21' -and ($others -join ',') -ceq '남의 것' -and [System.IO.File]::ReadAllText($first.Path) -ceq '하나') "$(($outDone | ForEach-Object { "$($_.Number) $($_.Error)" }) -join ' / ') $($others -join ',')"
    # 같은 이름으로 여럿이 한꺼번에: 서로 덮지 않고 번호가 다 다르다
    $race = Join-Path $test.Root '결과\동시'; $outDone.Clear()
    foreach ($n in 1..12) { [void](Start-WtOutputFile -Folder $race -Stem 'x_v' -Extension '.docx' -Bytes (& $outBytes "글 $n") -Context $n -OnDone $outEnd) }
    & $outWait 12
    $raceTexts = @(foreach ($r in $outDone) { if (-not $r.Error) { "$($r.Context)=$([System.IO.File]::ReadAllText($r.Path) -ceq "글 $($r.Context)")" } })
    Assert-WtTest '결과 파일: 같은 이름으로 한꺼번에 써도 번호가 겹치지 않고 서로 덮지 않는다' ($outDone.Count -eq 12 -and @($outDone | Where-Object Error).Count -eq 0 -and @($outDone | ForEach-Object Number | Sort-Object -Unique).Count -eq 12 -and
        @($raceTexts | Where-Object { $_ -like '*=True' }).Count -eq 12 -and @(Get-ChildItem -LiteralPath $race -Force).Count -eq 12) "$(($outDone | ForEach-Object { "$($_.Number)$($_.Error)" }) -join ' ')"
    # 쓰지 못함: 전체 경로가 아님 · 폴더 자리에 파일이 있음 · 이름이 너무 김(임시 파일까지 쓴 뒤 실패)
    $outDone.Clear()
    $blockFile = Join-Path $test.Root '막힘'; [System.IO.File]::WriteAllText($blockFile, '파일')
    foreach ($case in @('상대\폴더', 'x_v'), @($blockFile, 'x_v'), @((Join-Path $blockFile '안'), 'x_v'), @($race, ('긴' * 260))) { [void](Start-WtOutputFile -Folder $case[0] -Stem $case[1] -Extension '.docx' -Bytes (& $outBytes 'z') -WaitMs 5000 -OnDone $outEnd) }
    & $outWait 4
    $leftTemp = @(Get-ChildItem -LiteralPath $race -Force -Filter '~*.tmp')
    Assert-WtTest '결과 파일: 쓰지 못하면 예외 없이 이유를 알리고 있는 파일은 그대로이며, 쓰다 만 임시 파일은 이름을 알린다' ($outDone.Count -eq 4 -and @($outDone | Where-Object { -not $_.Error -or $_.Path }).Count -eq 0 -and $outDone[0].Error -like '저장 폴더의 전체 경로가 아닙니다*' -and
        [System.IO.File]::ReadAllText($blockFile) -ceq '파일' -and @(Get-ChildItem -LiteralPath $race -Filter 'x_v*.docx').Count -eq 12 -and $leftTemp.Count -eq 1 -and $outDone[3].Error.Contains($leftTemp[0].Name)) "$(($outDone | ForEach-Object Error) -join ' / ')"
    # 응답 없는 폴더: 화면은 기다리지 않고, 시간이 지나면 알리며, 늦게 답이 와도 파일이 생기지 않는다. 같은 곳에 남은 일이 있으면 바로 알린다
    $hang = Join-Path $test.Root '결과\느림'; $outDone.Clear()
    $realOutput = & $storage { $script:io.Output }
    $gate = New-WtTestGate
    try {
        & $storage { param($real) $script:outputTimeoutMs = 300; $script:io.Output = "`$given = `$args; `$g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]`$g.Entered.Set(); [void]`$g.Gate.WaitOne(); & {`n$real`n} @given" } $realOutput
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        [void](Start-WtOutputFile -Folder $hang -Stem 'x_v' -Extension '.docx' -Bytes (& $outBytes '늦음') -OnDone $outEnd)
        $startMs = $watch.ElapsedMilliseconds
        [void]$gate.Entered.WaitOne(5000)
        & $outWait 1
        $slow = $outDone[0]
        $watch.Restart(); [void](Start-WtOutputFile -Folder $hang -Stem 'x_v' -Extension '.docx' -Bytes (& $outBytes '또') -WaitMs 5000 -OnDone $outEnd); $againMs = $watch.ElapsedMilliseconds
        Remove-WtTestGate $gate; $gate = $null
        Start-Sleep -Milliseconds 300; Update-WtWork
        $made = @(Get-ChildItem -LiteralPath $hang -Force -ErrorAction SilentlyContinue | Where-Object Name -like '*.docx').Count
        Assert-WtTest "결과 파일: 응답 없는 폴더에서 화면은 기다리지 않고(${startMs}ms) 시간이 지나면 이유를 알리며, 같은 곳은 바로 알리고(${againMs}ms), 늦게 답이 와도 파일이 생기지 않는다" (
            $startMs -lt 300 -and $slow.Error -like '저장 폴더가 응답하지 않습니다*' -and -not $slow.Late -and $outDone.Count -eq 2 -and $outDone[1].Error -like '저장 폴더가 응답하지 않습니다*' -and $againMs -lt 200 -and $made -eq 0) "$(($outDone | ForEach-Object Error) -join ' / ') · 만든 것 $made"
    } finally {
        Remove-WtTestGate $gate
        & $storage { param($real) $script:io.Output = $real; $script:outputTimeoutMs = 30000 } $realOutput
    }

    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 안정성 WPF/WinForms (Windows STA에서만)'; return }

    # ---- 저장하지 못한 내용이 있을 때 묻는 흐름 (가짜 탭) ----
    $pending = [pscustomobject]@{ Saved = $false; Calls = 0 }
    $exitCounter = [pscustomobject]@{ Count = 0 }
    Register-WtAddon -Id 'test-pending' -Title '가짜' -Order 1 -NewView { [System.Windows.Controls.Border]::new() } `
        -SavePending { $pending.Calls++; $pending.Saved }.GetNewClosure()
    Register-WtAddon -Id 'test-other' -Title '다른' -Order 2 -NewView { [System.Windows.Controls.Border]::new() }
    Register-WtAddon -Id 'test-cleanup' -Title '정리' -Order 3 -NewView { [System.Windows.Controls.Border]::new() } `
        -OnExit { $exitCounter.Count++ }.GetNewClosure()
    # UI 알림창 · 확인창만 바꾼다. 저장 확인 · 전환 · 종료는 실제 함수를 실행한다. 확인창의 대답은 차례로 정해 두고, 없으면 [취소]
    & $shellModule {
        function script:Show-WtMessage { param($Text, $Title, $Kind) }
        function script:Show-WtError { param($ErrorRecord, $Action) }
        $script:testChoices = [System.Collections.Generic.Queue[string]]::new(); $script:testAsked = @()
        function script:Show-WtPendingChoice { param($Purpose, $Title) $script:testAsked += $Purpose; if ($script:testChoices.Count) { $script:testChoices.Dequeue() } else { 'cancel' } }
        # 저장 중 창: 무엇을 물었는지 적고, 검사가 정한 대답 코드를 돌린다 (그 안에서 문을 열어 저장을 끝낼 수 있다)
        $script:testWriting = @(); $script:testWritingAnswer = { 'cancel' }
        function script:Show-WtWritingChoice { param($Purpose, [switch]$NoCancel) $script:testWriting += "$Purpose$(if ($NoCancel) { '!' })"; & $script:testWritingAnswer }
    }
    $gatedWrite = { param($p, $json) $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne(); Write-WtDataFile $p $json }
    # 문을 열고 저장 통로가 빌 때까지 거둔다. 그 뒤 'done'
    $finishWrites = {
        [void][AppDomain]::CurrentDomain.GetData('WtTestGate').Gate.Set()
        $w = [System.Diagnostics.Stopwatch]::StartNew()
        while ((Test-WtDataWriting) -and $w.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        if (Test-WtDataWriting) { 'cancel' } else { 'done' }
    }
    $savedMode = { ([System.IO.File]::ReadAllText((Get-WtSettingsPath)) | ConvertFrom-Json).values.'test.mode' }
    $allowed = & $shellModule { $script:frame = [pscustomobject]@{ Continue = $true }; Stop-WtApp }
    Assert-WtTest '안정성: 저장 실패는 끝낼지 묻고, [취소]면 정리 처리 전에 종료를 멈춘다' (-not $allowed -and $exitCounter.Count -eq 0 -and (& $shellModule { $script:frame.Continue }) -and (& $shellModule { $script:testAsked -join ',' }) -eq 'exit')
    $calls = $pending.Calls
    $allowed = & $shellModule { $script:testAsked = @(); $script:testChoices.Enqueue('retry'); $script:testChoices.Enqueue('cancel'); Stop-WtApp }
    Assert-WtTest '안정성: [다시 시도]는 다시 저장해 보고 실패하면 또 묻는다' (-not $allowed -and (& $shellModule { $script:testAsked.Count }) -eq 2 -and $pending.Calls -eq $calls + 2 -and $exitCounter.Count -eq 0)
    & $shellModule {
        $script:current = 'test-pending'; $script:testAsked = @()
        $script:navButtons = @{ 'test-pending' = @{ Button = [System.Windows.Controls.RadioButton]::new() }; 'test-other' = @{ Button = [System.Windows.Controls.RadioButton]::new() } }
        $script:navButtons['test-other'].Button.IsChecked = $true
    }
    Select-WtPage 'test-other'
    Assert-WtTest '안정성: 저장 실패는 이동할지 묻고, [취소]면 페이지 전환을 멈춘다' ((& $shellModule { $script:current }) -eq 'test-pending' -and (& $shellModule { $script:testAsked -join ',' }) -eq 'switch')
    Assert-WtTest '안정성: 전환을 취소하면 메뉴 선택도 원래 화면으로 돌아간다' ((& $shellModule { $script:navButtons['test-pending'].Button.IsChecked }) -and -not (& $shellModule { $script:navButtons['test-other'].Button.IsChecked }))
    & $shellModule { $script:ui = @{ PageHost = [System.Windows.Controls.ContentControl]::new() }; $script:testChoices.Enqueue('proceed') }
    Select-WtPage 'test-other'
    Assert-WtTest '안정성: [이동]을 고르면 저장하지 못했어도 화면을 옮긴다' ((& $shellModule { $script:current }) -eq 'test-other')
    $askedBefore = & $shellModule { $script:testAsked.Count }
    Assert-WtTest '안정성: 저장할 것이 없는 화면을 떠날 때는 묻지 않는다' ((& $shellModule { Save-WtPendingChanges -Purpose switch -Only 'test-other' }) -and (& $shellModule { $script:testAsked.Count }) -eq $askedBefore)
    & $shellModule { $script:current = 'test-pending'; $script:ui = $null }
    $pending.Saved = $true
    $nestedOption=@{ rows=@('one'); flag=$false }
    Set-WtSetting 'test.nested' $nestedOption -Deferred
    $nestedOption.rows[0]='changed'; $nestedOption.flag=$true
    Flush-WtDeferredWrites; Wait-WtTestWrites
    $fixedOption=(Read-WtJsonFile (Get-WtSettingsPath)).values.'test.nested'
    Assert-WtTest '지연 저장 · 예약 뒤 원래 배열을 고쳐도 제출한 스냅샷은 그대로' (
        $fixedOption.rows -is [array] -and $fixedOption.rows[0] -ceq 'one' -and !$fixedOption.flag)
    Set-WtSetting 'test.deferred' 'first' -Deferred
    Set-WtSetting 'test.deferred' 'second' -Deferred
    $deferredStatus=Get-WtDataWriteStatus (Get-WtSettingsPath)
    Assert-WtTest '지연 저장 · 메모리에 즉시 반영하고 두 번 바꿔도 대기 하나' (
        (Get-WtSetting 'test.deferred') -ceq 'second' -and $deferredStatus.State -eq 'writing' -and
        (Get-WtDataWriteState).Count -eq 1 -and (Read-WtJsonFile (Get-WtSettingsPath)).values.'test.deferred' -ceq 'second')
    Set-WtSetting 'test.immediate' 3
    Wait-WtTestWrites
    $merged=[IO.File]::ReadAllText((Get-WtSettingsPath)) | ConvertFrom-Json
    Assert-WtTest '일반 저장이 같은 파일의 예약까지 포함한다' ($merged.values.'test.immediate' -eq 3 -and $merged.values.'test.deferred' -ceq 'second')
    & $shellModule {
        $script:testWritingAnswer = {
            $script:flushed=& (Get-Module Storage) { $script:writeCurrent -and !$script:writeQueue.Where({$_.Deferred}).Count }
            [void][AppDomain]::CurrentDomain.GetData('WtTestGate').Gate.Set()
            $until=[datetime]::UtcNow.AddSeconds(10)
            while ((Test-WtDataWriting) -and [datetime]::UtcNow -lt $until) { Update-WtWork; Start-Sleep -Milliseconds 10 }
            if (Test-WtDataWriting) { 'cancel' } else { 'done' }
        }
    }
    $deferGate=New-WtTestGate
    try {
        & $storage { param($job) $script:writeJob=$job } $gatedWrite
        Set-WtSetting 'test.deferred' 'exit' -Deferred
        Assert-WtTest '안정성: 성공한 종료에서만 정리 처리를 실행한다' ((& $shellModule { Stop-WtApp }) -and $exitCounter.Count -eq 1)
    } finally {
        & $storage { $script:writeJob=$script:testJob }
        Remove-WtTestGate $deferGate
    }
    Assert-WtTest '종료 확인 전 제출한 최신 대기 값이 파일에 남는다' (
        (& $shellModule { $script:flushed }) -and ! (Test-WtDataWriting) -and
        ([IO.File]::ReadAllText((Get-WtSettingsPath)) | ConvertFrom-Json).values.'test.deferred' -ceq 'exit')
    & $shellModule { $script:testWritingAnswer={ 'cancel' } }
    # 저장하지 못해도 [끝내기]를 고르면 끝낼 수 있다. 끌 수 없는 상태를 만들지 않는다
    $pending.Saved = $false
    $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testAsked = @(); $script:testChoices.Enqueue('proceed'); Stop-WtApp }
    Assert-WtTest '안정성: 저장하지 못해도 [끝내기]를 고르면 정리하고 끝낸다' ($allowed -and $exitCounter.Count -eq 2 -and -not (& $shellModule { $script:frame.Continue }) -and (& $shellModule { $script:testAsked -join ',' }) -eq 'exit')

    # ---- 끝내기 전에 탭이 묻기(Register-WtAddon -ConfirmExit, 가짜 탭) ----
    # 순서: 탭 묻기 → 저장 통로 마무리(SavePending, 실패면 셸이 묻기) → 쓰지 못한 내용 확인. 탭에서 취소하면 뒤는 묻지 않아 창이 겹치지 않는다.
    # 묻는 동안 또 끝내기가 오면(트레이 종료 등) 겹쳐 묻지 않는다. 물을 것이 없으면 묻지 않는다. 물을 탭의 화면을 먼저 보인다(떠나는 화면의 저장 확인 없이)
    $global:wtExitTrace = [System.Collections.Generic.List[string]]::new()
    $exitAsk = [pscustomobject]@{ Pending = $true; Answer = $false; Nested = $false; NestedResult = $null; PageWhenAsked = $null }
    Register-WtAddon -Id 'test-exit-ask' -Title '묻는 탭' -Order 0 -NewView { [System.Windows.Controls.Border]::new() } -ConfirmExit @{
        Pending = { $exitAsk.Pending }.GetNewClosure()
        Confirm = {
            $global:wtExitTrace.Add('탭')
            $exitAsk.PageWhenAsked = & (Get-Module Shell) { $script:current }
            if ($exitAsk.Nested) { $exitAsk.NestedResult = & (Get-Module Shell) { Stop-WtApp } }
            $exitAsk.Answer
        }.GetNewClosure()
    }
    & $shellModule { function script:Show-WtPendingChoice { param($Purpose, $Title) $script:testAsked += $Purpose; if ($null -ne $global:wtExitTrace) { $global:wtExitTrace.Add("셸:$Purpose") }; if ($script:testChoices.Count) { $script:testChoices.Dequeue() } else { 'cancel' } } }
    $exitTry = { param([bool]$Answer, [bool]$Nested = $false)
        $exitAsk.Answer = $Answer; $exitAsk.Nested = $Nested; $exitAsk.NestedResult = $null; $exitAsk.PageWhenAsked = $null; $global:wtExitTrace.Clear()
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testAsked = @(); Stop-WtApp }
        "$allowed|$($global:wtExitTrace -join ',')"
    }
    try {
        $pending.Saved = $false   # 저장 통로 마무리가 실패해 셸이 묻는 상태
        $calls = $pending.Calls; $exits = $exitCounter.Count
        $cancelled = & $exitTry $false
        $cancelState = "$($pending.Calls - $calls)|$($exitCounter.Count - $exits)|$(& $shellModule { $script:frame.Continue })"
        $nested = & $exitTry $false $true
        $nestedResult = $exitAsk.NestedResult
        $proceedThenShell = & $exitTry $true
        Assert-WtTest '안정성: 끝내기 전에 탭이 먼저 묻고, [취소]면 저장 마무리 · 셸 확인 · 정리 없이 멈추며, 묻는 중 또 끝내기가 와도 겹쳐 묻지 않는다' (
            $cancelled -ceq 'False|탭' -and $cancelState -ceq '0|0|True' -and $nested -ceq 'False|탭' -and $nestedResult -is [bool] -and -not $nestedResult -and
            $proceedThenShell -ceq 'False|탭,셸:exit') "$cancelled / $cancelState / $nested / 겹친 끝내기 $nestedResult / $proceedThenShell"
        $pending.Saved = $true
        $exitAsk.Pending = $false
        $quiet = & $exitTry $false
        $exitAsk.Pending = $true
        $proceed = & $exitTry $true
        Assert-WtTest '안정성: 물을 것이 없는 탭은 묻지 않고 끝내고, 탭이 끝내도 된다고 하면 이어서 저장 마무리 · 정리하고 끝낸다' ($quiet -ceq 'True|' -and $proceed -ceq 'True|탭') "$quiet / $proceed"
        # 물을 탭 화면을 먼저 보인다: 떠나는 화면(저장 실패 중)의 이동 확인은 묻지 않는다(그 저장은 바로 뒤 끝내기 저장 단계가 묻는다)
        & $shellModule { $script:ui = @{ PageHost = [System.Windows.Controls.ContentControl]::new() }; $script:current = 'test-pending'; $script:navButtons = @{} }
        $pending.Saved = $false
        $shown = & $exitTry $false
        Assert-WtTest '안정성: 끝내기 전에 물을 탭 화면을 보이되 떠나는 화면의 이동 확인은 건너뛰고, [취소]면 그 화면에 머문다' (
            $shown -ceq 'False|탭' -and $exitAsk.PageWhenAsked -ceq 'test-exit-ask' -and (& $shellModule { $script:current }) -ceq 'test-exit-ask') "$shown / 물을 때 화면 $($exitAsk.PageWhenAsked)"
    } finally {
        & $shellModule { $script:ui = $null; $script:current = 'test-pending'; $script:exiting = $false }
        & (Get-Module Addons) { param($i) for ($n = $script:addons.Count - 1; $n -ge 0; $n--) { if ($script:addons[$n].Id -ceq $i) { $script:addons.RemoveAt($n) } } } 'test-exit-ask'
        Remove-Variable wtExitTrace -Scope Global -ErrorAction SilentlyContinue
        $pending.Saved = $false
    }

    # ---- 저장 통로에 아직 파일에 쓰이지 않은 내용이 있을 때 (데이터 폴더가 늦게 답하거나 늦게 실패함) ----
    # 실제 저장 통로 · 버전 · 셸 흐름을 그대로 돌리고 대답 창만 바꾼다
    $exitWrite = [pscustomobject]@{ On = $false }
    Register-WtAddon -Id 'test-exit-write' -Title '정리 저장' -Order 4 -NewView { [System.Windows.Controls.Border]::new() } `
        -OnExit { if ($exitWrite.On) { Set-WtSetting 'test.mode' 'exit-drop' } }.GetNewClosure()
    $pending.Saved = $true
    # 화면을 옮길 때: 쓰는 중이어도 묻지 않는다 (내용은 통로가 가지고 있고, 떠나는 화면도 그대로다)
    $gate = New-WtTestGate
    try {
        & $storage { param($j) $script:writeJob = $j } $gatedWrite
        Set-WtSetting 'test.mode' 'switch-wait'
        & $shellModule { $script:testAsked = @(); $script:testWriting = @(); $script:testWritingAnswer = { 'cancel' } }
        $moved = & $shellModule { Save-WtPendingChanges -Purpose switch -Only 'test-pending' }
        $wasWriting = Test-WtDataWriting
        [void](& $finishWrites)
        Assert-WtTest '안정성: 화면을 옮길 때는 쓰는 중이어도 묻지 않고, 내용은 저장 통로가 마저 쓴다' (
            $moved -and $wasWriting -and (& $shellModule { $script:testAsked.Count }) -eq 0 -and (& $shellModule { $script:testWriting.Count }) -eq 0 -and (& $savedMode) -eq 'switch-wait')
    } finally {
        & $storage { $script:writeJob = $script:testJob }
        Remove-WtTestGate $gate
    }
    # 끝낼 때(정리 전): 쓰는 중이면 끝날 때까지 기다리는 창. [취소]면 정리하지 않고 머물고, 저장이 끝나면 이어서 끝낸다
    $gate = New-WtTestGate
    try {
        & $storage { param($j) $script:writeJob = $j } $gatedWrite
        Set-WtSetting 'test.mode' 'exit-wait'
        $exits = $exitCounter.Count
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testWriting = @(); $script:testWritingAnswer = { 'cancel' }; Stop-WtApp }
        Assert-WtTest '안정성: 끝낼 때 쓰는 중이면 기다리는 창을 띄우고, [취소]면 정리하지 않고 머문다' (
            -not $allowed -and $exitCounter.Count -eq $exits -and (& $shellModule { $script:testWriting -join ',' }) -eq 'exit' -and (Test-WtDataWriting))
        $allowed = & $shellModule { param($a) $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testWriting = @(); $script:testWritingAnswer = $a; Stop-WtApp } $finishWrites
        Assert-WtTest '안정성: 기다리는 창에서 저장이 끝나면 이어서 끝낸다 (쓰는 중인 내용을 버리지 않는다)' (
            $allowed -and $exitCounter.Count -eq $exits + 1 -and (& $shellModule { $script:testWriting -join ',' }) -eq 'exit' -and (& $savedMode) -eq 'exit-wait')
        # 정리(OnExit) 중에 시작한 저장: 취소 없이 기다린다. 창을 그냥 닫으면 다시 묻고, [저장을 기다리지 않고 끝내기]를 고를 때만 버린다
        & $storage { param($j) $script:writeJob = $j } $gatedWrite
        [void]$gate.Gate.Reset()
        $exitWrite.On = $true
        $answers = [System.Collections.Generic.Queue[string]]::new(); $answers.Enqueue('cancel'); $answers.Enqueue('proceed')
        $answer = { $answers.Dequeue() }.GetNewClosure()
        $allowed = & $shellModule { param($a) $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testWriting = @(); $script:testWritingAnswer = $a; Stop-WtApp } $answer
        Assert-WtTest '안정성: 정리 중에 시작한 저장도 기다리고, 창을 닫으면 다시 묻고, [저장을 기다리지 않고 끝내기]를 고를 때만 버린다' (
            $allowed -and (& $shellModule { $script:testWriting -join ',' }) -eq 'exit!,exit!' -and -not (Test-WtDataWriting) -and (& $savedMode) -eq 'exit-wait')
    } finally {
        $exitWrite.On = $false
        & $storage { $script:writeJob = $script:testJob }
        Remove-WtTestGate $gate
    }
    # 늦게 실패한 저장(화면은 이미 넘어감): 그 내용을 앱이 가지고 있고(다시 읽어도 나온다) 한 번 알린다.
    # 끝내기 전에 묻고, [다시 시도]는 가지고 있던 내용을 다시 써서 저장한 뒤 끝낸다
    $gate = New-WtTestGate
    try {
        # 앞 검사에서 미뤄 둔 알림을 먼저 돌리고 비운다
        [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{ }, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        & $storage {
            $script:testTold.Clear()
            $script:writeJob = { param($p, $json) [void][AppDomain]::CurrentDomain.GetData('WtTestGate').Gate.WaitOne(); throw [System.IO.IOException]::new('검사용 쓰기 실패') }
        }
        Set-WtSetting 'test.mode' 'late-fail'
        [void]$gate.Gate.Set()
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ((Test-WtDataWriting) -and $watch.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{ }, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)   # 미뤄 둔 알림을 돌린다
        & $storage { $script:writeJob = $script:testJob }
        $told = @(& $storage { $script:testTold })
        Initialize-WtSettings
        $unsaved = @(Get-WtDataUnsaved)
        Assert-WtTest '안정성: 늦게 실패한 저장은 앱이 내용을 가지고 있고(다시 읽어도 나온다) 한 번 알린다' (
            $told.Count -eq 1 -and $told[0] -like '*settings.json*검사용 쓰기 실패*' -and (Get-WtSetting 'test.mode') -eq 'late-fail' -and
            $unsaved.Count -eq 1 -and $unsaved[0].Name -eq 'settings.json' -and (Get-WtDataWriteStatus (Get-WtSettingsPath)).State -eq 'failed') ($told -join ' / ')
        $exits = $exitCounter.Count
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testAsked = @(); Stop-WtApp }
        Assert-WtTest '안정성: 쓰지 못한 내용이 있으면 끝내기 전에 묻고, [취소]면 정리하지 않고 머문다' (
            -not $allowed -and (& $shellModule { $script:testAsked -join ',' }) -eq 'exit' -and $exitCounter.Count -eq $exits -and @(Get-WtDataUnsaved).Count -eq 1)
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testAsked = @(); $script:testChoices.Enqueue('retry'); Stop-WtApp }
        Assert-WtTest '안정성: [다시 시도]는 가지고 있던 내용을 다시 써서 저장한 뒤 끝낸다' (
            $allowed -and (& $savedMode) -eq 'late-fail' -and -not @(Get-WtDataUnsaved).Count -and (Get-WtDataWriteStatus (Get-WtSettingsPath)).State -eq 'saved' -and $exitCounter.Count -eq $exits + 1)
    } finally {
        & $storage { $script:writeJob = $script:testJob }
        Remove-WtTestGate $gate
    }
    # 쓰기 시작 자체가 실패해도(실행 스레드를 못 만드는 등) 같은 길로 남는다: 다른 파일(설정)의 쓰기가 늦는 동안 차례를 기다린 저장이 시작에서 실패
    # 시작 호출만 바꾼다 (표시가 있을 때만 실패하고, 아니면 원래 Start-WtWork를 부른다)
    $gate = New-WtTestGate
    try {
        & $storage {
            $script:writeJob = { param($p, $json) if ($p -like '*settings.json') { [void][AppDomain]::CurrentDomain.GetData('WtTestGate').Gate.WaitOne() }; Write-WtDataFile $p $json }
            function script:Start-WtWork { if ([AppDomain]::CurrentDomain.GetData('WtTestStartFail')) { throw [System.InvalidOperationException]::new('검사용 시작 실패') }; Work\Start-WtWork @args }
        }
        Set-WtSetting 'test.mode' 'start-a'
        Write-WtStore -Name 'start-fail' -Items @([ordered]@{ id = 'b1' })
        [AppDomain]::CurrentDomain.SetData('WtTestStartFail', $true)
        [void]$gate.Gate.Set()
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ((Test-WtDataWriting) -and $watch.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        [AppDomain]::CurrentDomain.SetData('WtTestStartFail', $null)
        $bPath = Get-WtStorePath 'start-fail'
        Assert-WtTest '안정성: 차례를 기다린 저장이 시작에서 실패해도 그 내용을 가지고 있다 (다시 읽어도 나오고 쓰지 못한 내용으로 남는다)' (
            (Get-WtDataWriteStatus $bPath).State -eq 'failed' -and (Get-WtStoreItems 'start-fail')[0].id -eq 'b1' -and @(Get-WtDataUnsaved).Name -contains 'start-fail.json' -and
            -not [System.IO.Path]::Exists($bPath) -and (& $savedMode) -eq 'start-a')
        $exits = $exitCounter.Count
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; $script:testAsked = @(); $script:testChoices.Enqueue('retry'); Stop-WtApp }
        Assert-WtTest '안정성: 그 내용도 끝내기 전에 묻고, [다시 시도]로 써진 뒤 끝낸다' (
            $allowed -and (& $shellModule { $script:testAsked -join ',' }) -eq 'exit' -and ([System.IO.File]::ReadAllText($bPath) -match '"b1"') -and -not @(Get-WtDataUnsaved).Count -and $exitCounter.Count -eq $exits + 1)
    } finally {
        [AppDomain]::CurrentDomain.SetData('WtTestStartFail', $null)
        & $storage { $script:writeJob = $script:testJob }
        Remove-WtTestGate $gate
    }

    # 끝낼 때: 탭이 남긴 화면 밖 작업이 OS 요청에서 돌아오지 않아도(응답 없는 공유 폴더) 종료 처리는 기다리지 않고 버린다.
    # 그 뒤 앱 전용 프로세스가 실제로 끝나는지는 tests\Test-Core.ps1(Exit-WtOwnProcess)과 tests\Test-Launcher.ps1이 본다
    $gate = New-WtTestGate
    try {
        [void](Start-WtWork $wtTestHang -OnDone { })
        $entered = $gate.Entered.WaitOne(5000)
        $pending.Saved = $true
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $allowed = & $shellModule { $script:exiting = $false; $script:frame = [pscustomobject]@{ Continue = $true }; Stop-WtApp }
        $exitMs = $watch.ElapsedMilliseconds
        Assert-WtTest "안정성: 돌아오지 않는 화면 밖 작업이 남아도 종료 처리는 기다리지 않고 버린다 (${exitMs}ms)" (
            $entered -and $allowed -and $exitMs -lt 500 -and -not (& $shellModule { $script:frame.Continue }) -and (Get-WtWorkInfo).Running -eq 0 -and (Get-WtWorkInfo).Abandoned -ge 1)
    } finally { Remove-WtTestGate $gate }

    # ---- 기존 WinForms도 실제 FormClosing에서 저장 실패를 처리해야 한다: 끝낼지 묻고, [아니요]면 취소한다 ----
    $legacyRoot = Split-Path $root -Parent
    $legacyStorage = Import-Module (Join-Path $legacyRoot 'modules/Storage.psm1') -Force -PassThru
    & $legacyStorage { param($path) $script:dataDir = $path } (Join-Path $test.Root 'legacy-data')
    $instance = Open-WorkToolDataLock
    $blocked = $false
    try { $extra = Open-WorkToolDataLock; $extra.Dispose() } catch { $blocked = $true }
    Assert-WtTest '안정성: 기존 버전도 같은 데이터 폴더의 중복 실행을 막는다' $blocked
    Import-Module (Join-Path $legacyRoot 'modules/UiHelper.psm1') -Force
    $legacyMemo = Import-Module (Join-Path $legacyRoot 'modules/Memo.psm1') -Force -PassThru
    Save-Records memo @([pscustomobject]@{Id='old';Title='old';Body='original';Created='2026-01-01';Updated='2026-01-01'})
    $legacyForm = [System.Windows.Forms.Form]::new()
    # 저장 실패 시 Show()를 호출하는지 검증하되 숨김 검사에서 시험 창을 화면과 작업 표시줄에 노출하지 않는다.
    if ($env:WORKTOOL_TEST_HIDDEN -eq '1') { $legacyForm.Opacity = 0; $legacyForm.ShowInTaskbar = $false }
    $legacyView = New-MemoView
    $legacyForm.Controls.Add($legacyView)
    [void]$legacyForm.Handle; [void]$legacyView.Handle
    & $legacyMemo {
        function script:Show-MemoMessage { param($Text) $script:testShown++ }
        function script:Confirm-MemoDiscard { param($Reason) $script:testAsked++; $script:testAnswer }
        $script:testShown = 0; $script:testAsked = 0; $script:testAnswer = $false
        Show-Memo $script:memos[0]; $script:bodyBox.Text = 'legacy draft'
    }
    $legacyPath = Join-Path $test.Root 'legacy-data/memo.csv'
    $held = [System.IO.File]::Open($legacyPath, 'Open', 'Read', 'Read')
    $closeArgs = [System.Windows.Forms.FormClosingEventArgs]::new('UserClosing', $false)
    $closing = [System.Windows.Forms.Form].GetMethod('OnFormClosing', [Reflection.BindingFlags]'Instance,NonPublic')
    [void]$closing.Invoke($legacyForm, @($closeArgs))
    Assert-WtTest '안정성: 기존 버전 저장 실패 시 끝낼지 묻고 [아니요]면 종료를 취소한다' ($closeArgs.Cancel -and (& $legacyMemo { $script:dirty }) -and (& $legacyMemo { $script:testAsked }) -eq 1)
    & $legacyMemo { $script:testAnswer = $true }
    $closeArgs = [System.Windows.Forms.FormClosingEventArgs]::new('WindowsShutDown', $false)
    [void]$closing.Invoke($legacyForm, @($closeArgs))
    Assert-WtTest '안정성: 기존 버전도 [예]면 저장하지 못해도 끝낸다 (Windows 종료 포함)' (-not $closeArgs.Cancel -and (& $legacyMemo { $script:testAsked }) -eq 2 -and @(Get-Records memo)[0].Body -eq 'original')
    # 트레이로 숨기는 중(메인 창이 이미 취소함)에는 묻지 않고 창을 다시 띄워 알린다.
    $closeArgs = [System.Windows.Forms.FormClosingEventArgs]::new('UserClosing', $true)
    [void]$closing.Invoke($legacyForm, @($closeArgs))
    Assert-WtTest '안정성: 기존 버전 트레이 숨김 중 저장 실패는 묻지 않고 창을 다시 띄워 알린다' ($closeArgs.Cancel -and $legacyForm.Visible -and (& $legacyMemo { $script:testAsked }) -eq 2 -and (& $legacyMemo { $script:testShown }) -eq 1)
    $legacyForm.Hide()
    $held.Dispose(); $held = $null
    $closeArgs = [System.Windows.Forms.FormClosingEventArgs]::new('UserClosing', $false)
    [void]$closing.Invoke($legacyForm, @($closeArgs))
    Assert-WtTest '안정성: 기존 버전도 잠금 해제 후 종료 저장을 재시도한다' (-not $closeArgs.Cancel -and @(Get-Records memo)[0].Body -eq 'legacy draft')
} finally {
    if ($held) { $held.Dispose() }
    if ($instance) { $instance.Dispose() }
    if ($legacyForm) { $legacyForm.Dispose() }
    Remove-WtTestData $test
}
