<#
.SYNOPSIS
    WorkTool 새 버전 검사를 모두 돌린다: 코어 검사 → 탭 모아 보기 → 탭 폴더의 검사 → 안정성 · 실행 파일 검사.

.DESCRIPTION
    - 코어: 코드 검사 · 저장 · 설정 · 탭 목록 · 예전 데이터 가져오기 흐름 · 도움말 · 테마 색 대비 · 마크다운 · 코드 색칠 · Mermaid.
      탭이 필요한 곳은 가짜 탭을 등록해서 본다. 진짜 탭의 동작은 그 탭 폴더의 검사가 맡는다.
    - 탭 모아 보기: 앱처럼 모든 탭을 함께 불러와서 ID · 함수 이름이 겹치지 않는지, 도움말이 모든 탭을 싣는지 본다.
    - 탭 폴더의 검사(addons\<이름>\Test-*.ps1)는 찾아서 돌린다. 탭을 더하거나 빼도 이 파일은 고치지 않는다.
    임시 폴더만 쓰고, 문서\WorkTool 같은 실제 데이터 폴더는 건드리지 않는다. 화면 검사는 Windows STA에서만 한다.
    WORKTOOL_TEST_HIDDEN=1이면 전용 시험 호스트를 보이지 않게 두고 WPF 검사는 유지하며, 실행 파일의 실제 GUI 검사는 제외한다.

.EXAMPLE
    pwsh ./apps/WorkTool/wpf/tests/Test-Core.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param([switch]$NoDesktop)

$ErrorActionPreference = 'Stop'
$global:wtTestNoDesktop = [bool]$NoDesktop   # 이번 검사 프로세스에서만. 창 · 입력 · 전용 프로세스 종료 검사를 뺀다.
$root = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot 'TestKit.ps1')
Import-WtTestCore

$script:failed = 0
function Assert-Wt([string]$Name, [bool]$Ok, $Detail = '') {
    if ($global:wtTestUnexpectedMessage) { throw $global:wtTestUnexpectedMessage }
    if ($Ok) { Write-Host "PASS $Name" } else { Write-Host "FAIL $Name $Detail" -ForegroundColor Red; $script:failed++ }
}
function Get-WtTestJsonCore($Value) { ConvertTo-Json -InputObject $Value -Depth 20 -Compress }

# 검사 준비: New-WtTestData를 빠뜨려도 실제 데이터 폴더(문서\WorkTool)에 쓰지 않는다. 아직 막지 못하면 쓰지 않고 실패한다
$guardTemp = [System.IO.Path]::GetFullPath([System.IO.Path]::GetTempPath())
$guardRoot = Get-WtDataRoot
$guardSafe = $guardRoot.StartsWith($guardTemp, [StringComparison]::OrdinalIgnoreCase)
if ($guardSafe) { Set-WtSetting 'test.guard' 1; Wait-WtTestWrites }
Assert-Wt '검사 준비: 불러오기만 해도 데이터 폴더가 이 프로세스의 임시 자리고, 설정도 거기에 쓴다' (
    $guardSafe -and [System.IO.File]::Exists((Join-Path $guardRoot 'settings.json')) -and (Get-WtSettingsPath).StartsWith($guardRoot, [StringComparison]::OrdinalIgnoreCase)) $guardRoot
Import-WtTestCore
Assert-Wt '검사 준비: 다시 불러와도 같은 임시 자리다' ((Get-WtDataRoot) -ceq $guardRoot) (Get-WtDataRoot)
$guardCode = ". '$(Join-Path $PSScriptRoot 'TestKit.ps1')'; Import-WtTestCore; `$at = Get-WtDataRoot; if (`$at.StartsWith('$guardTemp', [StringComparison]::OrdinalIgnoreCase)) { Set-WtSetting 'test.guard' 1; Wait-WtTestWrites }; `$at"
$guardOne, $guardTwo = foreach ($n in 1, 2) { @(& (Get-Process -Id $PID).Path -NoProfile -Command $guardCode)[-1] }
Assert-Wt '검사 준비: 다른 프로세스의 임시 자리는 따로고, 끝난 프로세스의 것은 다음 검사가 치운다' (
    $guardOne -and $guardOne.StartsWith($guardTemp, [StringComparison]::OrdinalIgnoreCase) -and $guardOne -cne $guardRoot -and $guardTwo -cne $guardOne -and
    -not [System.IO.Directory]::Exists($guardOne) -and [System.IO.Directory]::Exists((Split-Path $guardRoot -Parent))) "$guardOne / $guardTwo"

$test = New-WtTestData 'core'
$wpf = Test-WtTestWpf

try {
    $readProbe = @{ Calls=0 }
    $sameRead = Invoke-WtReadAction {
        $first = @(Get-WtReadValue 'probe' { $readProbe.Calls++; 1; 2 })
        $second = @(Invoke-WtReadAction { Get-WtReadValue 'probe' { $readProbe.Calls++; 3 } })
        ($first -join ',') -ceq '1,2' -and ($second -join ',') -ceq '1,2' -and $readProbe.Calls -eq 1
    }
    $nextRead = @(Invoke-WtReadAction { Get-WtReadValue 'probe' { $readProbe.Calls++; 3 } })
    try { Invoke-WtReadAction { [void](Get-WtReadValue 'probe' { 4 }); throw '동작 실패' } } catch { }
    $released = & (Get-Module Storage) { $null -eq $script:readAction }
    Assert-Wt '동작 자료: 중첩 갱신은 한 번, 다음 동작은 새 계산, 실패 뒤 참조 해제' ($sameRead -and $readProbe.Calls -eq 2 -and $nextRead[0] -eq 3 -and $released)
    # ---- 코드 검사 ----
    # PowerShell 변수는 대소문자를 가리지 않는다. 함수 안에서 $title과 [string]$Title처럼 대소문자만 다른 이름을 쓰면 같은 변수가 된다
    $clash = foreach ($f in (Get-ChildItem $root -Recurse -Include *.psm1, *.ps1)) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
        foreach ($fn in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            $names = @($fn.Body.FindAll({ $args[0] -is [System.Management.Automation.Language.VariableExpressionAst] }, $false) |
                    ForEach-Object { $_.VariablePath.UserPath } | Where-Object { $_ -notmatch ':' })
            $plist = if ($fn.Parameters) { $fn.Parameters } elseif ($fn.Body.ParamBlock) { $fn.Body.ParamBlock.Parameters } else { @() }
            $names += @($plist | ForEach-Object { $_.Name.VariablePath.UserPath })
            $names | Group-Object { $_.ToLowerInvariant() } | Where-Object { @($_.Group | Sort-Object -Unique -CaseSensitive).Count -gt 1 } |
                ForEach-Object { "$($f.Name) $($fn.Name): $(@($_.Group | Sort-Object -Unique -CaseSensitive) -join '/')" }
        }
    }
    Assert-Wt '코드 검사: 함수 안에 대소문자만 다른 변수 이름 없음' (-not $clash) ($clash -join '; ')
    # 화면 날짜는 Format-WtDate 한 곳에서 만들고 / 로 나누지 않는다. 예전 자료를 읽는 형식 목록(Records.psm1)은 표시가 아니라 여기에 걸리지 않는다
    $slashDate = foreach ($f in (Get-ChildItem (Join-Path $root 'core'), (Join-Path $root 'addons') -Recurse -Filter *.psm1)) {
        Select-String -LiteralPath $f.FullName -CaseSensitive -Pattern "(ToString|Format-WtDate|-Format).*['`"][^'`"]*(M|y)'?/'?(M|d)" | ForEach-Object { "$($f.Name):$($_.LineNumber)" }
    }
    Assert-Wt '코드 검사: 날짜를 / 로 나눠 보이는 곳 없음' (-not $slashDate) ($slashDate -join '; ')

    # ---- 화면 밖 작업 (core\Work.psm1) ----
    $sum = Invoke-WtWork { param($a, $b) $a + $b } -ArgumentList 2, 3 -TimeoutMs 5000
    $arr = Invoke-WtWork { param($n) , @(1..$n) } -ArgumentList 3 -TimeoutMs 5000
    $ioError = $null
    try { [void](Invoke-WtWork { param($p) [System.IO.File]::ReadAllText($p) } -ArgumentList (Join-Path $test.Root '없음.txt') -TimeoutMs 5000) } catch { $ioError = $_.Exception }
    Assert-Wt '화면 밖 작업: 결과 · 배열 결과 · 작업 안의 예외를 그대로 올린다' ($sum -eq 5 -and $arr.Count -eq 3 -and $ioError -is [System.IO.FileNotFoundException]) "($sum · $($arr.Count) · $($ioError.GetType().Name))"
    $sta = Invoke-WtWork { [string][System.Threading.Thread]::CurrentThread.GetApartmentState() } -Sta -TimeoutMs 5000
    $listed = Invoke-WtWork { param($p) @(Get-ChildItem -LiteralPath $p).Count } -Session Default -ArgumentList $test.Root -TimeoutMs 5000
    Assert-Wt '화면 밖 작업: STA 스레드 · 기본 명령 세션' ($sta -eq 'STA' -and $listed -ge 1)
    # 응답 없는 공유 폴더 흉내(돌아오지 않는 .NET 대기): 화면 쪽은 정한 시간만 기다리고, 같은 곳은 다시 기다리지 않으며, 끝낼 때는 버린다
    $gate = New-WtTestGate
    try {
        $global:wtTestDone = $null
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        $hung = Start-WtWork $wtTestHang -Key 'path:\\wt-test\hang' -TimeoutMs 300 -OnDone { param($w) $global:wtTestDone = $w.State }
        $startMs = $watch.ElapsedMilliseconds
        $entered = $gate.Entered.WaitOne(5000)
        $waited = Wait-WtWork $hung -Milliseconds 100
        Start-Sleep -Milliseconds 300
        Update-WtWork
        $watch.Restart(); $again = $null
        try { [void](Invoke-WtWork { 1 } -Key 'path:\\wt-test\hang' -TimeoutMs 5000) } catch { $again = $_.Exception }
        $againMs = $watch.ElapsedMilliseconds
        $watch.Restart(); $slow = $null
        try { [void](Invoke-WtWork $wtTestHang -Key 'path:\\wt-test\other' -TimeoutMs 200) } catch { $slow = $_.Exception }
        $slowMs = $watch.ElapsedMilliseconds
        $watch.Restart(); Stop-WtAllWork; $stopMs = $watch.ElapsedMilliseconds
        Assert-Wt "화면 밖 작업: 돌아오지 않는 작업도 시작 · 기다림 · 끝내기는 정한 시간만 쓴다 (시작 ${startMs} · 시간 초과 ${slowMs} · 다시 ${againMs} · 끝내기 ${stopMs}ms)" (
            $entered -and -not $waited -and $startMs -lt 500 -and $global:wtTestDone -eq 'timedout' -and (Test-WtWorkStuck 'path:\\wt-test\hang') -and
            $again -is [System.TimeoutException] -and $againMs -lt 100 -and $slow -is [System.TimeoutException] -and $slowMs -lt 1000 -and $stopMs -lt 100 -and
            (Get-WtWorkInfo).Running -eq 0)
    } finally { Remove-WtTestGate $gate }
    Assert-Wt '화면 밖 작업: 문을 열면 버린 작업도 끝나 치워진다' ((Get-WtWorkInfo).Abandoned -eq 0 -and -not (Test-WtWorkStuck 'path:\\wt-test\hang'))
    # 앱 전용 프로세스: 돌아오지 않는 작업이 남아도 Exit-WtOwnProcess로 끝난다. 부르지 않으면 PowerShell이 그 작업을 기다리느라 끝나지 않는다
    if (-not $NoDesktop) {
    $exitChild = Join-Path $test.Root 'work-exit.ps1'
    Set-Content -LiteralPath $exitChild -Encoding utf8 -Value @"
param([string]`$Mode)
. '$(Join-Path $PSScriptRoot 'TestKit.ps1')'
Import-WtTestCore
`$gate = New-WtTestGate
[void](Start-WtWork `$wtTestHang -OnDone { })
if (-not `$gate.Entered.WaitOne(10000)) { exit 3 }
Stop-WtAllWork
if (`$Mode -eq 'own') { Exit-WtOwnProcess -ScriptPath `$PSCommandPath -ExitCode 7 }
"@
    $exitRuns = @{}
    foreach ($mode in 'own', 'none') {
        $info = [System.Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
        foreach ($a in '-NoLogo', '-NoProfile', '-NonInteractive', '-File', $exitChild, '-Mode', $mode) { $info.ArgumentList.Add($a) }
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true
        $p = [System.Diagnostics.Process]::Start($info)
        $exitRuns[$mode] = @{ Process = $p; Watch = [System.Diagnostics.Stopwatch]::StartNew() }
    }
    $ownExited = $exitRuns.own.Process.WaitForExit(30000)
    $ownMs = $exitRuns.own.Watch.ElapsedMilliseconds
    # 대조: 같은 상황에서 Exit-WtOwnProcess를 부르지 않으면 (시작 시간까지 넉넉히 기다려도) 끝나지 않는다
    $noneExited = $exitRuns.none.Process.WaitForExit([int][Math]::Max(3000, $ownMs + 3000))
    foreach ($r in $exitRuns.Values) { if (-not $r.Process.HasExited) { $r.Process.Kill(); [void]$r.Process.WaitForExit(5000) } }
    Assert-Wt "앱 프로세스: 돌아오지 않는 작업이 남아도 Exit-WtOwnProcess로 끝난다 (${ownMs}ms) · 부르지 않으면 끝나지 않는다 (대조)" (
        $ownExited -and $exitRuns.own.Process.ExitCode -eq 7 -and -not $noneExited) "(끝남 $ownExited · 코드 $(if ($ownExited) { $exitRuns.own.Process.ExitCode }) · 대조 끝남 $noneExited)"
    foreach ($r in $exitRuns.Values) { $r.Process.Dispose() }
    } else { Write-Host 'SKIP 앱 프로세스 강제 종료 검사 (-NoDesktop)' }
    Assert-Wt '앱 프로세스: 이 검사 프로세스(-File Test-Core.ps1)는 앱 전용이 아니라고 본다' (-not (Test-WtOwnProcess (Join-Path $root 'Start-WorkTool.ps1')))

    # ---- 저장 ----
    Assert-Wt '데이터 폴더는 datapath.txt를 따른다' ((Get-WtDataRoot) -eq (Resolve-Path $test.Data).ProviderPath)

    Write-WtStore -Name 'sample' -Items @([ordered]@{ id = 'x1'; title = '한글 제목'; tags = @() })
    $one = Get-WtStoreItems -Name 'sample'
    Assert-Wt '항목 하나도 배열로 읽힌다' ($one -is [array] -and $one.Count -eq 1 -and $one[0].title -eq '한글 제목')
    Assert-Wt 'JSON에 한글이 그대로 저장된다' ((Get-Content (Get-WtStorePath 'sample') -Raw -Encoding utf8) -match '한글 제목')
    Write-WtStore -Name 'sample' -Items @()
    Assert-Wt '빈 목록 저장 · 읽기' ((Get-WtStoreItems -Name 'sample').Count -eq 0)
    Assert-Wt '덮어쓸 때 .bak을 남긴다' (Test-Path ((Get-WtStorePath 'sample') + '.bak'))
    $nested = Open-WtStore 'sample/000001'
    $nested = Save-WtStore $nested @(1) @{ note='보존' } -Background
    Wait-WtTestWrites
    $nested = Save-WtStore $nested @(2)
    Wait-WtTestWrites
    $nested = Open-WtStore 'sample/000001'
    $prior = Read-WtJsonFile ($nested.Path + '.bak')
    Assert-Wt '저장: 하위 폴더 저장소가 맨 위 키와 직전 백업을 남긴다' (
        $nested.Items[0] -eq 2 -and $nested.Doc.note -eq '보존' -and $prior.items[0] -eq 1 -and (Open-WtStore sample).State -eq 'ok')
    $rejectedNames = foreach ($bad in '../sample','a/b/c','C:/x','con','a/nul','/sample','a\b') {
        try { [void](Get-WtStorePath $bad); $bad } catch { }
    }
    Assert-Wt '저장: 벗어난 경로와 잘못된 저장소 이름을 거부한다' (!$rejectedNames)
    $src = Join-Path $test.App '자료.txt'
    [IO.File]::WriteAllText($src,'원본')
    $copy1 = Copy-WtDataFile 'sample/000001' $src 100
    $copy2 = Copy-WtDataFile 'sample/000001' $src 100
    Assert-Wt '첨부: 복사본이 겹치면 빈 이름을 쓰고 원본 크기를 돌려준다' (
        $copy1.name -ceq '자료.txt' -and $copy2.name -ceq '자료 (2).txt' -and $copy1.size -eq 6)
    $allowedBad = foreach ($action in @(
        { Copy-WtDataFile sample $src 1 }, { Copy-WtDataFile sample $test.App 100 },
        { Write-WtDataText sample '../새.txt' '글' }, { Write-WtDataText sample 'con.txt' '글' },
        { Move-WtDataFile 'sample/000001' '자료.txt' '../sample' }, { Write-WtDataText sample $src '글' }
    )) { try { [void](& $action); '허용' } catch { } }
    Assert-Wt '첨부: 한도 초과 · 폴더 · 절대 경로 · 상위 경로 · 예약 이름을 거부한다' (!$allowedBad)
    $note = Write-WtDataText 'sample/000001' '자료.txt' '글'
    $moved = Move-WtDataFile 'sample/000001' $note.name 'sample/000001/removed'
    $back = Move-WtDataFile 'sample/000001/removed' $moved 'sample/000001'
    $bytes = [IO.File]::ReadAllBytes((Get-WtDataFilePath 'sample/000001' $back))
    Assert-Wt '첨부: UTF-8 BOM 글을 옮겼다 되돌린다' ($back -ceq '자료 (3).txt' -and
        [Convert]::ToHexString($bytes) -eq 'EFBBBFEAB880' -and [IO.File]::ReadAllText($src) -ceq '원본')
    Assert-Wt '없는 저장소는 빈 배열' ((Get-WtStoreItems -Name 'nothing').Count -eq 0)
    Write-WtStore 'mixed-sample' -Items @($null, @(), @('a', 'b'), 0, $false, '', $null)
    $mixedSample = Get-WtStoreItems 'mixed-sample'
    Assert-Wt '저장: null만 제외하고 중첩 목록 · 빈 목록 · 0 · 거짓 · 빈 글 유지' (
        $mixedSample.Count -eq 5 -and $mixedSample[0] -is [array] -and $mixedSample[0].Count -eq 0 -and
        ($mixedSample[1] -join ',') -ceq 'a,b' -and $mixedSample[2] -eq 0 -and $mixedSample[3] -is [bool] -and $mixedSample[4] -ceq '')
    $missingStamp = Get-WtStoreStamp 'cache-sample'
    Write-WtStore cache-sample -Items @([ordered]@{ id = 'c1'; title = '캐시-A' })
    $cacheStamp = Get-WtStoreStamp 'cache-sample'
    Assert-Wt '저장 표식: 생성·같은 파일 반복 조회' ($missingStamp -cne $cacheStamp -and $cacheStamp -ceq (Get-WtStoreStamp 'cache-sample'))
    $cachePath = Get-WtStorePath 'cache-sample'
    $cacheTime = [IO.File]::GetLastWriteTimeUtc($cachePath)
    [IO.File]::WriteAllText($cachePath, [IO.File]::ReadAllText($cachePath).Replace('캐시-A','캐시-B'), [Text.UTF8Encoding]::new($false))
    [IO.File]::SetLastWriteTimeUtc($cachePath, $cacheTime)
    Assert-Wt '저장 표식: 크기·시각이 같아도 본문 변경을 알아본다' ($cacheStamp -cne (Get-WtStoreStamp 'cache-sample') -and (Get-WtStoreItems 'cache-sample')[0].title -eq '캐시-B')
    $cacheLock = [IO.File]::Open($cachePath, 'Open', 'ReadWrite', 'None')
    try { $locked1 = Get-WtStoreStamp 'cache-sample'; $locked2 = Get-WtStoreStamp 'cache-sample' } finally { $cacheLock.Dispose() }
    Assert-Wt '저장 표식: 다른 프로그램이 파일을 잡고 있어도 멈추지 않고, 매번 다시 읽게 한다' ($locked1 -cne $locked2)

    # 한 동작 안에서 지문에 쓴 바이트를 재사용하되 다음 동작의 직접 조회는 새 본문을 본다.
    $insideRead=Invoke-WtReadAction {
        [void](Get-WtStoreStamp 'cache-sample')
        $sameBytes=& (Get-Module Storage) {
            $before=Get-WtStoreStampInfo 'cache-sample'; $after=Get-WtStoreStampInfo 'cache-sample'
            $before.HasBytes -and [object]::ReferenceEquals($before.Bytes,$after.Bytes)
        }
        $locked=[IO.File]::Open($cachePath,'Open','ReadWrite','None')
        try { $sameBytes -and (Open-WtStore 'cache-sample').Items[0].title -ceq '캐시-B' }
        finally { $locked.Dispose() }
    }
    Assert-Wt '읽기 동작: 지문 바이트 공유, 완료 뒤 해제' ($insideRead -and (& (Get-Module Storage) { $null -eq $script:readAction }))
    $probeView=@{Dirty=$false;Count=0}
    $loadView={ $probeView.Count++; $probeView.Value=(Open-WtStore 'cache-sample').Items[0].title }.GetNewClosure()
    $dirtyView={ $probeView.Dirty }.GetNewClosure()
    Invoke-WtCachedView $probeView 'sample' $loadView
    [IO.File]::WriteAllText($cachePath,[IO.File]::ReadAllText($cachePath).Replace('캐시-B','캐시-C'))
    [IO.File]::SetLastWriteTimeUtc($cachePath,$cacheTime)
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    $jobView=$probeView.ReadView.Check
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    $single=[object]::ReferenceEquals($jobView,$probeView.ReadView.Check)
    $probeView.Dirty=$true
    Assert-Wt '같은 화면은 한 번만 확인하고 그 사이 편집한 화면은 보호한다' (
        $single -and $jobView -and (Wait-WtWork $jobView -Milliseconds 5000) -and $jobView.State -eq 'done' -and
        !$probeView.ReadView -and $probeView.Count -eq 1 -and $probeView.Value -ceq '캐시-B')
    $probeView.Dirty=$false
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    Assert-Wt '편집이 끝나면 같은 크기와 시각의 바깥 변경도 반영한다' ($probeView.Value -ceq '캐시-C' -and $probeView.Count -eq 2)
    Set-WtSetting 'test.folded' $true -UiState -Deferred
    Write-WtStore -Name 'unrelated' -Items @() -Deferred
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    Assert-Wt '화면과 무관한 쓰기와 접힘 설정은 재구성 없이 외부 확인을 유지한다' (
        $probeView.Count -eq 2 -and $probeView.ReadView.Check -and (Get-WtSetting 'test.folded'))
    Write-WtStore -Name 'cache-sample' -Items @(@{ title = '캐시-D' }) -Deferred
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    Assert-Wt '읽었던 저장소에 접수한 지연 쓰기는 즉시 반영한다' ($probeView.Count -eq 3 -and $probeView.Value -ceq '캐시-D')
    Set-WtSetting 'test.view' 1
    Invoke-WtCachedView $probeView 'sample' $loadView $dirtyView
    Assert-Wt '일반 설정 변경은 계속 화면을 갱신한다' ($probeView.Count -eq 4)
    Wait-WtTestWrites

    # 선택적 비동기 직렬화/대기 생략도 기존 저장 통로의 보유·버전·bak 규칙을 따른다.
    $queueStorage = Get-Module Storage
    $queueWriter = & $queueStorage { , $script:writeJob }
    $queueWait = & $queueStorage { $script:writeWaitMs }
    $queueGate = New-WtTestGate
    $queuePath = Get-WtStorePath 'queue-sample'
    try {
        Write-WtStore queue-sample -Items @([pscustomobject]@{ id = 'q1'; title = '처음'; future = @{ keep = @(1, 2) } })
        $queueStore = Open-WtStore queue-sample
        & $queueStorage { $script:writeJob = { param($p, $json) $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne(); Write-WtDataFile $p $json } }
        $queueItems = @(Copy-WtItem $queueStore.Items); $queueItems[0].title = '직렬화 밖'
        $queuedStore = Save-WtStore $queueStore $queueItems -Background -Extra @{ unknown = @('a', 'b') }
        $enteredQueue = $queueGate.Entered.WaitOne(10000)
        Assert-Wt '저장 통로: 화면 밖 직렬화는 쓰기 전부터 보유하며 아직 저장됨이 아니다' (
            $enteredQueue -and (Get-WtDataWriteStatus $queuePath).State -eq 'writing' -and (Read-WtStore queue-sample).items[0].title -eq '직렬화 밖' -and
            [IO.File]::ReadAllText($queuePath) -notmatch '직렬화 밖')
        $waitError = ''
        try { Wait-WtTestWrites 50 } catch { $waitError = $_.Exception.Message }
        Assert-Wt '검사 도구: 저장이 시간 안에 끝나지 않으면 옛 파일을 읽지 않고 멈춘다' ($waitError -like '검사: 저장 통로가*')
        $scopeError = $null
        try { Invoke-WtQueuedStoreWrite -Action { Write-WtJsonFile (Get-WtStorePath 'queue-config') @{ schema = 1; values = @{ choice = 'x' } }; throw '대기 범위 검사' } } catch { $scopeError = $_.Exception.Message }
        Assert-Wt '저장 통로: 대기 생략 범위가 실패해도 기본 대기는 복구하고 완성된 JSON은 보유한다' (
            $scopeError -like '*대기 범위 검사*' -and (& $queueStorage { $script:writeWaitMs }) -eq $queueWait -and (Read-WtJsonFile (Get-WtStorePath 'queue-config')).values.choice -eq 'x')
        [void]$queueGate.Gate.Set(); Wait-WtTestWrites 30000
        $queueDoc = [IO.File]::ReadAllText($queuePath) | ConvertFrom-Json -DateKind String
        $queueBak = [IO.File]::ReadAllText("$queuePath.bak") | ConvertFrom-Json -DateKind String
        Assert-Wt '저장 통로: 파일 확인 뒤 저장됨 · 모르는 키/칸 유지 · 직전 bak 유지' (
            (Get-WtDataWriteStatus $queuePath).State -eq 'saved' -and $queueDoc.items[0].title -eq '직렬화 밖' -and $queueBak.items[0].title -eq '처음' -and
            ($queueDoc.items[0].future.keep -join ',') -eq '1,2' -and ($queueDoc.unknown -join ',') -eq 'a,b')
        Write-WtJsonFile (Get-WtStorePath 'queue-plain') @{ schema = 1; values = @{ choice = '그대로' } } -Background
        Wait-WtTestWrites 30000
        $plainDoc = [IO.File]::ReadAllText((Get-WtStorePath 'queue-plain')) | ConvertFrom-Json
        Assert-Wt '저장 통로: 일반 JSON의 화면 밖 직렬화도 items 키를 더하지 않고 원래 형식을 유지한다' (
            $plainDoc.values.choice -ceq '그대로' -and -not $plainDoc.PSObject.Properties['items'])
    } finally {
        Remove-WtTestGate $queueGate
        & $queueStorage { param($writer) $script:writeJob = $writer } $queueWriter
    }

    # 작은 글/큰 글의 쓰기 경계에서도 UTF-8 바이트, 끝 개행, 직전 백업과 지문은 같다.
    $writerPath = Join-Path $test.Data 'writer[utf8].json'
    [IO.File]::WriteAllText($writerPath, '직전 내용', [Text.UTF8Encoding]::new($false))
    $writerCases = @(('x' * 65535), ('x' * 65536), (("한글🙂`r`n`t\`"" * 7000) + [char]0xD800))
    foreach ($text in $writerCases) {
        $beforeBytes = [IO.File]::ReadAllBytes($writerPath)
        $beforeHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($beforeBytes))
        $expectedBytes = [Text.UTF8Encoding]::new($false).GetBytes($text)
        $expectedHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($expectedBytes))
        $writtenStamp = & $queueStorage { param($path, $value) Write-WtDataFile $path $value } $writerPath $text
        $actualBytes = [IO.File]::ReadAllBytes($writerPath)
        $actualHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($actualBytes))
        $backupHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes("$writerPath.bak")))
        Assert-Wt "저장 쓰기: $($text.Length)자 UTF-8 바이트·끝 개행·백업·지문 일치" (
            $actualBytes.Length -eq $expectedBytes.Length -and $actualHash -ceq $expectedHash -and $backupHash -ceq $beforeHash -and
            $writtenStamp -ceq "$($expectedBytes.Length)|$expectedHash" -and -not [IO.File]::Exists("$writerPath.tmp"))
    }
    $share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
    $sharedPath = Get-WtStorePath 'writer-shared'
    [IO.File]::WriteAllText($sharedPath, '{"id":1}')
    $sharedReader = [IO.StreamReader]::new([IO.File]::Open($sharedPath, 'Open', 'Read', $share))
    try {
        $sharedStamp = & $queueStorage { param($path) Write-WtDataFile $path '{"id":2}' } $sharedPath
        Assert-Wt '저장 쓰기: 공유 읽기 중 교체해도 기존 핸들은 직전 내용을 읽는다' (
            $sharedReader.ReadToEnd() -ceq '{"id":1}' -and (Read-WtJsonFile $sharedPath).id -eq 2 -and
            (Read-WtJsonFile "$sharedPath.bak").id -eq 1 -and (Get-WtStoreStamp 'writer-shared').EndsWith("|$sharedStamp"))
    } finally { $sharedReader.Dispose() }
    $sharedWriter = [IO.File]::Open($sharedPath, 'Open', 'ReadWrite', $share)
    try {
        Assert-Wt '저장 읽기: 쓰기 핸들이 열려 있어도 JSON과 지문을 읽는다' (
            (Read-WtJsonFile $sharedPath).id -eq 2 -and (Get-WtStoreStamp 'writer-shared').EndsWith("|$sharedStamp"))
    } finally { $sharedWriter.Dispose() }

    $lockReady = [Threading.ManualResetEventSlim]::new()
    try {
        $briefLock = Start-WtWork -ArgumentList $sharedPath, $lockReady -Script {
            param($path, $ready)
            $held = [IO.File]::Open($path, 'Open', 'ReadWrite', 'None')
            try { $ready.Set(); [Threading.Thread]::Sleep(100) } finally { $held.Dispose() }
        }
        if (!$lockReady.Wait(5000)) { throw '검사용 배타 잠금을 잡지 못했습니다.' }
        $retryStamp = & $queueStorage { param($path) Write-WtDataFile $path '{"id":3}' } $sharedPath
        Assert-Wt '저장 쓰기: 100ms 배타 잠금 해제 후 자동 재시도 · 백업 유지 · 임시 파일 없음' (
            (Wait-WtWork $briefLock -Milliseconds 5000) -and $briefLock.State -eq 'done' -and
            (Read-WtJsonFile $sharedPath).id -eq 3 -and (Read-WtJsonFile "$sharedPath.bak").id -eq 2 -and
            (Get-WtStoreStamp 'writer-shared').EndsWith("|$retryStamp") -and ![IO.Directory]::GetFiles($test.Data, '*.tmp').Length)
    } finally { $lockReady.Dispose() }

    $lockedHash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes($writerPath)))
    $lockedBackupHash = (Get-FileHash -LiteralPath "$writerPath.bak" -Algorithm SHA256).Hash
    $retryText = '새 내용' * 22000
    $writerLock = [IO.File]::Open($writerPath, 'Open', 'ReadWrite', 'None')
    $writerFailed = $false; $failedStamp = $null
    $lockWatch = [Diagnostics.Stopwatch]::StartNew()
    try {
        try { $failedStamp = & $queueStorage { param($path, $value) Write-WtDataFile $path $value } $writerPath $retryText }
        catch [IO.IOException] { $writerFailed = $_.Exception.GetBaseException().HResult -in 0x80070020, 0x80070021 }
    } finally { $writerLock.Dispose() }
    Assert-Wt '저장 쓰기: 큰 글 바꿔치기 실패 때 원본 보존 · 성공 지문을 반환하지 않는다' (
        $writerFailed -and $null -eq $failedStamp -and $lockedHash -ceq [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes($writerPath))))
    Assert-Wt '저장 쓰기: 지속된 배타 잠금은 짧게 실패 · 직전 백업 보존 · 임시 파일 없음' (
        $lockWatch.ElapsedMilliseconds -lt 2000 -and $lockedBackupHash -ceq (Get-FileHash -LiteralPath "$writerPath.bak" -Algorithm SHA256).Hash -and
        ![IO.Directory]::GetFiles($test.Data, '*.tmp').Length)
    $retriedStamp = & $queueStorage { param($path, $value) Write-WtDataFile $path $value } $writerPath $retryText
    Assert-Wt '저장 쓰기: 잠금 해제 뒤 재시도 · 직전 원본을 백업한다' (
        [IO.File]::ReadAllText($writerPath) -ceq $retryText -and $retriedStamp -match '^\d+\|[0-9A-F]{64}$' -and
        $lockedHash -ceq [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([IO.File]::ReadAllBytes("$writerPath.bak"))))
    $largePlainPath = Get-WtStorePath 'large-plain'
    Write-WtJsonFile $largePlainPath @{ schema = 1; values = @{ text = ('한글' * 40000) } }
    Wait-WtTestWrites 30000
    $largePlain = [IO.File]::ReadAllText($largePlainPath) | ConvertFrom-Json
    Assert-Wt '저장 쓰기: 큰 일반 JSON도 기본 파일 명령을 사용할 세션에서 저장된다' (
        (Get-WtDataWriteStatus $largePlainPath).State -eq 'saved' -and $largePlain.values.text -ceq ('한글' * 40000))

    # 지문은 바꿔치기 전에 쓴 내용이다. 직후 외부 편집을 우리 문서의 저장 완료 표식으로 채택하지 않는다.
    $racePath = Get-WtStorePath 'stamp-race'
    Write-WtStore stamp-race -Items @([pscustomobject]@{ id = 'original'; title = '처음' })
    $raceStore = Open-WtStore stamp-race
    try {
        & $queueStorage {
            $script:writeJob = {
                param($p, $json)
                $written = Write-WtDataFile $p $json
                [IO.File]::WriteAllText($p, '{"schema":1,"items":[{"id":"external","title":"외부 변경"}]}', [Text.UTF8Encoding]::new($false))
                $written
            }
        }
        $raceSaved = Save-WtStore $raceStore @([pscustomobject]@{ id = 'original'; title = '앱 저장' }) -Background
        Wait-WtTestWrites 30000
        $raceStamp = Get-WtStoreStamp stamp-race
        $raceVersion = & $queueStorage { param($path) (Get-WtDataFileRecord $path).Accepted.Version } $racePath
        $raceDisk = Read-WtStore stamp-race
        Assert-Wt '저장 지문: 바꿔치기 직후 외부 편집을 우리 저장 판으로 오인하지 않는다' (
            $raceVersion -gt 0 -and $raceDisk.items[0].title -ceq '외부 변경' -and -not $raceStamp.EndsWith("|accepted:$raceVersion"))
    } finally { & $queueStorage { param($writer) $script:writeJob = $writer } $queueWriter }

    Write-WtStore -Name 'mig' -Schema 1 -Items @([ordered]@{ id = 'm1' })
    $doc = Read-WtStore -Name 'mig' -Schema 2 -Migrate {
        param($d, $from)
        foreach ($i in $d.items) { $i | Add-Member -NotePropertyName extra -NotePropertyValue "from$from" -Force }
        $d
    }
    Assert-Wt '형식 변환: schema 1 → 2' ($doc.schema -eq 2 -and $doc.items[0].extra -eq 'from1')
    $migBackups = @(Get-ChildItem -LiteralPath $test.Data -Filter 'mig.json.schema1.*.bak' | ForEach-Object Name)
    Assert-Wt '형식 변환 전 원본을 날짜 붙은 백업으로 남긴다' ($migBackups.Count -eq 1 -and $migBackups[0] -match '^mig\.json\.schema1\.\d{8}-\d{6}\.bak$') ($migBackups -join ', ')
    $threw = $false
    try { [void](Read-WtStore -Name 'mig' -Schema 1) } catch { $threw = $true }
    Assert-Wt '더 새 형식 파일은 읽지 않고 멈춘다' $threw

    # 찾기 식 (core\Records.psm1, 일정 설계 14.3): 가짜 칸으로 문법만 본다. 메모 · 일정 칸은 각 탭 검사가 본다
    $querySpec = @{
        Default = 'text'; Hash = 'tag'; Fields = @('text', 'title', 'tag', 'when', 'kind', 'range'); Globals = @('range'); Plain = @('when', 'kind')
        Bare = { param([string]$Value) if ($Value -cmatch '^[0-9]{4}-[0-9]{2}-[0-9]{2}$') { 'when' } }
        Check = {
            param([string]$Field, [string]$Value)
            if ($Field -eq 'kind') { if ($Value -notin 'a', 'b') { throw 'kind에는 a · b를 씁니다.' }; return $Value.ToLowerInvariant() }
            if ($Field -eq 'when') { return ConvertFrom-WtQueryDate $Value }
            $Value
        }
    }
    $queryShape = { param($Node) @($Node.Children | ForEach-Object { if ($_.Kind -eq 'term') { "$($_.Field)=$($_.Value)" } else { $_.Kind } }) -join ',' }
    $parsedQuery = ConvertFrom-WtQuery 'x "y z" -title:w #t (a OR b) kind:A 2026-11-05' -Spec $querySpec
    $roundQuery = ConvertFrom-WtQuery (ConvertTo-WtQuery $parsedQuery.Root -Spec $querySpec) -Spec $querySpec
    Assert-Wt '찾기 식: 낱말 · 따옴표 · 빼기 · #태그 · 괄호 OR · 칸 값 고침 · 맨 날짜를 다른 칸으로, 글로 되돌려도 같은 트리' (
        $parsedQuery.Success -and $parsedQuery.Root.Kind -eq 'and' -and (& $queryShape $parsedQuery.Root) -ceq 'text=x,text=y z,not,tag=t,or,kind=a,when=2026-11-05' -and
        ($parsedQuery.Root | ConvertTo-Json -Depth 10 -Compress) -ceq ($roundQuery.Root | ConvertTo-Json -Depth 10 -Compress)) (& $queryShape $parsedQuery.Root)
    $precedence = ConvertFrom-WtQuery 'a b OR c' -Spec $querySpec
    $quotedQuery = ConvertFrom-WtQuery '"#표시" "2026-11-05"' -Spec $querySpec
    $globalQuery = ConvertFrom-WtQuery 'range:all x' -Spec $querySpec
    $emptyQuery = ConvertFrom-WtQuery '' -Spec $querySpec
    Assert-Wt '찾기 식: AND가 OR보다 먼저, 따옴표 안 # · 날짜는 낱말, 식 전체 칸은 트리에서 빼서 따로, 빈 글은 전체' (
        $precedence.Root.Kind -eq 'or' -and $precedence.Root.Children[0].Kind -eq 'and' -and (& $queryShape $quotedQuery.Root) -ceq 'text=#표시,text=2026-11-05' -and
        $globalQuery.Globals['range'] -ceq 'all' -and $globalQuery.Root.Kind -eq 'term' -and $globalQuery.Root.Value -ceq 'x' -and $emptyQuery.Success -and $emptyQuery.Root.Kind -eq 'all')
    $queryErrors = @(foreach ($case in @(@('"닫지 않음', 0, '닫는 따옴표'), @('x:1', 0, '모르는 조건'), @('kind:c', 0, 'kind에는'), @('a OR', 4, '검색 조건'), @('(a', 2, '닫는 괄호'), @('a)', 1, '괄호 또는'),
                @('when:2026-02-30', 0, '날짜는'), @('-range:all', 0, 'range:는 검색 전체 범위라'), @('range:a range:b', 8, '하나만'), @('title:', 0, '값이 비었')) ) {
            $r = ConvertFrom-WtQuery $case[0] -Spec $querySpec
            if ($r.Success -or $r.Error.Position -ne $case[1] -or $r.Error.Reason -notlike "*$($case[2])*") { "$($case[0]) → $($r.Error.Position) $($r.Error.Reason)" }
        })
    Assert-Wt '찾기 식: 틀린 식은 위치(0부터)와 이유를 돌려준다(따옴표 · 모르는 칸 · 값 검사 · 괄호 · 날짜 · 식 전체 칸 부정 · 겹침 · 빈 값)' (-not $queryErrors.Count) ($queryErrors -join ' | ')
    $dateValues = @(foreach ($case in @(@('7d', $true, '7d'), @('2026-11-01', $false, '2026-11-01'), @('2026-10-01..2026-10-31', $false, '2026-10-01..2026-10-31'), @('<2026-11-01', $false, '<2026-11-01'))) {
            $v = try { ConvertFrom-WtQueryDate $case[0] -Relative:$case[1] } catch { "오류 $($_.Exception.Message)" }
            if ($v -cne $case[2]) { "$($case[0]) → $v" }
        })
    $dateRejects = @(foreach ($case in @(@('7d', $false), @('2026-11-01..2026-10-01', $false), @('<2026-01-01..2026-02-01', $false), @('0d', $true))) {
            $bad = try { [void](ConvertFrom-WtQueryDate $case[0] -Relative:$case[1]); $false } catch { $true }
            if (-not $bad) { $case[0] }
        })
    $recentRange = Get-WtQueryDateRange '7d' -Today ([datetime]'2026-11-07')
    $beforeRange = Get-WtQueryDateRange '<2026-11-01'
    $spanRange = Get-WtQueryDateRange '2026-10-01..2026-10-31'
    Assert-Wt '찾기 식 날짜: 날짜 · 기간 · < · >(최근 N일은 -Relative일 때만)를 받고, 거꾸로 된 기간은 거부, 범위로 바꾸기' (
        -not $dateValues.Count -and -not $dateRejects.Count -and $recentRange.From -eq [datetime]'2026-11-01' -and $recentRange.To -eq [datetime]'2026-11-07' -and
        $beforeRange.Op -ceq '<' -and $beforeRange.From -eq [datetime]'2026-11-01' -and $spanRange.Op -ceq '' -and $spanRange.To -eq [datetime]'2026-10-31') (($dateValues + $dateRejects) -join ' | ')

    # 형식 규칙 (core\Records.psm1 · 저장 모듈): 가짜 저장소로 본다. 칸의 뜻은 탭이 정하고, 여기서는 모양만 본다
    $raw = { param($name, $json) [System.IO.File]::WriteAllText((Get-WtStorePath $name), $json, [System.Text.UTF8Encoding]::new($false)) }
    & $raw 'kind-text' '{ "schema": 1, "saved": "2026-10-25T21:54:29", "future": { "a": 1 }, "items": [ { "id": "k1", "at": "2026-10-25T21:54:29", "when": "2026-10-25T21:54:29+09:00", "n": 3 } ] }'
    $kt = Get-WtStoreItems 'kind-text'
    Assert-Wt '저장: 날짜처럼 보이는 글을 [datetime]으로 바꾸지 않는다 (-DateKind String)' ($kt[0].at -is [string] -and $kt[0].at -ceq '2026-10-25T21:54:29' -and $kt[0].when -ceq '2026-10-25T21:54:29+09:00')
    Write-WtStore 'kind-text' -Items @($kt)
    $ktDoc = [System.IO.File]::ReadAllText((Get-WtStorePath 'kind-text')) | ConvertFrom-Json -DateKind String
    Assert-Wt '저장: 맨 위의 모르는 키는 다시 써도 남고, saved는 시간대 붙은 시각' ($ktDoc.future.a -eq 1 -and $ktDoc.items[0].at -ceq '2026-10-25T21:54:29' -and
        $ktDoc.saved -match '^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}[+-]\d{2}:\d{2}$') $ktDoc.saved
    & $raw 'mig-top' '{ "schema": 1, "saved": "x", "importedFrom": "C:\\old", "future": [ 1, 2 ], "items": [ { "id": "t1" } ] }'
    $mt = Read-WtStore -Name 'mig-top' -Schema 2 -Migrate { param($doc, $from) foreach ($i in $doc.items) { $i | Add-Member -NotePropertyName v -NotePropertyValue $from -Force }; $doc }
    $mtDoc = [System.IO.File]::ReadAllText((Get-WtStorePath 'mig-top')) | ConvertFrom-Json -DateKind String
    Assert-Wt '형식 변환: 맨 위의 모르는 키를 잃지 않고, 저장한 모양 그대로 돌려준다' ($mtDoc.schema -eq 2 -and $mtDoc.importedFrom -eq 'C:\old' -and ($mtDoc.future -join ',') -eq '1,2' -and
        $mt.items[0].v -eq 1 -and $mt.importedFrom -eq 'C:\old')
    $failText = '{ "schema": 1, "items": [ { "id": "f1" } ] }'
    & $raw 'mig-fail' $failText
    $failError = $null
    try { [void](Read-WtStore -Name 'mig-fail' -Schema 2 -Migrate { param($doc, $from) throw '일부러 낸 변환 오류' }) } catch { $failError = $_.Exception.Message }
    Assert-Wt '형식 변환: 실패하면 원본 파일 · 백업을 건드리지 않고 이유를 알린다' ($failError -like '*원본 파일은 그대로*일부러 낸 변환 오류*' -and
        [System.IO.File]::ReadAllText((Get-WtStorePath 'mig-fail')) -ceq $failText -and -not @(Get-ChildItem -LiteralPath $test.Data -Filter 'mig-fail.json.*.bak').Count) $failError
    $badSchema = foreach ($j in '{ "items": [] }', '{ "schema": "2", "items": [] }', '{ "schema": 1.5, "items": [] }', '[ 1, 2 ]') {
        & $raw 'bad-schema' $j
        $e = $null; try { [void](Get-WtStoreItems 'bad-schema') } catch { $e = $_.Exception.Message }
        if ($e -notlike '*파일은 바꾸지 않았습니다*' -or ($j -ne '[ 1, 2 ]' -and $e -notlike '*형식 번호*') -or [System.IO.File]::ReadAllText((Get-WtStorePath 'bad-schema')) -cne $j) { $j }
    }
    Assert-Wt '저장: schema가 없거나 숫자가 아니거나 맨 위가 객체가 아니면 읽지 않고 파일도 그대로' (-not @($badSchema).Count) (@($badSchema) -join ' | ')
    $storageModule = Get-Module Storage
    $stem = Join-Path $test.Data 'backup-test.json.schema1.20261026-090000'
    & $raw 'backup-test' '{ "schema": 1, "items": [] }'
    $b1 = & $storageModule { param($p, $s) Invoke-WtDataIo Backup -Arguments $p, $s, $null } (Get-WtStorePath 'backup-test') $stem
    $b2 = & $storageModule { param($p, $s) Invoke-WtDataIo Backup -Arguments $p, $s, '보류된 내용' } (Get-WtStorePath 'backup-test') $stem
    Assert-Wt '저장: 변환 전 백업은 덮어쓰지 않고 -2를 붙이며, 아직 파일에 쓰이지 않은 내용은 그 글로 남긴다' ($b1 -eq "$stem.bak" -and $b2 -eq "$stem-2.bak" -and
        [System.IO.File]::ReadAllText($b1) -ceq '{ "schema": 1, "items": [] }' -and [System.IO.File]::ReadAllText($b2) -ceq '보류된 내용')

    # 저장소 읽기 결과 · 쓰기 거부 · 핸들 (2026-10-26 검토 반례: 빈 파일 · 목록 아닌 items · 거부 뒤 쓰기 · null 항목)
    [System.IO.File]::Copy((Join-Path $PSScriptRoot 'fixtures\store-empty.json'), (Get-WtStorePath 'empty-store'), $true)
    $emptyError = $null; try { [void](Read-WtStore 'empty-store') } catch { $emptyError = $_.Exception.Message }
    $h = Open-WtStore 'empty-store'
    $hError = $null; try { Save-WtStore $h @() } catch { $hError = $_.Exception.Message }
    $wError = $null; try { Write-WtStore 'empty-store' -Items @() } catch { $wError = $_.Exception.Message }
    Assert-Wt '저장: 빈 파일은 「없음」이 아니라 깨진 파일 (읽기 거부, 핸들 · 낮은 단계 저장 모두 거부, 파일 그대로)' ($emptyError -like '*비어 있습니다*' -and $h.State -eq 'error' -and
        $hError -and $wError -and [System.IO.File]::ReadAllBytes((Get-WtStorePath 'empty-store')).Length -eq 0) "$emptyError / $hError / $wError"
    & $raw 'newer-store' '{ "schema": 5, "items": [] }'
    $nError = $null; try { [void](Get-WtStoreItems 'newer-store' -Schema 2) } catch { $nError = $_.Exception.Message }
    $wError = $null; try { Write-WtStore 'newer-store' -Schema 2 -Items @() } catch { $wError = $_.Exception.Message }
    & $raw 'list-store' '{ "schema": 1, "items": "글" }'
    $lError = $null; try { [void](Read-WtStore 'list-store') } catch { $lError = $_.Exception.Message }
    Assert-Wt '저장: 더 새 schema · items가 목록이 아닌 파일은 읽지 않고, 그 뒤 낮은 단계 저장도 거부' ($nError -like '*더 새 버전*' -and $wError -like '*읽지 못한 파일*' -and $lError -like '*목록이 아닙니다*' -and
        [System.IO.File]::ReadAllText((Get-WtStorePath 'newer-store')) -ceq '{ "schema": 5, "items": [] }')
    & $raw 'null-store' '{ "schema": 1, "items": [ { "id": "a" }, null, [ "raw1", "raw2" ], [], { "id": "b" } ] }'
    $h = Open-WtStore 'null-store'
    $h2 = Save-WtStore $h @(Compress-WtDeletedItems @($h.Items))
    $nullDoc = [System.IO.File]::ReadAllText((Get-WtStorePath 'null-store')) | ConvertFrom-Json
    $oldError = $null; try { [void](Save-WtStore $h @()) } catch { $oldError = $_.Exception.Message }
    [void](Save-WtStore $h2 @($h2.Items[0]))
    Assert-Wt '저장: 핸들은 null · 목록 · 빈 목록 항목도 같은 자리에 그대로 읽고 쓰고, 저장하면 새 핸들을 돌려준다(쓴 핸들은 다시 못 씀)' (@($h.Items).Count -eq 5 -and @($nullDoc.items).Count -eq 5 -and
        $null -eq $nullDoc.items[1] -and ($nullDoc.items[2] -join ',') -eq 'raw1,raw2' -and $nullDoc.items[3] -is [array] -and @($nullDoc.items[3]).Count -eq 0 -and
        $oldError -like '*바뀌었습니다*' -and @(([System.IO.File]::ReadAllText((Get-WtStorePath 'null-store')) | ConvertFrom-Json).items).Count -eq 1 -and (Get-WtStoreItems 'null-store').Count -eq 1) $oldError
    $h1 = Open-WtStore 'null-store'
    & $raw 'null-store' '{ "schema": 1, "items": [ { "id": "밖에서 바꿈" } ] }'
    $h2 = Open-WtStore 'null-store'
    $sError = $null; try { [void](Save-WtStore $h1 @()) } catch { $sError = $_.Exception.Message }
    [void](Save-WtStore $h2 @($h2.Items))
    $hm = Open-WtStore 'never-store'
    $hmNew = Save-WtStore $hm @([pscustomobject]@{ id = 'n1' })
    Assert-Wt '저장: 핸들로 읽은 뒤 다시 읽은 저장소에는 옛 핸들로 쓰지 않고(새 핸들은 됨), 없는 저장소는 핸들로 새로 만든다' ($sError -like '*바뀌었습니다*' -and
        (Get-WtStoreItems 'null-store')[0].id -eq '밖에서 바꿈' -and $hm.State -eq 'missing' -and $hmNew.State -eq 'ok' -and (Get-WtStoreItems 'never-store')[0].id -eq 'n1') $sError
    # 같은 핸들을 둘이 나눠 가져도(화면 · 홈 카드가 캐시를 같이 봄) 핸들은 열 때의 버전을 자기 것으로 든다: 먼저 저장한 쪽만 쓰이고 뒤의 옛 목록은 거부
    $shared = Open-WtStore 'never-store'
    [void](Save-WtStore $shared @([pscustomobject]@{ id = 'A' }))
    $lateError = $null; try { [void](Save-WtStore $shared @([pscustomobject]@{ id = 'B' })) } catch { $lateError = $_.Exception.Message }
    Assert-Wt '저장: 같은 핸들로 두 번째 저장(나눠 가진 옛 목록)은 거부하고 앞 저장이 남는다 (낙관적 잠금)' ($lateError -like '*바뀌었습니다*' -and (Get-WtStoreItems 'never-store')[0].id -eq 'A') $lateError
    # 거부는 끈질기다: schema 3을 거부한 뒤 디스크 때문에 못 읽어도(잠긴 파일) 낮은 schema 저장은 여전히 거부
    & $raw 'sticky-store' '{ "schema": 3, "items": [] }'
    try { [void](Get-WtStoreItems 'sticky-store' -Schema 2) } catch { }
    $lockFile = [System.IO.File]::Open((Get-WtStorePath 'sticky-store'), 'Open', 'ReadWrite', 'None')
    $lockedError = $null
    try { try { [void](Get-WtStoreItems 'sticky-store' -Schema 2) } catch { $lockedError = $_.Exception.Message } } finally { $lockFile.Dispose() }
    $stickyError = $null; try { Write-WtStore 'sticky-store' -Schema 2 -Items @() } catch { $stickyError = $_.Exception.Message }
    Assert-Wt '저장: 거부한 파일은 그 뒤 못 읽어도(잠김) 거부로 남아 낮은 schema로 쓰지 않는다 (다시 읽어 정상일 때만 풀림)' ($lockedError -and $stickyError -like '*읽지 못한 파일*' -and
        [System.IO.File]::ReadAllText((Get-WtStorePath 'sticky-store')) -ceq '{ "schema": 3, "items": [] }') "$lockedError / $stickyError"
    # 파일 교체 중 잠시 없어져도 정상 schema를 확인한 것이 아니다. 정상 파일을 읽은 뒤에만 저장을 허용한다
    $stickyPath = Get-WtStorePath 'sticky-store'
    [System.IO.File]::Move($stickyPath, "$stickyPath.hold")
    try {
        $missingHandle = Open-WtStore 'sticky-store' -Schema 2
        $missingError = $null; try { Write-WtStore 'sticky-store' -Schema 2 -Items @() } catch { $missingError = $_.Exception.Message }
        Assert-Wt '저장: 거부 뒤 파일이 없어져도 거부 유지 (정상 schema를 확인하기 전에는 새 파일도 만들지 않음)' (
            $missingHandle.State -eq 'error' -and $missingError -like '*읽지 못한 파일*' -and -not [System.IO.File]::Exists($stickyPath)) $missingError
    } finally { [System.IO.File]::Move("$stickyPath.hold", $stickyPath) }
    & $raw 'sticky-store' '{ "schema": 2, "items": [ { "id": "정상" } ] }'
    $normalHandle = Open-WtStore 'sticky-store' -Schema 2
    [void](Save-WtStore $normalHandle @($normalHandle.Items))
    Assert-Wt '저장: 거부는 정상 schema를 다시 읽으면 풀리고 그 핸들로 저장할 수 있다' (
        $normalHandle.State -eq 'ok' -and (Get-WtStoreItems 'sticky-store' -Schema 2)[0].id -eq '정상')
    $itemsBad = foreach ($f in 'store-items-null.json', 'store-no-items.json') {
        [System.IO.File]::Copy((Join-Path $PSScriptRoot "fixtures\$f"), (Get-WtStorePath 'items-store'), $true)
        $h = Open-WtStore 'items-store'
        $e = $null; try { [void](Save-WtStore $h @()) } catch { $e = $_.Exception.Message }
        if ($h.State -ne 'error' -or $h.Error -notlike '*items가 없거나*' -or -not $e) { "$f=$($h.State)" }
    }
    Assert-Wt '저장: items가 null이거나 없으면 빈 목록이 아니라 깨진 파일 (저장 거부)' (-not @($itemsBad).Count) (@($itemsBad) -join ', ')

    Assert-Wt '형식: 앱이 찍는 시각은 시간대 포함 · 날짜 · 시각 글은 정한 모양만' (
        (Get-WtStamp ([datetime]'2026-10-25 21:54:29')) -match '^2026-10-25T21:54:29[+-]\d{2}:\d{2}$' -and (ConvertFrom-WtStamp '2026-10-25T21:54:29+09:00').Offset.TotalHours -eq 9 -and
        $null -eq (ConvertFrom-WtStamp '2026-10-25 21:54:29') -and (ConvertFrom-WtDateText '2026-02-28') -eq [datetime]'2026-02-28' -and $null -eq (ConvertFrom-WtDateText '2026-02-30') -and
        $null -eq (ConvertFrom-WtDateText '2026-1-5') -and (ConvertFrom-WtTimeText '09:30') -eq [timespan]'09:30' -and $null -eq (ConvertFrom-WtTimeText '9:30') -and $null -eq (ConvertFrom-WtTimeText '24:00'))
    $looseDates = @('2026-10-01', '2026-10-1', '2026/10/1', '2026.10.01', '2026. 10. 1.', '20261001', '10/1/2026', ' 2026-10-01 ') | ForEach-Object { ConvertFrom-WtLegacyDate $_ }
    $looseTimes = @('9:30', '09:30', '09:30:00', '오전 9:30', '오후 2:30', '2:30 PM', '오후 2:30:00') | ForEach-Object { ConvertFrom-WtLegacyTime $_ }
    Assert-Wt '형식: 예전 CSV 값은 Excel이 바꾼 모양도 읽고, 못 읽으면 $null' (
        (@($looseDates | Sort-Object -Unique) -join ',') -eq '2026-10-01' -and @($looseDates).Count -eq 8 -and (($looseTimes | Select-Object -Unique) -join ',') -eq '09:30,14:30' -and
        $null -eq (ConvertFrom-WtLegacyDate '내일') -and $null -eq (ConvertFrom-WtLegacyDate '2026-13-01') -and $null -eq (ConvertFrom-WtLegacyTime '25:00') -and
        (ConvertFrom-WtLegacyStamp '2026-10-25 21:54:29') -match '^2026-10-25T21:54:29[+-]\d{2}:\d{2}$' -and (ConvertFrom-WtLegacyStamp '2026-10-25T21:54:29+09:00') -ceq '2026-10-25T21:54:29+09:00' -and
        $null -eq (ConvertFrom-WtLegacyStamp '모름')) "$($looseDates -join ',') / $($looseTimes -join ',')"
    $thread = [System.Threading.Thread]::CurrentThread; $oldCulture = $thread.CurrentCulture
    try {
        $thread.CurrentCulture = [System.Globalization.CultureInfo]::GetCultureInfo('th-TH')
        $thai = @((ConvertTo-WtDateText ([datetime]'2026-10-25')), (Get-WtStamp ([datetime]'2026-10-25 09:00')).Substring(0, 19), (ConvertFrom-WtLegacyDate '2026/10/25'))
    } finally { $thread.CurrentCulture = $oldCulture }
    Assert-Wt '형식: 불기 · 회교력 문화권에서도 그레고리력 글 (th-TH)' (($thai -join '|') -eq '2026-10-25|2026-10-25T09:00:00|2026-10-25') ($thai -join '|')
    $original = [pscustomobject]@{ id = 'a'; inner = [ordered]@{ empty = @(); one = @([pscustomobject]@{ n = 3 }); many = @($null, $false, 7) }; date = [datetime]'2026-12-21' }
    $clone = Copy-WtItem $original
    $original.inner.one[0].n = 8
    $original.inner.many[1] = $true
    Assert-Wt '복제: 사전 순서 · 중첩 객체 · 배열 길이와 값 · 날짜의 JSON 형식' (
        $clone.inner -is [pscustomobject] -and ($clone.inner.PSObject.Properties.Name -join ',') -ceq 'empty,one,many' -and
        $clone.inner.empty -is [object[]] -and $clone.inner.empty.Count -eq 0 -and
        $clone.inner.one -is [object[]] -and $clone.inner.one.Count -eq 1 -and $clone.inner.one[0].n -eq 3 -and
        $clone.inner.many.Count -eq 3 -and $null -eq $clone.inner.many[0] -and $false.Equals($clone.inner.many[1]) -and
        $clone.inner.many[2] -eq 7 -and $clone.date -is [string] -and $clone.date -ceq '2026-12-21T00:00:00')
    $sampleStore = @{ State = 'ok'; Items = @($original, [pscustomobject]@{ id = 'b'; children = @(1) }) }
    $all = Get-WtRecordEdit $sampleStore ''
    $single = Get-WtRecordEdit $sampleStore 'a'
    $all.Items[1].children[0] = 2
    $single.Item.inner.one[0].n = 9
    Assert-Wt '편집: 전체 복제와 단건 복제의 참조 범위' (
        $all.Success -and $single.Success -and $sampleStore.Items[1].children[0] -eq 1 -and
        $original.inner.one[0].n -eq 8 -and $all.Items[0].inner.one[0].n -eq 8 -and
        -not [object]::ReferenceEquals($sampleStore.Items, $single.Items) -and
        [object]::ReferenceEquals($single.Items[0], $single.Item) -and [object]::ReferenceEquals($sampleStore.Items[1], $single.Items[1]))
    $fieldObj = [pscustomobject]@{ a = 1 }
    Set-WtField $fieldObj 'b' @('x'); Set-WtField $fieldObj 'a' 2
    $one = Get-WtField ([pscustomobject]@{ l = @('x') }) 'l'; $none = Get-WtField ([pscustomobject]@{ l = @() }) 'l'
    Assert-Wt '형식: 칸 읽기 · 넣기 (없는 count는 PowerShell의 Count(1)가 아니라 $null, 목록은 하나짜리 · 빈 목록도 목록)' ($null -eq (Get-WtField $fieldObj 'count') -and $fieldObj.count -eq 1 -and $fieldObj.a -eq 2 -and
        $fieldObj.b -is [array] -and (Get-WtField ([ordered]@{ count = 3 }) 'count') -eq 3 -and @(Copy-WtItem @($fieldObj, $fieldObj)).Count -eq 2 -and (Copy-WtItem $fieldObj).a -eq 2 -and
        $one -is [array] -and $one.Count -eq 1 -and $none -is [array] -and $none.Count -eq 0 -and $null -eq (Get-WtField 'glue' 'Length'))
    $nums = '{ "a": 2147483648, "b": 99999999999999999999, "c": 10.5, "d": 1e300, "e": "10", "f": true, "g": -1, "h": 5, "i": 1.0 }' | ConvertFrom-Json
    $w = @('a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i') | ForEach-Object { $v = ConvertFrom-WtWhole $nums.$_ 0 2147483647; if ($null -eq $v) { 'x' } else { "$v" } }
    $n2 = @('c', 'd', 'e', 'g', 'h') | ForEach-Object { $v = ConvertFrom-WtNumber $nums.$_ 0 366; if ($null -eq $v) { 'x' } else { "$v" } }
    Assert-Wt '형식: 숫자 칸은 정한 범위의 정수만 (Int32 · Int64 · BigInteger를 넘는 수 · 소수 · 글 · 참거짓은 $null, 예외 없음)' (($w -join ',') -eq 'x,x,x,x,x,x,x,5,1' -and ($n2 -join ',') -eq '10.5,x,x,x,5' -and
        $null -eq (ConvertFrom-WtWhole 2147483648 0 2147483647) -and (ConvertFrom-WtWhole 2147483648 0 9999999999) -eq 2147483648) "$($w -join ',') / $($n2 -join ',')"
    $tiny = '{ "a": 1e-30, "b": -1e-30, "c": 1.0000000000000002, "d": 0.9999999999999999, "e": 10.0 }' | ConvertFrom-Json
    $tw = @('a', 'b', 'c', 'd', 'e') | ForEach-Object { $v = ConvertFrom-WtWhole $tiny.$_ -5 100; if ($null -eq $v) { 'x' } else { "$v" } }
    Assert-Wt '형식: 정수 판정은 Decimal로 바꾸기 전에 (1e-30 · 1.0000000000000002 · 0.9999999999999999는 정수가 아님, 10.0은 정수)' (($tw -join ',') -eq 'x,x,x,x,10' -and
        $null -eq (ConvertFrom-WtWhole ([decimal]'1.5') 0 9) -and (ConvertFrom-WtWhole ([decimal]'3') 0 9) -eq 3) ($tw -join ',')
    Assert-Wt '형식: 정수의 범위는 호출자가 정한다 (큰 Double 정수도 정확히 변환, Int64 밖이면 예외 없이 거부)' (
        (ConvertFrom-WtWhole ([double]9007199254740992) 0 ([long]::MaxValue)) -eq 9007199254740992 -and
        $null -eq (ConvertFrom-WtWhole ([double]::MaxValue) 0 ([long]::MaxValue)) -and
        $null -eq (ConvertFrom-WtWhole ([double][long]::MaxValue) 0 ([long]::MaxValue)))
    Assert-Wt '형식: 날짜는 1900 ~ 2199년만' ((ConvertFrom-WtDateText '1900-01-01') -eq [datetime]'1900-01-01' -and (ConvertFrom-WtDateText '2199-12-31') -eq [datetime]'2199-12-31' -and
        $null -eq (ConvertFrom-WtDateText '1899-12-31') -and $null -eq (ConvertFrom-WtDateText '2200-01-01'))
    # 화면 날짜 글(core\Ui.psm1 Format-WtDate, 디자인 4절 「날짜 표기」). 기준일 2026-12-22(화)
    $dateBase = @{ Today = [datetime]'2026-12-22' }
    $dateCases = [ordered]@{
        '제목 · 문장' = @((Format-WtDate '2026-12-22 14:05' -Kind text @dateBase), '12월 22일 화요일')
        '제목 · 문장, 다른 해' = @((Format-WtDate '2025-12-22' -Kind text @dateBase), '12월 22일 월요일')
        '문장, 해를 쓰는 곳' = @("$(Format-WtDate '2025-12-22' -Kind text -Year auto @dateBase)|$(Format-WtDate '2026-01-05' -Kind text -Year auto @dateBase)", '2025년 12월 22일 월요일|1월 5일 월요일')
        '문장, 시각' = @((Format-WtDate '2026-12-23 08:05' -Kind text -Time @dateBase), '12월 23일 수요일 08:05')
        '문장, 여러 날' = @("$(Format-WtDate '2026-11-03' -Kind text -End '2026-11-06' @dateBase)|$(Format-WtDate '2026-11-30' -Kind text -End '2026-12-02' @dateBase)|$(Format-WtDate '2026-12-30' -Kind text -End '2027-01-02' @dateBase)", '11월 3일 ~ 6일|11월 30일 ~ 12월 2일|12월 30일 ~ 2027년 1월 2일')
        '문장, 밤 넘김' = @((Format-WtDate '2026-11-05 22:00' -Kind text -End '2026-11-06 02:00' -Time @dateBase), '11월 5일 22:00 ~ 6일 02:00')
        '표, 올해' = @("$(Format-WtDate '2026-12-22' -Kind table @dateBase)|$(Format-WtDate '2026-01-05' -Kind table @dateBase)", '12-22 (화)|01-05 (월)')
        '표, 다른 해' = @("$(Format-WtDate '2025-12-22' -Kind table @dateBase)|$(Format-WtDate '2027-01-05' -Kind table @dateBase)", '2025-12-22|2027-01-05')
        '표, 머리에 연월' = @("$(Format-WtDate '2025-12-22' -Kind table -Year none @dateBase)|$(Format-WtDate '2025-12-02' -Kind table -Year none -End '2025-12-05' @dateBase)|$(Format-WtDate '2026-12-30' -Kind table -Year none -End '2027-01-02' @dateBase)", '12-22 (월)|12-02 ~ 12-05|12-30 ~ 01-02')
        '표, 여러 날' = @("$(Format-WtDate '2026-12-02' -Kind table -End '2026-12-05' @dateBase)|$(Format-WtDate '2026-12-02 09:00' -Kind table -End '2026-12-02 18:00' @dateBase)|$(Format-WtDate '2026-12-02' -Kind table -End $null @dateBase)", '12-02 ~ 12-05|12-02 (수)|12-02 (수)')
        '표, 다른 해가 낀 여러 날' = @("$(Format-WtDate '2025-12-30' -Kind table -End '2026-01-02' @dateBase)|$(Format-WtDate '2026-12-30' -Kind table -End '2027-01-02' @dateBase)|$(Format-WtDate '2025-03-02' -Kind table -End '2025-03-05' @dateBase)", '2025-12-30 ~ 2026-01-02|2026-12-30 ~ 2027-01-02|2025-03-02 ~ 2025-03-05')
        '목록 줄, 시각' = @("$(Format-WtDate '2026-12-22 14:05' -Kind table -Time @dateBase)|$(Format-WtDate '2025-12-22 09:00' -Kind table -Time @dateBase)", '12-22 14:05|2025-12-22 09:00')
        '메모' = @("$(Format-WtDate '2026-12-22 14:05' -Kind memo @dateBase)|$(Format-WtDate '2026-12-21 23:59' -Kind memo @dateBase)|$(Format-WtDate '2026-01-05' -Kind memo @dateBase)|$(Format-WtDate '2025-12-27' -Kind memo @dateBase)", '오늘 14:05|12-21|01-05|25-12-27')
        '서식 그대로' = @("$(Format-WtDate '2026-12-22' 'yyyy년 M월')|$(Format-WtDate '2026-12-22' 'ddd')", '2026년 12월|화')
    }
    $dateWrong = @(foreach ($name in $dateCases.Keys) { $pair = $dateCases[$name]; if ($pair[0] -cne $pair[1] -or $pair[0].Contains('/')) { "${name}: $($pair[0]) (기대 $($pair[1]))" } })
    Assert-Wt '날짜 표기: 제목 · 문장 / 표(올해 · 다른 해 · 연월 머리 · 여러 날) / 목록 시각 / 메모(오늘 · 올해 · 그 전), 슬래시 없음' (-not $dateWrong.Count) ($dateWrong -join ' / ')
    Assert-Wt '날짜 표기: 기준일을 주지 않으면 오늘' ((Format-WtDate ([datetime]::Today.AddHours(9)) -Kind memo) -ceq '오늘 09:00' -and (Format-WtDate ([datetime]::Today) -Kind table).Length -eq 9)
    $now = [DateTimeOffset]::new(2026, 10, 26, 9, 0, 0, [timespan]::FromHours(9))
    $del = @(Compress-WtDeletedItems @(
            [pscustomobject]@{ id = 'old'; title = '지운 지 오래'; deleted = '2026-07-01T09:00:00+09:00' },
            [pscustomobject]@{ id = 'new'; title = '최근에 지움'; deleted = '2026-10-01T09:00:00+09:00' },
            [pscustomobject]@{ id = 'bad'; title = '시각 모름'; deleted = '언젠가' },
            [pscustomobject]@{ id = 'live'; title = '살아 있음'; deleted = $null },
            [pscustomobject]@{ id = 'no'; title = 'false'; deleted = $false }) -Days 90 -Now $now)
    Assert-Wt '형식: 지운 지 90일 지난 기록은 { id, deleted }만 남기고, 나머지는 그대로' ((Get-WtTestJsonCore $del[0]) -ceq '{"id":"old","deleted":"2026-07-01T09:00:00+09:00"}' -and
        $del[1].title -eq '최근에 지움' -and $del[2].title -eq '시각 모름' -and -not (Test-WtDeleted $del[3]) -and -not (Test-WtDeleted $del[4]) -and (Test-WtDeleted $del[2]) -and $del.Count -eq 5)
    # 예전 데이터 합치기: id는 대소문자를 가린다. 「이 앱에서 고쳤는지」는 rev(사람이 고친 횟수)와 origin.rev로, 바뀐 예전 칸이 정하는 경로만 옮긴다
    $row = { param($id, $t, $n) [pscustomobject][ordered]@{ Id = $id; T = $t; N = $n } }
    $item = { param($id, $title, $note, $rev, $orow) [pscustomobject][ordered]@{ id = $id; title = $title; note = $note; deep = [pscustomobject]@{ keep = '앱 칸'; n = $note }; rev = $rev; updated = 't0'
        origin = [pscustomobject][ordered]@{ from = 'winforms-csv'; at = 't0'; rev = 0; row = $orow; line = 7 } } }
    $mOld = @(
        (& $item 'same' 'A' 'a' 0 (& $row 'same' 'A' 'a')),
        (& $item 'theirs' 'B' 'b' 0 (& $row 'theirs' 'B' 'b')),
        (& $item 'both' '고침' 'c' 1 (& $row 'both' 'C' 'c')),
        [pscustomobject]@{ id = 'gone'; deleted = 't9' },
        [pscustomobject]@{ id = 'mine'; title = '이 앱에서 만듦'; rev = 0; origin = $null },
        (& $item 'left' 'L' 'l' 0 (& $row 'left' 'L' 'l')),
        $null,
        'garbage')
    $mOld[1] | Add-Member -NotePropertyName extra -NotePropertyValue '남길 칸'
    $mNew = @(foreach ($p in @(@('same', 'A', 'a'), @('theirs', 'B', 'b2'), @('both', 'C2', 'c'), @('gone', 'G', 'g'), @('mine', 'M', 'm'), @('add', 'N', 'n'), @('ADD', '대문자', 'n'), @('add', '겹친 줄', 'x'), @('add', '겹친 줄', 'x'))) {
            [pscustomobject][ordered]@{ id = $p[0]; title = $p[1]; note = $p[2]; deep = [pscustomobject]@{ n = $p[2] }; rev = 0; updated = 't1'
                origin = [pscustomobject][ordered]@{ from = 'winforms-csv'; at = 't1'; rev = 0; row = (& $row $p[0] $p[1] $p[2]) } }
        })
    $owned = @{ T = @('title'); N = @('note', 'deep.n') }
    $mr = Merge-WtLegacyItems -Items $mOld -Incoming $mNew -Owned $owned
    $get = { param($id) @($mr.Items | Where-Object { (Test-WtRecordObject $_) -and $_.id -ceq $id })[0] }
    $theirs = & $get 'theirs'
    Assert-Wt '형식: 예전 데이터 합치기 (그대로 · 예전 쪽만 바뀜 · 양쪽 다 고침 · 지운 것 · 이 앱에서 만든 것 · 새 줄 · 대소문자 · 겹친 줄 · 없어진 줄 · null · 모양이 틀린 항목)' (
        $mr.Unchanged -eq 1 -and $mr.Updated -eq 1 -and $mr.Added -eq 3 -and $mr.KeptDeleted -eq 1 -and ($mr.Conflicts -join ',') -eq 'both,mine' -and ($mr.Missing -join ',') -eq 'left' -and
        $theirs.note -eq 'b2' -and $theirs.deep.n -eq 'b2' -and $theirs.deep.keep -eq '앱 칸' -and $theirs.extra -eq '남길 칸' -and $theirs.title -eq 'B' -and $theirs.origin.line -eq 7 -and
        $theirs.origin.row.N -eq 'b2' -and $theirs.origin.at -eq 't1' -and $theirs.updated -eq 't1' -and $theirs.rev -eq 0 -and
        (& $get 'both').title -eq '고침' -and $null -eq (& $get 'gone').title -and (& $get 'add').title -eq 'N' -and (& $get 'ADD').title -eq '대문자' -and
        @($mr.Duplicates).Count -eq 1 -and (& $get $mr.Duplicates[0]).origin.dupOf -ceq 'add' -and (Get-WtRecordProblem (& $get $mr.Duplicates[0])) -like "*원래 id 'add'*" -and
        $mr.Items.Count -eq 11 -and $null -eq $mr.Items[6] -and $mr.Items[7] -ceq 'garbage' -and
        (Get-WtRowKey ([pscustomobject]@{ a = 1; b = 2 })) -ceq (Get-WtRowKey ([ordered]@{ b = 2; a = 1 }))) "(그대로 $($mr.Unchanged) · 바꿈 $($mr.Updated) · 더함 $($mr.Added) · 충돌 $($mr.Conflicts -join ',') · 항목 $($mr.Items.Count))"
    $threw = $null; try { [void](Merge-WtLegacyItems -Items @() -Incoming @()) } catch { $threw = $_.Exception.Message }
    Assert-Wt '형식: 합치기는 예전 칸 → 항목 칸 지도(-Owned) 없이 하지 않는다' ($threw -like '*-Owned*')
    $edit = [pscustomobject]@{ id = 'e'; updated = 'x' }
    Set-WtItemEdited $edit '2026-10-26T09:00:00+09:00'; Set-WtItemEdited $edit '2026-10-26T09:00:00+09:00'
    Assert-Wt '형식: 사람이 고치면 rev가 1씩 오른다 (같은 초여도), 이상한 rev는 -1(고쳤음으로 봄)' ($edit.rev -eq 2 -and $edit.updated -eq '2026-10-26T09:00:00+09:00' -and
        (Get-WtItemRevision ([pscustomobject]@{ rev = 'x' })) -eq -1 -and (Get-WtItemRevision ([pscustomobject]@{ id = 'n' })) -eq 0)
    $pt = [pscustomobject]@{ a = [pscustomobject]@{ x = 1; keep = 'k' }; r = $null; l = @(1) }
    Copy-WtPathValue $pt ([pscustomobject]@{ a = [pscustomobject]@{ x = 2 }; r = [pscustomobject]@{ f = 'w' }; l = @(5) }) 'a.x'
    Copy-WtPathValue $pt ([pscustomobject]@{ r = [pscustomobject]@{ f = 'w' } }) 'r.f'
    Copy-WtPathValue $pt ([pscustomobject]@{ l = @(5) }) 'l'
    $pt2 = [pscustomobject]@{ r = [pscustomobject]@{ f = 'w'; extra = 1 } }
    Copy-WtPathValue $pt2 ([pscustomobject]@{ r = $null }) 'r.f'
    Assert-Wt '형식: 칸 경로 옮기기 (그 칸만 · 한쪽이 null이면 앞부분 통째로 · 목록은 목록으로)' ($pt.a.x -eq 2 -and $pt.a.keep -eq 'k' -and $pt.r.f -eq 'w' -and $pt.l -is [array] -and
        $pt.l.Count -eq 1 -and $pt.l[0] -eq 5 -and $null -eq $pt2.r -and ((Get-WtChangedColumns ([pscustomobject]@{ a = 1; b = 2 }) ([pscustomobject]@{ a = 1; b = 3; c = 4 })) -join ',') -eq 'b,c')
    # 목록 원소 경로: 첫 원소의 그 칸만 옮기고 다른 원소 · 다른 칸은 그대로. 원소가 없으면 끼워 넣고, 원본에서 없어지면 그 칸만 null
    $al1 = [pscustomobject]@{ alarms = @([pscustomobject]@{ before = 10; sound = 'keep' }, [pscustomobject]@{ channel = 'future' }) }
    Copy-WtPathValue $al1 ([pscustomobject]@{ alarms = @([pscustomobject]@{ before = 20 }) }) 'alarms[0].before'
    $al2 = [pscustomobject]@{ alarms = @() }
    Copy-WtPathValue $al2 ([pscustomobject]@{ alarms = @([pscustomobject]@{ before = 5 }) }) 'alarms[0].before'
    $al3 = [pscustomobject]@{ alarms = @([pscustomobject]@{ before = 10; sound = 'keep' }) }
    Copy-WtPathValue $al3 ([pscustomobject]@{ alarms = @() }) 'alarms[0].before'
    $al4 = [pscustomobject]@{ alarms = @() }
    Copy-WtPathValue $al4 ([pscustomobject]@{ alarms = @() }) 'alarms[0].before'
    Assert-Wt '형식: 목록 원소 경로(alarms[0].before)는 그 원소의 그 칸만 (다른 원소 · 확장 칸 보존, 없으면 끼움, 원본에서 없어지면 그 칸만 null)' (
        $al1.alarms.Count -eq 2 -and $al1.alarms[0].before -eq 20 -and $al1.alarms[0].sound -eq 'keep' -and $al1.alarms[1].channel -eq 'future' -and
        @($al2.alarms).Count -eq 1 -and $al2.alarms[0].before -eq 5 -and @($al3.alarms).Count -eq 1 -and $null -eq $al3.alarms[0].before -and $al3.alarms[0].sound -eq 'keep' -and
        @($al4.alarms).Count -eq 0)
    $packed = @(Compress-WtDeletedItems @([pscustomobject]@{ id = 'a' }, @('r1', 'r2'), @(), $null, 'g'))
    $same = @(foreach ($p in @(@('s', 'X'), @('s', 'X'), @('s', 'Y'))) { [pscustomobject]@{ id = $p[0]; title = $p[1]; rev = 0; origin = [pscustomobject]@{ from = 'winforms-csv'; at = 't'; rev = 0; row = [pscustomobject]@{ Id = $p[0]; T = $p[1] } } } })
    $sr = Merge-WtLegacyItems -Items @() -Incoming $same -Owned @{ T = @('title') }
    Assert-Wt '형식: 정리는 목록 · 빈 목록 · null 항목을 같은 자리에 보존한다' (
        $packed.Count -eq 5 -and ($packed[1] -join ',') -eq 'r1,r2' -and $packed[2] -is [array] -and $packed[2].Count -eq 0 -and $null -eq $packed[3])
    Assert-Wt '형식: 합치기는 id와 내용까지 같은 줄을 하나로 (내용이 다를 때만 dup)' (
        $sr.Added -eq 2 -and @($sr.Duplicates).Count -eq 1 -and $sr.Items.Count -eq 2)
    $badRevs = @(foreach ($pair in @(@(-1, -2), @(-1, 0), @(0, -1), @($null, 0), @(0, $null), @('0', 0), @(0, 1.5))) {
        $bad = @([pscustomobject]@{ id = 'r'; title = '이 앱'; rev = $pair[0]; origin = [pscustomobject]@{ from = 'winforms-csv'; at = 't'; rev = $pair[1]; row = [pscustomobject]@{ Id = 'r'; T = '옛' } } })
        $br = Merge-WtLegacyItems -Items $bad -Incoming @([pscustomobject]@{ id = 'r'; title = '새'; rev = 0; origin = [pscustomobject]@{ from = 'winforms-csv'; at = 't2'; rev = 0; row = [pscustomobject]@{ Id = 'r'; T = '새' } } }) -Owned @{ T = @('title') }
        if ($br.Items[0].title -ne '이 앱' -or ($br.Conflicts -join ',') -ne 'r') { "$($pair -join ',')" }
    })
    Assert-Wt '형식: rev · origin.rev 중 하나라도 잘못되면 고쳤음으로 보고 보존 (둘 다 잘못됨 · null · 글 · 소수 포함)' (-not $badRevs.Count) ($badRevs -join '; ')
    # 예전 CSV 인코딩: WinForms는 BOM 붙은 UTF-8, Excel로 다시 저장하면 BOM 없는 CP949가 될 수 있다. 어느 쪽이든 한글이 그대로 읽힌다
    $csvText = "`"Id`",`"Title`"`r`n`"e1`",`"한글 제목, 쉼표`"`r`n"
    $encDir = Join-Path $test.Root 'legacy-enc'
    [void][System.IO.Directory]::CreateDirectory($encDir)
    $encResults = foreach ($enc in @(@('bom', [System.Text.UTF8Encoding]::new($true)), @('utf8', [System.Text.UTF8Encoding]::new($false)), @('cp949', [System.Text.Encoding]::GetEncoding(949)))) {
        [System.IO.File]::WriteAllBytes((Join-Path $encDir "$($enc[0]).csv"), [byte[]]@($enc[1].GetPreamble()) + $enc[1].GetBytes($csvText))
        $rc = Read-WtLegacyCsv $encDir $enc[0]
        "$($enc[0])=$($rc.Encoding):$($rc.Rows[0].Title):$($rc.Sha256.Length)"
    }
    Assert-Wt '예전 CSV: BOM UTF-8 · BOM 없는 UTF-8 · CP949 모두 한글이 그대로 읽힌다' (($encResults -join '|') -eq 'bom=utf-8:한글 제목, 쉼표:64|utf8=utf-8:한글 제목, 쉼표:64|cp949=cp949:한글 제목, 쉼표:64') ($encResults -join '|')
    Assert-Wt '예전 CSV: 없으면 $null, 빈 파일이면 빈 줄 목록' ($null -eq (Read-WtLegacyCsv $encDir 'none') -and $(
            [System.IO.File]::WriteAllText((Join-Path $encDir 'empty.csv'), ''); $e = Read-WtLegacyCsv $encDir 'empty'; $e.Rows.Count -eq 0 -and (Import-WtLegacyCsv $encDir 'empty').Count -eq 0))

    # ---- 자료 읽기가 끝난 뒤 나머지 준비가 진행 중인 저장소 (가짜 준비 함수) ----
    function Invoke-WtReadStageTestPreparation($Doc, $Cache, $Context) {
        $Context.Document = $Doc
        $Context.Entered.Set()
        if (-not $Context.Release.Wait(30000)) { throw '가짜 준비 작업 시간 초과' }
        if ($Context.Fail) { throw '가짜 준비 실패' }
        @{ Document = $Doc }
    }
    foreach ($readStageCase in 'same', 'changed', 'missing', 'migrate', 'saved', 'root', 'failed', 'future', 'invalid') {
        $readStageTest = New-WtTestData 'read-stage'
        $readStageOther = $null
        $readStageContext = @{ Entered = [Threading.ManualResetEventSlim]::new($false); Release = [Threading.ManualResetEventSlim]::new($false); Document = $null; Fail = ($readStageCase -eq 'failed') }
        try {
            $readStagePath = Get-WtStorePath 'ready-probe'
            $readStageText = '{"schema":1,"future":{"keep":7},"items":[{"id":"before","title":"처음"},null,["깨진"]]}'
            if ($readStageCase -eq 'future') { $readStageText = $readStageText.Replace('"schema":1', '"schema":9') }
            if ($readStageCase -eq 'invalid') { $readStageText = '{"schema":1,"items":null}' }
            [IO.File]::WriteAllText($readStagePath, $readStageText, [Text.UTF8Encoding]::new($false))
            Register-WtStorePreparation -Name 'ready-probe' -Prepare (Get-Command Invoke-WtReadStageTestPreparation) -Functions @() -Context $readStageContext
            Set-WtAppRoot $readStageTest.App
            if (-not $readStageContext.Entered.Wait(10000)) { throw '자료 읽기 뒤 준비 작업에 도달하지 못했습니다.' }
            switch ($readStageCase) {
                'same' {
                    $readStageFirst = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 준비를 기다리지 않고 같은 원자료를 채택 · 부분 준비 결과는 비공개' (
                        $readStageFirst.State -eq 'ok' -and [object]::ReferenceEquals($readStageFirst.Doc, $readStageContext.Document) -and
                        $null -eq (Get-WtStorePreparation 'ready-probe') -and -not $readStageContext.Release.IsSet -and
                        $readStageFirst.Doc.future.keep -eq 7 -and $readStageFirst.Items.Count -eq 3 -and $null -eq $readStageFirst.Items[1])
                    $readStageSecond = Open-WtStore -Name 'ready-probe'
                    $readStageStale = $false
                    try { [void](Save-WtStore $readStageFirst $readStageFirst.Items) } catch { $readStageStale = $true }
                    Assert-Wt '읽기 준비: 다시 연 핸들은 새 버전 · 이전 핸들 저장 거부' (
                        $readStageStale -and $readStageSecond.Version -gt $readStageFirst.Version -and [IO.File]::ReadAllText($readStagePath) -ceq $readStageText)
                    $readStageContext.Release.Set(); [void](Wait-WtWork -All -Milliseconds 30000)
                    $readStagePrepared = Get-WtStorePreparation 'ready-probe'
                    $readStageFinal = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 나중에 완성된 준비 결과도 같은 문서로 한 번 채택' (
                        $null -ne $readStagePrepared -and $readStagePrepared.Used -and
                        [object]::ReferenceEquals($readStageFinal.Doc, $readStagePrepared.Value.Document))
                }
                'changed' {
                    $readStageAt = [IO.File]::GetLastWriteTimeUtc($readStagePath)
                    $readStageLength = ([IO.FileInfo]$readStagePath).Length
                    [IO.File]::WriteAllText($readStagePath, $readStageText.Replace('before', 'after_'), [Text.UTF8Encoding]::new($false))
                    [IO.File]::SetLastWriteTimeUtc($readStagePath, $readStageAt)
                    $readStageChanged = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 같은 크기·시각의 외부 변경이면 낡은 원자료를 버린다' (
                        $readStageChanged.State -eq 'ok' -and $readStageChanged.Items[0].id -ceq 'after_' -and
                        -not [object]::ReferenceEquals($readStageChanged.Doc, $readStageContext.Document) -and
                        ([IO.FileInfo]$readStagePath).Length -eq $readStageLength -and [IO.File]::GetLastWriteTimeUtc($readStagePath) -eq $readStageAt)
                }
                'missing' {
                    [IO.File]::Delete($readStagePath)
                    $readStageMissing = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 파일이 사라지면 예전 내용을 되살리지 않는다' ($readStageMissing.State -eq 'missing' -and $readStageMissing.Items.Count -eq 0)
                }
                'migrate' {
                    $readStageMigrated = Open-WtStore -Name 'ready-probe' -Schema 2 -Migrate { param($doc, $from) $doc.items[0] | Add-Member extra '변환'; $doc }
                    Assert-Wt '읽기 준비: 형식 변환은 별도 문서를 읽어 진행 중인 준비 원자료와 분리' (
                        $readStageMigrated.State -eq 'ok' -and $readStageMigrated.Items[0].extra -ceq '변환' -and
                        $readStageContext.Document.schema -eq 1 -and $null -eq (Get-WtField $readStageContext.Document.items[0] 'extra'))
                }
                'saved' {
                    $readStageBase = Open-WtStore -Name 'ready-probe'
                    $readStageItems = @(Copy-WtItem $readStageBase.Items)
                    $readStageItems[0].id = 'after_'
                    [void](Save-WtStore $readStageBase $readStageItems -Background)
                    $readStageSaved = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 새로 저장한 판이 진행 중인 예전 준비보다 우선한다' (
                        $readStageSaved.Items[0].id -ceq 'after_' -and $readStageContext.Document.items[0].id -ceq 'before')
                    Wait-WtTestWrites
                }
                'root' {
                    & (Get-Module Storage) { [void]$script:storePreparers.Remove('ready-probe') }
                    $readStageOther = New-WtTestData 'read-stage-other'
                    [IO.File]::WriteAllText((Get-WtStorePath 'ready-probe'), $readStageText.Replace('before', 'other_'), [Text.UTF8Encoding]::new($false))
                    $readStageSwitched = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 데이터 폴더를 바꾸면 이전 작업의 원자료를 쓰지 않는다' (
                        $readStageSwitched.Items[0].id -ceq 'other_' -and -not [object]::ReferenceEquals($readStageSwitched.Doc, $readStageContext.Document))
                }
                'failed' {
                    $readStageContext.Release.Set(); [void](Wait-WtWork -All -Milliseconds 30000)
                    $readStageFallback = Open-WtStore -Name 'ready-probe'
                    Assert-Wt '읽기 준비: 나머지 준비가 실패하면 일반 읽기로 돌아간다' (
                        $readStageFallback.State -eq 'ok' -and $readStageFallback.Items[0].id -ceq 'before' -and
                        -not [object]::ReferenceEquals($readStageFallback.Doc, $readStageContext.Document))
                }
                { $_ -in 'future', 'invalid' } {
                    $readStageRefused = Open-WtStore -Name 'ready-probe'
                    $readStageBlocked = $false
                    try { [void](Save-WtStore $readStageRefused @()) } catch { $readStageBlocked = $true }
                    Assert-Wt "읽기 준비: $readStageCase 자료도 읽기 검증과 덮어쓰기 금지를 지킨다" (
                        $readStageRefused.State -eq 'error' -and $readStageBlocked -and [IO.File]::ReadAllText($readStagePath) -ceq $readStageText)
                }
            }
        } finally {
            $readStageContext.Release.Set()
            [void](Wait-WtWork -All -Milliseconds 30000)
            & (Get-Module Storage) { [void]$script:storePreparers.Remove('ready-probe') }
            Set-WtAppRoot $test.App
            Remove-WtTestData $readStageOther
            Remove-WtTestData $readStageTest
            $readStageContext.Entered.Dispose(); $readStageContext.Release.Dispose()
        }
    }

    # ---- 휴무일 (core\Calendar.psm1, 고정 시험 자료 tests\fixtures\holidays*.json: 더하기만 하고 고치지 않는다) ----
    [System.IO.File]::Copy((Join-Path $PSScriptRoot 'fixtures\holidays.json'), (Get-WtStorePath 'holidays'), $true)
    $hd = Get-WtHolidayData
    $hStates = (@($hd.Entries) | ForEach-Object { "$($_.Id.Substring(0, 2))=$($_.State)" }) -join ','
    $hSet = Get-WtHolidayDates   # 날짜 모음(HashSet) 하나를 돌려준다. 변수에 받은 뒤 펼친다
    $hDates = @($hSet) | Sort-Object
    $hOct = Get-WtHolidayDates ([datetime]'2026-10-05') ([datetime]'2026-10-31')
    Assert-Wt '휴무일: 공휴일 · 개인 · 회사 휴무를 읽고, 지운 것 · 날짜가 깨진 것은 계산에서 뺀다' (-not $hd.Error -and $hStates -eq 'h2=ok,h2=ok,p1=ok,c1=ok,x1=deleted,b1=broken' -and
        ($hDates -join ',') -eq '2026-10-03,2026-10-08,2026-10-09,2026-11-20' -and ((@($hOct) | Sort-Object) -join ',') -eq '2026-10-08,2026-10-09') "$hStates / $($hDates -join ',')"
    [System.IO.File]::Copy((Join-Path $PSScriptRoot 'fixtures\holidays-future.json'), (Get-WtStorePath 'holidays'), $true)
    $hBefore = [System.IO.File]::ReadAllText((Get-WtStorePath 'holidays')) | ConvertFrom-Json -Depth 20 -DateKind String
    $hd = Get-WtHolidayData
    $hSet = Get-WtHolidayDates
    Assert-Wt '휴무일 새 버전: 모르는 종류는 읽기 전용(계산에서 뺌)' (((@($hd.Entries) | ForEach-Object State) -join ',') -eq 'ok,readonly' -and (@($hSet) -join ',') -eq '2026-12-25')
    $hItems = @($hd.Items); $hItems[0].name = '고친 이름'; Set-WtItemEdited $hItems[0]
    Save-WtHolidayItems $hd.Store $hItems
    $hAfter = [System.IO.File]::ReadAllText((Get-WtStorePath 'holidays')) | ConvertFrom-Json -Depth 20 -DateKind String
    Assert-Wt '휴무일 새 버전: 고쳐 저장해도 모르는 맨 위 키 · 칸 · 항목이 그대로' ((Get-WtTestJsonCore $hAfter.region) -ceq (Get-WtTestJsonCore $hBefore.region) -and $hAfter.items[0].name -eq '고친 이름' -and
        $hAfter.items[0].observed -eq $true -and $hAfter.items[0].origin.line -eq 12 -and (Get-WtTestJsonCore $hAfter.items[1]) -ceq (Get-WtTestJsonCore $hBefore.items[1]))
    $hd = Get-WtHolidayData; $otherHoliday = Get-WtHolidayData
    $holidayA = @(Copy-WtItem @($hd.Items)); $holidayA[0].name = '먼저 고친 이름'
    $holidayB = @(Copy-WtItem @($otherHoliday.Items)); $holidayB[0].note = '뒤의 옛 목록'
    Save-WtHolidayItems $hd.Store $holidayA
    $holidayError = $null; try { Save-WtHolidayItems $otherHoliday.Store $holidayB } catch { $holidayError = $_.Exception.Message }
    Assert-Wt '휴무일 저장 거부: 공유 캐시의 옛 핸들은 먼저 저장한 내용을 덮지 않는다' (
        [object]::ReferenceEquals($hd.Store, $otherHoliday.Store) -and $holidayError -like '*바뀌었습니다*' -and
        ([System.IO.File]::ReadAllText((Get-WtStorePath 'holidays')) | ConvertFrom-Json).items[0].name -eq '먼저 고친 이름') $holidayError
    & $raw 'holidays' '{ "schema": 2, "items": [] }'
    $hd = Get-WtHolidayData
    $hSet = Get-WtHolidayDates
    Assert-Wt '휴무일: 못 읽으면 예외 없이 오류만 알리고 계산에는 휴무일이 없다' ($hd.Error -like '*더 새 버전*' -and $hSet.Count -eq 0)

    # ---- 2a 휴무일 편집 · 연간 붙여 넣기 ----
    & $raw 'holidays' '{"schema":1,"future":"남길 맨 위 칸","items":[{"id":"pub","date":"2026-11-03","kind":"public","name":"옛 이름","note":"남길 메모","extra":7},{"id":"gone","date":"2026-11-04","kind":"public","name":"빠질 날"},{"id":"co","date":"2026-11-03","kind":"company","name":"회사 휴무"},{"id":"pe","date":"2026-11-03","kind":"personal","name":"개인 휴무"},{"id":"future","date":"2026-11-03","kind":"future","name":"새 값"},null]}'
    $hd = Get-WtHolidayData
    $pasteText = "2026-11-03 새 공휴일`r`n2026-11-03 새 공휴일`r`n2026-12-25 공휴일"
    $parsed = ConvertFrom-WtHolidayPaste $pasteText 2026
    $badPaste = ConvertFrom-WtHolidayPaste "2026-11-03 A`n2026-11-03 B`n2026-02-29 없음`n2027-01-01 다른 해`n틀린 줄" 2026
    Assert-Wt '공휴일 해석: 같은 날짜 · 이름은 하나, 틀린 줄은 줄 번호 · 원문 · 이유' ($parsed.Success -and $parsed.Items.Count -eq 2 -and
        -not $badPaste.Success -and ($badPaste.Errors.Line -join ',') -ceq '2,3,4,5' -and @($badPaste.Errors | Where-Object { -not $_.Reason -or -not $_.Text }).Count -eq 0)
    $beforePaste = [IO.File]::ReadAllText((Get-WtStorePath 'holidays'))
    $refusedPaste = Import-WtHolidayPaste $hd.Store '2026-02-29 없음' 2026
    $emptyPaste = Import-WtHolidayPaste $hd.Store '' 2026
    Assert-Wt '공휴일 붙여 넣기: 잘못된 줄 · 빈 목록은 저장하지 않음' (-not $refusedPaste.Success -and -not $emptyPaste.Success -and
        [IO.File]::ReadAllText((Get-WtStorePath 'holidays')) -ceq $beforePaste)
    $hr = Import-WtHolidayPaste $hd.Store $pasteText 2026 -At '2026-11-01T09:00:00+09:00'
    $hdoc = [IO.File]::ReadAllText((Get-WtStorePath 'holidays')) | ConvertFrom-Json -Depth 20 -DateKind String
    $pub = @($hr.Store.Items | Where-Object id -ceq 'pub')[0]
    Assert-Wt '공휴일 붙여 넣기: 그해 public만 맞춤 · 기존 id/모르는 칸/메모 보존 · 빠진 날은 지운 표시' ($hr.Success -and $hdoc.future -ceq '남길 맨 위 칸' -and
        $pub.name -ceq '새 공휴일' -and $pub.extra -eq 7 -and $pub.note -ceq '남길 메모' -and (Test-WtDeleted @($hr.Store.Items | Where-Object id -ceq 'gone')[0]) -and
        @($hr.Store.Items | Where-Object { $_.kind -in 'company', 'personal', 'future' -and -not (Test-WtDeleted $_) }).Count -eq 3 -and $null -eq $hr.Store.Items[5]) $hr.Reason
    $hr = Set-WtHolidayDate $hr.Store '2026-11-03' 'public' -Enabled $false -At '2026-11-01T09:00:00+09:00'
    Assert-Wt '휴무일 해제: 같은 날의 다른 종류는 그대로, 계산에는 하루' ($hr.Success -and (Get-WtHolidayDates).Contains('2026-11-03')) $hr.Reason
    $hd = Get-WtHolidayData
    $hr = Set-WtHolidayDate $hd.Store '2026-11-03' 'company' -Enabled $false -At '2026-11-01T09:00:00+09:00'
    $hr = Set-WtHolidayDate $hr.Store '2026-11-03' 'personal' -Enabled $false -At '2026-11-01T09:00:00+09:00'
    Assert-Wt '휴무일 해제: 아는 종류를 모두 해제하면 모르는 종류는 날짜 계산에서 제외' ($hr.Success -and -not (Get-WtHolidayDates).Contains('2026-11-03')) $hr.Reason
    $hr = Set-WtHolidayDate (Get-WtHolidayData).Store '2026-11-03' 'personal' -Name '개인 휴무' -At '2026-11-01T09:00:00+09:00'
    $thread = [Threading.Thread]::CurrentThread; $oldCulture = $thread.CurrentCulture
    $holidaySnapshots = @()
    try {
        foreach ($culture in 'ko-KR', 'en-US', 'th-TH', 'ar-SA', 'ja-JP') {
            $thread.CurrentCulture = [Globalization.CultureInfo]::GetCultureInfo($culture)
            $hp = ConvertFrom-WtHolidayPaste "2028-02-29 윤일`n2028-02-30 없는 날" 2028
            $holidaySnapshots += "$($hp.Items.Date -join ',')|$($hp.Errors.Line -join ',')|$($hp.Errors.Reason -join ',')"
        }
    } finally { $thread.CurrentCulture = $oldCulture }
    Assert-Wt '휴무일 5개 문화권: 윤일 해석 · 오류 줄 동일' (@($holidaySnapshots | Where-Object { $_ -cne '2028-02-29|2|없는 날짜입니다' }).Count -eq 0)

    # ---- 공휴일 자동 계산 (음력 · 대체공휴일). 기대값은 해마다 정부가 발표한 대체공휴일이다 ----
    $holidaysBeforeAuto = [IO.File]::ReadAllText((Get-WtStorePath 'holidays'))   # 아래 달력 검사가 쓰는 휴무일. 끝에 되돌린다
    $substituteExpect = @{
        2014 = '2014-09-10'; 2015 = '2015-09-29'; 2016 = '2016-02-10'; 2017 = '2017-01-30,2017-10-06'; 2018 = '2018-05-07,2018-09-26'
        2019 = '2019-05-06'; 2020 = '2020-01-27'; 2021 = '2021-08-16,2021-10-04,2021-10-11'; 2022 = '2022-09-12,2022-10-10'
        2023 = '2023-01-24,2023-05-29'; 2024 = '2024-02-12,2024-05-06'; 2025 = '2025-03-03,2025-05-06,2025-10-08'
        2026 = '2026-03-02,2026-05-25,2026-08-17,2026-10-05'; 2027 = '2027-02-09,2027-08-16,2027-10-04,2027-10-11,2027-12-27'
    }
    $substituteWrong = @(foreach ($year in @($substituteExpect.Keys | Sort-Object)) {
            $got = @(Get-WtKoreanHolidays $year | Where-Object { $_.Name -like '대체공휴일*' } | ForEach-Object DateText) -join ','
            if ($got -cne $substituteExpect[$year]) { "$year=$got" }
        })
    Assert-Wt '공휴일 계산: 2014~2027년 대체공휴일이 발표와 같다 (설 · 추석 일요일, 겹친 날 하루, 2021 · 2023 확대)' (-not $substituteWrong.Count) ($substituteWrong -join ' / ')
    $h2026 = @(Get-WtKoreanHolidays 2026)
    $hNames = @{}; foreach ($h in $h2026) { $hNames[$h.DateText] = $h.Name }
    Assert-Wt '공휴일 계산: 음력(설 · 추석 · 부처님오신날)과 윤달 있는 해' ($h2026.Count -eq 19 -and $hNames['2026-02-17'] -ceq '설날' -and $hNames['2026-02-16'] -ceq '설날 연휴' -and
        $hNames['2026-09-25'] -ceq '추석' -and $hNames['2026-05-24'] -ceq '부처님오신날' -and $hNames['2026-05-25'] -ceq '대체공휴일 (부처님오신날)' -and
        (ConvertFrom-WtLunarDate 2025 8 15) -eq [datetime]'2025-10-06' -and @(Get-WtKoreanHolidays 2051).Count -eq 0) (($h2026 | ForEach-Object { "$($_.DateText) $($_.Name)" }) -join ', ')
    & $raw 'holidays' '{"schema":1,"future":"남길 맨 위 칸","items":[{"id":"own","date":"2026-01-01","kind":"public","name":"새해","origin":{"from":"paste","at":"2026-01-01T09:00:00+09:00"}},{"id":"co","date":"2026-03-02","kind":"company","name":"회사 휴무"}]}'
    $auto = Update-WtAutoHolidays -Years 2026 -At '2026-11-01T09:00:00+09:00'
    $adoc = [IO.File]::ReadAllText((Get-WtStorePath 'holidays')) | ConvertFrom-Json -Depth 20 -DateKind String
    $autoItems = @($adoc.items | Where-Object { $_.origin.from -ceq 'auto' })
    Assert-Wt '공휴일 채우기: 그날 공휴일이 있으면 더하지 않고, 회사 휴무와 다른 종류는 그대로, 채운 해를 적는다' ($auto.Success -and $auto.Added -eq 18 -and $autoItems.Count -eq 18 -and
        @($adoc.items | Where-Object { $_.date -ceq '2026-01-01' }).Count -eq 1 -and @($adoc.items | Where-Object { $_.date -ceq '2026-03-02' -and $_.kind -ceq 'public' }).Count -eq 1 -and
        (@($adoc.autoYears) -join ',') -ceq '2026' -and $adoc.future -ceq '남길 맨 위 칸' -and (Get-WtHolidayDates).Contains('2026-09-25')) "$($auto.Reason) / $($auto.Added)"
    $hr = Set-WtHolidayDate (Get-WtHolidayData).Store '2026-03-02' 'public' -Enabled $false -At '2026-11-01T09:00:00+09:00'
    $again = Update-WtAutoHolidays -Years 2026 -At '2026-11-01T09:00:00+09:00'
    $afterAgain = [IO.File]::ReadAllText((Get-WtStorePath 'holidays'))
    Assert-Wt '공휴일 채우기: 한 번 채운 해는 다시 채우지 않아 지운 날이 되살아나지 않는다' ($hr.Success -and $again.Success -and $again.Added -eq 0 -and
        -not (@((Get-WtHolidayData).Entries | Where-Object { $_.State -eq 'ok' -and $_.DateText -ceq '2026-03-02' -and $_.Kind -ceq 'public' }).Count)) "$($again.Reason)"
    $forced = Update-WtAutoHolidays -Years 2026 -Force -At '2026-11-01T09:00:00+09:00'
    Assert-Wt '공휴일 다시 계산(-Force): 지운 자동 공휴일을 다시 넣는다' ($forced.Success -and $forced.Added -eq 1 -and
        @((Get-WtHolidayData).Entries | Where-Object { $_.State -eq 'ok' -and $_.DateText -ceq '2026-03-02' -and $_.Kind -ceq 'public' }).Count -eq 1) "$($forced.Reason) / $($forced.Added)"
    Set-WtSetting 'holidays.auto' $false
    $off = Update-WtAutoHolidays -Years 2027 -At '2026-11-01T09:00:00+09:00'
    Set-WtSetting 'holidays.auto' $true
    Assert-Wt '공휴일 채우기: 설정에서 끄면 새 해도 채우지 않는다' ($off.Success -and $off.Added -eq 0 -and
        -not (@((Get-WtHolidayData).Entries | Where-Object { $_.State -eq 'ok' -and $_.Date.Year -eq 2027 }).Count)) "$($off.Reason)"
    & $raw 'holidays' $holidaysBeforeAuto

    # 같은 프로세스에서 앱을 다시 시작하면 파일 내용이 같아도 옛 저장 핸들을 재사용하지 않는다.
    $beforeRestartHoliday = Get-WtHolidayData
    $beforeRestartStamp = Get-WtStoreStamp 'holidays'
    Set-WtAppRoot $test.App
    $afterRestartHoliday = Get-WtHolidayData
    $restartSaveError = $null
    try { [void](Save-WtStore $afterRestartHoliday.Store -Items @($afterRestartHoliday.Items)) } catch { $restartSaveError = $_ }
    Assert-Wt '저장 세션: 같은 폴더로 재시작해도 캐시를 다시 읽고 새 핸들로 저장한다' (
        $beforeRestartStamp -cne (Get-WtStoreStamp 'holidays') -and -not [object]::ReferenceEquals($beforeRestartHoliday, $afterRestartHoliday) -and $null -eq $restartSaveError) $restartSaveError
    $oldSessionRejected = $false
    try { [void](Save-WtStore $beforeRestartHoliday.Store -Items @($beforeRestartHoliday.Items)) } catch { $oldSessionRejected = $true }
    Assert-Wt '저장 세션: 다시 시작하기 전 핸들로 덮어쓰지 않는다' $oldSessionRejected

    # ---- 설정 ----
    Initialize-WtSettings
    Assert-Wt '설정 기본값' ((Get-WtSetting 'theme.color') -eq 'sky' -and (Get-WtSetting 'ui.opacity') -eq 100)
    Assert-Wt '닫기 기본값은 트레이 · 직접 저장한 끝내기는 유지' (& (Get-Module Settings) {
        $oldValues = $script:values
        try {
            $script:values = @{}
            $defaultTray = Get-WtSetting 'window.closeToTray'
            $script:values['window.closeToTray'] = $false
            $defaultTray -and -not (Get-WtSetting 'window.closeToTray')
        } finally { $script:values = $oldValues }
    })
    Register-WtSettingHandler { param($k, $v) $script:seenKey = $k }
    Set-WtSetting 'theme.color' 'pink'
    Set-WtSetting 'addons.disabled' @('test-b')
    Assert-Wt '설정이 바뀌면 처리기를 부른다' ($script:seenKey -eq 'addons.disabled')
    $saved = Get-Content (Get-WtSettingsPath) -Raw | ConvertFrom-Json
    Assert-Wt '바꾼 값만 저장한다' (@($saved.values.PSObject.Properties.Name).Count -eq 2 -and $saved.values.'theme.color' -eq 'pink')
    Set-WtSetting 'theme.color' 'sky'
    $saved = Get-Content (Get-WtSettingsPath) -Raw | ConvertFrom-Json
    Assert-Wt '기본값으로 돌리면 파일에서 빠진다' (-not ($saved.values.PSObject.Properties.Name -contains 'theme.color'))
    Initialize-WtSettings
    Assert-Wt '배열 설정을 다시 읽는다' (@(Get-WtSetting 'addons.disabled') -contains 'test-b')

    foreach ($caseValue in @(
        @{ Key = 'test.case.text'; Default = 'SRV-A'; Value = 'srv-a' },
        @{ Key = 'test.case.array'; Default = @('A','B'); Value = @('a','B') },
        @{ Key = 'test.case.nested'; Default = @{ mode = 'ABC' }; Value = @{ mode = 'abc' } }
    )) {
        Register-WtSettingDefault $caseValue.Key $caseValue.Default
        Set-WtSetting $caseValue.Key $caseValue.Value
        Initialize-WtSettings
        Assert-Wt "설정 확장: 기본값과 대소문자만 다른 명시값 보존 ($($caseValue.Key))" (
            (ConvertTo-Json -InputObject (Get-WtSetting $caseValue.Key) -Compress) -ceq (ConvertTo-Json -InputObject $caseValue.Value -Compress))
    }
    $observerEvents = [System.Collections.Generic.List[string]]::new()
    $observerFirst = { param($key,$value) if ($key -eq 'test.notify') { $observerEvents.Add('first') } }.GetNewClosure()
    $observerBad = { param($key,$value) if ($key -eq 'test.notify') { $observerEvents.Add('bad'); throw 'first observer error' } }.GetNewClosure()
    $observerLast = { param($key,$value) if ($key -eq 'test.notify') { $observerEvents.Add('last') } }.GetNewClosure()
    $observerBadLast = { param($key,$value) if ($key -eq 'test.notify') { $observerEvents.Add('bad-last'); throw 'second observer error' } }.GetNewClosure()
    $observerHandlers = @($observerFirst,$observerBad,$observerLast,$observerBadLast)
    foreach ($handler in $observerHandlers) { Register-WtSettingHandler $handler }
    try {
        $observerError = $null
        try { Set-WtSetting 'test.notify' 'saved' } catch { $observerError = $_.Exception.Message }
        Assert-Wt '설정 확장: 처리기 실패를 격리하고 나머지를 한 번씩 호출한 뒤 첫 오류를 알린다' (
            ($observerEvents -join ',') -ceq 'first,bad,last,bad-last' -and $observerError -ceq 'first observer error' -and
            (Get-WtSetting 'test.notify') -ceq 'saved' -and (Read-WtJsonFile (Get-WtSettingsPath)).values.'test.notify' -ceq 'saved')
    } finally {
        & (Get-Module Settings) { param($remove) foreach ($handler in $remove) { [void]$script:handlers.Remove($handler) } } $observerHandlers
    }

    # 업무시간은 다섯 값을 함께 검사하고, 기본값도 명시적으로 저장한다.
    $settingsBeforeHours = Read-WtJsonFile (Get-WtSettingsPath)
    $defaultHours = Get-WtWorkHours
    Assert-Wt '업무시간 기본값: 월~금 · 09:00~18:00 · 점심 12:00~13:00' (
        ($defaultHours['work.days'] -join ',') -ceq '1,2,3,4,5' -and $defaultHours['work.start'] -ceq '09:00' -and
        $defaultHours['work.end'] -ceq '18:00' -and $defaultHours['work.lunchStart'] -ceq '12:00' -and $defaultHours['work.lunchEnd'] -ceq '13:00')
    Assert-Wt '첫 설정: 기본값을 읽기만 하면 계속 필요하다' (Test-WtWorkSetupRequired)
    foreach ($bad in @(
        @('work.start', '9:00', 'work.start'), @('work.end', '08:00', 'work.end'),
        @('work.lunchStart', '08:00', 'work.lunchStart'), @('work.lunchEnd', '19:00', 'work.lunchEnd'),
        @('work.days', @(), 'work.days'), @('work.end', '09:00', 'work.end'),
        @('work.lunchEnd', '12:00', 'work.lunchEnd'), @('work.days', @(1, 8), 'work.days'),
        @('work.days', @('1'), 'work.days'), @('work.start', '24:00', 'work.start'))) {
        $before = Get-Content -LiteralPath (Get-WtSettingsPath) -Raw
        $candidate = $defaultHours.Clone(); $candidate[$bad[0]] = $bad[1]
        $errors = Get-WtWorkHoursErrors $candidate
        $refused = $false; $singleRefused = $false
        try { Set-WtWorkHours $candidate } catch [System.ArgumentException] { $refused = $true }
        try { Set-WtSetting $bad[0] $bad[1] } catch [System.ArgumentException] { $singleRefused = $true }
        Assert-Wt "업무시간 저장 거부: $($bad[0])=$(ConvertTo-Json -InputObject $bad[1] -Compress)" (
            $refused -and $singleRefused -and $errors.Contains($bad[2]) -and
            (Get-Content -LiteralPath (Get-WtSettingsPath) -Raw) -ceq $before -and (Test-WtWorkSetupRequired))
    }
    Set-WtWorkHours $defaultHours
    Initialize-WtSettings
    $savedHours = Read-WtJsonFile (Get-WtSettingsPath)
    Assert-Wt '첫 설정: 기본값으로 저장해도 work.start가 남고 다시 묻지 않는다(규칙 키 여섯: 요일 · 시작 · 끝 · 점심 둘 · 반차 시각)' (
        -not (Test-WtWorkSetupRequired) -and $savedHours.values.'work.start' -ceq '09:00' -and
        @($savedHours.values.PSObject.Properties.Name | Where-Object { $_ -like 'work.*' }).Count -eq 6)
    $shiftHours = @{ 'work.days' = @(6, 7); 'work.start' = '06:00'; 'work.end' = '14:00'; 'work.lunchStart' = '10:00'; 'work.lunchEnd' = '11:00' }
    Set-WtWorkHours $shiftHours
    Initialize-WtSettings
    Assert-Wt '업무시간: 이동한 시간대와 주말 근무를 한 번에 저장 · 다시 읽기' (
        (Get-WtSetting 'work.start') -ceq '06:00' -and ((Get-WtSetting 'work.days') -join ',') -ceq '6,7')
    Set-WtSetting 'work.days' @(7)
    Initialize-WtSettings
    Set-WtSetting 'work.end' '15:00'
    $oneDay = Get-WtWorkHours
    Assert-Wt '업무시간: 요일 하나도 배열로 다시 읽고 다른 시각을 변경한다' (
        $oneDay['work.days'] -is [array] -and $oneDay['work.days'].Count -eq 1 -and $oneDay['work.days'][0] -eq 7 -and $oneDay['work.end'] -ceq '15:00')

    # ---- 업무시간 기간 · 반차 나누는 시각 (설계 15.1) ----
    Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5); 'work.start' = '09:00'; 'work.end' = '18:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '' }
    Assert-Wt '반차 나누는 시각: 비우면 정규 시간의 절반(09~18 · 점심 12~13 → 14:00, 08:30~17:30 → 13:30, 점심 전에 끝나면 그 시각), 적으면 그 값' (
        (Get-WtHalfDaySplit (Get-WtWorkHours)) -ceq '14:00' -and
        (Get-WtHalfDaySplit @{ 'work.start' = '08:30'; 'work.end' = '17:30'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '' }) -ceq '13:30' -and
        (Get-WtHalfDaySplit @{ 'work.start' = '07:00'; 'work.end' = '16:00'; 'work.lunchStart' = '11:00'; 'work.lunchEnd' = '12:00'; 'work.halfDay' = '' }) -ceq '11:00' -and
        (Get-WtHalfDaySplit @{ 'work.start' = '09:00'; 'work.end' = '18:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '13:00' }) -ceq '13:00')
    $halfErrors = @(foreach ($v in '08:00', '18:00', '25:00', '9:00') { $c = Get-WtWorkHours -From ''; $c['work.halfDay'] = $v; (Get-WtWorkHoursErrors $c).Contains('work.halfDay') })
    Assert-Wt '반차 나누는 시각: 시작 · 끝 밖이거나 형식이 틀리면 오류, 비우면 괜찮다' ($halfErrors -notcontains $false -and -not (Get-WtWorkHoursErrors (Get-WtWorkHours -From '')).Contains('work.halfDay')) ($halfErrors -join ',')
    Add-WtWorkPeriod '2027-03-01'
    Set-WtWorkHours @{ 'work.start' = '08:30'; 'work.end' = '17:30'; 'work.days' = @(2, 3, 4, 5, 6) } -From '2027-03-01'
    $periodDoc = Read-WtJsonFile (Get-WtSettingsPath)
    Initialize-WtSettings
    Assert-Wt '업무시간 기간: 적용 시작일부터 새 규칙, 앞날은 처음부터 규칙(처음부터 키는 그대로), 다시 읽어도 같다' (
        (Get-WtWorkHours -Date '2027-03-01')['work.start'] -ceq '08:30' -and (Get-WtWorkHours -Date ([datetime]::new(2027, 2, 28)))['work.start'] -ceq '09:00' -and
        (Get-WtWorkHours -Date '2027-03-02')['work.from'] -ceq '2027-03-01' -and (Get-WtWorkHours -Date '2027-02-28')['work.from'] -ceq '' -and (Get-WtSetting 'work.start') -ceq '09:00' -and
        @($periodDoc.values.'work.periods').Count -eq 1 -and ((Get-WtWorkHours -From '2027-03-01')['work.days'] -join ',') -ceq '2,3,4,5,6' -and $null -eq (Get-WtWorkHours -From '2030-01-01'))
    $periodErrors = @(foreach ($try in @({ Add-WtWorkPeriod '2027-03-01' }, { Add-WtWorkPeriod '2027-3-1' }, { Set-WtWorkHours @{ 'work.end' = '08:00' } -From '2027-03-01' }, { Set-WtWorkHours @{ 'work.start' = '10:00' } -From '2030-01-01' }, { Remove-WtWorkPeriod '' })) {
            try { & $try; 'ok' } catch [System.ArgumentException] { 'refused' }
        })
    Assert-Wt '업무시간 기간: 같은 날 · 틀린 날짜 · 틀린 규칙 · 없는 기간 · 처음부터 지우기는 거부' (($periodErrors -join ',') -ceq 'refused,refused,refused,refused,refused' -and (Get-WtWorkHours -From '2027-03-01')['work.end'] -ceq '17:30') ($periodErrors -join ',')
    # 더 새 앱이 쓴 원소의 모르는 칸은 고쳐도 남고, 날짜를 못 읽거나 규칙이 틀린 원소는 계산에서만 빠진다(파일에는 남음)
    $rawPeriods = @(@(Get-WtSetting 'work.periods') | ForEach-Object { $p = [ordered]@{}; foreach ($n in $_.PSObject.Properties.Name) { $p[$n] = $_.$n }; $p['memo'] = '새 앱 칸'; $p }) +
        @([ordered]@{ from = 'nope'; days = @(1); start = '09:00'; end = '18:00'; lunchStart = '12:00'; lunchEnd = '13:00'; halfDay = '' },
            [ordered]@{ from = '2028-01-01'; days = @(1); start = '19:00'; end = '18:00'; lunchStart = '12:00'; lunchEnd = '13:00'; halfDay = '' })
    Set-WtSetting 'work.periods' $rawPeriods
    Set-WtWorkHours @{ 'work.halfDay' = '13:00' } -From '2027-03-01'
    Initialize-WtSettings
    $kept = @(Get-WtSetting 'work.periods' | Where-Object { $_.from -ceq '2027-03-01' })[0]
    Assert-Wt '업무시간 기간: 모르는 칸은 남고, 틀린 원소는 계산에서 빠진다' (@(Get-WtWorkPeriods).Count -eq 1 -and @(Get-WtSetting 'work.periods').Count -eq 3 -and $kept.memo -ceq '새 앱 칸' -and $kept.halfDay -ceq '13:00')
    Remove-WtWorkPeriod '2027-03-01'
    Assert-Wt '업무시간 기간: 지우면 그 기간의 날은 앞 규칙' ((Get-WtWorkHours -Date '2027-03-05')['work.start'] -ceq '09:00' -and @(Get-WtWorkPeriods).Count -eq 0)
    Write-WtJsonFile (Get-WtSettingsPath) $settingsBeforeHours
    Initialize-WtSettings

    # ---- 탭 목록 (가짜 탭) ----
    Register-WtAddon -Id 'test-b' -Title '나' -Order 20 -NewView { }
    Register-WtAddon -Id 'test-a' -Title '가' -Order 10 -NewView { }
    Register-WtAddon -Id 'test-c' -Title '다' -Order 10 -NewView { } -Required
    Assert-Wt '끈 탭은 메뉴 목록에서 빠진다' (-not (@(Get-WtAddon | ForEach-Object Id) -contains 'test-b') -and (@(Get-WtAddon -All | ForEach-Object Id) -contains 'test-b'))
    Set-WtSetting 'addons.disabled' @('test-c')
    Assert-Wt '꼭 있어야 하는 탭은 꺼도 메뉴에 남는다' (@(Get-WtAddon | ForEach-Object Id) -contains 'test-c')
    Assert-Wt '탭 ID 조회: 필수 탭은 숨김 목록에 있어도 찾는다' ($null -ne (Get-WtAddon -Id 'test-c'))
    Set-WtSetting 'addons.disabled' @('test-b')
    Assert-Wt '탭 ID 조회: 꺼진 탭은 제외하고 -All에서만 찾는다' (
        $null -eq (Get-WtAddon -Id 'test-b') -and (Get-WtAddon -All -Id 'test-b').Title -ceq '나' -and $null -eq (Get-WtAddon -Id 'not-registered'))
    Set-WtSetting 'addons.disabled' @()
    Assert-Wt '메뉴 순서: Order가 같으면 ID 순서' ((@(Get-WtAddon | ForEach-Object Id) -join ',') -eq 'test-a,test-c,test-b') (@(Get-WtAddon | ForEach-Object Id) -join ',')
    Register-WtAddon -Id 'test-a' -Title '가2' -Order 10 -NewView { }
    Assert-Wt '같은 ID로 다시 등록하면 바꾼다' (@(Get-WtAddon -All | Where-Object Id -eq 'test-a').Count -eq 1 -and (Get-WtAddon -Id 'test-a').Title -eq '가2')

    # ---- 탭 안 모듈 (가짜 탭 · 가짜 모듈) ----
    # 앱은 전체 경로 순서로 불러서 모듈이 탭보다 먼저 불릴 수 있다
    Register-WtPart -Parent 'test-parts' -Id 'late' -Title '뒤' -Icon 0xE8A5 -Order 20 -NewList { } -NewView { } -KeyPrefix 'late:' -Help '뒤 모듈 설명' -Shortcuts @('F6', '뒤 모듈 일')
    $partsEarly = @(Get-WtPart -Parent 'test-parts').Count
    $partsEarlyAll = @(Get-WtPart -Parent 'test-parts' -All).Count
    Register-WtAddon -Id 'test-parts' -Title '모듈 탭' -Order 30 -NewView { } -Help '탭 설명' -Shortcuts @(, @('F1', '탭 일'))
    Assert-Wt '모듈 등록: 탭보다 먼저 등록해도 탭이 생기면 보인다 (그 전에는 -All에서만)' ($partsEarly -eq 0 -and $partsEarlyAll -eq 1 -and (Get-WtPart -Parent 'test-parts').Id -ceq 'late') "$partsEarly/$partsEarlyAll"
    $oneHelp = @(Get-WtAddonHelp (Get-WtAddon -Id 'test-parts')) -join '|'
    $oneKeys = @(Get-WtAddonShortcuts (Get-WtAddon -Id 'test-parts') | ForEach-Object { $_ -join '=' }) -join '|'
    Register-WtPart -Parent 'test-parts' -Id 'early' -Title '앞' -Order 10 -NewList { } -NewView { } -KeyPrefix 'a:', 'b:' -Shortcuts @(@('F7', '앞 모듈 일'), @('F8', '주제 있는 일', '앞 주제'))
    Register-WtPart -Parent 'test-none' -Id 'lost' -Title '탭 없음' -NewList { } -NewView { }
    Assert-Wt '모듈 등록: Order 순서로, 없는 탭의 모듈은 어디에도 보이지 않는다' (
        (@(Get-WtPart -Parent 'test-parts').Id -join ',') -ceq 'early,late' -and @(Get-WtPart -Parent 'test-none').Count -eq 0 -and 'lost' -notin @(Get-WtPart).Id -and 'lost' -in @(Get-WtPart -All).Id -and
        (Get-WtPart -Parent 'test-parts' -Id 'late').Icon -eq 0xE8A5 -and $null -eq (Get-WtPart -Parent 'test-parts' -Id 'lost') -and
        @(Get-WtPart -Parent 'test-parts' -Id '').Count -eq 0 -and @(Get-WtPart -Parent '' -All).Count -eq 0)
    Register-WtPart -Parent 'test-parts' -Id 'late' -Title '뒤2' -Order 20 -NewList { } -NewView { } -KeyPrefix 'late:' -Help '뒤 모듈 설명' -Shortcuts @('F6', '뒤 모듈 일')
    Register-WtPart -Parent 'test-none' -Id 'late' -Title '다른 탭의 같은 Id' -NewList { } -NewView { } -KeyPrefix 'late:'
    Assert-Wt '모듈 등록: 같은 탭의 같은 Id는 바꾸고, 다른 탭의 같은 Id · 키 앞 글은 따로다' (
        @(Get-WtPart -Parent 'test-parts' -All).Count -eq 2 -and (Get-WtPart -Parent 'test-parts' -Id 'late').Title -ceq '뒤2' -and (Get-WtPart -Parent 'test-none' -Id 'late' -All).Title -ceq '다른 탭의 같은 Id')
    $partsBad = @(foreach ($bad in @(
                @{ Id = 'bad'; KeyPrefix = 'b:' }, @{ Id = 'bad'; KeyPrefix = 'nocolon' }, @{ Id = 'Bad' }, @{ Id = 'bad'; Shortcuts = @(, @('F1')) }, @{ Id = 'bad'; ConfirmExit = @{ Pending = { } } })) {
            try { Register-WtPart -Parent 'test-parts' -Title '나쁨' -NewList { } -NewView { } @bad; 'ok' } catch { $_.Exception.Message }
        })
    Assert-Wt '모듈 등록: 다른 모듈이 쓰는 키 앞 글 · 모양이 틀린 값은 거부하고 등록하지 않는다' (
        $partsBad.Count -eq 5 -and $partsBad[0] -ceq "모듈 'test-parts/bad'의 키 앞 글 'b:'은(는) 모듈 'early'이(가) 이미 씁니다." -and
        $partsBad[3] -like "모듈 'test-parts/bad'의 단축키는*" -and $partsBad[4] -ceq "모듈 'test-parts/bad'의 ConfirmExit에는 Confirm(함수)가 필요합니다." -and
        $partsBad -cnotcontains 'ok' -and @(Get-WtPart -Parent 'test-parts' -All).Count -eq 2) ($partsBad -join ' / ')
    $twoHelp = @(Get-WtAddonHelp (Get-WtAddon -Id 'test-parts')) -join '|'
    $twoKeys = @(Get-WtAddonShortcuts (Get-WtAddon -Id 'test-parts') | ForEach-Object { $_ -join '=' }) -join '|'
    Assert-Wt '모듈 도움말: 탭 것 뒤에 모듈 것을 잇고, 모듈이 둘 이상이면 주제 없는 단축키에 모듈 이름을 붙인다' (
        $oneHelp -ceq '탭 설명|뒤 모듈 설명' -and $oneKeys -ceq 'F1=탭 일|F6=뒤 모듈 일' -and $twoHelp -ceq '탭 설명|뒤 모듈 설명' -and
        $twoKeys -ceq 'F1=탭 일|F7=앞 모듈 일=앞|F8=주제 있는 일=앞 주제|F6=뒤 모듈 일=뒤2') "$oneHelp / $oneKeys / $twoHelp / $twoKeys"
    Set-WtSetting 'addons.disabled' @('test-parts')
    Assert-Wt '모듈 등록: 꺼진 탭의 모듈은 빠지고, -All에서만 나온다' (@(Get-WtPart -Parent 'test-parts').Count -eq 0 -and (@(Get-WtPart -Parent 'test-parts' -All).Id -join ',') -ceq 'early,late')
    Set-WtSetting 'addons.disabled' @()
    & (Get-Module Addons) {
        for ($i = $script:addons.Count - 1; $i -ge 0; $i--) { if ($script:addons[$i].Id -ceq 'test-parts') { $script:addons.RemoveAt($i) } }
        $script:parts.Clear()
    }

    # ---- 값 공급자 (가짜 탭, 가짜 공급자) ----
    $valueSpec = @{ Name = '가짜 대장'; Item = '가짜 항목'; Names = '가짜 이름', '가짜 경로'
        Find = { param($Text) @{ Key = 'k1'; Title = "찾음 $Text"; Sub = ''; Group = '' } }; Values = { param($Key) if ($Key -ceq 'k1') { @{ '가짜 이름' = '값'; '가짜 경로' = '' } } } }
    Register-WtValueSource -Parent 'test-values' -Id 'one' @valueSpec
    $valuesEarly = @(Get-WtValueSource).Count
    Register-WtAddon -Id 'test-values' -Title '값 탭' -Order 40 -NewView { }
    Register-WtAddon -Id 'test-values2' -Title '앞 탭' -Order 35 -NewView { }
    Register-WtValueSource -Parent 'test-values2' -Id 'two' -Name '다른 대장' -Item '다른 항목' -Names '다른 이름' -Find { } -Values { }
    $valueList = @(Get-WtValueSource)
    $valueHit = @(& $valueList[1].Find '글')[0]
    Assert-Wt '값 공급자: 탭보다 먼저 등록해도 되고, 탭 순서로 이름 목록과 함수를 준다. 없는 항목의 값은 $null' (
        $valuesEarly -eq 0 -and ($valueList.Id -join ',') -ceq 'two,one' -and $valueList[1].Parent -ceq 'test-values' -and $valueList[1].Name -ceq '가짜 대장' -and
        $valueList[1].Item -ceq '가짜 항목' -and ($valueList[1].Names -join ',') -ceq '가짜 이름,가짜 경로' -and $valueHit.Key -ceq 'k1' -and $valueHit.Title -ceq '찾음 글' -and
        (& $valueList[1].Values 'k1')['가짜 이름'] -ceq '값' -and $null -eq (& $valueList[1].Values 'gone')) ($valueList.Id -join ',')
    $valueList[1].Names[0] = '바꿔 봄'
    Assert-Wt '값 공급자: 받은 목록을 고쳐도 등록은 그대로다' ((@(Get-WtValueSource)[1].Names -join ',') -ceq '가짜 이름,가짜 경로')
    $valueBad = @(foreach ($bad in @(
                @{ Parent = 'test-values2'; Id = 'three'; Names = '새 이름', '가짜 이름' }, @{ Parent = 'test-values'; Id = 'three'; Names = '다른 이름' },
                @{ Parent = 'test-values'; Id = 'three'; Names = '새 이름', '새 이름' }, @{ Parent = 'test-values'; Id = 'one'; Names = '다른 이름' }, @{ Parent = 'test-values'; Id = 'Bad'; Names = '새 이름' })) {
            try { Register-WtValueSource -Name '나쁨' -Item '나쁨' -Find { } -Values { } @bad; 'ok' } catch { $_.Exception.Message }
        })
    Assert-Wt '값 공급자: 다른 공급자와 겹치는 이름, 한 등록 안의 같은 이름, 틀린 ID는 거부하고 앞 등록을 지킨다' (
        $valueBad.Count -eq 5 -and $valueBad -cnotcontains 'ok' -and $valueBad[0] -ceq "값 공급자 'test-values2/three'의 이름 '가짜 이름'은(는) 'test-values/one'이(가) 이미 씁니다." -and
        (@(Get-WtValueSource).Id -join ',') -ceq 'two,one' -and (@(Get-WtValueSource)[1].Names -join ',') -ceq '가짜 이름,가짜 경로') ($valueBad -join ' / ')
    $valueVersion = Get-WtRegistrationVersion
    Register-WtValueSource -Parent 'test-values' -Id 'one' -Name '바꾼 대장' -Item '가짜 항목' -Names '가짜 이름' -Find { } -Values { }
    Register-WtValueSource -Parent 'test-values' -Id 'more' -Name '셋째' -Item '셋째' -Names '가짜 경로' -Find { } -Values { }
    Assert-Wt '값 공급자: 같은 탭의 같은 Id는 제자리에서 바꾸고, 놓은 이름은 다른 공급자가 쓸 수 있다. 등록 번호도 오른다' (
        (@(Get-WtValueSource).Id -join ',') -ceq 'two,one,more' -and @(Get-WtValueSource)[1].Name -ceq '바꾼 대장' -and (Get-WtRegistrationVersion) -gt $valueVersion)
    Set-WtSetting 'addons.disabled' @('test-values')
    Assert-Wt '값 공급자: 꺼진 탭의 것은 주지 않는다' ((@(Get-WtValueSource).Id -join ',') -ceq 'two')
    Set-WtSetting 'addons.disabled' @()
    # 지연 로드: 파일 맨 위의 # @wt-value 선언만 읽어 이름을 주고, Find나 Values를 실제로 부를 때 그 탭만 불러온다
    $valueDir = Join-Path $test.App 'value-addons'
    [void][System.IO.Directory]::CreateDirectory((Join-Path $valueDir 'test-lazy-dir' 'part'))
    $global:wtValueLoads = [System.Collections.Generic.List[string]]::new()
    $valueHead = '# @wt-addon {"id":"ID","title":"가짜","icon":59425,"order":50,"parts":true}'
    $valueMark = '# @wt-value {"id":"ID","name":"지연 대장","item":"항목","names":["ID 이름","ID 경로"]}'
    $valueTab = '$global:wtValueLoads.Add("ID"); Register-WtAddon -Id "ID" -Title "가짜" -Order 50 -NewView { }'
    $valueReal = 'Register-WtValueSource -Parent "ID" -Id "ID" -Name "실제 대장" -Item "항목" -Names "ID 이름", "ID 경로" -Find { param($Text) @{ Key = "k"; Title = "ID $Text" } } -Values { param($Key) @{ "ID 이름" = "값 $Key" } }'
    # 묶음은 선언 둘이 한 파일의 맨 위에 이어지고, 개발 폴더는 하위 모듈의 첫 줄에 있다
    $valueFiles = @{ 'test-lazy-good.psm1' = $valueHead, $valueMark, $valueTab, $valueReal; 'test-lazy-bad.psm1' = $valueHead, $valueMark, $valueTab, $valueReal, 'throw "일부러 낸 로드 실패"'
        'test-lazy-off.psm1' = $valueHead, $valueMark, $valueTab, $valueReal; 'test-lazy-none.psm1' = $valueHead, $valueMark, $valueTab; 'test-lazy-plain.psm1' = $valueHead, $valueTab, $valueMark, $valueReal
        'test-lazy-dir/test-lazy-dir.psm1' = $valueHead, $valueTab; 'test-lazy-dir/part/part.psm1' = $valueMark, $valueReal }
    foreach ($name in $valueFiles.Keys) { [System.IO.File]::WriteAllLines((Join-Path $valueDir $name), [string[]]($valueFiles[$name] -creplace '\bID\b', $name.Split('/')[0].Replace('.psm1', ''))) }
    Import-WtAddonDirectory $valueDir
    Set-WtSetting 'addons.disabled' @('test-lazy-off')
    $valueIds = { @(Get-WtValueSource).Id -join ',' }
    $valueLazy = { @('bad', 'dir', 'good', 'none', 'off', 'plain' | Where-Object { (Get-WtAddon -Id "test-lazy-$_" -All).Lazy }) -join ',' }
    $valueWant = 'two,one,more,test-lazy-bad,test-lazy-dir,test-lazy-good,test-lazy-none'
    $valueFirst = & $valueIds; $valueList = @(Get-WtValueSource); $valueBy = @{}; foreach ($source in $valueList) { $valueBy[$source.Id] = $source }
    Assert-Wt '값 공급자: 선언이 있는 켜진 탭은 불러오지 않고도 이름 목록을 준다. 묶음 파일과 개발 폴더가 같다' ($valueFirst -ceq $valueWant -and -not $global:wtValueLoads.Count -and (& $valueLazy) -ceq 'bad,dir,good,none,off,plain' -and
        $valueBy['test-lazy-dir'].Name -ceq '지연 대장' -and ($valueBy['test-lazy-dir'].Names -join ',') -ceq 'test-lazy-dir 이름,test-lazy-dir 경로') "$valueFirst / $($global:wtValueLoads -join ',')"
    $valueFound = @(& $valueBy['test-lazy-good'].Find '글')[0].Title; $valueText = (& $valueBy['test-lazy-dir'].Values 'k')['test-lazy-dir 이름']; $valueAgain = (& $valueBy['test-lazy-good'].Values 'x')['test-lazy-good 이름']
    Assert-Wt '값 공급자: Find나 Values를 처음 부를 때 그 탭만 한 번 불러오고 실제 공급자의 결과를 준다' ($valueFound -ceq 'test-lazy-good 글' -and $valueText -ceq '값 k' -and $valueAgain -ceq '값 x' -and
        ($global:wtValueLoads -join ',') -ceq 'test-lazy-good,test-lazy-dir' -and (& $valueLazy) -ceq 'bad,none,off,plain' -and (& $valueIds) -ceq $valueWant -and
        (Get-WtValueSource | Where-Object Id -CEQ 'test-lazy-good').Name -ceq '실제 대장') "$valueFound / $valueText / $($global:wtValueLoads -join ',') / $(& $valueLazy)"
    $valueWhy = try { [void](& $valueBy['test-lazy-bad'].Find ''); 'ok' } catch { $_.Exception.Message }
    $valueKept = Get-WtValueSource | Where-Object Id -CEQ 'test-lazy-bad'
    Assert-Wt '값 공급자: 불러오지 못하면 이유를 올리고 선언만 읽은 자리로 돌아간다' ($valueWhy -like '*일부러 낸 로드 실패*' -and (& $valueLazy) -ceq 'bad,none,off,plain' -and (& $valueIds) -ceq $valueWant -and $valueKept.Name -ceq '지연 대장') "$valueWhy / $(& $valueIds)"
    [System.IO.File]::WriteAllLines((Join-Path $valueDir 'test-lazy-bad.psm1'), [string[]]($valueFiles['test-lazy-bad.psm1'][0..3] -creplace '\bID\b', 'test-lazy-bad'))
    Assert-Wt '값 공급자: 다음에 부르면 다시 불러 본다. 앞서 받은 함수도 그대로 쓸 수 있다' (@(& $valueBy['test-lazy-bad'].Find '다시')[0].Title -ceq 'test-lazy-bad 다시' -and (& $valueLazy) -ceq 'none,off,plain')
    $valueWhy = @(1..2 | ForEach-Object { try { [void](& $valueBy['test-lazy-none'].Values 'k'); 'ok' } catch { $_.Exception.Message } }) -join '|'
    Assert-Wt '값 공급자: 선언만 있고 실제로 등록하지 않는 탭은 이유를 올린다' ($valueWhy -ceq '값 공급자를 등록하지 못했습니다. test-lazy-none/test-lazy-none|값 공급자를 등록하지 못했습니다. test-lazy-none/test-lazy-none') $valueWhy
    [void](Import-WtAddon 'test-lazy-plain')
    Assert-Wt '값 공급자: 맨 위에 선언이 없는 탭은 불러온 뒤부터 준다' ((& $valueIds) -ceq "$valueWant,test-lazy-plain") (& $valueIds)
    # 개발 폴더의 모듈 파일과 값 선언은 따로 있어도 같은 모듈에 속한다.
    $partRoot = Join-Path $test.App 'part-addons'
    $partDir = Join-Path $partRoot 'test-lazy-frame' 'pane'
    [void][IO.Directory]::CreateDirectory($partDir)
    [IO.File]::WriteAllLines((Join-Path $partRoot 'test-lazy-frame/test-lazy-frame.psm1'),
        [string[]](@($valueHead, $valueTab) -creplace '\bID\b', 'test-lazy-frame'))
    $partMain = Join-Path $partDir 'Pane.psm1'
    $partLines = @(
        '# @wt-part {"id":"pane","title":"한 칸","icon":59425,"order":20,"keyPrefix":["pane:"]}'
        'Register-WtPart -Parent test-lazy-frame -Id pane -Title "한 칸" -Icon 59425 -Order 20 -KeyPrefix pane: -NewList {} -NewView {}'
    )
    [IO.File]::WriteAllLines($partMain, [string[]]$partLines)
    $partData = Join-Path $partDir 'PaneData.psm1'
    $partValues = [string[]](@($valueMark, $valueReal) -creplace '\bID\b', 'test-lazy-frame')
    [IO.File]::WriteAllLines($partData, [string[]]($partValues + 'throw "모듈 읽기 실패"'))
    Import-WtAddonDirectory $partRoot
    $frame = Get-WtAddon -Id test-lazy-frame
    $pane = Get-WtPart test-lazy-frame pane
    $provider = Get-WtValueSource | Where-Object Parent -CEQ test-lazy-frame
    $partVersion = Get-WtRegistrationVersion
    Assert-Wt '모듈 목록과 설정 조회는 필요한 선언만 쓴다' (
        !(Get-WtAddonSettingRows -AddonId test-lazy-frame) -and $frame.Lazy.Files.Count -eq 1 -and $pane.Lazy.Files.Count -eq 2 -and
        $pane.KeyPrefix[0] -ceq 'pane:' -and $provider.PartId -ceq 'pane' -and !(Get-Module Pane,PaneData))
    Set-WtSetting 'addons.disabled' @('test-lazy-frame')
    Assert-Wt '꺼진 탭의 모듈과 값은 불러오지 않는다' (
        !(Get-WtPart test-lazy-frame) -and !(Get-WtValueSource | Where-Object Parent -CEQ test-lazy-frame) -and !(& $provider.Find '') -and $pane.Lazy)
    Set-WtSetting 'addons.disabled' @()
    $reason = try { [void](& $provider.Find ''); 'ok' } catch { $_.Exception.Message }
    Assert-Wt '모듈 중간 실패는 등록된 값과 모듈을 선언으로 되돌린다' (
        $reason -like '*모듈 읽기 실패*' -and $pane.Lazy -and $frame.Lazy -and
        (Get-WtValueSource | Where-Object Parent -CEQ test-lazy-frame).Name -ceq '지연 대장')
    [IO.File]::WriteAllLines($partData, $partValues)
    Assert-Wt '값 조회 재시도는 해당 모듈만 불러오고 등록 참조와 번호를 유지한다' (
        (& $provider.Values 'x')['test-lazy-frame 이름'] -ceq '값 x' -and $frame.Lazy -and !$pane.Lazy -and
        [object]::ReferenceEquals($pane,(Get-WtPart test-lazy-frame pane)) -and (Get-WtRegistrationVersion) -eq $partVersion)
    Get-Module Pane,PaneData | Remove-Module -Force
    Remove-Variable wtValueLoads -Scope Global
    Set-WtSetting 'addons.disabled' @()
    Get-Module 'test-lazy-*', 'part' | Remove-Module -Force
    & (Get-Module Addons) {
        for ($i = $script:addons.Count - 1; $i -ge 0; $i--) { if ($script:addons[$i].Id -like 'test-values*' -or $script:addons[$i].Id -like 'test-lazy-*') { $script:addons.RemoveAt($i) } }
        [void]$script:parts.RemoveAll([Predicate[hashtable]]{ param($p) $p.Parent -ceq 'test-lazy-frame' })
        $script:valueSources.Clear()
    }

    # ---- 연결 등록 목록 Related (가짜 탭, 일정 2단계 설계 13.4) ----
    $relatedSpec = @{ Name = '가짜 항목'; Find = { param($Keys) }; Pick = { param($Exclude) }; New = { param($Seed) 'k1' }; Edit = { param($Key, $New) } }
    Register-WtAddon -Id 'test-related' -Title '가짜 연결' -Icon 0xE8A5 -NewView { } -Related $relatedSpec
    Register-WtAddon -Id 'test-related2' -Title '가짜 연결 2' -NewView { } -Related (@{ Templates = @(@{ Id = 'a'; Name = '가' }, @{ Id = 'b'; Name = '나' }) } + $relatedSpec)
    $relatedBad = foreach ($bad in @(@{ Find = { } }, @{ Name = '빠짐'; Find = { }; Pick = { }; New = { } }, @{ Name = '틀'; Find = { }; Pick = { }; New = { }; Edit = { }; Templates = @(@{ Id = 'x' }) })) {
        try { Register-WtAddon -Id 'test-related-bad' -Title '나쁨' -NewView { } -Related $bad; 'ok' } catch { 'throw' }
    }
    $rel = @(Get-WtRelatedSource | Where-Object Page -like 'test-related*')
    Set-WtSetting 'addons.disabled' @('test-related2')
    $relOff = @(Get-WtRelatedSource | Where-Object Page -like 'test-related*' | ForEach-Object Page) -join ','
    Set-WtSetting 'addons.disabled' @()
    Assert-Wt '연결 등록: Name · Find · Pick · New · Edit(모달로 열기)가 있어야 하고, 틀이 없으면 「새 ‹Name›」 하나, 끈 탭은 빠진다' (
        ($relatedBad -join ',') -ceq 'throw,throw,throw' -and $rel.Count -eq 2 -and $rel[0].Page -ceq 'test-related' -and $rel[0].Icon -eq 0xE8A5 -and
        @($rel[0].Templates).Count -eq 1 -and $rel[0].Templates[0].Name -ceq '새 가짜 항목' -and (@($rel[1].Templates | ForEach-Object Id) -join ',') -ceq 'a,b' -and
        (& $rel[0].New @{}) -ceq 'k1' -and $rel[0].Edit -is [scriptblock] -and $null -eq $rel[0].PSObject.Properties['Window'] -and $relOff -ceq 'test-related' -and @(Get-WtRelatedSource -Page 'test-related').Count -eq 1 -and
        @(Get-WtRelatedSource -Page 'test-a').Count -eq 0) "$($relatedBad -join ',') / $relOff"

    # ---- 달력 등록 목록 (가짜 탭) ----
    Register-WtAddon -Id 'test-calendar' -Title '가짜 달력' -NewView { } -CalendarItems {
        param([datetime]$From, [datetime]$To)
        [pscustomobject]@{ Date = $From; Kind = 'test'; Text = '가짜 표시'; Style = 'Success'; AllDay = $false; Time = '09:00'; Id = 'test-item'; Page = 'test-calendar' }
        [pscustomobject]@{ Date = $To.AddDays(1); Kind = 'test'; Text = '범위 밖'; Style = 'Success'; AllDay = $true; Time = $null; Id = 'outside' }
    }
    Register-WtAddon -Id 'test-calendar-bad' -Title '가짜 실패' -NewView { } -CalendarItems { throw '일부러 낸 달력 오류' }
    $cr = Get-WtCalendarItems ([datetime]::new(2026, 11, 3)) ([datetime]::new(2026, 11, 4))
    Assert-Wt '달력: 출처 하나 실패해도 휴무일 · 다른 탭은 날짜별로 반환, 범위 밖 제외' (-not $cr.Success -and $cr.Items.Count -eq 2 -and
        $cr.Days.Count -eq 2 -and $cr.Days[0].Items.Count -eq 2 -and $cr.Days[1].Items.Count -eq 0 -and $cr.Errors.Count -eq 1 -and
        $cr.Errors[0].Page -ceq 'test-calendar-bad' -and $cr.Errors[0].Reason -like '*일부러*') (Get-WtTestJsonCore $cr.Errors)
    $cr = Get-WtCalendarItems ([datetime]::new(2026, 11, 3)) ([datetime]::new(2026, 11, 4)) -Exclude @('test-calendar', 'test-calendar-bad')
    Assert-Wt '달력: 호출 탭 제외, 코어 공용 휴무일은 남음' ($cr.Success -and $cr.Items.Count -eq 1 -and $cr.Items[0].Source -ceq 'holidays')
    Set-WtSetting 'addons.disabled' @('test-calendar-bad')
    $cr = Get-WtCalendarItems ([datetime]::new(2026, 11, 3)) ([datetime]::new(2026, 11, 4))
    Assert-Wt '달력: 끈 탭은 호출하지 않음' ($cr.Success -and $cr.Items.Count -eq 2)
    Register-WtAddon -Id 'test-calendar' -Title '가짜 달력' -NewView { }
    $cr = Get-WtCalendarItems ([datetime]::new(2026, 11, 3)) ([datetime]::new(2026, 11, 4))
    Assert-Wt '달력: 표시 함수 없이 다시 등록하면 옛 출처 해제' ($cr.Success -and $cr.Items.Count -eq 1)
    Register-WtCalendarSource -Id 'test-malformed' -CalendarItems { [pscustomobject]@{ Date = '내일' } }
    $cr = Get-WtCalendarItems ([datetime]::new(2026, 11, 3)) ([datetime]::new(2026, 11, 4))
    Assert-Wt '달력: 잘못된 항목 모양도 출처 오류로 격리' ($cr.Items.Count -eq 1 -and $cr.Errors[0].Source -ceq 'test-malformed')
    Register-WtCalendarSource -Id 'test-malformed' -CalendarItems $null
    Set-WtSetting 'addons.disabled' @()
    Register-WtAddon -Id 'test-calendar-bad' -Title '가짜 실패' -NewView { }

    # ---- 연 기록 · 홈 자리 (가짜 탭) ----
    Register-WtAddon -Id 'test-links' -Title '출처' -NewView { } -ShortcutExists { param($Key) $Key -cne 'gone' } -HomeCard { } -HomeSlot main -HomeOrder 10
    Register-WtAddon -Id 'test-side' -Title '옆' -NewView { } -HomeCard { } -HomeSlot side -HomeOrder 20 -CalendarHost
    Register-WtAddon -Id 'test-main' -Title '뒤' -NewView { } -HomeCard { } -HomeSlot main -HomeOrder 30
    Assert-Wt '홈 카드: 자리별 순서 · 달력 주인 등록' ((@(Get-WtHomeCards).Id -join ',') -ceq 'test-links,test-main,test-side' -and (Get-WtCalendarHost).Id -ceq 'test-side')
    Register-WtAddon -Id 'test-two-cards' -Title '두 카드' -NewView { } -HomeCards @(
        @{ Slot = 'main'; Order = 15; Card = { '가짜 본문' } }, @{ Slot = 'side'; Order = 25; Card = { '가짜 옆' } })
    $twoCards = @(Get-WtHomeCards | Where-Object Id -ceq 'test-two-cards')
    Assert-Wt '홈 카드: 탭 하나의 서로 다른 자리 두 카드 · 기존 단일 카드와 정렬' ($twoCards.Count -eq 2 -and
        $twoCards[0].HomeSlot -ceq 'main' -and $twoCards[0].HomeOrder -eq 15 -and (& $twoCards[0].HomeCard) -ceq '가짜 본문' -and
        $twoCards[1].HomeSlot -ceq 'side' -and $twoCards[1].HomeOrder -eq 25 -and (& $twoCards[1].HomeCard) -ceq '가짜 옆' -and
        (@(Get-WtHomeCards).Id -join ',') -ceq 'test-links,test-two-cards,test-main,test-side,test-two-cards')
    Register-WtAddon -Id 'test-two-cards' -Title '두 카드' -NewView { }
    function New-WtTestShortcut([string]$Key, [string]$Title, [object[]]$Uses, [bool]$Pinned = $false, $Order = $null) {
        [pscustomobject]@{ id = $Key; page = 'test-links'; key = $Key; title = $Title; sub = ''; icon = 0xE8A5; uses = @($Uses); pinned = $Pinned; pinOrder = $Order; future = @{ keep = '보존' } }
    }
    $scNow = [DateTimeOffset]::Now
    $useSeries = @(foreach ($i in 205..1) { Get-WtStamp $scNow.AddMinutes(-$i) })
    $recentUses = & (Get-Module Shortcuts) { param($a, $now) @(Get-WtShortcutUses @{ uses = $a } $now) } $useSeries $scNow
    Assert-Wt '바로 가기: 시간순인 기록도 뒤의 200개만 유지' (
        $recentUses.Count -eq 200 -and $recentUses[0] -ceq $useSeries[5] -and $recentUses[-1] -ceq $useSeries[-1])
    $scRecent = Get-WtStamp $scNow.AddMinutes(-1); $scEarlier = Get-WtStamp $scNow.AddDays(-1); $scOld = Get-WtStamp $scNow.AddDays(-31)
    $scItems = @(
        (New-WtTestShortcut 'many' '많음' @($scRecent, $scEarlier, $scEarlier)),
        (New-WtTestShortcut 'recent' '최근' @($scRecent, $scEarlier)),
        (New-WtTestShortcut 'z' '나' @($scEarlier, $scEarlier)), (New-WtTestShortcut 'a' '가' @($scEarlier, $scEarlier)),
        (New-WtTestShortcut 'pin-second' '가 고정' @() $true 2), (New-WtTestShortcut 'pin-first' '나 고정' @() $true 1),
        (New-WtTestShortcut 'old' '지난 기록' @($scOld)), (New-WtTestShortcut 'gone' '없어진 항목' @($scRecent))
    )
    $scItems += ,$null; $scItems += ,@('모르는', '목록'); $scItems += ,@()
    [void](Save-WtStore (Open-WtStore 'shortcuts' 1) $scItems -Extra @{ futureTop = @{ keep = 7 } })
    $ranked = @(Get-WtShortcuts)
    Assert-Wt '바로 가기: 고정 → 횟수 → 최근 → 제목 · 30일 밖/없어진 항목 제외' (($ranked.Key -join ',') -ceq 'pin-first,pin-second,many,recent,a,z' -and $ranked[2].Count -eq 3) ($ranked.Key -join ',')
    $seenKeys = [Collections.Generic.List[string]]::new()
    $links = Get-WtAddon -Id test-links
    $exists = $links.ShortcutExists
    $links.ShortcutExists = { param($Key) $seenKeys.Add($Key); $Key -ne 'pin-first' }.GetNewClosure()
    $links.ShortcutTitle = { param($Key) if ($Key -eq 'z') { '가' } elseif ($Key -eq 'a') { '나' } }
    $firstLinks = @(Get-WtShortcuts -Max 4)
    Assert-Wt '바로 가기는 사라진 상위 항목을 건너뛰고 마지막 동점까지 확인한 뒤 멈춘다' (
        ($firstLinks.Key -join ',') -ceq 'pin-second,many,recent,z' -and $seenKeys.Count -eq 6 -and !$seenKeys.Contains('gone')) ($seenKeys -join ',')
    $links.ShortcutExists = $exists
    $links.ShortcutTitle = $null
    Set-WtSetting 'addons.disabled' @('test-links')
    Assert-Wt '바로 가기: 꺼진 탭 제외 · 저장 유지' (@(Get-WtShortcuts).Count -eq 0 -and (Open-WtStore 'shortcuts' 1).Items.Count -eq 11)
    Set-WtSetting 'addons.disabled' @()
    Add-WtUse -Page test-links -Key many -Title '많음' -Sub '시험'
    $scRound = Open-WtStore 'shortcuts' 1
    Assert-Wt '바로 가기 왕복: 모르는 맨 위/항목 칸 · null · 목록 · 빈 목록 보존' ($scRound.Doc.futureTop.keep -eq 7 -and $scRound.Items[0].future.keep -ceq '보존' -and
        $scRound.Items.Count -eq 11 -and $null -eq $scRound.Items[8] -and $scRound.Items[9][1] -ceq '목록' -and $scRound.Items[10] -is [array] -and $scRound.Items[10].Count -eq 0)
    Set-WtHomePin -Page test-links -Key a -Title '가' -Pinned $true
    Set-WtHomePin -Page test-links -Key a -Title '가' -Pinned $true
    Assert-Wt '홈 고정: 중복 고정은 순서 유지' ((Test-WtHomePin test-links a) -and (@(Get-WtShortcuts).Key -join ',') -ceq 'pin-first,pin-second,a,many,recent,z')
    Set-WtHomePin -Page test-links -Key a -Title '가' -Pinned $false
    Assert-Wt '홈 고정 해제' (-not (Test-WtHomePin test-links a))
    $scStore = Open-WtStore 'shortcuts' 1; $scCopy = @(Copy-WtItem $scStore.Items)
    $scCopy[0].uses = @($scOld) + @(1..205 | ForEach-Object { Get-WtStamp $scNow.AddSeconds(-$_) })
    [void](Save-WtStore $scStore $scCopy)
    Add-WtUse -Page test-links -Key many -Title '많음'
    $scSaved = (Open-WtStore 'shortcuts' 1).Items[0]
    Assert-Wt '연 기록: 30일 밖 버림 · 최근 200회 제한' ($scSaved.uses.Count -eq 200 -and $scSaved.uses -cnotcontains $scOld -and @($scSaved.uses | Where-Object { (ConvertFrom-WtStamp $_) -lt (ConvertFrom-WtStamp (Get-WtStamp $scNow.AddSeconds(-199))) }).Count -eq 0)
    # 기록 순서와 표시 순서를 반대로 놓고, 화면 밖의 대상에는 접근하지 않는지 본다.
    $manyLinks = @(foreach ($i in 800..1) { New-WtTestShortcut "k$i" "항목 $i" @((Get-WtStamp $scNow.AddMinutes(-$i))) })
    Write-WtStore -Name shortcuts -Items $manyLinks
    $seenKeys.Clear()
    $seenTitles = [Collections.Generic.List[string]]::new()
    $links.ShortcutExists = { param($Key) $seenKeys.Add($Key); $true }.GetNewClosure()
    $links.ShortcutTitle = { param($Key) $seenTitles.Add($Key); "새 이름 $Key" }.GetNewClosure()
    $top = @(Get-WtShortcuts)
    Assert-Wt '바로 가기 800건에서 동점이 없으면 표시할 여덟 건만 존재와 제목을 조회한다' (
        ($top.Key -join ',') -ceq 'k1,k2,k3,k4,k5,k6,k7,k8' -and $top[-1].Title -ceq '새 이름 k8' -and
        $seenKeys.Count -eq 8 -and $seenTitles.Count -eq 8)
    foreach ($id in 'test-links', 'test-side', 'test-main') { Register-WtAddon -Id $id -Title '검사 끝' -NewView { } }

    $scHours = Get-WtWorkHours
    Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5); 'work.start' = '10:00'; 'work.end' = '19:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00' }
    Register-WtCalendarSource -Id 'test-marks' -CalendarItems {
        foreach ($spec in @(@('2026-11-02', 'work', '10:00'), @('2026-11-03', 'overtime', '19:30'), @('2026-11-04', 'leave', ''), @('2026-11-05', 'public', ''), @('2026-11-07', 'work', '11:00'))) {
            [pscustomobject]@{ Date = ConvertFrom-WtDateText $spec[0]; Kind = $spec[1]; Text = $spec[1]; Style = 'Sub'; AllDay = -not [bool]$spec[2]; Time = $spec[2]; Id = $spec[0] }
        }
    }
    $marksData = Get-WtCalendarItems ([datetime]'2026-11-02') ([datetime]'2026-11-08')
    $marks = @(2, 3, 4, 5, 7, 8 | ForEach-Object { Get-WtCalendarMark ([datetime]::new(2026, 11, $_)) $marksData.Items })
    Assert-Wt '작은 달력: 평소 근무일은 표시 없음 · 휴가 · 공휴일 · 쉬는 날 출근과 업무외는 같은 색' ($marks[0].Kind -ceq '' -and -not $marks[0].DayOff -and
        $marks[1].Kind -ceq 'over' -and $marks[1].Back -ceq 'B.Cal.Overtime.Bg' -and $marks[1].Fore -ceq 'B.Cal.Overtime.Text' -and
        $marks[2].Kind -ceq 'leave' -and $marks[2].Back -ceq 'B.Cal.Leave.Bg' -and $marks[2].DayOff -and
        $marks[3].Kind -ceq 'off' -and $marks[3].Back -ceq 'B.Status.Error.Bg' -and $marks[3].DayOff -and
        $marks[4].Kind -ceq 'over' -and $marks[4].DayOff -and $marks[5].Kind -ceq '' -and $marks[5].DayOff -and $marks[5].Back -ceq '')
    Register-WtCalendarSource -Id 'test-marks' -CalendarItems $null
    # 4단계(설계 15.5): 반차(AllDay = $false인 휴가)는 숫자 바탕만 휴가 색이고 쉬는 날이 아니다. 일요일 근무 요일(7)도 그날 규칙대로
    $halfDay = [pscustomobject]@{ Date = [datetime]::new(2026, 11, 4); Kind = 'leave'; AllDay = $false; Time = '09:00'; Text = '오전 반차' }
    $halfMark = Get-WtCalendarMark ([datetime]::new(2026, 11, 4)) @($halfDay)
    Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5, 6, 7) }
    $sundayWork = Get-WtCalendarMark ([datetime]::new(2026, 11, 8)) @()
    Add-WtWorkPeriod '2026-11-09'
    Set-WtWorkHours @{ 'work.days' = @(1, 2) } -From '2026-11-09'
    # 11/8 일요일(처음부터 규칙: 일 근무) · 11/11 수요일(11/9부터 규칙: 월 · 화만 근무)
    $periodMarks = @(8, 11 | ForEach-Object { (Get-WtCalendarMark ([datetime]::new(2026, 11, $_)) @()).DayOff })
    Remove-WtWorkPeriod '2026-11-09'
    Assert-Wt '달력 표시: 반차는 휴가 색이지만 쉬는 날 아님, 일요일 근무 요일 · 기간마다 다른 근무 요일을 그날 규칙으로' (
        $halfMark.Kind -ceq 'leave' -and -not $halfMark.DayOff -and -not $sundayWork.DayOff -and ($periodMarks -join ',') -ceq 'False,True' -and
        (Test-WtCalendarPartDay $halfDay) -and -not (Test-WtCalendarPartDay @{ Kind = 'leave' })) "$($halfMark.Kind) $($halfMark.DayOff) $($sundayWork.DayOff) $($periodMarks -join ',')"
    Set-WtWorkHours $scHours

    # ---- 날짜 메뉴 등록 목록 DateMenu (가짜 탭, 설계 15.6) ----
    Register-WtAddon -Id 'test-datemenu-a' -Title '가짜 가' -NewView { } -DateMenu { param([datetime]$Date) @{ Header = "가 $($Date.Day)"; Action = { param($Arg) $Arg }; Arg = 1 } }
    Register-WtAddon -Id 'test-datemenu-b' -Title '가짜 나' -NewView { } -DateMenu { param([datetime]$Date) throw '나 실패' }
    Register-WtAddon -Id 'test-datemenu-c' -Title '가짜 다' -NewView { } -DateMenu { param([datetime]$Date) @{ Header = '다 하나' }; '-'; @{ Header = '다 둘' } }
    $dateMenu = @(Get-WtDateMenuItems ([datetime]::new(2026, 11, 5, 15, 30, 0)) -Exclude 'test-datemenu-c' | Where-Object Page -like 'test-datemenu*')
    $dateMenuAll = @(Get-WtDateMenuItems ([datetime]::new(2026, 11, 5)) | Where-Object Page -like 'test-datemenu*')
    Set-WtSetting 'addons.disabled' @('test-datemenu-a')
    $dateMenuOff = @(Get-WtDateMenuItems ([datetime]::new(2026, 11, 5)) | Where-Object Page -like 'test-datemenu*' | ForEach-Object Page | Select-Object -Unique) -join ','
    Set-WtSetting 'addons.disabled' @()
    Assert-Wt '날짜 메뉴 등록: 탭마다 항목 · 실패는 Error로(다른 탭은 계속) · Exclude · 끈 탭은 빠짐 · 날짜는 0시로' (
        $dateMenu.Count -eq 2 -and $dateMenu[0].Item.Header -ceq '가 5' -and $dateMenu[0].Title -ceq '가짜 가' -and $dateMenu[1].Error -ceq '나 실패' -and $null -eq $dateMenu[1].Item -and
        $dateMenuAll.Count -eq 5 -and $dateMenuAll[3].Item -ceq '-' -and $dateMenuOff -ceq 'test-datemenu-b,test-datemenu-c') "$($dateMenu.Count) $($dateMenuAll.Count) $dateMenuOff"
    foreach ($id in 'test-datemenu-a', 'test-datemenu-b', 'test-datemenu-c') { Register-WtAddon -Id $id -Title '검사 끝' -NewView { } }

    # ---- 도움말 단축키 (가짜 탭) ----
    Register-WtAddon -Id 'test-x' -Title '엑스' -Order 30 -NewView { } -Shortcuts @(@('F5', '새로 고침'), @('Enter', '열기'))
    Register-WtAddon -Id 'test-y' -Title '와이' -Order 40 -NewView { } -Shortcuts (, @('F5', '새로 고침'))
    Register-WtAddon -Id 'test-one' -Title '하나' -Order 90 -NewView { } -Shortcuts @('F9', '혼자')
    Assert-Wt '단축키 한 쌍은 쉼표 없이 줘도 한 쌍' (@((Get-WtAddon -Id 'test-one').Shortcuts).Count -eq 1 -and (Get-WtAddon -Id 'test-one').Shortcuts[0][1] -eq '혼자')
    $threw = $false
    try { Register-WtAddon -Id 'test-bad' -Title '잘못' -NewView { } -Shortcuts @(@('F5', '새로 고침', '주제', '남는 값')) } catch { $threw = $true }
    Assert-Wt '모양이 틀린 단축키는 등록할 때 알린다' ($threw -and -not (Get-WtAddon -Id 'test-bad'))
    # 도움말 단축키는 탭마다 묶는다(11-24: 한 목록에 「탭: 설명」으로 이어 붙여 메모 것만 스무 줄이 넘었음). 셋째 값은 탭 안 주제
    $formatGroups = { (@(& (Get-Module Pages) { Get-WtAddon | ForEach-Object { Get-WtShortcutGroup $_ } }) | Where-Object { $_.Rows.Count -and $_.Title -in '엑스', '와이', '하나', '주제탭' } |
            ForEach-Object { "$($_.Title)[" + (($_.Rows | ForEach-Object { "$($_.Key)=$($_.What)$(if ($_.Topic) { "/$($_.Topic)" })" }) -join ',') + ']' }) -join '|' }
    $keyRows = & $formatGroups
    Assert-Wt '도움말 단축키: 메뉴 순서로 탭마다 묶고, 같은 키 · 설명도 탭마다 따로' ($keyRows -eq '엑스[F5=새로 고침,Enter=열기]|와이[F5=새로 고침]|하나[F9=혼자]') $keyRows
    Set-WtSetting 'addons.disabled' @('test-y')
    $keyRows = & $formatGroups
    Assert-Wt '도움말 단축키: 끈 탭은 뺀다' ($keyRows -eq '엑스[F5=새로 고침,Enter=열기]|하나[F9=혼자]') $keyRows
    Set-WtSetting 'addons.disabled' @()
    Register-WtAddon -Id 'test-topic' -Title '주제탭' -Order 95 -NewView { } -Shortcuts @(@('A', '가', '주1'), @('B', '나', '주2'), @('C', '다', '주1'), @('D', '라'))
    $keyRows = & $formatGroups
    Assert-Wt '도움말 단축키: 주제가 있으면 그 탭 안에서 처음 나온 주제 순서로 모은다' ($keyRows -like '*|주제탭`[A=가/주1,C=다/주1,B=나/주2,D=라`]') $keyRows
    Register-WtAddon -Id 'test-topic' -Title '검사 끝' -NewView { }

    # ---- 예전 데이터 가져오기 흐름 (가짜 탭) ----
    # 예전 WorkTool(WinForms)의 data 폴더는 정해진 CSV 이름으로 알아본다
    Write-WtTestLegacyCsv $test 'memo' "`"Id`"`n"
    Assert-Wt '예전 data 폴더를 찾는다' ((Find-WtLegacyFolder) -eq $test.Legacy) (Find-WtLegacyFolder)
    $legacyCalls = [pscustomobject]@{ Count = 0 }
    Register-WtAddon -Id 'test-legacy' -Title '가짜' -NewView { } -ImportLegacy {
        param($folder)
        $legacyCalls.Count++
        Write-WtStore -Name 'test-legacy' -Items @([ordered]@{ id = "n$($legacyCalls.Count)" })
        3
    }.GetNewClosure()
    $r = Import-WtLegacyData
    Assert-Wt '처음 실행: 저장소가 없는 탭만 가져온다' ($r.Count -eq 3 -and $r.Tabs -contains '가짜 3' -and $r.Folder -eq $test.Legacy) "($($r.Count) / $($r.Tabs -join ', '))"
    $r2 = Import-WtLegacyData
    Assert-Wt '가져올 탭이 없고 예전 경로를 지정하지 않았으면 위치 탐색도 생략한다' (!$r2.Folder)
    Assert-Wt '두 번째 실행: 이미 가져온 탭은 건너뛴다' ($r2.Count -eq 0 -and $legacyCalls.Count -eq 1)
    $r3 = Import-WtLegacyData -Force
    Assert-Wt '다시 가져오기는 덮어쓰고 .bak을 남긴다' ($r3.Count -eq 3 -and $legacyCalls.Count -eq 2 -and (Test-Path ((Get-WtStorePath 'test-legacy') + '.bak')))

    # ---- 테마 색 대비 ----
    $pairs = @(
        @('OnAccent', 'Accent', 4.5), @('OnAccent', 'Accent.Hover', 4.5), @('OnAccent', 'Accent.Pressed', 4.5), @('AccentStrong', 'AccentSoft', 4.5),
        @('Text', 'WindowBg', 4.5), @('Text', 'Sidebar', 4.5), @('Text', 'AccentSoft', 4.5), @('Text', 'Hover', 4.5),
        @('SubText', 'WindowBg', 4.5), @('SubText', 'Sidebar', 4.5), @('SubText', 'Card', 4.5),
        @('Text.Primary', 'Code.InlineBg', 4.5), @('NavText', 'Sidebar', 4.5), @('NavText', 'Hover', 4.5),
        @('InputBorder', 'Card', 3.0), @('Accent', 'Card', 3.0))
    Assert-Wt '테마 3판: 파스텔 일곱 색, 첫째가 기본' (((Get-WtPalette).Keys -join ',') -ceq 'sky,pink,green,yellow,purple,gray,black')
    $expectedPastels = @{
        sky = @('#DCEBFA', '#226EBE'); pink = @('#FADDE8', '#B83D69'); green = @('#E1F1CF', '#3F7D20'); yellow = @('#FBEDBF', '#856000')
        purple = @('#E9E0F8', '#7048B8'); gray = @('#E3E7EC', '#56606D'); black = @('#DEDFE2', '#2B2F36')
    }
    foreach ($name in (Get-WtPalette).Keys) {
        $c = Get-WtThemeColors -Name $name
        $bad = foreach ($p in $pairs) {
            $ratio = Get-WtContrast $c[$p[0]] $c[$p[1]]
            if ($ratio -lt $p[2]) { '{0}/{1} {2:N2}' -f $p[0], $p[1], $ratio }
        }
        Assert-Wt "테마 '$name' 색 대비" (-not $bad) ($bad -join ', ')
        $tint, $accent = $expectedPastels[$name]
        Assert-Wt "테마 '$name' 3판 강조 상태와 파스텔 면" ($c.Accent -ceq $accent -and $c['Accent.Hover'] -ceq (Get-WtMixedColor $accent '#000000' 0.1272) -and
            $c['Accent.Pressed'] -ceq (Get-WtMixedColor $accent '#000000' 0.2399) -and $c['Accent.Later'] -ceq (Get-WtMixedColor $accent '#FFFFFF' 0.6) -and
            $c.WindowBg -ceq (Get-WtMixedColor $tint '#FFFFFF' 0.55) -and $c.Sidebar -ceq $c.WindowBg -and $c.Card -ceq '#FFFFFF' -and
            $c['Bg.Subtle'] -ceq (Get-WtMixedColor $tint '#FFFFFF' 0.72) -and $c['Code.InlineBg'] -ceq $tint -and $c.AccentSoft -ceq (Get-WtMixedColor $tint '#FFFFFF' 0.35))
        $bad = foreach ($fg in 'Text.Primary', 'Text.Secondary', 'Text.Tertiary') {
            foreach ($bg in 'Bg.Canvas', 'Bg.Surface', 'Bg.Subtle', 'Bg.Raised', 'Bg.Selected', 'Fill.Hover.Surface', 'Fill.Pressed.Surface', 'Fill.Hover.Canvas', 'Fill.Pressed.Canvas', 'Fill.Selected.Nav', 'Fill.Hover.Subtle', 'Fill.Pressed.Subtle') {
                $ratio = Get-WtContrast $c[$fg] $c[$bg]
                if ($ratio -lt 4.5) { '{0}/{1} {2:N2}' -f $fg, $bg, $ratio }
            }
        }
        foreach ($bg in 'Bg.Canvas', 'Bg.Surface', 'Bg.Subtle', 'Bg.Selected', 'Fill.Hover.Surface', 'Fill.Pressed.Surface') {
            $ratio = Get-WtContrast $c['Accent.Text'] $c[$bg]
            if ($ratio -lt 4.5) { 'Accent.Text/{0} {1:N2}' -f $bg, $ratio }
        }
        Assert-Wt "테마 '$name' 2판 본문·보조·3차·강조 글자 AA 4.5:1" (-not $bad) ($bad -join ', ')
        $bad = foreach ($state in 'Success', 'Warning', 'Error', 'Info', 'Neutral') {
            if ((Get-WtContrast $c["Status.$state.Text"] $c["Status.$state.Bg"]) -lt 4.5 -or
                (Get-WtContrast $c["Status.$state.Text"] $c['Bg.Surface']) -lt 4.5 -or
                (Get-WtContrast $c["Status.$state.Icon"] $c['Bg.Surface']) -lt 3) { $state }
        }
        Assert-Wt "테마 '$name' 2판 상태 글자 AA·아이콘 대비" (-not $bad) ($bad -join ', ')
        # 글자 뒤 색(디자인 2절 「마감일 색」): 살구 + 파스텔 여섯. 보조 글자는 5.5:1, 본문 글자는 7:1
        $bad = foreach ($bg in @($c['Tint.Due']) + @('pink', 'yellow', 'green', 'sky', 'purple', 'gray' | ForEach-Object { (Get-WtPalette)[$_].Tint })) {
            $sub = Get-WtContrast $c['Text.Secondary'] $bg; $main = Get-WtContrast $c['Text.Primary'] $bg
            if ($sub -lt 5.5 -or $main -lt 7) { '{0} {1:N2}/{2:N2}' -f $bg, $sub, $main }
        }
        Assert-Wt "테마 '$name' 글자 뒤 색 위의 보조 글자 5.5:1 · 본문 7:1" (-not $bad) ($bad -join ', ')
        # 줄 전체에 까는 색(디자인 8절 「공유폴더 모듈」)과 그 줄에 올렸을 때의 색, 고른 줄. 표의 본문, 보조, 3차 글자가 모두 4.5:1 이상
        $bad = foreach ($bg in 'Tint.Off', 'Tint.Off.Row', 'Tint.Both', 'Tint.Both.Row', 'Bg.Selected') {
            foreach ($fg in 'Text.Primary', 'Text.Secondary', 'Text.Tertiary') { $ratio = Get-WtContrast $c[$fg] $c[$bg]; if ($ratio -lt 4.5) { '{0}/{1} {2:N2}' -f $fg, $bg, $ratio } }
        }
        Assert-Wt "테마 '$name' 줄 바탕 색 위의 글자 4.5:1, 바탕은 파스텔을 따르지 않는 고정값" (-not $bad -and $c['Tint.Off'] -ceq '#E3E7EC' -and $c['Tint.Both'] -ceq '#FBEDBF') ($bad -join ', ')
        Assert-Wt "테마 '$name' 메일의 빨강과 링크: 흰 바탕에서 4.5:1, 복사하는 서식과 같은 값" ((Get-WtContrast $c['Mail.Red'] '#FFFFFF') -ge 4.5 -and (Get-WtContrast $c['Mail.Link'] '#FFFFFF') -ge 4.5 -and
            (Get-WtMailStyle).Red.Contains($c['Mail.Red']) -and (Get-WtMailStyle).Link.Contains($c['Mail.Link']))
    }
    foreach ($k in 'Work', 'Over', 'Trip', 'Leave') {
        $c = Get-WtThemeColors -Name 'sky'
        Assert-Wt "근태 표시 '$k' 색 대비" ((Get-WtContrast $c["Att.$k"] $c["Att.${k}Bg"]) -ge 4.5)
    }
    $bad = foreach ($name in (Get-WtPalette).Keys) {
        $c = Get-WtThemeColors -Name $name
        foreach ($k in 'Blue', 'Teal', 'Green', 'Orange', 'Red', 'Purple', 'Gray') {
            foreach ($fg in "Callout.$k", 'Text') {
                $ratio = Get-WtContrast $c[$fg] $c["Callout.${k}Bg"]
                if ($ratio -lt 4.5) { '{0} {1}/{2} {3:N2}' -f $name, $fg, $k, $ratio }
            }
        }
        # 안내(Blue)는 파스텔을 따르지 않는 고정 파랑이라 어느 색에서도 주의(Orange)와 색 · 바탕이 다르다
        if ($c['Callout.Blue'] -cne '#1A5BBE' -or $c['Callout.BlueBg'] -cne '#E8F0FC' -or $c['Callout.Blue'] -ceq $c['Callout.Orange'] -or $c['Callout.BlueBg'] -ceq $c['Callout.OrangeBg']) { "$name 안내 = 주의" }
    }
    Assert-Wt '콜아웃 색: 일곱 색 모두 대비 4.5:1 이상 · 안내는 고정 파랑이라 노랑 테마에서도 주의와 구별됨' (-not $bad) ($bad -join ', ')
    $c = Get-WtThemeColors -Name 'sky'
    $bad = foreach ($k in 'Comment', 'String', 'Keyword', 'Number', 'Command', 'Variable', 'Type', 'Attr', 'Inserted', 'Deleted', 'Text') {
        $fg = if ($k -eq 'Text') { 'Text' } else { "Code.$k" }
        $ratio = Get-WtContrast $c[$fg] $c['Code.Bg']
        if ($ratio -lt 4.5) { '{0} {1:N2}' -f $fg, $ratio }
    }
    Assert-Wt '코드 색 대비 (코드 바탕 위)' (-not $bad) ($bad -join ', ')
    Assert-Wt '마크다운 · 다이어그램 색 대비' ((Get-WtContrast $c.Text $c['Md.Mark']) -ge 4.5 -and (Get-WtContrast $c.Text $c['Dia.NodeBg']) -ge 4.5 -and
        (Get-WtContrast $c.Text $c['Dia.NoteBg']) -ge 4.5 -and (Get-WtContrast $c.SubText $c['Dia.GroupBg']) -ge 4.5 -and
        (Get-WtContrast $c['Dia.Line'] $c.Card) -ge 3 -and (Get-WtContrast $c['Dia.NodeLine'] $c.Card) -ge 3)

    # 저장한 색을 따르고, 모르는 값은 저장 값을 그대로 둔 채 기본 파스텔로 표시한다.
    Set-WtSetting 'theme.color' 'pink'
    Assert-Wt '테마: 설정한 파스텔을 따른다' ((Get-WtThemeColors).Accent -ceq '#B83D69')
    Set-WtSetting 'theme.color' 'unknown'
    $savedTheme = Get-Content (Get-WtSettingsPath) -Raw | ConvertFrom-Json
    Assert-Wt '테마: 모르는 색은 하늘로 표시하고 파일의 값은 그대로 둔다' ((Get-WtThemeColors).Accent -ceq '#226EBE' -and $savedTheme.values.'theme.color' -ceq 'unknown')
    Set-WtSetting 'theme.color' 'sky'
    Assert-Wt '테마: 글자 2판 단계와 옛 크기 별칭' ((Get-WtFontSize 'Body') -eq 14 -and (Get-WtFontSize 'Small') -eq 12 -and
        (Get-WtFontSize 'Title') -eq 20 -and (Get-WtFontSize 'Memo.Body') -eq 15 -and (Get-WtFontSize 'BodyLine') -eq 24 -and
        (Get-WtFontSize 'MdH2') -eq 18 -and (Get-WtFontSize 'MdH3') -eq 16 -and (Get-WtFontSize 'Code') -eq 14)

    # ---- 마크다운 ----
    $md = @'
---
tags: [a, b]
---
# 제목 **굵게**

본문 [[다른 메모|별칭]] #태그 #123 %%숨김%% [링크](https://example.com) [파일](docs/a%20b.md)
둘째 줄

> [!warning]- 조심 **해**
> 본문

> [!NOTE]
> 깃허브 알림

> 그냥 인용

- [x] 끝남
- [ ] 할 일

| a | b |
|:--|--:|
| 1 | 2 |

```ps1
Get-Item C:\
```

각주[^1]

[^1]: 내용
'@
    $mm = ConvertTo-WtMarkdownModel $md
    $types = (@($mm.Blocks) | ForEach-Object T) -join ','
    Assert-Wt '마크다운: 블록 종류' ($types -eq 'props,heading,para,callout,callout,quote,list,table,code,para,footnotes') $types
    Assert-Wt '마크다운: 속성(--- 사이)' ($mm.Blocks[0].Items[0].Key -eq 'tags' -and $mm.Blocks[0].Items[0].Value -eq 'a, b')
    $p = $mm.Blocks[2].Inl
    $wiki = $p | Where-Object { $_.T -eq 'link' -and $_.Kind -eq 'wiki' }
    Assert-Wt '마크다운: 위키 링크' ($wiki.Target -eq '다른 메모' -and $wiki.Inl[0].Text -eq '별칭')
    Assert-Wt '마크다운: 태그 (숫자만은 태그 아님)' (@($p | Where-Object T -eq 'tag').Count -eq 1 -and ($p | Where-Object T -eq 'tag').Text -eq '태그')
    Assert-Wt '마크다운: %%주석%%은 빠진다' (-not ((Get-WtMarkdownSnippet '가 %%숨김%% 나') -match '숨김') -and -not (@($p | Where-Object { $_.T -eq 'text' -and $_.Text -match '숨김' }).Count))
    $links = @($p | Where-Object { $_.T -eq 'link' -and $_.Kind -ne 'wiki' })
    Assert-Wt '마크다운: 링크 종류 (주소 · 파일)' ($links[0].Kind -eq 'url' -and $links[1].Kind -eq 'file' -and $links[1].Target -eq 'docs/a b.md')
    Assert-Wt '마크다운: 줄바꿈 한 번' (@($p | Where-Object T -eq 'soft').Count -eq 1)
    $co = $mm.Blocks[3]
    Assert-Wt '마크다운: 콜아웃 종류 · 접기 · 제목' ($co.Kind -eq 'warning' -and $co.Fold -eq '-' -and (@($co.Title | ForEach-Object { if ($_.Inl) { $_.Inl[0].Text } else { $_.Text } }) -join '') -eq '조심 해' -and $co.Blocks.Count -eq 1)
    Assert-Wt '마크다운: 제목 없는 콜아웃은 종류 이름' ($mm.Blocks[4].Kind -eq 'note' -and $mm.Blocks[4].Title[0].Text -eq 'Note')
    Assert-Wt '마크다운: 할 일 목록' ($mm.Blocks[6].Items[0].Task -eq $true -and $mm.Blocks[6].Items[1].Task -eq $false -and $mm.Blocks[6].Items[0].Blocks[0].Inl[0].Text -eq '끝남')
    Assert-Wt '마크다운: 표 정렬' (($mm.Blocks[7].Align -join ',') -eq 'left,right' -and $mm.Blocks[7].Rows[0].Header)
    Assert-Wt '마크다운: 코드 블록' ($mm.Blocks[8].Lang -eq 'ps1' -and $mm.Blocks[8].Text -eq 'Get-Item C:\')
    Assert-Wt '마크다운: 각주' ($mm.Blocks[9].Inl[1].T -eq 'fn' -and $mm.Blocks[10].Items[0].Order -eq 1)
    Assert-Wt '마크다운: 제목 목록' ($mm.Headings.Count -eq 1 -and $mm.Headings[0].Text -eq '제목 굵게')
    $snip = Get-WtMarkdownSnippet "# 점검`n- [ ] 디스크`n- **로그** 확인`n| a | b |`n|--|--|`n[[메모|별칭]]"
    Assert-Wt '마크다운: 목록용 한 줄 요약' ($snip -eq '점검 · 디스크 · 로그 확인 · a  b · 별칭') $snip
    $longSnippet = "---`ntitle: 숨긴 제목`n---`n%%숨김%%`n# **첫 줄** &amp; [링크](https://example.com)`n| 항목 | 값 |`n|---|---|`n" + ("`n- [ ] [[메모|별칭]] <b>확인</b>" * 100)
    $wholeSnippet = Get-WtMarkdownSnippet $longSnippet 100000
    $prefixOk = $true
    foreach ($limit in 0,1,5,12,300) { if ((Get-WtMarkdownSnippet $longSnippet $limit) -cne $wholeSnippet.Substring(0, [Math]::Min($limit, $wholeSnippet.Length))) { $prefixOk = $false } }
    Assert-Wt '마크다운: 긴 글 요약도 속성·주석·줄 구분을 처리한 접두사와 같다' $prefixOk
    Assert-Wt '마크다운: 빈 글' ((ConvertTo-WtMarkdownModel '').Blocks.Count -eq 0 -and (Get-WtMarkdownSnippet '') -eq '')
    # 파일 링크: 메모 편집기는 경로를 <C:/a b/c.txt> · <//서버/공유/x>처럼 슬래시로 쓴다. 역슬래시 경로 · file: 주소도 그대로 된다
    $mdModule = Get-Module Markdown
    $fileLinks = @((ConvertTo-WtMarkdownModel '[a](<C:/a b/c.txt>) [b](<//srv/share/x>) [c](C:\x\y.log) [d](file:///C:/a%20b/c.txt) [e](file://srv/share/f.md)').Blocks[0].Inl | Where-Object T -eq 'link')
    $resolved = @($fileLinks | ForEach-Object { & $mdModule { param($t) Resolve-WtMdPath $t '' } $_.Target }) -join '|'
    Assert-Wt '마크다운: 파일 링크 종류 · 경로 풀기 (슬래시 · UNC · 역슬래시 · file:)' ((@($fileLinks | ForEach-Object Kind) -join ',') -eq 'file,file,file,file,file' -and
        $resolved -eq 'C:\a b\c.txt|\\srv\share\x|C:\x\y.log|C:\a b\c.txt|\\srv\share\f.md') $resolved
    $guess = @('C:\a\', 'D:/x/', 'C:', 'C:\', '\\srv\share', '//srv/share', '\\srv', 'C:\a\b', '\\srv\share\x', 'C:\a\b.txt', '\\srv\share\x.xlsx', 'C:\a.b\c.md') |
        ForEach-Object { if (& $mdModule { param($p) Test-WtMdFolderLike $p } $_) { 'D' } else { 'F' } }
    Assert-Wt '마크다운: 폴더 추측 (끝 \ · 드라이브 루트 · 공유 루트 · 확장자 없음)' (($guess -join '') -eq 'DDDDDDDDDFFF') ($guess -join '')

    # ---- 코드 색칠 ----
    $tok = Get-WtCodeTokens 'Get-ChildItem -Path $env:TEMP | Where-Object { $_.Length -gt 1KB } # 주석' 'powershell'
    $kinds = (@($tok) | Where-Object Kind | ForEach-Object { "$($_.Kind):$($_.Text)" }) -join ' '
    Assert-Wt '코드 색칠: PowerShell' ($kinds -eq 'Command:Get-ChildItem Attr:-Path Variable:$env:TEMP Command:Where-Object Variable:$_ Keyword:-gt Number:1KB Comment:# 주석') $kinds
    Assert-Wt '코드 색칠: 조각을 이으면 원래 글' ((@($tok) | ForEach-Object Text) -join '' -eq 'Get-ChildItem -Path $env:TEMP | Where-Object { $_.Length -gt 1KB } # 주석')
    Assert-Wt '코드 색칠: 별칭 · 모르는 언어' ((Get-WtCodeLanguage 'PS1') -eq 'powershell' -and (Get-WtCodeLanguage 'sh') -eq 'bash' -and $null -eq (Get-WtCodeLanguage 'nope') -and @(Get-WtCodeTokens 'x' 'nope')[0].Kind -eq '')
    $str = @(Get-WtCodeTokens 'echo "a # b" # c' 'bash') | Where-Object Kind
    Assert-Wt '코드 색칠: 문자열 안의 #은 주석이 아님' (($str | ForEach-Object Kind) -join ',' -eq 'Command,String,Comment')

    $xml = '<?xml version="1.0"?><!DOCTYPE r><!-- <t/> --><![CDATA[<t a="&x;">]]>' +
        "<r:이름 id = 'v' x.y=`"a>b&amp;`"> &amp; &#65; < 3 <4 bad=x </r:이름>"
    $expected = @(
        'Keyword:<?xml version="1.0"?>', 'Keyword:<!DOCTYPE r>', 'Comment:<!-- <t/> -->',
        'Keyword:<![CDATA[<t a="&x;">]]>', 'Type:r:이름', 'Attr:id', "String:'v'",
        'Attr:x.y', 'String:"a>b&amp;"', 'Variable:&amp;', 'Variable:&#65;', 'Type:r:이름'
    ) -join '|'
    foreach ($language in 'xml', 'html', 'htm', 'xaml', 'svg', 'xhtml', 'plist') {
        $tokens = @(Get-WtCodeTokens $xml $language)
        $colored = ($tokens | Where-Object Kind | ForEach-Object { "$($_.Kind):$($_.Text)" }) -join '|'
        Assert-Wt "코드 색칠: $language 토큰과 원문 복원" ($colored -ceq $expected -and ($tokens.Text -join '') -ceq $xml) $colored
    }
    foreach ($case in @(@('<!-- 열린 주석', 'Comment'), @('<![CDATA[열린 구간', 'Keyword'))) {
        $tokens = @(Get-WtCodeTokens $case[0] xml)
        Assert-Wt "코드 색칠: 닫히지 않은 $($case[1])" ($tokens.Count -eq 1 -and $tokens[0].Kind -ceq $case[1] -and $tokens[0].Text -ceq $case[0])
    }
    $fragment = '<?앞 <?뒤 <x a="b"/> &amp; <!DOCTYPE 미완성'
    $tokens = @(Get-WtCodeTokens $fragment xml)
    Assert-Wt '코드 색칠: 닫히지 않은 선언 뒤의 태그와 엔티티' (
        (($tokens | Where-Object Kind).Kind -join ',') -ceq 'Type,Attr,String,Variable' -and ($tokens.Text -join '') -ceq $fragment)
    $fragment = '<?a <x?> <!DOCTYPE r [<!ELEMENT r ANY> <y/>'
    $tokens = @(Get-WtCodeTokens $fragment xml)
    Assert-Wt '코드 색칠: 꺾쇠를 포함한 선언의 끝에서 재개' (
        (($tokens | Where-Object Kind).Kind -join ',') -ceq 'Keyword,Keyword,Type' -and ($tokens.Text -join '') -ceq $fragment)
    $xaml = '<Canvas><Path Data="' + ('M 0 0 L 3 4 ' * 20000) + '"/>' + ('<Button Width="123" Content="OK"/>' * 500) + '</Canvas>'
    $html = '<script>if (a < b) {' + (" foo = bar;`n" * 16000) + '}</script><p id="end">&amp;</p>'
    $openTag = '<element ' + ((1..500 | ForEach-Object { "attr$_='v'" }) -join ' ') + (' =' * 10000)
    foreach ($case in @(@('xaml', $xaml, 1001), @('html', $html, 1), @('xml', $openTag, 500))) {
        # 세 번의 중앙값으로 일시적인 스케줄링 지연을 줄인다. 원문 · 속성 수 검사는 측정 밖에서 한다.
        $times = foreach ($n in 1..3) {
            $watch = [Diagnostics.Stopwatch]::StartNew()
            $tokens = @(Get-WtCodeTokens $case[1] $case[0])
            $watch.Stop()
            $watch.Elapsed.TotalMilliseconds
        }
        $ms = ($times | Sort-Object)[1]
        $attrs = @($tokens | Where-Object Kind -eq 'Attr')
        Assert-Wt ('코드 색칠: 큰 {0} ({1:N2}ms)' -f $case[0], $ms) (
            $ms -le 300 -and $attrs.Count -eq $case[2] -and ($tokens.Text -join '') -ceq $case[1]
        ) "속성 $($attrs.Count)개"
    }

    # ---- Mermaid ----
    $fc = ConvertFrom-WtMermaid @'
flowchart LR
    A[시작] --> B{확인?}
    B -->|예| C[(DB)]
    B -- 아니오 --> D([끝])
    C -.-> D & A
    subgraph g1 [묶음]
      C
    end
'@
    Assert-Wt 'Mermaid: flowchart 노드 · 모양' ($fc.Dir -eq 'LR' -and (($fc.Nodes.Values | ForEach-Object Shape) -join ',') -eq 'rect,diamond,cylinder,stadium' -and $fc.Nodes['C'].Group -eq 'g1')
    $el = ($fc.Edges | ForEach-Object { "$($_.From)$($_.To):$($_.Style):$($_.Text)" }) -join ' '
    Assert-Wt 'Mermaid: flowchart 선 · 라벨 · & 묶음' ($el -eq 'AB:normal: BC:normal:예 BD:normal:아니오 CD:dotted: CA:dotted:') $el
    $lay = Get-WtMermaidLayout $fc
    $nodes = @($lay.Items | Where-Object K -eq 'node')
    $overlap = $false
    for ($i = 0; $i -lt $nodes.Count; $i++) {
        for ($j = $i + 1; $j -lt $nodes.Count; $j++) {
            $a = $nodes[$i]; $b = $nodes[$j]
            if ($a.X -lt $b.X + $b.W -and $b.X -lt $a.X + $a.W -and $a.Y -lt $b.Y + $b.H -and $b.Y -lt $a.Y + $a.H) { $overlap = $true }
        }
    }
    Assert-Wt 'Mermaid: 배치 (노드 4개, 겹치지 않음, 그림 안)' ($nodes.Count -eq 4 -and -not $overlap -and -not @($nodes | Where-Object { $_.X -lt 0 -or $_.Y -lt 0 -or $_.X + $_.W -gt $lay.Width -or $_.Y + $_.H -gt $lay.Height }).Count)
    $ax = ($nodes | Where-Object Text -eq '시작').X; $bx = ($nodes | Where-Object Text -eq '확인?').X
    Assert-Wt 'Mermaid: LR은 왼쪽에서 오른쪽' ($ax -lt $bx)
    $sq = ConvertFrom-WtMermaid "sequenceDiagram`n participant A as 서버`n actor U`n U->>A: 요청`n A-->>U: 응답`n loop 매일`n A->>A: 점검`n end`n Note right of A: 메모"
    Assert-Wt 'Mermaid: sequence' ((($sq.Participants.Values | ForEach-Object Label) -join ',') -eq '서버,U' -and $sq.Participants['U'].Actor -and
        (($sq.Items | ForEach-Object K) -join ',') -eq 'msg,msg,start,msg,end,note' -and $sq.Items[1].Line -eq 'dashed')
    Assert-Wt 'Mermaid: sequence 배치' (@((Get-WtMermaidLayout $sq).Items | Where-Object K -eq 'line').Count -ge 5)
    $stm = ConvertFrom-WtMermaid "stateDiagram-v2`n [*] --> 대기`n 대기 --> 실행 : 시작`n 실행 --> [*]"
    Assert-Wt 'Mermaid: state ([*] · 라벨)' ($stm.Nodes.Count -eq 4 -and (($stm.Edges | ForEach-Object Text) -join ',') -eq ',시작,')
    $threw = $null
    try { [void](ConvertFrom-WtMermaid "gantt`n title x") } catch { $threw = $_.Exception }
    Assert-Wt 'Mermaid: 모르는 종류는 NotSupported' ($threw -is [System.NotSupportedException])

    # ---- WPF로 그리기 (Windows · STA에서만) ----
    if ($wpf) {
        # 공통 부품만 검사한다. 실제 탭의 배치·문구 기대는 바꾸지 않는다.
        $v2Theme = New-WtThemeDictionary
        # 자원 재사용 뒤에도 각 컨트롤의 동적 연결과 여러 테마 사전의 독립성을 유지한다.
        $resourceText = [System.Windows.Controls.TextBlock]::new()
        $resourceBorder = [System.Windows.Controls.Border]::new()
        $resourceText.Resources.MergedDictionaries.Add($v2Theme)
        $resourceBorder.Resources.MergedDictionaries.Add($v2Theme)
        Set-WtResource $resourceText Background B.Bg.Canvas
        Set-WtResource $resourceBorder Background B.Bg.Surface
        Set-WtResource $resourceText Foreground B.Accent
        Set-WtResource $resourceText FontSize F.Body
        Assert-Wt '공통 자원: 같은 속성 이름도 컨트롤 형식·자원 키별 연결을 유지한다' (
            $resourceText.Background.Color.ToString() -ceq '#FFEFF6FD' -and $resourceBorder.Background.Color.ToString() -ceq '#FFFFFFFF')
        Set-WtResource $resourceText Background B.Bg.Surface
        Assert-Wt '공통 자원: 같은 컨트롤의 자원 키를 바꿀 수 있다' ([object]::ReferenceEquals($resourceText.Background, $resourceBorder.Background))
        $resourceCaseRejected = $false
        try { Set-WtResource $resourceText foreground B.Text } catch { $resourceCaseRejected = $_.Exception.Message -like '*foreground*' }
        Assert-Wt '공통 자원: 반복 연결 뒤에도 잘못된 속성 대소문자를 거부한다' $resourceCaseRejected
        $resourceMissingRejected = $false
        try { Set-WtResource $resourceBorder NoSuchProperty B.Text } catch { $resourceMissingRejected = $true }
        Assert-Wt '공통 자원: 없는 속성을 거부한다' $resourceMissingRejected

        $themeRefs = @{}
        foreach ($resourceKey in $v2Theme.Keys) { $themeRefs[$resourceKey] = $v2Theme[$resourceKey] }
        $v2Theme['Addon.Custom'] = '보존'
        Update-WtThemeDictionary $v2Theme
        $sameResources = $true
        foreach ($resourceKey in $themeRefs.Keys) {
            if (-not [object]::ReferenceEquals($themeRefs[$resourceKey], $v2Theme[$resourceKey])) { $sameResources = $false }
        }
        Assert-Wt '테마 재사용: 같은 설정은 자원을 교체하지 않고 애드온 자원도 보존한다' ($sameResources -and $v2Theme['Addon.Custom'] -ceq '보존')
        $secondTheme = New-WtThemeDictionary
        Assert-Wt '테마 재사용: 사전은 독립이고 변경 불가 브러시만 공유한다' (
            -not [object]::ReferenceEquals($v2Theme, $secondTheme) -and $v2Theme['B.Accent'].IsFrozen -and
            [object]::ReferenceEquals($v2Theme['B.Accent'], $secondTheme['B.Accent']))
        Set-WtSetting 'theme.color' 'green'
        Assert-Wt '테마 재사용: 여러 사전과 이미 연결한 컨트롤의 강조색을 함께 바꾼다' (
            $resourceText.Foreground.Color.ToString() -ceq '#FF3F7D20' -and $secondTheme['B.Accent'].Color.ToString() -ceq '#FF3F7D20' -and
            [object]::ReferenceEquals($themeRefs['B.Bg.Surface'], $v2Theme['B.Bg.Surface']) -and
            [object]::ReferenceEquals($themeRefs['Font.UI'], $v2Theme['Font.UI']))
        Set-WtSetting 'ui.fontScale' 'l'
        Assert-Wt '테마 재사용: 글자 확대는 연결된 글자·별칭·줄 높이·컨트롤 높이에 반영한다' (
            $resourceText.FontSize -eq 15.7 -and $secondTheme['F.Small'] -eq 13.4 -and $v2Theme['F.Body.LineHeight'] -eq 22.4 -and
            $v2Theme['F.Height.Control'] -eq 35.8 -and [object]::ReferenceEquals($themeRefs['B.Bg.Surface'], $v2Theme['B.Bg.Surface']))
        $v2Theme['B.Accent'] = [System.Windows.Media.Brushes]::Black
        $v2Theme.Remove('F.Body')
        Update-WtThemeDictionary $v2Theme
        Assert-Wt '테마 재사용: 바뀌거나 빠진 자원도 현재 설정대로 복구한다' (
            $resourceText.Foreground.Color.ToString() -ceq '#FF3F7D20' -and $resourceText.FontSize -eq 15.7)
        Set-WtSetting 'ui.fontScale' 'm'
        Set-WtSetting 'theme.color' 'sky'
        $mergedTheme = [System.Windows.ResourceDictionary]::new()
        $mergedTheme.MergedDictionaries.Add($secondTheme)
        Update-WtThemeDictionary $mergedTheme
        $secondTheme['F.Body'] = 99.0
        $mergedTheme.MergedDictionaries.Clear()
        Assert-Wt '테마 재사용: 병합 원본을 바꾸거나 빼도 갱신한 사전의 로컬 자원을 유지한다' (
            $mergedTheme.Keys.Count -eq $secondTheme.Keys.Count -and $mergedTheme['F.Body'] -eq 14 -and
            $mergedTheme['B.Accent'].Color.ToString() -ceq '#FF226EBE')
        Update-WtThemeDictionary $secondTheme
        $v2Styles = Get-WtStyleDictionary
        $styleErrors = foreach ($styleKey in @($v2Styles.Keys)) {
            $itemStyle = $v2Styles[$styleKey]
            if ($itemStyle -isnot [System.Windows.Style] -or -not [System.Windows.FrameworkElement].IsAssignableFrom($itemStyle.TargetType)) { continue }
            try {
                $control = [Activator]::CreateInstance($itemStyle.TargetType)
                $control.Resources.MergedDictionaries.Add($v2Theme); $control.Resources.MergedDictionaries.Add($v2Styles)
                $control.Style = $itemStyle
                if ($control -is [System.Windows.Controls.Control]) { [void]$control.ApplyTemplate() }
                $control.Measure([System.Windows.Size]::new(800, 800))
            } catch { "$styleKey : $($_.Exception.Message)" }
        }
        Assert-Wt 'WPF 2판: 모든 공통 스타일 템플릿을 실제로 만든다' (-not $styleErrors) ($styleErrors -join '; ')
        $styleHost = [System.Windows.Controls.StackPanel]::new()
        $styleHost.Resources.MergedDictionaries.Add($v2Theme); $styleHost.Resources.MergedDictionaries.Add($v2Styles)
        $v2Button = New-WtButton '검사' -Kind Primary
        $v2Icon = New-WtButton '' -Kind Icon -Icon 0xE710
        $v2Input = [System.Windows.Controls.TextBox]::new(); Set-WtStyle $v2Input 'Input'
        $v2Row = [System.Windows.Controls.ListBoxItem]::new(); Set-WtStyle $v2Row 'Row'; $v2Row.Content = '행'; $v2Row.IsSelected = $true
        $v2Check = [System.Windows.Controls.CheckBox]::new(); Set-WtStyle $v2Check 'Checklist.Row'; $v2Check.Content = '완료'; $v2Check.IsChecked = $true
        foreach ($element in $v2Button, $v2Icon, $v2Input, $v2Row, $v2Check) { [void]$styleHost.Children.Add($element); [void]$element.ApplyTemplate() }
        $styleHost.Measure([System.Windows.Size]::new(800, 800)); $styleHost.Arrange([System.Windows.Rect]::new(0, 0, 800, 800))
        Assert-Wt 'WPF 2판: 버튼·입력·목록 32, 아이콘·체크리스트 28' ($v2Button.MinHeight -eq 32 -and $v2Input.MinHeight -eq 32 -and $v2Row.MinHeight -eq 32 -and $v2Icon.Width -eq 28 -and $v2Icon.Height -eq 28 -and $v2Check.MinHeight -eq 28)
        $v2Filter = New-WtFilterChip '조건'
        [void]$styleHost.Children.Add($v2Filter.Root)
        $styleHost.Measure([System.Windows.Size]::new(800, 800)); $styleHost.Arrange([System.Windows.Rect]::new(0, 0, 800, 800))
        $global:wtTestChipRemoved = 0
        $v2Filter.Remove.Add_Click({ $global:wtTestChipRemoved++ })
        $v2Filter.Remove.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
        Assert-Wt 'WPF 2판: 조건 칩 높이 24·삭제 영역 20×24·삭제 이벤트 하나' ($v2Filter.Root.ActualHeight -eq 24 -and $v2Filter.Remove.Width -eq 20 -and $v2Filter.Remove.Height -eq 24 -and $global:wtTestChipRemoved -eq 1)
        $v2Binding = [System.Windows.Data.Binding]::new('Value')
        $v2Binding.Source = [pscustomobject]@{ Value = '검사' }
        $v2Expression = $v2Input.SetBinding([System.Windows.Controls.TextBox]::TextProperty, $v2Binding)
        $v2Error = [System.Windows.Controls.ValidationError]::new([System.Windows.Controls.ExceptionValidationRule]::new(), $v2Expression, '검사 오류', $null)
        [System.Windows.Controls.Validation]::MarkInvalid($v2Expression, $v2Error)
        $errorIcon = $v2Input.Template.FindName('ErrorIcon', $v2Input)
        Assert-Wt 'WPF 2판: 입력 오류는 오류색 선·아이콘과 이유 툴팁' ($v2Input.BorderBrush.Color.ToString() -ceq '#FFC42F29' -and $errorIcon.Visibility -eq 'Visible' -and $v2Input.ToolTip -ceq '검사 오류')
        [System.Windows.Controls.Validation]::ClearInvalid($v2Expression)
        $selectedBar = $v2Row.Template.FindName('SelectedBar', $v2Row)
        Assert-Wt 'WPF 2판: 선택 행은 선택 면 + 3×16 강조 막대' ($v2Row.Background.Color.ToString() -ceq '#FFE8F2FC' -and $selectedBar.Visibility -eq 'Visible' -and $selectedBar.Width -eq 3 -and $selectedBar.Height -eq 16)
        $checkLabel = Get-WtVisualChild $v2Check ([System.Windows.Controls.ContentPresenter])
        $checkText = Get-WtVisualChild $checkLabel ([System.Windows.Controls.TextBlock])
        Assert-Wt 'WPF 2판: 완료 체크리스트는 3차 글자색만, 취소선·추가 투명도 없음' ($v2Check.Foreground.Color.ToString() -ceq '#FF526172' -and $v2Check.Opacity -eq 1 -and $checkText.TextDecorations.Count -eq 0)
        $v2Button.IsEnabled = $false
        Assert-Wt 'WPF 2판: 비활성은 정해진 면·선·글자, 불투명도 1' ($v2Button.Background.Color.ToString() -ceq '#FFEFF6FD' -and $v2Button.Foreground.Color.ToString() -ceq '#FFA3AAB4' -and $v2Button.Opacity -eq 1)
        $v2Tip = [System.Windows.Controls.ToolTip]::new()
        $v2Tip.Resources.MergedDictionaries.Add($v2Theme); $v2Tip.Resources.MergedDictionaries.Add($v2Styles)
        $v2Tip.Content = '긴 안내 글 ' * 80
        [void]$v2Tip.ApplyTemplate(); $v2Tip.Measure([System.Windows.Size]::new(800, 800))
        Assert-Wt 'WPF 2판: 앱 기본 툴팁은 12/16·여백 8/6·최대 320·400/100ms, 그림자 없음' ($v2Tip.Style -eq $v2Styles[[System.Windows.Controls.ToolTip]] -and
            $v2Tip.FontSize -eq 12 -and $v2Tip.Padding -eq [System.Windows.Thickness]::new(8, 6, 8, 6) -and $v2Tip.MaxWidth -eq 320 -and $v2Tip.DesiredSize.Width -le 320 -and
            -not $v2Tip.HasDropShadow -and $null -eq $v2Tip.Effect -and [System.Windows.Controls.ToolTipService]::GetInitialShowDelay($v2Input) -eq 400 -and [System.Windows.Controls.ToolTipService]::GetBetweenShowDelay($v2Input) -eq 100 -and
            [System.Windows.Controls.ToolTipService]::GetInitialShowDelay([System.Windows.Documents.Hyperlink]::new()) -eq 400)
        Assert-Wt 'WPF 2판: 메모 본문·제목 줄 높이와 치수 자원' ($v2Theme['F.Memo.Body'] -eq 15 -and $v2Theme['F.Memo.Body.LineHeight'] -eq 24 -and $v2Theme['F.Memo.H2.LineHeight'] -eq 26 -and $v2Theme['F.Memo.H6.LineHeight'] -eq 22 -and
            $v2Theme['F.Radius.Control'].TopLeft -eq 4 -and $v2Theme['F.Radius.Overlay'].TopLeft -eq 8 -and $v2Theme['F.Line.Focus'] -eq 2)
        Set-WtSetting 'theme.color' 'green'
        Assert-Wt 'WPF 3판: 파스텔 변경을 기존 사전에 즉시 반영하고 흰 면은 유지' ($v2Theme['B.Accent'].Color.ToString() -ceq '#FF3F7D20' -and
            $v2Theme['B.Bg.Canvas'].Color.ToString() -ceq ('#FF' + (Get-WtThemeColors 'green')['Bg.Canvas'].TrimStart('#')) -and $v2Theme['B.Bg.Surface'].Color.ToString() -ceq '#FFFFFFFF')
        Set-WtSetting 'theme.color' 'sky'
        $v2ThemeCard = & (Get-Module Pages) { @((New-WtGeneralSection).Body)[1] }
        function Get-WtTestThemeChoices($Element) {
            if ($Element -is [System.Windows.Controls.RadioButton] -and $Element.GroupName -ceq 'WtTheme') { $Element }
            foreach ($child in [System.Windows.LogicalTreeHelper]::GetChildren($Element)) {
                if ($child -is [System.Windows.DependencyObject]) { Get-WtTestThemeChoices $child }
            }
        }
        $themeChoices = @(Get-WtTestThemeChoices $v2ThemeCard)
        # 설정 행은 라벨 글자 하나 + 값이다. 라벨 칸이 글자 하나면 그 밑에 설명 줄이 있을 수 없다
        $colorRow = $v2ThemeCard.Child.Children[0].Child
        Assert-Wt 'WPF 3판: 설정은 색 제목·이름과 견본 7개, 설명 줄 없음' ($themeChoices.Count -eq 7 -and ($themeChoices.Content -join ',') -ceq '하늘,분홍,연두,노랑,보라,회색,검정' -and
            $colorRow.Children.Count -eq 2 -and $colorRow.Children[0] -is [System.Windows.Controls.TextBlock] -and $colorRow.Children[0].Text -ceq '색')
        foreach ($choice in $themeChoices) { $choice.IsChecked = $true }
        Assert-Wt 'WPF 3판: 설정의 색 선택이 키·현재 사전에 반영' ((Get-WtSetting 'theme.color') -ceq 'black' -and $v2Theme['B.Accent'].Color.ToString() -ceq '#FF2B2F36')
        Set-WtSetting 'theme.color' 'sky'
        $settingsView = New-WtSettingsPage
        $helpView = New-WtHelpPage
        $settingsTabs = $settingsView.Tag.Tabs
        $helpTabs = $helpView.Tag.Tabs
        Assert-Wt 'PageUp · PageDown 판정: 키 값으로 비교(PageDown = Next, PageUp = Prior)' (
            (Get-WtPageStep ([System.Windows.Input.Key]::PageUp)) -eq -1 -and (Get-WtPageStep ([System.Windows.Input.Key]::Prior)) -eq -1 -and
            (Get-WtPageStep ([System.Windows.Input.Key]::PageDown)) -eq 1 -and (Get-WtPageStep ([System.Windows.Input.Key]::Next)) -eq 1 -and
            (Get-WtPageStep ([System.Windows.Input.Key]::Down)) -eq 0)
        $pickerPopup = [System.Windows.Controls.Primitives.Popup]::new()
        $pickerTest = New-WtMonthPicker $pickerPopup { param($m) }
        $pickerTest.Current = [datetime]'2026-11-01'; $pickerTest.Year = 2026; Update-WtMonthPicker $pickerTest
        $handled = @(foreach ($key in [System.Windows.Input.Key]::PageDown, [System.Windows.Input.Key]::PageDown, [System.Windows.Input.Key]::PageUp, [System.Windows.Input.Key]::Down) { Invoke-WtMonthPickerKey $pickerTest $key })
        Assert-Wt '해 · 달 고르기: PageDown 두 번 · PageUp 한 번이면 다음 해, 다른 키는 넘김' ($pickerTest.Year -eq 2027 -and $pickerTest.YearText.Text -ceq '2027년' -and
            ($handled -join ',') -ceq 'True,True,True,False') "$($pickerTest.Year) / $($handled -join ',')"
        Assert-Wt '설정 갈래 여섯: 일반 · 알림 · 업무시간 · 휴무일 · 기능 · 데이터' (
            $settingsTabs -is [System.Windows.Controls.TabControl] -and ($settingsTabs.Items.Header -join ',') -ceq '일반,알림,업무시간,휴무일,기능,데이터')
        Assert-Wt '설정과 도움말은 선택한 첫 화면만 만들고 나머지는 미룬다' (
            $settingsTabs.Items[0].Content -and $helpTabs.Items[0].Content -and
            !@($settingsTabs.Items | Select-Object -Skip 1 | Where-Object { $_.Content }).Count -and
            !@($helpTabs.Items | Select-Object -Skip 1 | Where-Object { $_.Content }).Count)
        Select-WtPageTab $settingsView '휴무일'
        # 휴무일 표: 날짜와 요일을 한 칸에(12-25 (금)), 해는 표 위 해 이동 줄에 있어 다른 해도 쓰지 않는다. 크게에서도 날짜 칸이 잘리지 않는다
        $holidayAuto = Get-WtSetting 'holidays.auto'; Set-WtSetting 'holidays.auto' $false
        $holidayRead = & (Get-Module Pages) {
            $yearBefore = $script:holidayUi.Year
            function script:Get-WtHolidayData { @{ Error = ''; Entries = @([pscustomobject]@{ State = 'ok'; Date = [datetime]'2031-12-25'; Kind = 'company'; Name = '가짜 휴무'; Item = [pscustomobject]@{ id = 'fake' } }) } }
            try {
                $script:holidayUi.Year = 2031; Update-WtHolidayTable
                $rows = @($script:holidayUi.Table.Children); $row = $rows[1]
                @{ Head = @($rows[0].Child.Children | ForEach-Object Text) -join ','; Row = @($row.Child.Children | ForEach-Object Text) -join ','; Name = [Windows.Automation.AutomationProperties]::GetName($row); Width = $row.Child.ColumnDefinitions[0].Width.Value }
            } finally { Remove-Item Function:script:Get-WtHolidayData; $script:holidayUi.Year = $yearBefore; Update-WtHolidayTable }
        }
        Set-WtSetting 'holidays.auto' $holidayAuto
        Assert-Wt '설정 휴무일 표: 날짜 · 요일이 한 칸 「12-25 (목)」, 화면 읽기 이름은 문장 날짜' (
            $holidayRead.Head -ceq '날짜,이름,종류,넣은 곳' -and $holidayRead.Row -ceq '12-25 (목),가짜 휴무,회사 휴무,직접' -and $holidayRead.Name -ceq '12월 25일 목요일 가짜 휴무 회사 휴무' -and $holidayRead.Width -eq 110) "$($holidayRead.Head) / $($holidayRead.Row) / $($holidayRead.Name)"
        Assert-Wt '도움말 갈래 셋: 단축키 · 탭 안내 · 정보' (
            $helpTabs -is [System.Windows.Controls.TabControl] -and ($helpTabs.Items.Header -join ',') -ceq '단축키,탭 안내,정보')
        $settingsView.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $settingsView.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $settingsView.Measure([System.Windows.Size]::new(1048, 600))
        $settingsView.Arrange([System.Windows.Rect]::new(0, 0, 1048, 600))
        Assert-Wt '설정 갈래: 왼쪽 200(여백 8 포함) · 줄 높이 32 이상 · 공통 갈래 스타일' (
            $settingsTabs.Items[0].ActualHeight -ge 32 -and $settingsTabs.Items[0].ActualWidth -eq 184 -and
            $settingsTabs.Items[0].Template -eq (Get-WtStyleDictionary)['Util.NavItem'].Setters.Where({ $_.Property.Name -eq 'Template' })[0].Value) "$($settingsTabs.Items[0].ActualWidth)x$($settingsTabs.Items[0].ActualHeight)"
        # 설정 → 업무시간(설계 15.1): 맨 위 적용 기간, 맨 아래 반차 나누는 시각 + 계산한 시간대. 첫 설정에는 둘 다 없다
        $workHoursBefore = Read-WtJsonFile (Get-WtSettingsPath)
        Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5); 'work.start' = '09:00'; 'work.end' = '18:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '' }
        # 업무시간 폼 함수는 설정 모듈 안의 것이라 모듈 안에서 부른다
        $workCheck = & (Get-Module Pages) {
            $workForm = New-WtWorkHoursForm
            $firstForm = New-WtWorkHoursForm -FirstSetup
            $state = "$(@($workForm.Periods.Items) -join ';')|$($workForm.RemovePeriod.Visibility)|$($workForm.HalfHint.Text)"
            $workForm.Boxes['work.halfDay'].Text = '13:00'; [void](Update-WtWorkForm $workForm -Save)
            $hint = $workForm.HalfHint.Text
            Add-WtWorkPeriod '2099-03-01'
            Update-WtWorkPeriodPicker $workForm '2099-03-01'
            $workForm.Boxes['work.start'].Text = '08:30'; [void](Update-WtWorkForm $workForm -Save)
            $period = "$(@($workForm.Periods.Items) -join ';')|$($workForm.RemovePeriod.Visibility)|$((Get-WtWorkHours -From '2099-03-01')['work.start'])|$((Get-WtWorkHours -From '')['work.start'])"
            Remove-WtWorkPeriod '2099-03-01'
            @{ State = $state; Hint = $hint; Period = $period; FirstPeriods = $null -eq $firstForm.Periods; FirstHalf = $firstForm.Boxes.ContainsKey('work.halfDay') }
        }
        $workState = $workCheck.State; $hintAfter = $workCheck.Hint; $periodState = $workCheck.Period
        Write-WtJsonFile (Get-WtSettingsPath) $workHoursBefore; Initialize-WtSettings
        Assert-Wt '설정 업무시간: 적용 기간 「처음부터 · 지금」 · 반차 시간대 안내(자동) · 고른 기간만 저장 · 첫 설정에는 기간 · 반차 칸 없음' (
            $workState -ceq '처음부터 · 지금|Collapsed|오전 반차 09:00 ~ 14:00 · 오후 반차 14:00 ~ 18:00 (자동)' -and
            $hintAfter -ceq '오전 반차 09:00 ~ 13:00 · 오후 반차 13:00 ~ 18:00' -and
            $periodState -ceq '처음부터 ~ 2099-02-28 · 지금;2099-03-01부터|Visible|08:30|09:00' -and
            $workCheck.FirstPeriods -and -not $workCheck.FirstHalf) "$workState / $hintAfter / $periodState"
        # 탭이 등록한 설정 행(SettingRows)은 설정 → 기능 → 그 탭 한곳에만 나온다. 일반 · 업무시간 · 첫 설정에는 없고, 그 탭을 고르기 전에는 부르지 않는다
        $addonsSavedTab = & (Get-Module Addons) { , $script:addons.ToArray() }
        try {
            Register-WtAddon -Id 'test-work-tab-rows' -Title '가짜 업무시간 행' -Order 950 -NewView { New-WtText '가짜' } -SettingRows {
                $global:wtRowCalls++
                @(
                    @{ Tab = '업무시간'; Group = '가짜 묶음'; Label = '가짜 항목'; Control = (New-WtText '가짜 값'); Note = '가짜 안내' },
                    @{ Group = '본문'; Label = '가짜 본문 항목'; Control = (New-WtText '일반 값') }
                )
            }
            $workTabRows = @(Get-WtAddonSettingRows -Tab '업무시간')
            $genTabRows = @(Get-WtAddonSettingRows -Tab '일반' -Group '본문')
            $global:wtRowCalls = 0
            $tabbedSettings = New-WtSettingsPage
            $otherTexts = @(foreach ($name in '일반', '알림', '업무시간', '휴무일', '데이터') { Select-WtPageTab $tabbedSettings $name; Get-WtTestTexts $tabbedSettings.Tag.Tabs.SelectedItem.Content })
            Select-WtPageTab $tabbedSettings '기능'
            $callsBefore = $global:wtRowCalls
            & (Get-Module Pages) { $button = $script:featureUi.Tabs.Buttons['test-work-tab-rows']; $button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, $button)) }
            $featureTexts = @(Get-WtTestTexts $tabbedSettings.Tag.Tabs.SelectedItem.Content)
            $firstTabTexts = @(Get-WtTestTexts (& (Get-Module Pages) { (New-WtWorkHoursForm -FirstSetup).Root }))
            Assert-Wt '설정 → 기능: 탭이 등록한 행은 그 탭 아래에만 나오고, 고르기 전에는 부르지 않는다' (
                $workTabRows.Count -eq 1 -and $workTabRows[0].Tab -ceq '업무시간' -and $workTabRows[0].Label -ceq '가짜 항목' -and
                $genTabRows.Count -eq 1 -and $genTabRows[0].Tab -ceq '일반' -and $callsBefore -eq 0 -and $global:wtRowCalls -eq 1 -and
                -not @('가짜 묶음', '가짜 항목', '본문', '가짜 본문 항목' | Where-Object { $_ -notin $featureTexts -or $_ -in $otherTexts }).Count -and
                $firstTabTexts -notcontains '가짜 묶음') "부름 $callsBefore → $($global:wtRowCalls) · $($featureTexts -join ',')"
        } finally {
            Remove-Variable wtRowCalls -Scope Global -ErrorAction Ignore
            & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach ($item in $items) { $script:addons.Add($item) } } $addonsSavedTab
        }
        Select-WtPageTab $helpView '정보'
        $helpTexts = @(Get-WtTestTexts $helpView)
        $keyAt = [array]::IndexOf($helpTexts, '사이드바 접기 · 펼치기')
        Assert-Wt '도움말: 키는 하나씩 키캡(Ctrl · Shift · B) · 데이터 폴더' (
            $keyAt -gt 3 -and ($helpTexts[($keyAt - 3)..($keyAt - 1)] -join ',') -ceq 'Ctrl,Shift,B' -and
            $helpTexts -contains '데이터 폴더' -and $helpTexts -contains (Get-WtDataRoot)) ($helpTexts -join '|')
        $v2Source = [System.IO.File]::ReadAllText((Join-Path $root 'core/Ui.psm1')) + [System.IO.File]::ReadAllText((Join-Path $root 'core/Theme.psm1'))
        Assert-Wt 'WPF 2판: 효과·그라데이션·애니메이션·둥근 안쪽 Clip 없음' ($v2Source -notmatch 'DropShadowEffect|BlurEffect|(?:Linear|Radial)GradientBrush|<Storyboard|<(?:Double|Color|Thickness|Object)Animation[ >]|ClipToBounds="True"|<[^>]*\.Clip>')

        $sample = $md + @'


```mermaid
flowchart TD
    A --> B{x}
    B -->|y| C
```

```mermaid
sequenceDiagram
    A->>B: hi
```

```mermaid
pie
```
'@
        $view = New-WtMarkdownView -Scroll -OnLink { param($l) $true }
        Set-WtMarkdownText $view $sample
        Assert-Wt 'WPF: 마크다운을 오류 없이 그린다' (-not $view.Tag.Error -and $view.Document.Blocks.Count -ge 12) "$($view.Tag.Error)"
        $inlineView = New-WtMarkdownView
        $inlineView.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $inlineView.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        Set-WtMarkdownText $inlineView '본문 `code`'
        $inlineRun = @($inlineView.Document.Blocks.FirstBlock.Inlines | Where-Object { $_ -is [Windows.Documents.Run] -and $_.Text -ceq 'code' })[0]
        Assert-Wt '인라인 코드: 전용 바탕·본문 글자색·고정폭·메모 코드 크기, 블록 바탕 유지' (
            $inlineRun.Background.Color -eq $inlineView.FindResource('B.Code.InlineBg').Color -and
            $inlineRun.Foreground.Color -eq $inlineView.FindResource('B.Text.Primary').Color -and
            $inlineRun.FontFamily.Source -ceq $inlineView.FindResource('Font.Mono').Source -and $inlineRun.FontSize -eq $inlineView.FindResource('F.Memo.Code') -and
            $inlineView.FindResource('B.Code.Bg').Color -eq $inlineView.FindResource('B.Bg.Subtle').Color)
        $figs = @($view.Document.Blocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] -and $_.Child -is [System.Windows.Controls.Border] })
        Assert-Wt 'WPF: Mermaid 2개는 그림, 모르는 종류는 코드 블록' ($figs.Count -eq 2 -and $view.Tag.Remeasure)
        Assert-Wt 'WPF: 제목 · 각주 자리' ($view.Tag.Anchors.ContainsKey('제목굵게') -and $view.Tag.Anchors.ContainsKey('fn1'))

        # 파일 링크 아이콘: 폴더처럼 보이면 폴더, 아니면 문서. 툴팁은 Windows 모양 전체 경로. 웹 · 위키 링크에는 붙이지 않는다
        $linkView = New-WtMarkdownView
        Set-WtMarkdownText $linkView '[문서](<C:/a b/c.txt>) [공유](<//srv/share/x>) [웹](https://example.com) [[위키]]'
        $hl = @($linkView.Document.Blocks.FirstBlock.Inlines | Where-Object { $_ -is [System.Windows.Documents.Hyperlink] })
        $firstText = @($hl | ForEach-Object { $_.Inlines.FirstInline.Text })
        Assert-Wt 'WPF: 파일 링크 앞 아이콘 (문서 · 폴더) · 툴팁 경로, 웹 · 위키 링크는 아이콘 없음' ($hl.Count -eq 4 -and
            $firstText[0] -eq [string][char]0xE8A5 -and $firstText[1] -eq [string][char]0xE8B7 -and $firstText[2] -eq '웹' -and $firstText[3] -eq '위키' -and
            $hl[0].ToolTip -eq 'C:\a b\c.txt' -and $hl[1].ToolTip -eq '\\srv\share\x') ($firstText -join ',')

        # 할 일 누르기: -OnTask가 있으면 체크 표시를 Hyperlink로 감싸고, 누르면 그 항목의 원문 줄 번호로 부른다
        $global:taskLines = [System.Collections.Generic.List[int]]::new()
        $taskView = New-WtMarkdownView -OnTask { param($line) $global:taskLines.Add($line) }
        Set-WtMarkdownText $taskView "# 할 일`n`n- [ ] 첫째`n- [x] 둘째`n  - [ ] 안쪽`n- 그냥 항목"
        $taskLinks = [System.Collections.Generic.List[object]]::new()
        $walkDoc = {
            param($blocks)
            foreach ($b in $blocks) {
                if ($b -is [System.Windows.Documents.List]) { foreach ($li in $b.ListItems) { & $walkDoc $li.Blocks } }
                elseif ($b -is [System.Windows.Documents.Section]) { & $walkDoc $b.Blocks }
                elseif ($b -is [System.Windows.Documents.Paragraph]) { foreach ($i in $b.Inlines) { if ($i -is [System.Windows.Documents.Hyperlink] -and $i.ToolTip -eq '완료 표시 / 해제') { $taskLinks.Add($i) } } }
            }
        }
        & $walkDoc $taskView.Document.Blocks
        foreach ($h in $taskLinks) { $h.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Documents.Hyperlink]::ClickEvent)) }
        Assert-Wt 'WPF 할 일 콜백: 원문 줄 번호와 손 모양 커서' (($global:taskLines -join ',') -eq '3,4,5' -and $taskLinks[0].Cursor -eq [System.Windows.Input.Cursors]::Hand) ($global:taskLines -join ',')
        $plainTask = New-WtMarkdownView
        Set-WtMarkdownText $plainTask '- [ ] 하나'
        $firstInline = $plainTask.Document.Blocks.FirstBlock.ListItems.FirstListItem.Blocks.FirstBlock.Inlines.FirstInline
        Assert-Wt 'WPF OnTask 없음: 부착 전 표시 Run · 링크·포커스 없음' ($firstInline -is [System.Windows.Documents.Run] -and $firstInline.Text -eq [string][char]0xE739 -and $firstInline.Parent -isnot [Windows.Documents.Hyperlink] -and -not $firstInline.Focusable)
        $taskHost = [Windows.Controls.Border]::new(); $taskHost.Width = 480; $taskHost.Height = 240
        $taskHost.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $taskHost.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $taskParameters = [Windows.Interop.HwndSourceParameters]::new('task path test'); $taskParameters.WindowStyle = 0; $taskParameters.Width = 480; $taskParameters.Height = 240
        $taskSource = [Windows.Interop.HwndSource]::new($taskParameters)
        try {
            $taskSource.RootVisual = $taskHost; $taskHost.Child = $taskView
            $taskHost.Measure([Windows.Size]::new(480,240)); $taskHost.Arrange([Windows.Rect]::new(0,0,480,240)); $taskHost.UpdateLayout()
            foreach ($link in $taskLinks) {
                $route = Test-WtTestInputPath -View $taskView -Element $link.Inlines.FirstInline -Target $link -BringIntoView
                Assert-Wt 'WPF 할 일 숨김 좌표 경로: Run → Hyperlink' $route.Ok $route.Path
            }
            $broken = [Windows.Controls.CheckBox]::new(); Set-WtStyle $broken 'Check'
            $broken.Width = 16; $broken.Height = 16; $broken.IsHitTestVisible = $false; $broken.Focusable = $false
            $taskLinks[0].Inlines.Clear(); $taskLinks[0].Inlines.Add([Windows.Documents.InlineUIContainer]::new($broken))
            $route = Test-WtTestInputPath -View $taskView -Element $broken -Target $taskLinks[0] -BringIntoView
            Assert-Wt 'WPF 할 일 고장 대조군: CheckBox 숨김 좌표 경로=False' ($route.Point -and $route.Hit -and -not $route.Ok -and -not $route.Reached) $route.Path
            $taskHost.Child = $plainTask; $taskHost.UpdateLayout()
            $route = Test-WtTestInputPath -View $plainTask -Element $firstInline -Target $firstInline
            Assert-Wt 'WPF OnTask 없음: 부착 뒤 표시 Run 도달 · 링크·포커스 없음' ($route.Ok -and $firstInline.Parent -isnot [Windows.Documents.Hyperlink] -and -not $firstInline.Focusable) $route.Path
        } finally { $taskSource.Dispose() }

        # 파일 · 폴더 열기 (core\Work.psm1 Open-WtPath): 있는지 · 폴더인지 확인과 셸 열기 모두 화면 밖에서 한다.
        # 속성 읽기와 셸 호출 두 곳만 가짜로 바꾼다 (실제로 열지 않고 할 일만 기록). 여는 작업 · 취소 확인 · 넘김 표시는 그대로 돈다.
        # 느린 경로는 \\srv\ 경로의 속성 읽기를 문 앞에서 멈춰 흉내 낸다
        Assert-Wt 'Open-WtPath: 여는 방법 (폴더 · 열 수 있는 종류는 열고, 그 밖은 탐색기에서 선택 · 없음)' (
            (Get-WtPathOpenAction 16 'C:\d' $false @('.txt')) -eq 'open' -and (Get-WtPathOpenAction 32 'C:\a.txt' $false @('.txt')) -eq 'open' -and
            (Get-WtPathOpenAction 32 'C:\run.exe' $false @('.txt')) -eq 'reveal' -and (Get-WtPathOpenAction -1 'C:\x' $false @()) -eq 'missing' -and
            (Get-WtPathOpenAction 32 'C:\run.exe' $false @()) -eq 'open' -and (Get-WtPathOpenAction 32 'C:\a.txt' $true @()) -eq 'reveal')
        $workModule = Get-Module Work
        $openLog = [System.Collections.ArrayList]::Synchronized([System.Collections.ArrayList]::new())
        [AppDomain]::CurrentDomain.SetData('WtTestOpen', @{ Log = $openLog; Attr = @{ 'C:\wt\a.txt' = 32; 'C:\wt\dir' = 16; 'C:\wt\run.exe' = 32; 'C:\wt\none.txt' = -1; '\\srv\share\slow.xlsx' = 32 } })
        & $workModule {
            $script:testSaid = [System.Collections.Generic.List[string]]::new()
            function script:Show-WtMessage { param($Text, $Title, $Icon) $script:testSaid.Add("msg:$(($Text -split "`n")[0])") }
            $script:testRealAttr = ${function:Get-WtPathAttributes}; $script:testRealShell = ${function:Invoke-WtShellStart}
            function script:Get-WtPathAttributes([string]$Path) {
                $t = [AppDomain]::CurrentDomain.GetData('WtTestOpen')
                if ($Path -like '\\srv\*') { $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne() }
                if ($t.Attr.ContainsKey($Path)) { [int]$t.Attr[$Path] } else { -1 }
            }
            function script:Invoke-WtShellStart($Start, [string]$Action) {
                $t = [AppDomain]::CurrentDomain.GetData('WtTestOpen')
                $target = if ($Action -eq 'reveal') { $Start.Arguments -replace '^/select,"(.*)"$', '$1' } else { $Start.FileName }
                # 셸이 늦게 여는 경우: late가 들어간 경로는 문 앞에서 기다린 뒤에 「연다」
                if ($target -like '*late*') { $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne() }
                [void]$t.Log.Add("${Action}:$target")
            }
        }
        $fakeState = @{ BaseDir = ''; OnLink = $null; Anchors = @{} }
        $openLink = { param($target) Invoke-WtMarkdownLink $fakeState @{ Kind = 'file'; Target = $target; Text = 'x' } }
        $gate = New-WtTestGate
        try {
            & $openLink 'C:/wt/a.txt'; & $openLink 'C:/wt/dir'; & $openLink 'C:/wt/run.exe'; & $openLink 'C:/wt/none.txt'
            [void](Wait-WtWork -All -Milliseconds 10000)
            $said = @(& $workModule { $script:testSaid })
            Assert-Wt 'WPF 파일 링크: 확인 결과대로 열기 (파일 · 폴더 · 실행 파일은 탐색기에서 선택 · 없음은 알림)' (
                (@($openLog | Sort-Object) -join '|') -eq 'open:C:\wt\a.txt|open:C:\wt\dir|reveal:C:\wt\run.exe' -and ($said -join '|') -eq 'msg:파일을 찾지 못했습니다.') "$(@($openLog) -join '|') / $($said -join '|')"
            Assert-Wt 'WPF 파일 링크: 끝나면 작업 · 커서를 정리한다' ((Get-WtWorkInfo).Running -eq 0 -and $null -eq [System.Windows.Input.Mouse]::OverrideCursor) (
                & $workModule { ($script:jobs | ForEach-Object { "작업 $($_.Id): $($_.Key) / $($_.State) / $($_.Context.Path) / 완료=$($_.Handle.IsCompleted)" }) -join '; ' })

            # 응답 없는 공유: 같은 경로는 겹쳐 확인하지 않고, 확인 중에는 AppStarting 커서. 시간이 지나면 알리고 커서를 돌려놓으며,
            # 같은 공유를 또 누르면 새로 묻지 않고 바로 알린다. 늦게 온 답으로는 열지 않는다
            & $workModule { $script:testSaid.Clear(); $script:openTimeoutMs = 300 }
            $openLog.Clear()
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            & $openLink '//srv/share/slow.xlsx'; & $openLink '//srv/share/slow.xlsx'
            $clickMs = $watch.ElapsedMilliseconds
            $pending = (Get-WtWorkInfo).Running
            $waitCursor = [System.Windows.Input.Mouse]::OverrideCursor
            Start-Sleep -Milliseconds 400
            Update-WtWork
            $afterTimeout = @{ Said = @(& $workModule { $script:testSaid }); Cursor = [System.Windows.Input.Mouse]::OverrideCursor }
            & $openLink '//srv/share/other.txt'
            $quick = @(& $workModule { $script:testSaid })
            Remove-WtTestGate $gate; $gate = $null
            $timeoutText = 'msg:경로가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인한 뒤 다시 누르세요. 늦게 답이 와도 열지 않습니다.'
            Assert-Wt "WPF 파일 링크: 응답 없는 공유도 누르면 바로 돌아오고(${clickMs}ms), 같은 링크는 겹쳐 확인하지 않으며 확인 중에는 AppStarting 커서" (
                $clickMs -lt 500 -and $pending -eq 1 -and $waitCursor -eq [System.Windows.Input.Cursors]::AppStarting) "(작업 $pending · 커서 $waitCursor)"
            Assert-Wt 'WPF 파일 링크: 시간 초과면 알리고 커서를 돌려놓으며, 같은 공유를 또 누르면 바로 알리고, 늦게 온 답으로는 열지 않는다' (
                ($afterTimeout.Said -join '|') -eq $timeoutText -and $null -eq $afterTimeout.Cursor -and ($quick -join '|') -eq "$timeoutText|$timeoutText" -and
                $openLog.Count -eq 0 -and (Get-WtWorkInfo).Abandoned -eq 0) "$($quick -join ' / ') · 열기 $($openLog.Count)"

            # 확인은 끝나 셸에 넘겼는데 셸이 늦게 여는 경우: 「열지 않는다」고 하지 않고, 늦게 열릴 수 있다고 사실대로 알린다
            & $workModule { $script:testSaid.Clear() }
            $openLog.Clear()
            $gate = New-WtTestGate
            $lateFile = 'C:\wt\late.txt'
            ([AppDomain]::CurrentDomain.GetData('WtTestOpen')).Attr[$lateFile] = 32
            Open-WtPath $lateFile
            $handed = $gate.Entered.WaitOne(5000)
            $duringOpen = & $workModule {
                $pendingOpen = $script:jobs | Where-Object { $_.Context.Open } | Select-Object -First 1
                # 실제로 셸에 넘긴 직후, 전체 대기 시간만 초과한 경우를 만든다.
                $pendingOpen.Watch = @{ ElapsedMilliseconds = $pendingOpen.TimeoutMs + 1 }
                Update-WtWork
                $pendingOpen.State -eq 'running' -and $pendingOpen.Cancel.OpenWatch -and -not $script:testSaid.Count
            }
            Assert-Wt '열기: 경로 확인에 시간이 걸려도 셸에 넘긴 직후에는 알리지 않는다' ($handed -and $duringOpen)
            Start-Sleep -Milliseconds 400
            Update-WtWork
            $lateSaid = @(& $workModule { $script:testSaid })
            Remove-WtTestGate $gate; $gate = $null
            Assert-Wt '열기: 셸에 넘긴 뒤 시간이 지나면 늦게 열릴 수 있다고 알리고, 실제로 늦게 열린다 (넘기기 전이면 위처럼 열지 않는다)' (
                $handed -and ($lateSaid -join '|') -eq 'msg:열기를 프로그램에 넘겼지만 응답이 늦습니다. 응답이 오면 늦게 열릴 수 있습니다.' -and
                (@($openLog) -join '|') -eq "open:$lateFile" -and (Get-WtWorkInfo).Abandoned -eq 0) "$($lateSaid -join ' / ') · 열기 $(@($openLog) -join '|')"

            # 실제 여는 작업: 없는 파일은 열지 않고 알린다 (있는 파일은 실제로 열려서 검사하지 않는다)
            . $workModule { $script:testSaid.Clear(); $script:openTimeoutMs = 5000; ${function:Get-WtPathAttributes} = $script:testRealAttr; ${function:Invoke-WtShellStart} = $script:testRealShell }   # 점 소싱: 모듈 범위에 되돌린다
            Open-WtPath (Join-Path $test.Root '없는 파일.txt') -NotFound '없는 파일'
            [void](Wait-WtWork -All -Milliseconds 10000)
            Assert-Wt 'WPF 파일 링크: 실제 확인 작업도 없는 파일은 알린다' ((@(& $workModule { $script:testSaid }) -join '|') -eq 'msg:없는 파일')
        } finally {
            if ($gate) { Remove-WtTestGate $gate }
            [AppDomain]::CurrentDomain.SetData('WtTestOpen', $null)
            . $workModule {
                $script:openTimeoutMs = 5000; ${function:Get-WtPathAttributes} = $script:testRealAttr; ${function:Invoke-WtShellStart} = $script:testRealShell
                Remove-Item -LiteralPath 'Function:\Show-WtMessage' -ErrorAction SilentlyContinue
            }
        }

        # 그림: 화면 밖에서 읽는다. 로컬 그림은 그리기 안에서 들어가고, 없는 그림은 이름만, 응답 없는 경로는 기다리지 않고 「읽는 중」
        $png = Join-Path $test.Root '작은 그림.png'
        $pixels = [System.Windows.Media.Imaging.BitmapSource]::Create(2, 2, 96, 96, [System.Windows.Media.PixelFormats]::Bgra32, $null, [byte[]]::new(16), 8)
        $encoder = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
        $encoder.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($pixels))
        $stream = [System.IO.File]::Create($png); try { $encoder.Save($stream) } finally { $stream.Dispose() }
        $imgView = New-WtMarkdownView
        Set-WtMarkdownText $imgView "![작은 그림](<$($png.Replace('\', '/'))>)`n`n![없는 그림](<$((Join-Path $test.Root '없음.png').Replace('\', '/'))>)"
        $imgBoxes = @($imgView.Document.Blocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] } | ForEach-Object { $_.Child })
        Assert-Wt 'WPF 그림: 로컬 그림은 그리기 안에서 들어가고, 없는 그림은 이름과 이유를 둔다' (
            $imgBoxes.Count -eq 2 -and $imgBoxes[0].Child -is [System.Windows.Controls.Image] -and $imgBoxes[0].Child.Source.PixelWidth -eq 2 -and $imgBoxes[0].Child.ToolTip -eq '작은 그림' -and
            $imgBoxes[1].Child -is [System.Windows.Controls.TextBlock] -and [string]$imgBoxes[1].ToolTip -like '그림 파일을 찾지 못했습니다*') "($(@($imgBoxes | ForEach-Object { $_.Child.GetType().Name }) -join ','))"
        $mdModule2 = Get-Module Markdown
        # 그림이 많아도 한 번에 읽는 수를 묶고(차례 대기), 차례대로 모두 들어온다
        $manyView = New-WtMarkdownView
        Set-WtMarkdownText $manyView ((1..20 | ForEach-Object { "![그림 $_](<$($png.Replace('\', '/'))>)" }) -join "`n`n")
        $peak = & $mdModule2 { $script:imageActive.Count }
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ((& $mdModule2 { $script:imageQueue.Count + $script:imageActive.Count }) -and $watch.ElapsedMilliseconds -lt 10000) { [void](Wait-WtWork -All -Milliseconds 200) }
        $manyBoxes = @($manyView.Document.Blocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] } | ForEach-Object { $_.Child })
        Assert-Wt "WPF 그림: 그림이 많아도 한 번에 6개까지만 읽고 차례대로 모두 들어온다 (그린 직후 읽는 중 $peak)" (
            $manyBoxes.Count -eq 20 -and -not @($manyBoxes | Where-Object { $_.Child -isnot [System.Windows.Controls.Image] }).Count -and $peak -le 6)
        $gate = New-WtTestGate
        try {
            # 그림 읽기가 문 앞에서 멈춘다 (문이 열려도 디스크 · 네트워크에는 가지 않는다)
            & $mdModule2 {
                $script:testRealImage = $script:imageCall
                $script:imageCall = { param($path) New-WtCall ([AppDomain]::CurrentDomain.GetData('WtTestGate').Gate) WaitOne }
            }
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            Set-WtMarkdownText $imgView '![느린 그림](<//srv/img/slow.png>)'
            $drawMs = $watch.ElapsedMilliseconds
            $slowBox = @($imgView.Document.Blocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] } | ForEach-Object { $_.Child })[0]
            Assert-Wt "WPF 그림: 응답 없는 경로의 그림도 그리기는 잠깐만 기다리고 「읽는 중」으로 둔다 (${drawMs}ms)" (
                $drawMs -lt 1000 -and $slowBox.Child -is [System.Windows.Controls.TextBlock] -and [string]$slowBox.ToolTip -like '그림을 읽는 중입니다*')
        } finally {
            & $mdModule2 { $script:imageCall = $script:testRealImage }
            Remove-WtTestGate $gate
        }

        # 창 단축키 넘기기: 등록한 요소(또는 그 안)에 포커스가 있을 때만 그 키를 셸이 처리하지 않는다
        $kp = [System.Windows.Controls.StackPanel]::new()
        $owned = [System.Windows.Controls.TextBox]::new()
        $plain = [System.Windows.Controls.TextBox]::new()
        $inner = [System.Windows.Controls.Border]::new()
        $deep = [System.Windows.Controls.TextBox]::new()
        $inner.Child = $deep
        foreach ($c in $owned, $plain, $inner) { [void]$kp.Children.Add($c) }
        Register-WtKeyOwner $owned 'Ctrl+B'
        Register-WtKeyOwner $inner 'Ctrl+B', 'Ctrl+I'
        $k1 = (Test-WtKeyOwned 'Ctrl+B' $owned) -and -not (Test-WtKeyOwned 'Ctrl+I' $owned)
        $k2 = -not (Test-WtKeyOwned 'Ctrl+B' $plain)
        $k3 = (Test-WtKeyOwned 'Ctrl+B' $deep) -and (Test-WtKeyOwned 'Ctrl+I' $deep) -and -not (Test-WtKeyOwned 'Ctrl+B' $null)
        Assert-Wt 'WPF 단축키 넘기기: 등록한 칸 · 그 안에서만 셸이 키를 넘긴다' ($k1 -and $k2 -and $k3) "($k1 · $k2 · $k3)"

        # 기능 추가·숨김·복원·실패를 가짜 탭으로 검사한다. 실제 탭 이름이나 모듈에는 의존하지 않는다.
        $lifecycleChecks = & (Get-Module Shell) {
            $savedLife = @{ Ui=$script:ui; Current=$script:current; Views=$script:views; Buttons=$script:navButtons
                Exiting=$script:exiting; HandlerRegistered=$script:settingHandlerRegistered; ErrorHandler=${function:Show-WtError}; NavHandler=${function:Update-WtNav} }
            $savedLifeAddons = & (Get-Module Addons) { ,$script:addons.ToArray() }
            $savedLifeHandlers = & (Get-Module Settings) { ,$script:handlers.ToArray() }
            $disabledBeforeLife = @(Get-WtSetting 'addons.disabled')
            try {
                & (Get-Module Addons) { $script:addons.Clear() }
                $script:ui=@{PageHost=[System.Windows.Controls.ContentControl]::new()}; $script:navButtons=@{}
                $script:views=@{}; $script:current=$null; $script:exiting=$false
                $script:lifeNew=0; $script:lifeOpened=0; $script:lifeFail=$false; $script:lifeSettings=0
                function script:Show-WtError { param($ErrorRecord,$Where) }
                function script:Update-WtNav { $script:lifeSettings++ }
                Register-WtAddon -Id 'life-cache' -Title '가짜 캐시' -NewView { $script:lifeNew++; [System.Windows.Controls.Border]::new() } `
                    -Refresh { if ($script:lifeFail) { throw '가짜 조회 실패' } } -OnOpen { param($OpenArgs) $script:lifeOpened++ }
                Register-WtAddon -Id 'life-other' -Title '가짜 다른 화면' -NewView { [System.Windows.Controls.Border]::new() }
                Open-WtPage -Id 'life-cache'
                $firstLife=$script:views['life-cache'].View
                $reuseLife=$true
                foreach ($cycle in 1..20) {
                    Select-WtPage 'life-other'
                    Set-WtSetting 'addons.disabled' @('life-cache')
                    Select-WtPage 'life-cache'
                    if ($script:current -cne 'life-other' -or $null -ne (Get-WtPageView 'life-cache')) { $reuseLife=$false }
                    Set-WtSetting 'addons.disabled' @()
                    Select-WtPage 'life-cache'
                    if (-not [object]::ReferenceEquals($firstLife,$script:ui.PageHost.Content)) { $reuseLife=$false }
                }
                $reuseLife=$reuseLife -and $script:lifeNew -eq 1 -and $script:views.Count -eq 2
                $script:lifeFail=$true
                Open-WtPage -Id 'life-cache'
                $failLife=$script:lifeOpened -eq 1 -and [object]::ReferenceEquals($firstLife,$script:ui.PageHost.Content)
                $script:lifeFail=$false
                Open-WtPage -Id 'life-cache'
                Open-WtPage -Id 'LIFE-CACHE'
                $retryLife=$script:lifeOpened -eq 2 -and @(Select-WtPage 'life-cache').Count -eq 0
                $script:settingHandlerRegistered=$false
                $handlerCount=& (Get-Module Settings) { $script:handlers.Count }
                Initialize-WtShellSettings; Initialize-WtShellSettings
                $script:lifeSettings=0
                Set-WtSetting 'addons.disabled' (Get-WtSetting 'addons.disabled')
                $oneHandler=((& (Get-Module Settings) { $script:handlers.Count }) -eq $handlerCount+1) -and $script:lifeSettings -eq 1
                $script:exiting=$true
                Set-WtSetting 'addons.disabled' (Get-WtSetting 'addons.disabled')
                @{ Reuse=$reuseLife; FailedOpen=$failLife; Retry=$retryLife; OneHandler=$oneHandler; NoClosedUpdates=($script:lifeSettings -eq 1) }
            } finally {
                & (Get-Module Settings) { param($restore) $script:handlers.Clear(); foreach ($handler in $restore) { $script:handlers.Add($handler) } } $savedLifeHandlers
                & (Get-Module Addons) { param($restore) $script:addons.Clear(); foreach ($addon in $restore) { $script:addons.Add($addon) } } $savedLifeAddons
                $script:ui=$savedLife.Ui; $script:current=$savedLife.Current; $script:views=$savedLife.Views; $script:navButtons=$savedLife.Buttons
                $script:exiting=$savedLife.Exiting; $script:settingHandlerRegistered=$savedLife.HandlerRegistered
                Set-Item Function:script:Show-WtError $savedLife.ErrorHandler
                Set-Item Function:script:Update-WtNav $savedLife.NavHandler
                Set-WtSetting 'addons.disabled' $disabledBeforeLife
            }
        }
        Assert-Wt '기능 수명: 숨김·복원을 20번 반복해도 열린 화면을 재사용하고 캐시 수가 늘지 않는다' $lifecycleChecks.Reuse
        Assert-Wt '기능 수명: 현재 탭 조회 실패 뒤에는 항목 열기 콜백을 실행하지 않는다' $lifecycleChecks.FailedOpen
        Assert-Wt '기능 수명: 실패 뒤 재시도 가능·ID 대소문자·공개 전환 출력 약속 유지' $lifecycleChecks.Retry
        Assert-Wt '기능 수명: 셸 초기화를 반복해도 설정 처리기는 한 번만 실행한다' $lifecycleChecks.OneHandler
        Assert-Wt '기능 수명: 종료한 셸에는 설정 변경을 반영하지 않는다' $lifecycleChecks.NoClosedUpdates

        # 화면 밖 포커스의 탭 단축키(11-24 실사용: 탭을 옮긴 직후 Ctrl+F가 목록을 한 번 눌러야 먹음). 가짜 탭으로 본다.
        # 창 없는 숨김 호스트에 가짜 왼쪽 메뉴 단추 · 화면 자리를 두고 셸의 창 키 처리(Invoke-WtShellKey)를 붙여, 키를 포커스 자리에서 올린다
        $pageKeyChecks = & (Get-Module Shell) {
            $savedKey = @{ Ui = $script:ui; Current = $script:current; Views = $script:views; Buttons = $script:navButtons }
            $savedKeyAddons = & (Get-Module Addons) { ,$script:addons.ToArray() }
            $keySource = $null
            try {
                & (Get-Module Addons) { $script:addons.Clear() }
                $script:keyRootCalls = 0; $script:keyOwnCalls = 0; $script:keyOwnRootCalls = 0
                # 화면 맨 위 요소의 PreviewKeyDown으로만 단축키를 받는 탭 (-PageKey 없음)
                Register-WtAddon -Id 'key-plain' -Title '가짜 찾기' -NewView {
                    $root = [System.Windows.Controls.DockPanel]::new()
                    $root.Tag = [System.Windows.Controls.TextBox]::new()
                    [void]$root.Children.Add($root.Tag)
                    $root.Add_PreviewKeyDown({ param($s, $e) $script:keyRootCalls++; if ($e.Key -eq 'F') { [void]$s.Tag.Focus(); $e.Handled = $true } })
                    $root
                }
                # -PageKey를 준 탭은 그 등록이 받고, 화면 맨 위 처리기에는 다시 올리지 않는다
                Register-WtAddon -Id 'key-own' -Title '가짜 직접' -NewView {
                    $root = [System.Windows.Controls.DockPanel]::new()
                    $root.Add_PreviewKeyDown({ $script:keyOwnRootCalls++ })
                    $root
                } -PageKey { param($Key, $Modifiers) $script:keyOwnCalls++; $Key -eq 'F' }
                $keyNav = [System.Windows.Controls.RadioButton]::new(); $keyNav.Content = '가짜 메뉴'
                $keyPageHost = [System.Windows.Controls.ContentControl]::new(); $keyPageHost.Focusable = $false
                $keyHost = [System.Windows.Controls.DockPanel]::new()
                [System.Windows.Controls.DockPanel]::SetDock($keyNav, 'Left')
                [void]$keyHost.Children.Add($keyNav); [void]$keyHost.Children.Add($keyPageHost)
                $keyHost.Add_PreviewKeyDown({ param($s, $e) Invoke-WtShellKey $e })
                $keyParams = [System.Windows.Interop.HwndSourceParameters]::new('Shell key test')
                $keyParams.WindowStyle = 0; $keyParams.Width = 640; $keyParams.Height = 400
                $keySource = [System.Windows.Interop.HwndSource]::new($keyParams); $keySource.RootVisual = $keyHost
                $script:ui = @{ PageHost = $keyPageHost }; $script:navButtons = @{}; $script:views = @{}; $script:current = $null
                $sendKey = {
                    param($Target, [System.Windows.Input.Key]$Key)
                    $a = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $keySource, 0, $Key)
                    $a.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
                    $Target.RaiseEvent($a)
                    $a.Handled
                }
                Select-WtPage 'key-plain'
                $keyHost.Measure([System.Windows.Size]::new(640, 400)); $keyHost.Arrange([System.Windows.Rect]::new(0, 0, 640, 400)); $keyHost.UpdateLayout()
                $plainFind = $keyPageHost.Content.Tag
                # 왼쪽 메뉴를 눌러 옮긴 직후: 포커스는 메뉴 단추
                $navFocused = $keyNav.Focus() -and $keyNav.IsKeyboardFocused
                $fromNav = & $sendKey $keyNav F
                $navOk = $navFocused -and $fromNav -and $plainFind.IsKeyboardFocused -and $script:keyRootCalls -eq 1
                # 단축키로 옮겨 앞 화면의 포커스 칸이 사라진 직후: 포커스는 창 자체(없음)
                [System.Windows.Input.Keyboard]::ClearFocus()
                $fromWindow = & $sendKey $keyHost F
                $windowOk = $fromWindow -and $plainFind.IsKeyboardFocused -and $script:keyRootCalls -eq 2
                # 화면 안에 포커스가 있으면 화면이 직접 받는다(셸이 다시 올리지 않아 한 번만)
                $inside = & $sendKey $plainFind F
                $insideOk = $inside -and $script:keyRootCalls -eq 3
                # 화면이 처리하지 않은 키는 메뉴 단추에 그대로 남는다(방향키로 메뉴 옮기기 등)
                [void]$keyNav.Focus()
                $passed = & $sendKey $keyNav Down
                $passOk = -not $passed -and $keyNav.IsKeyboardFocused -and $script:keyRootCalls -eq 4
                Select-WtPage 'key-own'
                $keyHost.UpdateLayout()
                [void]$keyNav.Focus()
                $own = & $sendKey $keyNav F
                $ownOk = $own -and $script:keyOwnCalls -eq 1 -and $script:keyOwnRootCalls -eq 0
                @{ Nav = $navOk; Window = $windowOk; Inside = $insideOk; Pass = $passOk; Own = $ownOk
                    Detail = "메뉴포커스=$navFocused 메뉴=$fromNav 창=$fromWindow 안=$inside 남김=$passed 직접=$own 맨위=$script:keyRootCalls 등록=$script:keyOwnCalls/$script:keyOwnRootCalls" }
            } finally {
                if ($keySource) { $keySource.RootVisual = $null; $keySource.Dispose() }
                & (Get-Module Addons) { param($restore) $script:addons.Clear(); foreach ($addon in $restore) { $script:addons.Add($addon) } } $savedKeyAddons
                $script:ui = $savedKey.Ui; $script:current = $savedKey.Current; $script:views = $savedKey.Views; $script:navButtons = $savedKey.Buttons
            }
        }
        Assert-Wt '탭 단축키: 메뉴 단추 · 창에 포커스가 있어도 화면 맨 위 처리기가 받는다(가짜 탭, 11-24 실사용 Ctrl+F)' ($pageKeyChecks.Nav -and $pageKeyChecks.Window) $pageKeyChecks.Detail
        Assert-Wt '탭 단축키: 화면 안 포커스는 한 번만 · 처리 안 한 키는 메뉴에 남김 · -PageKey 탭은 등록만' ($pageKeyChecks.Inside -and $pageKeyChecks.Pass -and $pageKeyChecks.Own) $pageKeyChecks.Detail

        # 글 칸이 아닌 곳이 포커스를 받으면 입력기를 끈다(한글 상태의 글자 단축키). 글 칸과 그 안쪽 글 칸은 그대로
        $imeChecks = & (Get-Module Shell) {
            $imeOf = { param($x) [System.Windows.Input.InputMethod]::GetIsInputMethodEnabled($x) }
            $panel = [System.Windows.Controls.DockPanel]::new(); $inner = [System.Windows.Controls.TextBox]::new(); [void]$panel.Children.Add($inner)
            $row = [System.Windows.Controls.ListBoxItem]::new(); $rich = [System.Windows.Controls.RichTextBox]::new(); $secret = [System.Windows.Controls.PasswordBox]::new()
            $before = (& $imeOf $panel) -and (& $imeOf $row)
            foreach ($x in $panel, $row, $inner, $rich, $null) { Set-WtFocusIme $x }
            $secretBefore = & $imeOf $secret; Set-WtFocusIme $secret
            @{ Ok = $before -and -not (& $imeOf $panel) -and -not (& $imeOf $row) -and (& $imeOf $inner) -and (& $imeOf $rich) -and (& $imeOf $secret) -eq $secretBefore
                Detail = "전=$before 바탕=$(& $imeOf $panel) 줄=$(& $imeOf $row) 안쪽 글 칸=$(& $imeOf $inner) 서식 글 칸=$(& $imeOf $rich)" }
        }
        Assert-Wt '입력기: 글 칸이 아닌 곳이 포커스를 받으면 끄고, 글 칸(바탕 안쪽 포함)은 그대로 둔다' $imeChecks.Ok $imeChecks.Detail

        # 창 짜임은 가짜 등록·가짜 보조 칸으로만 본다. 실제 탭은 아래 탭 모아 보기/각 탭 검사에서 맡는다.
        $shellChecks = & (Get-Module Shell) {
            $saved = @{ Window = $script:window; Ui = $script:ui; Current = $script:current; Views = $script:views
                Buttons = $script:navButtons; Groups = $script:navGroups; Collapsed = Get-WtSetting 'nav.collapsed' }
            $savedAddons = & (Get-Module Addons) { ,$script:addons.ToArray() }
            try {
                & (Get-Module Addons) { $script:addons.Clear() }
                Register-WtAddon -Id 'shell-late' -Title '뒤' -Group '첫 묶음' -Order 30 -Badge { $null } -NewView { New-WtText '빈 화면' } -OnOpen { param($OpenArgs) $script:testOpenArgs = $OpenArgs }
                Register-WtAddon -Id 'shell-dot' -Title '점' -Group '다음 묶음' -Order 20 -BadgeKind dot -Badge { 'dot' } -BadgeToolTip '가짜 점' -NewView { New-WtText '점 화면' }
                Register-WtAddon -Id 'shell-count' -Title '수' -Group '첫 묶음' -Order 10 -BadgeToolTip '남은 일 {0}' -Badge { 7 } -NewView {
                    New-WtSidePanel -Content (New-WtText '보조 내용') -Key 'test.shell.side' -Title '보조' -Width 288
                }
                Register-WtAddon -Id 'shell-error' -Title '실패' -Group '다음 묶음' -Order 40 -Badge { throw '배지 실패' } -NewView { New-WtText '계속 열림' }
                $script:window = ConvertFrom-WtXaml $script:shellXaml
                $script:window.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
                $script:window.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
                $script:ui = Get-WtNamedElements $script:window $script:shellXaml
                $script:current = $null; $script:views = @{}
                $script:testOpenArgs = $null
                Open-WtPage -Id 'shell-late' -Args @{ Key = '받은 키'; Date = [datetime]'2026-11-03'; Id = '선택 줄' }
                $openArgsOk = $script:current -ceq 'shell-late' -and $script:testOpenArgs.Key -ceq '받은 키' -and $script:testOpenArgs.Id -ceq '선택 줄' -and $script:testOpenArgs.Date -eq [datetime]'2026-11-03'
                $script:testOpenArgs = $null
                Set-WtSetting 'addons.disabled' @('shell-late')
                Open-WtPage -Id 'shell-late' -Args @{ Key = '무시' }
                Open-WtPage -Id 'shell-no-such-page' -Args @{ Key = '무시' }
                $openArgsOk = $openArgsOk -and $null -eq $script:testOpenArgs
                Set-WtSetting 'addons.disabled' @()
                Set-WtSetting 'nav.collapsed' $false
                Update-WtNav
                $groups = (@(Get-WtNavGroups) | ForEach-Object { "$($_.Name):$($_.Items.Id -join ',')" }) -join ';'
                $badge = $script:navButtons
                $badgeOk = $badge['shell-count'].Value -ceq '7' -and $badge['shell-dot'].Value -ceq 'dot' -and
                    $null -eq $badge['shell-late'].Value -and $null -eq $badge['shell-error'].Value -and
                    $badge['shell-count'].IconDot.Visibility -eq 'Collapsed' -and $badge['shell-dot'].IconDot.Visibility -eq 'Visible' -and
                    $badge['shell-count'].Button.ToolTip.Content -ceq '수 · 남은 일 7 (Ctrl+1)' -and $badge['shell-dot'].Button.ToolTip.Content -ceq '점 · 가짜 점 (Ctrl+3)' -and (@(Get-WtNavOrder) -join ',') -ceq 'shell-count,shell-late,shell-dot,shell-error' -and $badge['shell-late'].Button.ToolTip.Content -ceq '뒤 (Ctrl+2)' -and
                    [System.Windows.Automation.AutomationProperties]::GetName($badge['shell-count'].Button) -ceq '수' -and
                    [System.Windows.Automation.AutomationProperties]::GetHelpText($badge['shell-count'].Button) -ceq '남은 일 7'
                Select-WtPage 'shell-error'
                $failureIsolated = $script:current -eq 'shell-error' -and $badge['shell-count'].Value -eq '7'
                Start-WtNavBadgeTimer
                $minute = $script:badgeTimer.IsEnabled -and $script:badgeTimer.Interval.TotalSeconds -eq 60
                $script:badgeTimer.Stop()
                Set-WtSetting 'nav.collapsed' $true
                Update-WtNavBadges
                $collapsedNav = $script:ui.NavBorder.Width -eq 48 -and -not $script:ui.ContainsKey('CollapseButton') -and
                    -not $script:ui.ContainsKey('FooterPanel') -and $badge['shell-count'].Button.ToolTip.Content -ceq '수 · 남은 일 7 (Ctrl+1)' -and
                    $script:navGroups.Count -eq 1 -and $script:navGroups[0].Width -eq 24 -and $script:navGroups[0].Height -eq 1
                Set-WtSetting 'nav.collapsed' $false
                $expandedNav = $script:ui.NavBorder.Width -eq 48 -and $script:ui.HelpButton.Width -eq 40 -and $script:ui.HelpButton.Height -eq 32 -and
                    $script:ui.SettingsButton.Width -eq 40 -and $script:ui.SettingsButton.Margin.Right -eq 8 -and
                    [System.Windows.Shell.WindowChrome]::GetIsHitTestVisibleInChrome($script:ui.HelpButton) -and
                    [System.Windows.Automation.AutomationProperties]::GetAutomationId($script:ui.HelpButton) -ceq 'HelpButton' -and
                    $script:ui.HelpButton.ToolTip -ceq '도움말 (F1)' -and $script:ui.SettingsButton.ToolTip -ceq '설정 (Ctrl+,)'
                Select-WtPage 'shell-count'
                $panel = @(Get-WtSidePanels $script:ui.PageHost.Content)[0]
                $cycle = @(foreach ($n in 1..4) { Switch-WtPanelCycle; "$([bool](Get-WtSetting 'nav.collapsed'))/$($panel.Collapsed)" }) -join ','
                # 실제 접기 단추·열기 단추도 같은 저장 통로를 쓴다.
                $panel.Collapse.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
                $savedClosed = [bool](Get-WtSetting 'test.shell.side') -and $panel.Root.Width -eq 28 -and $panel.Rail.Visibility -eq 'Visible'
                $copy = New-WtSidePanel -Content (New-WtText '다시 만듦') -Key 'test.shell.side' -Title '복원'
                $restored = $copy.Width -eq 28
                $panel.Open.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
                $opened = -not [bool](Get-WtSetting 'test.shell.side') -and $panel.Root.Width -eq 288
                Select-WtPage 'shell-late'
                $onlyNav = @(foreach ($n in 1..2) { Switch-WtPanelCycle; [bool](Get-WtSetting 'nav.collapsed') }) -join ','
                $script:window.Width = 1100
                $small = New-WtSidePanel -Content (New-WtText '좁은 창') -Key 'test.shell.narrow' -Title '좁은 보조' -Width 280
                $smallPanel = @(Get-WtSidePanels $small)[0]
                $narrowStart = $small.Width -eq 28 -and $smallPanel.Collapsed -and -not [bool](Get-WtSetting 'test.shell.narrow')
                Set-WtSidePanelCollapsed $smallPanel $false
                $hostGrid = [System.Windows.Controls.Grid]::new()
                $hostGrid.ColumnDefinitions.Add([System.Windows.Controls.ColumnDefinition]::new())
                $auto = [System.Windows.Controls.ColumnDefinition]::new(); $auto.Width = [System.Windows.GridLength]::Auto
                $hostGrid.ColumnDefinitions.Add($auto)
                $main = [System.Windows.Controls.Border]::new()
                [void]$hostGrid.Children.Add($main)
                [System.Windows.Controls.Grid]::SetColumn($small, 1); [void]$hostGrid.Children.Add($small)
                $hostGrid.Measure([System.Windows.Size]::new(600,300)); $hostGrid.Arrange([System.Windows.Rect]::new(0,0,600,300))
                $overlay = $small.Width -eq 28 -and $smallPanel.Expanded.ActualWidth -eq 280 -and $main.ActualWidth -eq 564 -and
                    $smallPanel.Expanded.TranslatePoint([System.Windows.Point]::new(0,0), $small).X -eq -252 -and $null -eq $smallPanel.Expanded.Effect -and
                    $null -eq [System.Windows.Controls.Primitives.LayoutInformation]::GetLayoutClip($smallPanel.Expanded)   # 레일 폭으로 잘리지 않는다
                Set-WtSidePanelCollapsed $smallPanel $true
                $script:window.Width = 1280; Update-WtSidePanel $smallPanel
                $wideRestore = $small.Width -eq 28 -and $smallPanel.Collapsed
                Set-WtSidePanelCollapsed $smallPanel $false
                $script:window.Width = 1100; Update-WtSidePanel $smallPanel
                $script:window.Width = 1280; Update-WtSidePanel $smallPanel
                $wideRestore = $wideRestore -and -not $smallPanel.Collapsed -and $small.Width -eq 280
                $left = New-WtSidePanel -Content (New-WtText '목록') -Side Left -Key 'test.shell.left' -Title '목록' -Width 220 -Independent
                $leftPanel = @(Get-WtSidePanels $left)[0]
                $leftOk = $left.Width -eq 220 -and $leftPanel.CollapseGlyph.Text -eq [string][char]0xE76B -and
                    [System.Windows.Controls.DockPanel]::GetDock($leftPanel.Collapse) -eq 'Right' -and $leftPanel.Independent
                $script:window.Width = 1100; Update-WtSidePanel $leftPanel
                $leftOk = $leftOk -and -not $leftPanel.Collapsed -and $left.Width -eq 220
                $script:window.Width = 1280; Update-WtSidePanel $leftPanel
                # 화면을 바꾼 직후에도 배지를 다시 평가한다.
                $badge['shell-count'].Addon.Badge = { 0 }
                Select-WtPage 'shell-dot'
                $refresh = $badge['shell-count'].Value -ceq '0'
                $reserved = [System.Windows.Controls.TextBox]::new()
                Register-WtKeyOwner $reserved 'Ctrl+B','Ctrl+Shift+B'
                $hoursSnapshot = Read-WtJsonFile (Get-WtSettingsPath)
                try {
                    $missingWorkStart = [ordered]@{ schema = 1; values = @{ 'work.end' = '18:00' } }
                    Write-WtJsonFile (Get-WtSettingsPath) $missingWorkStart
                    Initialize-WtSettings
                    Show-WtFirstWorkSetup $script:window 'shell-late'
                    $firstSetup = & (Get-Module Pages) { $script:firstWorkSetup }
                    $shown = $null -ne $firstSetup -and $firstSetup.Grid.Children.Contains($firstSetup.Overlay) -and
                        -not $script:ui.HelpButton.IsEnabled -and -not $script:ui.SettingsButton.IsEnabled -and
                        $firstSetup.Form.Boxes['work.start'].Text -ceq '09:00'
                    # 첫 화면도 파스텔 바탕 위의 흰 카드 한 장이다(폭 600까지)
                    $setupCard = $firstSetup.Overlay.Child.Content; $setupStyles = Get-WtStyleDictionary
                    $shown = $shown -and $firstSetup.Overlay.ReadLocalValue([System.Windows.Controls.Border]::BackgroundProperty).ResourceKey -ceq 'B.Bg.Canvas' -and
                        $setupCard -is [System.Windows.Controls.Border] -and $setupCard.ReadLocalValue([System.Windows.FrameworkElement]::StyleProperty).ResourceKey -ceq 'Setup.Card' -and
                        $setupStyles['Setup.Card'].BasedOn -eq $setupStyles['Card'] -and [object]::ReferenceEquals($setupCard.Child.Children[1], $firstSetup.Form.Root)
                    $firstSetup.Form.Boxes['work.end'].Text = '08:00'
                    $firstSetup.Form.Start.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
                    $invalid = (Test-WtWorkSetupRequired) -and $firstSetup.Form.Errors['work.end'].Text -ceq '끝 시각은 시작 시각보다 늦어야 합니다.' -and
                        [System.Windows.Controls.Validation]::GetHasError($firstSetup.Form.Boxes['work.end'])
                    $firstSetup.Form.Boxes['work.end'].Text = '18:00'
                    $firstSetup.Form.Boxes['work.start'].Text = '08:30'
                    $firstSetup.Form.Start.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
                    Initialize-WtSettings
                    $started = -not (Test-WtWorkSetupRequired) -and (Get-WtSetting 'work.start') -ceq '08:30' -and $script:current -ceq 'shell-late' -and
                        $script:ui.HelpButton.IsEnabled -and $script:ui.SettingsButton.IsEnabled -and
                        -not $firstSetup.Grid.Children.Contains($firstSetup.Overlay)
                    Show-WtFirstWorkSetup $script:window 'shell-late'
                    $onlyMissing = $null -eq (& (Get-Module Pages) { $script:firstWorkSetup })
                    Write-WtJsonFile (Get-WtSettingsPath) $missingWorkStart
                    Initialize-WtSettings
                    Show-WtFirstWorkSetup $script:window 'shell-late'
                    $escSetup = & (Get-Module Pages) { $script:firstWorkSetup }
                    $escSetup.Form.Boxes['work.start'].Text = '07:00'
                    $escapeEvent = [pscustomobject]@{ Key = 'Escape'; Handled = $false }
                    $escaped = Invoke-WtWorkSetupKey $escapeEvent
                    Initialize-WtSettings
                    $escaped = $escaped -and $escapeEvent.Handled -and -not (Test-WtWorkSetupRequired) -and
                        (Get-WtSetting 'work.start') -ceq '09:00' -and $script:current -ceq 'shell-late'
                    Write-WtJsonFile (Get-WtSettingsPath) $missingWorkStart
                    Initialize-WtSettings
                    Show-WtFirstWorkSetup $script:window 'shell-late'
                    $closed = Close-WtFirstWorkSetup -UseDefaults
                    Initialize-WtSettings
                    $closed = $closed -and -not (Test-WtWorkSetupRequired) -and (Get-WtSetting 'work.start') -ceq '09:00'
                } finally {
                    [void](Close-WtFirstWorkSetup -UseDefaults)
                    Write-WtJsonFile (Get-WtSettingsPath) $hoursSnapshot
                    Initialize-WtSettings
                }
                [pscustomobject]@{ OpenArgs = $openArgsOk; Groups = $groups; Badge = $badgeOk; Isolated = $failureIsolated; Minute = $minute; Refresh = $refresh
                    CollapsedNav = $collapsedNav; ExpandedNav = $expandedNav; Cycle = $cycle; OnlyNav = $onlyNav
                    TitleGlyph = $script:ui.HelpButton.Content.FontSize -eq 14 -and $script:ui.SettingsButton.Content.FontSize -eq 14
                    Saved = $savedClosed -and $restored -and $opened; Narrow = $narrowStart; Overlay = $overlay; Restore = $wideRestore; Left = $leftOk
                    Reserved = -not (Test-WtKeyOwned 'Ctrl+Shift+B' $reserved) -and (Test-WtKeyOwned 'Ctrl+B' $reserved)
                    FirstShown = $shown; FirstInvalid = $invalid; FirstStarted = $started; FirstOnlyMissing = $onlyMissing; FirstEscaped = $escaped; FirstClosed = $closed
                    Chrome = $script:window.MinWidth -eq 1024 -and $script:window.MinHeight -eq 640 -and $script:ui.TitleBar.Height -eq 32 }
            } finally {
                if ($script:badgeTimer) { $script:badgeTimer.Stop() }
                & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach ($item in $items) { $script:addons.Add($item) } } $savedAddons
                $script:window = $saved.Window; $script:ui = $saved.Ui; $script:current = $saved.Current; $script:views = $saved.Views
                $script:navButtons = $saved.Buttons; $script:navGroups = $saved.Groups
                Set-WtSetting 'nav.collapsed' $saved.Collapsed
            }
        }
        Assert-Wt '창 짜임: 묶음·순서가 등록대로' ($shellChecks.Groups -eq '첫 묶음:shell-count,shell-late;다음 묶음:shell-dot,shell-error') $shellChecks.Groups
        Assert-Wt '탭 열기: 인자 전달 · 없는/꺼진 탭 무시 (가짜 탭)' $shellChecks.OpenArgs
        Assert-Wt '창 짜임: 숫자·점·없음·배지 실패 격리' ($shellChecks.Badge -and $shellChecks.Isolated)
        Assert-Wt '창 짜임: 탭 이동 때 재평가·분 타이머' ($shellChecks.Refresh -and $shellChecks.Minute)
        Assert-Wt '창 짜임: 메뉴 48 고정·옛 설정 무시·구분선·타이틀바 아이콘' ($shellChecks.CollapsedNav -and $shellChecks.ExpandedNav)
        Assert-Wt '타이틀바: 도움말·설정 글리프 14' $shellChecks.TitleGlyph
        Assert-Wt '창 짜임: 보조 칸 접기·설정 저장·다시 만들기' $shellChecks.Saved
        Assert-Wt '창 짜임: Ctrl+Shift+B 보조 칸만 토글·없는 칸 무시' ($shellChecks.Cycle -eq 'False/True,False/False,False/True,False/False' -and $shellChecks.OnlyNav -eq 'False,False') "$($shellChecks.Cycle) / $($shellChecks.OnlyNav)"
        Assert-Wt '창 짜임: 1200 미만 레일 시작·겹쳐 열기·늘리면 저장 상태' ($shellChecks.Narrow -and $shellChecks.Overlay -and $shellChecks.Restore) "$($shellChecks.Narrow)/$($shellChecks.Overlay)/$($shellChecks.Restore)"
        Assert-Wt '창 짜임: 왼쪽 보조 칸·독립 접기·좁아도 접지 않음' $shellChecks.Left
        Assert-Wt '창 짜임: 최소 크기·타이틀바·예약 단축키' ($shellChecks.Chrome -and $shellChecks.Reserved)
        Assert-Wt '첫 설정: work.start가 없을 때만 창 안에 기본값 입력을 파스텔 바탕 위 카드 한 장으로 연다' ($shellChecks.FirstShown -and $shellChecks.FirstOnlyMissing)
        Assert-Wt '첫 설정: 잘못된 시각은 칸 아래 오류 · 저장 거부' $shellChecks.FirstInvalid
        Assert-Wt '첫 설정: 시작은 입력값 저장 · 홈 복귀 · 다시 묻지 않음' $shellChecks.FirstStarted
        Assert-Wt '첫 설정: Esc는 기본값 저장 · 홈 복귀 · 다시 묻지 않음' $shellChecks.FirstEscaped
        Assert-Wt '첫 설정: 닫기도 기본값 저장 · 다시 묻지 않음' $shellChecks.FirstClosed

        # 상태 줄·진행 중 배지는 가짜 탭 폴더의 등록만으로 붙고 빠진다.
        $statusChecks = & (Get-Module Shell) {
            $before = @{ Ui=$script:ui; Window=$script:window; Views=$script:views; Current=$script:current; Buttons=$script:navButtons; Groups=$script:navGroups }
            $beforeAddons = & (Get-Module Addons) { ,$script:addons.ToArray() }
            $beforeDisabled = @(Get-WtSetting 'addons.disabled')
            try {
                & (Get-Module Addons) { $script:addons.Clear() }
                $script:window = ConvertFrom-WtXaml $script:shellXaml
                $script:window.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
                $script:window.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
                $script:ui = Get-WtNamedElements $script:window $script:shellXaml
                $script:views=@{}; $script:current=$null; $script:statusOpened=$null
                Register-WtAddon -Id 'status-main' -Title '진행' -Group '앞' -Order 10 -Badge { 2 } -BadgeKind active -BadgeToolTip '{0}개' `
                    -NewView { New-WtText '가짜 화면' } -OnOpen { param($OpenArgs) $script:statusOpened=$OpenArgs } -StatusItems {
                        @{ Key='long'; Icon=0xE787; Text='다음 19:38 SRV-01 펌웨어 업데이트 및 서비스 점검'; Side='left'; Open=@{Id='status-main'} }
                        @{ Key='next'; Text='다음 항목'; ToolTip='전체 설명'; Side='left'; Open=@{Id='status-main';Args=@{View='today'}} }
                        @{ Key='due'; Icon=0xE73E; Text='남은 일 3'; Side='right'; Open=@{Id='status-main'} }
                        @{ Key='bad'; Text='빼기'; Side='unknown'; Open=@{Id='status-main'} }
                    }
                Register-WtAddon -Id 'status-fail' -Title '실패' -Group '뒤' -Order 20 -NewView { New-WtText '가짜 실패' } -StatusItems { throw '한 탭 실패' }
                Register-WtAddon -Id 'status-last' -Title '마지막' -Group '앞' -Order 30 -NewView { New-WtText '가짜 뒤' } -StatusItems {
                    @{Key='last';Text='뒤 항목';Side='right';Open=@{Id='status-last'}}
                }
                Set-WtSetting 'addons.disabled' @()
                Update-WtNav
                $left=$script:ui.StatusLeft; $right=$script:ui.StatusRight
                $firstStatusButton=$left.Children[0]
                Update-WtStatusBar
                $sameButton=[object]::ReferenceEquals($firstStatusButton,$left.Children[0])
                $registered = $sameButton -and $left.Children.Count -eq 2 -and $right.Children.Count -eq 2 -and
                    [Windows.Automation.AutomationProperties]::GetAutomationId($script:ui.StatusBar) -ceq 'StatusBar' -and
                    [Windows.Automation.AutomationProperties]::GetAutomationId($left.Children[1]) -ceq 'Status-status-main-next' -and
                    [Windows.Automation.AutomationProperties]::GetName($left.Children[1]) -ceq '다음 항목' -and
                    $left.Children[1].ToolTip -ceq '전체 설명' -and $right.Children[0].Content.FindName('Text').Text -ceq '남은 일 3' -and $right.Children[1].Content.FindName('Text').Text -ceq '뒤 항목'
                $active = $script:navButtons['status-main'].IconDot.Visibility -eq 'Visible' -and $script:navButtons['status-main'].Button.ToolTip.Content -ceq '진행 · 2개 (Ctrl+1)' -and
                    $script:navButtons['status-main'].IconDot.Fill.Color -eq $script:window.FindResource('B.Accent').Color
                $surface=$script:window.Content
                $surface.Measure([Windows.Size]::new(400,300)); $surface.Arrange([Windows.Rect]::new(0,0,400,300)); $surface.UpdateLayout()
                Set-WtStatusLayout $left; $surface.UpdateLayout()
                $narrow = $script:ui.StatusBar.ActualHeight -eq 24 -and $script:ui.StatusBar.ActualWidth -eq 400 -and
                    $left.Children[0].MaxWidth -lt 400 -and $left.Children[1].ActualWidth -gt 0 -and
                    [double]::IsPositiveInfinity($right.Children[0].MaxWidth) -and $right.Children[0].ActualWidth -gt 0
                $surface.Measure([Windows.Size]::new(1280,800)); $surface.Arrange([Windows.Rect]::new(0,0,1280,800)); $surface.UpdateLayout()
                Set-WtStatusLayout $left; $surface.UpdateLayout()
                $originalText = New-WtText ($left.Children[0].Content.FindName('Text').Text) 'Shell.StatusText'
                $originalText.Resources.MergedDictionaries.Add($script:window.Resources)
                $originalText.TextTrimming='None'
                $actualText = $left.Children[0].Content.FindName('Text')
                $originalText.UseLayoutRounding=$actualText.UseLayoutRounding
                $originalText.SnapsToDevicePixels=$actualText.SnapsToDevicePixels
                $originalText.Measure([Windows.Size]::new([double]::PositiveInfinity,[double]::PositiveInfinity))
                $originalText.Arrange([Windows.Rect]::new([Windows.Point]::new(0,0),$originalText.DesiredSize))
                $wide=[double]::IsPositiveInfinity($left.Children[0].MaxWidth) -and [math]::Abs($actualText.ActualWidth - $originalText.ActualWidth) -lt 0.01
                $leftIcon=$left.Children[0].Content.FindName('Icon'); $rightText=$right.Children[0].Content.FindName('Text')
                $lastRight=$right.Children[0].TranslatePoint([Windows.Point]::new(0,0),$surface).X + $right.Children[0].ActualWidth
                $icons=$leftIcon.FontSize -eq 12 -and $leftIcon.Width -eq 12 -and $leftIcon.Margin.Right -eq 4 -and
                    $leftIcon.Foreground.Color -eq $script:window.FindResource('B.Text.Tertiary').Color -and
                    $leftIcon.TranslatePoint([Windows.Point]::new(0,0),$surface).X -eq 48 -and
                    [math]::Abs(($surface.ActualWidth - $lastRight + $right.Children[0].Padding.Right) - 12) -lt 0.01 -and
                    $leftIcon.Text -ceq ([string][char]0xE787) -and $right.Children[0].Content.FindName('Icon').Text -ceq ([string][char]0xE73E)
                $peers=[Collections.Generic.Queue[Windows.Automation.Peers.AutomationPeer]]::new()
                $peers.Enqueue([Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($script:window))
                $foundStatusPeer=$null
                while($peers.Count) {
                    $peer=$peers.Dequeue()
                    if(-not $peer){continue}
                    if($peer.GetAutomationId() -ceq 'StatusBar'){$foundStatusPeer=$peer;break}
                    foreach($childPeer in $peer.GetChildren()){$peers.Enqueue($childPeer)}
                }
                # 창 없는 검사에서는 창 전체 자동화 트리가 다 만들어지지 않는다(실제 화면 시험에서는 찾음). 트리에서 못 찾으면 상태 줄 자체의 피어로 확인한다
                if (-not $foundStatusPeer -and $script:ui.StatusBar) { $foundStatusPeer = [Windows.Automation.Peers.UIElementAutomationPeer]::CreatePeerForElement($script:ui.StatusBar) }
                $uia=$null -ne $foundStatusPeer -and $foundStatusPeer.GetAutomationId() -ceq 'StatusBar' -and $foundStatusPeer.GetAutomationControlType() -eq [Windows.Automation.Peers.AutomationControlType]::StatusBar
                $navTip=$script:navButtons['status-main'].Button.ToolTip
                $navTip.Measure([Windows.Size]::new([double]::PositiveInfinity,[double]::PositiveInfinity))
                $navTip.Arrange([Windows.Rect]::new([Windows.Point]::new(0,0),$navTip.DesiredSize))
                # 띄우지 않은 툴팁은 크기가 정해지지 않아 세로 가운데 값은 실제 화면 시험(shell-1116 시나리오)이 본다. 여기서는 오른쪽 배치와 대상만 확인한다
                $tipRight=($navTip.Placement -eq 'Right' -or [Windows.Controls.ToolTipService]::GetPlacement($script:navButtons['status-main'].Button) -eq 'Right') -and
                    ($null -eq $navTip.PlacementTarget -or [object]::ReferenceEquals($navTip.PlacementTarget,$script:navButtons['status-main'].Button))
                $left.Children[1].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                $opened=$script:current -ceq 'status-main' -and $script:statusOpened.View -ceq 'today'
                $script:navButtons['status-main'].Addon.Badge = { 0 }
                Update-WtNavBadges
                $zero = $script:navButtons['status-main'].IconDot.Visibility -eq 'Collapsed' -and $script:navButtons['status-main'].Button.ToolTip.Content -ceq '진행 (Ctrl+1)' -and $script:navButtons['status-last'].Button.ToolTip.Content -ceq '마지막 (Ctrl+2)'
                Set-WtSetting 'addons.disabled' @('status-main','status-fail')
                Update-WtNav
                $removed=$script:ui.StatusLeft.Children.Count -eq 0 -and $script:ui.StatusRight.Children.Count -eq 1 -and $script:navGroups.Count -eq 0 -and $script:navButtons['status-last'].Button.ToolTip.Content -ceq '마지막 (Ctrl+1)'
                foreach ($n in 1..9) { Register-WtAddon -Id "status-n$n" -Title "탭 $n" -Group '앞' -Order (40 + $n) -NewView { } }
                Update-WtNav
                $tenth=$script:navButtons['status-n8'].Button.ToolTip.Content -ceq '탭 8 (Ctrl+9)' -and $script:navButtons['status-n9'].Button.ToolTip.Content -ceq '탭 9'
                # 홈 표시(-IsHome): 그 탭이 떠 있는 동안 HideOnHome 항목만 숨는다. 이름이 아니라 표시로 정한다(이름이 home이어도 표시가 없으면 숨지 않음)
                Register-WtAddon -Id 'status-main' -Title '진행' -Group '앞' -Order 10 -NewView { New-WtText '가짜 화면' } -StatusItems {
                    @{ Key='next'; Text='다음 항목'; Side='left'; HideOnHome=$true; Open=@{Id='status-main'} }
                    @{ Key='keep'; Text='남는 항목'; Side='left'; Open=@{Id='status-main'} }
                    @{ Key='due'; Text='남은 일 3'; Side='right'; Open=@{Id='status-main'} }
                }
                Register-WtAddon -Id 'status-house' -Title '집' -Group '앞' -Order 1 -IsHome -NewView { New-WtText '가짜 홈' }
                Register-WtAddon -Id 'home' -Title '이름만 홈' -Group '앞' -Order 2 -NewView { New-WtText '가짜 이름' }
                Set-WtSetting 'addons.disabled' @('status-fail','status-last')
                Set-WtSetting 'notice.pausedUntil' 'manual'
                $statusKeys={ @(foreach($button in @($left.Children)+@($right.Children)) { [Windows.Automation.AutomationProperties]::GetAutomationId($button) -replace '^Status-(status-main-)?','' }) -join ',' }
                $homeSteps=@(foreach($page in 'status-main','status-house','home','status-house','status-main') { Select-WtPage $page; "$($script:current)=$(& $statusKeys)" })
                Set-WtSetting 'notice.pausedUntil' ''
                @{ HomeSteps=$homeSteps -join ' / '; Registered=$registered; Active=$active; Narrow=$narrow; Opened=$opened; Zero=$zero; Removed=$removed; Tenth=$tenth; Wide=$wide; Icons=$icons; Uia=$uia; TipRight=$tipRight }
            } finally {
                & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach($item in $items){$script:addons.Add($item)} } $beforeAddons
                $script:ui=$before.Ui; $script:window=$before.Window; $script:views=$before.Views; $script:current=$before.Current; $script:navButtons=$before.Buttons; $script:navGroups=$before.Groups
                Set-WtSetting 'addons.disabled' $beforeDisabled
            }
        }
        Assert-Wt '상태 줄: 등록 순서·UIA·글·툴팁·실패한 탭과 잘못된 항목 격리' $statusChecks.Registered
        Assert-Wt '상태 줄: 높이 24·전체 폭·좁으면 왼쪽부터 줄임·누르면 등록 탭에 인자 전달' ($statusChecks.Narrow -and $statusChecks.Opened)
        Assert-Wt '메뉴 배지: 진행 점·강조색·0이면 이름만·탭을 끄면 항목과 빈 묶음 구분선 제거' ($statusChecks.Active -and $statusChecks.Zero -and $statusChecks.Removed)
        Assert-Wt '메뉴 툴팁: 이름 · 상태 (Ctrl+번호), 열 번째부터는 번호 없음' $statusChecks.Tenth
        Assert-Wt '상태 줄 홈 숨김: IsHome 탭에서만 HideOnHome 항목이 빠지고 나머지 · 알람 꺼짐은 남으며, 다른 탭으로 가면 바로 돌아온다(탭 이름과 상관없음)' (
            $statusChecks.HomeSteps -ceq 'status-main=next,keep,due,core-pause / status-house=keep,due,core-pause / home=next,keep,due,core-pause / status-house=keep,due,core-pause / status-main=next,keep,due,core-pause') $statusChecks.HomeSteps
        Assert-Wt '상태 줄 폭: 넓으면 왼쪽 글자의 실제 폭이 원래 글자 폭과 같다' $statusChecks.Wide
        Assert-Wt '상태 줄 아이콘: 등록 코드·12·간격 4·왼쪽 48·오른쪽 12' $statusChecks.Icons
        Assert-Wt '상태 줄 UIA: 자동화 제공자 트리에서 StatusBar ID·ControlType 찾기' $statusChecks.Uia
        Assert-Wt '메뉴 툴팁: Right 배치·항목 세로 가운데' $statusChecks.TipRight

        # 도움말: 탭이 등록한 설명 · 카드를 모은다. 카드 하나가 실패해도 도움말은 연다
        Register-WtAddon -Id 'test-help' -Title '도움' -Order 50 -NewView { } -Help '가짜 탭 설명' -HelpCard { New-WtText '가짜 카드' 'T.Body' } -Shortcuts (, @('F7', '가짜 주제 키', '가짜 주제'))
        Register-WtAddon -Id 'test-broken' -Title '고장' -Order 60 -NewView { } -HelpCard { throw '일부러 낸 오류' }
        $testHelp = New-WtHelpPage
        $keyTexts = @(& (Get-Module Pages) { $button = $script:keyUi.Tabs.Buttons['test-help']; $button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, $button)); $script:keyUi.Body } | ForEach-Object { Get-WtTestTexts $_ })
        Select-WtPageTab $testHelp '탭 안내'
        $texts = @(Get-WtTestTexts $testHelp)
        Assert-Wt 'WPF 도움말: 탭 설명 · 카드, 단축키는 고른 탭의 것만 주제별로 싣는다' ($texts -contains '가짜 탭 설명' -and $texts -contains '가짜 카드' -and
            ($keyTexts -join ',') -ceq '가짜 주제,F7,가짜 주제 키') "$($keyTexts -join ',') / $($texts -join ' / ')"
        Assert-Wt 'WPF 도움말: 실패한 탭 카드는 알리고 나머지는 연다' (@($texts | Where-Object { $_ -like '고장 도움말을 만들지 못했습니다*' }).Count -eq 1)

        $shell = Get-Module Shell
        $help1 = & $shell { Get-WtPageView '_help' }
        $help2 = & $shell { Get-WtPageView '_help' }
        Assert-Wt 'WPF 도움말: 같은 조건이면 화면 재사용' ([object]::ReferenceEquals($help1.View, $help2.View))
        Register-WtAddon -Id 'test-help' -Title '도움' -Order 50 -NewView { } -Help '바뀐 가짜 설명'
        $help3 = & $shell { Get-WtPageView '_help' }
        Select-WtPageTab $help3.View '탭 안내'
        Assert-Wt 'WPF 도움말: 같은 ID 재등록도 새 설명 반영' (-not [object]::ReferenceEquals($help2.View, $help3.View) -and (Get-WtTestTexts $help3.View) -contains '바뀐 가짜 설명')
        Set-WtSetting 'addons.disabled' @('test-help')
        $hiddenHelp = & $shell { Get-WtPageView '_help' }
        Select-WtPageTab $hiddenHelp.View '탭 안내'
        Assert-Wt 'WPF 도움말: 숨긴 탭 설명은 재진입 때 빠진다' ((Get-WtTestTexts $hiddenHelp.View) -notcontains '바뀐 가짜 설명')
        Set-WtSetting 'addons.disabled' @()
        $font = Get-WtSetting 'ui.fontScale'; Set-WtSetting 'ui.fontScale' 'l'
        $largeHelp = & $shell { Get-WtPageView '_help' }
        Assert-Wt 'WPF 도움말: 글자 크기 변경 시 다시 만든다' (-not [object]::ReferenceEquals($hiddenHelp.View, $largeHelp.View))
        Set-WtSetting 'ui.fontScale' $font
        $settings1 = & $shell { Get-WtPageView '_settings' }
        $settings2 = & $shell { Get-WtPageView '_settings' }
        Assert-Wt 'WPF 설정: 같은 조건이면 화면 재사용' ([object]::ReferenceEquals($settings1.View, $settings2.View))
        $accentBefore = Get-WtSetting 'theme.color'
        Set-WtSetting 'theme.color' $(if ($accentBefore -eq 'green') { 'sky' } else { 'green' })
        $settingsAccent = & $shell { Get-WtPageView '_settings' }
        Assert-Wt 'WPF 설정: 외부에서 바꾼 색도 재진입 때 선택 상태에 반영한다' (-not [object]::ReferenceEquals($settings2.View,$settingsAccent.View))
        Set-WtSetting 'theme.color' $accentBefore
        $close = Get-WtSetting 'window.closeToTray'; Set-WtSetting 'window.closeToTray' (-not $close)
        $settings3 = & $shell { Get-WtPageView '_settings' }
        Assert-Wt 'WPF 설정: 바뀐 설정은 재진입 때 다시 읽는다' (-not [object]::ReferenceEquals($settings2.View, $settings3.View))
        Set-WtSetting 'window.closeToTray' $close

        # 창은 표시하지 않는다. 보이기 통로의 호출과 실제 창의 수명·Owner·내용을 각각 검사한다.
        $utilityChecks = & (Get-Module Shell) {
            $before = @{ Window=$script:window; Ui=$script:ui; Current=$script:current; Utilities=$script:utilityWindows; Views=$script:views; Host=${function:Show-WtUtilityHost} }
            $beforeAddons = & (Get-Module Addons) { ,$script:addons.ToArray() }
            try {
                $probe = [pscustomobject]@{ IsVisible=$false; WindowState='Minimized'; Shows=0; Activations=0 }
                $probe | Add-Member ScriptMethod Show { $this.IsVisible=$true; $this.Shows++ }
                $probe | Add-Member ScriptMethod Activate { $this.Activations++; $true }
                Show-WtUtilityHost $probe; Show-WtUtilityHost $probe
                $forward=$probe.Shows -eq 1 -and $probe.Activations -eq 2 -and $probe.WindowState -ceq 'Normal'
                $script:utilityShows=[System.Collections.Generic.List[object]]::new()
                function script:Show-WtUtilityHost { param($Window) $script:utilityShows.Add($Window) }
                $script:utilityWindows=@{}; $script:views=@{}
                $script:window=ConvertFrom-WtXaml $script:shellXaml
                $script:window.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
                $script:window.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
                [void][Windows.Interop.WindowInteropHelper]::new($script:window).EnsureHandle()
                $script:ui=Get-WtNamedElements $script:window $script:shellXaml
                $mainContent=New-WtText '가짜 작업 화면'; $script:ui.PageHost.Content=$mainContent; $script:current='utility-main'
                Initialize-WtShellButtons
                $script:ui.HelpButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                $helpWindow=$script:utilityWindows['_help'].Window
                $script:ui.SettingsButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                $settingsWindow=$script:utilityWindows['_settings'].Window
                $script:ui.SettingsButton.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                Select-WtPage '_settings' -Tab '업무시간'
                $requested=$script:utilityWindows['_settings'].Body.Child.Tag.Tabs.SelectedItem.Header -ceq '업무시간'
                Open-WtPage '_settings' -Args @{Tab='데이터'}
                $single=$script:utilityWindows.Count -eq 2 -and [object]::ReferenceEquals($settingsWindow,$script:utilityWindows['_settings'].Window) -and
                    $script:utilityShows.Count -eq 5 -and $requested -and $script:utilityWindows['_settings'].Body.Child.Tag.Tabs.SelectedItem.Header -ceq '데이터'
                $helpKey=[pscustomobject]@{Key='F1';Handled=$false}; $settingsKey=[pscustomobject]@{Key='OemComma';Handled=$false}
                Invoke-WtUtilityKey $settingsWindow $helpKey ([Windows.Input.ModifierKeys]::None)
                Invoke-WtUtilityKey $helpWindow $settingsKey ([Windows.Input.ModifierKeys]::Control)
                $single=$single -and $helpKey.Handled -and $settingsKey.Handled -and $script:utilityWindows.Count -eq 2 -and $script:utilityShows.Count -eq 7
                $shape=$settingsWindow.Width -eq 960 -and $settingsWindow.Height -eq 680 -and $settingsWindow.MinWidth -eq 720 -and $settingsWindow.MinHeight -eq 480 -and
                    $settingsWindow.Title -ceq 'WorkTool · 설정' -and $helpWindow.Title -ceq 'WorkTool · 도움말' -and
                    $settingsWindow.FindName('TitleText').Text -ceq $settingsWindow.Title -and $null -ne $settingsWindow.FindName('MinButton') -and
                    $null -eq $settingsWindow.FindName('HelpButton') -and $null -eq $settingsWindow.FindName('StatusBar') -and
                    [object]::ReferenceEquals($settingsWindow.Owner,$script:window) -and $settingsWindow.WindowStartupLocation -eq 'CenterOwner'
                $unchanged=$script:current -ceq 'utility-main' -and [object]::ReferenceEquals($script:ui.PageHost.Content,$mainContent)
                $spacing=$true; $places=''
                foreach($childWindow in @($settingsWindow,$helpWindow)) {
                    $frameRoot=$childWindow.FindName('Frame')
                    $frameRoot.Measure([Windows.Size]::new(960,680)); $frameRoot.Arrange([Windows.Rect]::new(0,0,960,680)); $frameRoot.UpdateLayout()
                    $outline=$childWindow.FindName('WindowBorder'); $body=$childWindow.FindName('Body')
                    $page=$body.Child; $tabs=$page.Tag.Tabs; $view=$tabs.SelectedItem.Content
                    $heading=$view.Children[0]; $heading=$heading.Children[$heading.Children.Count-1]
                    $titlePosition=$heading.TranslatePoint([Windows.Point]::new(0,0),$frameRoot)
                    $navPosition=$tabs.Items[0].TranslatePoint([Windows.Point]::new(0,0),$frameRoot)
                    $cardPosition=$view.Tag.Content.TranslatePoint([Windows.Point]::new(0,0),$frameRoot)
                    $places+="$($childWindow.Title) 갈래 $($navPosition.X),$($navPosition.Y) 제목 $($titlePosition.X),$($titlePosition.Y) 내용 $($cardPosition.X) "
                    $spacing=$spacing -and $outline.BorderThickness -eq [Windows.Thickness]::new(1) -and
                        $outline.BorderBrush.Color -eq $childWindow.FindResource('B.Border.Default').Color -and -not $outline.IsHitTestVisible -and
                        $body.Margin -eq [Windows.Thickness]::new(8,0,8,8) -and $navPosition.X -eq 8 -and $cardPosition.X -eq 200 -and $titlePosition.X -eq 208 -and $titlePosition.Y -gt 32
                }
                $settingsWindow.Left=80; $settingsWindow.Top=60; $settingsWindow.Width=1000; $settingsWindow.Height=700
                # 실제 펼침 창을 띄우지 않고, 펼침 닫기의 반환값을 창 키 처리기에 전달한다.
                $script:utilityTransient=$true
                function script:Close-WtOpenTransient { param($Root) if($script:utilityTransient){$script:utilityTransient=$false;return $true}; $false }
                $escape=[pscustomobject]@{Key='Escape';Handled=$false}
                Invoke-WtUtilityKey $settingsWindow $escape
                $transient=$escape.Handled -and -not $script:utilityTransient -and $script:utilityWindows.ContainsKey('_settings')
                Invoke-WtUtilityKey $settingsWindow ([pscustomobject]@{Key='Escape';Handled=$false})
                $escapeClosed=-not $script:utilityWindows.ContainsKey('_settings') -and $script:utilityWindows.ContainsKey('_help')
                Select-WtPage '_settings'
                $restored=$script:utilityWindows['_settings'].Window
                $bounds=$restored.Left -eq 80 -and $restored.Top -eq 60 -and $restored.Width -eq 1000 -and $restored.Height -eq 700 -and $restored.WindowStartupLocation -eq 'Manual'
                $helpWindow.FindName('CloseButton').RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
                $onlyOwn=-not $script:utilityWindows.ContainsKey('_help') -and $script:utilityWindows.ContainsKey('_settings') -and $script:current -ceq 'utility-main'
                $closed=Close-WtUtilityWindows
                & (Get-Module Addons) { $script:addons.Clear() }
                function script:Test-WtWorkSetupRequired { $false }
                $initial=Initialize-WtMainPage
                $empty=$initial -ceq '_settings' -and $script:ui.PageHost.Content.Text -ceq '켜진 탭이 없습니다.' -and $script:utilityWindows.ContainsKey('_settings')
                [void](Close-WtUtilityWindows)
                Select-WtPage '_help'
                $script:window.Close()
                $ownerClosed=$script:utilityWindows.Count -eq 0
                @{ Single=$single; Forward=$forward; Shape=$shape; Unchanged=$unchanged; Transient=$transient; Escape=$escapeClosed; Bounds=$bounds; OnlyOwn=$onlyOwn; Tray=$closed; Owner=$ownerClosed; Empty=$empty; Spacing=$spacing; Places=$places }
            } finally {
                [void](Close-WtUtilityWindows)
                & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach($item in $items){$script:addons.Add($item)} } $beforeAddons
                $script:window=$before.Window; $script:ui=$before.Ui; $script:current=$before.Current; $script:utilityWindows=$before.Utilities; $script:views=$before.Views
                Set-Item Function:script:Show-WtUtilityHost $before.Host
                Remove-Item Function:script:Close-WtOpenTransient -ErrorAction SilentlyContinue
                Remove-Item Function:script:Test-WtWorkSetupRequired -ErrorAction SilentlyContinue
            }
        }
        Assert-Wt '보조 창: 타이틀바 단추·각각 하나·다시 앞으로·요청한 하위 탭·메인 내용 유지·켜진 탭 없는 첫 화면' ($utilityChecks.Single -and $utilityChecks.Forward -and $utilityChecks.Unchanged -and $utilityChecks.Empty)
        Assert-Wt '보조 창: 디자인 크기·제목·Owner·Esc 펼침 먼저·Esc 닫기·크기와 위치 복원' ($utilityChecks.Shape -and $utilityChecks.Transient -and $utilityChecks.Escape -and $utilityChecks.Bounds)
        Assert-Wt '보조 창: X는 해당 창만·트레이 숨김 시 정리·메인 창 닫기와 함께 정리' ($utilityChecks.OnlyOwn -and $utilityChecks.Tray -and $utilityChecks.Owner)
        Assert-Wt '보조 창 여백: 바깥 선 1·내용 8/0/8/8·갈래 x8·카드 x200·제목 x208' $utilityChecks.Spacing $utilityChecks.Places

        # 미리 만들기: WarmUp을 준 탭만 만든다. Full은 새로 고침까지, View는 화면만. 설정 · 도움말도 만들고, 이미 연 화면은 건너뛴다
        $global:warmCalls = @{ FullNew = 0; FullRefresh = 0; ViewNew = 0; ViewRefresh = 0; NoneNew = 0 }
        Register-WtAddon -Id 'test-warm-full' -Title '미리1' -Order 70 -WarmUp Full -NewView { $global:warmCalls.FullNew++; New-WtText '미리 만든 화면' } -Refresh { param($v) $global:warmCalls.FullRefresh++ }
        Register-WtAddon -Id 'test-warm-view' -Title '미리2' -Order 71 -WarmUp View -NewView { $global:warmCalls.ViewNew++; New-WtText '틀만' } -Refresh { param($v) $global:warmCalls.ViewRefresh++ }
        Register-WtAddon -Id 'test-warm-none' -Title '미리3' -Order 72 -NewView { $global:warmCalls.NoneNew++; New-WtText '안 함' }
        $warmOff = & (Get-Module Shell) {
            $script:warmEnabled = $false; $script:warmStarted = $false; $script:warmQueue = $null
            Start-WtWarmUp
            -not $script:warmStarted -and $null -eq $script:warmQueue
        }
        Assert-Wt '미리 만들기: 기본 실행은 예약하지 않는다' $warmOff
        $warm = & (Get-Module Shell) {
            $script:ui = @{ WarmHost = [System.Windows.Controls.ContentControl]::new() }
            $script:ui.WarmHost.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $script:ui.WarmHost.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
            $script:views = @{}; $script:current = 'test-a'
            $script:warmEnabled = $true; $script:warmStarted = $false; $script:exiting = $false
            $run = { Start-WtWarmUp; $script:warmTimer.Stop(); $n = 0; while ((Invoke-WtWarmUpStep) -and $n -lt 30) { $n++ } }
            & $run
            $first = @{ Views = @($script:views.Keys | Sort-Object); HostEmpty = $null -eq $script:ui.WarmHost.Content }
            $queue = $script:warmQueue
            & $run
            $first.Once = [object]::ReferenceEquals($queue, $script:warmQueue)
            $first
        }
        Assert-Wt '미리 만들기: WarmUp을 준 탭만 만들고(Full은 새로 고침까지), 설정 · 도움말도 만든다' (
            ($warm.Views -join ',') -eq '_help,_settings,test-warm-full,test-warm-view' -and $warm.HostEmpty -and
            $global:warmCalls.FullNew -eq 1 -and $global:warmCalls.FullRefresh -eq 1 -and $global:warmCalls.ViewNew -eq 1 -and $global:warmCalls.ViewRefresh -eq 0 -and $global:warmCalls.NoneNew -eq 0) (
            "($($warm.Views -join ',') · $(($global:warmCalls.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ' '))")
        Assert-Wt '미리 만들기: 같은 세션에서 다시 예약하지 않는다' $warm.Once
        $warmGates = & (Get-Module Shell) {
            $oldWindow = $script:window
            $oldSelecting = $script:selecting
            try {
                $script:selecting = $false
                $script:window = [pscustomobject]@{ IsVisible = $true; IsEnabled = $true; IsActive = $false; WindowState = [System.Windows.WindowState]::Normal }
                $idle = Test-WtCanWarmUp
                $script:window.IsActive = $true; $active = Test-WtCanWarmUp
                $script:window.IsActive = $false; $script:window.IsEnabled = $false; $disabled = Test-WtCanWarmUp
                $script:window.IsEnabled = $true
                [System.Windows.Interop.ComponentDispatcher]::PushModal()
                try { $modal = Test-WtCanWarmUp } finally { [System.Windows.Interop.ComponentDispatcher]::PopModal() }
                $script:window.IsEnabled = $true; $script:window.WindowState = [System.Windows.WindowState]::Minimized; $minimized = Test-WtCanWarmUp
                $script:window.WindowState = [System.Windows.WindowState]::Normal; $script:window.IsVisible = $false; $hidden = Test-WtCanWarmUp
                $script:window.IsVisible = $true; $script:exiting = $true; $exiting = Test-WtCanWarmUp
                $idle -and -not $active -and -not $disabled -and -not $modal -and -not $minimized -and -not $hidden -and -not $exiting
            } finally {
                $script:window = $oldWindow; $script:selecting = $oldSelecting
                $script:exiting = $false; $script:warmEnabled = $false
            }
        }
        Assert-Wt '미리 만들기: 활성·모달·최소화·숨김·종료 상태에서는 대기한다' $warmGates
        Register-WtAddon -Id 'test-warm-failure' -Title '미리 실패' -WarmUp Full -NewView { New-WtText '실패할 화면' } -Refresh { throw '가짜 갱신 실패' }
        $warmFailure = & (Get-Module Shell) {
            $script:warmEnabled = $true
            try {
                $script:warmQueue = [System.Collections.Generic.Queue[string]]::new([string[]]@('test-warm-failure'))
                [void](Invoke-WtWarmUpStep)
                -not $script:views.ContainsKey('test-warm-failure') -and $null -eq $script:ui.WarmHost.Content
            } finally { $script:warmEnabled = $false; $script:warmQueue = $null }
        }
        Assert-Wt '미리 만들기: 갱신 실패 화면은 캐시에 남기지 않는다' $warmFailure
        $opaqueSetting = Get-WtSetting 'ui.opacity'
        $opaqueSession = & (Get-Module Shell) {
            $oldWindow = $script:window
            $oldForceOpaque = $script:forceOpaque
            try {
                $script:window = [System.Windows.Window]::new()
                $script:forceOpaque = $true
                Set-WtOpacity 65
                $script:window.Opacity -eq 1.0
            } finally { $script:window = $oldWindow; $script:forceOpaque = $oldForceOpaque }
        }
        Assert-Wt '불투명 진단: 세션 투명도만 고정하고 저장 설정은 유지한다' ($opaqueSession -and (Get-WtSetting 'ui.opacity') -eq $opaqueSetting)

        # 공통 모양: 스크롤 막대는 화살표 없이 손잡이만 두고, 가로 · 세로 막대가 만나는 모서리에 회색 칸이 없다. 막대를 누르면 한 화면씩 움직인다
        $box = [System.Windows.Controls.Border]::new()
        $box.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $box.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $sv = [System.Windows.Controls.ScrollViewer]::new(); $sv.HorizontalScrollBarVisibility = 'Auto'
        $lines = New-WtStack Vertical; $lines.Width = 400
        foreach ($i in 1..30) { [void](Add-WtChild $lines (New-WtText "줄 $i")) }
        $sv.Content = $lines; $box.Child = $sv
        $box.Measure([System.Windows.Size]::new(200, 100)); $box.Arrange([System.Windows.Rect]::new(0, 0, 200, 100)); $box.UpdateLayout()
        $parts = [System.Collections.Generic.List[object]]::new()
        $walk = { param($n) $parts.Add($n); for ($i = 0; $i -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($n); $i++) { & $walk ([System.Windows.Media.VisualTreeHelper]::GetChild($n, $i)) } }
        & $walk $box
        $bars = @($parts | Where-Object { $_ -is [System.Windows.Controls.Primitives.ScrollBar] })
        $pages = @($parts | Where-Object { $_ -is [System.Windows.Controls.Primitives.RepeatButton] } | ForEach-Object { $_.Command.Name })
        $pageDown = @($parts | Where-Object { $_ -is [System.Windows.Controls.Primitives.RepeatButton] -and $_.Command.Name -eq 'PageDown' })[0]
        $pageDown.Command.Execute($null, $pageDown); $box.UpdateLayout()
        Assert-Wt 'WPF 공통 모양: 스크롤 막대는 화살표 · 모서리 칸 없이 그리고, 막대를 누르면 한 화면씩 움직인다' (
            $bars.Count -eq 2 -and $bars[0].ActualWidth -eq 12 -and $bars[1].ActualHeight -eq 12 -and ($pages -join ',') -eq 'PageUp,PageDown,PageLeft,PageRight' -and
            -not @($parts | Where-Object { $_ -is [System.Windows.Shapes.Rectangle] }).Count -and $sv.VerticalOffset -gt 0) "(막대 $($bars.Count) · 버튼 $($pages -join ',') · 위치 $($sv.VerticalOffset))"

        # 손잡이는 평소 4, 막대에 올리거나 끄는 동안 8. 잡는 자리는 늘 막대 폭 12다. 올림 · 끌기는 만들 수 없어 템플릿의 조건과 값으로 본다
        $thumbs = @($parts | Where-Object { $_ -is [System.Windows.Controls.Primitives.Thumb] })
        $marks = @($thumbs | ForEach-Object { $_.Template.FindName('Bd', $_) })
        $thumbWrong = @(for ($i = 0; $i -lt $thumbs.Count; $i++) {
                $side = @('Width', 'Height')[$i]
                $grow = @($thumbs[$i].Template.Triggers | ForEach-Object { @($_.Setters | Where-Object { $_.Property.Name -ceq $side -and $_.Value -eq 8 }).Count })
                if (($grow -join ',') -cne '1,1' -or $marks[$i]."Actual$side" -ne 4 -or $thumbs[$i]."Actual$side" -ne 12 -or
                    $thumbs[$i].Template.Triggers[0] -isnot [System.Windows.DataTrigger] -or $thumbs[$i].Template.Triggers[1].Property.Name -cne 'IsDragging') { "$side $($grow -join ',') $($marks[$i].ActualWidth)x$($marks[$i].ActualHeight)" }
            })
        $markRight = $marks[0].TranslatePoint([System.Windows.Point]::new($marks[0].ActualWidth, 0), $bars[0]).X
        $markBottom = $marks[1].TranslatePoint([System.Windows.Point]::new(0, $marks[1].ActualHeight), $bars[1]).Y
        $thumbDim = @((Get-WtPalette).Keys | Where-Object { $tc = Get-WtThemeColors -Name $_; (Get-WtContrast $tc['Border.Control'] $tc['Bg.Surface']) -lt 3 -or (Get-WtContrast $tc['Border.Control'] $tc['Bg.Canvas']) -lt 3 })
        Assert-Wt 'WPF 공통 모양: 스크롤 손잡이는 평소 굵기 4(끝에서 2 띄움 · 대비 3:1 이상), 올리거나 끌면 8, 잡는 자리는 12' (
            $thumbs.Count -eq 2 -and -not $thumbWrong.Count -and $markRight -eq 10 -and $markBottom -eq 10 -and -not $thumbDim.Count) "($($thumbWrong -join ' · ') · 오른쪽 $markRight · 아래 $markBottom · 대비 $($thumbDim -join ','))"

        # 공통 메뉴(New-WtHomePinContextMenu)에 구분선을 넣어도 열린다. 예전에는 항목 모양(ItemContainerStyle)을 구분선에도 씌우려다
        # 「MenuItem 모양을 Separator에 쓸 수 없음」 오류가 났다(2026-11-07, 일정 폼 관련 메모 줄 우클릭). 열 때와 같이 그리기만 해도 재현된다
        $menu = New-WtHomePinContextMenu
        $menu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $menu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $menuItem = [System.Windows.Controls.MenuItem]::new(); $menuItem.Header = '새 창으로 보기'; [void]$menu.Items.Add($menuItem)
        $menuSeparator = [System.Windows.Controls.Separator]::new(); [void]$menu.Items.Add($menuSeparator)
        $menuLast = [System.Windows.Controls.MenuItem]::new(); $menuLast.Header = '연결 빼기'; [void]$menu.Items.Add($menuLast)
        $menuError = ''
        try { [void]$menu.ApplyTemplate(); $menu.Measure([System.Windows.Size]::new(300, 300)); $menu.Arrange([System.Windows.Rect]::new(0, 0, 300, 300)); $menu.UpdateLayout() }
        catch { $menuError = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message } }
        Assert-Wt '공통 메뉴: 구분선이 있어도 그려지고, 항목은 높이 32 · 구분선은 선 1 · 위아래 4 · 좌우 8' (
            -not $menuError -and $menuItem.ActualHeight -eq 32 -and $menuLast.ActualHeight -eq 32 -and $menuSeparator.ActualHeight -eq 1 -and
            $menuSeparator.Margin -eq [System.Windows.Thickness]::new(8, 4, 8, 4)) "(오류 $menuError · 항목 $($menuItem.ActualHeight) · 구분선 $($menuSeparator.ActualHeight) $($menuSeparator.Margin))"
    } else {
        Write-Host 'SKIP WPF로 그리기 (Windows STA에서만)'
    }

    # ---- 탭 모아 보기: 앱처럼 모든 탭을 함께 불러온다 ----
    Import-WtTestCore
    Set-WtAppRoot $test.App
    Initialize-WtSettings
    $addonFiles = @(Get-ChildItem (Join-Path $root 'addons') -Filter '*.psm1' -Recurse | Sort-Object FullName)
    $addonModules = @(foreach ($f in $addonFiles) { Import-Module $f.FullName -Force -DisableNameChecking -PassThru })
    $ids = @(Get-WtAddon -All | ForEach-Object Id)
    # 탭 폴더(addons 바로 아래) 하나에 파일이 여럿일 수 있다(예: memo의 Memo.psm1 · MemoEditor.psm1 · MemoText.psm1). 등록은 폴더마다 하나
    $addonsRoot = Join-Path $root 'addons'
    $addonDirs = @($addonFiles | ForEach-Object { [System.IO.Path]::GetRelativePath($addonsRoot, $_.DirectoryName) } | Sort-Object -Unique)
    $tabDirs = @($addonDirs | ForEach-Object { @($_ -split '[\\/]')[0] } | Sort-Object -Unique)
    Assert-Wt '탭 모아 보기: 탭 폴더마다 ID 하나씩 등록한다 (겹치는 ID 없음)' ($ids.Count -eq $tabDirs.Count) "(탭 폴더 $($tabDirs.Count)개 · 등록 $($ids -join ', '))"
    # 탭 안 모듈(탭 폴더의 하위 폴더): 폴더 이름과 같은 화면 파일(<폴더>\<폴더>.psm1)이 있으면 그 폴더에서 정확히 하나, 자료만 있는 폴더는 0개를 등록한다.
    # 폴더마다 등록하는 글을 구문으로 세고, 실제로 등록된 수 · 붙은 탭과도 맞춰 본다
    $partList = @(Get-WtPart -All)
    $partDirs = @($addonDirs | Where-Object { $_ -match '[\\/]' })
    $partCount = 0
    $partProblems = @(foreach ($dir in $partDirs) {
            $files = @($addonFiles | Where-Object { [System.IO.Path]::GetRelativePath($addonsRoot, $_.DirectoryName) -ceq $dir })
            $calls = 0
            foreach ($f in $files) {
                $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
                $calls += @($ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -eq 'Register-WtPart' }, $true)).Count
            }
            $partCount += $calls
            $want = if (@($files | Where-Object { $_.BaseName -eq (Split-Path $dir -Leaf) }).Count) { 1 } else { 0 }
            if ($calls -ne $want) { "$dir 등록 $calls (맞는 수 $want)" }
        })
    if ($partList.Count -ne $partCount) { $partProblems += "등록하는 글 $partCount · 실제 등록 $($partList.Count) ($(@($partList | ForEach-Object { "$($_.Parent)/$($_.Id)" }) -join ', '))" }
    $partProblems += @($partList | Where-Object { $_.Parent -notin $ids } | ForEach-Object { "$($_.Parent)/$($_.Id) 붙을 탭 없음" })
    Assert-Wt '탭 모아 보기: 화면이 있는 모듈 폴더는 하나씩, 자료만 있는 폴더는 0개를 있는 탭에 등록한다' (-not $partProblems.Count) ($partProblems -join ' · ')
    # 원본으로 띄우면 모듈 이름이 파일 이름이라, 다른 폴더라도 파일 이름이 같으면 뒤에 부른 것이 앞 것을 밀어낸다
    $sameNames = @(@(Get-ChildItem (Join-Path $root 'core') -Filter '*.psm1') + $addonFiles | Group-Object BaseName | Where-Object Count -gt 1 | ForEach-Object { "$($_.Name): $(@($_.Group | ForEach-Object { [System.IO.Path]::GetRelativePath($root, $_.FullName) }) -join ', ')" })
    Assert-Wt '탭 모아 보기: 모듈 파일(.psm1) 이름이 겹치지 않는다' (-not $sameNames.Count) ($sameNames -join ' · ')
    $owners = @{}
    $dupes = foreach ($m in @(Get-Module | Where-Object { $_.Path -and $_.Path.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) })) {
        foreach ($fn in $m.ExportedFunctions.Keys) {
            if ($owners.ContainsKey($fn)) { "$fn ($($owners[$fn]) · $($m.Name))" } else { $owners[$fn] = $m.Name }
        }
    }
    Assert-Wt '탭 모아 보기: 모듈끼리 내보낸 함수 이름이 겹치지 않는다' (-not $dupes) ($dupes -join ', ')
    # 화면 밖 작업(실행 공간 · 스레드 · .NET 작업)은 core\Work.psm1만 만든다. 끝낼 때 끝나지 않은 작업을 기다리지 않고 버리는 규칙을
    # 한 곳에서 지키려는 것이다. 실행 공간의 Stop · Close · Dispose는 응답 없는 작업이 끝나기를 기다려 앱을 멈추거나 프로세스를 남긴다
    $engine = @(Get-ChildItem $root -Filter '*.psm1' -Recurse | Where-Object {
            $_.Name -ne 'Work.psm1' -and (Get-Content -LiteralPath $_.FullName -Raw) -match 'RunspaceFactory|\[powershell\]::Create|\.BeginInvoke\(\)|CloseAsync|BeginStop|ThreadOptions|Thread\]::new|Task\[[^\]]+\]\]::Run|Tasks\.Task\]::Run'
        } | ForEach-Object Name)
    Assert-Wt '탭 모아 보기: 실행 공간 · 스레드는 core\Work.psm1만 만든다 (탭은 Start-WtWork · Invoke-WtWork)' (-not $engine.Count) ($engine -join ', ')
    # 파일 · 폴더를 원래 프로그램 · 탐색기로 여는 것은 확인까지 화면 밖에서 하는 Open-WtPath로만 한다 (응답 없는 공유 경로에서 화면이 멈추지 않게)
    $shellOpen = @(Get-ChildItem $root -Filter '*.psm1' -Recurse | Where-Object { $_.Name -ne 'Work.psm1' -and (Get-Content -LiteralPath $_.FullName -Raw) -match '(?i)Invoke-Item|explorer\.exe' } | ForEach-Object Name)
    Assert-Wt '탭 모아 보기: 파일 · 폴더 열기는 Open-WtPath로만 한다 (Invoke-Item · explorer.exe 직접 호출 없음)' (-not $shellOpen.Count) ($shellOpen -join ', ')
    # 진입 스크립트는 앱이 끝난 뒤 Exit-WtOwnProcess로 앱 전용 프로세스를 끝낸다 (버린 작업이 프로세스를 붙잡지 않게)
    $entryText = [System.IO.File]::ReadAllText((Join-Path $root 'Start-WorkTool.ps1'))
    Assert-Wt '진입 스크립트: 앱을 끝낸 뒤 Exit-WtOwnProcess로 프로세스를 끝낸다' (
        $entryText -match '(?m)^if \(Get-Command Exit-WtOwnProcess[^\r\n]*\{ Exit-WtOwnProcess -ScriptPath \$PSCommandPath \}' -and $entryText.LastIndexOf('Exit-WtOwnProcess') -gt $entryText.LastIndexOf('Start-WtApp'))
    # 글을 코드로 바꿔 실행하는 동작은 앱 코드에도 쓰지 않는다. 주석 · 도움말 글은 빼고 구문으로 찾는다
    $dynamic = @(foreach ($f in Get-ChildItem $root -Recurse -Include '*.psm1', '*.ps1' | Where-Object { $_.Name -notlike 'Test-*' -and $_.FullName -notlike '*\tests\*' }) {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$null)
            $hits = $ast.FindAll({
                    param($n)
                    ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Expression -is [System.Management.Automation.Language.TypeExpressionAst] -and
                        $n.Expression.TypeName.Name -match '(?i)^(System\.Management\.Automation\.)?scriptblock$' -and $n.Member.Value -eq 'Create') -or
                    ($n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in 'Invoke-Expression', 'iex')
                }, $true)
            if (@($hits).Count) { $f.Name }
        })
    Assert-Wt '탭 모아 보기: 글을 코드로 바꿔 실행하지 않는다 ([scriptblock]::Create · Invoke-Expression)' (-not $dynamic.Count) ($dynamic -join ', ')
    if ($wpf) {
        $testHelp = New-WtHelpPage
        Select-WtPageTab $testHelp '탭 안내'
        $texts = @(Get-WtTestTexts $testHelp)
        $missing = @(foreach ($a in @(Get-WtAddon)) { foreach ($line in @(Get-WtAddonHelp $a)) { if ($texts -notcontains $line) { "$($a.Id): $line" } } })
        $broken = @($texts | Where-Object { $_ -like '* 도움말을 만들지 못했습니다*' })
        Assert-Wt '탭 모아 보기: 도움말이 모든 탭의 설명을 싣고, 탭 카드도 오류 없이 만든다' (-not $missing.Count -and -not $broken.Count) (($missing + $broken) -join '; ')
    }
    $addonModules | Remove-Module -Force
} finally {
    Remove-WtTestData $test
}

if ($script:failed) { Write-Host "실패 $script:failed 건" -ForegroundColor Red; exit 1 }
# 탭 폴더의 검사를 모두 찾아서 돌린다. 하나라도 틀리면 그 자리에서 멈춘다
foreach ($t in (Get-ChildItem (Join-Path $root 'addons') -Filter 'Test-*.ps1' -Recurse | Sort-Object FullName)) {
    # 전용 창 · 프로세스를 띄우고 끝내는 검사는 그 파일이 표시해 둔다
    if ($NoDesktop -and (Select-String -LiteralPath $t.FullName -Pattern '^# 전체 검사 -NoDesktop 제외' -Quiet)) {
        Write-Host "SKIP $($t.Name) (전용 창 · 프로세스 종료 포함, -NoDesktop)"; continue
    }
    & $t.FullName
}
& (Join-Path $PSScriptRoot 'Test-Reliability.ps1')
& (Join-Path $PSScriptRoot 'Test-Notice.ps1')
& (Join-Path $PSScriptRoot 'Test-Instance.ps1')
& (Join-Path $PSScriptRoot 'Test-Bundle.ps1')
if (-not $NoDesktop) { & (Join-Path $PSScriptRoot 'Test-Launcher.ps1') -NoDesktop:($env:WORKTOOL_TEST_HIDDEN -eq '1') }
else { Write-Host 'SKIP 실행 파일 GUI 검사 (-NoDesktop)' }
if ($NoDesktop) { Write-Host '제외: WPF 화면 · 입력, 전용 창 · 프로세스를 쓰는 탭 검사, 앱 강제 종료 · GUI 실행 파일' }
if ($global:wtTestUnexpectedMessage) { throw $global:wtTestUnexpectedMessage }
Write-Host '모두 통과' -ForegroundColor Green
