# WorkTool 새 버전(WPF) — 코어 묶음 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- core\Work.psm1 ----
New-Module -Name 'WorkTool.Work' -ScriptBlock {
# 화면 밖 작업. 디스크 · 네트워크(공유 폴더)에 닿는 일과 다른 앱에 묻는 일은 화면 스레드에서 하지 않고 이 모듈로 보낸다.
# 탭은 실행 공간 · 스레드를 직접 만들지 않고 이 모듈의 함수만 쓴다 (tests\Test-Core.ps1이 검사).
#
#   Start-WtWork { param($path) ... } -ArgumentList $path -OnDone { param($w) ... }
#       화면 밖에서 PowerShell 코드를 돌린다. 끝나면 화면 스레드에서 -OnDone을 부른다 ($w.Result · $w.Error · $w.TimedOut · $w.Context).
#   Invoke-WtWork { ... } -TimeoutMs 5000         화면 밖에서 돌리고 정한 시간까지만 기다린다 (저장처럼 결과가 바로 필요할 때)
#   Wait-WtWork $w -Milliseconds 80               정한 시간까지만 기다린다. 로컬 경로는 이 안에 끝나서 화면이 깜빡이지 않는다
#   Open-WtPath $path                             파일 · 폴더를 원래 프로그램 · 탐색기로 연다 (있는지 확인과 셸 열기 모두 화면 밖)
#   Start-WtWork -Call (New-WtCall ([System.IO.File]) ReadAllText $path)
#       .NET 메서드 하나만 부를 때는 실행 공간 없이 스레드 풀에서 부른다 (가장 빠르다. 파일 읽기 · 있는지 보기 등)
#
# - PowerShell 코드는 실행 공간 하나에서 새 스레드로 돈다. 정상으로 끝난 실행 공간은 상태(변수)를 지우고 다시 쓴다.
#   끝나지 않았거나 멈춘 작업의 실행 공간은 다시 쓰지 않는다. 작업끼리 변수가 섞이지 않는다.
#   기본은 빈 세션(언어와 .NET만, 명령 없음)이라 빠르다. Get-ChildItem 같은 명령이 필요하면 -Session Default.
#   -Call 작업은 스레드 풀(백그라운드 스레드)에서 돌아서, 끝나지 않아도 프로세스가 끝나는 것을 붙잡지 않는다.
# - 끝나지 않는 작업(응답 없는 공유 폴더의 OS 요청)은 기다리지 않고 버린다. 취소 · 시간 초과 · 앱 종료 모두 같다.
#   실행 공간의 Stop · Close · Dispose는 그 작업이 끝나기를 기다리므로 끝나지 않은 작업에는 부르지 않는다.
#   버린 작업은 끝나는 대로 치운다. 같은 키(-Key)에 시간이 지난 작업이 남아 있으면 Test-WtWorkStuck이 $true다.
# - PowerShell은 프로세스가 끝날 때 열린 실행 공간을 모두 닫으며 그 안의 작업이 끝나기를 기다린다(PowerShell 7.6 LocalRunspace).
#   그래서 앱 전용 프로세스는 마지막에 Exit-WtOwnProcess로 끝낸다. 버린 작업이 남아도 프로세스가 끝난다.
#
# 이벤트 처리기 · -OnDone은 나중에 불리므로, 만든 함수의 지역 변수 대신 $w.Context와 $script: 변수를 쓴다.

$ErrorActionPreference = 'Stop'

$script:jobs = [Collections.Generic.List[object]]::new()   # 끝나지 않은 작업 (버린 것 포함)
$script:timer = $null
$script:nextId = 0
$script:maxJobs = 64       # 끝나지 않은 작업이 이만큼이면 새로 시작하지 않는다 (응답 없는 경로를 계속 눌러도 스레드가 끝없이 늘지 않게)
$script:pollMs = 30        # 끝난 작업을 화면으로 가져오는 간격
$script:sessions = @{}     # 세션 틀. 실행 공간을 만들 때마다 복사해 쓴다
$script:idle = @{}         # 다시 쓸 실행 공간 (세션|아파트 → Stack). 정상으로 끝난 작업의 것만, 상태를 지운 뒤 넣는다
$script:idleMax = 2        # 종류(세션 · 아파트)마다 남겨 둘 수. 기본 명령 세션은 메모리를 더 써서 적게 둔다
$script:taskRun = $null    # Task.Run<T>(Func<T>) 정의. 결과 형식마다 닫은 것을 아래 표에 둔다
$script:taskRunTyped = @{}
$script:callMethods = @{}

# ---- 작업
<#
.NET 메서드 하나를 인수 없는 호출로 묶는다. Start-WtWork -Call · Invoke-WtWork -Call에 넘긴다.
  New-WtCall ([System.IO.File]) ReadAllText $path    정적 메서드와 그 첫 인수 (글자 · 객체처럼 참조 형식인 인수 하나)
  New-WtCall $fileInfo get_Length                    객체의 인수 없는 메서드
#>
function New-WtCall {
    param([Parameter(Mandatory, Position = 0)]$Target, [Parameter(Mandatory, Position = 1)][string]$Method, [Parameter(Position = 2)]$Argument)
    $static = $Target -is [type]
    if ($static) { $type=$Target; $bound=$Argument; $argumentType=$Argument.GetType() }
    else { $type=$Target.GetType(); $bound=$Target; $argumentType=$null }
    $signature=[Tuple[type,string,type]]::new($type,$Method,$argumentType)
    $binding=$script:callMethods[$signature]
    if (!$binding) {
        $argsType=if ($static) { , [type[]]@($argumentType) } else { , [type[]]@() }
        $mi=$type.GetMethod($Method,$argsType)
        if (!$mi) { throw [MissingMethodException]::new("$Method 메서드를 찾지 못했습니다.") }
        $binding=$script:callMethods[$signature]=@{Method=$mi; Type=[Func`1].MakeGenericType($mi.ReturnType)}
    }
    $binding.Method.CreateDelegate($binding.Type,$bound)
}

function Start-WtWorkCall([Delegate]$Call) {
    $type = $Call.Method.ReturnType
    if (-not $script:taskRunTyped.ContainsKey($type)) {
        if (-not $script:taskRun) {
            $script:taskRun = [Threading.Tasks.Task].GetMethods() | Where-Object {
                $_.Name -eq 'Run' -and $_.IsGenericMethodDefinition -and $_.GetParameters().Count -eq 1 -and
                $_.GetParameters()[0].ParameterType.Name -eq 'Func`1' -and $_.GetParameters()[0].ParameterType.GetGenericArguments()[0].IsGenericParameter
            } | Select-Object -First 1
        }
        $method=$script:taskRun.MakeGenericMethod($type)
        $script:taskRunTyped[$type]=$method.CreateDelegate([Func`2].MakeGenericType($Call.GetType(),$method.ReturnType))
    }
    $script:taskRunTyped[$type].Invoke($Call)
}

function Get-WtWorkRunspace([string]$Session, [bool]$Sta) {
    $kind = "$Session|$(if ($Sta) { 'STA' } else { 'MTA' })"
    $stack = $script:idle[$kind]
    while ($stack -and $stack.Count) {
        $rs = $stack.Pop()
        if ($rs.RunspaceStateInfo.State -eq 'Opened' -and $rs.RunspaceAvailability -eq 'Available') { return $rs }
        try { $rs.Dispose() } catch { }
    }
    $rs = [Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace((Get-WtWorkSession $Session))
    $rs.ThreadOptions = 'UseNewThread'
    $rs.ApartmentState = if ($Sta) { 'STA' } else { 'MTA' }
    $rs
}

function Start-WtWorkPipeline($Runspace,$Pipeline,$Cancel) {
    if ($Runspace.RunspaceStateInfo.State -eq 'Opened') {
        $Runspace.SessionStateProxy.SetVariable('WtCancel',$Cancel)
        return $Pipeline.InvokeAsync()
    }
    if (!$script:openWorker) {
        $e=[Linq.Expressions.Expression]
        $rs=$e::Parameter([Management.Automation.Runspaces.Runspace],'runspace')
        $ps=$e::Parameter([powershell],'pipeline')
        $flag=$e::Parameter([hashtable],'cancel')
        $proxy=$e::Property($rs,'SessionStateProxy')
        $run=$e::Block([Linq.Expressions.Expression[]]@(
            $e::Call($rs,$rs.Type.GetMethod('Open',[type[]]@())),
            $e::Call($proxy,$proxy.Type.GetMethod('SetVariable'),$e::Constant('WtCancel'),$flag),
            $e::Call($ps,[powershell].GetMethod('InvokeAsync',[type[]]@()))))
        $start=$e::Lambda([Func`1].MakeGenericType($run.Type),$run,[Linq.Expressions.ParameterExpression[]]@())
        $type=[Func`4].MakeGenericType($rs.Type,$ps.Type,$flag.Type,$start.Type)
        $script:openWorker=$e::Lambda($type,$start,[Linq.Expressions.ParameterExpression[]]@($rs,$ps,$flag)).Compile()
    }
    [Threading.Tasks.Task]::Run[Management.Automation.PSDataCollection[psobject]]($script:openWorker.Invoke($Runspace,$Pipeline,$Cancel))
}

function Save-WtWorkRunspace($Job) {
    $rs = $Job.Runspace
    $kind = "$($Job.Session)|$(if ($Job.Sta) { 'STA' } else { 'MTA' })"
    if (-not $script:idle.ContainsKey($kind)) { $script:idle[$kind] = [Collections.Generic.Stack[object]]::new() }
    $stack = $script:idle[$kind]
    if ($stack.Count -lt $script:idleMax -and $rs.RunspaceStateInfo.State -eq 'Opened') {
        try { $rs.ResetRunspaceState(); $stack.Push($rs); return } catch { }
    }
    try { $rs.Dispose() } catch { }
}

function Get-WtWorkSession([string]$Kind) {
    if (-not $script:sessions.ContainsKey($Kind)) {
        $iss = if ($Kind -eq 'Default') { [Management.Automation.Runspaces.InitialSessionState]::CreateDefault() }
        else {
            $empty = [Management.Automation.Runspaces.InitialSessionState]::Create()
            $empty.LanguageMode = 'FullLanguage'
            $empty
        }
        $script:sessions[$Kind] = $iss
    }
    $script:sessions[$Kind]
}

<#
화면 밖에서 PowerShell 코드를 돌린다. 기다리지 않고 바로 돌아온다. 작업 객체를 돌려준다.
  -Script        { param(...) ... } 또는 같은 글. 마지막 출력이 결과($w.Result). 배열을 결과 하나로 주려면 , @(...)
                 실행 공간 전역에 $WtCancel이 있다. 취소 · 시간 초과면 $WtCancel.Value가 $true (긴 작업은 사이사이 본다)
  -ArgumentList  넘길 값들 (차례대로 param에 들어간다). 배열 하나를 넘기려면 -ArgumentList (, $array)
  -Functions     이 코드가 부르는 함수 (Get-Command 결과). 정의를 코드 앞에 붙인다
  -Session       Empty(기본: 언어 · .NET만, 가장 빠름) | Default(기본 명령 · 모듈)
  -Sta           STA 스레드에서 돌린다 (셸 열기 · 클립보드 · UI Automation 일부)
  -OnDone        { param($w) } 끝나면(성공 · 실패 · 시간 초과) 화면 스레드에서 한 번 부른다. Stop-WtWork로 멈춘 작업은 부르지 않는다
                 $w.State: done · failed · timedout, $w.Result · $w.Error(글) · $w.Exception · $w.TimedOut · $w.Context
  -Context       -OnDone에 그대로 넘길 값
  -Key           같은 대상(예: 같은 공유 폴더)을 묶는 이름. 이 키로 시간이 지난 작업이 남아 있으면 Test-WtWorkStuck이 $true
  -TimeoutMs     이 시간 안에 끝나지 않으면 기다리지 않고 timedout으로 -OnDone을 부른다 (작업은 버린다). 0이면 끝날 때까지
  -WaitMs        시작한 뒤 이 시간까지는 기다린다. 그 안에 끝나면 -OnDone을 부르고 돌아온다
                 -OnDone 안에서 부른 쪽의 상태를 바꾸면, 부른 함수가 끝난 뒤 Wait-WtWork로 기다리는 편이 안전하다
  -Call          -Script 대신 New-WtCall로 묶은 .NET 호출 하나. 실행 공간 없이 스레드 풀에서 부른다 ($WtCancel 없음)
  -Reserved      끝나지 않은 작업 수 한도($script:maxJobs)를 보지 않는다. 수가 정해진 작업만 쓴다:
                 한 번에 하나씩 도는 통로(저장 · 잠금)와 실행 하나에 하나뿐인 정리(남은 자식 끝내기).
                 응답 없는 읽기가 한도를 채워도 저장 · 정리는 막히지 않게
되돌릴 수 없는 일(셸 열기 · 프로세스 만들기)을 하는 코드는 그 직전에 잠금 안에서 취소를 보고 $WtCancel.Committed를 $true로 둔다:
  [System.Threading.Monitor]::Enter($WtCancel.SyncRoot); try { if ($WtCancel.Value) { return }; $WtCancel.Committed = $true } finally { [System.Threading.Monitor]::Exit($WtCancel.SyncRoot) }
  그러면 시간 초과 · 멈춤 때 $w.Committed로 「이미 넘겼는지」를 정확히 안다 (넘기기 전이면 끝내 하지 않는다)
#>
function Start-WtWork {
    param(
        [Parameter(Position = 0)]$Script,
        [object[]]$ArgumentList = @(),
        [Management.Automation.CommandInfo[]]$Functions = @(),
        [ValidateSet('Empty', 'Default')][string]$Session = 'Empty',
        [switch]$Sta,
        [scriptblock]$OnDone,
        $Context = $null,
        [string]$Key = '',
        [int]$TimeoutMs = 0,
        [int]$WaitMs = 0,
        [Delegate]$Call,
        [switch]$Reserved
    )
    if (-not $Script -and -not $Call) { throw [ArgumentException]::new('-Script나 -Call을 주세요.') }
    Clear-WtWorkFinished
    if (-not $Reserved -and $script:jobs.Count -ge $script:maxJobs) {
        throw [InvalidOperationException]::new('응답하지 않는 작업이 많아 새 작업을 시작하지 않습니다. 네트워크 연결을 확인하고 잠시 뒤 다시 시도하세요.')
    }
    $job = New-WtWorkJob $Key
    $job.Context = $Context; $job.OnDone = $OnDone; $job.TimeoutMs = $TimeoutMs; $job.Session = $Session; $job.Sta = [bool]$Sta
    if ($Call) {
        $job.Task = Start-WtWorkCall $Call
        $job.Handle = $job.Task
    } else {
        $text = [Text.StringBuilder]::new()
        [void]$text.Append("`$ErrorActionPreference = 'Stop'`n")
        foreach ($f in $Functions) { [void]$text.Append("function $($f.Name) {`n$($f.Definition)`n}`n") }
        [void]$text.Append("if (`$WtCancel.Value) { return }`n& {`n$(if ($Script -is [scriptblock]) { $Script.ToString() } else { [string]$Script })`n} @args`n")
        $rs = Get-WtWorkRunspace $Session ([bool]$Sta)
        $ps = $null
        try {
            $ps = [powershell]::Create()
            $ps.Runspace = $rs
            [void]$ps.AddScript($text.ToString(), $true)
            foreach ($a in $ArgumentList) { [void]$ps.AddArgument($a) }
            $job.PowerShell = $ps; $job.Runspace = $rs
            $job.Handle = Start-WtWorkPipeline $rs $ps $job.Cancel
        } catch {
            if ($ps) { $ps.Dispose() }
            $rs.Dispose()
            throw
        }
    }
    $script:jobs.Add($job)
    if ($WaitMs -gt 0) { [void](Wait-WtWork $job -Milliseconds $WaitMs) }
    if (-not $job.Finished -and ($OnDone -or $TimeoutMs -gt 0)) { Start-WtWorkTimer }
    $job
}

function Set-WtWorkCancel($Job, [switch]$Timeout) {
    $c = $Job.Cancel
    [Threading.Monitor]::Enter($c.SyncRoot)
    try {
        if ($Timeout -and $c.OpenWatch -and $c.OpenWatch.ElapsedMilliseconds -lt $Job.TimeoutMs) { return $false }
        $c.Value = $true; $Job.Committed = [bool]$c.Committed
        if ($Timeout) { return $true }
    } finally { [Threading.Monitor]::Exit($c.SyncRoot) }
}

function New-WtWorkJob([string]$Key) {
    $script:nextId++
    [pscustomobject]@{
        Id = $script:nextId; Key = $Key; State = 'running'; Result = $null; Output = @(); Error = $null; Exception = $null
        TimedOut = $false; Stuck = $false; Stopped = $false; Finished = $false; Committed = $false; Context = $null; OnDone = $null
        TimeoutMs = 0; Watch = [Diagnostics.Stopwatch]::StartNew(); Cancel = [hashtable]::Synchronized(@{ Value = $false })
        Session = 'Empty'; Sta = $false; PowerShell = $null; Runspace = $null; Task = $null; Handle = $null
    }
}

function Complete-WtWorkJob($Job) {
    if ($Job.Finished) { return }
    $Job.Finished = $true
    [void]$script:jobs.Remove($Job)
    $wasRunning = $Job.State -eq 'running'
    if ($Job.Task) {
        if ($Job.Task.IsFaulted -or $Job.Task.IsCanceled) {
            $Job.Exception = if ($Job.Task.Exception) { $Job.Task.Exception.GetBaseException() } else { [OperationCanceledException]::new() }
            $Job.Error = $Job.Exception.Message
            if ($wasRunning) { $Job.State = 'failed' }
        } else {
            $Job.Result = $Job.Task.Result
            $Job.Output = @(, $Job.Result)
            if ($wasRunning) { $Job.State = 'done' }
        }
        $Job.Task = $null; $Job.Handle = $null
    } else {
        $reuse = $false
        try {
            $out = $Job.Handle.GetAwaiter().GetResult()
            $Job.Output = @($out)
            if ($out.Count) {
                $r = $out[$out.Count - 1]
                if ($null -ne $r -and $r.psobject.BaseObject -isnot [Management.Automation.PSCustomObject]) { $r = $r.psobject.BaseObject }
                $Job.Result = $r
            }
            if ($wasRunning) { $Job.State = 'done' }
            $reuse = $wasRunning
        } catch {
            $Job.Exception = Get-WtWorkException $_.Exception
            $Job.Error = $Job.Exception.Message
            if ($wasRunning) { $Job.State = 'failed' }
            $reuse = $wasRunning
        } finally {
            try { $Job.PowerShell.Dispose() } catch { }
            if ($reuse) { Save-WtWorkRunspace $Job } else { try { $Job.Runspace.Dispose() } catch { } }
            $Job.PowerShell = $null; $Job.Runspace = $null
        }
    }
    if ($wasRunning -and $Job.OnDone) { Invoke-WtWorkDone $Job }
}

function Get-WtWorkException([Exception]$Exception) {
    $e = $Exception.GetBaseException()
    if ($e -is [Management.Automation.IContainsErrorRecord] -and $e.ErrorRecord.Exception -and
        -not [object]::ReferenceEquals($e.ErrorRecord.Exception, $e)) { $e = $e.ErrorRecord.Exception.GetBaseException() }
    $e
}

function Invoke-WtWorkDone($Job) {
    try { [void](& $Job.OnDone $Job) }
    catch {
        try { Show-WtError $_ '화면 밖 작업 결과' } catch { Write-Warning "화면 밖 작업 결과 처리 실패: $($_.Exception.Message)" }
    }
}

function Update-WtWork {
    foreach ($j in @($script:jobs.ToArray())) {
        if ($j.Finished) { continue }
        if ($j.Handle.IsCompleted) { Complete-WtWorkJob $j; continue }
        if ($j.State -eq 'running' -and $j.TimeoutMs -gt 0 -and $j.Watch.ElapsedMilliseconds -ge $j.TimeoutMs) {
            if (-not (Set-WtWorkCancel $j -Timeout)) { continue }
            $j.State = 'timedout'; $j.TimedOut = $true; $j.Stuck = $true
            if ($j.OnDone) { Invoke-WtWorkDone $j }
        }
    }
    if ($script:timer -and -not (Test-WtWorkWatched)) { $script:timer.Stop() }
}

function Test-WtWorkWatched {
    foreach ($j in $script:jobs) { if ($j.State -eq 'running' -and ($j.OnDone -or $j.TimeoutMs -gt 0)) { return $true } }
    $false
}

function Clear-WtWorkFinished {
    foreach ($j in @($script:jobs.ToArray())) {
        if ($j.State -ne 'running' -and -not $j.Finished -and $j.Handle.IsCompleted) { Complete-WtWorkJob $j }
    }
}

function Start-WtWorkTimer {
    if (-not $script:timer) {
        $type = 'System.Windows.Threading.DispatcherTimer' -as [type]
        if (-not $type) { return }   # WPF가 없으면(검사) Update-WtWork · Wait-WtWork로 거둔다
        $script:timer = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
        $script:timer.Interval = [TimeSpan]::FromMilliseconds($script:pollMs)
        $script:timer.Add_Tick({
                try { Update-WtWork } catch { try { Show-WtError $_ '화면 밖 작업' } catch { } }
            })
    }
    if (-not $script:timer.IsEnabled) { $script:timer.Start() }
}

<#
작업이 끝나기를 정한 시간까지만 기다린다. 그 안에 끝난 것은 거두고 -OnDone을 부른다. 모두 끝났으면 $true.
  -All  지금 도는 작업 모두 (시간이 지나 버린 것은 빼고). 검사에서 쓴다
#>
function Wait-WtWork {
    param([Parameter(Position = 0)][object[]]$Job = @(), [int]$Milliseconds = 0, [switch]$All)
    $targets = [Collections.Generic.List[object]]::new()
    if ($All) { foreach ($j in $script:jobs) { if ($j.State -eq 'running') { $targets.Add($j) } } }
    else { foreach ($j in $Job) { if ($j) { $targets.Add($j) } } }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    foreach ($j in $targets) {
        if ($j.Finished -or $j.Handle.IsCompleted) { continue }
        $left = $Milliseconds - $watch.ElapsedMilliseconds
        if ($left -le 0) { break }
        [void][Threading.Tasks.Task]::WaitAny([Threading.Tasks.Task[]]@($j.Handle), [int]$left)
    }
    $finished = $true
    foreach ($j in $targets) {
        if (-not $j.Finished -and $j.Handle.IsCompleted) { Complete-WtWorkJob $j }
        if (-not $j.Finished) { $finished = $false }
    }
    $finished
}

function Stop-WtWork([Parameter(Position = 0)][object[]]$Job) {
    foreach ($j in @($Job)) {
        if (-not $j -or $j.Finished) { continue }
        Set-WtWorkCancel $j
        $j.Stopped = $true
        $j.OnDone = $null
        if ($j.State -eq 'running') { $j.State = 'stopped' }
        if ($j.Handle.IsCompleted) { Complete-WtWorkJob $j }
    }
}

function Stop-WtAllWork {
    Stop-WtWork @($script:jobs.ToArray())
    if ($script:timer) { $script:timer.Stop() }
    Update-WtPathCursor
}

function Test-WtWorkStuck([string]$Key, [int]$SlowerThanMs = 0) {
    if (-not $Key) { return $false }
    Clear-WtWorkFinished
    foreach ($j in $script:jobs) {
        if ($j.Finished -or $j.Key -ne $Key) { continue }
        if ($j.Stuck -or ($SlowerThanMs -gt 0 -and $j.Watch.ElapsedMilliseconds -ge $SlowerThanMs)) { return $true }
    }
    $false
}

<#
화면 밖에서 돌리고 정한 시간까지만 기다려 결과를 돌려준다. 실패하면 작업 안의 예외를 그대로 올린다.
시간 안에 끝나지 않으면 TimeoutException (작업은 버린다). 같은 키에 시간이 지난 작업이 남아 있으면 기다리지 않고 바로 TimeoutException.
#>
function Invoke-WtWork {
    param(
        [Parameter(Position = 0)]$Script,
        [object[]]$ArgumentList = @(),
        [Management.Automation.CommandInfo[]]$Functions = @(),
        [ValidateSet('Empty', 'Default')][string]$Session = 'Empty',
        [switch]$Sta,
        [string]$Key = '',
        [Parameter(Mandatory)][int]$TimeoutMs,
        [Delegate]$Call,
        [switch]$Reserved
    )
    if (Test-WtWorkStuck $Key) { throw [TimeoutException]::new('앞서 보낸 요청이 아직 응답하지 않습니다.') }
    if ($Call) {
        $task = Start-WtWorkCall $Call
        if (-not $task.IsCompleted -and [Threading.Tasks.Task]::WaitAny([Threading.Tasks.Task[]]@($task), $TimeoutMs) -lt 0) {
            $late = New-WtWorkJob $Key
            $late.State = 'timedout'; $late.TimedOut = $true; $late.Stuck = $true; $late.Task = $task; $late.Handle = $task
            $script:jobs.Add($late)
            throw [TimeoutException]::new("$([Math]::Ceiling($TimeoutMs / 1000))초 안에 응답하지 않았습니다.")
        }
        if ($task.IsFaulted -or $task.IsCanceled) { throw $(if ($task.Exception) { $task.Exception.GetBaseException() } else { [OperationCanceledException]::new() }) }
        return , $task.Result
    }
    $job = Start-WtWork -Script $Script -ArgumentList $ArgumentList -Functions $Functions -Session $Session -Sta:$Sta -Key $Key -Reserved:$Reserved
    if (-not (Wait-WtWork $job -Milliseconds $TimeoutMs)) {
        $job.State = 'timedout'; $job.TimedOut = $true; $job.Stuck = $true; Set-WtWorkCancel $job
        throw [TimeoutException]::new("$([Math]::Ceiling($TimeoutMs / 1000))초 안에 응답하지 않았습니다.")
    }
    if ($job.State -eq 'failed') { throw $job.Exception }
    , $job.Result
}

function Get-WtWorkInfo {
    Clear-WtWorkFinished
    [pscustomobject]@{
        Running = @($script:jobs | Where-Object { $_.State -eq 'running' }).Count
        Abandoned = @($script:jobs | Where-Object { $_.State -ne 'running' }).Count
        Timer = [bool]($script:timer -and $script:timer.IsEnabled)
    }
}

function Get-WtPathKey([string]$Path) {
    $root = ''
    try { $root = [IO.Path]::GetPathRoot($Path) } catch { }
    'path:' + ([string]$root).TrimEnd('\', '/').ToLowerInvariant()
}

# ---- 앱 프로세스 끝내기
function Test-WtOwnProcess([Parameter(Mandatory)][string]$ScriptPath) {
    $argv = [Environment]::GetCommandLineArgs()
    for ($i = 1; $i -lt $argv.Count; $i++) {
        $a = [string]$argv[$i]
        if ($a -match '^-(?i:noe|noex|noexi|noexit)$') { return $false }
        if ($a -match '^-(?i:c|co|com|comm|comma|comman|command|cwa|commandwithargs|e|ec|encodedcommand)$') { return $false }
        if ($a -match '^-(?i:f|fi|fil|file)$') {
            if ($i + 1 -ge $argv.Count) { return $false }
            try { return [IO.Path]::GetFullPath([string]$argv[$i + 1]) -ieq [IO.Path]::GetFullPath($ScriptPath) } catch { return $false }
        }
    }
    $false
}

<#
앱을 끝낸 뒤 진입 스크립트(Start-WorkTool.ps1)가 마지막에 부른다. 이 앱만을 위해 띄운 프로세스면 여기서 프로세스를 끝낸다.
PowerShell은 끝날 때 열려 있는 실행 공간을 모두 닫으면서 그 안의 작업이 끝나기를 기다린다. 응답 없는 공유 폴더를 기다리는
OS 요청은 돌아오지 않으므로, 그대로 두면 창은 닫혀도 프로세스가 남는다. 저장 · 잠금 해제 같은 정리는 모두 끝난 뒤에 부른다.
사용자가 쓰던 PowerShell 창에서 바로 띄운 경우에는 그 창을 끄지 않게 아무것도 하지 않는다.
#>
function Exit-WtOwnProcess([Parameter(Mandatory)][string]$ScriptPath, [int]$ExitCode = 0) {
    if (-not (Test-WtOwnProcess $ScriptPath)) { return }
    [Console]::Out.Flush()
    [Environment]::Exit($ExitCode)
}

# ---- 경로 열기
$script:openTimeoutMs = 5000   # 경로 확인과 셸 응답에 각각 준다

function Get-WtPathOpenAction([int]$Attributes, [string]$Path, [bool]$Reveal = $false, [string[]]$OpenTypes = @()) {
    if ($Attributes -eq -1) { return 'missing' }
    if ($Reveal) { return 'reveal' }
    if ($Attributes -band [int][IO.FileAttributes]::Directory) { return 'open' }
    if (-not @($OpenTypes).Count) { return 'open' }
    if (@($OpenTypes) -contains [IO.Path]::GetExtension($Path).ToLowerInvariant()) { 'open' } else { 'reveal' }
}

$script:openWork = {
    param($path, $reveal, $openTypes)
    $attr = Get-WtPathAttributes $path
    $act = Get-WtPathOpenAction $attr $path $reveal $openTypes
    if ($act -eq 'missing') { return @{ Action = $act; Skipped = $false } }
    if ($act -eq 'reveal') {
        $start = [Diagnostics.ProcessStartInfo]::new([IO.Path]::Combine([Environment]::GetFolderPath('Windows'), 'explorer.exe'), "/select,`"$path`"")
        $start.UseShellExecute = $false
    } else {
        $start = [Diagnostics.ProcessStartInfo]::new($path)
        $start.UseShellExecute = $true
    }
    [Threading.Monitor]::Enter($WtCancel.SyncRoot)
    try {
        if ($WtCancel.Value) { return @{ Action = $act; Skipped = $true } }
        $WtCancel.OpenWatch = [Diagnostics.Stopwatch]::StartNew()
        $WtCancel.Committed = $true
    } finally { [Threading.Monitor]::Exit($WtCancel.SyncRoot) }
    Invoke-WtShellStart $start $act
    @{ Action = $act; Skipped = $false }
}

function Get-WtPathAttributes([string]$Path) { [int][IO.FileInfo]::new($Path).Attributes }

function Invoke-WtShellStart($Start, [string]$Action) {
    try { $p = [Diagnostics.Process]::Start($Start) }
    catch [ComponentModel.Win32Exception] {
        if ($_.Exception.NativeErrorCode -ne 1155 -or $Action -ne 'open') { throw }
        $Start.Verb = 'openas'
        $p = [Diagnostics.Process]::Start($Start)
    }
    if ($p) { $p.Dispose() }
}

function Get-WtPathTimeoutText([string]$Path) {
    "경로가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인한 뒤 다시 누르세요. 늦게 답이 와도 열지 않습니다.`n$Path"
}

function Get-WtPathLateText([string]$Path) {
    "열기를 프로그램에 넘겼지만 응답이 늦습니다. 응답이 오면 늦게 열릴 수 있습니다.`n$Path"
}

<#
파일 · 폴더를 연다. 있는지 확인과 셸 열기 모두 화면 밖에서 하므로 응답 없는 공유 폴더에서도 화면이 멈추지 않는다.
  기본: 폴더는 탐색기로, 파일은 원래 프로그램으로 연다
  -Reveal      탐색기에서 그 항목을 골라 보여 준다
  -OpenTypes   폴더와 이 확장자(소문자 '.pdf' 등)만 열고, 나머지(실행 파일 · 스크립트 등)는 탐색기에서 골라 보여 준다
  -NotFound    없을 때 알릴 글 (기본: 찾을 수 없습니다 + 경로)
- 확인하는 동안 커서가 AppStarting(화살표 + 모래시계). 같은 경로를 확인 중에 또 누르면 겹쳐 시작하지 않는다.
- 경로 확인과 셸 응답에 각각 $script:openTimeoutMs를 준다. 셸에 넘기기 전(있는지 · 폴더인지 확인 중)이었으면 늦게 확인돼도 열지 않는다.
  이미 셸에 넘긴 뒤였으면 셸 호출은 멈출 수 없으므로, 늦게 열릴 수 있다고 사실대로 알린다.
  같은 곳(드라이브 · 공유)에 답이 없는 확인이 남아 있으면 새로 묻지 않고 바로 알린다.
#>
function Open-WtPath {
    param([Parameter(Mandatory)][string]$Path, [switch]$Reveal, [string[]]$OpenTypes = @(), [string]$NotFound = '')
    foreach ($j in $script:jobs) {
        if ($j.State -eq 'running' -and $j.Context -is [hashtable] -and $j.Context.Open -and $j.Context.Path -ieq $Path) { return }
    }
    $key = Get-WtPathKey $Path
    if (Test-WtWorkStuck $key) { Show-WtMessage (Get-WtPathTimeoutText $Path) 'WorkTool' 'Warning'; return }
    try {
        [void](Start-WtWork -Script $script:openWork -ArgumentList @($Path, [bool]$Reveal, [string[]]@($OpenTypes)) -Functions (Get-Command Get-WtPathOpenAction, Get-WtPathAttributes, Invoke-WtShellStart) -Sta `
                -Key $key -TimeoutMs $script:openTimeoutMs -Context @{ Open = $true; Path = $Path; NotFound = $NotFound } -OnDone { param($w) Complete-WtPathOpen $w })
    } catch {
        Show-WtMessage "경로를 열지 못했습니다.`n$Path`n$($_.Exception.Message)" 'WorkTool' 'Warning'
        return
    }
    Update-WtPathCursor
}

function Complete-WtPathOpen($Job) {
    Update-WtPathCursor
    $path = $Job.Context.Path
    if ($Job.TimedOut) { Show-WtMessage $(if ($Job.Committed) { Get-WtPathLateText $path } else { Get-WtPathTimeoutText $path }) 'WorkTool' 'Warning'; return }
    if ($Job.State -eq 'failed') {
        Show-WtMessage "경로를 확인하지 못했습니다. 접근 권한과 경로를 확인하세요.`n$path`n$($Job.Error)" 'WorkTool' 'Warning'
        return
    }
    if ($Job.Result.Action -eq 'missing') {
        Show-WtMessage $(if ($Job.Context.NotFound) { $Job.Context.NotFound } else { "찾을 수 없습니다.`n$path" })
    }
}

$script:pathCursor = $null   # 바꾸기 전 커서 @{ Old }
function Update-WtPathCursor {
    if (-not ('System.Windows.Input.Mouse' -as [type])) { return }
    $waiting = $false
    foreach ($j in $script:jobs) { if ($j.State -eq 'running' -and $j.Context -is [hashtable] -and $j.Context.Open) { $waiting = $true; break } }
    $busy = [Windows.Input.Cursors]::AppStarting
    if ($waiting -and -not $script:pathCursor) {
        $script:pathCursor = @{ Old = [Windows.Input.Mouse]::OverrideCursor }
        [Windows.Input.Mouse]::OverrideCursor = $busy
    } elseif (-not $waiting -and $script:pathCursor) {
        if ([object]::ReferenceEquals([Windows.Input.Mouse]::OverrideCursor, $busy)) { [Windows.Input.Mouse]::OverrideCursor = $script:pathCursor.Old }
        $script:pathCursor = $null
    }
}

Export-ModuleMember -Function New-WtCall, Start-WtWork, Invoke-WtWork, Wait-WtWork, Stop-WtWork, Stop-WtAllWork, Update-WtWork, Test-WtWorkStuck,
    Get-WtWorkInfo, Get-WtPathKey, Test-WtOwnProcess, Exit-WtOwnProcess, Get-WtPathOpenAction, Open-WtPath
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Work.psm1 끝 ----

# ---- core\Records.psm1 ----
New-Module -Name 'WorkTool.Records' -ScriptBlock {
# 기록 형식의 공통 틀. 어느 탭에나 같은 모양 · 규칙만 두고, 칸의 뜻은 탭이 정한다. 디스크에 닿지 않는다(저장은 Storage.psm1).
# 규칙 전체는 docs/plans/schedule-attendance-design.md 「공통 규칙」.
# - 날짜 · 시각은 세 모양만 쓴다
#     날짜만            "2026-10-28"                      시간대 없음 (하루 종일 · 휴가 날짜 · 휴무일)
#     사람이 정한 시각  { "date": "2026-10-28", "time": "22:00" }   24시간 HH:mm, 현지 벽시계, 시간대 없음. time이 null이면 시각 없음
#     앱이 찍는 시각    "2026-10-25T21:54:29+09:00"       created · updated · deleted · saved. 시간대 포함 (Get-WtStamp)
# - 글을 만들고 읽는 것은 문화권(ko-KR · en-US …)과 상관없이 같다 (InvariantCulture, 그레고리력)
# - 지운 기록은 deleted에 찍는 시각을 넣어 표시만 한다. 오래되면 내용을 비우고 { id, deleted }만 남긴다 (Compress-WtDeletedItems)
# - 날짜는 1900-01-01 ~ 2199-12-31만 받는다(계산이 넘치지 않게). 숫자 칸은 정한 범위의 정수만 받는다(ConvertFrom-WtWhole)
# - 예전(WinForms) CSV는 너그럽게 읽는다: Excel이 바꾼 2026/10/1 · 2026. 10. 1. · 9:30 · 오후 2:30 등 (ConvertFrom-WtLegacy*)
# - 가져온 기록은 origin = { from, at, rev, row }에 원본 줄을 통째로 남기고, 다시 가져올 때는 덮어쓰지 않고 합친다 (Merge-WtLegacyItems)
# - 사람이 고친 횟수는 rev(0부터, 고칠 때마다 +1, Set-WtItemEdited)로 센다. 「이 앱에서 고쳤는지」는 시각이 아니라 rev로 정한다
# - id는 글 그대로 비교한다(대소문자를 가린다, StringComparer.Ordinal). s1과 S1은 다른 항목이다
# - 찾기 식(낱말 · 칸:값 · #태그 · - · ( ) · OR)을 조건 트리로 읽는다. 칸과 값 검사는 탭이 정한다 (ConvertFrom-WtQuery, 맨 아래)

$ErrorActionPreference = 'Stop'

$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:ko = [Globalization.CultureInfo]::GetCultureInfo('ko-KR')
$script:stampFormat = "yyyy-MM-dd'T'HH:mm:sszzz"
$script:minYear = 1900
$script:maxYear = 2199
$script:legacyDates = [string[]]@('yyyy-M-d', 'yyyy/M/d', 'yyyy.M.d', 'yyyy. M. d', 'yyyyMMdd', 'M/d/yyyy')
$script:legacyTimes = [string[]]@('H:mm', 'H:mm:ss', 'h:mm tt', 'h:mm:ss tt')
$script:legacyTimesKo = [string[]]@('tt h:mm', 'tt h:mm:ss')
$script:legacyStamps = [string[]]@('yyyy-M-d H:mm:ss', 'yyyy-M-d H:mm', 'yyyy/M/d H:mm:ss', 'yyyy/M/d H:mm', 'yyyy. M. d H:mm:ss', 'yyyy. M. d H:mm',
    "yyyy-MM-dd'T'HH:mm:ss", 'M/d/yyyy H:mm:ss', 'M/d/yyyy H:mm', 'M/d/yyyy h:mm:ss tt', 'M/d/yyyy h:mm tt')
$script:legacyStampsKo = [string[]]@('yyyy-M-d tt h:mm:ss', 'yyyy-M-d tt h:mm', 'yyyy. M. d tt h:mm:ss', 'yyyy. M. d tt h:mm')

# ---- 날짜 · 시각
function Get-WtStamp($At) {
    $t = if ($null -eq $At) { [DateTimeOffset]::Now } elseif ($At -is [DateTimeOffset]) { $At } else { [DateTimeOffset]::new([datetime]$At) }
    $t.ToString($script:stampFormat, $script:inv)
}

function ConvertFrom-WtStamp([string]$Text) {
    $r = [DateTimeOffset]::MinValue
    if ($Text -and [DateTimeOffset]::TryParseExact($Text, $script:stampFormat, $script:inv, [Globalization.DateTimeStyles]::None, [ref]$r)) { return $r }
    $null
}

function ConvertFrom-WtDateText([string]$Text) {
    $d = [datetime]::MinValue
    if ($Text -and [datetime]::TryParseExact($Text, 'yyyy-MM-dd', $script:inv, [Globalization.DateTimeStyles]::None, [ref]$d) -and
        $d.Year -ge $script:minYear -and $d.Year -le $script:maxYear) { return $d }
    $null
}

<#
숫자 칸 하나를 정수로 읽는다. 정수이고 $Min ~ $Max 안이면 [long], 아니면 $null (글 · 참거짓 · 소수 · 범위 밖 · 아주 큰 수 모두 $null).
JSON 숫자는 크기에 따라 Int64 · Double · BigInteger로 들어오므로 모두 여기서 한 번에 본다. 범위는 형식마다 정하고 설계 문서에 적는다
#>
function ConvertFrom-WtWhole($Value, [long]$Min, [long]$Max) {
    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [string] -or $Value -is [char]) { return $null }
    if ($Value -is [int] -or $Value -is [long]) { $w = [long]$Value }
    elseif ($Value -is [double]) {
        if (-not [double]::IsFinite($Value) -or [Math]::Truncate($Value) -ne $Value) { return $null }
        $whole = [Numerics.BigInteger]$Value
        if ($whole -lt [long]::MinValue -or $whole -gt [long]::MaxValue) { return $null }
        $w = [long]$whole
    }
    elseif ($Value -is [decimal]) {
        if ([Math]::Truncate($Value) -ne $Value -or $Value -lt [long]::MinValue -or $Value -gt [long]::MaxValue) { return $null }
        $w = [long]$Value
    }
    elseif ($Value -is [Numerics.BigInteger]) {
        if ($Value -lt [long]::MinValue -or $Value -gt [long]::MaxValue) { return $null }
        $w = [long]$Value
    }
    else { return $null }
    if ($w -lt $Min -or $w -gt $Max) { return $null }
    $w
}

function ConvertFrom-WtNumber($Value, [double]$Min, [double]$Max) {
    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [string] -or $Value -is [char]) { return $null }
    if (-not ($Value -is [int] -or $Value -is [long] -or $Value -is [decimal] -or $Value -is [double])) { return $null }
    $v = [double]$Value
    if (-not [double]::IsFinite($v) -or $v -lt $Min -or $v -gt $Max) { return $null }
    $v
}

function ConvertTo-WtDateText([datetime]$Date) { $Date.ToString('yyyy-MM-dd', $script:inv) }

function ConvertFrom-WtTimeText([string]$Text) {
    if ($Text -cnotmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$') { return $null }
    [timespan]::new([int]$Text.Substring(0, 2), [int]$Text.Substring(3, 2), 0)
}

function ConvertFrom-WtTimeInput([string]$Text) {
    $t = "$Text".Trim()
    if ($t -cmatch '^([0-9]{1,2}):([0-9]{2})$') { $hour = [int]$Matches[1]; $minute = [int]$Matches[2] }
    elseif ($t -cmatch '^[0-9]{3,4}$') { $hour = [int]$t.Substring(0, $t.Length - 2); $minute = [int]$t.Substring($t.Length - 2) }
    elseif ($t -cmatch '^[0-9]{1,2}$') { $hour = [int]$t; $minute = 0 }
    else { return $null }
    if ($hour -gt 23 -or $minute -gt 59) { return $null }
    $hour.ToString('00', $script:inv) + ':' + $minute.ToString('00', $script:inv)
}

function Get-WtTimeInputHint { '시각은 09:00처럼 입력하세요.' }

# ---- 예전(WinForms) CSV 값

function ConvertFrom-WtLegacyDate([string]$Text) {
    $t = "$Text".Trim().TrimEnd('.').Trim()
    if (-not $t) { return $null }
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($t, $script:legacyDates, $script:inv, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d)) { return ConvertTo-WtDateText $d }
    $null
}

function ConvertFrom-WtLegacyTime([string]$Text) {
    $t = "$Text".Trim()
    if (-not $t) { return $null }
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($t, $script:legacyTimes, $script:inv, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d) -or
        [datetime]::TryParseExact($t, $script:legacyTimesKo, $script:ko, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d)) {
        return $d.ToString('HH:mm', $script:inv)
    }
    $null
}

function ConvertFrom-WtLegacyStamp([string]$Text) {
    $t = "$Text".Trim()
    if (-not $t) { return $null }
    if (ConvertFrom-WtStamp $t) { return $t }
    $d = [datetime]::MinValue
    if ([datetime]::TryParseExact($t, $script:legacyStamps, $script:inv, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d) -or
        [datetime]::TryParseExact($t, $script:legacyStampsKo, $script:ko, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$d)) {
        return Get-WtStamp $d
    }
    $null
}

# ---- 항목 다루기
function Get-WtField($Object, [string]$Name) {
    if ($null -eq $Object -or $Object -is [string] -or $Object -is [ValueType]) { return $null }
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return , $Object[$Name] } else { return $null } }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { , $p.Value } else { $null }
}

function Set-WtField($Object, [string]$Name, $Value) {
    if ($Object -is [Collections.IDictionary]) { $Object[$Name] = $Value; return }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { $p.Value = $Value } else { $Object | Add-Member -NotePropertyName $Name -NotePropertyValue $Value }
}

function Copy-WtItemNode($Value, [int]$Depth = 0) {
    if ($null -eq $Value) { return $null }
    if ($Value -is [string] -or $Value -is [decimal] -or
        ($Value.GetType().IsPrimitive -and $Value -isnot [IntPtr] -and $Value -isnot [UIntPtr])) { return $Value }
    if ($Depth -gt 20) { return [string]$Value }
    if ($Value -is [Collections.IList]) {
        $array = [object[]]::new($Value.Count)
        $i = 0
        foreach ($element in $Value) { $array[$i++] = Copy-WtItemNode $element ($Depth + 1) }
        return , $array
    }
    if ($Value -is [Collections.IDictionary]) {
        $node = [pscustomobject]::new()
        foreach ($key in $Value.psbase.Keys) {
            $child = Copy-WtItemNode $Value[$key] ($Depth + 1)
            $node.PSObject.Properties.Add([Management.Automation.PSNoteProperty]::new([string]$key, $child))
        }
        return $node
    }
    if ($Value.PSObject.BaseObject -is [Management.Automation.PSCustomObject]) {
        $node = [pscustomobject]::new()
        foreach ($prop in $Value.PSObject.Properties) {
            $child = Copy-WtItemNode $prop.Value ($Depth + 1)
            $node.PSObject.Properties.Add([Management.Automation.PSNoteProperty]::new($prop.Name, $child))
        }
        return $node
    }
    $copy = ConvertTo-Json -InputObject $Value -Depth 20 -Compress | ConvertFrom-Json -Depth 20 -DateKind String -NoEnumerate
    return , $copy
}

function Copy-WtItem($Value) {
    if ($null -eq $Value) { return $null }
    $copy = Copy-WtItemNode $Value
    $copy
}

function Test-WtRecordObject($Value) { $null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType] -and $Value -isnot [array] }

function Test-WtDeleted($Item) {
    if (-not (Test-WtRecordObject $Item)) { return $false }
    $v = Get-WtField $Item 'deleted'
    if ($null -eq $v -or ($v -is [bool] -and -not $v)) { return $false }
    "$v" -ne ''
}

function Get-WtItemRevision($Item) {
    if (-not (Test-WtRecordObject $Item)) { return 0 }
    $hasRev = if ($Item -is [Collections.IDictionary]) { $Item.Contains('rev') } else { $null -ne $Item.PSObject.Properties['rev'] }
    if (-not $hasRev) { return 0 }
    $v = Get-WtField $Item 'rev'
    $w = ConvertFrom-WtWhole $v 0 2147483647
    if ($null -eq $w) { -1 } else { [int]$w }
}

function Set-WtItemEdited($Item, $At) {
    $rev = Get-WtItemRevision $Item
    Set-WtField $Item 'rev' ([Math]::Max(0, $rev) + 1)
    Set-WtField $Item 'updated' $(if ($null -eq $At) { Get-WtStamp } else { [string]$At })
}

function Get-WtRecordProblem($Item) {
    if (-not (Test-WtRecordObject $Item)) { return '' }
    $dup = Get-WtField (Get-WtField $Item 'origin') 'dupOf'
    if ($null -ne $dup -and "$dup" -ne '') { return "예전 데이터에서 id가 앞 줄과 겹쳐 따로 남긴 줄입니다 (원래 id '$dup')" }
    ''
}

function Compress-WtDeletedItems([object[]]$Items, [int]$Days = 90, $Now) {
    $limit = $(if ($null -eq $Now) { [DateTimeOffset]::Now } else { [DateTimeOffset]$Now }).AddDays(-$Days)
    foreach ($i in $Items) {
        if ((Test-WtDeleted $i) -and @($i.PSObject.Properties).Count -gt 2) {
            $at = ConvertFrom-WtStamp ([string](Get-WtField $i 'deleted'))
            if ($at -and $at -lt $limit) { [pscustomobject][ordered]@{ id = $i.id; deleted = $i.deleted }; continue }
        }
        , $i   # 깨진 항목이 목록(배열)이어도 펴지 않고 한 항목으로 내보낸다 (빈 배열 · null도 그 자리에)
    }
}

function Get-WtRowKey($Row) {
    if ($null -eq $Row) { return '' }
    $pairs = if ($Row -is [Collections.IDictionary]) {
        foreach ($k in $Row.Keys) { "$k=$([string]$Row[$k])" }
    } else {
        foreach ($p in $Row.PSObject.Properties) { "$($p.Name)=$([string]$p.Value)" }
    }
    $list = [string[]]@($pairs)
    [Array]::Sort($list, [StringComparer]::Ordinal)
    $list -join [char]0x1F
}

function Get-WtChangedColumns($Old, $New) {
    $a = @{}; $b = @{}
    foreach ($p in @($(if ($null -ne $Old) { $Old.PSObject.Properties }))) { $a[$p.Name] = [string]$p.Value }
    foreach ($p in @($(if ($null -ne $New) { $New.PSObject.Properties }))) { $b[$p.Name] = [string]$p.Value }
    $names = [Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    foreach ($k in @($a.Keys) + @($b.Keys)) { [void]$names.Add($k) }
    foreach ($k in $names) { if (-not $a.ContainsKey($k) -or -not $b.ContainsKey($k) -or $a[$k] -cne $b[$k]) { $k } }
}

<#
칸 경로 하나("start.date" 처럼 점으로 잇는다)의 값을 $Source에서 $Target으로 옮긴다. 그 경로 밖의 칸은 건드리지 않는다.
가는 길의 앞부분이 한쪽에서 null(없음)이면 그 앞부분을 통째로 맞춘다 (예: 예전 데이터에서 반복이 없어지면 repeat = null).
목록 칸은 원소 번호로 적는다("alarms[0].before" = 첫 원소의 before만). 그 원소의 다른 칸과 다른 원소는 건드리지 않는다.
  $Source에 그 원소가 있고 $Target에 없으면 그 원소를 목록 그 자리에 끼워 넣는다(뒤 원소는 그대로 뒤로).
  $Source에 그 원소가 없으면 $Target 원소의 그 칸만 null로 둔다(원소와 그 확장 칸은 남는다).
$Source에 그 칸이 없고 $Target에도 없으면 아무것도 하지 않는다
#>
function Copy-WtPathValue($Target, $Source, [string]$Path) {
    $parts = $Path.Split('.')
    $t = $Target; $s = $Source
    for ($i = 0; $i -lt $parts.Count - 1; $i++) {
        $m = [regex]::Match($parts[$i], '^([^\[\]]+)\[(\d+)\]$')
        if ($m.Success) {
            $name = $m.Groups[1].Value; $at = [int]$m.Groups[2].Value
            $sRaw = Get-WtField $s $name; $tRaw = Get-WtField $t $name
            $sl = @($sRaw); $tl = @($tRaw)
            $se = $null; $te = $null
            if ($null -ne $sRaw -and $at -lt $sl.Count) { $se = $sl[$at] }
            if ($null -ne $tRaw -and $at -lt $tl.Count) { $te = $tl[$at] }
            if ((Test-WtRecordObject $te)) { $t = $te; $s = $se; continue }
            if ($null -eq $se) { return }
            $list = [Collections.Generic.List[object]]::new()
            if ($null -ne $tRaw) { foreach ($x in $tl) { $list.Add($x) } }
            $list.Insert([Math]::Min($at, $list.Count), $se)
            Set-WtField $t $name $list.ToArray()
            return
        }
        $sv = Get-WtField $s $parts[$i]
        $tv = Get-WtField $t $parts[$i]
        if ($null -eq $sv -or -not (Test-WtRecordObject $tv)) {
            if ($null -ne $sv -or $null -ne $tv) { Set-WtField $t $parts[$i] $sv }
            return
        }
        $t = $tv; $s = $sv
    }
    $leaf = $parts[$parts.Count - 1]
    $sv = Get-WtField $s $leaf
    if ($null -eq $sv -and $null -eq (Get-WtField $t $leaf) -and -not ($t.PSObject.Properties[$leaf])) { return }
    Set-WtField $t $leaf $sv
}

<#
예전 앱에서 가져온 항목을 지금 항목에 합친다. 덮어쓰지 않는다.
  $Items    지금 저장된 항목 (저장 파일에서 읽은 그대로. null · 깨진 항목도 같은 자리에 그대로 남는다)
  $Incoming 예전 데이터를 지금 형식으로 바꾼 항목. 저마다 origin = { from = $From; at; rev; row }가 있다
  $Owned    예전 데이터의 칸 하나가 정하는 항목 칸 경로들 @{ 'Title' = @('title'); 'Date' = @('start.date', …) } (탭이 정한다)
id는 글 그대로(대소문자를 가려서) 짝짓는다. 규칙
  - 새 id → 더한다
  - 지금 쪽에서 지운 항목 → 되살리지 않는다
  - 예전 줄이 그대로 → 그대로 둔다
  - 예전 줄이 바뀌었고 지금 쪽에서 고치지 않았다(rev = origin.rev) → 바뀐 예전 칸이 정하는 경로만 기존 객체에 옮긴다.
    그 밖의 칸(이 앱 · 더 새 앱이 더한 칸, 중첩 칸 포함)은 그대로다. origin.row · origin.at · updated를 새 값으로
  - 예전 줄이 바뀌었고 지금 쪽에서도 고쳤다(rev ≠ origin.rev) → 지금 값을 두고 Conflicts에 적는다
  - 지금 쪽에서 만든 항목(origin.from이 다름)과 id가 겹침 → 지금 값을 두고 Conflicts에 적는다
  - 예전 데이터 안에서 id가 겹친 뒤 줄 → 처음 줄과 내용까지 같으면 하나로 친다(dup을 만들지 않는다). 내용이 다르면 버리지 않는다:
    id를 'dup-' + 줄 내용 해시로 바꾸고 origin.dupOf에 원래 id를 적어 따로 남긴다(탭이 「고칠 항목」으로 보여 준다, Get-WtRecordProblem).
    그런 줄끼리 내용까지 같으면 하나만 남는다
  - rev · origin.rev 중 하나라도 0 이상 정수가 아니면 「고쳤음」으로 본다
  - 예전 데이터에서 없어진 항목 → 지우지 않고 Missing에 적기만 한다
#>
function Merge-WtLegacyItems([object[]]$Items, [object[]]$Incoming, [hashtable]$Owned, [string]$From = 'winforms-csv') {
    if ($null -eq $Owned) { throw 'Merge-WtLegacyItems: 예전 칸 → 항목 칸 지도(-Owned)가 필요합니다.' }
    $merged = [Collections.Generic.List[object]]::new()
    $index = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    foreach ($i in @($Items)) {
        $merged.Add($i)
        if (-not (Test-WtRecordObject $i)) { continue }
        $k = [string]$i.id
        if ($k -and -not $index.ContainsKey($k)) { $index[$k] = $merged.Count - 1 }
    }
    $r = [ordered]@{ Added = 0; Updated = 0; Unchanged = 0; KeptDeleted = 0
        Conflicts = [Collections.Generic.List[string]]::new(); Missing = [Collections.Generic.List[string]]::new(); Duplicates = [Collections.Generic.List[string]]::new() }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $firstRow = [Collections.Generic.Dictionary[string, string]]::new([StringComparer]::Ordinal)   # id마다 처음 나온 줄의 내용
    foreach ($n in @($Incoming)) {
        $id = [string]$n.id
        $rowKey = Get-WtRowKey $n.origin.row
        if (-not $seen.Add($id)) {
            if ($firstRow.ContainsKey($id) -and $firstRow[$id] -ceq $rowKey) { continue }   # id와 내용까지 같은 줄은 하나로 (잃는 것이 없다)
            $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($rowKey))
            $dup = 'dup-' + [Convert]::ToHexString($hash).Substring(0, 12).ToLowerInvariant()
            Set-WtField $n 'id' $dup
            Set-WtField $n.origin 'dupOf' $id
            $id = $dup
            if (-not $seen.Add($id)) { continue }
            $r.Duplicates.Add($id)
        } else { $firstRow[$id] = $rowKey }
        if (-not $index.ContainsKey($id)) { $merged.Add($n); $index[$id] = $merged.Count - 1; $r.Added++; continue }
        $old = $merged[$index[$id]]
        if (Test-WtDeleted $old) { $r.KeptDeleted++; continue }
        $o = Get-WtField $old 'origin'
        if (-not (Test-WtRecordObject $o) -or [string](Get-WtField $o 'from') -ne $From) { $r.Conflicts.Add($id); continue }
        $changed = @(Get-WtChangedColumns (Get-WtField $o 'row') $n.origin.row)
        if (-not $changed.Count) { $r.Unchanged++; continue }
        $revNow = Get-WtItemRevision $old; $revThen = Get-WtItemRevision $o
        if ($revNow -lt 0 -or $revThen -lt 0 -or $revNow -ne $revThen) { $r.Conflicts.Add($id); continue }
        $paths = [Collections.Generic.List[string]]::new()
        foreach ($c in $changed) { foreach ($p in @($Owned[$c])) { if ($p -and -not $paths.Contains($p)) { $paths.Add($p) } } }
        foreach ($p in $paths) { Copy-WtPathValue $old $n $p }
        Set-WtField $o 'row' $n.origin.row
        Set-WtField $o 'at' $n.origin.at
        if ($paths.Count) { Set-WtField $old 'updated' $n.updated; $r.Updated++ } else { $r.Unchanged++ }
    }
    foreach ($i in @($Items)) {
        if (-not (Test-WtRecordObject $i) -or (Test-WtDeleted $i)) { continue }
        $o = Get-WtField $i 'origin'
        if (-not (Test-WtRecordObject $o) -or [string](Get-WtField $o 'from') -ne $From) { continue }
        if (-not $seen.Contains([string]$i.id)) { $r.Missing.Add([string]$i.id) }
    }
    $r.Items = $merged.ToArray()
    [pscustomobject]$r
}

function Get-WtRecordEdit($Store, [string]$Id) {
    if ($Store.State -notin 'ok', 'missing') { throw "$($Store.Name).json은 읽지 못해서 저장하지 않습니다. ($($Store.Error))" }
    $r = [pscustomobject]@{ Success = $false; Reason = ''; Items = @(); Index = -1; Item = $null }
    if (-not $Id) {
        $r.Items = @(Copy-WtItem @($Store.Items))
        $r.Success = $true
        return $r
    }
    $src = @($Store.Items)
    for ($i = 0; $i -lt $src.Count; $i++) {
        if ((Test-WtRecordObject $src[$i]) -and [string]$src[$i].id -ceq $Id) {
            if ($r.Index -ge 0) { $r.Reason = 'id가 겹쳐 편집할 줄을 정할 수 없습니다'; break }
            $r.Index = $i
        }
    }
    if ($r.Index -lt 0) { $r.Reason = '항목을 찾지 못했습니다' }
    if ($r.Reason) {
        $r.Items = @(Copy-WtItem $src)
        if ($r.Index -ge 0) { $r.Item = $r.Items[$r.Index] }
        return $r
    }
    $r.Items = [object[]]::new($src.Count)
    [Array]::Copy($src, $r.Items, $src.Count)
    $r.Item = Copy-WtItem $src[$r.Index]
    $r.Items[$r.Index] = $r.Item
    $r.Success = $true
    $r
}

function Merge-WtRecordPatch($Target, $Patch) {
    $names = if ($Patch -is [Collections.IDictionary]) { @($Patch.Keys) } else { @($Patch.PSObject.Properties.Name) }
    foreach ($name in $names) {
        $value = Get-WtField $Patch $name
        $old = Get-WtField $Target $name
        if ((Test-WtRecordObject $old) -and (Test-WtRecordObject $value)) { Merge-WtRecordPatch $old $value }
        elseif ($value -is [array]) { Set-WtField $Target $name @(Copy-WtItem $value) }
        else { Set-WtField $Target $name (Copy-WtItem $value) }
    }
}

function Set-WtRecordDeleted($Item, [bool]$Deleted, [string]$At) {
    $now = ConvertFrom-WtStamp $At
    if (-not $now) { return '앱 시각을 읽지 못했습니다' }
    if ($Deleted) {
        if (Test-WtDeleted $Item) { return '이미 지운 항목입니다' }
        Set-WtField $Item 'deleted' $At
    } else {
        if (-not (Test-WtDeleted $Item)) { return '지운 항목이 아닙니다' }
        $when = ConvertFrom-WtStamp ([string]$Item.deleted)
        if (-not $when -or $when -gt $now -or ($now - $when).TotalDays -ge 90) { return '지운 지 90일 안인 항목만 되살릴 수 있습니다' }
        Set-WtField $Item 'deleted' $null
    }
    Set-WtItemEdited $Item $At
    ''
}

# ---- 찾기 식 (여러 탭이 같이 쓰는 해석기, 일정 설계 14.3)
$script:queryDays = [regex]::new('^([1-9][0-9]*)[dD]$', 'Compiled, CultureInvariant')
$script:queryRange = [regex]::new('\.\.', 'Compiled, CultureInvariant')

function Stop-WtQuery($Reader, [int]$Position, [int]$Length, [string]$Reason) {
    $Reader.Error = [pscustomobject]@{ Position = $Position; Length = $Length; Reason = $Reason }
    throw [FormatException]::new($Reason)
}

function Read-WtQueryTokens([string]$Text, $Reader) {
    $tokens = [Collections.Generic.List[object]]::new()
    $i = 0
    while ($i -lt $Text.Length) {
        if ([char]::IsWhiteSpace($Text[$i])) { $i++; continue }
        $start = $i; $c = $Text[$i]
        if ($c -in '(', ')', '-') {
            $tokens.Add(@{ Type = [string]$c; Position = $i; Length = 1 }); $i++; continue
        }
        $buf = [Text.StringBuilder]::new(); $quoted = $false; $prefix = ''
        while ($i -lt $Text.Length -and -not [char]::IsWhiteSpace($Text[$i]) -and $Text[$i] -notin '(', ')') {
            if ($Text[$i] -eq '"') {
                $quoted = $true; $quoteAt = $i; $i++; $closed = $false
                while ($i -lt $Text.Length) {
                    if ($Text[$i] -eq '"') { $i++; $closed = $true; break }
                    if ($Text[$i] -eq '\' -and $i + 1 -lt $Text.Length -and $Text[$i + 1] -in '"', '\') { $i++ }
                    [void]$buf.Append($Text[$i]); $i++
                }
                if (-not $closed) { Stop-WtQuery $Reader $quoteAt ($Text.Length - $quoteAt) '닫는 따옴표가 없습니다.' }
            } else {
                if ($Text[$i] -eq ':' -and -not $quoted -and -not $prefix) { $prefix = $buf.ToString().ToLowerInvariant() }
                [void]$buf.Append($Text[$i]); $i++
            }
        }
        $value = $buf.ToString(); $type = 'atom'
        if (-not $quoted -and $value.ToUpperInvariant() -in 'AND', 'OR') { $type = $value.ToLowerInvariant() }
        $tokens.Add(@{ Type = $type; Text = $value; Prefix = $prefix; Quoted = $quoted; Position = $start; Length = $i - $start })
    }
    $tokens.Add(@{ Type = 'end'; Position = $Text.Length; Length = 0 })
    $tokens.ToArray()
}

function New-WtQueryGroup([string]$Kind, [object[]]$Children) {
    $flat = [Collections.Generic.List[object]]::new()
    foreach ($child in $Children) { if ($null -ne $child) { $flat.Add($child) } }
    if ($flat.Count -eq 0) { return $null }
    if ($flat.Count -eq 1) { return $flat[0] }
    [pscustomobject]@{ Kind = $Kind; Children = $flat.ToArray() }
}

function Read-WtQueryTerm($Reader) {
    $spec = $Reader.Spec
    $token = $Reader.Tokens[$Reader.At]; $Reader.At++
    $field = [string]$spec['Default']; $value = [string]$token.Text
    if ($token.Prefix) { $field = $token.Prefix; $value = $value.Substring($field.Length + 1) }
    elseif (-not $token.Quoted -and $spec['Hash'] -and $value.StartsWith('#')) { $field = [string]$spec['Hash']; $value = $value.Substring(1) }
    elseif (-not $token.Quoted -and $spec['Bare']) {
        $bare = & $spec['Bare'] $value
        if ($bare) { $field = [string]$bare }
    }
    if (-not $value) { Stop-WtQuery $Reader $token.Position $token.Length '조건 값이 비었습니다.' }
    if ($field -notin @($spec['Fields'])) { Stop-WtQuery $Reader $token.Position $token.Length "모르는 조건입니다: $field" }
    if ($spec['Check']) {
        $checked = $null; $reason = ''
        try { $checked = & $spec['Check'] $field $value } catch { $reason = $_.Exception.Message }
        if ($reason) { Stop-WtQuery $Reader $token.Position $token.Length $reason }
        if ($null -ne $checked) { $value = [string]$checked }
    }
    if ($field -in @($spec['Globals'])) {
        if ($Reader.Globals.Contains($field) -and $Reader.Globals[$field] -ne $value) { Stop-WtQuery $Reader $token.Position $token.Length '검색 전체 범위는 하나만 정합니다.' }
        $Reader.Globals[$field] = $value
        return [pscustomobject]@{ Kind = 'global'; Field = $field }
    }
    [pscustomobject]@{ Kind = 'term'; Field = $field; Value = $value }
}

function Find-WtQueryGlobal($Node) {
    if ($Node.Kind -eq 'global') { return [string]$Node.Field }
    if ($Node.Kind -in 'and', 'or') {
        foreach ($child in @($Node.Children)) { if ($null -ne $child) { $found = Find-WtQueryGlobal $child; if ($found) { return $found } } }
    }
    ''
}

function Read-WtQueryUnary($Reader) {
    $token = $Reader.Tokens[$Reader.At]
    if ($token.Type -eq '-') {
        $Reader.At++; $child = Read-WtQueryUnary $Reader
        $global = Find-WtQueryGlobal $child
        if ($global) { Stop-WtQuery $Reader $token.Position 1 "${global}:는 검색 전체 범위라 부정할 수 없습니다." }
        return [pscustomobject]@{ Kind = 'not'; Child = $child }
    }
    if ($token.Type -eq '(') {
        $Reader.At++; $child = Read-WtQueryOr $Reader
        $next = $Reader.Tokens[$Reader.At]
        if ($next.Type -ne ')') { Stop-WtQuery $Reader $next.Position $next.Length '닫는 괄호가 필요합니다.' }
        $Reader.At++; return $child
    }
    if ($token.Type -ne 'atom') { Stop-WtQuery $Reader $token.Position $token.Length '검색 조건이 필요합니다.' }
    Read-WtQueryTerm $Reader
}

function Read-WtQueryAnd($Reader) {
    $children = [Collections.Generic.List[object]]::new(); $children.Add((Read-WtQueryUnary $Reader))
    while ($true) {
        $next = $Reader.Tokens[$Reader.At]
        if ($next.Type -in 'end', ')', 'or') { break }
        if ($next.Type -eq 'and') { $Reader.At++ }
        $children.Add((Read-WtQueryUnary $Reader))
    }
    New-WtQueryGroup 'and' $children.ToArray()
}

function Read-WtQueryOr($Reader) {
    $children = [Collections.Generic.List[object]]::new(); $children.Add((Read-WtQueryAnd $Reader))
    while ($Reader.Tokens[$Reader.At].Type -eq 'or') { $Reader.At++; $children.Add((Read-WtQueryAnd $Reader)) }
    New-WtQueryGroup 'or' $children.ToArray()
}

function Remove-WtQueryGlobals($Node) {
    if ($Node.Kind -eq 'global') { return $null }
    if ($Node.Kind -in 'and', 'or') {
        $children = @(foreach ($child in $Node.Children) { Remove-WtQueryGlobals $child })
        return New-WtQueryGroup $Node.Kind $children
    }
    $Node
}

function ConvertFrom-WtQuery {
    param([Parameter(Position = 0)][AllowEmptyString()][string]$Text = '', [Parameter(Mandatory)][hashtable]$Spec)
    $reader = @{ At = 0; Tokens = @(); Spec = $Spec; Globals = [ordered]@{}; Error = $null }
    try {
        $reader.Tokens = @(Read-WtQueryTokens $Text $reader)
        $root = $null
        if ($reader.Tokens[0].Type -ne 'end') {
            $root = Read-WtQueryOr $reader
            $next = $reader.Tokens[$reader.At]
            if ($next.Type -ne 'end') { Stop-WtQuery $reader $next.Position $next.Length '괄호 또는 연산자 위치가 잘못됐습니다.' }
            $root = Remove-WtQueryGlobals $root
        }
        if ($null -eq $root) { $root = [pscustomobject]@{ Kind = 'all' } }
        [pscustomobject]@{ Success = $true; Root = $root; Globals = $reader.Globals; Error = $null }
    } catch [FormatException] {
        [pscustomobject]@{ Success = $false; Root = $null; Globals = $reader.Globals; Error = $reader.Error }
    }
}

function ConvertTo-WtQueryNode($Node, [hashtable]$Spec) {
    switch ($Node.Kind) {
        'all' { return '' }
        'term' {
            $value = ([string]$Node.Value).Replace('\', '\\').Replace('"', '\"')
            if ($Node.Field -in @($Spec['Plain'])) { return "$($Node.Field):$value" }
            $prefix = if ($Node.Field -eq $Spec['Default']) { '' } else { "$($Node.Field):" }
            return $prefix + '"' + $value + '"'
        }
        'not' { return '-(' + (ConvertTo-WtQueryNode $Node.Child $Spec) + ')' }
        { $_ -in 'and', 'or' } {
            $parts = @(foreach ($child in $Node.Children) { '(' + (ConvertTo-WtQueryNode $child $Spec) + ')' })
            return $parts -join $(if ($Node.Kind -eq 'and') { ' AND ' } else { ' OR ' })
        }
        default { throw '모르는 검색 노드입니다.' }
    }
}

function ConvertTo-WtQuery {
    param([Parameter(Mandatory, Position = 0)]$Root, [Parameter(Mandatory)][hashtable]$Spec)
    ConvertTo-WtQueryNode $Root $Spec
}

function ConvertFrom-WtQueryDate([string]$Value, [switch]$Relative) {
    if ($Relative) {
        $recent = $script:queryDays.Match($Value)
        if ($recent.Success) {
            $days = 0
            if (-not [int]::TryParse($recent.Groups[1].Value, [Globalization.NumberStyles]::None, $script:inv, [ref]$days) -or $days -gt 109573) { throw '최근 날짜 수가 너무 큽니다.' }
            return $days.ToString($script:inv) + 'd'
        }
    }
    $parts = $script:queryRange.Split($Value.TrimStart('<', '>'))
    if ($parts.Count -gt 2 -or ($Value.StartsWith('<') -or $Value.StartsWith('>')) -and $parts.Count -ne 1) { throw '날짜 조건은 날짜, 시작..끝, <날짜, >날짜로 씁니다.' }
    foreach ($dateText in $parts) { if ($null -eq (ConvertFrom-WtDateText $dateText)) { throw '날짜는 1900~2199년의 yyyy-MM-dd로 씁니다.' } }
    if ($parts.Count -eq 2 -and [string]::CompareOrdinal($parts[0], $parts[1]) -gt 0) { throw '시작 날짜가 끝 날짜보다 늦습니다.' }
    $Value
}

function Get-WtQueryDateRange([string]$Value, [datetime]$Today = [datetime]::Today) {
    $recent = $script:queryDays.Match($Value)
    if ($recent.Success) { return [pscustomobject]@{ Op = ''; From = $Today.Date.AddDays(1 - [int]$recent.Groups[1].Value); To = $Today.Date } }
    if ($Value.StartsWith('<') -or $Value.StartsWith('>')) {
        $day = ConvertFrom-WtDateText $Value.TrimStart('<', '>')
        return [pscustomobject]@{ Op = $Value.Substring(0, 1); From = $day; To = $day }
    }
    $parts = $script:queryRange.Split($Value)
    $from = ConvertFrom-WtDateText $parts[0]
    $to = if ($parts.Count -eq 2) { ConvertFrom-WtDateText $parts[1] } else { $from }
    [pscustomobject]@{ Op = ''; From = $from; To = $to }
}

Export-ModuleMember -Function Get-WtStamp, ConvertFrom-WtStamp, ConvertFrom-WtDateText, ConvertTo-WtDateText, ConvertFrom-WtTimeText,
    ConvertFrom-WtTimeInput, Get-WtTimeInputHint,
    ConvertFrom-WtWhole, ConvertFrom-WtNumber, ConvertFrom-WtLegacyDate, ConvertFrom-WtLegacyTime, ConvertFrom-WtLegacyStamp,
    Test-WtRecordObject, Get-WtField, Set-WtField, Copy-WtItem, Test-WtDeleted, Get-WtItemRevision, Set-WtItemEdited, Get-WtRecordProblem,
    Compress-WtDeletedItems, Get-WtRowKey, Get-WtChangedColumns, Copy-WtPathValue, Merge-WtLegacyItems,
    Get-WtRecordEdit, Merge-WtRecordPatch, Set-WtRecordDeleted,
    ConvertFrom-WtQuery, ConvertTo-WtQuery, ConvertFrom-WtQueryDate, Get-WtQueryDateRange
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Records.psm1 끝 ----

# ---- core\Storage.psm1 ----
New-Module -Name 'WorkTool.Storage' -ScriptBlock {
# 저장 담당. 기능 모듈은 파일을 직접 읽고 쓰지 않고 이 모듈만 거친다.
# - 데이터는 앱 폴더 밖(기본: 문서\WorkTool)에 둔다. 앱을 새 버전으로 덮어써도 데이터는 그대로다.
# - 저장소(store) 하나 = JSON 파일 하나. 파일마다 schema 번호를 붙여, 형식이 바뀌면 읽을 때 한 단계씩 변환한다.
#   schema는 옛 앱이 잘못 읽게 되는 변경에만 올린다(칸 · 값을 더하는 것은 올리지 않는다). 더 새 schema 파일은 읽지 않는다.
#   변환하기 전 원본은 날짜 붙은 백업(<이름>.json.schema1.20261025-215429.bak)으로 남기고 덮어쓰지 않는다. 변환에 실패하면 원본을 건드리지 않는다.
# - 읽을 때 날짜처럼 보이는 글을 [datetime]으로 바꾸지 않는다(-DateKind String). 글은 쓴 그대로 돌아온다.
# - 맨 위의 모르는 키(importedFrom · 더 새 앱이 더한 키)는 기억해 두었다가 쓸 때 같이 쓴다. 변환할 때도 잃지 않는다.
# - 쓸 때는 임시 파일에 먼저 쓰고 바꿔치기한다. 직전 파일은 .bak으로 하나 남긴다.
# - 날짜 모양 · 지운 표시 · 예전 데이터 합치기 같은 형식 규칙은 Records.psm1, 칸의 뜻은 탭이 정한다.
# - 읽기 실패는 항상 예외로 올린다. 빈 결과로 넘기면 다음 저장에서 기존 데이터를 덮어쓰기 때문이다.
# - 읽기는 화면 밖(core\Work.psm1)에서 하고 $script:ioTimeoutMs까지만 기다린다. 데이터 폴더가 응답 없는 공유 폴더여도 화면이 멈추지 않고
#   읽기 실패(IOException)로 올라간다. 그 폴더에 답 없는 읽기가 남아 있으면 기다리지 않고 바로 실패한다.
# - 쓰기는 저장 통로(Submit-WtDataWrite)가 한 번에 하나씩 들어온 차례대로 한다. 읽기 작업과 따로라 읽기가 많이 남아도 막히지 않는다.
#   화면은 $script:writeWaitMs까지만 기다린다. 넣은 쓰기는 넣는 순간 받아들인 것이다: 통로가 파일에 쓰였다고 확인될 때까지 가지고 있고,
#   실패하면(바로 · 시작에서 · 늦게, 모두 같은 길) 다시 시도하거나 사용자가 버리기를 고를 때까지 둔다. 그동안 그 파일을 읽으면 그 내용을 돌려준다.
#   저장 상태는 시간이 아니라 파일마다의 버전으로 정한다(받아들인 버전 = 확인된 버전이면 저장됨, Get-WtDataWriteStatus).
#   셸은 끝내기 전에 쓰는 중이면 끝날 때까지 기다리고(창이 멈추지 않게), 쓰지 못한 내용이 있으면 사용자에게 묻는다.

$ErrorActionPreference = 'Stop'

$script:readAction = $null
$script:viewReads = $null
function Invoke-WtReadAction([scriptblock]$Action) {
    $owner = $null -eq $script:readAction
    if ($owner) { $script:readAction = [Collections.Generic.Dictionary[object, object]]::new() }
    try { & $Action }
    finally { if ($owner) { $script:readAction = $null } }
}
function Get-WtReadValue([object]$Key, [scriptblock]$Read) {
    if ($null -eq $script:readAction) { Invoke-WtReadAction $Read; return }
    if (-not $script:readAction.ContainsKey($Key)) { $script:readAction[$Key] = @(& $Read) }
    $script:readAction[$Key]
}
function Reset-WtReadAction {
    if ($null -ne $script:readAction) { $script:readAction = [Collections.Generic.Dictionary[object, object]]::new() }
}

$script:appRoot = $null
$script:dataRoot = $null
$script:compactStores = @{}
$script:storeSession = 0       # 같은 경로로 다시 시작해도 이전 세션의 데이터 캐시·핸들은 다시 읽는다
$script:ioTimeoutMs = 5000       # 데이터 폴더가 이 시간 안에 답하지 않으면 기다리지 않고 오류로 올린다
$script:legacyTimeoutMs = 3000   # 예전 데이터 위치 찾기
$script:writeWaitMs = 400        # 저장할 때 화면이 기다리는 시간. 로컬 저장은 이 안에 끝난다. 넘으면 저장 통로가 끝까지 맡는다
$script:writeSlowMs = 5000       # 이보다 오래 걸리는 저장은 「응답 없음」으로 보인다 (실패로 정하지는 않는다)
$script:writeQueue = [Collections.Generic.List[object]]::new()   # 차례를 기다리는 쓰기 (파일마다 마지막 내용 하나)
$script:writeCurrent = $null     # 지금 쓰는 것
$script:writeHandlers = [Collections.Generic.List[scriptblock]]::new()
$script:storePreparers = @{}
$script:storePreparations = @{}
$script:storeSerializers = @{}

$script:io = @{
    DataFile = {
        param($op, $root, $folder, $name, $source, $value, $limit)
        foreach ($dir in @($folder, $(if ($op -eq 'move') { [IO.Path]::GetDirectoryName($source) }))) {
            if (!$dir) { continue }
            $current = $root
            foreach ($part in [IO.Path]::GetRelativePath($root, $dir).Split([IO.Path]::DirectorySeparatorChar)) {
                $current = [IO.Path]::Combine($current, $part)
                $info = [IO.DirectoryInfo]::new($current)
                if ($null -ne $info.LinkTarget -or ($info.Exists -and ($info.Attributes -band [IO.FileAttributes]::ReparsePoint))) {
                    throw '연결된 폴더는 사용할 수 없습니다.'
                }
            }
        }
        if ($op -eq 'list') {
            try { return , [IO.Directory]::GetFiles($folder, '*.json') }
            catch [IO.DirectoryNotFoundException] { return , @() }
        }
        [void][IO.Directory]::CreateDirectory($folder)
        if ($op -eq 'folder') { return }
        $inputFile = $null
        try {
            if ($op -eq 'copy') {
                if ([IO.Directory]::Exists($source)) { throw '폴더는 복사할 수 없습니다.' }
                $inputFile = [IO.File]::Open($source, 'Open', 'Read', 'ReadWrite')
                $size = $inputFile.Length
                if ($size -gt $limit) { throw '파일 크기가 한도를 넘었습니다.' }
            } elseif ($op -eq 'move') {
                $info = [IO.FileInfo]::new($source)
                if (!$info.Exists -or $info.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw '옮길 파일을 사용할 수 없습니다.' }
                $size = $info.Length
            } else { $size = $value.Length }
            if ($op -ne 'move') {
                $source = [IO.Path]::Combine($folder, "~$([guid]::NewGuid().ToString('N')).tmp")
                $outputFile = [IO.File]::Open($source,'CreateNew','Write','None')
                try {
                    try {
                        if ($inputFile) {
                            $buffer = [byte[]]::new([Math]::Min($size,64KB))
                            for ($left=$size; $left -gt 0; $left-=$chunk) {
                                $chunk = [int][Math]::Min($left,$buffer.Length)
                                $inputFile.ReadExactly($buffer,0,$chunk)
                                $outputFile.Write($buffer,0,$chunk)
                            }
                        } else { $outputFile.Write($value) }
                    } finally { $outputFile.Dispose() }
                } catch {
                    [IO.File]::Delete($source)
                    throw
                }
            }
            $stem = [IO.Path]::GetFileNameWithoutExtension($name)
            $ext = [IO.Path]::GetExtension($name)
            for ($n = 1; ; $n++) {
                $leaf = if ($n -eq 1) { $name } else { "$stem ($n)$ext" }
                $path = [IO.Path]::Combine($folder, $leaf)
                if ($WtCancel.Value) { throw '파일 작업 시간이 지났습니다.' }
                try {
                    [IO.File]::Move($source, $path)
                } catch [IO.IOException] {
                    if ([IO.Path]::Exists($path)) { continue }
                    throw
                }
                return @{ name = $leaf; size = $size }
            }
        } finally { if ($inputFile) { $inputFile.Dispose() } }
    }
    Lock = { param($p) [IO.File]::Open($p, 'OpenOrCreate', 'ReadWrite', 'None') }
    Unlock = { param($l) $l.SetLength(0); $l.Dispose() }
    Log = {
        param($dir, $text)
        [void][IO.Directory]::CreateDirectory($dir)
        $path = [IO.Path]::Combine($dir, 'error.log')
        if ([IO.File]::Exists($path) -and [IO.FileInfo]::new($path).Length -gt 256KB) { [IO.File]::Move($path, [IO.Path]::Combine($dir, 'error.old.log'), $true) }
        [IO.File]::AppendAllText($path, $text)
    }
    Backup = {
        param($p, $stem, $text)
        for ($n = 1; $n -lt 1000; $n++) {
            $b = if ($n -eq 1) { "$stem.bak" } else { "$stem-$n.bak" }
            if ([IO.Path]::Exists($b)) { continue }
            if ($null -ne $text) {
                $s = [IO.FileStream]::new($b, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write)
                try { $bytes = [Text.UTF8Encoding]::new($false).GetBytes([string]$text); $s.Write($bytes, 0, $bytes.Length) } finally { $s.Dispose() }
            } else { [IO.File]::Copy($p, $b, $false) }
            return $b
        }
        throw [IO.IOException]::new("백업 파일 이름을 정하지 못했습니다: $stem")
    }
    FindLegacy = {
        param($folders)
        foreach ($c in $folders) {
            foreach ($f in 'memo.csv', 'schedule.csv', 'attendance.csv') {
                if ([IO.Path]::Exists([IO.Path]::Combine($c, $f))) { return $c }
            }
        }
        $null
    }
    ReadCsv = {
        param($p)
        if (-not [IO.Path]::Exists($p)) { return $null }
        $bytes = [IO.File]::ReadAllBytes($p)
        $enc = 'utf-8'
        if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
            $text = [Text.UTF8Encoding]::new($false, $true).GetString($bytes, 3, $bytes.Length - 3)
        } else {
            try { $text = [Text.UTF8Encoding]::new($false, $true).GetString($bytes) }
            catch { $text = [Text.Encoding]::GetEncoding(949).GetString($bytes); $enc = 'cp949' }
        }
        $rows = if ($text.Trim()) { @(ConvertFrom-Csv -InputObject $text) } else { @() }
        @{ Rows = $rows; Sha256 = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)); Encoding = $enc }
    }
    Output = {
        param($folder, $stem, $extension, [long]$after, [byte[]]$bytes)
        [void][IO.Directory]::CreateDirectory($folder)
        $n = $after
        foreach ($path in [IO.Directory]::EnumerateFileSystemEntries($folder, "*$extension")) {
            $name = [IO.Path]::GetFileName($path)
            if ($name.Length -le $stem.Length + $extension.Length -or -not $name.StartsWith($stem, [StringComparison]::OrdinalIgnoreCase)) { continue }
            $digits = $name.Substring($stem.Length, $name.Length - $stem.Length - $extension.Length)
            $found = 0L
            if ($digits -cmatch '^[0-9]+$' -and [long]::TryParse($digits, [ref]$found) -and $found -gt $n) { $n = $found }
        }
        $temp = [IO.Path]::Combine($folder, "~$([guid]::NewGuid().ToString('N')).tmp")
        $file = [IO.FileStream]::new($temp, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        $why = ''
        try {
            try { $file.Write($bytes, 0, $bytes.Length); $file.Flush($true) } finally { $file.Dispose() }
            for ($try = 0; $try -lt 1000; $try++) {
                if ($n -ge [long]::MaxValue) { break }
                $n++
                $target = [IO.Path]::Combine($folder, "$stem$n$extension")
                if ([IO.Path]::Exists($target)) { continue }
                [Threading.Monitor]::Enter($WtCancel.SyncRoot)
                try { if ($WtCancel.Value) { return @{ Error = 'canceled'; Temp = $temp } }; $WtCancel.Committed = $true } finally { [Threading.Monitor]::Exit($WtCancel.SyncRoot) }
                try { [IO.File]::Move($temp, $target); return @{ Path = $target; Number = $n } }
                catch [IO.IOException] { if (-not [IO.Path]::Exists($target)) { throw }; $WtCancel.Committed = $false }
            }
            $why = '비어 있는 파일 번호를 찾지 못했습니다.'
        } catch { $why = $_.Exception.GetBaseException().Message }
        @{ Error = $why; Temp = $temp }
    }
}

function Invoke-WtDataIo {
    param(
        [Parameter(Mandatory, Position = 0)][string]$Op,
        [object[]]$Arguments = @(),
        [string]$Key = 'data',
        [int]$TimeoutMs = $script:ioTimeoutMs,
        [ValidateSet('Empty', 'Default')][string]$Session = 'Empty',
        [string]$Where = '데이터 폴더',
        [switch]$Reserved
    )
    try { Invoke-WtWork -Script $script:io[$Op] -ArgumentList $Arguments -Key $Key -TimeoutMs $TimeoutMs -Session $Session -Reserved:$Reserved }
    catch [TimeoutException] {
        throw [IO.IOException]::new("${Where}가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인하세요.", $_.Exception)
    }
}

# .NET 메서드 하나를 화면 밖(스레드 풀)에서 부르고 정한 시간까지만 기다린다. 응답이 없으면 IOException. 예: (New-WtCall ([System.IO.File]) ReadAllText $p)
function Invoke-WtDataCall {
    param([Parameter(Mandatory, Position = 0)][Delegate]$Call, [string]$Key = 'data', [int]$TimeoutMs = $script:ioTimeoutMs, [string]$Where = '데이터 폴더')
    try { Invoke-WtWork -Call $Call -Key $Key -TimeoutMs $TimeoutMs }
    catch [TimeoutException] {
        throw [IO.IOException]::new("${Where}가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인하세요.", $_.Exception)
    }
}

<#
사용자가 받을 결과 파일 하나를 데이터 폴더가 아닌 곳에 새로 쓴다(예: 문서\작업계획서). 화면 밖에서 쓰고 끝나면 -OnDone을 부른다.
  이름은 <Stem><번호><Extension>이고 번호는 -After와 폴더에 있는 같은 이름의 가장 큰 번호 중 큰 것 + 1이다. 폴더가 없으면 만든다.
  있는 파일은 덮지 않는다($script:io.Output). 응답 없는 폴더는 $script:outputTimeoutMs까지만 기다린다.
  -OnDone이 받는 것: Path · Number · Error(실패한 이유, 되면 빈 글) · Late(옮기는 중에 답이 끊겨 늦게 생길 수 있음) · Context
  -WaitMs: 이만큼은 화면이 기다린다(로컬 폴더는 이 안에 끝나 중간 표시가 깜빡이지 않는다)
돌려주는 작업은 Wait-WtWork로 기다릴 수 있다. 시작하지 못했으면 -OnDone을 바로 부르고 돌려주는 것이 없다.
#>
$script:outputTimeoutMs = 30000
function Start-WtOutputFile {
    param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Stem, [Parameter(Mandatory)][string]$Extension, [long]$After = 0,
        [Parameter(Mandatory)][byte[]]$Bytes, [Parameter(Mandatory)][scriptblock]$OnDone, $Context, [int]$WaitMs = 0)
    $given = @{ OnDone = $OnDone; Context = $Context; Slow = "저장 폴더가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인하세요. ($Folder)" }
    if (-not [IO.Path]::IsPathFullyQualified($Folder)) { Complete-WtOutputFile $given '' 0 "저장 폴더의 전체 경로가 아닙니다. ($Folder)"; return }
    $key = Get-WtPathKey $Folder
    if (Test-WtWorkStuck $key) { Complete-WtOutputFile $given '' 0 $given.Slow; return }
    try {
        Start-WtWork -Script $script:io.Output -ArgumentList @($Folder, $Stem, $Extension, $After, $Bytes) -Key $key -TimeoutMs $script:outputTimeoutMs -Context $given -WaitMs $WaitMs -OnDone {
            param($w)
            $result = $w.Result
            if ($w.TimedOut) { Complete-WtOutputFile $w.Context '' 0 $w.Context.Slow ([bool]$w.Committed) }
            elseif ($w.State -ne 'done' -or -not $result) { Complete-WtOutputFile $w.Context '' 0 $(if ($w.Error) { $w.Error } else { '파일을 쓰지 못했습니다.' }) }
            elseif ($result.Error) { Complete-WtOutputFile $w.Context '' 0 "$($result.Error) (쓰다 만 임시 파일: $($result.Temp))" }
            else { Complete-WtOutputFile $w.Context $result.Path $result.Number '' }
        }
    } catch { Complete-WtOutputFile $given '' 0 $_.Exception.Message }
}
function Complete-WtOutputFile($Given, [string]$Path, [long]$Number, [string]$Why, [bool]$Late = $false) {
    [void](& $Given.OnDone ([pscustomobject]@{ Path = $Path; Number = $Number; Error = $Why; Late = $Late; Context = $Given.Context }))
}

function Set-WtAppRoot([string]$Path,[switch]$DeferPreparation) {
    Flush-WtDeferredWrites
    Reset-WtReadAction
    foreach ($preparation in $script:storePreparations.Values) { if ($preparation.Work) { Stop-WtWork $preparation.Work } }
    $script:appRoot = $Path
    $script:dataRoot = $null
    $script:storeTops = @{}
    $script:storeRead = @{}
    $script:compactStores = @{}
    $script:storeSession++
    $script:storePreparations = @{}
    $script:storeSerializers = @{}
    $script:preparationEnabled=$false
    $script:prepareLate=[bool]$DeferPreparation
    if (!$DeferPreparation) { Start-WtStorePreparation }
}

function Start-WtStorePreparation {
    if ($script:preparationEnabled) { return }
    $script:preparationEnabled=$true
    foreach ($name in $script:storePreparers.Keys) { Start-WtStoreRead $name }
}

function Register-WtStorePreparation {
    param([string]$Name, [Management.Automation.CommandInfo]$Prepare, [Management.Automation.CommandInfo[]]$Functions, $Context, [string]$CacheName)
    $script:storePreparers[$Name] = @{ Prepare = $Prepare; Functions = $Functions; Context = $Context; CacheName = $CacheName }
    if ($script:prepareLate -and $script:preparationEnabled -and !$script:storePreparations.ContainsKey($Name)) { Start-WtStoreRead $Name }
}

function Get-WtIconCachePath([string]$Key) {
    $dir=[IO.Path]::GetTempPath()
    if ($dir -notmatch '^[a-z]:[\\/]' -or [IO.DriveInfo]::new($dir).DriveType -notin 'Fixed','Ram') { return }
    $hash=[Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($Key)))
    [IO.Path]::Combine($dir,"worktool-icon-v1-$hash.bin")
}

function Read-WtIconCache([string]$Key) {
    try {
        $path=Get-WtIconCachePath $Key
        if (!$path) { return }
        $data=Invoke-WtDataCall (New-WtStoreReadCall 'cache/icon' $path -MaxBytes 65536) -Key 'local-icon' -TimeoutMs 30
        if ($data.Length -lt 54) { return }
        $bytes=[byte[]]::new($data.Length-32)
        [array]::Copy($data,32,$bytes,0,$bytes.Length)
        if ([Convert]::ToHexString($data,0,32) -ceq [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))) { return ,$bytes }
    } catch { }
}

function Write-WtIconCache([string]$Key,[byte[]]$Bytes) {
    try {
        $path=Get-WtIconCachePath $Key
        if (!$path) { return }
        $data=[byte[]]::new(32+$Bytes.Length)
        [Security.Cryptography.SHA256]::HashData($Bytes).CopyTo($data,0)
        $Bytes.CopyTo($data,32)
        [void](Start-WtWork -Session Empty -TimeoutMs 5000 -Key 'local-icon' -Script {
            param($path,$data)
            if ([IO.DirectoryInfo]::new([IO.Path]::GetDirectoryName($path)).Attributes -band [IO.FileAttributes]::ReparsePoint) { return }
            $tmp="$path.$([guid]::NewGuid().ToString('N'))"
            $stream=[IO.File]::Open($tmp,'CreateNew','Write','None')
            try { $stream.Write($data,0,$data.Length) } finally { $stream.Dispose() }
            [IO.File]::Move($tmp,$path,$true)
        } -ArgumentList $path,$data)
    } catch { }
}

function Save-WtShortcutIconFile([string]$AppDir, [scriptblock]$GetBytes, [string]$LocalDir = '') {
    $candidates = [Collections.Generic.List[string]]::new()
    if ($AppDir) {
        try {
            $fullApp = [IO.Path]::GetFullPath($AppDir)
            if ($fullApp -match '^[a-zA-Z]:[\\/]' -and [IO.DriveInfo]::new($fullApp).DriveType -in 'Fixed', 'Ram') {
                $useAppDir = Invoke-WtWork -Session Empty -TimeoutMs 1500 -Key 'local-icon' -Script {
                    param($dir)
                    -not ([IO.Directory]::Exists([IO.Path]::Combine($dir, 'core')) -and -not [IO.File]::Exists([IO.Path]::Combine($dir, 'WorkTool-Core.psm1')))
                } -ArgumentList $fullApp
                if ($useAppDir) { $candidates.Add([IO.Path]::Combine($fullApp, 'WorkTool.ico')) }
            }
        } catch { }
    }
    try {
        $fallbackRoot = if ($LocalDir) { $LocalDir } else {
            $localApp = [Environment]::GetFolderPath('LocalApplicationData')
            if ($localApp) { [IO.Path]::Combine($localApp, 'WorkTool', 'Icons') } else { '' }
        }
        if ($fallbackRoot) {
            $fullFallback = [IO.Path]::GetFullPath($fallbackRoot)
            if ($fullFallback -match '^[a-zA-Z]:[\\/]' -and [IO.DriveInfo]::new($fullFallback).DriveType -in 'Fixed', 'Ram') {
                $candidates.Add([IO.Path]::Combine($fullFallback, 'WorkTool.ico'))
            }
        }
    } catch { }
    if (-not $candidates.Count) { return $null }
    $bytes = $null
    foreach ($target in $candidates) {
        try {
            $existing = Invoke-WtWork -Call (New-WtCall ([IO.File]) Exists $target) -Key 'local-icon' -TimeoutMs 1500
            if ($existing) { return $target }
            if (-not $bytes) {
                $bytes = [byte[]](& $GetBytes)
                if (-not $bytes -or $bytes.Length -lt 22) { return $null }
            }
            $dir = [IO.Path]::GetDirectoryName($target)
            $ok = Invoke-WtWork -Session Empty -TimeoutMs 1500 -Key 'local-icon' -Script {
                param($dirPath, $filePath, $data)
                [void][IO.Directory]::CreateDirectory($dirPath)
                if ([IO.DirectoryInfo]::new($dirPath).Attributes -band [IO.FileAttributes]::ReparsePoint) { return $false }
                $created = $false
                try {
                    $stream = [IO.File]::Open($filePath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::Read)
                    $created = $true
                    try { $stream.Write($data, 0, $data.Length) } finally { $stream.Dispose() }
                    return $true
                } catch [IO.IOException] {
                    if ($created) { try { [IO.File]::Delete($filePath) } catch { }; return $false }
                    return [IO.File]::Exists($filePath)
                }
            } -ArgumentList $dir, $target, $bytes
            if ($ok) { return $target }
        } catch { continue }
    }
    $null
}
Export-ModuleMember -Function Read-WtIconCache, Write-WtIconCache, Save-WtShortcutIconFile

function Read-WtCacheFile([string]$Path) {
    try {
        $reader = [IO.StreamReader]::new($Path, [IO.FileStreamOptions]@{
            Mode = 'Open'; Access = 'Read'; Share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
        })
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $envelope = $text | ConvertFrom-Json -Depth 30 -DateKind String -AsHashtable
        if ($envelope.Format -ne 1 -or $envelope.Json -isnot [string]) { return $null }
        $bytes = [Text.Encoding]::UTF8.GetBytes($envelope.Json)
        $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes))
        if ($hash -cne $envelope.Hash) { return $null }
        $envelope.Json | ConvertFrom-Json -Depth 30 -DateKind String -AsHashtable
    }
    catch { $null }   # 다시 만들 수 있는 캐시는 저장 실패/종료 확인의 대상이 아니다.
}

function Write-WtCacheFile([string]$Path, $Value) {
    try {
        $payload = ConvertTo-Json -InputObject $Value -Depth 30 -Compress
        $hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($payload)))
        $json = ConvertTo-Json -InputObject @{ Format = 1; Json = $payload; Hash = $hash } -Depth 4 -Compress
        $tmp = "$Path.tmp"
        [IO.File]::WriteAllText($tmp, $json, [Text.UTF8Encoding]::new($false))
        [IO.File]::Move($tmp, $Path, $true)
    } catch { }   # 원본 저장소에는 닿지 않는다.
}

function Read-WtPreparedDocument([Delegate]$Reader) {
    try { $bytes = $Reader.Invoke() }
    catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] { return @{ Document = $null; Stamp = 'missing' } }
    $text = [Text.UTF8Encoding]::new($false, $true).GetString($bytes).TrimStart([char]0xFEFF)
    $doc = $text | ConvertFrom-Json -Depth 20 -DateKind String
    $cache = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
    if ($doc -is [pscustomobject] -and $doc.items -is [array]) {
        $parsed = [Text.Json.JsonDocument]::Parse($text)
        try {
            $i = 0
            foreach ($item in $parsed.RootElement.GetProperty('items').EnumerateArray()) {
                if ($null -ne $doc.items[$i]) { [void]$cache.TryAdd($doc.items[$i], $item.GetRawText()) }
                $i++
            }
        } finally { $parsed.Dispose() }
    }
    @{ Document = $doc; Serialization = $cache; Stamp = "$($bytes.Length)|$([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))" }
}

function ConvertTo-WtStoreDocumentJson($Document, $Cache, $Factory) {
    if ($Document -isnot [Collections.IDictionary] -or -not (@($Document.Keys) -ccontains 'items') -or $Document['items'] -isnot [array]) {
        return ConvertTo-Json -InputObject $Document -Depth 20
    }
    $top = [ordered]@{}
    foreach ($name in $Document.Keys) { if ($name -cne 'items') { $top[$name] = $Document[$name] } }
    $head = ConvertTo-Json -InputObject $top -Depth 20 -Compress
    $items = $Document['items']
    $plan = $Factory.Invoke($items, $Cache)
    $parts = $plan[0]
    foreach ($i in $plan[1]) {
        $item = $items[$i]
        $part = if ($item -is [Text.Json.JsonElement]) { $item.GetRawText() }
            else { ConvertTo-Json -InputObject $item -Depth 18 -Compress }
        [void]$Cache.TryAdd($item, $part)
        $parts[$i] = $part
    }
    $head.Substring(0, $head.Length - 1) + ',"items":[' + [string]::Join(',', $parts) + ']}'
}

function Get-WtStoreJsonPartsFactory {
    if ($script:jsonPartsFactory) { return $script:jsonPartsFactory }
    $e = [Linq.Expressions.Expression]
    $newExpression = $e.GetMethod('New', [type[]]@([Reflection.ConstructorInfo], [Collections.Generic.IEnumerable[Linq.Expressions.Expression]])).CreateDelegate(
        [Func[Reflection.ConstructorInfo, Collections.Generic.IEnumerable[Linq.Expressions.Expression], Linq.Expressions.NewExpression]])
    $items = $e::Parameter([object[]], 'items'); $cache = $e::Parameter([Runtime.CompilerServices.ConditionalWeakTable[object, object]], 'cache')
    $i = $e::Variable([int], 'i'); $part = $e::Variable([object], 'part'); $parts = $e::Variable([string[]], 'parts')
    $missing = $e::Variable([Collections.Generic.List[int]], 'missing'); $item = $e::ArrayIndex($items, $i)
    $target = $e::ArrayAccess($parts, [Linq.Expressions.Expression[]]@($i)); $done = $e::Label()
    $step = $e::IfThenElse($e::Equal($item, $e::Constant($null, [object])),
        $e::Block([Linq.Expressions.Expression[]]@($e::Assign($target, $e::Constant('null')), $e::Empty())),
        $e::IfThenElse($e::Call($cache, [Runtime.CompilerServices.ConditionalWeakTable[object, object]].GetMethod('TryGetValue'), [Linq.Expressions.Expression[]]@($item, $part)),
            $e::Block([Linq.Expressions.Expression[]]@($e::Assign($target, $e::Convert($part, [string])), $e::Empty())),
            $e::Call($missing, [Collections.Generic.List[int]].GetMethod('Add'), [Linq.Expressions.Expression[]]@($i))))
    $loop = $e::Loop($e::IfThenElse($e::LessThan($i, $e::ArrayLength($items)),
        $e::Block([Linq.Expressions.Expression[]]@($step, $e::PostIncrementAssign($i), $e::Empty())), $e::Break($done)), $done)
    $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($i, $part, $parts, $missing), [Linq.Expressions.Expression[]]@(
        $e::Assign($parts, $e::NewArrayBounds([string], [Linq.Expressions.Expression[]]@($e::ArrayLength($items)))),
        $e::Assign($missing, $newExpression.Invoke([Collections.Generic.List[int]].GetConstructor([type[]]@()), [Linq.Expressions.Expression[]]@())), $loop,
        $e::NewArrayInit([object], [Linq.Expressions.Expression[]]@($parts, $e::Call($missing, [Collections.Generic.List[int]].GetMethod('ToArray'))))))
    $script:jsonPartsFactory = $e::Lambda([Func[object[], Runtime.CompilerServices.ConditionalWeakTable[object, object], object[]]], $body, [Linq.Expressions.ParameterExpression[]]@($items, $cache)).Compile()
    $script:jsonPartsFactory
}

function Start-WtStoreRead([string]$Name) {
    $spec = $script:storePreparers[$Name]
    $path = Get-WtStorePath $Name
    $cachePath = if ($spec.CacheName) { Get-WtStorePath $spec.CacheName } else { '' }
    try {
        $ready = [Collections.Concurrent.ConcurrentQueue[object]]::new()
        $functions = @($spec.Functions) + @($spec.Prepare) + @(Get-Command Read-WtPreparedDocument, Read-WtCacheFile)
        $signal=[Threading.ManualResetEventSlim]::new()
        $reader=New-WtStoreReadCall $Name $path
        $work = Start-WtWork -Script {
            param($reader, $prepare, $context, $cachePath, $ready, $signal)
            try { $read = Read-WtPreparedDocument $reader }
            catch { $signal.Set(); throw }
            $ready.Enqueue(@{ Document = $read.Document; Serialization = $read.Serialization; Stamp = $read.Stamp })
            $signal.Set()
            $cache = if ($cachePath) { Read-WtCacheFile $cachePath } else { $null }
            $read.Value = & $prepare $read.Document $cache $context
            $read
        } -ArgumentList $reader, $spec.Prepare.Name, $spec.Context, $cachePath, $ready, $signal -Functions $functions -Session Default
        $script:storePreparations[$Name] = @{ Work = $work; Signal=$signal; Used = $false; Value = $null; Stamp = $null; Ready = $ready; Read = $null }
    } catch { }   # 준비가 실패하면 보통 읽기가 기존 오류 표시 경로로 알린다.
}

function Get-WtPreparedRead($Preparation) {
    if (-not $Preparation -or $Preparation.Work.State -ne 'running') { return $null }
    if ($null -eq $Preparation.Read) {
        if (!$Preparation.Signal.IsSet) { [void]$Preparation.Signal.Wait(50) }
        $read = $null
        if ($Preparation.Ready.TryDequeue([ref]$read)) { $Preparation.Read = $read }
    }
    $Preparation.Read
}

function Get-WtStorePreparation([string]$Name) {
    $p = $script:storePreparations[$Name]
    if (-not $p) { return $null }
    if ($p.Work) {
        [void](Wait-WtWork $p.Work -Milliseconds 0)
        if (-not $p.Work.Finished -or $p.Work.State -ne 'done') { return $null }
        $p.Value = $p.Work.Result.Value
        $p.Stamp = $p.Work.Result.Stamp
    }
    $p
}

function Get-WtAppRoot { $script:appRoot }

function Open-WtDataLock {
    $path = Join-Path (Get-WtDataRoot) '.worktool.lock'
    try { Invoke-WtDataIo Lock -Arguments $path -Reserved }
    catch {
        if ($_.Exception.InnerException -is [TimeoutException]) { throw }
        throw '같은 데이터 폴더를 사용하는 WorkTool이 실행 중이거나 폴더를 잠글 수 없습니다. 기존 창·트레이를 확인하세요.'
    }
}

function Write-WtErrorLog([string]$Where, [string]$Text) {
    try { Invoke-WtDataIo Log -Arguments (Join-Path (Get-WtDataRoot) 'logs'), "$([datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')) [$Where]`r`n$Text`r`n`r`n" } catch { }
}

function Close-WtDataLock($Lock) {
    if (-not $Lock) { return }
    try { [void](Invoke-WtDataIo Unlock -Arguments (, $Lock) -TimeoutMs 2000 -Reserved) } catch { }
}

function Get-WtDataRoot {
    if ($script:dataRoot) { return $script:dataRoot }
    $line = $null
    if ($script:appRoot) {
        $override = Join-Path $script:appRoot 'datapath.txt'
        try { $line = @((Invoke-WtDataCall (New-WtCall ([IO.File]) ReadAllText $override) -Key (Get-WtPathKey $override) -Where '앱 폴더') -split "\r?\n", 2)[0] }
        catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] { $line = $null }
    }
    $path = if ($line -and $line.Trim()) { [Environment]::ExpandEnvironmentVariables($line.Trim()) } else { $null }
    if (-not $path) {
        $docs = [Environment]::GetFolderPath('MyDocuments', 'DoNotVerify')
        if (-not $docs) { $docs = $HOME }
        $path = Join-Path $docs 'WorkTool'
    }
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
    [void](Invoke-WtDataCall (New-WtCall ([IO.Directory]) CreateDirectory $full))
    $script:dataRoot = $full
    $script:dataRoot
}

function Read-WtJsonFile([string]$Path) {
    $text = Read-WtJsonText $Path
    if ($null -eq $text) { return $null }
    $text | ConvertFrom-Json -Depth 20 -DateKind String
}

function Read-WtJsonText([string]$Path) {
    $pending = Get-WtDataWritePending $Path
    if ($pending) {
        if ($null -ne $pending.Document) {
            if ($script:compactStores[$Path]) {
                return ConvertTo-WtStoreDocumentJson $pending.Document ([Runtime.CompilerServices.ConditionalWeakTable[object,object]]::new()) (Get-WtStoreJsonPartsFactory)
            }
            return ConvertTo-Json -InputObject $pending.Document -Depth 20
        }
        return [string]$pending.Json
    }
    try { Read-WtTextFromBytes (Invoke-WtDataCall (New-WtStoreReadCall '' $Path)) }
    catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] { $null }
}

<#
JSON 파일 하나를 바꿔치기로 쓴다. 직전 파일은 <파일>.bak. 저장 통로에 넣고 $script:writeWaitMs까지만 기다린다.
들어온 순간 받아들인 내용이다(버전을 받는다). 그 버전은 파일에 쓰였다고 확인되거나(저장됨), 실패하면 앱이 가지고 있다가
다시 시도하거나 사용자가 버리기를 고를 때까지 둔다 — 둘 중 하나로만 끝난다. 그래서 쓰기 실패로는 예외를 올리지 않는다.
  바로 실패 · 쓰기 시작 실패 · 늦은 실패 모두 같은 길(Set-WtDataWriteFailed)로 남는다. 실패는 한 번 알리고, 셸이 끝내기 전에 묻는다.
  기다리는 시간은 화면이 얼마나 기다릴지만 정한다. 저장 상태(저장됨 · 쓰는 중 · 실패)는 Get-WtDataWriteStatus가 버전으로 정한다
#>
function Write-WtJsonFile([string]$Path, $Data, [switch]$Background, [switch]$Deferred) {
    if ($Background -or ($Deferred -and $Data -is [Collections.IDictionary] -and $Data.Contains('items'))) {
        [void](Submit-WtDataWrite $Path -Document $Data -Deferred:$Deferred)
        return
    }
    $json = if ($script:compactStores[$Path]) {
        ConvertTo-WtStoreDocumentJson $Data ([Runtime.CompilerServices.ConditionalWeakTable[object,object]]::new()) (Get-WtStoreJsonPartsFactory)
    } else { ConvertTo-Json -InputObject $Data -Depth 20 }
    $entry = Submit-WtDataWrite $Path $json -Deferred:$Deferred
    if (!$Deferred) { Wait-WtDataWrite $entry $script:writeWaitMs }
}

function Invoke-WtQueuedStoreWrite {
    param([Parameter(Mandatory)][scriptblock]$Action, [object[]]$ArgumentList = @())
    $previousWait = $script:writeWaitMs
    try { $script:writeWaitMs = 0; & $Action @ArgumentList }
    finally { $script:writeWaitMs = $previousWait }
}

# ---- 저장 통로

function Test-WtLargeDataText([string]$Text) { $Text.Length -ge 65536 }

function Invoke-WtFileRetry([scriptblock]$Action) {
    $delays = 15, 30, 60, 120
    for ($i = 0; ; $i++) {
        try { & $Action; return }
        catch [IO.IOException] {
            if ($_.Exception.GetBaseException().HResult -notin 0x80070020, 0x80070021 -or $i -ge $delays.Count) { throw }
            [Threading.Thread]::Sleep($delays[$i])
        }
    }
}

function Write-WtDataFile([string]$Path, [string]$Json, [bool]$Fingerprint = $true, [bool]$Nested = $false) {
    $tmp = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Path), "~$([guid]::NewGuid().ToString('N')).tmp")
    if ($Nested) {
        $folder = [IO.DirectoryInfo]::new([IO.Path]::GetDirectoryName($Path))
        if ($folder.LinkTarget -or ($folder.Exists -and $folder.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw '연결된 폴더는 사용할 수 없습니다.' }
        foreach ($leaf in $Path, $tmp, "$Path.bak") {
            if ([IO.FileInfo]::new($leaf).LinkTarget) { throw '연결된 파일은 사용할 수 없습니다.' }
        }
        [void][IO.Directory]::CreateDirectory($folder.FullName)
    }
    $stage = '임시 파일 쓰기'
    try {
        if ($Fingerprint) {
            $bytes = [Text.UTF8Encoding]::new($false).GetBytes($Json)
            Invoke-WtFileRetry { [IO.File]::WriteAllBytes($tmp, $bytes) }
            $stage = '지문 계산'
            $stamp = "$($bytes.Length)|$([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))"
        } elseif (Test-WtLargeDataText $Json) {
            Invoke-WtFileRetry { Microsoft.PowerShell.Management\Set-Content -LiteralPath $tmp -Value $Json -NoNewline -Encoding utf8NoBOM -ErrorAction Stop }
        } else {
            Invoke-WtFileRetry { [IO.File]::WriteAllText($tmp, $Json, [Text.UTF8Encoding]::new($false)) }
        }
        if ([IO.Path]::Exists($Path)) {
            $stage = 'Replace'
            Invoke-WtFileRetry {
                try {
                    $root = [IO.Path]::GetDirectoryName($Path)
                    if ($Nested) { $root = [IO.Path]::GetDirectoryName($root) }
                    $copy = [IO.Path]::Combine($root, 'backup', "$([datetime]::Today.ToString('dd'))일", [IO.Path]::GetRelativePath($root, $Path))
                    if ($Path -notlike '*-cache.json' -and [IO.File]::GetLastWriteTime($copy).Date -ne [datetime]::Today) {
                        [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($copy))
                        [IO.File]::Copy($Path, $copy, $true)
                        [IO.File]::SetLastWriteTime($copy, [datetime]::Now)
                    }
                } catch { }
                [IO.File]::Replace($tmp, $Path, "$Path.bak")
            }
        } else {
            $stage = 'Move'
            Invoke-WtFileRetry { [IO.File]::Move($tmp, $Path) }
        }
    } catch {
        $failure = $_.Exception.GetBaseException()
        $failure.Data['WtWriteStage'] = "$stage ($([IO.Path]::GetFileName($tmp)))"
        try { Invoke-WtFileRetry { [IO.File]::Delete($tmp) } }
        catch { $failure.Data['WtCleanupError'] = $_.Exception.GetBaseException().Message }
        throw
    }
    if ($Fingerprint) { $stamp }
}

$script:writeJob = { param($p, $json, [bool]$fingerprint = $true, [bool]$nested = $false) Write-WtDataFile $p $json -Fingerprint:$fingerprint -Nested:$nested }

function Get-WtDataFileRecord([string]$Path) {
    $k = $Path.ToLowerInvariant()
    if (-not $script:writeFiles.ContainsKey($k)) {
        $script:writeFiles[$k] = @{ Path = $Path; Version = 0; Accepted = $null; Confirmed = 0; Failed = $null; LastError = $null; Told = $false }
    }
    $script:writeFiles[$k]
}

function Submit-WtDataWrite([string]$Path, [string]$Json, $Document = $null, [switch]$Deferred) {
    Reset-WtReadAction
    $rec = Get-WtDataFileRecord $Path
    for ($i = $script:writeQueue.Count - 1; $i -ge 0; $i--) {
        if ($script:writeQueue[$i].Path -ieq $Path) { $script:writeQueue[$i].State = 'superseded'; $script:writeQueue.RemoveAt($i) }
    }
    $rec.Version++
    $entry = @{ Deferred=[bool]$Deferred; Path = $Path; Json = $Json; Document = $Document; ContentStamp = $null; Version = $rec.Version; State = 'queued'; Work = $null; Exception = $null; Watch = [Diagnostics.Stopwatch]::StartNew() }
    $entry.Nested = $script:dataRoot -and $Path.StartsWith($script:dataRoot + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase) -and
        [IO.Path]::GetDirectoryName($Path) -ine $script:dataRoot
    $rec.Accepted = $entry
    $rec.Failed = $null   # 실패로 남아 있던 앞 내용은 이 내용이 담고 있다. 이 쓰기도 실패하면 이 내용이 남는다
    $script:writeQueue.Add($entry)
    Start-WtDataWriteNext
    $entry
}

function Flush-WtDeferredWrites {
    if ($script:deferTimer) { $script:deferTimer.Stop() }
    $last=if ($script:writeCurrent.Deferred) { $script:writeCurrent }
    foreach ($entry in $script:writeQueue) {
        if ($entry.Deferred) { $last=$entry; $entry.Deferred=$false }
    }
    Start-WtDataWriteNext
    if ($last) { Wait-WtDataWrite $last $script:writeWaitMs }
}

function Set-WtWriteTimer([int]$Milliseconds) {
    if (!$script:deferTimer) {
        if (!('System.Windows.Threading.DispatcherTimer' -as [type])) { return }
        $script:deferTimer=[Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::Background)
        $script:deferTimer.Add_Tick({ param($s,$e) $s.Stop(); Start-WtDataWriteNext })
    }
    $script:deferTimer.Stop()
    $script:deferTimer.Interval=[timespan]::FromMilliseconds([math]::Max(1,$Milliseconds))
    $script:deferTimer.Start()
}

function Start-WtDataWriteNext {
    while (-not $script:writeCurrent -and $script:writeQueue.Count) {
        $slot=0
        while ($slot -lt $script:writeQueue.Count) {
            $entry=$script:writeQueue[$slot]
            if (!$entry.Deferred -or $entry.Watch.ElapsedMilliseconds -ge 200) { break }
            $slot++
        }
        if ($slot -eq $script:writeQueue.Count) {
            Set-WtWriteTimer (200-$script:writeQueue[0].Watch.ElapsedMilliseconds)
            return
        }
        $script:writeQueue.RemoveAt($slot)
        $entry.State = 'writing'
        try {
            $script:writeCurrent = $entry
            if (-not $script:writeFunctions) { $script:writeFunctions = @(Get-Command Write-WtDataFile, Invoke-WtFileRetry, Test-WtLargeDataText, ConvertTo-WtStoreDocumentJson) }
            if ($null -ne $entry.Document) {
                $key = $entry.Path.ToLowerInvariant()
                if (-not $script:storeSerializers.ContainsKey($key)) { $script:storeSerializers[$key] = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new() }
                $text = "param(`$p, `$doc, `$cache, `$factory, `$nested)`n`$json = ConvertTo-WtStoreDocumentJson `$doc `$cache `$factory`n& {`n$($script:writeJob.ToString())`n} `$p `$json `$true `$nested"
                $entry.Work = Start-WtWork -Script $text -ArgumentList $entry.Path, $entry.Document, $script:storeSerializers[$key], (Get-WtStoreJsonPartsFactory), $entry.Nested -Functions $script:writeFunctions -Session Default -Reserved `
                    -Context $entry -OnDone { param($w) Complete-WtDataWrite $w }
            } else {
                $entry.Work = Start-WtWork -Script $script:writeJob -ArgumentList $entry.Path, $entry.Json, $false, $entry.Nested -Functions $script:writeFunctions -Session $(if (Test-WtLargeDataText $entry.Json) { 'Default' } else { 'Empty' }) -Reserved `
                    -Context $entry -OnDone { param($w) Complete-WtDataWrite $w }
            }
        } catch {
            $script:writeCurrent = $null
            Set-WtDataWriteFailed $entry $_.Exception
        }
    }
}
$script:writeFunctions = $null

function Complete-WtDataWrite($Work) {
    Reset-WtReadAction
    $entry = $Work.Context
    if ([object]::ReferenceEquals($script:writeCurrent, $entry)) { $script:writeCurrent = $null }
    if ($Work.State -eq 'done') {
        $entry.State = 'done'
        if ($null -ne $entry.Document) { $entry.ContentStamp = [string]$Work.Result }
        $rec = Get-WtDataFileRecord $entry.Path
        if ($entry.Version -gt $rec.Confirmed) { $rec.Confirmed = $entry.Version }
        Update-WtDataFileState $rec
    } else {
        Set-WtDataWriteFailed $entry $(if ($Work.Exception) { $Work.Exception } else { [IO.IOException]::new("저장하지 못했습니다. $($Work.Error)") })
    }
    Start-WtDataWriteNext
}

function Set-WtDataWriteFailed($Entry, [Exception]$Exception) {
    $Entry.State = 'failed'
    $Entry.Exception = $Exception
    $rec = Get-WtDataFileRecord $Entry.Path
    $rec.LastError = $Exception
    Update-WtDataFileState $rec
    $stage = $Exception.Data['WtWriteStage'] ?? '저장 준비'
    $reason = "0x$($Exception.HResult.ToString('X8')) $($Exception.Message)"
    if ($Exception.Data['WtCleanupError']) { $reason += " (임시 파일 정리 실패: $($Exception.Data['WtCleanupError']))" }
    Write-WtErrorLog "저장 $($Entry.Path) · $stage" $reason
}

function Update-WtDataFileState($Rec) {
    $acc = $Rec.Accepted
    $flying = Get-WtDataWriteFlying $Rec.Path
    if (-not $acc -or $acc.Version -le $Rec.Confirmed) { $Rec.Failed = $null }
    elseif ($flying -and $flying.Version -ge $acc.Version) { $Rec.Failed = $null }   # 그 내용(이나 더 새 내용)을 쓰는 중이다
    elseif (-not $Rec.Failed -or $Rec.Failed.Version -lt $acc.Version) {
        $Rec.Failed = @{ Path = $acc.Path; Json = $acc.Json; Document = $acc.Document; Version = $acc.Version
            Exception = if ($acc.Exception) { $acc.Exception } elseif ($Rec.LastError) { $Rec.LastError } else { [IO.IOException]::new('저장하지 못했습니다.') } }
    }
    $tell = $false
    if ($Rec.Failed) { if (-not $Rec.Told) { $tell = $true; $Rec.Told = $true } }
    elseif (-not $flying) { $Rec.Told = $false }
    Invoke-WtDataWriteHandlers $Rec $tell
}
function Get-WtDataWriteFlying([string]$Path) {
    for ($i = $script:writeQueue.Count - 1; $i -ge 0; $i--) { if ($script:writeQueue[$i].Path -ieq $Path) { return $script:writeQueue[$i] } }
    if ($script:writeCurrent -and $script:writeCurrent.Path -ieq $Path) { return $script:writeCurrent }
    $null
}

function Wait-WtDataWrite($Entry, [int]$Milliseconds) {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($Entry.State -eq 'queued' -or $Entry.State -eq 'writing') {
        $left = $Milliseconds - $watch.ElapsedMilliseconds
        if ($left -le 0) { break }
        $current = $script:writeCurrent
        if (-not $current) { break }
        if (-not [object]::ReferenceEquals($current, $Entry) -and $current.Watch.ElapsedMilliseconds -ge $Milliseconds) { break }
        [void](Wait-WtWork $current.Work -Milliseconds $left)
        if (-not $current.Work.Finished) { break }
    }
}

function Get-WtDataWritePending([string]$Path) {
    $flying = Get-WtDataWriteFlying $Path
    if ($flying) { return $flying }
    $k = $Path.ToLowerInvariant()
    if ($script:writeFiles.ContainsKey($k)) { return $script:writeFiles[$k].Failed }
    $null
}

<#
파일 하나의 저장 상태. 시간이 아니라 버전으로 정한다.
  State: saved(받아들인 내용이 파일에 쓰였다) · writing(쓰는 중이거나 차례를 기다림) · failed(쓰지 못한 내용을 앱이 가지고 있음)
  Message: failed일 때 이유
#>
function Get-WtDataWriteStatus([string]$Path) {
    if (Get-WtDataWriteFlying $Path) { return [pscustomobject]@{ State = 'writing'; Message = '' } }
    $k = $Path.ToLowerInvariant()
    $failed = if ($script:writeFiles.ContainsKey($k)) { $script:writeFiles[$k].Failed } else { $null }
    if ($failed) { return [pscustomobject]@{ State = 'failed'; Message = [string]$failed.Exception.Message } }
    [pscustomobject]@{ State = 'saved'; Message = '' }
}

function Get-WtDataUnsaved {
    foreach ($rec in @($script:writeFiles.Values)) {
        if ($rec.Failed -and -not (Get-WtDataWriteFlying $rec.Path)) {
            [pscustomobject]@{ Path = $rec.Path; Name = [IO.Path]::GetFileName($rec.Path); Message = [string]$rec.Failed.Exception.Message }
        }
    }
}

function Resume-WtDataWrites([string]$Path = '') {
    $entries = foreach ($rec in @($script:writeFiles.Values)) {
        if (-not $rec.Failed -or ($Path -and $rec.Path -ine $Path) -or (Get-WtDataWriteFlying $rec.Path)) { continue }
        Submit-WtDataWrite $rec.Path $rec.Failed.Json -Document $rec.Failed.Document
    }
    foreach ($e in @($entries)) { Wait-WtDataWrite $e $script:writeWaitMs }
}

function Test-WtDataWriting {
    if (!$script:writeCurrent -and $script:writeQueue.Count -and $script:writeQueue[0].Watch.ElapsedMilliseconds -ge 200) { Start-WtDataWriteNext }
    [bool]($script:writeCurrent -or $script:writeQueue.Count)
}

function Stop-WtDataWrites {
    if ($script:deferTimer) { $script:deferTimer.Stop() }
    Reset-WtReadAction
    foreach ($e in $script:writeQueue) { $e.State = 'dropped' }
    $script:writeQueue.Clear()
    if ($script:writeCurrent) {
        $script:writeCurrent.State = 'dropped'
        Stop-WtWork $script:writeCurrent.Work
        $script:writeCurrent = $null
    }
    foreach ($rec in @($script:writeFiles.Values)) { $rec.Failed = $null; $rec.Accepted = $null }
}

function Get-WtDataWriteState {
    $current = $script:writeCurrent
    $ms = if ($current) { $current.Watch.ElapsedMilliseconds } else { 0 }
    [pscustomobject]@{ Count = $script:writeQueue.Count + [int][bool]$current; Slow = $ms -ge $script:writeSlowMs; Seconds = [int][Math]::Floor($ms / 1000) }
}

function Register-WtDataWriteHandler([scriptblock]$Handler) { $script:writeHandlers.Add($Handler) }

function Invoke-WtDataWriteHandlers($Rec, [bool]$Tell) {
    if (-not $script:writeHandlers.Count -and -not $Tell) { return }
    $type = 'System.Windows.Threading.Dispatcher' -as [type]
    $dispatcher = if ($type) { [Windows.Threading.Dispatcher]::FromThread([Threading.Thread]::CurrentThread) } else { $null }
    if (-not $dispatcher) { return }
    $script:writeNotices.Add(@{ Path = $Rec.Path; Tell = $Tell; Message = if ($Rec.Failed) { [string]$Rec.Failed.Exception.Message } else { '' } })
    if ($script:writeNoticeQueued) { return }
    $script:writeNoticeQueued = $true
    [void]$dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Send-WtDataWriteNotices })
}

function Send-WtDataWriteNotices {
    $script:writeNoticeQueued = $false
    $list = @($script:writeNotices.ToArray()); $script:writeNotices.Clear()
    foreach ($n in $list) {
        if ($n.Tell) {
            $name = [IO.Path]::GetFileName($n.Path)
            try { Show-WtMessage "데이터 폴더에 저장하지 못했습니다 ($name).`n$($n.Message)`n`n그 내용은 앱이 가지고 있습니다. 다시 저장하거나(메모는 Ctrl+S), 끝낼 때 다시 시도할지 묻습니다." 'WorkTool' 'Warning' } catch { }
        }
        $state = (Get-WtDataWriteStatus $n.Path).State
        foreach ($h in @($script:writeHandlers)) { try { [void](& $h $n.Path $state) } catch { } }
    }
}
$script:writeNotices = [Collections.Generic.List[object]]::new()
$script:writeNoticeQueued = $false
$script:writeFiles = @{}
$script:storeTops = @{}          # 저장소 파일마다 마지막으로 읽은(쓴) 맨 위 키. Write-WtStore가 같이 쓴다
$script:storeRead = @{}          # 저장소 파일마다 읽은 결과 (Set-WtStoreRead)
$script:storeGeneration = 0

function Assert-WtDataName([string]$Name) {
    if ([string]::IsNullOrWhiteSpace($Name) -or $Name -match '[<>:"/\\|?*\x00-\x1f]|[ .]\z' -or
        $Name -match '^(con|prn|aux|nul|clock\$|conin\$|conout\$|com[1-9¹²³]|lpt[1-9¹²³]) *(\.|$)') {
        throw '파일 이름을 사용할 수 없습니다.'
    }
}

function Get-WtStorePath {
    param([Parameter(Mandatory)][ValidatePattern('\A[a-z0-9-]+(/[a-z0-9-]+)?\z', Options='IgnoreCase, CultureInvariant')][string]$Name)
    foreach ($part in $Name.Split('/')) { Assert-WtDataName $part }
    [IO.Path]::GetFullPath([IO.Path]::Combine((Get-WtDataRoot), "$Name.json"))
}

function Test-WtStore([string]$Name) {
    $path = Get-WtStorePath $Name
    if (Get-WtDataWritePending $path) { return $true }
    Invoke-WtDataCall (New-WtCall ([IO.Path]) Exists $path)
}

function Get-WtDataFolder {
    param([Parameter(Mandatory)][ValidatePattern('\A[a-z0-9-]+(?:/[a-z0-9-]+|/[0-9]{6,}/removed)?\z', Options='IgnoreCase, CultureInvariant')][string]$Name, [switch]$Create)
    foreach ($part in $Name.Split('/')) { Assert-WtDataName $part }
    $path = [IO.Path]::GetFullPath([IO.Path]::Combine((Get-WtDataRoot), $Name))
    if ($Create) { [void](Invoke-WtDataIo DataFile -Arguments @('folder', (Get-WtDataRoot), $path)) }
    $path
}

function Start-WtDataFile {
    [CmdletBinding(DefaultParameterSetName='Copy')]
    param([Parameter(Mandatory)][string]$Folder, [Parameter(Mandatory)][string]$Name,
        [Parameter(Mandatory,ParameterSetName='Copy')][string]$Source,
        [Parameter(Mandatory,ParameterSetName='Write')][byte[]]$Bytes,
        [long]$Limit=100MB, [Parameter(Mandatory)][scriptblock]$OnDone)
    try {
        Assert-WtDataName $Name
        $dir = Get-WtDataFolder $Folder
        $op = $PSCmdlet.ParameterSetName.ToLowerInvariant()
        $arguments = @($op, (Get-WtDataRoot), $dir, $Name, $Source, $Bytes, $Limit)
        [void](Start-WtWork -Script $script:io.DataFile -ArgumentList $arguments -Key 'data-file' -Context $OnDone -OnDone {
            param($job)
            $ok = $job.State -eq 'done'
            & $job.Context @{Success=$ok; Name=$job.Result.name; Size=$job.Result.size; Error=$job.Error}
        })
    } catch { & $OnDone @{Success=$false; Name=$Name; Size=0; Error=$_.Exception.Message} }
}
Export-ModuleMember -Function Start-WtDataFile

function Copy-WtDataFile([string]$Folder, [string]$Source, [long]$Limit) {
    $name = [IO.Path]::GetFileName($Source)
    Assert-WtDataName $name
    Invoke-WtDataIo DataFile -Arguments @('copy', (Get-WtDataRoot), (Get-WtDataFolder $Folder), $name, $Source, $null, $Limit)
}

function Write-WtDataText([string]$Folder, [string]$Name, [string]$Text) {
    Assert-WtDataName $Name
    $enc = [Text.UTF8Encoding]::new($true)
    [byte[]]$bytes = $enc.GetPreamble() + $enc.GetBytes($Text)
    Invoke-WtDataIo DataFile -Arguments @('write', (Get-WtDataRoot), (Get-WtDataFolder $Folder), $Name, $null, $bytes)
}

function Move-WtDataFile([string]$Folder, [string]$Name, [string]$Destination, [string]$NewName = $Name) {
    Assert-WtDataName $Name
    Assert-WtDataName $NewName
    $source = [IO.Path]::Combine((Get-WtDataFolder $Folder), $Name)
    (Invoke-WtDataIo DataFile -Arguments @('move', (Get-WtDataRoot), (Get-WtDataFolder $Destination), $NewName, $source)).name
}

function Get-WtDataStoreFiles([string]$Folder) {
    $dir = Get-WtDataFolder $Folder
    foreach ($path in (Invoke-WtDataIo DataFile -Arguments @('list', (Get-WtDataRoot), $dir))) { [IO.Path]::GetFileName($path) }
}

function Get-WtDataFilePath([string]$Folder, [string]$Name) {
    Assert-WtDataName $Name
    [IO.Path]::Combine((Get-WtDataFolder $Folder), $Name)
}

function Write-WtDataPng([string]$Folder, [byte[]]$Bytes, [string]$Name) {
    if ($Name -and $Bytes.Length -gt 100MB) { throw '그림은 100MB까지 저장할 수 있습니다.' }
    if (!$Name -and (!$Bytes.Length -or $Bytes.Length -gt 64MB)) { throw '그림은 64MB까지 저장할 수 있습니다.' }
    if (!$Bytes.Length) { throw '그림 내용이 없습니다.' }
    $dir = Get-WtDataFolder $Folder
    if ($Name) {
        Assert-WtDataName $Name
        if ([IO.Path]::GetExtension($Name) -ine '.png') { throw '그림 파일 이름에는 png 확장자가 필요합니다.' }
        $saved = Invoke-WtDataIo DataFile -Arguments @('write', (Get-WtDataRoot), $dir, $Name, $null, $Bytes)
        return "$Folder/$($saved.name)"
    }
    if ($Folder.Contains('/')) { [void](Get-WtDataFolder $Folder -Create) }
    $stem = [datetime]::Now.ToString('yyyyMMdd-HHmmss-', [Globalization.CultureInfo]::InvariantCulture)
    $saved = Invoke-WtDataIo Output -Arguments @($dir, $stem, '.png', 0, $Bytes) -Where '그림 폴더'
    if (-not $saved.Path) { throw "그림을 저장하지 못했습니다. $($saved.Error)" }
    "$Folder/$([IO.Path]::GetFileName($saved.Path))"
}

function Read-WtTextFromBytes([byte[]]$Bytes) {
    $ms = [IO.MemoryStream]::new($Bytes, $false)
    $sr = [IO.StreamReader]::new($ms, [Text.Encoding]::UTF8, $true)
    try { $sr.ReadToEnd() } finally { $sr.Dispose(); $ms.Dispose() }
}

function New-WtStoreReadCall([string]$Name, [string]$Path, [long]$MaxBytes=0) {
    if (!$script:storeFileReader) {
        $e = [Linq.Expressions.Expression]
        $folder = $e::Parameter([IO.DirectoryInfo], 'folder')
        $file = $e::Parameter([IO.FileInfo], 'file')
        $limit = $e::Parameter([long], 'limit')
        $nested = $e::NotEqual($folder, $e::Constant($null, [IO.DirectoryInfo]))
        $steps = [Collections.Generic.List[Linq.Expressions.Expression]]::new()
        $newError = $e.GetMethod('New',[type[]]@([Reflection.ConstructorInfo],[Linq.Expressions.Expression[]]))
        foreach ($part in $folder,$file) {
            $linked = $e::NotEqual($e::Property($part,'LinkTarget'), $e::Constant($null,[string]))
            $attributes = $e::Convert($e::Property($part,'Attributes'),[int])
            $mask = $e::And($attributes,$e::Constant([int][IO.FileAttributes]::ReparsePoint))
            $reparse = $e::AndAlso($e::NotEqual($attributes,$e::Constant(-1)), $e::NotEqual($mask,$e::Constant(0)))
            $message = if ($part -eq $folder) { '연결된 폴더는 사용할 수 없습니다.' } else { '연결된 파일은 사용할 수 없습니다.' }
            $errorValue = $newError.Invoke($null,@([IO.IOException].GetConstructor([type[]]@([string])),[Linq.Expressions.Expression[]]@($e::Constant($message))))
            $steps.Add($e::IfThen($e::AndAlso($nested,$e::OrElse($linked,$reparse)),$e::Throw($errorValue)))
        }
        $stream = $e::Variable([IO.FileStream], 'stream')
        $bytes = $e::Variable([byte[]], 'bytes')
        $share = [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete
        $open = [IO.File].GetMethod('Open',[type[]]@([string],[IO.FileMode],[IO.FileAccess],[IO.FileShare]))
        $steps.Add($e::Assign($stream,$e::Call($open,$e::Property($file,'FullName'),
            $e::Constant([IO.FileMode]::Open),$e::Constant([IO.FileAccess]::Read),$e::Constant($share))))
        $length = $e::Variable([long], 'length')
        $large = $e::AndAlso($e::GreaterThan($limit,$e::Constant(0L)), $e::GreaterThan($length,$limit))
        $readBytes = $e::Block([Linq.Expressions.Expression[]]@(
            $e::Assign($bytes,$e::NewArrayBounds([byte],$e::ConvertChecked($length,[int]))),
            $e::Call($stream,[IO.Stream].GetMethod('ReadExactly',[type[]]@([byte[]],[int],[int])),$bytes,$e::Constant(0),$e::ArrayLength($bytes)),
            $bytes))
        $readFile = $e::Block($e::Assign($length,$e::Property($stream,'Length')),
            $e::Condition($large,$e::Constant($null,[byte[]]),$readBytes))
        $steps.Add($e::TryFinally($readFile,$e::Call($stream,[IO.Stream].GetMethod('Dispose',[type[]]@()))))
        $body = $e::Block([Linq.Expressions.ParameterExpression[]]@($stream,$bytes,$length),$steps)
        $read = $e::Lambda([Func[byte[]]],$body,[Linq.Expressions.ParameterExpression[]]@())
        $script:storeFileReader = $e::Lambda([Func[IO.DirectoryInfo,IO.FileInfo,long,Func[byte[]]]],$read,
            [Linq.Expressions.ParameterExpression[]]@($folder,$file,$limit)).Compile()
    }
    $parent = if ($Name.Contains('/')) { [IO.DirectoryInfo]::new([IO.Path]::GetDirectoryName($Path)) }
    $script:storeFileReader.Invoke($parent,[IO.FileInfo]::new($Path),$MaxBytes)
}

function Get-WtStoreStampInfo([string]$Name) {
    $info=Read-WtStoreStampInfo $Name
    if ($null -ne $script:viewReads) {
        $path, $session, $suffix = $info.Stamp.Split([char]'|',3)
        $script:viewReads[$Name]=@{Path=$path; Expected=$suffix; Version=[long]$script:writeFiles[$path].Version}
    }
    $info
}

function Read-WtStoreStampInfo([string]$Name) {
    $path = Get-WtStorePath $Name
    $scope = "$path|session:$script:storeSession"
    $pending = Get-WtDataWritePending $path
    if ($pending) {
        if ($null -ne $pending.Document) { return @{ Stamp = "$scope|accepted:$($pending.Version)"; Bytes = $null; HasBytes = $false; Missing = $false } }
        if (-not $pending.ContentStamp) {
            $bytes = [Text.UTF8Encoding]::new($false).GetBytes($pending.Json)
            $pending.ContentStamp = "$($bytes.Length)|$([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))"
        }
        return @{ Stamp = "$scope|$($pending.ContentStamp)"; Bytes = $null; HasBytes = $false; Missing = $false }
    }
    $action = $script:readAction
    $cacheKey = $null
    if ($null -ne $action) {
        $cacheKey = "wt.stamp:$($path.ToLowerInvariant())|session:$script:storeSession"
        $cached = $null
        if ($action.TryGetValue($cacheKey, [ref]$cached)) {
            return @{ Stamp = "$scope|$($cached.Suffix)"; Bytes = $cached.Bytes; HasBytes = ($null -ne $cached.Bytes); Missing = ($cached.Suffix -ceq 'missing') }
        }
    }
    try { $bytes = Invoke-WtWork -Call (New-WtStoreReadCall $Name $path) -Key 'data' -TimeoutMs $script:ioTimeoutMs }
    catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] {
        if ($null -ne $action -and [object]::ReferenceEquals($action, $script:readAction)) { $action[$cacheKey] = @{ Suffix='missing'; Bytes=$null } }
        return @{ Stamp = "$scope|missing"; Bytes = $null; HasBytes = $false; Missing = $true }
    }
    catch { return @{ Stamp = "$scope|unread-$([guid]::NewGuid().ToString('N'))"; Bytes = $null; HasBytes = $false; Missing = $false } }
    $rawBytes = [byte[]]$bytes
    $stamp = "$($rawBytes.Length)|$([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($rawBytes)))"
    $rec = $script:writeFiles[$path.ToLowerInvariant()]
    $suffix = if ($rec -and $rec.Accepted -and $null -ne $rec.Accepted.Document -and $rec.Accepted.ContentStamp -ceq $stamp) {
        "accepted:$($rec.Accepted.Version)"
    } else {
        $stamp
    }
    if ($null -ne $action -and [object]::ReferenceEquals($action, $script:readAction)) { $action[$cacheKey] = @{ Suffix=$suffix; Bytes=$rawBytes } }
    @{ Stamp = "$scope|$suffix"; Bytes = $rawBytes; HasBytes = $true; Missing = $false }
}

function Get-WtStoreStamp([string]$Name) { (Get-WtStoreStampInfo $Name).Stamp }

function Test-WtViewFiles($Files) {
    foreach ($file in $Files.Values) {
        if ($file.Version -ne [long]$script:writeFiles[$file.Path].Version) { return $false }
    }
    $true
}

function Get-WtStoreVersion([string[]]$Names) {
    $versions = foreach ($name in $Names) { [long]$script:writeFiles[(Get-WtStorePath $name)].Version }
    "$script:storeSession|$($versions -join ',')"
}

function Invoke-WtCachedView {
    param([hashtable]$State,[string]$Key,[scriptblock]$Refresh,[scriptblock]$Dirty,[switch]$Force)
    $version="$script:storeSession|$(Get-WtSettingsVersion)|$(Get-WtRegistrationVersion)|$([datetime]::Today.Ticks)|$Key"
    $old=$State.ReadView
    if (!$Force -and $old -and $old.Version -ceq $version -and (Test-WtViewFiles $old.Files)) {
        $old.Dirty=$Dirty; $old.Refresh=$Refresh
        if (!$old.Check -and $old.Files.Count) { Start-WtViewCheck $State $old }
        return
    }
    if ($old.Check) { Stop-WtWork $old.Check }
    $State.ReadView=$null
    if ($Dirty -and (& $Dirty)) { return }
    $previous=$script:viewReads
    $script:viewReads=@{}
    try {
        Invoke-WtReadAction $Refresh
        $State.ReadView=@{Version=$version; Files=$script:viewReads; Refresh=$Refresh; Dirty=$Dirty; Session=$script:storeSession}
    } finally { $script:viewReads=$previous }
}

function Start-WtViewCheck($State,$Snapshot) {
    if (Test-WtWorkStuck 'data') { $State.ReadView=$null; return }
    $reads=@(foreach ($name in $Snapshot.Files.Keys) {
        $path=$Snapshot.Files[$name].Path
        if (Get-WtDataWritePending $path) { continue }
        $suffix=$Snapshot.Files[$name].Expected
        if ($suffix.StartsWith('accepted:')) { $suffix=$script:writeFiles[$path].Accepted.ContentStamp }
        @{Call=(New-WtStoreReadCall $name $path); Expected=$suffix}
    })
    if (!$reads.Count) { return }
    try {
        $Snapshot.Check=Start-WtWork -Key 'data' -TimeoutMs $script:ioTimeoutMs -ArgumentList (,$reads) -Script {
            param($reads)
            foreach ($item in $reads) {
                if ($WtCancel.Value) { return $false }
                try {
                    $bytes=$item.Call.Invoke()
                    $actual="$($bytes.Length)|$([Convert]::ToHexString([Security.Cryptography.SHA256]::HashData($bytes)))"
                } catch [IO.FileNotFoundException],[IO.DirectoryNotFoundException] { $actual='missing' }
                if ($actual -cne $item.Expected) { return $false }
            }
            $true
        } -Context @{State=$State; Snapshot=$Snapshot} -OnDone {
            param($work)
            $current=$work.Context.State
            $saved=$work.Context.Snapshot
            $saved.Check=$null
            if (![object]::ReferenceEquals($saved,$current.ReadView) -or $saved.Session -ne $script:storeSession) { return }
            if ($work.State -eq 'done' -and $work.Result) { return }
            $current.ReadView=$null
            $root=$current.Root ?? $current.List
            if ($root -and !$root.IsVisible) { return }
            if ($work.State -eq 'done' -and (!$saved.Dirty -or !(& $saved.Dirty))) {
                Invoke-WtReadAction $saved.Refresh
            }
        }
    } catch { $State.ReadView=$null }
}

function Get-WtStoreTops($Doc) {
    $tops = [ordered]@{}
    foreach ($p in @($Doc.PSObject.Properties)) {
        if ($p.Name -notin 'schema', 'saved', 'items') { $tops[$p.Name] = $p.Value }
    }
    $tops
}

<#
저장소 파일마다 읽은 결과를 적어 둔다 (쓰기를 막는 데 쓴다). 키는 파일 경로(소문자)
  State   ok(읽음) · missing(파일 없음) · refused(내용 때문에 읽지 않음: 빈 파일 · JSON 아님 · schema 없음 · 더 새 schema · 변환 실패)
          · unread(디스크 · 네트워크 때문에 못 읽음)
  Schema  파일의 schema (ok · missing이면 이 앱이 쓸 schema)
  Reason  refused · unread일 때 이유
  Generation  그 파일의 버전 번호. 읽거나 쓸 때마다 오른다. 핸들(Open-WtStore)은 열 때의 번호를 자기 것으로 들고, 저장할 때 지금 번호와 같아야 쓴다
  거부(refused) 뒤 못 읽거나 파일이 없어져도 거부로 남는다. 다시 읽어 정상 schema(ok)를 확인해야만 풀린다
#>
function Set-WtStoreRead([string]$Path, [string]$State, [int]$Schema = 0, [string]$Reason = '') {
    $key = $Path.ToLowerInvariant()
    $script:storeGeneration++
    $old = $script:storeRead[$key]
    if ($State -in 'unread', 'missing' -and $old -and $old.State -eq 'refused') { $State = 'refused'; $Schema = $old.Schema; $Reason = $old.Reason }
    $script:storeRead[$key] = @{ State = $State; Schema = $Schema; Reason = $Reason; Generation = $script:storeGeneration }
}

function Stop-WtStoreRead([string]$Path, [string]$Message) {
    Set-WtStoreRead $Path 'refused' -Reason $Message
    throw $Message
}

<#
저장소 하나를 읽는다. 파일이 없으면 $null. 내용 때문에 읽을 수 없으면 거부하고(예외) 그 파일에 쓰지 못하게 적어 둔다:
  빈 파일 · JSON이 아님 · 맨 위가 객체가 아님 · schema가 1~999 정수가 아님 · items가 목록이 아님 · 앱보다 높은 schema · 변환 실패.
  「파일 없음」과 「빈 파일」은 다르다. 빈 파일은 깨진 파일이다.
$Migrate는 { param($doc, $from) ... $doc } 형태로, schema $from 문서를 $from+1 형식으로 바꿔 돌려준다. 읽은 칸을 버리지 말고 아는 칸만 바꾼다.
  변환은 메모리에서 먼저 끝까지 한다. 실패하면 원본 파일은 건드리지 않고 예외를 올린다(탭은 그 오류를 화면에 보여 준다).
  성공하면 원본을 날짜 붙은 백업 <이름>.json.schema<번호>.<날짜-시각>.bak으로 남기고(덮어쓰지 않음) 새 형식으로 다시 쓴다.
맨 위의 모르는 키는 기억해 두었다가 Write-WtStore가 같이 쓴다. items 안의 null · 깨진 항목도 그대로 둔다.
#>
function ConvertFrom-WtCompactDocument([byte[]]$Bytes) {
    $options = [Text.Json.JsonDocumentOptions]::new()
    $options.MaxDepth = 20
    $start = if ($Bytes.Length -ge 3 -and $Bytes[0] -eq 239 -and $Bytes[1] -eq 187 -and $Bytes[2] -eq 191) { 3 } else { 0 }
    $memory = [ReadOnlyMemory[byte]]::new($Bytes,$start,$Bytes.Length-$start)
    $parsed = [Text.Json.JsonDocument]::Parse($memory,$options)
    try { $root = $parsed.RootElement.Clone() } finally { $parsed.Dispose() }
    if ($root.ValueKind -ne 'Object') { throw '맨 위 자료가 객체가 아닙니다.' }
    $doc = [ordered]@{}
    foreach ($field in $root.EnumerateObject()) {
        if ($field.Name -ceq 'items' -and $field.Value.ValueKind -eq 'Array') {
            $doc.items = [Linq.Enumerable]::ToArray([Linq.Enumerable]::Cast[object]($field.Value.EnumerateArray()))
        } else {
            $doc[$field.Name] = ConvertFrom-Json -InputObject $field.Value.GetRawText() -DateKind String -Depth 20 -NoEnumerate
        }
    }
    [pscustomobject]$doc
}

function Read-WtStoreCore {
    param(
        [Parameter(Mandatory)][string]$Name,
        [int]$Schema = 1,
        [scriptblock]$Migrate,
        $StampInfo = $null,
        [switch]$Compact
    )
    $path = Get-WtStorePath $Name
    $key = $path.ToLowerInvariant()
    if (!$StampInfo -and $null -ne $script:readAction -and
        ($null -ne $script:viewReads -or $script:readAction.ContainsKey("wt.stamp:$key|session:$script:storeSession"))) {
        $StampInfo=Get-WtStoreStampInfo $Name
    }
    $prepared = Get-WtStorePreparation $Name
    $preparation = $script:storePreparations[$Name]
    $read = if ($prepared) { $prepared.Work.Result } else { Get-WtPreparedRead $preparation }
    $doc = $null; $hasPrepared = $false
    $pending = Get-WtDataWritePending $path
    if ($pending -and $null -ne $pending.Document -and ($Compact -or !$script:compactStores[$path])) {
        $doc = [pscustomobject]$pending.Document
        $hasPrepared = $true
    } elseif ($preparation -and -not $preparation.Used -and -not $pending -and $read -and
        ($prepared -or $null -eq $read.Document -or ($read.Document -is [pscustomobject] -and $read.Document.schema -eq $Schema))) {
        if ($null -eq $StampInfo) { $StampInfo = Get-WtStoreStampInfo $Name }
        if ($StampInfo.Stamp -ceq "$path|session:$script:storeSession|$($read.Stamp)") {
            $doc = $read.Document; $hasPrepared = $true
            if ($prepared) { $prepared.Used = $true }
            if ($read.Serialization) { $script:storeSerializers[$key] = $read.Serialization }
        }
    }
    try {
        $rawBytes = $null
        $readBytes = !$pending -and !$hasPrepared -and ($Compact -or $Name.Contains('/'))
        if ($readBytes) {
            if ($StampInfo.HasBytes) { $rawBytes = $StampInfo.Bytes }
            elseif (!$StampInfo.Missing) {
                try { $rawBytes = Invoke-WtDataCall (New-WtStoreReadCall $Name $path) }
                catch [IO.FileNotFoundException], [IO.DirectoryNotFoundException] { }
            }
        }
        $text = if ($hasPrepared) { if ($null -eq $doc) { $null } else { 'prepared' } }
            elseif ($readBytes) { if ($null -ne $rawBytes) { if ($Compact) { 'compact' } else { Read-WtTextFromBytes $rawBytes } } }
            elseif (-not $pending -and $StampInfo -and $StampInfo.HasBytes) { Read-WtTextFromBytes $StampInfo.Bytes }
            elseif (-not $pending -and $StampInfo -and $StampInfo.Missing) { $null }
            else { Read-WtJsonText $path }
    } catch { Set-WtStoreRead $path 'unread' -Reason $_.Exception.Message; throw }
    if ($null -eq $text) {
        Set-WtStoreRead $path 'missing' $Schema
        if ($script:storeRead[$key].State -eq 'refused') { throw "$Name.json은 전에 읽기를 거부한 파일입니다. 정상 schema를 다시 읽기 전에는 새로 만들지 않습니다. ($($script:storeRead[$key].Reason))" }
        [void]$script:storeTops.Remove($key)
        return $null
    }
    if (-not $text.Trim()) { Stop-WtStoreRead $path "$Name.json이 비어 있습니다. 파일은 바꾸지 않았습니다." }
    try {
        if (!$hasPrepared) {
            if ($Compact) {
                if ($null -eq $rawBytes) { $rawBytes = [Text.Encoding]::UTF8.GetBytes($text) }
                $doc = ConvertFrom-WtCompactDocument $rawBytes
            }
            else { $doc = $text | ConvertFrom-Json -Depth 20 -DateKind String }
        }
    }
    catch { Stop-WtStoreRead $path "$Name.json을 JSON으로 읽지 못했습니다. 파일은 바꾸지 않았습니다. ($($_.Exception.Message))" }
    if ($doc -isnot [Management.Automation.PSCustomObject]) { Stop-WtStoreRead $path "$Name.json의 맨 위가 객체가 아닙니다. 파일은 바꾸지 않았습니다." }
    $num = ConvertFrom-WtWhole (Get-WtField $doc 'schema') 1 999
    if ($null -eq $num) { Stop-WtStoreRead $path "$Name.json에 형식 번호(schema)가 없거나 잘못됐습니다. 파일은 바꾸지 않았습니다." }
    $list = Get-WtField $doc 'items'
    if ($null -eq $list -or $list -isnot [array]) { Stop-WtStoreRead $path "$Name.json의 items가 없거나 목록이 아닙니다. 파일은 바꾸지 않았습니다." }
    $from = [int]$num
    if ($from -gt $Schema) {
        Stop-WtStoreRead $path "$Name.json은 더 새 버전(schema $from)에서 저장됐습니다. WorkTool을 최신으로 바꿔 주세요. 파일은 바꾸지 않았습니다."
    }
    if ($from -lt $Schema) {
        if (-not $Migrate) { Stop-WtStoreRead $path "$Name.json을 schema $from에서 $Schema(으)로 바꾸는 방법이 없습니다. 파일은 바꾸지 않았습니다." }
        $first = $from
        try {
            while ($from -lt $Schema) {
                $doc = & $Migrate $doc $from
                $from++
                $doc.schema = $from
            }
        } catch {
            Stop-WtStoreRead $path "$Name.json을 schema $first에서 $Schema(으)로 바꾸지 못했습니다. 원본 파일은 그대로 둡니다. ($($_.Exception.Message))"
        }
        $pending = Get-WtDataWritePending $path
        $stem = "$path.schema$first.$((Get-Date).ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture))"
        try { [void](Invoke-WtDataIo Backup -Arguments $path, $stem, $(if ($pending) { $pending.Json } else { $null })) }
        catch { Set-WtStoreRead $path 'unread' -Reason $_.Exception.Message; throw }
        $script:storeTops[$key] = Get-WtStoreTops $doc
        Set-WtStoreRead $path 'ok' $first
        Write-WtStore -Name $Name -Schema $Schema -Items @($doc.items) -KeepNull
        $doc = Read-WtJsonFile $path
    } else {
        $script:storeTops[$key] = Get-WtStoreTops $doc
    }
    Set-WtStoreRead $path 'ok' $Schema
    $doc
}

function Read-WtStore {
    param(
        [Parameter(Mandatory)][string]$Name,
        [int]$Schema = 1,
        [scriptblock]$Migrate
    )
    Read-WtStoreCore -Name $Name -Schema $Schema -Migrate $Migrate
}

function Copy-WtNonNullItems([object[]]$Items) {
    $list = [Collections.Generic.List[object]]::new($Items.Count)
    foreach ($item in $Items) { if ($null -ne $item) { $list.Add($item) } }
    , $list.ToArray()
}

function Get-WtStoreItems {
    param([Parameter(Mandatory)][string]$Name, [int]$Schema = 1, [scriptblock]$Migrate)
    $doc = Read-WtStore -Name $Name -Schema $Schema -Migrate $Migrate
    if ($null -eq $doc) { return , @() }
    Copy-WtNonNullItems $doc.items
}

<#
저장소 하나를 통째로 쓴다(낮은 단계). 마지막으로 읽은(또는 쓴) 맨 위 키를 같이 쓰고, $Extra의 키는 그 위에 덮어 쓴다 (예: 가져온 위치).
saved는 앱이 찍는 시각(시간대 포함)이다. -KeepNull이 없으면 items의 null은 뺀다.
쓰기를 거부하는 경우(예외, 쓰기 실패와 다르다): 이 파일을 내용 때문에 읽지 않았거나(refused), 파일의 schema가 쓰려는 schema보다 높을 때.
  그런 파일을 덮어쓰면 더 새 버전의 데이터나 고칠 수 있는 파일을 잃기 때문이다. 다시 읽어 ok가 되면 풀린다
#>
function Write-WtStore {
    param(
        [Parameter(Mandatory)][string]$Name,
        [int]$Schema = 1,
        [Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][object[]]$Items,
        [hashtable]$Extra,
        [switch]$KeepNull,
        [switch]$Background, [switch]$Deferred
    )
    $path = Get-WtStorePath $Name
    $key = $path.ToLowerInvariant()
    $read = $script:storeRead[$key]
    if ($read -and ($read.State -eq 'refused' -or ($Name.Contains('/') -and $read.State -eq 'unread'))) {
        throw "$Name.json은 읽지 못한 파일이라 저장하지 않습니다. ($($read.Reason))"
    }
    if ($read -and $read.Schema -gt $Schema) { throw "$Name.json은 schema $($read.Schema) 파일이라 schema $Schema(으)로 저장하지 않습니다." }
    $doc = [ordered]@{ schema = $Schema; saved = (Get-WtStamp) }
    if ($script:storeTops.ContainsKey($key)) { foreach ($k in $script:storeTops[$key].Keys) { $doc[$k] = $script:storeTops[$key][$k] } }
    if ($Extra) { foreach ($k in $Extra.Keys) { $doc[$k] = $Extra[$k] } }
    $tops = [ordered]@{}
    foreach ($k in $doc.Keys) { if ($k -notin 'schema', 'saved') { $tops[$k] = $doc[$k] } }
    $script:storeTops[$key] = $tops
    if ($KeepNull) { $doc['items'] = $Items ?? @() } else { $doc['items'] = Copy-WtNonNullItems $Items }
    Write-WtJsonFile $path $doc -Background:$Background -Deferred:$Deferred
    Set-WtStoreRead $path 'ok' $Schema
}

<#
저장소 핸들: 읽은 결과와 「이 결과로 저장해도 되는지」를 함께 가진다. 항목을 고쳐 저장하는 코드는 이 길만 쓴다.
읽기 문제로 예외를 올리지 않고 State에 담는다(화면이 오류를 보여 주게).
  Name · Path · Schema(쓸 schema) · State(ok · missing · error) · Error(이유) · Doc(읽은 문서 | $null)
  Items: 저장된 항목 그대로 (null · 깨진 항목 포함, 같은 순서). 저장할 때 이것을 고쳐서 넘긴다
  Version: 열 때 그 파일의 버전 번호. 핸들 자기 것이고 바뀌지 않는다 (같은 핸들을 여러 곳이 나눠 가져도 저장 판정이 같이 바뀌지 않게)
핸들의 Items 객체는 여럿이 같이 볼 수 있으므로, 고칠 때는 Copy-WtItem으로 복사해서 고친 목록을 넘긴다
#>
function Open-WtStoreCore {
    param([Parameter(Mandatory)][string]$Name, [int]$Schema = 1, [scriptblock]$Migrate, $StampInfo = $null, [switch]$Compact)
    $path = Get-WtStorePath $Name
    $state = 'ok'; $err = $null; $doc = $null; $list = @()
    try {
        $doc = Read-WtStoreCore -Name $Name -Schema $Schema -Migrate $Migrate -StampInfo $StampInfo -Compact:$Compact
        if ($Compact) { $script:compactStores[$path] = $true }
        if ($null -eq $doc) { $state = 'missing' } else { $list = @($doc.items) }
    } catch { $state = 'error'; $err = $_.Exception.Message }
    $read = $script:storeRead[$path.ToLowerInvariant()]
    New-WtStoreHandle $Name $path $Schema $state $err $doc $list $(if ($read) { $read.Generation } else { 0 })
}

function Open-WtStore {
    param([Parameter(Mandatory)][string]$Name, [int]$Schema = 1, [scriptblock]$Migrate, [switch]$Compact)
    Open-WtStoreCore -Name $Name -Schema $Schema -Migrate $Migrate -Compact:$Compact
}

function Get-WtConvertedStore {
    param([string]$Name, [int]$Schema, [scriptblock]$Convert, [ref]$Cache, [scriptblock]$Migrate)
    $stampInfo = Get-WtStoreStampInfo $Name
    $stamp = $stampInfo.Stamp
    if ($Cache.Value -and $Cache.Value.Stamp -ceq $stamp) { return $Cache.Value }
    $store = Open-WtStoreCore -Name $Name -Schema $Schema -Migrate $Migrate -StampInfo $stampInfo
    $entries = @(foreach ($item in $store.Items) { & $Convert $item })
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($entry in $entries) {
        if (-not $entry.Id) { continue }
        if (-not $seen.Add($entry.Id) -and $entry.State -ne 'deleted') { $entry.State = 'broken'; $entry.Problem = "id가 앞 항목과 겹칩니다: '$($entry.Id)'" }
    }
    $Cache.Value = [pscustomobject]@{ Stamp = $stamp; Store = $store; Items = $store.Items; Entries = $entries; Error = $store.Error }
    $Cache.Value
}

function New-WtStoreHandle([string]$Name, [string]$Path, [int]$Schema, [string]$State, $ErrorText, $Doc, [AllowNull()][object[]]$List, [long]$Version) {
    [pscustomobject][ordered]@{ Name = $Name; Path = $Path; Schema = $Schema; State = $State; Error = $ErrorText; Doc = $Doc; Items = $List; Version = $Version }
}

<#
핸들로 저장한다(낙관적 잠금). 다음 경우에는 쓰지 않고 예외를 올린다(쓰기 실패와 다르다. 쓰기 실패는 저장 통로가 보유한다):
  - 핸들이 읽기에 실패했다(error): 더 새 버전 · 깨진 파일 · 응답 없는 폴더
  - 핸들의 Version이 그 파일의 지금 버전과 다르다: 핸들로 읽은 뒤 다시 읽었거나, 누가(같은 핸들을 가진 다른 곳 포함) 저장했다.
    다시 Open-WtStore로 읽고 바꾼 내용을 그 위에 다시 맞춘 뒤 저장한다
$Items의 null · 깨진 항목은 그대로 쓴다. 저장하면 새 버전의 핸들을 돌려준다(이어서 저장하려면 그것을 쓴다). 넘긴 핸들은 더 쓸 수 없다
#>
function Assert-WtStoreCurrent($Store) {
    if ($Store.State -notin 'ok', 'missing') { throw "$($Store.Name).json은 읽지 못해서 저장하지 않습니다. ($($Store.Error))" }
    $key = ([string]$Store.Path).ToLowerInvariant()
    $read = $script:storeRead[$key]
    if (-not $read -or $read.Generation -ne $Store.Version) { throw "$($Store.Name).json이 이 핸들로 읽은 뒤에 바뀌었습니다(다시 읽음 · 다른 저장). 다시 읽은 뒤 저장하세요." }
}

function Save-WtStore {
    param([Parameter(Mandatory)]$Store, [Parameter(Mandatory)][AllowEmptyCollection()][AllowNull()][object[]]$Items, [hashtable]$Extra, [switch]$Background, [switch]$Deferred)
    Assert-WtStoreCurrent $Store
    $key = $Store.Path.ToLowerInvariant()
    $list = $null -eq $Items ? @() : [object[]]$Items.Clone()
    Write-WtStore -Name $Store.Name -Schema $Store.Schema -Items $list -Extra $Extra -KeepNull -Background:$Background -Deferred:$Deferred
    New-WtStoreHandle $Store.Name $Store.Path $Store.Schema 'ok' $null $Store.Doc $list $script:storeRead[$key].Generation
}
function New-WtId { [guid]::NewGuid().ToString('N').Substring(0, 12) }

# ---- 예전(WinForms) WorkTool 데이터
function Find-WtLegacyFolder {
    $candidates = [Collections.Generic.List[string]]::new()
    $custom = Get-WtSetting 'legacy.path'
    if ($custom) { $candidates.Add([string]$custom) }
    if ($script:appRoot) {
        $candidates.Add((Join-Path $script:appRoot 'data'))
        $candidates.Add((Join-Path (Split-Path $script:appRoot -Parent) 'data'))
    }
    $full = [Collections.Generic.List[string]]::new()
    foreach ($c in $candidates) { try { $full.Add($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($c)) } catch { } }
    if (-not $full.Count) { return $null }
    try { Invoke-WtDataIo FindLegacy -Arguments (, $full.ToArray()) -Key 'legacy' -TimeoutMs $script:legacyTimeoutMs -Where '예전 데이터 위치' }
    catch { $null }
}

function Read-WtLegacyCsv([string]$Folder, [string]$Name) {
    $r = Invoke-WtDataIo ReadCsv -Arguments (Join-Path $Folder "$Name.csv") -Key 'legacy' -Where '예전 데이터 위치' -Session Default
    if ($null -eq $r) { return $null }
    [pscustomobject]@{ Rows = @($r.Rows); Sha256 = $r.Sha256; Encoding = $r.Encoding; File = "$Name.csv" }
}

function Import-WtLegacyCsv([string]$Folder, [string]$Name) {
    $r = Read-WtLegacyCsv $Folder $Name
    if ($null -eq $r) { return $null }
    , $r.Rows
}

Export-ModuleMember -Function Write-WtErrorLog, Get-WtConvertedStore, Get-WtStoreVersion, Test-WtViewFiles, Invoke-WtCachedView, Invoke-WtReadAction, Get-WtReadValue, Set-WtAppRoot, Get-WtAppRoot, Get-WtDataRoot, Open-WtDataLock, Close-WtDataLock, Start-WtOutputFile, Read-WtJsonFile, Write-WtJsonFile,
    Register-WtStorePreparation, Start-WtStorePreparation, Get-WtStorePreparation, Read-WtCacheFile, Write-WtCacheFile, Invoke-WtQueuedStoreWrite,
    Test-WtDataWriting, Flush-WtDeferredWrites, Get-WtDataWriteState, Get-WtDataWriteStatus, Get-WtDataUnsaved, Resume-WtDataWrites, Register-WtDataWriteHandler, Stop-WtDataWrites,
    Get-WtStorePath, Test-WtStore, Get-WtDataFolder, Write-WtDataPng, Get-WtStoreStamp, Read-WtStore, Get-WtStoreItems, Write-WtStore, Open-WtStore, Save-WtStore, New-WtId,
    Assert-WtStoreCurrent, Copy-WtDataFile, Write-WtDataText, Move-WtDataFile, Get-WtDataStoreFiles, Get-WtDataFilePath,
    Find-WtLegacyFolder, Read-WtLegacyCsv, Import-WtLegacyCsv
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Storage.psm1 끝 ----

# ---- core\Settings.psm1 ----
New-Module -Name 'WorkTool.Settings' -ScriptBlock {
# 설정 담당. 기본값은 코드에 두고, 사용자 설정은 데이터 폴더의 settings.json에 저장한다.
# 업무시간은 첫 설정 완료를 구분하도록 기본값도 저장한다. 나머지는 기본값과 같아지면 파일에서 빠진다.
# 업무시간은 기간별 규칙이다(설계 15.1): work.* 키 = 「처음부터」 규칙, work.periods = 적용 시작일(from)이 있는 뒤 규칙들.
# 날짜마다 계산하는 곳(근태 초과근무 · 달력 쉬는 날 · 루틴 근무 요일만)은 Get-WtWorkHours -Date로 그날 규칙을 받는다.

$ErrorActionPreference = 'Stop'

$script:defaults = @{
    'theme.color'     = 'sky'    # 파스텔: sky · pink · green · yellow · purple · gray · black
    'ui.opacity'      = 100      # 창 불투명도(%) 60~100
    'ui.fontScale'    = 'm'      # 글자 크기 s · m · l
    'window.closeToTray' = $true   # 창의 X를 누르면 끝내지 않고 트레이로 숨김
    'addons.disabled' = @()      # 메뉴에서 숨긴 애드온 ID
    'legacy.path'     = ''       # 예전 WorkTool data 폴더 (비우면 자동으로 찾음)
    'work.days'       = @(1, 2, 3, 4, 5)
    'work.start'      = '09:00'
    'work.end'        = '18:00'
    'work.lunchStart' = '12:00'
    'work.lunchEnd'   = '13:00'
    'work.halfDay'    = ''       # 반차 나누는 시각 HH:mm. 비면 정규 시간(점심 뺌)의 절반 지점
    'work.periods'    = @()      # 뒤 규칙들 @{ from = 'yyyy-MM-dd'; days; start; end; lunchStart; lunchEnd; halfDay }
    'notice.sound'    = $true    # 알람 소리 켜기
    'notice.soundFile' = ''      # Windows 소리 폴더(C:\Windows\Media)의 .wav 이름. 비면 있는 것 중 기본(Get-WtNoticeSoundName)
    'notice.volume'   = 70       # 알람 소리 볼륨 0~100
    'notice.snooze'   = 5        # 다시 알림 간격(분) 5 · 10 · 15 · 30
    'notice.pausedUntil' = ''    # 알람 잠시 끄기: '' 켬 · 'manual' 다시 켤 때까지 · 앱 시각(그때까지)
}
$script:workKeys = @('work.days', 'work.start', 'work.end', 'work.lunchStart', 'work.lunchEnd', 'work.halfDay')
$script:values = $null
$script:periodCache = $null
$script:handlers = [Collections.Generic.List[scriptblock]]::new()
$script:inv = [Globalization.CultureInfo]::InvariantCulture

function Get-WtSettingsPath { Join-Path (Get-WtDataRoot) 'settings.json' }

function Initialize-WtSettings {
    $script:values = @{}
    $script:periodCache = $null
    $script:hoursCache = @{}; $script:hoursDay = [datetime]::Today
    $script:settingsVersion++
    $doc = Read-WtJsonFile (Get-WtSettingsPath)
    if ($doc -and $doc.values) {
        foreach ($p in $doc.values.PSObject.Properties) { $script:values[$p.Name] = $p.Value }
    }
}

function Register-WtSettingDefault([string]$Key, $Value) { $script:defaults[$Key] = $Value }

function Get-WtSetting([string]$Key, [switch]$AsValue) {
    if ($null -eq $script:values) { Initialize-WtSettings }
    if ($AsValue) { return ,($script:values.ContainsKey($Key) ? $script:values[$Key] : $script:defaults[$Key]) }
    if ($script:values.ContainsKey($Key)) { return $script:values[$Key] }
    $script:defaults[$Key]
}

function Test-WtSameValue($A, $B) {
    if ($null -eq $A -or $null -eq $B) { return $null -eq $A -and $null -eq $B }
    (ConvertTo-Json -InputObject $A -Compress -Depth 5) -ceq (ConvertTo-Json -InputObject $B -Compress -Depth 5)
}

function Get-WtSettingsField($Object, [string]$Name) {
    if ($Object -is [Collections.IDictionary]) { if ($Object.Contains($Name)) { return $Object[$Name] }; return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($p) { $p.Value } else { $null }
}
function Test-WtSettingsObject($Value) { $null -ne $Value -and $Value -isnot [string] -and $Value -isnot [ValueType] -and $Value -isnot [array] }

function ConvertTo-WtWorkRule($Source, [switch]$Period) {
    $hours = @{}
    foreach ($k in $script:workKeys) { $hours[$k] = if ($Period) { Get-WtSettingsField $Source $k.Substring(5) } else { $Source[$k] } }
    if ($null -eq $hours['work.halfDay']) { $hours['work.halfDay'] = '' }
    $hours['work.days'] = @($hours['work.days'])
    $hours
}

function ConvertTo-WtWorkPeriodItem($Old, [string]$From, [hashtable]$Rule) {
    $item = [ordered]@{}
    if (Test-WtSettingsObject $Old) {
        $names = if ($Old -is [Collections.IDictionary]) { @($Old.Keys) } else { @($Old.PSObject.Properties.Name) }
        foreach ($n in $names) { $item[$n] = Get-WtSettingsField $Old $n }
    }
    $item['from'] = $From
    foreach ($k in $script:workKeys) { $item[$k.Substring(5)] = $Rule[$k] }
    $item['days'] = @($Rule['work.days'])
    $item
}

<#
뒤 규칙들: 올바른 것만 적용 시작일 순으로 @{ From = 'yyyy-MM-dd'; Hours = 규칙 }.
날짜를 못 읽거나 규칙이 틀렸거나 앞 원소와 날짜가 겹치는 원소는 계산에서 뺀다(파일에서는 지우지 않는다).
#>
function Get-WtWorkPeriods {
    if ($null -eq $script:values) { Initialize-WtSettings }
    if ($null -ne $script:periodCache) { return $script:periodCache }
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $list = @(foreach ($p in @(Get-WtSetting 'work.periods')) {
            if (-not (Test-WtSettingsObject $p)) { continue }
            $from = [string](Get-WtSettingsField $p 'from')
            $day = [datetime]::MinValue
            if (-not [datetime]::TryParseExact($from, 'yyyy-MM-dd', $script:inv, [Globalization.DateTimeStyles]::None, [ref]$day) -or $day.Year -lt 1900 -or $day.Year -gt 2199) { continue }
            $hours = ConvertTo-WtWorkRule $p -Period
            if ((Get-WtWorkHoursErrors $hours).Count -or -not $seen.Add($from)) { continue }
            [pscustomobject]@{ From = $from; Hours = $hours }
        })
    $script:periodCache = @($list | Sort-Object { $_.From })
    $script:periodCache
}

<#
업무시간 규칙(work.* 키의 해시 테이블 + 'work.from' = 규칙의 적용 시작일, 처음부터는 '').
  -Defaults    코드 기본값(첫 설정 화면)
  -From ''     「처음부터」 규칙. -From 'yyyy-MM-dd'는 그날 시작하는 뒤 규칙(설정 화면이 고치는 대상), 없으면 $null
  -Date d      d(날짜 또는 yyyy-MM-dd)에 적용되는 규칙. 아무것도 주지 않으면 오늘. 적용 시작일이 d 이하인 마지막 뒤 규칙, 없으면 처음부터 규칙
#>
function Get-WtWorkHours([switch]$Defaults, [string]$From, $Date) {
    if ($Defaults -or $PSBoundParameters.ContainsKey('From')) { return Get-WtWorkRule @PSBoundParameters }
    if ($null -eq $script:values) { Initialize-WtSettings }
    $today=[datetime]::Today
    if ($script:hoursDay -ne $today) { $script:hoursDay=$today; $script:hoursCache.Clear() }
    $day = if ($null -eq $Date) { $today } else { $Date }
    $key = if ($day -is [datetime]) { $day.Date.Ticks } else { [string]$day }
    $rule = $script:hoursCache[$key]
    if (!$rule) {
        $rule=Get-WtWorkRule -Date $day
        $script:hoursCache[$key]=$rule
    }
    $hours=$rule.Clone()
    $hours['work.days']=$rule['work.days'].Clone()
    $hours
}

function Get-WtSettingsVersion { $script:settingsVersion }

function Get-WtWorkRule([switch]$Defaults, [string]$From, $Date) {
    if ($Defaults) { $hours = ConvertTo-WtWorkRule $script:defaults; $hours['work.from'] = ''; return $hours }
    if ($From -or -not $PSBoundParameters.ContainsKey('From')) {
        $periods = @(Get-WtWorkPeriods)
        if ($periods.Count) {
            $dayText = if ($From) { $From } elseif ($null -eq $Date) { [datetime]::Today.ToString('yyyy-MM-dd', $script:inv) } elseif ($Date -is [datetime]) { $Date.ToString('yyyy-MM-dd', $script:inv) } else { [string]$Date }
            for ($i = $periods.Count - 1; $i -ge 0; $i--) {
                $period = $periods[$i]
                if ($From) { if ($period.From -cne $From) { continue } }
                elseif ([string]::CompareOrdinal($period.From, $dayText) -gt 0) { continue }
                $hours = $period.Hours.Clone(); $hours['work.days'] = @($period.Hours['work.days']); $hours['work.from'] = $period.From
                return $hours
            }
        }
        if ($From) { return $null }
    }
    $hours = @{}
    foreach ($k in $script:workKeys) { $hours[$k] = Get-WtSetting $k }
    if ($null -eq $hours['work.halfDay']) { $hours['work.halfDay'] = '' }
    $hours['work.days'] = @($hours['work.days'])
    $hours['work.from'] = ''
    $hours
}

function Get-WtHalfDaySplit([hashtable]$Hours) {
    if ($Hours['work.halfDay']) { return [string]$Hours['work.halfDay'] }
    $start = [timespan]::ParseExact([string]$Hours['work.start'], 'hh\:mm', $script:inv).TotalMinutes
    $end = [timespan]::ParseExact([string]$Hours['work.end'], 'hh\:mm', $script:inv).TotalMinutes
    $lunchStart = [timespan]::ParseExact([string]$Hours['work.lunchStart'], 'hh\:mm', $script:inv).TotalMinutes
    $lunchEnd = [timespan]::ParseExact([string]$Hours['work.lunchEnd'], 'hh\:mm', $script:inv).TotalMinutes
    $lunch = [math]::Max(0, [math]::Min($lunchEnd, $end) - [math]::Max($lunchStart, $start))
    $half = ($end - $start - $lunch) / 2
    $before = [math]::Max(0, $lunchStart - $start)
    $minutes = if ($lunch -gt 0 -and $half -gt $before) { $lunchEnd + $half - $before } else { $start + $half }
    [timespan]::FromMinutes([math]::Floor($minutes)).ToString('hh\:mm', $script:inv)
}

function Test-WtWorkSetupRequired {
    if ($null -eq $script:values) { Initialize-WtSettings }
    -not $script:values.ContainsKey('work.start')
}

function Get-WtWorkHoursErrors([hashtable]$Hours) {
    $errors = [ordered]@{}
    $days = $Hours['work.days']
    if ($days -isnot [array] -or -not $days.Count -or @($days | Where-Object {
                ($_ -isnot [int] -and $_ -isnot [long]) -or $_ -lt 1 -or $_ -gt 7
            }).Count) { $errors['work.days'] = '일하는 요일을 하나 이상 선택하세요.' }
    foreach ($k in 'work.start', 'work.end', 'work.lunchStart', 'work.lunchEnd') {
        if ($Hours[$k] -isnot [string] -or $Hours[$k] -cnotmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$') {
            $errors[$k] = Get-WtTimeInputHint
        }
    }
    if (-not $errors.Contains('work.start') -and -not $errors.Contains('work.end') -and $Hours['work.start'] -ge $Hours['work.end']) {
        $errors['work.end'] = '끝 시각은 시작 시각보다 늦어야 합니다.'
    }
    if (-not $errors.Contains('work.lunchStart') -and -not $errors.Contains('work.lunchEnd') -and $Hours['work.lunchStart'] -ge $Hours['work.lunchEnd']) {
        $errors['work.lunchEnd'] = '점심 끝 시각은 점심 시작보다 늦어야 합니다.'
    }
    if (-not $errors.Contains('work.start') -and -not $errors.Contains('work.lunchStart') -and $Hours['work.lunchStart'] -lt $Hours['work.start']) {
        $errors['work.lunchStart'] = '점심 시작 시각은 업무시간 안이어야 합니다.'
    }
    if (-not $errors.Contains('work.end') -and -not $errors.Contains('work.lunchEnd') -and $Hours['work.lunchEnd'] -gt $Hours['work.end']) {
        $errors['work.lunchEnd'] = '점심 끝 시각은 업무시간 안이어야 합니다.'
    }
    $half = $Hours['work.halfDay']
    if ($null -ne $half -and '' -cne $half) {
        if ($half -isnot [string] -or $half -cnotmatch '^([01][0-9]|2[0-3]):[0-5][0-9]$') { $errors['work.halfDay'] = Get-WtTimeInputHint }
        elseif (-not $errors.Contains('work.start') -and -not $errors.Contains('work.end') -and ($half -le $Hours['work.start'] -or $half -ge $Hours['work.end'])) {
            $errors['work.halfDay'] = '반차 나누는 시각은 시작 시각과 끝 시각 사이여야 합니다.'
        }
    }
    $errors
}

function Set-WtWorkHours([hashtable]$Hours, [string]$From = '', [switch]$Deferred) {
    if ($null -eq $script:values) { Initialize-WtSettings }
    $current = Get-WtWorkHours -From $From
    if ($null -eq $current) { throw [ArgumentException]::new("없는 업무시간 기간입니다: $From") }
    $rule = @{}
    foreach ($k in $script:workKeys) {
        $rule[$k] = $current[$k]
        if ($Hours.ContainsKey($k)) { $rule[$k] = $Hours[$k] }
    }
    if ($null -eq $rule['work.halfDay']) { $rule['work.halfDay'] = '' }
    $errors = Get-WtWorkHoursErrors $rule
    if ($errors.Count) { throw [ArgumentException]::new(($errors.Values -join ' ')) }
    $next = $script:values.Clone()
    $changes = @{}
    if (-not $From) {
        foreach ($k in $script:workKeys) {
            $changes[$k] = $rule[$k]
            $next[$k] = $rule[$k]
        }
    } else {
        $list = @(foreach ($p in @(Get-WtSetting 'work.periods')) {
                if ((Test-WtSettingsObject $p) -and [string](Get-WtSettingsField $p 'from') -ceq $From) { ConvertTo-WtWorkPeriodItem $p $From $rule } else { $p }
            })
        $next['work.periods'] = $list; $changes['work.periods'] = $list
    }
    Save-WtSettings $next $changes -Deferred:$Deferred
}

function Add-WtWorkPeriod([string]$From) {
    $day = [datetime]::MinValue
    if (-not [datetime]::TryParseExact($From, 'yyyy-MM-dd', $script:inv, [Globalization.DateTimeStyles]::None, [ref]$day) -or $day.Year -lt 1900 -or $day.Year -gt 2199) {
        throw [ArgumentException]::new('적용 시작일은 yyyy-MM-dd 형식으로 입력하세요.')
    }
    if (@(Get-WtWorkPeriods | Where-Object { $_.From -ceq $From }).Count) { throw [ArgumentException]::new('같은 적용 시작일의 기간이 이미 있습니다.') }
    $rule = Get-WtWorkHours -Date $From
    $next = $script:values.Clone()
    $list = @(@(Get-WtSetting 'work.periods') | Where-Object { $null -ne $_ }) + @(ConvertTo-WtWorkPeriodItem $null $From $rule)
    $next['work.periods'] = $list
    Save-WtSettings $next @{ 'work.periods' = $list }
}

function Remove-WtWorkPeriod([string]$From) {
    if (-not $From) { throw [ArgumentException]::new('처음부터 규칙은 지울 수 없습니다.') }
    if ($null -eq $script:values) { Initialize-WtSettings }
    $raw = @(Get-WtSetting 'work.periods')
    $list = @($raw | Where-Object { -not ((Test-WtSettingsObject $_) -and [string](Get-WtSettingsField $_ 'from') -ceq $From) })
    if ($list.Count -eq $raw.Count) { throw [ArgumentException]::new("없는 업무시간 기간입니다: $From") }
    $next = $script:values.Clone()
    $next['work.periods'] = $list
    Save-WtSettings $next @{ 'work.periods' = $list }
}

function Set-WtSetting([string]$Key, $Value, [switch]$Deferred, [switch]$UiState) {
    if ($null -eq $script:values) { Initialize-WtSettings }
    if ($Key -in $script:workKeys) {
        $hours = Get-WtWorkHours -From ''
        $hours[$Key] = $Value
        Set-WtWorkHours $hours -Deferred:$Deferred
        return
    }
    $next = $script:values.Clone()
    if ($script:defaults.ContainsKey($Key) -and (Test-WtSameValue $script:defaults[$Key] $Value)) {
        [void]$next.Remove($Key)
    } else {
        $next[$Key] = $Value
    }
    Save-WtSettings $next @{ $Key = $Value } -Deferred:$Deferred -UiState:$UiState
}

function Save-WtSettings([hashtable]$Next, [hashtable]$Changes, [switch]$Deferred, [switch]$UiState) {
    $sorted = [ordered]@{}
    foreach ($k in ($Next.Keys | Sort-Object)) { $sorted[$k] = $Next[$k] }
    Write-WtJsonFile (Get-WtSettingsPath) ([ordered]@{ schema = 1; values = $sorted }) -Deferred:$Deferred
    $script:values = $Next
    if ($Changes.Keys -like 'work.*') {
        $script:periodCache = $null
        $script:hoursCache = @{}; $script:hoursDay = [datetime]::Today
    }
    if (!$UiState) { $script:settingsVersion++ }
    $firstError = $null
    foreach ($k in $Changes.Keys) {
        foreach ($h in @($script:handlers)) {
            try { & $h $k $Changes[$k] }
            catch { if ($null -eq $firstError) { $firstError = $_ } }
        }
    }
    if ($null -ne $firstError) { throw $firstError }
}

function Register-WtSettingHandler([scriptblock]$Handler) { $script:handlers.Add($Handler) }

Export-ModuleMember -Function Get-WtSettingsVersion, Get-WtSettingsPath, Initialize-WtSettings, Register-WtSettingDefault, Get-WtSetting,
    Set-WtSetting, Register-WtSettingHandler, Get-WtWorkHours, Get-WtWorkHoursErrors, Set-WtWorkHours, Test-WtWorkSetupRequired,
    Get-WtWorkPeriods, Add-WtWorkPeriod, Remove-WtWorkPeriod, Get-WtHalfDaySplit
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Settings.psm1 끝 ----

# ---- core\Calendar.psm1 ----
New-Module -Name 'WorkTool.Calendar' -ScriptBlock {
# 달력 공용 데이터. 탭 이름을 쓰지 않는다.
# 휴무일(공휴일 · 회사 휴무 · 개인 휴무)은 여러 탭이 같이 쓰는 날짜 데이터라 코어에 둔다(일정 달력 표시 · 근태 휴가 일수 계산).
# 탭끼리 서로 부르지 않으므로 탭은 이 모듈의 함수만 부른다. 그래서 어떤 탭을 빼도 휴무일과 다른 탭의 계산은 그대로다.
# 저장소 holidays.json (schema 1). 항목 하나 = 하루:
#   id, date("yyyy-MM-dd"), name, kind(public 공휴일 · company 회사 휴무 · personal 개인 휴무), note,
#   created, updated, deleted, origin({ from: "paste" · "manual", at } 등)
#   - 연휴는 날마다 한 항목. 같은 날에 여러 항목이 있어도 된다(계산에는 하루로 센다)
#   - 모르는 kind가 든 항목은 읽기 전용이고 계산에서 뺀다. 저장할 때는 그대로 둔다
#   - 날짜를 못 읽는 항목은 「고칠 항목」으로 두고 계산에서 뺀다. 나머지 항목은 그대로 쓴다
# 공휴일은 앱이 해마다 계산해 채운다(Update-WtAutoHolidays, 설정 holidays.auto). 외부에서 받아오지 않는다.
# 임시공휴일 · 선거일 · 회사 · 개인 휴무는 사람이 넣는다(설정 → 휴무일, 회사 휴무는 일정 달력 우클릭으로도). 붙여 넣기도 그대로 쓸 수 있다.

$ErrorActionPreference = 'Stop'

$script:holidaySchema = 1
$script:holidayKinds = @('public', 'company', 'personal')
$script:holidayCache = $null
$script:calendarSources = [Collections.Generic.List[object]]::new()
$script:calendarStoreVersion = 0L
$script:calendarStores = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)   # 출처의 저장소 선언. 자료나 계산 결과는 보관하지 않는다.
Register-WtSettingDefault 'holidays.auto' $true   # 공휴일 자동 채우기

function ConvertFrom-WtHolidayItem($Item) {
    $e = [ordered]@{ Id = [string]$Item.id; Item = $Item; State = 'ok'; Problem = ''; Date = $null; DateText = [string]$Item.date
        Name = [string]$Item.name; Kind = [string]$Item.kind; Note = [string]$Item.note }
    if (Test-WtDeleted $Item) { $e.State = 'deleted'; return [pscustomobject]$e }
    $e.Date = ConvertFrom-WtDateText $e.DateText
    if (-not (Test-WtRecordObject $Item)) { $e.State = 'broken'; $e.Problem = '항목 모양이 틀렸습니다'; return [pscustomobject]$e }
    $common = Get-WtRecordProblem $Item
    if (-not $e.Id) { $e.State = 'broken'; $e.Problem = 'id가 없습니다' }
    elseif ($common) { $e.State = 'broken'; $e.Problem = $common }
    elseif ($script:holidayKinds -cnotcontains $e.Kind) { $e.State = 'readonly'; $e.Problem = "새 버전의 휴무 종류입니다: '$($e.Kind)'" }   # 모르는 값이 틀린 값보다 먼저
    elseif (-not $e.Date) { $e.State = 'broken'; $e.Problem = "날짜를 읽지 못했습니다: '$($e.DateText)'" }
    [pscustomobject]$e
}

<#
휴무일 저장소를 읽는다. 파일이 바뀌지 않았으면 앞서 읽은 것을 돌려준다.
@{ Store = 저장소 핸들(저장할 때 넘긴다); Items = 저장된 항목 그대로(null · 깨진 항목 포함, 저장할 때 이것을 고친다)
   Entries = 항목마다 ConvertFrom-WtHolidayItem; Error = 못 읽었으면 이유, 아니면 $null }
못 읽어도 예외를 올리지 않는다(부르는 탭의 화면 · 계산이 멈추지 않게). 그때 핸들은 저장을 거부한다
#>
function Get-WtHolidayData {
    Get-WtConvertedStore -Name 'holidays' -Schema $script:holidaySchema -Convert ${function:ConvertFrom-WtHolidayItem} -Cache ([ref]$script:holidayCache)
}

function Get-WtHolidayDates([Nullable[datetime]]$From, [Nullable[datetime]]$To) {
    $set = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($e in (Get-WtHolidayData).Entries) {
        if ($e.State -ne 'ok') { continue }
        if ($null -ne $From -and $e.Date -lt ([datetime]$From).Date) { continue }
        if ($null -ne $To -and $e.Date -gt ([datetime]$To).Date) { continue }
        [void]$set.Add($e.DateText)
    }
    , $set
}

function Save-WtHolidayItems($Store, [object[]]$Items) {
    [void](Save-WtStore -Store $Store -Items @(Compress-WtDeletedItems @($Items)))
    $script:holidayCache = $null
}

function Set-WtHolidayDate($Store, [string]$Date, [string]$Kind, [bool]$Enabled = $true, [string]$Name = '', [string]$Note = '', [string]$At = (Get-WtStamp)) {
    $reason = ''
    if ($Store.Name -cne 'holidays' -or -not (ConvertFrom-WtDateText $Date) -or $Kind -cnotin $script:holidayKinds -or -not (ConvertFrom-WtStamp $At)) {
        $reason = '휴무일 핸들 · 날짜 · 종류 · 앱 시각을 확인하세요'
    }
    if ($reason) { return [pscustomobject]@{ Success = $false; Reason = $reason; Store = $Store } }
    $edit = Get-WtRecordEdit $Store ''
    $matches = @($edit.Items | Where-Object { (ConvertFrom-WtHolidayItem $_).State -eq 'ok' -and $_.date -ceq $Date -and $_.kind -ceq $Kind })
    if ($Enabled) {
        if ($matches.Count) {
            foreach ($item in $matches) { Set-WtField $item 'name' $Name; Set-WtField $item 'note' $Note; Set-WtItemEdited $item $At }
        } else {
            $edit.Items += , [pscustomobject][ordered]@{ id = New-WtId; date = $Date; name = $Name; kind = $Kind; note = $Note; rev = 0
                created = $At; updated = $At; deleted = $null; origin = $null }
        }
    } else { foreach ($item in $matches) { [void](Set-WtRecordDeleted $item $true $At) } }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:holidayCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Store = $next }
}

function ConvertFrom-WtHolidayPaste([string]$Text, [int]$Year) {
    $items = [Collections.Generic.List[object]]::new()
    $errors = [Collections.Generic.List[object]]::new()
    $seen = @{}
    $n = 0
    foreach ($line in ($Text -split '\r\n|\n|\r')) {
        $n++
        if (-not $line.Trim()) { continue }
        $reason = ''
        if ($Year -lt 1900 -or $Year -gt 2199) { $reason = '연도는 1900~2199로 적으세요' }
        elseif ($line -notmatch '^\s*([0-9]{4}-[0-9]{2}-[0-9]{2})[\t ]+(.+?)\s*$') { $reason = 'yyyy-MM-dd 이름 순서로 적으세요' }
        else {
            $dateText = $Matches[1]; $nameText = $Matches[2].Trim()
            $dateValue = ConvertFrom-WtDateText $dateText
            if (-not $dateValue) { $reason = '없는 날짜입니다' }
            elseif ($dateValue.Year -ne $Year) { $reason = '고른 해의 날짜가 아닙니다' }
            elseif (-not $nameText) { $reason = '공휴일 이름이 없습니다' }
            elseif ($seen.ContainsKey($dateText) -and $seen[$dateText] -cne $nameText) { $reason = '같은 날짜에 다른 이름이 있습니다' }
            elseif (-not $seen.ContainsKey($dateText)) {
                $seen[$dateText] = $nameText
                $items.Add([pscustomobject]@{ Date = $dateText; Name = $nameText })
            }
        }
        if ($reason) { $errors.Add([pscustomobject]@{ Line = $n; Text = $line; Reason = $reason }) }
    }
    if (-not $n -or $Year -lt 1900 -or $Year -gt 2199) {
        if (-not $errors.Count) { $errors.Add([pscustomobject]@{ Line = 0; Text = ''; Reason = '연도는 1900~2199로 적으세요' }) }
    }
    [pscustomobject]@{ Success = $errors.Count -eq 0; Reason = $(if ($errors.Count) { '잘못된 줄을 고친 뒤 다시 확인하세요' } else { '' })
        Items = $items.ToArray(); Errors = $errors.ToArray(); Year = $Year }
}

function Import-WtHolidayPaste($Store, [string]$Text, [int]$Year, [string]$At = (Get-WtStamp)) {
    $parsed = ConvertFrom-WtHolidayPaste $Text $Year
    if ($Store.Name -cne 'holidays' -or -not (ConvertFrom-WtStamp $At)) { $parsed.Success = $false; $parsed.Reason = '휴무일 핸들 · 앱 시각을 확인하세요' }
    if (-not $parsed.Items.Count -and $parsed.Success) { $parsed.Success = $false; $parsed.Reason = '빈 목록으로 공휴일을 지우지 않습니다' }
    if (-not $parsed.Success) { return [pscustomobject]@{ Success = $false; Reason = $parsed.Reason; Errors = $parsed.Errors; Store = $Store } }
    $edit = Get-WtRecordEdit $Store ''
    $wanted = @{}
    foreach ($entry in $parsed.Items) { $wanted[$entry.Date] = $entry.Name }
    $kept = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($item in $edit.Items) {
        $entry = ConvertFrom-WtHolidayItem $item
        if ($entry.State -ne 'ok' -or $entry.Kind -cne 'public' -or $entry.Date.Year -ne $Year) { continue }
        if ($wanted.ContainsKey($entry.DateText) -and $kept.Add($entry.DateText)) {
            Set-WtField $item 'name' $wanted[$entry.DateText]
            Set-WtItemEdited $item $At
        } else { [void](Set-WtRecordDeleted $item $true $At) }
    }
    foreach ($entry in $parsed.Items) {
        if (-not $kept.Add($entry.Date)) { continue }
        $edit.Items += , [pscustomobject][ordered]@{ id = New-WtId; date = $entry.Date; name = $entry.Name; kind = 'public'; note = ''; rev = 0
            created = $At; updated = $At; deleted = $null; origin = [pscustomobject]@{ from = 'paste'; at = $At } }
    }
    $next = Save-WtStore $Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At))
    $script:holidayCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Errors = @(); Store = $next }
}

# ---- 공휴일 자동 계산
$script:lunar = [Globalization.KoreanLunisolarCalendar]::new()
$script:substituteFrom = @{ lunar = [datetime]'2014-01-01'; child = [datetime]'2014-01-01'; national = [datetime]'2021-08-15'; late = [datetime]'2023-05-04' }

function ConvertFrom-WtLunarDate([int]$Year, [int]$Month, [int]$Day) {
    $leap = $script:lunar.GetLeapMonth($Year)
    $index = if ($leap -gt 0 -and $Month -ge $leap) { $Month + 1 } else { $Month }
    $script:lunar.ToDateTime($Year, $index, $Day, 0, 0, 0, 0).Date
}

function Get-WtKoreanHolidays([int]$Year) {
    if ($Year -lt 2000 -or $Year -gt 2050) { return @() }
    $base = [Collections.Generic.List[object]]::new()
    foreach ($f in @(@(1, 1, '신정', ''), @(3, 1, '삼일절', 'national'), @(5, 5, '어린이날', 'child'), @(6, 6, '현충일', ''),
            @(8, 15, '광복절', 'national'), @(10, 3, '개천절', 'national'), @(10, 9, '한글날', 'national'), @(12, 25, '성탄절', 'late'))) {
        $base.Add([pscustomobject]@{ Date = [datetime]::new($Year, $f[0], $f[1]); Name = $f[2]; Rule = $f[3]; Group = $f[2]; End = $null })
    }
    $base.Add([pscustomobject]@{ Date = (ConvertFrom-WtLunarDate $Year 4 8); Name = '부처님오신날'; Rule = 'late'; Group = '부처님오신날'; End = $null })
    foreach ($p in @(@(1, 1, '설날'), @(8, 15, '추석'))) {
        $day = ConvertFrom-WtLunarDate $Year $p[0] $p[1]
        foreach ($k in -1, 0, 1) {
            $base.Add([pscustomobject]@{ Date = $day.AddDays($k); Name = $(if ($k) { "$($p[2]) 연휴" } else { $p[2] }); Rule = 'lunar'; Group = $p[2]; End = $day.AddDays(1) })
        }
    }
    $taken = [Collections.Generic.HashSet[datetime]]::new()
    foreach ($b in $base) { [void]$taken.Add($b.Date) }
    $needs = [Collections.Generic.List[object]]::new()
    foreach ($group in @($base | Group-Object { $_.Date.Ticks } | Sort-Object { [long]$_.Name })) {
        $here = @($group.Group)
        $date = $here[0].Date
        $eligible = @($here | Where-Object { $_.Rule -and $date -ge $script:substituteFrom[$_.Rule] })
        if (-not $eligible.Count) { continue }
        $overlap = @($here | ForEach-Object Group | Select-Object -Unique).Count -ge 2
        $weekend = @($eligible | Where-Object { $date.DayOfWeek -eq 'Sunday' -or ($_.Rule -ne 'lunar' -and $date.DayOfWeek -eq 'Saturday') }).Count -gt 0
        if (-not $overlap -and -not $weekend) { continue }
        $anchor = $date
        foreach ($e in $eligible) { if ($e.End -and $e.End -gt $anchor) { $anchor = $e.End } }
        $needs.Add([pscustomobject]@{ Anchor = $anchor; Name = (@($eligible | ForEach-Object Group | Select-Object -Unique) -join ' · ') })
    }
    $result = [Collections.Generic.List[object]]::new()
    foreach ($b in $base) { $result.Add([pscustomobject]@{ Date = $b.Date; DateText = (ConvertTo-WtDateText $b.Date); Name = $b.Name }) }
    foreach ($n in @($needs | Sort-Object Anchor)) {
        $d = $n.Anchor.AddDays(1)
        while ($d.DayOfWeek -eq 'Saturday' -or $d.DayOfWeek -eq 'Sunday' -or $taken.Contains($d)) { $d = $d.AddDays(1) }
        [void]$taken.Add($d)
        $result.Add([pscustomobject]@{ Date = $d; DateText = (ConvertTo-WtDateText $d); Name = "대체공휴일 ($($n.Name))" })
    }
    @($result | Sort-Object Date, Name)
}

<#
자동 공휴일을 holidays.json에 채운다(공휴일 · origin.from = auto). 해마다 한 번만 채우고, 채운 해를 맨 위 autoYears에 적는다.
그래서 사람이 지운 날은 되살아나지 않고, 고친 이름도 그대로다. 그날 이미 공휴일이 있으면(붙여 넣기 · 직접) 더하지 않는다.
-Force(설정의 「다시 계산」)는 그 해의 자동 항목을 계산 결과로 다시 맞춘다(지운 자동 항목은 되살리고, 계산에 없는 자동 항목은 지운다).
설정 holidays.auto가 꺼져 있으면 아무것도 하지 않는다(-Force는 끈 상태에서도 쓴다).
돌려주는 값: Success · Reason · Added(더한 수) · Store
#>
function Update-WtAutoHolidays([int[]]$Years, [string]$At = (Get-WtStamp), [switch]$Force) {
    $data = Get-WtHolidayData
    $fail = [pscustomobject]@{ Success = $false; Reason = ''; Added = 0; Store = $data.Store }
    if ($data.Error) { $fail.Reason = $data.Error; return $fail }
    if (-not (ConvertFrom-WtStamp $At)) { $fail.Reason = '앱 시각을 확인하세요'; return $fail }
    if (-not $Force -and -not [bool](Get-WtSetting 'holidays.auto')) { return [pscustomobject]@{ Success = $true; Reason = ''; Added = 0; Store = $data.Store } }
    $doneYears = [Collections.Generic.SortedSet[int]]::new()
    $saved = if ($data.Store.Doc) { $data.Store.Doc.PSObject.Properties['autoYears'] } else { $null }
    if ($saved) { foreach ($y in @($saved.Value)) { $n = 0; if ([int]::TryParse([string]$y, [ref]$n)) { [void]$doneYears.Add($n) } } }
    $todo = @($Years | Where-Object { $_ -ge 2000 -and $_ -le 2050 -and ($Force -or -not $doneYears.Contains($_)) } | Select-Object -Unique)
    if (-not $todo.Count) { return [pscustomobject]@{ Success = $true; Reason = ''; Added = 0; Store = $data.Store } }
    $edit = Get-WtRecordEdit $data.Store ''
    $added = 0
    foreach ($year in $todo) {
        $want = @{}
        foreach ($h in (Get-WtKoreanHolidays $year)) { if (-not $want.ContainsKey($h.DateText)) { $want[$h.DateText] = $h.Name } }
        $public = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($item in $edit.Items) {
            $entry = ConvertFrom-WtHolidayItem $item
            if ($entry.State -ne 'ok' -or $entry.Date.Year -ne $year -or $entry.Kind -cne 'public') { continue }
            $origin = Get-WtField $item 'origin'
            $from = if (Test-WtRecordObject $origin) { [string](Get-WtField $origin 'from') } else { '' }
            if ($Force -and $from -ceq 'auto' -and -not $want.ContainsKey($entry.DateText)) { [void](Set-WtRecordDeleted $item $true $At); continue }
            [void]$public.Add($entry.DateText)
        }
        foreach ($dateText in @($want.Keys | Sort-Object)) {
            if (-not $public.Add($dateText)) { continue }
            $edit.Items += , [pscustomobject][ordered]@{ id = New-WtId; date = $dateText; name = $want[$dateText]; kind = 'public'; note = ''; rev = 0
                created = $At; updated = $At; deleted = $null; origin = [pscustomobject]@{ from = 'auto'; at = $At } }
            $added++
        }
        [void]$doneYears.Add($year)
    }
    $next = Save-WtStore $data.Store @(Compress-WtDeletedItems $edit.Items -Now (ConvertFrom-WtStamp $At)) -Extra @{ autoYears = @($doneYears) }
    $script:holidayCache = $null
    [pscustomobject]@{ Success = $true; Reason = ''; Added = $added; Store = $next }
}

function Get-WtHolidayCalendarItems([datetime]$From, [datetime]$To) {
    $data = Get-WtHolidayData
    if ($data.Error) { throw $data.Error }
    foreach ($entry in $data.Entries) {
        if ($entry.State -ne 'ok' -or $entry.Date -lt $From.Date -or $entry.Date -gt $To.Date) { continue }
        [pscustomobject]@{ Date = $entry.Date; Kind = $entry.Kind; Text = $entry.Name; Style = 'Sub'; AllDay = $true; Time = $null; Id = $entry.Id; Page = '' }
    }
}

function Register-WtCalendarSource([string]$Id, [scriptblock]$CalendarItems, [string]$Page = '') {
    if (-not $Id) { throw '달력 출처 id가 필요합니다.' }
    [void]$script:calendarStores.Remove($Id)
    for ($i = $script:calendarSources.Count - 1; $i -ge 0; $i--) {
        if ($script:calendarSources[$i].Id -ceq $Id) { $script:calendarSources.RemoveAt($i) }
    }
    if ($null -ne $CalendarItems) { $script:calendarSources.Add([pscustomobject]@{ Id = $Id; Page = $Page; CalendarItems = $CalendarItems }) }
}

function Get-WtCalendarSource { $script:calendarSources.ToArray() }

function Register-WtCalendarStores([string]$Id, [string[]]$Names) {
    $script:calendarStoreVersion++
    $script:calendarStores[$Id] = @{ Names = @($Names); Version = $script:calendarStoreVersion }
}
function Get-WtCalendarStoreRegistration([string]$Id) {
    if ($script:calendarStores.ContainsKey($Id)) { $script:calendarStores[$Id] }
}

Register-WtCalendarSource -Id 'holidays' -CalendarItems { param([datetime]$From, [datetime]$To) Get-WtHolidayCalendarItems $From $To }
Register-WtCalendarStores -Id 'holidays' -Names @('holidays')

Export-ModuleMember -Function Register-WtCalendarStores, Get-WtCalendarStoreRegistration, ConvertFrom-WtHolidayItem, Get-WtHolidayData, Get-WtHolidayDates, Save-WtHolidayItems,
    Set-WtHolidayDate, ConvertFrom-WtHolidayPaste, Import-WtHolidayPaste, Get-WtHolidayCalendarItems, Register-WtCalendarSource, Get-WtCalendarSource,
    ConvertFrom-WtLunarDate, Get-WtKoreanHolidays, Update-WtAutoHolidays
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Calendar.psm1 끝 ----

# ---- core\Theme.psm1 ----
New-Module -Name 'WorkTool.Theme' -ScriptBlock {
# 밝은 테마의 값. 기준: apps/WorkTool/design/README.md 3판 2~5절.
# 기존 B.* · F.* 키는 호환 별칭으로 남긴다. 파스텔 하나 = 옅은 색(Tint) + 강조색(Accent)이고, 면 · 선은 $script:tinted로 계산한다.
$ErrorActionPreference = 'Stop'
$script:themeBrushes = @{} # 고정된 브러시만 공유한다. 사전과 DynamicResource 연결은 각각 유지한다.
$script:themeMetrics = @{} # 글자 배율별 불변 값. 정의는 아래 typeRamp · fonts · dimensions 한 곳을 따른다.

$script:defaultPalette = 'sky'
$script:palettes = [ordered]@{
    sky    = @{ Label = '하늘'; Tint = '#DCEBFA'; Accent = '#226EBE' }
    pink   = @{ Label = '분홍'; Tint = '#FADDE8'; Accent = '#B83D69' }
    green  = @{ Label = '연두'; Tint = '#E1F1CF'; Accent = '#3F7D20' }
    yellow = @{ Label = '노랑'; Tint = '#FBEDBF'; Accent = '#856000' }
    purple = @{ Label = '보라'; Tint = '#E9E0F8'; Accent = '#7048B8' }
    gray   = @{ Label = '회색'; Tint = '#E3E7EC'; Accent = '#56606D' }
    black  = @{ Label = '검정'; Tint = '#DEDFE2'; Accent = '#2B2F36' }
}
$script:tinted = @{
    'Bg.Canvas' = @('#FFFFFF', 0.55); 'Bg.Subtle' = @('#FFFFFF', 0.72); 'Bg.Selected' = @('#FFFFFF', 0.35)
    'Code.InlineBg' = @('#FFFFFF', 0)
    'Fill.Hover.Surface' = @('#FFFFFF', 0.65); 'Fill.Pressed.Surface' = @('#FFFFFF', 0.45)
    'Fill.Hover.Canvas' = @('#FFFFFF', 0.3); 'Fill.Pressed.Canvas' = @('#FFFFFF', 0.12); 'Fill.Selected.Nav' = @('#FFFFFF', 0)
    'Fill.Hover.Subtle' = @('#FFFFFF', 0.5); 'Fill.Pressed.Subtle' = @('#FFFFFF', 0.3)
    'Border.Muted' = @('#EFEFEF', 0.55); 'Border.Default' = @('#D8D8D8', 0.6); 'Border.Strong' = @('#C2C2C2', 0.6)
}
$script:fixed = @{
    'Tint.Off' = '#E3E7EC'; 'Tint.Off.Row' = '#EDF0F3'; 'Tint.Both' = '#FBEDBF'; 'Tint.Both.Row' = '#FDF5DC'
    'Mail.Red' = '#C00000'; 'Mail.Link' = '#0563C1'   # 메일 안의 색. 보내는 메일과 같아서 파스텔을 따르지 않는다
    'Tint.Due' = '#FBE1D8'; 'Bg.Surface' = '#FFFFFF'; 'Bg.Raised' = '#FFFFFF'; 'Border.Control' = '#74808F'
    'Text.Primary' = '#1D2B3A'; 'Text.Secondary' = '#465668'; 'Text.Tertiary' = '#526172'; 'Text.Disabled' = '#A3AAB4'
    OnAccent = '#FFFFFF'; 'Overlay.Ink' = '#000000'
    'Status.Success.Icon' = '#1E7F47'; 'Status.Success.Text' = '#1A6E3E'; 'Status.Success.Bg' = '#E6F4EC'
    'Status.Warning.Icon' = '#A86500'; 'Status.Warning.Text' = '#8A5300'; 'Status.Warning.Bg' = '#FCF2DE'
    'Status.Error.Icon' = '#C42F29'; 'Status.Error.Text' = '#B42820'; 'Status.Error.Bg' = '#FBE9E7'
    'Status.Neutral.Icon' = '#6B7380'; 'Status.Neutral.Bg' = '#EEF0F3'
    'Cal.Leave.Text' = '#0B6B69'; 'Cal.Leave.Bg' = '#E2F1F0'
    'Cal.Overtime.Text' = '#6A44B5'; 'Cal.Overtime.Bg' = '#F0ECFA'
    'Cal.Saturday' = '#2457B0'
    'Callout.Blue' = '#1A5BBE'; 'Callout.BlueBg' = '#E8F0FC'
    'Code.Command' = '#6639BA'; 'Code.String' = '#0A3069'; 'Code.Keyword' = '#C4243B'; 'Code.Variable' = '#953800'
}
$script:colorAliases = @{
    Card = 'Bg.Surface'; Text = 'Text.Primary'; SubText = 'Text.Secondary'; NavText = 'Text.Primary'
    Border = 'Border.Default'; Divider = 'Border.Muted'; InputBorder = 'Border.Control'
    Chip = 'Bg.Subtle'; ChipText = 'Text.Secondary'; Danger = 'Status.Error.Text'; DangerBg = 'Status.Error.Bg'
    Success = 'Status.Success.Text'; SuccessBg = 'Status.Success.Bg'; Warn = 'Status.Warning.Text'; WarnBg = 'Status.Warning.Bg'
    AccentHover = 'Accent.Hover'; AccentStrong = 'Accent.Text'; AccentSoft = 'Bg.Selected'
    Hover = 'Fill.Hover.Surface'; Sidebar = 'Bg.Canvas'; WindowBg = 'Bg.Canvas'
    'Status.Info.Icon' = 'Accent'; 'Status.Info.Text' = 'Text.Primary'; 'Status.Info.Bg' = 'Bg.Selected'
    'Status.Neutral.Text' = 'Text.Secondary'; 'Cal.Work' = 'Fill.Hover.Canvas'; 'Cal.Holiday' = 'Status.Error.Text'; 'Cal.DayOff' = 'Bg.Subtle'
    'Att.Work' = 'Status.Neutral.Text'; 'Att.WorkBg' = 'Status.Neutral.Bg'
    'Att.Trip' = 'Status.Neutral.Text'; 'Att.TripBg' = 'Status.Neutral.Bg'
    'Att.Over' = 'Cal.Overtime.Text'; 'Att.OverBg' = 'Cal.Overtime.Bg'
    'Att.Leave' = 'Cal.Leave.Text'; 'Att.LeaveBg' = 'Cal.Leave.Bg'
    'Md.QuoteBar' = 'Border.Strong'; 'Md.Mark' = 'Bg.Selected'
    'Callout.Teal' = 'Cal.Leave.Text'; 'Callout.TealBg' = 'Cal.Leave.Bg'
    'Callout.Green' = 'Status.Success.Text'; 'Callout.GreenBg' = 'Status.Success.Bg'
    'Callout.Orange' = 'Status.Warning.Text'; 'Callout.OrangeBg' = 'Status.Warning.Bg'
    'Callout.Red' = 'Status.Error.Text'; 'Callout.RedBg' = 'Status.Error.Bg'
    'Callout.Purple' = 'Cal.Overtime.Text'; 'Callout.PurpleBg' = 'Cal.Overtime.Bg'
    'Callout.Gray' = 'Status.Neutral.Text'; 'Callout.GrayBg' = 'Status.Neutral.Bg'
    'Code.Bg' = 'Bg.Subtle'; 'Code.Comment' = 'Text.Tertiary'
    'Code.Number' = 'Text.Primary'; 'Code.Type' = 'Text.Primary'; 'Code.Attr' = 'Text.Primary'
    'Code.Inserted' = 'Status.Success.Text'; 'Code.Deleted' = 'Status.Error.Text'
    'Dia.NodeBg' = 'Bg.Subtle'; 'Dia.NodeLine' = 'Border.Control'; 'Dia.Line' = 'Text.Secondary'
    'Dia.GroupBg' = 'Bg.Subtle'; 'Dia.GroupLine' = 'Border.Strong'
    'Dia.NoteBg' = 'Status.Warning.Bg'; 'Dia.NoteLine' = 'Status.Warning.Icon'
}
$script:fontScales = @{ s = 0.93; m = 1.0; l = 1.12 }
$script:lineHeights = @{ s = 22; m = 24; l = 28 }
$script:paragraphGaps = @{ s = 4; m = 8; l = 12 }
$script:bodyWidths = @{ s = 0.96; m = 1.0; l = 1.04 }
$script:typeRamp = @{
    Caption = @(12, 400, 16); Body = @(14, 400, 20); BodyStrong = @(14, 600, 20)
    Subtitle = @(16, 600, 24); Title = @(20, 400, 28); Display = @(24, 400, 32); Code = @(14, 400, 20); 'Code.Dense' = @(12, 400, 18)
    'Memo.Body' = @(15, 400, 24); 'Memo.H1' = @(24, 600, 32); 'Memo.H2' = @(18, 600, 26)
    'Memo.H3' = @(16, 600, 24); 'Memo.H4' = @(15, 600, 24); 'Memo.H5' = @(14, 600, 22)
    'Memo.H6' = @(14, 600, 22); 'Memo.Code' = @(14, 400, 20)
    'Memo.Marker' = @(9, 400, 24)
}
$script:fontAliases = @{ Small = 'Caption'; MdH2 = 'Memo.H2'; MdH3 = 'Memo.H3' }
$script:fonts = @{
    UI = 'Segoe UI Variable Text, Segoe UI, Malgun Gothic'
    Icon = 'Segoe Fluent Icons, Segoe MDL2 Assets'
    Mono = 'Consolas, Malgun Gothic'
}
$script:dimensions = @{
    'Radius.Small' = 2; 'Radius.Control' = 4; 'Radius.Card' = 8; 'Radius.Overlay' = 8
    'Line.Focus' = 2
    'Height.Control' = 32; 'Height.Compact' = 28; 'Height.Row2' = 48; 'Height.MemoRow' = 52
    'Height.PanelHeader' = 40; 'Height.Header' = 56; 'Height.Tab' = 36; 'Height.MemoTabBar' = 40; 'Height.MemoTab' = 28; 'Height.StatusBar' = 24
    'Height.Chip' = 20; 'Height.FilterChip' = 24; 'Height.Checklist' = 28
    'ToolTip.MaxWidth' = 320; 'ToolTip.InitialShowDelay' = 400; 'ToolTip.BetweenShowDelay' = 100
}
$script:dictionaries = [Collections.Generic.List[WeakReference]]::new()
$script:themeHandlerRegistered = $false

function ConvertFrom-WtHex([string]$Hex) {
    $h = $Hex.TrimStart('#')
    @([Convert]::ToInt32($h.Substring(0, 2), 16), [Convert]::ToInt32($h.Substring(2, 2), 16), [Convert]::ToInt32($h.Substring(4, 2), 16))
}
function Get-WtMixedColor([string]$A, [string]$B, [double]$T) {
    $x = ConvertFrom-WtHex $A
    $y = ConvertFrom-WtHex $B
    $c = for ($i = 0; $i -lt 3; $i++) { [int][Math]::Round($x[$i] * (1 - $T) + $y[$i] * $T) }
    '#{0:X2}{1:X2}{2:X2}' -f $c[0], $c[1], $c[2]
}
function Get-WtLuminance([string]$Hex) {
    $lin = foreach ($v in (ConvertFrom-WtHex $Hex)) {
        $s = $v / 255
        if ($s -le 0.04045) { $s / 12.92 } else { [Math]::Pow(($s + 0.055) / 1.055, 2.4) }
    }
    0.2126 * $lin[0] + 0.7152 * $lin[1] + 0.0722 * $lin[2]
}
function Get-WtContrast([string]$A, [string]$B) {
    $la = Get-WtLuminance $A
    $lb = Get-WtLuminance $B
    ([Math]::Max($la, $lb) + 0.05) / ([Math]::Min($la, $lb) + 0.05)
}
function Get-WtPalette { $script:palettes }

function Get-WtThemeColors([string]$Name = [string](Get-WtSetting 'theme.color')) {
    $p = $script:palettes[$Name]
    if (-not $p) { $p = $script:palettes[$script:defaultPalette] }
    $c = $script:fixed.Clone()
    foreach ($key in $script:tinted.Keys) { $c[$key] = Get-WtMixedColor $p.Tint $script:tinted[$key][0] $script:tinted[$key][1] }
    $c.Accent = $p.Accent; $c['Accent.Text'] = $p.Accent
    $c['Accent.Hover'] = Get-WtMixedColor $p.Accent '#000000' 0.1272
    $c['Accent.Pressed'] = Get-WtMixedColor $p.Accent '#000000' 0.2399
    $c['Accent.Later'] = Get-WtMixedColor $p.Accent '#FFFFFF' 0.6
    $textInfo = (Get-Culture).TextInfo
    foreach ($key in $script:palettes.Keys) {
        $c["Accent.$($textInfo.ToTitleCase($key))"] = $script:palettes[$key].Accent
    }
    foreach ($key in $script:colorAliases.Keys) {
        $target = $script:colorAliases[$key]
        while ($script:colorAliases.ContainsKey($target)) { $target = $script:colorAliases[$target] }
        $c[$key] = $c[$target]
    }
    $c
}
function Get-WtFontScale {
    $scale = $script:fontScales[[string](Get-WtSetting 'ui.fontScale')]
    if ($scale) { [double]$scale } else { 1.0 }
}
function Get-WtFontSize([string]$Name) {
    if ($script:fontAliases.ContainsKey($Name)) { $Name = $script:fontAliases[$Name] }
    $size = if ($Name -eq 'Icon') { 16 } elseif ($Name -eq 'BodyLine') { $script:lineHeights[[string](Get-WtSetting 'ui.bodyLine')] ?? $script:lineHeights.m } else { $script:typeRamp[$Name][0] }
    [double][Math]::Round($size * (Get-WtFontScale), 1)
}
function Get-WtFontName([string]$Name) { $script:fonts[$Name] }
function Get-WtThemeMetrics {
    $scale = Get-WtFontScale
    $lineHeight = Get-WtFontSize 'BodyLine'
    $width = $script:bodyWidths[[string](Get-WtSetting 'ui.bodyWidth')] ?? $script:bodyWidths.m
    $metricKey = "$scale|$lineHeight|$width"
    if ($script:themeMetrics.ContainsKey($metricKey)) { return $script:themeMetrics[$metricKey] }
    $resources = @{}
    foreach ($key in $script:typeRamp.Keys) {
        $ramp = $script:typeRamp[$key]
        $resources["F.$key"] = [double][Math]::Round($ramp[0] * $scale, 1)
        $resources["F.$key.Weight"] = [Windows.FontWeight]::FromOpenTypeWeight($ramp[1])
        $resources["F.$key.LineHeight"] = [double][Math]::Round($ramp[2] * $scale, 1)
    }
    $resources['F.Memo.Body.LineHeight'] = $lineHeight
    $resources['F.Memo.Marker.LineHeight'] = $lineHeight
    $transform = [Windows.Media.ScaleTransform]::new($width, 1)
    $transform.Freeze()
    $resources['F.BodyWidth'] = $transform
    foreach ($key in $script:fontAliases.Keys) { $resources["F.$key"] = $resources["F.$($script:fontAliases[$key])"] }
    $resources['F.Icon'] = Get-WtFontSize 'Icon'
    foreach ($key in $script:fonts.Keys) {
        $resources["Font.$key"] = [Windows.Media.FontFamily]::new($script:fonts[$key])
    }
    $resources['F.Padding.Card'] = [Windows.Thickness]::new(20, 16, 20, 16)
    foreach ($key in $script:dimensions.Keys) {
        $value = [double]$script:dimensions[$key]
        $resources["F.$key"] = if ($key.StartsWith('Radius.')) { [Windows.CornerRadius]::new($value) }
            elseif ($key.StartsWith('Padding.')) { [Windows.Thickness]::new($value) }
            elseif ($key.StartsWith('Height.')) { [double][Math]::Round($value * $scale, 1) }
            elseif ($key.EndsWith('Delay')) { [int]$value } else { $value }
    }
    $script:themeMetrics[$metricKey] = $resources
    $resources
}
function Get-WtBodyParagraphMargin {
    $gap = $script:paragraphGaps[[string](Get-WtSetting 'ui.paragraphGap')] ?? $script:paragraphGaps.m
    [Windows.Thickness]::new(0, 0, 0, $gap)
}
function Update-WtThemeDictionary([Windows.ResourceDictionary]$Dictionary) {
    $localKeys = $null
    if ($Dictionary.MergedDictionaries.Count) {
        $localKeys = [Collections.Generic.HashSet[object]]::new()
        foreach ($key in $Dictionary.Keys) { [void]$localKeys.Add($key) }
    }
    $colors = Get-WtThemeColors
    foreach ($key in $colors.Keys) {
        $hex = $colors[$key]
        if (-not $script:themeBrushes.ContainsKey($hex)) {
            $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($hex))
            $brush.Freeze()
            $script:themeBrushes[$hex] = $brush
        }
        $resourceKey = "B.$key"
        $brush = $script:themeBrushes[$hex]
        if (($null -ne $localKeys -and -not $localKeys.Contains($resourceKey)) -or -not [object]::ReferenceEquals($Dictionary[$resourceKey], $brush)) {
            $Dictionary[$resourceKey] = $brush
        }
    }
    $resources = Get-WtThemeMetrics
    foreach ($key in $resources.Keys) {
        if (($null -ne $localKeys -and -not $localKeys.Contains($key)) -or -not [object]::Equals($Dictionary[$key], $resources[$key])) {
            $Dictionary[$key] = $resources[$key]
        }
    }
}
function New-WtThemeDictionary {
    $d = [Windows.ResourceDictionary]::new()
    Update-WtThemeDictionary $d
    $script:dictionaries.Add([WeakReference]::new($d))
    if (-not $script:themeHandlerRegistered) {
        Register-WtSettingHandler {
            param($key, $value)
            if ($key -notin @('theme.color', 'ui.fontScale', 'ui.bodyLine', 'ui.bodyWidth')) { return }
            for ($i = $script:dictionaries.Count - 1; $i -ge 0; $i--) {
                $live = $script:dictionaries[$i].Target
                if ($live) { Update-WtThemeDictionary $live } else { $script:dictionaries.RemoveAt($i) }
            }
        }
        $script:themeHandlerRegistered = $true
    }
    $d
}
function Get-WtColorBrush([string]$Hex) {
    if ($Hex -notmatch '^#[0-9A-Fa-f]{6}$') { return }
    $key = $Hex.ToUpperInvariant()
    if (-not $script:themeBrushes.ContainsKey($key)) {
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($key))
        $brush.Freeze(); $script:themeBrushes[$key] = $brush
    }
    $script:themeBrushes[$key]
}
function Get-WtMailStyle {
    $font = "font-family:'맑은 고딕','Malgun Gothic',sans-serif;font-size:10.0pt;line-height:160%;color:#000000;"
    @{
        Paragraph = 'margin:0cm;' + $font
        List = 'margin-top:0cm;margin-bottom:0cm;'
        Table = 'border-collapse:collapse;border:none;margin:2pt 0cm;'
        Cell = 'border:solid #BFBFBF 1.0pt;padding:3.0pt 6.0pt;vertical-align:top;' + $font
        First = 'background:#F2F2F2;white-space:nowrap;'
        Red = "color:$($script:fixed['Mail.Red']);"
        Link = "color:$($script:fixed['Mail.Link']);text-decoration:underline;"
    }
}
Export-ModuleMember -Function Get-WtColorBrush, Get-WtMailStyle, ConvertFrom-WtHex, Get-WtMixedColor, Get-WtLuminance, Get-WtContrast, Get-WtPalette,
    Get-WtThemeColors, Update-WtThemeDictionary, New-WtThemeDictionary, Get-WtFontScale, Get-WtFontSize, Get-WtFontName, Get-WtBodyParagraphMargin
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Theme.psm1 끝 ----

# ---- core\Ui.psm1 ----
New-Module -Name 'WorkTool.Ui' -ScriptBlock {
# 공통 부품. 버튼 · 입력 칸 · 카드 · 메뉴 항목 같은 모양은 여기서만 정한다.
# 기능(애드온) 모듈은 아래 New-Wt* 함수와 스타일 이름만 쓰고, 색 값이나 글꼴 이름을 직접 쓰지 않는다.
# 색 · 크기는 Theme.psm1의 리소스(B.* · F.* · Font.*)를 DynamicResource로 참조해서, 테마를 바꾸면 바로 반영된다.

$ErrorActionPreference = 'Stop'

$script:ns = 'xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"'
$script:tableHeads = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()

$script:styleParts = @{
    Base = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">

  <!-- 창 짜임 전용 치수: 디자인 2판 6·8절. Theme의 공통 토큰과 분리한다. -->
  <sys:Double x:Key="F.Chrome.Height">32</sys:Double>
  <sys:Double x:Key="F.Nav.Width">48</sys:Double>
  <sys:Double x:Key="F.SidePanel.RailWidth">28</sys:Double>
  <sys:Double x:Key="F.SidePanel.Gap">8</sys:Double>
  <sys:Double x:Key="F.SidePanel.Breakpoint">1200</sys:Double>
  <Style x:Key="Shell.Window" TargetType="Window">
    <Setter Property="Width" Value="1280"/><Setter Property="Height" Value="800"/>
    <Setter Property="MinWidth" Value="1024"/><Setter Property="MinHeight" Value="640"/>
  </Style>
  <Style x:Key="Shell.Brand" TargetType="Border">
    <Setter Property="Width" Value="16"/><Setter Property="Height" Value="16"/>
    <Setter Property="CornerRadius" Value="4"/><Setter Property="Margin" Value="12,0,0,0"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Shell.BrandLetter" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="10"/><Setter Property="FontWeight" Value="Bold"/>
    <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>

  <!-- 키보드 포커스: 바깥 2 + 안쪽 1, 요소에서 1 띄움. 행은 안쪽에 그린다. -->
  <Style x:Key="Focus.Outside" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="-4" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2" CornerRadius="4"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1" CornerRadius="2"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Focus.Inside" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="1" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 글자가 왼쪽 끝에서 바로 시작하는 단추: 왼쪽으로 6 내밀어 첫 글자를 가리지 않는다 -->
  <Style x:Key="Focus.Text" TargetType="Control">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Control">
      <Grid Margin="-6,1,1,1" IsHitTestVisible="False">
        <Border BorderBrush="{DynamicResource B.Text.Primary}" BorderThickness="2"/>
        <Border Margin="2" BorderBrush="{DynamicResource B.Bg.Surface}" BorderThickness="1"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="T.Body" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
  </Style>
  <Style x:Key="T.Sub" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="T.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Title}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Title.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Title.LineHeight}"/>
  </Style>
  <Style x:Key="T.Display" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Display}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Display.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Display.LineHeight}"/>
  </Style>
  <Style x:Key="T.H2" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.BodyStrong}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.BodyStrong.LineHeight}"/>
  </Style>
  <Style x:Key="T.Dialog" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="FontSize" Value="{DynamicResource F.Subtitle}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Subtitle.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Subtitle.LineHeight}"/>
  </Style>
  <Style x:Key="T.Strong" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"/>
  <Style x:Key="T.Icon" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Icon}"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
  </Style>

  <Style x:Key="Card" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Card}"/>
    <Setter Property="Padding" Value="{DynamicResource F.Padding.Card}"/>
  </Style>
  <Style x:Key="Panel.Surface" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="0"/></Style>
  <!-- 첫 실행 업무시간: 창 바탕 가운데의 카드 한 장(폭 600까지, 창이 낮으면 화면이 스크롤된다) -->
  <Style x:Key="Setup.Card" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="MaxWidth" Value="600"/><Setter Property="Margin" Value="24"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Divider" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Divider}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
  </Style>

  <Style x:Key="Btn" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Primary" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <!-- 투명 단추도 Btn의 올림·누름·비활성 글자·포커스 처리를 공유한다. -->
  <Style x:Key="Btn.Flat" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Style.Triggers>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="Transparent"/>
        <Setter Property="BorderBrush" Value="Transparent"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Danger" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <Style x:Key="Btn.Link" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
  </Style>
  <Style x:Key="Btn.Icon" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="MinHeight" Value="0"/>
    <Setter Property="Padding" Value="0"/>
  </Style>
  <Style x:Key="Sidebar.Collapse" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 업무 오른쪽 설명: 공용 보조 칸(Shell.SidePanel) 안의 내용. 안쪽 좌우 16 -->
  <Style x:Key="Workflows.HelpBody" TargetType="StackPanel"><Setter Property="Margin" Value="16,0,16,12"/></Style>
  <Style x:Key="Btn.Chrome" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="46"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.Canvas" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Btn.TitleAction" TargetType="Button" BasedOn="{StaticResource Btn.Canvas}">
    <Setter Property="Width" Value="40"/><Setter Property="Height" Value="32"/>
    <!-- 창 맨 위에 닿으므로 포커스 테두리를 안쪽에 그린다(바깥에 그리면 위가 창 밖으로 잘림, design.md 5.3) -->
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
  </Style>
  <Style x:Key="T.TitleActionIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="14"/></Style>
  <Style x:Key="Btn.Status" TargetType="Button" BasedOn="{StaticResource Btn.Canvas}">
    <Setter Property="FlowDirection" Value="LeftToRight"/>
    <Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="{DynamicResource F.Height.StatusBar}"/>
    <Setter Property="Padding" Value="8,0"/><Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
  </Style>
  <Style x:Key="Shell.StatusText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/>
  </Style>
  <Style x:Key="Shell.StatusIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="FontSize" Value="12"/><Setter Property="Width" Value="12"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
  </Style>
  <DataTemplate x:Key="Shell.StatusItem">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
      <TextBlock x:Name="Icon" Style="{DynamicResource Shell.StatusIcon}" VerticalAlignment="Center"/>
      <TextBlock x:Name="Text" Grid.Column="1" Style="{DynamicResource Shell.StatusText}" VerticalAlignment="Center"/>
    </Grid>
  </DataTemplate>
  <Style x:Key="Shell.StatusBar" TargetType="StatusBar">
    <Setter Property="Height" Value="{DynamicResource F.Height.StatusBar}"/>
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><Grid/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="StatusBar">
      <Border Background="{TemplateBinding Background}"><ItemsPresenter/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Shell.StatusBarItem" TargetType="StatusBarItem">
    <Setter Property="Padding" Value="0"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="StatusBarItem">
      <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Stretch"/>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 보조 창 제목: 내용 자리(왼쪽 8) 안에서 메인 창과 같이 왼쪽 8 · 위아래 12 → 창 기준 x=16 (디자인 8절) -->
  <Style x:Key="Utility.PageHeader" TargetType="DockPanel"><Setter Property="Margin" Value="8,12,0,12"/></Style>
  <Style x:Key="Shell.NavSeparator" TargetType="Border">
    <Setter Property="Width" Value="24"/><Setter Property="Height" Value="1"/>
    <Setter Property="Margin" Value="0,8"/><Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/>
  </Style>
  <Style x:Key="T.NavIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Nav.Dot" TargetType="Ellipse">
    <Setter Property="Width" Value="6"/><Setter Property="Height" Value="6"/>
    <Setter Property="Fill" Value="{DynamicResource B.Status.Warning.Icon}"/>
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Right"/>
    <Setter Property="Visibility" Value="Collapsed"/>
  </Style>
  <DataTemplate x:Key="Shell.NavItem">
      <Grid Width="16" Height="16" VerticalAlignment="Center" HorizontalAlignment="Center">
        <TextBlock x:Name="Icon" Style="{DynamicResource T.NavIcon}"/>
        <Ellipse x:Name="IconDot" Style="{DynamicResource Nav.Dot}" VerticalAlignment="Top" Margin="0,-7,-7,0"/>
      </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Shell.SidePanel">
    <Grid Panel.ZIndex="1">
      <Border x:Name="Expanded" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Default}" CornerRadius="{DynamicResource F.Radius.Card}">
        <DockPanel>
          <DockPanel x:Name="Header" DockPanel.Dock="Top" Height="{DynamicResource F.Height.Header}" LastChildFill="True" Margin="8,0,8,0">
            <Button x:Name="Collapse" DockPanel.Dock="Left" Style="{DynamicResource Sidebar.Collapse}">
              <TextBlock x:Name="CollapseGlyph" Style="{DynamicResource T.Icon}"/>
            </Button>
            <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" Margin="4,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
          </DockPanel>
          <ContentControl x:Name="Content" Focusable="False"/>
        </DockPanel>
      </Border>
      <Border x:Name="Rail" Width="{DynamicResource F.SidePanel.RailWidth}" Background="{DynamicResource B.Bg.Surface}" CornerRadius="{DynamicResource F.Radius.Card}">
        <StackPanel VerticalAlignment="Top">
          <Grid Height="{DynamicResource F.Height.Header}">
            <Button x:Name="Open" Style="{DynamicResource Btn.Icon}" VerticalAlignment="Center">
              <TextBlock x:Name="OpenGlyph" Style="{DynamicResource T.Icon}"/>
            </Button>
          </Grid>
          <!-- 접혀도 닿아야 하는 핵심 명령(일정 +)을 탭이 넣는 자리. 레일 제목 줄 바로 아래, 아이콘 단추 28 -->
          <StackPanel x:Name="RailItems"/>
        </StackPanel>
      </Border>
    </Grid>
  </DataTemplate>
  <Style x:Key="Btn.Close" TargetType="Button" BasedOn="{StaticResource Btn.Chrome}">

  </Style>

  <Style x:Key="Nav" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
    </Style.Triggers>
  </Style>

  <!-- 나눔 버튼(디자인 7절): 옅은 바탕(Seg.Box) 안에서 고른 칸(Seg)만 흰 면 + 선 1 + 강조 글자 600. 설정 · 메모 모드 줄 · 작업계획서 · 인프라 · 인쇄가 모두 이 둘을 바탕으로 한다 -->
  <Style x:Key="Seg.Box" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="2"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <!-- 고르면 글자가 굵어진다. 굵은 글자 폭을 늘 잡아 두어 옆 칸이 밀리지 않게 한다(글자만 있는 칸) -->
  <DataTemplate x:Key="Seg.Text">
    <Grid><TextBlock Text="{Binding}" HorizontalAlignment="Center"/><TextBlock Text="{Binding}" FontWeight="{DynamicResource F.BodyStrong.Weight}" Visibility="Hidden"/></Grid>
  </DataTemplate>
  <Style x:Key="Seg" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Subtle}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
      </Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Subtle}"/></Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
        <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>

  <Style x:Key="Swatch" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Margin" Value="0,0,8,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border x:Name="Bd" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Strong}" BorderThickness="1" CornerRadius="4" Padding="8,0">
        <DockPanel>
          <Border DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{TemplateBinding Background}" VerticalAlignment="Center"/>
          <ContentPresenter Margin="8,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Bd" Property="BorderThickness" Value="2"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="Input" TargetType="TextBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="10,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="VerticalContentAlignment" Value="Center"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Validation.ErrorTemplate" Value="{x:Null}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4">
        <Grid>
          <ScrollViewer x:Name="PART_ContentHost" Focusable="False" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/>
          <TextBlock x:Name="ErrorIcon" Text="&#xEB90;" FontFamily="{DynamicResource Font.Icon}" FontSize="16" Foreground="{DynamicResource B.Status.Error.Icon}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,10,0" Visibility="Collapsed"/>
        </Grid>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="Validation.HasError" Value="True"><Setter TargetName="ErrorIcon" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger>
      <Trigger Property="Validation.HasError" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="Padding" Value="10,0,32,0"/><Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=(Validation.Errors)[0].ErrorContent}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Opacity" Value="1"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Input.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Margin" Value="10,0,0,0"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="IsHitTestVisible" Value="False"/>
  </Style>
  <Style x:Key="Reader" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
      <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <!-- 실행 출력: 코드 바탕의 읽기 전용 여러 줄. 줄을 바꾸지 않고 가로로 스크롤한다 (스크립트 출력 등) -->
  <Style x:Key="Output" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/>
    <Setter Property="Padding" Value="12"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Auto"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>

  <!-- 고르기 칸(ComboBox): 입력칸과 같은 테두리 · 높이 · 모서리. 펼친 목록은 카드 모양 -->
  <Style x:Key="Combo.Item" TargetType="ComboBoxItem">
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ComboBoxItem">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Combo" TargetType="ComboBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.InputBorder}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Padding" Value="10,0,32,0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Combo.Item}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ComboBox">
          <Grid>
            <ToggleButton Focusable="False" ClickMode="Press"
                          IsChecked="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
              <ToggleButton.Template>
                <ControlTemplate TargetType="ToggleButton">
                  <Border x:Name="Bd" CornerRadius="4" BorderThickness="{Binding BorderThickness, RelativeSource={RelativeSource AncestorType=ComboBox}}"
                          Background="{Binding Background, RelativeSource={RelativeSource AncestorType=ComboBox}}"
                          BorderBrush="{Binding BorderBrush, RelativeSource={RelativeSource AncestorType=ComboBox}}">
                    <TextBlock Text="&#xE70D;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.SubText}"
                               HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
                  </Border>
                </ControlTemplate>
              </ToggleButton.Template>
            </ToggleButton>
            <ContentPresenter IsHitTestVisible="False" Margin="{TemplateBinding Padding}" VerticalAlignment="Center" HorizontalAlignment="Left"
                              Content="{TemplateBinding SelectionBoxItem}" ContentTemplate="{TemplateBinding SelectionBoxItemTemplate}"/>
            <Popup x:Name="PART_Popup" Placement="Bottom" AllowsTransparency="True" Focusable="False" PopupAnimation="None"
                   IsOpen="{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}">
              <Border Background="{DynamicResource B.Card}" BorderBrush="{DynamicResource B.Border}" BorderThickness="1" CornerRadius="8"
                      Padding="0,4" Margin="0,4,0,0" MaxHeight="{TemplateBinding MaxDropDownHeight}"
                      MinWidth="{Binding ActualWidth, RelativeSource={RelativeSource TemplatedParent}}">
                <ScrollViewer><ItemsPresenter/></ScrollViewer>
              </Border>
            </Popup>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocusWithin" Value="True">
              <Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/>
            </Trigger>
            <Trigger Property="IsEnabled" Value="False">
              <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Opacity" Value="1"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>

  <!-- 끝을 알 수 없는 진행 표시: 얇은 막대 -->
  <Style x:Key="Busy" TargetType="ProgressBar">
    <Setter Property="Height" Value="4"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="IsIndeterminate" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ProgressBar"><Grid Background="{TemplateBinding Background}"><Border x:Name="PART_Track"/><Border x:Name="PART_Indicator" Width="32" HorizontalAlignment="Left" Background="{TemplateBinding Foreground}" CornerRadius="2"/></Grid></ControlTemplate></Setter.Value></Setter>
  </Style>

  <Style x:Key="Row" TargetType="ListBoxItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/></Border>
        <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsMouseOver" Value="True"/><Condition Property="IsMouseCaptured" Value="True"/></MultiTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></MultiTrigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="List" TargetType="ListBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Row}"/>
    <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="ScrollViewer.CanContentScroll" Value="True"/>
    <Setter Property="VirtualizingPanel.IsVirtualizing" Value="True"/>
    <Setter Property="VirtualizingPanel.VirtualizationMode" Value="Recycling"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
  </Style>
  <!-- 메모 탭 폭: 글자에 맞추되 최소 · 최대 폭 안. 줄에 다 안 들어가면 메모 화면이 넓은 탭부터 MaxWidth를 최소 폭까지 낮춘다 -->
  <sys:Double x:Key="F.MemoTab.MinWidth">120</sys:Double>
  <sys:Double x:Key="F.MemoTab.MaxWidth">240</sys:Double>
  <!-- 메모 탭 하나. 선택 표시는 바탕 + 아래 가운데 막대(3 × 16). 막대 색은 BorderBrush로 받는다
       Memo.Tab: 선택 안 됨 · Memo.Tab.Current: 포커스가 있는 칸의 지금 탭 · Memo.Tab.Selected: 다른 칸의 지금 탭(덜 강조) -->
  <!-- 카드 안 머리줄 56: 문서 · 활성 작업. 일정 · 근태는 전용 스타일에 같은 값을 쓴다 -->
  <Style x:Key="Card.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Body" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,0"/></Style>
  <Style x:Key="Card.Foot" TargetType="DockPanel"><Setter Property="Margin" Value="16,8,16,12"/></Style>

  <!-- 트리 (문서 탭 폴더 등): 펼침 화살표 + 목록 행과 같은 둥근 바탕 -->
  <Style x:Key="TreeExpander" TargetType="ToggleButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Width" Value="20"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ToggleButton">
          <Border Background="Transparent">
            <TextBlock x:Name="Glyph" Text="&#xE76C;" FontFamily="{DynamicResource Font.Icon}" FontSize="10"
                       Foreground="{DynamicResource B.SubText}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsChecked" Value="True"><Setter TargetName="Glyph" Property="Text" Value="&#xE70D;"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="TreeItem" TargetType="TreeViewItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="TreeViewItem">
          <StackPanel>
            <Grid>
              <Border x:Name="Bd" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"
                      MinHeight="{DynamicResource F.Height.Compact}" BorderBrush="Transparent" BorderThickness="1">
                <DockPanel>
                  <ToggleButton x:Name="Expander" DockPanel.Dock="Left" Style="{StaticResource TreeExpander}" ClickMode="Press"
                                IsChecked="{Binding IsExpanded, RelativeSource={RelativeSource TemplatedParent}}"/>
                  <ContentPresenter ContentSource="Header" VerticalAlignment="Center" Margin="4,0,0,0" RecognizesAccessKey="False"/>
                </DockPanel>
              </Border>
              <Border x:Name="SelectedBar" Width="3" Height="16" CornerRadius="1.5" Background="{DynamicResource B.Accent}" HorizontalAlignment="Left" VerticalAlignment="Center" Visibility="Collapsed" IsHitTestVisible="False"/>
            </Grid>
            <ItemsPresenter x:Name="ItemsHost" Margin="16,0,0,0" Visibility="Collapsed"/>
          </StackPanel>
          <ControlTemplate.Triggers>
            <Trigger Property="IsExpanded" Value="True"><Setter TargetName="ItemsHost" Property="Visibility" Value="Visible"/></Trigger>
            <Trigger Property="HasItems" Value="False"><Setter TargetName="Expander" Property="Visibility" Value="Hidden"/></Trigger>
            <Trigger SourceName="Bd" Property="IsMouseOver" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Hover}"/>
            </Trigger>
            <Trigger Property="IsSelected" Value="True">
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.AccentSoft}"/>
              <Setter TargetName="SelectedBar" Property="Visibility" Value="Visible"/>
            </Trigger>
            <MultiTrigger>
              <MultiTrigger.Conditions>
                <Condition Property="IsSelected" Value="True"/>
                <Condition Property="IsKeyboardFocusWithin" Value="True"/>
              </MultiTrigger.Conditions>
              <Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
            </MultiTrigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Tree" TargetType="TreeView">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource TreeItem}"/>
    <Setter Property="ScrollViewer.HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>

  <!-- 체크 상자: 표의 선택 상자(Task.Check)와 같은 16 상자 + 오른쪽 글자. 글자를 눌러도 바뀐다 -->
  <Style x:Key="Check" TargetType="CheckBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="VerticalContentAlignment" Value="Center"/>
    <Setter Property="Margin" Value="0,4"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Checklist}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <DockPanel>
          <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
            <Grid><TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/><Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/></Grid>
          </Border>
          <ContentPresenter Margin="10,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter TargetName="Mark" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </Trigger></Style.Triggers>
  </Style>

  <!-- 스크롤 막대: 화살표 없이 둥근 손잡이만. 막대 폭은 늘 12(누르고 잡는 자리)이고, 손잡이는 평소 4, 막대에 올리거나 끄는 동안 8로 그린다.
       오른쪽(가로 막대는 아래쪽) 끝에서 2 띄운 자리에 붙어 안쪽으로만 굵어진다. 키 없는 스타일이라 창 안의 모든 스크롤에 쓰인다 -->
  <Style x:Key="Scroll.Thumb" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Border Background="Transparent">
            <Border x:Name="Bd" Width="4" HorizontalAlignment="Right" Margin="0,0,2,0" Background="{DynamicResource B.Border.Control}" CornerRadius="{DynamicResource F.Radius.Small}"/>
          </Border>
          <ControlTemplate.Triggers>
            <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Value="True">
              <Setter TargetName="Bd" Property="Width" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Tertiary}"/>
            </DataTrigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Bd" Property="Width" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Secondary}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Scroll.ThumbWide" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Border Background="Transparent">
            <Border x:Name="Bd" Height="4" VerticalAlignment="Bottom" Margin="0,0,0,2" Background="{DynamicResource B.Border.Control}" CornerRadius="{DynamicResource F.Radius.Small}"/>
          </Border>
          <ControlTemplate.Triggers>
            <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ScrollBar}}" Value="True">
              <Setter TargetName="Bd" Property="Height" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Tertiary}"/>
            </DataTrigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Bd" Property="Height" Value="8"/><Setter TargetName="Bd" Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
              <Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Text.Secondary}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Scroll.Page" TargetType="RepeatButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RepeatButton"><Border Background="Transparent"/></ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style TargetType="ScrollBar">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Width" Value="12"/>
    <Setter Property="MinWidth" Value="12"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ScrollBar">
          <Border Background="{TemplateBinding Background}">
            <Track x:Name="PART_Track" IsDirectionReversed="True" Margin="0,2">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageUpCommand"/></Track.DecreaseRepeatButton>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageDownCommand"/></Track.IncreaseRepeatButton>
              <Track.Thumb><Thumb Style="{StaticResource Scroll.Thumb}"/></Track.Thumb>
            </Track>
          </Border>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
    <Style.Triggers>
      <Trigger Property="Orientation" Value="Horizontal">
        <Setter Property="Width" Value="Auto"/>
        <Setter Property="MinWidth" Value="0"/>
        <Setter Property="Height" Value="12"/>
        <Setter Property="MinHeight" Value="12"/>
        <Setter Property="Template">
          <Setter.Value>
            <ControlTemplate TargetType="ScrollBar">
              <Border Background="{TemplateBinding Background}">
                <Track x:Name="PART_Track" Margin="2,0">
                  <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageLeftCommand"/></Track.DecreaseRepeatButton>
                  <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Scroll.Page}" Command="ScrollBar.PageRightCommand"/></Track.IncreaseRepeatButton>
                  <Track.Thumb><Thumb Style="{StaticResource Scroll.ThumbWide}"/></Track.Thumb>
                </Track>
              </Border>
            </ControlTemplate>
          </Setter.Value>
        </Setter>
      </Trigger>
    </Style.Triggers>
  </Style>
  <!-- 기본 모양과 같고, 가로 · 세로 막대가 만나는 모서리만 회색 칸 대신 비워 둔다 -->
  <Style TargetType="ScrollViewer">
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="ScrollViewer">
          <Grid Background="{TemplateBinding Background}">
            <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
            <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
            <ScrollContentPresenter x:Name="PART_ScrollContentPresenter" Margin="{TemplateBinding Padding}"
                                    CanContentScroll="{TemplateBinding CanContentScroll}" CanHorizontallyScroll="False" CanVerticallyScroll="False"
                                    Content="{TemplateBinding Content}" ContentTemplate="{TemplateBinding ContentTemplate}"/>
            <ScrollBar x:Name="PART_VerticalScrollBar" Grid.Column="1" AutomationProperties.AutomationId="VerticalScrollBar" Cursor="Arrow"
                       Minimum="0" Maximum="{TemplateBinding ScrollableHeight}" ViewportSize="{TemplateBinding ViewportHeight}"
                       Value="{Binding VerticalOffset, Mode=OneWay, RelativeSource={RelativeSource TemplatedParent}}"
                       Visibility="{TemplateBinding ComputedVerticalScrollBarVisibility}"/>
            <ScrollBar x:Name="PART_HorizontalScrollBar" Grid.Row="1" Orientation="Horizontal" AutomationProperties.AutomationId="HorizontalScrollBar" Cursor="Arrow"
                       Minimum="0" Maximum="{TemplateBinding ScrollableWidth}" ViewportSize="{TemplateBinding ViewportWidth}"
                       Value="{Binding HorizontalOffset, Mode=OneWay, RelativeSource={RelativeSource TemplatedParent}}"
                       Visibility="{TemplateBinding ComputedHorizontalScrollBarVisibility}"/>
          </Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <!-- 설정 · 도움말 하위 탭 하나의 스크롤 면. 탭을 누르면 WPF가 내용의 첫 포커스 자리로 포커스를 옮기는데,
       이 면이 그 자리가 되어 맨 위(스크롤 0)에서 시작한다. 중간의 단추가 포커스를 받아 스크롤이 내려가지 않게(11-22 실사용 보고 12) -->
  <Style x:Key="Page.TabScroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}">
    <Setter Property="Focusable" Value="True"/>
    <Setter Property="IsTabStop" Value="True"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>

  <!-- 값 고르기 막대(Slider, 가로): 높이 4 막대 + 지름 20 손잡이. 고른 쪽은 강조색 -->
  <Style x:Key="Range.Fill" TargetType="RepeatButton">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RepeatButton">
          <Grid Background="Transparent"><Border Height="4" CornerRadius="2" Background="{TemplateBinding Background}" VerticalAlignment="Center"/></Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Range.Thumb" TargetType="Thumb">
    <Setter Property="Focusable" Value="False"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.InputBorder}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Thumb">
          <Grid Width="20" Height="20">
            <Ellipse x:Name="Ring" Fill="{DynamicResource B.Card}" Stroke="{TemplateBinding BorderBrush}" StrokeThickness="1"/>
            <Ellipse x:Name="Dot" Width="12" Height="12" Fill="{DynamicResource B.Accent}"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Dot" Property="Width" Value="14"/><Setter TargetName="Dot" Property="Height" Value="14"/></Trigger>
            <Trigger Property="IsDragging" Value="True"><Setter TargetName="Dot" Property="Width" Value="10"/><Setter TargetName="Dot" Property="Height" Value="10"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <Style x:Key="Range" TargetType="Slider">
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="Slider">
          <Grid Background="Transparent">
            <Track x:Name="PART_Track">
              <Track.DecreaseRepeatButton><RepeatButton Style="{StaticResource Range.Fill}" Background="{DynamicResource B.Accent}" Command="Slider.DecreaseLarge"/></Track.DecreaseRepeatButton>
              <Track.IncreaseRepeatButton><RepeatButton Style="{StaticResource Range.Fill}" Background="{DynamicResource B.InputBorder}" Command="Slider.IncreaseLarge"/></Track.IncreaseRepeatButton>
              <Track.Thumb><Thumb x:Name="Thumb" Style="{StaticResource Range.Thumb}"/></Track.Thumb>
            </Track>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Thumb" Property="BorderBrush" Value="{DynamicResource B.Text}"/></Trigger>
            <Trigger Property="IsEnabled" Value="False"><Setter Property="Opacity" Value="1"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>

  <!-- 옛 Overlay.Shadow 이름은 호환용이다. 2판은 효과 없이 면·선만 둔다. -->
  <Style x:Key="Overlay.Shadow" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
  </Style>

  <!-- 메모 실시간 편집: 고치는 블록 자리에 들어가는 원문 입력칸(섬). 그린 글과 같은 글꼴 · 줄 높이 -->
  <Style x:Key="Memo.Island" TargetType="TextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="CaretBrush" Value="{DynamicResource B.Text}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="TextBlock.LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="True"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
  </Style>
  <!-- [[ 자동 완성 팝업: 떠 있는 패널(모서리 8 · 테두리). 항목은 포커스를 받지 않는다(입력칸에 커서를 둔 채 고름) -->
  <Style x:Key="Memo.Suggest" TargetType="Border">
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="4"/>
    <Setter Property="MinWidth" Value="240"/>
    <Setter Property="MaxWidth" Value="400"/>
  </Style>
  <!-- 표 칸: 바탕은 행이 칠한다. 활성 작업 · 근태가 같이 쓴다 -->
  <!-- 칸 포커스는 키보드로 옮겼을 때만 칸 안쪽에 그린다(FocusVisualStyle). 줄을 누르면 줄 선택만 보인다(11-22 실사용 보고 23) -->
  <Style x:Key="Task.Cell" TargetType="DataGridCell">
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridCell"><Border Padding="{TemplateBinding Padding}" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}"><ContentPresenter VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 표 머리: 바탕 없이 작은 글자 + 아래 선. 활성 작업 · 근태가 같이 쓴다 -->
  <Style x:Key="Task.Header" TargetType="DataGridColumnHeader">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Caption.Weight}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
  </Style>
  <Style x:Key="Task.HeaderRight" TargetType="DataGridColumnHeader" BasedOn="{StaticResource Task.Header}"><Setter Property="HorizontalContentAlignment" Value="Right"/></Style>
  <Style x:Key="Task.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="ToolTip" Value="{Binding RelativeSource={RelativeSource Self}, Path=Text}"/>
    <Style.Triggers><Trigger Property="Text" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 메모 읽기 보기의 제목. 편집 보기의 제목 칸(Input.Title)과 글자 · 높이 · 글자 자리가 같아 보기를 바꿔도 본문이 움직이지 않는다:
       안쪽 여백 = 제목 칸 여백 2 + 입력칸 글자 여백 좌우 2 + 아래 선 1. 제목 칸처럼 한 줄이고 넘치면 말줄임 + 툴팁 -->
  <!-- 첫 설정 화면의 행: 라벨↔값 12, 행 사이 12. 설정 창의 행은 Setting.Row(표 묶음) -->
  <Style x:Key="Setup.Row" TargetType="Grid"><Setter Property="Margin" Value="0,6"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Setting.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Setting.Time" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Width" Value="88"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Setting.Combo" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="160"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Setting.ComboWide" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="248"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Row.TwoLine" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/>
  </Style>
  <!-- 업무 「최근 실행」: 두 줄 행(배지 + 시각 줄) 48. 행 안쪽 12 + 목록 테두리 안쪽 1만큼 좌우로 내밀어 글자가 「최근 실행」 제목과 같은 x에서
       시작한다. 위 12는 제목과의 사이(설명 패널의 사이 12와 같음). 이 여백을 쓰려면 패널에 Add-WtChild 없이 넣는다(Add-WtChild는 여백을 직접 정함) -->
  <Style x:Key="Workflows.RunList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Margin" Value="-13,12,-13,0"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Row.TwoLine}"/>
  </Style>
  <Style x:Key="T.CaptionMuted" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
  </Style>
  <Style x:Key="Checklist.Row" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0"/>
    <Style.Triggers><Trigger Property="IsChecked" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 반복 재활용 체크리스트 공통 부품(디자인 3판 2~5·7절 토큰, 탭 이름 없음) -->
  <Style x:Key="Checklist.Section" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Checklist.Block" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="8"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.Head" TargetType="DockPanel"><Setter Property="MinHeight" Value="24"/><Setter Property="Margin" Value="0,0,0,6"/></Style>
  <Style x:Key="Checklist.ProgressBadge" TargetType="Border">
    <Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="Margin" Value="6,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
  </Style>
  <Style x:Key="Checklist.ProgressBadgeDone" TargetType="Border" BasedOn="{StaticResource Checklist.ProgressBadge}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/>
  </Style>
  <Style x:Key="Checklist.ProgressText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Checklist.ProgressTextDone" TargetType="TextBlock" BasedOn="{StaticResource Checklist.ProgressText}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/>
  </Style>
  <Style x:Key="Checklist.ActionLink" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="MinHeight" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="4,0"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.ActionLinkMuted" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Checklist.SourceBox" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="6,4,2,2"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.SourceIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.SourceText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
  </Style>
  <Style x:Key="Checklist.SourceCaption" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Checklist.BarTrack" TargetType="Border">
    <Setter Property="Height" Value="4"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/>
    <Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Checklist.BarFill" TargetType="Border">
    <Setter Property="Height" Value="4"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Checklist.BarFillDone" TargetType="Border" BasedOn="{StaticResource Checklist.BarFill}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Icon}"/>
  </Style>
  <Style x:Key="Checklist.ItemRow" TargetType="CheckBox" BasedOn="{StaticResource Checklist.Row}">
    <Setter Property="MinHeight" Value="28"/><Setter Property="Height" Value="Auto"/><Setter Property="Padding" Value="0,4"/><Setter Property="VerticalContentAlignment" Value="Top"/>
  </Style>
  <Style x:Key="Checklist.ItemText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Checklist.RowBadge" TargetType="Border">
    <Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
  </Style>
  <Style x:Key="Checklist.RowBadgeDone" TargetType="Border" BasedOn="{StaticResource Checklist.RowBadge}">
    <Setter Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/>
  </Style>
  <Style x:Key="Checklist.RowBadgeText" TargetType="TextBlock" BasedOn="{StaticResource Checklist.ProgressText}"/>
  <Style x:Key="Checklist.RowBadgeTextDone" TargetType="TextBlock" BasedOn="{StaticResource Checklist.RowBadgeText}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/>
  </Style>
  <Style x:Key="Chip" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Chip}"/>
    <Setter Property="Padding" Value="8,0"/>
  </Style>
  <Style x:Key="Chip.Filter" TargetType="Border">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.FilterChip}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsMouseOver" Value="True"/><Condition Property="IsMouseCaptureWithin" Value="True"/></MultiTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></MultiTrigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Chip.Remove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="20"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Content" Value="&#xE711;"/>
  </Style>
  <!-- 홈 2판 7·8절 전용 부품. 기능 모듈은 이 모양과 치수만 쓴다. -->
  <Style x:Key="Home.Head" TargetType="StackPanel"><Setter Property="Margin" Value="8,20,8,16"/></Style>
  <Style x:Key="Home.Card" TargetType="Border" BasedOn="{StaticResource Card}"/>
  <Style x:Key="Home.NextPill" TargetType="Border"><Setter Property="Height" Value="22"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Home.NextPillText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Home.Tile" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="48"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Home.CalendarDay" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Width" Value="40"/><Setter Property="Height" Value="32"/><Setter Property="MinHeight" Value="32"/>
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="1"/></Trigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Home.DayCell">
    <Button Style="{DynamicResource Home.CalendarDay}">
      <Border Width="22" Height="22" CornerRadius="11">
        <TextBlock Style="{DynamicResource T.Sub}" TextAlignment="Center" VerticalAlignment="Center"/>
      </Border>
    </Button>
  </DataTemplate>
  <Style x:Key="Home.PinMenuItem" TargetType="MenuItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <!-- 왼쪽 아이콘 자리(디자인 7절 「메뉴」): Icon이 있을 때만 16 + 간격 12를 잡는다. 없으면 접혀서 글자가 왼쪽 12에서 시작한다(아이콘 없는 메뉴 모양 그대로) -->
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}" CornerRadius="4">
        <DockPanel LastChildFill="True"><ContentPresenter x:Name="IconSlot" DockPanel.Dock="Left" ContentSource="Icon" Margin="0,0,12,0" VerticalAlignment="Center"/>
          <TextBlock DockPanel.Dock="Right" Text="{TemplateBinding InputGestureText}" Margin="12,0,0,0" VerticalAlignment="Center" Style="{StaticResource T.Sub}"/>
          <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="True"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="Icon" Value="{x:Null}"><Setter TargetName="IconSlot" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 위험 항목(New-WtMenuItem -Danger): 글자는 위험 단추(Btn.Danger)와 같은 빨강. 올림 · 비활성은 보통 항목 그대로 -->
  <Style x:Key="Menu.Item.Danger" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <!-- 메뉴 항목 왼쪽 아이콘(New-WtMenuIcon). 항목이 꺼지면 아이콘도 비활성 색 -->
  <Style x:Key="Menu.Icon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Menu.Icon.Danger" TargetType="TextBlock" BasedOn="{StaticResource Menu.Icon}">
    <Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/>
  </Style>
  <!-- 공통 메뉴의 하위 메뉴. 보통 항목의 글꼴·상태·높이를 이어 쓰고 WPF 메뉴 키보드 동작을 유지한다. -->
  <Style x:Key="Home.PinSubmenuItem" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="MenuItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}" CornerRadius="4">
          <DockPanel><ContentPresenter x:Name="IconSlot" DockPanel.Dock="Left" ContentSource="Icon" Margin="0,0,12,0" VerticalAlignment="Center"/>
            <TextBlock x:Name="SubmenuChevron" DockPanel.Dock="Right" Text="&#xE76C;" Margin="12,0,0,0" Style="{StaticResource T.Icon}"/>
            <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="True"/>
          </DockPanel>
        </Border>
        <Popup x:Name="PART_Popup" Placement="Right" AllowsTransparency="True" Focusable="False" PopupAnimation="None"
               IsOpen="{Binding IsSubmenuOpen, RelativeSource={RelativeSource TemplatedParent}}">
          <Border Background="{DynamicResource B.Bg.Raised}" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" Padding="4" CornerRadius="8">
            <ScrollViewer MaxHeight="512" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"><ItemsPresenter KeyboardNavigation.DirectionalNavigation="Cycle"/></ScrollViewer>
          </Border>
        </Popup>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="Icon" Value="{x:Null}"><Setter TargetName="IconSlot" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 항목 모양은 ItemContainerStyle 대신 이 메뉴 안의 기본 모양으로 준다. ItemContainerStyle은 구분선(Separator)에도 씌우려다
       「MenuItem 모양을 Separator에 쓸 수 없음」 오류로 메뉴가 안 열린다(2026-11-07 관련 메모 줄 우클릭에서 찾음) -->
  <Style x:Key="Home.PinMenu" TargetType="ContextMenu">
    <Style.Resources>
      <Style TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}"/>
      <!-- 메뉴 안의 구분선은 WPF가 MenuItem.SeparatorStyleKey 이름으로 모양을 찾는다(기본 모양은 테마 색이 아님) -->
      <Style x:Key="{x:Static MenuItem.SeparatorStyleKey}" TargetType="Separator">
        <Setter Property="Margin" Value="8,4"/><Setter Property="Focusable" Value="False"/>
        <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Separator"><Border Height="1" Background="{DynamicResource B.Border.Muted}"/></ControlTemplate></Setter.Value></Setter>
      </Style>
    </Style.Resources>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="4"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ContextMenu">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}" CornerRadius="8"><ItemsPresenter/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Home.TimelineEvent" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="10"/><Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/>
    <Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="2"/>
        <Border x:Name="Ink" Background="{DynamicResource B.Overlay.Ink}" Opacity="0" CornerRadius="2"/>
        <ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="Center"/>
      </Grid><ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Ink" Property="Opacity" Value="0.04"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Ink" Property="Opacity" Value="0.07"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 메모 고르기 창(New-WtModal 위): 목록 240, 두 줄 48, 이미 붙은 메모는 흐린 제목 + 「붙어 있음」으로 고를 수 없음 -->
  <DataTemplate x:Key="Memo.PickItem">
    <StackPanel>
      <DockPanel>
        <TextBlock DockPanel.Dock="Right" Text="붙어 있음" Visibility="{Binding LinkedShown}" Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center"/>
        <TextBlock x:Name="PickTitle" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </DockPanel>
      <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
    </StackPanel>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Linked}" Value="True"><Setter TargetName="PickTitle" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.PickRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row.TwoLine}">
    <Setter Property="IsEnabled" Value="{Binding Selectable}"/>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Cursor" Value="Arrow"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Memo.PickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.PickItem}"/>
    <Setter Property="ItemContainerStyle" Value="{StaticResource Memo.PickRow}"/>
    <Setter Property="Height" Value="240"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
  </Style>
  <!-- 여럿 중 하나 고르기 창(Read-WtListChoice, New-WtModal 위): 메모 고르기와 같은 두 줄 목록. 줄 수만큼만 높고 240을 넘으면 안에서 스크롤 -->
  <Style x:Key="Pick.List" TargetType="ListBox" BasedOn="{StaticResource Memo.PickList}"><Setter Property="Height" Value="NaN"/><Setter Property="MaxHeight" Value="240"/></Style>
  <!-- 편집 모달 창(New-WtEditModal, 디자인 7절 「편집 모달 창」): 제목 줄 32 + 흰 카드(좌우 8) + 아래 줄 48(왼쪽 16 상태 글 · 오른쪽 8 단추) -->
  <Style x:Key="EditModal.Body" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="8,0,8,0"/></Style>
  <Style x:Key="EditModal.Bar" TargetType="DockPanel"><Setter Property="Height" Value="48"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
  <Style x:Key="EditModal.Status" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="0,0,12,0"/>
  </Style>
  <Style x:Key="EditModal.Status.Error" TargetType="TextBlock" BasedOn="{StaticResource EditModal.Status}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <!-- 대화상자(New-WtModal, 디자인 7절): 앱 창과 같은 32 제목 줄(표식 · 제목 · 닫기) + 흰 본문 + 바깥 선 1. 틀은 창의 템플릿에 두어 창의 Content는 본문 그대로다 -->
  <Style x:Key="Modal.Window" TargetType="Window">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="UseLayoutRounding" Value="True"/><Setter Property="SnapsToDevicePixels" Value="True"/><Setter Property="TextOptions.TextFormattingMode" Value="Ideal"/>
    <Setter Property="WindowChrome.WindowChrome"><Setter.Value><WindowChrome CaptionHeight="32" ResizeBorderThickness="0" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Window">
      <AdornerDecorator><Grid Background="{TemplateBinding Background}">
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
        <DockPanel Height="{DynamicResource F.Chrome.Height}" Background="{DynamicResource B.Bg.Canvas}">
          <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" IsTabStop="False" ToolTip="닫기 (Esc)" AutomationProperties.Name="창 닫기">
            <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <StackPanel Orientation="Horizontal">
            <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
            <TextBlock x:Name="TitleText" Text="{TemplateBinding Title}" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap"/>
          </StackPanel>
        </DockPanel>
        <ContentPresenter Grid.Row="1"/>
        <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
      </Grid></AdornerDecorator>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Notice.Frame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/></Style>
  <!-- 맨 위 강조 띠 3: 흰 창 위에 떠도 알람 창의 윤곽이 보이게 한다. 바깥 선까지 덮어 창 폭을 다 쓴다 -->
  <Style x:Key="Notice.Band" TargetType="Border"><Setter Property="Height" Value="3"/><Setter Property="Margin" Value="-1,-1,-1,0"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Notice.Head" TargetType="DockPanel"><Setter Property="Height" Value="32"/><Setter Property="Margin" Value="15,0,7,0"/></Style>
  <Style x:Key="Notice.HeadIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/></Style>
  <Style x:Key="Notice.HeadText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Notice.HeadButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Notice.Body" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Margin" Value="7,0,7,0"/><Setter Property="Padding" Value="8,4"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Notice.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Notice.Detail" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Notice.Buttons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,12,15,15"/></Style>
  <Style x:Key="Notice.Button" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 빠른 적기 창(New-WtCaptureWindow, 디자인 7절 「빠른 적기 창」): 창 바탕 위 흰 카드(좌우 · 아래 8, 모서리 8) 하나.
       카드 안은 부르는 탭이 채운다: 탭 줄(메모 탭 줄 모양 Memo.TabBar · Memo.Tab) + 글 칸. 본문 글은 메모 본문 단계(F.Memo.Body), 글 안쪽 위 12 · 좌우 16.
       탭 줄 오른쪽: 새 탭 단추(탭과 사이 4) … 상태 글(최소 폭 56, 오른쪽 맞춤) · 사이 4 · 아이콘 단추 28 -->
  <!-- 빈 본문의 예시 글자: 본문 글자 자리(안쪽 16 + 편집 칸 글자 여백 2, 위 12)에 겹친다 -->
  <!-- 설정 → 휴무일: 해 이동 줄과 간단한 표(폭 720, 머리 32 · 행 32, 셀 좌우 12, 행 사이 선 B.Border.Muted). 행은 우클릭 · Delete · F2 -->
  <Style x:Key="T.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Table.Simple" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,8,16"/></Style>
  <Style x:Key="Table.Head" TargetType="Border"><Setter Property="Height" Value="32"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Table.HeadText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Table.Row" TargetType="Border"><Setter Property="MinHeight" Value="32"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Focusable" Value="True"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Table.Cell" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Table.CellSub" TargetType="TextBlock" BasedOn="{StaticResource Table.Cell}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 여러 줄일 수 있는 글은 첫 줄만 보인다 -->
  <Style x:Key="Table.Note" TargetType="TextBlock" BasedOn="{StaticResource Table.CellSub}"><Setter Property="MaxHeight" Value="{DynamicResource F.Caption.LineHeight}"/></Style>
  <!-- 여러 이름을 줄여 쓴 칸(박민수 외 1): 말풍선은 글이 잘렸거나 줄인 이름이 있을 때 연다 -->
  <Style x:Key="Table.Names" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Table.Empty" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,12,0,0"/></Style>
  <Style x:Key="Schedule.ViewTab" TargetType="RadioButton">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinWidth" Value="28"/><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="4,0,0,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <Border x:Name="Line" Height="2" Margin="8,0" VerticalAlignment="Bottom" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="Line" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.ViewTabText" TargetType="RadioButton" BasedOn="{StaticResource Schedule.ViewTab}"><Setter Property="Padding" Value="12,0"/><Setter Property="Margin" Value="0"/></Style>
  <!-- 상세 · 도면 화면의 틀(디자인 README 8절 「인프라 모듈」): 고정 머리 72 + 본문 카드 한 장. 도면은 머리 위에 탭 줄 40이 붙는다 -->
  <Style x:Key="Page.Head" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="20,12,16,12"/><Setter Property="MinHeight" Value="72"/></Style>
  <Style x:Key="Page.HeadJoined" TargetType="Border" BasedOn="{StaticResource Page.Head}"><Setter Property="CornerRadius" Value="0,0,8,8"/></Style>
  <Style x:Key="Page.TabStrip" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="8,0,16,0"/><Setter Property="MinHeight" Value="40"/><Setter Property="CornerRadius" Value="8,8,0,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Page.Tab" TargetType="RadioButton" BasedOn="{StaticResource Schedule.ViewTabText}"/>
  <Style x:Key="Page.Sheet" TargetType="Border" BasedOn="{StaticResource Card}"><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <!-- 본문 안쪽: 오른쪽 12는 스크롤 막대 자리다. 막대가 보이면 그만큼 줄여 글 폭이 바뀌지 않는다 -->
  <Style x:Key="Page.Body" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,12,0"/>
    <Style.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, RelativeSource={RelativeSource AncestorType=ScrollViewer}}" Value="Visible"><Setter Property="Margin" Value="8,0,0,0"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Page.Section" TargetType="Border"><Setter Property="Padding" Value="0,12,0,16"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Page.SectionFirst" TargetType="Border" BasedOn="{StaticResource Page.Section}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Page.SectionHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 경로 줄: 넓은 쪽부터 센터 › 랙 › 위치. 누르면 그 화면으로 간다 -->
  <Style x:Key="Crumb" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="16"/><Setter Property="Padding" Value="4,0"/><Setter Property="Margin" Value="-4,0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Crumb.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Crumb.Sep" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="8"/><Setter Property="Margin" Value="8,0"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <!-- 요약 줄: 상세 화면 맨 위 3~4칸. 첫 칸만 왼쪽 선이 없다 -->
  <Style x:Key="Fact.Cell" TargetType="Border"><Setter Property="Padding" Value="16,0,12,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Fact.CellFirst" TargetType="Border" BasedOn="{StaticResource Fact.Cell}"><Setter Property="Padding" Value="12,0"/><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Fact.Value" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <!-- 한도 대비 막대: 숫자와 늘 같이 쓴다 -->
  <Style x:Key="Meter" TargetType="ProgressBar"><Setter Property="Height" Value="4"/><Setter Property="Minimum" Value="0"/><Setter Property="Maximum" Value="100"/><Setter Property="Focusable" Value="False"/><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ProgressBar"><Grid><Border x:Name="PART_Track" Background="{TemplateBinding Background}" CornerRadius="2"/><Border x:Name="PART_Indicator" HorizontalAlignment="Left" Background="{TemplateBinding Foreground}" CornerRadius="2"/></Grid></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 표 안의 묶음 머리(접지 않음)와 링크. 링크는 글자가 칸 글자와 같은 x에서 시작하고 넘치면 말줄임이다 -->
  <Style x:Key="Table.GroupHead" TargetType="Border"><Setter Property="MinHeight" Value="32"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Table.Link" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="4,0"/><Setter Property="Margin" Value="-4,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 찾아 고르는 칸의 단추: 고르기 칸(Combo)과 같은 테두리 · 여백 · 화살표 -->
  <Style x:Key="Combo.Button" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="10,0,32,0"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid>
        <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"/>
        <ContentPresenter Margin="{TemplateBinding Padding}" HorizontalAlignment="Left" VerticalAlignment="Center" RecognizesAccessKey="False"/>
        <TextBlock Text="&#xE70D;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Right" VerticalAlignment="Center" Margin="0,0,12,0"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>

  <!-- 오른쪽 카드: 확인 · 단계를 오가는 나눔 버튼(높이 28), 확인 묶음, 목차. 칸 안이 글자 + 개수라 글자 틀(Seg.Text)은 쓰지 않는다 -->
  <Style x:Key="Page.Switch" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/></Style>
  <Style x:Key="Page.SwitchItem" TargetType="RadioButton" BasedOn="{StaticResource Seg}"><Setter Property="MinHeight" Value="24"/></Style>
  <PopupAnimation x:Key="{x:Static SystemParameters.MenuPopupAnimationKey}">None</PopupAnimation>
  <PopupAnimation x:Key="{x:Static SystemParameters.ToolTipPopupAnimationKey}">None</PopupAnimation>
  <Style x:Key="ToolTip" TargetType="ToolTip">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="8,6"/>
    <Setter Property="MaxWidth" Value="{DynamicResource F.ToolTip.MaxWidth}"/>
    <Setter Property="HasDropShadow" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToolTip">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="4" Padding="{TemplateBinding Padding}">
        <ContentPresenter TextBlock.LineHeight="{DynamicResource F.Caption.LineHeight}">
          <ContentPresenter.Resources><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></ContentPresenter.Resources>
        </ContentPresenter>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style TargetType="ToolTip" BasedOn="{StaticResource ToolTip}"/>
</ResourceDictionary>
'@
    Calendar = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 일정 2판: 월 달력·사이드바·편집 폼. 값은 7·8절과 U4/U13. -->
  <!-- 근태 표·폼: 디자인 2판 U14. 탭은 값 대신 이 쓰임새 스타일을 쓴다. -->
  <Style x:Key="Attendance.Page" TargetType="Grid"/>
  <Style x:Key="Attendance.Header" TargetType="DockPanel" BasedOn="{StaticResource Card.Head}"/>
  <Style x:Key="Attendance.TableHost" TargetType="Grid"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Attendance.Action" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Attendance.Action.Primary" TargetType="Button" BasedOn="{StaticResource Btn.Primary}"><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Attendance.ClockPlace" TargetType="ComboBox" BasedOn="{StaticResource Combo}"><Setter Property="Width" Value="112"/><Setter Property="Height" Value="32"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/></Style>
  <Style x:Key="Attendance.PlaceInput" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Width" Value="160"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Attendance.PlaceChip" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="MinHeight" Value="28"/>
    <Setter Property="Padding" Value="8,0,2,0"/>
    <Setter Property="Margin" Value="0,2,4,2"/>
  </Style>
  <Style x:Key="Attendance.PlaceChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
  </Style>
  <Style x:Key="Attendance.PlaceChipRemove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="24"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Content" Value="&#xE711;"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Attendance.Month" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0"/></Style>
  <Style x:Key="Attendance.Body" TargetType="DockPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Attendance.Field" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Attendance.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Attendance.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Attendance.SummaryRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="32"/></Style>
  <Style x:Key="Attendance.SummaryChild" TargetType="DockPanel" BasedOn="{StaticResource Attendance.SummaryRow}"><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 이번 달 요약과 아래 대휴(전체 기간) 사이: 위아래 8 + 선 1 -->
  <Style x:Key="Attendance.SummaryDivider" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="0,8"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Attendance.Note" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/></Style>
  <Style x:Key="Attendance.CellText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}"/>
  <Style x:Key="Attendance.Number" TargetType="TextBlock" BasedOn="{StaticResource Attendance.CellText}"><Setter Property="TextAlignment" Value="Right"/></Style>
  <Style x:Key="Attendance.NoteCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="Padding" Value="0,0,12,0"/></Style>
  <Style x:Key="Attendance.NoteHead" TargetType="DataGridColumnHeader" BasedOn="{StaticResource Task.Header}"><Setter Property="Padding" Value="0,0,12,0"/></Style>
  <!-- 종류 칸: 휴가 · 업무외만 작은 배지(높이 20 · 좌우 6 · 모서리 4 · F.Caption). 근무 · 출장 · 기타는 보통 글자. 배지를 왼쪽으로 6 당겨 글 시작이 줄마다 같다 -->
  <Style x:Key="Attendance.KindBadge" TargetType="Border">
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="MinHeight" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
    <Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="-6,0"/><Setter Property="Background" Value="Transparent"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding KindGroup}" Value="leave"><Setter Property="Background" Value="{DynamicResource B.Cal.Leave.Bg}"/></DataTrigger>
      <DataTrigger Binding="{Binding KindGroup}" Value="overtime"><Setter Property="Background" Value="{DynamicResource B.Cal.Overtime.Bg}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.KindText" TargetType="TextBlock" BasedOn="{StaticResource Attendance.CellText}">
    <Style.Triggers>
      <DataTrigger Binding="{Binding KindGroup}" Value="leave"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Cal.Leave.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding KindGroup}" Value="overtime"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Cal.Overtime.Text}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.KindCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="AutomationProperties.Name" Value="{Binding Kind}"/></Style>
  <DataTemplate x:Key="Attendance.KindItem"><Border Style="{StaticResource Attendance.KindBadge}"><TextBlock Text="{Binding Kind}" Style="{StaticResource Attendance.KindText}"/></Border></DataTemplate>
  <Style x:Key="Attendance.Row" TargetType="DataGridRow">
    <Setter Property="AutomationProperties.Name" Value="{Binding Note}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridRow">
      <Border Background="{TemplateBinding Background}"><Grid>
        <DataGridCellsPresenter/>
        <Border x:Name="SelectionMark" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed" IsHitTestVisible="False"/>
      </Grid></Border>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="SelectionMark" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>

    <Setter Property="MinHeight" Value="32"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="ToolTip" Value="{Binding Problem}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Problem}" Value=""><Setter Property="ToolTip" Value="{x:Null}"/></DataTrigger>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Attendance.Table" TargetType="DataGrid">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="BorderThickness" Value="0"/><Setter Property="HorizontalGridLinesBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="GridLinesVisibility" Value="Horizontal"/><Setter Property="HeadersVisibility" Value="Column"/>
    <Setter Property="RowStyle" Value="{StaticResource Attendance.Row}"/><Setter Property="CellStyle" Value="{StaticResource Task.Cell}"/><Setter Property="ColumnHeaderStyle" Value="{StaticResource Task.Header}"/>
    <Setter Property="RowHeight" Value="32"/><Setter Property="ColumnHeaderHeight" Value="32"/>
  </Style>
  <DataTemplate x:Key="Attendance.TableView">
    <DataGrid Style="{DynamicResource Attendance.Table}" AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False" CanUserReorderColumns="False" CanUserResizeRows="False" CanUserSortColumns="False" SelectionMode="Single" SelectionUnit="FullRow" AutomationProperties.Name="근태 기록">
      <DataGrid.Columns>
        <DataGridTextColumn Header="날짜" Binding="{Binding Date}" Width="112" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTemplateColumn Header="종류" Width="88" ClipboardContentBinding="{Binding Kind}" CellTemplate="{StaticResource Attendance.KindItem}" CellStyle="{StaticResource Attendance.KindCell}"/>
        <DataGridTextColumn Header="시작" Binding="{Binding Start}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="끝" Binding="{Binding End}" Width="64" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="장소" Binding="{Binding Place}" Width="104" ElementStyle="{StaticResource Attendance.CellText}"/>
        <DataGridTextColumn Header="이동" Binding="{Binding Travel}" Width="56" HeaderStyle="{StaticResource Task.HeaderRight}" ElementStyle="{StaticResource Attendance.Number}"/>
        <DataGridTextColumn Header="시간" Binding="{Binding Duration}" Width="64" HeaderStyle="{StaticResource Task.HeaderRight}" ElementStyle="{StaticResource Attendance.Number}"/>
        <DataGridTextColumn Header="메모" Binding="{Binding Note}" Width="*" CellStyle="{StaticResource Attendance.NoteCell}" HeaderStyle="{StaticResource Attendance.NoteHead}" ElementStyle="{StaticResource Attendance.CellText}"/>
      </DataGrid.Columns>
    </DataGrid>
  </DataTemplate>
  <Style x:Key="Schedule.Page" TargetType="Grid"/>
  <Style x:Key="Schedule.Header" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Schedule.Body" TargetType="DockPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Schedule.Month" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.MonthMove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Weekday" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Height" Value="28"/><Setter Property="Padding" Value="8,6,0,0"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Schedule.Day" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="88"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,1"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Grid>
      <Border Background="{TemplateBinding Background}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="{TemplateBinding BorderThickness}"/>
      <ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Top"/>
      <Border x:Name="Selection" BorderBrush="{DynamicResource B.Accent}" BorderThickness="1" Visibility="Collapsed" IsHitTestVisible="False"/>
    </Grid><ControlTemplate.Triggers><Trigger Property="Tag" Value="Selected"><Setter TargetName="Selection" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Schedule.DayOff" TargetType="Button" BasedOn="{StaticResource Schedule.Day}"><Setter Property="Background" Value="{DynamicResource B.Cal.DayOff}"/></Style>
  <Style x:Key="Schedule.Today" TargetType="Button" BasedOn="{StaticResource Schedule.Day}"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <Style x:Key="Schedule.DayHead" TargetType="Grid"><Setter Property="Height" Value="30"/></Style>
  <Style x:Key="Schedule.DateCircle" TargetType="Border"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Margin" Value="4,6,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Schedule.Date" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>

  <Style x:Key="Schedule.Holiday" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="34,10,4,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.Chip" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="2"/><Setter Property="Margin" Value="4,0,4,2"/><Setter Property="Padding" Value="4,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/></Style>
  <Style x:Key="Schedule.ChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.More" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="8,0,4,0"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.Side" TargetType="Grid"/>
  <Style x:Key="Schedule.Add" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.SideBody" TargetType="DockPanel" BasedOn="{StaticResource Schedule.Body}"/>
  <Style x:Key="Schedule.Form" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <!-- 편집 폼 단추 줄(삭제 · 저장 · 취소): 칸 스크롤 밖 아래에 고정하고 스크롤 영역과 사이 12. 펼친 칸이 단추 바로 뒤에서 잘려 겹쳐 보이지 않게(디자인 8절 일정) -->
  <Style x:Key="Schedule.FormButtons" TargetType="DockPanel"><Setter Property="Margin" Value="0,12,0,0"/></Style>
  <Style x:Key="Schedule.Field" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Schedule.FieldLabel" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Schedule.RangeDash" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Error" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Schedule.Separator" TargetType="Border"><Setter Property="Height" Value="16"/></Style>
  <!-- 알람 자세히(디자인 8절 일정): 알람 칸 아래 4의 접힌 줄 28 · 바탕 없음 · Surface 조작색 · 모서리 4, 펼치면 아래 8부터 칸 넷 -->
  <Style x:Key="Schedule.AlarmMore" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="0,4,0,0"/>
    <Setter Property="Padding" Value="4,0,8,0"/><Setter Property="HorizontalAlignment" Value="Stretch"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.AlarmMoreIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="10"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/></Style>
  <Style x:Key="Schedule.AlarmMoreText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/></Style>
  <Style x:Key="Schedule.AlarmMoreSummary" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.AlarmMorePanel" TargetType="StackPanel"><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Schedule.EventRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="Auto"/><Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Schedule.EventTime" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="64"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,2,0,0"/></Style>
  <Style x:Key="Schedule.EventTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 일정 2단계 관련 메모(디자인 README 「일정」): 폼 맨 아래 머리 · 줄 32 · 단추 줄, 일정 · 루틴 줄 끝 개수 -->
  <Style x:Key="Schedule.LinkSection" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Schedule.LinkHead" TargetType="TextBlock" BasedOn="{StaticResource Schedule.FieldLabel}"/>
  <!-- 모달을 닫으면 포커스가 누른 줄로 돌아온다. 줄이 폼 폭을 다 써서 바깥 포커스 선은 좌우가 잘리므로 안쪽에 그린다 -->
  <Style x:Key="Schedule.LinkRow" TargetType="Button" BasedOn="{StaticResource Schedule.EventRow}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/></Style>
  <Style x:Key="Schedule.LinkBody" TargetType="DockPanel"><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Schedule.LinkIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Schedule.LinkTitle" TargetType="TextBlock" BasedOn="{StaticResource Schedule.EventTitle}"/>
  <Style x:Key="Schedule.LinkScope" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.LinkButtons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Schedule.LinkChevron" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="10"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 일정 · 루틴 줄 끝 관련 메모 단추(누르면 그 메모를 모달로): 높이 24 · 안쪽 좌우 6 · 모서리 4 · 바탕 없음(Surface 조작색), 아이콘 12 + 간격 4 + 숫자.
       왼쪽 여백 2 + 안쪽 6 = 제목과 아이콘 사이 8 -->
  <Style x:Key="Schedule.LinkCount" TargetType="Button">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="2,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Schedule.LinkCountIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/><Setter Property="Margin" Value="0,0,4,0"/></Style>
  <Style x:Key="Schedule.LinkCountText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{Binding Foreground, RelativeSource={RelativeSource AncestorType=Button}}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 표 · 루틴 보기 줄 안의 같은 단추: 줄의 키(Enter · Space)가 줄 것이라 Tab으로는 서지 않는다 -->
  <Style x:Key="Schedule.TableLink" TargetType="Button" BasedOn="{StaticResource Schedule.LinkCount}"><Setter Property="Focusable" Value="False"/></Style>
  <!-- 루틴 폼 요일 단추(디자인 8절 일정): 7칸 한 줄 · 높이 32 · 사이 4 · 모서리 4. 안 고른 날은 Btn 모양, 고른 날은 B.Accent 채움 + B.OnAccent 굵게 -->
  <Style x:Key="Schedule.DayRow" TargetType="UniformGrid"><Setter Property="Columns" Value="7"/><Setter Property="Rows" Value="1"/><Setter Property="Margin" Value="-2,0"/></Style>
  <Style x:Key="Schedule.DayToggle" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="0"/><Setter Property="Margin" Value="2,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True">
        <Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
        <Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </Trigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsChecked" Value="True"/><Condition Property="IsMouseOver" Value="True"/></MultiTrigger.Conditions>
        <Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent.Hover}"/></MultiTrigger>
      <MultiTrigger><MultiTrigger.Conditions><Condition Property="IsChecked" Value="True"/><Condition Property="IsPressed" Value="True"/></MultiTrigger.Conditions>
        <Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent.Pressed}"/></MultiTrigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Holiday.Bar" TargetType="DockPanel"><Setter Property="Margin" Value="14,10,20,10"/></Style>
  <Style x:Key="Holiday.Year" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0"/></Style>
  <!-- 해 · 달 고르기 (달력 머리줄의 해 · 달 단추 아래 펼침 면): 떠 있는 면 + 위 줄 ‹ 2026년 › + 4 × 3 달 칸 60 × 44 -->
  <Style x:Key="Picker.Panel" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/><Setter Property="Padding" Value="10,8,10,10"/></Style>
  <Style x:Key="Picker.Head" TargetType="DockPanel"><Setter Property="Height" Value="36"/><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Picker.Year" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Picker.Month" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="60"/><Setter Property="Height" Value="44"/><Setter Property="Margin" Value="2"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/></Style>
  <Style x:Key="Picker.Today" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Picker.MonthSelected" TargetType="Button" BasedOn="{StaticResource Picker.Month}"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Hover}"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent.Pressed}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 달력 머리줄: 「2026년 11월 ⌄」 단추(글자 자리는 예전 제목과 같게 왼쪽 -8), ‹ 오늘 › 묶음 -->
  <Style x:Key="Schedule.MonthButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Style>
  <Style x:Key="Schedule.MonthChevron" TargetType="TextBlock"><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="12"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 일정 줄: 체크 상자 + [시각 칸 64 · 제목 (+ 여러 날이면 둘째 줄 기간)]. 한 줄 32 · 두 줄 48 -->
  <Style x:Key="Schedule.EventBody" TargetType="DockPanel"><Setter Property="Margin" Value="0,6,0,6"/></Style>
  <Style x:Key="Schedule.EventSub" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.EventCheck" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="0,2,10,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="Transparent"/></Style>
  <!-- 달력 칸: 끝낸 일정 칩 앞의 체크 표시(CheckMark E73E 10), 여러 날 막대(흰 바탕 + 1 B.Border.Default, 주를 넘는 쪽은 열어 둠) -->
  <Style x:Key="Schedule.ChipMark" TargetType="Run"><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="10"/></Style>
  <Style x:Key="Schedule.BarLanes" TargetType="StackPanel"><Setter Property="Margin" Value="0,30,0,0"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Schedule.BarLane" TargetType="Grid"><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="0,0,0,2"/></Style>
  <Style x:Key="Schedule.Bar" TargetType="Border"><Setter Property="Cursor" Value="Hand"/><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="4,0,4,0"/><Setter Property="Padding" Value="3,0"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="2"/></Style>
  <Style x:Key="Schedule.BarFromPrev" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Padding" Value="4,0,3,0"/><Setter Property="BorderThickness" Value="0,1,1,1"/><Setter Property="CornerRadius" Value="0,2,2,0"/></Style>
  <Style x:Key="Schedule.BarToNext" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="BorderThickness" Value="1,1,0,1"/><Setter Property="CornerRadius" Value="2,0,0,2"/></Style>
  <Style x:Key="Schedule.BarMiddle" TargetType="Border" BasedOn="{StaticResource Schedule.Bar}"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="4,0,0,0"/><Setter Property="BorderThickness" Value="0,1,0,1"/><Setter Property="CornerRadius" Value="0"/></Style>
  <Style x:Key="Schedule.RoutineCount" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 일정 3단계(디자인 README 「일정」): 머리줄 제목 · ‹ 오늘 › · 찾기 · 깔때기 · 보기 전환(메모 탭 모양), 표 · 할 일 줄, 루틴 보기 -->
  <Style x:Key="Schedule.ViewTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Schedule.TableNav" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.TodayButton" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Margin" Value="4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Search" TargetType="Grid"><Setter Property="Width" Value="200"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.Filter" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.ViewTabIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="Width" Value="28"/><Setter Property="TextAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.TableHead" TargetType="Border" BasedOn="{StaticResource Table.Head}"/>
  <Style x:Key="Schedule.TableCheck" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TableRoutineIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="0,0,6,0"/></Style>
  <Style x:Key="Schedule.TableMeta" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Schedule.TableWarn" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 할 일 색(디자인 README 「일정」): 배지 = 높이 20 · 모서리 4 · F.Caption, 연한 상태 바탕 + 상태 글자. 기한 지남 = 오류 · 오늘 = 정보 · 마감 임박 = 경고 -->
  <Style x:Key="Schedule.CountBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Status.Info.Bg}"/></Style>
  <Style x:Key="Schedule.CountBadgeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Info.Text}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Schedule.DueBadge" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Schedule.TagChip" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <Style x:Key="Schedule.TagChipText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Schedule.TableRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}"><Setter Property="Padding" Value="0"/></Style>
  <!-- 표 · 할 일 줄: 체크 40 · 날짜(Schedule.Width.Date, 화면이 120 · 176 중에서 정한다) · 시각 88 · 제목(나머지) · 태그 140 · 기한 96. IsHead면 할 일 묶음 머리(펼침 단추 · 이름 · 개수 배지) -->
  <DataTemplate x:Key="Schedule.TableItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="40"/><ColumnDefinition Width="{DynamicResource Schedule.Width.Date}"/><ColumnDefinition Width="88"/><ColumnDefinition Width="*"/><ColumnDefinition Width="140"/><ColumnDefinition Width="96"/></Grid.ColumnDefinitions>
      <StackPanel x:Name="Head" Grid.ColumnSpan="6" Orientation="Horizontal" Visibility="Collapsed">
        <TextBlock Text="{Binding HeadGlyph}" Style="{DynamicResource Schedule.ViewTabIcon}" FontSize="10" Margin="6,0" Foreground="{DynamicResource B.Text.Secondary}"/>
        <TextBlock Text="{Binding HeadName}" VerticalAlignment="Center" Style="{DynamicResource T.Body}" FontWeight="{DynamicResource F.BodyStrong.Weight}"/>
        <Border x:Name="HeadBadge" Style="{DynamicResource Schedule.CountBadge}"><TextBlock x:Name="HeadCount" Text="{Binding HeadCount}" Style="{DynamicResource Schedule.CountBadgeText}"/></Border>
      </StackPanel>
      <CheckBox x:Name="Check" Grid.Column="0" Style="{DynamicResource Schedule.TableCheck}" IsChecked="{Binding Done, Mode=OneWay}" IsEnabled="{Binding CanCheck}" ToolTip="{Binding CheckTip}" AutomationProperties.Name="{Binding CheckName}" ToolTipService.ShowOnDisabled="True"/>
      <TextBlock x:Name="DateCell" Grid.Column="1" Text="{Binding DateText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock x:Name="TimeCell" Grid.Column="2" Text="{Binding TimeText}" Style="{DynamicResource Table.CellSub}"/>
      <DockPanel x:Name="TitleCell" Grid.Column="3" Margin="12,0">
        <TextBlock DockPanel.Dock="Left" Text="&#xE8EE;" Visibility="{Binding RoutineShown}" Style="{DynamicResource Schedule.TableRoutineIcon}"/>
        <Button DockPanel.Dock="Right" Tag="links" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableLink}" ToolTip="{Binding MemoTip}" AutomationProperties.Name="{Binding MemoName}">
          <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE70B;" Style="{DynamicResource Schedule.LinkCountIcon}"/><TextBlock Text="{Binding MemoCount}" Style="{DynamicResource Schedule.LinkCountText}"/></StackPanel>
        </Button>
        <Border x:Name="CheckBadge" DockPanel.Dock="Right" Visibility="{Binding ChecklistShown}" Style="{DynamicResource Checklist.RowBadge}" ToolTip="{Binding ChecklistTip}">
          <TextBlock x:Name="CheckBadgeText" Text="{Binding ChecklistText}" Style="{DynamicResource Checklist.RowBadgeText}"/>
        </Border>
        <TextBlock DockPanel.Dock="Right" Text="{Binding Progress}" Visibility="{Binding ProgressShown}" Style="{DynamicResource Schedule.TableMeta}"/>
        <TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource Table.Cell}" Margin="0"/>
      </DockPanel>
      <ItemsControl x:Name="TagCell" Grid.Column="4" ItemsSource="{Binding Tags}" Margin="12,0" VerticalAlignment="Center" Focusable="False">
        <ItemsControl.ItemsPanel><ItemsPanelTemplate><StackPanel Orientation="Horizontal"/></ItemsPanelTemplate></ItemsControl.ItemsPanel>
        <ItemsControl.ItemTemplate><DataTemplate><Border Style="{DynamicResource Schedule.TagChip}"><TextBlock Text="{Binding}" Style="{DynamicResource Schedule.TagChipText}"/></Border></DataTemplate></ItemsControl.ItemTemplate>
      </ItemsControl>
      <Border x:Name="DueCell" Grid.Column="5" Margin="12,0,0,0" Style="{DynamicResource Schedule.DueBadge}">
        <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
          <TextBlock Text="&#xE814;" Visibility="{Binding DueWarn}" Style="{DynamicResource Schedule.TableWarn}"/>
          <TextBlock x:Name="DueText" Text="{Binding DueText}" Style="{DynamicResource Table.CellSub}" Margin="0"/>
        </StackPanel>
      </Border>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True">
        <Setter TargetName="Head" Property="Visibility" Value="Visible"/>
        <Setter TargetName="Check" Property="Visibility" Value="Collapsed"/><Setter TargetName="DateCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="TimeCell" Property="Visibility" Value="Collapsed"/>
        <Setter TargetName="TitleCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="TagCell" Property="Visibility" Value="Collapsed"/><Setter TargetName="DueCell" Property="Visibility" Value="Collapsed"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding Group}" Value="overdue"><Setter TargetName="HeadBadge" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="HeadCount" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Group}" Value="soon"><Setter TargetName="HeadBadge" Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter TargetName="HeadCount" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Done}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueStrong}" Value="True"><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueKind}" Value="over"><Setter TargetName="DueCell" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="DueCell" Property="Padding" Value="6,0"/><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding DueKind}" Value="soon"><Setter TargetName="DueCell" Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter TargetName="DueCell" Property="Padding" Value="6,0"/><Setter TargetName="DueText" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding ChecklistDone}" Value="True"><Setter TargetName="CheckBadge" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="CheckBadgeText" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.TableList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.TableItem}"/></Style>
  <!-- 루틴 보기 줄: 이름(나머지) · 규칙 220 · 시각 72 · 오늘 88 · 메모 60. 오늘 88은 「오늘 없음」이 글자 크게에서도 잘리지 않는 폭 -->
  <DataTemplate x:Key="Schedule.RoutineItem">
    <Grid MinHeight="32">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="220"/><ColumnDefinition Width="72"/><ColumnDefinition Width="88"/><ColumnDefinition Width="60"/></Grid.ColumnDefinitions>
      <DockPanel Margin="12,0">
        <TextBlock DockPanel.Dock="Left" Text="&#xE8EE;" Style="{DynamicResource Schedule.TableRoutineIcon}"/>
        <Border x:Name="RoutineCheckBadge" DockPanel.Dock="Right" Visibility="{Binding ChecklistShown}" Style="{DynamicResource Checklist.RowBadge}" ToolTip="{Binding ChecklistTip}">
          <TextBlock x:Name="RoutineCheckBadgeText" Text="{Binding ChecklistText}" Style="{DynamicResource Checklist.RowBadgeText}"/>
        </Border>
        <TextBlock x:Name="RoutineName" Text="{Binding Title}" Style="{DynamicResource Table.Cell}" Margin="0"/>
      </DockPanel>
      <TextBlock Grid.Column="1" Text="{Binding RuleText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock Grid.Column="2" Text="{Binding TimeText}" Style="{DynamicResource Table.CellSub}"/>
      <TextBlock x:Name="RoutineToday" Grid.Column="3" Text="{Binding TodayText}" Style="{DynamicResource Table.CellSub}"/>
      <Button Grid.Column="4" Tag="links" Margin="6,0" HorizontalAlignment="Left" Visibility="{Binding MemoShown}" Style="{DynamicResource Schedule.TableLink}" ToolTip="{Binding MemoTip}" AutomationProperties.Name="{Binding MemoName}">
        <StackPanel Orientation="Horizontal"><TextBlock Text="&#xE70B;" Style="{DynamicResource Schedule.LinkCountIcon}"/><TextBlock Text="{Binding MemoCount}" Style="{DynamicResource Schedule.LinkCountText}"/></StackPanel>
      </Button>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Problem}" Value="True"><Setter TargetName="RoutineName" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger>
      <DataTrigger Binding="{Binding TodayStrong}" Value="True"><Setter TargetName="RoutineToday" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <DataTrigger Binding="{Binding ChecklistDone}" Value="True"><Setter TargetName="RoutineCheckBadge" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="RoutineCheckBadgeText" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Schedule.RoutineList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Schedule.TableRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Schedule.RoutineItem}"/></Style>
  <!-- 날짜 고르기(New-WtDayPicker): 해 · 달 고르기와 같은 면, 작은 달력과 같은 날짜 칸 -->
  <Style x:Key="Picker.Week" TargetType="UniformGrid"><Setter Property="Columns" Value="7"/><Setter Property="Height" Value="20"/></Style>
  <Style x:Key="Picker.DayCircle" TargetType="Border"><Setter Property="Width" Value="22"/><Setter Property="Height" Value="22"/><Setter Property="CornerRadius" Value="11"/></Style>
</ResourceDictionary>
'@
    Table = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <Style x:Key="Doc.TreeHead" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
  <Style x:Key="Doc.TreeFoot" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="8,8,8,8"/></Style>
  <Style x:Key="Doc.Columns" TargetType="Border"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="12,0"/></Style>
  <Style x:Key="Doc.Column" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <Style x:Key="Doc.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Tag" Value="{Binding}"/>
    <Setter Property="ToolTip" Value="{Binding Path}"/>
  </Style>
  <DataTemplate x:Key="Doc.Item">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Text="{Binding SizeText}" Style="{DynamicResource T.Sub}" Width="80" TextAlignment="Right" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock DockPanel.Dock="Right" Text="{Binding ModifiedText}" Style="{DynamicResource T.Sub}" Width="130" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock DockPanel.Dock="Right" Text="{Binding Kind}" Style="{DynamicResource T.Sub}" Width="90" Margin="12,0,0,0" VerticalAlignment="Center"/>
      <TextBlock x:Name="DocIcon" DockPanel.Dock="Left" Text="{Binding IconText}" Style="{DynamicResource T.Icon}" Foreground="{DynamicResource B.SubText}" Width="20"/>
      <TextBlock x:Name="DocName" Text="{Binding Name}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="8,0,0,0" VerticalAlignment="Center"/>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Missing}" Value="True">
        <Setter TargetName="DocIcon" Property="Foreground" Value="{DynamicResource B.Warn}"/>
        <Setter TargetName="DocName" Property="Foreground" Value="{DynamicResource B.SubText}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Doc.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Doc.Row}"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Doc.Item}"/>
  </Style>
  <Style x:Key="Doc.Tree" TargetType="TreeView" BasedOn="{StaticResource Tree}"><Setter Property="Margin" Value="8,0,8,0"/></Style>

  <!-- 탭 안 모듈(Register-WtPart)을 그리는 왼쪽 카드: 모듈 줄 → 구분선 → 고른 모듈의 목록(머리 40 · 트리 · 아래 줄). 왼쪽 시작은 카드 제목과 같은 12 -->
  <Style x:Key="Part.Rows" TargetType="StackPanel"><Setter Property="Margin" Value="8,0,8,8"/></Style>
  <Style x:Key="Part.Row" TargetType="RadioButton" BasedOn="{StaticResource Nav}">
    <Setter Property="Height" Value="Auto"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="Padding" Value="12,0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Part.Divider" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
    <Setter Property="Margin" Value="12,0,12,4"/>
  </Style>
  <Style x:Key="Part.ListHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.PanelHeader}"/><Setter Property="Margin" Value="12,0,8,0"/></Style>
  <Style x:Key="Part.Tree" TargetType="TreeView" BasedOn="{StaticResource Tree}"><Setter Property="Margin" Value="8,0,8,0"/></Style>
  <Style x:Key="Part.ListFoot" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="8"/></Style>

  <!-- 활성 작업 표. 고르기 열 60: 체크 상자가 왼쪽 32, 이름이 72에 온다. 묶음 머리도 같은 자리에 맞춘다 (값 문서 8절) -->
  <Style x:Key="Task.Check" TargetType="CheckBox">
    <Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="Padding" Value="12,8"/>
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Padding="{TemplateBinding Padding}" Background="Transparent">
        <Border x:Name="Box" Width="16" Height="16" HorizontalAlignment="Left" VerticalAlignment="Center"
          CornerRadius="2" Background="{DynamicResource B.Card}" BorderBrush="{DynamicResource B.InputBorder}" BorderThickness="1">
          <Grid>
            <Path x:Name="Mark" Data="M 2,7 L 6,11 L 12,3" Stroke="{DynamicResource B.OnAccent}" StrokeThickness="2" Visibility="Collapsed"/>
            <Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/>
          </Grid>
        </Border>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.AccentSoft}"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Text}"/><Setter TargetName="Box" Property="BorderThickness" Value="2"/></Trigger>
        <!-- 닫을 수 없는 줄 · 묶음: 값 문서 2절 비활성(Check와 같은 상자), 이유는 툴팁, 올림 바탕 없음 (11-24 실사용) -->
        <Trigger Property="IsEnabled" Value="False"><Setter TargetName="HitArea" Property="Background" Value="Transparent"/><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Bg.Canvas}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter TargetName="Mark" Property="Stroke" Value="{DynamicResource B.Text.Disabled}"/><Setter TargetName="Dash" Property="Background" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
  </Style>
  <Style x:Key="Task.GroupCheck" TargetType="CheckBox" BasedOn="{StaticResource Task.Check}"><Setter Property="Padding" Value="4,8,12,8"/></Style>
  <Style x:Key="Task.GroupToggle" TargetType="ToggleButton">
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="AutomationProperties.Name" Value="묶음 펼치기"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border x:Name="Bd" Background="Transparent" CornerRadius="{DynamicResource F.Radius.Control}">
        <TextBlock x:Name="Glyph" Text="&#xE76C;" FontFamily="{DynamicResource Font.Icon}" FontSize="10" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Glyph" Property="Text" Value="&#xE70D;"/></Trigger>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 묶음 머리: 평평한 한 줄. 펼침 단추 · 체크 상자 · 이름 · 개수 -->
  <Style x:Key="Task.Group" TargetType="Expander">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Expander">
      <DockPanel>
        <Border DockPanel.Dock="Top" MinHeight="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1">
          <DockPanel>
            <ToggleButton DockPanel.Dock="Left" Style="{StaticResource Task.GroupToggle}" VerticalAlignment="Center" IsChecked="{Binding IsExpanded, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"/>
            <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="False"/>
          </DockPanel>
        </Border>
        <ContentPresenter x:Name="Body" Visibility="Collapsed"/>
      </DockPanel>
      <ControlTemplate.Triggers><Trigger Property="IsExpanded" Value="True"><Setter TargetName="Body" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Task.Row" TargetType="DataGridRow">
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="DataGridRow">
      <Border Background="{TemplateBinding Background}"><Grid>
        <DataGridCellsPresenter/>
        <Border x:Name="SelectionMark" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed" IsHitTestVisible="False"/>
      </Grid></Border>
      <ControlTemplate.Triggers><Trigger Property="Tag" Value="Selected"><Setter TargetName="SelectionMark" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="MinHeight" Value="32"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <!-- 여기서 닫을 수 없는 줄은 누를 수 없으므로 올림 바탕이 없다(apps/design.md 11장, 값 문서 8절 활성 작업) -->
      <DataTrigger Binding="{Binding CanClose}" Value="False"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/></DataTrigger>
      <Trigger Property="Tag" Value="Selected"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Task.CheckCell" TargetType="DataGridCell" BasedOn="{StaticResource Task.Cell}"><Setter Property="Padding" Value="20,0,0,0"/></Style>
  <!-- 여기서 닫을 수 없는 줄(CanClose 거짓)은 글자 전체를 비활성 글자로. 목록에서 빼지 않고 이유는 체크 상자 툴팁 (값 문서 8절 활성 작업) -->
  <Style x:Key="Task.RowText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}">
    <Style.Triggers><DataTrigger Binding="{Binding CanClose}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <!-- 묶음 머리의 이름 · 개수: 묶음 체크 상자(GroupCheck)가 비활성(닫을 수 있는 줄이 없음)이면 같이 흐리게. 펼침 단추는 그대로 쓴다 -->
  <Style x:Key="Task.GroupName" TargetType="TextBlock" BasedOn="{StaticResource T.Strong}">
    <Setter Property="Margin" Value="12,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsEnabled, ElementName=GroupCheck}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Task.GroupCount" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsEnabled, ElementName=GroupCheck}" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Task.Title" TargetType="TextBlock" BasedOn="{StaticResource T.Title}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,16,0"/></Style>
  <Style x:Key="Task.Filter" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 도면 공통 색(디자인 README 2절 「도면 공통」 · apps/design.md 3.4 · infra-kit xlkit.py P 기준 고정) -->
  <SolidColorBrush x:Key="Diagram.Paper" Color="#FFFFFF"/>
  <SolidColorBrush x:Key="Diagram.Grid" Color="#E4E9EF"/>
  <SolidColorBrush x:Key="Diagram.Ink" Color="#1E2A36"/>
  <SolidColorBrush x:Key="Diagram.Navy" Color="#1F3A5F"/>
  <SolidColorBrush x:Key="Diagram.SubText" Color="#4E5D6C"/>
  <SolidColorBrush x:Key="Diagram.Line" Color="#8C99A8"/>
  <SolidColorBrush x:Key="Diagram.MutedLine" Color="#D5DCE4"/>
  <SolidColorBrush x:Key="Diagram.Chassis" Color="#EEF2F6"/>
  <SolidColorBrush x:Key="Diagram.ChassisRear" Color="#F6F8FA"/>
  <SolidColorBrush x:Key="Diagram.Disk" Color="#C3CCD6"/>
  <SolidColorBrush x:Key="Diagram.TapeBg" Color="#FFF1BF"/>
  <SolidColorBrush x:Key="Diagram.TapeBorder" Color="#E2D089"/>
  <SolidColorBrush x:Key="Diagram.WarnBg" Color="#F8D3D0"/>
  <SolidColorBrush x:Key="Diagram.WarnFg" Color="#9B1C17"/>
  <SolidColorBrush x:Key="Diagram.Use.Svc" Color="#2F6DB5"/>
  <SolidColorBrush x:Key="Diagram.Use.Mgmt" Color="#0B7C7C"/>
  <SolidColorBrush x:Key="Diagram.Use.Bak" Color="#377F3F"/>
  <SolidColorBrush x:Key="Diagram.Use.San" Color="#BF5B14"/>
  <SolidColorBrush x:Key="Diagram.Use.Ic" Color="#7A55B3"/>
  <SolidColorBrush x:Key="Diagram.Use.Con" Color="#5E6B78"/>
  <SolidColorBrush x:Key="Diagram.Use.Pwr" Color="#C73E3A"/>
  <SolidColorBrush x:Key="Diagram.Cat.ServerBg" Color="#E8F2FC"/>
  <SolidColorBrush x:Key="Diagram.Cat.GpuBg" Color="#EDE7F6"/>
  <SolidColorBrush x:Key="Diagram.Cat.StorageBg" Color="#FDF1E6"/>
  <SolidColorBrush x:Key="Diagram.Cat.DaeBg" Color="#FAF4EE"/>
  <SolidColorBrush x:Key="Diagram.Cat.SwitchBg" Color="#E6F4EC"/>
  <SolidColorBrush x:Key="Diagram.Cat.SanBg" Color="#FCECE4"/>
  <SolidColorBrush x:Key="Diagram.Cat.OtherBg" Color="#EEF0F3"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdBg" Color="#E3F0FC"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdFg" Color="#1E5A9E"/>
  <SolidColorBrush x:Key="Diagram.Aisle.ColdBorder" Color="#9AC4EE"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotBg" Color="#FCECE8"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotFg" Color="#A6362E"/>
  <SolidColorBrush x:Key="Diagram.Aisle.HotBorder" Color="#E8B1AA"/>
  <SolidColorBrush x:Key="Diagram.StgBarBg" Color="#FDF7F2"/>
  <SolidColorBrush x:Key="Diagram.StgBarBorder" Color="#D8A17A"/>
  <DrawingBrush x:Key="Diagram.FloorTile" TileMode="Tile" Viewport="0,0,50,50" ViewportUnits="Absolute" Viewbox="0,0,50,50" ViewboxUnits="Absolute">
    <DrawingBrush.Drawing>
      <DrawingGroup>
        <GeometryDrawing Brush="{StaticResource Diagram.ChassisRear}"><GeometryDrawing.Geometry><RectangleGeometry Rect="0,0,50,50"/></GeometryDrawing.Geometry></GeometryDrawing>
        <GeometryDrawing><GeometryDrawing.Pen><Pen Brush="{StaticResource Diagram.MutedLine}" Thickness="1"/></GeometryDrawing.Pen><GeometryDrawing.Geometry><GeometryGroup><LineGeometry StartPoint="49.5,0" EndPoint="49.5,50"/><LineGeometry StartPoint="0,49.5" EndPoint="50,49.5"/></GeometryGroup></GeometryDrawing.Geometry></GeometryDrawing>
      </DrawingGroup>
    </DrawingBrush.Drawing>
  </DrawingBrush>
  <DrawingBrush x:Key="Diagram.RackGridLines" TileMode="Tile" Viewport="0,0,10,22" ViewportUnits="Absolute" Viewbox="0,0,10,22" ViewboxUnits="Absolute">
    <DrawingBrush.Drawing>
      <DrawingGroup>
        <GeometryDrawing Brush="Transparent"><GeometryDrawing.Geometry><RectangleGeometry Rect="0,0,10,22"/></GeometryDrawing.Geometry></GeometryDrawing>
        <GeometryDrawing><GeometryDrawing.Pen><Pen Brush="{StaticResource Diagram.Grid}" Thickness="1"/></GeometryDrawing.Pen><GeometryDrawing.Geometry><LineGeometry StartPoint="0,21.5" EndPoint="10,21.5"/></GeometryDrawing.Geometry></GeometryDrawing>
      </DrawingGroup>
    </DrawingBrush.Drawing>
  </DrawingBrush>
  <!-- 도면 안의 누르는 것(포트 · 장비 · PDU · 상면도 칸): 그림 위 옅은 덧칠로 올림 · 눌림을 보인다 -->
  <Style x:Key="Diagram.Button" TargetType="Button">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><ContentPresenter/><Border x:Name="Veil" Background="{StaticResource Diagram.Ink}" CornerRadius="3" Opacity="0" IsHitTestVisible="False"/></Grid>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Veil" Property="Opacity" Value="0.08"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Veil" Property="Opacity" Value="0.16"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diagram.Veil" TargetType="Border"><Setter Property="Background" Value="{StaticResource Diagram.Ink}"/><Setter Property="Opacity" Value="0"/><Setter Property="IsHitTestVisible" Value="False"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="0.06"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.HeadTitle" TargetType="TextBlock" BasedOn="{StaticResource T.Dialog}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <!-- 문서 아래 한 줄(번호가 바뀜 · 삭제함 + 실행 취소). 문서 위에 겹쳐 떠서 뜨고 사라져도 문서가 밀리지 않는다 -->
  <Style x:Key="Plan.Notice" TargetType="Border"><Setter Property="MinHeight" Value="36"/><Setter Property="Margin" Value="24,0,24,0"/><Setter Property="VerticalAlignment" Value="Bottom"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Ticket.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="Margin" Value="10,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- 켜 둔 아이콘 단추(디자인 7절 「버튼」): 필터에 조건이 있음 · 자동 정렬 켜짐 -->
  <Style x:Key="Btn.Icon.On" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 올리면 옅게 칠하는 줄과, 그 줄에 올리거나 키보드로 들어갔을 때만 보이는 단추(×) -->
  <Style x:Key="Row.Soft" TargetType="Border">
    <Setter Property="Background" Value="Transparent"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Row.Remove" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Opacity" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <!-- 누르면 열리는 글(줄 안의 넓은 단추): 바탕은 줄이 칠한다 -->
  <Style x:Key="Row.Open" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Padding" Value="0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 펼침 면(New-WtFly, 디자인 7절 「펼침 면」) -->
  <Style x:Key="Fly" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/><Setter Property="Padding" Value="4"/>
    <Setter Property="KeyboardNavigation.TabNavigation" Value="Cycle"/><Setter Property="KeyboardNavigation.DirectionalNavigation" Value="Contained"/>
  </Style>
  <Style x:Key="Fly.Item" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{TemplateBinding BorderBrush}"/></Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Fly.Item.On" TargetType="Button" BasedOn="{StaticResource Fly.Item}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Fly.Check" TargetType="CheckBox" BasedOn="{StaticResource Check}"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="12,0"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Fly.Group" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Height" Value="28"/><Setter Property="Padding" Value="12,8,12,0"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Fly.Divider" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="8,4"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Fly.Left" TargetType="Border"><Setter Property="Width" Value="152"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Fly.Foot" TargetType="Border"><Setter Property="Height" Value="40"/><Setter Property="Padding" Value="8,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <!-- 연락처 카드: 회사명과 부서명(누를 수 없음), 누르면 복사하는 값. 복사하면 2초 동안 체크로 바뀐다(ItemStatus) -->
  <Style x:Key="Fly.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Padding" Value="12,6"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Fly.Copy" TargetType="Button" BasedOn="{StaticResource Fly.Item}">
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/><Setter Property="ToolTipService.ShowsToolTipOnKeyboardFocus" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <DockPanel><TextBlock x:Name="Mark" DockPanel.Dock="Right" Style="{DynamicResource Menu.Icon}" FontSize="14" Text="&#xE8C8;" Margin="8,0,0,0"/><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
      </Border>
      <ControlTemplate.Triggers><Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Fly.Scroll" TargetType="ScrollViewer"><Setter Property="MaxHeight" Value="256"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/><Setter Property="Focusable" Value="False"/></Style>
  <!-- 이름 찾기 목록: 포커스는 글 칸에 두고 고른 줄만 칠한다. 높이는 화면이 네 줄로 정해 두어, 찾은 수가 바뀌어도 면의 크기와 자리가 그대로다. 기본 틀의 안쪽 1만큼 내밀어 네 줄이 다 들어간다 -->
  <Style x:Key="Fly.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="Focusable" Value="False"/><Setter Property="AutomationProperties.Name" Value="{Binding name}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Fly.Contacts" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Fly.Row}"/><Setter Property="Margin" Value="-1"/><Setter Property="Padding" Value="0"/><Setter Property="Focusable" Value="False"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <TextBlock Text="{Binding name}" MinWidth="48" MaxWidth="160" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"><Run Text="{Binding company, Mode=OneWay}"/><Run Text=" "/><Run Text="{Binding dept, Mode=OneWay}"/></TextBlock>
      </DockPanel>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <!-- 고를 것이 많은 필터의 항목: 묶음 이름 줄과 체크 줄을 한 목록에 두고 보이는 줄만 만든다. 줄은 @{ Text; Value; On; Group } -->
  <Style x:Key="Fly.Checks" TargetType="ItemsControl">
    <Setter Property="VirtualizingPanel.IsVirtualizing" Value="True"/><Setter Property="VirtualizingPanel.VirtualizationMode" Value="Recycling"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemsPanel"><Setter.Value><ItemsPanelTemplate><VirtualizingStackPanel/></ItemsPanelTemplate></Setter.Value></Setter>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ItemsControl">
      <ScrollViewer CanContentScroll="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False" Padding="4"><ItemsPresenter/></ScrollViewer>
    </ControlTemplate></Setter.Value></Setter>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <Grid>
        <TextBlock x:Name="Group" Style="{DynamicResource Fly.Group}" Text="{Binding Text}" Visibility="Collapsed"/>
        <CheckBox x:Name="Check" Style="{DynamicResource Fly.Check}" IsChecked="{Binding On, Mode=OneWay}" AutomationProperties.Name="{Binding Text}"><TextBlock Text="{Binding Text}" TextTrimming="CharacterEllipsis"/></CheckBox>
      </Grid>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Group}" Value="True"><Setter TargetName="Group" Property="Visibility" Value="Visible"/><Setter TargetName="Check" Property="Visibility" Value="Collapsed"/></DataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <!-- 메뉴에서 지금 고른 항목: 목록 선택과 같은 바탕 -->
  <Style x:Key="Menu.Item.Current" TargetType="MenuItem" BasedOn="{StaticResource Home.PinMenuItem}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
    <Style.Triggers><Trigger Property="IsHighlighted" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 구역 머리(New-WtSectionHead): 이름 · 덧글 … 동작 -->
  <Style x:Key="Section.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></Style>
  <!-- 마감일 색: 글자 뒤만 칠하고 좌우로 6 내밀어 글자 자리는 그대로. 표 칸(좌우 12)에서는 Tint.Cell -->
  <Style x:Key="Tint.Due" TargetType="Border"><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="-6,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Tint.Cell" TargetType="Border" BasedOn="{StaticResource Tint.Due}"><Setter Property="Height" Value="20"/><Setter Property="Margin" Value="6,0"/></Style>
  <Style x:Key="Tint.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <!-- 고르는 창 · 고치는 창의 칸 이름표(칸 위 4)와 여럿이 같이 쓰는 목록 상자 -->
  <Style x:Key="Form.Label" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="0,0,0,4"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <!-- 고르기 칸과 나란히 놓는 입력칸: 글자가 같은 자리(왼쪽 10 = 안쪽 8 + 글자 여백 2)에서 시작한다 -->
  <Style x:Key="Form.Input" TargetType="TextBox" BasedOn="{StaticResource Input}"><Setter Property="Padding" Value="8,0"/>
    <Style.Triggers><Trigger Property="Validation.HasError" Value="True"><Setter Property="Padding" Value="8,0,32,0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Form.Note" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="Padding" Value="8,5"/><Setter Property="MinHeight" Value="56"/><Setter Property="MaxHeight" Value="160"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/></Style>
  <Style x:Key="Form.Value" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Padding" Value="0,6"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Form.Pane" TargetType="Border"><Setter Property="Height" Value="280"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <!-- 고치는 줄(New-WtLineEditor, 디자인 7절 「고치는 줄」): 보는 글과 고치는 글의 자리가 같다(상자 선 + 안쪽 + 입력칸 글자 여백 2 = 10 · 6) -->
  <Style x:Key="Line.Row" TargetType="Border" BasedOn="{StaticResource Row.Soft}"><Setter Property="Padding" Value="8,0,4,0"/></Style>
  <Style x:Key="Line.Dot" TargetType="Ellipse"><Setter Property="Width" Value="4"/><Setter Property="Height" Value="4"/><Setter Property="Fill" Value="{DynamicResource B.Border.Control}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Line.Glyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="12"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Line.Text" TargetType="Button" BasedOn="{StaticResource Row.Open}"><Setter Property="Padding" Value="0,6"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="Cursor" Value="IBeam"/></Style>
  <Style x:Key="Line.Preview" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="0,2,0,0"/></Style>
  <Style x:Key="Line.Box" TargetType="Border">
    <Setter Property="Margin" Value="-10,2,0,2"/><Setter Property="Padding" Value="7,3"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2"/></Trigger></Style.Triggers>
  </Style>
  <!-- 상자가 선을 그리므로 입력칸 자신은 선 · 바탕이 없다 -->
  <Style x:Key="Input.Bare" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Line.Note" TargetType="TextBox" BasedOn="{StaticResource Input.Bare}">
    <Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="MinHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="MaxHeight" Value="160"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>
  <Style x:Key="Line.NoteHint" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Margin" Value="2,0"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Line.AddHint" TargetType="TextBlock" BasedOn="{StaticResource Ticket.Hint}"><Setter Property="Margin" Value="0"/></Style>

  <!-- 티켓 표: 머리와 행이 페이지의 같은 열 폭 자원을 쓴다. 행의 칸은 New-WtRowTemplate이 보이는 컬럼만 만든다 -->
  <Style x:Key="Ticket.Head" TargetType="Border" BasedOn="{StaticResource Table.Head}"/>
  <Style x:Key="Ticket.Sort" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="Auto"/><Setter Property="Height" Value="Auto"/>
    <Setter Property="Padding" Value="11,0"/><Setter Property="HorizontalContentAlignment" Value="Left"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0">
        <ContentPresenter HorizontalAlignment="Left" VerticalAlignment="Center"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}"><Setter Property="Padding" Value="0"/></Style>
  <Style x:Key="Ticket.Number" TargetType="TextBlock" BasedOn="{StaticResource Table.CellSub}"><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <!-- 표 칸 안에서 누르는 값: 글자 자리는 옆 칸과 같고 올리면 강조색이 된다. Table.Copy는 복사 아이콘도 보인다 -->
  <Style x:Key="Table.Act" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Margin" Value="12,0"/><Setter Property="Padding" Value="0"/>
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Focusable" Value="False"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent"><TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Caption.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
      <Trigger Property="Content" Value="{x:Null}"><Setter Property="Visibility" Value="Collapsed"/></Trigger>
      <Trigger Property="Content" Value=""><Setter Property="Visibility" Value="Collapsed"/></Trigger>
      <Trigger Property="Content"><Trigger.Value><sys:Int32 xmlns:sys="clr-namespace:System;assembly=mscorlib">0</sys:Int32></Trigger.Value><Setter Property="Visibility" Value="Collapsed"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Table.Copy" TargetType="Button" BasedOn="{StaticResource Table.Act}">
    <Setter Property="ToolTip" Value="복사"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="Transparent"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center" Visibility="Hidden"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Caption.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Ticket.Row}"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="VirtualizingPanel.CacheLength" Value="0.5,0.5"/>
  </Style>
  <Style x:Key="Ticket.Contacts" TargetType="ListBox" BasedOn="{StaticResource Ticket.List}">
    <Setter Property="ItemContainerStyle"><Setter.Value><Style TargetType="ListBoxItem" BasedOn="{StaticResource Ticket.Row}"><Setter Property="AutomationProperties.Name" Value="{Binding name}"/></Style></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Calendar" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,2,0"/></Style>
  <!-- 티켓 페이지: 오른쪽 구역과 정보 줄 -->
  <Style x:Key="Ticket.Side" TargetType="Border"><Setter Property="Width" Value="321"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Ticket.InfoLabel" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="88"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Padding" Value="0,0,8,0"/></Style>
  <Style x:Key="Ticket.InfoRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="28"/></Style>
  <!-- 상태 셋: 글로 늘어놓고 지금 것만 칠한다. 굵은 글자 폭은 Seg.Text가 늘 잡아 둔다 -->
  <Style x:Key="Ticket.Status" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Height" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 체크 줄: 상자(왼쪽 8부터 글 앞까지가 누르는 자리)와 글을 나눈다. 글은 참고가 있을 때만 누를 수 있고, 가는 밑줄로만 알린다 -->
  <Style x:Key="Ticket.CheckBox" TargetType="CheckBox">
    <Setter Property="Width" Value="34"/><Setter Property="Height" Value="28"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border Background="Transparent">
        <Border x:Name="Box" Width="16" Height="16" Margin="8,0,0,0" HorizontalAlignment="Left" VerticalAlignment="Center" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1">
          <TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
        </Border>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.CheckText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Ticket.CheckText.Done" TargetType="TextBlock" BasedOn="{StaticResource Ticket.CheckText}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Ticket.NoteLine" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid Background="Transparent" Height="24">
        <TextBlock x:Name="Label" Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        <Border Height="1" VerticalAlignment="Bottom" Margin="0,0,0,2" Background="{TemplateBinding BorderBrush}"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Pressed}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.NoteLine.Done" TargetType="Button" BasedOn="{StaticResource Ticket.NoteLine}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Note.Body" TargetType="DockPanel"><Setter Property="Margin" Value="24,20,16,16"/></Style>
  <!-- 기록: 날짜 80 · 시각 52 · 글 · 더 보기 28 · 첨부 52, 사이 4 -->
  <Style x:Key="Ticket.Time" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="5,0"/><Setter Property="Margin" Value="-6,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 티켓의 사람 한 줄: 정보와 같은 열(역할 88 + 이름). 펼침이 열린 동안 줄의 Tag가 card · role이고 올린 모양을 지킨다 -->
  <Style x:Key="Ticket.Person" TargetType="Border" BasedOn="{StaticResource Row.Soft}">
    <Setter Property="MinHeight" Value="28"/><Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="Tag" Value="card"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="Tag" Value="role"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 역할: 기록의 시각처럼 올리면 선이 생긴다. 앞 줄과 같은 역할(.Same)은 줄에 올리거나 들어갔을 때만 보인다 -->
  <Style x:Key="Ticket.Role" TargetType="Button" BasedOn="{StaticResource Ticket.Time}">
    <Setter Property="Margin" Value="2,0,0,0"/><Setter Property="MaxWidth" Value="94"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><DataTrigger Binding="{Binding Tag, RelativeSource={RelativeSource AncestorType=Border}}" Value="role"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Role.Same" TargetType="Button" BasedOn="{StaticResource Ticket.Role}">
    <Setter Property="Opacity" Value="0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding Tag, RelativeSource={RelativeSource AncestorType=Border}}" Value="role"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.RoleText" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Ticket.PersonName" TargetType="Button" BasedOn="{StaticResource Row.Open}"><Setter Property="MinHeight" Value="28"/></Style>
  <Style x:Key="Ticket.RoleSlot" TargetType="Grid"><Setter Property="Width" Value="96"/></Style>
  <Style x:Key="Ticket.PersonAdd" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="MinHeight" Value="28"/><Setter Property="MaxLength" Value="100"/></Style>
  <Style x:Key="Ticket.AttachTag" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="6,0"/>
    <Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Typography.NumeralAlignment" Value="Tabular"/>
  </Style>
  <Style x:Key="Ticket.RecordMore" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Opacity" Value="0"/><Setter Property="Margin" Value="4,-4,0,-4"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="IsTabStop" Value="False"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsSelected, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Records" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Padding" Value="0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="Margin" Value="44,4,16,8"/>
    <Setter Property="ScrollViewer.VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/><Setter Property="VirtualizingPanel.VirtualizationMode" Value="Standard"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="84"/><ColumnDefinition Width="56"/><ColumnDefinition/><ColumnDefinition Width="32"/><ColumnDefinition Width="56"/></Grid.ColumnDefinitions>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Top" Margin="0,2,0,0" TextWrapping="NoWrap"/>
        <Button Grid.Column="1" Style="{DynamicResource Ticket.Time}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}" MaxWidth="760" HorizontalAlignment="Left" VerticalAlignment="Top"/>
        <Button Grid.Column="3" Style="{DynamicResource Ticket.RecordMore}" ToolTip="더 보기" AutomationProperties.Name="기록 더 보기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE712;"/></Button>
        <Button Grid.Column="4" Style="{DynamicResource Ticket.AttachTag}"/>
      </Grid>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Ticket.Record" TargetType="ListBoxItem">
    <Setter Property="MinHeight" Value="32"/><Setter Property="Padding" Value="8,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Ticket.Composer" TargetType="Border">
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="7,3,3,3"/>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2,2,2"/></Trigger>
      <Trigger Property="Tag" Value="drop"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="6,2,2,2"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 새 티켓의 사람 칸: 조건 칩과 같은 칩을 담는 입력칸. 칩이 넘치면 다음 줄 -->
  <Style x:Key="Ticket.Tokens" TargetType="Border">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="3"/><Setter Property="Cursor" Value="IBeam"/>
    <Style.Triggers>
      <Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="2"/></Trigger>
      <Trigger Property="Tag" Value="error"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Ticket.TokenInput" TargetType="TextBox" BasedOn="{StaticResource Input.Bare}"><Setter Property="MinWidth" Value="120"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,4,4"/><Setter Property="MaxLength" Value="100"/></Style>
  <Style x:Key="Ticket.DraftChip" TargetType="Border">
    <Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="4"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Margin" Value="0,0,4,4"/>
    <Setter Property="Padding" Value="8,0,0,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
  </Style>
  <Style x:Key="Ticket.DraftChipError" TargetType="Border" BasedOn="{StaticResource Ticket.DraftChip}"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Ticket.Notice" TargetType="Border" BasedOn="{StaticResource Plan.Notice}"/>
  <Style x:Key="Ticket.RecordNotice" TargetType="Border" BasedOn="{StaticResource Plan.Notice}"><Setter Property="Margin" Value="52,0,24,8"/></Style>
  <!-- 조건 칩의 글: 누르면 그 칸의 필터가 열린다 -->
  <Style x:Key="Chip.Open" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="0"/><Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/><Setter Property="Padding" Value="7,0,4,0"/><Setter Property="BorderThickness" Value="1,0,0,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/></Trigger></Style.Triggers>
  </Style>
  <!-- 응답 폼: 값 표와 메일 미리보기. 메일 색 · 글꼴은 보내는 메일 그대로라 파스텔과 글자 크기 설정을 따르지 않는다 -->
  <Style x:Key="Reply.Side" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Reply.Name" TargetType="Button" BasedOn="{StaticResource Btn.Flat}"><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-9,0,0,0"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <Style x:Key="Reply.Sheet" TargetType="Border"><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <Style x:Key="Reply.Row" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Reply.RowFirst" TargetType="Border" BasedOn="{StaticResource Reply.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Reply.Label" TargetType="Border"><Setter Property="Width" Value="112"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <Style x:Key="Reply.LabelText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Margin" Value="12,10,8,10"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Reply.Value" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="8,6"/><Setter Property="MinHeight" Value="36"/><Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Gap" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Reply.Skip" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}">
    <Setter Property="Opacity" Value="0"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,6,6,0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Reply.Source" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code}"/><Setter Property="TextBlock.LineHeight" Value="22"/><Setter Property="Padding" Value="14,11"/>
    <Setter Property="AcceptsReturn" Value="True"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="VerticalContentAlignment" Value="Top"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
  </Style>
  <SolidColorBrush x:Key="Mail.Ink" Color="#000000"/><SolidColorBrush x:Key="Mail.Line" Color="#BFBFBF"/><SolidColorBrush x:Key="Mail.Head" Color="#F2F2F2"/>
  <Style x:Key="Mail.Page" TargetType="RichTextBox">
    <Setter Property="IsReadOnly" Value="True"/><Setter Property="IsDocumentEnabled" Value="True"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="19,20,19,24"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="Foreground" Value="{StaticResource Mail.Ink}"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="FontFamily" Value="Malgun Gothic"/><Setter Property="FontSize" Value="13.333"/>
  </Style>
  <Style x:Key="Mail.Doc" TargetType="FlowDocument"><Setter Property="FontFamily" Value="Malgun Gothic"/><Setter Property="FontSize" Value="13.333"/><Setter Property="LineHeight" Value="21.333"/><Setter Property="Foreground" Value="{StaticResource Mail.Ink}"/><Setter Property="PagePadding" Value="0"/><Setter Property="TextAlignment" Value="Left"/></Style>
  <Style x:Key="Mail.P" TargetType="Paragraph"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Mail.List" TargetType="List"><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="28,0,0,0"/><Setter Property="MarkerStyle" Value="Decimal"/></Style>
  <Style x:Key="Mail.Table" TargetType="Table"><Setter Property="Margin" Value="0,3"/><Setter Property="CellSpacing" Value="0"/><Setter Property="BorderBrush" Value="{StaticResource Mail.Line}"/><Setter Property="BorderThickness" Value="1,1,0,0"/></Style>
  <Style x:Key="Mail.Td" TargetType="TableCell"><Setter Property="Padding" Value="8,4"/><Setter Property="BorderBrush" Value="{StaticResource Mail.Line}"/><Setter Property="BorderThickness" Value="0,0,1,1"/></Style>
  <Style x:Key="Mail.Th" TargetType="TableCell" BasedOn="{StaticResource Mail.Td}"><Setter Property="Background" Value="{StaticResource Mail.Head}"/></Style>
  <Style x:Key="Mail.Gap" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Mail.Now" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Mail.GapNow" TargetType="Run" BasedOn="{StaticResource Mail.Gap}"><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Share.Line" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Sync.Sub" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>

  <!-- 응답 폼의 넓힌 화면: 왼쪽은 넣는 것(값 표, 대장의 값, 원문), 오른쪽은 나오는 것(작업, 메일) -->
  <Style x:Key="Reply.Values" TargetType="StackPanel"><Setter Property="Margin" Value="0,0,20,16"/>
    <Style.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, RelativeSource={RelativeSource AncestorType=ScrollViewer}}" Value="Visible"><Setter Property="Margin" Value="0,0,8,16"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.LabelBare" TargetType="Border" BasedOn="{StaticResource Reply.Label}"><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/></Style>
  <Style x:Key="Reply.Auto" TargetType="Border" BasedOn="{StaticResource Reply.Sheet}"><Setter Property="Margin" Value="0,8,0,0"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/></Style>
  <Style x:Key="Reply.Given" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <!-- 대장의 표 안에서 직접 쓸 칸(이 응답에서 바꾼 칸, 대장에서 빈 칸)만 흰 면 -->
  <Style x:Key="Reply.Own" TargetType="TextBox" BasedOn="{StaticResource Reply.Value}"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/></Style>
  <Style x:Key="Reply.Keep" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLink}"><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,6,6,0"/></Style>
  <Style x:Key="Reply.Pick" TargetType="Button" BasedOn="{StaticResource Combo.Button}"><Setter Property="Cursor" Value="Hand"/><Setter Property="Padding" Value="10,0,32,0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Pick.Gap" TargetType="Button" BasedOn="{StaticResource Reply.Pick}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 고르는 목록: 포커스는 찾기 칸에 두고 고른 줄만 칠한다. 묶음 이름 줄은 고를 수 없다 -->
  <Style x:Key="Reply.ChoiceRow" TargetType="ListBoxItem" BasedOn="{StaticResource Fly.Row}">
    <Setter Property="AutomationProperties.Name" Value="{Binding Title}"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><DataTrigger Binding="{Binding Head}" Value="True"><Setter Property="IsEnabled" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="MinHeight" Value="28"/><Setter Property="Cursor" Value="Arrow"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Reply.Choices" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Reply.ChoiceRow}"/><Setter Property="Margin" Value="0,4,0,0"/><Setter Property="Padding" Value="0"/><Setter Property="Focusable" Value="False"/><Setter Property="MaxHeight" Value="288"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <TextBlock x:Name="Sub" DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" MaxWidth="176" Margin="12,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Sub}"/>
        <TextBlock x:Name="Main" Style="{DynamicResource Share.Line}" Text="{Binding Title}"/>
      </DockPanel>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Head}" Value="True"><Setter TargetName="Main" Property="Style" Value="{DynamicResource Sync.Sub}"/><Setter TargetName="Main" Property="VerticalAlignment" Value="Bottom"/></DataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Reply.Tool" TargetType="Button" BasedOn="{StaticResource Checklist.ActionLinkMuted}"><Setter Property="Padding" Value="6,0"/></Style>
  <Style x:Key="Reply.ToolCode" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Reply.GuideCode" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Style>
  <!-- 원문 뒤에 까는 {값}의 바탕 -->
  <Style x:Key="Reply.Token" TargetType="Border"><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <!-- 복사할 줄: 이름표 96, 글, 덧글, 단추 28. 글은 76까지 늘고 그 뒤는 안에서 스크롤. 본문을 복사했는데 남은 줄은 이름표만 칠한다(Copy.Left) -->
  <Style x:Key="Copy.Row" TargetType="Border"><Setter Property="MinHeight" Value="36"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Copy.LabelBox" TargetType="Border"><Setter Property="Margin" Value="-6,8,-2,0"/><Setter Property="Padding" Value="6,2,4,2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Copy.Left" TargetType="Border" BasedOn="{StaticResource Copy.LabelBox}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Copy.Label" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Copy.LabelLeft" TargetType="TextBlock" BasedOn="{StaticResource Copy.Label}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Copy.Scroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}"><Setter Property="MaxHeight" Value="76"/><Setter Property="VerticalScrollBarVisibility" Value="Auto"/><Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="Focusable" Value="False"/></Style>
  <Style x:Key="Copy.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Margin" Value="0,8"/></Style>
  <Style x:Key="Copy.Code" TargetType="TextBlock" BasedOn="{StaticResource Copy.Text}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="Margin" Value="0,10,0,8"/></Style>
  <Style x:Key="Copy.Note" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="12,10,0,8"/><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/></Style>
  <Style x:Key="Copy.NoteBad" TargetType="TextBlock" BasedOn="{StaticResource Copy.Note}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Copy.Button" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="VerticalAlignment" Value="Top"/><Setter Property="Margin" Value="0,4"/></Style>
  <Style x:Key="Copy.Done" TargetType="Button" BasedOn="{StaticResource Copy.Button}"><Setter Property="Foreground" Value="{DynamicResource B.Accent}"/></Style>
  <!-- 설정 · 도움말의 갈래와 하위 탭(디자인 7절 「갈래와 하위 탭」). 창 이름은 TabControl.Tag, 아이콘 글리프와 찾은 개수는 그 요소의 자원(Util.Glyph · Util.Count)으로 준다 -->
  <Style x:Key="Util.NavHost" TargetType="TabControl">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="TabStripPlacement" Value="Left"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabControl">
      <Grid KeyboardNavigation.TabNavigation="Local">
        <Grid.ColumnDefinitions><ColumnDefinition Width="192"/><ColumnDefinition Width="10000*" MaxWidth="1072"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <DockPanel KeyboardNavigation.TabIndex="1">
          <Grid DockPanel.Dock="Top" Height="{DynamicResource F.Height.Header}"><TextBlock x:Name="NavTitle" Text="{Binding Tag, RelativeSource={RelativeSource TemplatedParent}}" Style="{DynamicResource T.Dialog}" Margin="12,0" VerticalAlignment="Center"/></Grid>
          <StackPanel IsItemsHost="True" KeyboardNavigation.TabNavigation="Once" KeyboardNavigation.DirectionalNavigation="Cycle"/>
        </DockPanel>
        <ContentPresenter x:Name="PART_SelectedContentHost" Grid.Column="1" ContentSource="SelectedContent" KeyboardNavigation.TabIndex="2"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Util.NavItem" TargetType="TabItem">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Margin" Value="0,0,8,4"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TabItem">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0">
          <StackPanel Orientation="Horizontal">
            <TextBlock x:Name="Icon" Text="{DynamicResource Util.Glyph}" Style="{DynamicResource T.NavIcon}"/>
            <ContentPresenter ContentSource="Header" Margin="12,0,0,0" VerticalAlignment="Center" RecognizesAccessKey="False"/>
          </StackPanel>
        </Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Util.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Util.Tabs" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Padding" Value="8,6,4,2"/><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Util.Tab" TargetType="RadioButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Margin" Value="0,0,4,4"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/><Setter Property="ContentTemplate" Value="{StaticResource Seg.Text}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="12,0"><StackPanel Orientation="Horizontal"><ContentPresenter VerticalAlignment="Center"/>
          <TextBlock x:Name="Count" Text="{DynamicResource Util.Count}" FontSize="{DynamicResource F.Caption}" FontWeight="Normal" Margin="6,0,0,0" VerticalAlignment="Center"/></StackPanel></Border>
        <Border Height="2" Margin="12,0" VerticalAlignment="Bottom" Background="{TemplateBinding BorderBrush}"/>
      </Grid>
      <ControlTemplate.Triggers><Trigger SourceName="Count" Property="Text" Value=""><Setter TargetName="Count" Property="Visibility" Value="Collapsed"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="Transparent"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Util.Body" TargetType="StackPanel"/>
  <Style x:Key="Util.Card" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Util.Group" TargetType="DockPanel"><Setter Property="Height" Value="36"/><Setter Property="Margin" Value="8,0"/></Style>
  <Style x:Key="Util.CardHead" TargetType="Border"><Setter Property="MinHeight" Value="48"/><Setter Property="Padding" Value="20,0,12,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/></Style>
  <Style x:Key="Util.Badge" TargetType="Border"><Setter Property="Height" Value="{DynamicResource F.Height.Chip}"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="8,0,0,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/></Style>
  <Style x:Key="Util.Badge.On" TargetType="Border" BasedOn="{StaticResource Util.Badge}"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Style>
  <!-- 설정 행: 이름은 왼쪽, 값은 오른쪽 끝. 카드의 첫 행은 위 선이 없다 -->
  <Style x:Key="Setting.Row" TargetType="Border"><Setter Property="MinHeight" Value="52"/><Setter Property="Padding" Value="20,8"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Setting.RowFirst" TargetType="Border" BasedOn="{StaticResource Setting.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Setting.Name" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="0,0,16,0"/></Style>
  <Style x:Key="Setting.Path" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Setting.Day" TargetType="CheckBox">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Width" Value="36"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 기능 켜고 끄기 한 줄 44. 카드 모서리에 닿는 줄은 그 요소의 자원 Setting.Corner로 모서리를 맞춘다 -->
  <CornerRadius x:Key="Setting.Corner">0</CornerRadius>
  <Style x:Key="Setting.Feature" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0"/><Setter Property="MinHeight" Value="44"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border x:Name="HitArea" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource Setting.Corner}" Padding="20,0">
        <DockPanel>
          <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
            <Grid><TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/><Border x:Name="Dash" Width="8" Height="2" Background="{DynamicResource B.OnAccent}" Visibility="Collapsed"/></Grid>
          </Border>
          <ContentPresenter Margin="12,0,0,0" VerticalAlignment="Center" HorizontalAlignment="Stretch" RecognizesAccessKey="False"/>
        </DockPanel>
      </Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="HitArea" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsChecked" Value="{x:Null}"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Dash" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsChecked" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.FeatureFirst" TargetType="CheckBox" BasedOn="{StaticResource Setting.Feature}"><Setter Property="BorderThickness" Value="0"/><Style.Triggers><Trigger Property="IsChecked" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></Trigger></Style.Triggers></Style>
  <!-- 이름표 없이 카드 폭을 다 쓰는 표(컬럼): 머리 32 · 줄 32, 줄 사이 선 1 -->
  <Style x:Key="Setting.Table" TargetType="StackPanel"><Setter Property="Margin" Value="0,4"/></Style>
  <Style x:Key="Setting.TableHead" TargetType="Border"><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="20,0"/></Style>
  <Style x:Key="Setting.TableRow" TargetType="Border"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Padding" Value="0,0,20,0"/><Setter Property="Focusable" Value="True"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.TableText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,0,8,0"/></Style>
  <Style x:Key="Setting.TableSub" TargetType="TextBlock" BasedOn="{StaticResource Setting.TableText}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/></Style>
  <Style x:Key="Setting.Grip" TargetType="Border"><Setter Property="Width" Value="20"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="SizeNS"/><Setter Property="Opacity" Value="0"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Border}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.DropLine" TargetType="Border"><Setter Property="Height" Value="2"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Setting.Tint" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="Padding" Value="5,0,9,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Style>
  <Style x:Key="Setting.TintBox" TargetType="Border"><Setter Property="Height" Value="20"/><Setter Property="Padding" Value="6,0"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Setting.Swatch" TargetType="Button">
    <Setter Property="Width" Value="28"/><Setter Property="Height" Value="28"/><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"/></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Setting.Swatch.On" TargetType="Button" BasedOn="{StaticResource Setting.Swatch}"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <Style x:Key="Setting.Notice" TargetType="Border"><Setter Property="Height" Value="40"/><Setter Property="Padding" Value="20,0,12,0"/><Setter Property="VerticalAlignment" Value="Bottom"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Card}"/></Style>
  <!-- 도움말: 키캡과 단축키 줄, 정보 -->
  <Style x:Key="Key.Cap" TargetType="Border"><Setter Property="Height" Value="24"/><Setter Property="MinWidth" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="Margin" Value="0,2,4,2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Strong}"/><Setter Property="BorderThickness" Value="1,1,1,2"/></Style>
  <Style x:Key="Key.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Key.Or" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="4,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Key.Row" TargetType="Border"><Setter Property="MinHeight" Value="40"/><Setter Property="Padding" Value="20,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Key.RowFirst" TargetType="Border" BasedOn="{StaticResource Key.Row}"><Setter Property="BorderThickness" Value="0"/></Style>
  <Style x:Key="Key.Hit" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Info.Logo" TargetType="Border"><Setter Property="Width" Value="40"/><Setter Property="Height" Value="40"/><Setter Property="CornerRadius" Value="8"/><Setter Property="Background" Value="{DynamicResource B.Text.Primary}"/></Style>
  <Style x:Key="Info.LogoText" TargetType="TextBlock" BasedOn="{StaticResource Shell.BrandLetter}"><Setter Property="FontSize" Value="22"/></Style>
  <Style x:Key="Info.Path" TargetType="Border"><Setter Property="Padding" Value="12,7"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Info.PathText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/></Style>
  <Style x:Key="Info.Number" TargetType="Border"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="CornerRadius" Value="12"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="VerticalAlignment" Value="Top"/></Style>
  <Style x:Key="Info.NumberText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.NoticeText" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="MaxHeight" Value="40"/><Setter Property="Margin" Value="0,2"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.NoticeUndo" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="4,0,0,0"/></Style>

</ResourceDictionary>
'@
    Document = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 작업계획서(디자인 README 8절 「작업계획서 모듈」). Doc.*는 docx와 같은 문서 색이라 파스텔과 상관없이 고정이다 -->
  <SolidColorBrush x:Key="Doc.Ink" Color="#111111"/>
  <SolidColorBrush x:Key="Doc.Frame" Color="#666666"/>
  <SolidColorBrush x:Key="Doc.Line" Color="#A6A6A6"/>
  <SolidColorBrush x:Key="Doc.Label" Color="#EEEEEE"/>
  <SolidColorBrush x:Key="Doc.StepHead" Color="#E8E8E8"/>
  <SolidColorBrush x:Key="Doc.StepNo" Color="#F2F2F2"/>
  <SolidColorBrush x:Key="Doc.StepName" Color="#6EADFF"/>
  <SolidColorBrush x:Key="Doc.Found" Color="#FFE27A"/>
  <SolidColorBrush x:Key="Doc.FoundNow" Color="#FFB340"/>
  <!-- 표의 고정 폭 열(배율 1 기준). 글자 크기를 바꾸면 Set-WtPlanColumns가 같은 비율로 바꾼다 -->
  <GridLength x:Key="Plan.Col.Label">88</GridLength>
  <GridLength x:Key="Plan.Col.Side">136</GridLength>
  <GridLength x:Key="Plan.Col.Sign">128</GridLength>
  <GridLength x:Key="Plan.Col.Step">52</GridLength>
  <GridLength x:Key="Plan.Col.Time">84</GridLength>
  <GridLength x:Key="Plan.Col.Who">94</GridLength>
  <Style x:Key="Plan.List" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="Margin" Value="8,0,8,8"/><Setter Property="ItemContainerStyle" Value="{DynamicResource Plan.ListRow}"/><Setter Property="ItemTemplate" Value="{DynamicResource Plan.ListItem}"/></Style>
  <Style x:Key="Plan.ListRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row.TwoLine}">
    <Setter Property="AutomationProperties.Name" Value="{Binding Name}"/><Setter Property="ToolTip" Value="{Binding Tip}"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True">
      <Setter Property="IsEnabled" Value="False"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="Arrow"/>
    </DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.ListItem">
    <Grid>
      <TextBlock x:Name="HeadText" Text="{Binding Title}" Style="{DynamicResource T.CaptionMuted}" Visibility="Collapsed" VerticalAlignment="Center"/>
      <StackPanel x:Name="BodyPanel">
        <TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
        <DockPanel>
          <TextBlock x:Name="StateIcon" DockPanel.Dock="Left" Text="{Binding Icon}" Style="{DynamicResource Plan.StateIcon}" Margin="0,0,4,0"/>
          <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
        </DockPanel>
      </StackPanel>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True"><Setter TargetName="HeadText" Property="Visibility" Value="Visible"/><Setter TargetName="BodyPanel" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Icon}" Value=""><Setter TargetName="StateIcon" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Faint}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Plan.StateIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Plan.StateIcon.Success" TargetType="TextBlock" BasedOn="{StaticResource Plan.StateIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Icon}"/></Style>
  <Style x:Key="Plan.Head" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Plan.FindRows" TargetType="StackPanel"><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <Style x:Key="Plan.HeadButtons" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.HeadStatus" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="12,0,0,0"/></Style>
  <!-- 문서: 칸(Plan.Slot) 하나 = 보는 단추(Plan.Cell) 또는 고치는 칸(Plan.Editor). 표 선은 줄(Plan.RowLine)의 위 선과 칸의 왼쪽 선이다 -->
  <Style x:Key="Plan.Paper" TargetType="Grid"><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Plan.Flow" TargetType="StackPanel"><Setter Property="Margin" Value="24,0,12,56"/></Style>
  <Style x:Key="Plan.Over" TargetType="Canvas"><Setter Property="Margin" Value="24,0,12,56"/></Style>
  <Style x:Key="Plan.NoSteps" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="Margin" Value="0,12"/></Style>
  <Style x:Key="Plan.Frame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{StaticResource Doc.Frame}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Plan.RowLine" TargetType="Border"><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="BorderThickness" Value="0,1,0,0"/></Style>
  <Style x:Key="Plan.Slot" TargetType="Border"><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.Label" TargetType="Border"><Setter Property="Background" Value="{StaticResource Doc.Label}"/><Setter Property="BorderBrush" Value="{StaticResource Doc.Line}"/><Setter Property="MinHeight" Value="30"/></Style>
  <Style x:Key="Plan.LabelSide" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.LabelPlain" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="Background" Value="Transparent"/></Style>
  <Style x:Key="Plan.StepHead" TargetType="Border" BasedOn="{StaticResource Plan.Label}"><Setter Property="Background" Value="{StaticResource Doc.StepHead}"/></Style>
  <Style x:Key="Plan.StepHeadSide" TargetType="Border" BasedOn="{StaticResource Plan.StepHead}"><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Plan.Text" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="LineStackingStrategy" Value="BlockLineHeight"/></Style>
  <Style x:Key="Plan.Code" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="LineHeight" Value="{DynamicResource F.Code.Dense.LineHeight}"/></Style>
  <Style x:Key="Plan.StepName" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="Foreground" Value="{StaticResource Doc.StepName}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/></Style>
  <Style x:Key="Plan.LabelText" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="0,5"/></Style>
  <Style x:Key="Plan.LabelTextPlain" TargetType="TextBlock" BasedOn="{StaticResource Plan.LabelText}"><Setter Property="FontWeight" Value="{DynamicResource F.Body.Weight}"/></Style>
  <Style x:Key="Plan.PaperTitle" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="FontSize" Value="{DynamicResource F.Display}"/><Setter Property="LineHeight" Value="{DynamicResource F.Display.LineHeight}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="6,8"/></Style>
  <Style x:Key="Plan.SectionTitle" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"><Setter Property="Margin" Value="0,8,0,6"/></Style>
  <!-- 자리표 · 빈칸의 바탕. 글자 바탕만 칠한다(인라인 코드와 같음) -->
  <!-- 찾은 자리: 옅은 바탕. 지금 자리는 진한 바탕 + 밑줄(색만으로 구별하지 않게) -->
  <Style x:Key="Plan.Run.Found" TargetType="Run"><Setter Property="Background" Value="{StaticResource Doc.Found}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/></Style>
  <Style x:Key="Plan.Run.FoundNow" TargetType="Run"><Setter Property="Background" Value="{StaticResource Doc.FoundNow}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="TextDecorations" Value="Underline"/></Style>
  <Style x:Key="Plan.Run.Chip" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Plan.Run.Blank" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <Style x:Key="Plan.Run.Site" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Neutral.Text}"/></Style>
  <Style x:Key="Plan.Run.Bad" TargetType="Run"><Setter Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Plan.Mark.Chip" TargetType="Border"><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Small}"/><Setter Property="Background" Value="{DynamicResource B.Fill.Selected.Nav}"/></Style>
  <Style x:Key="Plan.Mark.Blank" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Warning.Bg}"/></Style>
  <Style x:Key="Plan.Mark.Site" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/></Style>
  <Style x:Key="Plan.Mark.Bad" TargetType="Border" BasedOn="{StaticResource Plan.Mark.Chip}"><Setter Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/></Style>
  <Style x:Key="Plan.Cell" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/>
    <Setter Property="Background" Value="Transparent"/><Setter Property="Padding" Value="6,5"/><Setter Property="MinHeight" Value="30"/><Setter Property="Cursor" Value="IBeam"/>
    <Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="{TemplateBinding HorizontalContentAlignment}" VerticalAlignment="{TemplateBinding VerticalContentAlignment}" RecognizesAccessKey="False"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.CellInline" TargetType="Button" BasedOn="{StaticResource Plan.Cell}"><Setter Property="Padding" Value="2,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="24"/></Style>
  <!-- 읽기 전용 계획서: 누를 수 없으므로 올림 바탕 · 손 모양 · 포커스가 없다 -->
  <Style x:Key="Plan.CellLocked" TargetType="Button" BasedOn="{StaticResource Plan.Cell}"><Setter Property="Cursor" Value="Arrow"/><Setter Property="Focusable" Value="False"/><Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="Transparent"/></Trigger></Style.Triggers></Style>
  <Style x:Key="Plan.CellInlineLocked" TargetType="Button" BasedOn="{StaticResource Plan.CellLocked}"><Setter Property="Padding" Value="2,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="24"/></Style>
  <Style x:Key="Plan.KindText" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Plan.KindGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="Margin" Value="0,0,4,0"/></Style>
  <Style x:Key="Plan.Kind" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="Background" Value="Transparent"/>
    <Setter Property="MinHeight" Value="20"/><Setter Property="Padding" Value="2,0"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Background" Value="Transparent"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 고른 단계(단계 추가가 들어갈 자리). 오른쪽이 확인이어도 표에서 보인다 -->
  <Style x:Key="Plan.StepMark" TargetType="Border"><Setter Property="Width" Value="3"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/></Style>
  <Style x:Key="Plan.StepNo" TargetType="Button" BasedOn="{StaticResource Plan.Cell}">
    <Setter Property="Background" Value="{StaticResource Doc.StepNo}"/><Setter Property="Cursor" Value="Arrow"/><Setter Property="Padding" Value="0"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.StepNoLocked" TargetType="Button" BasedOn="{StaticResource Plan.CellLocked}"><Setter Property="Background" Value="{StaticResource Doc.StepNo}"/><Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{StaticResource Doc.StepNo}"/></Trigger></Style.Triggers></Style>
  <Style x:Key="Plan.PhaseGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="8"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,-6,0"/></Style>
  <Style x:Key="Plan.Phase" TargetType="Button" BasedOn="{StaticResource Plan.Cell}">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="Padding" Value="4,0"/><Setter Property="MinHeight" Value="20"/><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <!-- 올리거나 포커스를 주면 바탕과 펼침 표시가 보인다. 표시는 자리를 차지하지 않는다(글이 움직이지 않게 바탕만 오른쪽으로 넓다) -->
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Grid>
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Margin="0,0,-8,0"/>
      <Border Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
      <TextBlock x:Name="Chevron" Text="&#xE70D;" Style="{StaticResource Plan.PhaseGlyph}" Visibility="Hidden"/>
    </Grid><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Chevron" Property="Visibility" Value="Visible"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Chevron" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.PhaseLocked" TargetType="Button" BasedOn="{StaticResource Plan.Phase}"><Setter Property="Cursor" Value="Arrow"/><Setter Property="Focusable" Value="False"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <DataTemplate x:Key="Plan.SignTable">
    <Border Style="{DynamicResource Plan.Frame}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Sign}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Sign}"/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
        <TextBlock Grid.RowSpan="2" Text="작업계획서" Style="{DynamicResource Plan.PaperTitle}"/>
        <Border Grid.Column="1" Style="{DynamicResource Plan.LabelSide}"><TextBlock Text="담당자" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border Grid.Column="2" Style="{DynamicResource Plan.LabelSide}"><TextBlock Text="PM" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border Grid.Row="1" Grid.Column="1" Style="{DynamicResource Plan.Slot}" BorderThickness="1,1,0,0" MinHeight="30"/>
        <Border Grid.Row="1" Grid.Column="2" Style="{DynamicResource Plan.Slot}" BorderThickness="1,1,0,0"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.Row4">
    <Border x:Name="Line" Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Side}"/></Grid.ColumnDefinitions>
        <Border Style="{DynamicResource Plan.Label}"><TextBlock x:Name="L1" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border x:Name="S1" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
        <Border Grid.Column="2" Style="{DynamicResource Plan.LabelSide}"><TextBlock x:Name="L2" Style="{DynamicResource Plan.LabelText}"/></Border>
        <Border x:Name="S2" Grid.Column="3" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.Row2">
    <Border x:Name="Line" Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Label}"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border Style="{DynamicResource Plan.LabelPlain}"><TextBlock x:Name="L1" Style="{DynamicResource Plan.LabelTextPlain}"/></Border>
        <Border x:Name="S1" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <DataTemplate x:Key="Plan.KindRow">
    <WrapPanel Margin="4,5" VerticalAlignment="Center">
      <ToggleButton x:Name="K1" Style="{DynamicResource Plan.Kind}"/><ToggleButton x:Name="K2" Style="{DynamicResource Plan.Kind}"/><ToggleButton x:Name="K3" Style="{DynamicResource Plan.Kind}" Margin="0,0,4,0"/>
      <Border x:Name="KindSlot"/>
      <TextBlock Text="/" Style="{DynamicResource Plan.KindText}" Margin="8,0,12,0"/><TextBlock Text="작업 번호:" Style="{DynamicResource Plan.KindText}" Margin="0,0,4,0"/><Border x:Name="NumberSlot"/>
      <TextBlock Text="/" Style="{DynamicResource Plan.KindText}" Margin="8,0,12,0"/><TextBlock Text="계획" Style="{DynamicResource Plan.KindText}" Margin="0,0,4,0"/><Border x:Name="VersionSlot"/>
    </WrapPanel>
  </DataTemplate>
  <DataTemplate x:Key="Plan.StepHeadRow">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Step}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Time}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Who}"/></Grid.ColumnDefinitions>
      <Border Style="{DynamicResource Plan.StepHead}"><TextBlock Text="단계" Style="{DynamicResource Plan.LabelText}"/></Border>
      <Border Grid.Column="1" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Style="{DynamicResource Plan.LabelText}"><Run Text="예정 구간"/><LineBreak/><Run Text="소요"/></TextBlock></Border>
      <Border Grid.Column="2" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Text="상세 작업 내용 및 정상 확인" Style="{DynamicResource Plan.LabelText}"/></Border>
      <Border Grid.Column="3" Style="{DynamicResource Plan.StepHeadSide}"><TextBlock Text="담당" Style="{DynamicResource Plan.LabelText}"/></Border>
    </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Plan.StepRow">
    <Border Style="{DynamicResource Plan.RowLine}">
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="{DynamicResource Plan.Col.Step}"/><ColumnDefinition Width="{DynamicResource Plan.Col.Time}"/><ColumnDefinition Width="*"/><ColumnDefinition Width="{DynamicResource Plan.Col.Who}"/></Grid.ColumnDefinitions>
        <Button x:Name="No" Style="{DynamicResource Plan.StepNo}"/>
        <Border x:Name="Mark" Style="{DynamicResource Plan.StepMark}"/>
        <StackPanel VerticalAlignment="Center" Margin="0,5">
          <TextBlock x:Name="Number" Style="{DynamicResource Plan.Text}" TextAlignment="Center" IsHitTestVisible="False"/>
          <Button x:Name="Phase" Style="{DynamicResource Plan.Phase}"/>
        </StackPanel>
        <Border x:Name="Time" Grid.Column="1" Style="{DynamicResource Plan.Slot}"/>
        <Border x:Name="Body" Grid.Column="2" Style="{DynamicResource Plan.Slot}"/>
        <Border x:Name="Who" Grid.Column="3" Style="{DynamicResource Plan.Slot}"/>
      </Grid>
    </Border>
  </DataTemplate>
  <!-- 고치는 칸: 자리표 바탕(Marks)은 글 뒤의 같은 자리에 그린다. 글 시작은 보는 칸과 같다(글 상자 안쪽 2 + 4) -->
  <Style x:Key="Plan.Box" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Foreground" Value="{StaticResource Doc.Ink}"/><Setter Property="CaretBrush" Value="{StaticResource Doc.Ink}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Body.LineHeight}"/><Setter Property="Padding" Value="4,5"/><Setter Property="MinHeight" Value="30"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="TextBox"><Border Background="{TemplateBinding Background}"><ScrollViewer x:Name="PART_ContentHost" Focusable="False" VerticalAlignment="{TemplateBinding VerticalContentAlignment}"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.BoxOne" TargetType="TextBox" BasedOn="{StaticResource Plan.Box}"><Setter Property="AcceptsReturn" Value="False"/></Style>
  <Style x:Key="Plan.BoxInline" TargetType="TextBox" BasedOn="{StaticResource Plan.BoxOne}"><Setter Property="Padding" Value="0"/><Setter Property="MinHeight" Value="20"/><Setter Property="MinWidth" Value="72"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Plan.EditFrame" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <Style x:Key="Plan.EditFrame.Error" TargetType="Border"><Setter Property="Background" Value="{DynamicResource B.Bg.Surface}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/><Setter Property="BorderThickness" Value="2"/></Style>
  <!-- 다음에 열 글 칸을 미리 두는 자리. 보이지 않고 누르기 · Tab도 닿지 않지만 배치는 된다(배치된 글 칸이라야 입력기가 바로 붙는다) -->
  <Style x:Key="Plan.Spare" TargetType="Canvas"><Setter Property="Width" Value="0"/><Setter Property="Height" Value="0"/><Setter Property="Opacity" Value="0"/><Setter Property="ClipToBounds" Value="True"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="KeyboardNavigation.TabNavigation" Value="None"/><Setter Property="KeyboardNavigation.ControlTabNavigation" Value="None"/><Setter Property="KeyboardNavigation.DirectionalNavigation" Value="None"/></Style>
  <!-- 고치는 칸이 비었을 때의 예시 글자. 글을 치면(조합 중 포함) 사라진다. 글이 아니라 저장 · 문서에 들어가지 않는다 -->
  <Style x:Key="Plan.Hint" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="6,0"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/>
    <Style.Triggers><DataTrigger Binding="{Binding Text.Length, ElementName=Box}" Value="0"><Setter Property="Visibility" Value="Visible"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.Editor">
    <Grid>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame}"/>
      <Canvas x:Name="Marks" IsHitTestVisible="False"/>
      <TextBox x:Name="Box" Style="{DynamicResource Plan.Box}"/>
      <TextBlock x:Name="Hint" Style="{StaticResource Plan.Hint}"/>
    </Grid>
  </DataTemplate>
  <!-- 작업 일자: 글 + 요일, 오른쪽에 오류(아이콘 + 한 줄) · 달력. 오류도 같은 줄이라 표가 밀리지 않는다 -->
  <Style x:Key="Plan.DateError" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Plan.DateButton" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.DateGlyph" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/></Style>
  <Style x:Key="Plan.DateWeekday" TargetType="TextBlock" BasedOn="{StaticResource Plan.Text}"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <DataTemplate x:Key="Plan.DateEditor">
    <Grid>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame}"/>
      <Grid>
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBox x:Name="Box" Style="{DynamicResource Plan.BoxOne}" TextWrapping="NoWrap" MaxWidth="160"/>
        <TextBlock x:Name="Hint" Grid.ColumnSpan="3" Style="{StaticResource Plan.Hint}"/>
        <TextBlock x:Name="Weekday" Grid.Column="1" Style="{DynamicResource Plan.DateWeekday}"/>
        <DockPanel x:Name="Side" Grid.Column="2" HorizontalAlignment="Right" VerticalAlignment="Center" Visibility="Collapsed" Margin="8,0,0,0">
          <TextBlock DockPanel.Dock="Left" Text="&#xEB90;" Style="{DynamicResource Plan.StateIcon}"/><TextBlock x:Name="Error" Style="{DynamicResource Plan.DateError}"/>
        </DockPanel>
        <Button x:Name="Pick" Grid.Column="3" Style="{DynamicResource Plan.DateButton}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Text="&#xE787;" Style="{DynamicResource Plan.DateGlyph}"/></Button>
      </Grid>
      <Popup x:Name="Picker" StaysOpen="False" AllowsTransparency="True" Placement="Bottom" PopupAnimation="None"/>
    </Grid>
  </DataTemplate>
  <DataTemplate x:Key="Plan.DateView">
    <Grid>
      <Button x:Name="View" Style="{DynamicResource Plan.Cell}"><TextBlock x:Name="Text" Style="{DynamicResource Plan.Text}" TextWrapping="NoWrap"/></Button>
      <Border x:Name="Frame" Style="{DynamicResource Plan.EditFrame.Error}" Background="Transparent" IsHitTestVisible="False" Visibility="Collapsed"/>
      <StackPanel x:Name="Side" Orientation="Horizontal" HorizontalAlignment="Right" VerticalAlignment="Center" IsHitTestVisible="False" Visibility="Collapsed" Margin="0,0,10,0">
        <TextBlock Text="&#xEB90;" Style="{DynamicResource Plan.StateIcon}"/><TextBlock x:Name="Error" Style="{DynamicResource Plan.DateError}"/>
      </StackPanel>
    </Grid>
  </DataTemplate>
  <!-- 단계 다루기: 왼쪽 여백의 손잡이 · 줄 사이 + · 넣을 자리 선. 문서 위 캔버스에 하나씩만 두고 옮겨 다닌다 -->
  <Style x:Key="Plan.Grip" TargetType="Thumb">
    <Setter Property="Width" Value="20"/><Setter Property="Height" Value="28"/><Setter Property="Cursor" Value="SizeNS"/><Setter Property="Focusable" Value="False"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Thumb">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}">
        <UniformGrid Columns="2" Rows="3" Width="12" Height="18" HorizontalAlignment="Center" VerticalAlignment="Center">
          <Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/>
          <Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/><Ellipse Width="3" Height="3" Fill="{DynamicResource B.Text.Secondary}"/>
        </UniformGrid>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger><Trigger Property="IsDragging" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.Plus" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="Content" Value="&#xE710;"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Focusable" Value="False"/><Setter Property="ClickMode" Value="Press"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.OnAccent}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.InsertLine" TargetType="Border"><Setter Property="Height" Value="2"/><Setter Property="Background" Value="{DynamicResource B.Accent}"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- @ 메뉴: 메뉴(7절)와 같은 줄. 오른쪽에 단계 번호 · 넣을 값. 첫 고정 항목 위에 구분선 -->
  <Style x:Key="Plan.Suggest" TargetType="Border" BasedOn="{StaticResource Memo.Suggest}"><Setter Property="MinWidth" Value="300"/></Style>
  <DataTemplate x:Key="Plan.SuggestItem">
    <DockPanel><TextBlock DockPanel.Dock="Right" Text="{Binding Note}" Style="{DynamicResource T.CaptionMuted}" Margin="12,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap"/><TextBlock Text="{Binding Label}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
  </DataTemplate>
  <Style x:Key="Plan.SuggestRow" TargetType="ListBoxItem">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/><Setter Property="Padding" Value="12,0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Focusable" Value="False"/><Setter Property="Cursor" Value="Hand"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Label}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <StackPanel><Border x:Name="Line" Height="1" Margin="8,4" Background="{DynamicResource B.Border.Muted}" Visibility="Collapsed"/>
        <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" MinHeight="{TemplateBinding MinHeight}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center"/></Border></StackPanel>
      <ControlTemplate.Triggers><DataTrigger Binding="{Binding Line}" Value="True"><Setter TargetName="Line" Property="Visibility" Value="Visible"/></DataTrigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger><Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Plan.SuggestList" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="ItemContainerStyle" Value="{StaticResource Plan.SuggestRow}"/><Setter Property="ItemTemplate" Value="{StaticResource Plan.SuggestItem}"/><Setter Property="MaxHeight" Value="336"/></Style>
  <Style x:Key="Plan.SideTabs" TargetType="Border" BasedOn="{StaticResource Page.Switch}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.SideTab" TargetType="RadioButton" BasedOn="{StaticResource Page.SwitchItem}"><Setter Property="ContentTemplate" Value="{x:Null}"/></Style>
  <Style x:Key="Plan.SideTabCount" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="6,0,0,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="Plan.Checks" TargetType="StackPanel"><Setter Property="Margin" Value="16,0,16,16"/></Style>
  <Style x:Key="Plan.CheckLine" TargetType="Border"><Setter Property="Height" Value="1"/><Setter Property="Margin" Value="0,8"/><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/></Style>
  <Style x:Key="Plan.CheckHead" TargetType="DockPanel"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Plan.CheckIcon" TargetType="TextBlock" BasedOn="{StaticResource T.Icon}"><Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Icon}"/></Style>
  <Style x:Key="Plan.CheckIcon.warning" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Icon}"/></Style>
  <Style x:Key="Plan.CheckIcon.error" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckIcon}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Icon}"/></Style>
  <Style x:Key="Plan.CheckTitle" TargetType="TextBlock" BasedOn="{StaticResource T.H2}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/></Style>
  <Style x:Key="Plan.CheckCount" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <Style x:Key="Plan.CheckNote" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Margin" Value="22,6,0,6"/></Style>
  <Style x:Key="Plan.CheckRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="14,0,-8,0"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <DataTemplate x:Key="Plan.CheckRowBody">
    <Grid>
      <Button x:Name="Row" Style="{DynamicResource Plan.CheckRow}">
        <DockPanel><TextBlock x:Name="Place" DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" MinWidth="48" VerticalAlignment="Center" TextWrapping="NoWrap"/><TextBlock x:Name="Text" Style="{DynamicResource T.Body}" Margin="8,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/></DockPanel>
      </Button>
      <Button x:Name="Allow" Style="{DynamicResource Plan.CheckAllow}" Content="괜찮음"/>
    </Grid>
  </DataTemplate>
  <!-- 줄에 올리거나 줄 · 이 단추에 포커스가 있을 때만 보인다. 자리를 잡아 두어 나타날 때 줄이 흔들리지 않는다 -->
  <Style x:Key="Plan.CheckAllow" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="HorizontalAlignment" Value="Right"/><Setter Property="Margin" Value="0,0,-8,0"/><Setter Property="Padding" Value="8,0"/><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/><Setter Property="Opacity" Value="0"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding IsMouseOver, RelativeSource={RelativeSource AncestorType=Grid}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
      <DataTrigger Binding="{Binding IsKeyboardFocusWithin, RelativeSource={RelativeSource AncestorType=Grid}}" Value="True"><Setter Property="Opacity" Value="1"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Plan.CheckAll" TargetType="Button" BasedOn="{StaticResource Btn}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Margin" Value="22,4,0,4"/></Style>
  <Style x:Key="Plan.CheckMore" TargetType="Button" BasedOn="{StaticResource Btn.Link}"><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="14,0,0,0"/></Style>
  <Style x:Key="Plan.BuildTitle" TargetType="TextBlock" BasedOn="{StaticResource Plan.CheckTitle}"><Setter Property="Margin" Value="0,6"/></Style>
  <Style x:Key="Plan.BuildRow" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/><Setter Property="Margin" Value="-12,0"/><Setter Property="Padding" Value="12,6"/><Setter Property="Background" Value="Transparent"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Plan.Outline" TargetType="ListBox" BasedOn="{StaticResource List}"><Setter Property="Margin" Value="8,0,8,8"/><Setter Property="ItemContainerStyle" Value="{DynamicResource Plan.OutlineRow}"/><Setter Property="ItemTemplate" Value="{DynamicResource Plan.OutlineItem}"/></Style>
  <Style x:Key="Plan.OutlineRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Padding" Value="8,0"/><Setter Property="BorderThickness" Value="0"/><Setter Property="AutomationProperties.Name" Value="{Binding Name}"/>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True"><Setter Property="IsEnabled" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="Cursor" Value="Arrow"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Plan.OutlineItem">
    <Grid>
      <TextBlock x:Name="HeadText" Text="{Binding Title}" Style="{DynamicResource T.CaptionMuted}" Margin="4,0,0,0" VerticalAlignment="Center" Visibility="Collapsed"/>
      <DockPanel x:Name="BodyPanel"><TextBlock DockPanel.Dock="Left" Text="{Binding Number}" Style="{DynamicResource T.CaptionMuted}" MinWidth="20" TextAlignment="Right" VerticalAlignment="Center"/><TextBlock x:Name="TitleText" Text="{Binding Title}" Style="{DynamicResource T.Body}" Margin="8,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Title}"/></DockPanel>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsHead}" Value="True"><Setter TargetName="HeadText" Property="Visibility" Value="Visible"/><Setter TargetName="BodyPanel" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Faint}" Value="True"><Setter TargetName="TitleText" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
</ResourceDictionary>
'@
    Ledger = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 스크롤 막대 자리 12를 늘 비워 두는 목록: 줄 수가 바뀌어 막대가 생기고 없어져도 오른쪽 끝의 숫자와 단추가 움직이지 않는다 -->
  <Style x:Key="List.Steady" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBox">
      <ScrollViewer x:Name="Scroll" Focusable="False" CanContentScroll="True" Padding="0,0,12,0" HorizontalScrollBarVisibility="Disabled" VerticalScrollBarVisibility="Auto"><ItemsPresenter/></ScrollViewer>
      <ControlTemplate.Triggers><DataTrigger Binding="{Binding ComputedVerticalScrollBarVisibility, ElementName=Scroll}" Value="Visible"><Setter TargetName="Scroll" Property="Padding" Value="0"/></DataTrigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>

  <!-- 공유폴더 대장(디자인 8절). 왼쪽 목록: 도메인 이름 줄(접기 + 가져오기)과 공유폴더 줄을 한 목록에 섞는다 -->
  <Style x:Key="Share.Fold" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="3,0,6,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid Background="Transparent"><Border Margin="0,6,0,2" Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border></Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Fetch" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Width" Value="24"/><Setter Property="Height" Value="24"/><Setter Property="Margin" Value="4,0,7,2"/><Setter Property="VerticalAlignment" Value="Bottom"/></Style>
  <DataTemplate x:Key="Share.Head">
    <DockPanel Height="{DynamicResource F.Height.Control}">
      <Button x:Name="Fetch" DockPanel.Dock="Right" Style="{DynamicResource Share.Fetch}" Tag="fetch" ToolTip="{Binding FetchTip}" AutomationProperties.Name="{Binding FetchName}"><TextBlock Style="{DynamicResource T.Icon}" FontSize="14" Text="&#xE895;"/></Button>
      <Button x:Name="Fold" Style="{DynamicResource Share.Fold}" Tag="fold" AutomationProperties.Name="{Binding Name}">
        <DockPanel>
          <TextBlock x:Name="Mark" DockPanel.Dock="Left" Style="{DynamicResource T.Icon}" FontSize="10" Width="10" Margin="0,0,3,0" Foreground="{DynamicResource B.Text.Secondary}" Text="&#xE70D;"/>
          <TextBlock x:Name="Count" DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Center" Margin="6,0,0,0" Text="{Binding Count}" Visibility="Collapsed"/>
          <TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" TextWrapping="NoWrap" Text="{Binding Title}"/>
          <TextBlock Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="6,0,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Sub}"/>
        </DockPanel>
      </Button>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Shut}" Value="True"><Setter TargetName="Mark" Property="Text" Value="&#xE76C;"/><Setter TargetName="Count" Property="Visibility" Value="Visible"/></DataTrigger>
      <DataTrigger Binding="{Binding Count}" Value="0"><Setter TargetName="Mark" Property="Visibility" Value="Hidden"/><Setter TargetName="Count" Property="Visibility" Value="Collapsed"/><Setter TargetName="Fold" Property="IsEnabled" Value="False"/></DataTrigger>
      <DataTrigger Binding="{Binding Here}" Value="True"><Setter TargetName="Fold" Property="Background" Value="{DynamicResource B.Bg.Selected}"/></DataTrigger>
      <DataTrigger Binding="{Binding Domain}" Value=""><Setter TargetName="Fetch" Property="Visibility" Value="Hidden"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Share.Item">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" Typography.NumeralAlignment="Tabular" VerticalAlignment="Center" Margin="4,0,0,0" Text="{Binding Usage}"/>
      <TextBlock x:Name="Warn" DockPanel.Dock="Right" Style="{DynamicResource T.Icon}" FontSize="12" Foreground="{DynamicResource B.Status.Warning.Icon}" Text="&#xE814;" Margin="8,0,0,0" Visibility="Collapsed"/>
      <TextBlock Style="{DynamicResource T.Body}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Title}"/>
    </DockPanel>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Warn}" Value="True"><Setter TargetName="Warn" Property="Visibility" Value="Visible"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Share.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Background" Value="Transparent"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Margin" Value="4,0,0,0"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Name}"/><Setter Property="ToolTip" Value="{Binding Tip}"/><Setter Property="ContentTemplate" Value="{StaticResource Share.Item}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><DataTrigger Binding="{Binding IsHead}" Value="True">
      <Setter Property="ContentTemplate" Value="{StaticResource Share.Head}"/><Setter Property="Focusable" Value="False"/><Setter Property="Background" Value="Transparent"/><Setter Property="Margin" Value="0"/><Setter Property="Padding" Value="0"/><Setter Property="Cursor" Value="Arrow"/>
    </DataTrigger></Style.Triggers>
  </Style>
  <Style x:Key="Share.List" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="Margin" Value="4,4,0,8"/><Setter Property="ItemContainerStyle" Value="{StaticResource Share.Row}"/></Style>
  <Style x:Key="Share.FindRow" TargetType="DockPanel"><Setter Property="Margin" Value="12,0,8,0"/></Style>

  <!-- 머리와 정보: 누르면 복사하는 값. Share.Copy는 아이콘이 늘 보이고 Share.CopyValue는 올렸을 때 보인다. 복사하면 2초 동안 체크(ItemStatus) -->
  <Style x:Key="Share.Copy" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="6,0"/><Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers><Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Share.CopyValue" TargetType="Button" BasedOn="{StaticResource Share.Copy}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="MinHeight" Value="20"/><Setter Property="Margin" Value="-6,0"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><DockPanel>
        <TextBlock x:Name="Mark" DockPanel.Dock="Right" Text="&#xE8C8;" FontFamily="{DynamicResource Font.Icon}" FontSize="14" Margin="8,0,0,0" VerticalAlignment="Center" Visibility="Hidden"/>
        <TextBlock Text="{Binding Content, RelativeSource={RelativeSource TemplatedParent}}" LineHeight="{DynamicResource F.Body.LineHeight}" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
        <Trigger Property="AutomationProperties.ItemStatus" Value="복사함"><Setter TargetName="Mark" Property="Visibility" Value="Visible"/><Setter TargetName="Mark" Property="Text" Value="&#xE73E;"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Head.Row" TargetType="DockPanel"><Setter Property="Height" Value="{DynamicResource F.Height.Header}"/><Setter Property="Margin" Value="24,0,16,0"/></Style>
  <!-- 권한 그룹 한 줄: 누르면 그 그룹의 구성원만. 고른 줄(.On)은 선택 바탕 + 막대 -->
  <Style x:Key="Share.Group" TargetType="Button" BasedOn="{StaticResource Btn.Flat}">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="MinHeight" Value="36"/><Setter Property="Padding" Value="12,0"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="0,0,0,1" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{TemplateBinding Tag}"/></Grid>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Share.Group.On" TargetType="Button" BasedOn="{StaticResource Share.Group}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="Tag" Value="{DynamicResource B.Accent}"/>
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Share.Group.Item">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto" MinWidth="64" SharedSizeGroup="ShareRight"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <TextBlock Style="{DynamicResource T.Body}" TextWrapping="NoWrap" Text="{Binding Label}"/>
      <TextBlock Grid.Column="1" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="12,0" Text="{Binding Name}"/>
      <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" Typography.NumeralAlignment="Tabular" Text="{Binding CountText}"/>
    </Grid>
  </DataTemplate>
  <!-- 구성원 표. 줄 전체의 바탕은 비활성 계정(연회색)이 두 권한에 모두 속함(연노랑)보다 먼저이고, 고른 줄은 늘 선택 바탕 + 막대다. 뒤에 적은 것이 이긴다 -->
  <DataTemplate x:Key="Share.Member.Item">
    <Grid>
      <Grid.ColumnDefinitions><ColumnDefinition Width="13*"/><ColumnDefinition Width="13*"/><ColumnDefinition Width="17*"/><ColumnDefinition Width="88"/></Grid.ColumnDefinitions>
      <TextBlock x:Name="Main" Style="{DynamicResource Table.Cell}" Text="{Binding Name}"/>
      <TextBlock x:Name="Account" Grid.Column="1" Style="{DynamicResource Table.CellSub}" Text="{Binding Account}"/>
      <TextBlock x:Name="Dept" Grid.Column="2" Style="{DynamicResource Table.CellSub}" Text="{Binding Dept}"/>
      <TextBlock x:Name="Right" Grid.Column="3" Style="{DynamicResource Table.CellSub}" Text="읽기"/>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Right}" Value="w"><Setter TargetName="Right" Property="Text" Value="읽기/쓰기"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="False"/><Condition Binding="{Binding Enabled}" Value="True"/></MultiDataTrigger.Conditions>
        <Setter TargetName="Main" Property="ToolTip" Value="{Binding Name}"/><Setter TargetName="Account" Property="ToolTip" Value="{Binding Account}"/><Setter TargetName="Dept" Property="ToolTip" Value="{Binding Dept}"/>
      </MultiDataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Share.Member.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Padding" Value="0"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/><Setter Property="AutomationProperties.Name" Value="{Binding Name}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Both}" Value="True"><Setter Property="Background" Value="{DynamicResource B.Tint.Both.Row}"/><Setter Property="ToolTip" Value="읽기/쓰기, 읽기 두 그룹에 모두 속함"/><Setter Property="AutomationProperties.HelpText" Value="읽기/쓰기, 읽기 두 그룹에 모두 속함"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="True"/><Condition Binding="{Binding IsMouseOver, RelativeSource={RelativeSource Self}}" Value="True"/></MultiDataTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Tint.Both}"/></MultiDataTrigger>
      <DataTrigger Binding="{Binding Enabled}" Value="False"><Setter Property="Background" Value="{DynamicResource B.Tint.Off.Row}"/><Setter Property="ToolTip" Value="비활성 계정"/><Setter Property="AutomationProperties.HelpText" Value="비활성 계정"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Both}" Value="True"/><Condition Binding="{Binding Enabled}" Value="False"/></MultiDataTrigger.Conditions>
        <Setter Property="ToolTip" Value="비활성 계정&#10;읽기/쓰기, 읽기 두 그룹에 모두 속함"/><Setter Property="AutomationProperties.HelpText" Value="비활성 계정, 읽기/쓰기와 읽기 두 그룹에 모두 속함"/></MultiDataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Enabled}" Value="False"/><Condition Binding="{Binding IsMouseOver, RelativeSource={RelativeSource Self}}" Value="True"/></MultiDataTrigger.Conditions><Setter Property="Background" Value="{DynamicResource B.Tint.Off}"/></MultiDataTrigger>
      <Trigger Property="IsSelected" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Share.Members" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="ItemContainerStyle" Value="{StaticResource Share.Member.Row}"/><Setter Property="ItemTemplate" Value="{StaticResource Share.Member.Item}"/></Style>
  <!-- 오른쪽: 정보, 용량, 비고, 변경 이력 또는 고른 구성원 -->
  <Style x:Key="Share.Side" TargetType="Border"><Setter Property="Width" Value="321"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="1,0,0,0"/></Style>
  <Style x:Key="Share.InfoLabel" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="Width" Value="72"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/></Style>
  <Style x:Key="Share.InfoRow" TargetType="DockPanel"><Setter Property="MinHeight" Value="28"/></Style>
  <!-- 글자 뒤만 칠하는 표시: 비활성, 두 권한에 모두 속함 -->
  <Style x:Key="Share.Tint" TargetType="Border" BasedOn="{StaticResource Tint.Due}"><Setter Property="Height" Value="20"/><Setter Property="Background" Value="{DynamicResource B.Tint.Both}"/></Style>
  <Style x:Key="Share.Tint.Off" TargetType="Border" BasedOn="{StaticResource Share.Tint}"><Setter Property="Background" Value="{DynamicResource B.Tint.Off}"/></Style>
  <Style x:Key="Share.Meter" TargetType="ProgressBar" BasedOn="{StaticResource Meter}"><Setter Property="Background" Value="{DynamicResource B.Border.Muted}"/><Setter Property="Margin" Value="0,6,0,8"/></Style>
  <Style x:Key="Share.Log" TargetType="Button" BasedOn="{StaticResource Fly.Item}"><Setter Property="MinHeight" Value="28"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="-8,0"/></Style>
  <Style x:Key="Share.Own" TargetType="Button" BasedOn="{StaticResource Fly.Item}"><Setter Property="Margin" Value="-12,0"/></Style>
  <Style x:Key="Share.Own.On" TargetType="Button" BasedOn="{StaticResource Fly.Item.On}"><Setter Property="Margin" Value="-12,0"/></Style>

  <!-- 바뀐 것 한 줄: 기호, 이름, 앞 → 뒤. 더한 줄과 뺀 줄만 바탕을 칠한다(기호가 함께 있다). 변경 이력이 쓴다 -->
  <Style x:Key="Diff.Op" TargetType="TextBlock" BasedOn="{StaticResource T.Body}"><Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="TextAlignment" Value="Center"/></Style>
  <DataTemplate x:Key="Diff.Item">
    <Grid>
      <Border x:Name="Head" Height="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1" Visibility="Collapsed">
        <DockPanel><TextBlock DockPanel.Dock="Right" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Typography.NumeralAlignment="Tabular" Text="{Binding Note}"/><TextBlock Style="{DynamicResource T.Strong}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Label}"/></DockPanel>
      </Border>
      <Border x:Name="Line" MinHeight="28" Padding="0,4">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="16"/><ColumnDefinition Width="128"/><ColumnDefinition/></Grid.ColumnDefinitions>
          <TextBlock x:Name="Op" Style="{DynamicResource Diff.Op}" Text="{Binding Op}"/>
          <TextBlock x:Name="Label" Grid.Column="1" Style="{DynamicResource T.Body}" Margin="8,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Label}" ToolTip="{Binding Label}"/>
          <TextBlock Grid.Column="2" Style="{DynamicResource T.Body}"><Run x:Name="Was" Foreground="{DynamicResource B.Text.Tertiary}" Text="{Binding Before, Mode=OneWay}"/><Run Foreground="{DynamicResource B.Text.Tertiary}" Text="{Binding Arrow, Mode=OneWay}"/><Run Text="{Binding After, Mode=OneWay}"/></TextBlock>
        </Grid>
      </Border>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Head}" Value="True"><Setter TargetName="Head" Property="Visibility" Value="Visible"/><Setter TargetName="Line" Property="Visibility" Value="Collapsed"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="+"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/><Setter TargetName="Label" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="−"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Label" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="~"><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Diff.List" TargetType="ItemsControl" BasedOn="{StaticResource Fly.Checks}"><Setter Property="Focusable" Value="False"/><Setter Property="ItemTemplate" Value="{StaticResource Diff.Item}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ItemsControl"><ScrollViewer CanContentScroll="True" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False" Padding="20,8,16,12"><ItemsPresenter/></ScrollViewer></ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diff.Frame" TargetType="Border"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/></Style>
  <Style x:Key="Diff.Left" TargetType="Border"><Setter Property="Width" Value="272"/><Setter Property="Padding" Value="4"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,1,0"/></Style>
  <!-- 이력 목록: 두 줄(제목, 때와 한 일). 맨 아래 최초 생성 줄에는 날짜 편집이 있다 -->
  <Style x:Key="Diff.LogRow" TargetType="ListBoxItem" BasedOn="{StaticResource Fly.Row}">
    <Setter Property="Focusable" Value="True"/><Setter Property="MinHeight" Value="{DynamicResource F.Height.Row2}"/><Setter Property="HorizontalContentAlignment" Value="Stretch"/><Setter Property="AutomationProperties.Name" Value="{Binding Title}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem">
      <Grid><Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Center"/></Border>
        <Border x:Name="Bar" Width="3" Height="16" CornerRadius="1.5" HorizontalAlignment="Left" VerticalAlignment="Center" Background="{DynamicResource B.Accent}" Visibility="Collapsed"/></Grid>
      <ControlTemplate.Triggers><Trigger Property="IsSelected" Value="True"><Setter TargetName="Bar" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <Style x:Key="Diff.Log" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="Padding" Value="0"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/><Setter Property="VirtualizingPanel.ScrollUnit" Value="Pixel"/><Setter Property="ItemContainerStyle" Value="{StaticResource Diff.LogRow}"/>
    <Setter Property="ItemTemplate"><Setter.Value><DataTemplate>
      <DockPanel>
        <Button x:Name="Edit" DockPanel.Dock="Right" Style="{DynamicResource Checklist.ActionLink}" Tag="born" Content="날짜 편집" Margin="8,0,-4,0" Visibility="Collapsed"/>
        <StackPanel><TextBlock Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding Title}"/>
          <TextBlock Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Typography.NumeralAlignment="Tabular" Text="{Binding Sub}"/></StackPanel>
      </DockPanel>
      <DataTemplate.Triggers><DataTrigger Binding="{Binding Born}" Value="True"><Setter TargetName="Edit" Property="Visibility" Value="Visible"/></DataTrigger>
        <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Born}" Value="True"/><Condition Binding="{Binding IsSelected, RelativeSource={RelativeSource AncestorType=ListBoxItem}}" Value="True"/></MultiDataTrigger.Conditions><Setter TargetName="Edit" Property="Visibility" Value="Collapsed"/></MultiDataTrigger></DataTemplate.Triggers>
    </DataTemplate></Setter.Value></Setter>
  </Style>

  <!-- AD에서 가져오기: 명령어, 결과를 넣는 자리, 바뀌는 것. 줄은 종류(Kind)마다 틀과 높이가 정해져 있고 보이는 줄만 만든다. 켜고 끈 상태는 묶음이 같이 쓰는 State.Tag에 있다 -->
  <Style x:Key="Sync.Command" TargetType="RichTextBox">
    <Setter Property="IsReadOnly" Value="True"/><Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="Padding" Value="7,8"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/><Setter Property="FontSize" Value="{DynamicResource F.Code.Dense}"/><Setter Property="VerticalScrollBarVisibility" Value="Disabled"/><Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RichTextBox"><Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}"><ScrollViewer x:Name="PART_ContentHost" Focusable="False"/></Border></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger></Style.Triggers>
  </Style>
  <!-- 접힌 줄은 두 글자 들인다 -->
  <Style x:Key="Sync.CommandLine" TargetType="Paragraph"><Setter Property="Margin" Value="13,0,0,0"/><Setter Property="TextIndent" Value="-13"/><Setter Property="LineHeight" Value="{DynamicResource F.Caption.LineHeight}"/><Setter Property="TextAlignment" Value="Left"/></Style>
  <Style x:Key="Sync.Drop" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/><Setter Property="BorderThickness" Value="1"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="Padding" Value="1"/>
    <Style.Triggers><Trigger Property="Tag" Value="over"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="Padding" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <Style x:Key="Sync.Over" TargetType="Border"><Setter Property="Margin" Value="-4,0"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="2"/><Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/><Setter Property="IsHitTestVisible" Value="False"/><Setter Property="Visibility" Value="Collapsed"/></Style>
  <Style x:Key="Sync.Added" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}"><Setter Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="Typography.NumeralAlignment" Value="Tabular"/><Setter Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></Style>
  <Style x:Key="Sync.Removed" TargetType="TextBlock" BasedOn="{StaticResource Sync.Added}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Sync.Changed" TargetType="TextBlock" BasedOn="{StaticResource Sync.Added}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/></Style>
  <!-- 줄 전체가 체크: 올리면 상자 선만 강조색 -->
  <Style x:Key="Sync.Check" TargetType="CheckBox">
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox">
      <Border Background="Transparent"><DockPanel>
        <Border x:Name="Box" DockPanel.Dock="Left" Width="16" Height="16" CornerRadius="2" Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Control}" BorderThickness="1" VerticalAlignment="Center">
          <TextBlock x:Name="Mark" Text="&#xE73E;" FontFamily="{DynamicResource Font.Icon}" FontSize="12" Foreground="{DynamicResource B.OnAccent}" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/>
        </Border>
        <ContentPresenter Margin="12,0,0,0" HorizontalAlignment="Stretch" VerticalAlignment="Center"/>
      </DockPanel></Border>
      <ControlTemplate.Triggers>
        <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/></Trigger>
        <Trigger Property="IsPressed" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
        <Trigger Property="IsChecked" Value="True"><Setter TargetName="Box" Property="Background" Value="{DynamicResource B.Accent}"/><Setter TargetName="Box" Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter TargetName="Mark" Property="Visibility" Value="Visible"/></Trigger>
      </ControlTemplate.Triggers>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <DataTemplate x:Key="Sync.Group">
    <CheckBox Style="{DynamicResource Sync.Check}" Tag="group" IsChecked="{Binding State.Tag, Mode=TwoWay}" AutomationProperties.Name="{Binding Name}">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="172"/><ColumnDefinition Width="160"/><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
        <TextBlock Style="{DynamicResource Share.Line}" Margin="0,0,12,0" Text="{Binding Title}" ToolTip="{Binding Title}"/>
        <TextBlock Grid.Column="1" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Right}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Group}"/>
        <TextBlock Grid.Column="3" Style="{DynamicResource Sync.Sub}" Text="{Binding Count}"/>
      </Grid>
    </CheckBox>
  </DataTemplate>
  <DataTemplate x:Key="Sync.Line">
    <Border x:Name="Line">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="28"/><ColumnDefinition Width="172"/><ColumnDefinition Width="160"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <TextBlock x:Name="Op" Style="{DynamicResource Diff.Op}" Width="16" HorizontalAlignment="Left" VerticalAlignment="Center" Text="{Binding Op}"/>
        <TextBlock x:Name="Main" Grid.Column="1" Style="{DynamicResource Share.Line}" Margin="0,0,12,0" Text="{Binding Name}"/>
        <TextBlock Grid.Column="2" Style="{DynamicResource Sync.Sub}" Margin="0,0,12,0" Text="{Binding Account}"/>
        <TextBlock Grid.Column="3" Style="{DynamicResource Sync.Sub}" ToolTip="{Binding Dept}"><Run Text="{Binding Was, Mode=OneWay}"/><Run x:Name="After" Text="{Binding Dept, Mode=OneWay}"/></TextBlock>
      </Grid>
    </Border>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Op}" Value="+"><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Success.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Status.Success.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="-"><Setter TargetName="Op" Property="Text" Value="−"/><Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Status.Error.Bg}"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></DataTrigger>
      <DataTrigger Binding="{Binding Op}" Value="~"><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Status.Warning.Text}"/><Setter TargetName="After" Property="Foreground" Value="{DynamicResource B.Text.Primary}"/></DataTrigger>
      <!-- 체크를 끄면 색이 빠진다: 반영하지 않는다는 뜻 -->
      <DataTrigger Binding="{Binding State.Tag}" Value="False"><Setter TargetName="Line" Property="Background" Value="Transparent"/><Setter TargetName="Op" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter TargetName="Main" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/><Setter TargetName="After" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Sync.Note"><TextBlock x:Name="Note" Style="{DynamicResource Sync.Sub}" Text="{Binding Title}" ToolTip="{Binding Tip}"/>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Kind}" Value="warn"><Setter TargetName="Note" Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/><Setter TargetName="Note" Property="Margin" Value="28,0,0,0"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <DataTemplate x:Key="Sync.NewHead">
    <Border Background="{DynamicResource B.Bg.Surface}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,1,0,0">
      <DockPanel>
        <Button DockPanel.Dock="Right" Style="{DynamicResource Checklist.ActionLink}" Tag="all" Content="{Binding State.Tag}" Margin="8,0,-5,0"/>
        <TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.Strong}" VerticalAlignment="Center" TextWrapping="NoWrap" Text="{Binding Title}"/>
        <TextBlock Style="{DynamicResource Sync.Sub}" Margin="8,0,0,0" Text="{Binding Count}"/>
      </DockPanel>
    </Border>
  </DataTemplate>
  <!-- 대장에 없는 공유폴더: 경로가 틀리면 칸 아래에 이유가 붙는다 -->
  <Style x:Key="Sync.Path" TargetType="TextBox" BasedOn="{StaticResource Form.Input}"><Setter Property="MinHeight" Value="28"/><Setter Property="Height" Value="28"/><Setter Property="MaxLength" Value="400"/>
    <Style.Triggers><DataTrigger Binding="{Binding State.IsEnabled}" Value="False"><Setter Property="BorderBrush" Value="{DynamicResource B.Status.Error.Icon}"/></DataTrigger></Style.Triggers>
  </Style>
  <DataTemplate x:Key="Sync.New">
    <Border BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1">
      <Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="312"/></Grid.ColumnDefinitions>
        <CheckBox Style="{DynamicResource Sync.Check}" Tag="new" Height="35" VerticalAlignment="Top" Margin="0,0,12,0" IsChecked="{Binding State.Tag, Mode=TwoWay}" AutomationProperties.Name="{Binding Name}">
          <DockPanel><TextBlock DockPanel.Dock="Left" Style="{DynamicResource Share.Line}" Width="160" Margin="0,0,12,0" Text="{Binding Title}" ToolTip="{Binding Title}"/><TextBlock Style="{DynamicResource Sync.Sub}" Text="{Binding Count}" ToolTip="{Binding Count}"/></DockPanel>
        </CheckBox>
        <StackPanel Grid.Column="1" Margin="0,3,0,0">
          <Grid><TextBox x:Name="Path" Style="{DynamicResource Sync.Path}" Text="{Binding Path, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}" AutomationProperties.Name="{Binding PathName}"/>
            <TextBlock x:Name="Hint" Style="{DynamicResource Input.Hint}" Text="공유 경로 (나중에 적어도 됨)" Visibility="Collapsed"/></Grid>
          <TextBlock x:Name="Why" Style="{DynamicResource T.Error}" Margin="0,2,0,0" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Text="{Binding State.ToolTip}" Visibility="Collapsed"/>
        </StackPanel>
      </Grid>
    </Border>
    <DataTemplate.Triggers><DataTrigger Binding="{Binding Text, ElementName=Path}" Value=""><Setter TargetName="Hint" Property="Visibility" Value="Visible"/></DataTrigger>
      <DataTrigger Binding="{Binding State.IsEnabled}" Value="False"><Setter TargetName="Why" Property="Visibility" Value="Visible"/></DataTrigger></DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Sync.Row" TargetType="ListBoxItem">
    <Setter Property="Focusable" Value="False"/><Setter Property="Height" Value="{DynamicResource F.Height.FilterChip}"/><Setter Property="ContentTemplate" Value="{StaticResource Sync.Line}"/><Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ListBoxItem"><ContentPresenter HorizontalAlignment="Stretch" VerticalAlignment="Stretch"/></ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Kind}" Value="group"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Group}"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="note"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Note}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="warn"><Setter Property="ContentTemplate" Value="{StaticResource Sync.Note}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="head"><Setter Property="ContentTemplate" Value="{StaticResource Sync.NewHead}"/><Setter Property="Height" Value="{DynamicResource F.Height.Control}"/></DataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="new"><Setter Property="ContentTemplate" Value="{StaticResource Sync.New}"/><Setter Property="Height" Value="{DynamicResource F.Height.Tab}"/></DataTrigger>
      <MultiDataTrigger><MultiDataTrigger.Conditions><Condition Binding="{Binding Kind}" Value="new"/><Condition Binding="{Binding State.IsEnabled}" Value="False"/></MultiDataTrigger.Conditions><Setter Property="Height" Value="56"/></MultiDataTrigger>
      <DataTrigger Binding="{Binding Kind}" Value="gap"><Setter Property="Height" Value="4"/><Setter Property="ContentTemplate" Value="{x:Null}"/></DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Sync.List" TargetType="ListBox" BasedOn="{StaticResource List.Steady}"><Setter Property="Focusable" Value="False"/><Setter Property="Margin" Value="0,0,-12,0"/><Setter Property="ItemContainerStyle" Value="{StaticResource Sync.Row}"/></Style>
</ResourceDictionary>
'@
    Find = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">
  <!-- 찾기 · 바꾸기 막대(메모 편집기 · 작업계획서) -->
  <Style x:Key="Find.Options" TargetType="StackPanel"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Find.Option" TargetType="ToggleButton">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="ToggleButton">
      <Border Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="{TemplateBinding BorderThickness}" CornerRadius="{DynamicResource F.Radius.Control}">
        <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsChecked" Value="True"><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/></Trigger>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False"><Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Find.Bar" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="Padding" Value="0,0,0,8"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
</ResourceDictionary>
'@
    Editor = @'
<ResourceDictionary {NS} xmlns:sys="clr-namespace:System;assembly=mscorlib">

  <!-- 편집 칸: 카드 안을 채우는 테두리 없는 여러 줄 입력 (메모 본문 등) -->
  <!-- 문서처럼 이어 쓰는 면이라 포커스 테두리 · 강조선을 그리지 않는다(커서가 표시). 11-17 사용자: 줄 둘레 파란 네모가 어색 -->
  <Style x:Key="Editor" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="True"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
      <Style.Triggers><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderThickness" Value="0"/></Trigger></Style.Triggers>
  </Style>
  <!-- 제목 입력: 글자처럼 보이는 한 줄 입력 (포커스가 가면 아래 선이 강조색) -->
  <Style x:Key="Input.Title" TargetType="TextBox" BasedOn="{StaticResource Input}">
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="Padding" Value="0,2"/>
    <Setter Property="MinHeight" Value="0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/>
    <Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/>
    <!-- 포커스가 가면 아래 선이 1 굵어지는 만큼 안쪽 여백을 줄여, 아래 본문이 움직이지 않게 한다 -->
    <Style.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Control}"/></Trigger><Trigger Property="IsKeyboardFocused" Value="True"><Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/><Setter Property="BorderThickness" Value="0,0,0,2"/><Setter Property="Padding" Value="0,2,0,1"/></Trigger></Style.Triggers>
  </Style>

  <DataTemplate x:Key="Memo.Item">
    <Grid>
      <Grid x:Name="FolderRow" Visibility="Collapsed" Margin="{Binding Indent}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="16"/>
          <ColumnDefinition Width="20"/>
          <ColumnDefinition Width="*"/>
          <ColumnDefinition Width="Auto"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="FolderChevron" Grid.Column="0" Text="{Binding ChevronGlyph}" FontFamily="{DynamicResource Font.Icon}" FontSize="10" Foreground="{DynamicResource B.Text.Tertiary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        <TextBlock x:Name="FolderIcon" Grid.Column="1" Text="{Binding FolderGlyph}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Secondary}" HorizontalAlignment="Center" VerticalAlignment="Center"/>
        <TextBlock x:Name="FolderName" Grid.Column="2" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" Margin="4,0,0,0"/>
        <TextBlock x:Name="FolderCount" Grid.Column="3" Text="{Binding CountText}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" VerticalAlignment="Center" Margin="8,0,0,0"/>
      </Grid>
      <Grid x:Name="MemoRow" Margin="{Binding Indent}">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width="Auto"/>
          <ColumnDefinition Width="*"/>
        </Grid.ColumnDefinitions>
        <TextBlock x:Name="DocIcon" Grid.Column="0" Text="&#xE8A5;" Visibility="{Binding DocIconShown}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Caption}" Foreground="{DynamicResource B.Text.Tertiary}" VerticalAlignment="Center" Margin="0,0,6,0"/>
        <DockPanel Grid.Column="1">
          <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" Margin="12,0,0,0" VerticalAlignment="Center">
            <TextBlock Text="&#xE718;" Visibility="{Binding PinShown}" Style="{DynamicResource T.Icon}" FontSize="{DynamicResource F.Caption}" Foreground="{DynamicResource B.Text.Tertiary}" Margin="0,0,4,0"/>
            <TextBlock Text="{Binding Stamp}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap"/>
          </StackPanel>
          <TextBlock x:Name="Title" Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
        </DockPanel>
      </Grid>
    </Grid>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding RowKind}" Value="folder">
        <Setter TargetName="FolderRow" Property="Visibility" Value="Visible"/>
        <Setter TargetName="MemoRow" Property="Visibility" Value="Collapsed"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsExpanded}" Value="True">
        <Setter TargetName="FolderName" Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsActiveFolder}" Value="True">
        <Setter TargetName="FolderChevron" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderIcon" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderName" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
        <Setter TargetName="FolderName" Property="FontWeight" Value="{DynamicResource F.BodyStrong.Weight}"/>
        <Setter TargetName="FolderCount" Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding IsUnfiled}" Value="True">
        <Setter TargetName="FolderIcon" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
        <Setter TargetName="FolderName" Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
      </DataTrigger>
      <DataTrigger Binding="{Binding Title}" Value="">
        <Setter TargetName="Title" Property="Text" Value="제목 없음"/>
        <Setter TargetName="Title" Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.List" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.Item}"/>
    <Setter Property="ItemContainerStyle" Value="{DynamicResource Memo.Row}"/>
  </Style>

  <!-- 메모 칸(pane): 맨 위 탭 줄이 카드 가장자리에 붙도록 안쪽 여백 없는 카드 -->
  <Style x:Key="Memo.Pane" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"/>
  <Style x:Key="Memo.TabBar" TargetType="Border">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoTabBar}"/>
    <Setter Property="Padding" Value="9,6,8,6"/>
  </Style>
  <Style x:Key="Memo.Tab" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderBrush" Value="Transparent"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="MinWidth" Value="{DynamicResource F.MemoTab.MinWidth}"/>
    <Setter Property="MaxWidth" Value="{DynamicResource F.MemoTab.MaxWidth}"/>
    <Setter Property="Padding" Value="12,0,0,0"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Inside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Grid>
        <Border Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
        <Border Height="2" Margin="8,0" Background="{TemplateBinding BorderBrush}" VerticalAlignment="Bottom"/>
      </Grid>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Surface}"/></Trigger>
      <Trigger Property="IsEnabled" Value="False">
        <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
    <Setter Property="Opacity" Value="1"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.Tab.Selected" TargetType="Button" BasedOn="{StaticResource Memo.Tab}">
    <Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Surface}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Memo.Tab.Current" TargetType="Button" BasedOn="{StaticResource Memo.Tab.Selected}"/>
  <Style x:Key="Memo.TabText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <!-- 탭의 닫기(X). 탭 바탕(마우스 올림 · 선택)과 겹치지 않게 마우스 올림은 테두리 색 -->
  <Style x:Key="Memo.TabClose" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="4">
        <TextBlock Text="&#xE711;" FontFamily="{DynamicResource Font.Icon}" FontSize="10" HorizontalAlignment="Center" VerticalAlignment="Center" Foreground="{TemplateBinding Foreground}"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
  </Style>
  <!-- 탭이 최소 폭으로도 넘칠 때 탭 줄 양 끝의 스크롤 단추(‹ ›). 닫기 영역과 같은 24 × 28 · 글리프 10.
       내용은 아이콘 글자 하나. Windows 탭(TabView)처럼 포커스를 받지 않는다.
       ‹(Memo.TabScroll)는 탭과 사이 4, ›(Memo.TabScroll.End)는 탭 · 보기 단추와 사이 4 -->
  <Style x:Key="Memo.TabScroll" TargetType="Button" BasedOn="{StaticResource Btn.Icon}">
    <Setter Property="Width" Value="24"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.MemoTab}"/>
    <Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.Icon}"/>
    <Setter Property="FontSize" Value="10"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <Style x:Key="Memo.TabScroll.End" TargetType="Button" BasedOn="{StaticResource Memo.TabScroll}">
    <Setter Property="Margin" Value="4,0,4,0"/>
  </Style>
  <!-- 탭들을 놓는 줄. 탭마다 오른쪽 간격 4가 붙으므로 마지막 탭의 간격은 줄 폭에서 뺀다(끝까지 스크롤하면 마지막 탭이 › 단추와 4 사이).
       왼쪽 맞춤이라 줄 폭이 탭 폭 합을 따른다(글자 크기 설정 등으로 탭 폭이 바뀌면 크기 변화로 알 수 있음) -->
  <Style x:Key="Memo.TabStrip" TargetType="StackPanel">
    <Setter Property="Orientation" Value="Horizontal"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Margin" Value="0,0,-4,0"/>
  </Style>
  <Style x:Key="Memo.ListBody" TargetType="DockPanel"><Setter Property="Margin" Value="12,0,12,8"/></Style>
  <Style x:Key="Memo.SearchRow" TargetType="DockPanel"><Setter Property="Margin" Value="0,0,0,8"/></Style>
  <Style x:Key="Memo.Chips" TargetType="WrapPanel"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Memo.ViewRow" TargetType="DockPanel"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <!-- 목록 폭 안에 네 칸을 같은 폭으로 두는 작은 나눔 버튼(높이 28 · F.Caption) -->
  <Style x:Key="Memo.ModeStrip" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/></Style>
  <Style x:Key="Memo.ModeTab" TargetType="RadioButton" BasedOn="{StaticResource Seg}">
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/><Setter Property="MinHeight" Value="24"/><Setter Property="Padding" Value="4,0"/>
  </Style>
  <Style x:Key="Memo.ViewPick" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="BorderThickness" Value="0"/><Setter Property="Background" Value="Transparent"/><Setter Property="Padding" Value="4,0"/>
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Compact}"/><Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
  </Style>
  <Style x:Key="Memo.FolderCrumb" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="MinHeight" Value="24"/>
    <Setter Property="Padding" Value="8,0"/>
    <Setter Property="Margin" Value="0,0,0,4"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}">
        <ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/>
      </Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.FolderCrumb.Unfiled" TargetType="Button" BasedOn="{StaticResource Memo.FolderCrumb}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Secondary}"/>
    <Setter Property="Background" Value="{DynamicResource B.Bg.Subtle}"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Subtle}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Subtle}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.Tag" TargetType="Button">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/><Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Accent.Text}"/><Setter Property="Background" Value="{DynamicResource B.Bg.Selected}"/>
    <Setter Property="Height" Value="{DynamicResource F.Height.Chip}"/><Setter Property="Padding" Value="8,0"/><Setter Property="Margin" Value="0,0,4,0"/>
    <Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
      <Border Background="{TemplateBinding Background}" CornerRadius="{DynamicResource F.Radius.Control}" Padding="{TemplateBinding Padding}"><ContentPresenter VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
    </ControlTemplate></Setter.Value></Setter>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Hover.Canvas}"/></Trigger>
      <Trigger Property="IsPressed" Value="True"><Setter Property="Background" Value="{DynamicResource B.Fill.Pressed.Canvas}"/></Trigger>
    </Style.Triggers>
  </Style>
  <DataTemplate x:Key="Memo.TocItem">
    <TextBlock Text="{Binding Text}" Margin="{Binding Indent}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" ToolTip="{Binding Text}"/>
  </DataTemplate>
  <Style x:Key="Memo.TocRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="MinHeight" Value="{DynamicResource F.Height.Checklist}"/><Setter Property="BorderThickness" Value="0"/><Setter Property="Padding" Value="8,0"/>
  </Style>
  <Style x:Key="Memo.Toc" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.TocItem}"/>
    <Setter Property="ItemContainerStyle" Value="{DynamicResource Memo.TocRow}"/>
    <Setter Property="Margin" Value="8,0,8,8"/>
  </Style>
  <!-- 두 칸 사이 경계: 폭 8(칸 사이 간격)을 끌어 폭을 바꾼다. 마우스를 올리거나 끌 때만 가운데 선이 보인다 -->
  <Style x:Key="Memo.Splitter" TargetType="GridSplitter">
    <Setter Property="Width" Value="8"/>
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="VerticalAlignment" Value="Stretch"/>
    <Setter Property="ResizeDirection" Value="Columns"/>
    <Setter Property="ResizeBehavior" Value="PreviousAndNext"/>
    <Setter Property="Cursor" Value="SizeWE"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="GridSplitter">
          <Grid Background="Transparent">
            <Border x:Name="Line" Width="2" CornerRadius="1" Margin="0,16" Background="Transparent"/>
          </Grid>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.InputBorder}"/>
            </Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Text}"/>
            </Trigger>
            <Trigger Property="IsDragging" Value="True">
              <Setter TargetName="Line" Property="Background" Value="{DynamicResource B.Accent}"/>
            </Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
  </Style>
  <!-- 빠른 이동(Ctrl+O): 메모 화면 위 가운데에 겹쳐 뜨는 검색 상자 + 결과 목록. 외곽 면은 Overlay.Shadow를 뒤에 깐다 -->
  <Style x:Key="Memo.QuickHost" TargetType="Grid">
    <Setter Property="Width" Value="560"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Margin" Value="0,24,0,0"/>
  </Style>
  <!-- 떠 있는 면: B.Bg.Raised · 선 1 B.Border.Default · 모서리 8 (값 문서 8절 메모 「빠른 이동」). 뒤 화면과 경계가 보이게 -->
  <Style x:Key="Memo.QuickPanel" TargetType="Border" BasedOn="{StaticResource Card}">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Raised}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Overlay}"/>
    <Setter Property="Padding" Value="12"/>
  </Style>
  <DataTemplate x:Key="Memo.QuickItem">
    <StackPanel>
      <TextBlock Text="{Binding Title}" Style="{DynamicResource T.Strong}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      <TextBlock x:Name="Sub" Text="{Binding Sub}" Style="{DynamicResource T.Sub}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" Margin="0,2,0,0"/>
    </StackPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding Sub}" Value=""><Setter TargetName="Sub" Property="Visibility" Value="Collapsed"/></DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Memo.QuickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.QuickItem}"/>
    <Setter Property="MaxHeight" Value="400"/>
    <Setter Property="Margin" Value="0,8,0,0"/>
  </Style>

  <!-- 마크다운 보기 (Markdown.psm1). 문서 요소(Paragraph · Section · Run …)의 모양 -->
  <!-- RichTextBox는 배치할 때 문서 좌우에 5씩 여백을 넣는다(PagePadding 5,0). 안쪽 여백 -5로 없애서 옆 글과 줄을 맞춘다 -->
  <Style x:Key="Md.View" TargetType="RichTextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="-5,0,-5,0"/>
    <Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="FocusVisualStyle" Value="{StaticResource Focus.Outside}"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
  </Style>
  <!-- 빈 메모 본문의 예시 글자: 본문 글자와 같은 크기 · 줄 높이, 예시 글자 색(값 문서 8절 메모) -->
  <Style x:Key="Memo.BodyHint" TargetType="TextBlock">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
    <Setter Property="TextWrapping" Value="NoWrap"/>
    <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="HorizontalAlignment" Value="Left"/>
    <Setter Property="IsHitTestVisible" Value="False"/>
  </Style>
  <!-- 원문 보기: 원문 칸(Editor)처럼 줄 높이 안에서 글자를 위에 붙인다 -->
  <Style x:Key="Memo.BodyHint.Source" TargetType="TextBlock" BasedOn="{StaticResource Memo.BodyHint}">
    <Setter Property="LineStackingStrategy" Value="MaxHeight"/>
  </Style>
  <!-- 메모 편집 · 읽기 보기: 문서처럼 읽고 이어 쓰는 면이라 바깥 포커스 네모를 그리지 않는다(원문 칸 · 섬과 같음, 값 문서 7절 입력칸) -->
  <Style x:Key="Memo.View" TargetType="RichTextBox" BasedOn="{StaticResource Md.View}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.Doc" TargetType="FlowDocument">
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="PagePadding" Value="0"/>
    <Setter Property="TextAlignment" Value="Left"/>
  </Style>
  <Style x:Key="Md.P" TargetType="Paragraph"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Md.PTight" TargetType="Paragraph"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Md.List" TargetType="List">
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="Padding" Value="24,0,0,0"/>
  </Style>
  <Style x:Key="Md.ListNested" TargetType="List" BasedOn="{StaticResource Md.List}"><Setter Property="Margin" Value="0,4,0,0"/></Style>
  <Style x:Key="Md.ListItem" TargetType="ListItem"><Setter Property="Margin" Value="0,0,0,4"/></Style>
  <Style x:Key="Md.Quote" TargetType="Section">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Md.QuoteBar}"/>
    <Setter Property="BorderThickness" Value="3,0,0,0"/>
    <Setter Property="Padding" Value="16,4,0,4"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Md.Callout" TargetType="Section">
    <Setter Property="BorderThickness" Value="3,0,0,0"/>
    <Setter Property="Padding" Value="16,12,16,12"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.CalloutTitle" TargetType="Paragraph">
    <Setter Property="FontWeight" Value="SemiBold"/>
    <Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Md.FoldLink" TargetType="Hyperlink">
    <Setter Property="TextDecorations" Value="{x:Null}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="TextDecorations" Value="Underline"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.CodeBlock" TargetType="Section">
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Padding" Value="12,0,8,12"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <Style x:Key="Md.CodeHead" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0"/></Style>
  <Style x:Key="Md.CodeText" TargetType="Paragraph">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.Code.LineHeight}"/>
    <Setter Property="Margin" Value="0"/>
  </Style>
  <Style x:Key="Md.CodeNote" TargetType="Paragraph">
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Warn}"/>
    <Setter Property="Margin" Value="0,0,0,8"/>
  </Style>
  <Style x:Key="Md.InlineCode" TargetType="Run">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <!-- 굵기 · 글자색은 문단에서 물려받는다(본문 400 · B.Text.Primary). 조각마다 동적 리소스를 더 찾으면 긴 메모 그리기가 느려진다(11-17 측정) -->
    <Setter Property="Background" Value="{DynamicResource B.Code.InlineBg}"/>
  </Style>
  <Style x:Key="Md.Math" TargetType="Paragraph">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Padding" Value="12,8"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
    <Setter Property="TextAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Md.Mark" TargetType="Span"><Setter Property="Background" Value="{DynamicResource B.Md.Mark}"/></Style>
  <Style x:Key="Md.Sup" TargetType="Span">
    <Setter Property="BaselineAlignment" Value="Superscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
  </Style>
  <Style x:Key="Md.Sub" TargetType="Span">
    <Setter Property="BaselineAlignment" Value="Subscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
  </Style>
  <Style x:Key="Md.Tag" TargetType="Span">
    <Setter Property="Background" Value="{DynamicResource B.Chip}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.ChipText}"/>
  </Style>
  <Style x:Key="Md.Link" TargetType="Hyperlink">
    <Setter Property="Foreground" Value="{DynamicResource B.AccentStrong}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Foreground" Value="{DynamicResource B.AccentHover}"/></Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.TagLink" TargetType="Hyperlink" BasedOn="{StaticResource Md.Link}">
    <Setter Property="Background" Value="{DynamicResource B.AccentSoft}"/>
    <Setter Property="TextDecorations" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.FnRef" TargetType="Hyperlink" BasedOn="{StaticResource Md.Link}">
    <Setter Property="BaselineAlignment" Value="Superscript"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="TextDecorations" Value="{x:Null}"/>
  </Style>
  <Style x:Key="Md.TaskLink" TargetType="Hyperlink">
    <Setter Property="TextDecorations" Value="{x:Null}"/>
    <Setter Property="Cursor" Value="Hand"/>
    <Style.Triggers>
      <Trigger Property="IsMouseOver" Value="True"><Setter Property="Background" Value="{DynamicResource B.Hover}"/></Trigger>
    </Style.Triggers>
  </Style>
  <!-- 문서 안 체크 상자: 7절 체크리스트 상자를 아이콘 글자 하나로 그린다(컨트롤을 줄마다 만들지 않아 긴 목록도 가볍고, 감싼 링크가 누름을 받는다).
       미완료 = 빈 상자 E739 B.Border.Control, 완료 = 채운 상자 + 비운 체크 E73D B.Accent(체크는 바탕색으로 보임) -->
  <Style x:Key="Md.TaskBox" TargetType="Run">
    <Setter Property="FontSize" Value="16"/><Setter Property="BaselineAlignment" Value="Center"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Border.Control}"/>
  </Style>
  <Style x:Key="Md.TaskBox.Done" TargetType="Run" BasedOn="{StaticResource Md.TaskBox}">
    <Setter Property="Foreground" Value="{DynamicResource B.Accent}"/>
  </Style>
  <Style x:Key="Md.TaskDone" TargetType="Span"><Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/></Style>
  <Style x:Key="Md.Hr" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,8,0,20"/></Style>
  <Style x:Key="Md.Figure" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Md.FigureTight" TargetType="BlockUIContainer" BasedOn="{StaticResource Md.CodeHead}"/>
  <Style x:Key="Md.FigureBox" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Card}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="8"/>
    <Setter Property="Padding" Value="12,0,8,16"/>
  </Style>
  <Style x:Key="Md.Table" TargetType="Table">
    <Setter Property="CellSpacing" Value="0"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="Margin" Value="0"/>
  </Style>
  <!-- 본문 표는 가로 스크롤 칸 안의 문서에 둔다(값 문서 8절 메모 「표」): 블록(아래 12) > 스크롤 > 읽기 전용 상자 > 문서 > 표.
       칸이 넉넉하면 가로 스크롤을 끄고 표가 글 폭을 채운다. 넓으면 Set-WtDocumentTableWidths가 상자 폭을 정하고 가로 스크롤을 켠다 -->
  <Style x:Key="Md.TableBox" TargetType="BlockUIContainer" BasedOn="{StaticResource Md.Figure}"/>
  <Style x:Key="Md.TableScroll" TargetType="ScrollViewer" BasedOn="{StaticResource {x:Type ScrollViewer}}">
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <Style x:Key="Md.TableView" TargetType="RichTextBox" BasedOn="{StaticResource Md.View}">
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
    <Setter Property="IsTabStop" Value="False"/>
    <Setter Property="IsReadOnly" Value="True"/>
    <Setter Property="IsDocumentEnabled" Value="True"/>
    <Setter Property="IsUndoEnabled" Value="False"/>
    <Setter Property="IsInactiveSelectionHighlightEnabled" Value="True"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Disabled"/>
    <!-- 안쪽 스크롤 없이 문서만 그린다(가로 스크롤은 바깥 칸이 맡음, 표가 많은 메모도 가볍게). 안쪽 여백 -5가 문서의 PagePadding 5를 상쇄한다.
         Mark: 본문에서 이어진 끌기가 이 표 안에서 시작 · 끝날 때 고른 칸 글자 자리를 선택 색으로 덮는다(WPF 선택은 칸을 넘으면 칸 · 행 단위로 넓어져서 따로 칠함) -->
    <Setter Property="Template">
      <Setter.Value>
        <ControlTemplate TargetType="RichTextBox">
          <Grid>
            <Decorator x:Name="PART_ContentHost" Margin="{TemplateBinding Padding}"/>
            <Path x:Name="Mark" IsHitTestVisible="False" Fill="{TemplateBinding SelectionBrush}" Opacity="{TemplateBinding SelectionOpacity}"/>
          </Grid>
        </ControlTemplate>
      </Setter.Value>
    </Setter>
    <!-- 선택 색은 바깥 보기를 따른다: 바깥에서 표를 지나게 고르면 포커스 없는 표 칸도 다른 글과 같은 색으로 칠한다
         (WPF 기본은 포커스 없는 상자를 옅은 회색으로 칠함). 바깥이 고르기를 쉬면서 비활성 선택을 숨기면 표 칸도 숨기고, 표 칸 자신이 포커스를 가지면 강조 색 -->
    <Setter Property="SelectionBrush" Value="{Binding SelectionBrush, RelativeSource={RelativeSource AncestorType=RichTextBox}}"/>
    <Style.Triggers>
      <MultiDataTrigger>
        <MultiDataTrigger.Conditions>
          <Condition Binding="{Binding IsSelectionActive, RelativeSource={RelativeSource AncestorType=RichTextBox}}" Value="False"/>
          <Condition Binding="{Binding IsInactiveSelectionHighlightEnabled, RelativeSource={RelativeSource AncestorType=RichTextBox}}" Value="False"/>
        </MultiDataTrigger.Conditions>
        <Setter Property="SelectionBrush" Value="Transparent"/>
      </MultiDataTrigger>
      <Trigger Property="IsSelectionActive" Value="True">
        <Setter Property="SelectionBrush" Value="{DynamicResource {x:Static SystemColors.HighlightBrushKey}}"/>
      </Trigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Md.Td" TargetType="TableCell">
    <Setter Property="Padding" Value="12,6"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,0,0,1"/>
  </Style>
  <Style x:Key="Md.Th" TargetType="TableCell" BasedOn="{StaticResource Md.Td}">
    <Setter Property="FontWeight" Value="SemiBold"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
  </Style>
  <Style x:Key="Md.Props" TargetType="Table" BasedOn="{StaticResource Md.Table}">
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Margin" Value="0,0,0,16"/>
  </Style>
  <Style x:Key="Md.PropKey" TargetType="TableCell">
    <Setter Property="Padding" Value="12,4"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <Style x:Key="Md.PropValue" TargetType="TableCell"><Setter Property="Padding" Value="12,4"/></Style>
  <Style x:Key="Md.Footnotes" TargetType="Section">
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border}"/>
    <Setter Property="BorderThickness" Value="0,1,0,0"/>
    <Setter Property="Padding" Value="0,12,0,0"/>
    <Setter Property="Margin" Value="0,12,0,0"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Small}"/>
    <Setter Property="LineHeight" Value="Auto"/>
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
  </Style>
  <!-- 그리면 보이지 않는 줄(링크 정의 · 주석)을 편집 화면에서 원문 그대로 흐리게 -->
  <Style x:Key="Md.Raw" TargetType="Paragraph">
    <Setter Property="Foreground" Value="{DynamicResource B.SubText}"/>
    <Setter Property="Margin" Value="0,0,0,12"/>
  </Style>
  <!-- 끝낸 할 일 항목을 그 자리에서 고칠 때: 그린 글(Md.TaskDone)과 같은 흐린 글자색 -->
  <Style x:Key="Memo.IslandDone" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Tertiary}"/>
  </Style>
  <Style x:Key="Memo.IslandCode" TargetType="TextBox" BasedOn="{StaticResource Memo.Island}">
    <Setter Property="FontFamily" Value="{DynamicResource Font.Mono}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Code}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Code.LineHeight}"/>
    <Setter Property="Background" Value="{DynamicResource B.Code.Bg}"/>
    <Setter Property="Padding" Value="12,8"/>
  </Style>
  <!-- 섬을 담는 블록: 그린 문단과 같은 아래 여백 -->
  <Style x:Key="Memo.IslandBox" TargetType="BlockUIContainer"><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="Memo.SuggestRow" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="Padding" Value="8,6"/>
    <Setter Property="Margin" Value="0"/>
    <Setter Property="Focusable" Value="False"/>
  </Style>
  <DataTemplate x:Key="Memo.SuggestItem">
    <TextBlock Text="{Binding}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DataTemplate>
  <Style x:Key="Memo.SuggestList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemContainerStyle" Value="{StaticResource Memo.SuggestRow}"/>
    <Setter Property="ItemTemplate" Value="{StaticResource Memo.SuggestItem}"/>
    <Setter Property="MaxHeight" Value="240"/>
  </Style>
  <Style x:Key="Memo.TitleText" TargetType="TextBlock" BasedOn="{StaticResource Task.Text}">
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.H1}"/><Setter Property="FontWeight" Value="{DynamicResource F.Memo.H1.Weight}"/>
    <Setter Property="LineHeight" Value="{DynamicResource F.Memo.H1.LineHeight}"/><Setter Property="Padding" Value="2,2,2,3"/>
  </Style>
  <Style x:Key="Memo.Row" TargetType="ListBoxItem" BasedOn="{StaticResource Row}">
    <Setter Property="ToolTip" Value=""/>
    <Setter Property="AutomationProperties.Name" Value="{Binding Title}"/>
    <Style.Triggers>
      <DataTrigger Binding="{Binding Title}" Value=""><Setter Property="AutomationProperties.Name" Value="제목 없음"/></DataTrigger>
      <DataTrigger Binding="{Binding IsTreeRow}" Value="True"><Setter Property="BorderThickness" Value="0"/></DataTrigger>
      <DataTrigger Binding="{Binding IsUnfiled}" Value="True">
        <Setter Property="BorderThickness" Value="0,1,0,0"/>
        <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Default}"/>
      </DataTrigger>
    </Style.Triggers>
  </Style>
  <Style x:Key="Memo.PickEmpty" TargetType="TextBlock" BasedOn="{StaticResource T.CaptionMuted}"><Setter Property="HorizontalAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/><Setter Property="IsHitTestVisible" Value="False"/></Style>
  <!-- 메모 모달 창(디자인 8절 메모): 카드 맨 위 머리 줄 48 + 아래 선 1(뒤로 · 제목 칸 · 보기/편집 · 메모 탭에서 열기), 그 아래 편집기 -->
  <Style x:Key="MemoModal.Head" TargetType="Border"><Setter Property="MinHeight" Value="48"/><Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/><Setter Property="BorderThickness" Value="0,0,0,1"/><Setter Property="Margin" Value="0,0,0,12"/></Style>
  <Style x:Key="MemoModal.Title" TargetType="TextBox" BasedOn="{StaticResource Input.Title}">
    <Setter Property="FontSize" Value="{DynamicResource F.Subtitle}"/><Setter Property="FontWeight" Value="{DynamicResource F.Subtitle.Weight}"/><Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Subtitle.LineHeight}"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="MemoModal.Back" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="0,0,4,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="MemoModal.Tools" TargetType="StackPanel"><Setter Property="Orientation" Value="Horizontal"/><Setter Property="Margin" Value="12,0,8,0"/><Setter Property="VerticalAlignment" Value="Center"/></Style>
  <Style x:Key="MemoModal.Open" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="8,0,0,0"/></Style>
  <!-- 알람 창(core\Notice.psm1, 디자인 7절 「알람 창」): 폭 360 · B.Bg.Raised · 선 1 B.Border.Default · 머리 32 · 누르는 본문 · 단추 줄.
       선 1 안쪽 기준이라 창 가장자리 값에서 1을 뺀다: 머리 왼쪽 16 → 15 · 오른쪽 8 → 7, 본문 좌우 8 → 7, 단추 오른쪽 · 아래 16 → 15 -->
  <Style x:Key="Capture.Body" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Margin" Value="8,0,8,8"/></Style>
  <Style x:Key="Capture.Status" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="VerticalAlignment" Value="Center"/><Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="TextTrimming" Value="CharacterEllipsis"/>
    <Setter Property="TextAlignment" Value="Right"/><Setter Property="MinWidth" Value="56"/><Setter Property="MaxWidth" Value="160"/><Setter Property="Margin" Value="8,0,4,0"/>
  </Style>
  <Style x:Key="Capture.Status.Error" TargetType="TextBlock" BasedOn="{StaticResource Capture.Status}"><Setter Property="Foreground" Value="{DynamicResource B.Status.Error.Text}"/></Style>
  <Style x:Key="Capture.Add" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="Margin" Value="4,0,0,0"/></Style>
  <Style x:Key="Capture.Tool" TargetType="Button" BasedOn="{StaticResource Btn.Icon}"><Setter Property="ToolTipService.ShowOnDisabled" Value="True"/></Style>
  <!-- 지운 뒤 10초 보이는 실행 취소 줄: 글 칸 아래, 글과 같은 왼쪽 16 -->
  <Style x:Key="Capture.Undo" TargetType="DockPanel"><Setter Property="Margin" Value="16,4,16,8"/><Setter Property="HorizontalAlignment" Value="Left"/></Style>
  <!-- 찾아 열기(Ctrl+O): 카드 위쪽에 겹쳐 뜨는 면. 창이 좁아도 좌우 24를 남기고, 넓어도 메모 빠른 이동과 같은 560까지 -->
  <Style x:Key="Capture.QuickHost" TargetType="Grid">
    <Setter Property="MaxWidth" Value="560"/>
    <Setter Property="VerticalAlignment" Value="Top"/>
    <Setter Property="Margin" Value="24,8,24,8"/>
  </Style>
  <DataTemplate x:Key="Capture.QuickItem">
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Text="{Binding Stamp}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" VerticalAlignment="Center" Margin="12,0,0,0"/>
      <TextBlock Text="{Binding Title}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    </DockPanel>
  </DataTemplate>
  <Style x:Key="Capture.QuickList" TargetType="ListBox" BasedOn="{StaticResource List}">
    <Setter Property="ItemTemplate" Value="{StaticResource Capture.QuickItem}"/>
    <Setter Property="Margin" Value="0,8,0,0"/>
  </Style>
  <!-- 본문 칸: 문서처럼 이어 쓰는 면이라 포커스 네모 · 테두리가 없다(메모 원문 칸 · 섬과 같음). 줄이 넘치면 칸 안에서 세로로 스크롤한다 -->
  <Style x:Key="Capture.Box" TargetType="TextBox">
    <Setter Property="Background" Value="Transparent"/>
    <Setter Property="BorderThickness" Value="0"/>
    <Setter Property="Padding" Value="16,12,16,12"/>
    <Setter Property="FontFamily" Value="{DynamicResource Font.UI}"/>
    <Setter Property="FontSize" Value="{DynamicResource F.Memo.Body}"/>
    <Setter Property="Foreground" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="CaretBrush" Value="{DynamicResource B.Text.Primary}"/>
    <Setter Property="TextBlock.LineHeight" Value="{DynamicResource F.Memo.Body.LineHeight}"/>
    <Setter Property="TextBlock.LineStackingStrategy" Value="BlockLineHeight"/>
    <Setter Property="TextWrapping" Value="Wrap"/>
    <Setter Property="AcceptsReturn" Value="True"/>
    <Setter Property="AcceptsTab" Value="False"/>
    <Setter Property="VerticalContentAlignment" Value="Top"/>
    <Setter Property="VerticalScrollBarVisibility" Value="Auto"/>
    <Setter Property="HorizontalScrollBarVisibility" Value="Disabled"/>
    <Setter Property="FocusVisualStyle" Value="{x:Null}"/>
  </Style>

  <!-- 인쇄 미리보기 · 설정 모달 창(New-WtPrintModal). 종이 내용 색(Print.Paper · Ink …)은 인쇄물 고정값, 창 틀은 3판 토큰이다 -->
  <SolidColorBrush x:Key="Print.Paper" Color="#FFFFFF"/>
  <SolidColorBrush x:Key="Print.Border" Color="#DAE0E6"/>
  <Style x:Key="Print.PreviewCard" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Padding" Value="12,12,12,8"/></Style>
  <Style x:Key="Print.Canvas" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Bg.Canvas}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource B.Border.Muted}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="CornerRadius" Value="{DynamicResource F.Radius.Control}"/>
  </Style>
  <Style x:Key="Print.PaperFrame" TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource Print.Paper}"/>
    <Setter Property="BorderBrush" Value="{DynamicResource Print.Border}"/>
    <Setter Property="BorderThickness" Value="1"/>
    <Setter Property="HorizontalAlignment" Value="Center"/>
    <Setter Property="VerticalAlignment" Value="Center"/>
  </Style>
  <Style x:Key="Print.ToolBar" TargetType="DockPanel"><Setter Property="Height" Value="32"/><Setter Property="Margin" Value="0,8,0,0"/></Style>
  <Style x:Key="Print.ToolBtn" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Width" Value="{DynamicResource F.Height.Compact}"/><Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/>
    <Setter Property="MinHeight" Value="0"/><Setter Property="Padding" Value="0"/>
  </Style>
  <Style x:Key="Print.FitBtn" TargetType="Button" BasedOn="{StaticResource Btn}">
    <Setter Property="Height" Value="{DynamicResource F.Height.Compact}"/><Setter Property="MinHeight" Value="0"/>
    <Setter Property="Padding" Value="12,0"/><Setter Property="FontSize" Value="{DynamicResource F.Caption}"/>
    <Setter Property="Margin" Value="4,0,0,0"/>
  </Style>
  <Style x:Key="Print.PageInfo" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="MinWidth" Value="64"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="4,0"/>
  </Style>
  <Style x:Key="Print.ZoomText" TargetType="TextBlock" BasedOn="{StaticResource T.Body}">
    <Setter Property="MinWidth" Value="48"/><Setter Property="TextAlignment" Value="Center"/><Setter Property="VerticalAlignment" Value="Center"/>
    <Setter Property="TextWrapping" Value="NoWrap"/><Setter Property="Margin" Value="4,0"/>
  </Style>
  <Style x:Key="Print.SettingsCard" TargetType="Border" BasedOn="{StaticResource Panel.Surface}"><Setter Property="Width" Value="280"/></Style>
  <Style x:Key="Print.SettingsBody" TargetType="StackPanel"><Setter Property="Margin" Value="14,12,14,12"/></Style>
  <Style x:Key="Print.Label" TargetType="TextBlock" BasedOn="{StaticResource T.Sub}">
    <Setter Property="FontSize" Value="{DynamicResource F.Body}"/><Setter Property="LineHeight" Value="{DynamicResource F.Body.LineHeight}"/>
    <Setter Property="Margin" Value="0,8,0,3"/><Setter Property="TextWrapping" Value="NoWrap"/>
  </Style>
  <Style x:Key="Print.Combo" TargetType="ComboBox" BasedOn="{StaticResource Combo}">
    <Setter Property="HorizontalAlignment" Value="Stretch"/>
    <Setter Property="ToolTipService.ShowOnDisabled" Value="True"/>
  </Style>
  <DataTemplate x:Key="Print.DestItem">
    <DockPanel>
      <TextBlock x:Name="DestIcon" DockPanel.Dock="Left" Text="{Binding IconText}" Style="{DynamicResource T.Icon}" FontSize="14" Foreground="{DynamicResource B.Text.Secondary}" Margin="0,0,8,0"/>
      <TextBlock x:Name="DestName" Text="{Binding Label}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    </DockPanel>
    <DataTemplate.Triggers>
      <DataTrigger Binding="{Binding IsPdf}" Value="True"><Setter TargetName="DestIcon" Property="Foreground" Value="{DynamicResource B.Accent}"/></DataTrigger>
      <DataTrigger Binding="{Binding Available}" Value="False">
        <Setter TargetName="DestIcon" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
        <Setter TargetName="DestName" Property="Foreground" Value="{DynamicResource B.Text.Disabled}"/>
      </DataTrigger>
    </DataTemplate.Triggers>
  </DataTemplate>
  <Style x:Key="Print.SegBox" TargetType="Border" BasedOn="{StaticResource Seg.Box}"><Setter Property="MinHeight" Value="{DynamicResource F.Height.Control}"/></Style>
  <Style x:Key="Print.Seg" TargetType="RadioButton" BasedOn="{StaticResource Seg}"><Setter Property="Padding" Value="8,0"/><Setter Property="HorizontalAlignment" Value="Stretch"/></Style>
  <Style x:Key="Print.Check" TargetType="CheckBox" BasedOn="{StaticResource Check}">
    <Setter Property="Margin" Value="0,1.5"/><Setter Property="MinHeight" Value="24"/>
  </Style>
  <Style x:Key="Print.Div" TargetType="Border" BasedOn="{StaticResource Divider}"><Setter Property="Margin" Value="0,8,0,8"/></Style>
  <Style x:Key="Print.Link" TargetType="Button" BasedOn="{StaticResource Btn.Link}">
    <Setter Property="HorizontalAlignment" Value="Left"/><Setter Property="Padding" Value="0,0"/><Setter Property="MinHeight" Value="24"/>
  </Style>
  <Style x:Key="Print.Bar" TargetType="DockPanel"><Setter Property="Height" Value="56"/><Setter Property="Margin" Value="16,0,8,0"/></Style>
</ResourceDictionary>
'@
}
$script:styles = $null

function Get-WtShellXaml {
@'
<Window {NS}
    Title="WorkTool" Style="{DynamicResource Shell.Window}"
    WindowStartupLocation="CenterScreen" WindowStyle="None" AllowsTransparency="True" ResizeMode="CanResize"
    Background="Transparent" UseLayoutRounding="True" SnapsToDevicePixels="True"
    TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Border Background="{DynamicResource B.Bg.Canvas}">
    <Grid>
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <DockPanel x:Name="TitleBar" Height="{DynamicResource F.Chrome.Height}" Background="{DynamicResource B.Bg.Canvas}">
        <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
          <!-- 빠른 적기(등록한 켜진 탭이 있을 때만). 이름 · 툴팁은 등록한 것으로 셸이 쓴다 -->
          <Button x:Name="CaptureButton" Style="{DynamicResource Btn.TitleAction}" WindowChrome.IsHitTestVisibleInChrome="True" Visibility="Collapsed" AutomationProperties.AutomationId="CaptureButton">
            <TextBlock Text="&#xE70B;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="HelpButton" Style="{DynamicResource Btn.TitleAction}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="도움말 (F1)" AutomationProperties.AutomationId="HelpButton" AutomationProperties.Name="도움말">
            <TextBlock Text="&#xE897;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="SettingsButton" Style="{DynamicResource Btn.TitleAction}" Margin="0,0,8,0" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="설정 (Ctrl+,)" AutomationProperties.AutomationId="SettingsButton" AutomationProperties.Name="설정">
            <TextBlock Text="&#xE713;" Style="{DynamicResource T.TitleActionIcon}"/>
          </Button>
          <Button x:Name="MinButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최소화" AutomationProperties.Name="최소화">
            <TextBlock Text="&#xE921;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <Button x:Name="MaxButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최대화" AutomationProperties.Name="최대화">
            <TextBlock x:Name="MaxGlyph" Text="&#xE922;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
          <Button x:Name="CloseButton" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기" AutomationProperties.Name="닫기">
            <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
          </Button>
        </StackPanel>
        <StackPanel Orientation="Horizontal">
          <Border x:Name="BrandLogo" Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
          <TextBlock Text="WorkTool" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center"/>
        </StackPanel>
      </DockPanel>
      <Grid Grid.Row="1">
        <Grid.ColumnDefinitions><ColumnDefinition x:Name="NavColumn" Width="Auto"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border x:Name="NavBorder" Width="{DynamicResource F.Nav.Width}" Background="{DynamicResource B.Bg.Canvas}">
            <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
              <StackPanel x:Name="NavPanel" Margin="8,8,8,0"/>
            </ScrollViewer>
        </Border>
        <Grid Grid.Column="1" Margin="0,0,8,8">
          <ContentControl x:Name="WarmHost" Focusable="False" Visibility="Hidden" IsHitTestVisible="False"/>
          <ContentControl x:Name="PageHost" Focusable="False"/>
        </Grid>
      </Grid>
      <StatusBar x:Name="StatusBar" Grid.Row="2" Style="{DynamicResource Shell.StatusBar}" AutomationProperties.AutomationId="StatusBar">
        <StatusBarItem Style="{DynamicResource Shell.StatusBarItem}">
        <DockPanel Margin="40,0,4,0">
          <StackPanel x:Name="StatusRight" DockPanel.Dock="Right" Orientation="Horizontal" FlowDirection="RightToLeft"/>
          <Grid x:Name="StatusLeft"/>
        </DockPanel>
        </StatusBarItem>
      </StatusBar>
      <Border x:Name="Frame" Grid.RowSpan="3" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
    </Grid>
  </Border>
</Window>
'@
}

function Add-WtHeadingStyles($Styles) {
    $parents=0,1,2,2,4,5
    $margins=@(@(24,12),@(24,8),@(16,8),@(16,4))
    foreach ($level in 1..6) {
        $parent=$parents[$level-1]
        $paragraph=[Windows.Style]::new([Windows.Documents.Paragraph],$Styles["Md.H$parent"])
        $boxBase=if ($parent) { "Memo.IslandH$parent" } else { 'Memo.Island' }
        $box=[Windows.Style]::new([Windows.Controls.TextBox],$Styles[$boxBase])
        foreach ($style in $paragraph,$box) {
            $token="F.Memo.H$level"
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::FontSizeProperty,[Windows.DynamicResourceExtension]::new($token)))
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::FontWeightProperty,[Windows.DynamicResourceExtension]::new("$token.Weight")))
            $style.Setters.Add([Windows.Setter]::new([Windows.Documents.Block]::LineHeightProperty,[Windows.DynamicResourceExtension]::new("$token.LineHeight")))
            if ($level -eq 6) {
                $style.Setters.Add([Windows.Setter]::new([Windows.Documents.TextElement]::ForegroundProperty,[Windows.DynamicResourceExtension]::new('B.SubText')))
            }
        }
        if ($level -le $margins.Count) {
            $top,$bottom=$margins[$level-1]
            $paragraph.Setters.Add([Windows.Setter]::new([Windows.Documents.Block]::MarginProperty,[Windows.Thickness]::new(0,$top,0,$bottom)))
        }
        $Styles["Md.H$level"]=$paragraph
        $Styles["Memo.IslandH$level"]=$box
    }
}

function Get-WtStyleDictionary([ValidateSet('Base','Calendar','Table','Document','Ledger','Find','Editor','All')][string]$Group='All') {
    if (-not $script:styles) {
        foreach ($targetType in [Windows.FrameworkElement], [Windows.FrameworkContentElement]) {
            if ([Windows.Controls.ToolTipService]::InitialShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 400) {
                [Windows.Controls.ToolTipService]::InitialShowDelayProperty.OverrideMetadata($targetType, [Windows.FrameworkPropertyMetadata]::new(400))
            }
            if ([Windows.Controls.ToolTipService]::BetweenShowDelayProperty.GetMetadata($targetType).DefaultValue -ne 100) {
                [Windows.Controls.ToolTipService]::BetweenShowDelayProperty.OverrideMetadata($targetType, [Windows.FrameworkPropertyMetadata]::new(100))
            }
        }
        $script:styles = [Windows.Markup.XamlReader]::Parse($script:styleParts.Base.Replace('{NS}', $script:ns))
        $script:styles['Input'].Setters.Add([Windows.EventSetter]::new([Windows.UIElement]::GotKeyboardFocusEvent,
            [Windows.Input.KeyboardFocusChangedEventHandler]{ param($s, $e) Select-WtInputOnTab $s $e }))
        $script:styles['Task.Text'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if (-not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        $script:styles['Table.Cell'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if (-not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        $script:styles['Table.Names'].Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::ToolTipOpeningEvent,
            [Windows.Controls.ToolTipEventHandler]{ param($s, $e) if ([string]$s.ToolTip -ceq $s.Text -and -not (Test-WtTextClipped $s)) { $e.Handled = $true } }))
        Register-WtMenuGuard
        Register-WtInputMenu
    }
    if ($Group -ne 'Base' -and ($Group -eq 'All' -or $script:styleParts[$Group])) {
        $groups = if ($Group -eq 'All') { 'Calendar','Table','Document','Ledger','Find','Editor' }
            elseif ($Group -eq 'Ledger') { 'Table','Ledger' } else { $Group }
        foreach ($name in $groups) {
            if ($script:styleParts[$name]) {
                $options=[Xaml.XamlObjectWriterSettings]::new()
                $options.RootObjectInstance=$script:styles
                $source=[IO.StringReader]::new($script:styleParts[$name].Replace('{NS}', $script:ns))
                try {
                    $reader=[Xaml.XamlXmlReader]::new($source,[Windows.Markup.XamlReader]::GetWpfSchemaContext())
                    $writer=[Xaml.XamlObjectWriter]::new($reader.SchemaContext,$options)
                    [Xaml.XamlServices]::Transform($reader,$writer)
                    if ($name -eq 'Editor') { Add-WtHeadingStyles $script:styles }
                    $script:styleParts[$name]=$null
                } finally { $source.Dispose() }
            }
        }
    }
    $script:styles
}

function Test-WtTextClipped($Text) {
    if (-not $Text.Text) { return $false }
    if ($Text.Text.Contains("`n")) { return $true }
    $face = [Windows.Media.Typeface]::new($Text.FontFamily, $Text.FontStyle, $Text.FontWeight, $Text.FontStretch)
    $full = [Windows.Media.FormattedText]::new($Text.Text, [Globalization.CultureInfo]::CurrentUICulture, $Text.FlowDirection, $face, $Text.FontSize, $Text.Foreground, $null,
        [Windows.Media.TextOptions]::GetTextFormattingMode($Text), [Windows.Media.VisualTreeHelper]::GetDpi($Text).PixelsPerDip)
    $full.WidthIncludingTrailingWhitespace -gt $Text.ActualWidth - $Text.Padding.Left - $Text.Padding.Right + 0.5
}

function Add-WtViewStyles($View) {
    if ($View -isnot [Windows.FrameworkElement]) { return }
    $dictionaries = $View.Resources.MergedDictionaries
    $styles=Get-WtStyleDictionary Base
    if (!$dictionaries.Contains($styles)) { $dictionaries.Add($styles) }
}

function ConvertFrom-WtXaml([string]$Xaml) {
    [Windows.Markup.XamlReader]::Parse($Xaml.Replace('{NS}', $script:ns))
}

function Get-WtNamedElements($Root, [string]$Xaml) {
    $map = @{}
    foreach ($m in [regex]::Matches($Xaml, 'x:Name="([A-Za-z0-9_]+)"')) {
        $name = $m.Groups[1].Value
        $map[$name] = $Root.FindName($name)
    }
    $map
}

function Set-WtStyle($Element, [string]$Key) {
    $Element.SetResourceReference([Windows.FrameworkElement]::StyleProperty, $Key)
}

$script:dpCache = [Collections.Generic.Dictionary[string, object]]::new([StringComparer]::Ordinal)

function Set-WtResource($Element, [string]$Property, [string]$Key) {
    $type = $Element.GetType()
    $cacheKey = "$($type.FullName)|$Property"
    $dp = $null
    if (-not $script:dpCache.TryGetValue($cacheKey, [ref]$dp)) {
        $field = $type.GetField("${Property}Property",
            [Reflection.BindingFlags]'Public, Static, FlattenHierarchy')
        if (-not $field) { throw "$($type.Name)에 $Property 속성이 없습니다." }
        $dp = $field.GetValue($null)
        $script:dpCache[$cacheKey] = $dp
    }
    $Element.SetResourceReference($dp, $Key)
}

function New-WtText([string]$Text, [string]$Style = 'T.Body') {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $Text
    Set-WtStyle $t $Style
    $t
}

function New-WtIcon([int]$Code) {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = [string][char]$Code
    Set-WtStyle $t 'T.Icon'
    $t
}

function New-WtStack([ValidateSet('Vertical', 'Horizontal')][string]$Orientation = 'Vertical', [double]$Gap = 0) {
    $p = [Windows.Controls.StackPanel]::new()
    $p.Orientation = $Orientation
    $p.Tag = $Gap
    $p
}

function Add-WtChild($Panel, $Child) {
    $gap = if ($Panel.Tag -is [double]) { [double]$Panel.Tag } else { 0 }
    if ($Panel.Children.Count -gt 0 -and $gap -gt 0 -and $Child -is [Windows.FrameworkElement]) {
        $m = $Child.Margin
        if ($Panel.Orientation -eq 'Horizontal') {
            $Child.Margin = [Windows.Thickness]::new($m.Left + $gap, $m.Top, $m.Right, $m.Bottom)
        } else {
            $Child.Margin = [Windows.Thickness]::new($m.Left, $m.Top + $gap, $m.Right, $m.Bottom)
        }
    }
    [void]$Panel.Children.Add($Child)
    $Child
}

function New-WtCard {
    $b = [Windows.Controls.Border]::new()
    Set-WtStyle $b 'Card'
    $b
}

function New-WtCardHeader([string]$Title, [string]$Count, [string]$LinkText, [string]$LinkPage) {
    $g = [Windows.Controls.DockPanel]::new()
    $g.LastChildFill = $true
    $g.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    if ($LinkText) {
        $b = New-WtButton $LinkText -Kind Link
        $b.Tag = $LinkPage
        $b.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($b, 'Right')
        [void]$g.Children.Add($b)
    }
    $head = New-WtText $Title 'T.H2'
    if ($Count) {
        $run = [Windows.Documents.Run]::new("  $Count")
        $run.FontWeight = 'Normal'
        $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.SubText')
        $head.Inlines.Add($run)
    }
    $head.VerticalAlignment = 'Center'
    [void]$g.Children.Add($head)
    $g
}

function New-WtPartRow([string]$Title, [int]$Icon) {
    $row = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $row 'Part.Row'
    $dock = [Windows.Controls.DockPanel]::new()
    $glyph = New-WtIcon $Icon
    Set-WtResource $glyph 'Foreground' 'B.Text.Secondary'
    $glyph.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    [Windows.Controls.DockPanel]::SetDock($glyph, 'Left')
    $label = New-WtText $Title 'T.Body'
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    foreach ($x in @($glyph, $label)) { [void]$dock.Children.Add($x) }
    $row.Content = $dock
    [Windows.Automation.AutomationProperties]::SetName($row, $Title)
    $row
}

function New-WtPartListHead([string]$Title, [object[]]$Buttons = @(), [string]$Count = '') {
    $root = [Windows.Controls.DockPanel]::new()
    Set-WtStyle $root 'Part.ListHead'
    $label = New-WtText $Title 'T.H2'
    if ($Buttons.Count) {
        $side = New-WtStack Horizontal 4
        $side.VerticalAlignment = 'Center'
        foreach ($button in $Buttons) { $button.VerticalAlignment = 'Center'; [void](Add-WtChild $side $button) }
        [Windows.Controls.DockPanel]::SetDock($side, 'Right')
        [void]$root.Children.Add($side)
        $label.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
    }
    $label.TextWrapping = 'NoWrap'
    $label.TextTrimming = 'CharacterEllipsis'
    $label.VerticalAlignment = 'Center'
    $run = [Windows.Documents.Run]::new($(if ($Count) { "  $Count" } else { '' }))
    $run.FontWeight = 'Normal'
    $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary')
    $label.Inlines.Add($run)
    [void]$root.Children.Add($label)
    @{ Root = $root; Title = $label; Count = $run }
}

function New-WtButton([string]$Text, [string]$Kind = 'Default', [int]$Icon = 0, [string]$ToolTip) {
    $b = [Windows.Controls.Button]::new()
    switch ($Kind) {
        'Primary' { Set-WtStyle $b 'Btn.Primary' }
        'Danger' { Set-WtStyle $b 'Btn.Danger' }
        'Icon' { Set-WtStyle $b 'Btn.Icon' }
        'Link' { Set-WtStyle $b 'Btn.Link' }
        default { Set-WtStyle $b 'Btn' }
    }
    $b.Content = New-WtButtonContent $Text $Icon
    if ($ToolTip) { $b.ToolTip = $ToolTip }
    $b
}

function New-WtButtonContent([string]$Text, [int]$Icon = 0) {
    if ($Icon -and $Text) {
        $row = New-WtStack Horizontal 8
        [void](Add-WtChild $row (New-WtIcon $Icon))
        $label = [Windows.Controls.TextBlock]::new()
        $label.Text = $Text
        $label.VerticalAlignment = 'Center'
        [void](Add-WtChild $row $label)
        return $row
    }
    if ($Icon) { return New-WtIcon $Icon }
    $Text
}

function New-WtSegmented([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnChange, [switch]$Stretch) {
    $box = [Windows.Controls.Border]::new()
    Set-WtStyle $box 'Seg.Box'
    $box.HorizontalAlignment = if ($Stretch) { 'Stretch' } else { 'Left' }
    $row = if ($Stretch) { [Windows.Controls.Primitives.UniformGrid]@{ Rows = 1 } } else { New-WtStack Horizontal }
    foreach ($o in $Options) {
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Seg'
        $rb.GroupName = $Group
        $rb.Content = $o[1]
        $rb.Tag = @{ Value = $o[0]; OnChange = $OnChange }
        $rb.IsChecked = ($o[0] -eq $Selected)
        $rb.Add_Checked({ param($s, $e) & $s.Tag.OnChange $s.Tag.Value })
        [void](Add-WtChild $row $rb)
    }
    $box.Child = $row
    $box
}

function New-WtSearchBox([string]$Hint = '검색', [switch]$Compact) {
    $g = [Windows.Controls.Grid]::new()
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Compact) { Set-WtResource $box 'MinHeight' 'F.Height.Compact'; Set-WtResource $box 'Height' 'F.Height.Compact' }
    $box.Padding = [Windows.Thickness]::new(32, 0, 10, 0)
    $icon = New-WtIcon 0xE721
    Set-WtResource $icon 'Foreground' 'B.Text.Tertiary'
    Set-WtResource $icon 'FontSize' 'F.Body'
    $icon.HorizontalAlignment = 'Left'
    $icon.Margin = [Windows.Thickness]::new(10, 0, 0, 0)
    $icon.IsHitTestVisible = $false
    $hintText = New-WtText $Hint 'T.Sub'   # $hint로 쓰면 [string]$Hint와 같은 변수가 된다
    $hintText.VerticalAlignment = 'Center'
    $hintText.Margin = [Windows.Thickness]::new(32, 0, 0, 0)
    Set-WtResource $hintText 'Foreground' 'B.Text.Tertiary'
    Set-WtResource $hintText 'FontSize' 'F.Body'
    $hintText.IsHitTestVisible = $false
    $box.Tag = $hintText
    $box.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$g.Children.Add($box)
    [void]$g.Children.Add($icon)
    [void]$g.Children.Add($hintText)
    @{ Root = $g; Box = $box }
}

# ---- 찾기 · 바꾸기 막대 (메모 · 작업계획서)
function New-WtFindBar([string]$Setting, [string]$IdPrefix) {
    [void](Get-WtStyleDictionary Find)
    $bar = [Windows.Controls.Border]::new()
    Set-WtStyle $bar 'Find.Bar'
    [Windows.Input.FocusManager]::SetIsFocusScope($bar, $true)
    $bar.Visibility = 'Collapsed'
    $rows = New-WtStack Vertical 8

    [Windows.Controls.Grid]::SetIsSharedSizeScope($rows, $true)
    $top = [Windows.Controls.Grid]::new()
    $top.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $actions = [Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $top.ColumnDefinitions.Add($actions)
    $optionsColumn = [Windows.Controls.ColumnDefinition]::new(); $optionsColumn.Width = 'Auto'
    $top.ColumnDefinitions.Insert(1, $optionsColumn)
    $options = New-WtStack Horizontal 4
    Set-WtStyle $options 'Find.Options'
    $options.VerticalAlignment = 'Center'
    $optionSlot = [Windows.Controls.Grid]::new()
    [Windows.Controls.Grid]::SetColumn($optionSlot, 1)
    [void]$optionSlot.Children.Add($options)
    [void]$top.Children.Add($optionSlot)
    $case = New-WtFindOption $Setting 'case' 'Aa' '대소문자 구분' "$IdPrefix-Case" 'Alt+C'
    $regex = New-WtFindOption $Setting 'regex' '.*' '정규식' "$IdPrefix-Regex" 'Alt+R'
    foreach ($option in $case, $regex) { [void](Add-WtChild $options $option) }
    $topActions = New-WtStack Horizontal
    $topActions.HorizontalAlignment = 'Right'
    [Windows.Controls.Grid]::SetColumn($topActions, 2)
    [void]$top.Children.Add($topActions)
    $close = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip '닫기 (Esc)'
    $next = New-WtButton '' -Kind Icon -Icon 0xE74B -ToolTip '다음 찾기 (Enter · F3)'
    $prev = New-WtButton '' -Kind Icon -Icon 0xE74A -ToolTip '이전 찾기 (Shift+Enter · Shift+F3)'
    $count = New-WtText '' 'T.Sub'
    $count.VerticalAlignment = 'Center'
    $count.Margin = [Windows.Thickness]::new(8, 0, 8, 0)
    foreach ($c in $count, $prev, $next, $close) { [void](Add-WtChild $topActions $c) }
    $sb = New-WtSearchBox '찾기'
    [void]$top.Children.Add($sb.Root)
    [void](Add-WtChild $rows $top)

    $low = [Windows.Controls.Grid]::new()
    $low.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $actions = [Windows.Controls.ColumnDefinition]::new(); $actions.Width = 'Auto'; $actions.SharedSizeGroup = 'FindActions'
    $low.ColumnDefinitions.Add($actions)
    $space = [Windows.Controls.ColumnDefinition]::new()
    $space.Width = [Windows.GridLength]::new(0)
    [void][Windows.Data.BindingOperations]::SetBinding($space, [Windows.Controls.ColumnDefinition]::WidthProperty,
        [Windows.Data.Binding]@{ Source = $optionSlot; Path = 'ActualWidth' })
    $low.ColumnDefinitions.Insert(1, $space)
    $lowActions = New-WtStack Horizontal
    [Windows.Controls.Grid]::SetColumn($lowActions, 2)
    [void]$low.Children.Add($lowActions)
    $all = New-WtButton '모두 바꾸기' -ToolTip '찾은 것을 모두 바꿉니다'
    $one = New-WtButton '바꾸기' -ToolTip '고른 곳을 바꾸고 다음을 찾습니다 (Enter)'
    $one.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $all.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    foreach ($c in $one, $all) {
        [void](Add-WtChild $lowActions $c)
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($c, $true)
    }
    $replaceRoot = [Windows.Controls.Grid]::new()
    $rep = [Windows.Controls.TextBox]::new()
    Set-WtStyle $rep 'Input'
    $hint = New-WtText '바꿀 글' 'Input.Hint'
    $rep.Tag = $hint
    $rep.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$replaceRoot.Children.Add($rep)
    [void]$replaceRoot.Children.Add($hint)
    $rep.ToolTip = '바꿀 글'
    [void]$low.Children.Add($replaceRoot)
    [void](Add-WtChild $rows $low)
    $bar.Child = $rows
    $validation = [Windows.Data.Binding]::new('Value')
    $validation.Source = [pscustomobject]@{ Value = '' }
    $find = @{ Bar = $bar; Rows = $rows; Query = $sb.Box; QueryRoot = $sb.Root; Count = $count; ReplaceRow = $low; Replace = $rep; ReplaceRoot = $replaceRoot
        Case = $case; Regex = $regex; Prev = $prev; Next = $next; Close = $close; One = $one; All = $all; Error = ''
        Total = 0; ReplaceTips = @($one.ToolTip, $all.ToolTip)
        Validation = $sb.Box.SetBinding([Windows.FrameworkElement]::UidProperty, $validation) }
    Update-WtFindBarButtons $find
    $find
}

function New-WtFindOption([string]$Setting, [string]$Option, [string]$Text, [string]$Name, [string]$Id, [string]$Key) {
    $button = [Windows.Controls.Primitives.ToggleButton]::new()
    Set-WtStyle $button 'Find.Option'
    $button.Content = $Text; $button.ToolTip = "$Name ($Key)"
    [Windows.Automation.AutomationProperties]::SetAutomationId($button, $Id)
    [Windows.Automation.AutomationProperties]::SetName($button, $Name)
    $button.IsChecked = (Get-WtSetting "$Setting.$Option") -eq $true
    $button.Tag = @{ Setting = "$Setting.$Option"; Option = $Option }
    $button.Add_Checked({ param($s, $e) if (-not $s.Tag.Syncing) { Set-WtSetting $s.Tag.Setting $true } })
    $button.Add_Unchecked({ param($s, $e) if (-not $s.Tag.Syncing) { Set-WtSetting $s.Tag.Setting $false } })
    $button
}

function Set-WtFindBarError($Find, [string]$Reason = '') {
    $Find.Error = $Reason
    Update-WtFindBarButtons $Find
    Set-WtStyle $Find.Count $(if ($Reason) { 'T.Error' } else { 'T.Sub' })
    if ($Reason) {
        [Windows.Controls.Validation]::MarkInvalid($Find.Validation,
            [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $Find.Validation, $Reason, $null))
        $Find.Query.Padding = [Windows.Thickness]::new(32, 0, 32, 0)
        $Find.Count.Text = '식 오류'
        $Find.Count.ToolTip = $Reason
    } else {
        [Windows.Controls.Validation]::ClearInvalid($Find.Validation)
        $Find.Query.Padding = [Windows.Thickness]::new(32, 0, 10, 0)
        $Find.Count.ToolTip = $null
    }
}

function Update-WtFindBarButtons($Find, [string]$Blocked = '') {
    $reason = if ($Find.Error) { '찾기 식을 고치면 바꿀 수 있습니다.' } elseif ($Blocked) { $Blocked } elseif ($Find.Total -le 0) { '찾은 것이 없습니다.' } else { $null }
    $i = 0
    foreach ($button in $Find.One, $Find.All) {
        $button.IsEnabled = -not [bool]$reason
        $button.ToolTip = if ($reason) { $reason } else { $Find.ReplaceTips[$i] }
        $i++
    }
}

function Get-WtFindProblem([Exception]$Problem) {
    while ($Problem.InnerException) { $Problem = $Problem.InnerException }
    if ($Problem -is [Text.RegularExpressions.RegexMatchTimeoutException]) { return '식이 너무 오래 걸립니다. 식을 좁히세요.' }
    if ($Problem -isnot [Text.RegularExpressions.RegexParseException]) { return }
    switch ([string]$Problem.Error) {
        'InsufficientClosingParentheses' { return '닫는 괄호 )가 모자랍니다.' }
        'InsufficientOpeningParentheses' { return '여는 괄호 (가 모자랍니다.' }
        'UnterminatedBracket' { return '[ ]의 닫는 ]가 없습니다.' }
        'QuantifierAfterNothing' { return '반복(* + ? {})할 글자가 앞에 없습니다.' }
        'UnescapedEndingBackslash' { return '끝의 \가 혼자 있습니다.' }
    }
    '정규식을 확인하세요. ({0}번째 글자 근처)' -f $Problem.Offset
}

# .NET 바꾸기 표기와 sed의 \1~\9, \n, \t, \\를 함께 받는다. 알 수 없는 역슬래시는 그대로 둔다.
function ConvertTo-WtRegexReplacement([string]$Text) {
    $sb = [Text.StringBuilder]::new()
    for ($i = 0; $i -lt $Text.Length; $i++) {
        $c = $Text[$i]
        if ($c -ne '\' -or $i + 1 -ge $Text.Length) { [void]$sb.Append($c); continue }
        $i++; $c = $Text[$i]
        switch -CaseSensitive ($c) {
            { $_ -ge '1' -and $_ -le '9' } { [void]$sb.Append('${').Append($c).Append('}') }
            'n' { [void]$sb.Append("`n") }
            't' { [void]$sb.Append("`t") }
            '\' { [void]$sb.Append('\') }
            default { [void]$sb.Append('\').Append($c) }
        }
    }
    $sb.ToString()
}

function Invoke-WtFindOptionKey($Find, $Key, $Modifiers) {
    if ($Modifiers -ne [Windows.Input.ModifierKeys]::Alt -or -not $Find.Bar.IsKeyboardFocusWithin) { return $false }
    $button = switch ([string]$Key) { 'C' { $Find.Case }; 'R' { $Find.Regex } }
    if (-not $button) { return $false }
    $button.IsChecked = -not $button.IsChecked
    $true
}
Export-ModuleMember -Function New-WtFindBar, Set-WtFindBarError, Update-WtFindBarButtons, Get-WtFindProblem, ConvertTo-WtRegexReplacement, Invoke-WtFindOptionKey

function New-WtTag([string]$Text, [string]$Bg = 'Bg.Selected', [string]$Fg = 'Accent.Text', [int]$Icon = 0) {
    $b = [Windows.Controls.Border]::new()
    Set-WtStyle $b 'Chip'
    $b.VerticalAlignment = 'Center'
    $b.HorizontalAlignment = 'Left'
    Set-WtResource $b 'Background' "B.$Bg"
    $row = New-WtStack Horizontal 4
    if ($Icon) {
        $i = New-WtIcon $Icon
        Set-WtResource $i 'FontSize' 'F.Small'
        Set-WtResource $i 'Foreground' "B.$Fg"
        [void](Add-WtChild $row $i)
    }
    $t = New-WtText $Text 'T.Sub'
    Set-WtResource $t 'Foreground' "B.$Fg"
    $t.FontWeight = 'Normal'
    $t.TextWrapping = 'NoWrap'
    [void](Add-WtChild $row $t)
    $b.Child = $row
    $b
}

function New-WtFilterChip([string]$Text, [switch]$Open, [switch]$Trim) {
    $root = [Windows.Controls.Border]::new()
    Set-WtStyle $root 'Chip.Filter'
    $layers = [Windows.Controls.Grid]::new()
    $outline = [Windows.Controls.Border]::new()
    Set-WtResource $outline 'CornerRadius' 'F.Radius.Control'
    Set-WtResource $outline 'BorderBrush' 'B.Border.Default'
    $outline.BorderThickness = [Windows.Thickness]::new(1)
    $outline.IsHitTestVisible = $false
    [void]$layers.Children.Add($outline)
    $row = New-WtStack Horizontal $(if ($Open) { 0 } else { 4 })
    $label = New-WtText $Text 'T.Sub'
    Set-WtResource $label 'Foreground' 'B.Text.Primary'
    $label.VerticalAlignment = 'Center'
    $label.TextWrapping = 'NoWrap'
    $button = $null
    if ($Open -or $Trim) { $label.TextTrimming = 'CharacterEllipsis'; $label.MaxWidth = 288 }
    if ($Open) {
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Chip.Open'; $button.Content = $label
        [Windows.Automation.AutomationProperties]::SetName($button, $Text)
        [void](Add-WtChild $row $button)
    } else {
        $row.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        [void](Add-WtChild $row $label)
    }
    $remove = [Windows.Controls.Button]::new()
    Set-WtStyle $remove 'Chip.Remove'
    $remove.ToolTip = $Text
    [Windows.Automation.AutomationProperties]::SetName($remove, $Text)
    [void](Add-WtChild $row $remove)
    [void]$layers.Children.Add($row)
    $root.Child = $layers
    @{ Root = $root; Remove = $remove; Open = $button }
}

function New-WtPageHeader([string]$Title, [string]$Sub, $Right) {
    $d = [Windows.Controls.DockPanel]::new()
    $d.Margin = [Windows.Thickness]::new(8, 12, 8, 12)
    if ($Right) {
        [Windows.Controls.DockPanel]::SetDock($Right, 'Right')
        $Right.VerticalAlignment = 'Bottom'
        [void]$d.Children.Add($Right)
    }
    $col = New-WtStack Vertical 4
    if ($Sub) { [void](Add-WtChild $col (New-WtText $Sub 'T.Sub')) }
    [void](Add-WtChild $col (New-WtText $Title 'T.Title'))
    [void]$d.Children.Add($col)
    $d
}

function New-WtPage([switch]$Fill) {
    if ($Fill) {
        $dock = [Windows.Controls.DockPanel]::new()
        $dock.LastChildFill = $true
        return @{ Root = $dock; Panel = $dock }
    }
    $sv = [Windows.Controls.ScrollViewer]::new()
    $sv.VerticalScrollBarVisibility = 'Auto'
    $sv.HorizontalScrollBarVisibility = 'Disabled'
    $sv.Focusable = $false
    $panel = New-WtStack Vertical 8
    $sv.Content = $panel
    @{ Root = $sv; Panel = $panel }
}

$script:wheelRelaying = $false
function Enable-WtParentMouseWheel($Control) {
    $Control.Add_PreviewMouseWheel({
        param($s, $e)
        if ($script:wheelRelaying) { return }
        $src = $e.OriginalSource -as [Windows.DependencyObject]
        if ($src -and -not [object]::ReferenceEquals([Windows.PresentationSource]::FromDependencyObject($src), [Windows.PresentationSource]::FromVisual($s))) { return }
        $sv = $s -as [Windows.Controls.ScrollViewer]
        if ([Windows.Input.Keyboard]::Modifiers -eq 'Shift' -and $sv -and $sv.ScrollableWidth -gt 0) {
            $sv.ScrollToHorizontalOffset($sv.HorizontalOffset - $e.Delta / 120 * 48)
            $e.Handled = $true; return
        }
        $vis = [Windows.Controls.ScrollViewer]::GetVerticalScrollBarVisibility($s)
        if ($sv) { $vis = $sv.VerticalScrollBarVisibility }
        if ($vis -ne 'Disabled' -and $sv -and $sv.ScrollableHeight -gt 0) { return }
        $up = [Windows.Media.VisualTreeHelper]::GetParent($s)
        while ($up -and $up -isnot [Windows.UIElement]) { $up = [Windows.Media.VisualTreeHelper]::GetParent($up) }
        if (-not $up) { return }
        $e.Handled = $true
        $a = [Windows.Input.MouseWheelEventArgs]::new($e.MouseDevice, $e.Timestamp, $e.Delta)
        $a.RoutedEvent = [Windows.UIElement]::MouseWheelEvent
        $a.Source = $s
        $script:wheelRelaying = $true
        try { $up.RaiseEvent($a) } finally { $script:wheelRelaying = $false }
    })
}

function New-WtEmptyState([string]$Text, [object[]]$Buttons) {
    $root = New-WtStack Vertical 12
    $root.HorizontalAlignment = 'Center'; $root.VerticalAlignment = 'Center'
    $label = New-WtText $Text 'T.Sub'; $label.HorizontalAlignment = 'Center'
    [void](Add-WtChild $root $label)
    if ($Buttons.Count -eq 1) { $Buttons[0].HorizontalAlignment = 'Center'; [void](Add-WtChild $root $Buttons[0]) }
    elseif ($Buttons.Count) {
        $row = New-WtStack Horizontal 8; $row.HorizontalAlignment = 'Center'
        foreach ($button in $Buttons) { [void](Add-WtChild $row $button) }
        [void](Add-WtChild $root $row)
    }
    @{ Root = $root; Text = $label }
}

$script:ko = [Globalization.CultureInfo]::GetCultureInfo('ko-KR')

<#
화면에 보이는 날짜 글은 여기 한 곳에서 만든다. 모양을 바꾸면 모든 탭이 따라 바뀐다(디자인 4절 「날짜 표기」).
  Format-WtDate $날 -Kind text    제목 · 문장     12월 22일 화요일
  Format-WtDate $날 -Kind table   표 · 목록 줄    12-22 (화), 다른 해는 2025-12-22
  Format-WtDate $날 -Kind memo    메모 목록       오늘 14:05 · 올해 12-22 · 그 전 25-12-27
  Format-WtDate $날 '서식'        서식 그대로(한국어). 달 머리글 'yyyy년 M월' · 요일만 'ddd'
  -End 날   여러 날(끝이 같은 날이면 하루로 쓴다). text 11월 3일 ~ 6일(바뀐 달 · 해만 더 쓴다), table 12-02 ~ 12-05
  -Time     시각을 붙인다. text 12월 22일 화요일 14:05, table 12-22 14:05(요일 없음)
  -Year     auto = 올해가 아니면 해를 쓴다(여러 날은 한쪽만 올해가 아니어도 양쪽에) · none = 쓰지 않는다.
            생략하면 table은 auto, text는 none이다. 표 머리에 해가 보이는 표는 none을 준다
입력 칸 · 저장 값은 이 함수가 아니라 ConvertTo-WtDateText(yyyy-MM-dd)를 쓴다.
#>
function Format-WtDate {
    [CmdletBinding(DefaultParameterSetName = 'Format')]
    param(
        [Parameter(Mandatory, Position = 0)][datetime]$Date,
        [Parameter(Mandatory, Position = 1, ParameterSetName = 'Format')][string]$Format,
        [Parameter(Mandatory, ParameterSetName = 'Kind')][ValidateSet('text', 'table', 'memo')][string]$Kind,
        [Parameter(ParameterSetName = 'Kind')][Nullable[datetime]]$End,
        [Parameter(ParameterSetName = 'Kind')][switch]$Time,
        [Parameter(ParameterSetName = 'Kind')][switch]$Short,
        [Parameter(ParameterSetName = 'Kind')][ValidateSet('auto', 'none')][string]$Year,
        [Parameter(ParameterSetName = 'Kind')][datetime]$Today = [datetime]::Today
    )
    if (-not $Kind) { return $Date.ToString($Format, $script:ko) }
    if ($Kind -eq 'memo') {
        return $Date.ToString($(if ($Date.Date -eq $Today.Date -and $Short) { 'HH:mm' } elseif ($Date.Date -eq $Today.Date) { "'오늘' HH:mm" } elseif ($Date.Year -eq $Today.Year) { 'MM-dd' } else { 'yy-MM-dd' }), $script:ko)
    }
    $range = $null -ne $End -and $End.Date -gt $Date.Date
    $auto = if ($Year) { $Year -eq 'auto' } else { $Kind -eq 'table' }
    $showYear = $auto -and ($Date.Year -ne $Today.Year -or ($range -and $End.Year -ne $Today.Year))
    $clock = if ($Time) { ' HH:mm' } else { '' }
    if ($Kind -eq 'table') {
        $day = if ($showYear) { 'yyyy-MM-dd' } else { 'MM-dd' }
        if ($range) { return "$($Date.ToString("$day$clock", $script:ko)) ~ $($End.ToString("$day$clock", $script:ko))" }
        return $Date.ToString($(if ($showYear -or $Time) { "$day$clock" } else { 'MM-dd (ddd)' }), $script:ko)
    }
    $day = if ($showYear) { 'yyyy년 M월 d일' } else { 'M월 d일' }
    if (-not $range) { return $Date.ToString("$day dddd$clock", $script:ko) }
    $last = if ($End.Year -ne $Date.Year) { 'yyyy년 M월 d일' } elseif ($End.Month -ne $Date.Month) { 'M월 d일' } else { 'd일' }
    "$($Date.ToString("$day$clock", $script:ko)) ~ $($End.ToString("$last$clock", $script:ko))"
}

function Show-WtMessage([string]$Text, [string]$Title = 'WorkTool', [string]$Icon = 'Information') {
    if ($script:messageProbe) { & $script:messageProbe $Text $Title; return }
    [void][Windows.MessageBox]::Show($Text, $Title, 'OK', $Icon)
}

function Confirm-WtYesNo([string]$Text, [string]$Title = 'WorkTool') {
    if ($script:messageProbe) { & $script:messageProbe $Text $Title; return $false }
    [Windows.MessageBox]::Show($Text, $Title, 'YesNo', 'Question') -eq 'Yes'
}

function Show-WtError($ErrorRecord, [string]$Where = '') {
    $msg = if ($ErrorRecord -is [Management.Automation.ErrorRecord]) {
        $pos = if ($ErrorRecord.InvocationInfo) { $ErrorRecord.InvocationInfo.PositionMessage } else { '' }
        "$($ErrorRecord.Exception.Message)`n`n위치: $pos"
    } elseif ($ErrorRecord -is [Exception]) {
        "$($ErrorRecord.Message)`n`n$($ErrorRecord.StackTrace)"
    } else { [string]$ErrorRecord }
    Write-WtErrorLog $Where "$msg`n$($ErrorRecord.ScriptStackTrace)"
    if ($Where) { $msg = "[$Where]`n$msg" }
    try { Show-WtMessage $msg 'WorkTool 오류' 'Error' } catch { Write-Host $msg }
}

function New-WtTaskGrid {
    $grid = ConvertFrom-WtXaml @'
<DataGrid {NS} AutoGenerateColumns="False" IsReadOnly="True" CanUserAddRows="False" CanUserDeleteRows="False"
  HeadersVisibility="Column" SelectionMode="Single" SelectionUnit="FullRow" BorderThickness="0" IsSynchronizedWithCurrentItem="False"
  Background="{DynamicResource B.Bg.Surface}" Foreground="{DynamicResource B.Text.Primary}"
  FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}"
  RowStyle="{DynamicResource Task.Row}" CellStyle="{DynamicResource Task.Cell}" ColumnHeaderStyle="{DynamicResource Task.Header}"
  GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="{DynamicResource B.Border.Muted}"
  RowHeight="{DynamicResource F.Height.Control}" ColumnHeaderHeight="{DynamicResource F.Height.Control}"
  EnableRowVirtualization="True" EnableColumnVirtualization="True"
  VirtualizingPanel.IsVirtualizingWhenGrouping="True" VirtualizingPanel.VirtualizationMode="Recycling" ScrollViewer.CanContentScroll="True">
  <DataGrid.Columns>
    <DataGridTemplateColumn Header="" Width="60" CanUserSort="False">
      <DataGridTemplateColumn.CellTemplate><DataTemplate>
        <CheckBox Tag="task" Style="{DynamicResource Task.Check}" IsChecked="{Binding Selected, Mode=TwoWay, UpdateSourceTrigger=PropertyChanged}"
          IsEnabled="{Binding CanClose}" ToolTip="{Binding CloseHint}" AutomationProperties.Name="{Binding DisplayTitle}"/>
      </DataTemplate></DataGridTemplateColumn.CellTemplate>
    </DataGridTemplateColumn>
    <DataGridTextColumn Header="이름" Binding="{Binding DisplayTitle}" SortMemberPath="DisplayTitle" Width="*" MinWidth="200" />
    <DataGridTextColumn Header="종류" Binding="{Binding KindLabel}" SortMemberPath="KindLabel" Width="72" />
    <DataGridTextColumn Header="창" Binding="{Binding WindowLabel}" SortMemberPath="WindowNumber" Width="72" />
    <DataGridTextColumn Header="상태" Binding="{Binding Status}" SortMemberPath="Status" Width="200" />
  </DataGrid.Columns>
  <DataGrid.GroupStyle><GroupStyle>
    <GroupStyle.ContainerStyle><Style TargetType="GroupItem"><Setter Property="Template"><Setter.Value>
      <ControlTemplate TargetType="GroupItem">
        <Expander Tag="task-group" IsExpanded="True" Style="{DynamicResource Task.Group}">
          <Expander.Header><StackPanel Orientation="Horizontal">
            <CheckBox x:Name="GroupCheck" Tag="group" IsThreeState="True" Style="{DynamicResource Task.GroupCheck}" AutomationProperties.Name="{Binding Name}"/>
            <TextBlock Text="{Binding Name}" Style="{DynamicResource Task.GroupName}"/>
            <TextBlock Text="{Binding ItemCount}" Style="{DynamicResource Task.GroupCount}"/>
          </StackPanel></Expander.Header>
          <ItemsPresenter/>
        </Expander>
      </ControlTemplate>
    </Setter.Value></Setter></Style></GroupStyle.ContainerStyle>
  </GroupStyle></DataGrid.GroupStyle>
</DataGrid>
'@
    $styles = Get-WtStyleDictionary Table
    $grid.Columns[0].CellStyle = $styles['Task.CheckCell']
    foreach ($column in @($grid.Columns)[1..4]) { $column.ElementStyle = $styles['Task.RowText'] }
    $grid.Add_SizeChanged({ param($s, $e) $s.Columns[1].Width = [Windows.Controls.DataGridLength]::new([Math]::Max(200, $s.ActualWidth - 60 - 72 - 72 - 200 - 24)) })
    $grid
}

function New-WtTaskPage {
    $page = New-WtPage -Fill
    $card = New-WtCard
    Set-WtStyle $card 'Panel.Surface'
    $inner = [Windows.Controls.DockPanel]::new()
    $card.Child = $inner
    [void]$page.Panel.Children.Add($card)
    @{ Root = $page.Root; Panel = $inner }
}

$script:modalOwner = $null   # 지금 떠 있는 고치는 창. 그 위에 띄우는 확인 · 고르기 창은 이 창을 주인으로 둔다
function Show-WtModal($Window) {
    $before = $script:modalOwner; $script:modalOwner = $Window
    try { [void]$Window.ShowDialog() } finally { $script:modalOwner = $before }
}
function New-WtModal([string]$Title) {
    $w = [Windows.Window]::new()
    $w.Title = 'WorkTool'; $w.Width = 480; $w.SizeToContent = 'Height'; $w.ResizeMode = 'NoResize'
    $w.WindowStyle = 'None'; $w.ShowInTaskbar = $false; $w.WindowStartupLocation = 'CenterOwner'
    $owner = if ($script:modalOwner.IsVisible) { $script:modalOwner } else { Get-WtWindow }
    if ($owner -and $owner.IsVisible) { $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources) }
    else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Base)) }
    $w.Style = (Get-WtStyleDictionary Base)['Modal.Window']
    [void]$w.ApplyTemplate()
    $close = $w.Template.FindName('CloseButton', $w)
    $close.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    $body = New-WtStack Vertical 12; $body.Margin = [Windows.Thickness]::new(24)
    $heading = New-WtText $Title 'T.Dialog'
    [void](Add-WtChild $body $heading)
    $content = New-WtStack Vertical 8; [void](Add-WtChild $body $content)
    $errorText = New-WtText '' 'T.Sub'; Set-WtResource $errorText Foreground 'B.Danger'
    $errorText.Visibility = 'Collapsed'; [void](Add-WtChild $body $errorText)
    $buttons = New-WtStack Horizontal 8; $buttons.HorizontalAlignment = 'Right'
    $bar = [Windows.Controls.DockPanel]::new()
    $bar.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
    $left = New-WtStack Horizontal 8
    [Windows.Controls.DockPanel]::SetDock($left, 'Left')
    [void]$bar.Children.Add($left)
    [void]$bar.Children.Add($buttons)
    [void](Add-WtChild $body $bar)
    $w.Content = $body
    @{ Window = $w; Heading = $heading; Body = $content; Error = $errorText; Buttons = $buttons; LeftButtons = $left; Close = $close }
}

function New-WtConfirmDialog([string]$Title, [string]$Message, [string]$Accept = '확인', [string]$Cancel = '취소') {
    $dialog = New-WtModal $Title
    if ($Message) {
        $line = New-WtText $Message
        $line.TextWrapping = 'Wrap'
        [void](Add-WtChild $dialog.Body $line)
    }
    $ok = New-WtButton $Accept -Kind Primary; $ok.IsDefault = $true
    $no = New-WtButton $Cancel; $no.IsCancel = $true
    $dialog.Window.Tag = @{ Accepted = $false; Focus = $ok }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({ param($s, $e) $s.Tag.Tag.Accepted = $true; $s.Tag.DialogResult = $true })
    [void](Add-WtChild $dialog.Buttons $ok)
    [void](Add-WtChild $dialog.Buttons $no)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    $dialog.Accept = $ok; $dialog.Cancel = $no
    $dialog
}

function Show-WtConfirm([string]$Title, [string]$Message, [string]$Accept = '확인', [string]$Cancel = '취소') {
    $dialog = New-WtConfirmDialog $Title $Message $Accept $Cancel
    [void]$dialog.Window.ShowDialog()
    [bool]$dialog.Window.Tag.Accepted
}

function Read-WtName([string]$Title, [string]$Label, [string]$Note, [string]$Text) {
    $dialog = New-WtNameDialog $Title $Label $Note $Text
    [void]$dialog.Window.ShowDialog()
    [string]$dialog.Window.Tag.Result
}

function New-WtNameDialog([string]$Title, [string]$Label, [string]$Note, [string]$Text) {
    $dialog = New-WtModal $Title
    if ($Note) { [void](Add-WtChild $dialog.Body (New-WtText $Note 'T.Sub')) }
    $box = [Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Input'
    if ($Text) { $box.Text = $Text }
    [Windows.Automation.AutomationProperties]::SetName($box, $Label)
    [void](Add-WtChild $dialog.Body $box)
    $save = New-WtButton '저장' -Kind Primary; $save.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Box = $box; Error = $dialog.Error; Result = '' }
    $save.Tag = $dialog.Window
    $save.Add_Click({
            param($s, $e)
            $state = $s.Tag.Tag
            $name = $state.Box.Text.Trim()
            if (-not $name) { $state.Error.Text = '이름을 넣으세요.'; $state.Error.Visibility = 'Visible'; return }
            $state.Result = $name
            $s.Tag.DialogResult = $true
        })
    [void](Add-WtChild $dialog.Buttons $save)
    [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Box.Focus(); $s.Tag.Box.SelectAll() })
    $dialog.Box = $box; $dialog.Save = $save; $dialog.Cancel = $cancel
    $dialog
}

$script:saveChoiceOpen = $false
function Read-WtSaveChoice([string]$Text) {
    if ($script:saveChoiceOpen) { return 'cancel' }
    $script:saveChoiceOpen = $true
    try {
        $dialog = New-WtSaveChoiceDialog $Text
        [void]$dialog.Window.ShowDialog()
        [string]$dialog.Window.Tag.Choice
    } finally { $script:saveChoiceOpen = $false }
}

function New-WtSaveChoiceDialog([string]$Text) {
    $dialog = New-WtModal '변경 내용을 저장할까요?'
    if ($Text) { $line = New-WtText $Text; $line.TextWrapping = 'Wrap'; [void](Add-WtChild $dialog.Body $line) }
    $save = New-WtButton '저장' -Kind Primary; $save.IsDefault = $true
    $discard = New-WtButton '저장 안 함'
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Choice = 'cancel'; Focus = $save }
    foreach ($pair in @(@($save, 'save'), @($discard, 'discard'))) {
        $pair[0].Tag = @{ Window = $dialog.Window; Choice = $pair[1] }
        $pair[0].Add_Click({ param($s, $e) $s.Tag.Window.Tag.Choice = $s.Tag.Choice; $s.Tag.Window.DialogResult = $true })
    }
    foreach ($button in $save, $discard, $cancel) { [void](Add-WtChild $dialog.Buttons $button) }
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    $dialog.Save = $save; $dialog.Discard = $discard; $dialog.Cancel = $cancel
    $dialog
}

function Set-WtInputError($Box, [string]$Message) {
    if ($Box -isnot [Windows.Controls.TextBox]) { return }
    $expression = $Box.GetBindingExpression([Windows.Controls.TextBox]::TextProperty)
    if (-not $expression) { $expression = $Box.GetBindingExpression([Windows.FrameworkElement]::UidProperty) }
    if (-not $expression) {
        if (-not $Message) { return }
        $binding = [Windows.Data.Binding]::new('Value'); $binding.Source = [pscustomobject]@{ Value = '' }
        $expression = $Box.SetBinding([Windows.FrameworkElement]::UidProperty, $binding)
    }
    if ($Message) {
        [Windows.Controls.Validation]::MarkInvalid($expression,
            [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $expression, $Message, $null))
    } else { [Windows.Controls.Validation]::ClearInvalid($expression) }
}

function Get-WtFormState([hashtable]$Fields) {
    @(foreach ($key in @($Fields.Keys | Sort-Object)) {
            $c = $Fields[$key]
            $value = if ($c -is [Windows.Controls.TextBox]) { $c.Text }
            elseif ($c -is [Windows.Controls.ComboBox]) { [string]$c.SelectedItem }
            elseif ($c -is [Windows.Controls.Primitives.ToggleButton]) { [string]$c.IsChecked }
            elseif ($c -is [Windows.Controls.Panel]) { @($c.Children | Where-Object { $_ -is [Windows.Controls.Primitives.ToggleButton] -and $_.IsChecked } | ForEach-Object { [string]$_.Tag }) -join ',' }
            else { '' }
            "$key=$value"
        }) -join "`n"
}

# ---- 입력 칸 공통 동작 (11-24 실사용 보고: Tab 선택 · 시각 모양 · 폼 저장 키 · 틀린 칸 포커스)
function Get-WtKeyModifiers { [Windows.Input.Keyboard]::Modifiers }

function Test-WtTabNavigation {
    [Windows.Input.Keyboard]::IsKeyDown([Windows.Input.Key]::Tab) -and
        -not ((Get-WtKeyModifiers) -band [Windows.Input.ModifierKeys]::Control)
}

function Select-WtInputOnTab($Box, $FocusEvent) {
    if (-not [object]::ReferenceEquals($FocusEvent.NewFocus, $Box) -or $Box.AcceptsReturn -or -not (Test-WtTabNavigation)) { return }
    $Box.SelectAll()
}

function Register-WtTimeInput($Box) {
    $Box.Add_LostKeyboardFocus({ param($s, $e) Update-WtTimeInput $s })
}
function Update-WtTimeInput($Box) {
    $text = [string]$Box.Text
    $time = ConvertFrom-WtTimeInput $text
    if ($null -ne $time -and $time -cne $text) { $Box.Text = $time }
}

$script:formSaveKeys = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
function Register-WtFormSaveKeys($Form, [scriptblock]$OnSave) {
    $script:formSaveKeys.AddOrUpdate($Form, $OnSave)
    $Form.Add_KeyDown({ param($s, $e) Invoke-WtFormSaveKey $s $e })
}
function Invoke-WtFormSaveKey($Form, $KeyEvent) {
    $save = $null
    if ($KeyEvent.Handled -or -not $script:formSaveKeys.TryGetValue($Form, [ref]$save)) { return }
    $mods = Get-WtKeyModifiers
    $source = $KeyEvent.OriginalSource
    $enter = $KeyEvent.Key -eq [Windows.Input.Key]::Return -and $mods -eq [Windows.Input.ModifierKeys]::None -and
        $source -is [Windows.Controls.TextBox] -and -not $source.AcceptsReturn -and -not $source.IsReadOnly
    $ctrlS = $KeyEvent.Key -eq [Windows.Input.Key]::S -and $mods -eq [Windows.Input.ModifierKeys]::Control
    if (-not $enter -and -not $ctrlS) { return }
    $KeyEvent.Handled = $true
    & $save
}

function Set-WtInputFocus($Control) {
    if ($Control -is [Windows.Controls.Panel]) {
        $Control = @($Control.Children | Where-Object { $_ -is [Windows.UIElement] -and $_.Focusable -and $_.IsEnabled -and $_.IsVisible })[0]
    }
    if ($Control -isnot [Windows.UIElement] -or -not $Control.IsEnabled -or -not $Control.IsVisible) { return $false }
    [void]$Control.Focus()
    if ($Control -is [Windows.Controls.TextBox]) { $Control.SelectAll() }
    $Control.IsKeyboardFocusWithin
}

function New-WtMinuteInput([int]$Value) {
    $row = New-WtStack Horizontal 12
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'
    $box.Width = 160; $box.Text = [string]$Value
    [Windows.Automation.AutomationProperties]::SetName($box, '새로 고침 간격 (분)')
    [void](Add-WtChild $row $box)
    $unit = New-WtText '분'; $unit.VerticalAlignment = 'Center'; [void](Add-WtChild $row $unit)
    @{ Root = $row; Box = $box }
}

function New-WtPollTimer([scriptblock]$Tick) {
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(250)
    $timer.Add_Tick($Tick)
    $timer
}

function Get-WtUiWorkBudget { @{ Milliseconds = 16; Items = 32 } }

function Get-WtPageStep($Key) {
    if ($Key -eq [Windows.Input.Key]::PageUp) { return -1 }
    if ($Key -eq [Windows.Input.Key]::PageDown) { return 1 }
    0
}

function New-WtMonthPicker($Popup, [scriptblock]$OnPick, [scriptblock]$OnToday) {
    $picker = @{ Popup = $Popup; OnPick = $OnPick; OnToday = $OnToday; Year = [datetime]::Today.Year; Current = [datetime]::Today; Buttons = [Collections.Generic.List[object]]::new(); YearText = $null }
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 해 (PageUp)' } else { '다음 해 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Year += $s.Tag.Step; Update-WtMonthPicker $s.Tag.Picker })
        [Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.YearText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.YearText)
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 4
    for ($m = 1; $m -le 12; $m++) {
        $b = [Windows.Controls.Button]::new(); $b.Content = "${m}월"; $b.Tag = @{ Picker = $picker; Month = $m }
        $b.Add_Click({ param($s, $e) $p = $s.Tag.Picker; $p.Popup.IsOpen = $false; & $p.OnPick ([datetime]::new($p.Year, $s.Tag.Month, 1)) })
        [void]$grid.Children.Add($b); $picker.Buttons.Add($b)
    }
    [void]$col.Children.Add($head); [void]$col.Children.Add($grid)
    if ($OnToday) {
        $today = New-WtButton '오늘' -Kind Link -ToolTip '오늘로 가기'; Set-WtStyle $today 'Picker.Today'; $today.Tag = $picker
        $today.Add_Click({ param($s, $e) $p = $s.Tag; $p.Popup.IsOpen = $false; & $p.OnToday })
        [void]$col.Children.Add($today); $picker.Today = $today
    }
    $panel.Child = $col
    $panel.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtMonthPickerKey $s.Tag $e.Key) { $e.Handled = $true } })
    $Popup.Child = $panel
    $picker
}
function Invoke-WtMonthPickerKey($Picker, $Key) {
    if ($Key -eq [Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
    $step = Get-WtPageStep $Key
    if (-not $step) { return $false }
    $Picker.Year += $step; Update-WtMonthPicker $Picker
    $true
}
function Update-WtMonthPicker($Picker) {
    $Picker.YearText.Text = "$($Picker.Year)년"
    for ($i = 0; $i -lt 12; $i++) {
        $b = $Picker.Buttons[$i]
        $selected = $Picker.Year -eq $Picker.Current.Year -and ($i + 1) -eq $Picker.Current.Month
        Set-WtStyle $b $(if ($selected) { 'Picker.MonthSelected' } else { 'Picker.Month' })
        [Windows.Automation.AutomationProperties]::SetName($b, "$($Picker.Year)년 $($i + 1)월")
    }
}
function Open-WtMonthPicker($Picker, [datetime]$Current) {
    $Picker.Current = $Current; $Picker.Year = $Current.Year
    Update-WtMonthPicker $Picker
    $Picker.Popup.IsOpen = $true
    $target = $Picker.Buttons[$Current.Month - 1]
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

function New-WtContextMenu {
    $menu = [Windows.Controls.ContextMenu]::new()
    Set-WtResource $menu Background 'B.Card'; Set-WtResource $menu Foreground 'B.Text'
    Set-WtResource $menu FontFamily 'Font.UI'; Set-WtResource $menu FontSize 'F.Body'
    $menu
}

function New-WtMenuIcon([int]$Code, [switch]$Danger) {
    $icon = New-WtIcon $Code
    Set-WtStyle $icon $(if ($Danger) { 'Menu.Icon.Danger' } else { 'Menu.Icon' })
    $icon
}

function New-WtMenuItem([string]$Text, [scriptblock]$OnClick, $Value, [switch]$Checked, [int]$Icon, [switch]$Danger) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = if ($Checked) { "✓ $Text" } else { $Text }
    $item.Tag = @{ OnClick = $OnClick; Value = $Value }
    if ($Danger) { Set-WtStyle $item 'Menu.Item.Danger' }
    if ($Icon) { $item.Icon = New-WtMenuIcon $Icon -Danger:$Danger }
    $item.Add_Click({ param($s, $e) & $s.Tag.OnClick $s.Tag.Value })
    $item
}

function New-WtSubmenuItem([string]$Text, [int]$Icon, [scriptblock]$Fill, $Value) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = $Text
    Set-WtStyle $item 'Home.PinSubmenuItem'
    if ($Icon) { $item.Icon = New-WtMenuIcon $Icon }
    if ($Fill) {
        $item.Tag = @{ Fill = $Fill; Value = $Value }
        [void]$item.Items.Add([Windows.Controls.MenuItem]::new())   # 항목이 하나는 있어야 펼칠 수 있다
        $item.Add_SubmenuOpened({
            param($s, $e)
            if (-not [object]::ReferenceEquals($s, $e.OriginalSource)) { return }
            $old = @($s.Items)
            foreach ($entry in @(& $s.Tag.Fill $s.Tag.Value)) { [void]$s.Items.Add($entry) }
            foreach ($entry in $old) { $s.Items.Remove($entry) }   # 새것을 먼저 넣는다(비면 하위 메뉴가 아니게 된다)
        })
    }
    $item
}

function Set-WtButtonMenuPlacement($Button, [switch]$Right) {
    $menu = $Button.ContextMenu
    $menu.PlacementTarget = $Button
    $menu.HorizontalOffset = 0; $menu.VerticalOffset = 0
    if (-not $Right) { $menu.Placement = 'Bottom'; return }
    if (-not $script:rightBelowPlacement) {
        $script:rightBelowPlacement = [Windows.Controls.Primitives.CustomPopupPlacementCallback]{
            param([Windows.Size]$PopupSize, [Windows.Size]$TargetSize, [Windows.Point]$Offset)
            , [Windows.Controls.Primitives.CustomPopupPlacement[]]@(
                [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($TargetSize.Width - $PopupSize.Width, $TargetSize.Height), 'Horizontal'))
        }
    }
    $menu.CustomPopupPlacementCallback = $script:rightBelowPlacement
    $menu.Placement = 'Custom'
}
function Open-WtButtonMenu($Button, [switch]$Right) {
    Set-WtButtonMenuPlacement $Button -Right:$Right
    $Button.ContextMenu.IsOpen = $true
}

<#
키보드로 연 메뉴(Shift+F10 · 단추의 Enter · 하위 메뉴의 →)를 지킨다: 멈춰 있는 마우스 밑에 메뉴가 뜨면 WPF가 그 줄을 먼저 골라,
↓ ↓ Enter가 엉뚱한 것(삭제)을 누른다. 마우스가 실제로 움직이거나 누를 때까지 메뉴가 마우스를 보지 않게 한다. 마우스로 연 메뉴는 그대로다.
모든 메뉴의 열림을 한 곳(형식 처리기)에서 받는다. 입력 칸의 기본 메뉴도 들어가고, 메뉴를 만들고 여는 쪽은 할 일이 없다
#>
$script:menuGuard = $null   # @{ Menu; Parts(마우스를 보지 않게 한 것: 메뉴의 안쪽 · 하위 메뉴의 펼침); At(마우스 자리); Timer }
function Register-WtMenuGuard {
    $added = [AppDomain]::CurrentDomain.GetData('WtMenuGuard')
    [AppDomain]::CurrentDomain.SetData('WtMenuGuard', { param($What, $Source, $EventInfo) Invoke-WtMenuGuard $What $Source $EventInfo })
    if ($added) { return }
    $menuType = [Windows.Controls.ContextMenu]
    [Windows.EventManager]::RegisterClassHandler($menuType, $menuType::OpenedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'open' $s $e })
    [Windows.EventManager]::RegisterClassHandler($menuType, $menuType::ClosedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'close' $s $e })
    [Windows.EventManager]::RegisterClassHandler($menuType, [Windows.Input.Mouse]::PreviewMouseDownOutsideCapturedElementEvent, [Windows.Input.MouseButtonEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'press' $s $e })
    [Windows.EventManager]::RegisterClassHandler([Windows.Controls.MenuItem], [Windows.Controls.MenuItem]::SubmenuOpenedEvent, [Windows.RoutedEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtMenuGuard')) 'sub' $s $e })
}
function Invoke-WtMenuGuard([string]$What, $Source, $EventInfo) {
    $byKeyboard = [Windows.Input.InputManager]::Current.MostRecentInputDevice -is [Windows.Input.KeyboardDevice]
    switch ($What) {
        'open' {
            Stop-WtMenuGuard
            if (-not $byKeyboard) { return }
            [void]$Source.ApplyTemplate()
            if ([Windows.Media.VisualTreeHelper]::GetChildrenCount($Source)) { Add-WtMenuGuard $Source ([Windows.Media.VisualTreeHelper]::GetChild($Source, 0)) }
        }
        'close' { if ($script:menuGuard -and [object]::ReferenceEquals($script:menuGuard.Menu, $Source)) { Stop-WtMenuGuard } }
        'sub' {
            if (-not $byKeyboard -or -not [object]::ReferenceEquals($Source, $EventInfo.OriginalSource)) { return }
            $owner = $Source
            while ($owner -and $owner -isnot [Windows.Controls.ContextMenu]) { $owner = [Windows.LogicalTreeHelper]::GetParent($owner) }
            $popup = $Source.Template.FindName('PART_Popup', $Source)   # 펼침은 다른 창이라 메뉴를 막아도 막히지 않는다
            if ($owner -and $popup -and $popup.Child) { Add-WtMenuGuard $owner $popup.Child }
        }
        'press' {
            if (-not $script:menuGuard) { return }
            $over = @($script:menuGuard.Parts | Where-Object { Test-WtPointerOver $_ }).Count -gt 0
            Stop-WtMenuGuard
            if ($over) { $EventInfo.Handled = $true }
        }
    }
}
function Add-WtMenuGuard($Menu, $Part) {
    if (-not $script:menuGuard) {
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromMilliseconds(40)
        $timer.Add_Tick({ Step-WtMenuGuard })
        $script:menuGuard = @{ Menu = $Menu; Parts = [Collections.Generic.List[object]]::new(); At = (Get-WtPointerPosition); Timer = $timer }
        $timer.Start()
    }
    $Part.IsHitTestVisible = $false
    $script:menuGuard.Parts.Add($Part)
}
function Step-WtMenuGuard { if ($script:menuGuard -and (Get-WtPointerPosition) -ne $script:menuGuard.At) { Stop-WtMenuGuard } }
function Stop-WtMenuGuard {
    $guard = $script:menuGuard
    if (-not $guard) { return }
    $script:menuGuard = $null
    $guard.Timer.Stop()
    foreach ($part in $guard.Parts) { $part.ClearValue([Windows.UIElement]::IsHitTestVisibleProperty) }
}
function Get-WtPointerPosition { [Windows.Forms.Control]::MousePosition }
function Test-WtPointerOver($Element) {
    $at = [Windows.Input.Mouse]::GetPosition($Element)
    $at.X -ge 0 -and $at.Y -ge 0 -and $at.X -lt $Element.ActualWidth -and $at.Y -lt $Element.ActualHeight
}

<#
입력 칸(TextBox)의 우클릭 메뉴. 메뉴를 따로 달지 않은 칸은 WPF의 회색 기본 메뉴가 뜨므로, 처음 열 때 그 칸의 메뉴를 만들어 단다.
칸마다 제 메뉴를 가져 여러 창 · 대화상자에서 주인이 겹치지 않는다. 메뉴를 단 칸(메모 편집기 · 작업계획서)과 일부러 뺀 칸($null)은 그대로 둔다.
형식 처리기라 TextBox의 기본 메뉴 처리(TextBoxBase)보다 먼저 온다. 그 뒤에 WPF가 누른 자리로 커서를 옮기므로(고른 글이 풀릴 수 있음)
쓸 수 있는 항목은 메뉴가 열린 때 다시 정한다. 켜고 끄는 것은 편집 명령이 한다(읽기 전용이면 잘라내기 · 붙여넣기가 꺼짐)
#>
function Register-WtInputMenu {
    $added = [AppDomain]::CurrentDomain.GetData('WtInputMenu')   # 프로세스에 한 번(Register-WtMenuGuard와 같은 방식)
    [AppDomain]::CurrentDomain.SetData('WtInputMenu', { param($Box) Initialize-WtInputMenu $Box })
    if ($added) { return }
    [Windows.EventManager]::RegisterClassHandler([Windows.Controls.TextBox], [Windows.FrameworkElement]::ContextMenuOpeningEvent,
        [Windows.Controls.ContextMenuEventHandler]{ param($s, $e) & ([AppDomain]::CurrentDomain.GetData('WtInputMenu')) $s })
}
function Initialize-WtInputMenu($Box) {
    if ($null -eq $Box.ContextMenu -and $Box.ReadLocalValue([Windows.FrameworkElement]::ContextMenuProperty) -eq [Windows.DependencyProperty]::UnsetValue) {
        $Box.ContextMenu = New-WtInputMenu $Box
    }
}
function New-WtInputMenu($Box) {
    $menu = New-WtHomePinContextMenu
    foreach ($spec in @(@('Cut', '잘라내기', 'Ctrl+X', 0xE8C6), @('Copy', '복사', 'Ctrl+C', 0xE8C8), @('Paste', '붙여넣기', 'Ctrl+V', 0xE77F), $null, @('SelectAll', '모두 선택', 'Ctrl+A', 0xE8B3))) {
        if (-not $spec) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()); continue }
        $item = [Windows.Controls.MenuItem]::new()
        $item.Header = $spec[1]; $item.InputGestureText = $spec[2]; $item.Icon = New-WtMenuIcon $spec[3]; $item.Tag = $spec[0]; $item.CommandTarget = $Box
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($item, $true)
        [void]$menu.Items.Add($item)
    }
    $menu.Add_Opened({ param($s, $e) Update-WtInputMenu $s })
    $menu
}
function Update-WtInputMenu($Menu) {
    $Box = $Menu.Items[0].CommandTarget
    $fixed = if ($Box.IsReadOnly) { '읽기만 할 수 있습니다' } else { '' }
    $noText = if ($Box.SelectionLength) { '' } else { '글을 먼저 선택하세요' }
    $paste = $false; try { $paste = [Windows.Clipboard]::ContainsText() } catch { }
    $reasons = @{ Cut = $(if ($fixed) { $fixed } else { $noText }); Copy = $noText; Paste = $(if ($fixed) { $fixed } elseif (-not $paste) { '붙여넣을 글이 없습니다' } else { '' }) }
    foreach ($item in $Menu.Items) {
        if ($item -isnot [Windows.Controls.MenuItem]) { continue }
        $item.Command = $null; $item.Command = [Windows.Input.ApplicationCommands]::([string]$item.Tag)
        $item.ToolTip = if ($reasons[$item.Tag]) { $reasons[$item.Tag] } else { $null }
    }
}

function New-WtMenuCaption([string]$Text) {
    $item = [Windows.Controls.MenuItem]::new()
    $item.Header = $Text; $item.IsEnabled = $false
    $item
}

function Get-WtVisualChild($Root, [type]$Type) {
    if ($Root -is $Type) { return $Root }
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) {
        $found = Get-WtVisualChild ([Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Type
        if ($found) { return $found }
    }
    $null
}

Export-ModuleMember -Function New-WtMonthPicker, Update-WtMonthPicker, Open-WtMonthPicker, Invoke-WtMonthPickerKey, Get-WtPageStep
Export-ModuleMember -Function Get-WtUiWorkBudget, New-WtPollTimer, New-WtTaskGrid, New-WtTaskPage, New-WtModal, Show-WtModal, New-WtConfirmDialog, Show-WtConfirm, Read-WtName, Read-WtSaveChoice, Set-WtInputError, Get-WtFormState, New-WtMinuteInput, New-WtContextMenu, New-WtMenuItem, New-WtMenuIcon, New-WtSubmenuItem, New-WtMenuCaption,
    Get-WtKeyModifiers, Register-WtTimeInput, Update-WtTimeInput, Register-WtFormSaveKeys, Set-WtInputFocus,
    Set-WtButtonMenuPlacement, Open-WtButtonMenu, Get-WtVisualChild,
    Get-WtStyleDictionary, Add-WtViewStyles, ConvertFrom-WtXaml, Get-WtNamedElements, Set-WtStyle, Set-WtResource,
    New-WtText, New-WtIcon, New-WtStack, Add-WtChild, New-WtCard, New-WtCardHeader, New-WtButton, New-WtButtonContent, New-WtSegmented, New-WtSearchBox, New-WtTag, New-WtFilterChip,
    New-WtPageHeader, New-WtPage, Enable-WtParentMouseWheel, New-WtEmptyState, Format-WtDate, Show-WtMessage, Confirm-WtYesNo, Show-WtError

function Set-WtNavBadge($Item, [bool]$Visible) {
    $Item.IconDot.Visibility = if ($Visible) { 'Visible' } else { 'Collapsed' }
    Set-WtResource $Item.IconDot Fill $(if ($Item.Addon.BadgeKind -eq 'active') { 'B.Accent' } else { 'B.Status.Warning.Icon' })
}

function New-WtNavSeparator {
    $line = [Windows.Controls.Border]::new()
    Set-WtStyle $line 'Shell.NavSeparator'
    $line
}

function New-WtStatusButton([string]$Text, [int]$Icon = 0) {
    $button = [Windows.Controls.Button]::new()
    Set-WtStyle $button 'Btn.Status'
    $button.Content = (Get-WtStyleDictionary Base)['Shell.StatusItem'].LoadContent()
    Set-WtStatusContent $button $Text $Icon
    $button
}

function Set-WtStatusContent($Button,[string]$Text,[int]$Icon) {
    $row=$Button.Content
    $row.FindName('Text').Text = $Text
    $row.FindName('Icon').Text = if ($Icon) { [string][char]$Icon } else { '' }
    $row.FindName('Icon').Visibility = if ($Icon) { 'Visible' } else { 'Collapsed' }
}

function Set-WtStatusLayout($Panel) {
    $remaining = $Panel.ActualWidth
    for ($i = $Panel.Children.Count - 1; $i -ge 0; $i--) {
        $button = $Panel.Children[$i]
        $button.MaxWidth = [double]::PositiveInfinity
        $button.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
        $naturalWidth = $button.DesiredSize.Width
        $width = [math]::Min($remaining, $naturalWidth)
        if ($naturalWidth -gt $remaining) { $button.MaxWidth = [math]::Max(0, $width) }
        $remaining = [math]::Max(0, $remaining - $width)
    }
}
function Set-WtSidePanelLayout($Panel, [bool]$Collapsed, [bool]$Narrow) {
    $railWidth = (Get-WtStyleDictionary Base)['F.SidePanel.RailWidth']
    $Panel.Root.Width = if ($Collapsed -or $Narrow) { $railWidth } else { $Panel.Width }
    $Panel.Root.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Width = $Panel.Width
    $Panel.Expanded.HorizontalAlignment = $Panel.Side
    $Panel.Rail.HorizontalAlignment = $Panel.Side
    $Panel.Expanded.Visibility = if ($Collapsed) { 'Collapsed' } else { 'Visible' }
    $Panel.Rail.Visibility = if ($Collapsed) { 'Visible' } else { 'Collapsed' }
    $gap = (Get-WtStyleDictionary Base)['F.SidePanel.Gap']
    $Panel.Root.Margin = if ($Panel.Side -eq 'Right') { [Windows.Thickness]::new($gap, 0, 0, 0) } else { [Windows.Thickness]::new(0, 0, $gap, 0) }
    $Panel.Expanded.BorderThickness = [Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { 1 } else { 0 }))
    $Panel.Expanded.Margin = [Windows.Thickness]::new($(if ($Narrow -and -not $Collapsed) { $railWidth - $Panel.Width } else { 0 }), 0, 0, 0)
    [Windows.Controls.DockPanel]::SetDock($Panel.Collapse, $(if ($Panel.Side -eq 'Right') { 'Left' } else { 'Right' }))
    $Panel.CollapseGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76C } else { 0xE76B })
    $Panel.OpenGlyph.Text = [string][char]$(if ($Panel.Side -eq 'Right') { 0xE76B } else { 0xE76C })
}

Export-ModuleMember -Function Get-WtShellXaml, Set-WtNavBadge, New-WtNavSeparator, New-WtStatusButton, Set-WtStatusContent, Set-WtStatusLayout, Set-WtSidePanelLayout

function Set-WtNavToolTip($Button, [string]$Text) {
    [Windows.Controls.ToolTipService]::SetPlacement($Button, [Windows.Controls.Primitives.PlacementMode]::Right)
    if ($Button.ToolTip -isnot [Windows.Controls.ToolTip]) {
        $tip = [Windows.Controls.ToolTip]::new()
        Set-WtStyle $tip 'ToolTip'
        $tip.Placement = 'Right'
        $tip.PlacementTarget = $Button
        $tip.Add_Opened({ param($s, $e) Update-WtNavToolTipPlacement $s })
        $tip.Add_SizeChanged({ param($s, $e) Update-WtNavToolTipPlacement $s })
        $Button.ToolTip = $tip
    }
    $Button.ToolTip.Content = $Text
}
function Update-WtNavToolTipPlacement($Tip) {
    $button = $Tip.PlacementTarget
    if (-not $button) { return }
    $Tip.VerticalOffset = ($button.ActualHeight - $Tip.ActualHeight) / 2
    if ($button.Parent) { $Tip.HorizontalOffset = $button.Parent.Margin.Right }
}
Export-ModuleMember -Function Set-WtNavToolTip, New-WtPartRow, New-WtPartListHead

function New-WtUtilityPageHeader([string]$Title) {
    $header = New-WtPageHeader $Title
    $header.ClearValue([Windows.FrameworkElement]::MarginProperty)
    Set-WtStyle $header 'Utility.PageHeader'
    $header
}
Export-ModuleMember -Function New-WtUtilityPageHeader

function New-WtHomeLayout {
    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Focusable = $false
    $root = [Windows.Controls.DockPanel]::new()
    $viewport = [Windows.Data.Binding]::new('ViewportHeight'); $viewport.Source = $scroll
    [void]$root.SetBinding([Windows.FrameworkElement]::MinHeightProperty, $viewport)
    $headArea = New-WtStack Vertical; Set-WtStyle $headArea 'Home.Head'
    $title = New-WtText '' 'T.Display'; [void]$headArea.Children.Add($title)
    $head = New-WtStack Vertical; [void]$headArea.Children.Add($head)
    [Windows.Controls.DockPanel]::SetDock($headArea, 'Top'); [void]$root.Children.Add($headArea)
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in @([Windows.GridLength]::new(1, 'Star'), [Windows.GridLength]::new(8), [Windows.GridLength]::new(320))) {
        $column = [Windows.Controls.ColumnDefinition]::new(); $column.Width = $width; $grid.ColumnDefinitions.Add($column)
    }
    $main = [Windows.Controls.DockPanel]::new(); $main.Tag = [double]8; $main.LastChildFill = $false
    $side = [Windows.Controls.DockPanel]::new(); $side.Tag = [double]8; $side.LastChildFill = $false
    [Windows.Controls.Grid]::SetColumn($side, 2)
    [void]$grid.Children.Add($main); [void]$grid.Children.Add($side); [void]$root.Children.Add($grid)
    $scroll.Content = $root
    @{ Root = $scroll; Title = $title; Head = $head; Main = $main; Side = $side }
}

function New-WtHomePinMenuItem($Shortcut, [scriptblock]$OnChange, [bool]$Pinned = (Test-WtHomePin -Page $Shortcut.Page -Key $Shortcut.Key)) {
    $menuItem = [Windows.Controls.MenuItem]::new()
    $menuItem.Header = if ($Pinned) { '홈 고정 해제' } else { '홈에 고정' }
    $menuItem.Tag = @{ Shortcut = $Shortcut; OnChange = $OnChange }
    $menuItem.Add_Click({
            param($s, $e)
            $target = $s.Tag.Shortcut
            Set-WtHomePin -Page $target.Page -Key $target.Key -Title $target.Title -Sub $target.Sub -Icon $target.Icon -Pinned:(-not (Test-WtHomePin -Page $target.Page -Key $target.Key))
            if ($s.Tag.OnChange) { & $s.Tag.OnChange }
        })
    $menuItem
}

function New-WtShortcutTile($Shortcut, [scriptblock]$OnChange) {
    $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.Tile'
    $button.Tag = $Shortcut; $button.ToolTip = $Shortcut.Title
    [Windows.Automation.AutomationProperties]::SetName($button, $Shortcut.Title)
    $row = [Windows.Controls.DockPanel]::new()
    $icon = New-WtIcon ([int]$Shortcut.Icon); $icon.Width = 16; $icon.Height = 16; $icon.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    Set-WtResource $icon Foreground 'B.Text.Secondary'
    [Windows.Controls.DockPanel]::SetDock($icon, 'Left'); [void]$row.Children.Add($icon)
    $texts = New-WtStack Vertical; $texts.VerticalAlignment = 'Center'
    $titleText = New-WtText $Shortcut.Title; $titleText.TextWrapping = 'NoWrap'; $titleText.TextTrimming = 'CharacterEllipsis'
    $subText = New-WtText $Shortcut.Sub 'T.CaptionMuted'; $subText.TextWrapping = 'NoWrap'; $subText.TextTrimming = 'CharacterEllipsis'
    [void]$texts.Children.Add($titleText); [void]$texts.Children.Add($subText); [void]$row.Children.Add($texts)
    $button.Content = $row
    $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Key = $s.Tag.Key } })
    $button.ContextMenu = New-WtHomePinContextMenu
    $button.ContextMenu.Tag = $OnChange
    [void]$button.ContextMenu.Items.Add((New-WtHomePinMenuItem $Shortcut -OnChange $OnChange -Pinned $Shortcut.Pinned))
    $button.Add_ContextMenuOpening({
            param($s, $e)
            $s.ContextMenu.Items.Clear()
            [void]$s.ContextMenu.Items.Add((New-WtHomePinMenuItem $s.Tag -OnChange $s.ContextMenu.Tag))
        })
    $button
}

function New-WtShortcutCard([object[]]$Items, [scriptblock]$OnChange, $Reuse) {
    $card = $Reuse ?? (New-WtCard)
    if ($null -ne $card.Tag -and $card.Tag.Count -eq $Items.Count -and
        (!$Items.Count -or !(Compare-Object $card.Tag $Items -Property Page,Key,Title,Sub,Icon,Pinned,Count -SyncWindow 0 -CaseSensitive))) { return $card }
    $card.Tag = $Items
    Set-WtStyle $card 'Home.Card'
    $panel = New-WtStack Vertical 4
    [void](Add-WtChild $panel (New-WtText '바로 가기' 'T.H2'))
    $card.Child = $panel
    if (-not $Items.Count) { [void](Add-WtChild $panel (New-WtText '자주 연 항목이 여기에 표시됩니다' 'T.Sub')); return $card }
    $grid = [Windows.Controls.Grid]::new()
    foreach ($width in @([Windows.GridLength]::new(1, 'Star'), [Windows.GridLength]::new(32), [Windows.GridLength]::new(1, 'Star'))) {
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = $width; $grid.ColumnDefinitions.Add($cd)
    }
    for ($i = 0; $i -lt [Math]::Min(8, $Items.Count); $i++) {
        $rowIndex = [int][Math]::Floor($i / 2)
        if ($i % 2 -eq 0) { $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto; $grid.RowDefinitions.Add($rd) }
        $tile = New-WtShortcutTile $Items[$i] -OnChange $OnChange
        [Windows.Controls.Grid]::SetColumn($tile, ($i % 2) * 2); [Windows.Controls.Grid]::SetRow($tile, $rowIndex)
        [void]$grid.Children.Add($tile)
    }
    [void](Add-WtChild $panel $grid)
    $card
}

function New-WtMiniCalendar([datetime]$Month, $Calendar, [scriptblock]$OnMonth, $Reuse) {
    $card=$Reuse ?? (New-WtCalendarCard)
    $card.ClearValue([Windows.FrameworkElement]::MarginProperty)
    $state=$card.Tag
    $state.Month=$Month; $state.OnMonth=$OnMonth
    $state.Title.Text=Format-WtDate $Month 'yyyy년 M월'
    $first = [datetime]::new($Month.Year, $Month.Month, 1); $start = $first.AddDays(-[int]$first.DayOfWeek)
    $hostAddon = Get-WtCalendarHost
    for ($i = 0; $i -lt 42; $i++) {
        $date = $start.AddDays($i)
        $dayBucket = if ($Calendar.Days -and $i -lt $Calendar.Days.Count -and $Calendar.Days[$i].Date -eq $date) { $Calendar.Days[$i].Items } else { $Calendar.Items }
        $mark = Get-WtCalendarMark $date $dayBucket
        $isToday = $date -eq [datetime]::Today; $inMonth = $date.Month -eq $Month.Month
        $weekend = $date.DayOfWeek -in [DayOfWeek]::Sunday, [DayOfWeek]::Saturday
        $button=$state.Days.Children[$i]
        $button.Tag=@{ Page=$hostAddon.Id; Date=$date }
        [Windows.Automation.AutomationProperties]::SetName($button, (ConvertTo-WtDateText $date))
        $button.IsEnabled = $null -ne $hostAddon
        $button.ToolTip = if ($Calendar.Errors.Count) { @($Calendar.Errors.Reason) -join "`n" } elseif ($mark.ToolTip) { $mark.ToolTip } else { Format-WtDate $date -Kind text }
        $circle=$button.Content; $number=$circle.Child; $number.Text=[string]$date.Day
        $painted = $inMonth -and $mark.Kind
        Set-WtResource $number Foreground $(if ($isToday) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($weekend) { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($isToday) { $number.FontWeight='SemiBold' } else { $number.ClearValue([Windows.Controls.TextBlock]::FontWeightProperty) }
        if ($isToday -or $painted) { Set-WtResource $circle Background $(if ($isToday) { 'B.Accent' } else { $mark.Back }) }
        else { $circle.ClearValue([Windows.Controls.Border]::BackgroundProperty) }
    }
    $card
}

function New-WtCalendarCard {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $card.Tag = @{}
    $col = New-WtStack Vertical
    $header = [Windows.Controls.Grid]::new(); $header.Height = 28; $header.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    $monthText = $card.Tag.Title = New-WtText '' 'T.H2'; $monthText.VerticalAlignment = 'Center'
    [void]$header.Children.Add($monthText)
    $nav = New-WtStack Horizontal 4; $nav.HorizontalAlignment = 'Right'
    foreach ($step in -1, 1) {
        $button = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $(if ($step -lt 0) { '이전 달' } else { '다음 달' })
        [Windows.Automation.AutomationProperties]::SetName($button, [string]$button.ToolTip)
        $button.Tag = @{ Step = $step; State = $card.Tag }
        $button.Add_Click({ param($s, $e) & $s.Tag.State.OnMonth ($s.Tag.State.Month.AddMonths($s.Tag.Step)) })
        [void](Add-WtChild $nav $button)
    }
    [void]$header.Children.Add($nav); [void](Add-WtChild $col $header)
    $week = [Windows.Controls.Primitives.UniformGrid]::new(); $week.Columns = 7; $week.Height = 20
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') {
        $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text)
    }
    [void](Add-WtChild $col $week)
    $days = $card.Tag.Days = [Windows.Controls.Primitives.UniformGrid]::new(); $days.Columns = 7; $days.Rows = 6
    $template=(Get-WtStyleDictionary Base)['Home.DayCell']
    for ($i = 0; $i -lt 42; $i++) {
        $button=$template.LoadContent()
        $button.Add_Click({ param($s,$e) if ($s.Tag.Page) { Open-WtPage -Id $s.Tag.Page -Args @{Date=$s.Tag.Date} } })
        [void]$days.Children.Add($button)
    }
    [void](Add-WtChild $col $days)
    $legend = New-WtStack Horizontal 16; $legend.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    foreach ($entry in @(@('업무외', 'B.Cal.Overtime.Bg'), @('휴가', 'B.Cal.Leave.Bg'), @('휴무일', 'B.Status.Error.Bg'))) {
        $item = New-WtStack Horizontal 6
        $swatch = [Windows.Controls.Border]::new(); $swatch.Width = 12; $swatch.Height = 12; $swatch.CornerRadius = 6
        Set-WtResource $swatch Background $entry[1]
        [void](Add-WtChild $item $swatch); [void](Add-WtChild $item (New-WtText $entry[0] 'T.Sub'))
        [void](Add-WtChild $legend $item)
    }
    [void](Add-WtChild $col $legend); $card.Child = $col; $card
}

function New-WtTimeline([object[]]$Items, [datetime]$Date, [string]$Page, [string]$ErrorText = '') {
    $card = New-WtCard; Set-WtStyle $card 'Home.Card'
    $col = New-WtStack Vertical
    $header = New-WtCardHeader '오늘 일정' ([string]$Items.Count) '일정 열기' $Page
    $header.Margin = [Windows.Thickness]::new(0)
    [void](Add-WtChild $col $header)
    $allDay = @($Items | Where-Object AllDay)
    if ($allDay.Count) {
        $row = New-WtStack Horizontal 8
        $label = New-WtText '하루 종일' 'T.Sub'; $label.VerticalAlignment = 'Center'; [void](Add-WtChild $row $label)
        foreach ($entry in $allDay) {
            $button = New-WtButton $entry.Title -Kind Link
            $button.MinHeight = 20; $button.Tag = @{ Page = $Page; Date = $Date; Id = $entry.Id }; $button.ToolTip = $entry.ToolTip
            $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date; Id = $s.Tag.Id } })
            [void](Add-WtChild $row $button)
        }
        [void](Add-WtChild $col $row)
    }
    $canvas = [Windows.Controls.Canvas]::new(); $canvas.Height = 116; $canvas.Margin = [Windows.Thickness]::new(0, 8, 0, 0)
    $workHours = Get-WtWorkHours -Date $Date
    $workStart = (ConvertFrom-WtTimeText $workHours['work.start']).TotalMinutes
    $workEnd = (ConvertFrom-WtTimeText $workHours['work.end']).TotalMinutes
    $rangeStart = $workStart - 60; $rangeEnd = $workEnd + 120
    $rail = [Windows.Controls.Border]::new(); $rail.Height = 20; $rail.CornerRadius = 2
    Set-WtResource $rail Background 'B.Bg.Subtle'
    [Windows.Controls.Canvas]::SetTop($rail, 44); [void]$canvas.Children.Add($rail)
    $work = [Windows.Controls.Border]::new(); $work.Height = 20
    Set-WtResource $work Background 'B.Cal.Work'
    [Windows.Controls.Canvas]::SetTop($work, 44); [void]$canvas.Children.Add($work)
    $ticks = [Collections.Generic.List[object]]::new()
    $minutes = @($rangeStart) + @(for ($minute = [Math]::Ceiling(($rangeStart + 1) / 120) * 120; $minute -lt $rangeEnd; $minute += 120) { $minute }) + @($rangeEnd)
    foreach ($minute in $minutes) {
        $text = New-WtText ($Date.AddMinutes($minute).ToString('HH', [Globalization.CultureInfo]::InvariantCulture)) 'T.CaptionMuted'
        $text.Width = 24; $text.TextAlignment = if ($minute -eq $rangeStart) { 'Left' } elseif ($minute -eq $rangeEnd) { 'Right' } else { 'Center' }
        [Windows.Controls.Canvas]::SetTop($text, 24); [void]$canvas.Children.Add($text)
        $ticks.Add(@{ Text = $text; Minute = $minute })
    }
    $events = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Items | Where-Object { -not $_.AllDay } | Sort-Object Start, End, Title)) {
        $a = ($entry.Start - $Date.Date).TotalMinutes; $b = if ($entry.End -gt $entry.Start) { ($entry.End - $Date.Date).TotalMinutes } else { $a }
        $button = [Windows.Controls.Button]::new(); Set-WtStyle $button 'Home.TimelineEvent'
        $button.Tag = @{ Page = $Page; Date = $Date; Id = $entry.Id }; $button.ToolTip = $entry.ToolTip
        [Windows.Automation.AutomationProperties]::SetName($button, $entry.Title)
        $button.Add_Click({ param($s, $e) Open-WtPage -Id $s.Tag.Page -Args @{ Date = $s.Tag.Date; Id = $s.Tag.Id } })
        if ($a -lt $rangeStart -or $b -gt $rangeEnd) {
            $markers = [Windows.Controls.Grid]::new(); $markers.Width = 10
            foreach ($side in 'Left', 'Right') {
                if (($side -eq 'Left' -and $a -ge $rangeStart) -or ($side -eq 'Right' -and $b -le $rangeEnd)) { continue }
                $marker = New-WtIcon $(if ($side -eq 'Left') { 0xE76B } else { 0xE76C }); $marker.FontSize = 12
                Set-WtResource $marker Foreground 'B.OnAccent'; $marker.HorizontalAlignment = $side
                [void]$markers.Children.Add($marker)
            }
            $button.Content = $markers
        }
        [void]$canvas.Children.Add($button)
        $caption = New-WtText ($entry.Start.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ' ' + $entry.Title) 'T.Sub'
        $caption.TextWrapping = 'NoWrap'; $caption.TextTrimming = 'CharacterEllipsis'; $caption.IsHitTestVisible = $false; [void]$canvas.Children.Add($caption)
        $alarm = $null
        if ($entry.Alarm) {
            $alarm = New-WtIcon 0xEA8F; $alarm.FontSize = 12; Set-WtResource $alarm Foreground 'B.Accent'; $alarm.ToolTip = $entry.ToolTip
            [void]$canvas.Children.Add($alarm)
        }
        $events.Add(@{ Entry = $entry; Start = $a; End = $b; Button = $button; Caption = $caption; Alarm = $alarm })
    }
    $more = New-WtText '' 'T.Sub'; $more.Visibility = 'Collapsed'
    [Windows.Controls.Canvas]::SetRight($more, 0); [Windows.Controls.Canvas]::SetTop($more, 70); [void]$canvas.Children.Add($more)
    $nowLine = [Windows.Controls.Border]::new(); $nowLine.Width = 2; $nowLine.Height = 28; $nowLine.IsHitTestVisible = $false
    Set-WtResource $nowLine Background 'B.Text.Primary'; [Windows.Controls.Canvas]::SetTop($nowLine, 40); [void]$canvas.Children.Add($nowLine)
    $nowLabel = New-WtText '' 'T.Sub'; Set-WtResource $nowLabel Foreground 'B.Text.Primary'; $nowLabel.Width = 96; $nowLabel.TextAlignment = 'Center'; $nowLabel.IsHitTestVisible = $false
    [Windows.Controls.Canvas]::SetTop($nowLabel, 0); [void]$canvas.Children.Add($nowLabel)
    $canvas.Tag = @{ Date = $Date; Start = $rangeStart; End = $rangeEnd; WorkStart = $workStart; WorkEnd = $workEnd; Now = (Get-Date)
        Rail = $rail; Work = $work; Ticks = $ticks; Events = $events; More = $more; Line = $nowLine; Label = $nowLabel }
    $canvas.Add_SizeChanged({ param($s, $e) Set-WtTimelineLayout $s })
    Update-WtTimelineNow $canvas
    [void](Add-WtChild $col $canvas)
    if ($ErrorText) { $message = New-WtText '일정 파일을 읽지 못했습니다' 'T.Sub'; $message.ToolTip = $ErrorText; [void](Add-WtChild $col $message) }
    elseif (-not $Items.Count) { [void](Add-WtChild $col (New-WtText '오늘 일정 없음' 'T.Sub')) }
    $card.Child = $col
    @{ Card = $card; Timeline = $canvas }
}

function Measure-WtTimelinePart($Element, [Windows.Size]$Size) {
    if ($Element.Visibility -eq 'Collapsed') { $Element.Visibility = 'Hidden' }
    $Element.Measure($Size)
    $Element.DesiredSize.Width
}

function Set-WtTimelineLayout($Timeline) {
    $state = $Timeline.Tag
    $width = if ($Timeline.ActualWidth -gt 0) { $Timeline.ActualWidth } else { 584 }
    $span = $state.End - $state.Start
    $state.Rail.Width = $width
    $state.Work.Width = $width * ($state.WorkEnd - $state.WorkStart) / $span
    [Windows.Controls.Canvas]::SetLeft($state.Work, $width * ($state.WorkStart - $state.Start) / $span)
    foreach ($tick in $state.Ticks) {
        $x = $width * ($tick.Minute - $state.Start) / $span
        [Windows.Controls.Canvas]::SetLeft($tick.Text, [Math]::Clamp($x - 12, 0, $width - 24))
    }
    $ends =@([double]::NegativeInfinity, [double]::NegativeInfinity); $hidden = [Collections.Generic.List[object]]::new(); $placed = [Collections.Generic.List[object]]::new()
    foreach ($event in $state.Events) {
        $left = [Math]::Clamp($event.Start, $state.Start, $state.End); $right = [Math]::Clamp($event.End, $state.Start, $state.End)
        $barWidth = [Math]::Max(10.0, $width * ($right - $left) / $span)
        $x = [Math]::Min($width - $barWidth, $width * ($left - $state.Start) / $span)
        $lane = if ($x -ge $ends[0]) { 0 } elseif ($x -ge $ends[1]) { 1 } else { -1 }
        if ($lane -lt 0) {
            $event.Button.Visibility = 'Collapsed'; $event.Caption.Visibility = 'Collapsed'
            if ($event.Alarm) { $event.Alarm.Visibility = 'Collapsed' }
            $hidden.Add($event); continue
        }
        $ends[$lane] = $x + $barWidth
        $event.Button.Visibility = 'Visible'; if ($event.Alarm) { $event.Alarm.Visibility = 'Visible' }
        $placed.Add(@{ Event = $event; X = $x; Width = $barWidth; Lane = $lane })
    }
    $stacked = @($placed | Where-Object { $_.Lane -eq 1 }).Count -gt 0
    $infinite = [Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($item in $placed) {
        $event = $item.Event; $button = $event.Button
        $button.Width = $item.Width; $button.Height = if ($stacked) { 8 } else { 14 }
        if ($button.Content) { $button.Content.Width = $item.Width }  # 범위 밖 표시를 양 끝에 맞춘다.
        $top = if ($stacked) { 46 + $item.Lane * 8 } else { 47 }
        [Windows.Controls.Canvas]::SetLeft($button, $item.X); [Windows.Controls.Canvas]::SetTop($button, $top)
        if ($event.Alarm) {
            $alarm = $event.Alarm
            $alarmWidth = Measure-WtTimelinePart $alarm $infinite
            $alarmX = $item.X + $item.Width
            if ($alarmX + $alarmWidth -gt $width + 0.01) {
                $alarmX = $item.X - $alarmWidth
                $blocked = $alarmX -lt -0.01 -or @($placed | Where-Object { $_.Lane -eq $item.Lane -and -not [object]::ReferenceEquals($_, $item) -and
                        $_.X -lt $item.X -and $_.X + $_.Width -gt $alarmX + 0.01 }).Count
                if ($blocked) { $alarmX = $null }
            }
            $alarm.Visibility = if ($null -eq $alarmX) { 'Collapsed' } else { 'Visible' }
            if ($null -ne $alarmX) { [Windows.Controls.Canvas]::SetLeft($alarm, $alarmX); [Windows.Controls.Canvas]::SetTop($alarm, $top - 2) }
        }
        $event.Caption.MaxWidth = $width
        $item.CaptionWidth = Measure-WtTimelinePart $event.Caption $infinite
    }
    $assumed = $hidden.Count; $unnamed = [Collections.Generic.List[object]]::new()
    for ($pass = 0; $pass -lt 4; $pass++) {
        $state.More.Text = "+$assumed"
        $limits = @($width, $width)
        if ($assumed) { $limits[0] = $width - (Measure-WtTimelinePart $state.More $infinite) - 12 }
        $captionEnds = @([double]::NegativeInfinity, [double]::NegativeInfinity); $unnamed.Clear()
        foreach ($item in $placed) {
            $caption = $item.Event.Caption; $captionWidth = $item.CaptionWidth
            $line = -1; $captionX = 0
            for ($l = 0; $l -lt 2 -and $line -lt 0; $l++) {
                $x = [Math]::Max(0.0, [Math]::Min($item.X, $limits[$l] - $captionWidth))
                if ($x -ge $captionEnds[$l] -and $x + $captionWidth -le $limits[$l] + 0.01) { $line = $l; $captionX = $x }
            }
            $caption.Visibility = if ($line -lt 0) { 'Collapsed' } else { 'Visible' }
            if ($line -lt 0) { $unnamed.Add($item.Event); continue }
            $captionEnds[$line] = $captionX + $captionWidth + 12
            [Windows.Controls.Canvas]::SetLeft($caption, $captionX); [Windows.Controls.Canvas]::SetTop($caption, 70 + $line * 18)
        }
        if ($hidden.Count + $unnamed.Count -eq $assumed) { break }
        $assumed = $hidden.Count + $unnamed.Count
    }
    $rest = @(@($hidden) + @($unnamed) | Sort-Object { $_.Start }, { $_.End })
    $state.More.Text = "+$($rest.Count)"; $state.More.ToolTip = @($rest | ForEach-Object { $_.Entry.ToolTip }) -join "`n`n"
    $state.More.Visibility = if ($rest.Count) { 'Visible' } else { 'Collapsed' }
    Set-WtTimelineClock $state $width
}

function Set-WtTimelineClock($state, $width) {
    $minute = ($state.Now - $state.Date.Date).TotalMinutes
    $visible = $minute -ge $state.Start -and $minute -le $state.End
    $state.Line.Visibility = $state.Label.Visibility = if ($visible) { 'Visible' } else { 'Collapsed' }
    if ($visible) {
        $x = $width * ($minute - $state.Start) / ($state.End - $state.Start)
        [Windows.Controls.Canvas]::SetLeft($state.Line, $x - 1)
        [Windows.Controls.Canvas]::SetLeft($state.Label, [Math]::Clamp($x - 48, 0, $width - 96))
        $state.Label.Text = '지금 ' + $state.Now.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture)
    }
}

function Register-WtTableHead($Head, $List, [scriptblock]$OnWidthChanged) {
    $script:tableHeads.Remove($List) | Out-Null
    $script:tableHeads.Add($List, @{ Head = $Head; Padding = $Head.Padding; OnWidthChanged = $OnWidthChanged })
    $List.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
        param($s, $e)
        if ($e.ViewportWidthChange -or $e.ViewportHeightChange -or $e.ExtentHeightChange -or $e.ExtentWidthChange) { Update-WtTableHead $s }
    })
    $List.Add_Loaded({ param($s, $e) Update-WtTableHead $s })
    Update-WtTableHead $List
}
function Update-WtTableHead($List) {
    $state = $null
    if (-not $script:tableHeads.TryGetValue($List, [ref]$state)) { return }
    $scroll = $state.Scroll
    if (!$scroll -or !$List.IsAncestorOf($scroll)) { $scroll = $state.Scroll = Get-WtVisualChild $List ([Windows.Controls.ScrollViewer]) }
    $width = 0
    if ($scroll -and $scroll.ComputedVerticalScrollBarVisibility -eq 'Visible') {
        $bar = $scroll.Template.FindName('PART_VerticalScrollBar', $scroll)
        if ($bar) { $width = $bar.ActualWidth; if ($width -le 0) { $width = $bar.Width } }
    }
    $p = $state.Padding
    if ($state.Head.Padding.Right -ne $p.Right + $width) {
        $state.Head.Padding = [Windows.Thickness]::new($p.Left, $p.Top, $p.Right + $width, $p.Bottom)
        if ($state.OnWidthChanged) { & $state.OnWidthChanged $List }
    }
}

$script:tableColumnMax = 360
function Set-WtDocumentTableWidths($Table) {
    if (-not $Table.Tag -or -not $Table.Tag.Weights) { return }
    $box = if ($Table.Parent -is [Windows.Documents.FlowDocument]) { $Table.Parent.Parent }
    $scroll = if ($box -is [Windows.Controls.RichTextBox]) { $box.Parent }
    $holder = if ($scroll -is [Windows.Controls.ScrollViewer]) { $scroll.Parent }
    if ($holder -isnot [Windows.Documents.BlockUIContainer]) { return }   # 칸 밖의 표(다른 곳에서 직접 만든 문서)는 다루지 않는다
    $parent = $holder.Parent
    $inset = $holder.Margin.Left + $holder.Margin.Right + $holder.Padding.Left + $holder.Padding.Right
    while ($parent -and $parent -isnot [Windows.Controls.RichTextBox]) {
        if ($parent -is [Windows.Documents.Block]) {
            $inset += $parent.Padding.Left + $parent.Padding.Right + $parent.Margin.Left + $parent.Margin.Right
        } elseif ($parent -is [Windows.Documents.FlowDocument]) {
            $pad = $parent.PagePadding
            if (-not [double]::IsNaN($pad.Left)) { $inset += $pad.Left + $pad.Right }
        }
        $parent = $parent.Parent
    }
    if (-not $parent -or $parent.ViewportWidth -le 0) { return }
    $outer = $parent.ViewportWidth - $inset
    $edge = $Table.Margin.Left + $Table.Margin.Right + $Table.BorderThickness.Left + $Table.BorderThickness.Right
    $available = $outer - $edge - 1
    if ($available -le 0) { return }
    $n = $Table.Columns.Count
    $minimum = Get-WtDocumentTableMinimum $Table
    $widths = [double[]]::new($n)
    $weights = $Table.Tag.Weights
    $need = ($minimum | Measure-Object -Sum).Sum
    $wide = $need -gt $available
    if ($wide) {
        for ($i = 0; $i -lt $n; $i++) { $widths[$i] = $minimum[$i] }
    } else {
        $pending = [Collections.Generic.List[int]]::new()
        for ($i = 0; $i -lt $n; $i++) { $pending.Add($i) }
        $remaining = $available
        while ($pending.Count) {
            $weight = 0.0; foreach ($i in $pending) { $weight += $weights[$i] }
            $small = @($pending | Where-Object { $remaining * $weights[$_] / $weight -lt $minimum[$_] })
            if (-not $small.Count) {
                foreach ($i in $pending) { $widths[$i] = $remaining * $weights[$i] / $weight }
                break
            }
            foreach ($i in $small) { $widths[$i] = $minimum[$i]; $remaining -= $minimum[$i]; [void]$pending.Remove($i) }
        }
    }
    $sum = ($widths | Measure-Object -Sum).Sum
    for ($i = 0; $i -lt $n; $i++) {
        $star = 10 * $widths[$i] / $sum
        if ([Math]::Abs($Table.Columns[$i].Width.Value - $star) -gt 0.0001 -or -not $Table.Columns[$i].Width.IsStar) {
            $Table.Columns[$i].Width = [Windows.GridLength]::new($star, 'Star')
        }
    }
    $bar = if ($wide) { 'Auto' } else { 'Disabled' }
    if ($scroll.HorizontalScrollBarVisibility -ne $bar) {
        if (-not $wide) { $scroll.ScrollToHorizontalOffset(0) }
        $scroll.HorizontalScrollBarVisibility = $bar
    }
    if ($wide) {
        $width = [Math]::Ceiling($need + $edge + 1)
        if ($box.Width -ne $width) { $box.Width = $width }
    } elseif (-not [double]::IsNaN($box.Width)) { $box.ClearValue([Windows.FrameworkElement]::WidthProperty) }
    $Table.Tag.Laid = $true   # 폭을 정했다(가로 위치 되살리기는 이 뒤에, Markdown.psm1 Restore-WtMdTableScroll)
}

function Get-WtDocumentTableMinimum($Table) {
    $key = '{0}|{1}' -f $Table.FontSize, $Table.FontFamily.Source
    if ($Table.Tag.MinimumKey -ceq $key -and $Table.Tag.Minimum) { return , $Table.Tag.Minimum }
    $n = $Table.Columns.Count
    $minimum = [double[]]::new($n)
    $measure = [Windows.Controls.TextBlock]::new()
    $infinite = [Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)
    foreach ($group in $Table.RowGroups) {
        foreach ($row in $group.Rows) {
            for ($i = 0; $i -lt $n; $i++) {
                $cell = $row.Cells[$i]
                $measure.FontFamily = $cell.FontFamily; $measure.FontSize = $cell.FontSize; $measure.FontWeight = $cell.FontWeight
                $text = [Windows.Documents.TextRange]::new($cell.ContentStart, $cell.ContentEnd).Text
                $side = $cell.Padding.Left + $cell.Padding.Right + $cell.BorderThickness.Left + $cell.BorderThickness.Right
                $minimum[$i] = [Math]::Max($minimum[$i], $side)   # 빈 열도 칸 여백만큼은 남긴다
                foreach ($word in [regex]::Matches($text, '\S+')) {
                    $measure.Text = $word.Value; $measure.Measure($infinite)
                    $minimum[$i] = [Math]::Max($minimum[$i], [Math]::Min($script:tableColumnMax, [Math]::Ceiling($measure.DesiredSize.Width) + $side))
                }
            }
        }
    }
    $Table.Tag.Minimum = $minimum; $Table.Tag.MinimumKey = $key
    , $minimum
}
function Set-WtDocumentTablesLayout($View) {
    function Update-DocumentBlocks($Blocks) {
        foreach ($block in $Blocks) {
            if ($block -is [Windows.Documents.Table]) {
                Set-WtDocumentTableWidths $block
                foreach ($group in $block.RowGroups) { foreach ($row in $group.Rows) { foreach ($cell in $row.Cells) { Update-DocumentBlocks $cell.Blocks } } }
            } elseif ($block -is [Windows.Documents.BlockUIContainer]) {
                $scroll = $block.Child
                if ($scroll -is [Windows.Controls.ScrollViewer] -and $scroll.Content -is [Windows.Controls.RichTextBox] -and $scroll.Content.Document) {
                    Update-DocumentBlocks $scroll.Content.Document.Blocks
                }
            } elseif ($block -is [Windows.Documents.Section]) { Update-DocumentBlocks $block.Blocks }
            elseif ($block -is [Windows.Documents.List]) { foreach ($item in $block.ListItems) { Update-DocumentBlocks $item.Blocks } }
        }
    }
    Update-DocumentBlocks $View.Document.Blocks
}

$script:columnBase = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
function Set-WtTableColumnScale($Table) {
    $scale = Get-WtFontScale
    foreach ($column in $Table.Columns) {
        $base = $null
        if (-not $script:columnBase.TryGetValue($column, [ref]$base)) {
            if (-not $column.Width.IsAbsolute) { continue }
            $base = [double]$column.Width.Value
            $script:columnBase.Add($column, $base)
        }
        $width = [Math]::Round([double]$base * $scale)
        if ($column.Width.Value -ne $width -or -not $column.Width.IsAbsolute) { $column.Width = [Windows.Controls.DataGridLength]::new($width) }
    }
}
Export-ModuleMember -Function Register-WtTableHead, Update-WtTableHead, Set-WtDocumentTableWidths, Set-WtDocumentTablesLayout, Set-WtTableColumnScale

function Update-WtTimelineNow($Timeline, [datetime]$Now = (Get-Date)) {
    $state = $Timeline.Tag; $state.Now = $Now; $nextFound = $false
    $layout = [double]::IsNaN($state.Rail.Width)
    foreach ($event in $state.Events) {
        $entry = $event.Entry
        $past = $(if ($entry.End -gt $entry.Start) { $entry.End } else { $entry.Start }) -le $Now
        $look = if ($past) { 'past' } elseif (-not $nextFound) { 'next' } else { 'later' }
        if ($look -eq 'next') { $nextFound = $true }
        if ($event.Look -ceq $look) { continue }
        $event.Look = $look
        $layout = $true
        Set-WtResource $event.Button Background $(switch ($look) { 'past' { 'B.Border.Strong' } 'next' { 'B.Accent' } default { 'B.Accent.Later' } })
        Set-WtResource $event.Caption Foreground $(switch ($look) { 'past' { 'B.Text.Tertiary' } 'next' { 'B.Text.Primary' } default { 'B.Text.Secondary' } })
        $event.Caption.FontWeight = if ($look -eq 'next') { 'SemiBold' } else { 'Normal' }
    }
    if ($layout) { Set-WtTimelineLayout $Timeline }
    else { Set-WtTimelineClock $state $state.Rail.Width }
}

function New-WtNextEventLine([object[]]$Items) {
    $line = New-WtStack Horizontal 8; $line.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $pill = [Windows.Controls.Border]::new(); Set-WtStyle $pill 'Home.NextPill'
    $pill.Child = New-WtText '' 'Home.NextPillText'
    $title = New-WtText '' 'T.Strong'; $title.VerticalAlignment = 'Center'; $title.TextWrapping = 'NoWrap'; $title.TextTrimming = 'CharacterEllipsis'
    [void](Add-WtChild $line $pill); [void](Add-WtChild $line $title)
    $line.Tag = @{ Items = @($Items | Where-Object { -not $_.AllDay } | Sort-Object Start, End, Title); Pill = $pill; Title = $title }
    Update-WtNextEventLine $line
    $line
}

function Update-WtNextEventLine($Line, [datetime]$Now = (Get-Date)) {
    $state = $Line.Tag
    $next = @(Get-WtNextEventItem $state.Items $Now)
    $Line.Visibility = if ($next.Count) { 'Visible' } else { 'Collapsed' }
    if (-not $next.Count) { return }
    $left = [int][Math]::Ceiling(($next[0].Start - $Now).TotalMinutes)
    $state.Pill.Child.Text = if ($left -le 0) { '진행 중' } elseif ($left -lt 60) { "${left}분 후" } elseif ($left % 60) { "$([Math]::Floor($left / 60))시간 $($left % 60)분 후" } else { "$($left / 60)시간 후" }
    $state.Title.Text = $next[0].Start.ToString('HH:mm', [Globalization.CultureInfo]::InvariantCulture) + ' ' + $next[0].Title
}

function Get-WtNextEventItem([object[]]$Items, [datetime]$Now = (Get-Date)) {
    $Items | Where-Object { -not $_.Done -and -not $_.AllDay -and
        $(if ($_.End -gt $_.Start) { $_.End } else { $_.Start }) -gt $Now } |
        Sort-Object Start, End, Title | Select-Object -First 1
}
Export-ModuleMember -Function Get-WtNextEventItem

function New-WtHomePinContextMenu {
    $menu = New-WtContextMenu
    Set-WtStyle $menu 'Home.PinMenu'
    $menu
}

Export-ModuleMember -Function New-WtHomeLayout, New-WtHomePinContextMenu, New-WtHomePinMenuItem, New-WtShortcutCard, New-WtMiniCalendar, New-WtTimeline, Set-WtTimelineLayout, New-WtNextEventLine, Update-WtNextEventLine, Update-WtTimelineNow

# ---- 설정 · 도움말 창 (따로 뜨는 창)
function New-WtUtilityWindow([string]$Title, [double]$Width = 960, [double]$Height = 680) {
    $xaml = Get-WtUtilityWindowXaml
    $w = ConvertFrom-WtXaml $xaml
    $owner = if (Get-Command Get-WtWindow -ErrorAction Ignore) { Get-WtWindow } else { $null }
    if ($owner -and ($owner.IsVisible -or [Windows.Interop.WindowInteropHelper]::new($owner).Handle -ne [IntPtr]::Zero)) {
        $w.Owner = $owner; $w.Resources.MergedDictionaries.Add($owner.Resources)
    } else { $w.WindowStartupLocation = 'CenterScreen'; $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Table)) }
    $w.Width = $Width; $w.Height = $Height; $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    $named.MinButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).WindowState = 'Minimized' })
    $named.CloseButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    $named.MaxButton.Add_Click({
            param($s, $e)
            $win = [Windows.Window]::GetWindow($s)
            $win.WindowState = if ($win.WindowState -eq 'Maximized') { 'Normal' } else { 'Maximized' }
        })
    $w.Add_StateChanged({
            param($s, $e)
            $max = $s.WindowState -eq 'Maximized'
            $s.FindName('MaxGlyph').Text = [string][char]$(if ($max) { 0xE923 } else { 0xE922 })
            $s.FindName('MaxButton').ToolTip = if ($max) { '이전 크기로 복원' } else { '최대화' }
            $edge = [Windows.SystemParameters]::WindowResizeBorderThickness
            $s.FindName('Frame').Margin = if ($max) { [Windows.Thickness]::new($edge.Left + 2, $edge.Top + 2, $edge.Right + 2, $edge.Bottom + 2) } else { [Windows.Thickness]::new(0) }
            $outline = $s.FindName('WindowBorder')
            if ($outline) { $outline.BorderThickness = [Windows.Thickness]::new($(if ($max) { 0 } else { 1 })) }
        })
    @{ Window = $w; Title = $named.TitleText; Body = $named.Body }
}

Export-ModuleMember -Function New-WtUtilityWindow

function Get-WtUtilityWindowXaml {
@'
<Window {NS} Width="960" Height="680" MinWidth="720" MinHeight="480" WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="False"
    WindowStartupLocation="CenterOwner" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
        <Button x:Name="MinButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최소화" AutomationProperties.Name="최소화">
          <TextBlock Text="&#xE921;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
        <Button x:Name="MaxButton" Style="{DynamicResource Btn.Chrome}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="최대화" AutomationProperties.Name="최대화">
          <TextBlock x:Name="MaxGlyph" Text="&#xE922;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
        <Button x:Name="CloseButton" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기" AutomationProperties.Name="닫기">
          <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
        </Button>
      </StackPanel>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
    <Border x:Name="Body" Grid.Row="1" Margin="8,0,8,8"/>
    <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
}


# ---- 편집 모달 창 (다른 탭의 항목 하나를 그 자리에서 보고 고친다, 디자인 7절 「편집 모달 창」)
function Get-WtCardModalXaml([switch]$Print) {
    $template=@'
<Window {NS} {SIZE} WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="False"
    WindowStartupLocation="CenterOwner" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" IsTabStop="False" ToolTip="닫기 (Esc)" AutomationProperties.Name="창 닫기">
        <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
      </Button>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
{BODY}
    <DockPanel Grid.Row="2" Style="{DynamicResource {BAR}}">
      <StackPanel x:Name="Buttons" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
      <TextBlock x:Name="Status" Style="{DynamicResource EditModal.Status}"/>
    </DockPanel>
    <Border x:Name="WindowBorder" Grid.RowSpan="3" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
    if ($Print) {
        $size='Width="920" Height="760" MinWidth="720" MinHeight="540"'
        $body=Get-WtPrintBodyXaml
        $bar='Print.Bar'
    } else {
        $size='Width="760" Height="600" MinWidth="480" MinHeight="360"'
        $body='    <Border x:Name="Body" Grid.Row="1" Style="{DynamicResource EditModal.Body}"/>'
        $bar='EditModal.Bar'
    }
    $template.Replace('{SIZE}',$size).Replace('{BODY}',$body).Replace('{BAR}',$bar)
}

function Get-WtWindowFit([Windows.Rect]$Area, [double]$Left, [double]$Top, [double]$Width, [double]$Height) {
    $w = [Math]::Min($Width, $Area.Width); $h = [Math]::Min($Height, $Area.Height)
    @{ Width = $w; Height = $h
        Left = [Math]::Max($Area.Left, [Math]::Min($Left, $Area.Right - $w)); Top = [Math]::Max($Area.Top, [Math]::Min($Top, $Area.Bottom - $h)) }
}

function Get-WtWindowArea([double]$Left, [double]$Top, [double]$Width, [double]$Height) {
    $sp = [Windows.SystemParameters]
    $x = $Left + $Width / 2; $y = $Top + $Height / 2
    if ($x -ge 0 -and $x -lt $sp::PrimaryScreenWidth -and $y -ge 0 -and $y -lt $sp::PrimaryScreenHeight) { return $sp::WorkArea }
    [Windows.Rect]::new($sp::VirtualScreenLeft, $sp::VirtualScreenTop, $sp::VirtualScreenWidth, $sp::VirtualScreenHeight)
}

function New-WtEditModal([string]$Title, [double]$Width = 760, [double]$Height = 600) {
    New-WtCardModal $Title $Width $Height
}

function New-WtCardModal([string]$Title,[double]$Width,[double]$Height,$Owner,[switch]$Print) {
    $xaml=Get-WtCardModalXaml -Print:$Print
    $w=ConvertFrom-WtXaml $xaml
    if (!$Owner.IsVisible -and (Get-Command Get-WtWindow -ErrorAction Ignore)) { $Owner=Get-WtWindow }
    if ($Owner.IsVisible) {
        $w.Owner=$Owner
        $w.Resources.MergedDictionaries.Add($Owner.Resources)
        if ($Owner.Icon) { $w.Icon=$Owner.Icon }
    } else {
        $w.WindowStartupLocation='CenterScreen'
        $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary ($Print ? 'Editor' : 'Base')))
    }
    Set-WtEditModalSize $w $Width $Height
    $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    $named.CloseButton.Add_Click({ param($s, $e) [Windows.Window]::GetWindow($s).Close() })
    $w.Add_Loaded({
            param($s, $e)
            if ($s.WindowState -ne 'Normal') { return }
            $fit = Get-WtWindowFit (Get-WtWindowArea $s.Left $s.Top $s.ActualWidth $s.ActualHeight) $s.Left $s.Top $s.ActualWidth $s.ActualHeight
            if ($fit.Width -lt $s.ActualWidth) { $s.Width = [Math]::Max($s.MinWidth, $fit.Width) }
            if ($fit.Height -lt $s.ActualHeight) { $s.Height = [Math]::Max($s.MinHeight, $fit.Height) }
            if ($fit.Left -ne $s.Left) { $s.Left = $fit.Left }
            if ($fit.Top -ne $s.Top) { $s.Top = $fit.Top }
        })
    $named.Window=$w; $named.Title=$named.TitleText; $named.Close=$named.CloseButton
    foreach ($key in 'TitleText','CloseButton','WindowBorder') { $named.Remove($key) }
    $named
}
function Set-WtEditModalSize($Window,[double]$Width,[double]$Height) {
    $area = [Windows.SystemParameters]::WorkArea
    $Window.Width = [Math]::Max($Window.MinWidth, [Math]::Min($Width, $area.Width - 32))
    $Window.Height = [Math]::Max($Window.MinHeight, [Math]::Min($Height, $area.Height - 32))
    if ($Window.IsLoaded -and $Window.Owner) {
        $owner=$Window.Owner
        $left=$owner.Left+($owner.ActualWidth-$Window.Width)/2
        $top=$owner.Top+($owner.ActualHeight-$Window.Height)/2
        $fit=Get-WtWindowFit (Get-WtWindowArea $left $top $Window.Width $Window.Height) $left $top $Window.Width $Window.Height
        $Window.Left=$fit.Left; $Window.Top=$fit.Top
    }
}
Export-ModuleMember -Function New-WtEditModal, Set-WtEditModalSize, Get-WtWindowFit, Get-WtWindowArea

# ---- 여럿 중 하나 고르기 창 (디자인 7절 「대화상자」의 고르기 목록)
function Read-WtListChoice([string]$Title, [object[]]$Rows, [string]$Accept = '열기', [string]$ListName = '목록',
    [string]$Note = '', [string]$LeftText = '', [scriptblock]$LeftAction = $null) {
    $dialog = New-WtListChoiceDialog @PSBoundParameters
    [void]$dialog.Window.ShowDialog()
    $dialog.Window.Tag.Result
}

function New-WtListChoiceDialog([string]$Title, [object[]]$Rows, [string]$Accept = '열기', [string]$ListName = '목록',
    [string]$Note = '', [string]$LeftText = '', [scriptblock]$LeftAction = $null) {
    $dialog = New-WtModal $Title
    if ($Note) {
        $dialog.Body.Margin = '0,4,0,0'
        $dialog.Note = New-WtText $Note 'T.CaptionMuted'
        $dialog.Note.TextTrimming = 'CharacterEllipsis'
        $dialog.Note.TextWrapping = 'NoWrap'
        $dialog.Note.ToolTip = $Note
        [void](Add-WtChild $dialog.Body $dialog.Note)
    }
    if ($LeftText) {
        $dialog.LeftButton = New-WtButton $LeftText Link
        $dialog.LeftButton.Tag = $LeftAction
        $dialog.LeftButton.Add_Click({ param($s,$e) if ($s.Tag) { & $s.Tag } })
        [void](Add-WtChild $dialog.LeftButtons $dialog.LeftButton)
    }
    $list = [Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Pick.List'
    [Windows.Automation.AutomationProperties]::SetName($list, $ListName)
    $list.ItemsSource = @(foreach ($r in @($Rows)) {
            [pscustomobject]@{ Title = [string]$r.Title; Sub = [string]$r.Sub; Value = $r.Value; Linked = $false; LinkedShown = 'Collapsed'; Selectable = $true }
        })
    $list.SelectedIndex = 0
    [void](Add-WtChild $dialog.Body $list)
    $ok = New-WtButton $Accept -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '닫기'; $cancel.IsCancel = $true
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $state = @{ List = $list; Result = $null }
    $dialog.Window.Tag = $state
    $ok.Tag = $dialog.Window; $list.Tag = $dialog.Window
    $pick = {
        param($s, $e)
        $window = $s.Tag; $item = $window.Tag.List.SelectedItem
        if (-not $item) { return }
        $window.Tag.Result = $item.Value
        $window.DialogResult = $true
    }
    $ok.Add_Click($pick)
    $list.Add_MouseDoubleClick($pick)
    $dialog.Window.Add_ContentRendered({
            param($s, $e)
            $l = $s.Tag.List
            if (-not $l.SelectedItem) { return }
            $l.UpdateLayout()
            $container = $l.ItemContainerGenerator.ContainerFromItem($l.SelectedItem)
            if ($container) { [void]$container.Focus() }
        })
    $dialog.List = $list; $dialog.Accept = $ok; $dialog.Cancel = $cancel
    $dialog
}
function Read-WtClipboardBytes($Source, [int]$Limit) {
    if ($Source -is [byte[]] -and $Source.Length -le $Limit) { return ,$Source }
    $com = $Source -is [Runtime.InteropServices.ComTypes.IStream]
    if (!$com -and $Source -isnot [IO.Stream]) { throw '읽을 수 없는 파일 형식입니다.' }
    $buffer = [byte[]]::new(65536)
    $output = [IO.MemoryStream]::new()
    $count = [IntPtr]::Zero
    try {
        if ($com) { $count = [Runtime.InteropServices.Marshal]::AllocCoTaskMem(4) }
        elseif ($Source.CanSeek) { $Source.Position = 0 }
        do {
            if ($com) {
                $Source.Read($buffer,$buffer.Length,$count)
                $n = [Runtime.InteropServices.Marshal]::ReadInt32($count)
            } else { $n = $Source.Read($buffer,0,$buffer.Length) }
            if ($output.Length + $n -gt $Limit) { throw '파일 크기가 한도를 넘었습니다.' }
            $output.Write($buffer,0,$n)
        } while ($n)
        return ,$output.ToArray()
    } finally {
        if ($com) { [Runtime.InteropServices.Marshal]::FreeCoTaskMem($count) }
        $output.Dispose()
    }
}

function New-WtHtmlClipboardData([string]$Html, [string]$Text) {
    $utf8 = [Text.Encoding]::UTF8
    $format = "Version:0.9`r`nStartHTML:{0:D10}`r`nEndHTML:{1:D10}`r`nStartFragment:{2:D10}`r`nEndFragment:{3:D10}`r`n"
    $prefix = '<html><head><meta charset="utf-8"></head><body>' + "`r`n<!--StartFragment-->"
    $suffix = "<!--EndFragment-->`r`n</body></html>"
    $start = $utf8.GetByteCount(($format -f 0,0,0,0))
    $first = $start + $utf8.GetByteCount($prefix)
    $last = $first + $utf8.GetByteCount($Html)
    $end = $last + $utf8.GetByteCount($suffix)
    $header = $format -f $start,$end,$first,$last
    $data = [Windows.DataObject]::new()
    $data.SetData([Windows.DataFormats]::Html,[IO.MemoryStream]::new($utf8.GetBytes($header+$prefix+$Html+$suffix)),$false)
    $data.SetData([Windows.DataFormats]::UnicodeText,$Text,$false)
    $data
}

function Get-WtClipboardPayload($Data = $null) {
    if (!$PSBoundParameters.ContainsKey('Data')) { $Data=[Windows.Clipboard]::GetDataObject() }
    $payload=@{Kind='empty'; Paths=[string[]]@(); Text=''; Bytes=[byte[]]@()}
    if ($null -eq $Data) { return $payload }
    if ($Data.GetDataPresent([Windows.DataFormats]::FileDrop)) {
        $paths=$Data.GetData([Windows.DataFormats]::FileDrop)
        if ($paths.Count) { $payload.Kind='files'; $payload.Paths=[string[]]$paths; return $payload }
    }
    if ($Data.GetDataPresent('FileGroupDescriptorW') -and $Data.GetDataPresent('FileContents')) {
        try {
            $descriptor = Read-WtClipboardBytes ($Data.GetData('FileGroupDescriptorW')) 596
            if ([BitConverter]::ToUInt32($descriptor,0) -ne 1) { throw '한 파일만 지원합니다.' }
            $name = [Text.Encoding]::Unicode.GetString($descriptor,76,520).Split([char]0)[0]
            if (!$name -or $name -ne [IO.Path]::GetFileName($name)) { throw '파일 이름을 읽을 수 없습니다.' }
            $bytes = Read-WtClipboardBytes ($Data.GetData('FileContents')) 100MB
            if (!$bytes.Length) { throw '빈 파일입니다.' }
            $payload.Kind='file'; $payload.Name=$name; $payload.Bytes=$bytes
            if ($name -like '*.msg') { $payload.Text=[IO.Path]::GetFileNameWithoutExtension($name) }
        } catch {
            $payload.Kind='other'
            $payload.Reason='메일을 바로 붙이지 못했습니다. 바탕 화면으로 끌어 저장한 뒤 그 파일을 붙이세요.'
        }
        return $payload
    }
    if ($Data.GetDataPresent([Windows.DataFormats]::UnicodeText)) {
        $payload.Kind='text'
        $payload.Text=[string]$Data.GetData([Windows.DataFormats]::UnicodeText)
        return $payload
    }
    $bitmap=$null
    if ($Data.GetDataPresent('PNG')) {
        try {
            $png=$Data.GetData('PNG')
            if ($png -is [byte[]]) { $png=[IO.MemoryStream]::new($png,$false) }
            if ($png -is [IO.Stream]) {
                if ($png.CanSeek) { $png.Position=0 }
                $decoder=[Windows.Media.Imaging.PngBitmapDecoder]::new($png,'PreservePixelFormat','OnLoad')
                $bitmap=$decoder.Frames[0]
            }
        } catch { $bitmap=$null }
    }
    if (!$bitmap -and $Data.GetDataPresent([Windows.DataFormats]::Bitmap)) { $bitmap=$Data.GetData([Windows.DataFormats]::Bitmap) }
    $payload.Kind='other'
    if ($bitmap -is [Windows.Media.Imaging.BitmapSource]) {
        $encoder=[Windows.Media.Imaging.PngBitmapEncoder]::new()
        $encoder.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bitmap))
        $stream=[IO.MemoryStream]::new()
        try { $encoder.Save($stream); $payload.Bytes=$stream.ToArray(); $payload.Kind='image' }
        finally { $stream.Dispose() }
    }
    $payload
}
Export-ModuleMember -Function Get-WtClipboardPayload, New-WtHtmlClipboardData
Export-ModuleMember -Function Read-WtListChoice, New-WtListChoiceDialog

# ---- 빠른 적기 창 (단축키로 어디서든 띄우는 작은 창, 디자인 7절 「빠른 적기 창」)
function Get-WtCaptureWindowXaml {
@'
<Window {NS} Width="560" Height="320" MinWidth="360" MinHeight="200" WindowStyle="None" ResizeMode="CanResize" ShowInTaskbar="True" Topmost="True"
    ShowActivated="True" WindowStartupLocation="Manual" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Canvas}">
  <WindowChrome.WindowChrome>
    <WindowChrome CaptionHeight="32" ResizeBorderThickness="6" GlassFrameThickness="0" CornerRadius="0" UseAeroCaptionButtons="False"/>
  </WindowChrome.WindowChrome>
  <Grid x:Name="Frame">
    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
    <DockPanel Height="{DynamicResource F.Chrome.Height}">
      <Button x:Name="CloseButton" DockPanel.Dock="Right" Style="{DynamicResource Btn.Close}" WindowChrome.IsHitTestVisibleInChrome="True" ToolTip="닫기 (Esc)" AutomationProperties.Name="닫기">
        <TextBlock Text="&#xE8BB;" Style="{DynamicResource T.Icon}" FontSize="10"/>
      </Button>
      <StackPanel Orientation="Horizontal">
        <Border Style="{DynamicResource Shell.Brand}"><TextBlock Text="W" Style="{DynamicResource Shell.BrandLetter}"/></Border>
        <TextBlock x:Name="TitleText" Style="{DynamicResource T.Sub}" Margin="8,0,0,0" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
      </StackPanel>
    </DockPanel>
    <Border x:Name="Body" Grid.Row="1" Style="{DynamicResource Capture.Body}"/>
    <Border x:Name="WindowBorder" Grid.RowSpan="2" BorderBrush="{DynamicResource B.Border.Default}" BorderThickness="1" IsHitTestVisible="False"/>
  </Grid>
</Window>
'@
}

function New-WtCaptureWindow([string]$Title) {
    $xaml = Get-WtCaptureWindowXaml
    $w = ConvertFrom-WtXaml $xaml
    $main = if (Get-Command Get-WtWindow -ErrorAction Ignore) { Get-WtWindow } else { $null }
    if ($main) {
        $w.Resources.MergedDictionaries.Add($main.Resources)
        if ($main -is [Windows.Window]) {
            $iconBind = [Windows.Data.Binding]::new('Icon')
            $iconBind.Source = $main
            [void]$w.SetBinding([Windows.Window]::IconProperty, $iconBind)
        } elseif ($main.Icon) { $w.Icon = $main.Icon }
    } else { $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Editor)) }
    $w.Title = $Title
    $named = Get-WtNamedElements $w $xaml
    $named.TitleText.Text = $Title
    @{ Window = $w; Frame = $named.Frame; Title = $named.TitleText; Body = $named.Body; Close = $named.CloseButton }
}

function Get-WtCapturePlacement([Windows.Rect]$WorkArea, [double]$Width = 560, [double]$Height = 320) {
    $left = [Math]::Max($WorkArea.Left, [Math]::Round($WorkArea.Left + ($WorkArea.Width - $Width) / 2))
    $top = [Math]::Max($WorkArea.Top + 16, [Math]::Min($WorkArea.Top + 96, $WorkArea.Bottom - 16 - $Height))
    [Windows.Point]::new($left, $top)
}
Export-ModuleMember -Function New-WtCaptureWindow, Get-WtCapturePlacement

function New-WtDayPicker($Popup, [scriptblock]$OnPick) {
    [void](Get-WtStyleDictionary Calendar)
    $picker = @{ Popup = $Popup; OnPick = $OnPick; Month = [datetime]::Today; Selected = $null; Today = [datetime]::Today; Days = [Collections.Generic.List[object]]::new(); MonthText = $null }
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Picker.Panel'; $panel.Tag = $picker
    $col = New-WtStack
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Picker.Head'
    foreach ($step in -1, 1) {
        $tip = if ($step -lt 0) { '이전 달 (PageUp)' } else { '다음 달 (PageDown)' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip)
        $b.Tag = @{ Picker = $picker; Step = $step }
        $b.Add_Click({ param($s, $e) $s.Tag.Picker.Month = $s.Tag.Picker.Month.AddMonths($s.Tag.Step); Update-WtDayPicker $s.Tag.Picker })
        [Windows.Controls.DockPanel]::SetDock($b, $(if ($step -lt 0) { 'Left' } else { 'Right' }))
        [void]$head.Children.Add($b)
    }
    $picker.MonthText = New-WtText '' 'Picker.Year'; [void]$head.Children.Add($picker.MonthText)
    $week = [Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $week 'Picker.Week'
    foreach ($name in '일', '월', '화', '수', '목', '금', '토') { $text = New-WtText $name 'T.CaptionMuted'; $text.TextAlignment = 'Center'; [void]$week.Children.Add($text) }
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 7; $grid.Rows = 6
    [Windows.Input.KeyboardNavigation]::SetDirectionalNavigation($grid, [Windows.Input.KeyboardNavigationMode]::Contained)
    for ($i = 0; $i -lt 42; $i++) {
        $b = [Windows.Controls.Button]::new(); Set-WtStyle $b 'Home.CalendarDay'
        $circle = [Windows.Controls.Border]::new(); Set-WtStyle $circle 'Picker.DayCircle'
        $number = New-WtText '' 'T.Sub'; $number.TextAlignment = 'Center'; $number.VerticalAlignment = 'Center'
        $circle.Child = $number; $b.Content = $circle
        $day = @{ Picker = $picker; Date = [datetime]::Today; Button = $b; Circle = $circle; Number = $number }
        $b.Tag = $day
        $b.Add_Click({ param($s, $e) $p = $s.Tag.Picker; $p.Popup.IsOpen = $false; & $p.OnPick $s.Tag.Date })
        [void]$grid.Children.Add($b); $picker.Days.Add($day)
    }
    $todayLink = New-WtButton '오늘' -Kind Link; Set-WtStyle $todayLink 'Picker.Today'; $todayLink.Tag = $picker
    $todayLink.Add_Click({ param($s, $e) $p = $s.Tag; $p.Popup.IsOpen = $false; & $p.OnPick $p.Today })
    foreach ($x in $head, $week, $grid, $todayLink) { [void]$col.Children.Add($x) }
    $panel.Child = $col
    $panel.Add_PreviewKeyDown({ param($s, $e) if (Invoke-WtDayPickerKey $s.Tag $e.Key) { $e.Handled = $true } })
    $Popup.Child = $panel
    $picker
}
function Invoke-WtDayPickerKey($Picker, $Key) {
    if ($Key -eq [Windows.Input.Key]::Escape) { $Picker.Popup.IsOpen = $false; return $true }
    $step = Get-WtPageStep $Key
    if (-not $step) { return $false }
    $Picker.Month = $Picker.Month.AddMonths($step); Update-WtDayPicker $Picker
    $true
}
function Update-WtDayPicker($Picker) {
    $first = [datetime]::new($Picker.Month.Year, $Picker.Month.Month, 1)
    $start = $first.AddDays(-[int]$first.DayOfWeek)
    $Picker.MonthText.Text = Format-WtDate $first 'yyyy년 M월'
    $calendar = Get-WtCalendarItems -From $start -To $start.AddDays(41)
    for ($i = 0; $i -lt 42; $i++) {
        $day = $Picker.Days[$i]; $date = $start.AddDays($i); $day.Date = $date
        $dayBucket = if ($calendar.Days -and $i -lt $calendar.Days.Count -and $calendar.Days[$i].Date -eq $date) { $calendar.Days[$i].Items } else { $calendar.Items }
        $mark = Get-WtCalendarMark $date $dayBucket
        $inMonth = $date.Month -eq $first.Month; $chosen = $null -ne $Picker.Selected -and $date -eq $Picker.Selected.Date
        $painted = $inMonth -and $mark.Kind
        $day.Number.Text = [string]$date.Day
        Set-WtResource $day.Number FontWeight $(if ($date -eq $Picker.Today.Date) { 'F.BodyStrong.Weight' } else { 'F.Caption.Weight' })
        Set-WtResource $day.Number Foreground $(if ($chosen) { 'B.OnAccent' } elseif (-not $inMonth) { 'B.Text.Disabled' } elseif ($painted) { $mark.Fore } elseif ($date.DayOfWeek -in 'Saturday', 'Sunday') { 'B.Text.Tertiary' } else { 'B.Text.Primary' })
        if ($chosen) { Set-WtResource $day.Circle Background 'B.Accent' } elseif ($painted) { Set-WtResource $day.Circle Background $mark.Back } else { $day.Circle.ClearValue([Windows.Controls.Border]::BackgroundProperty) }
        $label = Format-WtDate $date -Kind text
        $day.Button.ToolTip = if ($mark.ToolTip) { "$label`n$($mark.ToolTip)" } else { $label }
        [Windows.Automation.AutomationProperties]::SetName($day.Button, (ConvertTo-WtDateText $date))
    }
}
function Open-WtDayPicker($Picker, $Selected, [datetime]$Today) {
    $Picker.Selected = $Selected; $Picker.Today = $Today
    $Picker.Month = if ($null -ne $Selected) { $Selected } else { $Today }
    Update-WtDayPicker $Picker
    Show-WtPopup $Picker.Popup
    $want = if ($null -ne $Selected) { $Selected.Date } else { $Today.Date }
    $target = @($Picker.Days | Where-Object { $_.Date -eq $want })[0].Button
    [void]$target.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]({ [void]$target.Focus() }.GetNewClosure()))
}

function Set-WtPlanColumns($Root) {
    $scale = Get-WtFontScale
    $styles = Get-WtStyleDictionary Document
    foreach ($name in 'Label', 'Side', 'Sign', 'Step', 'Time', 'Who') {
        $Root.Resources["Plan.Col.$name"] = [Windows.GridLength]::new([Math]::Round($styles["Plan.Col.$name"].Value * $scale))
    }
}
Export-ModuleMember -Function New-WtDayPicker, Update-WtDayPicker, Open-WtDayPicker, Invoke-WtDayPickerKey, Set-WtPlanColumns

function Close-WtOpenTransient($Root) {
    if ($Root -is [Windows.Controls.Primitives.Popup] -and $Root.IsOpen) { $Root.IsOpen = $false; return $true }
    if ($Root -is [Windows.Controls.ComboBox] -and $Root.IsDropDownOpen) { $Root.IsDropDownOpen = $false; return $true }
    if ($Root -is [Windows.Controls.MenuItem] -and $Root.IsSubmenuOpen) { $Root.IsSubmenuOpen = $false; return $true }
    if ($Root -is [Windows.FrameworkElement] -and $Root.ContextMenu -and $Root.ContextMenu.IsOpen) { $Root.ContextMenu.IsOpen = $false; return $true }
    foreach ($child in [Windows.LogicalTreeHelper]::GetChildren($Root)) {
        if ($child -is [Windows.DependencyObject] -and (Close-WtOpenTransient $child)) { return $true }
    }
    $false
}
Export-ModuleMember -Function Close-WtOpenTransient

# ---- 펼침 면 (디자인 7절 「펼침 면」)
$script:popupProbe = $null   # 숨김 검사는 이것을 넣어 화면에 펼침 창을 띄우지 않는다
function Show-WtPopup($Popup) { if ($script:popupProbe) { & $script:popupProbe $Popup } else { $Popup.IsOpen = $true } }
function New-WtFly($Owner, $Content, [double]$Width, [switch]$Plain) {
    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.StaysOpen = $false; $popup.AllowsTransparency = $true; $popup.Focusable = $false
    $panel = [Windows.Controls.Border]::new(); Set-WtStyle $panel 'Fly'
    if ($Width) { $panel.Width = $Width }
    if ($Plain) { $panel.Padding = [Windows.Thickness]::new(0) }
    $panel.Child = $Content; $popup.Child = $panel
    [void]$Owner.Children.Add($popup)
    $fly = @{ Popup = $popup; Panel = $panel; Anchor = $null; Right = $false; IsOpen = $false; First = $null; OnClose = $null; ClosedAt = 0L; Held = $null }
    $popup.Tag = $panel.Tag = $fly
    $places = ${function:Get-WtFlyPlaces}
    $popup.Placement = 'Custom'
    $popup.CustomPopupPlacementCallback = [Windows.Controls.Primitives.CustomPopupPlacementCallback]{ param($Size, $Target, $Offset) & $places $fly $Size $Target }.GetNewClosure()
    $popup.Add_Closed({
            param($s, $e)
            $f = $s.Tag
            if (-not $f.IsOpen) { return }
            $f.IsOpen = $false; $f.ClosedAt = [Environment]::TickCount64
            if (Test-WtPressOn $f.Anchor) { Watch-WtFlyPress $f }
            if ($f.OnClose) { & $f.OnClose $f }
        })
    $panel.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Escape') { $e.Handled = $true; Close-WtFly $s.Tag -Focus } })
    $fly
}
function Test-WtFlyAbove([Windows.Rect]$Area, [Windows.Rect]$Anchor, [double]$Height) {
    $below = $Area.Bottom - $Anchor.Bottom - 4
    $Height -gt $below -and $Anchor.Top - $Area.Top - 4 -gt $below
}
function Get-WtFlyPlaces($Fly, [Windows.Size]$Size, [Windows.Size]$Target) {
    $anchor = $Fly.Anchor
    $scale = if ($anchor.ActualWidth) { $Target.Width / $anchor.ActualWidth } else { 1 }
    $corner = $anchor.PointToScreen([Windows.Point]::new(0, 0))
    $rect = [Windows.Rect]::new($corner.X / $scale, $corner.Y / $scale, $Target.Width / $scale, $Target.Height / $scale)
    $x = if ($Fly.Right) { $Target.Width - $Size.Width } else { 0 }
    $below = [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($x, $Target.Height + 4 * $scale), 'Horizontal')
    $above = [Windows.Controls.Primitives.CustomPopupPlacement]::new([Windows.Point]::new($x, -$Size.Height - 4 * $scale), 'Horizontal')
    if (Test-WtFlyAbove (Get-WtWindowArea $rect.X $rect.Y $rect.Width $rect.Height) $rect ($Size.Height / $scale)) { $above; $below } else { $below; $above }
}
function Test-WtPressOn($Element) {
    [Windows.Input.Mouse]::LeftButton -eq 'Pressed' -and [Windows.Rect]::new($Element.RenderSize).Contains([Windows.Input.Mouse]::GetPosition($Element))
}
function Watch-WtFlyPress($Fly) {
    if (-not $Fly.Held) {
        $Fly.Held = New-WtPollTimer { param($s, $e) if ([Windows.Input.Mouse]::LeftButton -ne 'Pressed') { $s.Stop() } }
        $Fly.Held.Interval = [TimeSpan]::FromMilliseconds(50)
    }
    $Fly.Held.Start()
}
function Open-WtFly($Fly, $Anchor, [switch]$Right) {
    $same = [object]::ReferenceEquals($Fly.Anchor, $Anchor)
    $held = [bool]$Fly.Held.IsEnabled
    if ($held) { $Fly.Held.Stop() }
    if ($Fly.IsOpen) { Close-WtFly $Fly; if ($same) { return $false } }
    elseif ($same -and ($held -or [Environment]::TickCount64 - $Fly.ClosedAt -lt 200)) { $Fly.ClosedAt = 0L; return $false }
    $Fly.Anchor = $Anchor; $Fly.Right = [bool]$Right
    $popup = $Fly.Popup; $popup.PlacementTarget = $Anchor
    $Fly.IsOpen = $true
    Show-WtPopup $popup
    $focus = {
        if (-not $Fly.IsOpen) { return }
        if ($Fly.First) { [void]$Fly.First.Focus(); if ($Fly.First -is [Windows.Controls.TextBox]) { $Fly.First.SelectAll() } }
        else { [void]$Fly.Panel.MoveFocus([Windows.Input.TraversalRequest]::new('First')) }
    }.GetNewClosure()
    [void]$popup.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action]$focus)
    $true
}
function Close-WtFly($Fly, [switch]$Focus) {
    if (-not $Fly -or -not $Fly.IsOpen) { return }
    $Fly.IsOpen = $false; $Fly.ClosedAt = 0L
    $Fly.Popup.IsOpen = $false
    if ($Fly.OnClose) { & $Fly.OnClose $Fly }
    if ($Focus -and $Fly.Anchor) { [void]$Fly.Anchor.Focus() }
}
function New-WtFlyItem([string]$Text, [string]$Note, [switch]$On) {
    $item = [Windows.Controls.Button]::new(); Set-WtStyle $item $(if ($On) { 'Fly.Item.On' } else { 'Fly.Item' })
    [Windows.Automation.AutomationProperties]::SetName($item, $Text)
    $dock = [Windows.Controls.DockPanel]::new()
    if ($Note) {
        $sub = New-WtText $Note 'T.CaptionMuted'; $sub.VerticalAlignment = 'Center'; $sub.Margin = '8,0,0,0'
        [Windows.Controls.DockPanel]::SetDock($sub, 'Right'); [void]$dock.Children.Add($sub)
    }
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.TextTrimming = 'CharacterEllipsis'; $label.VerticalAlignment = 'Center'
    [void]$dock.Children.Add($label)
    $item.Content = $dock
    $item
}
function New-WtFlyCheck([string]$Text, [bool]$Checked) {
    $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Fly.Check'
    $label = [Windows.Controls.TextBlock]::new(); $label.Text = $Text; $label.TextTrimming = 'CharacterEllipsis'
    $check.Content = $label; $check.IsChecked = $Checked
    [Windows.Automation.AutomationProperties]::SetName($check, $Text)
    $check
}

function New-WtSectionHead([string]$Title, [string]$Note) {
    $root = [Windows.Controls.DockPanel]::new(); Set-WtStyle $root 'Section.Head'
    $actions = New-WtStack Horizontal 4; $actions.Margin = '8,0,-5,0'; $actions.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($actions, 'Right'); [void]$root.Children.Add($actions)
    $left = New-WtStack Horizontal 8; $left.VerticalAlignment = 'Center'
    $name = New-WtText $Title 'T.Strong'; $name.TextWrapping = 'NoWrap'
    $sub = New-WtText $Note 'T.CaptionMuted'; $sub.VerticalAlignment = 'Center'; [Windows.Documents.Typography]::SetNumeralAlignment($sub, 'Tabular')
    [void](Add-WtChild $left $name); [void](Add-WtChild $left $sub); [void]$root.Children.Add($left)
    @{ Root = $root; Title = $name; Note = $sub; Actions = $actions }
}
function Add-WtSectionAction($Head, [string]$Text, [scriptblock]$OnClick, $Value, [string]$ToolTip, [switch]$Muted) {
    $link = New-WtButton $Text -ToolTip $ToolTip; Set-WtStyle $link $(if ($Muted) { 'Checklist.ActionLinkMuted' } else { 'Checklist.ActionLink' })
    $link.Tag = @{ OnClick = $OnClick; Value = $Value }
    $link.Add_Click({ param($s, $e) & $s.Tag.OnClick $s.Tag.Value })
    [Windows.Automation.AutomationProperties]::SetName($link, $Text)
    Add-WtChild $Head.Actions $link
}

function New-WtRowTemplate([object[]]$Columns, [string]$MutedBy, [switch]$FromItem) {
    $styles = @{ main = 'Table.Cell'; sub = 'Table.CellSub'; number = 'Ticket.Number'; names = 'Table.Names'; note = 'Table.Note'; copy = 'Table.Copy'; act = 'Table.Act' }
    $widths = [Text.StringBuilder]::new(); $cells = [Text.StringBuilder]::new(); $i = 0
    foreach ($c in $Columns) {
        $width = if ($c.Width) { "{DynamicResource $($c.Width)}" } else { '*' }
        [void]$widths.Append("<ColumnDefinition Width=`"$width`"/>")
        if ($c.Tint) {
            [void]$cells.Append("<Border Grid.Column=`"$i`" Style=`"{DynamicResource Tint.Cell}`" Background=`"{Binding $($c.Tint)}`" ToolTip=`"{Binding $($c.Tip)}`"><TextBlock Style=`"{DynamicResource Tint.Text}`" Text=`"{Binding $($c.Field)}`"/></Border>")
        } elseif ($c.Kind -in 'copy', 'act') {
            [void]$cells.Append("<Button Grid.Column=`"$i`" Style=`"{DynamicResource $($styles[$c.Kind])}`" Tag=`"$($c.Field)`" Content=`"{Binding $($c.Field)}`"/>")
        } else {
            $name = if ($c.Kind -eq 'main') { ' x:Name="Main"' } else { '' }
            $tip = if ($c.Tip) { $c.Tip } else { $c.Field }
            [void]$cells.Append("<TextBlock$name Grid.Column=`"$i`" Style=`"{DynamicResource $($styles[$c.Kind])}`" Text=`"{Binding $($c.Field)}`" ToolTip=`"{Binding $tip}`"/>")
        }
        $i++
    }
    $muted = if ($MutedBy) { "<DataTemplate.Triggers><DataTrigger Binding=`"{Binding Tag.$MutedBy, RelativeSource={RelativeSource AncestorType=ListBoxItem}}`" Value=`"True`"><Setter TargetName=`"Main`" Property=`"Foreground`" Value=`"{DynamicResource B.Text.Tertiary}`"/></DataTrigger></DataTemplate.Triggers>" }
    $from = if ($FromItem) { 'Content' } else { 'Tag' }
    ConvertFrom-WtXaml "<DataTemplate {NS}><Grid DataContext=`"{Binding $from, RelativeSource={RelativeSource AncestorType=ListBoxItem}}`"><Grid.ColumnDefinitions>$widths</Grid.ColumnDefinitions>$cells</Grid>$muted</DataTemplate>"
}

# ---- 고치는 줄 (디자인 7절 「고치는 줄」)
<#
줄 목록을 그 자리에서 고치고 옮기고 뺀다. $Lines의 줄은 @{ Text; Note; At; … }이고 바꾼 값은 바로 그 목록에 들어간다.
  -Notes      글 아래에 여러 줄 참고 칸을 같이 둔다
  Check       { param($Text, $Line) } → 받을 수 없으면 이유 글 (선택)
  OnError     { param($Reason) } 이유를 보일 자리. 빈 글이면 지운다 (선택)
  OnEdge      { param($Line, $Step) } 맨 끝에서 한 번 더 옮길 때 (선택)
  OnChange    { } 줄이 바뀔 때마다 (선택)
고친 줄에는 Own = $true를 남긴다(템플릿을 바꿔도 직접 쓴 줄은 남기려고). 저장 앞에서 Complete-WtLineEditor를 부르면 치던 줄도 들어간다
#>
function New-WtLineEditor([Collections.Generic.List[object]]$Lines, [string]$AddHint = '줄 추가', [string]$RemoveTip = '줄 빼기', [switch]$Notes, [int]$MaxLength = 200) {
    $root = New-WtStack; $rows = New-WtStack; [void]$root.Children.Add($rows)
    $ed = @{ Root = $root; Rows = $rows; Lines = $Lines; RemoveTip = $RemoveTip; Notes = [bool]$Notes; MaxLength = $MaxLength; Editing = $null; Box = $null; NoteBox = $null; Add = $null
        Check = $null; OnError = $null; OnEdge = $null; OnChange = $null }
    $add = [Windows.Controls.Border]::new(); Set-WtStyle $add 'Line.Row'; $add.Background = [Windows.Media.Brushes]::Transparent
    $dock = [Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add((New-WtLineMark 0xE710))
    $slot = [Windows.Controls.Grid]::new(); $slot.Margin = '10,0,0,0'
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input.Bare'; $box.Margin = '-2,0,0,0'; $box.MaxLength = $MaxLength
    [Windows.Automation.AutomationProperties]::SetName($box, $AddHint)
    $hint = New-WtText $AddHint 'Line.AddHint'
    [void]$slot.Children.Add($box); [void]$slot.Children.Add($hint); [void]$dock.Children.Add($slot); $add.Child = $dock; [void]$root.Children.Add($add)
    $box.Tag = @{ Editor = $ed; Hint = $hint }
    $box.Add_TextChanged({ param($s, $e) $s.Tag.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    $box.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne 'Return') { return }
            $e.Handled = $true
            $ed = $s.Tag.Editor; $line = Add-WtLineText $ed
            if ($line -and $ed.Notes -and (Get-WtKeyModifiers) -eq 'Shift') { Open-WtLine $ed $line -Note }
        })
    $ed.Add = $box
    Update-WtLineEditor $ed
    $ed
}
function New-WtLineMark([int]$Glyph) {
    $cell = [Windows.Controls.Grid]::new(); $cell.Width = 16; $cell.Height = 32; $cell.VerticalAlignment = 'Top'
    if ($Glyph) { $mark = New-WtIcon $Glyph; Set-WtStyle $mark 'Line.Glyph' } else { $mark = [Windows.Shapes.Ellipse]::new(); Set-WtStyle $mark 'Line.Dot' }
    [void]$cell.Children.Add($mark); [Windows.Controls.DockPanel]::SetDock($cell, 'Left')
    $cell
}
function New-WtLineRow($Editor, $Line) {
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Line.Row'
    $state = @{ Editor = $Editor; Line = $Line; Text = $null; Remove = $null }; $row.Tag = $state
    $dock = [Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add((New-WtLineMark $(if ($Line.At) { 0xE73E } else { 0 })))
    $remove = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip $Editor.RemoveTip; $remove.Content.FontSize = 10; Set-WtStyle $remove 'Row.Remove'
    $remove.VerticalAlignment = 'Top'; $remove.Margin = '4,2,0,2'; $remove.Tag = $state
    [Windows.Automation.AutomationProperties]::SetName($remove, "$($Line.Text) 빼기")
    $remove.Add_Click({ param($s, $e) Remove-WtLine $s.Tag.Editor $s.Tag.Line })
    [Windows.Controls.DockPanel]::SetDock($remove, 'Right'); [void]$dock.Children.Add($remove); $state.Remove = $remove
    if ([object]::ReferenceEquals($Editor.Editing, $Line)) {
        $row.Background = [Windows.Media.Brushes]::Transparent
        $frame = [Windows.Controls.Border]::new(); Set-WtStyle $frame 'Line.Box'; $fields = New-WtStack; $frame.Child = $fields
        $frame.Margin = '0,2,0,2'
        $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input.Bare'; $box.Text = [string]$Line.Text; $box.MaxLength = $Editor.MaxLength
        [Windows.Automation.AutomationProperties]::SetName($box, '줄 글'); [void]$fields.Children.Add($box); $Editor.Box = $box; $Editor.NoteBox = $null
        if ($Editor.Notes) {
            $slot = [Windows.Controls.Grid]::new(); $slot.Margin = '0,2,0,2'
            $note = [Windows.Controls.TextBox]::new(); Set-WtStyle $note 'Line.Note'; $note.Text = [string]$Line.Note; $note.MaxLength = 4000
            [Windows.Automation.AutomationProperties]::SetName($note, '참고 (마크다운)')
            $hint = New-WtText '참고 (마크다운)' 'Line.NoteHint'; $hint.Visibility = if ($note.Text) { 'Collapsed' } else { 'Visible' }; $note.Tag = $hint
            $note.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
            [void]$slot.Children.Add($note); [void]$slot.Children.Add($hint); [void]$fields.Children.Add($slot); $Editor.NoteBox = $note
        }
        [void]$dock.Children.Add($frame)
        $row.Add_IsKeyboardFocusWithinChanged({
                param($s, $e)
                if ($e.NewValue) { return }
                [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action[object]]{
                        param($r)
                        $st = $r.Tag
                        if ([object]::ReferenceEquals($st.Editor.Editing, $st.Line) -and -not $r.IsKeyboardFocusWithin -and $r.IsVisible) { [void](Close-WtLine $st.Editor) }
                    }, $s)
            })
        $row.Add_PreviewKeyDown({ param($s, $e) Invoke-WtLineKey $s.Tag $e })
    } else {
        $text = [Windows.Controls.Button]::new(); Set-WtStyle $text 'Line.Text'; $text.Margin = '10,0,0,0'; $text.Tag = $state
        [Windows.Automation.AutomationProperties]::SetName($text, [string]$Line.Text)
        $body = New-WtStack; $label = New-WtText ([string]$Line.Text); [void]$body.Children.Add($label)
        $first = if ($Editor.Notes) { @(([string]$Line.Note -split '\r?\n') | Where-Object { $_.Trim() })[0] }
        if ($first) { [void]$body.Children.Add((New-WtText $first.Trim() 'Line.Preview')) }
        $text.Content = $body
        $text.Add_Click({ param($s, $e) Open-WtLine $s.Tag.Editor $s.Tag.Line })
        $text.Add_PreviewKeyDown({ param($s, $e) Invoke-WtLineKey $s.Tag $e })
        [void]$dock.Children.Add($text); $state.Text = $text
    }
    $row.Child = $dock
    $row
}
function Invoke-WtLineKey($State, $KeyEvent) {
    $ed = $State.Editor; $line = $State.Line
    $key = if ($KeyEvent.Key -eq 'System') { $KeyEvent.SystemKey } else { $KeyEvent.Key }
    $mods = Get-WtKeyModifiers; $editing = [object]::ReferenceEquals($ed.Editing, $line)
    if ($mods -eq 'Alt' -and $key -in 'Up', 'Down') { $KeyEvent.Handled = $true; Move-WtLine $ed $line $(if ($key -eq 'Up') { -1 } else { 1 }); return }
    if (-not $editing) { return }
    if ($key -eq 'Escape') { $KeyEvent.Handled = $true; [void](Close-WtLine $ed -Discard -Focus) }
    elseif ($key -eq 'Return' -and [object]::ReferenceEquals($KeyEvent.OriginalSource, $ed.Box)) {
        $KeyEvent.Handled = $true
        if ($mods -eq 'Shift' -and $ed.NoteBox) { [void]$ed.NoteBox.Focus(); $ed.NoteBox.Select($ed.NoteBox.Text.Length, 0) } else { [void](Close-WtLine $ed -Focus) }
    }
}
function Update-WtLineEditor($Editor) {
    $Editor.Rows.Children.Clear()
    foreach ($line in $Editor.Lines) { [void]$Editor.Rows.Children.Add((New-WtLineRow $Editor $line)) }
}
function Reset-WtLineRow($Editor, $Line) {
    $at = $Editor.Lines.IndexOf($Line)
    if ($at -lt 0 -or $at -ge $Editor.Rows.Children.Count) { return }
    $row = New-WtLineRow $Editor $Line
    $Editor.Rows.Children.RemoveAt($at); $Editor.Rows.Children.Insert($at, $row)
    $row
}
function Open-WtLine($Editor, $Line, [switch]$Note) {
    if ($Editor.Editing -and -not (Close-WtLine $Editor)) { return }
    if ($Editor.Lines.IndexOf($Line) -lt 0) { return }
    $Editor.Editing = $Line
    $row = Reset-WtLineRow $Editor $Line
    $row.UpdateLayout(); $row.BringIntoView()
    if ($Note -and $Editor.NoteBox) { [void]$Editor.NoteBox.Focus(); $Editor.NoteBox.Select($Editor.NoteBox.Text.Length, 0) }
    else { [void]$Editor.Box.Focus(); $Editor.Box.SelectAll() }
}
function Close-WtLine($Editor, [switch]$Discard, [switch]$Focus) {
    $line = $Editor.Editing
    if (-not $line) { return $true }
    $text = $Editor.Box.Text.Trim(); $note = if ($Editor.NoteBox) { $Editor.NoteBox.Text.TrimEnd() } else { [string]$line.Note }
    if (-not $Discard) {
        if (-not $text -and ($note -and $Editor.NoteBox)) { $text = [string]$line.Text }
        if ($text -and -not (Test-WtLineText $Editor $text $line)) { [void]$Editor.Box.Focus(); return $false }
    }
    $Editor.Editing = $null
    if (-not $Discard -and -not $text) { Remove-WtLine $Editor $line; if ($Focus) { [void]$Editor.Add.Focus() }; return $true }
    if (-not $Discard -and ($text -cne [string]$line.Text -or $note -cne [string]$line.Note)) {
        $line.Text = $text; $line.Note = $note; $line.Own = $true
        if ($Editor.OnChange) { & $Editor.OnChange }
    }
    $row = Reset-WtLineRow $Editor $line
    if ($Focus -and $row) { $row.UpdateLayout(); [void]$row.Tag.Text.Focus() }
    $true
}
function Test-WtLineText($Editor, [string]$Text, $Line) {
    $reason = if ($Editor.Check) { [string](& $Editor.Check $Text $Line) } else { '' }
    if ($Editor.OnError) { & $Editor.OnError $reason }
    -not $reason
}
function Remove-WtLine($Editor, $Line) {
    if ([object]::ReferenceEquals($Editor.Editing, $Line)) { $Editor.Editing = $null }
    $at = $Editor.Lines.IndexOf($Line)
    if ($at -lt 0) { return }
    $Editor.Lines.RemoveAt($at); $Editor.Rows.Children.RemoveAt($at)
    if ($Editor.OnError) { & $Editor.OnError '' }
    if ($Editor.OnChange) { & $Editor.OnChange }
}
function Move-WtLine($Editor, $Line, [int]$Step) {
    if ($Editor.Editing -and -not (Close-WtLine $Editor)) { return }
    $at = $Editor.Lines.IndexOf($Line); $to = $at + $Step
    if ($at -lt 0) { return }
    if ($to -lt 0 -or $to -ge $Editor.Lines.Count) { if ($Editor.OnEdge) { & $Editor.OnEdge $Line $Step }; return }
    $Editor.Lines.RemoveAt($at); $Editor.Lines.Insert($to, $Line)
    $row = $Editor.Rows.Children[$at]; $Editor.Rows.Children.RemoveAt($at); $Editor.Rows.Children.Insert($to, $row)
    $row.UpdateLayout(); $row.BringIntoView(); if ($row.Tag.Text) { [void]$row.Tag.Text.Focus() }
    if ($Editor.OnChange) { & $Editor.OnChange }
}
function Add-WtLineText($Editor) {
    $text = $Editor.Add.Text.Trim()
    if (-not $text -or -not (Test-WtLineText $Editor $text $null)) { return }
    $line = @{ Text = $text; Note = ''; At = $null; Own = $true }
    if ($Editor.NewLine) { & $Editor.NewLine $line }
    $Editor.Lines.Add($line); [void]$Editor.Rows.Children.Add((New-WtLineRow $Editor $line)); $Editor.Add.Clear()
    $Editor.Add.BringIntoView()
    if ($Editor.OnChange) { & $Editor.OnChange }
    $line
}
function Complete-WtLineEditor($Editor) {
    if (-not (Close-WtLine $Editor)) { return $false }
    if ($Editor.Add.Text.Trim()) { return $null -ne (Add-WtLineText $Editor) }
    $true
}
Export-ModuleMember -Function Show-WtPopup, New-WtFly, Open-WtFly, Close-WtFly, New-WtFlyItem, New-WtFlyCheck, New-WtSectionHead, Add-WtSectionAction, New-WtRowTemplate,
    New-WtLineEditor, Update-WtLineEditor, Open-WtLine, Close-WtLine, Remove-WtLine, Move-WtLine, Add-WtLineText, Complete-WtLineEditor, New-WtCardModal

# ---- 인쇄 미리보기 · 설정 모달 창
function Get-WtPrintBodyXaml {
@'
    <Grid Grid.Row="1" Margin="8,0,8,0">
      <Grid.ColumnDefinitions><ColumnDefinition Width="*" MinWidth="360"/><ColumnDefinition Width="8"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
      <Border Grid.Column="0" Style="{DynamicResource Print.PreviewCard}">
        <Grid>
          <Grid.RowDefinitions><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
          <Border x:Name="PreviewCanvas" Style="{DynamicResource Print.Canvas}">
            <ScrollViewer x:Name="PreviewScroll" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Auto" Background="Transparent" Padding="16">
              <Border x:Name="PaperHost" Style="{DynamicResource Print.PaperFrame}"/>
            </ScrollViewer>
          </Border>
          <DockPanel Grid.Row="1" Style="{DynamicResource Print.ToolBar}">
            <StackPanel DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center">
              <Button x:Name="PrevPage" Style="{DynamicResource Print.ToolBtn}" ToolTip="이전 쪽" AutomationProperties.Name="이전 쪽">
                <TextBlock Text="&#xE76B;" Style="{DynamicResource T.Icon}" FontSize="12"/>
              </Button>
              <TextBlock x:Name="PageInfo" Style="{DynamicResource Print.PageInfo}" Text="1 / 1 쪽"/>
              <Button x:Name="NextPage" Style="{DynamicResource Print.ToolBtn}" ToolTip="다음 쪽" AutomationProperties.Name="다음 쪽">
                <TextBlock Text="&#xE76C;" Style="{DynamicResource T.Icon}" FontSize="12"/>
              </Button>
            </StackPanel>
            <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" HorizontalAlignment="Right">
              <Button x:Name="ZoomOut" Style="{DynamicResource Print.ToolBtn}" Content="−" ToolTip="축소" AutomationProperties.Name="축소"/>
              <TextBlock x:Name="ZoomText" Style="{DynamicResource Print.ZoomText}" Text="100%"/>
              <Button x:Name="ZoomIn" Style="{DynamicResource Print.ToolBtn}" Content="+" ToolTip="확대" AutomationProperties.Name="확대"/>
              <Button x:Name="ZoomFit" Style="{DynamicResource Print.FitBtn}" Content="쪽 맞춤" ToolTip="미리보기 영역에 맞춤" AutomationProperties.Name="쪽 맞춤"/>
            </StackPanel>
          </DockPanel>
        </Grid>
      </Border>
      <Border Grid.Column="2" Style="{DynamicResource Print.SettingsCard}">
        <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled">
          <StackPanel x:Name="SettingsBody" Style="{DynamicResource Print.SettingsBody}"/>
        </ScrollViewer>
      </Border>
    </Grid>
'@
}

function New-WtPrintModal([string]$Title, [double]$Width = 920, [double]$Height = 760, $Owner = $null) {
    [void](Get-WtStyleDictionary Editor)
    New-WtCardModal $Title $Width $Height $Owner -Print
}
Export-ModuleMember -Function New-WtPrintModal
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Ui.psm1 끝 ----

# ---- core\Notice.psm1 ----
New-Module -Name 'WorkTool.Notice' -ScriptBlock {
# 알림 창 · 알림 소리 · 알람 잠시 끄기 (디자인 3판 7절 「알람 창」 · 8절 「설정·도움말」의 알림 묶음, 일정 설계 16장).
# 탭이 부르는 공용 부품이다. 코어는 탭 이름을 모르고, 부른 탭이 준 글 · 열 화면 · 메뉴 항목만 쓴다.
# 알림 창은 앱 창에 붙이지 않는다(Owner 없음). 그래서 앱 창이 트레이로 숨거나 최소화돼도 뜨고, 맨 위에 있되 포커스는 가져가지 않는다.
# 이벤트 처리기는 $script: 변수와 보낸 요소의 Tag만 쓴다(Shell.psm1 머리말).
# 검사가 바꿔 끼우는 곳은 OS에 닿는 곳뿐이다: 창 보이기 · 작업 영역 · 소리 재생기 · Windows 기본 소리 · 앱 창 열기. 15초 타이머는 검사에서 끈다.

$ErrorActionPreference = 'Stop'

$script:notices = [Collections.Generic.List[object]]::new()   # 떠 있는 알림(아래에서 위 순서)
$script:snoozed = [Collections.Generic.List[object]]::new()   # 다시 알림 @{ Due; Spec }
$script:noticeTimer = $null
$script:player = $null
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:noticeWidth = 360
$script:noticeEdge = 16   # 작업 영역 오른쪽 · 아래와 띄움
$script:noticeGap = 8     # 쌓을 때 창 사이

$script:showWindow = { param($Window) $Window.Show() }
$script:workArea = { [Windows.SystemParameters]::WorkArea }
$script:newPlayer = { [Windows.Media.MediaPlayer]::new() }
$script:systemSound = { [Media.SystemSounds]::Exclamation.Play() }
$script:openPage = { param($Id, $OpenArgs) if (Get-WtWindow) { Show-WtMainWindow }; Open-WtPage -Id $Id -Args $OpenArgs }
$script:useTimer = $true

# ---- 알람 잠시 끄기

function Get-WtNoticePause([datetime]$Now = (Get-Date)) {
    $value = [string](Get-WtSetting 'notice.pausedUntil')
    $off = [pscustomobject]@{ Paused = $false; Until = $null; Manual = $false; Text = '' }
    if (-not $value) { return $off }
    if ($value -ceq 'manual') { return [pscustomobject]@{ Paused = $true; Until = $null; Manual = $true; Text = '알람 꺼짐' } }
    $stamp = ConvertFrom-WtStamp $value
    if (-not $stamp -or $stamp.DateTime -le $Now) { return $off }
    $until = $stamp.DateTime
    $text = if ($until -eq $Now.Date.AddDays(1)) { '알람 꺼짐 · 오늘' }
        elseif ($until.Date -eq $Now.Date) { '알람 꺼짐 ~ ' + $until.ToString('HH:mm', $script:inv) }
        else { '알람 꺼짐 ~ ' + (Format-WtDate $until -Kind text -Time) }
    [pscustomobject]@{ Paused = $true; Until = $until; Manual = $false; Text = $text }
}

function Set-WtNoticePause([ValidateSet('hour', 'today', 'manual', 'off')][string]$Mode, [datetime]$Now = (Get-Date)) {
    $value = switch ($Mode) {
        'hour' { Get-WtStamp $Now.AddHours(1) }
        'today' { Get-WtStamp $Now.Date.AddDays(1) }
        'manual' { 'manual' }
        default { '' }
    }
    Set-WtSetting 'notice.pausedUntil' $value
    if ($Mode -ne 'off') { Close-WtNotices 'pause' }
    Get-WtNoticePause $Now
}

# ---- 알림 소리

function Get-WtNoticeSoundFolder { Join-Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::Windows)) 'Media' }

function Get-WtNoticeSounds {
    $folder = Get-WtNoticeSoundFolder
    if (-not [IO.Directory]::Exists($folder)) { return @() }
    @([IO.Directory]::GetFiles($folder, '*.wav') | ForEach-Object { [IO.Path]::GetFileName($_) } | Sort-Object -Culture 'ko-KR')
}

function Get-WtNoticeSoundName {
    $name = [string](Get-WtSetting 'notice.soundFile')
    if ($name) { return $name }
    $list = @(Get-WtNoticeSounds)
    foreach ($candidate in 'Windows Notify Calendar.wav', 'Alarm01.wav') { if ($list -contains $candidate) { return $candidate } }
    if ($list.Count) { $list[0] } else { '' }
}

<#
알림 소리를 낸다. -File(파일 이름) · -Volume(0~100)을 주지 않으면 설정을 쓴다. -Force는 설정의 「들어 보기」(소리 끔 · 잠시 끄기와 상관없음).
MediaPlayer는 볼륨을 정할 수 있다. 파일이 없거나 재생하지 못하면 Windows 기본 경고음(볼륨 못 바꿈)으로 대신한다.
돌려주는 값: 'file'(파일 재생) · 'system'(기본 경고음) · 'off'(내지 않음)
#>
function Invoke-WtNoticeSound([string]$File, $Volume, [switch]$Force, [datetime]$Now = (Get-Date)) {
    if (-not $Force -and (-not [bool](Get-WtSetting 'notice.sound') -or (Get-WtNoticePause $Now).Paused)) { return 'off' }
    if (-not $File) { $File = Get-WtNoticeSoundName }
    $level = if ($null -ne $Volume) { [double]$Volume } else { [double](Get-WtSetting 'notice.volume') }
    $level = [Math]::Max(0, [Math]::Min(100, $level))
    $path = if ($File -and $File.IndexOfAny([IO.Path]::GetInvalidFileNameChars()) -lt 0) { Join-Path (Get-WtNoticeSoundFolder) $File } else { '' }
    if (-not $path -or -not [IO.File]::Exists($path)) { & $script:systemSound; return 'system' }
    try {
        if (-not $script:player) {
            $script:player = & $script:newPlayer
            if ($script:player.GetType().FullName -ceq 'System.Windows.Media.MediaPlayer') { $script:player.add_MediaFailed({ & $script:systemSound }) }
        }
        $script:player.Stop()
        $script:player.Open([uri]::new($path))
        $script:player.Volume = $level / 100
        $script:player.Play()
        'file'
    } catch { & $script:systemSound; 'system' }
}

# ---- 알림 창
function Get-WtNoticeXaml {
@'
<Border {NS} x:Name="Frame" Style="{DynamicResource Notice.Frame}" Width="360">
  <StackPanel>
    <Border Style="{DynamicResource Notice.Band}"/>
    <DockPanel Style="{DynamicResource Notice.Head}">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
        <Button x:Name="More" Style="{DynamicResource Btn.Icon}" ToolTip="더 보기" AutomationProperties.Name="더 보기"><TextBlock Text="&#xE712;" Style="{DynamicResource T.Icon}"/></Button>
        <Button x:Name="Close" Style="{DynamicResource Notice.HeadButton}" ToolTip="닫기 (Esc)" AutomationProperties.Name="닫기"><TextBlock Text="&#xE711;" Style="{DynamicResource T.Icon}"/></Button>
      </StackPanel>
      <StackPanel Orientation="Horizontal" VerticalAlignment="Center">
        <TextBlock Text="&#xEA8F;" Style="{DynamicResource Notice.HeadIcon}"/>
        <TextBlock Text="알람" Style="{DynamicResource Notice.HeadText}"/>
      </StackPanel>
    </DockPanel>
    <Button x:Name="Body" Style="{DynamicResource Notice.Body}">
      <StackPanel>
        <TextBlock x:Name="TitleText" Style="{DynamicResource Notice.Title}"/>
        <TextBlock x:Name="DetailText" Style="{DynamicResource Notice.Detail}"/>
      </StackPanel>
    </Button>
    <StackPanel Style="{DynamicResource Notice.Buttons}">
      <Button x:Name="Confirm" Style="{DynamicResource Btn.Primary}" Content="확인" IsDefault="True" AutomationProperties.Name="확인"/>
      <Button x:Name="Snooze" Style="{DynamicResource Notice.Button}"/>
      <Button x:Name="Undo" Style="{DynamicResource Notice.Button}" Content="실행 취소" Visibility="Collapsed" AutomationProperties.Name="실행 취소"/>
    </StackPanel>
  </StackPanel>
</Border>
'@
}

function Get-WtNoticeWindowXaml {
@'
<Window {NS} Title="WorkTool 알람" WindowStyle="None" ResizeMode="NoResize" ShowInTaskbar="False" Topmost="True" ShowActivated="False"
    SizeToContent="WidthAndHeight" WindowStartupLocation="Manual" UseLayoutRounding="True" SnapsToDevicePixels="True" TextOptions.TextFormattingMode="Ideal"
    FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Body}" Foreground="{DynamicResource B.Text.Primary}" Background="{DynamicResource B.Bg.Raised}"/>
'@
}

function Get-WtNoticeSnoozeMinutes($Spec) {
    $minutes = 0
    if ($Spec -and $null -ne $Spec.Snooze) { $minutes = [int]$Spec.Snooze }
    if ($minutes -le 0) { $minutes = [int](Get-WtSetting 'notice.snooze') }
    if ($minutes -le 0) { $minutes = 5 }
    $minutes
}

<#
알림 창 하나의 내용(창 없이). 검사는 이것을 숨김 호스트에 붙여 배치 · 입력 경로를 본다. Spec(해시 테이블):
  Key      같은 키의 창이 떠 있으면 새로 띄우지 않고 글만 바꾼다
  Title    제목(한 줄, 넘치면 말줄임 · 툴팁에 전체)
  Detail   시각 줄 글. Refresh { param($Data, [datetime]$Now) } → 글 을 주면 띄울 때와 15초마다 다시 쓴다
  Data     Refresh · Menu 처리기가 쓰는 값
  Open     @{ Id = 탭 id; Args = @{} }: 본문을 누르면 앱 창을 앞으로 가져와 Open-WtPage. 없으면 닫기만 한다
  Snooze   다시 알림 간격(분). 없거나 0이면 설정 notice.snooze
  Sound    $true면 뜰 때 소리(설정 notice.sound를 부른 탭이 반영한 값)
  Menu     더 보기 메뉴 앞쪽 항목 @(@{ Header = '글'; Action = { param($Notice) } }). 뒤에 구분선 · 알람 잠시 끄기 ›를 붙인다
돌려주는 값(알림 기록): @{ Key; Spec; Frame; Parts; Window; Closed; Reason; Message; Undo; Place }
#>
function New-WtNoticeContent([hashtable]$Spec) {
    $xaml = Get-WtNoticeXaml
    $frame = ConvertFrom-WtXaml $xaml
    $parts = Get-WtNamedElements $frame $xaml
    $record = @{ Key = [string]$Spec.Key; Spec = $Spec; Frame = $frame; Parts = $parts; Window = $null
        Closed = $false; Reason = ''; Message = ''; Undo = $null; Place = $null }
    $parts.TitleText.Text = [string]$Spec.Title
    $parts.Body.ToolTip = [string]$Spec.Title
    [Windows.Automation.AutomationProperties]::SetName($parts.Body, [string]$Spec.Title)
    $parts.Snooze.Content = '{0}분 뒤' -f (Get-WtNoticeSnoozeMinutes $Spec)
    [Windows.Automation.AutomationProperties]::SetName($parts.Snooze, [string]$parts.Snooze.Content)
    foreach ($name in 'More', 'Close', 'Body', 'Confirm', 'Snooze', 'Undo') { $parts[$name].Tag = $record }
    $parts.More.Add_Click({ param($s, $e) [void](Open-WtNoticeMenu $s.Tag) })
    $parts.Close.Add_Click({ param($s, $e) Close-WtNotice $s.Tag 'confirm' })
    $parts.Confirm.Add_Click({ param($s, $e) Close-WtNotice $s.Tag 'confirm' })
    $parts.Snooze.Add_Click({ param($s, $e) Invoke-WtNoticeSnooze $s.Tag })
    $parts.Undo.Add_Click({ param($s, $e) Invoke-WtNoticeUndo $s.Tag })
    $parts.Body.Add_Click({ param($s, $e) Open-WtNoticeTarget $s.Tag })
    $frame.Tag = $record
    $frame.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -eq [Windows.Input.Key]::Escape) { $e.Handled = $true; Close-WtNotice $s.Tag 'confirm' }
        })
    $record
}

function Update-WtNoticeDetail($Notice, [datetime]$Now = (Get-Date)) {
    if (-not $Notice -or $Notice.Closed -or $Notice.Message) { return }
    $text = [string]$Notice.Spec.Detail
    if ($Notice.Spec.Refresh -is [scriptblock]) {
        try { $text = [string](& $Notice.Spec.Refresh $Notice.Spec.Data $Now) } catch { }
    }
    $Notice.Parts.DetailText.Text = $text
}

function New-WtNoticeWindow($Notice) {
    $w = ConvertFrom-WtXaml (Get-WtNoticeWindowXaml)
    $w.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
    $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Base))
    $w.Content = $Notice.Frame
    $w.Tag = $Notice
    $w.Add_Closed({ param($s, $e) if (-not $s.Tag.Closed) { Close-WtNotice $s.Tag 'closed' } })
    $Notice.Window = $w
    $w
}

function Get-WtNoticePlacement([Windows.Rect]$WorkArea, [double[]]$Heights, [double]$Width = 360) {
    $left = $WorkArea.Right - $script:noticeEdge - $Width
    $bottom = $WorkArea.Bottom - $script:noticeEdge
    $topLimit = $WorkArea.Top + $script:noticeEdge
    foreach ($h in @($Heights)) {
        $top = [Math]::Max($topLimit, $bottom - $h)
        [Windows.Point]::new($left, $top)
        $bottom = $top - $script:noticeGap
    }
}

function Get-WtNoticeHeight($Notice) {
    if ($Notice.Window -and $Notice.Window.ActualHeight -gt 0) { return [double]$Notice.Window.ActualHeight }
    $Notice.Frame.Measure([Windows.Size]::new($script:noticeWidth, [double]::PositiveInfinity))
    [Math]::Ceiling($Notice.Frame.DesiredSize.Height)
}

function Update-WtNoticeLayout {
    $open = @($script:notices | Where-Object { -not $_.Closed })
    if (-not $open.Count) { return }
    $heights = [double[]]@($open | ForEach-Object { Get-WtNoticeHeight $_ })
    $points = @(Get-WtNoticePlacement (& $script:workArea) $heights $script:noticeWidth)
    for ($i = 0; $i -lt $open.Count; $i++) {
        $open[$i].Place = $points[$i]
        if ($open[$i].Window) { $open[$i].Window.Left = $points[$i].X; $open[$i].Window.Top = $points[$i].Y }
    }
}

function Show-WtNotice([hashtable]$Spec, [datetime]$Now = (Get-Date)) {
    if ((Get-WtNoticePause $Now).Paused) { return $null }
    if ($Spec.Key) {
        foreach ($open in @($script:notices)) {
            if ($open.Closed -or $open.Key -cne [string]$Spec.Key) { continue }
            $open.Spec = $Spec; $open.Parts.TitleText.Text = [string]$Spec.Title; Update-WtNoticeDetail $open $Now
            return $open
        }
    }
    $record = New-WtNoticeContent $Spec
    Update-WtNoticeDetail $record $Now
    [void](New-WtNoticeWindow $record)
    $script:notices.Add($record)
    Update-WtNoticeLayout
    & $script:showWindow $record.Window
    Update-WtNoticeLayout
    if ($Spec.Sound) { [void](Invoke-WtNoticeSound -Now $Now) }
    Start-WtNoticeTimer
    $record
}

function Get-WtNotices { @($script:notices) }
function Get-WtNoticeSnoozes { @($script:snoozed) }

function Close-WtNotice($Notice, [string]$Reason = 'confirm') {
    if (-not $Notice -or $Notice.Closed) { return }
    $Notice.Closed = $true; $Notice.Reason = $Reason
    [void]$script:notices.Remove($Notice)
    if ($Notice.Window) { try { $Notice.Window.Close() } catch { } }
    Update-WtNoticeLayout
    if (-not $script:notices.Count -and -not $script:snoozed.Count) { Stop-WtNoticeTimer }
}

function Close-WtNotices([string]$Reason = 'confirm') { foreach ($n in @($script:notices)) { Close-WtNotice $n $Reason } }

function Clear-WtNotices { Close-WtNotices 'exit'; $script:snoozed.Clear(); Stop-WtNoticeTimer }

function Invoke-WtNoticeSnooze($Notice, [datetime]$Now = (Get-Date)) {
    if (-not $Notice -or $Notice.Closed) { return }
    $minutes = Get-WtNoticeSnoozeMinutes $Notice.Spec
    Close-WtNotice $Notice 'snooze'
    $script:snoozed.Add(@{ Due = $Now.AddMinutes($minutes); Spec = $Notice.Spec })
    Start-WtNoticeTimer
}

function Invoke-WtNoticeTick([datetime]$Now = (Get-Date)) {
    $paused = (Get-WtNoticePause $Now).Paused
    foreach ($waiting in @($script:snoozed)) {
        if ($waiting.Due -gt $Now) { continue }
        [void]$script:snoozed.Remove($waiting)
        if (-not $paused) { [void](Show-WtNotice $waiting.Spec $Now) }
    }
    foreach ($n in @($script:notices)) { Update-WtNoticeDetail $n $Now }
    if (-not $script:notices.Count -and -not $script:snoozed.Count) { Stop-WtNoticeTimer }
}

function Start-WtNoticeTimer {
    if (-not $script:useTimer) { return }
    if (-not $script:noticeTimer) {
        $script:noticeTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:noticeTimer.Interval = [TimeSpan]::FromSeconds(15)
        $script:noticeTimer.Add_Tick({ try { Invoke-WtNoticeTick } catch { } })
    }
    if (-not $script:noticeTimer.IsEnabled) { $script:noticeTimer.Start() }
}
function Stop-WtNoticeTimer { if ($script:noticeTimer) { $script:noticeTimer.Stop() } }

function New-WtNoticeMenu($Notice) {
    $menu = New-WtHomePinContextMenu
    foreach ($entry in @($Notice.Spec.Menu)) {
        if (-not $entry -or -not $entry.Header -or $entry.Action -isnot [scriptblock]) { continue }
        $item = [Windows.Controls.MenuItem]::new()
        $item.Header = [string]$entry.Header
        $item.Tag = @{ Notice = $Notice; Action = $entry.Action }
        $item.Add_Click({ param($s, $e) if (-not $s.Tag.Notice.Closed) { & $s.Tag.Action $s.Tag.Notice } })
        [void]$menu.Items.Add($item)
    }
    if ($menu.Items.Count) { [void]$menu.Items.Add([Windows.Controls.Separator]::new()) }
    $pause = [Windows.Controls.MenuItem]::new()
    $pause.Header = '알람 잠시 끄기'
    Set-WtStyle $pause 'Home.PinSubmenuItem'
    foreach ($mode in @(@('hour', '1시간'), @('today', '오늘 하루'))) {
        $sub = [Windows.Controls.MenuItem]::new()
        $sub.Header = $mode[1]; $sub.Tag = $mode[0]
        $sub.Add_Click({ param($s, $e) [void](Set-WtNoticePause ([string]$s.Tag)) })
        [void]$pause.Items.Add($sub)
    }
    [void]$menu.Items.Add($pause)
    $menu
}

function Open-WtNoticeMenu($Notice) {
    if (-not $Notice -or $Notice.Closed) { return }
    $menu = New-WtNoticeMenu $Notice
    $menu.PlacementTarget = $Notice.Parts.More
    $menu.Placement = 'Bottom'
    $Notice.Parts.More.ContextMenu = $menu
    $menu.IsOpen = $true
    $menu
}

function Set-WtNoticeMessage($Notice, [string]$Text, [scriptblock]$Undo) {
    if (-not $Notice -or $Notice.Closed) { return }
    $Notice.Message = $Text; $Notice.Undo = $Undo
    $Notice.Parts.DetailText.Text = $Text
    $Notice.Parts.Snooze.Visibility = 'Collapsed'
    $Notice.Parts.Undo.Visibility = if ($Undo) { 'Visible' } else { 'Collapsed' }
}

function Invoke-WtNoticeUndo($Notice) {
    if (-not $Notice -or $Notice.Closed -or $Notice.Undo -isnot [scriptblock]) { return }
    $handler = $Notice.Undo
    $text = ''
    try { $text = [string](& $handler $Notice) } catch { $text = $_.Exception.Message }
    Set-WtNoticeMessage $Notice $(if ($text) { $text } else { '알람을 다시 켰습니다.' }) $null
}

function Open-WtNoticeTarget($Notice) {
    if (-not $Notice -or $Notice.Closed) { return }
    $target = $Notice.Spec.Open
    Close-WtNotice $Notice 'open'
    if ($target -and $target.Id) {
        $pageArgs = if ($target.Args -is [hashtable]) { $target.Args } else { @{} }
        & $script:openPage ([string]$target.Id) $pageArgs
    }
}

Export-ModuleMember -Function Get-WtNoticePause, Set-WtNoticePause, Get-WtNoticeSoundFolder, Get-WtNoticeSounds, Get-WtNoticeSoundName, Invoke-WtNoticeSound,
    Get-WtNoticeSnoozeMinutes, New-WtNoticeContent, Update-WtNoticeDetail, Get-WtNoticePlacement, Update-WtNoticeLayout, Show-WtNotice, Get-WtNotices,
    Get-WtNoticeSnoozes, Close-WtNotice, Close-WtNotices, Clear-WtNotices, Invoke-WtNoticeSnooze, Invoke-WtNoticeTick, New-WtNoticeMenu, Open-WtNoticeMenu,
    Set-WtNoticeMessage, Invoke-WtNoticeUndo, Open-WtNoticeTarget
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Notice.psm1 끝 ----

# ---- core\Addons.psm1 ----
New-Module -Name 'WorkTool.Addons' -ScriptBlock {
# 애드온(탭) 목록. 탭 하나 = addons\<이름>\ 폴더 하나이고, 그 모듈이 불러와질 때 Register-WtAddon으로 자기를 등록한다.
# 셸 · 홈 · 도움말은 이 목록만 보고 메뉴 · 카드 · 설명을 만든다. 탭을 더하거나 빼도 코어 코드는 고치지 않는다.
# 탭의 검사는 같은 폴더의 Test-<이름>.ps1에 두면 tests\Test-Core.ps1이 찾아서 돌린다.
# 탭 안 모듈은 addons\<탭>\<모듈>\ 폴더에 둔다. 첫 줄의 # @wt-part로 목록을 만들고, 불러올 때 Register-WtPart로 등록한다.
# 모듈이 가진 자료의 값을 다른 탭이 이름으로 읽게 하려면 Register-WtValueSource로 등록하고, 그 파일 첫 줄에 같은 내용을 # @wt-value로 적는다.
# 읽는 탭은 Get-WtValueSource만 본다. 값을 쓸 때 해당 모듈이나 탭만 불러온다.

$ErrorActionPreference = 'Stop'

$script:addons = [Collections.Generic.List[hashtable]]::new()
$script:registrationVersion=0L
function Get-WtRegistrationVersion { $script:registrationVersion }
$script:parts = [Collections.Generic.List[hashtable]]::new()
$script:valueSources = [Collections.Generic.List[hashtable]]::new()

function Import-WtMarkdownCore {
    if ($script:markdownLoaded) { return }
    $bundle = Join-Path $PSScriptRoot 'WorkTool-Markdown.psm1'
    if ([IO.File]::Exists($bundle)) {
        Import-Module $bundle -Global -Force -DisableNameChecking
    } else {
        if ([IO.File]::Exists((Join-Path $PSScriptRoot 'WorkTool-Core.psm1'))) {
            throw '마크다운을 사용하려면 WorkTool-Markdown.psm1을 WorkTool-Core.psm1 옆에 두세요.'
        }
        foreach ($name in 'Highlight','Markdown','Mermaid') {
            Import-Module (Join-Path $PSScriptRoot "$name.psm1") -Global -Force -DisableNameChecking
        }
    }
    $script:markdownLoaded = $true
}

function Read-WtAddonUnit([object[]]$Files) {
    $unit = @{ Files = $Files; Values = @() }
    foreach ($file in $Files) {
        $reader = [IO.File]::OpenText($file.FullName)
        try {
            while (($line = $reader.ReadLine()) -clike '# @wt-*') {
                if ($line -cnotmatch '^# @wt-(addon|part|value) (.+)$') { continue }
                $kind = $Matches[1]
                $meta = ConvertFrom-Json -InputObject $Matches[2] -DateKind String
                if ($kind -ceq 'value') { $unit.Values += $meta }
                else { $unit[$kind] = $meta }
            }
        } finally { $reader.Dispose() }
    }
    $unit
}

function Import-WtAddonDirectory([string]$Directory,[scriptblock]$Progress={}) {
    if (![IO.Directory]::Exists($Directory)) { return }
    $units=@(Get-ChildItem -LiteralPath $Directory | Where-Object {
        if ($_.PSIsContainer) { ![IO.File]::Exists("$($_.FullName).psm1") } else { $_.Extension -eq '.psm1' }
    } | Sort-Object Name)
    $n=0
    foreach ($unit in $units) {
        $children = @()
        if ($unit.PSIsContainer) {
            $tab = Read-WtAddonUnit @(Get-ChildItem -LiteralPath $unit.FullName -File -Filter '*.psm1' | Sort-Object Name)
            if ($tab.Part) { continue } # 틀 파일 없이 배포 모듈만 남은 폴더
            $children = @(Get-ChildItem -LiteralPath $unit.FullName -Directory | Sort-Object Name)
        } else {
            $tab = Read-WtAddonUnit $unit
            $folder = Join-Path $Directory $unit.BaseName
            if ([IO.Directory]::Exists($folder)) { $children = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.psm1' | Sort-Object Name) }
        }
        $meta = $tab.Addon
        $parts = foreach ($child in $children) {
            $part = if ($child.PSIsContainer) {
                Read-WtAddonUnit @(Get-ChildItem -LiteralPath $child.FullName -File -Filter '*.psm1' -Recurse | Sort-Object FullName)
            } else { Read-WtAddonUnit $child }
            if ($part.Part) { $part }
            elseif ($unit.PSIsContainer) { $tab.Files += $part.Files; $tab.Values += $part.Values }
        }
        if (!$meta -or $meta.eager) {
            if ('markdown' -in $meta.needs) { Import-WtMarkdownCore }
            foreach ($file in ($tab.Files | Sort-Object FullName)) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        } else {
            Register-WtLazyAddon $meta $tab.Files $tab.Values
        }
        if ($meta) {
            $entry=$script:addons.Find([Predicate[hashtable]]{ param($a) $a.Id -ceq $meta.id })
            if (!$entry) { throw "등록되지 않은 애드온입니다. $($meta.id)" }
            $entry.ViewStyles=($meta.parts -and !$parts) ? @('All') : @($meta.styles)
            if ($parts -and $entry.Lazy) { $entry.Lazy.Parts = $false }
            foreach ($part in $parts) { Register-WtLazyPart $entry.Id $part.Part $part.Files $part.Values }
        }
        $n++; & $Progress (0.1 + 0.3 * $n / $units.Count)
    }
}

function New-WtAddonCallback([string]$Id,[string]$Field,[string]$Member) {
    {
        $addon=Import-WtAddon $Id
        $action=$addon[$Field]
        if ($Member) { $action=$action.$Member }
        if ($action) { & $action @args }
    }.GetNewClosure()
}

function New-WtValueCallback([string]$Parent,[string]$Id,[string]$Member,[string]$PartId) {
    $sources=$script:valueSources
    {
        if (!(Get-WtAddon -Id $Parent)) { return }
        if ($PartId) { [void](Import-WtPart $Parent $PartId) }
        else { [void](Import-WtAddon $Parent) }
        foreach ($source in $sources) {
            if ($source.Parent -ceq $Parent -and $source.Id -ceq $Id -and !$source.Lazy) { return & $source[$Member] @args }
        }
        throw "값 공급자를 등록하지 못했습니다. $Parent/$Id"
    }.GetNewClosure()
}

function Register-WtLazyAddon($Meta,$Files,$Values) {
    $id=[string]$Meta.id
    $params=@{ Id=$id; Title=$Meta.title; Icon=[int]$Meta.icon; Group=$Meta.group; Order=[int]$Meta.order
        NewView=(New-WtAddonCallback $id NewView) }
    foreach ($name in $Meta.hooks) {
        if ($name -notin 'CalendarItems','DateMenu','SettingRows','ImportLegacy','ShortcutExists','ShortcutTitle') { throw "알 수 없는 등록 항목입니다. $name" }
        $params[$name]=New-WtAddonCallback $id $name
    }
    if ($Meta.quickCapture) {
        $params.QuickCapture=@{Name=$Meta.captureName; Key=$Meta.captureKey; Open=(New-WtAddonCallback $id QuickCapture Open)}
    }
    if ($Meta.related) {
        $params.Related=@{Name=$Meta.related.name; Templates=@($Meta.related.templates)}
        foreach ($name in 'Find','Pick','New','Edit') { $params.Related[$name]=New-WtAddonCallback $id Related $name }
    }
    Register-WtAddon @params
    $script:addons[-1].Lazy=@{Files=$Files; Parts=[bool]$Meta.parts; Stores=$Meta.calendarStores; Needs=$Meta.needs}
    if ($Meta.calendarStores) { Register-WtCalendarStores -Id "addon:$id" -Names $Meta.calendarStores }
    Register-WtLazyValues $id $Values
}

function Register-WtLazyValues($Parent,$Values,[string]$PartId) {
    foreach ($value in $Values) {
        Register-WtValueSource -Parent $Parent -Id $value.id -Name $value.name -Item $value.item -Names $value.names -Lazy -PartId $PartId `
            -Find (New-WtValueCallback $Parent $value.id Find $PartId) -Values (New-WtValueCallback $Parent $value.id Values $PartId)
    }
}

function Import-WtAddon([string]$Id) {
    $proxy=Get-WtAddon -Id $Id -All
    $lazy=$proxy.Lazy
    if (!$lazy) { return $proxy }
    if ($lazy.Loading) { throw "애드온을 불러오는 중입니다. $Id" }
    $lazy.Loading=$true
    $before=$script:parts.ToArray()
    $beforeValues=$script:valueSources.ToArray()
    try {
        if ('markdown' -in $lazy.Needs) { Import-WtMarkdownCore }
        foreach ($file in $lazy.Files) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        $real=Get-WtAddon -Id $Id -All
        if (!$real -or $real.Lazy -or $real.Id -cne $Id) { throw "애드온을 등록하지 못했습니다. $Id" }
        $real.ViewStyles=$proxy.ViewStyles
        $proxy.Clear()
        foreach ($key in $real.Keys) { $proxy[$key]=$real[$key] }
        $script:addons[$script:addons.IndexOf($real)]=$proxy
        $proxy
    } catch {
        $script:parts.Clear(); $script:parts.AddRange($before)
        $script:valueSources.Clear(); $script:valueSources.AddRange($beforeValues)
        for ($i=$script:addons.Count-1; $i -ge 0; $i--) { if ($script:addons[$i].Id -ceq $Id) { $script:addons.RemoveAt($i) } }
        $script:addons.Add($proxy)
        Register-WtCalendarSource -Id "addon:$Id" -Page $Id -CalendarItems $proxy.CalendarItems
        if ($lazy.Stores) { Register-WtCalendarStores -Id "addon:$Id" -Names $lazy.Stores }
        throw
    } finally { $lazy.Loading=$false }
}
Export-ModuleMember -Function Import-WtAddonDirectory, Import-WtAddon, Import-WtMarkdownCore

function ConvertTo-WtShortcutRows([string]$Owner, [object[]]$Rows) {
    if ($Rows.Count -and $Rows[0] -is [string]) { $Rows = @(, $Rows) }
    foreach ($row in $Rows) {
        if (@($row).Count -notin 2, 3) { throw "${Owner}의 단축키는 @('키', '설명') 또는 @('키', '설명', '주제') 모양이어야 합니다." }
    }
    , @($Rows)
}
function ConvertTo-WtExitEntry([string]$Owner, $ConfirmExit) {
    if (-not $ConfirmExit) { return }
    foreach ($key in 'Pending', 'Confirm') {
        if ($ConfirmExit[$key] -isnot [scriptblock]) { throw "${Owner}의 ConfirmExit에는 $key(함수)가 필요합니다." }
    }
    [pscustomobject]@{ Pending = $ConfirmExit.Pending; Confirm = $ConfirmExit.Confirm }
}

<#
등록 항목
  Id           영문 소문자 ID (저장소 이름에도 씀)
  Title        메뉴에 보이는 이름
  Icon         Segoe 아이콘 글꼴 글자 코드 (예: 0xE70B)
  Order        메뉴 순서 (작을수록 위)
  Group        메뉴 묶음 이름. 순서대로 처음 만난 묶음부터 그린다 (선택)
  Badge        { } → 숫자(개수), 'dot'(점), $null(없음). 실패하면 배지만 숨긴다 (선택)
  BadgeToolTip 상태 글. 숫자는 {0} 자리에 넣는다. 0·없음이면 이름만 보인다 (선택)
  BadgeKind    count(기본: 툴팁만) · dot(주의 점) · active(1 이상이면 강조 점)
  StatusItems  { } → @{ Key; Text; ToolTip; Icon = Segoe 글자 코드(선택); Side = 'left'|'right'; Open = @{ Id; Args = @{} }; HideOnHome = $true(선택) } 목록.
               켜진 탭만 탭 순서·등록 순서로 그린다. 실패한 탭·잘못된 항목은 뺀다 (선택)
               HideOnHome이 $true인 항목은 IsHome 탭이 떠 있는 동안만 숨는다(홈 카드가 같은 내용을 이미 보일 때)
  IsHome       이 탭이 다른 탭의 홈 카드를 모아 보이는 홈임을 알린다 (선택). 셸은 탭 이름 대신 이 표시만 본다
  Required     $true면 설정에서 끌 수 없음 (홈)
  NewView      { param($OpenArgs) } → 화면 요소를 돌려준다. 처음 열 때 한 번 부른다. 바로 가기라면 대상 키로 첫 화면을 고를 수 있다.
  Refresh      { param($view) } → 화면을 열 때마다 부른다 (선택)
  OnOpen       { param($OpenArgs) } → Open-WtPage로 옮긴 뒤 인자를 받는다 (선택)
  ShortcutExists { param($Key) } → 바로 가기 대상이 남아 있으면 $true (선택)
  ShortcutTitle  { param($Key) } → 바로 가기 대상의 지금 이름. 비거나 실패하면 연 때 남긴 이름을 쓴다 (선택)
  PageKey      { param($Key, $Modifiers) } → 이 화면이 떠 있는데 키보드 포커스가 화면 밖(왼쪽 메뉴 · 제목 줄 · 창 자체)에 있을 때
               셸이 처리하지 않은 키를 넘긴다. 처리했으면 $true (선택). 화면 안 키는 화면이 직접 받는다.
               주지 않으면 셸이 같은 키를 화면 맨 위 요소(NewView가 돌려준 것)의 PreviewKeyDown으로 다시 올린다
  HomeCard     { } → 홈에 놓을 카드 요소(여러 개 가능)를 돌려준다 (선택)
  HomeSlot     main(기본) · side · head(제목 아래 줄). HomeOrder가 작을수록 먼저 놓는다
  HomeCards    @(@{ Slot = 'head'|'main'|'side'; Order = 숫자; Card = { } }, ...). 한 탭의 여러 자리 카드 (선택)
  CalendarHost 작은 달력 날짜를 열 탭 표시 (선택)
  ImportLegacy { param($folder) } → 예전 WorkTool data 폴더에서 이 탭 데이터를 가져와 저장한다. 가져온 개수를 돌려준다 (선택)
  OnExit       { } → 끝내기 직전(SavePending 확인 뒤) 타이머·조회 등 실행 자원을 정리한다 (선택)
  SavePending  { } → 이 화면을 떠날 때 · 끝낼 때 저장. 실패하면 $false를 돌려준다.
                     그러면 셸이 다시 시도 · 저장하지 않고 이동(끝내기) · 취소를 묻는다 (선택)
                     화면 일부(모듈)만 실패했으면 @{ Saved = $false; Title = '이름' }을 돌려준다. 물음에 그 이름도 보이고, 끝내기를 취소하면 그 탭을 보인다
  ConfirmExit  끝내면 사라질 내용(저장하지 않은 편집 폼 등)이 있을 때 끝내기 전에 사용자에게 묻는 자리 (선택)
               @{ Pending = { } → 물을 것이 있으면 $true. 묻지 않고 빨리 판단만 한다
                  Confirm = { } → 묻고, 끝내도 되면 $true · 취소(또는 저장 실패)면 $false. Pending이 $true일 때만 부른다 }
               셸은 끝낼 때(트레이 종료 · 닫기 = 끝내기 · Alt+F4) 맨 먼저, 저장 통로 마무리(SavePending) · 쓰지 못한 내용 확인보다 앞에
               탭 순서대로 부른다. Confirm 앞에 창을 띄우고 그 탭 화면을 보인다. 하나라도 $false면 끝내지 않고 뒤 단계도 묻지 않는다
  Help         도움말 「이 버전」에 넣을 설명 문단들 (선택)
  Shortcuts    도움말 「단축키」에 넣을 @('키', '설명') 또는 @('키', '설명', '주제') 목록. 키 처리는 탭 화면이 직접 한다 (선택)
               도움말은 탭마다 제목 아래에 모으고, 주제가 있으면 그 탭 안에서 주제(소제목)별로 나눈다(처음 나온 순서)
               하나만 줄 때는 앞에 쉼표를 붙인다: -Shortcuts (, @('F5', '새로 고침'))
  HelpCard     { } → 도움말에 따로 놓을 카드 요소를 돌려준다 (선택)
  WarmUp       켠 뒤 한가할 때 화면을 미리 만들어 둘지 (선택). 처음 누를 때도 빨리 뜨게 하려는 것이다
               'Full' → NewView · Refresh를 미리 부른다. 이 탭의 데이터 파일만 읽고 밖에 영향이 없을 때만 쓴다
               'View' → NewView만 미리 부른다. Refresh가 폴더 조회 · 다른 창 수집처럼 느리거나 밖에 닿을 때 쓴다
  Related      다른 탭(일정 등)이 이 탭의 항목을 연결할 수 있게 하는 등록 (선택). 설계 13.4
               @{ Name = '메모'; Templates = @(@{ Id; Name }, ...)
                  Find = { param([string[]]$Keys) } → 키마다 @{ Key; Title; Sub; Missing; Detail(고르기 창 아랫줄, 선택) }
                  Pick = { param([string[]]$Exclude) } → 고른 key 또는 $null
                  New = { param($Seed) } → 새 key. Seed = @{ Template; Title; Subject }
                  Edit = { param($Key, $New) } → 그 항목을 모달 창으로 열어 보고 고친다. 닫힐 때까지 돌아오지 않는다.
                         $New = $true면 방금 만든 항목(바로 쓰게 연다). 지운 항목이면 던진다 }
               연결하는 탭은 Get-WtRelatedSource로 받는다. 탭끼리 서로 부르지 않는다
  DateMenu     { param([datetime]$Date) } → 다른 탭(일정 등)의 날짜 칸 우클릭에 붙일 항목들 (선택). 설계 15.6
               항목 = @{ Header = '글'; Action = { param($Arg) }; Arg = 넘길 값; ToolTip; IsEnabled = $false(끔); Items = @(항목 | '-') }
               Items가 있으면 하위 메뉴다. 메뉴를 그리는 탭은 Get-WtDateMenuItems로 받는다. 탭끼리 서로 부르지 않는다
  Tick         { param([datetime]$Now) } → 앱이 떠 있는 동안 TickSeconds(기본 60, 5~3600)마다 부른다 (선택). 설계 16
               화면에 묶지 않아서 트레이로 숨거나 최소화하거나 다른 탭을 볼 때도 돈다. 꺼진 탭은 부르지 않는다.
               실패는 그 탭 기록(Get-WtAddonTickError)에만 남기고 다음 틱을 막지 않는다(대화상자를 띄우지 않는다)
  SettingRows  { } → 설정 → 기능 → 그 탭에 넣을 행 @(@{ Group = '묶음 이름'; Label = '라벨'; Control = 화면 요소; Note = '툴팁' }) (선택)
               그 탭을 고를 때만 부르고, 묶음은 처음 나온 순서대로 카드 하나씩 놓는다. 폭 전체를 쓰는 요소는 Label · Control 대신 Wide,
               묶음 이름 줄 오른쪽 동작은 Action = @{ Text = '컬럼 추가'; Click = { } }
  FocusBack    { } → 앱 창에서 빠른 적기 창을 열었다 닫았는데 고치던 요소가 없어졌을 때(떠나면 닫히는 편집 칸) 고치던 자리에 포커스를 되돌린다 (선택)
  QuickCapture 빠른 적기: 바탕 화면 바로 가기 키(진입 스크립트 -QuickMemo)로 어디서든 바로 적는 작은 창 (선택)
               @{ Name = '도움말 · 오류에 보일 이름'; Key = '권하는 바로 가기 키 글(선택)'; Open = { } → 창을 띄우거나 이미 떠 있으면 앞으로 }
               셸은 신호를 받으면 켜진 탭 중 메뉴 순서로 처음 등록한 하나의 Open을 부른다. 없거나 꺼졌거나 실패하면 앱 창을 보인다.
               Open은 화면 스레드에서 부르고, 끝나면 셸이 실행 보조에 다 했다고 알려 그 창을 앞으로 가져오게 한다
#>
function Register-WtAddon {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$')][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [int]$Icon = 0xE10C,
        [int]$Order = 100,
        [string]$Group = '',
        [scriptblock]$Badge,
        [string]$BadgeToolTip = '',
        [ValidateSet('count', 'dot', 'active')][string]$BadgeKind = 'count',
        [scriptblock]$StatusItems,
        [switch]$IsHome,
        [switch]$Required,
        [Parameter(Mandatory)][scriptblock]$NewView,
        [scriptblock]$Refresh,
        [scriptblock]$OnOpen,
        [scriptblock]$ShortcutExists,
        [scriptblock]$ShortcutTitle,
        [scriptblock]$PageKey,
        [scriptblock]$HomeCard,
        [ValidateSet('head', 'main', 'side')][string]$HomeSlot = 'main',
        [int]$HomeOrder = 100,
        [switch]$CalendarHost,
        [scriptblock]$CalendarItems,
        [scriptblock]$ImportLegacy,
        [scriptblock]$OnExit,
        [scriptblock]$SavePending,
        [hashtable]$ConfirmExit,
        [ValidateSet('', 'View', 'Full')][string]$WarmUp = '',
        [string]$Description = '',
        [string[]]$Help = @(),
        [object[]]$Shortcuts = @(),
        [scriptblock]$HelpCard,
        [object[]]$HomeCards = @(),
        [hashtable]$Related,
        [scriptblock]$DateMenu,
        [scriptblock]$Tick,
        [ValidateRange(5, 3600)][int]$TickSeconds = 60,
        [scriptblock]$SettingRows,
        [scriptblock]$FocusBack,
        [hashtable]$QuickCapture
    )
    $keyRows = ConvertTo-WtShortcutRows "애드온 '$Id'" $Shortcuts
    $relatedEntry = $null
    if ($Related) {
        if (-not ($Related.Name -is [string] -and $Related.Name.Trim())) { throw "애드온 '$Id'의 Related에는 Name(글)이 필요합니다." }
        foreach ($key in 'Find', 'Pick', 'New', 'Edit') {
            if ($Related[$key] -isnot [scriptblock]) { throw "애드온 '$Id'의 Related에는 $key(함수)가 필요합니다." }
        }
        $templates = @(foreach ($t in @($Related.Templates)) {
                if ($null -eq $t) { continue }
                if (-not ($t.Id -is [string] -and $t.Id -and $t.Name -is [string] -and $t.Name)) { throw "애드온 '$Id'의 Related 틀은 @{ Id; Name } 모양이어야 합니다." }
                [pscustomobject]@{ Id = $t.Id; Name = $t.Name }
            })
        if (-not $templates.Count) { $templates = @([pscustomobject]@{ Id = 'blank'; Name = "새 $($Related.Name)" }) }
        $relatedEntry = [pscustomobject]@{ Name = $Related.Name.Trim(); Templates = $templates
            Find = $Related.Find; Pick = $Related.Pick; New = $Related.New; Edit = $Related.Edit }
    }
    $exitEntry = ConvertTo-WtExitEntry "애드온 '$Id'" $ConfirmExit
    $captureEntry = $null
    if ($QuickCapture) {
        if (-not ($QuickCapture.Name -is [string] -and $QuickCapture.Name.Trim())) { throw "애드온 '$Id'의 QuickCapture에는 Name(글)이 필요합니다." }
        if ($QuickCapture.Open -isnot [scriptblock]) { throw "애드온 '$Id'의 QuickCapture에는 Open(함수)이 필요합니다." }
        $captureEntry = [pscustomobject]@{ Name = $QuickCapture.Name.Trim(); Key = [string]$QuickCapture.Key; Open = $QuickCapture.Open }
    }
    $cards = @($HomeCards)
    if (-not $PSBoundParameters.ContainsKey('HomeCards') -and $HomeCard) {
        $cards = @(@{ Slot = $HomeSlot; Order = $HomeOrder; Card = $HomeCard })
    }
    foreach ($card in $cards) {
        if ($card.Slot -cnotin @('head', 'main', 'side') -or $card.Card -isnot [scriptblock] -or $card.Order -isnot [int]) {
            throw "애드온 '$Id'의 홈 카드는 Slot(head/main/side) · Order(정수) · Card(함수)가 필요합니다."
        }
    }
    $loading=$false
    for ($i = $script:addons.Count - 1; $i -ge 0; $i--) {
        if ($script:addons[$i].Id -eq $Id) {
            $loading=$script:addons[$i].Lazy.Loading
            $script:addons.RemoveAt($i)
        }
    }
    if (!$loading) { $script:registrationVersion++ }
    $script:addons.Add(@{
            Id = $Id; Title = $Title; Icon = $Icon; Order = $Order; Group = $Group; Badge = $Badge; BadgeToolTip = $BadgeToolTip; BadgeKind = $BadgeKind; StatusItems = $StatusItems; IsHome = [bool]$IsHome; Required = [bool]$Required
            NewView = $NewView; Refresh = $Refresh; OnOpen = $OnOpen; ShortcutExists = $ShortcutExists; ShortcutTitle = $ShortcutTitle; PageKey = $PageKey; FocusBack = $FocusBack
            HomeCard = $HomeCard; HomeSlot = $HomeSlot; HomeOrder = $HomeOrder; CalendarHost = [bool]$CalendarHost
            HomeCards = $cards
            CalendarItems = $CalendarItems; ImportLegacy = $ImportLegacy; OnExit = $OnExit
            Description = $Description
            SavePending = $SavePending; ConfirmExit = $exitEntry; WarmUp = $WarmUp
            Help = @($Help); Shortcuts = $keyRows; HelpCard = $HelpCard
            Related = $relatedEntry; DateMenu = $DateMenu
            Tick = $Tick; TickSeconds = $TickSeconds; SettingRows = $SettingRows; QuickCapture = $captureEntry
        })
    Register-WtCalendarSource -Id "addon:$Id" -Page $Id -CalendarItems $CalendarItems
}

# ---- 탭 안 모듈
<#
탭 하나를 화면 여럿(모듈)으로 나눌 때 쓴다. 모듈은 자기를 등록하고, 탭의 틀은 Get-WtPart로 받은 것만 그린다.
틀은 모듈 이름을 모르고 모듈끼리 서로 부르지 않으므로, 모듈을 더하거나 빼는 일은 그 폴더 하나로 끝난다.
앱은 addons 아래를 전체 경로 순서로 불러서 모듈이 탭보다 먼저 불릴 수도, 나중에 불릴 수도 있다. 그래서 등록할 때 탭이 없어도 된다
(끝내 없는 탭의 모듈은 어디에도 보이지 않는다). 같은 탭의 같은 Id를 다시 등록하면 바꾼다.
등록 항목
  Parent       탭 Id
  Id           탭 안에서 겹치지 않는 영문 소문자 ID. 마지막으로 고른 모듈을 기억하는 데도 쓴다
  Title        모듈 줄에 보이는 이름
  Icon         Segoe 아이콘 글꼴 글자 코드
  Order        모듈 줄 순서 (작을수록 위). 고른 적이 없으면 맨 위 모듈을 연다
  NewList      { } → 왼쪽 카드에 놓을 목록 요소 (맨 위 줄은 New-WtPartListHead)
  NewView      { } → 오른쪽에 놓을 화면 요소. 카드와 보조 칸을 스스로 둔다.
               처음 고를 때 NewList 다음 NewView를 한 번씩 부르고, 그 뒤로는 만든 것을 다시 쓴다.
               화면 요소만 만든다: 조회 · 타이머 시작은 Refresh로 미룬다 (탭의 WarmUp 'View'가 미리 만들 수 있다)
  Refresh      { } → 탭에 들어올 때와 모듈을 고를 때마다 부른다 (선택)
  KeyPrefix    이 모듈이 맡는 항목 키의 앞 글 목록, 예: @('flow:', 'script:') (선택). 홈 바로 가기는 탭 Id와 키만 남기므로
               틀이 이것으로 모듈을 찾는다. 디스크를 보지 않고 정해야 해서 글로 둔다. 같은 탭의 다른 모듈과 겹치면 안 된다
  OnOpen       { param($OpenArgs) } → KeyPrefix에 맞는 항목 열기. 이 모듈을 고르고 Refresh한 뒤 부른다 (선택)
  ShortcutExists { param($Key) } → 그 항목이 남아 있으면 $true (선택). 없으면 남아 있는 것으로 본다
  ShortcutTitle  { param($Key) } → 그 항목의 지금 이름. 비거나 실패하면 연 때 남긴 이름을 쓴다 (선택)
  PageKey      { param($Key, $Modifiers) } → 이 모듈이 골라져 있을 때 누른 키. 포커스가 모듈 줄 · 왼쪽 메뉴에 있어도 온다.
               포커스가 있는 글 칸 · 트리 · 고르기 칸이 먼저 받고 처리하지 않은 키만 온다. 글 칸에 치는 글자와 한글 조합 중인 키는 오지 않는다.
               처리했으면 $true. 방향키 · Enter · Space · Tab은 왼쪽 메뉴 · 모듈 줄도 쓰므로 여기서 받지 않는다 (선택)
  SavePending  { } → 다른 모듈로 옮길 때 · 탭을 떠날 때 · 끝낼 때 저장. 실패하면 $false.
                     그러면 다시 시도 · 저장하지 않고 이동(끝내기) · 취소를 묻고, 취소하면 이 모듈이 보인 채로 남는다 (선택)
  ConfirmExit  @{ Pending = { }; Confirm = { } } 끝내기 전에 묻기. 뜻은 Register-WtAddon과 같고, Confirm 앞에 그 모듈을 고른다(저장은 부르지 않음) (선택)
  OnExit       { } → 끝내기 직전 타이머 · 조회 등 실행 자원 정리 (선택)
  Help         도움말 「탭」의 탭 설명에 이어 붙일 줄 (선택)
  Shortcuts    도움말 「단축키」의 탭 묶음에 넣을 줄. 모양은 Register-WtAddon과 같다 (선택).
               켜진 탭의 모듈이 둘 이상이면 주제를 주지 않은 줄은 모듈 이름을 주제로 쓴다
#>
function Register-WtPart {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Parent,
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [int]$Icon = 0xE10C,
        [int]$Order = 100,
        [Parameter(Mandatory)][scriptblock]$NewList,
        [Parameter(Mandatory)][scriptblock]$NewView,
        [scriptblock]$Refresh,
        [ValidatePattern('^[a-z0-9-]+:$', Options = 'None')][string[]]$KeyPrefix = @(),
        [scriptblock]$OnOpen,
        [scriptblock]$ShortcutExists,
        [scriptblock]$ShortcutTitle,
        [scriptblock]$PageKey,
        [scriptblock]$SavePending,
        [hashtable]$ConfirmExit,
        [scriptblock]$OnExit,
        [string[]]$Help = @(),
        [object[]]$Shortcuts = @(),
        [scriptblock]$SettingRows
    )
    $keyRows = ConvertTo-WtShortcutRows "모듈 '$Parent/$Id'" $Shortcuts
    $exitEntry = ConvertTo-WtExitEntry "모듈 '$Parent/$Id'" $ConfirmExit
    foreach ($other in $script:parts) {
        if ($other.Parent -cne $Parent -or $other.Id -ceq $Id) { continue }
        foreach ($prefix in $KeyPrefix) {
            if ($other.KeyPrefix -ccontains $prefix) { throw "모듈 '$Parent/$Id'의 키 앞 글 '$prefix'은(는) 모듈 '$($other.Id)'이(가) 이미 씁니다." }
        }
    }
    $registration = @{
        Parent = $Parent; Id = $Id; Title = $Title; Icon = $Icon; Order = $Order
        NewList = $NewList; NewView = $NewView; Refresh = $Refresh
        KeyPrefix = @($KeyPrefix); OnOpen = $OnOpen; ShortcutExists = $ShortcutExists; ShortcutTitle = $ShortcutTitle; PageKey = $PageKey
        SavePending = $SavePending; ConfirmExit = $exitEntry; OnExit = $OnExit
        Help = @($Help); Shortcuts = $keyRows; SettingRows = $SettingRows
    }
    for ($i = 0; $i -lt $script:parts.Count; $i++) {
        $old = $script:parts[$i]
        if ($old.Parent -cne $Parent -or $old.Id -cne $Id) { continue }
        if ($old.Lazy.Loading) { $old.Lazy.Registration = $registration; return }
        $script:parts.RemoveAt($i)
        break
    }
    if (!$script:addons.Exists([Predicate[hashtable]]{ param($a) $a.Id -ceq $Parent -and $a.Lazy.Loading })) { $script:registrationVersion++ }
    $script:parts.Add($registration)
}

function Register-WtLazyPart([string]$Parent, $Meta, $Files, $Values) {
    $params = @{ Parent=$Parent; Id=$Meta.id; Title=$Meta.title; Icon=$Meta.icon; Order=$Meta.order; NewList={}; NewView={} }
    if ($Meta.keyPrefix) { $params.KeyPrefix = $Meta.keyPrefix }
    Register-WtPart @params
    $part = $script:parts[-1]
    $part.Lazy = @{ Files=$Files; Settings=[bool]$Meta.settings }
    $part.ViewStyles = $Meta.styles
    Register-WtLazyValues $Parent $Values $part.Id
}

function Import-WtPart([string]$Parent, [string]$Id, [switch]$All) {
    $part = Get-WtPart -Parent $Parent -Id $Id -All:$All
    $lazy = $part.Lazy
    if (!$lazy) { return $part }
    if ($lazy.Loading) { throw "모듈을 불러오는 중입니다. $Parent/$Id" }
    $lazy.Loading = $true
    $before = $script:valueSources.ToArray()
    try {
        foreach ($file in $lazy.Files) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        if (!$lazy.Registration) { throw "모듈을 등록하지 못했습니다. $Parent/$Id" }
        foreach ($key in $lazy.Registration.Keys) { $part[$key] = $lazy.Registration[$key] }
        $part.Remove('Lazy')
        $part
    } catch {
        $script:valueSources.Clear(); $script:valueSources.AddRange($before)
        $lazy.Registration = $null
        throw
    } finally { $lazy.Loading = $false }
}

function Get-WtPart {
    param([string]$Parent, [string]$Id, [switch]$All)
    $byParent = $PSBoundParameters.ContainsKey('Parent'); $byId = $PSBoundParameters.ContainsKey('Id')
    if ($byParent) {
        if (!$Parent) { return }
        $addon = Get-WtAddon -Id $Parent -All:$All
        if (!$All -and !$addon) { return }
        if ($addon.Lazy.Parts) { [void](Import-WtAddon $Parent) } # parts:true인 구형 한 파일 묶음
    }
    $list = foreach ($part in $script:parts) {
        if (($byParent -and $part.Parent -cne $Parent) -or ($byId -and $part.Id -cne $Id)) { continue }
        if (!$All -and !$byParent -and !(Get-WtAddon -Id $part.Parent)) { continue }
        if ($byParent -and $byId) { return $part }
        $part
    }
    $list | Sort-Object { $_.Parent }, { $_.Order }, { $_.Id }
}

# ---- 값 공급자
<#
한 탭(모듈)이 가진 자료의 값을 다른 탭이 이름으로 읽게 하는 등록이다. 코어는 이름 목록과 함수만 알고 뜻은 모른다.
주는 쪽은 누가 읽는지 모르고, 읽는 쪽은 Get-WtValueSource로 받은 것만 본다. 고치는 함수는 넘기지 않는다.
등록 항목
  Parent   탭 Id. 그 탭이 꺼져 있으면 목록에서 빠진다. 모듈처럼 탭보다 먼저 등록해도 된다
  Id       공급자 ID(영문 소문자). 읽는 쪽이 고른 항목을 기억할 때 키로 쓴다
  Name     값 표의 제목
  Item     고르는 항목의 이름(고르는 칸과 알림의 글)
  Names    주는 값의 이름 목록. 다른 공급자와 겹치면 어느 값인지 정할 수 없으므로 등록할 때 거부한다(대소문자 구분 없음)
  Find     { param($Text) } → @{ Key; Title; Sub; Group } 목록. 글이 비면 모두
  Values   { param($Key) } → 이름과 글의 사전(부를 때마다 새것). 없는 항목이면 $null
  Lazy     파일 맨 위의 # @wt-value {"id","name","item","names"}만 읽고 넣은 자리. 코어만 쓴다. 탭을 불러오면 실제 등록이 이 자리를 바꾼다
같은 Parent와 Id로 다시 등록하면 바꾼다(Register-WtPart와 같음).
#>
function Register-WtValueSource {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Parent,
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Id,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string]$Name,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string]$Item,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string[]]$Names,
        [Parameter(Mandatory)][scriptblock]$Find,
        [Parameter(Mandatory)][scriptblock]$Values,
        [switch]$Lazy,
        [string]$PartId
    )
    $own = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($key in $Names) { if (-not $own.Add($key)) { throw "값 공급자 '$Parent/$Id'에 같은 이름 '$key'이(가) 두 번 있습니다." } }
    $slot = -1
    for ($i = 0; $i -lt $script:valueSources.Count; $i++) {
        $other = $script:valueSources[$i]
        if ($other.Parent -ceq $Parent -and $other.Id -ceq $Id) { $slot = $i; continue }
        foreach ($key in $other.Names) {
            if ($own.Contains($key)) { throw "값 공급자 '$Parent/$Id'의 이름 '$key'은(는) '$($other.Parent)/$($other.Id)'이(가) 이미 씁니다." }
        }
    }
    $entry = @{ Parent = $Parent; Id = $Id; Name = $Name; Item = $Item; Names = [string[]]$Names.Clone(); Find = $Find; Values = $Values; Lazy = [bool]$Lazy }
    if ($slot -ge 0) {
        $prior = $script:valueSources[$slot]
        if (!$Lazy) { $PartId = $prior.PartId }
        $script:valueSources[$slot] = $entry
    } else { $script:valueSources.Add($entry) }
    $entry.PartId = $PartId
    if ($PartId -and !$Lazy -and $prior.Lazy) { return }
    if (!$script:addons.Exists([Predicate[hashtable]]{ param($a) $a.Id -ceq $Parent -and $a.Lazy.Loading })) { $script:registrationVersion++ }
}

function Get-WtValueSource {
    foreach ($addon in @(Get-WtAddon)) {
        foreach ($source in $script:valueSources) {
            if ($source.Parent -cne $addon.Id) { continue }
            [pscustomobject]@{ Parent = $source.Parent; PartId = $source.PartId; Id = $source.Id; Name = $source.Name; Item = $source.Item
                Names = [string[]]$source.Names.Clone(); Find = $source.Find; Values = $source.Values }
        }
    }
}

function Get-WtAddonHelp($Addon) {
    if ($Addon.Lazy) { $Addon=Import-WtAddon $Addon.Id }
    foreach ($line in @($Addon.Help)) { if ($line) { $line } }
    foreach ($part in @(Get-WtPart -Parent $Addon.Id -All)) {
        if ($part.Lazy) { [void](Import-WtPart $Addon.Id $part.Id -All) }
        foreach ($line in $part.Help) { if ($line) { $line } }
    }
}
function Get-WtAddonShortcuts($Addon) {
    if ($Addon.Lazy) { $Addon=Import-WtAddon $Addon.Id }
    foreach ($row in @($Addon.Shortcuts)) { , @($row) }
    $list = @(Get-WtPart -Parent $Addon.Id -All)
    foreach ($part in $list) {
        if ($part.Lazy) { [void](Import-WtPart $Addon.Id $part.Id -All) }
        foreach ($row in $part.Shortcuts) {
            if ($list.Count -gt 1 -and @($row).Count -eq 2) { , @($row[0], $row[1], $part.Title) } else { , @($row) }
        }
    }
}

function Get-WtHomeCards {
    @(foreach ($addon in @(Get-WtAddon)) {
        foreach ($card in @($addon.HomeCards)) {
            $entry = $addon.Clone()
            $entry.HomeCard = $card.Card; $entry.HomeSlot = $card.Slot; $entry.HomeOrder = $card.Order
            $entry
        }
    }) | Sort-Object HomeSlot, HomeOrder, Id
}

function Get-WtCalendarHost { Get-WtAddon | Where-Object CalendarHost | Select-Object -First 1 }

function Get-WtRelatedSource([string]$Page) {
    foreach ($addon in @(Get-WtAddon)) {
        if (-not $addon.Related) { continue }
        if ($Page -and $addon.Id -cne $Page) { continue }
        $r = $addon.Related
        [pscustomobject]@{ Page = $addon.Id; Name = $r.Name; Icon = $addon.Icon; Templates = @($r.Templates); Find = $r.Find; Pick = $r.Pick; New = $r.New; Edit = $r.Edit }
    }
}

# @{ Page; Title; Item = 탭이 준 항목; Error = 만들지 못한 이유 } 목록. 한 탭이 실패해도 다른 탭 항목은 그대로 준다
function Get-WtDateMenuItems([datetime]$Date, [string]$Exclude = '') {
    foreach ($addon in @(Get-WtAddon)) {
        if (-not $addon.DateMenu -or $addon.Id -ceq $Exclude) { continue }
        try {
            foreach ($item in @(& $addon.DateMenu $Date.Date)) {
                if ($null -ne $item) { [pscustomobject]@{ Page = $addon.Id; Title = $addon.Title; Item = $item; Error = '' } }
            }
        } catch { [pscustomobject]@{ Page = $addon.Id; Title = $addon.Title; Item = $null; Error = $_.Exception.Message } }
    }
}

# ---- 앱이 떠 있는 동안 도는 작업(Tick, 설계 16)
$script:tickTimers = [Collections.Generic.List[object]]::new()
$script:tickErrors = @{}

function Invoke-WtAddonTick([string]$Id, [datetime]$Now = (Get-Date)) {
    $addon = Get-WtAddon -Id $Id
    if (-not $addon -or -not $addon.Tick) { return $false }
    try { [void](& $addon.Tick $Now); [void]$script:tickErrors.Remove($Id); $true }
    catch { $script:tickErrors[$Id] = $_.Exception.Message; $false }
}
function Get-WtAddonTickError([string]$Id) { $script:tickErrors[$Id] }

function Start-WtAddonTicks {
    Stop-WtAddonTicks
    foreach ($addon in @(Get-WtAddon -All)) {
        if (-not $addon.Tick) { continue }
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromSeconds($addon.TickSeconds)
        $timer.Tag = $addon.Id
        $timer.Add_Tick({ param($s, $e) [void](Invoke-WtAddonTick ([string]$s.Tag)) })
        $timer.Start()
        $script:tickTimers.Add($timer)
    }
    $script:tickTimers.Count
}
function Stop-WtAddonTicks {
    foreach ($timer in $script:tickTimers) { $timer.Stop() }
    $script:tickTimers.Clear()
}

function Get-WtQuickCapture { @(Get-WtAddon | Where-Object { $_.QuickCapture }) | Select-Object -First 1 }

function Get-WtAddonSettingRows([string]$Group, [string]$Tab, [string]$AddonId) {
    foreach ($addon in @(Get-WtAddon -Id $AddonId)) {
        if (!$addon.SettingRows -and !$AddonId) { continue }
        $defaultTab = if (!$AddonId -and $Tab -ceq '일반') { '일반' } else { $addon.Id }
        try {
            $given = @(
                if ($addon.SettingRows) { & $addon.SettingRows }
                if ($AddonId) {
                    foreach ($part in (Get-WtPart -Parent $addon.Id)) {
                        if ($part.Lazy.Settings) { [void](Import-WtPart $addon.Id $part.Id) }
                        if ($part.SettingRows) { & $part.SettingRows }
                    }
                }
            )
            $rows = @(foreach ($row in $given) {
                if ($null -eq $row) { continue }
                $rowTab = $row.Tab ? [string]$row.Tab : $defaultTab
                if ($Tab -and $rowTab -cne $Tab) { continue }
                if ($Group -and [string]$row.Group -cne $Group) { continue }
                if ($row.Wide -isnot [Windows.UIElement] -and
                    (!$row.Label -or $row.Label -isnot [string] -or $row.Control -isnot [Windows.UIElement])) {
                    throw '설정 행은 Label과 Control 또는 Wide가 필요합니다.'
                }
                [pscustomobject]@{ Page=$addon.Id; Tab=$rowTab; Group=[string]$row.Group; Label=$row.Label
                    Control=$row.Control; Note=[string]$row.Note; Wide=$row.Wide; Action=$row.Action; Error='' }
            })
            $rows
        } catch {
            [pscustomobject]@{ Page=$addon.Id; Tab=($Tab ? $Tab : $defaultTab); Group=$Group; Label=$addon.Title
                Control=$null; Note=''; Wide=$null; Action=$null; Error=$_.Exception.Message }
        }
    }
}

function Test-WtCalendarPartDay($Item) {
    $value = if ($Item -is [Collections.IDictionary]) { $Item['AllDay'] } else { $p = $Item.PSObject.Properties['AllDay']; if ($p) { $p.Value } else { $null } }
    $value -is [bool] -and -not $value
}

function Get-WtCalendarMark([datetime]$Date, [object[]]$Items) {
    $holiday = $hasLeave = $leave = $work = $over = $false
    $tips = @(foreach ($item in $Items) {
        if ($item.Date.Date -ne $Date.Date) { continue }
        if ($item.Text) { $item.Text }
        if ($item.Kind -cin 'public', 'company', 'personal') { $holiday = $true }
        elseif ($item.Kind -ceq 'leave') {
            $hasLeave = $true
            if (-not (Test-WtCalendarPartDay $item)) { $leave = $true }
        } elseif ($item.Kind -cin 'work', 'trip') { $work = $true }
        elseif ($item.Kind -ceq 'overtime') { $over = $true }
    })
    $weekday = (([int]$Date.DayOfWeek + 6) % 7) + 1
    $off = $weekday -notin @((Get-WtWorkHours -Date $Date)['work.days']) -or $holiday -or $leave
    $kind = if ($over -or ($work -and $off)) { 'over' } elseif ($hasLeave) { 'leave' } elseif ($holiday) { 'off' } else { '' }
    $look = switch ($kind) {
        'over' { @('B.Cal.Overtime.Bg', 'B.Cal.Overtime.Text') }
        'leave' { @('B.Cal.Leave.Bg', 'B.Cal.Leave.Text') }
        'off' { @('B.Status.Error.Bg', 'B.Status.Error.Text') }
        default { @('', '') }
    }
    [pscustomobject]@{ DayOff = $off; Kind = $kind; Back = $look[0]; Fore = $look[1]
        ToolTip = $tips -join "`n" }
}

function Get-WtAddon {
    param([switch]$All, [string]$Id)
    $disabled = @(Get-WtSetting 'addons.disabled')
    if ($Id) {
        foreach ($addon in $script:addons) {
            if ($addon.Id -ne $Id) { continue }
            if ($All -or $addon.Required -or $disabled -notcontains $addon.Id) { return $addon }
            return
        }
        return
    }
    $list = $script:addons | Sort-Object { $_.Order }, { $_.Id }
    if ($All) { return $list }
    $list | Where-Object { $_.Required -or $disabled -notcontains $_.Id }
}

function Get-WtActiveCalendarSources([string[]]$Exclude = @()) {
    foreach ($source in @(Get-WtCalendarSource)) {
        if ($source.Id -cin $Exclude -or ($source.Page -and $source.Page -cin $Exclude)) { continue }
        if ($source.Page) {
            $addon = Get-WtAddon -Id $source.Page
            if (-not $addon -or $addon.Id -cne $source.Page) { continue }
        }
        $source
    }
}
function Get-WtCalendarStores([string[]]$Exclude = @()) {
    $names = [Collections.Generic.List[string]]::new()
    $keys = [Collections.Generic.List[string]]::new()
    foreach ($source in @(Get-WtActiveCalendarSources $Exclude)) {
        $declared = Get-WtCalendarStoreRegistration $source.Id
        if ($null -eq $declared) { return @{ Complete = $false } }
        foreach ($name in $declared.Names) { $names.Add($name) }
        $keys.Add($declared.Version.ToString([Globalization.CultureInfo]::InvariantCulture))
    }
    @{ Complete = $true; Names = $names.ToArray(); Key = ($keys -join '|') }
}
function Get-WtCalendarItems([datetime]$From, [datetime]$To, [string[]]$Exclude = @()) {
    $items = [Collections.Generic.List[object]]::new()
    $errors = [Collections.Generic.List[object]]::new()
    $days = [Collections.Generic.List[object]]::new()
    if ($From.Date -gt $To.Date -or -not (ConvertFrom-WtDateText (ConvertTo-WtDateText $From)) -or -not (ConvertFrom-WtDateText (ConvertTo-WtDateText $To))) {
        return [pscustomobject]@{ Success = $false; Reason = '날짜 범위를 확인하세요'; Items = @(); Days = @(); Errors = @() }
    }
    foreach ($source in @(Get-WtActiveCalendarSources $Exclude)) {
        try {
            $batch = @(& $source.CalendarItems $From.Date $To.Date)
            $accepted = [Collections.Generic.List[object]]::new()
            foreach ($entry in $batch) {
                if (-not (Test-WtRecordObject $entry) -or $entry.Date -isnot [datetime] -or -not $entry.Kind -or -not $entry.Style -or -not $entry.Id -or
                    $entry.AllDay -isnot [bool] -or (-not $entry.AllDay -and $null -eq (ConvertFrom-WtTimeText ([string]$entry.Time)))) {
                    throw '달력 표시 항목의 모양이 틀렸습니다.'
                }
                if ($entry.Date.Date -lt $From.Date -or $entry.Date.Date -gt $To.Date) { continue }
                $accepted.Add([pscustomobject]@{ Date = $entry.Date.Date; Kind = [string]$entry.Kind; Text = [string]$entry.Text; Style = [string]$entry.Style
                    AllDay = $entry.AllDay; Time = $entry.Time; Id = [string]$entry.Id; Page = $source.Page; Source = $source.Id })
            }
            $items.AddRange($accepted)
        } catch { $errors.Add([pscustomobject]@{ Source = $source.Id; Page = $source.Page; Reason = $_.Exception.Message }) }
    }
    $sorted = @($items | Sort-Object Date, @{ Expression = { -not $_.AllDay } }, Time, Source, Id -Culture 'ko-KR')
    $byDate = @{}
    foreach ($entry in $sorted) {
        $key = ConvertTo-WtDateText $entry.Date
        if (-not $byDate.ContainsKey($key)) { $byDate[$key] = [Collections.Generic.List[object]]::new() }
        $byDate[$key].Add($entry)
    }
    for ($day = $From.Date; $day -le $To.Date; $day = $day.AddDays(1)) {
        $key = ConvertTo-WtDateText $day
        $dayItems = @()
        if ($byDate.ContainsKey($key)) { $dayItems = $byDate[$key].ToArray() }
        $days.Add([pscustomobject]@{ Date = $day; Items = $dayItems })
    }
    [pscustomobject]@{ Success = $errors.Count -eq 0; Reason = $(if ($errors.Count) { '일부 출처를 읽지 못했습니다' } else { '' })
        Items = $sorted; Days = $days.ToArray(); Errors = $errors.ToArray() }
}

Export-ModuleMember -Function Get-WtRegistrationVersion, Get-WtCalendarStores, Register-WtAddon, Get-WtAddon, Get-WtCalendarItems, Get-WtHomeCards, Get-WtCalendarHost, Get-WtCalendarMark, Get-WtRelatedSource,
    Get-WtDateMenuItems, Test-WtCalendarPartDay, Invoke-WtAddonTick, Get-WtAddonTickError, Start-WtAddonTicks, Stop-WtAddonTicks, Get-WtAddonSettingRows, Get-WtQuickCapture,
    Register-WtPart, Register-WtLazyPart, Import-WtPart, Get-WtPart, Register-WtValueSource, Get-WtValueSource, Get-WtAddonHelp, Get-WtAddonShortcuts
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Addons.psm1 끝 ----

# ---- core\Shortcuts.psm1 ----
New-Module -Name 'WorkTool.Shortcuts' -ScriptBlock {
# 연 기록 · 홈 고정. shortcuts.json schema 1. 탭 연결은 Addons의 등록 목록만 거친다.
# items: id, page, key, title, sub, icon, uses(앱 시각 배열), pinned, pinOrder, created, updated.
# 모르는 칸 · 깨진 항목도 그대로 남긴다. 디스크 실패 보유 · 재시도는 저장 모듈이 맡는다.
$ErrorActionPreference = 'Stop'

function Test-WtShortcutItem($Item) {
    (Test-WtRecordObject $Item) -and $Item.page -is [string] -and $Item.page -and
        $Item.key -is [string] -and $Item.key -and $Item.title -is [string] -and
        $Item.pinned -is [bool] -and (Get-WtField $Item 'uses') -is [array] -and
        (-not $Item.pinned -or $null -ne (ConvertFrom-WtWhole $Item.pinOrder 1 ([long]::MaxValue)))
}

function Get-WtShortcutUses($Item, [DateTimeOffset]$Now) {
    $cutoff = $Now.AddDays(-30)
    $uses = [Collections.Generic.List[string]]::new()
    $last = -1L
    $ordered = $true
    foreach ($stamp in @($Item.uses)) {
        $time = ConvertFrom-WtStamp ([string]$stamp)
        if ($null -eq $time -or $time -lt $cutoff -or $time -gt $Now) { continue }
        if ($time.UtcTicks -le $last) { $ordered = $false }
        $last = $time.UtcTicks
        $uses.Add([string]$stamp)
    }
    if (-not $ordered) { $uses | Sort-Object { (ConvertFrom-WtStamp $_).UtcTicks } | Select-Object -Last 200; return }
    if ($uses.Count -gt 200) { $uses.RemoveRange(0, $uses.Count - 200) }
    $uses
}

function Edit-WtShortcut {
    param([string]$Page, [string]$Key, [string]$Title, [string]$Sub, [int]$Icon, [switch]$Use, [bool]$Pinned)
    if (-not $Page -or -not $Key) { return $false }
    $store = Open-WtStore -Name 'shortcuts' -Schema 1
    if ($store.State -notin 'ok', 'missing') { return $false }
    $items = $store.Items.Clone()
    $item = $null
    $matched = $false
    for ($i = 0; $i -lt $items.Count; $i++) {
        $entry = $items[$i]
        if ($entry.page -cne $Page -or $entry.key -cne $Key) { continue }
        $matched = $true
        if (Test-WtShortcutItem $entry) {
            $item = $items[$i] = Copy-WtItem $entry
            break
        }
    }
    $now = [DateTimeOffset]::Now
    $at = Get-WtStamp $now
    if (-not $item) {
        if ($matched) { return $false }
        $item = [pscustomobject]@{ id = New-WtId; page = $Page; key = $Key; title = $Title; sub = $Sub; icon = $Icon
            uses = @(); pinned = $false; pinOrder = $null; created = $at; updated = $at }
        $items += ,$item
    }
    Set-WtField $item 'title' $Title
    Set-WtField $item 'sub' $Sub
    Set-WtField $item 'icon' $Icon
    Set-WtField $item 'updated' $at
    $uses = @(Get-WtShortcutUses $item $now)
    if ($Use) { $uses = $uses.Count -eq 200 ? ($uses[1..199] + $at) : ($uses + $at) }
    else {
        if ($Pinned -and -not $item.pinned) {
            $last = [long]0
            foreach ($entry in $items) {
                $order = ConvertFrom-WtWhole (Get-WtField $entry 'pinOrder') 1 ([long]::MaxValue)
                if ($null -ne $order -and $order -gt $last) { $last = $order }
            }
            Set-WtField $item 'pinOrder' ($last + 1)
        }
        Set-WtField $item 'pinned' $Pinned
    }
    Set-WtField $item 'uses' $uses
    try { [void](Save-WtStore -Store $store -Items $items -Deferred:$Use); return $true }
    catch { Write-Warning "바로 가기 저장: $($_.Exception.Message)"; return $false }
}

function Add-WtUse {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$Title,
        [string]$Sub = '', [int]$Icon = 0xE8A5)
    [void](Edit-WtShortcut -Page $Page -Key $Key -Title $Title -Sub $Sub -Icon $Icon -Use)
}

function Set-WtHomePin {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$Title,
        [string]$Sub = '', [int]$Icon = 0xE8A5, [Parameter(Mandatory)][bool]$Pinned)
    [void](Edit-WtShortcut -Page $Page -Key $Key -Title $Title -Sub $Sub -Icon $Icon -Pinned $Pinned)
}

function Test-WtHomePin {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key)
    $store = Open-WtStore -Name 'shortcuts' -Schema 1
    @($store.Items | Where-Object { (Test-WtShortcutItem $_) -and $_.page -ceq $Page -and $_.key -ceq $Key -and $_.pinned }).Count -gt 0
}

function Get-WtShortcuts {
    param([ValidateRange(1, 200)][int]$Max = 8)
    Invoke-WtReadAction {
        $store = Open-WtStore -Name 'shortcuts' -Schema 1
        $now = [DateTimeOffset]::Now
        $cutoff = $now.AddDays(-30)
        $enabled = [System.Collections.Generic.Dictionary[string, hashtable]]::new([StringComparer]::Ordinal)
        foreach ($addon in @(Get-WtAddon)) { $enabled[$addon.Id] = $addon }
        $candidates = foreach ($item in $store.Items) {
            if (-not (Test-WtShortcutItem $item) -or -not $enabled.ContainsKey($item.page)) { continue }
            $useCount = 0
            $lastTicks = [long]0
            foreach ($stamp in @($item.uses)) {
                $time = ConvertFrom-WtStamp ([string]$stamp)
                if ($null -ne $time -and $time -ge $cutoff -and $time -le $now) {
                    $ticks = $time.UtcTicks
                    if ($useCount -eq 0 -or $ticks -gt $lastTicks) { $lastTicks = $ticks }
                    $useCount++
                }
            }
            if (-not $item.pinned -and -not $useCount) { continue }
            [pscustomobject]@{ Page = $item.page; Key = $item.key; Title = $item.title; Sub = [string]$item.sub; Icon = $item.icon
                Pinned = $item.pinned; Count = $useCount; PinOrder = ($item.pinned ? $item.pinOrder : 0); Last = $lastTicks }
        }
        $rank = @(@{ Expression = 'Pinned'; Descending = $true }, 'PinOrder',
            @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Last'; Descending = $true })
        $valid = [Collections.Generic.List[object]]::new()
        foreach ($row in ($candidates | Sort-Object -Property $rank -Culture 'ko-KR')) {
            if ($valid.Count -ge $Max) {
                $last = $valid[-1]
                if ($row.Pinned -ne $last.Pinned -or $row.PinOrder -ne $last.PinOrder -or
                    $row.Count -ne $last.Count -or $row.Last -ne $last.Last) { break }
            }
            $addon = $enabled[$row.Page]
            try { if ($addon.ShortcutExists -and -not (& $addon.ShortcutExists $row.Key)) { continue } } catch { continue }
            if ($addon.ShortcutTitle) {
                try { $named = @(& $addon.ShortcutTitle $row.Key)[-1]; if ($named -is [string] -and $named) { $row.Title = $named } } catch { }
            }
            $valid.Add($row)
        }
        $valid | Sort-Object -Property ($rank + 'Title', 'Page', 'Key') -Culture 'ko-KR' |
            Select-Object -First $Max -Property Page, Key, Title, Sub, Icon, Pinned, Count
    }
}

Export-ModuleMember -Function Add-WtUse, Set-WtHomePin, Test-WtHomePin, Get-WtShortcuts
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Shortcuts.psm1 끝 ----

# ---- core\Pages.psm1 ----
New-Module -Name 'WorkTool.Pages' -ScriptBlock {
# 설정·도움말의 창 내용. 타이틀바 톱니바퀴 · 물음표 버튼으로 각각 새 창에 연다.
# 짜임(디자인 7절 「갈래와 하위 탭」): 왼쪽 갈래 200 + 오른쪽 머리 · 하위 탭 줄 · 카드들. 갈래의 내용은 처음 고를 때 만든다.
# 이벤트 처리기는 $script: 변수와 보낸 요소의 Tag만 쓴다 (Shell.psm1 머리말 참고).

$ErrorActionPreference = 'Stop'

$script:appVersion = '2026-12-26'   # build\Build-Bundle.ps1이 묶음을 만든 날짜를 써넣는다. 비면 원본이다
$script:opacityLabel = $null
$script:opacityTimer = $null
$script:pendingOpacity = 100
$script:opacityNote = $null
$script:firstWorkSetup = $null

# ---- 창 짜임
function New-WtTabbedPage([string]$Title, [object[]]$Sections) {
    $root = [Windows.Controls.Grid]::new()
    $tabs = [Windows.Controls.TabControl]::new()
    Set-WtStyle $tabs 'Util.NavHost'
    $tabs.Tag = $Title
    $root.Tag = @{ Tabs = $tabs; Find = $null; Notice = $null }
    [Windows.Automation.AutomationProperties]::SetName($tabs, "$Title 갈래")
    foreach ($section in $Sections) {
        $item = [Windows.Controls.TabItem]::new()
        Set-WtStyle $item 'Util.NavItem'
        $item.Header = $section.Name
        $item.Resources['Util.Glyph'] = [string][char]$section.Icon
        $item.Tag = @{ Build = $section.Build; Root = $root }
        [void]$tabs.Items.Add($item)
    }
    $tabs.Add_SelectionChanged({
            param($s, $e)
            if (![object]::ReferenceEquals($s, $e.OriginalSource)) { return }
            $selected = $s.SelectedItem
            Hide-WtSettingNotice
            if (!$selected.Tag) { return }
            $build = $selected.Tag; $selected.Tag = $null
            $selected.Content = New-WtUtilityView ([string]$selected.Header) (& $build.Build $build.Root)
        })
    $tabs.SelectedIndex = 0
    [void]$root.Children.Add($tabs)
    $root
}
function New-WtUtilityView([string]$Title, $Parts) {
    $view = [Windows.Controls.DockPanel]::new()
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($view, 'Local')
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Util.Head'
    if ($Parts.Right) { $Parts.Right.VerticalAlignment = 'Center'; [Windows.Controls.DockPanel]::SetDock($Parts.Right, 'Right'); [void]$head.Children.Add($Parts.Right) }
    $name = New-WtText $Title 'T.Title'; $name.VerticalAlignment = 'Center'
    [void]$head.Children.Add($name)
    $order = 2
    foreach ($bar in $head, $Parts.Tabs) {
        if (!$bar) { continue }
        [Windows.Controls.DockPanel]::SetDock($bar, 'Top'); [Windows.Input.KeyboardNavigation]::SetTabIndex($bar, $order++); [void]$view.Children.Add($bar)
    }
    $scroll = [Windows.Controls.ScrollViewer]::new()
    Set-WtStyle $scroll 'Page.TabScroll'
    $scroll.TabIndex = 1
    [Windows.Automation.AutomationProperties]::SetName($scroll, $Title)
    $body = $Parts.Body
    if ($body -isnot [Windows.Controls.StackPanel]) {
        $body = New-WtStack; Set-WtStyle $body 'Util.Body'
        foreach ($element in @($Parts.Body)) { [void]$body.Children.Add($element) }
    }
    $scroll.Content = $body
    $view.Tag = $scroll
    [void]$view.Children.Add($scroll)
    $view
}
function Select-WtPageTab($Page, [string]$Tab) {
    if (-not $Page.Tag -or -not $Page.Tag.Tabs) { return }
    foreach ($item in $Page.Tag.Tabs.Items) {
        if ([string]$item.Header -ceq $Tab) { $Page.Tag.Tabs.SelectedItem = $item; return }
    }
}
function New-WtUtilityTabs([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnPick) {
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box 'Util.Tabs'
    $wrap = [Windows.Controls.WrapPanel]::new(); $box.Child = $wrap
    $buttons = [ordered]@{}
    foreach ($option in $Options) {
        $button = [Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Util.Tab'
        $button.GroupName = $Group; $button.Content = $option[1]; $button.IsChecked = $option[0] -ceq $Selected
        $button.Resources['Util.Count'] = ''
        $button.Tag = @{ Value = $option[0]; OnPick = $OnPick }
        $button.Add_Click({ param($s, $e) & $s.Tag.OnPick $s.Tag.Value })
        [void]$wrap.Children.Add($button); $buttons[$option[0]] = $button
    }
    @{ Root = $box; Buttons = $buttons }
}
function New-WtUtilityGroup([string]$Title, $Action) {
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Util.Group'
    if ($Action) {
        $link = New-WtButton ([string]$Action.Text); Set-WtStyle $link 'Checklist.ActionLink'; $link.Margin = '8,0,-5,0'
        $link.Tag = $Action.Click; $link.Add_Click({ param($s, $e) & $s.Tag })
        [Windows.Automation.AutomationProperties]::SetName($link, [string]$Action.Text)
        [Windows.Controls.DockPanel]::SetDock($link, 'Right'); [void]$head.Children.Add($link)
    }
    $name = New-WtText $Title 'T.Strong'; $name.VerticalAlignment = 'Center'; [void]$head.Children.Add($name)
    $head
}
function New-WtUtilityCard([object[]]$Rows) {
    $card = [Windows.Controls.Border]::new(); Set-WtStyle $card 'Util.Card'
    $col = New-WtStack; $card.Child = $col
    foreach ($row in $Rows) {
        if (!$col.Children.Count -and $row -is [Windows.Controls.Border] -and $row.Tag -is [Windows.Controls.TextBlock]) { Set-WtStyle $row 'Setting.RowFirst' }
        [void]$col.Children.Add($row)
    }
    $card
}

# ---- 설정
function Update-WtOpacityNote([double]$Percent) {
    $note = if (-not (Test-WtOpacityNeedsRestart $Percent)) { '' } elseif ($Percent -lt 100) { 'WorkTool을 다시 시작하면 적용됩니다.' } else { '다시 시작하면 글자가 더 또렷해집니다.' }
    $script:opacityNote.Text = $note
    $script:opacityNote.Visibility = if ($note) { 'Visible' } else { 'Collapsed' }
}

function New-WtSettingRow([string]$Label, $Control, [string]$Note, [switch]$Setup) {
    $grid = [Windows.Controls.Grid]::new()
    $labelColumn = [Windows.Controls.ColumnDefinition]::new(); $labelColumn.Width = [Windows.GridLength]::Auto
    $grid.ColumnDefinitions.Add($labelColumn); $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $text = New-WtText $Label $(if ($Setup) { 'Setting.Label' } else { 'Setting.Name' })
    if ($Note) { $text.ToolTip = $Note }
    [void]$grid.Children.Add($text)
    $Control.VerticalAlignment = 'Center'
    $Control.HorizontalAlignment = if ($Setup) { 'Left' } else { 'Right' }
    [Windows.Controls.Grid]::SetColumn($Control, 1)
    [void]$grid.Children.Add($Control)
    if ($Setup) { $labelColumn.SharedSizeGroup = 'WtSettingLabels'; Set-WtStyle $grid 'Setup.Row'; $grid.Tag = $text; return $grid }
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Setting.Row'
    $row.Child = $grid; $row.Tag = $text
    $row
}

function New-WtAddonSettingGroups([object[]]$Rows) {
    $groups = [ordered]@{}
    foreach ($row in @($Rows)) {
        if (!$row) { continue }
        if ($row.Error) { $text = New-WtText "$($row.Label) 설정을 만들지 못했습니다. $($row.Error)" 'T.Error'; $text.Margin = '8,4,8,8'; $text; continue }
        $key = "g:$($row.Group)"
        if (!$groups.Contains($key)) { $groups[$key] = @{ Name = $row.Group; Action = $null; Rows = [Collections.Generic.List[object]]::new() } }
        if ($row.Action) { $groups[$key].Action = $row.Action }
        $groups[$key].Rows.Add($(if ($row.Wide) { $row.Wide } else { New-WtSettingRow $row.Label $row.Control $row.Note }))
    }
    foreach ($group in $groups.Values) {
        if ($group.Name) { New-WtUtilityGroup $group.Name $group.Action }
        New-WtUtilityCard $group.Rows.ToArray()
    }
}

$script:settingNotice = $null
function Show-WtSettingNotice([string]$Text, [scriptblock]$OnUndo, $Value) {
    $root = $script:settingsRoot
    if (!$root) { return }
    Hide-WtSettingNotice
    $bar = [Windows.Controls.Border]::new(); Set-WtStyle $bar 'Setting.Notice'; $bar.Margin = '192,0,0,0'
    $dock = New-WtStack Horizontal 8; $dock.VerticalAlignment = 'Center'; $bar.Child = $dock
    $label = New-WtText $Text 'T.Sub'; $label.VerticalAlignment = 'Center'; [void](Add-WtChild $dock $label)
    [Windows.Automation.AutomationProperties]::SetLiveSetting($label, 'Polite')
    if ($OnUndo) {
        $undo = New-WtButton '실행 취소'; Set-WtStyle $undo 'Checklist.ActionLink'; $undo.Tag = @{ Do = $OnUndo; Value = $Value }
        $undo.Add_Click({ param($s, $e) $action = $s.Tag; Hide-WtSettingNotice; & $action.Do $action.Value })
        [void](Add-WtChild $dock $undo)
    }
    $timer = [Windows.Threading.DispatcherTimer]::new(); $timer.Interval = [TimeSpan]::FromSeconds(10)
    $timer.Add_Tick({ Hide-WtSettingNotice })
    $script:settingNotice = @{ Root = $root; Bar = $bar; Timer = $timer; Undo = $undo }
    [void]$root.Children.Add($bar); $timer.Start()
}
function Hide-WtSettingNotice {
    $notice = $script:settingNotice
    if (!$notice) { return }
    $script:settingNotice = $null
    $notice.Timer.Stop(); [void]$notice.Root.Children.Remove($notice.Bar)
}

function New-WtGeneralSection {
    $swatches = [Windows.Controls.WrapPanel]::new(); $swatches.HorizontalAlignment = 'Right'
    $current = [string](Get-WtSetting 'theme.color')
    $palettes = Get-WtPalette
    if (-not $palettes.Contains($current)) { $current = @($palettes.Keys)[0] }
    foreach ($key in $palettes.Keys) {
        $p = $palettes[$key]
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Swatch'
        $rb.Margin = '8,2,0,2'
        $rb.GroupName = 'WtTheme'
        $rb.Tag = $key
        $rb.Content = $p.Label
        Set-WtResource $rb 'Background' ("B.Accent." + (Get-Culture).TextInfo.ToTitleCase($key))
        $rb.IsChecked = ($key -eq $current)
        $rb.Add_Checked({
            param($s, $e)
            Set-WtSetting 'theme.color' ([string]$s.Tag)
        })
        [void]$swatches.Children.Add($rb)
    }

    $op = New-WtStack Horizontal 12
    $slider = [Windows.Controls.Slider]::new()
    Set-WtStyle $slider 'Range'
    [Windows.Automation.AutomationProperties]::SetName($slider, '불투명도')
    $slider.Minimum = 60
    $slider.Maximum = 100
    $slider.TickFrequency = 5
    $slider.IsSnapToTickEnabled = $true
    $slider.Width = 240
    $slider.Value = [double](Get-WtSetting 'ui.opacity')
    $slider.VerticalAlignment = 'Center'
    $script:opacityLabel = New-WtPercentText ([int]$slider.Value)
    if (-not $script:opacityTimer) {
        $script:opacityTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:opacityTimer.Interval = [TimeSpan]::FromMilliseconds(500)
        $script:opacityTimer.Add_Tick({
                param($s, $e)
                $s.Stop()
                Set-WtSetting 'ui.opacity' ([int]$script:pendingOpacity)
            })
    }
    $slider.Add_ValueChanged({
            param($s, $e)
            $script:pendingOpacity = [int]$e.NewValue
            $script:opacityLabel.Text = '{0}%' -f $script:pendingOpacity
            Set-WtOpacity $script:pendingOpacity
            Update-WtOpacityNote $script:pendingOpacity
            $script:opacityTimer.Stop()
            $script:opacityTimer.Start()
        })
    [void](Add-WtChild $op $slider)
    [void](Add-WtChild $op $script:opacityLabel)
    $opCol = New-WtStack Vertical 4
    [void](Add-WtChild $opCol $op)
    $script:opacityNote = New-WtText '' 'T.Sub'; $script:opacityNote.HorizontalAlignment = 'Right'
    [void](Add-WtChild $opCol $script:opacityNote)
    Update-WtOpacityNote $slider.Value

    $seg = New-WtSegmented @(@('s', '작게'), @('m', '보통'), @('l', '크게')) ([string](Get-WtSetting 'ui.fontScale')) 'WtFont' {
        param($value) Set-WtSetting 'ui.fontScale' $value
    }
    $close = New-WtSegmented @(@('exit', '끝내기'), @('tray', '트레이로 숨기기')) $(if (Get-WtSetting 'window.closeToTray') { 'tray' } else { 'exit' }) 'WtClose' {
        param($value) Set-WtSetting 'window.closeToTray' ($value -eq 'tray')
    }
    @{ Body = @(
            (New-WtUtilityGroup '모양')
            (New-WtUtilityCard @((New-WtSettingRow '색' $swatches), (New-WtSettingRow '불투명도' $opCol '60% ~ 100%'), (New-WtSettingRow '글자 크기' $seg)))
            (New-WtUtilityGroup '창')
            (New-WtUtilityCard @(, (New-WtSettingRow '닫기 단추 (X)' $close '트레이로 숨긴 뒤 끝내려면 트레이 아이콘을 우클릭하고 종료를 누르세요.')))
        ) }
}
function New-WtPercentText([int]$Value) {
    $text = New-WtText "$Value%" 'T.Strong'; $text.VerticalAlignment = 'Center'; $text.MinWidth = 40; $text.TextAlignment = 'Right'
    $text
}

# ---- 설정 → 알림: 알람 잠시 끄기 · 다시 알림 · 알람 소리 · 소리 파일 · 볼륨 (값은 core\Notice.psm1이 읽는다)
$script:noticeUi = $null        # 처리기가 쓰는 칸 묶음(처리기 안에서는 $script: 변수와 Tag만 쓴다)
$script:volumeTimer = $null
$script:pendingVolume = 70
$script:noticeHandler = $false

function New-WtNoticeSection {
    $pauseBox = New-WtStack Horizontal 8
    $snooze = [Windows.Controls.ComboBox]::new(); Set-WtStyle $snooze 'Setting.Combo'
    $current = [int](Get-WtSetting 'notice.snooze')
    $choices = @(5, 10, 15, 30)
    foreach ($m in $choices) { [void]$snooze.Items.Add("${m}분 뒤") }
    if ($choices -notcontains $current) { [void]$snooze.Items.Add("${current}분 뒤") }
    $snooze.SelectedItem = "${current}분 뒤"
    $snooze.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Set-WtSetting 'notice.snooze' ([int](([string]$s.SelectedItem) -replace '분 뒤$', '')) } })
    [Windows.Automation.AutomationProperties]::SetName($snooze, '다시 알림')

    $soundOn = [Windows.Controls.CheckBox]::new(); Set-WtStyle $soundOn 'Check'
    $soundOn.Content = '켜기'; $soundOn.IsChecked = [bool](Get-WtSetting 'notice.sound')
    $soundOn.Add_Click({ param($s, $e) Set-WtSetting 'notice.sound' ([bool]$s.IsChecked); Update-WtNoticeSoundRow })
    [Windows.Automation.AutomationProperties]::SetName($soundOn, '알람 소리 켜기')

    $file = [Windows.Controls.ComboBox]::new(); Set-WtStyle $file 'Setting.ComboWide'
    foreach ($name in @(Get-WtNoticeSounds)) { [void]$file.Items.Add([IO.Path]::GetFileNameWithoutExtension($name)) }
    $selected = [IO.Path]::GetFileNameWithoutExtension((Get-WtNoticeSoundName))
    if ($selected -and -not $file.Items.Contains($selected)) { [void]$file.Items.Add($selected) }
    $file.SelectedItem = $selected
    $file.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Set-WtSetting 'notice.soundFile' ("$($s.SelectedItem).wav") } })
    [Windows.Automation.AutomationProperties]::SetName($file, '알람 소리 파일')

    $volumeRow = New-WtStack Horizontal 12
    $slider = [Windows.Controls.Slider]::new(); Set-WtStyle $slider 'Range'
    [Windows.Automation.AutomationProperties]::SetName($slider, '알람 볼륨')
    $slider.Minimum = 0; $slider.Maximum = 100; $slider.TickFrequency = 5; $slider.IsSnapToTickEnabled = $true
    $slider.Width = 240; $slider.VerticalAlignment = 'Center'
    $slider.Value = [double](Get-WtSetting 'notice.volume')
    $volumeText = New-WtPercentText ([int]$slider.Value)
    $preview = New-WtButton '들어 보기' -Icon 0xE768
    $preview.Add_Click({ param($s, $e) $ui = $script:noticeUi; [void](Invoke-WtNoticeSound -File ("$($ui.File.SelectedItem).wav") -Volume $ui.Volume.Value -Force) })
    if (-not $script:volumeTimer) {
        $script:volumeTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:volumeTimer.Interval = [TimeSpan]::FromMilliseconds(500)
        $script:volumeTimer.Add_Tick({ param($s, $e) $s.Stop(); Set-WtSetting 'notice.volume' ([int]$script:pendingVolume) })
    }
    $slider.Add_ValueChanged({
            param($s, $e)
            $script:pendingVolume = [int]$e.NewValue
            if ($script:noticeUi) { $script:noticeUi.VolumeText.Text = '{0}%' -f $script:pendingVolume }
            $script:volumeTimer.Stop(); $script:volumeTimer.Start()
        })
    foreach ($child in $slider, $volumeText, $preview) { [void](Add-WtChild $volumeRow $child) }

    $script:noticeUi = @{ SoundOn = $soundOn; File = $file; Volume = $slider; VolumeText = $volumeText; Preview = $preview; Pause = $pauseBox }
    Update-WtNoticeSoundRow
    Update-WtNoticePauseRow
    if (-not $script:noticeHandler) {
        Register-WtSettingHandler { param($key, $value) if ($key -ceq 'notice.pausedUntil') { Update-WtNoticePauseRow } }
        $script:noticeHandler = $true
    }
    @{ Body = @(
            (New-WtUtilityCard @((New-WtSettingRow '알람 잠시 끄기' $pauseBox '끈 동안 울릴 알람은 버립니다.'), (New-WtSettingRow '다시 알림' $snooze)))
            (New-WtUtilityGroup '소리')
            (New-WtUtilityCard @((New-WtSettingRow '알람 소리' $soundOn), (New-WtSettingRow '소리 파일' $file), (New-WtSettingRow '볼륨' $volumeRow)))
        ) }
}

function Update-WtNoticeSoundRow {
    $ui = $script:noticeUi
    if (-not $ui) { return }
    $on = [bool]$ui.SoundOn.IsChecked
    foreach ($control in $ui.File, $ui.Volume, $ui.Preview) {
        $control.IsEnabled = $on
        $control.ToolTip = if ($on) { $null } else { '알람 소리를 켜면 바꿀 수 있습니다.' }
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($control, $true)
    }
}

function Update-WtNoticePauseRow {
    $ui = $script:noticeUi
    if (-not $ui) { return }
    $box = $ui.Pause
    $box.Children.Clear()
    $state = Get-WtNoticePause
    if ($state.Paused) {
        $box.Tag = [double]12
        $text = New-WtText $state.Text 'T.Body'; $text.VerticalAlignment = 'Center'
        [void](Add-WtChild $box $text)
        $resume = New-WtButton '다시 켜기'
        $resume.Add_Click({ [void](Set-WtNoticePause off) })
        [void](Add-WtChild $box $resume)
        return
    }
    $box.Tag = [double]8
    foreach ($mode in @(@('hour', '1시간'), @('today', '오늘 하루'), @('manual', '다시 켤 때까지'))) {
        $button = New-WtButton $mode[1]
        $button.Tag = $mode[0]
        $button.Add_Click({ param($s, $e) [void](Set-WtNoticePause ([string]$s.Tag)) })
        [void](Add-WtChild $box $button)
    }
}

# ---- 설정 → 기능: 켜고 끄기와 그 기능의 설정을 한곳에 둔다
$script:featureUi = $null
function New-WtFeatureSection {
    $addons = @(Get-WtAddon -All | Where-Object { -not $_.Required })
    $column = New-WtStack; Set-WtStyle $column 'Util.Body'
    $tabs = New-WtUtilityTabs (@(, @('*', '전체')) + @($addons | ForEach-Object { , @($_.Id, $_.Title) })) '*' 'WtFeature' { param($id) Show-WtFeature $id }
    $script:featureUi = @{ Addons = $addons; Host = $column; Tabs = $tabs; Selected = '*'; Checks = [ordered]@{}; All = $null; Count = $null; Rows = $null }
    Show-WtFeature '*'
    @{ Tabs = $tabs.Root; Body = $column }
}
function Get-WtDisabledFeatures { @(Get-WtSetting 'addons.disabled' | Where-Object { $_ }) }
function Set-WtDisabledFeatures([string[]]$Ids) {
    $known = @($script:featureUi.Addons.Id)
    Set-WtSetting 'addons.disabled' @(@(Get-WtDisabledFeatures | Where-Object { $_ -notin $known }) + @($Ids | Where-Object { $_ }))
}
function New-WtFeatureCheck([string]$Text, [string]$Style, $Content) {
    $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check $Style
    $check.Content = if ($Content) { $Content } else { $Text }
    [Windows.Automation.AutomationProperties]::SetName($check, $Text)
    $check
}
function Show-WtFeature([string]$Id) {
    $ui = $script:featureUi
    Hide-WtSettingNotice
    $ui.Tabs.Buttons[$Id].IsChecked = $true
    $ui.Selected = $Id; $ui.Host.Children.Clear(); $ui.Checks = [ordered]@{}; $ui.All = $ui.Rows = $null
    $view = $ui.Host.Parent
    if ($view -is [Windows.Controls.ScrollViewer]) { $view.ScrollToTop() }
    $off = Get-WtDisabledFeatures
    if ($Id -ceq '*') {
        $line = [Windows.Controls.DockPanel]::new()
        $ui.Count = New-WtText '' 'T.CaptionMuted'; $ui.Count.VerticalAlignment = 'Center'; [Windows.Documents.Typography]::SetNumeralAlignment($ui.Count, 'Tabular')
        [Windows.Controls.DockPanel]::SetDock($ui.Count, 'Right'); [void]$line.Children.Add($ui.Count); [void]$line.Children.Add((New-WtText '모든 기능' 'T.Strong'))
        $ui.All = New-WtFeatureCheck '모든 기능' 'Setting.FeatureFirst' $line
        $ui.All.Resources['Setting.Corner'] = [Windows.CornerRadius]::new(8, 8, 0, 0)
        $ui.All.Add_Click({ $f = $script:featureUi; Set-WtDisabledFeatures $(if (@(Get-WtDisabledFeatures | Where-Object { $_ -in $f.Addons.Id }).Count) { @() } else { $f.Addons.Id }); Update-WtFeatureChecks })
        $rows = @($ui.All)
        foreach ($a in $ui.Addons) {
            $check = New-WtFeatureCheck $a.Title 'Setting.Feature'
            if ($a.Description) { $check.ToolTip = $a.Description }
            $check.Tag = $a.Id
            $check.Add_Click({
                    $f = $script:featureUi
                    Set-WtDisabledFeatures @($f.Checks.Values | Where-Object { -not $_.IsChecked } | ForEach-Object { [string]$_.Tag })
                    Update-WtFeatureChecks
                })
            $ui.Checks[$a.Id] = $check; $rows += $check
        }
        $rows[-1].Resources['Setting.Corner'] = if ($rows.Count -eq 1) { [Windows.CornerRadius]::new(8) } else { [Windows.CornerRadius]::new(0, 0, 8, 8) }
        [void]$ui.Host.Children.Add((New-WtUtilityCard $rows))
        Update-WtFeatureChecks
        return
    }
    $addon = @($ui.Addons | Where-Object { $_.Id -ceq $Id })[0]
    $use = New-WtFeatureCheck "$($addon.Title) 사용" 'Setting.FeatureFirst'
    $use.Resources['Setting.Corner'] = [Windows.CornerRadius]::new(8)
    $use.ToolTip = '끄면 메뉴 · 홈 · 알림에서 빠집니다. 데이터는 그대로 남습니다.'
    $use.Tag = $Id; $use.IsChecked = $Id -notin $off
    $use.Add_Click({
            param($s, $e)
            $f = $script:featureUi; $id = [string]$s.Tag
            $rest = @(Get-WtDisabledFeatures | Where-Object { $_ -in $f.Addons.Id -and $_ -cne $id })
            Set-WtDisabledFeatures $(if ($s.IsChecked) { $rest } else { $rest + $id })
            Update-WtFeatureRows
        })
    $ui.Checks[$Id] = $use
    $ui.Rows = New-WtStack
    [void]$ui.Host.Children.Add((New-WtUtilityCard @(, $use))); [void]$ui.Host.Children.Add($ui.Rows)
    Update-WtFeatureRows
}
function Update-WtFeatureChecks {
    $ui = $script:featureUi; $off = Get-WtDisabledFeatures
    foreach ($check in $ui.Checks.Values) { $check.IsChecked = [string]$check.Tag -notin $off }
    $total = $ui.Checks.Count; $on = @($ui.Checks.Values | Where-Object IsChecked).Count
    $ui.All.IsChecked = if ($on -eq $total) { $true } elseif ($on) { $null } else { $false }
    $ui.All.ToolTip = if ($on -eq $total) { '모두 끄기' } else { '모두 켜기' }
    $ui.Count.Text = if ($on -eq $total) { "${total}개 켜짐" } else { "${total}개 중 ${on}개 켜짐" }
}
function Update-WtFeatureRows {
    $ui = $script:featureUi
    $ui.Rows.Children.Clear()
    if ($ui.Selected -in (Get-WtDisabledFeatures)) { return }
    foreach ($element in @(New-WtAddonSettingGroups @(Get-WtAddonSettingRows -AddonId $ui.Selected))) { [void]$ui.Rows.Children.Add($element) }
}

function New-WtDataSection {
    $root = Get-WtDataRoot
    $path = New-WtText $root 'Setting.Path'; $path.ToolTip = $root
    $open = New-WtButton '폴더 열기' -Icon 0xE838
    $open.Tag = $root
    $open.Add_Click({ param($s, $e) Open-WtPath ([string]$s.Tag) })

    $legacy = Find-WtLegacyFolder
    $found = New-WtText $(if ($legacy) { $legacy } else { '찾지 못함' }) $(if ($legacy) { 'Setting.Path' } else { 'T.CaptionMuted' })
    if ($legacy) { $found.ToolTip = $legacy }
    $pick = New-WtButton '위치 고르기'
    $pick.Add_Click({
            $dlg = [Windows.Forms.FolderBrowserDialog]::new()
            $dlg.Description = '예전 WorkTool의 data 폴더를 고르세요 (memo.csv · schedule.csv · attendance.csv가 있는 폴더)'
            if ($dlg.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) {
                Set-WtSetting 'legacy.path' $dlg.SelectedPath
                Select-WtPage '_settings' -Tab '데이터' -Refresh
            }
        })
    $again = New-WtButton '다시 가져오기'
    $again.IsEnabled = [bool]$legacy
    if (-not $legacy) { $again.ToolTip = '예전 데이터 위치를 먼저 고르세요.' }
    $again.Add_Click({
            $tabs = @(Get-WtAddon -All | Where-Object { $_.ImportLegacy } | ForEach-Object { $_.Title }) -join ' · '
            if (-not (Confirm-WtYesNo "예전 WorkTool 데이터로 새 버전의 데이터($tabs)를 다시 채웁니다.`n새 버전에서 쓰거나 고친 내용은 사라집니다 (지금 파일은 .bak으로 하나 남음). 계속할까요?")) { return }
            try {
                $r = Import-WtLegacyData -Force
                Reset-WtViews
                Select-WtPage '_settings' -Tab '데이터' -Refresh
                Show-WtMessage ("가져왔습니다: {0}" -f ($r.Tabs -join ', '))
            } catch { Show-WtError $_ '다시 가져오기' }
        })
    @{ Body = @(, (New-WtUtilityCard @(
                (New-WtSettingRow '데이터 폴더' (New-WtValueLine $path @($open)) '앱 폴더의 datapath.txt 첫 줄에 데이터 경로를 적으세요.')
                (New-WtSettingRow '예전 데이터 가져오기' (New-WtValueLine $found @($pick, $again)))
            ))) }
}
function New-WtValueLine($Text, [object[]]$Buttons) {
    $dock = [Windows.Controls.DockPanel]::new()
    for ($i = $Buttons.Count - 1; $i -ge 0; $i--) {
        $Buttons[$i].Margin = '8,0,0,0'; [Windows.Controls.DockPanel]::SetDock($Buttons[$i], 'Right'); [void]$dock.Children.Add($Buttons[$i])
    }
    $Text.VerticalAlignment = 'Center'; $Text.HorizontalAlignment = 'Right'; [void]$dock.Children.Add($Text)
    $dock
}

$script:pickFolder = {   # 검사가 바꿔 끼운다
    param([string]$Title, [string]$Current)
    $dialog = [Microsoft.Win32.OpenFolderDialog]::new(); $dialog.Title = $Title
    if ($Current -and [IO.Directory]::Exists($Current)) { $dialog.InitialDirectory = $Current }
    if ($dialog.ShowDialog() -eq $true) { $dialog.FolderName }
}
function New-WtFolderSetting([string]$Current, [string]$Name, [scriptblock]$OnPick) {
    $path = New-WtText $Current 'Setting.Path'; $path.ToolTip = $Current
    [Windows.Automation.AutomationProperties]::SetName($path, $Name)
    $change = New-WtButton '바꾸기'; $change.Tag = @{ Path = $path; Name = $Name; OnPick = $OnPick }
    [Windows.Automation.AutomationProperties]::SetName($change, "$Name 바꾸기")
    $change.Add_Click({
            param($s, $e)
            $t = $s.Tag; $picked = [string](& $script:pickFolder "$($t.Name) 고르기" $t.Path.Text)
            if ($picked) { & $t.OnPick $picked; $t.Path.Text = $t.Path.ToolTip = $picked }
        })
    New-WtValueLine $path @($change)
}

function New-WtHoursSection {
    $work = New-WtWorkHoursForm
    @{ Body = @($work.Root) }
}

function New-WtSettingsPage {
    $page = New-WtTabbedPage '설정' @(
        @{ Name = '일반'; Icon = 0xE9E9; Build = { New-WtGeneralSection } }
        @{ Name = '알림'; Icon = 0xEA8F; Build = { New-WtNoticeSection } }
        @{ Name = '업무시간'; Icon = 0xE823; Build = { New-WtHoursSection } }
        @{ Name = '휴무일'; Icon = 0xE8BF; Build = { New-WtHolidaySection } }
        @{ Name = '기능'; Icon = 0xE8A9; Build = { New-WtFeatureSection } }
        @{ Name = '데이터'; Icon = 0xEDA2; Build = { New-WtDataSection } })
    $script:settingsRoot = $page
    $page
}

# ---- 휴무일: 공휴일 자동 채우기 · 해마다 목록 · 더하기 · 이름 바꾸기 · 지우기 (저장은 core\Calendar.psm1)
$script:holidayUi = $null
$script:holidayKinds = [ordered]@{ public = '공휴일'; company = '회사 휴무'; personal = '개인 휴무' }

function New-WtHolidaySection {
    $auto = [Windows.Controls.CheckBox]::new(); Set-WtStyle $auto 'Check'
    $auto.Content = '자동으로 넣기'; $auto.IsChecked = [bool](Get-WtSetting 'holidays.auto')
    [Windows.Automation.AutomationProperties]::SetName($auto, '공휴일 자동으로 넣기')
    $auto.Add_Click({ param($s, $e) Set-WtSetting 'holidays.auto' ([bool]$s.IsChecked); Update-WtHolidayTable })
    $again = New-WtButton '다시 계산' -Kind Link -ToolTip '고른 해의 자동 공휴일을 계산대로 다시 넣습니다. 지운 자동 공휴일도 다시 들어옵니다.'
    $again.Add_Click({ Invoke-WtHolidayFill -Force; Update-WtHolidayTable })
    $line = New-WtStack Horizontal 8
    foreach ($child in $again, $auto) { $child.VerticalAlignment = 'Center'; [void](Add-WtChild $line $child) }
    $bar = [Windows.Controls.DockPanel]::new(); Set-WtStyle $bar 'Holiday.Bar'
    $add = New-WtButton '휴무일 추가' -Icon 0xE710; $add.Add_Click({ Show-WtHolidayDialog })
    [Windows.Controls.DockPanel]::SetDock($add, 'Right'); [void]$bar.Children.Add($add)
    $nav = New-WtStack Horizontal 4; $nav.VerticalAlignment = 'Center'
    $yearText = New-WtText '' 'Holiday.Year'
    foreach ($step in -1, 0, 1) {
        if ($step -eq 0) { [void](Add-WtChild $nav $yearText); continue }
        $tip = if ($step -lt 0) { '이전 해' } else { '다음 해' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip); $b.Tag = $step
        $b.Add_Click({ param($s, $e) $script:holidayUi.Year += [int]$s.Tag; Update-WtHolidayTable })
        [void](Add-WtChild $nav $b)
    }
    [void]$bar.Children.Add($nav)
    $table = New-WtStack Vertical; Set-WtStyle $table 'Table.Simple'
    $script:holidayUi = @{ Year = [datetime]::Today.Year; YearText = $yearText; Table = $table }
    Update-WtHolidayTable
    @{ Body = @(
            (New-WtUtilityCard @(, (New-WtSettingRow '공휴일' $line '설 · 추석 · 대체공휴일을 포함합니다.')))
            (New-WtUtilityCard @($bar, $table))
        ) }
}

function Invoke-WtHolidayFill([switch]$Force) {
    try {
        $r = Update-WtAutoHolidays -Years @($script:holidayUi.Year) -Force:$Force
        if (-not $r.Success) { throw $r.Reason }
    } catch { Show-WtMessage "공휴일을 넣지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
}

function Update-WtHolidayTable {
    $ui = $script:holidayUi; if (-not $ui) { return }
    $ui.YearText.Text = "$($ui.Year)년"
    if ([bool](Get-WtSetting 'holidays.auto')) { try { [void](Update-WtAutoHolidays -Years @($ui.Year)) } catch { } }
    $table = $ui.Table; $table.Children.Clear()
    $data = Get-WtHolidayData
    if ($data.Error) { [void](Add-WtChild $table (New-WtText $data.Error 'T.Error')); return }
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Table.Head'
    $head.Child = New-WtHolidayRowGrid @('날짜', '이름', '종류', '넣은 곳') 'Table.HeadText'
    [void](Add-WtChild $table $head)
    $rows = @($data.Entries | Where-Object { $_.State -in 'ok', 'readonly' -and $_.Date -and $_.Date.Year -eq $ui.Year } | Sort-Object Date, Kind)
    foreach ($entry in $rows) {
        $origin = Get-WtField $entry.Item 'origin'
        $from = if (Test-WtRecordObject $origin) { [string](Get-WtField $origin 'from') } else { '' }
        $where = switch ($from) { 'auto' { '자동' } 'paste' { '붙여 넣기' } default { '직접' } }
        $kind = if ($script:holidayKinds.Contains($entry.Kind)) { $script:holidayKinds[$entry.Kind] } else { $entry.Kind }
        $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Table.Row'
        $row.Child = New-WtHolidayRowGrid @((Format-WtDate $entry.Date -Kind table -Year none), $entry.Name, $kind, $where) 'Table.Cell'   # 해는 표 위 해 이동 줄에 있다
        [Windows.Automation.AutomationProperties]::SetName($row, "$(Format-WtDate $entry.Date -Kind text) $($entry.Name) $kind")
        $row.Tag = $entry
        $menu = New-WtContextMenu
        foreach ($action in '이름 바꾸기', '지우기') {
            $item = [Windows.Controls.MenuItem]::new(); $item.Header = $action; $item.Tag = @{ Entry = $entry; Action = $action }
            $item.IsEnabled = $entry.State -eq 'ok'
            $item.Add_Click({ param($s, $e) if ($s.Tag.Action -eq '지우기') { Remove-WtHolidayEntry $s.Tag.Entry } else { Show-WtHolidayDialog -Entry $s.Tag.Entry } })
            [void]$menu.Items.Add($item)
        }
        $row.ContextMenu = $menu
        $row.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Delete' -and $s.Tag.State -eq 'ok') { Remove-WtHolidayEntry $s.Tag; $e.Handled = $true } elseif ($e.Key -eq 'F2' -and $s.Tag.State -eq 'ok') { Show-WtHolidayDialog -Entry $s.Tag; $e.Handled = $true } })
        [void](Add-WtChild $table $row)
    }
    if (-not $rows.Count) { [void](Add-WtChild $table (New-WtText '이 해에는 휴무일이 없습니다.' 'Table.Empty')) }
    Update-WtNavBadges
}
function New-WtHolidayRowGrid([string[]]$Values, [string]$Style) {
    $grid = [Windows.Controls.Grid]::new()
    $widths = @(110, -1, 110, 90)
    for ($i = 0; $i -lt $widths.Count; $i++) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        $column.Width = if ($widths[$i] -lt 0) { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new($widths[$i]) }
        $grid.ColumnDefinitions.Add($column)
        $text = New-WtText $Values[$i] $(if ($Style -eq 'Table.Cell' -and $i -in 2, 3) { 'Table.CellSub' } else { $Style })
        [Windows.Controls.Grid]::SetColumn($text, $i); [void]$grid.Children.Add($text)
    }
    $grid
}
function Remove-WtHolidayEntry($Entry) {
    try {
        $r = Set-WtHolidayDate (Get-WtHolidayData).Store $Entry.DateText $Entry.Kind -Enabled $false
        if (-not $r.Success) { throw $r.Reason }
    } catch { Show-WtMessage "휴무일을 지우지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtHolidayTable
}

function Show-WtHolidayDialog($Entry) {
    $dialog = New-WtModal $(if ($Entry) { '휴무일 이름 바꾸기' } else { '휴무일 추가' })
    $fields = @{}
    $today = [datetime]::Today
    $first = if ($script:holidayUi -and $script:holidayUi.Year -ne $today.Year) { [datetime]::new($script:holidayUi.Year, 1, 1) } else { $today }
    if (-not $Entry) {
        [void](Add-WtChild $dialog.Body (New-WtText '날짜' 'Setting.Label'))
        $range = New-WtStack Horizontal 8
        foreach ($key in 'From', 'To') {
            $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.Width = 140; $box.Text = ConvertTo-WtDateText $first
            [Windows.Automation.AutomationProperties]::SetName($box, $(if ($key -eq 'From') { '시작 날짜' } else { '끝 날짜' }))
            $fields[$key] = $box; [void](Add-WtChild $range $box)
            if ($key -eq 'From') { $dash = New-WtText '~' 'Schedule.RangeDash'; [void](Add-WtChild $range $dash) }
        }
        [void](Add-WtChild $dialog.Body $range)
    }
    [void](Add-WtChild $dialog.Body (New-WtText '이름' 'Setting.Label'))
    $name = [Windows.Controls.TextBox]::new(); Set-WtStyle $name 'Input'; $name.Text = if ($Entry) { $Entry.Name } else { '회사 휴무' }
    [Windows.Automation.AutomationProperties]::SetName($name, '이름'); $fields.Name = $name
    [void](Add-WtChild $dialog.Body $name)
    if (-not $Entry) {
        [void](Add-WtChild $dialog.Body (New-WtText '종류' 'Setting.Label'))
        $kind = [Windows.Controls.ComboBox]::new(); Set-WtStyle $kind 'Combo'
        foreach ($k in $script:holidayKinds.Keys) { [void]$kind.Items.Add($script:holidayKinds[$k]) }
        $kind.SelectedIndex = 1; [Windows.Automation.AutomationProperties]::SetName($kind, '종류'); $fields.Kind = $kind
        [void](Add-WtChild $dialog.Body $kind)
    }
    $ok = New-WtButton $(if ($Entry) { '바꾸기' } else { '추가' }) -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Fields = $fields; Entry = $Entry; Error = $dialog.Error }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({
        param($s, $e)
        $w = $s.Tag
        $reason = Save-WtHolidayDialog $w.Tag.Fields $w.Tag.Entry
        if ($reason) { $w.Tag.Error.Text = $reason; $w.Tag.Error.Visibility = 'Visible' } else { $w.DialogResult = $true }
    })
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) $f = $s.Tag.Fields; $target = if ($f.From) { $f.From } else { $f.Name }; [void]$target.Focus(); $target.SelectAll() })
    if ($dialog.Window.ShowDialog() -eq $true) { Update-WtHolidayTable }
}
function Save-WtHolidayDialog($Fields, $Entry) {
    $name = $Fields.Name.Text.Trim()
    if (-not $name) { return '이름을 입력하세요.' }
    try {
        if ($Entry) {
            $r = Set-WtHolidayDate (Get-WtHolidayData).Store $Entry.DateText $Entry.Kind -Name $name -Note $Entry.Note
            if (-not $r.Success) { return $r.Reason }
            return ''
        }
        $from = ConvertFrom-WtDateText $Fields.From.Text.Trim(); $to = ConvertFrom-WtDateText $Fields.To.Text.Trim()
        if (-not $from) { return '시작 날짜를 확인하세요. 예: 2026-12-31' }
        if (-not $to -or $to -lt $from) { return '끝 날짜를 확인하세요. 시작 날짜와 같거나 뒤여야 합니다.' }
        if (($to - $from).Days -gt 30) { return '한 번에 31일까지 넣을 수 있습니다.' }
        $kind = @($script:holidayKinds.Keys)[$Fields.Kind.SelectedIndex]
        $store = (Get-WtHolidayData).Store
        for ($d = $from; $d -le $to; $d = $d.AddDays(1)) {
            $r = Set-WtHolidayDate $store (ConvertTo-WtDateText $d) $kind -Name $name
            if (-not $r.Success) { return $r.Reason }
            $store = $r.Store
        }
        if ($script:holidayUi) { $script:holidayUi.Year = $from.Year }
        ''
    } catch { $_.Exception.Message }
}

# ---- 업무시간: 첫 설정과 일반 설정이 같은 입력 · 검사를 사용한다.
function Get-WtWorkFormHours($Form) {
    $hours = @{ 'work.days' = @($Form.Days | Where-Object IsChecked | ForEach-Object { [int]$_.Tag.Day }) }
    foreach ($k in $Form.Boxes.Keys) {
        $text = $Form.Boxes[$k].Text; $time = ConvertFrom-WtTimeInput $text
        $hours[$k] = if ($null -ne $time) { $time } else { $text }
    }
    $hours
}

function Update-WtWorkForm($Form, [switch]$Save) {
    if ($Form.Loading) { return $false }
    $hours = Get-WtWorkFormHours $Form
    $errors = Get-WtWorkHoursErrors $hours
    foreach ($k in $Form.Errors.Keys) {
        $message = if ($errors.Contains($k)) { [string]$errors[$k] } else { '' }
        $Form.Errors[$k].Text = $message
        $Form.Errors[$k].Visibility = if ($message) { 'Visible' } else { 'Collapsed' }
        if ($Form.Boxes.ContainsKey($k)) {
            $box = $Form.Boxes[$k]
            $binding = $box.GetBindingExpression([Windows.FrameworkElement]::DataContextProperty)
            if ($message) {
                $errorInfo = [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $binding, $message, $null)
                [Windows.Controls.Validation]::MarkInvalid($binding, $errorInfo)
            } else { [Windows.Controls.Validation]::ClearInvalid($binding) }
        }
    }
    Update-WtHalfDayHint $Form $hours $errors
    if ($errors.Count) { return $false }
    if ($Save) { Set-WtWorkHours $hours -From $Form.From }
    $true
}

function Update-WtHalfDayHint($Form, [hashtable]$Hours, $Errors) {
    if (-not $Form.HalfHint) { return }
    if (@($Errors.Keys | Where-Object { $_ -cne 'work.days' }).Count) { $Form.HalfHint.Text = ''; return }
    $split = Get-WtHalfDaySplit $Hours
    $auto = if ($Hours['work.halfDay']) { '' } else { ' (자동)' }
    $Form.HalfHint.Text = "오전 반차 $($Hours['work.start']) ~ $split · 오후 반차 $split ~ $($Hours['work.end'])$auto"
}

function Reset-WtWorkForm($Form) {
    $Form.Loading = $true
    try {
        $hours = if ($Form.FirstSetup) { Get-WtWorkHours -Defaults } else { Get-WtWorkHours -From $Form.From }
        if ($null -eq $hours) { $Form.From = ''; $hours = Get-WtWorkHours -From '' }
        foreach ($cb in $Form.Days) { $cb.IsChecked = $hours['work.days'] -contains $cb.Tag.Day }
        foreach ($k in $Form.Boxes.Keys) { $Form.Boxes[$k].Text = $hours[$k] }
    } finally { $Form.Loading = $false }
    [void](Update-WtWorkForm $Form)
}

# ---- 업무시간 기간(설계 15.1): 적용 기간 고르기 · 새 기간 · 기간 지우기
function Get-WtWorkPeriodChoices {
    $periods = @(Get-WtWorkPeriods)
    $current = [string](Get-WtWorkHours)['work.from']
    $froms = @('') + @($periods | ForEach-Object { $_.From })
    for ($i = 0; $i -lt $froms.Count; $i++) {
        $label = if ($froms[$i]) { "$($froms[$i])부터" } else { '처음부터' }
        if ($i + 1 -lt $froms.Count) { $label += ' ~ ' + (ConvertTo-WtDateText (ConvertFrom-WtDateText $froms[$i + 1]).AddDays(-1)) }
        if ($froms[$i] -ceq $current) { $label += ' · 지금' }
        [pscustomobject]@{ From = $froms[$i]; Label = $label }
    }
}

function Update-WtWorkPeriodPicker($Form, [string]$From) {
    if (-not $Form.Periods) { return }
    $choices = @(Get-WtWorkPeriodChoices)
    if ($From -cnotin @($choices | ForEach-Object { $_.From })) { $From = [string](Get-WtWorkHours)['work.from'] }
    $Form.Loading = $true
    try {
        $Form.Periods.Items.Clear(); $Form.PeriodFroms = @($choices | ForEach-Object { $_.From })
        foreach ($c in $choices) { [void]$Form.Periods.Items.Add($c.Label) }
        $Form.Periods.SelectedIndex = [array]::IndexOf($Form.PeriodFroms, $From)
    } finally { $Form.Loading = $false }
    $Form.From = $From
    $Form.RemovePeriod.Visibility = if ($From) { 'Visible' } else { 'Collapsed' }
    Reset-WtWorkForm $Form
}

function Show-WtWorkPeriodDialog($Form) {
    $dialog = New-WtModal '새 업무시간 기간'
    [void](Add-WtChild $dialog.Body (New-WtText '적용 시작일' 'Setting.Label'))
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.Width = 160; $box.HorizontalAlignment = 'Left'
    $box.Text = ConvertTo-WtDateText ([datetime]::Today); [Windows.Automation.AutomationProperties]::SetName($box, '적용 시작일')
    [void](Add-WtChild $dialog.Body $box)
    [void](Add-WtChild $dialog.Body (New-WtText '그날부터 새 규칙을 씁니다. 처음 값은 그날 쓰던 규칙을 복사하니 아래에서 고치세요.' 'T.Sub'))
    $ok = New-WtButton '추가' -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Box = $box; Error = $dialog.Error; From = '' }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({
        param($s, $e)
        $w = $s.Tag; $from = $w.Tag.Box.Text.Trim()
        try { Add-WtWorkPeriod $from; $w.Tag.From = $from; $w.DialogResult = $true }
        catch { $w.Tag.Error.Text = $_.Exception.Message; $w.Tag.Error.Visibility = 'Visible' }
    })
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Box.Focus(); $s.Tag.Box.SelectAll() })
    if ($dialog.Window.ShowDialog() -eq $true) { Update-WtWorkPeriodPicker $Form $dialog.Window.Tag.From }
}

function Remove-WtWorkPeriodChoice($Form) {
    if (-not $Form.From) { return }
    if (-not (Confirm-WtYesNo "$(Format-WtDate $Form.From -Kind text -Year auto)부터의 업무시간 기간을 지울까요?`n그 기간의 날은 앞 기간의 규칙으로 계산합니다.")) { return }
    try { Remove-WtWorkPeriod $Form.From } catch { Show-WtMessage "기간을 지우지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtWorkPeriodPicker $Form ''
}

function New-WtWorkHoursForm([switch]$FirstSetup) {
    $col = New-WtStack Vertical
    $form = @{ Root = $col; Boxes = @{}; Errors = @{}; Days = @(); FirstSetup = [bool]$FirstSetup; Loading = $true; Start = $null
        From = ''; Periods = $null; PeriodFroms = @(); RemovePeriod = $null; HalfHint = $null }
    if ($FirstSetup) { [Windows.Controls.Grid]::SetIsSharedSizeScope($col, $true) } else {
        Set-WtStyle $col 'Util.Body'
        $periodRow = New-WtStack Horizontal 8
        $picker = [Windows.Controls.ComboBox]::new(); Set-WtStyle $picker 'Combo'; $picker.Width = 240; $picker.Tag = $form
        [Windows.Automation.AutomationProperties]::SetName($picker, '적용 기간')
        [Windows.Automation.AutomationProperties]::SetAutomationId($picker, 'Settings-WorkPeriod')
        $picker.Add_SelectionChanged({
                param($s, $e)
                $f = $s.Tag
                if ($f.Loading -or $s.SelectedIndex -lt 0) { return }
                $f.From = $f.PeriodFroms[$s.SelectedIndex]
                $f.RemovePeriod.Visibility = if ($f.From) { 'Visible' } else { 'Collapsed' }
                Reset-WtWorkForm $f
            })
        $add = New-WtButton '새 기간'; $add.Tag = $form; $add.Add_Click({ param($s, $e) Show-WtWorkPeriodDialog $s.Tag })
        $remove = New-WtButton '기간 지우기' -Kind Danger; $remove.Tag = $form; $remove.Add_Click({ param($s, $e) Remove-WtWorkPeriodChoice $s.Tag })
        $form.Periods = $picker; $form.RemovePeriod = $remove
        foreach ($c in $picker, $add, $remove) { [void](Add-WtChild $periodRow $c) }
        [void]$col.Children.Add((New-WtUtilityCard @(, (New-WtSettingRow '적용 기간' $periodRow))))
    }
    $rows = [Collections.Generic.List[object]]::new()
    $daysRow = New-WtStack Horizontal
    $dayNames = @('월', '화', '수', '목', '금', '토', '일')
    for ($n = 1; $n -le 7; $n++) {
        $cb = [Windows.Controls.CheckBox]::new(); Set-WtStyle $cb 'Setting.Day'
        $cb.Content = $dayNames[$n - 1]; $cb.ToolTip = "$($dayNames[$n - 1])요일"
        if ($n -eq 1) { $cb.Margin = '0' }
        [Windows.Automation.AutomationProperties]::SetName($cb, "$($dayNames[$n - 1])요일 근무")
        $cb.Tag = @{ Form = $form; Day = $n }
        $cb.Add_Click({ param($s, $e) [void](Update-WtWorkForm $s.Tag.Form -Save:(-not $s.Tag.Form.FirstSetup)) })
        $form.Days += $cb
        [void]$daysRow.Children.Add($cb)
    }
    $rows.Add(@('요일', (Add-WtWorkErrors $form $daysRow @('work.days'))))
    foreach ($pair in @(@('업무', 'work.start', '시작 시각', 'work.end', '끝 시각'), @('점심', 'work.lunchStart', '점심 시작 시각', 'work.lunchEnd', '점심 끝 시각'))) {
        $line = New-WtStack Horizontal 8
        [void](Add-WtChild $line (New-WtWorkTimeBox $form $pair[1] $pair[2]))
        $dash = New-WtText '~' 'Schedule.RangeDash'; [void](Add-WtChild $line $dash)
        [void](Add-WtChild $line (New-WtWorkTimeBox $form $pair[3] $pair[4]))
        $rows.Add(@($pair[0], (Add-WtWorkErrors $form $line @($pair[1], $pair[3]))))
    }
    if (-not $FirstSetup) {
        $line = New-WtStack Horizontal 12
        $form.HalfHint = New-WtText '' 'T.CaptionMuted'; $form.HalfHint.VerticalAlignment = 'Center'
        [void](Add-WtChild $line $form.HalfHint); [void](Add-WtChild $line (New-WtWorkTimeBox $form 'work.halfDay' '반차 나누는 시각'))
        $rows.Add(@('반차 나누는 시각', (Add-WtWorkErrors $form $line @('work.halfDay'))))
        [void]$col.Children.Add((New-WtUtilityGroup '일하는 시간'))
        [void]$col.Children.Add((New-WtUtilityCard @($rows | ForEach-Object { New-WtSettingRow $_[0] $_[1] })))
    } else {
        foreach ($row in $rows) { [void]$col.Children.Add((New-WtSettingRow $row[0] $row[1] -Setup)) }
        $start = New-WtButton '시작' -Kind Primary
        $start.HorizontalAlignment = 'Left'
        $start.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
        $start.Tag = $form
        $start.Add_Click({ param($s, $e) if (Update-WtWorkForm $s.Tag -Save) { [void](Close-WtFirstWorkSetup) } })
        $form.Start = $start
        [void]$col.Children.Add($start)
    }
    $col.Tag = $form
    $col.Add_Loaded({ param($s, $e) if ($s.Tag.Periods) { Update-WtWorkPeriodPicker $s.Tag $s.Tag.From } else { Reset-WtWorkForm $s.Tag } })
    if ($form.Periods) { Update-WtWorkPeriodPicker $form '' } else { Reset-WtWorkForm $form }
    $form
}
function New-WtWorkTimeBox($Form, [string]$Key, [string]$Name) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Setting.Time'
    [Windows.Automation.AutomationProperties]::SetName($box, $Name)
    $box.Tag = $Form
    $binding = [Windows.Data.Binding]::new()
    $binding.Source = [pscustomobject]@{ Field = $Key }
    [void]$box.SetBinding([Windows.FrameworkElement]::DataContextProperty, $binding)
    $box.Add_TextChanged({ param($s, $e) [void](Update-WtWorkForm $s.Tag) })
    Register-WtTimeInput $box   # 떠날 때 0900 → 09:00 (아래 저장보다 먼저)
    $box.Add_LostKeyboardFocus({ param($s, $e) if (-not $s.Tag.FirstSetup) { [void](Update-WtWorkForm $s.Tag -Save) } })
    $box.Add_KeyDown({
            param($s, $e)
            if ($e.Key -eq 'Return' -and -not $s.Tag.FirstSetup) { Update-WtTimeInput $s; [void](Update-WtWorkForm $s.Tag -Save); $e.Handled = $true }
        })
    $Form.Boxes[$Key] = $box
    $box
}
function Add-WtWorkErrors($Form, $Control, [string[]]$Keys) {
    $group = New-WtStack Vertical 4
    if (-not $Form.FirstSetup) { $Control.HorizontalAlignment = 'Right' }
    [void](Add-WtChild $group $Control)
    foreach ($key in $Keys) {
        $text = New-WtText '' 'T.Error'; $text.Visibility = 'Collapsed'
        if (-not $Form.FirstSetup) { $text.HorizontalAlignment = 'Right' }
        [Windows.Automation.AutomationProperties]::SetLiveSetting($text, 'Polite')
        $Form.Errors[$key] = $text
        [void](Add-WtChild $group $text)
    }
    $group
}

function Show-WtFirstWorkSetup($Window, [string]$HomePage) {
    if ($script:firstWorkSetup -or -not (Test-WtWorkSetupRequired)) { return }
    $page = New-WtPage
    $card = New-WtCard
    Set-WtStyle $card 'Setup.Card'
    $page.Root.Content = $card
    $card.Child = $page.Panel
    $close = New-WtButton -Kind Icon -Icon 0xE711 -ToolTip '닫기 (Esc)'
    [Windows.Automation.AutomationProperties]::SetName($close, '업무시간 닫기')
    $close.Add_Click({ [void](Close-WtFirstWorkSetup -UseDefaults) })
    $heading = New-WtPageHeader '업무시간' -Right $close
    $heading.Margin = [Windows.Thickness]::new(0, 0, 0, 16)
    [void](Add-WtChild $page.Panel $heading)
    $form = New-WtWorkHoursForm -FirstSetup
    [void](Add-WtChild $page.Panel $form.Root)
    $overlay = [Windows.Controls.Border]::new()
    Set-WtResource $overlay Background 'B.Bg.Canvas'
    $overlay.Child = $page.Root
    [Windows.Controls.Grid]::SetRow($overlay, 1)
    $grid = $Window.Content.Child
    $actions = @(foreach ($name in 'CaptureButton','HelpButton','SettingsButton') {
        $button = $Window.FindName($name)
        if ($button) { @{ Button = $button; Enabled = $button.IsEnabled }; $button.IsEnabled = $false }
    })
    $script:firstWorkSetup = @{ Window = $Window; Grid = $grid; Overlay = $overlay; Form = $form; Home = $HomePage; Actions = $actions }
    [void]$grid.Children.Add($overlay)
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($overlay, 'Cycle')
    [void]$form.Boxes['work.start'].Focus()
}

function Close-WtFirstWorkSetup([switch]$UseDefaults) {
    if (-not $script:firstWorkSetup) { return $false }
    if ($UseDefaults) {
        Set-WtWorkHours (Get-WtWorkHours -Defaults)
    }
    $setup = $script:firstWorkSetup
    [void]$setup.Grid.Children.Remove($setup.Overlay)
    foreach ($action in $setup.Actions) { $action.Button.IsEnabled = $action.Enabled }
    $script:firstWorkSetup = $null
    Select-WtPage $setup.Home
    $true
}

function Invoke-WtWorkSetupKey($Event) {
    if (-not $script:firstWorkSetup) { return $false }
    if ($Event.Key -eq 'Escape') { [void](Close-WtFirstWorkSetup -UseDefaults); $Event.Handled = $true; return $true }
    $ctrl = [Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Control
    if ($Event.Key -in 'F1', 'F11' -or ($ctrl -and ($Event.Key -in 'B', 'OemComma' -or ($Event.Key -ge 'D1' -and $Event.Key -le 'D9')))) {
        $Event.Handled = $true
        return $true
    }
    $false
}

# ---- 도움말
function New-WtKeyCaps([string]$Keys) {
    $wrap = [Windows.Controls.WrapPanel]::new(); $wrap.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($wrap, $Keys)
    $first = $true
    foreach ($one in [regex]::Split($Keys, ' (?:/|·) ')) {
        if (-not $first) { [void]$wrap.Children.Add((New-WtText '또는' 'Key.Or')) }
        $first = $false
        foreach ($part in (Split-WtKeyText $one)) {
            if ($part -in '~', '→') { $text = New-WtText $part 'Key.Or'; $text.Margin = '0,0,4,0'; [void]$wrap.Children.Add($text); continue }
            $cap = [Windows.Controls.Border]::new(); Set-WtStyle $cap 'Key.Cap'
            $cap.Child = New-WtText $(if ($part -ceq ',') { ', 쉼표' } else { $part }) 'Key.Text'
            [void]$wrap.Children.Add($cap)
        }
    }
    $wrap
}
function Split-WtKeyText([string]$Text) {
    foreach ($part in [regex]::Split($Text.Trim(), ' \+ ')) {
        if ($part -match '^(.+) ~ (.+)$') { $Matches[1]; '~'; $Matches[2]; continue }
        if ($part -match '^\S.* → \S') { $n = 0; foreach ($step in $part -split ' → ') { if ($n++) { '→' }; $step }; continue }
        while ($part -match '^(Ctrl|Alt|Shift)\+(.+)$') { $Matches[1]; $part = $Matches[2] }
        $part
    }
}

function Get-WtShortcutGroup($Addon) {
    try { $shortcuts = @(Get-WtAddonShortcuts $Addon) } catch { return [pscustomobject]@{ Id = $Addon.Id; Title = [string]$Addon.Title; Rows = @(); Error = $_.Exception.Message } }
    $rows = @(foreach ($s in $shortcuts) {
            if (@($s).Count -lt 2) { continue }
            [pscustomobject]@{ Key = [string]$s[0]; What = [string]$s[1]; Topic = $(if (@($s).Count -gt 2) { [string]$s[2] } else { '' }) }
        })
    $topics = [Collections.Generic.List[string]]::new()
    foreach ($r in $rows) { if (-not $topics.Contains($r.Topic)) { $topics.Add($r.Topic) } }
    [pscustomobject]@{ Id = $Addon.Id; Title = [string]$Addon.Title; Error = ''; Rows = @(foreach ($t in $topics) { $rows | Where-Object { $_.Topic -ceq $t } }) }
}

$script:keyUi = $null
$script:commonTab = '공통 · 전역'
function New-WtKeySection($Root) {
    $addons = @(Get-WtAddon | Where-Object {
        $_.Lazy -or $_.Shortcuts.Count -or @(Get-WtPart -Parent $_.Id | Where-Object { $_.Lazy -or $_.Shortcuts.Count }).Count
    })
    $body = New-WtStack; Set-WtStyle $body 'Util.Body'
    $tabs = New-WtUtilityTabs (@(, @('*', $script:commonTab)) + @($addons | ForEach-Object { , @($_.Id, $_.Title) })) '*' 'WtHelpKeys' { param($id) $script:keyUi.Selected = $id; $script:keyUi.Search.Clear(); Update-WtKeyList -Top }
    $search = New-WtSearchBox '키 · 하는 일 찾기'
    $search.Root.Width = 280
    $search.Box.ToolTip = '모든 탭에서 찾습니다. (Ctrl+F)'
    [Windows.Automation.AutomationProperties]::SetName($search.Box, '단축키 찾기')
    $timer = New-WtPollTimer { $script:keyUi.Timer.Stop(); Update-WtKeyList -Top }
    $timer.Interval = [TimeSpan]::FromMilliseconds(120)
    $script:keyUi = @{ Addons = $addons; Body = $body; Tabs = $tabs; Search = $search.Box; Selected = '*'; Groups = @{}; Timer = $timer }
    $search.Box.Add_TextChanged({ $script:keyUi.Timer.Stop(); $script:keyUi.Timer.Start() })
    $search.Box.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Escape' -and $s.Text) { $s.Clear(); $script:keyUi.Timer.Stop(); Update-WtKeyList; $e.Handled = $true } })
    $Root.Tag.Find = $search.Box
    Update-WtKeyList
    @{ Right = $search.Root; Tabs = $tabs.Root; Body = $body }
}
function Get-WtCommonKeyGroups {
    $capture = Get-WtQuickCapture
    $global = @(, @('Ctrl + Alt + W', 'WorkTool 열기 · 숨기기'))
    if ($capture -and $capture.QuickCapture.Key) { $global += , @($capture.QuickCapture.Key, $capture.QuickCapture.Name) }
    $common = @()
    if ($capture) { $common += , @('Ctrl + Shift + M', $capture.QuickCapture.Name) }
    $common += @('Ctrl + 1 ~ 9', '메뉴 순서대로 화면 이동'), @('Ctrl + Shift + B', '사이드바 접기 · 펼치기'), @('F1', '도움말'), @('Ctrl + ,', '설정'), @('F11', '전체 화면 (Esc로 나가기)')
    @{ Title = '전역 바로 가기 키'; Icon = 0xE774; Badge = '다른 앱에서도'; On = $true; Link = $true; Word = '전역'; Rows = @($global | ForEach-Object { [pscustomobject]@{ Key = $_[0]; What = $_[1]; Topic = '' } }) }
    @{ Title = '앱 공통'; Icon = 0xE737; Badge = 'WorkTool 창에서'; Word = '공통'; Rows = @($common | ForEach-Object { [pscustomobject]@{ Key = $_[0]; What = $_[1]; Topic = '' } }) }
}
function Test-WtKeyHit($Row, [string]$Word, [string]$Query) {
    if (-not $Query) { return $true }
    "$($Row.Key) $($Row.Key.Replace(' ', '')) $($Row.What) $($Row.Topic) $Word".Contains($Query, [StringComparison]::OrdinalIgnoreCase)
}
function Update-WtKeyList([switch]$Top) {
    $ui = $script:keyUi; $query = $ui.Search.Text.Trim()
    $ui.Body.Children.Clear()
    if ($Top -and $ui.Body.Parent -is [Windows.Controls.ScrollViewer]) { $ui.Body.Parent.ScrollToTop() }
    $counts = @{ '*' = 0 }
    if ($query -or $ui.Selected -ceq '*') {
        foreach ($group in (Get-WtCommonKeyGroups)) {
            $rows = @($group.Rows | Where-Object { Test-WtKeyHit $_ $group.Word $query }); $counts['*'] += $rows.Count
            if ($rows.Count) { [void]$ui.Body.Children.Add((New-WtKeyCard $group.Title $rows $query $group)) }
        }
    }
    foreach ($addon in $ui.Addons) {
        if (-not $query -and $ui.Selected -cne $addon.Id) { continue }
        if (-not $ui.Groups.ContainsKey($addon.Id)) { $ui.Groups[$addon.Id] = Get-WtShortcutGroup $addon }
        $group = $ui.Groups[$addon.Id]; $counts[$addon.Id] = 0
        if ($group.Error) { $card = New-WtUtilityCard @(); [void]$card.Child.Children.Add((New-WtKeyNote "$($group.Title) 단축키를 읽지 못했습니다. $($group.Error)")); [void]$ui.Body.Children.Add($card); continue }
        $rows = @($group.Rows | Where-Object { Test-WtKeyHit $_ $group.Title $query }); $counts[$addon.Id] = $rows.Count
        foreach ($topic in @($rows | ForEach-Object Topic | Select-Object -Unique)) {
            $title = if ($query) { $group.Title + $(if ($topic) { " › $topic" }) } elseif ($topic) { $topic } else { $group.Title }
            [void]$ui.Body.Children.Add((New-WtKeyCard $title @($rows | Where-Object { $_.Topic -ceq $topic }) $query))
        }
    }
    if (-not $ui.Body.Children.Count) {
        $card = New-WtUtilityCard @(); [void]$card.Child.Children.Add((New-WtKeyNote $(if ($query) { '찾은 단축키가 없습니다.' } else { '단축키가 없습니다.' }))); [void]$ui.Body.Children.Add($card)
    }
    foreach ($id in $ui.Tabs.Buttons.Keys) {
        $button = $ui.Tabs.Buttons[$id]
        $button.IsChecked = -not $query -and $id -ceq $ui.Selected
        $button.Resources['Util.Count'] = if ($query) { [string]$counts[$id] } else { '' }
        $button.IsEnabled = -not $query -or $counts[$id] -gt 0
    }
}
function New-WtKeyNote([string]$Text) { $note = New-WtText $Text 'T.Sub'; $note.Margin = '20,24'; $note }
function New-WtUtilityCardHead([string]$Title, $Look) {
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Util.CardHead'
    $dock = [Windows.Controls.DockPanel]::new(); $head.Child = $dock
    if ($Look.Link) {
        $link = New-WtButton '만드는 법'; Set-WtStyle $link 'Checklist.ActionLink'; $link.Add_Click({ Select-WtPageTab $script:helpRoot '정보' })
        [Windows.Controls.DockPanel]::SetDock($link, 'Right'); [void]$dock.Children.Add($link)
    }
    $line = New-WtStack Horizontal 8; $line.VerticalAlignment = 'Center'
    if ($Look.Icon) { $icon = New-WtIcon $Look.Icon; Set-WtStyle $icon 'T.NavIcon'; [void](Add-WtChild $line $icon) }
    $name = New-WtText $Title 'T.Strong'; $name.VerticalAlignment = 'Center'; [void](Add-WtChild $line $name)
    if ($Look.Badge) {
        $badge = [Windows.Controls.Border]::new(); Set-WtStyle $badge $(if ($Look.On) { 'Util.Badge.On' } else { 'Util.Badge' })
        $label = New-WtText $Look.Badge 'T.Sub'; $label.VerticalAlignment = 'Center'; if ($Look.On) { Set-WtResource $label Foreground 'B.Text.Primary' }
        $badge.Child = $label; [void]$line.Children.Add($badge)
    }
    [void]$dock.Children.Add($line)
    $head
}
function New-WtKeyCard([string]$Title, [object[]]$Rows, [string]$Query, $Look) {
    $card = New-WtUtilityCard @((New-WtUtilityCardHead $Title $Look))
    $first = $true
    foreach ($r in $Rows) {
        $row = [Windows.Controls.Border]::new(); Set-WtStyle $row $(if ($first) { 'Key.RowFirst' } else { 'Key.Row' }); $first = $false
        $grid = [Windows.Controls.Grid]::new()
        $keys = [Windows.Controls.ColumnDefinition]::new(); $keys.Width = [Windows.GridLength]::new(232); $grid.ColumnDefinitions.Add($keys); $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
        [void]$grid.Children.Add((New-WtKeyCaps $r.Key))
        $what = New-WtText '' 'T.Body'; $what.VerticalAlignment = 'Center'; [Windows.Controls.Grid]::SetColumn($what, 1)
        $at = if ($Query) { $r.What.IndexOf($Query, [StringComparison]::OrdinalIgnoreCase) } else { -1 }
        if ($at -lt 0) { $what.Text = $r.What } else {
            $what.Inlines.Add($r.What.Substring(0, $at))
            $hit = [Windows.Documents.Run]::new($r.What.Substring($at, $Query.Length)); $hit.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty, 'Key.Hit'); $what.Inlines.Add($hit)
            $what.Inlines.Add($r.What.Substring($at + $Query.Length))
        }
        [void]$grid.Children.Add($what); $row.Child = $grid; [void]$card.Child.Children.Add($row)
    }
    $card
}

# ---- 도움말 → 탭 안내: 켜진 탭이 등록한 글(Help)과 카드(HelpCard)
function New-WtAddonHelpSection {
    $cards = foreach ($a in @(Get-WtAddon)) {
        $body = New-WtStack Vertical 4; $body.Margin = '20,12'
        try {
            foreach ($line in @(Get-WtAddonHelp $a)) { [void](Add-WtChild $body (New-WtText $line 'T.Body')) }
            if ($a.HelpCard) {
                foreach ($el in @(& $a.HelpCard)) { if ($el -is [Windows.UIElement]) { [void](Add-WtChild $body $el) } }
            }
        } catch {
            [void](Add-WtChild $body (New-WtText "$($a.Title) 도움말을 만들지 못했습니다: $($_.Exception.Message)" 'T.Sub'))
        }
        if ($body.Children.Count) { New-WtUtilityCard @((New-WtUtilityCardHead $a.Title @{ Icon = $a.Icon }), $body) }
    }
    @{ Body = @($cards) }
}

# ---- 도움말 → 정보
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다(사용자 클립보드를 건드리지 않게)
function Get-WtAppVersion { if ($script:appVersion) { "버전 $($script:appVersion)" } else { '개발 원본' } }

function New-WtInfoRow($Name, [string]$Text, $Button, [switch]$First) {
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row $(if ($First) { 'Setting.RowFirst' } else { 'Setting.Row' })
    $grid = [Windows.Controls.Grid]::new(); $row.Child = $grid
    foreach ($width in 200, 0, -1) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        $column.Width = if ($width -gt 0) { [Windows.GridLength]::new($width) } elseif ($width) { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new(1, 'Star') }
        $grid.ColumnDefinitions.Add($column)
    }
    $path = [Windows.Controls.Border]::new(); Set-WtStyle $path 'Info.Path'; $path.Child = New-WtText $Text 'Info.PathText'; $path.Margin = '0,0,16,0'
    $Name.VerticalAlignment = 'Center'
    [Windows.Controls.Grid]::SetColumn($path, 1); [Windows.Controls.Grid]::SetColumn($Button, 2)
    foreach ($element in $Name, $path, $Button) { [void]$grid.Children.Add($element) }
    $row
}
function New-WtCopyButton([string]$Text, [string]$Name, [string]$ToolTip) {
    $copy = New-WtButton '복사' -Icon 0xE8C8 -ToolTip $ToolTip
    $copy.MinWidth = 92; $copy.VerticalAlignment = 'Center'
    $copy.Tag = @{ Text = $Text; Timer = $null }
    [Windows.Automation.AutomationProperties]::SetName($copy, $Name)
    $copy.Add_Click({ param($s, $e) Copy-WtLaunchTarget $s })
    $copy
}
<#
「바로 가기 키」 묶음: 바탕 화면 바로 가기에 붙여 넣을 「대상」 글 · [복사]와 만드는 법.
보이기(코어)와, 빠른 적기를 등록한 켜진 탭이 있으면 그 줄. 앱은 바로 가기를 만들거나 단축키를 등록하지 않는다
(사용자가 Windows 기본 「바로 가기 키」를 직접 단다). 대상 글은 Get-WtLaunchTarget(core\Shell.psm1)이 만든다
#>
function New-WtLaunchKeyCards {
    $items = @(@{ Label = 'WorkTool 열기 · 숨기기'; Key = 'Ctrl + Alt + W'; Target = (Get-WtLaunchTarget) })
    $capture = Get-WtQuickCapture
    if ($capture) { $items += @{ Label = $capture.QuickCapture.Name; Key = $capture.QuickCapture.Key; Target = (Get-WtLaunchTarget -QuickCapture) } }
    if (-not $items[0].Target) { return }
    $slow = $false; $long = $false; $rows = @()
    foreach ($item in $items) {
        if (-not $item.Target) { continue }
        if (-not $item.Target.Fast) { $slow = $true }
        if ($item.Target.TooLong) { $long = $true }
        $name = New-WtStack Vertical 4; [void](Add-WtChild $name (New-WtText $item.Label 'T.Body'))
        if ($item.Key) { [void](Add-WtChild $name (New-WtKeyCaps $item.Key)) }
        $rows += New-WtInfoRow $name $item.Target.Text (New-WtCopyButton $item.Target.Text "$($item.Label) 대상 복사" '대상 글을 복사합니다.') -First:(-not $rows.Count)
    }
    $iconPath = if (Get-Command Get-WtShortcutIconPath -ErrorAction Ignore) { Get-WtShortcutIconPath } else { $null }
    if ($iconPath) { $rows += New-WtInfoRow (New-WtText '바로 가기 아이콘' 'T.Body') $iconPath (New-WtCopyButton $iconPath '바로 가기 아이콘 경로 복사' '아이콘 파일 경로를 복사합니다.') }
    New-WtUtilityGroup '바로 가기 키'
    New-WtUtilityCard $rows

    $steps = @(
        , @('바로 가기 만들기', '바탕 화면 빈 곳 우클릭 → 새로 만들기 → 바로 가기')
        , @('대상 붙여 넣기', '「항목 위치」에 위 대상을 넣고 다음 → 이름 → 마침')
        , @('키 지정', '속성 → 「바로 가기 키」 칸에서 권하는 키 누르기')
        , @('실행을 최소화로', '「실행」 → 「최소화」로 콘솔 창을 가립니다')
        if ($iconPath) { , @('아이콘 바꾸기', '「아이콘 변경」 → 「찾아보기」에 위 아이콘 경로 넣기') }
        , @('확인 누르기', '바로 가기는 바탕 화면이나 시작 메뉴에 두세요'))
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 3; $grid.Margin = '20,16,-4,0'
    $n = 0
    foreach ($step in $steps) {
        $n++
        $line = [Windows.Controls.DockPanel]::new(); $line.Margin = '0,0,24,16'
        $circle = [Windows.Controls.Border]::new(); Set-WtStyle $circle 'Info.Number'; $circle.Child = New-WtText ([string]$n) 'Info.NumberText'
        [Windows.Controls.DockPanel]::SetDock($circle, 'Left'); [void]$line.Children.Add($circle)
        $text = New-WtStack Vertical 2; $text.Margin = '10,2,0,0'
        [void](Add-WtChild $text (New-WtText $step[0] 'T.Body')); [void](Add-WtChild $text (New-WtText $step[1] 'T.Sub'))
        [void]$line.Children.Add($text); [void]$grid.Children.Add($line)
    }
    $grid.Add_SizeChanged({ param($s, $e) $columns = if ($e.NewSize.Width -lt 852) { 2 } else { 3 }; if ($s.Columns -ne $columns) { $s.Columns = $columns } })
    $notes = New-WtStack Vertical 4; $notes.Margin = '20,0,20,16'
    if ($long) { [void](Add-WtChild $notes (New-WtText '대상이 260자를 넘어 바로 가기에 다 들어가지 않습니다. 앱 폴더를 더 짧은 경로로 옮기세요.' 'T.Error')) }
    if ($slow) { [void](Add-WtChild $notes (New-WtText '같은 폴더에 worktool.zip의 Start-WorkTool-Launcher.ps1을 두면 키를 누른 뒤 더 빨리 뜹니다.' 'T.Sub')) }
    New-WtUtilityGroup '만드는 법'
    New-WtUtilityCard @(@($grid) + $(if ($notes.Children.Count) { $notes }))
}

function Copy-WtLaunchTarget($Button) {
    try { & $script:setClipboard ([string]$Button.Tag.Text) }
    catch { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
    $Button.Content = New-WtButtonContent '복사함' 0xE73E
    if (-not $Button.Tag.Timer) {
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromSeconds(2)
        $timer.Tag = $Button
        $timer.Add_Tick({ param($s, $e) $s.Stop(); $s.Tag.Content = New-WtButtonContent '복사' 0xE8C8 })
        $Button.Tag.Timer = $timer
    }
    $Button.Tag.Timer.Stop(); $Button.Tag.Timer.Start()
}

function New-WtInfoSection {
    $about = [Windows.Controls.Border]::new(); Set-WtStyle $about 'Setting.RowFirst'; $about.Padding = '20,16'
    $line = New-WtStack Horizontal 16; $about.Child = $line
    $logo = [Windows.Controls.Border]::new(); Set-WtStyle $logo 'Info.Logo'; $logo.Child = New-WtText 'W' 'Info.LogoText'; [void](Add-WtChild $line $logo)
    $name = New-WtStack; $name.VerticalAlignment = 'Center'
    [void]$name.Children.Add((New-WtText 'WorkTool' 'T.Dialog'))
    [void]$name.Children.Add((New-WtText "$(Get-WtAppVersion) · PowerShell $($PSVersionTable.PSVersion)" 'T.Sub'))
    [void](Add-WtChild $line $name)
    $root = Get-WtDataRoot
    $open = New-WtButton '데이터 폴더 열기' -Icon 0xE838; $open.VerticalAlignment = 'Center'; $open.Tag = $root; $open.Add_Click({ param($s, $e) Open-WtPath ([string]$s.Tag) })
    $card = New-WtUtilityCard @(); foreach ($row in $about, (New-WtInfoRow (New-WtText '데이터 폴더' 'T.Body') $root $open)) { [void]$card.Child.Children.Add($row) }
    @{ Body = @(@($card) + @(New-WtLaunchKeyCards)) }
}

function New-WtHelpPage {
    $page = New-WtTabbedPage '도움말' @(
        @{ Name = '단축키'; Icon = 0xE765; Build = { param($root) New-WtKeySection $root } }
        @{ Name = '탭 안내'; Icon = 0xE736; Build = { New-WtAddonHelpSection } }
        @{ Name = '정보'; Icon = 0xE946; Build = { New-WtInfoSection } })
    $script:helpRoot = $page
    $page.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne 'F' -or (Get-WtKeyModifiers) -ne 'Control') { return }
            Select-WtPageTab $s '단축키'; $s.UpdateLayout()
            [void](Set-WtInputFocus $s.Tag.Find); $e.Handled = $true
        })
    $page
}

Export-ModuleMember -Function New-WtSettingsPage, New-WtHelpPage, Select-WtPageTab, Show-WtFirstWorkSetup, Close-WtFirstWorkSetup, Invoke-WtWorkSetupKey, Show-WtSettingNotice, New-WtFolderSetting
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Pages.psm1 끝 ----

# ---- core\Shell.psm1 ----
New-Module -Name 'WorkTool.Shell' -ScriptBlock {
# 셸: 메인 창 틀, 왼쪽 메뉴, 제목 줄 버튼, 트레이, 단축키, 화면 전환.
# 메뉴는 Addons.psm1에 등록된 애드온 목록으로 만든다. 탭을 더하거나 빼도 이 파일은 고치지 않는다.
#
# 창은 WindowStyle=None으로 만들고 제목 줄은 직접 그린다. 투명도를 100%보다 낮게 고르면 투명 창(AllowsTransparency)으로 띄운다.
# 그래서 이 창 안에는 WindowsFormsHost · WebBrowser를 넣지 않는다 (투명 창에서는 그려지지 않는다).
# 투명 창은 ClearType을 못 쓰고 회색조로 글자를 그려서, 100%면 보통 창으로 띄운다 (Start-WtApp). 글자는 Ideal 모드로 그린다.
#
# 이벤트 처리기는 나중에 디스패처가 부르므로, 만든 함수의 지역 변수를 볼 수 없다.
# 처리기 안에서는 $script: 변수와 $s(보낸 요소)의 Tag만 쓴다.

$ErrorActionPreference = 'Stop'

$script:window = $null
$script:ui = $null
$script:frame = $null
$script:themeDict = $null
$script:notify = $null
$script:views = @{}
$script:utilityWindows = @{}
$script:navButtons = @{}
$script:navGroups = @()
$script:navData = @{}
$script:badgeTimer = $null
$script:sidePanels = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()
$script:current = $null
$script:selecting = $false
$script:settingHandlerRegistered = $false
$script:exiting = $false
$script:trayTipShown = $false
$script:maxed = $false
$script:fullscreen = $false
$script:restoreBounds = $null
$script:fullFromMax = $false   # 최대화 상태에서 전체 화면으로 갔는지
$script:settingBounds = $false # 코드로 창 위치 · 크기를 바꾸는 중
$script:icon = $null
$script:iconCache = @{}
$script:lastImport = $null
$script:warmQueue = $null      # 켠 뒤 미리 만들 화면 ID (Start-WtWarmUp)
$script:warmTimer = $null
$script:warmEnabled = $false  # WORKTOOL_WARMUP=1인 진단 세션에서만 켠다
$script:warmStarted = $false  # ContentRendered가 다시 와도 세션당 한 번만 예약
$script:forceOpaque = $false  # WORKTOOL_FORCE_OPAQUE=1: 설정을 저장하지 않는 불투명 창
$script:writingDropped = $false   # 끝낼 때 사용자가 「저장을 기다리지 않고 끝내기」를 골랐는지
$script:exitAsking = $false       # 끝내기 전에 묻는 중(그사이 트레이 종료 등이 또 와도 겹쳐 묻지 않게)
$script:forwardingKey = $false    # 화면 밖 포커스의 키를 화면에 다시 올리는 중(Invoke-WtPageKey)
$script:instance = $null          # 한 번만 뜨기: 진입 스크립트가 넘긴 신호 손잡이 @{ Show; Capture; Ready; Info } (Start-WorkTool.ps1 Enter-WtInstance)
$script:instanceTimer = $null     # 그 신호를 보는 화면 스레드 타이머
$script:frontTimer = $null        # 앞으로 못 가져왔을 때 잠깐 맨 위로 둔 것을 푸는 타이머
$script:activateLater = $null     # 알람 창이 먼저 잡혀도 본창을 한 번 더 활성화하는 예약 타이머
$script:captureStale = $false     # 빠른 적기 뒤 앱 창을 다시 보면 지금 화면을 한 번 새로 그린다
$script:captureFrom = $null       # 앱 창에서 빠른 적기를 열 때 포커스가 있던 요소(닫으면 돌려준다)
$script:entryPath = ''            # 바로 가기 대상에 쓸 진입 파일(Start-WorkTool.ps1)
$script:mainStarted = $false      # 앱 창의 첫 화면을 만들었는지. 트레이에 숨긴 채 켜면(-StartInTray) 앱 창을 처음 보일 때 만든다
$script:shownAt = $script:leftAt = [datetime]::MinValue   # 앱 창을 보인 때 · 앞자리를 내준 때(Test-WtPressedInFront)
$script:showMain = { param($Window) $Window.Show() }        # 검사가 바꿔 끼운다(창을 띄우지 않게)
$script:newTray = { param($Icon) New-WtTrayIcon $Icon }     # 검사가 바꿔 끼운다(트레이 아이콘을 띄우지 않게)

$script:shellXaml = Get-WtShellXaml

function Get-WtWindow { $script:window }

# ---- 화면 전환
function Get-WtElements($Output) {
    @($Output | Where-Object { $_ -is [Windows.UIElement] })
}

function Get-WtPageView([string]$Id, $OpenArgs) {
    if ($Id -in '_settings', '_help') {
        [void](Get-WtStyleDictionary Calendar)
        [void](Get-WtStyleDictionary Table)
        $registrations = @(foreach ($a in @(Get-WtAddon -All)) {
            [ordered]@{ Identity = [Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($a); Id = $a.Id; Title = $a.Title
                Description = $a.Description; Required = $a.Required; Order = $a.Order }
        })
        $settings = @(foreach ($name in 'theme.color','ui.opacity','ui.fontScale','window.closeToTray','addons.disabled','legacy.path') {
            [ordered]@{ Key = $name; Value = (Get-WtSetting $name) }
        })
        $key = ConvertTo-Json -Compress -Depth 8 -InputObject @(
            (Get-WtDataRoot), $settings, $registrations, (Get-WtRegistrationVersion), (Find-WtLegacyFolder), (Get-WtLastImport))
        if (-not $script:views.ContainsKey($Id) -or $script:views[$Id].Key -cne $key) {
            $view = if ($Id -eq '_settings') { New-WtSettingsPage } else { New-WtHelpPage }
            Add-WtViewStyles $view   # 떼었다 붙여도 보던 스크롤 그대로
            $script:views[$Id] = @{ View = $view; Addon = $null; Key = $key }
        }
        return $script:views[$Id]
    }
    $a = Get-WtAddon -Id $Id
    if (-not $a) { return $null }
    if (-not $script:views.ContainsKey($Id)) {
        if ($a.Lazy) { $a=Import-WtAddon $Id }
        if (!$a.ViewStyles) { [void](Get-WtStyleDictionary All) } # 스타일 선언이 없는 구형 탭
        else { foreach ($group in $a.ViewStyles) { [void](Get-WtStyleDictionary $group) } }
        $view = Get-WtElements (& $a.NewView $OpenArgs) | Select-Object -Last 1
        if (-not $view) { throw "애드온 '$Id'가 화면을 돌려주지 않았습니다." }
        Add-WtViewStyles $view
        $script:views[$Id] = @{ View = $view; Addon = $a }
    }
    $script:views[$Id]
}

function Select-WtPage([string]$Id, [string]$Tab = '', [switch]$Refresh) {
    if ($Id -in '_settings', '_help') { Show-WtUtilityPage $Id $Tab -Refresh:$Refresh; return }
    [void](Invoke-WtPageSelection $Id)
}

function Show-WtUtilityHost($Window) {
    if (-not $Window.IsVisible) { $Window.Show() }
    if ($Window.WindowState -eq 'Minimized') { $Window.WindowState = 'Normal' }
    [void]$Window.Activate()
}

function Show-WtUtilityPage([ValidateSet('_settings','_help')][string]$Id, [string]$Tab = '', [switch]$Refresh) {
    if (-not $Tab -and $script:utilityWindows.ContainsKey($Id)) {
        $tabs = $script:utilityWindows[$Id].Body.Child.Tag.Tabs
        if ($tabs -and $tabs.SelectedItem) { $Tab = [string]$tabs.SelectedItem.Header }
    }
    $page = if ($script:utilityWindows.ContainsKey($Id) -and -not $Refresh) { @{ View = $script:utilityWindows[$Id].Body.Child } } else { Get-WtPageView $Id }
    if (-not $script:utilityWindows.ContainsKey($Id)) {
        $title = if ($Id -eq '_settings') { 'WorkTool · 설정' } else { 'WorkTool · 도움말' }
        $hostWindow = New-WtUtilityWindow $title
        $win = $hostWindow.Window
        $hostWindow.Body.Child = $page.View
        $win.Tag = @{ Id = $Id; Host = $hostWindow; BoundsKey = "window.$($Id.TrimStart('_')).bounds" }
        $savedBounds = Get-WtSetting $win.Tag.BoundsKey
        try {
            if ($savedBounds -and [double]::IsFinite([double]$savedBounds.Left) -and [double]::IsFinite([double]$savedBounds.Top) -and
                [double]::IsFinite([double]$savedBounds.Width) -and [double]::IsFinite([double]$savedBounds.Height) -and
                $savedBounds.Width -ge $win.MinWidth -and $savedBounds.Height -ge $win.MinHeight) {
                $win.WindowStartupLocation = 'Manual'
                $win.Left = $savedBounds.Left; $win.Top = $savedBounds.Top
                $win.Width = $savedBounds.Width; $win.Height = $savedBounds.Height
            }
        } catch { } # 잘못된 옛 위치는 첫 크기·가운데 배치로 연다.
        $win.Add_Closing({
            param($s, $e)
            if (-not $script:exiting -and -not (Save-WtPendingChanges -Purpose switch -Only $s.Tag.Id)) { $e.Cancel = $true; return }
            $bounds = if ($s.WindowState -eq 'Normal') { [Windows.Rect]::new($s.Left, $s.Top, $s.Width, $s.Height) } else { $s.RestoreBounds }
            if (-not $bounds.IsEmpty -and [double]::IsFinite($bounds.Left) -and [double]::IsFinite($bounds.Top)) {
                Set-WtSetting -UiState -Deferred $s.Tag.BoundsKey @{ Left = $bounds.Left; Top = $bounds.Top; Width = $bounds.Width; Height = $bounds.Height }
            }
            if (-not $script:exiting -and $s.IsActive -and $s.Owner.IsVisible) { [void]$s.Owner.Activate() }
        })
        $win.Add_Closed({ param($s, $e) $s.Tag.Host.Body.Child = $null; [void]$script:utilityWindows.Remove($s.Tag.Id) })
        $win.Add_KeyDown({ param($s, $e) Invoke-WtUtilityKey $s $e })
        $script:utilityWindows[$Id] = $hostWindow
    } else {
        $hostWindow = $script:utilityWindows[$Id]
        $hostWindow.Body.Child = $page.View
    }
    if ($Tab) { Select-WtPageTab $page.View $Tab }
    Show-WtUtilityHost $hostWindow.Window
}

function Invoke-WtUtilityKey($Window, $Event, $Modifiers = [Windows.Input.Keyboard]::Modifiers) {
    if ($Event.Handled) { return }
    if (Test-WtCaptureKey $Event $Modifiers) { $Event.Handled = $true; Request-WtQuickCapture; return }
    if ($Event.Key -eq 'F1') { Select-WtPage '_help'; $Event.Handled = $true; return }
    if (($Modifiers -band [Windows.Input.ModifierKeys]::Control) -and $Event.Key -eq 'OemComma') {
        Select-WtPage '_settings'; $Event.Handled = $true; return
    }
    if ($Event.Key -ne 'Escape') { return }
    if (-not (Close-WtOpenTransient $Window)) { $Window.Close() }
    $Event.Handled = $true
}

function Close-WtUtilityWindows {
    foreach ($hostWindow in @($script:utilityWindows.Values)) { $hostWindow.Window.Close() }
    $script:utilityWindows.Count -eq 0
}

function Invoke-WtPageKey([Windows.Input.Key]$Key, [Windows.Input.ModifierKeys]$Modifiers) {
    if (-not $script:current -or -not $script:ui) { return $false }
    $view = $script:ui.PageHost.Content
    if (-not $view -or $view.IsKeyboardFocusWithin) { return $false }
    $addon = Get-WtAddon -Id $script:current
    if (-not $addon) { return $false }
    if ($addon.PageKey) { return @(& $addon.PageKey $Key $Modifiers)[-1] -eq $true }
    if ($view -isnot [Windows.UIElement]) { return $false }
    $source = [Windows.PresentationSource]::FromVisual($view)
    if (-not $source) { return $false }
    $forward = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $source, [Environment]::TickCount, $Key)
    $forward.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
    $script:forwardingKey = $true
    try { $view.RaiseEvent($forward) } finally { $script:forwardingKey = $false }
    $forward.Handled
}

function Set-WtFocusIme($Element) {
    if ($Element -is [Windows.DependencyObject] -and $Element -isnot [Windows.Controls.Primitives.TextBoxBase] -and $Element -isnot [Windows.Controls.PasswordBox]) {
        [Windows.Input.InputMethod]::SetIsInputMethodEnabled($Element, $false)
    }
}

function Invoke-WtShellKey($KeyArgs) {
    if ($script:forwardingKey) { return }
    if ($script:badgeTimer) { $script:badgeTimer.Tag = [Environment]::TickCount64 }
    if (Invoke-WtWorkSetupKey $KeyArgs) { return }
    $ctrl = ([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Control) -ne 0
    $key = if ($KeyArgs.Key -eq 'System') { $KeyArgs.SystemKey } else { $KeyArgs.Key }
    $shift = ([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Shift) -ne 0
    if ($ctrl -and $shift -and $key -eq 'B') { Switch-WtPanelCycle; $KeyArgs.Handled = $true; return }
    if (Test-WtCaptureKey $KeyArgs ([Windows.Input.Keyboard]::Modifiers)) { $KeyArgs.Handled = $true; Request-WtQuickCapture; return }
    if ($key -eq 'F11') { Switch-WtFullScreen; $KeyArgs.Handled = $true; return }
    if ($key -eq 'Escape' -and $script:fullscreen) { Switch-WtFullScreen; $KeyArgs.Handled = $true; return }
    if ($key -eq 'F1') { Select-WtPage '_help'; $KeyArgs.Handled = $true; return }
    if ($ctrl -and $key -eq 'OemComma') { Select-WtPage '_settings'; $KeyArgs.Handled = $true; return }
    if ($ctrl -and [int]$key -ge [int][Windows.Input.Key]::D1 -and [int]$key -le [int][Windows.Input.Key]::D9) {
        $ids = @(Get-WtNavOrder)
        $idx = [int]$key - [int][Windows.Input.Key]::D1
        if ($idx -lt $ids.Count) { Select-WtPage $ids[$idx] }
        $KeyArgs.Handled = $true
        return
    }
    if (Invoke-WtPageKey $key ([Windows.Input.Keyboard]::Modifiers)) { $KeyArgs.Handled = $true }
}

function Invoke-WtPageSelection([string]$Id, [switch]$NoSave, $OpenArgs) {
    if ($script:selecting -or -not $Id) { return $false }
    $script:selecting = $true
    try {
        if (-not $NoSave -and $script:current -and $Id -ne $script:current -and -not (Save-WtPendingChanges -Purpose switch -Only $script:current)) { return $false }
        return (Invoke-WtReadAction {
            $page = Get-WtPageView $Id $OpenArgs
            if (-not $page) { return $false }
            $previous=$script:ui.PageHost.Content
            $script:ui.PageHost.Content=$page.View
            try { if ($page.Addon.Refresh) { [void](& $page.Addon.Refresh $page.View) } }
            catch { $script:ui.PageHost.Content=$previous; throw }
            $script:current = $Id
            $onHome = [bool]$page.Addon.IsHome
            if ($script:ui.StatusButtons -and $script:ui.StatusHome -ne $onHome) { Show-WtStatusButtons $onHome }
            $changed = $script:navData.Registration -ne (Get-WtRegistrationVersion) -or
                $script:navData.Settings -ne (Get-WtSettingsVersion) -or !(Test-WtViewFiles $script:navData.ReadView.Files)
            foreach ($item in $script:navButtons.Values) {
                if (![object]::ReferenceEquals($item.BadgeSource, $item.Addon.Badge) -or
                    ![object]::ReferenceEquals($item.StatusSource, $item.Addon.StatusItems)) { $changed=$true; break }
            }
            if ($changed) { Request-WtNavUpdate }
            $true
        })
    } catch {
        Show-WtError $_ "화면 열기: $Id"
        return $false
    } finally {
        foreach ($k in @($script:navButtons.Keys)) { $script:navButtons[$k].Button.IsChecked = ($k -eq $script:current) }
        $script:selecting = $false
    }
}

function Open-WtPage {
    param([Parameter(Mandatory)][string]$Id, [hashtable]$Args = @{})
    if ($Id -in '_settings','_help') { Show-WtUtilityPage $Id ([string]$Args.Tab); return }
    $addon = Get-WtAddon -Id $Id
    if (-not $addon -or $addon.Id -cne $Id) { return }
    $selected = Invoke-WtPageSelection $Id -OpenArgs $Args
    if ($selected -and $script:current -ceq $Id -and $addon.OnOpen) {
        try { [void](& $addon.OnOpen $Args) } catch { Write-Warning "항목 열기: $($_.Exception.Message)" }
    }
}

function Reset-WtViews {
    if (-not (Save-WtPendingChanges)) { return }
    if ($script:current) {
        $id = $script:current
        $script:current = $null
        Select-WtPage $id
    }
}

function Initialize-WtMainPage {
    $first = @(Get-WtAddon) | Select-Object -First 1
    if ($first) { Select-WtPage $first.Id; return $first.Id }
    $script:current = $null
    $script:ui.PageHost.Content = New-WtText '켜진 탭이 없습니다.'
    if (-not (Test-WtWorkSetupRequired)) { Select-WtPage '_settings' }
    '_settings'
}

# ---- 미리 만들기
function Start-WtWarmUp {
    if (-not $script:warmEnabled -or $script:warmStarted -or $script:exiting) { return }
    $script:warmStarted = $true
    $enabled=@(Get-WtAddon)
    if (@($enabled | Where-Object Lazy).Count) { return }
    $ids=@($enabled | Where-Object WarmUp | ForEach-Object Id) + @('_settings','_help')
    $script:warmQueue = [Collections.Generic.Queue[string]]::new([string[]]$ids)
    if (-not $script:warmTimer) {
        $script:warmTimer = [Windows.Threading.DispatcherTimer]::new([Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $script:warmTimer.Interval = [TimeSpan]::FromMilliseconds(300)
        $script:warmTimer.Add_Tick({
            if ($script:exiting) { $script:warmTimer.Stop(); return }
            if (-not (Test-WtCanWarmUp)) { return }
            if (-not (Invoke-WtWarmUpStep)) { $script:warmTimer.Stop() }
        })
    }
    $script:warmTimer.Start()
}

function Test-WtCanWarmUp {
    $w = $script:window
    $script:warmEnabled -and -not $script:exiting -and $w -and
        -not [Windows.Interop.ComponentDispatcher]::IsThreadModal -and
        $w.IsVisible -and $w.IsEnabled -and -not $w.IsActive -and
        $w.WindowState -ne [Windows.WindowState]::Minimized -and -not $script:selecting
}

function Invoke-WtWarmUpStep {
    if ($script:exiting -or -not $script:warmEnabled) { return $false }
    while ($script:warmQueue -and $script:warmQueue.Count) {
        $id = $script:warmQueue.Dequeue()
        if ($id -eq $script:current -or $script:utilityWindows.ContainsKey($id) -or ($id -notlike '_*' -and $script:views.ContainsKey($id))) { continue }   # 이미 열었다
        try {
            $page = Get-WtPageView $id
            if (-not $page) { continue }
            if ($page.Addon -and $page.Addon.WarmUp -eq 'Full' -and $page.Addon.Refresh) { [void](& $page.Addon.Refresh $page.View) }
            $script:ui.WarmHost.Content = $page.View
            $script:ui.WarmHost.UpdateLayout()
        } catch {
            if ($id -ne $script:current) { [void]$script:views.Remove($id) }
        } finally { $script:ui.WarmHost.Content = $null }
        return [bool]$script:warmQueue.Count
    }
    $false
}

# ---- 왼쪽 메뉴
function Get-WtNavGroups {
    $groups = [Collections.Generic.List[object]]::new()
    foreach ($addon in @(Get-WtAddon)) {
        $group = $groups | Where-Object { $_.Name -eq $addon.Group } | Select-Object -First 1
        if (-not $group) {
            $group = [pscustomobject]@{ Name = $addon.Group; Items = [Collections.Generic.List[object]]::new() }
            $groups.Add($group)
        }
        $group.Items.Add($addon)
    }
    $groups.ToArray()
}

function Get-WtNavOrder { foreach ($group in @(Get-WtNavGroups)) { foreach ($addon in $group.Items) { [string]$addon.Id } } }

function Update-WtNav([switch]$BeforeFirstPage) {
    $panel = $script:ui.NavPanel
    $panel.Children.Clear()
    $script:navButtons = @{}
    $script:navGroups = @()
    $script:navData = @{}
    foreach ($group in @(Get-WtNavGroups)) {
        if ($panel.Children.Count) {
            $line = New-WtNavSeparator
            [void]$panel.Children.Add($line)
            $script:navGroups += $line
        }
        foreach ($addon in $group.Items) {
            $rb = [Windows.Controls.RadioButton]::new()
            Set-WtStyle $rb 'Nav'
            $rb.GroupName = 'WtNav'
            $rb.Tag = $addon.Id
            Set-WtNavToolTip $rb $addon.Title
            [Windows.Automation.AutomationProperties]::SetName($rb, $addon.Title)
            $row = (Get-WtStyleDictionary Base)['Shell.NavItem'].LoadContent()
            $parts = @{ Button = $rb; Addon = $addon; Value = $null; Icon = $row.FindName('Icon'); IconDot = $row.FindName('IconDot') }
            $parts.Icon.Text = [string][char]$addon.Icon
            $rb.Content = $row
            $rb.IsChecked = ($addon.Id -eq $script:current)
            $rb.Add_Checked({ param($s, $e) Select-WtPage ([string]$s.Tag) })
            [void]$panel.Children.Add($rb)
            $script:navButtons[$addon.Id] = $parts
        }
    }
    if (-not $BeforeFirstPage -or -not $script:navButtons.Count) { Update-WtNavBadges }
    Update-WtCaptureButton
}

function Request-WtNavUpdate {
    if (!$script:ui.PageHost.IsLoaded) { Update-WtNavBadges; return }
    if ($script:navUpdate.Status -eq 'Pending') { return }
    $script:navUpdate=$script:ui.PageHost.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background,[Action]{
        $script:navUpdate=$null
        if (!$script:exiting) { Update-WtNavBadges }
    })
}

function Update-WtNavBadges {
    if ($script:navUpdate.Status -eq 'Pending') { [void]$script:navUpdate.Abort(); $script:navUpdate=$null }
    if (!$script:ui) { return }
    Invoke-WtCachedView $script:navData 'nav' -Force -Refresh {
        Update-WtStatusBar
        $order = @(Get-WtNavOrder)
        foreach ($item in $script:navButtons.Values) {
            if (-not $item.Addon -or -not $item.IconDot) { continue }
            $item.BadgeSource = $item.Addon.Badge
            $item.StatusSource = $item.Addon.StatusItems
            $value = $null
            $state = ''
            if ($item.Addon.Badge) {
                try {
                    $result = & $item.Addon.Badge
                    if ($result -is [string] -and $result -ceq 'dot') { $value = 'dot' }
                    elseif ($null -ne $result -and [Type]::GetTypeCode($result.GetType()) -in @('Byte','SByte','Int16','UInt16','Int32','UInt32','Int64','UInt64','Single','Double','Decimal')) {
                        $value = $result.ToString([Globalization.CultureInfo]::InvariantCulture)
                    }
                    if ($value -eq 'dot' -or ($null -ne $value -and [double]$value -gt 0)) {
                        $state = $item.Addon.BadgeToolTip -f $value
                    }
                } catch { $value = $null; $state = '' }
            }
            $item.Value = $value
            $number = [array]::IndexOf([object[]]$order, [string]$item.Addon.Id) + 1
            Set-WtNavToolTip $item.Button "$($item.Addon.Title)$(if ($state) { " · $state" })$(if ($number -ge 1 -and $number -le 9) { " (Ctrl+$number)" })"
            [Windows.Automation.AutomationProperties]::SetName($item.Button, [string]$item.Addon.Title)
            [Windows.Automation.AutomationProperties]::SetHelpText($item.Button, [string]$state)
            $dot = ($item.Addon.BadgeKind -eq 'dot' -and $value -eq 'dot') -or
                ($item.Addon.BadgeKind -eq 'active' -and $null -ne $value -and $value -ne 'dot' -and [double]$value -ge 1)
            Set-WtNavBadge $item $dot
        }
        $script:navData.Registration = Get-WtRegistrationVersion
        $script:navData.Settings = Get-WtSettingsVersion
    }
}

function Sync-WtStatusButtons($Panel,$Items,[bool]$Left) {
    $byId=@{}
    foreach ($button in $Panel.Children) { $byId[[Windows.Automation.AutomationProperties]::GetAutomationId($button)]=$button }
    $i=0
    foreach ($item in $Items) {
        if ($script:ui.StatusHome -and $item.HideOnHome) { continue }
        $button=$byId[$item.Id]
        if (!$button) {
            $button=New-WtStatusButton $item.Text -Icon $item.Icon
            [Windows.Automation.AutomationProperties]::SetAutomationId($button,$item.Id)
            $button.Add_Click($item.Click)
        } else { Set-WtStatusContent $button $item.Text $item.Icon }
        $button.ToolTip=$item.Tip
        $button.Tag=$item.Target
        [Windows.Automation.AutomationProperties]::SetName($button,$item.Text)
        if ($i -ge $Panel.Children.Count -or $Panel.Children[$i] -ne $button) {
            if ($button.Parent) { $Panel.Children.Remove($button) }
            $Panel.Children.Insert($i,$button)
        }
        if ($Left) {
            if ($i -eq $Panel.ColumnDefinitions.Count) {
                $column=[Windows.Controls.ColumnDefinition]::new(); $column.Width=[Windows.GridLength]::Auto
                $Panel.ColumnDefinitions.Add($column)
            }
            [Windows.Controls.Grid]::SetColumn($button,$i)
        }
        $i++
    }
    while ($Panel.Children.Count -gt $i) { $Panel.Children.RemoveAt($i) }
    if ($Left) {
        while ($Panel.ColumnDefinitions.Count -gt $i) { $Panel.ColumnDefinitions.RemoveAt($i) }
        Set-WtStatusLayout $Panel
    }
}

function Show-WtStatusButtons([bool]$OnHome) {
    $script:ui.StatusHome = $OnHome
    Sync-WtStatusButtons $script:ui.StatusLeft $script:ui.StatusButtons.left $true
    Sync-WtStatusButtons $script:ui.StatusRight $script:ui.StatusButtons.right $false
}

function Update-WtStatusBar {
    Invoke-WtReadAction {
        if (-not $script:ui -or -not $script:ui.StatusLeft) { return }
        $buttons=@{left=[Collections.Generic.List[object]]::new(); right=[Collections.Generic.List[object]]::new()}
        $onHome = $script:current -and (Get-WtAddon -Id $script:current).IsHome
        foreach ($addon in @(Get-WtAddon)) {
            if (-not $addon.StatusItems) { continue }
            try { $items = @(& $addon.StatusItems) } catch { continue }
            $keys = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            foreach ($item in $items) {
                try {
                    if (-not $item.Key -or $item.Key -cnotmatch '^[a-z0-9-]+$' -or -not $item.Text -or $item.Side -cnotin 'left','right' -or
                        -not $item.Open -or $item.Open.Id -cne $addon.Id -or ($null -ne $item.Open.Args -and $item.Open.Args -isnot [hashtable]) -or
                        -not $keys.Add([string]$item.Key)) { continue }
                    $buttons[$item.Side].Add(@{
                        HideOnHome=[bool]$item.HideOnHome
                        Id="Status-$($addon.Id)-$($item.Key)"; Text=[string]$item.Text; Icon=[int][char][int]$item.Icon
                        Tip=if ($item.ToolTip) { [string]$item.ToolTip } else { [string]$item.Text }
                        Target=@{ Id=$addon.Id; Args=$item.Open.Args ?? @{} }
                        Click={ param($s,$e) Open-WtPage -Id $s.Tag.Id -Args $s.Tag.Args }
                    })
                } catch { continue }
            }
        }
        $pause = try { Get-WtNoticePause } catch { $null }
        if ($pause -and $pause.Paused) {
            $buttons.right.Add(@{Id='Status-core-pause'; Text=$pause.Text; Icon=0xE708
                Tip='누르면 알람을 다시 켭니다.'; Click={ [void](Set-WtNoticePause off) }})
        }
        if ($script:crashed) {
            $buttons.right.Add(@{Id='Status-core-crash'; Text='지난번에 갑자기 꺼짐'; Icon=0xE7BA
                Tip='누르면 오류 기록을 엽니다.'; Click={
                    $script:crashed = $false
                    Update-WtStatusBar
                    try { Start-Process (Join-Path (Get-WtDataRoot) 'logs\error.log') } catch { Show-WtError $_ '오류 기록 열기' }
                }})
        }
        $script:ui.StatusButtons = $buttons
        Show-WtStatusButtons $onHome
    }
}
function Start-WtNavBadgeTimer {
    if ($script:badgeTimer) { $script:badgeTimer.Stop() }
    $script:badgeTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:badgeTimer.Interval = [TimeSpan]::FromMinutes(1)
    $script:badgeTimer.Add_Tick({
        param($s, $e)
        if ($s.Tag) {
            $left = 1200 - ([Environment]::TickCount64 - $s.Tag)
            if ($left -gt 0) { $s.Interval = [TimeSpan]::FromMilliseconds($left); return }
        }
        $s.Interval = [TimeSpan]::FromMinutes(1)
        Update-WtNavBadges
    })
    $script:badgeTimer.Start()
}

# ---- 보조 칸 공용 틀
function New-WtSidePanel {
    param(
        [Parameter(Mandatory)][Windows.UIElement]$Content,
        [ValidateSet('Right','Left')][string]$Side = 'Right',
        [Parameter(Mandatory)][ValidateNotNullOrEmpty()][string]$Key,
        [Parameter(Mandatory)][string]$Title,
        [ValidateSet(220,240,280,288)][int]$Width = 288,
        [switch]$Independent
    )
    Register-WtSettingDefault $Key $false
    $root = (Get-WtStyleDictionary Base)['Shell.SidePanel'].LoadContent()
    $panel = @{ Root = $root; Side = $Side; Key = $Key; Width = $Width; Independent = [bool]$Independent; Narrow = $null; NarrowOpen = $false; Collapsed = $false }
    foreach ($name in 'Expanded','Rail','Header','Collapse','CollapseGlyph','Open','OpenGlyph','Title','Content') { $panel[$name] = $root.FindName($name) }
    $panel.Content.Content = $Content
    $panel.Title.Text = $Title
    $panel.Collapse.ToolTip = "$Title 접기"
    $panel.Open.ToolTip = "$Title 펼치기"
    [Windows.Automation.AutomationProperties]::SetName($panel.Collapse, "$Title 접기")
    [Windows.Automation.AutomationProperties]::SetName($panel.Open, "$Title 펼치기")
    $panel.Collapse.Tag = $panel; $panel.Open.Tag = $panel
    $panel.Collapse.Add_Click({ param($s, $e) Set-WtSidePanelCollapsed $s.Tag $true })
    $panel.Open.Add_Click({ param($s, $e) Set-WtSidePanelCollapsed $s.Tag $false })
    $script:sidePanels.Add($root, $panel)
    $root.Add_Loaded({ param($s, $e) $p = $null; if ($script:sidePanels.TryGetValue($s, [ref]$p)) { Update-WtSidePanel $p } })
    Update-WtSidePanel $panel
    $root
}

function Update-WtSidePanel($Panel) {
    $width = if ($script:window) { if ($script:window.ActualWidth -gt 0) { $script:window.ActualWidth } else { $script:window.Width } } else { (Get-WtStyleDictionary Base)['F.SidePanel.Breakpoint'] }
    $narrow = $Panel.Side -eq 'Right' -and $width -lt (Get-WtStyleDictionary Base)['F.SidePanel.Breakpoint']
    if ($Panel.Narrow -ne $narrow) { $Panel.NarrowOpen = $false }
    $Panel.Narrow = $narrow
    $Panel.Collapsed = if ($narrow) { -not $Panel.NarrowOpen } else { [bool](Get-WtSetting $Panel.Key) }
    Set-WtSidePanelLayout $Panel $Panel.Collapsed $narrow
}

function Set-WtSidePanelCollapsed($Panel, [bool]$Collapsed) {
    if ($Panel.Narrow) { $Panel.NarrowOpen = -not $Collapsed }
    Set-WtSetting -UiState $Panel.Key $Collapsed -Deferred
    Update-WtSidePanel $Panel
}

function Get-WtSidePanels($Root) {
    if ($null -eq $Root -or $Root -isnot [Windows.DependencyObject]) { return }
    $panel = $null
    if ($script:sidePanels.TryGetValue($Root, [ref]$panel)) { $panel; return }
    foreach ($child in [Windows.LogicalTreeHelper]::GetChildren($Root)) {
        if ($child -is [Windows.DependencyObject]) { Get-WtSidePanels $child }
    }
}

function Switch-WtPanelCycle {
    $panel = @(Get-WtSidePanels $script:ui.PageHost.Content | Where-Object { -not $_.Independent }) | Select-Object -First 1
    if (-not $panel) { return }
    Update-WtSidePanel $panel
    Set-WtSidePanelCollapsed $panel (-not $panel.Collapsed)
}
<#
창 단축키를 화면 안 요소가 대신 쓰게 넘긴다. 그 요소(또는 그 안)에 포커스가 있으면 셸은 그 키를 처리하지 않는다.
  Register-WtKeyOwner $element 'Ctrl+B'     예: 메모 편집기는 Ctrl+B를 굵게로 쓴다. 셸은 Ctrl+B를 처리하지 않는다
요소가 사라지면 등록도 같이 사라진다(약한 참조).
#>
$script:keyOwners = [Runtime.CompilerServices.ConditionalWeakTable[object, object]]::new()

function Register-WtKeyOwner([Parameter(Mandatory)][Windows.DependencyObject]$Element, [Parameter(Mandatory)][string[]]$Keys) {
    $script:keyOwners.AddOrUpdate($Element, [string[]]$Keys)
}

function Test-WtKeyOwned([string]$Key, $From = [Windows.Input.Keyboard]::FocusedElement) {
    if ($Key -eq 'Ctrl+Shift+B') { return $false }   # 창 짜임 전용 키는 편집 칸에 넘기지 않는다
    $el = $From
    while ($el) {
        $keys = $null
        if ($script:keyOwners.TryGetValue($el, [ref]$keys) -and $keys -contains $Key) { return $true }
        $parent = $null
        if ($el -is [Windows.Media.Visual]) { $parent = [Windows.Media.VisualTreeHelper]::GetParent($el) }
        if (-not $parent -and $el -is [Windows.DependencyObject]) { $parent = [Windows.LogicalTreeHelper]::GetParent($el) }
        $el = $parent
    }
    $false
}

# ---- 창 크기 · 투명도
function Set-WtOpacity([double]$Percent = -1) {
    if ($script:forceOpaque) { $script:window.Opacity = 1.0; return }
    if ($Percent -lt 0) { $Percent = [double](Get-WtSetting 'ui.opacity') }
    if (-not $script:window.AllowsTransparency) { return }   # 보통 창으로 띄웠으면 다시 시작해야 투명도가 바뀐다 (Test-WtOpacityNeedsRestart)
    $script:window.Opacity = [Math]::Max(0.6, [Math]::Min(1.0, $Percent / 100))
}

function Test-WtOpacityNeedsRestart([double]$Percent) {
    $script:window -and $script:window.AllowsTransparency -ne ($Percent -lt 100)
}

function Get-WtScreenRect([switch]$Full) {
    $hwnd = [Windows.Interop.WindowInteropHelper]::new($script:window).Handle
    $screen = [Windows.Forms.Screen]::FromHandle($hwnd)
    $r = if ($Full) { $screen.Bounds } else { $screen.WorkingArea }
    $m = [Windows.PresentationSource]::FromVisual($script:window).CompositionTarget.TransformFromDevice
    $tl = $m.Transform([Windows.Point]::new($r.Left, $r.Top))
    $br = $m.Transform([Windows.Point]::new($r.Right, $r.Bottom))
    [Windows.Rect]::new($tl, $br)
}

function Get-WtBounds { [Windows.Rect]::new($script:window.Left, $script:window.Top, $script:window.Width, $script:window.Height) }

function Set-WtBounds([Windows.Rect]$R) {
    $script:settingBounds = $true
    try {
        $script:window.Left = $R.Left
        $script:window.Top = $R.Top
        $script:window.Width = $R.Width
        $script:window.Height = $R.Height
    } finally {
        $script:settingBounds = $false
    }
}

function Update-WtMaxGlyph {
    $script:ui.MaxGlyph.Text = [string][char]$(if ($script:maxed -or $script:fullscreen) { 0xE923 } else { 0xE922 })
    $script:ui.MaxButton.ToolTip = if ($script:maxed -or $script:fullscreen) { '이전 크기로' } else { '최대화' }
    $script:ui.Frame.BorderThickness = [Windows.Thickness]::new($(if ($script:maxed -or $script:fullscreen) { 0 } else { 1 }))
}

function Switch-WtMaximize {
    if ($script:fullscreen) { Switch-WtFullScreen; return }
    if ($script:maxed) {
        Set-WtBounds $script:restoreBounds
        $script:maxed = $false
    } else {
        $script:restoreBounds = Get-WtBounds
        Set-WtBounds (Get-WtScreenRect)
        $script:maxed = $true
    }
    Update-WtMaxGlyph
}

function Switch-WtFullScreen {
    if ($script:fullscreen) {
        $script:fullscreen = $false
        if ($script:fullFromMax) {
            Set-WtBounds (Get-WtScreenRect)
            $script:maxed = $true
        } else {
            Set-WtBounds $script:restoreBounds
            $script:maxed = $false
        }
    } else {
        $script:fullFromMax = $script:maxed
        if (-not $script:maxed) { $script:restoreBounds = Get-WtBounds }
        Set-WtBounds (Get-WtScreenRect -Full)
        $script:fullscreen = $true
    }
    Update-WtMaxGlyph
}

# ---- 트레이 · 종료
function New-WtAppIconPng([int]$Size, [string]$Hex) {
    $dv = [Windows.Media.DrawingVisual]::new()
    $dc = $dv.RenderOpen()
    $bg = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($Hex))
    $r = [Math]::Max(2, $Size * 0.22)
    $dc.DrawRoundedRectangle($bg, $null, [Windows.Rect]::new(0, 0, $Size, $Size), $r, $r)
    $tf = [Windows.Media.Typeface]::new([Windows.Media.FontFamily]::new('Segoe UI'), [Windows.FontStyles]::Normal,
        [Windows.FontWeights]::Bold, [Windows.FontStretches]::Normal)
    $ft = [Windows.Media.FormattedText]::new('W', [Globalization.CultureInfo]::InvariantCulture,
        [Windows.FlowDirection]::LeftToRight, $tf, $Size * 0.62, [Windows.Media.Brushes]::White, 1.0)
    $geo = $ft.BuildGeometry([Windows.Point]::new(0, 0))
    $b = $geo.Bounds
    $dc.PushTransform([Windows.Media.TranslateTransform]::new([Math]::Round(($Size - $b.Width) / 2 - $b.X), [Math]::Round(($Size - $b.Height) / 2 - $b.Y)))
    $dc.DrawGeometry([Windows.Media.Brushes]::White, $null, $geo)
    $dc.Pop()
    $dc.Close()
    $rtb = [Windows.Media.Imaging.RenderTargetBitmap]::new($Size, $Size, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($dv)
    $enc = [Windows.Media.Imaging.PngBitmapEncoder]::new()
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $ms = [IO.MemoryStream]::new()
    $enc.Save($ms)
    , $ms.ToArray()
}

function New-WtAppIconBytes([int[]]$Sizes, [string]$Hex = (Get-WtThemeColors).Accent) {
    if (-not $Sizes) {
        $Sizes = @([Math]::Clamp([Windows.Forms.SystemInformation]::SmallIconSize.Width, 16, 64), 32) | Sort-Object -Unique
    }
    $pngs = @(foreach ($s in $Sizes) { , (New-WtAppIconPng $s $Hex) })
    $ms = [IO.MemoryStream]::new()
    $w = [IO.BinaryWriter]::new($ms)
    $w.Write([uint16]0); $w.Write([uint16]1); $w.Write([uint16]$Sizes.Count)   # ICO 머리: 예약 · 종류(1=아이콘) · 개수
    $offset = 6 + 16 * $Sizes.Count
    for ($i = 0; $i -lt $Sizes.Count; $i++) {
        $s = $Sizes[$i]
        $w.Write([byte]($s % 256)); $w.Write([byte]($s % 256))   # 너비 · 높이 (256은 0)
        $w.Write([byte]0); $w.Write([byte]0)                     # 색 수 · 예약
        $w.Write([uint16]1); $w.Write([uint16]32)                # 면 · 색 깊이
        $w.Write([uint32]$pngs[$i].Length); $w.Write([uint32]$offset)
        $offset += $pngs[$i].Length
    }
    foreach ($p in $pngs) { $w.Write([byte[]]$p) }
    $w.Flush()
    , $ms.ToArray()
}

function Update-WtAppIcon {
    $smallWidth = [Math]::Clamp([Windows.Forms.SystemInformation]::SmallIconSize.Width, 16, 64)
    $hex = (Get-WtThemeColors).Accent
    $key = "$hex|$smallWidth"
    $cached = $script:iconCache[$key]
    if (-not $cached) {
        $sizes = @($smallWidth, 32) | Sort-Object -Unique
        $bytes=Read-WtIconCache $key
        foreach ($attempt in 0,1) {
            $generated=!$bytes
            if ($generated) { $bytes=New-WtAppIconBytes $sizes $hex }
            $stream=[IO.MemoryStream]::new($bytes)
            try {
                $decoder=[Windows.Media.Imaging.IconBitmapDecoder]::new($stream,
                    [Windows.Media.Imaging.BitmapCreateOptions]::None,[Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
                $frame=$decoder.Frames | Where-Object PixelWidth -eq 32 | Select-Object -First 1
                if (!$frame -or $decoder.Frames.Count -ne $sizes.Count) { throw '아이콘 크기를 확인할 수 없습니다.' }
                if ($frame.CanFreeze) { $frame.Freeze() }
                $cached=$script:iconCache[$key]=@{Bytes=$bytes; Frame=$frame}
                if ($generated) { Write-WtIconCache $key $bytes }
                break
            } catch {
                if ($generated) { throw }
                $bytes=$null
            } finally { $stream.Dispose() }
        }
    }
    $old = $script:icon
    $iconStream = [IO.MemoryStream]::new($cached.Bytes)
    try { $script:icon = [Drawing.Icon]::new($iconStream, [Windows.Forms.SystemInformation]::SmallIconSize) }
    finally { $iconStream.Dispose() }
    if (-not [object]::ReferenceEquals($script:window.Icon, $cached.Frame)) {
        $script:window.Icon = $cached.Frame
    }
    if (-not $script:window.TaskbarItemInfo) { $script:window.TaskbarItemInfo = [Windows.Shell.TaskbarItemInfo]::new() }
    $script:window.TaskbarItemInfo.Description = 'WorkTool'
    $script:window.TaskbarItemInfo.Overlay = $null
    if ($script:notify) { $script:notify.Icon = $script:icon }
    if ($old) { $old.Dispose() }
}

function Get-WtShortcutIconPath {
    if (-not $script:entryPath) { return $null }
    $appDir = try { [IO.Path]::GetDirectoryName($script:entryPath) } catch { '' }
    if (-not $appDir) { return $null }
    $sizes = @(16, 20, 24, 30, 32, 36, 40, 48, 64, 256)
    Save-WtShortcutIconFile -AppDir $appDir -GetBytes { New-WtAppIconBytes $sizes '#1D2B3A' }
}

function Show-WtMainWindow {
    & $script:showMain $script:window
    if ($script:window.WindowState -eq 'Minimized') { $script:window.WindowState = 'Normal' }
    [void]$script:window.Activate()
    if (-not $script:mainStarted) { Start-WtMainPage }
    $script:shownAt = [datetime]::Now
}

function Hide-WtMainWindow {
    if (-not (Close-WtUtilityWindows)) { return }
    Stop-WtMainActivateLater
    Clear-WtFrontHold
    $script:window.Hide()
    if ($script:trayTipShown) { return }
    $script:notify.ShowBalloonTip(3000, 'WorkTool', '트레이에서 계속 실행 중입니다. 끄려면 트레이 아이콘 우클릭 → 종료.', [Windows.Forms.ToolTipIcon]::Info)
    $script:trayTipShown = $true
}

function Start-WtMainPage {
    $script:mainStarted = $true
    $script:captureStale = $false   # 지금 새로 만드는 화면이라 빠른 적기 뒤 다시 그릴 것이 없다
    $initialPage = Initialize-WtMainPage
    [void]$script:window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded,[Action]{ if (!$script:exiting) { Start-WtStorePreparation } })
    Show-WtFirstWorkSetup $script:window $initialPage
}

# ---- 한 번만 뜨기 · 빠른 적기

function Start-WtInstanceTimer {
    if ($script:instanceTimer) { $script:instanceTimer.Stop() }
    $script:instanceTimer = $null
    if (-not $script:instance) { return }
    $script:instanceTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:instanceTimer.Interval = [TimeSpan]::FromMilliseconds(50)
    $script:instanceTimer.Add_Tick({ [void](Invoke-WtInstanceSignals) })
    $script:instanceTimer.Start()
}

function Test-WtPressedInFront {
    if (-not $script:window.IsVisible) { return $false }
    $pressed = @([Diagnostics.Process]::GetProcessesByName('pwsh').StartTime | Sort-Object)[-1]
    ($script:window.IsActive -or [Math]::Abs(($pressed - $script:leftAt).TotalMilliseconds) -lt 500) -and ($pressed - $script:shownAt).TotalSeconds -gt 1
}

function Invoke-WtInstanceSignals {
    $signals = $script:instance
    if (-not $signals -or $script:exiting) { return $false }
    $done = $false
    try {
        if ($signals.Show -and $signals.Show.WaitOne(0)) {
            $done = $true
            if (Test-WtPressedInFront) { Hide-WtMainWindow } else { Show-WtMainFront }
        }
        if ($signals.Capture -and $signals.Capture.WaitOne(0)) { $done = $true; Invoke-WtQuickCapture }
    } catch { Show-WtError $_ '다시 켠 WorkTool의 요청' }
    finally { if ($done -and $signals.Ready) { try { [void]$signals.Ready.Set() } catch { } } }
    $done
}

function Stop-WtInstanceSignals {
    if ($script:instanceTimer) { $script:instanceTimer.Stop(); $script:instanceTimer = $null }
    $signals = $script:instance
    $script:instance = $null
    if (-not $signals) { return }
    foreach ($key in 'Show', 'Capture', 'Ready', 'Info') { if ($signals[$key]) { try { $signals[$key].Dispose() } catch { } } }
}

function Show-WtMainFront {
    if (-not $script:window) { return }
    Show-WtMainWindow
    Request-WtMainActivateLater
    if ($script:window.IsActive) { return }
    $script:window.Topmost = $false
    $script:window.Topmost = $true
    if (-not $script:frontTimer) {
        $script:frontTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:frontTimer.Interval = [TimeSpan]::FromSeconds(3)
        $script:frontTimer.Add_Tick({ Clear-WtFrontHold })
    }
    $script:frontTimer.Stop()
    $script:frontTimer.Start()
}

function Request-WtMainActivateLater {
    if (-not $script:activateLater) {
        $script:activateLater = [Windows.Threading.DispatcherTimer]::new()
        $script:activateLater.Interval = [TimeSpan]::FromMilliseconds(400)
        $script:activateLater.Add_Tick({
                $script:activateLater.Stop()
                if ($script:window -and $script:window.IsVisible -and -not $script:window.IsActive -and -not $script:exiting) { [void]$script:window.Activate() }
            })
    }
    $script:activateLater.Stop()
    $script:activateLater.Start()
}

function Stop-WtMainActivateLater {
    if ($script:activateLater) { $script:activateLater.Stop() }
}

function Clear-WtFrontHold {
    if ($script:frontTimer) { $script:frontTimer.Stop() }
    if ($script:window -and $script:window.Topmost) { $script:window.Topmost = $false }
}

function Invoke-WtQuickCapture {
    $addon = Get-WtQuickCapture
    if (-not $addon -or [Windows.Interop.ComponentDispatcher]::IsThreadModal) { Show-WtMainFront; return }
    Stop-WtMainActivateLater
    Clear-WtFrontHold
    try {
        [void](& $addon.QuickCapture.Open)
        $script:captureStale = $true
    } catch {
        Show-WtMainFront
        Show-WtError $_ "$($addon.QuickCapture.Name) 열기"
    }
}

function Update-WtCaptureButton {
    $button = $script:ui.CaptureButton
    if (-not $button) { return }
    $addon = Get-WtQuickCapture
    $button.Visibility = if ($addon) { 'Visible' } else { 'Collapsed' }
    if (-not $addon) { return }
    $button.ToolTip = "$($addon.QuickCapture.Name) (Ctrl+Shift+M)"
    [Windows.Automation.AutomationProperties]::SetName($button, $addon.QuickCapture.Name)
}

function Test-WtCaptureKey($KeyArgs, [Windows.Input.ModifierKeys]$Modifiers) {
    if ($Modifiers -ne ([Windows.Input.ModifierKeys]::Control -bor [Windows.Input.ModifierKeys]::Shift)) { return $false }
    $key = if ($KeyArgs.Key -eq 'ImeProcessed') { $KeyArgs.ImeProcessedKey } else { $KeyArgs.Key }
    $key -eq 'M' -and $null -ne (Get-WtQuickCapture)
}

function Request-WtQuickCapture { [void]$script:window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Send, [Action]{ Open-WtQuickCapture }) }

function Open-WtQuickCapture {
    $from = [Windows.Input.Keyboard]::FocusedElement
    $owner = if ($from -is [Windows.UIElement]) { [Windows.Window]::GetWindow($from) }
    $script:captureFrom = if ($from -is [Windows.UIElement] -and $from -isnot [Windows.Window] -and (-not $owner -or [object]::ReferenceEquals($owner, $script:window))) { $from } else { $null }
    if ($script:captureFrom) { [Windows.Input.Keyboard]::ClearFocus() }
    Invoke-WtQuickCapture
    if ($script:window.IsActive) { Restore-WtCaptureFocus }   # 창이 뜨지 못했다
}
function Restore-WtCaptureFocus {
    $from = $script:captureFrom
    $script:captureFrom = $null
    if (-not $from) { return }
    $now = [Windows.Input.Keyboard]::FocusedElement
    if ($now -is [Windows.Controls.Control] -and $now -isnot [Windows.Window]) { return }
    if ($from.IsVisible) { [void]$from.Focus(); return }
    $addon = if ($script:current) { Get-WtAddon -Id $script:current }
    if ($addon -and $addon.FocusBack) { try { [void](& $addon.FocusBack) } catch { Show-WtError $_ "$($addon.Title) 포커스" } }
}

function Invoke-WtMainActivated {
    Stop-WtMainActivateLater
    Clear-WtFrontHold
    if ($script:captureFrom) { [void]$script:window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action]{ Restore-WtCaptureFocus }) }
    if (-not $script:captureStale -or $script:selecting -or -not $script:current -or $script:exiting) { return }
    $script:captureStale = $false
    [void](Invoke-WtPageSelection $script:current)
}

<#
바탕 화면 바로 가기의 「대상」 글(도움말 → 정보). 지금 쓰는 pwsh로 콘솔 창을 숨겨(-WindowStyle Hidden) 진입 파일을 부른다.
옆에 개인 PC 실행 보조(Start-WorkTool-Launcher.ps1)가 있으면 그것을 부른다: 작은 파일이라 앱이 떠 있을 때 신호를 빨리 보낸다.
앱은 바로 가기를 만들지 않는다. 사용자가 이 글로 만들고 Windows 기본 「바로 가기 키」를 단다.
결과: @{ Text; File; Fast(작은 파일을 부름); TooLong(대상 칸 260자를 넘음) }. 진입 파일을 모르면 $null
#>
function Get-WtLaunchTarget([switch]$QuickCapture) {
    $entry = $script:entryPath
    if (-not $entry) { return $null }
    $file = $entry
    $launcher = Join-Path ([IO.Path]::GetDirectoryName($entry)) 'Start-WorkTool-Launcher.ps1'
    try { if (Invoke-WtWork -Call (New-WtCall ([IO.File]) Exists $launcher) -Key (Get-WtPathKey $launcher) -TimeoutMs 1500) { $file = $launcher } } catch { }
    $text = '"{0}" -NoProfile -WindowStyle Hidden -File "{1}"' -f (Join-Path $PSHOME 'pwsh.exe'), $file
    if ($QuickCapture) { $text += ' -QuickMemo' }
    [pscustomobject]@{ Text = $text; File = $file; TooLong = $text.Length -gt 259
        Fast = $file -cne $entry -or [IO.Path]::GetFileName($entry) -ceq 'Start-WorkTool.ps1' }
}

function Show-WtPendingChoice([string]$Purpose, [string]$Title, [string]$Text = '', [switch]$NoCancel) {
    $exit = $Purpose -eq 'exit'
    $dialog = New-WtModal $(if ($exit) { '저장하지 않고 끝낼까요?' } else { '저장하지 않고 이동할까요?' })
    $message = if ($Text) { $Text }
    elseif ($exit) { "$Title 화면에서 저장하지 못한 내용은 끝내면 사라집니다." }
    else { "$Title 화면에서 저장하지 못한 내용은 그 화면에 그대로 남습니다." }
    $body = New-WtText $message
    $body.TextWrapping = 'Wrap'
    [void](Add-WtChild $dialog.Body $body)
    $retry = New-WtButton '다시 시도' -Kind Primary; $retry.IsDefault = $true
    $go = if ($exit) { New-WtButton '끝내기' -Kind Danger } else { New-WtButton '이동' }
    $dialog.Window.Tag = @{ Choice = 'cancel'; Focus = $retry }
    foreach ($pair in @(@($retry, 'retry'), @($go, 'proceed'))) {
        $pair[0].Tag = @{ Window = $dialog.Window; Choice = $pair[1] }
        $pair[0].Add_Click({ param($s, $e) $s.Tag.Window.Tag.Choice = $s.Tag.Choice; $s.Tag.Window.DialogResult = $true })
        [void](Add-WtChild $dialog.Buttons $pair[0])
    }
    if (-not $NoCancel) { $cancel = New-WtButton '취소'; $cancel.IsCancel = $true; [void](Add-WtChild $dialog.Buttons $cancel) }
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus.Focus() })
    [void]$dialog.Window.ShowDialog()
    [string]$dialog.Window.Tag.Choice
}

function Show-WtWritingChoice([string]$Purpose, [switch]$NoCancel) {
    $exit = $Purpose -eq 'exit'
    $dialog = New-WtModal '저장하는 중입니다'
    $text = New-WtText "데이터 폴더에 저장하는 중입니다. 저장이 끝나면 바로 $(if ($exit) { '끝냅니다' } else { '이동합니다' })." 'T.Body'
    $text.TextWrapping = 'Wrap'
    [void](Add-WtChild $dialog.Body $text)
    $state = New-WtText '' 'T.Sub'
    [void](Add-WtChild $dialog.Body $state)
    $go = New-WtButton $(if ($exit) { '저장을 기다리지 않고 끝내기' } else { '기다리지 않고 이동' }) -Kind Danger
    $go.Tag = $dialog.Window
    $go.Add_Click({ param($s, $e) $s.Tag.Tag.Choice = 'proceed'; $s.Tag.DialogResult = $true })
    [void](Add-WtChild $dialog.Buttons $go)
    if (-not $NoCancel) { $cancel = New-WtButton '취소'; $cancel.IsCancel = $true; [void](Add-WtChild $dialog.Buttons $cancel) }
    $timer = [Windows.Threading.DispatcherTimer]::new()
    $timer.Interval = [TimeSpan]::FromMilliseconds(200)
    $dialog.Window.Tag = @{ Choice = 'cancel'; Timer = $timer; State = $state }
    $timer.Tag = $dialog.Window
    $timer.Add_Tick({
            param($s, $e)
            $w = $s.Tag
            if (-not (Test-WtDataWriting)) { $s.Stop(); $w.Tag.Choice = 'done'; $w.DialogResult = $true; return }
            $st = Get-WtDataWriteState
            $w.Tag.State.Text = "$(if ($st.Slow) { '응답 없음' } else { '저장하는 중' }) · $($st.Seconds)초 · 남은 저장 $($st.Count)개"
        })
    $timer.Start()
    try { [void]$dialog.Window.ShowDialog() } finally { $timer.Stop() }
    [string]$dialog.Window.Tag.Choice
}

function Save-WtPendingChanges([ValidateSet('check', 'switch', 'exit')][string]$Purpose = 'check', [string]$Only = '') {
    foreach ($a in @(Get-WtAddon -All)) {
        if (-not $a.SavePending -or ($Only -and $a.Id -ne $Only)) { continue }
        while ($true) {
            $saved = $false; $where = $a.Title; $partOnly = $false
            try {
                $result = @(& $a.SavePending) | Select-Object -Last 1
                if ($result -is [hashtable]) { $saved = [bool]$result.Saved; if ($result.Title) { $where = "$($a.Title) · $($result.Title)"; $partOnly = $true } }
                else { $saved = $result -ne $false }
            } catch { Show-WtError $_ "저장 확인: $($a.Title)" }
            if ($saved) { break }
            if ($Purpose -eq 'check') {
                Show-WtMessage "$where 화면에 저장하지 못한 내용이 있습니다. 저장 오류를 해결한 뒤 다시 시도하세요." '저장 확인' 'Warning'
                return $false
            }
            if ($script:window -and -not $script:window.IsVisible) { Show-WtMainWindow }
            $choice = Show-WtPendingChoice $Purpose $where
            if ($choice -eq 'retry') { continue }
            if ($choice -eq 'proceed') { break }
            if ($partOnly -and $Purpose -eq 'exit' -and $script:ui -and $script:current -ne $a.Id -and (Get-WtAddon -Id $a.Id)) { [void](Invoke-WtPageSelection $a.Id -NoSave) }
            return $false
        }
    }
    if ($Purpose -eq 'check' -and @(Get-WtDataUnsaved).Count) {
        Show-WtMessage "데이터 폴더에 저장하지 못한 내용이 있습니다 ($((@(Get-WtDataUnsaved) | ForEach-Object Name) -join ', ')). 다시 저장한 뒤 시도하세요." '저장 확인' 'Warning'
        return $false
    }
    $true
}

<#
끝내기 전에 저장 통로를 확인한다. 아직 파일에 쓰이지 않은 내용을 말없이 버리고 끝내지 않는다.
  쓰는 중이면: 끝날 때까지 기다리는 창 (창은 멈추지 않고, 다 쓰면 저절로 닫힌다)
  쓰지 못하고 남은 내용이 있으면: [다시 시도] · [끝내기] · [취소]
사용자가 버리기를 고르면 $script:writingDropped. 계속해도 되면 $true, [취소]면 $false.
-NoCancel: 정리(OnExit)를 시작한 뒤라 취소가 없다. 창을 그냥 닫으면 다시 묻는다
#>
function Confirm-WtDataWrites([switch]$NoCancel) {
    while (-not $script:writingDropped) {
        if (Test-WtDataWriting) {
            if ($script:window -and -not $script:window.IsVisible) { Show-WtMainWindow }
            $choice = Show-WtWritingChoice exit -NoCancel:$NoCancel
            if ($choice -eq 'proceed') { $script:writingDropped = $true; break }
            if ($choice -eq 'cancel' -and -not $NoCancel) { return $false }
            continue
        }
        $left = @(Get-WtDataUnsaved)
        if (-not $left.Count) { break }
        if ($script:window -and -not $script:window.IsVisible) { Show-WtMainWindow }
        $text = "데이터 폴더에 저장하지 못한 내용이 있습니다 ($(($left | ForEach-Object Name) -join ', ')).`n$($left[0].Message)`n`n끝내면 이 내용은 사라집니다."
        $choice = Show-WtPendingChoice exit '데이터 폴더' -Text $text -NoCancel:$NoCancel
        if ($choice -eq 'retry') { Resume-WtDataWrites; continue }
        if ($choice -eq 'proceed') { $script:writingDropped = $true; break }
        if (-not $NoCancel) { return $false }
    }
    $true
}

<#
끝내기 전에 탭에 묻는다(Register-WtAddon -ConfirmExit). 끝내면 사라질 내용(저장하지 않은 편집 폼 등)이 있는 탭만 Pending이 $true다.
물을 탭이 있으면 트레이에 숨은 창을 띄우고 그 탭 화면을 보인 뒤 Confirm을 부른다(고칠 곳 · 저장 오류가 보이게).
화면을 옮길 때 떠나는 화면의 저장 확인은 건너뛴다: 그 저장은 바로 뒤 끝내기 저장 단계(Save-WtPendingChanges)가 맡고, 여기서 물으면 순서가 바뀐다.
하나라도 $false(취소 · 저장 실패)면 $false. 탭의 함수가 실패하면 알리고 끝내기를 막지 않는다(끌 수 없는 상태를 만들지 않는다)
#>
function Confirm-WtAddonExit {
    foreach ($a in @(Get-WtAddon -All)) {
        if (-not $a.ConfirmExit) { continue }
        $pending = $false
        try { $pending = (@(& $a.ConfirmExit.Pending) | Select-Object -Last 1) -eq $true } catch { Show-WtError $_ "끝내기 확인: $($a.Title)" }
        if (-not $pending) { continue }
        if ($script:window -and -not $script:window.IsVisible) { Show-WtMainWindow }
        if ($script:ui -and $script:current -ne $a.Id -and (Get-WtAddon -Id $a.Id)) { [void](Invoke-WtPageSelection $a.Id -NoSave) }
        $ok = $true
        try { $ok = (@(& $a.ConfirmExit.Confirm) | Select-Object -Last 1) -ne $false } catch { Show-WtError $_ "끝내기 확인: $($a.Title)" }
        if (-not $ok) { return $false }
    }
    $true
}

function Stop-WtApp {
    if (-not $script:exiting) {
        if ($script:exitAsking) { return $false }
        $script:exitAsking = $true
        try {
            $script:writingDropped = $false
            if (-not (Confirm-WtAddonExit)) { return $false }
            if (-not (Save-WtPendingChanges -Purpose exit)) { return $false }
            if (-not (Close-WtUtilityWindows)) { return $false }
            Flush-WtDeferredWrites
            if (-not (Confirm-WtDataWrites)) { return $false }
            foreach ($a in @(Get-WtAddon -All)) {
                if ($a.OnExit) { try { [void](& $a.OnExit) } catch { Show-WtError $_ "끝내기 전 저장: $($a.Title)" } }
            }
            Flush-WtDeferredWrites
            [void](Confirm-WtDataWrites -NoCancel)
        } finally { $script:exitAsking = $false }
    }
    $script:exiting = $true
    Stop-WtInstanceSignals   # 다시 켠 실행 보조는 이제 이 앱을 찾지 않고, 새 앱이 이 앱이 끝나기를 기다린다
    if ($script:writingDropped) { try { Stop-WtDataWrites } catch { } }   # 사용자가 기다리지 않고 끝내기를 골랐다
    try { Stop-WtAllWork } catch { }
    if ($script:warmTimer) { $script:warmTimer.Stop() }
    if ($script:badgeTimer) { $script:badgeTimer.Stop() }
    if ($script:navUpdate.Status -eq 'Pending') { [void]$script:navUpdate.Abort() }
    if ($script:frontTimer) { $script:frontTimer.Stop() }
    Stop-WtMainActivateLater
    try { Stop-WtAddonTicks } catch { }
    try { Clear-WtNotices } catch { }
    try { $script:notify.Visible = $false; $script:notify.Dispose() } catch { }
    try { if ($script:icon) { $script:icon.Dispose() } } catch { }
    if ($script:frame) { $script:frame.Continue = $false }
    $true
}

function Exit-WtApp {
    if (-not (Stop-WtApp)) { return }
    try { $script:window.Close() } catch { }
}

function Update-WtCloseTip {
    $script:ui.CloseButton.ToolTip = if ([bool](Get-WtSetting 'window.closeToTray')) { '닫기 (트레이에서 계속 실행)' } else { '닫기' }
}

function New-WtTrayMenu {
    $menu = [Windows.Forms.ContextMenuStrip]::new()
    [void]$menu.Items.Add('열기', $null, { Show-WtMainWindow })
    $pause = [Windows.Forms.ToolStripMenuItem]::new('알람 잠시 끄기')
    foreach ($mode in @(@('hour', '1시간'), @('today', '오늘 하루'), @('manual', '다시 켤 때까지'))) {
        $sub = [Windows.Forms.ToolStripMenuItem]::new($mode[1])
        $sub.Tag = $mode[0]
        $sub.Add_Click({ param($s, $e) [void](Set-WtNoticePause ([string]$s.Tag)) })
        [void]$pause.DropDownItems.Add($sub)
    }
    $resume = [Windows.Forms.ToolStripMenuItem]::new('알람 다시 켜기')
    $resume.Add_Click({ [void](Set-WtNoticePause off) })
    [void]$menu.Items.Add($pause)
    [void]$menu.Items.Add($resume)
    [void]$menu.Items.Add([Windows.Forms.ToolStripSeparator]::new())
    [void]$menu.Items.Add('종료', $null, { Exit-WtApp })
    $menu.Tag = @{ Pause = $pause; Resume = $resume }
    $menu.Add_Opening({ param($s, $e) Update-WtTrayMenu $s })
    Update-WtTrayMenu $menu
    $menu
}
function Update-WtTrayMenu($Menu, [datetime]$Now = (Get-Date)) {
    $state = try { Get-WtNoticePause $Now } catch { $null }
    $paused = $state -and $state.Paused
    $Menu.Tag.Pause.Visible = -not $paused
    $Menu.Tag.Resume.Visible = $paused
    if ($paused) { $Menu.Tag.Resume.Text = "알람 다시 켜기 ($($state.Text -replace '^알람 ', ''))" }
}

function New-WtTrayIcon([Drawing.Icon]$Icon) {
    $n = [Windows.Forms.NotifyIcon]::new()
    $n.Icon = $Icon
    $n.Text = 'WorkTool'
    $n.ContextMenuStrip = New-WtTrayMenu
    $n.Add_MouseDoubleClick({ Show-WtMainWindow })
    $n.Visible = $true
    $n
}

# ---- 예전 데이터 가져오기
function Import-WtLegacyData([switch]$Force) {
    if ($Force -and -not (Save-WtPendingChanges)) { throw '저장하지 못한 내용이 있어 가져오기를 취소했습니다.' }
    $result = @{ Folder = $null; Count = 0; Tabs = @(); At = $null }
    $targets = @(Get-WtAddon -All | Where-Object ImportLegacy)
    if (!$Force -and !(Get-WtSetting 'legacy.path')) {
        if (!$targets.Where({ !(Test-WtStore $_.Id) }, 'First').Count) { return $result }
    }
    $folder = $result.Folder = Find-WtLegacyFolder
    if (-not $folder) { return $result }
    foreach ($a in $targets) {
        if (-not $Force -and (Test-WtStore $a.Id)) { continue }
        $n = & $a.ImportLegacy $folder | Select-Object -Last 1
        if ($null -ne $n) {
            $result.Count += [int]$n
            $result.Tabs += "$($a.Title) $n"
        }
    }
    if ($result.Tabs.Count) {
        $result.At = Get-Date
        $script:lastImport = $result
    }
    $result
}

function Get-WtLastImport { $script:lastImport }

# ---- 시작
function Initialize-WtShellSettings {
    if ($script:settingHandlerRegistered) { return }
    Register-WtDataWriteHandler {
        if ($script:ui -and !$script:exiting -and !(Test-WtViewFiles $script:navData.ReadView.Files)) { Request-WtNavUpdate }
    }
    Register-WtSettingHandler {
        param($key, $value)
        if (-not $script:ui -or $script:exiting) { return }
        switch -Wildcard ($key) {
            'theme.color' { Update-WtAppIcon }
            'ui.opacity' { Set-WtOpacity }
            'window.closeToTray' { Update-WtCloseTip }
            'addons.disabled' { Update-WtNav }
            'notice.pausedUntil' { Update-WtStatusBar }
        }
    }
    $script:settingHandlerRegistered = $true
}

function Initialize-WtShellButtons {
    $script:ui.MinButton.Add_Click({ $script:window.WindowState = 'Minimized' })
    $script:ui.MaxButton.Add_Click({ Switch-WtMaximize })
    $script:ui.CloseButton.Add_Click({ $script:window.Close() })
    $script:ui.SettingsButton.Add_Click({ Select-WtPage '_settings' })
    $script:ui.HelpButton.Add_Click({ Select-WtPage '_help' })
    $script:ui.CaptureButton.Add_Click({ Request-WtQuickCapture })
}

function Start-WtApp {
    param([Parameter(Mandatory)][string]$AppRoot, [string]$ScriptPath = '', [hashtable]$Instance, [switch]$StartInTray, [scriptblock]$Progress = { })

    $script:exiting = $false
    $script:entryPath = $ScriptPath
    $script:instance = if ($Instance -and $Instance.Show -and $Instance.Capture) { $Instance } else { $null }
    $script:captureStale = $false; $script:captureFrom = $null
    $script:notify = $null
    $script:views = @{}
    $script:utilityWindows = @{}
    $script:current = $null
    $script:maxed = $false
    $script:fullscreen = $false
    $script:warmEnabled = $env:WORKTOOL_WARMUP -eq '1'
    $script:warmStarted = $false
    $script:warmQueue = $null
    if ($script:warmTimer) { $script:warmTimer.Stop() }
    $script:forceOpaque = $env:WORKTOOL_FORCE_OPAQUE -eq '1'
    Set-WtAppRoot $AppRoot -DeferPreparation
    $script:dataLock = Open-WtDataLock
    try {
    $script:crashed = $script:dataLock.Length -gt 0
    $script:dataLock.WriteByte(49)
    $script:dataLock.Flush()
    if ($script:crashed) { Write-WtErrorLog 'WorkTool' '지난번에 끝내기를 거치지 않고 꺼졌습니다.' }
    Initialize-WtSettings
    try { [void](Update-WtAutoHolidays -Years @([datetime]::Today.Year, ([datetime]::Today.Year + 1))) } catch { }
    $script:themeDict = New-WtThemeDictionary
    & $Progress 0.48

    $w = ConvertFrom-WtXaml $script:shellXaml
    $script:window = $w
    $script:ui = Get-WtNamedElements $w $script:shellXaml
    $w.Resources.MergedDictionaries.Add($script:themeDict)
    $w.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Base))
    if ($script:forceOpaque -or [double](Get-WtSetting 'ui.opacity') -ge 100) {
        $w.AllowsTransparency = $false
        $w.Opacity = 1.0
        $w.SetResourceReference([Windows.Window]::BackgroundProperty, 'B.WindowBg')
    }

    Update-WtAppIcon
    $w.Add_ContentRendered({ Update-WtAppIcon; Start-WtWarmUp })
    [void]$w.Dispatcher.BeginInvoke([Action]{ [Microsoft.Win32.SystemEvents]::add_SessionEnding({ $script:dataLock.SetLength(0) }) })
    $w.Add_Deactivated({ $script:leftAt = [datetime]::Now })
    $w.Add_Activated({ try { Invoke-WtMainActivated } catch { Show-WtError $_ '화면 새로 그리기' } })
    $w.Add_SizeChanged({
        foreach ($entry in $script:sidePanels) {
            if ($entry.Key.IsLoaded) { Update-WtSidePanel $entry.Value }
        }
    })
    $script:ui.StatusLeft.Add_SizeChanged({ param($s, $e) Set-WtStatusLayout $s })

    & $Progress 0.58

    Initialize-WtShellButtons

    $w.Add_StateChanged({
            if ($script:window.WindowState -eq 'Maximized') {
                $script:window.WindowState = 'Normal'
                Switch-WtMaximize
            }
        })

    $w.Add_LocationChanged({
            if ($script:settingBounds -or -not ($script:maxed -or $script:fullscreen)) { return }
            $script:maxed = $false
            $script:fullscreen = $false
            Update-WtMaxGlyph
        })

    $w.Add_Closing({
            param($s, $e)
            if (-not $script:exiting -and (Close-WtFirstWorkSetup -UseDefaults)) { $e.Cancel = $true; return }
            if ($script:exiting) { return }
            if (-not [bool](Get-WtSetting 'window.closeToTray')) { $e.Cancel = -not (Stop-WtApp); return }
            $e.Cancel = $true
            Hide-WtMainWindow
        })

    $w.Add_PreviewGotKeyboardFocus({ param($s, $e) Set-WtFocusIme $e.NewFocus })
    $w.Add_PreviewKeyDown({
            param($s, $e)
            try { Invoke-WtShellKey $e } catch { Show-WtError $_ '단축키' }
        })

    if ($global:WorkToolUnhandledHandler) {
        try { $w.Dispatcher.remove_UnhandledException($global:WorkToolUnhandledHandler) } catch { }
    }
    $global:WorkToolUnhandledHandler = [Windows.Threading.DispatcherUnhandledExceptionEventHandler] {
        param($s, $e)
        Show-WtError $e.Exception '처리되지 않은 오류'
        $e.Handled = $true
    }
    $w.Dispatcher.add_UnhandledException($global:WorkToolUnhandledHandler)

    Initialize-WtShellSettings

    try { [void](Import-WtLegacyData) } catch { Show-WtError $_ '예전 데이터 가져오기' }
    $script:notify = & $script:newTray $script:icon

    $script:frame = [Windows.Threading.DispatcherFrame]::new()
    $script:mainStarted = $false
    $inTray = $StartInTray -and $script:instance
    if ($inTray) {
        Start-WtInstanceTimer
        if (-not (Invoke-WtInstanceSignals)) { $inTray = $false }
    }
    Update-WtNav -BeforeFirstPage:(-not $script:mainStarted)
    Start-WtNavBadgeTimer
    [void](Start-WtAddonTicks)
    Update-WtCloseTip
    Set-WtOpacity
    if (-not $inTray -and -not $script:mainStarted) {
        & $Progress 0.7
        [void]$w.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{ & $Progress 1 })   # 첫 화면을 그린 바로 뒤
        Show-WtMainWindow
        Start-WtInstanceTimer
        [void](Invoke-WtInstanceSignals)
    }
    [void]$w.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::ApplicationIdle, [Action]{ [Diagnostics.Process]::GetCurrentProcess().PriorityClass = 'Normal' })
    if (-not $script:exiting) { [Windows.Threading.Dispatcher]::PushFrame($script:frame) }
    } finally {
        Stop-WtInstanceSignals
        if ($script:frontTimer) { $script:frontTimer.Stop() }
        Stop-WtMainActivateLater
        if ($script:badgeTimer) { $script:badgeTimer.Stop() }
        if ($script:warmTimer) { $script:warmTimer.Stop() }
        try { Stop-WtAddonTicks } catch { }
        try { Clear-WtNotices } catch { }
        $script:warmQueue = $null
        try {
            if ($script:notify) { $script:notify.Visible = $false; $script:notify.Dispose() }
            if ($script:icon) { $script:icon.Dispose() }
        } finally { Close-WtDataLock $script:dataLock }
    }
}

Export-ModuleMember -Function Get-WtWindow, Select-WtPage, Open-WtPage, Reset-WtViews, Update-WtNav, Update-WtNavBadges, Register-WtKeyOwner, Test-WtKeyOwned,
    New-WtSidePanel, Switch-WtPanelCycle, Set-WtOpacity, Test-WtOpacityNeedsRestart,
    Switch-WtMaximize, Switch-WtFullScreen, Show-WtMainWindow, Exit-WtApp, Import-WtLegacyData, Get-WtLastImport, Start-WtApp,
    New-WtTrayMenu, Update-WtTrayMenu, Get-WtLaunchTarget, Get-WtShortcutIconPath, Show-WtPendingChoice
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Shell.psm1 끝 ----

Export-ModuleMember -Function @()
