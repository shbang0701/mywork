# @wt-addon {"id":"active-tasks","title":"활성 작업","icon":59332,"group":"작업","order":70,"hooks":["SettingRows"],"styles":["Table"]}
# 활성 작업. 창/탭 제목은 메모리에만 두고, 새로 고침 설정만 Settings를 통해 저장한다.
# 수집/닫기는 화면 밖 작업(core\Work.psm1, 호출마다 새 MTA 실행 공간)에서 Windows 기본 UI Automation으로 처리한다.
$ErrorActionPreference = 'Stop'
$script:ui = @{}
$script:items = @()
$script:snapshotKey = $null
$script:snapshotVersion = 0
$script:listKey = $null
$script:visible = @()
$script:expanded = @{}
$script:job = $null
$script:timer = $null
$script:paused = $false
$script:next = [datetime]::MaxValue
$script:lastScan = $null
$script:resultText = ''
$script:lastError = ''
$script:appFilter = '*'
$script:sortColumn = 'DisplayTitle'
$script:sortDirection = 'Ascending'
Register-WtSettingDefault 'tasks.refresh' @{ mode = 'manual'; minutes = 5 }

function ConvertTo-WtTaskMinutes([string]$Text) {
    $value = 0
    if ($Text.Trim() -notmatch '^[0-9]+$' -or -not [int]::TryParse($Text.Trim(), [ref]$value) -or $value -lt 1 -or $value -gt 1440) {
        throw '1~1,440분 사이의 정수를 입력하세요.'
    }
    $value
}

function Get-WtTaskRefresh {
    $option = Get-WtSetting 'tasks.refresh'
    try {
        $minutes = ConvertTo-WtTaskMinutes ([string]$option.minutes)
        $mode = if ($option.mode -eq 'auto') { 'auto' } else { 'manual' }
        @{ mode = $mode; minutes = $minutes }
    } catch { @{ mode = 'manual'; minutes = 5 } }
}

function Set-WtTaskRefresh([string]$Mode, [string]$Minutes) {
    if ($Mode -notin @('manual', 'auto')) { throw '새로 고침 모드를 확인하세요.' }
    $value = ConvertTo-WtTaskMinutes $Minutes
    $previous = Get-WtTaskRefresh
    try { Set-WtSetting 'tasks.refresh' @{ mode = $Mode; minutes = $value } }
    catch {
        # Settings가 파일 쓰기 전에 메모리를 바꾸므로, 쓰기 실패 시 메모리도 되돌린다.
        try { Set-WtSetting 'tasks.refresh' $previous } catch { }
        throw
    }
    $script:next = [datetime]::UtcNow.AddMinutes($value)
    Sync-WtTaskTimer
    Update-WtTaskStatus
}

function Test-WtTaskAutoDue([string]$Mode, [datetime]$Now, [datetime]$Due, [bool]$Visible, [bool]$Paused, [bool]$Busy) {
    $Mode -eq 'auto' -and $Visible -and -not $Paused -and -not $Busy -and $Now -ge $Due
}

function Find-WtTaskItems([object[]]$Items, [string]$Query, [string]$App = '*') {
    $words = [regex]::Matches($Query, '\S+')
    if (-not $words.Count -and $App -eq '*') { return $Items }
    foreach ($row in $Items) {
        if ($App -ne '*' -and $row.AppKey -ne $App) { continue }
        $ok = $true
        foreach ($word in $words) {
            if ($row.DisplayTitle.IndexOf($word.Value, [StringComparison]::OrdinalIgnoreCase) -lt 0) { $ok = $false; break }
        }
        if ($ok) { $row }
    }
}

function Get-WtTaskCheckState([object[]]$Items) {
    $picked = $false; $unpicked = $false
    foreach ($row in $Items) {
        if (-not $row.CanClose) { continue }
        if ($row.Selected) { $picked = $true } else { $unpicked = $true }
        if ($picked -and $unpicked) { return $null }
    }
    $picked
}

# WorkTool을 띄운 터미널 · 편집기 같은 조상 프로세스. 그 창을 닫으면 WorkTool도 꺼지므로 표에는 보여 주되 닫지 않는다.
# 탐색기 · 시스템 프로세스에서 멈춘다(그 창들은 그대로 닫을 수 있게). 이미 끝난 부모의 PID를 다른 프로그램이 받았으면 시작 시각으로 걸러 낸다.
function Get-WtTaskHostIds {
    $ids = [Collections.Generic.List[int]]::new()
    $stop = @('explorer', 'svchost', 'sihost', 'services', 'wininit', 'winlogon', 'userinit', 'RuntimeBroker', 'csrss', 'smss')
    try {
        $child = Get-Process -Id $PID
        for ($depth = 0; $depth -lt 8; $depth++) {
            $parent = $child.Parent
            if (-not $parent -or $parent.ProcessName -in $stop -or $parent.StartTime -gt $child.StartTime) { break }
            $ids.Add($parent.Id)
            $child = $parent
        }
    } catch { }
    $ids.ToArray()
}

function Set-WtTaskSnapshot([object[]]$Items) {
    $key = ConvertTo-Json -Compress -Depth 5 -InputObject @($Items | Select-Object -Property * -ExcludeProperty Selected)
    $picked = @{}
    foreach ($row in $script:items) { if ($row.Selected) { $picked[$row.Id] = $true } }
    foreach ($row in $Items) { $row.Selected = $row.CanClose -and $picked.ContainsKey($row.Id) }
    if ($script:snapshotKey -cne $key) {
        $script:items = @($Items); $script:snapshotKey = $key; $script:snapshotVersion++
    }
    $script:lastScan = Get-Date
}

# 이 스크립트 블록은 같은 모듈의 소스다. 묶음 배포에서도 외부 파일/모듈이 필요 없다.
# Handles/BrowserNames는 격리된 검사에서만 주입한다. 실제 화면에서는 지정하지 않는다.
$script:worker = {
    param($request)
    $ErrorActionPreference = 'Stop'
    Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
    $A = [System.Windows.Automation.AutomationElement]
    $T = [Windows.Automation.TreeScope]
    $C = [Windows.Automation.ControlType]
    $all = [System.Windows.Automation.Condition]::TrueCondition

    function Get-Pattern($element, $pattern) {
        $value = $null
        if ($element.TryGetCurrentPattern($pattern, [ref]$value)) { return $value }
        $null
    }
    function Get-Identity($element) { $element.GetRuntimeId() -join '.' }
    function Get-TabTitle([string]$text) {
        # Edge가 탭 접근성 이름 끝에 늦게 덧붙이는 메모리 안내는 페이지 제목이 아니다.
        $text -replace '\s+-\s+(?:메모리 사용량|Memory usage)\s+-\s+[\d.,]+\s*(?:KB|MB|GB|TB)\s*$', ''
    }
    function Get-ProcessInfo([int]$number) {
        $p = Get-Process -Id $number -ErrorAction Stop
        try { @{ Name = $p.ProcessName; Start = $p.StartTime.ToUniversalTime().Ticks } } finally { $p.Dispose() }
    }
    function Get-TabClose($tab) {
        $condition = [System.Windows.Automation.PropertyCondition]::new($A::ControlTypeProperty, $C::Button)
        foreach ($button in $tab.FindAll($T::Descendants, $condition)) {
            $info = $button.Current
            if (($info.Name -match '^(Close tab|Close|탭 닫기|닫기)(\s|$)' -or $info.AutomationId -match '^(TabCloseButton|CloseTabButton)$') -and $info.IsEnabled) {
                $invoke = Get-Pattern $button ([System.Windows.Automation.InvokePattern]::Pattern)
                if ($invoke) { return $button }
            }
        }
        $null
    }
    function Get-Tabs($window) {
        $queue = [Collections.Generic.Queue[object]]::new()
        $queue.Enqueue(@{ Element = $window; Depth = 0 })
        $tabs = [Collections.Generic.List[object]]::new()
        $watch = [Diagnostics.Stopwatch]::StartNew()
        $seen = 0; $partial = $false
        while ($queue.Count) {
            if ($request.Cancel.Value -or $seen -ge 600 -or $watch.Elapsed.TotalSeconds -gt 4) { $partial = $true; break }
            $node = $queue.Dequeue(); $seen++
            $element = $node.Element
            try {
                $type = $element.Current.ControlType
                # 웹 페이지 본문으로 내려가지 않는다. 페이지 안 ARIA 탭을 브라우저 탭으로 오인하지 않는다.
                if ($type -eq $C::Document) { continue }
                if ($type -eq $C::TabItem) { $tabs.Add($element); continue }
                if ($node.Depth -ge 10) { $partial = $true; continue }
                foreach ($child in $element.FindAll($T::Children, $all)) {
                    $queue.Enqueue(@{ Element = $child; Depth = $node.Depth + 1 })
                }
            } catch { $partial = $true }
        }
        @{ Tabs = @($tabs.ToArray()); Partial = $partial }
    }
    function New-Row($windowInfo, $processInfo, [string]$windowId, [int]$ordinal, [string]$kind, [string]$title, [string]$runtime, [int]$tabIndex, [bool]$canClose, [string]$status) {
        $labels = @{ chrome = 'Google Chrome'; msedge = 'Microsoft Edge'; whale = '네이버 웨일'; EXCEL = 'Microsoft Excel'; WINWORD = 'Microsoft Word'; POWERPNT = 'Microsoft PowerPoint'; explorer = '파일 탐색기'; notepad = '메모장' }
        $appLabel = $processInfo.Name
        if ($labels.ContainsKey($appLabel)) { $appLabel = $labels[$appLabel] }
        [pscustomobject]@{
            Id = "${windowId}/${kind}/${runtime}"; AppKey = $processInfo.Name; AppLabel = $appLabel
            Title = $title; DisplayTitle = $title; Kind = $kind; KindLabel = $(if ($kind -eq 'tab') { '탭' } else { '창' })
            WindowKey = $windowId; WindowNumber = $ordinal; WindowLabel = "창 $ordinal"; TabIndex = $tabIndex
            ProcessId = $windowInfo.ProcessId; ProcessStart = $processInfo.Start; Handle = $windowInfo.NativeWindowHandle
            WindowRuntime = $windowInfo.Runtime; Runtime = $runtime; Status = $status; Selected = $false
            CanClose = $canClose; CloseHint = $(if ($canClose) { '닫을 항목 선택' } else { '이 항목은 여기서 닫을 수 없습니다. 원래 프로그램에서 확인하세요.' })
        }
    }
    function Read-Snapshot {
        $windows = @()
        if ($request.ContainsKey('Handles')) {
            if (-not @($request.Handles).Count -or @($request.Handles | Where-Object { -not $_ -or [long]$_ -le 0 }).Count) { throw '지정한 창 식별자가 없습니다. 전체 창 조회로 전환하지 않습니다.' }
            foreach ($handle in $request.Handles) { $windows += $A::FromHandle([intptr]$handle) }
        }
        else {
            $condition = [System.Windows.Automation.PropertyCondition]::new($A::ControlTypeProperty, $C::Window)
            $windows = @($A::RootElement.FindAll($T::Children, $condition))
        }
        $rows = [Collections.Generic.List[object]]::new()
        $ordinals = @{}; $failed = 0
        # 탭 단위로 다루는 Chromium 계열 브라우저. 탭을 못 읽으면 창 전체를 닫는 대신 '탭 확인 불가'로 둔다
        $browsers = if ($request.BrowserNames) { $request.BrowserNames } else { @('chrome', 'msedge', 'whale') }
        $hosts = @($request.HostProcessIds)
        foreach ($window in $windows) {
            if ($request.Cancel.Value) { break }
            try {
                $info = $window.Current
                if (-not $info.NativeWindowHandle -or $info.ProcessId -eq $request.SelfProcessId -or -not $info.Name) { continue }
                $wp = Get-Pattern $window ([System.Windows.Automation.WindowPattern]::Pattern)
                if ($wp -and $wp.Current.IsModal) { continue }
                if ($info.ClassName -in @('Shell_TrayWnd', 'Shell_SecondaryTrayWnd', 'Progman', 'WorkerW')) { continue }
                $processInfo = Get-ProcessInfo $info.ProcessId
                $windowRuntime = Get-Identity $window
                $wi = @{ ProcessId = $info.ProcessId; NativeWindowHandle = $info.NativeWindowHandle; Runtime = $windowRuntime }
                $windowId = '{0}:{1}:{2}:{3}' -f $info.ProcessId, $processInfo.Start, $info.NativeWindowHandle, $windowRuntime
                if (-not $ordinals.ContainsKey($processInfo.Name)) { $ordinals[$processInfo.Name] = 0 }
                $ordinals[$processInfo.Name]++
                $ordinal = $ordinals[$processInfo.Name]
                $minimized = $wp -and $wp.Current.WindowVisualState -eq 'Minimized'
                if ($info.ProcessId -in $hosts) {
                    $row = New-Row $wi $processInfo $windowId $ordinal 'window' $info.Name $windowRuntime 0 $false 'WorkTool 실행 중'
                    $row.CloseHint = 'WorkTool이 이 프로그램에서 실행 중입니다. 닫으면 WorkTool도 꺼지므로 여기서는 닫지 않습니다.'
                    $rows.Add($row)
                    continue
                }
                if ($processInfo.Name -notin $browsers) {
                    $status = if ($minimized) { '최소화' } elseif (-not $wp) { '닫기 지원 안 됨' } else { '' }
                    $rows.Add((New-Row $wi $processInfo $windowId $ordinal 'window' $info.Name $windowRuntime 0 ([bool]$wp) $status))
                    continue
                }
                $read = Get-Tabs $window
                $index = 0
                foreach ($tab in $read.Tabs) {
                    $index++
                    try {
                        $tabInfo = $tab.Current
                        $selection = Get-Pattern $tab ([System.Windows.Automation.SelectionItemPattern]::Pattern)
                        $states = @()
                        if ($selection -and $selection.Current.IsSelected) { $states += '현재 탭' }
                        if ($minimized) { $states += '최소화된 창' }
                        $close = Get-TabClose $tab
                        if (-not $close) { $states += '닫기 지원 안 됨' }
                        $title = if ($tabInfo.Name) { Get-TabTitle $tabInfo.Name } else { "제목 없는 탭 $index" }
                        $rows.Add((New-Row $wi $processInfo $windowId $ordinal 'tab' $title (Get-Identity $tab) $index ([bool]$close) ($states -join ' · ')))
                    } catch { $read.Partial = $true }
                }
                if (-not $read.Tabs.Count -or $read.Partial) {
                    $status = if ($read.Tabs.Count) { '일부 탭 확인 불가' } else { '탭 확인 불가' }
                    $rows.Add((New-Row $wi $processInfo $windowId $ordinal 'unavailable' $info.Name $windowRuntime 0 $false $status))
                }
            } catch { $failed++ }
        }
        foreach ($duplicates in @($rows | Where-Object Kind -eq 'tab' | Group-Object WindowKey, Title | Where-Object Count -gt 1)) {
            foreach ($row in $duplicates.Group) { $row.DisplayTitle = '{0} (탭 {1})' -f $row.Title, $row.TabIndex }
        }
        @{ Items = @($rows.ToArray()); FailedWindows = $failed; Canceled = [bool]$request.Cancel.Value }
    }
    function Find-Target($target) {
        $processInfo = Get-ProcessInfo $target.ProcessId
        if ($processInfo.Start -ne $target.ProcessStart) { throw '프로그램이 다시 시작되었습니다. 새로 고침하세요.' }
        $window = $A::FromHandle([intptr]$target.Handle)
        if ($window.Current.ProcessId -ne $target.ProcessId -or (Get-Identity $window) -ne $target.WindowRuntime) { throw '창이 바뀌었습니다. 새로 고침하세요.' }
        $wp = Get-Pattern $window ([System.Windows.Automation.WindowPattern]::Pattern)
        if ($wp -and $wp.Current.WindowInteractionState -eq 'BlockedByModalWindow') { throw '원래 프로그램의 확인창을 처리하세요.' }
        if ($target.Kind -eq 'window') { return $window }
        if ($target.Kind -ne 'tab') { throw '닫기를 지원하지 않는 항목입니다.' }
        $read = Get-Tabs $window
        foreach ($tab in $read.Tabs) { if ((Get-Identity $tab) -eq $target.Runtime) { return $tab } }
        if ($read.Partial) { throw '탭을 다시 확인하지 못했습니다.' }
        $null
    }
    if ($request.Action -eq 'scan') { Read-Snapshot; return }
    $results = [Collections.Generic.List[object]]::new()
    foreach ($target in $request.Targets) {
        $state = 'failed'; $message = ''
        try {
            if ($request.Cancel.Value) { $state = 'canceled'; $message = '취소됨' }
            elseif ($target.ProcessId -in @($request.HostProcessIds)) { throw 'WorkTool이 실행 중인 프로그램이라 닫지 않습니다.' }
            else {
                $element = Find-Target $target
                if (-not $element) { $state = 'gone'; $message = '이미 없음' }
                else {
                    $currentTitle = if ($target.Kind -eq 'tab') { Get-TabTitle $element.Current.Name } else { $element.Current.Name }
                    if ($currentTitle -ne $target.Title) { throw '제목이 바뀌었습니다. 새로 고침 후 다시 선택하세요.' }
                    if ($target.Kind -eq 'window') {
                        $pattern = Get-Pattern $element ([System.Windows.Automation.WindowPattern]::Pattern)
                        if (-not $pattern) { throw '이 창은 여기서 닫을 수 없습니다.' }
                        $pattern.Close()
                    } else {
                        $button = Get-TabClose $element
                        if (-not $button) { throw '이 탭은 여기서 닫을 수 없습니다.' }
                        $pattern = Get-Pattern $button ([System.Windows.Automation.InvokePattern]::Pattern)
                        $pattern.Invoke()
                    }
                    $state = 'confirmation'; $message = '확인 필요'
                    for ($attempt = 0; $attempt -lt 10; $attempt++) {
                        if ($request.Cancel.Value) { break }
                        [Threading.Thread]::Sleep(150)
                        try {
                            # 닫힌 탭의 원래 UIA 요소를 먼저 확인한다. 다른 UI 영역을 못 읽어도 이 요소의 소멸은 확인할 수 있다.
                            [void]$element.GetCurrentPropertyValue($A::NameProperty, $true)
                            if (-not (Find-Target $target)) { $state = 'closed'; $message = '닫힘'; break }
                        } catch [Windows.Automation.ElementNotAvailableException] { $state = 'closed'; $message = '닫힘'; break }
                        catch {
                            $message = '확인 필요: ' + $_.Exception.Message
                            if ($_.Exception.Message -eq '원래 프로그램의 확인창을 처리하세요.') { break }
                        }
                    }
                }
            }
        } catch { $message = $_.Exception.Message }
        $results.Add([pscustomobject]@{ Id = $target.Id; Title = $target.DisplayTitle; State = $state; Message = $message })
    }
    @{ Results = @($results.ToArray()) }
}

function Get-WtTaskWorker { $script:worker }

# 수집 · 닫기 하나는 화면 밖 작업 하나(core\Work.psm1)다. 호출마다 새 실행 공간 · 새 스레드이고, 끝나면 버린다.
# 응답 없는 프로그램을 기다리는 중에 앱을 끄면 기다리지 않고 버린다.
function Start-WtTaskJob([string]$Action, [object[]]$Targets = @()) {
    if ($script:job) { return }
    $cancel = [hashtable]::Synchronized(@{ Value = $false })
    # 부모 조회도 배경에서 한다. 함수와 작업 본문을 스크립트 하나에 그대로 넣어 지역 범위로 돌린다.
    $runner = "param(`$request)`ntry {`nfunction Get-WtTaskHostIds {`n$((Get-Command Get-WtTaskHostIds).Definition)`n}`n" +
        "`$request.HostProcessIds = @(Get-WtTaskHostIds)`n& {`n$($script:worker.ToString())`n} `$request`n} finally { `$Error.Clear() }"
    $request = @{ Action = $Action; Targets = $Targets; SelfProcessId = $PID; Cancel = $cancel }
    $work = Start-WtWork -Script $runner -ArgumentList (, $request) -Session Default -OnDone { param($w) Complete-WtTaskJob $w }
    $script:job = @{ Work = $work; Cancel = $cancel; Action = $Action; Started = [datetime]::UtcNow }
    Sync-WtTaskTimer
    Update-WtTaskStatus
}

# 작업이 끝났을 때 (화면 스레드, core\Work.psm1이 부른다)
function Complete-WtTaskJob($Work) {
    if (-not $script:job -or -not [object]::ReferenceEquals($script:job.Work, $Work)) { return }
    $job = $script:job; $script:job = $null
    $scanNext = $false
    try {
        if ($Work.State -ne 'done') { throw $(if ($Work.Exception) { $Work.Exception } else { '작업을 완료하지 못했습니다.' }) }
        if ($Work.Result -isnot [Collections.IDictionary]) { throw '작업 결과가 없습니다.' }
        $result = $Work.Result
        if ($job.Action -eq 'scan') {
            if (-not $result.Canceled) {
                $previousCount = $script:items.Count
                Set-WtTaskSnapshot @($result.Items)
                $script:lastError = if ($result.FailedWindows) { "창 $($result.FailedWindows)개를 읽지 못했습니다. 해당 프로그램을 확인한 뒤 새로 고침하세요." } else { '' }
                Update-WtTaskList -KeepSelection
                if ($previousCount -ne $script:items.Count) { Update-WtNavBadges }
            }
        } else {
            $counts = @{}
            foreach ($state in 'closed', 'gone', 'confirmation', 'failed', 'canceled') { $counts[$state] = @($result.Results | Where-Object State -eq $state).Count }
            $script:resultText = '{0:HH:mm:ss} 처리: 닫힘 {1} · 이미 없음 {2} · 확인 필요 {3} · 실패 {4} · 취소 {5}' -f (Get-Date), $counts.closed, $counts.gone, $counts.confirmation, $counts.failed, $counts.canceled
            $script:ui.Result.ToolTip = ($result.Results | ForEach-Object { "$($_.Title): $($_.Message)" }) -join "`n"
            $script:lastError = if ($counts.confirmation -or $counts.failed) { '원래 프로그램에서 저장 확인이나 닫기 결과를 확인하세요. 처리 결과에 마우스를 올리면 항목별 결과가 보입니다.' } else { '' }
            $scanNext = $true
        }
    } catch { $script:lastError = '작업을 완료하지 못했습니다. 다시 시도하세요.'; $script:ui.Status.ToolTip = $_.Exception.Message }
    $option = Get-WtTaskRefresh; $script:next = [datetime]::UtcNow.AddMinutes($option.minutes)
    Update-WtTaskStatus
    if ($scanNext) { Start-WtTaskJob 'scan' }
    Sync-WtTaskTimer
}

function Sync-WtTaskTimer {
    if (-not $script:timer) { return }
    $need = $script:job -or ($script:ui.Count -and $script:ui.Root.IsVisible -and (Get-WtTaskRefresh).mode -eq 'auto')
    if ($need) { $script:timer.Start() } else { $script:timer.Stop() }
}

function Invoke-WtTaskTick {
    Update-WtWork   # 끝난 작업을 지금 거둔다 (보통은 core\Work.psm1의 타이머가 먼저 거둔다)
    Sync-WtTaskTimer
    if (-not $script:timer -or -not $script:timer.IsEnabled) { return }
    $window = Get-WtWindow
    $visible = $script:ui.Root.IsVisible -and $window -and $window.IsVisible -and $window.WindowState -ne 'Minimized'
    $option = Get-WtTaskRefresh
    if (Test-WtTaskAutoDue $option.mode ([datetime]::UtcNow) $script:next ([bool]$visible) $script:paused ([bool]$script:job)) { Start-WtTaskJob 'scan' }
    if ($script:job -and ([datetime]::UtcNow - $script:job.Started).TotalSeconds -gt 10) { $script:ui.Status.Text = '응답을 기다리는 중입니다. 취소하면 다음 항목부터 중단합니다.' }
}

# 끝낼 때: 남은 수집 · 닫기는 취소 표시만 하고 기다리지 않고 버린다 (응답 없는 프로그램이 돌려주지 않을 수 있다)
function Stop-WtTasks {
    if ($script:timer) { $script:timer.Stop(); $script:timer = $null }
    if ($script:job) {
        $job = $script:job; $script:job = $null; $job.Cancel.Value = $true
        Stop-WtWork $job.Work
    }
}

function Update-WtTaskGroupCheck($Check) {
    # 그룹 클릭과 같은 원본을 쓴다. 머리글 하나가 뜰 때 다른 그룹은 갱신하지 않는다.
    $rows = $Check.DataContext.Items
    $Check.IsChecked = Get-WtTaskCheckState $rows
    $enabled = $false
    foreach ($row in $rows) { if ($row.CanClose) { $enabled = $true; break } }
    $Check.IsEnabled = $enabled
    $Check.ToolTip = if ($enabled) { $null } else { '이 프로그램에는 여기서 닫을 수 있는 항목이 없습니다.' }
}

function Update-WtTaskStatus {
    if (-not $script:ui.Count) { return }
    $option = Get-WtTaskRefresh
    $script:ui.Mode.Text = if ($option.mode -eq 'auto') { "자동 · $($option.minutes)분" } else { '수동' }
    $script:ui.Manual.IsChecked = $option.mode -eq 'manual'; $script:ui.Auto.IsChecked = $option.mode -eq 'auto'
    $picked = 0
    foreach ($row in $script:items) { if ($row.Selected -and $row.CanClose) { $picked++ } }
    $script:ui.Close.Content = if ($picked) { "선택 닫기 $picked" } else { '선택 닫기' }
    $script:ui.Close.ToolTip = if ($picked) { $null } else { '닫을 항목을 먼저 고르세요' }
    $script:ui.Close.IsEnabled = $picked -gt 0 -and -not $script:job
    $script:ui.Refresh.IsEnabled = -not $script:job
    $script:ui.Cancel.IsEnabled = [bool]$script:job
    $script:ui.Cancel.Visibility = if ($script:job) { 'Visible' } else { 'Collapsed' }
    $script:ui.Status.Text = if ($script:job) { if ($script:job.Cancel.Value) { '취소 요청됨 · 현재 항목의 응답을 기다립니다' } else { '처리 중…' } }
        elseif ($script:lastError) { $script:lastError }
        elseif ($script:lastScan) { '{0}개 선택 · {1}개 표시 · 마지막 수집 {2:HH:mm:ss}' -f $picked, $script:visible.Count, $script:lastScan }
        else { '새로 고침하면 실행 중인 창과 탭을 표시합니다.' }
    $script:ui.Result.Text = $script:resultText
    $script:ui.Result.Visibility = if ($script:resultText) { 'Visible' } else { 'Collapsed' }
    $script:ui.Empty.Text = if ($script:items.Count) { '검색 결과가 없습니다.' } else { '표시할 창이나 탭이 없습니다.' }
    $script:ui.Empty.Visibility = if ($script:visible.Count -or $script:job) { 'Collapsed' } else { 'Visible' }
    foreach ($check in @($script:ui.GroupChecks.get_Values())) { Update-WtTaskGroupCheck $check }
}

function Get-WtTaskListKey {
    ConvertTo-Json -Compress -Depth 4 -InputObject @($script:snapshotVersion, $script:ui.Search.Text, $script:appFilter, $script:sortColumn, $script:sortDirection, @($script:items | Where-Object Selected | ForEach-Object Id))
}

function Update-WtTaskList([switch]$KeepSelection) {
    if (-not $script:ui.Count) { return }
    if (-not $KeepSelection) { foreach ($row in $script:items) { $row.Selected = $false } }
    $key = Get-WtTaskListKey
    if ($script:listKey -ceq $key) { Update-WtTaskStatus; return }
    $scroll = Get-WtVisualChild $script:ui.Grid ([Windows.Controls.ScrollViewer])
    $offset = if ($scroll) { $scroll.VerticalOffset } else { 0 }
    $script:visible = @(Find-WtTaskItems $script:items $script:ui.Search.Text $script:appFilter)
    $list = [Collections.ObjectModel.ObservableCollection[object]]::new()
    foreach ($row in $script:visible) { $list.Add($row) }
    $view = [Windows.Data.ListCollectionView]::new($list)
    $view.GroupDescriptions.Add([Windows.Data.PropertyGroupDescription]::new('AppLabel'))
    $view.SortDescriptions.Add([ComponentModel.SortDescription]::new('AppLabel', 'Ascending'))
    $view.SortDescriptions.Add([ComponentModel.SortDescription]::new($script:sortColumn, $script:sortDirection))
    $script:ui.GroupChecks = @{}
    if ($script:ui.LoadedRows) { $script:ui.LoadedRows.Clear() }
    $script:ui.Grid.ItemsSource = $view
    $script:ui.Grid.UpdateLayout()
    if ($scroll) { $scroll.ScrollToVerticalOffset($offset) }
    Update-WtTaskStatus
    $script:listKey = $key
}

# 보조 키(Ctrl · Shift · Alt) 상태. 검사는 이 함수를 바꿔 실제 키보드 없이 흉내 낸다
function Get-WtTaskModifiers { [Windows.Input.Keyboard]::Modifiers }

function Find-WtTaskRow($Root, [string]$Id) {
    if ($Root -is [Windows.Controls.DataGridRow]) { if ([string]$Root.Item.Id -eq $Id) { return $Root }; return $null }
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) {
        $found = Find-WtTaskRow ([Windows.Media.VisualTreeHelper]::GetChild($Root, $i)) $Id
        if ($found) { return $found }
    }
    $null
}

function Show-WtTaskRefreshDialog {
    if ($script:paused) { return }
    $script:paused = $true
    try {
        $option = Get-WtTaskRefresh
        $dialog = New-WtModal '자동 새로 고침'
        [void](Add-WtChild $dialog.Body (New-WtText '새로 고침 간격'))
        $input = New-WtMinuteInput $option.minutes; [void](Add-WtChild $dialog.Body $input.Root)
        [void](Add-WtChild $dialog.Body (New-WtText '1~1,440분 사이의 정수를 입력하세요.' 'T.Sub'))
        [void](Add-WtChild $dialog.Body (New-WtText '활성 작업 탭을 보는 동안 자동으로 갱신합니다.' 'T.Sub'))
        $apply = New-WtButton '적용' -Kind Primary; $apply.IsDefault = $true
        $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
        $dialog.Window.Tag = @{ Box = $input.Box; Error = $dialog.Error }
        $apply.Tag = $dialog.Window
        $apply.Add_Click({
            param($s, $e)
            $w = $s.Tag
            try { Set-WtTaskRefresh 'auto' $w.Tag.Box.Text; $w.DialogResult = $true }
            catch { $w.Tag.Error.Text = $_.Exception.Message; $w.Tag.Error.Visibility = 'Visible'; [void]$w.Tag.Box.Focus() }
        })
        [void](Add-WtChild $dialog.Buttons $apply); [void](Add-WtChild $dialog.Buttons $cancel)
        $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Box.Focus(); $s.Tag.Box.SelectAll() })
        [void]$dialog.Window.ShowDialog()
    } finally { $script:paused = $false }
}

function Close-WtSelectedTasks {
    if ($script:job -or $script:paused) { return }
    $targets = @($script:items | Where-Object { $_.Selected -and $_.CanClose } | ForEach-Object { $_.PSObject.Copy() })
    if (-not $targets.Count) { return }
    $script:paused = $true
    $accepted = $false
    try {
        $dialog = New-WtModal "선택한 $($targets.Count)개 항목을 닫을까요?"
        $summary = '창 {0}개 · 탭 {1}개' -f @($targets | Where-Object Kind -eq 'window').Count, @($targets | Where-Object Kind -eq 'tab').Count
        [void](Add-WtChild $dialog.Body (New-WtText $summary 'T.Sub'))
        $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.MaxHeight = 320; $scroll.VerticalScrollBarVisibility = 'Auto'
        $list = New-WtStack Vertical 8
        foreach ($target in $targets) {
            [void](Add-WtChild $list (New-WtText $target.DisplayTitle))
            [void](Add-WtChild $list (New-WtText "$($target.AppLabel) · $($target.WindowLabel) · $($target.KindLabel)" 'T.Sub'))
        }
        $scroll.Content = $list; [void](Add-WtChild $dialog.Body $scroll)
        [void](Add-WtChild $dialog.Body (New-WtText '저장 확인은 원래 프로그램에서 처리하세요.' 'T.Sub'))
        $close = New-WtButton '닫기' -Kind Danger; $close.Tag = $dialog.Window
        $close.Add_Click({ param($s, $e) $s.Tag.DialogResult = $true })
        $cancel = New-WtButton '취소'; $cancel.IsCancel = $true; $dialog.Window.Tag = $cancel
        [void](Add-WtChild $dialog.Buttons $close); [void](Add-WtChild $dialog.Buttons $cancel)
        $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Focus() })
        $accepted = $dialog.Window.ShowDialog() -eq $true
    } finally { $script:paused = $false }
    if ($accepted) { Start-WtTaskJob 'close' $targets }
}

function New-WtActiveTasksView {
    Stop-WtTasks
    $script:listKey = $null
    $script:ui = @{}
    $page = New-WtTaskPage
    # 머리줄: 제목 · 찾기 · 프로그램 고르기 + 오른쪽 명령 (값 문서 8절 활성 작업)
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Card.Head'
    [Windows.Controls.DockPanel]::SetDock($head, 'Top'); [void]$page.Panel.Children.Add($head)
    $title = New-WtText '활성 작업' 'Task.Title'
    [Windows.Controls.DockPanel]::SetDock($title, 'Left'); [void]$head.Children.Add($title)
    $actions = New-WtStack Horizontal 8; $actions.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($actions, 'Right'); [void]$head.Children.Add($actions)
    $tools = [Windows.Controls.Grid]::new(); $tools.VerticalAlignment = 'Center'
    $toolColumns = @([Windows.Controls.ColumnDefinition]::new(), [Windows.Controls.ColumnDefinition]::new(), [Windows.Controls.ColumnDefinition]::new())
    $toolColumns[0].Width = [Windows.GridLength]::new(3, 'Star'); $toolColumns[0].MaxWidth = 280
    $toolColumns[1].Width = [Windows.GridLength]::Auto
    $toolColumns[2].Width = [Windows.GridLength]::new(1, 'Star')
    foreach ($column in $toolColumns) { $tools.ColumnDefinitions.Add($column) }
    [void]$head.Children.Add($tools)
    $search = New-WtSearchBox '이름으로 찾기'
    $search.Box.Add_TextChanged({ Update-WtTaskList })
    [void]$tools.Children.Add($search.Root)
    $filter = New-WtButton ''; Set-WtStyle $filter 'Task.Filter'
    $filterText = New-WtText '모든 프로그램'; $filterText.VerticalAlignment = 'Center'
    $filterChevron = New-WtIcon 0xE70D; Set-WtResource $filterChevron 'FontSize' 'F.Small'
    $filterRow = New-WtStack Horizontal 8; [void](Add-WtChild $filterRow $filterText); [void](Add-WtChild $filterRow $filterChevron)
    $filter.Content = $filterRow
    [Windows.Controls.Grid]::SetColumn($filter, 1)
    $filter.Add_Click({
        param($s, $e)
        $menu = New-WtContextMenu
        $options = @([pscustomobject]@{ AppKey = '*'; AppLabel = '모든 프로그램' }) + @($script:items | Sort-Object AppLabel -Unique)
        foreach ($option in $options) {
            $mi = [Windows.Controls.MenuItem]::new(); $mi.Header = $option.AppLabel; $mi.Tag = $option.AppKey
            $mi.IsChecked = $script:appFilter -eq $option.AppKey
            $mi.Add_Click({ param($sender, $event) $script:appFilter = $sender.Tag; $script:ui.FilterText.Text = $sender.Header; Update-WtTaskList })
            [void]$menu.Items.Add($mi)
        }
        $s.ContextMenu = $menu; $menu.PlacementTarget = $s; $menu.IsOpen = $true
    })
    [void]$tools.Children.Add($filter)
    $mode = New-WtText '' 'T.Sub'; $mode.VerticalAlignment = 'Center'
    [void](Add-WtChild $actions $mode)
    $refresh = New-WtButton '새로 고침' -Kind Primary -Icon 0xE72C -ToolTip "새로 고침 (F5)`n우클릭: 수동 / 자동"
    $refresh.Add_Click({ Start-WtTaskJob 'scan' })
    $menu = New-WtContextMenu
    $manual = [Windows.Controls.MenuItem]::new(); $manual.Header = '수동'
    $manual.Add_Click({ try { $option = Get-WtTaskRefresh; Set-WtTaskRefresh 'manual' $option.minutes } catch { Show-WtError $_ '새로 고침 설정' } })
    $auto = [Windows.Controls.MenuItem]::new(); $auto.Header = '자동…'; $auto.Add_Click({ Show-WtTaskRefreshDialog })
    [void]$menu.Items.Add($manual); [void]$menu.Items.Add($auto); $refresh.ContextMenu = $menu
    $menu.Add_Opened({ Update-WtTaskStatus })
    [Windows.Controls.ContextMenuService]::SetShowOnDisabled($refresh, $true)
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($refresh, $true)
    [void](Add-WtChild $actions $refresh)
    $close = New-WtButton '선택 닫기' -Kind Danger
    $close.Add_Click({ Close-WtSelectedTasks }); [void](Add-WtChild $actions $close)
    # 아래 줄: 상태 + 처리 중에만 보이는 취소
    $bottom = [Windows.Controls.DockPanel]::new(); Set-WtStyle $bottom 'Card.Foot'
    $cancel = New-WtButton '취소' -Kind Link; $cancel.Visibility = 'Collapsed'
    $cancel.Add_Click({ if ($script:job) { $script:job.Cancel.Value = $true; Update-WtTaskStatus } })
    [Windows.Controls.DockPanel]::SetDock($cancel, 'Right'); [void]$bottom.Children.Add($cancel)
    $lines = New-WtStack Vertical 4; $lines.VerticalAlignment = 'Center'
    $status = New-WtText '' 'T.Sub'; $result = New-WtText '' 'T.Sub'
    [void](Add-WtChild $lines $status); [void](Add-WtChild $lines $result)
    [void]$bottom.Children.Add($lines)
    [Windows.Controls.DockPanel]::SetDock($bottom, 'Bottom'); [void]$page.Panel.Children.Add($bottom)
    $area = [Windows.Controls.Grid]::new(); Set-WtStyle $area 'Card.Body'
    $grid = New-WtTaskGrid; [void]$area.Children.Add($grid)
    $empty = New-WtText '' 'T.Sub'; $empty.HorizontalAlignment = 'Center'; $empty.VerticalAlignment = 'Center'; $empty.IsHitTestVisible = $false
    [void]$area.Children.Add($empty); [void]$page.Panel.Children.Add($area)
    $script:ui = @{ Root = $page.Root; Grid = $grid; Empty = $empty; Search = $search.Box; Filter = $filter; FilterText = $filterText; Mode = $mode; Refresh = $refresh; Manual = $manual; Auto = $auto; Close = $close; Cancel = $cancel; Status = $status; Result = $result; GroupChecks = @{} }
    $script:ui.LoadedRows = [Collections.Generic.HashSet[Windows.Controls.DataGridRow]]::new()
    $grid.Add_LoadingRow({
        param($s, $e)
        $e.Row.Tag = if ($e.Row.Item.Selected) { 'Selected' } else { '' }
        [void]$script:ui.LoadedRows.Add($e.Row)
    })
    $grid.Add_UnloadingRow({ param($s, $e) [void]$script:ui.LoadedRows.Remove($e.Row) })
    $grid.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{
        param($s, $e)
        $check = $e.OriginalSource
        if ($check -isnot [Windows.Controls.CheckBox]) { return }
        if ($check.Tag -eq 'group') {
            foreach ($item in $check.DataContext.Items) {
                if ($item.CanClose) { $item.Selected = $check.IsChecked -eq $true }
            }
            foreach ($row in $script:ui.LoadedRows) {
                if ($row.Item.AppLabel -ne $check.DataContext.Name -or -not $row.Item.CanClose) { continue }
                $row.Tag = if ($row.Item.Selected) { 'Selected' } else { '' }
                $box = Get-WtVisualChild $row ([Windows.Controls.CheckBox])
                if ($box -and $box.Tag -eq 'task') {
                    $box.SetCurrentValue([Windows.Controls.Primitives.ToggleButton]::IsCheckedProperty, [bool]$row.Item.Selected)
                }
            }
        } elseif ($check.Tag -eq 'task') {
            $check.DataContext.Selected = $check.IsChecked -eq $true
            $row = [Windows.Controls.DataGridRow]::GetRowContainingElement($check)
            $row.Tag = if ($check.DataContext.Selected) { 'Selected' } else { '' }
        } else { return }
        $script:listKey = Get-WtTaskListKey
        Update-WtTaskStatus
        [void]$check.Focus()
    })
    # Loaded는 자식에서 버블링하지 않으므로 GroupItem 스타일에서 직접 받는다.
    $groupStyle = [Windows.Style]::new([Windows.Controls.GroupItem], $grid.GroupStyle[0].ContainerStyle)
    $groupStyle.Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::LoadedEvent, [Windows.RoutedEventHandler]{
        param($s, $e)
        $check = Get-WtVisualChild $s ([Windows.Controls.CheckBox])
        if ($check -and $check.Tag -eq 'group') {
            $script:ui.GroupChecks[$check.DataContext.Name] = $check; Update-WtTaskGroupCheck $check
        }
        $element = Get-WtVisualChild $s ([Windows.Controls.Expander])
        if ($element -and $element.Tag -eq 'task-group') {
            if ($script:expanded.ContainsKey($element.DataContext.Name)) { $element.IsExpanded = $script:expanded[$element.DataContext.Name] }
        }
    }))
    $grid.GroupStyle[0].ContainerStyle = $groupStyle
    $groupHandler = [Windows.RoutedEventHandler]{ param($s, $e) if ($e.OriginalSource -is [Windows.Controls.Expander] -and $e.OriginalSource.IsLoaded) { $script:expanded[$e.OriginalSource.DataContext.Name] = $e.OriginalSource.IsExpanded } }
    $grid.AddHandler([Windows.Controls.Expander]::ExpandedEvent, $groupHandler)
    $grid.AddHandler([Windows.Controls.Expander]::CollapsedEvent, $groupHandler)
    $grid.Add_Sorting({
        param($s, $e)
        $e.Handled = $true
        if ($script:sortColumn -eq $e.Column.SortMemberPath) { $script:sortDirection = if ($script:sortDirection -eq 'Ascending') { 'Descending' } else { 'Ascending' } }
        else { $script:sortColumn = $e.Column.SortMemberPath; $script:sortDirection = 'Ascending' }
        foreach ($column in $s.Columns) { $column.SortDirection = $null }
        $e.Column.SortDirection = $script:sortDirection
        Update-WtTaskList -KeepSelection
    })
    # 화면 단축키. 포커스가 왼쪽 메뉴 · 창 자체에 있어도 셸이 이 처리기에 다시 올려 준다
    $page.Root.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'F5') { Start-WtTaskJob 'scan'; $e.Handled = $true }
        if ($e.Key -eq 'F' -and ((Get-WtTaskModifiers) -band [Windows.Input.ModifierKeys]::Control)) { [void]$script:ui.Search.Focus(); $e.Handled = $true }
    })
    $script:timer = [Windows.Threading.DispatcherTimer]::new()
    $script:timer.Interval = [timespan]::FromMilliseconds(250); $script:timer.Add_Tick({ Invoke-WtTaskTick })
    $page.Root.Add_Loaded({ Sync-WtTaskTimer })
    $page.Root.Add_Unloaded({ Sync-WtTaskTimer })
    $page.Root.Add_IsVisibleChanged({ Sync-WtTaskTimer })
    Update-WtTaskList -KeepSelection
    $page.Root
}

# 설정 → 기능 → 활성 작업: 새로 고침 수동 · 자동과 간격(분). 자동일 때만 간격을 보인다
function New-WtTaskSettingRows {
    $option = Get-WtTaskRefresh
    $col = New-WtStack Vertical 4; $line = New-WtStack Horizontal 8; $line.HorizontalAlignment = 'Right'
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.Width = 56; $box.MaxLength = 4; $box.Text = [string]$option.minutes
    [Windows.Automation.AutomationProperties]::SetName($box, '새로 고침 간격 (분)')
    $unit = New-WtText '분마다' 'T.Body'; $unit.VerticalAlignment = 'Center'; Set-WtResource $unit Foreground 'B.Text.Secondary'
    $problem = New-WtText '' 'T.Error'; $problem.Visibility = 'Collapsed'; $problem.HorizontalAlignment = 'Right'
    $script:settingUi = @{ Box = $box; Unit = $unit; Error = $problem; Mode = $option.mode }
    $mode = New-WtSegmented @(@('manual', '수동'), @('auto', '자동')) $option.mode 'WtTaskRefresh' { param($value) $script:settingUi.Mode = $value; Save-WtTaskSetting }
    [Windows.Automation.AutomationProperties]::SetName($mode, '새로 고침')
    $box.Add_LostKeyboardFocus({ Save-WtTaskSetting })
    $box.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Save-WtTaskSetting; $e.Handled = $true } })
    foreach ($item in $box, $unit, $mode) { [void](Add-WtChild $line $item) }
    [void](Add-WtChild $col $line); [void](Add-WtChild $col $problem)
    Update-WtTaskSetting
    @{ Group = '목록'; Label = '새로 고침'; Control = $col; Note = '자동은 이 화면을 보고 있을 때만 새로 고칩니다.' }
}
function Update-WtTaskSetting([string]$Reason) {
    $ui = $script:settingUi
    $ui.Box.Visibility = $ui.Unit.Visibility = if ($ui.Mode -eq 'auto') { 'Visible' } else { 'Collapsed' }
    $ui.Error.Text = $Reason; $ui.Error.Visibility = if ($Reason) { 'Visible' } else { 'Collapsed' }
    Set-WtInputError $ui.Box $Reason
}
function Save-WtTaskSetting {
    $ui = $script:settingUi; $now = Get-WtTaskRefresh; $reason = ''
    $minutes = if ($ui.Mode -eq 'auto') { $ui.Box.Text } else { [string]$now.minutes }
    if ($ui.Mode -cne $now.mode -or $minutes.Trim() -cne [string]$now.minutes) {
        try { Set-WtTaskRefresh $ui.Mode $minutes } catch { $reason = $_.Exception.Message }
    }
    Update-WtTaskSetting $reason
}

Register-WtAddon -Id 'active-tasks' -Title '활성 작업' -Icon 0xE7C4 -Group '작업' -Order 70 -WarmUp View `
    -Badge { @($script:items).Count } -BadgeKind active -BadgeToolTip '{0}개' `
    -NewView { New-WtActiveTasksView } -Refresh { param($view) Start-WtTaskJob 'scan' } -OnExit { Stop-WtTasks } `
    -Help @(
        '열린 창과 브라우저 탭을 모아 봅니다.'
        '선택한 항목을 닫습니다.'
        '자동 새로 고침은 설정 → 기능 → 활성 작업이나 새로 고침 단추의 우클릭 메뉴에서 정합니다.') `
    -SettingRows { New-WtTaskSettingRows } `
    -Shortcuts @(@('F5', '새로 고침'), @('Ctrl + F', '이름으로 필터링'), @('Shift + F10', '새로 고침 수동 / 자동 메뉴'))

Export-ModuleMember -Function ConvertTo-WtTaskMinutes, Get-WtTaskRefresh, Set-WtTaskRefresh, Test-WtTaskAutoDue,
    Find-WtTaskItems, Get-WtTaskCheckState, Get-WtTaskWorker, Get-WtTaskHostIds
