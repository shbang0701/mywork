# 문서 탭: 고른 폴더를 트리로 보고, 파일은 원래 프로그램(Excel · Word · PDF …)으로 연다.
# 보안 문서 · 계정 엑셀처럼 툴에 옮기면 안 되는 파일도 여기서 원본을 바로 연다. 파일 내용은 읽거나 저장하지 않는다.
# 설정(데이터 폴더의 settings.json, 저장소에 올라가지 않음):
#   docs.roots  트리 맨 위 폴더들 · docs.pins  즐겨찾기(파일 · 폴더 경로) · docs.last  마지막으로 본 폴더
# 같은 폴더를 다시 읽을 때(탭에 다시 들어옴 · 새로 고침)는 있던 목록 · 트리를 그대로 두고, 다 읽으면 바뀐 줄만 바꾼다. 못 읽으면 옛 목록을 두지 않는다
# 단축키(문서 화면 안): Enter 열기 · Alt+↑ 위 폴더 · F5 새로 고침 · Ctrl+F 이름으로 필터링

$ErrorActionPreference = 'Stop'

$script:ui = @{}
$script:current = $null      # 오른쪽에 보이는 폴더 경로. '*' = 즐겨찾기
$script:entries = @()
$script:shownPath = ''       # entries를 읽어 온 폴더. 읽는 중 · 읽지 못함 · 취소면 빈 글
$script:selecting = $false   # 코드로 트리를 고르는 중
$script:jobs = [System.Collections.Generic.List[object]]::new()
$script:pending = [ordered]@{}
$script:folderWaitMs = 80    # 폴더를 열 때 결과를 기다리는 시간. 로컬 폴더는 이 안에 끝나서 「불러오는 중」이 깜빡이지 않는다
$script:workerFunctions = $null   # 조회 작업에 넣을 함수 (처음 쓸 때 한 번 찾는다)
$script:filterTimer = $null
$script:stopping = $false
$script:treeGeneration = 0
$script:treeTarget = $null       # 트리에서 찾아가는 중인 경로. 하위 폴더를 다 읽으면 이어서 찾는다
$script:treeWaitNode = $null     # 그 경로로 가려고 하위 폴더를 읽는 중인 항목
$script:folderFallback = $null   # 마지막으로 본 폴더를 못 열면 대신 열 폴더 @{ From; To }
$script:treeBatches = [System.Collections.Generic.List[object]]::new()
$script:treeBatchScheduled = $false
$script:shortcutEntry = $null

Register-WtSettingDefault 'docs.roots' @()
Register-WtSettingDefault 'docs.pins' @()
Register-WtSettingDefault 'docs.last' ''

# 확장자 → 종류 이름 · 아이콘
$script:kinds = @{
    '.xlsx' = 'Excel'; '.xlsm' = 'Excel'; '.xls' = 'Excel'; '.xlsb' = 'Excel'; '.csv' = 'CSV'
    '.docx' = 'Word'; '.doc' = 'Word'; '.rtf' = 'Word'
    '.pptx' = 'PowerPoint'; '.ppt' = 'PowerPoint'
    '.pdf' = 'PDF'; '.hwp' = '한글'; '.hwpx' = '한글'; '.vsdx' = 'Visio'; '.vsd' = 'Visio'
    '.txt' = '텍스트'; '.md' = '마크다운'; '.log' = '로그'; '.json' = 'JSON'; '.xml' = 'XML'; '.yaml' = 'YAML'; '.yml' = 'YAML'; '.ini' = '설정'; '.conf' = '설정'; '.cfg' = '설정'
    '.png' = '그림'; '.jpg' = '그림'; '.jpeg' = '그림'; '.gif' = '그림'; '.bmp' = '그림'; '.svg' = '그림'; '.webp' = '그림'
    '.zip' = '압축'; '.7z' = '압축'; '.rar' = '압축'; '.tar' = '압축'; '.gz' = '압축'
    '.msg' = '메일'; '.eml' = '메일'; '.lnk' = '바로가기'; '.url' = '바로가기'
    '.ps1' = 'PowerShell'; '.psm1' = 'PowerShell'; '.bat' = '배치'; '.cmd' = '배치'; '.exe' = '프로그램'; '.msi' = '설치'
}
$script:kindIcons = @{
    '폴더' = 0xE8B7; 'Excel' = 0xE80A; 'CSV' = 0xE80A; 'PowerPoint' = 0xE786; '그림' = 0xE91B; '압축' = 0xE7B8
    '메일' = 0xE715; 'PowerShell' = 0xE943; '배치' = 0xE943; '프로그램' = 0xE7AC; '설치' = 0xE7AC; '없음' = 0xE7BA
}
# 열기 전에 한 번 묻는 실행 파일
$script:runnable = @('.exe', '.msi', '.bat', '.cmd', '.ps1', '.psm1', '.vbs', '.vbe', '.js', '.jse', '.wsf', '.hta', '.scr', '.com', '.reg', '.cpl')

# ---- 파일 목록 (WPF 없이) ---------------------------------------------------------------------

function Get-WtDocKind([string]$Name, [bool]$IsDir) {
    if ($IsDir) { return '폴더' }
    $ext = [System.IO.Path]::GetExtension($Name).ToLowerInvariant()
    if ($script:kinds.ContainsKey($ext)) { return $script:kinds[$ext] }
    if ($ext) { return $ext.TrimStart('.').ToUpperInvariant() }
    '파일'
}

function Get-WtDocIcon([string]$Kind) { if ($script:kindIcons.ContainsKey($Kind)) { $script:kindIcons[$Kind] } else { 0xE8A5 } }

# Explorer처럼: 1 KB 단위 올림, 1024 KB부터 MB, 1024 MB부터 GB
function Format-WtDocSize($Bytes) {
    if ($null -eq $Bytes) { return '' }
    $b = [double]$Bytes
    if ($b -lt 1024 * 1024) { return '{0:N0} KB' -f [Math]::Ceiling($b / 1024) }
    if ($b -lt 1024 * 1024 * 1024) { return '{0:N1} MB' -f ($b / 1MB) }
    '{0:N1} GB' -f ($b / 1GB)
}

function New-WtDocEntry([System.IO.FileSystemInfo]$Info) {
    $isDir = $Info -is [System.IO.DirectoryInfo]
    $kind = Get-WtDocKind $Info.Name $isDir
    [pscustomobject]@{
        Name = $Info.Name; Path = $Info.FullName; IsDir = $isDir; Kind = $kind
        Size = $(if ($isDir) { $null } else { $Info.Length }); Modified = $Info.LastWriteTime; Missing = $false
        SizeText = $(if ($isDir) { '' } else { Format-WtDocSize $Info.Length })
        ModifiedText = $Info.LastWriteTime.ToString('yyyy-MM-dd HH:mm'); IconText = [string][char](Get-WtDocIcon $kind)
    }
}

# 폴더 안 항목: 숨김 · 시스템은 빼고, 폴더 먼저 · 이름 순. 열 수 없으면 예외
function Get-WtDocEntries([string]$Path, $Cancel = $null) {
    $dir = [System.IO.DirectoryInfo]::new($Path)
    $hidden = [System.IO.FileAttributes]'Hidden, System'
    $list = foreach ($fsi in $dir.EnumerateFileSystemInfos()) {
        if ($Cancel -and $Cancel.Value) { return @() }
        if ($fsi.Attributes -band $hidden) { continue }
        New-WtDocEntry $fsi
    }
    @($list | Sort-Object -Property @{ Expression = { -not $_.IsDir } }, @{ Expression = { $_.Name }; Descending = $false } -Culture 'ko-KR')
}

# 하위 폴더 경로들 (트리 펼치기용). 열 수 없으면 빈 목록
function Get-WtDocSubfolders([string]$Path, [switch]$Strict) {
    try {
        $hidden = [System.IO.FileAttributes]'Hidden, System'
        @([System.IO.DirectoryInfo]::new($Path).EnumerateDirectories() | Where-Object { -not ($_.Attributes -band $hidden) } |
                Sort-Object Name -Culture 'ko-KR' | ForEach-Object { $_.FullName })
    } catch { if ($Strict) { throw }; @() }
}

# 즐겨찾기 항목. 없어진 경로도 보여 줘서 뺄 수 있게 한다
function Get-WtDocPinEntries([string[]]$Paths = @(Get-WtSetting 'docs.pins'), $Cancel = $null) {
    foreach ($p in $Paths) {
        if ($Cancel -and $Cancel.Value) { return }
        $p = [string]$p
        if (-not $p) { continue }
        if (Test-Path -LiteralPath $p) { New-WtDocEntry (Get-Item -LiteralPath $p -Force) }
        else { [pscustomobject]@{ Name = (Split-Path $p -Leaf); Path = $p; IsDir = $false; Kind = '없음'; Size = $null; Modified = $null; Missing = $true; SizeText = ''; ModifiedText = ''; IconText = [string][char]0xE7BA } }
    }
}

function Test-WtDocPinned([string]$Path) { @(Get-WtSetting 'docs.pins') -contains $Path }

# 즐겨찾기에 넣거나 뺀다. 넣었으면 $true
function Switch-WtDocPin([string]$Path) {
    $pins = @(@(Get-WtSetting 'docs.pins') | ForEach-Object { [string]$_ } | Where-Object { $_ })
    if ($pins -contains $Path) { Set-WtSetting 'docs.pins' @($pins | Where-Object { $_ -ne $Path }); return $false }
    Set-WtSetting 'docs.pins' @($pins + $Path)
    $true
}

function Get-WtDocRoots { @(@(Get-WtSetting 'docs.roots') | ForEach-Object { [string]$_ } | Where-Object { $_ }) }

# 경로가 들어 있는 맨 위 폴더부터 그 경로까지 차례로 (트리를 펼쳐 찾아가기용). 맨 위 폴더 밖이면 빈 목록
function Get-WtDocChain([string[]]$Roots, [string]$Path) {
    $norm = { param($p) $p.TrimEnd('\', '/') }
    $target = & $norm $Path
    foreach ($r in $Roots) {
        $root = & $norm $r
        if ($target -ieq $root -or $target.StartsWith("$root\", [System.StringComparison]::OrdinalIgnoreCase)) {
            $chain = [System.Collections.Generic.List[string]]::new()
            $chain.Add($r)
            $cur = $root
            foreach ($part in ($target.Substring($root.Length) -split '[\\/]' | Where-Object { $_ })) {
                $cur = "$cur\$part"
                $chain.Add($cur)
            }
            return $chain.ToArray()
        }
    }
}

# 경로 표시: 맨 위 폴더 이름부터 › 로 잇는다 (예: 업무 문서 › 운영 › 점검 기록). 맨 위 폴더 밖이면 전체 경로
function Format-WtDocPathLabel([string[]]$Roots, [string]$Path) {
    $chain = @(Get-WtDocChain $Roots $Path)
    if (-not $chain.Count) { return $Path }
    $first = Split-Path $chain[0].TrimEnd('\') -Leaf
    if (-not $first) { $first = $chain[0] }
    (@($first) + @($chain | Select-Object -Skip 1 | ForEach-Object { Split-Path $_ -Leaf })) -join ' › '
}

# 이름에 낱말이 모두 들어 있는 항목 (띄어 쓰면 AND)
function Find-WtDocEntry([object[]]$Entries, [string]$Query) {
    $patterns = @(foreach ($word in [regex]::Matches($Query, '\S+')) { "*$($word.Value)*" })
    if (-not $patterns.Count) { return $Entries }
    foreach ($entry in $Entries) {
        $name = $entry.Name
        $matched = $true
        foreach ($pattern in $patterns) {
            if ($name -notlike $pattern) { $matched = $false }
        }
        if ($matched) { $entry }
    }
}

# ---- 열기 ------------------------------------------------------------------------------------

# 여는 것 · 탐색기에서 보여 주는 것은 확인까지 화면 밖에서 한다 (core\Work.psm1 Open-WtPath). 응답 없는 공유 폴더여도 화면이 멈추지 않는다
function Open-WtDocEntry($Entry) {
    if (-not $Entry) { return }
    if ($Entry.Missing) { Show-WtMessage "찾을 수 없습니다. 옮기거나 지웠으면 즐겨찾기에서 빼세요.`n$($Entry.Path)"; return }
    if ($Entry.IsDir) {
        Add-WtUse -Page 'docs' -Key $Entry.Path -Title $Entry.Name -Sub '문서' -Icon 0xE8B7
        Show-WtDocFolder $Entry.Path -SelectTree; return
    }
    $ext = [System.IO.Path]::GetExtension($Entry.Path).ToLowerInvariant()
    if ($script:runnable -contains $ext) {
        if (-not (Confirm-WtYesNo "'$($Entry.Name)'은(는) 실행되는 파일입니다. 실행할까요?")) { return }
    }
    Add-WtUse -Page 'docs' -Key $Entry.Path -Title $Entry.Name -Sub '문서' -Icon 0xE8A5
    Open-WtPath $Entry.Path -NotFound "찾을 수 없습니다. 옮기거나 지웠으면 새로 고침하세요.`n$($Entry.Path)"
}

function Test-WtDocShortcut([string]$Key) {
    try { [bool](Invoke-WtWork { param($path) Test-Path -LiteralPath $path } -Session Default -ArgumentList $Key -Key (Get-WtPathKey $Key) -TimeoutMs $script:folderWaitMs) }
    catch { $false }
}

function Open-WtDocArgs($OpenArgs) {
    if (-not $OpenArgs.Key) { return }
    [void](Start-WtWork -Script { param($path) if (Test-Path -LiteralPath $path) { Get-Item -LiteralPath $path } } -Session Default -ArgumentList ([string]$OpenArgs.Key) `
        -Key (Get-WtPathKey ([string]$OpenArgs.Key)) -TimeoutMs 10000 -OnDone {
            param($work)
            if ($work.State -ne 'done' -or -not $work.Result) { return }
            $script:shortcutEntry = New-WtDocEntry $work.Result
            $script:ui.Filter.Text = ''   # 같은 폴더면 찾던 글이 남아 있다. 걸러져 있으면 그 줄을 고를 수 없다
            Show-WtDocFolder (Split-Path $script:shortcutEntry.Path -Parent) -SelectTree
            Complete-WtDocShortcutSelection
        })
}

function Complete-WtDocShortcutSelection {
    if (-not $script:shortcutEntry -or $script:ui.Loading) { return }
    $entry = $script:entries | Where-Object Path -eq $script:shortcutEntry.Path | Select-Object -First 1
    $script:shortcutEntry = $null
    if ($entry) {
        $script:ui.List.SelectedItem = $entry; $script:ui.List.ScrollIntoView($entry)
        Open-WtDocEntry $entry
    }
}

function Show-WtDocInExplorer([string]$Path) { Open-WtPath $Path -Reveal }

function Copy-WtDocPath([string]$Path) {
    try { [System.Windows.Clipboard]::SetText($Path) } catch { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
    Set-WtDocStatus "경로를 복사했습니다: $Path"
}

# ---- 화면 -------------------------------------------------------------------------------------

# 조회 하나를 실행하는 코드. 취소는 다음 파일부터 적용되며, 진행 중인 OS 호출은 끝날 때까지 기다릴 수 있다.
$script:worker = {
    param($request, $kinds, $icons)
    $ErrorActionPreference = 'Stop'
    $script:kinds = $kinds; $script:kindIcons = $icons
    try {
        $items = switch ($request.Action) {
            'folder' { @(Get-WtDocEntries $request.Path $request.Cancel) }
            'tree' { @(Get-WtDocSubfolders $request.Path -Strict) }
            'pins' { @(Get-WtDocPinEntries -Paths $request.Pins -Cancel $request.Cancel) }
        }
        @{ Items = @($items); Error = $null }
    } catch { @{ Items = @(); Error = $_.Exception.InnerException.Message ?? $_.Exception.Message } }
}

# -Again: 펼쳐 둔 폴더를 다시 읽는 것 (Test-WtDocJobSlot)
function Start-WtDocRequest([string]$Key, [string]$Action, [string]$Path = '', $Context = $null, [switch]$Again) {
    $script:stopping = $false
    foreach ($job in $script:jobs) { if ($job.Key -eq $Key) { $job.Request.Cancel.Value = $true } }
    if ($Key -notin 'folder', 'home' -and -not $script:pending.Contains($Key) -and $script:pending.Count -ge 32) { return $false }
    $request = @{ Action = $Action; Path = $Path; Pins = @(Get-WtSetting 'docs.pins'); Cancel = [hashtable]::Synchronized(@{ Value = $false }) }
    if ($Key -eq 'home') { $request.Pins = @($request.Pins | Select-Object -First 6) }
    $script:pending[$Key] = @{ Key = $Key; Request = $request; Context = $Context; Generation = $script:treeGeneration; Again = [bool]$Again }
    Start-WtDocJobs
    $true
}

# 응답 없는 공유 폴더를 기다리느라 다른 조회가 막히지 않게, 취소했거나 새 요청으로 바뀐 조회는 자리를 차지하지 않는다.
# 폴더 · 홈 즐겨찾기는 하나씩, 트리는 둘까지 실행한다. 트리 다시 읽기(Again)는 도는 트리 조회가 없을 때만 시작해 새로 펼친 폴더의 자리를 남긴다.
# 취소한 것까지 합쳐 8개가 돌고 있으면 끝나기를 기다린다.
function Test-WtDocJobSlot([string]$Key, [bool]$Again = $false) {
    if ($script:jobs.Count -ge 8) { return $false }
    $active = @($script:jobs | Where-Object { -not $_.Request.Cancel.Value })
    if ($Key -in 'folder', 'home') { return -not @($active | Where-Object Key -eq $Key).Count }
    @($active | Where-Object { $_.Key -notin 'folder', 'home' }).Count -lt $(if ($Again) { 1 } else { 2 })
}

# 조회 하나는 화면 밖 작업 하나(core\Work.psm1)다. 끝나면 Complete-WtDocJob이 화면 스레드에서 결과를 넣는다
function Start-WtDocJobs {
    if ($script:stopping) { return }
    $keys = @(@('folder', 'home') | Where-Object { $script:pending.Contains($_) }) + @($script:pending.Keys | Where-Object { $_ -notin 'folder', 'home' })
    foreach ($key in $keys) {
        $job = $script:pending[$key]
        if (-not $job -or -not (Test-WtDocJobSlot $key ([bool]$job.Again))) { continue }
        $script:pending.Remove($key)
        $script:jobs.Add($job)
        if (-not $script:workerFunctions) {
            $script:workerFunctions = @(Get-Command Get-WtDocKind, Get-WtDocIcon, Format-WtDocSize, New-WtDocEntry, Get-WtDocEntries, Get-WtDocSubfolders, Get-WtDocPinEntries)
        }
        try {
            $job.Work = Start-WtWork -Script $script:worker -ArgumentList $job.Request, $script:kinds, $script:kindIcons -Session Default -Context $job `
                -Functions $script:workerFunctions -OnDone { param($w) Complete-WtDocJob $w }
        } catch {
            [void]$script:jobs.Remove($job)
            Set-WtDocResult $job @{ Items = @(); Error = $_.Exception.Message }
        }
    }
}

function Complete-WtDocJob($Work) {
    $job = $Work.Context
    [void]$script:jobs.Remove($job)
    $result = if ($Work.State -eq 'done' -and $Work.Result) { $Work.Result }
    else { @{ Items = @(); Error = $(if ($Work.Error) { $Work.Error } else { '조회가 취소되었거나 완료되지 않았습니다.' }) } }
    try { if (-not $script:stopping -and -not $job.Request.Cancel.Value) { Set-WtDocResult $job $result } }
    finally { Start-WtDocJobs }
}

# 끝난 조회를 지금 거둔다 (검사에서 부른다. 앱에서는 core\Work.psm1의 타이머가 거둔다)
function Complete-WtDocJobs {
    Update-WtWork
    Start-WtDocJobs
}

# 지금 폴더 조회를 잠깐 기다린다. 화면을 다 꾸린 뒤에 부른다 (결과를 넣는 처리기가 화면을 바꾸므로)
function Wait-WtDocJob([string]$Key) {
    $job = $null
    foreach ($j in $script:jobs) { if ($j.Key -eq $Key -and $j.Work -and -not $j.Request.Cancel.Value) { $job = $j } }
    if ($job) { [void](Wait-WtWork $job.Work -Milliseconds $script:folderWaitMs) }
}

function Set-WtDocResult($Job, $Result) {
    switch ($Job.Key) {
        'folder' {
            if (-not $script:ui.Count -or $Job.Request.Path -ne $script:current) { return }
            $fallback = $script:folderFallback; $script:folderFallback = $null
            if ($Result.Error -and $fallback -and $fallback.From -eq $Job.Request.Path) {
                # 마지막으로 본 폴더가 없어졌거나 연결되지 않으면 첫 폴더를 연다 (화면을 멈추는 존재 확인 없이)
                Show-WtDocFolder $fallback.To -SelectTree
                return
            }
            $again = -not $Result.Error -and (Test-WtDocSamePath $script:shownPath $script:current)
            $script:entries = @(if ($again) { Join-WtDocEntries @($Result.Items) } else { $Result.Items })
            $script:shownPath = if ($Result.Error) { '' } else { $script:current }
            $script:ui.Loading = $false
            $script:ui.Error = if ($Result.Error) { "폴더를 열지 못했습니다. $($Result.Error)" } else { $null }
            if (-not $Result.Error -and $script:current -ne '*') {
                try { Set-WtSetting 'docs.last' $script:current } catch { $script:ui.Error = '마지막 위치를 저장하지 못했습니다. 폴더 쓰기 권한을 확인하세요.' }
            }
            Update-WtDocList -Keep:$again
            Complete-WtDocShortcutSelection
        }
        'home' {
            $col = $Job.Context
            $col.Children.Clear()
            [void](Add-WtChild $col (New-WtCardHeader '즐겨찾기 문서' '' '문서 열기' 'docs'))
            if ($Result.Error) { [void](Add-WtChild $col (New-WtText '즐겨찾기를 읽지 못했습니다. 문서 탭에서 다시 시도하세요.' 'T.Sub')); return }
            foreach ($p in $Result.Items) {
                $b = New-WtButton $p.Name -Kind Link -Icon (Get-WtDocIcon $p.Kind) -ToolTip $p.Path
                $b.HorizontalAlignment = 'Left'; $b.Tag = $p
                $b.Add_Click({ param($s, $e) if ($s.Tag.IsDir) { Select-WtPage 'docs'; Show-WtDocFolder $s.Tag.Path -SelectTree } else { Open-WtDocEntry $s.Tag } })
                [void](Add-WtChild $col $b)
            }
        }
        default {
            if ($Job.Generation -ne $script:treeGeneration) { return }
            $node = $Job.Context
            for ($i = $script:treeBatches.Count - 1; $i -ge 0; $i--) { if ([object]::ReferenceEquals($script:treeBatches[$i].Node, $node)) { $script:treeBatches.RemoveAt($i) } }
            if ($Result.Error) {
                Set-WtDocNodes $node.Items @()
                $node.Tag.Loaded = $false; $node.Tag.Loading = $false; $node.Tag.Stale = $false
                [void]$node.Items.Add('읽지 못했습니다. 접었다 다시 펼치세요.'); $node.ToolTip = $Result.Error
                if ([object]::ReferenceEquals($node, $script:treeWaitNode)) { $script:treeWaitNode = $null; $script:treeTarget = $null }
                return
            }
            $paths = @($Result.Items)
            Set-WtDocNodes $node.Items $paths
            $node.ToolTip = $node.Tag.Path
            if ($node.Tag.Loaded -and $node.Items.Count -eq $paths.Count) { Complete-WtDocNode $node; return }   # 다시 읽었는데 그대로다(빠진 것만 있다)
            $node.Tag.Loading = $true
            if (-not $node.Tag.Loaded) { [void]$node.Items.Add('불러오는 중…') }
            $script:treeBatches.Add(@{ Node = $node; Paths = $paths; Index = 0; Generation = $Job.Generation })
            Request-WtDocTreeBatch
        }
    }
}

function Request-WtDocTreeBatch {
    if ($script:treeBatchScheduled -or $script:stopping -or -not $script:treeBatches.Count) { return }
    $script:treeBatchScheduled = $true
    [void]$script:ui.Tree.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{ Complete-WtDocTreeBatch })
}

function Complete-WtDocTreeBatch {
    $script:treeBatchScheduled = $false
    if ($script:stopping -or -not $script:treeBatches.Count) { return }
    $batch = $script:treeBatches[0]
    if ($batch.Generation -ne $script:treeGeneration) { $script:treeBatches.RemoveAt(0); Request-WtDocTreeBatch; return }
    $node = $batch.Node
    if ($node.Items.Count -and $node.Items[$node.Items.Count - 1] -is [string]) { $node.Items.RemoveAt($node.Items.Count - 1) }
    $budget = Get-WtUiWorkBudget
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $added = 0
    while ($batch.Index -lt $batch.Paths.Count -and $added -lt $budget.Items) {
        $path = $batch.Paths[$batch.Index]
        # 앞은 이미 맞췄다. 있던 줄이면 지나가고, 새 폴더면 그 자리에 끼운다
        if ($batch.Index -ge $node.Items.Count -or $node.Items[$batch.Index].Tag.Path -cne $path) { $node.Items.Insert($batch.Index, (New-WtDocTreeItem (Split-Path $path -Leaf) $path 0xE8B7)); $added++ }
        $batch.Index++
        if ($watch.ElapsedMilliseconds -ge $budget.Milliseconds) { break }
    }
    if ($batch.Index -eq $batch.Paths.Count) {
        $script:treeBatches.RemoveAt(0)
        Complete-WtDocNode $node
    } elseif (-not $node.Tag.Loaded) { [void]$node.Items.Add('불러오는 중…') }
    Request-WtDocTreeBatch
}

# 폴더 하나의 하위 폴더를 다 맞췄다
function Complete-WtDocNode($Node) {
    $Node.Tag.Loaded = $true; $Node.Tag.Loading = $false; $Node.Tag.Stale = $false
    # 찾아가던 길의 폴더를 다 읽었을 때만 이어서 찾는다. 다른 폴더를 펼쳐도 선택 · 스크롤 · 접어 둔 폴더를 건드리지 않는다
    if ($script:treeTarget -and [object]::ReferenceEquals($Node, $script:treeWaitNode)) { Select-WtDocTreePath $script:treeTarget }
}

<#
트리 줄(하위 폴더 · 맨 위 폴더)에서 목록에 없는 것과 안내 글을 뺀다. 남은 것의 순서가 목록과 다르면 모두 뺀다(뺀 것은 부른 쪽이 다시 끼운다).
고른 줄이 빠지면 WPF가 위 폴더 · 첫 줄을 대신 고르는데, 사용자가 고른 것이 아니므로 열지 않고 고른 것이 없게 둔다(그 줄을 눌러 열 수 있다)
#>
function Set-WtDocNodes($Items, [string[]]$Paths, [int]$From = 0) {
    $tree = $script:ui.Tree
    $selected = $tree.SelectedItem
    $want = [System.Collections.Generic.HashSet[string]]::new([string[]]$Paths)
    $busy = $script:selecting; $script:selecting = $true
    try {
        for ($i = $Items.Count - 1; $i -ge $From; $i--) { if ($Items[$i] -is [string] -or -not $want.Contains($Items[$i].Tag.Path)) { $Items.RemoveAt($i) } }
        $at = 0
        for ($i = $From; $i -lt $Items.Count; $i++) {
            while ($at -lt $Paths.Count -and $Paths[$at] -cne $Items[$i].Tag.Path) { $at++ }
            if ($at -ge $Paths.Count) { while ($Items.Count -gt $From) { $Items.RemoveAt($Items.Count - 1) }; break }
            $at++
        }
        $now = $tree.SelectedItem
        if ($selected -and $now -is [System.Windows.Controls.TreeViewItem] -and -not [object]::ReferenceEquals($now, $selected)) { $now.IsSelected = $false }
    } finally { $script:selecting = $busy }
}

# 끝낼 때: 남은 조회는 기다리지 않고 버린다. 응답 없는 공유 폴더의 OS 요청은 돌아오지 않을 수 있기 때문이다
function Stop-WtDocs {
    $script:stopping = $true
    $script:pending.Clear()
    $script:treeBatches.Clear()
    foreach ($job in @($script:jobs)) {
        $job.Request.Cancel.Value = $true
        $job.Context = $null
        Stop-WtWork $job.Work
    }
    $script:jobs.Clear()
    if ($script:filterTimer) { $script:filterTimer.Stop() }
}

function Cancel-WtDocFolder {
    $script:pending.Remove('folder')
    foreach ($job in $script:jobs) { if ($job.Key -eq 'folder') { $job.Request.Cancel.Value = $true } }
    $script:ui.Loading = $false; $script:ui.Error = '조회를 취소했습니다. 새로 고침으로 다시 시도하세요.'
    $script:entries = @(); $script:shownPath = ''   # 다시 읽다 취소했으면 옛 목록을 지금 것처럼 두지 않는다
    Update-WtDocList
}

function Get-WtDocSelected { $script:ui.List.SelectedItem }

# 보조 키(Ctrl · Shift · Alt) 상태. 검사는 이 함수를 바꿔 실제 키보드 없이 흉내 낸다
function Get-WtDocModifiers { [System.Windows.Input.Keyboard]::Modifiers }

# 찾기 칸에서 ↓: 걸러진 목록의 첫 항목을 고르고 그 줄로 포커스를 옮긴다. 목록이 비었으면 $false(칸에 남음)
function Move-WtDocFilterToList {
    # 방금 친 글이 아직 걸러지기 전이면 먼저 거른다
    if ($script:filterTimer -and $script:filterTimer.IsEnabled) { $script:filterTimer.Stop(); Update-WtDocList }
    $list = $script:ui.List
    if (-not $list.Items.Count) { return $false }
    $list.SelectedIndex = 0
    $list.ScrollIntoView($list.Items[0])
    $list.UpdateLayout()
    $row = $list.ItemContainerGenerator.ContainerFromIndex(0)
    if (-not $row) { return $false }
    [void]$row.Focus()
    $true
}

function Set-WtDocStatus([string]$Text) {
    $script:ui.Status.Text = $Text
    $script:ui.Status.ToolTip = if ($Text) { $Text } else { $null }   # 좁은 창에서 말줄임되면 전체를 본다
}

function New-WtDocTreeItem([string]$Label, [string]$Path, [int]$Icon, [switch]$Leaf) {
    $ti = [System.Windows.Controls.TreeViewItem]::new()
    Set-WtStyle $ti 'TreeItem'
    $row = New-WtStack Horizontal 8
    $ic = New-WtIcon $Icon
    Set-WtResource $ic 'Foreground' 'B.SubText'
    [void](Add-WtChild $row $ic)
    $name = [System.Windows.Controls.TextBlock]::new()
    $name.Text = $Label
    $name.TextTrimming = 'CharacterEllipsis'
    $name.VerticalAlignment = 'Center'
    [void](Add-WtChild $row $name)
    $ti.Header = $row
    $ti.ToolTip = $Path
    $ti.Tag = @{ Path = $Path; Loaded = [bool]$Leaf; Loading = $false; Stale = $false }
    if (-not $Leaf) { [void]$ti.Items.Add('…') }   # 펼칠 때 하위 폴더를 읽는다
    $ti.Add_Expanded({
            param($s, $e)
            if ($e.OriginalSource -eq $s) { Expand-WtDocNode $s }
        })
    $ti
}

function Expand-WtDocNode($Node) {
    if ($Node.Tag.Loaded) { Read-WtDocNodes @($Node); return }   # 접어 둔 동안 다시 읽지 않은 것
    if ($Node.Tag.Loading) { return }
    $Node.Tag.Loading = Start-WtDocRequest "tree:$($Node.Tag.Path)" 'tree' $Node.Tag.Path $Node
}

# 읽어 둔 폴더를 모두 다시 읽을 것으로 표시한다. 하위 폴더가 없어 펼칠 것이 없던 폴더는 처음처럼 펼칠 수 있게 한다
function Set-WtDocStale($Nodes) {
    foreach ($node in @($Nodes)) {
        if ($node -isnot [System.Windows.Controls.TreeViewItem] -or -not $node.Tag.Loaded -or $node.Tag.Path -eq '*') { continue }
        if ($node.Items.Count -or $node.IsExpanded) { $node.Tag.Stale = $true; Set-WtDocStale $node.Items }
        else { $node.Tag.Loaded = $false; [void]$node.Items.Add('…') }
    }
}

# 다시 읽을 폴더 · 읽지 못했던 폴더를 뒤에서 읽는다(있던 줄은 그대로 두고 다 읽으면 바뀐 줄만 바꾼다). 접어 둔 폴더는 펼칠 때 읽는다
function Read-WtDocNodes($Nodes) {
    foreach ($node in @($Nodes)) {
        if ($node -isnot [System.Windows.Controls.TreeViewItem] -or -not $node.IsExpanded -or $node.Tag.Path -eq '*') { continue }
        $tag = $node.Tag
        if (-not $tag.Loaded) { Expand-WtDocNode $node; continue }
        if ($tag.Stale -and -not $tag.Loading) { $tag.Loading = Start-WtDocRequest "tree:$($tag.Path)" 'tree' $tag.Path $node -Again }
        Read-WtDocNodes $node.Items
    }
}

function Get-WtDocRootLabel([string]$Path) {
    $leaf = Split-Path $Path.TrimEnd('\') -Leaf
    if ($leaf) { $leaf } else { $Path }
}

# 트리를 지금 맨 위 폴더 목록에 맞춘다. 있던 줄은 다시 만들지 않는다(펼침 · 선택 · 스크롤).
# 펼쳐 둔 폴더는 이어서 부르는 Show-WtDocFolder -SelectTree가 파일 목록을 먼저 시킨 다음 다시 읽는다
function Update-WtDocTree {
    $script:treeTarget = $null; $script:treeWaitNode = $null
    # 하던 트리 조회는 버리고 필요한 것만 다시 시킨다. 응답 없는 공유 폴더가 돌아왔을 때 옛 조회를 기다리지 않는다
    foreach ($key in @($script:pending.Keys)) { if ($key.StartsWith('tree:')) { if ($script:pending[$key].Context) { $script:pending[$key].Context.Tag.Loading = $false }; $script:pending.Remove($key) } }
    foreach ($job in $script:jobs) { if ($job.Request.Action -eq 'tree') { $job.Request.Cancel.Value = $true; if ($job.Context) { $job.Context.Tag.Loading = $false }; $job.Context = $null } }
    foreach ($batch in $script:treeBatches) { $batch.Node.Tag.Loading = $false }
    $script:treeBatches.Clear()
    $tree = $script:ui.Tree
    if (-not $tree.Items.Count) {
        $script:treeGeneration++   # 새 화면: 앞 화면의 줄에 온 결과는 버린다
        [void]$tree.Items.Add((New-WtDocTreeItem '즐겨찾기' '*' 0xE734 -Leaf))
    }
    $roots = @(Get-WtDocRoots)
    Set-WtDocNodes $tree.Items $roots 1
    for ($i = 0; $i -lt $roots.Count; $i++) {
        if ($i + 1 -ge $tree.Items.Count -or $tree.Items[$i + 1].Tag.Path -cne $roots[$i]) { $tree.Items.Insert($i + 1, (New-WtDocTreeItem (Get-WtDocRootLabel $roots[$i]) $roots[$i] 0xE8B7)) }
    }
    Set-WtDocStale $tree.Items
    $node = $tree.SelectedItem
    $script:ui.RemoveRoot.IsEnabled = [bool]($node -and $node.Parent -is [System.Windows.Controls.TreeView] -and $node.Tag.Path -ne '*')
}

# 트리에서 경로에 맞는 항목을 펼쳐 찾아 고른다. 아직 읽지 않은 폴더를 만나면 읽은 뒤 이어서 찾는다
function Select-WtDocTreePath([string]$Path) {
    $script:treeTarget = $null
    $script:treeWaitNode = $null
    # 이미 고른 폴더면 그대로 둔다(펼침 · 스크롤)
    $selected = $script:ui.Tree.SelectedItem
    if ($selected -is [System.Windows.Controls.TreeViewItem] -and (Test-WtDocSamePath $selected.Tag.Path $Path)) { return }
    $script:treeTarget = $Path
    $items = $script:ui.Tree.Items
    $found = $null
    if ($Path -eq '*') { $found = $items[0] }
    else {
        foreach ($step in (Get-WtDocChain (Get-WtDocRoots) $Path)) {
            $next = $items | Where-Object { $_ -is [System.Windows.Controls.TreeViewItem] -and $_.Tag.Path.TrimEnd('\') -ieq $step.TrimEnd('\') } | Select-Object -First 1
            if (-not $next) {
                if ($found -and ($found.Tag.Loading -or $found.Tag.Stale)) { $script:treeWaitNode = $found }   # 다시 읽을 폴더에 새로 생긴 폴더일 수 있다
                break
            }
            $found = $next
            if ($step.TrimEnd('\') -ine $Path.TrimEnd('\')) {
                Expand-WtDocNode $next; $next.IsExpanded = $true
                if (-not $next.Tag.Loaded) { $script:treeWaitNode = $next; break }
            }
            $items = $next.Items
        }
    }
    if (-not $script:treeWaitNode) { $script:treeTarget = $null }
    if ($found) {
        $script:selecting = $true
        try { $found.IsSelected = $true; $found.BringIntoView() } finally { $script:selecting = $false }
    }
}

function Test-WtDocSamePath([string]$A, [string]$B) { $A -and $A.TrimEnd('\') -ieq $B.TrimEnd('\') }

# 오른쪽에 폴더(또는 즐겨찾기 '*')를 보여 준다. -Fallback: 이 폴더를 못 열면 대신 열 폴더
# 보이는 폴더를 다시 읽는 것이면 읽는 동안 목록 · 찾던 글을 그대로 두고, 다른 폴더면 비운다
function Show-WtDocFolder([string]$Path, [switch]$SelectTree, [string]$Fallback = '') {
    $again = Test-WtDocSamePath $script:shownPath $Path
    $script:current = $Path
    $script:folderFallback = if ($Fallback) { @{ From = $Path; To = $Fallback } } else { $null }
    # 트리를 직접 고른 경우 등: 찾아가던 길이 있으면 그만둔다
    if (-not $SelectTree) { $script:treeTarget = $null; $script:treeWaitNode = $null }
    if (-not $again) { $script:entries = @(); $script:shownPath = ''; $script:ui.Filter.Text = '' }
    $script:ui.Loading = [bool]$Path
    $script:ui.Error = $null
    if ($Path -eq '*') {
        $script:ui.PathText.Text = '즐겨찾기'
        [void](Start-WtDocRequest 'folder' 'pins' $Path)
    } elseif (-not $Path) {
        $script:ui.PathText.Text = ''
    } else {
        $script:ui.PathText.Text = Format-WtDocPathLabel (Get-WtDocRoots) $Path
        [void](Start-WtDocRequest 'folder' 'folder' $Path)
    }
    $script:ui.PathText.ToolTip = if ($Path -and $Path -ne '*') { $Path } else { $null }
    $script:ui.OpenFolder.IsEnabled = $Path -and $Path -ne '*'
    $script:ui.Up.IsEnabled = $Path -and $Path -ne '*' -and -not (@(Get-WtDocRoots) | Where-Object { $_.TrimEnd('\') -ieq $Path.TrimEnd('\') })
    if ($again) { Update-WtDocState } else { Update-WtDocList }
    if ($SelectTree) { Select-WtDocTreePath $Path; Read-WtDocNodes $script:ui.Tree.Items }
    Wait-WtDocJob 'folder'
}

# 다시 읽은 결과에서 그대로인 항목은 보이던 객체를 쓴다(그 줄을 건드리지 않게)
function Join-WtDocEntries([object[]]$Items) {
    $old = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($entry in $script:entries) { $old[$entry.Path] = $entry }
    foreach ($entry in $Items) {
        $was = $null
        if ($old.TryGetValue($entry.Path, [ref]$was) -and $was.Name -ceq $entry.Name -and $was.IsDir -eq $entry.IsDir -and $was.Missing -eq $entry.Missing -and
            $was.Size -eq $entry.Size -and $was.Modified -eq $entry.Modified) { $was } else { $entry }
    }
}

# 목록을 새 줄들에 맞춘다: 없어진 줄만 빼고, 바뀐 줄 · 새 줄만 넣는다. 바뀐 줄 수를 준다. 많이 바뀌었으면 손대지 않고 -1(통째로 바꾸는 것이 빠르다)
function Sync-WtDocRows([object[]]$Rows) {
    $shown = $script:ui.List.ItemsSource
    if ($shown -isnot [System.Collections.ObjectModel.ObservableCollection[object]]) { return -1 }
    $want = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($row in $Rows) { [void]$want.Add($row.Path) }
    $old = [System.Collections.Generic.Dictionary[string, object]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $changed = 0
    foreach ($row in $shown) { $old[$row.Path] = $row; if (-not $want.Contains($row.Path)) { $changed++ } }
    foreach ($row in $Rows) { $was = $null; if (-not $old.TryGetValue($row.Path, [ref]$was) -or -not [object]::ReferenceEquals($was, $row)) { $changed++ } }
    if ($changed -gt 200) { return -1 }
    for ($i = $shown.Count - 1; $i -ge 0; $i--) { if (-not $want.Contains($shown[$i].Path)) { $shown.RemoveAt($i) } }
    for ($i = 0; $i -lt $Rows.Count; $i++) {
        $row = $Rows[$i]
        $at = $i
        if ($old.ContainsKey($row.Path)) { while ($at -lt $shown.Count -and $shown[$at].Path -ine $row.Path) { $at++ } } else { $at = $shown.Count }
        if ($at -ge $shown.Count) { $shown.Insert($i, $row); continue }
        if ($at -ne $i) { $shown.Move($at, $i); $changed++ }   # 순서가 바뀌었다
        if (-not [object]::ReferenceEquals($shown[$i], $row)) { $shown[$i] = $row }
    }
    while ($shown.Count -gt $Rows.Count) { $shown.RemoveAt($shown.Count - 1) }
    $changed
}

# -Keep: 같은 폴더를 다시 읽었다. 바뀐 줄만 바꾸고, 고른 줄과 보던 맨 위 줄을 지킨다(맨 위면 맨 위 그대로, 그 줄이 없어졌으면 그다음 줄)
function Update-WtDocList([switch]$Keep) {
    $list = $script:ui.List
    $selected = $list.SelectedItem
    $shown = @(Find-WtDocEntry $script:entries $script:ui.Filter.Text)
    $bar = if ($Keep) { Get-WtVisualChild $list ([System.Windows.Controls.ScrollViewer]) }
    $offset = if ($bar) { $bar.VerticalOffset } else { 0 }
    $before = if ($offset -gt 0) { @($list.Items) }
    $changed = if ($Keep) { Sync-WtDocRows $shown } else { -1 }
    if ($changed -lt 0) { $list.ItemsSource = [System.Collections.ObjectModel.ObservableCollection[object]]::new([object[]]$shown) }
    if ($selected -and -not [object]::ReferenceEquals($list.SelectedItem, $selected)) { $list.SelectedItem = $shown | Where-Object Path -eq $selected.Path | Select-Object -First 1 }
    if ($before -and $changed) {
        $places = [System.Collections.Generic.Dictionary[string, int]]::new([System.StringComparer]::OrdinalIgnoreCase)
        for ($i = 0; $i -lt $shown.Count; $i++) { $places[$shown[$i].Path] = $i }
        $top = [int][Math]::Floor($offset)
        for ($i = $top; $i -lt $before.Count; $i++) {
            $place = 0
            if (-not $places.TryGetValue($before[$i].Path, [ref]$place)) { continue }
            if ($place -ne $top) { $bar.ScrollToVerticalOffset($place) }
            break
        }
    }
    Update-WtDocState
}

# 비었을 때 · 읽는 중 · 오류의 안내와 아래 줄. 다시 읽는 동안은 있던 목록을 두고 아래 줄에 읽는 중임을 보인다
function Update-WtDocState {
    $shown = $script:ui.List.Items
    $msg = $null
    $action = $false
    $again = $script:ui.Loading -and $shown.Count
    if ($script:ui.Loading) { if (-not $again) { $msg = '불러오는 중…' } }
    elseif ($script:ui.Error) { $msg = $script:ui.Error }
    elseif (-not @(Get-WtDocRoots).Count -and $script:current -ne '*') { $msg = '볼 폴더를 추가하세요.'; $action = $true }
    elseif ($script:current -eq '*' -and -not $script:entries.Count) { $msg = '즐겨찾기가 없습니다. 파일을 고르고 [즐겨찾기]를 누르세요.' }
    elseif (-not $script:current) { $msg = '왼쪽에서 폴더를 고르세요.' }
    elseif (-not $script:entries.Count) { $msg = '빈 폴더입니다.' }
    elseif (-not $shown.Count) { $msg = '이름이 맞는 항목이 없습니다.' }
    $script:ui.EmptyText.Text = [string]$msg
    Set-WtResource $script:ui.EmptyText 'Foreground' $(if ($script:ui.Error) { 'B.Danger' } else { 'B.SubText' })
    $script:ui.EmptyAdd.Visibility = if ($action) { 'Visible' } else { 'Collapsed' }
    $script:ui.Empty.Visibility = if ($msg) { 'Visible' } else { 'Collapsed' }
    $script:ui.Cancel.Visibility = if ($script:ui.Loading) { 'Visible' } else { 'Collapsed' }
    $script:ui.CancelRead.Visibility = if ($again) { 'Visible' } else { 'Collapsed' }
    $dirs = @($shown | Where-Object IsDir).Count
    Set-WtDocStatus $(if ($again) { '불러오는 중…' } elseif ($script:current) { "폴더 $dirs · 파일 $($shown.Count - $dirs)" } else { '' })
    Update-WtDocCommands
}

# 아래 명령: 고른 항목이 있을 때만 쓸 수 있다
function Update-WtDocCommands {
    $e = Get-WtDocSelected
    $has = [bool]$e
    foreach ($b in $script:ui.ItemButtons) {
        $b.IsEnabled = $has -and -not ($e.Missing -and $b -ne $script:ui.Pin)
        $b.ToolTip = if ($has) { $b.Tag } else { '파일이나 폴더를 먼저 고르세요' }
    }
    $pinned = $has -and (Test-WtDocPinned $e.Path)
    $script:ui.Pin.Content = New-WtButtonContent $(if ($pinned) { '즐겨찾기 해제' } else { '즐겨찾기' }) $(if ($pinned) { 0xE735 } else { 0xE734 })
    $script:ui.Open.Content = New-WtButtonContent $(if ($has -and $e.IsDir) { '들어가기' } else { '열기' }) 0xE8E5
}

function Add-WtDocRoot {
    $dlg = [System.Windows.Forms.FolderBrowserDialog]::new()
    $dlg.Description = '문서 탭에서 볼 폴더를 고르세요 (공유 폴더도 됩니다)'
    if ($dlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
    $path = $dlg.SelectedPath
    $roots = @(Get-WtDocRoots)
    if (-not ($roots | Where-Object { $_ -ieq $path })) { Set-WtSetting 'docs.roots' @($roots + $path) }
    Update-WtDocTree
    Show-WtDocFolder $path -SelectTree
}

function Remove-WtDocRoot {
    $node = $script:ui.Tree.SelectedItem
    if (-not $node -or -not ($node.Parent -is [System.Windows.Controls.TreeView]) -or $node.Tag.Path -eq '*') { return }
    $path = $node.Tag.Path
    Set-WtSetting 'docs.roots' @(Get-WtDocRoots | Where-Object { $_ -ine $path })
    Update-WtDocTree
    Show-WtDocFolder '*' -SelectTree
    Set-WtDocStatus "목록에서 뺐습니다: $path (폴더와 파일은 그대로)"
}

function New-WtDocsView {
    if ($script:filterTimer) { $script:filterTimer.Stop() }
    $script:ui = @{}
    $script:shownPath = ''   # 새 목록은 비어 있다
    $page = New-WtPage -Fill

    $grid = [System.Windows.Controls.Grid]::new()
    $c1 = [System.Windows.Controls.ColumnDefinition]::new(); $c1.Width = [System.Windows.GridLength]::new(280)
    $c2 = [System.Windows.Controls.ColumnDefinition]::new(); $c2.Width = [System.Windows.GridLength]::new(1, 'Star')
    $grid.ColumnDefinitions.Add($c1); $grid.ColumnDefinitions.Add($c2)

    # 왼쪽: 제목 + 폴더 추가 · 즐겨찾기 + 폴더 트리 · 목록에서 빼기
    $left = New-WtCard
    Set-WtStyle $left 'Panel.Surface'
    $left.Margin = [System.Windows.Thickness]::new(0, 0, 8, 0)
    $ldock = [System.Windows.Controls.DockPanel]::new()
    $leftHead = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $leftHead 'Doc.TreeHead'
    $add = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '폴더 추가'
    $add.VerticalAlignment = 'Center'
    $add.Add_Click({ Add-WtDocRoot })
    [System.Windows.Controls.DockPanel]::SetDock($add, 'Right')
    [void]$leftHead.Children.Add($add)
    $leftTitle = New-WtText '문서' 'T.Dialog'
    $leftTitle.VerticalAlignment = 'Center'
    [void]$leftHead.Children.Add($leftTitle)
    [System.Windows.Controls.DockPanel]::SetDock($leftHead, 'Top')
    [void]$ldock.Children.Add($leftHead)
    $remove = New-WtButton '목록에서 빼기' -Kind Link -Icon 0xE738
    Set-WtStyle $remove 'Doc.TreeFoot'
    $remove.ToolTip = '고른 맨 위 폴더를 목록에서 뺍니다 (폴더는 그대로)'
    $remove.Add_Click({ Remove-WtDocRoot })
    [System.Windows.Controls.DockPanel]::SetDock($remove, 'Bottom')
    [void]$ldock.Children.Add($remove)
    $tree = [System.Windows.Controls.TreeView]::new()
    Set-WtStyle $tree 'Doc.Tree'
    $tree.Add_SelectedItemChanged({
            param($s, $e)
            $node = $s.SelectedItem
            $script:ui.RemoveRoot.IsEnabled = [bool]($node -and $node.Parent -is [System.Windows.Controls.TreeView] -and $node.Tag.Path -ne '*')
            if ($script:selecting -or -not $node -or $node -isnot [System.Windows.Controls.TreeViewItem]) { return }
            if ($node.Tag.Path -ne $script:current) { Show-WtDocFolder $node.Tag.Path }
        })
    [void]$ldock.Children.Add($tree)
    $left.Child = $ldock
    [System.Windows.Controls.Grid]::SetColumn($left, 0)
    [void]$grid.Children.Add($left)

    # 오른쪽: 머리줄(위 폴더 · 경로 · 찾기 · 새로 고침 · 탐색기) · 표 머리 · 목록 · 아래 명령
    $right = New-WtCard
    Set-WtStyle $right 'Panel.Surface'
    $rdock = [System.Windows.Controls.DockPanel]::new()

    $top = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $top 'Card.Head'
    $up = New-WtButton '' -Kind Icon -Icon 0xE74A -ToolTip '위 폴더 (Alt+↑)'
    $up.VerticalAlignment = 'Center'
    $up.Add_Click({ Show-WtDocFolder (Split-Path $script:current -Parent) -SelectTree })
    [System.Windows.Controls.DockPanel]::SetDock($up, 'Left')
    [void]$top.Children.Add($up)
    $openFolder = New-WtButton '탐색기에서 열기' -Kind Link -Icon 0xE838
    $openFolder.VerticalAlignment = 'Center'
    $openFolder.Add_Click({ if ($script:current -and $script:current -ne '*') { Open-WtPath $script:current } })
    $refresh = New-WtButton '' -Kind Icon -Icon 0xE72C -ToolTip '새로 고침 (F5)'
    $refresh.VerticalAlignment = 'Center'
    $refresh.Add_Click({ Show-WtDocFolder $script:current })
    $sb = New-WtSearchBox '찾기' -Compact
    $sb.Root.VerticalAlignment = 'Center'
    $sb.Root.Margin = [System.Windows.Thickness]::new(8, 0, 8, 0)
    $filter = $sb.Box
    $filter.ToolTip = '이 폴더에서 이름으로 찾습니다. 띄어 쓰면 낱말이 모두 들어간 이름만 (Ctrl+F)'
    $script:filterTimer = New-WtPollTimer { $script:filterTimer.Stop(); Update-WtDocList }
    $filter.Add_TextChanged({ $script:filterTimer.Stop(); $script:filterTimer.Start() })
    # ↓: 걸러진 목록으로 내려간다(11-24 실사용). 한글 조합 중이면 입력기가 받은 원래 키를 본다. Shift+↓ 등은 칸의 글 고르기로 남긴다
    $filter.Add_PreviewKeyDown({
            param($s, $e)
            $key = if ($e.Key -eq 'ImeProcessed') { $e.ImeProcessedKey } else { $e.Key }
            if ($key -eq 'Down' -and (Get-WtDocModifiers) -eq [System.Windows.Input.ModifierKeys]::None -and (Move-WtDocFilterToList)) { $e.Handled = $true }
        })
    foreach ($b in @($openFolder, $refresh)) { [System.Windows.Controls.DockPanel]::SetDock($b, 'Right'); [void]$top.Children.Add($b) }
    $pathText = New-WtText '' 'T.Strong'
    $pathText.TextWrapping = 'NoWrap'
    $pathText.TextTrimming = 'CharacterEllipsis'
    $pathText.VerticalAlignment = 'Center'
    $pathText.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    # 경로와 찾기 칸이 남는 폭을 나눠 갖는다. 찾기 칸은 240까지만 늘어나므로 넓으면 경로가 나머지를 쓴다
    $pathRow = [System.Windows.Controls.Grid]::new()
    $pathColumn = [System.Windows.Controls.ColumnDefinition]::new(); $pathColumn.Width = [System.Windows.GridLength]::new(1, 'Star')
    $findColumn = [System.Windows.Controls.ColumnDefinition]::new(); $findColumn.Width = [System.Windows.GridLength]::new(1, 'Star'); $findColumn.MaxWidth = 256
    $pathRow.ColumnDefinitions.Add($pathColumn); $pathRow.ColumnDefinitions.Add($findColumn)
    [System.Windows.Controls.Grid]::SetColumn($sb.Root, 1)
    [void]$pathRow.Children.Add($pathText)
    [void]$pathRow.Children.Add($sb.Root)
    [void]$top.Children.Add($pathRow)
    $colsBorder = [System.Windows.Controls.Border]::new()
    Set-WtStyle $colsBorder 'Doc.Columns'
    $colsBorder.Margin = [System.Windows.Thickness]::new(16, 0, 16, 0)
    $cols = [System.Windows.Controls.DockPanel]::new()
    foreach ($h in @(@('크기', 80, 'Right'), @('수정일', 130, 'Left'), @('종류', 90, 'Left'))) {
        $t = New-WtText $h[0] 'Doc.Column'
        $t.Width = $h[1]; $t.TextAlignment = $h[2]
        [System.Windows.Controls.DockPanel]::SetDock($t, 'Right')
        [void]$cols.Children.Add($t)
    }
    $nameHead = New-WtText '이름' 'Doc.Column'
    $nameHead.Margin = [System.Windows.Thickness]::new(28, 0, 0, 0)
    [void]$cols.Children.Add($nameHead)
    $colsBorder.Child = $cols
    $headStack = New-WtStack Vertical
    foreach ($x in @($top, $colsBorder)) { [void]$headStack.Children.Add($x) }
    [System.Windows.Controls.DockPanel]::SetDock($headStack, 'Top')
    [void]$rdock.Children.Add($headStack)

    # 아래 명령
    $cmd = [System.Windows.Controls.DockPanel]::new()
    Set-WtStyle $cmd 'Card.Foot'
    $status = New-WtText '' 'T.Sub'
    $status.VerticalAlignment = 'Center'
    $status.TextTrimming = 'CharacterEllipsis'
    $status.TextWrapping = 'NoWrap'
    $btns = New-WtStack Horizontal 8
    $open = New-WtButton '열기' -Kind Primary -Icon 0xE8E5
    $open.Tag = '원래 프로그램으로 열기 (Enter · 두 번 클릭)'
    $open.Add_Click({ Open-WtDocEntry (Get-WtDocSelected) })
    $reveal = New-WtButton '폴더에서 보기' -Icon 0xE838
    $reveal.Tag = '탐색기에서 이 파일을 골라 보여 줍니다'
    $reveal.Add_Click({ $x = Get-WtDocSelected; if ($x) { Show-WtDocInExplorer $x.Path } })
    $copy = New-WtButton '경로 복사' -Icon 0xE8C8
    $copy.Tag = '전체 경로를 클립보드에 복사'
    $copy.Add_Click({ $x = Get-WtDocSelected; if ($x) { Copy-WtDocPath $x.Path } })
    $pin = New-WtButton '즐겨찾기' -Icon 0xE734
    $pin.Tag = '즐겨찾기에 넣거나 뺍니다 (홈에도 보임)'
    $pin.Add_Click({
            $x = Get-WtDocSelected
            if (-not $x) { return }
            $on = Switch-WtDocPin $x.Path
            if ($script:current -eq '*') {
                # 해제한 줄은 다시 읽기를 기다리지 않고 바로 뺀다
                if (-not $on) { $script:entries = @($script:entries | Where-Object Path -ne $x.Path); Update-WtDocList -Keep }
                Show-WtDocFolder '*'
            } else { Update-WtDocCommands }
            Set-WtDocStatus $(if ($on) { "즐겨찾기에 넣었습니다: $($x.Name)" } else { "즐겨찾기를 해제했습니다: $($x.Name)" })
        })
    foreach ($b in @($open, $reveal, $copy, $pin)) {
        [System.Windows.Controls.ToolTipService]::SetShowOnDisabled($b, $true)   # 못 쓸 때 이유를 보여 준다
        [void](Add-WtChild $btns $b)
    }
    [System.Windows.Controls.DockPanel]::SetDock($btns, 'Left')
    [void]$cmd.Children.Add($btns)
    # 다시 읽는 동안(목록이 있을 때)의 취소. 목록이 비었을 때는 가운데 안내의 [취소]
    $cancelRead = New-WtButton '취소' -Kind Link
    $cancelRead.VerticalAlignment = 'Center'
    $cancelRead.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
    $cancelRead.Visibility = 'Collapsed'
    $cancelRead.Add_Click({ Cancel-WtDocFolder })
    [System.Windows.Controls.DockPanel]::SetDock($cancelRead, 'Right')
    [void]$cmd.Children.Add($cancelRead)
    $status.Margin = [System.Windows.Thickness]::new(12, 0, 0, 0)
    $status.TextAlignment = 'Right'
    [void]$cmd.Children.Add($status)
    [System.Windows.Controls.DockPanel]::SetDock($cmd, 'Bottom')
    [void]$rdock.Children.Add($cmd)

    # 목록 + 비었을 때 안내
    $area = [System.Windows.Controls.Grid]::new()
    Set-WtStyle $area 'Card.Body'
    $list = [System.Windows.Controls.ListBox]::new()
    Set-WtStyle $list 'Doc.List'
    $list.Add_SelectionChanged({ Update-WtDocCommands })
    # 스크롤 막대가 나타나면 표 머리도 그만큼 비워 열을 맞춘다
    $list.AddHandler([System.Windows.Controls.ScrollViewer]::ScrollChangedEvent, [System.Windows.Controls.ScrollChangedEventHandler] {
            param($s, $e)
            if ($e.ViewportWidthChange -eq 0) { return }
            $base = $script:ui.Columns.Padding
            $script:ui.Columns.Padding = [System.Windows.Thickness]::new($base.Left, $base.Top, $base.Left + [Math]::Max(0, $s.ActualWidth - $e.ViewportWidth), $base.Bottom)
        })
    $list.Add_MouseDoubleClick({
            param($s, $e)
            # 행 위에서 두 번 눌렀을 때만 (빈 곳 · 스크롤 막대는 무시)
            $d = $e.OriginalSource
            while ($d -and $d -isnot [System.Windows.Controls.ListBoxItem] -and $d -is [System.Windows.Media.Visual]) { $d = [System.Windows.Media.VisualTreeHelper]::GetParent($d) }
            if ($d -is [System.Windows.Controls.ListBoxItem]) { Open-WtDocEntry $d.Tag }
        })
    $list.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Enter' -and $s.SelectedItem) { Open-WtDocEntry $s.SelectedItem; $e.Handled = $true } })
    $list.ContextMenu = New-WtHomePinContextMenu
    $homePin = [System.Windows.Controls.MenuItem]::new(); $homePin.Header = '홈에 고정'
    [void]$list.ContextMenu.Items.Add($homePin)
    $list.Add_PreviewMouseRightButtonDown({
            param($s, $e)
            $container = [System.Windows.Controls.ItemsControl]::ContainerFromElement($s, $e.OriginalSource)
            $s.ContextMenu.Tag = if ($container) { $container.DataContext } else { $null }
        })
    $list.Add_ContextMenuOpening({
            param($s, $e)
            # 키보드로 열면 고른 줄이다(앞서 우클릭한 줄이 남아 있다)
            $entry = if ($e.CursorLeft -ge 0 -and $s.ContextMenu.Tag) { $s.ContextMenu.Tag } else { $s.SelectedItem }
            if (-not $entry -or $entry.Missing) { $e.Handled = $true; return }
            $s.ContextMenu.Items.Clear()
            [void]$s.ContextMenu.Items.Add((New-WtHomePinMenuItem ([pscustomobject]@{ Page = 'docs'; Key = $entry.Path; Title = $entry.Name; Sub = '문서'; Icon = 0xE8A5 })))
        })
    [void]$area.Children.Add($list)
    $emptyAdd = New-WtButton '폴더 추가' -Icon 0xE710
    $emptyAdd.Add_Click({ Add-WtDocRoot })
    $empty = New-WtEmptyState -Buttons $emptyAdd
    $empty.Text.TextAlignment = 'Center'   # 긴 오류 글이 두 줄이 되어도 줄마다 가운데
    $cancel = New-WtButton '취소' -Kind Link
    $cancel.Add_Click({ Cancel-WtDocFolder })
    $cancel.Visibility = 'Collapsed'
    [void](Add-WtChild $empty.Root $cancel)
    [void]$area.Children.Add($empty.Root)
    [void]$rdock.Children.Add($area)
    $right.Child = $rdock
    [System.Windows.Controls.Grid]::SetColumn($right, 1)
    [void]$grid.Children.Add($right)
    [void]$page.Panel.Children.Add($grid)

    # 문서 화면 단축키. 포커스가 왼쪽 메뉴 · 창 자체에 있어도 셸이 이 처리기에 다시 올려 준다
    $page.Root.Add_PreviewKeyDown({
            param($s, $e)
            $mods = Get-WtDocModifiers
            $key = if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key }
            if ($key -eq 'F5') { Show-WtDocFolder $script:current; $e.Handled = $true; return }
            if ($key -eq 'Up' -and ($mods -band [System.Windows.Input.ModifierKeys]::Alt) -and $script:ui.Up.IsEnabled) {
                Show-WtDocFolder (Split-Path $script:current -Parent) -SelectTree; $e.Handled = $true; return
            }
            if ($key -eq 'F' -and ($mods -band [System.Windows.Input.ModifierKeys]::Control)) { [void]$script:ui.Filter.Focus(); $e.Handled = $true }
        })

    $script:ui = @{
        Tree = $tree; RemoveRoot = $remove; List = $list; Filter = $filter; PathText = $pathText; Status = $status; Columns = $colsBorder
        Up = $up; OpenFolder = $openFolder; Open = $open; Pin = $pin; ItemButtons = @($open, $reveal, $copy, $pin)
        Empty = $empty.Root; EmptyText = $empty.Text; EmptyAdd = $emptyAdd; Cancel = $cancel; CancelRead = $cancelRead; Error = $null; Loading = $false
    }
    $page.Root
}

function Update-WtDocsView {
    Update-WtDocTree
    $roots = @(Get-WtDocRoots)
    $first = if ($roots.Count) { $roots[0] } else { '*' }
    $last = [string](Get-WtSetting 'docs.last')
    if ($last -and $last -ne $first -and (Get-WtDocChain $roots $last).Count) { Show-WtDocFolder $last -SelectTree -Fallback $first }
    else { Show-WtDocFolder $first -SelectTree }
}

Register-WtAddon -Id 'docs' -Title '문서' -Icon 0xE8B7 -Group '작업' -Order 50 -WarmUp View `
    -NewView { New-WtDocsView } `
    -Refresh { param($view) Update-WtDocsView } `
    -OnOpen { param($OpenArgs) Open-WtDocArgs $OpenArgs } `
    -ShortcutExists { param($Key) Test-WtDocShortcut $Key } `
    -OnExit { Stop-WtDocs } `
    -Help '폴더의 파일을 원래 프로그램으로 엽니다.' `
    -Shortcuts @(@('Enter', '고른 파일 열기 · 폴더 들어가기'), @('Alt + ↑', '위 폴더'), @('F5', '새로 고침'), @('Ctrl + F', '이름으로 필터링'), @('↓', '찾기 칸에서 목록으로'))

Export-ModuleMember -Function Get-WtDocKind, Format-WtDocSize, Get-WtDocEntries, Get-WtDocSubfolders, Get-WtDocPinEntries,
    Test-WtDocPinned, Switch-WtDocPin, Get-WtDocRoots, Get-WtDocChain, Find-WtDocEntry, Format-WtDocPathLabel
