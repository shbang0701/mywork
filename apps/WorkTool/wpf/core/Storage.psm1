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

# 중첩된 화면 갱신은 한 동작의 읽은 자료만 공유한다. 끝나거나 실패하면 참조를 모두 놓는다.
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

# 여러 단계인 디스크 작업 (화면 밖 실행 공간에서 돈다. 명령 없이 .NET만 쓴다. 예전 CSV만 Import-Csv). 검사가 응답 없는 폴더를 흉내 내려고 바꿔 끼운다.
# 메서드 하나로 끝나는 읽기 · 있는지 보기 · 폴더 만들기는 Invoke-WtDataCall로 스레드 풀에서 바로 부른다 (가장 빠르다)
$script:io = @{
    # 이 작업 안에서만 디스크에 닿는다. 경로 중간의 연결점도 따라가지 않는다.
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
                # 쓰다 만 사본이 완성된 첨부의 이름을 차지하지 않게 한다.
                $source = [IO.Path]::Combine($folder, "~$([guid]::NewGuid().ToString('N')).tmp")
                $outputFile = [IO.File]::Open($source,'CreateNew','Write','None')
                try {
                    try {
                        if ($inputFile) {
                            # 쓰기 공유 중 원본이 자라도 처음 확인한 바이트 수만 복사한다.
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
    # 변환 전 백업: 이미 있는 파일은 덮어쓰지 않고 -2 · -3 …을 붙인다. $text가 있으면(아직 파일에 쓰이지 않은 내용) 그 글을 쓴다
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
    # 예전 CSV: WinForms는 BOM 붙은 UTF-8로 쓴다. Excel에서 「CSV(쉼표로 분리)」로 다시 저장하면 BOM 없는 CP949가 될 수 있어서,
    # UTF-8로 읽히지 않으면 CP949로 읽는다(한글이 깨진 채로 가져오지 않게). 내용의 해시도 같이 돌려준다(바뀌었는지 알아보는 데 쓴다)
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
    # 결과 파일(Start-WtOutputFile): 임시 이름에 다 쓴 다음 빈 번호로 옮긴다. 옮기기는 있는 파일을 덮지 않는다(그사이 생긴 이름이면 다음 번호로).
    # 시간이 지나 취소됐으면 옮기지 않는다(늦게 답이 와도 파일이 생기지 않게). 옮기기를 시작했으면 Committed다. 실패하면 임시 파일 이름(Temp)도 준다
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

# 디스크 작업 하나($script:io의 이름)를 화면 밖에서 하고 정한 시간까지만 기다린다. 응답이 없으면 IOException.
# $Key: 같은 곳(데이터 폴더 · 예전 데이터 위치 · 앱 폴더)끼리 묶는다. 답 없는 작업이 남은 곳은 바로 실패한다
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

# 진입 스크립트가 자기 위치를 알려 준다. 묶음 파일이든 원본 폴더든 같은 방식으로 쓴다.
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

# 큰 저장소를 쓰는 탭이 선택적으로 등록한다. 앱 경로가 정해진 뒤에만 시험/사용자 데이터 경로를 연다.
# 읽은 원자료는 준비 함수에서도 수정하지 않는다. 파일 지문과 읽기 검증을 통과한 경우만 재사용한다.
function Register-WtStorePreparation {
    param([string]$Name, [Management.Automation.CommandInfo]$Prepare, [Management.Automation.CommandInfo[]]$Functions, $Context, [string]$CacheName)
    $script:storePreparers[$Name] = @{ Prepare = $Prepare; Functions = $Functions; Context = $Context; CacheName = $CacheName }
    if ($script:prepareLate -and $script:preparationEnabled -and !$script:storePreparations.ContainsKey($Name)) { Start-WtStoreRead $Name }
}

# 테마 아이콘만 쓰는 재생성 가능 캐시. 사용자 데이터·공유 폴더·백업 대기열과 분리한다.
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

# 바로 가기용 WorkTool.ico를 로컬 위치(1순위 배포 앱 폴더, 2순위 로컬 앱 데이터)에 한 번 만든다.
# 이미 파일이 있으면 사용자가 바꾼 아이콘을 보존하도록 덮어쓰지 않고 그 경로를 돌려준다.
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
        # 메모의 화면 밖 작업에도 이 함수만 복사된다. 저장소와 같이 읽는 동안 교체를 허용한다.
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

# 받아들인 문서의 항목은 불변이다. 바뀌지 않은 항목의 JSON 조각을 재사용하며, 약한 키로 옛 항목을 붙잡지 않는다.
function ConvertTo-WtStoreDocumentJson($Document, $Cache, $Factory) {
    # 일반 JSON 호출에도 같은 내용을 쓴다. 항목 목록을 가진 저장소 문서에만 조각 재사용을 적용한다.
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
        # 문서의 items 안 항목은 깊이 2에서 시작한다. 전체 문서 Depth 20과 같은 한도다.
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
            # 원자료/직렬화 조각은 여기서 완성된다. 뒤에서 Value를 붙일 해시 테이블과는 분리해 넘긴다.
            $ready.Enqueue(@{ Document = $read.Document; Serialization = $read.Serialization; Stamp = $read.Stamp })
            $signal.Set()
            $cache = if ($cachePath) { Read-WtCacheFile $cachePath } else { $null }
            $read.Value = & $prepare $read.Document $cache $context
            $read
        } -ArgumentList $reader, $spec.Prepare.Name, $spec.Context, $cachePath, $ready, $signal -Functions $functions -Session Default
        $script:storePreparations[$Name] = @{ Work = $work; Signal=$signal; Used = $false; Value = $null; Stamp = $null; Ready = $ready; Read = $null }
    } catch { }   # 준비가 실패하면 보통 읽기가 기존 오류 표시 경로로 알린다.
}

# 준비 중에도 파일 읽기가 끝났으면 기다리지 않고 받는다. 실패/취소된 작업의 중간 자료는 쓰지 않는다.
function Get-WtPreparedRead($Preparation) {
    if (-not $Preparation -or $Preparation.Work.State -ne 'running') { return $null }
    if ($null -eq $Preparation.Read) {
        # 먼저 누른 경우 원자료까지만 짧게 합류한다. 느린 연결 해석이나 실패한 작업은 기다리지 않는다.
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

# 데이터 폴더마다 하나의 앱만 쓴다. 빈 잠금 파일은 남겨 두고 핸들만 해제한다 (Close-WtDataLock).
function Open-WtDataLock {
    $path = Join-Path (Get-WtDataRoot) '.worktool.lock'
    try { Invoke-WtDataIo Lock -Arguments $path -Reserved }
    catch {
        if ($_.Exception.InnerException -is [TimeoutException]) { throw }
        throw '같은 데이터 폴더를 사용하는 WorkTool이 실행 중이거나 폴더를 잠글 수 없습니다. 기존 창·트레이를 확인하세요.'
    }
}

# 오류를 데이터 폴더의 logs\error.log에 남긴다. 남기지 못해도 하던 일은 이어 간다
function Write-WtErrorLog([string]$Where, [string]$Text) {
    try { Invoke-WtDataIo Log -Arguments (Join-Path (Get-WtDataRoot) 'logs'), "$([datetime]::Now.ToString('yyyy-MM-dd HH:mm:ss')) [$Where]`r`n$Text`r`n`r`n" } catch { }
}

# 잠금을 푼다. 응답 없는 공유 폴더여도 오래 기다리지 않는다 (못 풀면 앱 프로세스가 끝날 때 풀린다)
function Close-WtDataLock($Lock) {
    if (-not $Lock) { return }
    try { [void](Invoke-WtDataIo Unlock -Arguments (, $Lock) -TimeoutMs 2000 -Reserved) } catch { }
}

# 데이터 폴더. 앱 폴더에 datapath.txt가 있으면 그 첫 줄의 경로, 없으면 문서\WorkTool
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
        # 문서 폴더가 서버로 옮겨져 있어도 여기서 확인하러 가지 않는다 (확인 · 만들기는 아래 화면 밖 작업에서)
        $docs = [Environment]::GetFolderPath('MyDocuments', 'DoNotVerify')
        if (-not $docs) { $docs = $HOME }
        $path = Join-Path $docs 'WorkTool'
    }
    $full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($path)
    [void](Invoke-WtDataCall (New-WtCall ([IO.Directory]) CreateDirectory $full))
    $script:dataRoot = $full
    $script:dataRoot
}

# JSON 파일 하나를 읽는다. 없으면 $null. 아직 파일에 쓰이지 않은 내용(쓰는 중 · 늦게 실패해 앱이 가진 것)이 있으면
# 디스크 대신 그것을 돌려준다. 앱이 가진 내용과 화면이 늘 같게.
# 날짜처럼 보이는 글("2026-10-25T21:54:29")도 글 그대로 둔다. 기본값이면 [datetime]으로 바뀌고, 다시 글로 쓰면 문화권 모양이 된다
function Read-WtJsonFile([string]$Path) {
    $text = Read-WtJsonText $Path
    if ($null -eq $text) { return $null }
    $text | ConvertFrom-Json -Depth 20 -DateKind String
}

# JSON 파일의 글. 파일이 없으면 $null (빈 파일이면 ''). 아직 파일에 쓰이지 않은 내용이 있으면 그 글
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
        # 호출자가 소유권을 넘기는 불변 문서. 직렬화 전부터 통로의 받아들인 버전에 포함한다.
        [void](Submit-WtDataWrite $Path -Document $Data -Deferred:$Deferred)
        return
    }
    $json = if ($script:compactStores[$Path]) {
        ConvertTo-WtStoreDocumentJson $Data ([Runtime.CompilerServices.ConditionalWeakTable[object,object]]::new()) (Get-WtStoreJsonPartsFactory)
    } else { ConvertTo-Json -InputObject $Data -Depth 20 }
    # 작은 설정은 JSON 자체가 불변 사본이다. 지연 쓰기에도 별도 복사나 문서 직렬화 작업이 필요 없다.
    $entry = Submit-WtDataWrite $Path $json -Deferred:$Deferred
    if (!$Deferred) { Wait-WtDataWrite $entry $script:writeWaitMs }
}

# 호출 하나의 이미 직렬화된 쓰기만 기다리지 않는다. 설정처럼 작은 문서를 함께 저장하는 화면용이다.
# 기본 대기 시간과 다른 호출의 동작은 finally에서 즉시 복구한다. 받아들인 내용/실패/종료 확인은 같은 통로다.
function Invoke-WtQueuedStoreWrite {
    param([Parameter(Mandatory)][scriptblock]$Action, [object[]]$ArgumentList = @())
    $previousWait = $script:writeWaitMs
    try { $script:writeWaitMs = 0; & $Action @ArgumentList }
    finally { $script:writeWaitMs = $previousWait }
}

# ---- 저장 통로
# 파일마다 버전을 센다: 넣은 쓰기마다 버전이 하나씩 오르고, 넣은 순간 받아들인 버전(Accepted)이 된다.
#   확인된 버전(Confirmed): 파일에 쓰였다고 확인된 가장 새 버전
# 받아들인 버전 > 확인된 버전인데 쓰는 중인 것이 없으면, 그 내용을 실패로 남겨 둔다(Failed). 버전이 같아져야 「저장됨」이다

# 실제로 쓰기 (화면 밖에서 돈다): 임시 파일에 쓰고 바꿔치기
function Test-WtLargeDataText([string]$Text) { $Text.Length -ge 65536 }

# 공유 위반·잠금 위반만 다시 시도한다. 합계 225ms로 일반 저장의 화면 대기(400ms) 안에 여유를 둔다.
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
            # 같은 UTF-8 바이트로 쓰고 지문도 계산한다. 닫은 임시 파일을 다시 열지 않는다.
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
                # 첫 시도 때 원본이 잠겼다면 교체 재시도 때도 하루 백업을 시도한다. 백업 실패는 저장을 막지 않는다.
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

# 통로가 돌리는 코드. 문서 저장이면 성공 때 쓴 바이트 수|SHA256을 돌려준다.
# 검사는 쓰기 앞에 기다림만 끼워 넣는다 (Write-WtDataFile과 반환 지문은 그대로 둔다)
$script:writeJob = { param($p, $json, [bool]$fingerprint = $true, [bool]$nested = $false) Write-WtDataFile $p $json -Fingerprint:$fingerprint -Nested:$nested }

# 파일 하나의 기록 (버전 · 받아들인 것 · 실패로 남은 것)
function Get-WtDataFileRecord([string]$Path) {
    $k = $Path.ToLowerInvariant()
    if (-not $script:writeFiles.ContainsKey($k)) {
        $script:writeFiles[$k] = @{ Path = $Path; Version = 0; Accepted = $null; Confirmed = 0; Failed = $null; LastError = $null; Told = $false }
    }
    $script:writeFiles[$k]
}

# 쓰기 하나를 통로에 넣는다. 넣는 순간 받아들인 버전이 된다.
# 같은 파일의 아직 시작하지 않은 쓰기는 새 내용으로 바꾼다 (새 내용이 앞 내용을 담고 있다)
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

# 디바운스 중에도 Accepted와 읽기 결과는 최신 버전이다. 일반 저장이 오면 같은 파일의 예약을 대체한다.
function Flush-WtDeferredWrites {
    if ($script:deferTimer) { $script:deferTimer.Stop() }
    $last=if ($script:writeCurrent.Deferred) { $script:writeCurrent }
    foreach ($entry in $script:writeQueue) {
        if ($entry.Deferred) { $last=$entry; $entry.Deferred=$false }
    }
    Start-WtDataWriteNext
    # 종료 시 로컬 설정 쓰기만 남았다면 평소 저장과 같은 한도에서 마쳐 불필요한 대기 창을 피한다.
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

# 쓰는 것이 없으면 다음 차례를 시작한다. 한 번에 하나만 쓴다 (같은 임시 파일 · 바꿔치기가 겹치지 않게).
# 시작 자체가 실패해도 늦은 실패와 같은 길로 남기고 다음 차례로 간다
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

# 쓰기 하나가 끝났을 때 (화면 스레드): 성공이면 확인된 버전을 올리고, 실패면 실패로 남긴다. 그 뒤 다음 차례를 시작한다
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

# 쓰기 실패가 지나는 단 하나의 길 (바로 실패 · 시작 실패 · 늦은 실패): 이유를 적고, 받아들인 내용을 실패로 남기고, 알린다
function Set-WtDataWriteFailed($Entry, [Exception]$Exception) {
    $Entry.State = 'failed'
    $Entry.Exception = $Exception
    $rec = Get-WtDataFileRecord $Entry.Path
    $rec.LastError = $Exception
    Update-WtDataFileState $rec
    # 쓰기 작업은 독립 실행 공간이다. 원래 예외에 담은 단계를 여기서 데이터 폴더의 로그에 남긴다.
    $stage = $Exception.Data['WtWriteStage'] ?? '저장 준비'
    $reason = "0x$($Exception.HResult.ToString('X8')) $($Exception.Message)"
    if ($Exception.Data['WtCleanupError']) { $reason += " (임시 파일 정리 실패: $($Exception.Data['WtCleanupError']))" }
    Write-WtErrorLog "저장 $($Entry.Path) · $stage" $reason
}

# 버전을 맞추고(실패로 남기기 · 지우기) 화면에 알린다. 실패로 남으면 저장될 때까지 한 번만 알린다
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
# 이 파일을 쓰는 중이거나 차례를 기다리는 것 중 가장 새 것
function Get-WtDataWriteFlying([string]$Path) {
    for ($i = $script:writeQueue.Count - 1; $i -ge 0; $i--) { if ($script:writeQueue[$i].Path -ieq $Path) { return $script:writeQueue[$i] } }
    if ($script:writeCurrent -and $script:writeCurrent.Path -ieq $Path) { return $script:writeCurrent }
    $null
}

# 이 쓰기가 끝날 때까지 정한 시간만 기다린다. 앞 차례가 이미 오래 걸리면(응답 없는 폴더) 기다리지 않는다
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

# 이 파일에 아직 파일에 쓰이지 않은 내용: 쓰는 중인 가장 새 것, 없으면 실패로 남은 것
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

# 쓰지 못한 내용을 앱이 가지고 있는 파일들 @{ Path; Name; Message }
function Get-WtDataUnsaved {
    foreach ($rec in @($script:writeFiles.Values)) {
        if ($rec.Failed -and -not (Get-WtDataWriteFlying $rec.Path)) {
            [pscustomobject]@{ Path = $rec.Path; Name = [IO.Path]::GetFileName($rec.Path); Message = [string]$rec.Failed.Exception.Message }
        }
    }
}

# 쓰지 못한 내용을 다시 쓴다 (사용자가 [다시 시도] · Ctrl+S를 눌렀을 때). -Path가 없으면 모두. 화면은 정한 시간만 기다린다
function Resume-WtDataWrites([string]$Path = '') {
    $entries = foreach ($rec in @($script:writeFiles.Values)) {
        if (-not $rec.Failed -or ($Path -and $rec.Path -ine $Path) -or (Get-WtDataWriteFlying $rec.Path)) { continue }
        Submit-WtDataWrite $rec.Path $rec.Failed.Json -Document $rec.Failed.Document
    }
    foreach ($e in @($entries)) { Wait-WtDataWrite $e $script:writeWaitMs }
}

# 저장 중이거나 쓰지 못한 내용이 있는지
function Test-WtDataWriting {
    # Dispatcher 없이 대기하는 호출도 기한이 지나면 제출한다.
    if (!$script:writeCurrent -and $script:writeQueue.Count -and $script:writeQueue[0].Watch.ElapsedMilliseconds -ge 200) { Start-WtDataWriteNext }
    [bool]($script:writeCurrent -or $script:writeQueue.Count)
}

# 사용자가 「저장하지 않고 끝내기」를 골랐을 때만 셸이 부른다. 남은 쓰기와 쓰지 못한 내용을 버린다
# (임시 파일에 쓰는 중이면 원래 파일은 그대로다)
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

# 저장 통로 상태: 남은 수 · 「응답 없음」(지금 쓰는 것이 $script:writeSlowMs를 넘김) · 걸린 초
function Get-WtDataWriteState {
    $current = $script:writeCurrent
    $ms = if ($current) { $current.Watch.ElapsedMilliseconds } else { 0 }
    [pscustomobject]@{ Count = $script:writeQueue.Count + [int][bool]$current; Slow = $ms -ge $script:writeSlowMs; Seconds = [int][Math]::Floor($ms / 1000) }
}

# 파일 저장 상태가 바뀔 때(쓰기가 끝남 · 실패로 남음 · 다시 써서 저장됨) 부를 처리기 { param($path, $state) }.
# $state는 Get-WtDataWriteStatus의 State. 나중에(화면 스레드가 한가할 때) 부른다
function Register-WtDataWriteHandler([scriptblock]$Handler) { $script:writeHandlers.Add($Handler) }

# 알릴 것을 모아 두고, 화면 스레드가 한가할 때 한 번에 알린다 (처리기 안에서 다시 저장해도 이 함수 안에서 겹치지 않게)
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

# Windows 장치 이름과 끝의 공백·점은 확장자가 붙어도 파일 이름으로 쓰지 않는다.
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

# 데이터 폴더 안의 하위 폴더(예: 사용자가 파일을 넣어 두는 곳). -Create면 없을 때 만든다
function Get-WtDataFolder {
    param([Parameter(Mandatory)][ValidatePattern('\A[a-z0-9-]+(?:/[a-z0-9-]+|/[0-9]{6,}/removed)?\z', Options='IgnoreCase, CultureInvariant')][string]$Name, [switch]$Create)
    foreach ($part in $Name.Split('/')) { Assert-WtDataName $part }
    $path = [IO.Path]::GetFullPath([IO.Path]::Combine((Get-WtDataRoot), $Name))
    if ($Create) { [void](Invoke-WtDataIo DataFile -Arguments @('folder', (Get-WtDataRoot), $path)) }
    $path
}

# 데이터 폴더 안에만 첨부한다. 기존 결과 파일 통로로 완성된 PNG를 빈 번호에 저장하고 상대 경로만 돌려준다.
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

# 화면에서 변경 여부를 판단하는 표식: 내용의 크기 · 해시. 같은 크기 · 시각으로 덮어쓴 외부 변경도 놓치지 않는다.
# 다른 프로그램(동기화 · 백신 등)이 잡고 있어 못 읽거나 데이터 폴더가 답하지 않으면 매번 다른 표식을 돌려줘, 화면이 그냥 다시 읽게 한다
# (읽기 실패는 다시 읽을 때 알린다)
function New-WtStoreReadCall([string]$Name, [string]$Path, [long]$MaxBytes=0) {
    # 열기부터 닫기까지 스레드 풀에서 실행한다. 하위 저장소는 같은 작업에서 연결점도 검사한다.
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
        # 읽던 파일이 .bak으로 옮겨져도 같은 핸들에서 끝까지 읽는다.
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
    # 저장 중인 내용은 다 쓴 뒤의 파일과 같은 표식이 되게 같은 바이트(UTF-8, BOM 없음)로 잰다
    $pending = Get-WtDataWritePending $path
    if ($pending) {
        if ($null -ne $pending.Document) { return @{ Stamp = "$scope|accepted:$($pending.Version)"; Bytes = $null; HasBytes = $false; Missing = $false } }
        # 받아들인 버전의 Json은 변하지 않는다. 새 쓰기는 새 항목이므로 이전 표식을 재사용하지 않는다.
        # 바이트 배열은 보관하지 않고, 경로는 호출 때 붙여 기존 대소문자 동작을 유지한다.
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
    # Invoke-WtWork는 byte[]를 하나의 결과로 반환한다. 중간 함수의 파이프라인에서
    # 바이트마다 풀지 않고 직접 받아, 실행 공간을 만들지 않는 파일 읽기 통로를 쓴다.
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

# 같은 세션에서 받아들인 쓰기만 비교한다. 외부 변경 확인에는 계속 파일 내용의 지문을 쓴다.
function Get-WtStoreVersion([string[]]$Names) {
    $versions = foreach ($name in $Names) { [long]$script:writeFiles[(Get-WtStorePath $name)].Version }
    "$script:storeSession|$($versions -join ',')"
}

# 한 화면이 직접 또는 등록된 출처를 거쳐 읽은 파일의 표식만 기억한다. 바이트는 읽기 동작 밖에 보관하지 않는다.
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
            # 확인 중 새 편집을 시작했다면 다음 진입까지 보류한다. 실패한 읽기는 정상 캐시로 인정하지 않는다.
            $root=$current.Root ?? $current.List
            if ($root -and !$root.IsVisible) { return }
            if ($work.State -eq 'done' -and (!$saved.Dirty -or !(& $saved.Dirty))) {
                Invoke-WtReadAction $saved.Refresh
            }
        }
    } catch { $State.ReadView=$null }
}

# 문서 맨 위의 키 중 schema · saved · items가 아닌 것 (importedFrom · 더 새 앱이 더한 키 등)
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

# 읽기를 거부한다: 거부했다고 적고 예외를 올린다. 파일은 바꾸지 않는다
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
# 큰 목록은 원소마다 속성 객체를 만들지 않고 불변 JSON 조각을 공유한다.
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
        # 형식 변환은 원자료를 바꿀 수 있으므로 준비 중에는 기존 읽기 경로로 간다.
        if ($null -eq $StampInfo) { $StampInfo = Get-WtStoreStampInfo $Name }
        if ($StampInfo.Stamp -ceq "$path|session:$script:storeSession|$($read.Stamp)") {
            $doc = $read.Document; $hasPrepared = $true
            # 원자료를 먼저 읽었어도 나중에 완성된 준비 결과를 한 번 채택할 기회는 남긴다.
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
    # items는 꼭 목록이다. 없거나 null이면 빈 목록이 아니라 깨진 파일로 본다(빈 목록으로 저장하면 원래 내용을 모른 채 덮게 된다)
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
        # 변환 코드가 만든 객체(해시 테이블 등) 대신, 다음에 읽을 때와 같은 모양(저장한 JSON을 다시 읽은 것)으로 돌려준다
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

# null만 빼고 빈 목록 · 중첩 목록도 한 항목으로 보존한다.
function Copy-WtNonNullItems([object[]]$Items) {
    $list = [Collections.Generic.List[object]]::new($Items.Count)
    foreach ($item in $Items) { if ($null -ne $item) { $list.Add($item) } }
    , $list.ToArray()
}

# 저장소의 항목만 배열로 돌려준다. 파일이 없으면 빈 배열. null 항목은 뺀다(예전부터 쓰던 탭용).
# 항목을 고쳐 저장하는 새 코드는 null · 깨진 항목까지 그대로 다루는 Open-WtStore · Save-WtStore를 쓴다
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
    # if 식으로 받으면 항목 하나짜리 목록이 펴져서 목록이 아니게 되므로 나눠서 넣는다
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

# 저장소의 읽기·변환 외피. 캐시 슬롯은 호출자가 소유하며 항목의 뜻과 변환은 넘긴 함수가 정한다.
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

# 핸들 하나. 저장 모듈은 만든 핸들을 다시 고치지 않는다(저장하면 새 핸들을 만든다). 부르는 쪽도 고치지 않는다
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
# 새 항목 ID
function New-WtId { [guid]::NewGuid().ToString('N').Substring(0, 12) }

# ---- 예전(WinForms) WorkTool 데이터
# 예전 데이터 폴더를 찾는다. 설정에 적은 위치 → 이 파일 옆 data → 한 단계 위 data 순서.
# 설정한 위치가 응답하지 않으면 못 찾은 것으로 본다 (화면이 기다리지 않게)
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

# 예전 CSV 하나를 읽는다. 파일이 없으면 $null. 있으면 @{ Rows(줄 목록, 빈 파일이면 빈 배열); Sha256(내용 해시); Encoding('utf-8' | 'cp949'); File }
function Read-WtLegacyCsv([string]$Folder, [string]$Name) {
    $r = Invoke-WtDataIo ReadCsv -Arguments (Join-Path $Folder "$Name.csv") -Key 'legacy' -Where '예전 데이터 위치' -Session Default
    if ($null -eq $r) { return $null }
    [pscustomobject]@{ Rows = @($r.Rows); Sha256 = $r.Sha256; Encoding = $r.Encoding; File = "$Name.csv" }
}

# 예전 CSV 하나의 줄만 읽는다. 파일이 없으면 $null (빈 파일이면 빈 배열)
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
