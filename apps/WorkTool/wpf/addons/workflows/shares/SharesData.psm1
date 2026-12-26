# @wt-value {"id":"shares","name":"공유폴더 대장","item":"공유폴더","names":["공유폴더","경로","관리자","읽기/쓰기 그룹","읽기 그룹","도메인","스토리지","할당량","사용량","남은 용량","이전 이름","이전 경로","이전 할당량"]}
# 공유폴더 대장의 자료: 저장소, 역인덱스, 편집과 변경 이력, 다른 탭에 주는 값. 화면은 없다. 설계는 docs/plans/shares-design.md
<#
저장소 (모두 core\Storage.psm1만 거친다)
  shares/folders       items(공유폴더), groups(AD 그룹), users(사람). 사람은 계정마다 한 번, 그룹은 계정 키만, 공유폴더는 그룹 id만 가진다
  shares/lookups       도메인 @{ id; name; fqdn; run }
  shares-history/<도메인 id>  그 도메인의 변경 이력. items는 @{ id(공유폴더); entries }이고 entries는 오래된 것부터 최근 200건. 처음 바뀔 때 만든다
                       도메인이 없는 공유폴더는 shares-history/none. AD 결과로 수백 개가 한꺼번에 바뀌어도 한 번 읽고 한 번 쓴다
대장에 등록한 때는 공유폴더의 added @{ at; kind }에 둔다. 수백 개를 한꺼번에 등록해도 파일 하나만 쓰고, 200건이 넘어도 남는다.
바로 앞의 이름, 경로, 할당량은 공유폴더의 prev @{ name; path; quota }에 바뀐 것만 둔다. 다른 탭에 값을 줄 때 이력을 읽지 않는다.

자료 하나(Open-WtShareData)를 모듈이 나눠 쓴다. 다른 곳에서 파일이 바뀌면 다음에 열 때 다시 읽고 역인덱스를 다시 만든다.
안의 공유폴더, 그룹, 사람 객체는 고치지 않는다. 바꿀 때는 그 객체만 새로 만들어 끼운다. 그래서 실행 취소는 앞 객체를 들고 있으면 되고,
화면 밖에서 비교하거나 저장하는 동안 바뀌지 않는다.

바꾸는 함수는 @{ Success; Reason; Field; Value; Changes; Undo }를 돌려준다. Field는 틀린 칸의 이름, Undo는 Undo-WtShareChange에 넘길 값이다.
#>
$ErrorActionPreference = 'Stop'

$script:rights = [ordered]@{ w = '읽기/쓰기'; r = '읽기' }
$script:historyMax = 200
$script:historyPeople = 200   # 이력 한 건에 이름을 적는 구성원 수
$script:shares = $null
$script:inv = [Globalization.CultureInfo]::InvariantCulture
$script:valueNames = '공유폴더', '경로', '관리자', '읽기/쓰기 그룹', '읽기 그룹', '도메인', '스토리지', '할당량', '사용량', '남은 용량', '이전 이름', '이전 경로', '이전 할당량'

# ---- 입력 읽기와 글로 바꾸기

function Get-WtShareRights { $script:rights }

# 그룹 이름 끝의 _W는 읽기/쓰기, _R은 읽기. 끝이 다르면 빈 글
function Get-WtShareRight([string]$GroupName) {
    if ($GroupName -match '_([WR])\z') { $Matches[1].ToLowerInvariant() } else { '' }
}

# 500, 500 GB, 1.5 TB → GB 숫자. 읽을 수 없으면 $null
function ConvertFrom-WtShareSize([string]$Text) {
    if ($Text.Trim() -notmatch '\A([0-9]{1,9}(?:\.[0-9]{1,6})?)\s*(TB?|GB?)?\z') { return $null }
    $unit = [string]$Matches[2]
    $size = [double]::Parse($Matches[1], $script:inv)
    if ($unit -like 'T*') { $size *= 1024 }
    # 정수면 정수로 둔다. 파일에 500.0으로 적히지 않는다
    if ($size -eq [Math]::Floor($size)) { [long]$size } else { $size }
}

# GB 숫자 → 500 GB, 1.5 TB. 없으면 빈 글
function Format-WtShareSize($Size) {
    if ($null -eq $Size) { return '' }
    if ($Size -ge 1024) { ([double]$Size / 1024).ToString('0.##', $script:inv) + ' TB' } else { ([double]$Size).ToString('0.#', $script:inv) + ' GB' }
}

# 앱이 찍은 시각을 목록 줄의 글로: 오늘 09:40, 12-21 08:50
function Format-WtShareTime([string]$Stamp) {
    $time = ConvertFrom-WtStamp $Stamp
    if (-not $time) { return $Stamp }
    $local = $time.LocalDateTime
    if ($local.Date -eq [datetime]::Today) { "오늘 $($local.ToString('HH:mm'))" } else { Format-WtDate $local -Kind table -Time }
}

# 2019-03-14, 2019-03, 2019, 20190314, 2019.3.14 → 아는 데까지만 2019-03-14 모양. 없는 날이거나 읽을 수 없으면 $null
function ConvertFrom-WtShareDate([string]$Text) {
    if ($Text.Trim() -notmatch '\A([0-9]{4})(?:([-./])([0-9]{1,2})(?:\2([0-9]{1,2}))?|([0-9]{2})([0-9]{2})?)?\z') { return $null }
    $parts = @($Matches[1], ($Matches[3] ?? $Matches[5]), ($Matches[4] ?? $Matches[6])) -ne $null
    $full = (@($parts | ForEach-Object { $_.PadLeft(2, '0') }) + @('01', '01'))[0..2] -join '-'
    if (-not (ConvertFrom-WtDateText $full)) { return $null }
    $full.Substring(0, 1 + 3 * $parts.Count)
}

# \\NAS-01\Sales_Share → 스토리지와 이름. 화면이 경로를 붙였을 때 나머지 칸을 채우는 데 쓴다
function Split-WtSharePath([string]$Path) {
    $parts = $Path.Trim().Trim('"').TrimStart('\').TrimEnd('\').Split('\')
    @{ Storage = $parts[0]; Name = $(if ($parts.Count -gt 1) { $parts[-1] } else { '' }) }
}

# 사람 하나. 정보를 모르는 계정이면 계정을 이름으로 쓴다
function Get-WtSharePerson($Users, [string]$Key) {
    $user = $Users[$Key]
    $account = $Key -replace '\A[^/]*/'
    [pscustomobject]@{ Key = $Key; Account = $account; Name = $(if ($user.name) { $user.name } else { $account })
        Dept = [string]$user.dept; Mail = [string]$user.mail; Enabled = -not $user.off }
}

# ---- 읽기와 역인덱스

function New-WtShareData {
    @{ Store = $null; Stamp = ''; Error = ''; Revision = 0L; Items = @(); Groups = @{}; Users = @{}
        LookupStore = $null; LookupStamp = ''; LookupError = ''; Domains = @(); DomainById = @{}
        Folders = @(); FolderById = @{}; FolderByPath = @{}; GroupByName = @{}; FoldersByGroup = @{}; FoldersByUser = @{}; SearchText = @{}; Logs = @{} }
}

# 대장을 연다. 읽은 뒤 파일이 바뀌지 않았으면 그대로 돌려준다. 읽지 못하면 Error, LookupError에 이유를 담는다
function Open-WtShareData([switch]$Force) {
    if (-not $script:shares) { $script:shares = New-WtShareData }
    $data = $script:shares
    # 표식과 내용을 같은 바이트에서 얻는다. 그 사이 파일이 바뀌어도 옛 표식에 새 내용이 붙지 않는다
    Invoke-WtReadAction {
        $lookupStamp = Get-WtStoreStamp 'shares/lookups'
        $changed = $Force -or $lookupStamp -cne $data.LookupStamp
        if ($changed) { Read-WtShareLookups $data $lookupStamp }
        $stamp = Get-WtStoreStamp 'shares/folders'
        if ($Force -or $stamp -cne $data.Stamp) { Read-WtShareFolders $data $stamp; $changed = $true }
        if ($changed) { Rebuild-WtShareIndex $data }
    }
    $data
}

function Read-WtShareLookups($Data, [string]$Stamp) {
    $store = Open-WtStore 'shares/lookups'
    $Data.LookupStore = $store
    $Data.LookupStamp = $Stamp
    $Data.LookupError = [string]$store.Error
    $Data.DomainById = [hashtable]::new([StringComparer]::Ordinal)
    $Data.Domains = @(foreach ($item in $store.Items) {
            $id = Get-WtField $item 'id'
            if ($id -isnot [string] -or -not $id -or $Data.DomainById.ContainsKey($id)) { continue }
            $Data.DomainById[$id] = $item
            $item
        })
}

function Read-WtShareFolders($Data, [string]$Stamp) {
    $store = Open-WtStore 'shares/folders'
    $Data.Store = $store
    $Data.Stamp = $Stamp
    $Data.Error = [string]$store.Error
    $Data.Items = [object[]]$store.Items
    $Data.Users = ConvertTo-WtShareTable (Get-WtField $store.Doc 'users')
    $Data.Groups = ConvertTo-WtShareTable (Get-WtField $store.Doc 'groups')
    foreach ($group in $Data.Groups.Values) {
        # 계정 키는 한 번만 형식을 정해 둔다. 뒤의 집합 비교가 .NET 안에서 끝난다
        if ($group.members -is [string[]]) { continue }
        if ($null -eq $group.members) { Set-WtField $group 'members' ([string[]]@()) } else { $group.members = [string[]]$group.members }
    }
}

# 파일에서 읽은 객체를 키로 찾는 사전으로 바꾼다. 아직 쓰는 중인 자료는 이미 사전이다
function ConvertTo-WtShareTable($Raw) {
    if ($Raw -is [hashtable]) { return $Raw }
    $table = [hashtable]::new([StringComparer]::Ordinal)
    if ($Raw -is [Management.Automation.PSCustomObject]) {
        foreach ($field in $Raw.PSObject.Properties) { $value = $field.Value; if ($value -is [Management.Automation.PSCustomObject]) { $table[$field.Name] = $value } }
    }
    $table
}

<#
자료를 읽거나 바꾼 뒤 한 번 훑어 사전을 만든다. 파일에는 쓰지 않는다.
  Folders         도메인 순서, 이름 순서의 공유폴더
  FolderById      공유폴더 id → 공유폴더
  FolderByPath    경로(대소문자 구분 없음) → 공유폴더
  GroupByName     도메인 id/그룹 이름(대소문자 구분 없음) → @{ Id; Group }
  FoldersByGroup  그룹 id → 공유폴더 목록
  FoldersByUser   도메인 id/계정 → @{ Id(공유폴더); Right; Both; Groups(그룹 이름) } 목록
  SearchText      공유폴더 id → 찾기에 쓰는 글(이름, 경로, 관리자, 그룹 이름)
같은 폴더의 같은 그룹들에 든 사람은 FoldersByUser의 항목 객체 하나를 나눠 쓴다. 소속이 수만 건이어도 객체는 폴더마다 몇 개뿐이다.
#>
function Rebuild-WtShareIndex($Data) {
    $ignore = [StringComparer]::OrdinalIgnoreCase; $ordinal = [StringComparer]::Ordinal
    $byId = [hashtable]::new($ordinal); $byPath = [hashtable]::new($ignore); $byName = [hashtable]::new($ignore); $byGroup = [hashtable]::new($ordinal); $search = [hashtable]::new($ordinal)
    $groups = $Data.Groups
    foreach ($id in $groups.Keys) { $group = $groups[$id]; $byName["$($group.domain)/$($group.name)"] = [pscustomobject]@{ Id = $id; Group = $group } }
    $order = [hashtable]::new($ordinal)
    foreach ($domain in $Data.Domains) { $order[$domain.id] = $order.Count }
    $folders = @(foreach ($folder in $Data.Items) {
            $id = $folder.id
            if ($id -isnot [string] -or -not $id -or $folder.name -isnot [string] -or $null -ne $byId[$id]) { continue }
            $byId[$id] = $folder
            if ($folder.path) { $byPath[$folder.path] = $folder }
            $names = foreach ($link in $folder.groups) {
                $key = [string]$link.id
                if ($null -eq $groups[$key]) { continue }
                $groups[$key].name
                $byGroup[$key] = [object[]]@(if ($null -ne $byGroup[$key]) { $byGroup[$key] }; $folder)
            }
            $search[$id] = @($folder.name, $folder.path, $folder.owner; $names) -join "`n"
            $folder
        })
    $sortKeys = [string[]]@(foreach ($folder in $folders) { '{0:D4} {1}' -f [int]($order[[string]$folder.domain] ?? 9999), $folder.name })
    $Data.Folders = @(Select-WtShareSorted $sortKeys $folders); $Data.FolderById = $byId; $Data.FolderByPath = $byPath; $Data.GroupByName = $byName; $Data.FoldersByGroup = $byGroup; $Data.SearchText = $search
    $Data.FoldersByUser = Get-WtShareUserIndex $folders $groups
    $Data.Revision++
}

# 폴더 하나의 사람을 겹치지 않는 묶음(읽기/쓰기만, 읽기만, 둘 다)으로 나눈다. → @{ Users(집합); Entry(소속) } 목록
function Get-WtShareParts($Folder, [hashtable]$Groups) {
    $own = @()
    foreach ($link in $Folder.groups) {
        $group = $Groups[[string]$link.id]
        if (-not $group.members.Length) { continue }
        $right = $link.right
        $rest = [Collections.Generic.HashSet[string]]::new([string[]]$group.members, [StringComparer]::Ordinal)
        $own += @(foreach ($part in $own) {
                if (-not $rest.Overlaps($part.Users)) { continue }
                $both = [Collections.Generic.HashSet[string]]::new($part.Users, [StringComparer]::Ordinal)
                $both.IntersectWith($rest); $part.Users.ExceptWith($both); $rest.ExceptWith($both)
                $was = $part.Entry
                $differs = $was.Both -or $was.Right -cne $right
                @{ Users = $both; Entry = [pscustomobject]@{ Id = $Folder.id; Right = $(if ($differs) { 'w' } else { $right }); Both = $differs; Groups = [string[]]@($was.Groups; $group.name) } }
            })
        $own += @{ Users = $rest; Entry = [pscustomobject]@{ Id = $Folder.id; Right = $right; Both = $false; Groups = [string[]]@($group.name) } }
    }
    $own
}

# 사람 → 들어 있는 공유폴더. 폴더마다 나눈 묶음을 한꺼번에 사람 기준으로 뒤집는다. 소속마다 스크립트를 부르지 않게 뒤집기는 .NET 안에서 끝낸다
function Get-WtShareUserIndex([object[]]$Folders, [hashtable]$Groups) {
    $pair = [Collections.Generic.KeyValuePair[Collections.Generic.IEnumerable[string], object]]
    $parts = @(foreach ($folder in $Folders) { foreach ($part in (Get-WtShareParts $folder $Groups)) { $pair::new($part.Users, $part.Entry) } })
    if (-not $script:userIndex) {
        $e = [Linq.Expressions.Expression]
        $row = [Collections.Generic.KeyValuePair[string, object]]
        $from = $e::Parameter($pair, 'from'); $user = $e::Parameter([string], 'user'); $line = $e::Parameter($row, 'line')
        $new = $e.GetMethod('New', [type[]]@([Reflection.ConstructorInfo], [Linq.Expressions.Expression[]])).Invoke($null, @($row.GetConstructor([type[]]@([string], [object])), [Linq.Expressions.Expression[]]@($user, $e::Property($from, 'Value'))))
        $script:userIndex = @{
            Users = $e::Lambda([Func`2].MakeGenericType($pair, [Collections.Generic.IEnumerable[string]]), $e::Property($from, 'Key'), [Linq.Expressions.ParameterExpression[]]@($from)).Compile()
            Line = $e::Lambda([Func`3].MakeGenericType($pair, [string], $row), $new, [Linq.Expressions.ParameterExpression[]]@($from, $user)).Compile()
            Key = $e::Lambda([Func`2].MakeGenericType($row, [string]), $e::Property($line, 'Key'), [Linq.Expressions.ParameterExpression[]]@($line)).Compile()
            Value = $e::Lambda([Func`2].MakeGenericType($row, [object]), $e::Property($line, 'Value'), [Linq.Expressions.ParameterExpression[]]@($line)).Compile()
        }
    }
    $make = $script:userIndex
    $lines = [Linq.Enumerable]::SelectMany(($parts -as $pair.MakeArrayType()), $make.Users, $make.Line)
    , [Linq.Enumerable]::ToLookup($lines, $make.Key, $make.Value, [StringComparer]::Ordinal)
}

# $Keys의 순서로 늘어놓은 $Rows. Array.Sort에 $Rows를 함께 넘기면 PowerShell이 형식을 맞추느라 복사본을 넘겨 원래 배열이 그대로 남으므로, 자리 번호를 정렬해 골라낸다
function Select-WtShareSorted([string[]]$Keys, [object[]]$Rows) {
    if (-not $Rows.Length) { return }
    $order = [int[]]@(0..($Rows.Length - 1))
    [array]::Sort($Keys, $order, [StringComparer]::CurrentCultureIgnoreCase)
    $Rows[$order]
}

# ---- 보기

# 그룹 줄: 읽기/쓰기부터. @{ Id; Right; Name; Count; Synced }
function Get-WtShareGroups($Data, [string]$Id) {
    foreach ($right in $script:rights.Keys) {
        foreach ($link in $Data.FolderById[$Id].groups) {
            $group = $Data.Groups[[string]$link.id]
            if ($group -and $link.right -ceq $right) { [pscustomobject]@{ Id = $link.id; Right = $right; Name = $group.name; Count = $group.members.Length; Synced = $group.synced } }
        }
    }
}

# 구성원: 한 사람은 한 줄, 이름 순서. 두 권한에 모두 들어 있으면 Right는 w, Both는 $true. -GroupId를 주면 그 그룹 사람만 주되 권한과 Both는 폴더 전체로 본다
function Get-WtShareMembers($Data, [string]$Id, [string]$GroupId) {
    $folder = $Data.FolderById[$Id]; $users = $Data.Users
    $only = if ($GroupId) { , [string[]]@(foreach ($link in $folder.groups) { if ($link.id -ceq $GroupId) { $Data.Groups[$GroupId].members } }) }
    # 사람마다 함수나 메서드를 부르지 않는다(수천 명이어도 수십 ms)
    $rows = @(foreach ($part in (Get-WtShareParts $folder $Data.Groups)) {
            if ($GroupId) { $part.Users.IntersectWith($only) }
            $right = $part.Entry.Right; $both = $part.Entry.Both; $names = $part.Entry.Groups
            $keys = [string[]]@($part.Users); $accounts = @($keys -replace '\A[^/]*/'); $i = 0
            foreach ($key in $keys) {
                $user = $users[$key]; $account = $accounts[$i++]
                [pscustomobject]@{ Key = $key; Account = $account; Name = ($user.name ? $user.name : $account); Dept = [string]$user.dept; Mail = [string]$user.mail
                    Enabled = -not $user.off; Right = $right; Both = $both; Groups = $names }
            }
        })
    if ($rows.Count) { Select-WtShareSorted ([string[]]@($rows.Name)) $rows }
}

# 한 사람이 들어 있는 공유폴더: 이름 순서. @{ Id; Name; Right; Both; Groups }
function Get-WtShareUserFolders($Data, [string]$Key) {
    $rows = foreach ($entry in $Data.FoldersByUser[$Key]) {
        [pscustomobject]@{ Id = $entry.Id; Name = $Data.FolderById[$entry.Id].name; Right = $entry.Right; Both = $entry.Both; Groups = $entry.Groups }
    }
    $rows | Sort-Object Name, Id -Culture 'ko-KR'
}

# ---- 변경 이력

# 이력이 든 저장소의 이름
function Get-WtShareLogName($Folder) { 'shares-history/' + $(if ($Folder.domain) { $Folder.domain } else { 'none' }) }

# 도메인 하나의 이력을 연다. → @{ Stamp; Store; Slots(공유폴더 id → Items에서의 자리) }. 파일이 그대로면 앞서 연 것을 준다
# 파일의 줄은 JSON 조각 그대로 두고 쓸 공유폴더만 객체로 바꾼다
function Open-WtShareLog($Data, [string]$Name) {
    $stamp = Get-WtStoreStamp $Name
    $log = $Data.Logs[$Name]
    if ($log -and $log.Stamp -ceq $stamp) { try { Assert-WtStoreCurrent $log.Store; return $log } catch { } }   # 그사이 다른 곳에서 다시 읽었으면 새로 연다
    $store = Open-WtStore $Name -Compact
    $slots = [hashtable]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $store.Items.Count; $i++) {
        $item = $store.Items[$i]
        $id = if ($item -isnot [Text.Json.JsonElement]) { Get-WtField $item 'id' } else { try { $item.GetProperty('id').GetString() } catch { } }   # 깨진 줄은 건너뛴다
        if ($id) { $slots[$id] = $i }
    }
    $Data.Logs[$Name] = @{ Stamp = $stamp; Store = $store; Slots = $slots }
    $Data.Logs[$Name]
}

# 공유폴더 id → 이력, 오래된 것부터. 여러 폴더의 JSON 조각은 이어서 한 번에 바꾼다(하나씩 바꾸면 300개에 0.2초가 든다)
function Get-WtShareLogEntries($Log, [string[]]$Ids) {
    $found = [hashtable]::new([StringComparer]::Ordinal)
    $raw = @(foreach ($id in $Ids) {
            $slot = $Log.Slots[$id]
            if ($null -eq $slot) { continue }
            $item = $Log.Store.Items[$slot]
            if ($item -is [Text.Json.JsonElement]) { $item.GetRawText() } else { $found[$id] = [object[]]@($item.entries) }
        })
    if ($raw.Count) { foreach ($item in (ConvertFrom-Json -InputObject ('[' + ($raw -join ',') + ']') -Depth 20 -DateKind String)) { $found[$item.id] = [object[]]@($item.entries) } }
    $found
}

# 새것부터. 맨 끝은 늘 「대장에 등록」이다. 이력 파일을 읽지 못하면 오류를 올린다
function Get-WtShareHistory($Data, [string]$Id) {
    $folder = $Data.FolderById[$Id]
    if (-not $folder) { return }
    $log = Open-WtShareLog $Data (Get-WtShareLogName $folder)
    if ($log.Store.State -eq 'error') { throw $log.Store.Error }
    $entries = (Get-WtShareLogEntries $log $Id)[$Id]
    for ($i = $entries.Count - 1; $i -ge 0; $i--) { if (Test-WtRecordObject $entries[$i]) { $entries[$i] } }
    if ($folder.added) { [pscustomobject]@{ at = $folder.added.at; kind = $folder.added.kind; title = '대장에 등록'; rows = @() } }
}

# 앞뒤 자료에서 공유폴더 하나의 바뀐 것만 글로 적는다. 자료 = @{ Item; Groups; Users }. $From은 나눈 그룹의 새 id → 앞 id
# → @{ Rows; Changes(바뀐 것 모두); Added; Removed(구성원 수) }. 구성원은 합쳐 200명까지만 Rows에 적고, 넘으면 맨 끝에 「외 N명」 한 줄을 둔다
function Get-WtShareDiff($Data, $Old, $New, [hashtable]$From = @{}) {
    $rows = [Collections.Generic.List[object]]::new()
    $line = {
        param([string]$sec, [string]$label, [string]$before, [string]$after)
        if ($before -ceq $after) { return }
        $row = [ordered]@{ sec = $sec; op = $(if (-not $before) { '+' } elseif (-not $after) { '-' } else { '~' }); label = $label }
        if ($before) { $row.before = $before }
        if ($after) { $row.after = $after }
        $rows.Add([pscustomobject]$row)
    }
    $facts = {
        param($item)
        $domain = $Data.DomainById[[string]$item.domain]
        @($item.name, $item.path, $(if ($domain) { $domain.name } else { $item.domain }), $item.storage, (Format-WtShareSize $item.quota), (Format-WtShareSize $item.used),
            $item.owner, ([string]$item.memo -replace '\r?\n', ' / '))
    }
    if (-not [object]::ReferenceEquals($Old.Item, $New.Item)) {
        $before = & $facts $Old.Item; $after = & $facts $New.Item
        $labels = '이름', '공유 경로', '도메인', '스토리지', '할당량', '사용량', '관리자', '비고'
        for ($i = 0; $i -lt $labels.Count; $i++) { & $line '정보' $labels[$i] $before[$i] $after[$i] }
    }
    $kept = @{}; $added = 0; $removed = 0; $room = $script:historyPeople
    foreach ($link in $New.Item.groups) {
        $group = $New.Groups[$link.id]; $was = $null
        $id = $From[$link.id] ?? $link.id
        foreach ($other in $Old.Item.groups) { if ($other.id -ceq $id) { $was = $other; $kept[$id] = $true; break } }
        $right = $script:rights[$link.right]
        if (-not $was) { & $line '권한 그룹' $right '' $group.name; continue }
        $wasGroup = $Old.Groups[$was.id]
        if ($wasGroup.name -cne $group.name) { & $line '권한 그룹' $right $wasGroup.name $group.name }
        if ($was.right -cne $link.right) { & $line '권한 그룹' $group.name $script:rights[$was.right] $right }
        if ([object]::ReferenceEquals($wasGroup.members, $group.members)) { continue }
        $sec = "$right  $($group.name)"
        $come = [Collections.Generic.HashSet[string]]::new([string[]]$group.members, [StringComparer]::Ordinal); $come.ExceptWith([string[]]$wasGroup.members)
        $gone = [Collections.Generic.HashSet[string]]::new([string[]]$wasGroup.members, [StringComparer]::Ordinal); $gone.ExceptWith([string[]]$group.members)
        $added += $come.Count; $removed += $gone.Count
        $moves = @(
            foreach ($key in $come) { if ($room -le 0) { break }; $room--; $user = $New.Users[$key]; $account = $key -replace '\A[^/]*/'
                @{ sec = $sec; op = '+'; label = ($user.name ? $user.name : $account); after = ($user.dept ? $user.dept + " ($account)" : $account); who = $true } }
            foreach ($key in $gone) { if ($room -le 0) { break }; $room--; $user = $Old.Users[$key]; $account = $key -replace '\A[^/]*/'
                @{ sec = $sec; op = '-'; label = ($user.name ? $user.name : $account); before = ($user.dept ? $user.dept + " ($account)" : $account); who = $true } }
        )
        $rows.AddRange([object[]]$moves)
    }
    foreach ($link in $Old.Item.groups) { if (-not $kept[$link.id] -and $Old.Groups[$link.id]) { & $line '권한 그룹' $script:rights[$link.right] $Old.Groups[$link.id].name '' } }
    $rest = [Math]::Max(0, $added + $removed - $script:historyPeople); $changes = $rows.Count + $rest
    if ($rest) { $rows.Add(@{ sec = '구성원'; op = ''; label = "외 ${rest}명"; who = $true }) }
    @{ Rows = $rows.ToArray(); Changes = $changes; Added = $added; Removed = $removed }
}

# 이력 한 건의 제목: 첫 변경과 나머지 개수. 구성원만 바뀌었으면 수만 적는다
function Get-WtShareHeadline($Diff) {
    $first = $null
    foreach ($row in $Diff.Rows) { if (-not $row.who) { $first = $row; break } }
    if (-not $first) { return '구성원 ' + (@(if ($Diff.Added) { "추가 $($Diff.Added)" }; if ($Diff.Removed) { "제거 $($Diff.Removed)" }) -join ', ') }
    $before = [string]$first.before -replace ' \S+@\S+\z', ''; $after = [string]$first.after -replace ' \S+@\S+\z', ''
    $text = switch ($first.op) { '~' { "$before → $after" } '+' { "$after 추가" } '-' { "$before 제거" } }
    "$($first.label) $text$(if ($Diff.Changes -gt 1) { " 외 $($Diff.Changes - 1)건" })"
}

# ---- 저장과 실행 취소

function Stop-WtShareInput([string]$Field, [string]$Message) {
    $problem = [InvalidOperationException]::new($Message)
    $problem.Data['Field'] = $Field
    throw $problem
}

function Invoke-WtShareChange([scriptblock]$Operation) {
    $result = @{ Success = $true; Reason = ''; Field = ''; Value = $null; Changes = 0; Undo = $null }
    try { $given = & $Operation; foreach ($key in $given.Keys) { $result[$key] = $given[$key] } }
    catch { $result.Success = $false; $result.Reason = $_.Exception.Message; $result.Field = [string]$_.Exception.Data['Field'] }
    $result
}

# 바꾸기 앞에 늘 부른다: 밖에서 바뀐 파일은 먼저 다시 읽고, 읽지 못한 대장에는 쓰지 않는다
function Assert-WtShareReady($Data) {
    [void](Open-WtShareData)
    if (-not [object]::ReferenceEquals($Data, $script:shares)) { throw '공유폴더 대장을 다시 여세요.' }
    if ($Data.LookupError) { throw "도메인 목록을 읽지 못해 저장하지 않았습니다. $($Data.LookupError)" }
    if ($Data.Error) { throw "공유폴더 대장을 읽지 못해 저장하지 않았습니다. $($Data.Error)" }
}

<#
바뀐 대장을 저장한다. 이력을 쓸 수 있는지까지 먼저 확인하고, 그 뒤에 대장과 이력을 함께 저장 통로에 넣는다.
  $Next    @{ Items; Groups; Users }. 어느 공유폴더에도 없는 그룹과 어느 그룹에도 없는 사람은 여기서 뺀다
  $Changed 이력을 볼 공유폴더 id 목록. 새로 만든 것과 지운 것은 넣지 않는다
돌려주는 것: @{ Changes(바뀐 줄 수); Undo }
#>
function Save-WtShareState($Data, $Next, [string]$Kind, [string[]]$Changed, [string]$At, [hashtable]$From = @{}) {
    Assert-WtStoreCurrent $Data.Store
    $old = @{ Items = $Data.Items; Groups = $Data.Groups; Users = $Data.Users }
    Remove-WtShareLeftovers $Next
    $fresh = [hashtable]::new([StringComparer]::Ordinal)
    if ($Changed.Count) { foreach ($item in $Next.Items) { $id = $item.id; if ($id -is [string] -and $null -eq $fresh[$id]) { $fresh[$id] = $item } } }
    $count = 0; $logs = [ordered]@{}; $fields = @{ '이름' = 'name'; '공유 경로' = 'path'; '할당량' = 'quota' }
    $open = {
        param([string]$name)
        if (-not $logs.Contains($name)) {
            $log = Open-WtShareLog $Data $name
            if ($log.Store.State -eq 'error') { throw "변경 이력을 읽지 못해 저장하지 않았습니다. $($log.Store.Error)" }
            $logs[$name] = @{ Store = $log.Store; Slots = $log.Slots.Clone(); Lines = [Collections.Generic.List[object]]::new([object[]]$log.Store.Items); Entries = (Get-WtShareLogEntries $log $Changed) }
        }
        $logs[$name]
    }
    foreach ($id in $Changed) {
        $was = $Data.FolderById[$id]; $now = $fresh[$id]
        $diff = Get-WtShareDiff $Data @{ Item = $was; Groups = $old.Groups; Users = $old.Users } @{ Item = $now; Groups = $Next.Groups; Users = $Next.Users } $From
        if (-not $diff.Changes) { continue }
        $count += $diff.Changes
        $title = $Kind; $prev = [ordered]@{}
        foreach ($name in 'name', 'path', 'quota') { if ($null -ne $was.prev.$name) { $prev[$name] = $was.prev.$name } }
        foreach ($row in $diff.Rows) {
            if ($row.sec -cne '정보') { break }
            if ($title -ceq $Kind -and $row.op -ceq '~' -and $row.label -cin '이름', '공유 경로') { $title = $row.label -ceq '이름' ? '이름 변경' : '경로 변경' }
            # 이름, 경로, 할당량이 달라졌으면 $now는 이번에 새로 만든 객체라서 고쳐도 앞 모습은 그대로다
            if ($fields[$row.label] -and $row.before) { $prev[$fields[$row.label]] = $was.($fields[$row.label]); Set-WtField $now 'prev' ([pscustomobject]$prev) }
        }
        $entry = [pscustomobject][ordered]@{ at = $At; kind = $title; title = (Get-WtShareHeadline $diff); rows = $diff.Rows }
        # 도메인을 바꿨으면 앞 도메인의 이력을 이어서 새 도메인에 적는다. 볼 때는 지금 도메인의 것만 읽는다
        $past = (& $open (Get-WtShareLogName $was)).Entries[$id]
        $entries = [object[]]@(if ($past) { $past }; $entry)
        if ($entries.Length -gt $script:historyMax) { $entries = $entries[(-$script:historyMax)..-1] }
        $line = @{ id = $id; entries = $entries }
        $log = & $open (Get-WtShareLogName $now); $log.Changed = $true
        $slot = $log.Slots[$id]
        if ($null -ne $slot) { $log.Lines[$slot] = $line } else { $log.Slots[$id] = $log.Lines.Count; $log.Lines.Add($line) }
    }
    Set-WtShareState $Data $Next
    $undo = $old
    $undo.Revision = $Data.Revision
    $undo.Logs = @(foreach ($name in $logs.Keys) {
            $log = $logs[$name]
            if (-not $log.Changed) { continue }
            $store = Save-WtStore $log.Store $log.Lines.ToArray() -Background
            $Data.Logs[$name] = @{ Stamp = (Get-WtStoreStamp $name); Store = $store; Slots = $log.Slots }
            @{ Name = $name; Items = $log.Store.Items; Stamp = $Data.Logs[$name].Stamp }
        })
    @{ Changes = $count; Undo = $undo }
}

function Set-WtShareState($Data, $Next) {
    $Data.Store = Save-WtStore $Data.Store $Next.Items @{ users = $Next.Users; groups = $Next.Groups } -Background
    $Data.Items = $Data.Store.Items; $Data.Groups = $Next.Groups; $Data.Users = $Next.Users
    $Data.Stamp = Get-WtStoreStamp 'shares/folders'
    Rebuild-WtShareIndex $Data
}

# 쓰는 곳이 없어진 그룹과 사람을 뺀다. 사전은 앞 자료와 나눠 쓰므로 뺄 것이 있을 때만 새로 만든다
function Remove-WtShareLeftovers($Next) {
    $linked = [hashtable]::new([StringComparer]::Ordinal)
    foreach ($item in $Next.Items) { foreach ($link in $item.groups) { if ($link.id) { $linked[$link.id] = $true } } }
    $extra = @(foreach ($id in $Next.Groups.Keys) { if (-not $linked[$id]) { $id } })
    if ($extra.Count) { $Next.Groups = $Next.Groups.Clone(); foreach ($id in $extra) { $Next.Groups.Remove($id) } }
    $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($group in $Next.Groups.Values) { $used.UnionWith([string[]]$group.members) }
    $extra = [Linq.Enumerable]::ToArray([Linq.Enumerable]::Except([string[]]@($Next.Users.Keys), $used))
    if ($extra.Length) { $Next.Users = $Next.Users.Clone(); foreach ($key in $extra) { $Next.Users.Remove($key) } }
}

<#
바로 앞의 변경을 되돌린다. 등록, 구성원, 사람 정보와 이력이 함께 돌아간다. 앞 모습은 넘겨받은 Undo가 들고 있을 뿐 파일에 쓰지 않는다.
그 뒤에 대장이 바뀌었으면 나중 변경을 지우게 되므로 되돌리지 않는다.
#>
function Undo-WtShareChange($Data, $Undo) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        if (-not $Undo -or $Undo.Revision -ne $Data.Revision) { throw '그 뒤에 바뀐 것이 있어 되돌리지 않았습니다.' }
        $logs = @(foreach ($log in $Undo.Logs) {
                $now = Open-WtShareLog $Data $log.Name
                if ($now.Store.State -ne 'ok' -or $now.Stamp -cne $log.Stamp) { throw '변경 이력이 그 뒤에 바뀌어 되돌리지 않았습니다.' }
                @{ Store = $now.Store; Items = $log.Items }
            })
        Set-WtShareState $Data @{ Items = $Undo.Items; Groups = $Undo.Groups; Users = $Undo.Users }
        foreach ($log in $logs) { [void](Save-WtStore $log.Store $log.Items -Background) }
        @{}
    }
}

# ---- 도메인

function Get-WtShareDomain($Data, [string]$Fqdn) { foreach ($domain in $Data.Domains) { if ($domain.fqdn -ieq $Fqdn) { return $domain } } }

# 다음 도메인 id. 모든 계정 키의 앞에 붙으므로 짧게 짓는다(d1, d2). 목록 파일을 잃었어도 대장에 남은 번호와 겹치지 않는다
function Get-WtShareNextDomainId($Data) {
    $max = 0
    foreach ($id in @($Data.Domains.id) + @($Data.Items | ForEach-Object { Get-WtField $_ 'domain' }) + @($Data.Groups.Values | ForEach-Object domain)) {
        if ($id -cmatch '\Ad([0-9]{1,6})\z') { $max = [Math]::Max($max, [int]$Matches[1]) }
    }
    "d$($max + 1)"
}

function Add-WtShareDomain($Data, [string]$Name, [string]$Fqdn, [string]$Run = 'AD 서버') {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $Name = Read-WtShareText 'name' '도메인 이름' $Name 100
        $Fqdn = Read-WtShareText 'fqdn' '도메인 주소' $Fqdn 255
        $Run = Read-WtShareText 'run' '서버 이름' $Run 100
        if (-not $Name) { Stop-WtShareInput 'name' '도메인 이름을 입력하세요.' }
        if ($Fqdn -notmatch '\A[a-z0-9_-]+(\.[a-z0-9_-]+)*\z') { Stop-WtShareInput 'fqdn' '도메인 주소는 corp.example처럼 입력하세요.' }
        if (Get-WtShareDomain $Data $Fqdn) { Stop-WtShareInput 'fqdn' '이미 있는 도메인입니다.' }
        if ($Data.Domains | Where-Object { $_.name -ieq $Name }) { Stop-WtShareInput 'name' '같은 이름의 도메인이 있습니다.' }
        $domain = [pscustomobject][ordered]@{ id = (Get-WtShareNextDomainId $Data); name = $Name; fqdn = $Fqdn; run = $Run }
        $Data.LookupStore = Save-WtStore $Data.LookupStore @($Data.LookupStore.Items + $domain) -Background
        $Data.LookupStamp = Get-WtStoreStamp 'shares/lookups'
        $Data.Domains = @($Data.Domains + $domain)
        $Data.DomainById[$domain.id] = $domain
        @{ Value = $domain }
    }
}

# ---- 공유폴더 편집

function Read-WtShareText([string]$Field, [string]$Label, [string]$Text, [int]$Max, [switch]$Lines) {
    $Text = $Text.Trim()
    if ($Text.Length -gt $Max) { Stop-WtShareInput $Field "$Label 칸에는 ${Max}자까지 쓸 수 있습니다." }
    if ($Text -match ($Lines ? '[\x00-\x08\x0b\x0c\x0e-\x1f]' : '[\x00-\x1f]')) { Stop-WtShareInput $Field "$Label 칸에 쓸 수 없는 글자가 있습니다." }
    $Text
}

# 경로를 다듬어 돌려준다. $Id는 지금 고치는 공유폴더, $Taken은 이번에 함께 넣는 다른 경로들
function Read-WtSharePath($Data, [string]$Path, [string]$Id, $Taken) {
    $Path = (Read-WtShareText 'path' '공유 경로' $Path 400).Trim('"').TrimEnd('\')
    if (-not $Path) { return '' }
    if ($Path -notmatch '\A\\\\[^\\/:*?"<>|]+(?:\\[^\\/:*?"<>|]+)+\z') { Stop-WtShareInput 'path' '경로는 \\NAS-01\Sales_Share처럼 입력하세요.' }
    $other = $Data.FolderByPath[$Path]
    if ($other -and $other.id -cne $Id) { Stop-WtShareInput 'path' '같은 경로의 공유폴더가 있습니다.' }
    if ($Taken -and -not $Taken.Add($Path)) { Stop-WtShareInput 'path' '같은 경로를 두 번 적었습니다.' }
    $Path
}

function Read-WtShareSize([string]$Field, $Value) {
    if ([string]::IsNullOrWhiteSpace([string]$Value)) { return $null }
    $size = ConvertFrom-WtShareSize ([Convert]::ToString($Value, $script:inv))
    if ($null -eq $size) { Stop-WtShareInput $Field '용량은 500 GB나 1.5 TB처럼 입력하세요.' }
    # 0 GB는 할당량이 없는 것과 같다. 사용량 0은 빈 폴더라서 그대로 둔다
    if ($Field -ceq 'quota' -and $size -eq 0) { return $null }
    $size
}

# 최초 생성일. 대장에 등록한 날(이력의 맨 처음)보다 늦으면 순서가 맞지 않는다
function Read-WtShareCreated([string]$Text, $Folder, [string]$At) {
    if (-not $Text.Trim()) { return '' }
    $day = ConvertFrom-WtShareDate $Text
    if (-not $day) { Stop-WtShareInput 'created' '날짜는 2019-03-14나 2019-03, 2019처럼 입력하세요.' }
    $first = ([string]($Folder.added.at ?? $At)).Substring(0, 10)
    if ([string]::CompareOrdinal($day, $first.Substring(0, $day.Length)) -gt 0) {
        Stop-WtShareInput 'created' "$($Folder ? '가장 오래된 변경 이력' : '오늘')($first)보다 늦을 수 없습니다."
    }
    $day
}

function New-WtShareGroup([string]$Domain, [string]$Name, [string]$Synced, [string[]]$Members) {
    [pscustomobject][ordered]@{ domain = $Domain; name = $Name; synced = $Synced; members = $Members ?? [string[]]@() }
}

function New-WtShareItem([string]$Domain, [string]$At, [string]$Kind) {
    [pscustomobject][ordered]@{ id = (New-WtId); name = ''; path = ''; domain = $Domain; storage = ''; quota = $null; used = $null; checked = ''; created = ''
        owner = ''; memo = ''; groups = @(); added = [pscustomobject][ordered]@{ at = $At; kind = $Kind } }
}

<#
편집한 그룹 줄 @{ id; name; right }을 대장의 그룹에 잇는다. $Groups(새 사전)에 바로 넣고, 이은 목록을 돌려준다.
  - 이름만 고친 그룹은 같은 그룹이다. 구성원과 이력이 이어진다
  - 다른 공유폴더도 쓰는 그룹의 이름을 여기서만 고치면, 구성원을 복사한 새 그룹으로 나눈다($From에 새 id → 앞 id)
  - 이미 대장에 있는 이름을 적으면 그 그룹에 잇는다. 그 이름의 그룹도 이번에 다른 이름으로 바뀌면 잇지 않고 둘 다 이름만 바꾼다
#>
function Join-WtShareGroups($Data, [hashtable]$Groups, [string]$Id, [string]$Domain, [object[]]$Lines, [hashtable]$From) {
    $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $byName = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($key in $Groups.Keys) { if ($Groups[$key].domain -ceq $Domain) { $byName[$Groups[$key].name] = $key } }
    $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $rows = @(foreach ($line in $Lines) {
            $name = Read-WtShareText 'groups' '그룹 이름' $line.name 256
            if (-not $name) { continue }
            if ($line.right -cnotin $script:rights.Keys) { Stop-WtShareInput 'groups' '권한은 읽기/쓰기나 읽기여야 합니다.' }
            if (-not $names.Add($name)) { Stop-WtShareInput 'groups' "$name 그룹을 두 번 넣었습니다." }
            $own = [string]$line.id
            if (-not $own -or -not $Groups[$own] -or $Groups[$own].domain -cne $Domain -or -not $used.Add($own)) { $own = '' }
            @{ Name = $name; Right = $line.right; Own = $own; Shared = $own -and @($Data.FoldersByGroup[$own] | Where-Object { $_.id -cne $Id }).Count }
        })
    # 이 공유폴더만 쓰는 그룹은 새 이름이 비는 차례대로 먼저 이름을 바꾼다. 잇는 일은 그 뒤에 해야 곧 바뀔 이름의 그룹을 가로채지 않는다
    do {
        $renamed = $false
        foreach ($row in $rows) {
            if (-not $row.Own -or $row.Shared) { continue }
            $group = $Groups[$row.Own]; $same = $byName[$row.Name]
            if ($group.name -ceq $row.Name -or ($same -and $same -cne $row.Own)) { continue }
            $copy = $group.PSObject.Copy(); $copy.name = $row.Name
            $byName.Remove($group.name); $Groups[$row.Own] = $copy; $byName[$row.Name] = $row.Own
            $renamed = $true
        }
    } while ($renamed)
    @(foreach ($row in $rows) {
            $target = $byName[$row.Name]
            if (-not $target) {
                $group = if ($row.Own) { $Groups[$row.Own] }
                $target = New-WtId
                $Groups[$target] = New-WtShareGroup $Domain $row.Name ([string]$group.synced) $group.members
                $byName[$row.Name] = $target
                if ($group) { $From[$target] = $row.Own }
            }
            [pscustomobject][ordered]@{ id = $target; right = $row.Right }
        })
}

<#
공유폴더 하나를 새로 만들거나($Id가 빈 글) 고친다. $Fields에 준 칸만 바꾼다: name, path, domain, storage, quota, used, created, owner, memo, groups(@{ id; name; right } 목록)
고치기 시작할 때의 공유폴더를 $Before로 주면, 그사이 다른 곳에서 바뀌었을 때 덮어쓰지 않고 알린다.
#>
function Save-WtShareFolder($Data, [string]$Id, [hashtable]$Fields, $Before, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = if ($Id) { $Data.FolderById[$Id] }
        if ($Id -and -not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        if ($Before -and -not [object]::ReferenceEquals($Before, $current) -and
            (ConvertTo-Json $Before -Depth 6 -Compress) -cne (ConvertTo-Json $current -Depth 6 -Compress)) { throw '다른 곳에서 같은 공유폴더를 먼저 고쳤습니다. 다시 열어 확인하세요.' }
        $today = $At.Substring(0, 10)
        $item = if ($current) { $current.PSObject.Copy() } else { New-WtShareItem '' $At '새로 만듦' }
        if (-not $current -and -not $Fields.ContainsKey('created')) { $item.created = $today }
        $limits = @{ name = @('이름', 100); storage = @('스토리지', 100); owner = @('관리자', 200) }
        foreach ($key in $Fields.Keys) {
            $value = $Fields[$key]
            switch -CaseSensitive ($key) {
                { $limits.ContainsKey($_) } { Set-WtField $item $key (Read-WtShareText $key $limits[$key][0] $value $limits[$key][1]) }
                memo { Set-WtField $item 'memo' (Read-WtShareText 'memo' '비고' $value 4000 -Lines) }
                path { Set-WtField $item 'path' (Read-WtSharePath $Data $value $Id) }
                domain { if ($value -and -not $Data.DomainById[$value]) { Stop-WtShareInput 'domain' '도메인을 찾을 수 없습니다.' }; Set-WtField $item 'domain' ([string]$value) }
                { $_ -cin 'quota', 'used' } { Set-WtField $item $key (Read-WtShareSize $key $value) }
                created { Set-WtField $item 'created' (Read-WtShareCreated $value $current $At) }
                groups { }
                default { throw "바꿀 수 없는 칸입니다: $key" }
            }
        }
        if (-not $item.name) { Stop-WtShareInput 'name' '이름을 입력하세요.' }
        if ($item.quota -ne $current.quota -or $item.used -ne $current.used) { Set-WtField $item 'checked' $today }
        $next = @{ Items = $Data.Items; Groups = $Data.Groups; Users = $Data.Users }
        $from = @{}
        if ($Fields.ContainsKey('groups') -or $item.domain -cne [string]$current.domain) {
            $lines = if ($Fields.ContainsKey('groups')) { $Fields.groups } else { foreach ($link in $current.groups) { @{ id = $link.id; name = $Data.Groups[$link.id].name; right = $link.right } } }
            $next.Groups = $Data.Groups.Clone()
            Set-WtField $item 'groups' @(Join-WtShareGroups $Data $next.Groups $Id $item.domain $lines $from)
        }
        # 바뀐 것이 없으면 파일도 이력도 쓰지 않는다. 이름만 고친 그룹은 새 객체라서 여기에 걸리지 않는다
        if ($current -and (ConvertTo-Json $item -Depth 6 -Compress) -ceq (ConvertTo-Json $current -Depth 6 -Compress) -and
            -not @($item.groups | Where-Object { -not [object]::ReferenceEquals($next.Groups[$_.id], $Data.Groups[$_.id]) }).Count) { return @{ Value = $current } }
        if ($current) {
            $next.Items = [object[]]$Data.Items.Clone()
            $next.Items[[array]::IndexOf($Data.Items, $current)] = $item
        } else { $next.Items = [object[]]@($Data.Items + $item) }
        $saved = Save-WtShareState $Data $next '편집' @($(if ($current) { $Id })) $At $from
        @{ Value = $item; Changes = $saved.Changes; Undo = $saved.Undo }
    }
}

# 스토리지 화면을 보고 숫자 둘만 고친다. 같은 숫자여도 확인한 날은 오늘이 된다
function Set-WtShareUsage($Data, [string]$Id, $Used, $Quota, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $item = $current.PSObject.Copy()
        Set-WtField $item 'used' (Read-WtShareSize 'used' $Used); Set-WtField $item 'quota' (Read-WtShareSize 'quota' $Quota); Set-WtField $item 'checked' $At.Substring(0, 10)
        $items = [object[]]$Data.Items.Clone(); $items[[array]::IndexOf($Data.Items, $current)] = $item
        $saved = Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '용량 갱신' $Id $At
        @{ Value = $item; Changes = $saved.Changes; Undo = $saved.Undo }
    }
}

# 최초 생성일만 고친다. 이력이 아니라 대장에 적고, 날짜 하나라 실행 취소 없이 다시 고친다
function Set-WtShareCreated($Data, [string]$Id, [string]$Text, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $item = $current.PSObject.Copy()
        Set-WtField $item 'created' (Read-WtShareCreated $Text $current $At)
        $items = [object[]]$Data.Items.Clone(); $items[[array]::IndexOf($Data.Items, $current)] = $item
        [void](Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '' @() $At)
        @{ Value = $item }
    }
}

# 대장에서 뺀다. 변경 이력은 남긴다
function Remove-WtShareFolder($Data, [string]$Id, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        $current = $Data.FolderById[$Id]
        if (-not $current) { throw '공유폴더를 찾을 수 없습니다.' }
        $items = [object[]]@(foreach ($item in $Data.Items) { if (-not [object]::ReferenceEquals($item, $current)) { , $item } })
        $saved = Save-WtShareState $Data @{ Items = $items; Groups = $Data.Groups; Users = $Data.Users } '' @() $At
        @{ Value = $current; Undo = $saved.Undo }
    }
}

# ---- 다른 탭에 주는 값. 읽기만 한다

# 이름, 경로, 관리자, 그룹 이름에서 찾는다. 띄어 쓴 낱말이 모두 들어 있어야 한다. 글이 비면 모두
function Find-WtShare([string]$Text) {
    $data = Open-WtShareData
    $words = $Text.Split([char[]]" `t", [StringSplitOptions]::RemoveEmptyEntries)
    foreach ($folder in $data.Folders) {
        $hit = $true
        foreach ($word in $words) { if (-not $data.SearchText[$folder.id].Contains($word, [StringComparison]::OrdinalIgnoreCase)) { $hit = $false; break } }
        if ($hit) { @{ Key = $folder.id; Title = $folder.name; Sub = $folder.path; Group = [string]$data.DomainById[[string]$folder.domain].name } }
    }
}

# 이름 → 글의 새 사전. 지운 공유폴더면 $null. 같은 권한의 그룹이 둘 이상이면 어느 쪽인지 알 수 없으므로 비운다
function Get-WtShareValues([string]$Key) {
    $data = Open-WtShareData
    $folder = $data.FolderById[$Key]
    if (-not $folder) { return $null }
    $groups = @(Get-WtShareGroups $data $Key)
    $only = { param($right) $own = @($groups | Where-Object Right -CEQ $right); if ($own.Count -eq 1) { $own[0].Name } else { '' } }
    $free = if ($null -ne $folder.quota -and $null -ne $folder.used) { [Math]::Max(0, $folder.quota - $folder.used) }
    $texts = @($folder.name, $folder.path, $folder.owner, (& $only 'w'), (& $only 'r'), $data.DomainById[[string]$folder.domain].name, $folder.storage,
        (Format-WtShareSize $folder.quota), (Format-WtShareSize $folder.used), (Format-WtShareSize $free), $folder.prev.name, $folder.prev.path, (Format-WtShareSize $folder.prev.quota))
    $values = @{}
    for ($i = 0; $i -lt $texts.Count; $i++) { $values[$script:valueNames[$i]] = [string]$texts[$i] }
    $values
}

Register-WtValueSource -Parent 'workflows' -Id 'shares' -Name '공유폴더 대장' -Item '공유폴더' -Names $script:valueNames `
    -Find { param($Text) Find-WtShare $Text } -Values { param($Key) Get-WtShareValues $Key }

Export-ModuleMember -Function Get-WtShareRights, Get-WtShareRight, ConvertFrom-WtShareSize, Format-WtShareSize, Format-WtShareTime, ConvertFrom-WtShareDate, Split-WtSharePath, Get-WtSharePerson,
    Open-WtShareData, Rebuild-WtShareIndex, Get-WtShareGroups, Get-WtShareMembers, Get-WtShareUserFolders, Get-WtShareHistory,
    Invoke-WtShareChange, Assert-WtShareReady, Stop-WtShareInput, Save-WtShareState, Undo-WtShareChange, Get-WtShareDomain, Get-WtShareNextDomainId, Add-WtShareDomain,
    Read-WtSharePath, New-WtShareGroup, New-WtShareItem, Save-WtShareFolder, Set-WtShareUsage, Set-WtShareCreated, Remove-WtShareFolder, Find-WtShare, Get-WtShareValues
