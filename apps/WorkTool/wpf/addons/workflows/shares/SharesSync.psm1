# 공유폴더 대장의 AD에서 가져오기: 명령어 만들기, 결과 파일 읽기와 비교, 고른 것 반영. 화면은 없다. 설계는 docs/plans/shares-design.md
<#
AD에는 접속하지 않는다. 명령어를 만들어 줄 뿐 실행하지 않고, 사용자가 고른 결과 파일을 읽기만 한다.

  Get-WtShareAdCommand (Data, DomainId)         AD 서버에서 돌릴 명령어
  New-WtShareAdSnapshot (Data, DomainId, First) 비교에 넘길 대장의 지금 모습. 자료를 복사하지 않고 참조만 담는다
  Start-WtShareAdCompare (Path, Snapshot, ...)  파일을 화면 밖에서 읽고 비교한다. 끝나면 -OnDone을 부른다
  Compare-WtShareAdFile, Compare-WtShareAdText  같은 일을 부른 자리에서 한다. 대장을 읽기만 한다
  Apply-WtShareAdSync (Data, Plan)              비교 결과에서 고른 것만 반영한다

비교 결과(Plan)
  Error       반영할 수 없는 이유. 있으면 나머지는 비어 있다
  Domain      @{ Id; Name; Fqdn; IsNew }. IsNew면 대장에 없는 도메인이다. 이름을 물어 Add-WtShareDomain으로 넣은 뒤 그대로 반영한다
  Revision    비교한 대장의 번호. 그사이 대장이 바뀌었으면 반영하지 않는다
  Groups      바뀐 그룹 @{ Id; Name; Right; Folders; FolderNames; Joins; Before; After; Members; Lines; Wiped; Selected }
              Joins는 짝 그룹이 있는 공유폴더에 새로 붙이는 그룹, Wiped는 구성원이 모두 빠지는 그룹(처음에 꺼 둔다)
              Lines는 @{ Op(+ 또는 -); Key; Name; Account; Dept }
  Same        그대로인 그룹 id. 반영하면 가져온 시각만 바뀐다
  People      사람 정보가 바뀐 줄 @{ Op(~); Key; Name; Account; Label; Before; After }, PeopleCount는 사람 수, PeopleSelected는 반영할지
              Lines와 People은 화면이 그대로 줄로 쓴다. Kind(line), Was(앞의 값), Dept(부서 또는 뒤의 값)를 여기서 만들고 State는 화면이 묶음마다 채운다. 수천 줄을 화면에서 만들면 0.2초쯤 멈춘다
  Users       대장에 없거나 정보가 바뀐 사람
  NewFolders  대장에 없는 공유폴더 @{ Key; Groups(@{ Name; Right; Members }); Selected; Path }. 처음에 모두 꺼 둔다
  Missing     대장에 있는데 결과에 없는 그룹 이름. 대장을 그대로 둔다
  Totals      @{ Added; Removed; Changed }
화면은 Selected, PeopleSelected, Path만 바꾼다.

읽기와 비교에 쓰는 함수($script:adWork)는 정의만 화면 밖으로 옮겨져 돈다. 그래서 모듈의 변수와 다른 함수를 쓰지 않는다.
#>
$ErrorActionPreference = 'Stop'

$script:adMaxBytes = 256MB
$script:adWork = 'Compare-WtShareAdFile', 'Compare-WtShareAdText', 'Read-WtShareAdResult', 'New-WtShareAdFailure'

# ---- 명령어

function Get-WtShareAdResultPath([string]$Fqdn) { "C:\temp\ad-shares-$Fqdn.txt" }

# 이 도메인의 명령어. 대장에 _W, _R로 끝나지 않는 그룹이 있으면 조건에 이름을 덧붙인다
function Get-WtShareAdCommand($Data, [string]$DomainId) {
    $odd = [Collections.Generic.SortedSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($id in $Data.FoldersByGroup.Keys) {
        $group = $Data.Groups[$id]
        if ($group.domain -ceq $DomainId -and -not (Get-WtShareRight $group.name)) { [void]$odd.Add($group.name) }
    }
    $pick = if ($odd.Count) {
        $names = foreach ($name in $odd) { "'" + [Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent($name) + "'" }
        "{ `$_.SamAccountName -match '_[WR]`$' -or `$_.SamAccountName -in $($names -join ', ') }"
    } else { "SamAccountName -match '_[WR]`$'" }
    # 묶음 하나로 돌려 조회가 하나라도 실패하면 멈추고 파일을 만들지 않는다. 일부만 읽은 결과는 구성원이 빠진 것으로 읽힌다
    @(
        '& { $ErrorActionPreference = ''Stop''; $g = @{}; $u = @{}; $null = mkdir C:\temp -Force'
        '$d = (Get-ADDomain).DNSRoot; $f = "C:\temp\ad-shares-$d.txt"'
        'Get-ADGroup -Filter * -Properties Members | ForEach-Object { $g[$_.DistinguishedName] = $_ }'
        'Get-ADUser -Filter * -Properties Department, Mail | ForEach-Object { $u[$_.DistinguishedName] = $_ }'
        '$c = @{n=''Domain'';e={$d}}, @{n=''Group'';e={$n}}, ''SamAccountName'', ''Name'', ''Department'', ''Mail'', ''Enabled'''
        "`$r = @(foreach (`$x in `$g.Values | Where-Object $pick | Sort-Object SamAccountName) {"
        '  $n = $x.SamAccountName; '''' | Select-Object $c; $seen = @{}; $todo = [Collections.Queue]@($x.Members)'
        '  while ($todo.Count) { $m = $todo.Dequeue(); if (-not $m -or $seen[$m]) { continue }; $seen[$m] = 1'
        '    if ($u[$m]) { $u[$m] | Select-Object $c }'
        '    elseif ($g[$m]) { $g[$m].Members | ForEach-Object { $todo.Enqueue($_) } } } })'
        '$n = ''#end''; $r += [pscustomobject]@{ Name = $r.Count } | Select-Object $c'
        '$r | Export-Csv $f -NoTypeInformation -Encoding UTF8; Get-Item $f }'
    ) -join "`r`n"
}

# ---- 읽기와 비교 (화면 밖에서도 돈다)

# $First는 보던 공유폴더의 id. 그 그룹을 목록 맨 위에 둔다
function New-WtShareAdSnapshot($Data, [string]$DomainId, [string]$First) {
    @{ Revision = $Data.Revision; DomainId = $DomainId; NewDomainId = (Get-WtShareNextDomainId $Data); First = $First
        Domains = $Data.Domains; Groups = $Data.Groups; Users = $Data.Users; Folders = $Data.Folders; GroupByName = $Data.GroupByName; FoldersByGroup = $Data.FoldersByGroup }
}

function New-WtShareAdFailure([string]$Message) { @{ Error = $Message } }

<#
결과 글을 읽는다. → @{ Error; Fqdn; Tails; Heads; Fresh; Infos }
  Tails, Heads  구성원 줄마다 계정부터 끝까지의 글과, 그 앞의 도메인과 그룹
  Fresh, Infos  서로 다른 Tails와 그것을 칸으로 나눈 것
PowerShell은 .NET 메서드를 부를 때마다 인수를 보안 검사(AMSI)에 넘긴다. 한 번에 10 us 안팎이고, 큰 글을 넘기면 0.1초가 넘는다.
그래서 줄마다 메서드를 부르지 않고 배열 연산 하나로 자르며, 글 전체는 인수로 넘기지 않고 연산자로만 다룬다.
같은 사람의 줄은 뒤쪽 글이 글자까지 같으므로 서로 다른 줄만 칸으로 나눈다. 7만 줄이어도 나누는 것은 사람 수만큼이다.
#>
function Read-WtShareAdResult([string]$Text) {
    $cut = '결과가 중간에 잘렸습니다. 처음부터 끝까지 다시 가져오세요.'
    # 앞에 섞인 프롬프트나 경고 줄은 건너뛰고 머리줄부터 읽는다
    $head = if ($Text -match '(?m)^\uFEFF?"?Domain"?,"?Group"?,"?SamAccountName"?,[^\r\n]*') { $Matches[0].Trim() } else { '' }
    $names = [string[]](($head -replace '["\uFEFF]') -split ',')
    if ($names -notcontains 'Name' -or @($names | Select-Object -Unique).Count -ne $names.Count) { return New-WtShareAdFailure '명령어 결과가 아닙니다. 위 명령어를 실행해 만든 파일을 고르세요.' }
    $lines = $Text.Split([string[]]("`r`n", "`n", "`r"), [StringSplitOptions]'RemoveEmptyEntries, TrimEntries')
    $start = [array]::IndexOf($lines, $head) + 1
    $size = $lines.Length - $start - 1   # 머리줄과 끝줄 사이의 줄 수
    # 끝줄에는 줄 수가 있다. 칸 안에 줄바꿈이 있어 줄 수가 다르면 통째로 나눠 한 줄씩으로 다시 적는다
    $end = if ($size -ge 0) { ConvertFrom-Csv -InputObject $lines[-1] -Header $names }
    $count = 0
    if (-not $end -or $end.Group -cne '#end' -or -not [int]::TryParse($end.Name, [ref]$count)) { return New-WtShareAdFailure $cut }
    if ($count -ne $size) {
        $rows = @(ConvertFrom-Csv -InputObject ($lines[$start..($lines.Length - 1)] -join "`n") -Header $names)
        if ($count -ne $rows.Count - 1) { return New-WtShareAdFailure $cut }
        $start = 0
        $lines = [string[]]@(foreach ($row in $rows) { (@(foreach ($name in $names) { '"' + ($row.$name -replace '\s*[\r\n]+\s*', ' ' -replace '"', '""') + '"' }) -join ',') })
    }
    $read = @{ Error = ''; Fqdn = [string]$end.Domain; Tails = [string[]]@(); Heads = [string[]]@(); Fresh = [string[]]@(); Infos = @() }
    if (-not $count) { return $read }
    $body = [string[]]::new($count); [array]::Copy($lines, $start, $body, 0, $count)
    $cell = '(?:"[^"]*(?:""[^"]*)*"|[^",]*),'
    $read.Tails = [string[]]($body -replace "\A$cell$cell")
    $read.Heads = [string[]]($body -replace "\A($cell$cell).*\z", '$1')
    $read.Fresh = [string[]][Linq.Enumerable]::ToArray([Linq.Enumerable]::Distinct($read.Tails))
    # 끝에 표시 칸을 하나 붙여 나눈다. 그 칸이 제자리에 오면 칸 수가 맞는 줄이다
    $read.Infos = @(ConvertFrom-Csv -InputObject ([string[]]($read.Fresh -replace '\z', ',#')) -Header ([string[]]@($names[2..($names.Length - 1)]) + '#'))
    if ($read.Infos.Count -ne $read.Fresh.Length) { return New-WtShareAdFailure $cut }
    foreach ($info in $read.Infos) { if ($info.'#' -cne '#') { return New-WtShareAdFailure $cut } }
    $read
}

# 읽은 결과를 대장의 모습과 견준다. $Snapshot은 읽기만 한다
function Compare-WtShareAdText([string]$Text, $Snapshot) {
    $read = Read-WtShareAdResult $Text
    if ($read.Error) { return $read }
    $ignore = [StringComparer]::OrdinalIgnoreCase; $ordinal = [StringComparer]::Ordinal
    $domain = $null; $asked = $null
    foreach ($item in $Snapshot.Domains) {
        if ($item.fqdn -ieq $read.Fqdn) { $domain = $item }
        if ($item.id -ceq $Snapshot.DomainId) { $asked = $item }
    }
    if ($domain -and $asked -and $domain.id -cne $asked.id) {
        return New-WtShareAdFailure "$($domain.name) $($domain.fqdn)의 결과입니다. $($asked.name)에서 만든 파일을 고르세요."
    }
    $target = if ($domain) { [pscustomobject]@{ Id = $domain.id; Name = $domain.name; Fqdn = $domain.fqdn; IsNew = $false } }
    else { [pscustomobject]@{ Id = $Snapshot.NewDomainId; Name = ''; Fqdn = $read.Fqdn; IsNew = $true } }
    $domainId = $target.Id

    # 사람: 대장에 없거나 정보가 바뀐 사람만 남긴다. 계정이 빈 줄은 그룹이 있다는 것만 알린다
    $keys = ("$domainId/" + ([string]::Join("`n", [string[]]@($read.Infos.SamAccountName)).ToLowerInvariant() -replace '\n', "`n$domainId/")).Split("`n")
    $known = $Snapshot.Users; $users = [hashtable]::new($ordinal); $byTail = [hashtable]::new($ordinal); $met = [hashtable]::new($ordinal); $counted = [hashtable]::new($ordinal)
    $people = @(for ($i = 0; $i -lt $read.Infos.Count; $i++) {
            $info = $read.Infos[$i]
            if (-not $info.SamAccountName) { $byTail[$read.Fresh[$i]] = ''; continue }
            $key = $keys[$i]
            $byTail[$read.Fresh[$i]] = $key
            if ($met[$key]) { continue }   # 같은 계정이 글자만 다르게 또 나왔다
            $met[$key] = $true
            $off = $info.Enabled -in 'False', '0'
            $old = $known[$key]
            if ($null -ne $old -and [string]$old.name -ceq [string]$info.Name -and [string]$old.dept -ceq [string]$info.Department -and [string]$old.mail -ceq [string]$info.Mail -and [bool]$old.off -eq $off) { continue }
            $user = [ordered]@{ name = $info.Name; dept = [string]$info.Department; mail = [string]$info.Mail }
            if ($off) { $user.off = $true }
            $users[$key] = [pscustomobject]$user
            if ($null -eq $old) { continue }
            $counted[$key] = $true
            $label = if ($info.Name) { $info.Name } else { $info.SamAccountName }
            $facts = @(@('상태', $(if ($old.off) { '비활성' } else { '활성' }), $(if ($off) { '비활성' } else { '활성' })), @('이름', $old.name, $info.Name),
                @('부서', $old.dept, $info.Department), @('메일', $old.mail, $info.Mail))
            foreach ($fact in $facts) {
                if ([string]$fact[1] -cne [string]$fact[2]) {
                    [pscustomobject]@{ Kind = 'line'; State = $null; Op = '~'; Key = $key; Name = $label; Account = $key.Substring($domainId.Length + 1); Label = $fact[0]; Before = [string]$fact[1]; After = [string]$fact[2]
                        Was = "$($fact[1] ? $fact[1] : '없음') → "; Dept = [string]($fact[2] ? $fact[2] : '없음') }
                }
            }
        })

    # 그룹: 이어진 줄을 한 묶음으로 모은다
    $heads = $read.Heads; $tails = $read.Tails; $total = $tails.Length; $i = 0
    $blocks = @(while ($i -lt $total) {
            $head = $heads[$i]
            $members = @(for (; $i -lt $total -and $heads[$i] -ceq $head; $i++) { $key = $byTail[$tails[$i]]; if ($key) { $key } })
            @{ Head = $head; Members = [string[]]$members }
        })
    $titles = @(if ($blocks.Count) { ConvertFrom-Csv -InputObject ([string[]](@($blocks.Head) -replace '\z', '#')) -Header Domain, Group, Mark })
    $groups = [Collections.Specialized.OrderedDictionary]::new($ignore)
    for ($i = 0; $i -lt $blocks.Count; $i++) {
        $name = $titles[$i].Group
        if ($titles.Count -ne $blocks.Count -or -not $name -or $titles[$i].Mark -cne '#') { return New-WtShareAdFailure '결과가 중간에 잘렸습니다. 처음부터 끝까지 다시 가져오세요.' }
        if ($titles[$i].Domain -ine $read.Fqdn) { return New-WtShareAdFailure '여러 도메인의 결과가 섞여 있습니다. 도메인마다 따로 가져오세요.' }
        # 같은 그룹이 떨어져서 두 번 나와도 합친다
        $groups[$name] = [string[]]@(if ($null -ne $groups[$name]) { $groups[$name] }; $blocks[$i].Members)
    }
    if ($WtCancel.Value) { return New-WtShareAdFailure '취소했습니다.' }

    # 대장의 이 도메인: 공유폴더의 순서와, 그룹 이름에서 _W, _R을 뗀 이름으로 찾는 공유폴더
    # $held는 권한마다 그룹이 이미 있는 공유폴더. 거기에는 같은 권한의 그룹을 저절로 붙이지 않는다
    $order = [hashtable]::new($ordinal); $pairs = [hashtable]::new($ignore); $held = [hashtable]::new($ordinal); $n = 0
    foreach ($folder in $Snapshot.Folders) {
        if ($folder.domain -cne $domainId) { continue }
        $n++
        $order[$folder.id] = if ($folder.id -ceq $Snapshot.First) { 0 } else { $n }
        foreach ($link in $folder.groups) {
            $held["$($folder.id)/$($link.right)"] = $true
            if ($Snapshot.Groups[[string]$link.id].name -match '\A(.+)_[WR]\z' -and $null -eq $pairs[$Matches[1]]) { $pairs[$Matches[1]] = $folder }
        }
    }

    $same = [Collections.Generic.List[string]]::new(); $fresh = [hashtable]::new($ignore); $added = 0; $removed = 0
    $changed = @(foreach ($name in $groups.Keys) {
            $found = $Snapshot.GroupByName["$domainId/$name"]
            $folders = @(if ($found) { $Snapshot.FoldersByGroup[$found.Id] })
            $joins = $false; $group = $null; $right = ''
            if ($folders.Count) { $group = $found.Group; foreach ($link in $folders[0].groups) { if ($link.id -ceq $found.Id) { $right = $link.right; break } } }
            else {
                if ($name -notmatch '\A(.+)_([WR])\z') { continue }   # 명령어를 만든 뒤 대장에서 뺀 그룹. 공유폴더의 그룹인지 알 수 없다
                $stem = $Matches[1]; $right = $Matches[2] -eq 'W' ? 'w' : 'r'
                $pair = $pairs[$stem]
                if ($pair) { $place = "$($pair.id)/$right"; if ($held[$place]) { $pair = $null } else { $held[$place] = $true } }
                if (-not $pair) {
                    $line = [pscustomobject]@{ Name = $name; Right = $right; Members = [string[]][Linq.Enumerable]::ToArray([Linq.Enumerable]::Distinct([string[]]$groups[$name])) }
                    $new = $fresh[$stem]
                    if ($null -eq $new) { $fresh[$stem] = [pscustomobject]@{ Key = $stem; Groups = @($line); Selected = $false; Path = '' } }
                    else { $new.Groups = @(if ($right -ceq 'w') { $line; $new.Groups } else { $new.Groups; $line }) }
                    continue
                }
                $folders = @($pair); $joins = $true
            }
            $next = [Collections.Generic.HashSet[string]]::new([string[]]$groups[$name], $ordinal)
            $old = [string[]]@(if ($group) { $group.members })
            if (-not $joins -and $next.SetEquals($old)) { $same.Add($found.Id); continue }
            $members = $groups[$name]
            if ($members.Length -ne $next.Count) { $members = [string[]][Linq.Enumerable]::ToArray($next) }   # 겹친 줄이 있었다
            $gone = [Collections.Generic.HashSet[string]]::new($old, $ordinal); $gone.ExceptWith($next)
            $next.ExceptWith($old)
            $added += $next.Count; $removed += $gone.Count
            $lines = @(
                foreach ($key in $next) { $user = $users[$key] ?? $known[$key]; $account = $key -replace '\A[^/]*/'; [pscustomobject]@{ Kind = 'line'; State = $null; Op = '+'; Key = $key; Name = ($user.name ? $user.name : $account); Account = $account; Was = ''; Dept = [string]$user.dept } }
                foreach ($key in $gone) { $user = $known[$key] ?? $users[$key]; $account = $key -replace '\A[^/]*/'; [pscustomobject]@{ Kind = 'line'; State = $null; Op = '-'; Key = $key; Name = ($user.name ? $user.name : $account); Account = $account; Was = ''; Dept = [string]$user.dept } }
            )
            $wiped = $old.Length -and -not $members.Length
            [pscustomobject]@{ Id = $(if ($group) { $found.Id } else { '' }); Name = $(if ($group) { $group.name } else { $name }); Right = $right
                Folders = [string[]]@($folders.id); FolderNames = [string[]]@($folders.name); Joins = $joins; Before = $old.Length; After = $members.Length
                Members = $members; Lines = $lines; Wiped = $wiped; Selected = -not $wiped }
        })
    $changed = @($changed | Sort-Object { $order[$_.Folders[0]] }, { $_.Right -cne 'w' }, Name)
    $missing = @(foreach ($id in $Snapshot.FoldersByGroup.Keys) {
            $group = $Snapshot.Groups[$id]
            if ($group.domain -ceq $domainId -and $null -eq $groups[[string]$group.name]) { $group.name }
        })
    @{ Error = ''; Domain = $target; Revision = $Snapshot.Revision; Groups = $changed; Same = $same.ToArray(); People = $people; PeopleCount = $counted.Count; PeopleSelected = $true
        Users = $users; NewFolders = @($fresh.Values | Sort-Object Key); Missing = [string[]]@($missing | Sort-Object); Totals = @{ Added = $added; Removed = $removed; Changed = $people.Count } }
}

# 다른 프로그램이 열어 둔 파일도 읽는다. UTF-8이 아니면 메모장이나 Excel이 다시 저장한 파일로 보고 CP949로 읽는다
function Compare-WtShareAdFile([string]$Path, $Snapshot, [long]$MaxBytes = 256MB) {
    $info = [IO.FileInfo]::new($Path)
    if ($info.Length -gt $MaxBytes) { return New-WtShareAdFailure '명령어 결과로 보기에는 파일이 너무 큽니다.' }
    foreach ($encoding in [Text.UTF8Encoding]::new($false, $true), [Text.Encoding]::GetEncoding(949)) {
        $stream = [IO.FileStream]::new($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)
        $reader = [IO.StreamReader]::new($stream, $encoding, $true)
        try { $text = $reader.ReadToEnd(); break }
        catch { if ($_.Exception.GetBaseException() -isnot [Text.DecoderFallbackException]) { throw } }
        finally { $reader.Dispose() }
    }
    $plan = Compare-WtShareAdText $text $Snapshot
    $plan.File = @{ Name = $info.Name; Modified = $info.LastWriteTime }
    $plan
}

<#
파일을 화면 밖에서 읽고 비교한다. 돌려준 작업은 Wait-WtWork로 짧게 기다리거나 Stop-WtWork로 버릴 수 있다.
-OnDone이 받는 $w: $w.State가 done이면 $w.Result가 비교 결과, 아니면 $w.Error가 파일을 읽지 못한 이유다.
#>
function Start-WtShareAdCompare([string]$Path, $Snapshot, [scriptblock]$OnDone, $Context, [int]$WaitMs = 0) {
    Start-WtWork -Session Default -Script { param($path, $snapshot, $limit) Compare-WtShareAdFile $path $snapshot $limit } -ArgumentList $Path, $Snapshot, $script:adMaxBytes `
        -Functions (Get-Command $script:adWork) -OnDone $OnDone -Context $Context -WaitMs $WaitMs
}

# ---- 반영

<#
고른 그룹, 사람 정보, 새 공유폴더를 한 번에 반영한다. 하나라도 틀리면 아무것도 바꾸지 않는다.
새 공유폴더의 경로가 틀렸으면 Field가 path/<Key>다. 경로를 비워 두면 이름은 그룹 이름에서 _W, _R을 뗀 것이 되고, 최초 생성일은 늘 비워 둔다.
Value = @{ Folders(새 공유폴더 수); Changes(바뀐 수) }. 바뀐 것 없이 가져온 시각만 적었으면 Undo는 $null이다.
#>
function Apply-WtShareAdSync($Data, $Plan, [string]$At = (Get-WtStamp)) {
    Invoke-WtShareChange {
        Assert-WtShareReady $Data
        if ($Plan.Error) { throw $Plan.Error }
        if ($Plan.Revision -ne $Data.Revision) { throw '대장이 그사이 바뀌었습니다. 결과 파일을 다시 불러오세요.' }
        $domain = $Data.DomainById[$Plan.Domain.Id]
        if (-not $domain -or $domain.fqdn -ine $Plan.Domain.Fqdn) { throw "$($Plan.Domain.Fqdn) 도메인을 대장에 먼저 넣으세요." }

        $picks = @(foreach ($pick in $Plan.NewFolders) { if ($pick.Selected) { $pick } })
        $taken = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $created = @(foreach ($pick in $picks) {
                try { $path = Read-WtSharePath $Data $pick.Path '' $taken }
                catch { Stop-WtShareInput "path/$($pick.Key)" $_.Exception.Message }
                $parts = Split-WtSharePath $path
                $item = New-WtShareItem $domain.id $At 'AD에서 가져옴'
                $item.path = $path; $item.storage = $parts.Storage; $item.name = $parts.Name ? $parts.Name : $pick.Key
                $item
            })

        $groups = $Data.Groups.Clone(); $users = $Data.Users.Clone(); $items = [object[]]$Data.Items.Clone()
        $changed = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        foreach ($id in $Plan.Same) { $copy = $groups[$id].PSObject.Copy(); Set-WtField $copy 'synced' $At; $groups[$id] = $copy }
        foreach ($line in $Plan.Groups) {
            if (-not $line.Selected) { continue }
            if ($line.Joins) {
                $id = New-WtId
                $groups[$id] = New-WtShareGroup $domain.id $line.Name $At $line.Members
                for ($i = 0; $i -lt $items.Length; $i++) {
                    if ((Get-WtField $items[$i] 'id') -cne $line.Folders[0]) { continue }
                    $copy = $items[$i].PSObject.Copy()
                    Set-WtField $copy 'groups' @(@($copy.groups) + [pscustomobject][ordered]@{ id = $id; right = $line.Right })
                    $items[$i] = $copy
                    break
                }
            } else { $copy = $groups[$line.Id].PSObject.Copy(); Set-WtField $copy 'synced' $At; $copy.members = $line.Members; $groups[$line.Id] = $copy }
            foreach ($id in $line.Folders) { [void]$changed.Add($id) }
        }
        # 처음 보는 사람은 늘 넣는다. 고르지 않은 그룹에만 있는 사람은 저장할 때 빠진다
        foreach ($key in $Plan.Users.Keys) { if ($Plan.PeopleSelected -or -not $users.ContainsKey($key)) { $users[$key] = $Plan.Users[$key] } }
        for ($i = 0; $i -lt $picks.Count; $i++) {
            $created[$i].groups = @(foreach ($line in $picks[$i].Groups) {
                    $id = New-WtId
                    $groups[$id] = New-WtShareGroup $domain.id $line.Name $At $line.Members
                    [pscustomobject][ordered]@{ id = $id; right = $line.Right }
                })
        }
        $saved = Save-WtShareState $Data @{ Items = [object[]]@($items + $created); Groups = $groups; Users = $users } 'AD에서 가져옴' ([string[]]@($changed)) $At
        $count = $saved.Changes + $(if ($Plan.PeopleSelected) { $Plan.People.Count } else { 0 })
        @{ Value = @{ Folders = $created.Count; Changes = $count }; Changes = $count; Undo = $(if ($count -or $created.Count) { $saved.Undo }) }
    }
}

Export-ModuleMember -Function Get-WtShareAdResultPath, Get-WtShareAdCommand, New-WtShareAdSnapshot, Compare-WtShareAdFile, Compare-WtShareAdText, Start-WtShareAdCompare, Apply-WtShareAdSync
