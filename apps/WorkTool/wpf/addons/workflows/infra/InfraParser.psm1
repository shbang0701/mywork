# OS 프로파일별 단일 읽기 전용 명령어 안내 및 출력 파서 + 기본 검사.
# ';'로 묶은 연속 명령어는 쓰지 않으며, 항목별로 1줄 명령어 하나만 안내하고 파싱한다.

$ErrorActionPreference = 'Stop'

function Get-WtInfraOsProfile($Context, $OsDraft) {
    $cid = [string](Get-WtField $OsDraft 'osCatalogId')
    if ($cid -and $Context.Catalog.OsById.ContainsKey($cid)) {
        $prof = [string](Get-WtField $Context.Catalog.OsById[$cid] 'profile')
        if ($prof) { return $prof }
    }
    'rhel'
}

function Get-WtInfraCommandSpecs([string]$Profile = 'rhel') {
    # 출력 순서·항목 ID는 모든 프로필에서 같다.
    $commands = switch ($Profile) {
        'debian'  { 'uname -r','df -PTh','ip -o -4 addr','dpkg -l' }
        'hpux'    { 'uname -a','bdf','netstat -in','swlist' }
        'esxi'    { 'vmware -vl','esxcli storage filesystem list','esxcli network ip interface ipv4 get','esxcli software vib list' }
        'onefs'   { 'uname -a','df -PTh','netstat -in','isi pkg info' }
        'windows' {
            'ver','wmic logicaldisk get DeviceID,FileSystem,Size','ipconfig',
            'Get-ItemProperty HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*,HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\* | Where-Object DisplayName | ForEach-Object { "$($_.DisplayName) | $($_.DisplayVersion)" }'
        }
        default   { 'uname -r','df -PTh','ip -o -4 addr','rpm -qa' }
    }
    [pscustomobject]@{ Item='kernel';   Title='커널 / 빌드';           Command=$commands[0] }
    [pscustomobject]@{ Item='mounts';   Title='파일시스템 / 마운트';   Command=$commands[1] }
    [pscustomobject]@{ Item='networks'; Title='네트워크';              Command=$commands[2] }
    [pscustomobject]@{ Item='sw';       Title='설치 SW';               Command=$commands[3] }
}

function ConvertTo-WtInfraGB([string]$SizeText) {
    $t = $SizeText.Trim()
    if ($t -match '^([0-9]+(?:\.[0-9]+)?)\s*([KMGTP])i?B?$') {
        $num = [double]$Matches[1]
        if ($num -le 0) { return 0 }
        $unit = $Matches[2].ToUpperInvariant()
        $gb = switch ($unit) {
            'K' { $num / (1024 * 1024) }
            'M' { $num / 1024 }
            'G' { $num }
            'T' { $num * 1024 }
            'P' { $num * 1024 * 1024 }
        }
        $rounded = [int][Math]::Round($gb)
        if ($rounded -lt 1) { return 1 }
        return $rounded
    }
    $bytes = 0L
    if ([long]::TryParse($t, [ref]$bytes)) {
        if ($bytes -le 0) { return 0 }
        $rounded = [int][Math]::Round($bytes / 1GB)
        if ($rounded -lt 1) { return 1 }
        return $rounded
    }
    0
}

function ConvertTo-WtInfraPrefixFromMask([string]$Mask) {
    $ipObj = $null
    if (-not [Net.IPAddress]::TryParse($Mask.Trim(), [ref]$ipObj)) { return '' }
    $bits = 0
    foreach ($b in $ipObj.GetAddressBytes()) {
        for ($i = 7; $i -ge 0; $i--) {
            if (($b -band (1 -shl $i)) -ne 0) { $bits++ }
        }
    }
    [string]$bits
}

function Find-WtInfraFsId($Context, [string]$FsName) {
    if (-not $FsName) { return '' }
    $norm = $FsName.Trim().ToLowerInvariant()
    foreach ($entry in @($Context.Lookups.fsTypes)) {
        if ([string]$entry.name -ieq $norm) { return [string]$entry.id }
    }
    $alias = switch -Regex ($norm) {
        '^nfs\d*$' { 'nfs' }
        '^ext[234]$' { 'ext4' }
        '^vmfs' { 'vmfs' }
        '^v?fat\d*$' { 'ntfs' }
        default { '' }
    }
    if ($alias) {
        foreach ($entry in @($Context.Lookups.fsTypes)) {
            if ([string]$entry.name -ieq $alias) { return [string]$entry.id }
        }
    }
    $FsName
}

function Find-WtInfraMountTypeId($Context, [string]$FsName, [string]$SourceDev, [string]$HostType = '') {
    $targetName = if ($FsName -match '(?i)^nfs|cifs|smb' -or $SourceDev -match '^[^\\/:]+:/') { 'NAS / NFS' }
        elseif ($SourceDev -match '(?i)mapper/mpath|dm-mpath|/dev/rdisk') { 'SAN LUN' }
        elseif ($HostType -ceq 'VM') { '가상 디스크' }
        else { '로컬 디스크' }
    foreach ($entry in @($Context.Lookups.mountTypes)) {
        if ([string]$entry.name -ceq $targetName) { return [string]$entry.id }
    }
    ''
}

function Parse-WtInfraKernel([string]$Profile, [string]$Text, $Warnings, $Errors) {
    $lines = @($Text -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $lines.Count) { $Errors.Add('입력된 내용이 없습니다.'); return '' }
    $val = $lines[0]
    if ($Profile -eq 'windows') {
        if ($val -match '\[(?:Version|버전)\s+([^\]]+)\]') { $val = $Matches[1].Trim() }
        elseif ($val -match '\.el\d+|Linux') { $Warnings.Add('선택한 OS는 Windows인데 Linux 커널 형식으로 보입니다.') }
    } elseif ($Profile -eq 'esxi') {
        if ($val -match 'ESXi\s+([0-9.]+)\s+build-([0-9]+)') { $val = "$($Matches[1])-$($Matches[2])" }
    } else {
        if ($val -match 'Microsoft Windows') { $Warnings.Add('선택한 OS는 Linux/UNIX인데 Windows 버전 형식으로 보입니다.') }
    }
    $val
}

function Parse-WtInfraMounts($Context, [string]$Profile, [string]$Text, $Warnings, $Errors, [string]$HostType = '', $Excluded = $null) {
    $rows = [Collections.Generic.List[object]]::new()
    $lines = @($Text -split "\r?\n" | ForEach-Object { $_.TrimEnd() } | Where-Object { $_.Trim() })
    if (-not $lines.Count) { $Errors.Add('입력된 내용이 없습니다.'); return @() }

    if ($Profile -eq 'windows') {
        if ($Text -match '(?m)^Filesystem\s+Type\s+Size' -or $Text -match '/dev/') {
            $Warnings.Add('선택한 OS는 Windows인데 Linux/UNIX df 출력으로 보입니다.')
        }
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if ($trim -match '^(DeviceID|DriveLetter|-+)') { continue }
            # wmic logicaldisk get DeviceID,FileSystem,Size -> C:   NTFS   536870912000
            if ($trim -match '^([A-Za-z]:)\s+([A-Za-z0-9]+)\s+([0-9]+)$') {
                $drv = $Matches[1].ToUpperInvariant()
                $fs = $Matches[2].ToUpperInvariant()
                $gb = ConvertTo-WtInfraGB $Matches[3]
                if ($gb -eq 0) { $Warnings.Add("$drv 크기가 0 GB로 계산되었습니다.") }
                $rows.Add([pscustomobject][ordered]@{
                    path = $drv; sourceTypeId = (Find-WtInfraMountTypeId $Context $fs $drv $HostType)
                    fsId = (Find-WtInfraFsId $Context $fs); sizeGB = $gb; sourceRef = $drv; note = ''
                })
                continue
            }
            # Get-Volume -> C  OS  NTFS  Fixed  Healthy  OK  400 GB  500 GB
            if ($trim -match '^([A-Za-z])\s+.*?\b(NTFS|ReFS|FAT32|exFAT)\b.*?([0-9]+(?:\.[0-9]+)?\s*[KMGT]B)\s*$') {
                $drv = "$($Matches[1].ToUpperInvariant()):"
                $fs = $Matches[2].ToUpperInvariant()
                $gb = ConvertTo-WtInfraGB $Matches[3]
                $rows.Add([pscustomobject][ordered]@{
                    path = $drv; sourceTypeId = (Find-WtInfraMountTypeId $Context $fs $drv $HostType)
                    fsId = (Find-WtInfraFsId $Context $fs); sizeGB = $gb; sourceRef = $drv; note = ''
                })
            }
        }
    } elseif ($Profile -eq 'hpux') {
        # HP-UX bdf는 긴 로컬/NFS 디바이스명이 윗줄 단독 출력 후 다음 줄에 kbytes/used/avail/%used/mount가 나온다.
        $pendingDev = ''
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if ($trim -match '^Filesystem\s+kbytes') { continue }
            $toks = @($trim -split '\s+')
            if ($toks.Count -eq 1 -and ($toks[0].StartsWith('/') -or $toks[0] -match '^[^/\\:]+:/')) {
                $pendingDev = $toks[0]; continue
            }
            $joined = if ($pendingDev) { "$pendingDev $trim" } else { $trim }
            $pendingDev = ''
            if ($joined -match '^(\S+)\s+([0-9]+)\s+[0-9]+\s+[0-9]+\s+[0-9]+%\s+(.+)$') {
                $dev = $Matches[1]
                $kb = [double]$Matches[2]
                $gb = if ($kb -le 0) { 0 } else { [Math]::Max(1, [int][Math]::Round($kb / (1024 * 1024))) }
                $mnt = $Matches[3].Trim()
                $fsGuess = if ($dev -match '^[^/\\:]+:/') { 'nfs' } else { 'vxfs' }
                if ($gb -eq 0) { $Warnings.Add("$mnt 크기가 0 GB로 계산되었습니다.") }
                $rows.Add([pscustomobject][ordered]@{
                    path = $mnt; sourceTypeId = (Find-WtInfraMountTypeId $Context $fsGuess $dev $HostType)
                    fsId = (Find-WtInfraFsId $Context $fsGuess); sizeGB = $gb; sourceRef = $dev; note = ''
                })
            }
        }
    } elseif ($Profile -eq 'esxi') {
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if ($trim -match '^(Mount Point|-+)') { continue }
            if ($trim -match '^(/vmfs/volumes/\S+)\s+(.+?)\s+\S+\s+(VMFS-\d+|NFS\d*|vfat)\s+true\s+([0-9]+)\s+') {
                $mnt = $Matches[1]; $volName = $Matches[2].Trim(); $fs = $Matches[3]
                $gb = ConvertTo-WtInfraGB $Matches[4]
                $rows.Add([pscustomobject][ordered]@{
                    path = $mnt; sourceTypeId = (Find-WtInfraMountTypeId $Context $fs $volName $HostType)
                    fsId = (Find-WtInfraFsId $Context $fs); sizeGB = $gb; sourceRef = $volName; note = ''
                })
            }
        }
    } else {
        # Linux / OneFS df -PTh
        if ($Text -match '(?m)^[A-Za-z]:\s+NTFS') {
            $Warnings.Add('선택한 OS는 Linux인데 Windows 디스크 출력으로 보입니다.')
        }
        $skipFs = @('tmpfs', 'devtmpfs', 'overlay', 'squashfs', 'efivarfs', 'iso9660', 'udev', 'nsfs', 'autofs', 'cgroup', 'cgroup2', 'fuse.lxcfs', 'shm')
        $pendingDev = ''
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if ($trim -match '^Filesystem\s+') { continue }
            $toks = @($trim -split '\s+')
            if ($toks.Count -eq 1) { $pendingDev = $toks[0]; continue }
            $joined = if ($pendingDev) { "$pendingDev $trim" } else { $trim }
            $pendingDev = ''
            if ($joined -match '^(\S+)\s+(\S+)\s+(\S+)\s+\S+\s+\S+\s+\S+\s+(.+)$') {
                $dev = $Matches[1]; $fs = $Matches[2]; $sizeStr = $Matches[3]; $mnt = $Matches[4].Trim()
                $isExcluded = ($fs.ToLowerInvariant() -in $skipFs) -or
                    ($mnt -match '^(/var/lib/docker/(overlay2|containers|plugins|netns)/|/var/lib/kubelet/pods/|/run/docker/|/run/containerd/|/run/netns/|/snap/)')
                $gb = ConvertTo-WtInfraGB $sizeStr
                $rowObj = [pscustomobject][ordered]@{
                    path = $mnt; sourceTypeId = (Find-WtInfraMountTypeId $Context $fs $dev $HostType)
                    fsId = (Find-WtInfraFsId $Context $fs); sizeGB = $gb; sourceRef = $dev; note = ''
                }
                if ($isExcluded) {
                    if ($null -ne $Excluded) { $Excluded.Add($rowObj) }
                    continue
                }
                if ($gb -eq 0) { $Warnings.Add("$mnt 크기가 0 GB로 계산되었습니다.") }
                $rows.Add($rowObj)
            }
        }
    }

    if (-not $rows.Count -and ($null -eq $Excluded -or -not $Excluded.Count)) { $Errors.Add('인식 가능한 파일시스템/마운트 줄을 찾지 못했습니다.') }
    $rows.ToArray()
}

function Parse-WtInfraNetworks($Context, $OsDraft, [string]$Profile, [string]$Text, $Warnings, $Errors, $Excluded = $null) {
    $rows = [Collections.Generic.List[object]]::new()
    $lines = @($Text -split "\r?\n")
    $defaultPurpose = if (@($Context.Lookups.netPurposes).Count) { [string]$Context.Lookups.netPurposes[0].id } else { '' }

    if ($Profile -eq 'windows') {
        if ($Text -match 'inet\s+[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+/[0-9]+') {
            $Warnings.Add('선택한 OS는 Windows인데 Linux ip addr 출력으로 보입니다.')
        }
        $curNic = ''
        $curEntries = [Collections.Generic.List[object]]::new()
        $curGw = ''
        $inGw = $false
        $flushNic = {
            foreach ($ent in $curEntries) {
                if ($ent.ip -and $ent.ip -ne '127.0.0.1') {
                    $rows.Add([pscustomobject][ordered]@{
                        purposeId = $defaultPurpose; ip = $ent.ip; prefix = $ent.prefix; gateway = $curGw
                        nic = $curNic; vlanId = ''; note = ''
                    })
                }
            }
            $curEntries.Clear(); $curGw = ''; $inGw = $false
        }
        foreach ($line in $lines) {
            if ($line -match '^[^\s].+:\s*$') {
                . $flushNic
                $curNic = ($line -replace ':\s*$', '').Trim()
                continue
            }
            if ($line -match '(?:IPv4[^:]*|IP Address[^:]*):\s*([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)') {
                $inGw = $false
                $curEntries.Add(@{ ip = $Matches[1]; prefix = '' })
            } elseif ($line -match '(?:Subnet Mask|서브넷 마스크)[^:]*:\s*([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)') {
                $inGw = $false
                if ($curEntries.Count -gt 0) {
                    $curEntries[$curEntries.Count - 1].prefix = ConvertTo-WtInfraPrefixFromMask $Matches[1]
                }
            } elseif ($line -match '(?:Default Gateway|기본 게이트웨이)[^:]*:\s*(.*)$') {
                $gwRest = $Matches[1].Trim()
                $inGw = $true
                if (-not $curGw -and $gwRest -match '([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)') {
                    $curGw = $Matches[1]
                }
            } elseif ($inGw -and $line -match '^\s+([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)\s*$') {
                if (-not $curGw) { $curGw = $Matches[1] }
            } elseif ($line -match ':') {
                $inGw = $false
            }
        }
        . $flushNic
    } elseif ($Profile -in 'hpux', 'onefs') {
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if (-not $trim -or $trim -match '^Name\s+Mtu') { continue }
            $toks = @($trim -split '\s+')
            if ($toks.Count -ge 4 -and $toks[3] -match '^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$') {
                $rowObj = [pscustomobject][ordered]@{
                    purposeId = $defaultPurpose; ip = $toks[3]; prefix = ''; gateway = ''
                    nic = $toks[0]; vlanId = ''; note = ''
                }
                if ($toks[0] -match '^lo' -or $toks[3] -eq '127.0.0.1') {
                    if ($null -ne $Excluded) { $Excluded.Add($rowObj) }
                    continue
                }
                $rows.Add($rowObj)
            }
        }
    } elseif ($Profile -eq 'esxi') {
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if (-not $trim -or $trim -match '^(Name|-+)') { continue }
            $toks = @($trim -split '\s+')
            if ($toks.Count -ge 4 -and $toks[1] -match '^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$' -and $toks[1] -ne '127.0.0.1') {
                $pref = ConvertTo-WtInfraPrefixFromMask $toks[2]
                $gw = if ($toks.Count -ge 6 -and $toks[5] -match '^[0-9]+\.[0-9]+\.[0-9]+\.[0-9]+$' -and $toks[5] -ne '0.0.0.0') { $toks[5] } else { '' }
                $rows.Add([pscustomobject][ordered]@{
                    purposeId = $defaultPurpose; ip = $toks[1]; prefix = $pref; gateway = $gw
                    nic = $toks[0]; vlanId = ''; note = ''
                })
            }
        }
    } else {
        if ($Text -match 'Windows IP Configuration|이더넷 어댑터|Subnet Mask') {
            $Warnings.Add('선택한 OS는 Linux인데 Windows ipconfig 출력으로 보입니다.')
        }
        foreach ($line in $lines) {
            $trim = $line.Trim()
            if ($trim -match '^\d+:\s+(\S+)\s+inet\s+([0-9]+\.[0-9]+\.[0-9]+\.[0-9]+)/([0-9]+)') {
                $nic = $Matches[1]; $ip = $Matches[2]; $pref = $Matches[3]
                $rowObj = [pscustomobject][ordered]@{
                    purposeId = $defaultPurpose; ip = $ip; prefix = $pref; gateway = ''
                    nic = $nic; vlanId = ''; note = ''
                }
                $isExcluded = ($ip -eq '127.0.0.1') -or
                    ($nic -match '^(lo|docker\d*|podman\d*|virbr\d*|cni\d*|flannel\.\d+|veth\S+|br-[0-9a-f]+|cali\S+|cilium\S+|kube-ipvs\d*|tunl\d*)$')
                if ($isExcluded) {
                    if ($null -ne $Excluded) { $Excluded.Add($rowObj) }
                    continue
                }
                $rows.Add($rowObj)
            }
        }
    }

    if (-not $rows.Count -and ($null -eq $Excluded -or -not $Excluded.Count)) {
        $Errors.Add('인식 가능한 IPv4 네트워크 줄을 찾지 못했습니다.')
    }
    $rows.ToArray()
}

function Parse-WtInfraSw($Context, [string]$Profile, [string]$Text, $Warnings, $Errors) {
    $rawLines = @($Text -split "\r?\n" | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if (-not $rawLines.Count) { $Errors.Add('입력된 내용이 없습니다.'); return @() }

    # 프로파일별 (Name, Version) 레코드로 정규화한 뒤 pkgKeys와 매칭해 설명문·주석·미설치 잔여 패키지 오탐을 막는다.
    $entries = [Collections.Generic.List[object]]::new()
    foreach ($line in $rawLines) {
        if ($line.StartsWith('#')) { continue }
        switch ($Profile) {
            'debian' {
                # dpkg -l: 설치 완료 상태(ii)만 대상, 설명문(5열 이후)은 무시
                if ($line -match '^ii\s+(\S+)\s+(\S+)') {
                    $pname = ($Matches[1] -replace ':[^:]+$', '')
                    $entries.Add(@{ Name = $pname; Version = $Matches[2] })
                }
            }
            'hpux' {
                if ($line -match '^([A-Za-z0-9._-]+)\s+(\S+)') {
                    $entries.Add(@{ Name = $Matches[1]; Version = $Matches[2] })
                }
            }
            'windows' {
                if ($line -match '^(DisplayName|-+)$' -or $line -match '^DisplayName\s+DisplayVersion') { continue }
                if ($line -match '^(.+?)\s*\|\s*(.*)$') {
                    $entries.Add(@{ Name = $Matches[1].Trim(); Version = $Matches[2].Trim() })
                } elseif ($line -match '^(.+?)\s{2,}([0-9][0-9A-Za-z._-]*)\s*$') {
                    $entries.Add(@{ Name = $Matches[1].Trim(); Version = $Matches[2].Trim() })
                } else {
                    $ver = ''
                    if ($line -match '([0-9]+\.[0-9]+(?:\.[0-9A-Za-z._-]+)?)\s*$') { $ver = $Matches[1] }
                    $entries.Add(@{ Name = $line; Version = $ver })
                }
            }
            'esxi' {
                if ($line -match '^(Name|-+)') { continue }
                if ($line -match '^(\S+)\s+(\S+)') {
                    $entries.Add(@{ Name = $Matches[1]; Version = $Matches[2] })
                }
            }
            default {
                # rhel / suse rpm -qa: Name-Version-Release.Arch를 오른쪽부터 분해
                if ($line -match '^(.+)-([^-]+)-([^-]+)\.(?:x86_64|aarch64|noarch|i686|ppc64le|ia64|s390x)$') {
                    $entries.Add(@{ Name = $Matches[1]; Version = "$($Matches[2])-$($Matches[3])" })
                } elseif ($line -match '^(.+)-([0-9][^-]*-[^-]+)$') {
                    $entries.Add(@{ Name = $Matches[1]; Version = $Matches[2] })
                } else {
                    $entries.Add(@{ Name = $line; Version = '' })
                }
            }
        }
    }

    $matched = [ordered]@{}
    foreach ($sw in $Context.Catalog.SwList) {
        $keys = @((Get-WtField $sw 'pkgKeys') | Where-Object { $_ })
        if (-not $keys.Count) { continue }
        $bestEntry = $null
        foreach ($ent in $entries) {
            $ename = [string]$ent.Name
            $hit = $false
            foreach ($pk in $keys) {
                $pks = [string]$pk
                if ($ename.IndexOf($pks, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                # 서브패키지(-tools, -libs, -private-libs, -devel, -common, -filesystem) 및 python 바인딩 오탐 차단
                if ($Profile -notin 'windows', 'hpux') {
                    $lowName = $ename.ToLowerInvariant()
                    $lowKey = $pks.ToLowerInvariant()
                    if ($lowName -match '^(python\d*-|lib|perl-)' -and $lowKey -notmatch '^(python|lib|perl)') { continue }
                    if ($lowName -match '-(tools|libs|private-libs|devel|common|filesystem|doc|docs|client)$' -and $lowKey -notmatch '-(tools|libs|devel|common|filesystem|doc|client)$') { continue }
                }
                $hit = $true; break
            }
            if (-not $hit) { continue }
            $bestEntry = $ent
            # server/main 패키지가 있으면 즉시 확정
            if ($ename -match '(?i)server|^httpd$|^apache2$|^nginx$') { break }
        }
        if ($bestEntry) {
            $sid = [string]$sw.id
            $matched[$sid] = [pscustomobject][ordered]@{
                swId = $sid
                version = [string]$bestEntry.Version
                port = [string](Get-WtField $sw 'defaultPort')
                note = ''
            }
        }
    }
    if (-not $matched.Count) {
        $Warnings.Add('카탈로그의 pkgKeys와 일치하는 SW 패키지를 찾지 못했습니다.')
    }
    @($matched.Values)
}

function ConvertFrom-WtInfraCommandOutput {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)]$OsDraft,
        [Parameter(Mandatory)][ValidateSet('kernel', 'mounts', 'networks', 'sw')][string]$Item,
        [Parameter(Mandatory)][AllowEmptyString()][string]$OutputText
    )
    $profile = Get-WtInfraOsProfile $Context $OsDraft
    $hostType = [string](Get-WtField $OsDraft 'hostType')
    $warnings = [Collections.Generic.List[string]]::new()
    $errors = [Collections.Generic.List[string]]::new()
    $preview = [Collections.Generic.List[object]]::new()

    if ([string]::IsNullOrWhiteSpace($OutputText)) {
        $errors.Add('명령어 출력을 붙여넣으세요.')
        return [pscustomobject][ordered]@{
            Profile = $profile; Item = $Item; Parsed = $null
            Warnings = $warnings.ToArray(); Errors = $errors.ToArray(); Preview = @(); ExcludedPreview = @()
        }
    }

    switch ($Item) {
        'kernel' {
            $val = Parse-WtInfraKernel $profile $OutputText $warnings $errors
            if (-not $errors.Count) {
                $old = [string](Get-WtField $OsDraft 'kernel')
                $tag = if (-not $old) { '+' } elseif ($old -ceq $val) { '=' } else { '~' }
                $preview.Add([pscustomobject][ordered]@{
                    Tag = $tag; Checked = ($tag -ne '='); Key = 'kernel'; Label = '커널 / 빌드'
                    Before = $old; After = $val; Value = $val; Excluded = $false
                })
            }
            return [pscustomobject][ordered]@{
                Profile = $profile; Item = $Item; Parsed = $val
                Warnings = $warnings.ToArray(); Errors = $errors.ToArray(); Preview = $preview.ToArray(); ExcludedPreview = @()
            }
        }
        'mounts' {
            $excludedRaw = [Collections.Generic.List[object]]::new()
            $excludedPreview = [Collections.Generic.List[object]]::new()
            $parsed = @(Parse-WtInfraMounts $Context $profile $OutputText $warnings $errors $hostType $excludedRaw)
            $oldMap = @{}
            foreach ($m in @((Get-WtField $OsDraft 'mounts'))) {
                $p = [string](Get-WtField $m 'path')
                if ($p) { $oldMap[$p] = $m }
            }
            foreach ($r in $parsed) {
                $old = $oldMap[$r.path]
                if ($old) {
                    $oldSrcType = [string](Get-WtField $old 'sourceTypeId')
                    if ($oldSrcType -and $r.sourceTypeId -ceq 'mt-local' -and $oldSrcType -cne 'mt-local') {
                        Set-WtField $r 'sourceTypeId' $oldSrcType
                    }
                }
                $fsName = Get-WtInfraLookupName $Context 'fsTypes' $r.fsId
                $afterDesc = "$fsName / $($r.sizeGB) GB / $($r.sourceRef)"
                if (-not $old) {
                    $preview.Add([pscustomobject][ordered]@{ Tag = '+'; Checked = $true; Key = $r.path; Label = $r.path; Before = ''; After = $afterDesc; Value = $r; Excluded = $false })
                } else {
                    $oldFs = Get-WtInfraLookupName $Context 'fsTypes' ([string](Get-WtField $old 'fsId'))
                    $beforeDesc = "$oldFs / $(Get-WtField $old 'sizeGB') GB / $(Get-WtField $old 'sourceRef')"
                    $tag = if ($beforeDesc -ceq $afterDesc) { '=' } else { '~' }
                    $preview.Add([pscustomobject][ordered]@{ Tag = $tag; Checked = ($tag -ne '='); Key = $r.path; Label = $r.path; Before = $beforeDesc; After = $afterDesc; Value = $r; Excluded = $false })
                }
            }
            foreach ($r in $excludedRaw) {
                $old = $oldMap[$r.path]
                $fsName = Get-WtInfraLookupName $Context 'fsTypes' $r.fsId
                $afterDesc = "$fsName / $($r.sizeGB) GB / $($r.sourceRef)"
                if (-not $old) {
                    $excludedPreview.Add([pscustomobject][ordered]@{ Tag = '+'; Checked = $false; Key = $r.path; Label = $r.path; Before = ''; After = $afterDesc; Value = $r; Excluded = $true })
                } else {
                    $oldFs = Get-WtInfraLookupName $Context 'fsTypes' ([string](Get-WtField $old 'fsId'))
                    $beforeDesc = "$oldFs / $(Get-WtField $old 'sizeGB') GB / $(Get-WtField $old 'sourceRef')"
                    $tag = if ($beforeDesc -ceq $afterDesc) { '=' } else { '~' }
                    $excludedPreview.Add([pscustomobject][ordered]@{ Tag = $tag; Checked = $false; Key = $r.path; Label = $r.path; Before = $beforeDesc; After = $afterDesc; Value = $r; Excluded = $true })
                }
            }
            return [pscustomobject][ordered]@{
                Profile = $profile; Item = $Item; Parsed = $parsed
                Warnings = $warnings.ToArray(); Errors = $errors.ToArray()
                Preview = $preview.ToArray(); ExcludedPreview = $excludedPreview.ToArray()
            }
        }
        'networks' {
            $excludedRaw = [Collections.Generic.List[object]]::new()
            $excludedPreview = [Collections.Generic.List[object]]::new()
            $parsed = @(Parse-WtInfraNetworks $Context $OsDraft $profile $OutputText $warnings $errors $excludedRaw)
            $osId = [string](Get-WtField $OsDraft 'id')
            $dupIps = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            foreach ($r in $parsed) {
                $dups = @(Find-WtInfraDuplicateIps -Context $Context -Ip $r.ip -ExcludeOsId $osId)
                if ($dups.Count) {
                    [void]$dupIps.Add([string]$r.ip)
                    $warnings.Add("IP $($r.ip)이(가) 다른 서버($($dups -join ', '))에 이미 등록되어 있습니다.")
                }
            }
            $oldMap = @{}
            foreach ($n in @((Get-WtField $OsDraft 'networks'))) {
                $ipKey = [string](Get-WtField $n 'ip')
                if ($ipKey) { $oldMap[$ipKey] = $n }
            }
            foreach ($r in $parsed) {
                $old = $oldMap[$r.ip]
                # HP-UX netstat -in처럼 prefix가 비어 있는 파싱 결과는 기존 prefix를 보존한다.
                if ($old -and -not [string]$r.prefix -and [string](Get-WtField $old 'prefix')) {
                    Set-WtField $r 'prefix' ([string]$old.prefix)
                }
                $afterDesc = "$(if ($r.prefix) { "$($r.ip)/$($r.prefix)" } else { $r.ip }) ($($r.nic))"
                $isDup = $dupIps.Contains([string]$r.ip)
                if (-not $old) {
                    $preview.Add([pscustomobject][ordered]@{ Tag = '+'; Checked = (-not $isDup); Key = $r.ip; Label = $r.ip; Before = ''; After = $afterDesc; Value = $r; Excluded = $false })
                } else {
                    $oldPref = [string](Get-WtField $old 'prefix')
                    $beforeDesc = "$(if ($oldPref) { "$(Get-WtField $old 'ip')/$oldPref" } else { "$(Get-WtField $old 'ip')" }) ($(Get-WtField $old 'nic'))"
                    $tag = if ($beforeDesc -ceq $afterDesc) { '=' } else { '~' }
                    $preview.Add([pscustomobject][ordered]@{ Tag = $tag; Checked = (($tag -ne '=') -and (-not $isDup)); Key = $r.ip; Label = $r.ip; Before = $beforeDesc; After = $afterDesc; Value = $r; Excluded = $false })
                }
            }
            foreach ($r in $excludedRaw) {
                $old = $oldMap[$r.ip]
                $afterDesc = "$(if ($r.prefix) { "$($r.ip)/$($r.prefix)" } else { $r.ip }) ($($r.nic))"
                if (-not $old) {
                    $excludedPreview.Add([pscustomobject][ordered]@{ Tag = '+'; Checked = $false; Key = $r.ip; Label = $r.ip; Before = ''; After = $afterDesc; Value = $r; Excluded = $true })
                } else {
                    $oldPref = [string](Get-WtField $old 'prefix')
                    $beforeDesc = "$(if ($oldPref) { "$(Get-WtField $old 'ip')/$oldPref" } else { "$(Get-WtField $old 'ip')" }) ($(Get-WtField $old 'nic'))"
                    $tag = if ($beforeDesc -ceq $afterDesc) { '=' } else { '~' }
                    $excludedPreview.Add([pscustomobject][ordered]@{ Tag = $tag; Checked = $false; Key = $r.ip; Label = $r.ip; Before = $beforeDesc; After = $afterDesc; Value = $r; Excluded = $true })
                }
            }
            return [pscustomobject][ordered]@{
                Profile = $profile; Item = $Item; Parsed = $parsed
                Warnings = $warnings.ToArray(); Errors = $errors.ToArray()
                Preview = $preview.ToArray(); ExcludedPreview = $excludedPreview.ToArray()
            }
        }
        'sw' {
            $parsed = @(Parse-WtInfraSw $Context $profile $OutputText $warnings $errors)
            $oldMap = @{}
            foreach ($s in @((Get-WtField $OsDraft 'swList'))) {
                $sid = [string](Get-WtField $s 'swId')
                if ($sid) { $oldMap[$sid] = $s }
            }
            foreach ($r in $parsed) {
                $swName = if ($Context.Catalog.SwById.ContainsKey($r.swId)) { [string]$Context.Catalog.SwById[$r.swId].name } else { $r.swId }
                $old = $oldMap[$r.swId]
                if (-not $old) {
                    $preview.Add([pscustomobject][ordered]@{ Tag = '+'; Checked = $true; Key = $r.swId; Label = $swName; Before = ''; After = $r.version; Value = $r; Excluded = $false })
                } else {
                    $oldVer = [string](Get-WtField $old 'version')
                    $tag = if ($oldVer -ceq $r.version) { '=' } else { '~' }
                    $preview.Add([pscustomobject][ordered]@{ Tag = $tag; Checked = ($tag -ne '='); Key = $r.swId; Label = $swName; Before = $oldVer; After = $r.version; Value = $r; Excluded = $false })
                }
            }
            return [pscustomobject][ordered]@{
                Profile = $profile; Item = $Item; Parsed = $parsed
                Warnings = $warnings.ToArray(); Errors = $errors.ToArray(); Preview = $preview.ToArray(); ExcludedPreview = @()
            }
        }
    }
}

function Apply-WtInfraParsedPreview {
    param(
        [Parameter(Mandatory)]$OsDraft,
        [Parameter(Mandatory)][ValidateSet('kernel', 'mounts', 'networks', 'sw')][string]$Item,
        [Parameter(Mandatory)][object[]]$PreviewRows
    )
    $selected = @($PreviewRows | Where-Object { $_.Checked })
    if (-not $selected.Count) { return 0 }

    switch ($Item) {
        'kernel' {
            Set-WtField $OsDraft 'kernel' ([string]$selected[0].Value)
            return 1
        }
        'mounts' {
            $list = [Collections.Generic.List[object]]::new()
            $idx = @{}
            foreach ($m in @((Get-WtField $OsDraft 'mounts'))) {
                $idx[[string](Get-WtField $m 'path')] = $list.Count
                $list.Add($m)
            }
            foreach ($row in $selected) {
                $v = Copy-WtItem $row.Value
                if ($idx.ContainsKey($row.Key)) {
                    $old = $list[$idx[$row.Key]]
                    if ([string](Get-WtField $old 'sourceTypeId') -and [string](Get-WtField $v 'sourceTypeId') -ceq 'mt-local' -and [string]$old.sourceTypeId -cne 'mt-local') {
                        Set-WtField $v 'sourceTypeId' ([string]$old.sourceTypeId)
                    }
                    if ([string](Get-WtField $old 'note') -and -not [string](Get-WtField $v 'note')) { Set-WtField $v 'note' ([string]$old.note) }
                    $list[$idx[$row.Key]] = $v
                } else {
                    $idx[$row.Key] = $list.Count
                    $list.Add($v)
                }
            }
            Set-WtField $OsDraft 'mounts' $list.ToArray()
            return $selected.Count
        }
        'networks' {
            $list = [Collections.Generic.List[object]]::new()
            $idx = @{}
            foreach ($n in @((Get-WtField $OsDraft 'networks'))) {
                $idx[[string](Get-WtField $n 'ip')] = $list.Count
                $list.Add($n)
            }
            foreach ($row in $selected) {
                $v = Copy-WtItem $row.Value
                if ($idx.ContainsKey($row.Key)) {
                    $old = $list[$idx[$row.Key]]
                    if ([string](Get-WtField $old 'purposeId')) { Set-WtField $v 'purposeId' ([string]$old.purposeId) }
                    if ([string](Get-WtField $old 'prefix') -and -not [string](Get-WtField $v 'prefix')) { Set-WtField $v 'prefix' ([string]$old.prefix) }
                    if ([string](Get-WtField $old 'vlanId')) { Set-WtField $v 'vlanId' ([string]$old.vlanId) }
                    if ([string](Get-WtField $old 'gateway') -and -not [string](Get-WtField $v 'gateway')) { Set-WtField $v 'gateway' ([string]$old.gateway) }
                    if ([string](Get-WtField $old 'note')) { Set-WtField $v 'note' ([string]$old.note) }
                    $list[$idx[$row.Key]] = $v
                } else {
                    $idx[$row.Key] = $list.Count
                    $list.Add($v)
                }
            }
            Set-WtField $OsDraft 'networks' $list.ToArray()
            return $selected.Count
        }
        'sw' {
            $list = [Collections.Generic.List[object]]::new()
            $idx = @{}
            foreach ($s in @((Get-WtField $OsDraft 'swList'))) {
                $idx[[string](Get-WtField $s 'swId')] = $list.Count
                $list.Add($s)
            }
            foreach ($row in $selected) {
                $v = Copy-WtItem $row.Value
                if ($idx.ContainsKey($row.Key)) {
                    $old = $list[$idx[$row.Key]]
                    if ([string](Get-WtField $old 'port')) { Set-WtField $v 'port' ([string]$old.port) }
                    if ([string](Get-WtField $old 'note')) { Set-WtField $v 'note' ([string]$old.note) }
                    $list[$idx[$row.Key]] = $v
                } else {
                    $idx[$row.Key] = $list.Count
                    $list.Add($v)
                }
            }
            Set-WtField $OsDraft 'swList' $list.ToArray()
            return $selected.Count
        }
    }
}

Export-ModuleMember -Function Get-WtInfraOsProfile, Get-WtInfraCommandSpecs, ConvertTo-WtInfraGB,
    ConvertFrom-WtInfraCommandOutput, Apply-WtInfraParsedPreview
