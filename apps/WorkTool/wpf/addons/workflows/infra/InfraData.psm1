# 인프라 데이터 저장 · 메모리 O(1) 인덱스 · 기준 정보 고정 ID 관리 · 전력/슬롯/하이퍼바이저 계산.
# 모든 파일 I/O는 core/Storage.psm1만 거친다.

$ErrorActionPreference = 'Stop'

$script:hwCategories = @('서버', 'GPU 서버', '스토리지', '디스크 선반 (DAE)', '네트워크 스위치', 'SAN 스위치', 'PDU', '패치패널')
$script:mountSides = @('앞뒤 전체', '전면', '후면', '선반', '0U 좌', '0U 우', '바닥 (타워)')
$script:psuRedundancies = @('1+1', '2+2', '3+1', '6+6', 'N+1', '단독')
$script:raidControllers = @('HW RAID', 'SW RAID', 'HBA 직결')
$script:raidLevels = @('RAID 0', 'RAID 1', 'RAID 5', 'RAID 6', 'RAID 10', 'RAID 50', 'RAID 60', 'JBOD', 'ZFS', 'LVM')
$script:hostTypes = @('물리 OS', '하이퍼바이저', 'VM')
$script:statusTones = @('ok', 'warn', 'err', 'info', 'neutral')
$script:cableUses = @('서비스', '관리', '백업', '스토리지', '인터커넥트', '콘솔', '전원', '기타')
$script:cableMedia = @('Cat6 UTP', 'Cat6A UTP', '10G SFP+ OM4', '25G SFP28 OM4', '100G QSFP28', '400G OSFP', '16G FC LC', '32G FC LC', 'Mini-SAS HD', 'C13-C14', 'C19-C20', 'RJ45 Console')
$script:facilityTypes = @('항온항습기', '분전반 / UPS', '출입문', '기둥', '작업대', '기타 설비')
$script:floorFacings = @('N', 'S', 'E', 'W')

function Get-WtInfraConstants {
    [pscustomobject][ordered]@{
        HwCategories = $script:hwCategories
        MountSides = $script:mountSides
        PsuRedundancies = $script:psuRedundancies
        RaidControllers = $script:raidControllers
        RaidLevels = $script:raidLevels
        HostTypes = $script:hostTypes
        StatusTones = $script:statusTones
        CableUses = $script:cableUses
        CableMedia = $script:cableMedia
        FacilityTypes = $script:facilityTypes
        FloorFacings = $script:floorFacings
    }
}

function Get-WtInfraDefaultLookups {
    [pscustomobject][ordered]@{
        statuses = @(
            [pscustomobject][ordered]@{ id = 'st-op'; name = '운영'; tone = 'ok' }
            [pscustomobject][ordered]@{ id = 'st-wait'; name = '대기'; tone = 'warn' }
            [pscustomobject][ordered]@{ id = 'st-maint'; name = '점검'; tone = 'warn' }
            [pscustomobject][ordered]@{ id = 'st-stop'; name = '중지'; tone = 'err' }
            [pscustomobject][ordered]@{ id = 'st-retire'; name = '폐기예정'; tone = 'err' }
            [pscustomobject][ordered]@{ id = 'st-idle'; name = '유휴'; tone = 'neutral' }
        )
        locations = @(
            [pscustomobject][ordered]@{ id = 'loc-dc1'; name = 'DC1 전산실' }
        )
        racks = @(
            [pscustomobject][ordered]@{ id = 'rk-dc1-01'; locationId = 'loc-dc1'; name = 'DC1-R01'; totalU = 42 }
        )
        companies = @()
        businesses = @()
        owners = @(
            [pscustomobject][ordered]@{ id = 'own-infra'; name = '인프라팀' }
            [pscustomobject][ordered]@{ id = 'own-net'; name = '네트워크팀' }
            [pscustomobject][ordered]@{ id = 'own-sec'; name = '보안팀' }
        )
        maintainers = @()
        platforms = @(
            [pscustomobject][ordered]@{ id = 'pf-vmware'; name = 'VMware vSphere' }
            [pscustomobject][ordered]@{ id = 'pf-citrix'; name = 'Citrix Hypervisor' }
            [pscustomobject][ordered]@{ id = 'pf-kvm'; name = 'KVM / RHV' }
            [pscustomobject][ordered]@{ id = 'pf-hyperv'; name = 'Hyper-V' }
        )
        clusters = @()
        datastores = @()
        vlans = @()
        netPurposes = @(
            [pscustomobject][ordered]@{ id = 'np-svc'; name = '서비스' }
            [pscustomobject][ordered]@{ id = 'np-mgmt'; name = '관리' }
            [pscustomobject][ordered]@{ id = 'np-bkp'; name = '백업' }
            [pscustomobject][ordered]@{ id = 'np-hb'; name = '하트비트' }
            [pscustomobject][ordered]@{ id = 'np-sto'; name = '스토리지' }
        )
        mountTypes = @(
            [pscustomobject][ordered]@{ id = 'mt-local'; name = '로컬 디스크' }
            [pscustomobject][ordered]@{ id = 'mt-san'; name = 'SAN LUN' }
            [pscustomobject][ordered]@{ id = 'mt-nfs'; name = 'NAS / NFS' }
            [pscustomobject][ordered]@{ id = 'mt-vmdk'; name = '가상 디스크' }
        )
        fsTypes = @(
            [pscustomobject][ordered]@{ id = 'fs-xfs'; name = 'xfs' }
            [pscustomobject][ordered]@{ id = 'fs-ext4'; name = 'ext4' }
            [pscustomobject][ordered]@{ id = 'fs-vxfs'; name = 'vxfs' }
            [pscustomobject][ordered]@{ id = 'fs-ntfs'; name = 'NTFS' }
            [pscustomobject][ordered]@{ id = 'fs-nfs'; name = 'nfs' }
        )
        logKinds = @(
            [pscustomobject][ordered]@{ id = 'lk-chg'; name = '구성 변경' }
            [pscustomobject][ordered]@{ id = 'lk-reinstall'; name = 'OS 재설치' }
            [pscustomobject][ordered]@{ id = 'lk-patch'; name = 'OS 패치' }
            [pscustomobject][ordered]@{ id = 'lk-sw'; name = 'SW 변경' }
            [pscustomobject][ordered]@{ id = 'lk-work'; name = '증설 / 작업' }
        )
    }
}

function Normalize-WtInfraLookups($Raw) {
    $def = Get-WtInfraDefaultLookups
    $out = [ordered]@{}
    foreach ($prop in $def.PSObject.Properties) {
        $tableName = $prop.Name
        $val = if (Test-WtRecordObject $Raw) { Get-WtField $Raw $tableName } else { $null }
        if ($null -eq $val) {
            $out[$tableName] = @(Copy-WtItem $prop.Value)
        } else {
            $clean = [Collections.Generic.List[object]]::new()
            foreach ($row in @($val)) {
                if (Test-WtRecordObject $row) {
                    $rid = [string](Get-WtField $row 'id')
                    $rname = [string](Get-WtField $row 'name')
                    if ($rid -and $rname) { $clean.Add((Copy-WtItem $row)) }
                }
            }
            $out[$tableName] = $clean.ToArray()
        }
    }
    [pscustomobject]$out
}

function Rebuild-WtInfraLookupIndex($Context) {
    $map = @{}
    foreach ($prop in $Context.Lookups.PSObject.Properties) {
        $tbl = @{}
        foreach ($entry in @($prop.Value)) {
            $eid = [string](Get-WtField $entry 'id')
            if ($eid) { $tbl[$eid] = $entry }
        }
        $map[$prop.Name] = $tbl
    }
    $Context.LookupById = $map
}

function Rebuild-WtInfraHwIndex($Context) {
    $byId = @{}
    $byRack = @{}
    $active = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Context.HwRaw)) {
        if (-not (Test-WtRecordObject $entry)) { continue }
        if (Test-WtDeleted $entry) { continue }
        $eid = [string](Get-WtField $entry 'id')
        if (-not $eid) { continue }
        $byId[$eid] = $entry
        $active.Add($entry)
        $rkId = [string](Get-WtField $entry 'rackId')
        if ($rkId) {
            if (-not $byRack.ContainsKey($rkId)) { $byRack[$rkId] = [Collections.Generic.List[object]]::new() }
            $byRack[$rkId].Add($entry)
        }
    }
    $Context.HwById = $byId
    $Context.HwItems = $active.ToArray()
    $rkMap = @{}
    foreach ($k in $byRack.Keys) { $rkMap[$k] = $byRack[$k].ToArray() }
    $Context.HwByRackId = $rkMap
    $Context.RackLayoutCache = @{}
    $Context.RackLayoutCacheKey = ''
}

function Rebuild-WtInfraOsIndex($Context) {
    $byId = @{}
    $byHw = @{}
    $vmsByHost = @{}
    $active = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Context.OsRaw)) {
        if (-not (Test-WtRecordObject $entry)) { continue }
        if (Test-WtDeleted $entry) { continue }
        $eid = [string](Get-WtField $entry 'id')
        if (-not $eid) { continue }
        $byId[$eid] = $entry
        $active.Add($entry)

        $hwid = [string](Get-WtField $entry 'hwId')
        if ($hwid) {
            if (-not $byHw.ContainsKey($hwid)) { $byHw[$hwid] = [Collections.Generic.List[object]]::new() }
            $byHw[$hwid].Add($entry)
        }
        $htype = [string](Get-WtField $entry 'hostType')
        if ($htype -ceq 'VM') {
            $vmSpec = Get-WtField $entry 'vmSpec'
            $hostId = if ($vmSpec) { [string](Get-WtField $vmSpec 'hostOsId') } else { '' }
            if ($hostId) {
                if (-not $vmsByHost.ContainsKey($hostId)) { $vmsByHost[$hostId] = [Collections.Generic.List[object]]::new() }
                $vmsByHost[$hostId].Add($entry)
            }
        }
    }
    $Context.OsById = $byId
    $Context.OsItems = $active.ToArray()
    $hwMap = @{}; foreach ($k in $byHw.Keys) { $hwMap[$k] = $byHw[$k].ToArray() }
    $vmMap = @{}; foreach ($k in $vmsByHost.Keys) { $vmMap[$k] = $vmsByHost[$k].ToArray() }
    $Context.OsByHwId = $hwMap
    $Context.VmsByHostId = $vmMap
}

function New-WtInfraContext {
    [pscustomobject][ordered]@{
        Catalog = $null
        LookupsLoaded = $false
        LookupsStore = $null
        LookupsStamp = ''
        Lookups = $null
        LookupsReadOnly = $false
        LookupsError = ''
        LookupById = @{}

        HwLoaded = $false
        HwStore = $null
        HwStamp = ''
        HwError = ''
        HwRaw = @()
        HwItems = @()
        HwById = @{}
        HwByRackId = @{}
        RackLayoutCache = @{}
        RackLayoutCacheKey = ''

        OsLoaded = $false
        OsStore = $null
        OsStamp = ''
        OsError = ''
        OsRaw = @()
        OsItems = @()
        OsById = @{}
        OsByHwId = @{}
        VmsByHostId = @{}

        CablesLoaded = $false
        CablesStore = $null
        CablesStamp = ''
        CablesError = ''
        CablesRaw = @()
        CablesItems = @()
        CablesById = @{}
        CablesByDevId = @{}
        CablePortIndex = @{}

        FloorLoaded = $false
        FloorStore = $null
        FloorStamp = ''
        FloorError = ''
        FloorRaw = @()
        FloorItems = @()
        FloorByLocId = @{}
    }
}

function Initialize-WtInfraLookups($Context, [switch]$Force) {
    $stampBefore = Get-WtStoreStamp 'infra/lookups'
    if ($Context.LookupsLoaded -and !$Force -and $stampBefore -ceq $Context.LookupsStamp) { return }
    $st = Open-WtStore 'infra/lookups' 1
    $Context.LookupsStore = $st
    $Context.LookupsReadOnly = $false
    $Context.LookupsError = ''

    if ($st.State -eq 'missing') {
        $def = Get-WtInfraDefaultLookups
        $Context.LookupsStore = Save-WtStore -Store $st -Items @($def)
        $Context.Lookups = $def
        $Context.LookupsStamp = Get-WtStoreStamp 'infra/lookups'
    } elseif ($st.State -eq 'error') {
        # 손상된 파일은 절대 덮어쓰지 않고 읽기 전용 기본 폴백으로 표시한다.
        $Context.LookupsReadOnly = $true
        $Context.LookupsError = [string]$st.Error
        $Context.Lookups = Get-WtInfraDefaultLookups
        $Context.LookupsStamp = $stampBefore
    } else {
        $first = if (@($st.Items).Count) { $st.Items[0] } else { $null }
        $Context.Lookups = Normalize-WtInfraLookups $first
        $Context.LookupsStamp = $stampBefore
    }
    Rebuild-WtInfraLookupIndex $Context
    $Context.LookupsLoaded = $true
}

function Initialize-WtInfraHw($Context, [switch]$Force) {
    if (-not $Context.Catalog -or $Force) { $Context.Catalog = Open-WtInfraCatalog }
    Initialize-WtInfraLookups $Context -Force:$Force
    $stampBefore = Get-WtStoreStamp 'infra/hw'
    if ($Context.HwLoaded -and !$Force -and $stampBefore -ceq $Context.HwStamp) { return }
    $st = Open-WtStore 'infra/hw' 1
    $Context.HwStore = $st
    $Context.HwError = if ($st.State -eq 'error') { [string]$st.Error } else { '' }
    $Context.HwRaw = if ($st.State -eq 'ok') { @($st.Items) } else { @() }
    $Context.HwStamp = $stampBefore
    Rebuild-WtInfraHwIndex $Context
    $Context.HwLoaded = $true
}

function Initialize-WtInfraOs($Context, [switch]$Force) {
    Initialize-WtInfraHw $Context -Force:$Force
    $stampBefore = Get-WtStoreStamp 'infra/os'
    if ($Context.OsLoaded -and !$Force -and $stampBefore -ceq $Context.OsStamp) { return }
    $st = Open-WtStore 'infra/os' 1
    $Context.OsStore = $st
    $Context.OsError = if ($st.State -eq 'error') { [string]$st.Error } else { '' }
    $Context.OsRaw = if ($st.State -eq 'ok') { @($st.Items) } else { @() }
    $Context.OsStamp = $stampBefore
    Rebuild-WtInfraOsIndex $Context
    $Context.OsLoaded = $true
}

# ---- 기준 정보 조회 · 수정 · 삭제 보호
function Get-WtInfraLookupEntry($Context, [string]$Table, [string]$Id) {
    if (-not $Id -or -not $Context.LookupById.ContainsKey($Table)) { return $null }
    $Context.LookupById[$Table][$Id]
}

function Get-WtInfraLookupName($Context, [string]$Table, [string]$Id) {
    if ([string]::IsNullOrWhiteSpace($Id)) { return '' }
    $entry = Get-WtInfraLookupEntry $Context $Table $Id
    if ($entry) { return [string]$entry.name }
    $Id
}

function Get-WtInfraStatusInfo($Context, [string]$StatusId) {
    $entry = Get-WtInfraLookupEntry $Context 'statuses' $StatusId
    if ($entry) {
        $tone = [string](Get-WtField $entry 'tone')
        if ($tone -notin $script:statusTones) { $tone = 'neutral' }
        return [pscustomobject]@{ Id = [string]$entry.id; Name = [string]$entry.name; Tone = $tone }
    }
    [pscustomobject]@{ Id = $StatusId; Name = $(if ($StatusId) { $StatusId } else { '' }); Tone = 'neutral' }
}

function Save-WtInfraLookupsStore($Context) {
    if ($Context.LookupsReadOnly) {
        throw "기준 정보 파일(infra/lookups.json)을 읽지 못해 수정할 수 없습니다: $($Context.LookupsError)"
    }
    $nowStamp = Get-WtStoreStamp 'infra/lookups'
    if ($nowStamp -cne $Context.LookupsStamp) {
        throw '다른 곳에서 기준 정보 파일(infra/lookups.json)을 먼저 수정했습니다. 새로고침 후 다시 시도하세요.'
    }
    $Context.LookupsStore = Save-WtStore -Store $Context.LookupsStore -Items @($Context.Lookups)
    $Context.LookupsStamp = Get-WtStoreStamp 'infra/lookups'
    Rebuild-WtInfraLookupIndex $Context
}

function Add-WtInfraLookupItem {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][string]$Name,
        [hashtable]$Extra = @{}
    )
    if ($Context.LookupsReadOnly) { throw '기준 정보가 읽기 전용 상태입니다.' }
    $trimmed = $Name.Trim()
    if (-not $trimmed) { throw '이름을 입력하세요.' }
    if (-not $Context.Lookups.PSObject.Properties[$Table]) { throw "알 수 없는 기준 정보 항목입니다: $Table" }

    $current = @($Context.Lookups.$Table)
    foreach ($row in $current) {
        $sameParent = $true
        if ($Table -eq 'racks' -and $Extra.ContainsKey('locationId')) {
            $sameParent = ([string](Get-WtField $row 'locationId') -ceq [string]$Extra['locationId'])
        } elseif ($Table -eq 'clusters' -and $Extra.ContainsKey('platformId')) {
            $sameParent = ([string](Get-WtField $row 'platformId') -ceq [string]$Extra['platformId'])
        }
        if ($sameParent -and [string]$row.name -ieq $trimmed) { throw "이미 같은 이름이 등록되어 있습니다: $trimmed" }
    }

    $prefix = $Table.Substring(0, [Math]::Min(3, $Table.Length)).ToLowerInvariant()
    $newId = "${prefix}-" + (New-WtId)
    $obj = [ordered]@{ id = $newId; name = $trimmed }
    foreach ($ek in $Extra.Keys) { $obj[$ek] = $Extra[$ek] }
    if ($Table -eq 'statuses' -and -not $obj.Contains('tone')) { $obj['tone'] = 'neutral' }
    if ($Table -eq 'racks' -and -not $obj.Contains('totalU')) { $obj['totalU'] = 42 }

    $entry = [pscustomobject]$obj
    Set-WtField $Context.Lookups $Table (@($current) + @($entry))
    Save-WtInfraLookupsStore $Context
    $entry
}

function Add-WtInfraLookupBatch {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][string]$MultilineText,
        [hashtable]$Extra = @{}
    )
    if ($Context.LookupsReadOnly) { throw '기준 정보가 읽기 전용 상태입니다.' }
    if (-not $Context.Lookups.PSObject.Properties[$Table]) { throw "알 수 없는 기준 정보 항목입니다: $Table" }

    $current = [Collections.Generic.List[object]]::new()
    $existing = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($row in @($Context.Lookups.$Table)) {
        $current.Add($row)
        $parentKey = if ($Table -eq 'racks') { [string](Get-WtField $row 'locationId') } elseif ($Table -eq 'clusters') { [string](Get-WtField $row 'platformId') } else { '' }
        [void]$existing.Add("$parentKey|$([string]$row.name)")
    }

    $added = 0; $skipped = 0
    $parentVal = if ($Table -eq 'racks') { [string]$Extra['locationId'] } elseif ($Table -eq 'clusters') { [string]$Extra['platformId'] } else { '' }
    $prefix = $Table.Substring(0, [Math]::Min(3, $Table.Length)).ToLowerInvariant()
    foreach ($rawLine in ($MultilineText -split "\r?\n")) {
        $trimmed = $rawLine.Trim()
        if (-not $trimmed) { continue }
        $key = "$parentVal|$trimmed"
        if (-not $existing.Add($key)) { $skipped++; continue }
        $obj = [ordered]@{ id = "${prefix}-" + (New-WtId); name = $trimmed }
        foreach ($ek in $Extra.Keys) { $obj[$ek] = $Extra[$ek] }
        if ($Table -eq 'statuses' -and -not $obj.Contains('tone')) { $obj['tone'] = 'neutral' }
        if ($Table -eq 'racks' -and -not $obj.Contains('totalU')) { $obj['totalU'] = 42 }
        $current.Add([pscustomobject]$obj)
        $added++
    }
    if ($added -gt 0) {
        Set-WtField $Context.Lookups $Table $current.ToArray()
        Save-WtInfraLookupsStore $Context
    }
    [pscustomobject]@{ Added = $added; Skipped = $skipped }
}

function Rename-WtInfraLookupItem {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$NewName,
        [string]$Tone = ''
    )
    if ($Context.LookupsReadOnly) { throw '기준 정보가 읽기 전용 상태입니다.' }
    $trimmed = $NewName.Trim()
    if (-not $trimmed) { throw '이름을 입력하세요.' }
    $entry = Get-WtInfraLookupEntry $Context $Table $Id
    if (-not $entry) { throw '수정할 기준 정보 항목을 찾지 못했습니다.' }

    foreach ($row in @($Context.Lookups.$Table)) {
        if ([string]$row.id -ceq $Id) { continue }
        $sameParent = $true
        if ($Table -eq 'racks') { $sameParent = ([string](Get-WtField $row 'locationId') -ceq [string](Get-WtField $entry 'locationId')) }
        elseif ($Table -eq 'clusters') { $sameParent = ([string](Get-WtField $row 'platformId') -ceq [string](Get-WtField $entry 'platformId')) }
        if ($sameParent -and [string]$row.name -ieq $trimmed) { throw "이미 같은 이름이 등록되어 있습니다: $trimmed" }
    }

    # 고정 ID 참조 구조: infra/lookups 한 파일만 저장하면 참조 중인 모든 HW/OS에 즉시 반영된다.
    Set-WtField $entry 'name' $trimmed
    if ($Table -eq 'statuses' -and $Tone -and $Tone -in $script:statusTones) {
        Set-WtField $entry 'tone' $Tone
    }
    Save-WtInfraLookupsStore $Context
    $entry
}

function Get-WtInfraLookupRefCount {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][string]$Id
    )
    Initialize-WtInfraOs $Context
    $count = 0
    foreach ($hw in $Context.HwItems) {
        switch ($Table) {
            'statuses' { if ([string](Get-WtField $hw 'statusId') -ceq $Id) { $count++ } }
            'locations' { if ([string](Get-WtField $hw 'locationId') -ceq $Id) { $count++ } }
            'racks' { if ([string](Get-WtField $hw 'rackId') -ceq $Id) { $count++ } }
            'companies' { if ([string](Get-WtField $hw 'companyId') -ceq $Id) { $count++ } }
            'businesses' { if ([string](Get-WtField $hw 'businessId') -ceq $Id) { $count++ } }
            'owners' { if ([string](Get-WtField $hw 'ownerId') -ceq $Id) { $count++ } }
            'maintainers' {
                $maint = Get-WtField $hw 'maintenance'
                if ($maint -and [string](Get-WtField $maint 'maintainerId') -ceq $Id) { $count++ }
            }
        }
    }
    foreach ($os in $Context.OsItems) {
        switch ($Table) {
            'statuses' { if ([string](Get-WtField $os 'statusId') -ceq $Id) { $count++ } }
            'companies' { if ([string](Get-WtField $os 'companyId') -ceq $Id) { $count++ } }
            'businesses' { if ([string](Get-WtField $os 'businessId') -ceq $Id) { $count++ } }
            'owners' { if ([string](Get-WtField $os 'ownerId') -ceq $Id) { $count++ } }
            'platforms' {
                $vs = Get-WtField $os 'vmSpec'
                if ($vs -and [string](Get-WtField $vs 'platformId') -ceq $Id) { $count++ }
            }
            'clusters' {
                $vs = Get-WtField $os 'vmSpec'
                if ($vs -and [string](Get-WtField $vs 'clusterId') -ceq $Id) { $count++ }
            }
            'datastores' {
                $vs = Get-WtField $os 'vmSpec'
                if ($vs -and [string](Get-WtField $vs 'datastoreId') -ceq $Id) { $count++ }
            }
            'vlans' {
                foreach ($net in @((Get-WtField $os 'networks'))) {
                    if ([string](Get-WtField $net 'vlanId') -ceq $Id) { $count++ }
                }
            }
            'netPurposes' {
                foreach ($net in @((Get-WtField $os 'networks'))) {
                    if ([string](Get-WtField $net 'purposeId') -ceq $Id) { $count++ }
                }
            }
            'mountTypes' {
                foreach ($mnt in @((Get-WtField $os 'mounts'))) {
                    if ([string](Get-WtField $mnt 'sourceTypeId') -ceq $Id) { $count++ }
                }
            }
            'fsTypes' {
                foreach ($mnt in @((Get-WtField $os 'mounts'))) {
                    if ([string](Get-WtField $mnt 'fsId') -ceq $Id) { $count++ }
                }
            }
        }
    }
    if ($Table -eq 'locations') {
        foreach ($rk in @($Context.Lookups.racks)) {
            if ([string](Get-WtField $rk 'locationId') -ceq $Id) { $count++ }
        }
    } elseif ($Table -eq 'platforms') {
        foreach ($cl in @($Context.Lookups.clusters)) {
            if ([string](Get-WtField $cl 'platformId') -ceq $Id) { $count++ }
        }
    }
    $count
}

function Remove-WtInfraLookupItem {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$Table,
        [Parameter(Mandatory)][string]$Id,
        [string]$ReplaceWithId = ''
    )
    if ($Context.LookupsReadOnly) { throw '기준 정보가 읽기 전용 상태입니다.' }
    Initialize-WtInfraOs $Context
    if ($Context.HwError -or $Context.OsError) { throw 'HW 또는 OS 파일을 읽지 못해 참조 여부를 확인할 수 없어 삭제할 수 없습니다.' }
    $refs = Get-WtInfraLookupRefCount -Context $Context -Table $Table -Id $Id
    if ($refs -gt 0 -and -not $ReplaceWithId) {
        return [pscustomobject]@{ Ok = $false; RefCount = $refs; Message = "사용 중인 항목($refs 건)이라 삭제할 수 없습니다." }
    }
    if ($ReplaceWithId) {
        if ($ReplaceWithId -ceq $Id) { throw '대체 항목은 다른 항목을 선택해야 합니다.' }
        if (-not (Get-WtInfraLookupEntry $Context $Table $ReplaceWithId)) { throw '대체 항목을 찾지 못했습니다.' }
        $at = Get-WtStamp
        $hwChanged = $false
        $hwCopies = [Collections.Generic.List[object]]::new()
        foreach ($raw in @($Context.HwRaw)) {
            $rec = $raw
            if ((Test-WtRecordObject $raw) -and -not (Test-WtDeleted $raw)) {
                $need = switch ($Table) {
                    'statuses' { [string](Get-WtField $raw 'statusId') -ceq $Id }
                    'locations' { [string](Get-WtField $raw 'locationId') -ceq $Id }
                    'racks' { [string](Get-WtField $raw 'rackId') -ceq $Id }
                    'companies' { [string](Get-WtField $raw 'companyId') -ceq $Id }
                    'businesses' { [string](Get-WtField $raw 'businessId') -ceq $Id }
                    'owners' { [string](Get-WtField $raw 'ownerId') -ceq $Id }
                    'maintainers' { $m = Get-WtField $raw 'maintenance'; $m -and [string](Get-WtField $m 'maintainerId') -ceq $Id }
                    default { $false }
                }
                if ($need) {
                    $rec = Copy-WtItem $raw
                    switch ($Table) {
                        'statuses' { Set-WtField $rec 'statusId' $ReplaceWithId }
                        'locations' { Set-WtField $rec 'locationId' $ReplaceWithId }
                        'racks' { Set-WtField $rec 'rackId' $ReplaceWithId }
                        'companies' { Set-WtField $rec 'companyId' $ReplaceWithId }
                        'businesses' { Set-WtField $rec 'businessId' $ReplaceWithId }
                        'owners' { Set-WtField $rec 'ownerId' $ReplaceWithId }
                        'maintainers' { Set-WtField $rec.maintenance 'maintainerId' $ReplaceWithId }
                    }
                    Set-WtItemEdited $rec $at
                    $hwChanged = $true
                }
            }
            $hwCopies.Add($rec)
        }
        if ($hwChanged) {
            $Context.HwStore = Save-WtStore -Store $Context.HwStore -Items $hwCopies.ToArray()
            $Context.HwRaw = @($Context.HwStore.Items)
            $Context.HwStamp = Get-WtStoreStamp 'infra/hw'
            Rebuild-WtInfraHwIndex $Context
        }

        $osChanged = $false
        $osCopies = [Collections.Generic.List[object]]::new()
        foreach ($raw in @($Context.OsRaw)) {
            $rec = $raw
            if ((Test-WtRecordObject $raw) -and -not (Test-WtDeleted $raw)) {
                $copy = $null
                switch ($Table) {
                    'statuses' { if ([string](Get-WtField $raw 'statusId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy 'statusId' $ReplaceWithId } }
                    'companies' { if ([string](Get-WtField $raw 'companyId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy 'companyId' $ReplaceWithId } }
                    'businesses' { if ([string](Get-WtField $raw 'businessId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy 'businessId' $ReplaceWithId } }
                    'owners' { if ([string](Get-WtField $raw 'ownerId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy 'ownerId' $ReplaceWithId } }
                    'platforms' { $v = Get-WtField $raw 'vmSpec'; if ($v -and [string](Get-WtField $v 'platformId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.vmSpec 'platformId' $ReplaceWithId } }
                    'clusters' { $v = Get-WtField $raw 'vmSpec'; if ($v -and [string](Get-WtField $v 'clusterId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.vmSpec 'clusterId' $ReplaceWithId } }
                    'datastores' { $v = Get-WtField $raw 'vmSpec'; if ($v -and [string](Get-WtField $v 'datastoreId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.vmSpec 'datastoreId' $ReplaceWithId } }
                    'vlans' {
                        $nets = @((Get-WtField $raw 'networks'))
                        for ($i = 0; $i -lt $nets.Count; $i++) {
                            if ([string](Get-WtField $nets[$i] 'vlanId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.networks[$i] 'vlanId' $ReplaceWithId }
                        }
                    }
                    'netPurposes' {
                        $nets = @((Get-WtField $raw 'networks'))
                        for ($i = 0; $i -lt $nets.Count; $i++) {
                            if ([string](Get-WtField $nets[$i] 'purposeId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.networks[$i] 'purposeId' $ReplaceWithId }
                        }
                    }
                    'mountTypes' {
                        $mnts = @((Get-WtField $raw 'mounts'))
                        for ($i = 0; $i -lt $mnts.Count; $i++) {
                            if ([string](Get-WtField $mnts[$i] 'sourceTypeId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.mounts[$i] 'sourceTypeId' $ReplaceWithId }
                        }
                    }
                    'fsTypes' {
                        $mnts = @((Get-WtField $raw 'mounts'))
                        for ($i = 0; $i -lt $mnts.Count; $i++) {
                            if ([string](Get-WtField $mnts[$i] 'fsId') -ceq $Id) { if ($null -eq $copy) { $copy = Copy-WtItem $raw }; Set-WtField $copy.mounts[$i] 'fsId' $ReplaceWithId }
                        }
                    }
                }
                if ($null -ne $copy) {
                    Set-WtItemEdited $copy $at
                    $rec = $copy; $osChanged = $true
                }
            }
            $osCopies.Add($rec)
        }
        if ($osChanged) {
            $Context.OsStore = Save-WtStore -Store $Context.OsStore -Items $osCopies.ToArray()
            $Context.OsRaw = @($Context.OsStore.Items)
            $Context.OsStamp = Get-WtStoreStamp 'infra/os'
            Rebuild-WtInfraOsIndex $Context
        }
        if ($Table -eq 'locations') {
            $targetRacksByName = @{}
            foreach ($rk in @($Context.Lookups.racks)) {
                if ([string](Get-WtField $rk 'locationId') -ceq $ReplaceWithId) {
                    $targetRacksByName[([string]$rk.name).ToLowerInvariant()] = [string]$rk.id
                }
            }
            $dupRackMap = @{}
            $keptRacks = [Collections.Generic.List[object]]::new()
            foreach ($rk in @($Context.Lookups.racks)) {
                if ([string](Get-WtField $rk 'locationId') -ceq $Id) {
                    $rnKey = ([string]$rk.name).ToLowerInvariant()
                    if ($targetRacksByName.ContainsKey($rnKey)) {
                        $dupRackMap[[string]$rk.id] = $targetRacksByName[$rnKey]
                        continue
                    }
                    Set-WtField $rk 'locationId' $ReplaceWithId
                    $targetRacksByName[$rnKey] = [string]$rk.id
                }
                $keptRacks.Add($rk)
            }
            if ($dupRackMap.Count -gt 0) {
                Set-WtField $Context.Lookups 'racks' $keptRacks.ToArray()
                $hwRackChanged = $false
                $hwRackCopies = [Collections.Generic.List[object]]::new()
                foreach ($raw in @($Context.HwRaw)) {
                    $rec = $raw
                    if ((Test-WtRecordObject $raw) -and -not (Test-WtDeleted $raw)) {
                        $rid = [string](Get-WtField $raw 'rackId')
                        if ($rid -and $dupRackMap.ContainsKey($rid)) {
                            $rec = Copy-WtItem $raw
                            Set-WtField $rec 'rackId' $dupRackMap[$rid]
                            Set-WtItemEdited $rec $at
                            $hwRackChanged = $true
                        }
                    }
                    $hwRackCopies.Add($rec)
                }
                if ($hwRackChanged) {
                    $Context.HwStore = Save-WtStore -Store $Context.HwStore -Items $hwRackCopies.ToArray()
                    $Context.HwRaw = @($Context.HwStore.Items)
                    $Context.HwStamp = Get-WtStoreStamp 'infra/hw'
                    Rebuild-WtInfraHwIndex $Context
                }
            }
        } elseif ($Table -eq 'platforms') {
            $targetClsByName = @{}
            foreach ($cl in @($Context.Lookups.clusters)) {
                if ([string](Get-WtField $cl 'platformId') -ceq $ReplaceWithId) {
                    $targetClsByName[([string]$cl.name).ToLowerInvariant()] = [string]$cl.id
                }
            }
            $dupClMap = @{}
            $keptCls = [Collections.Generic.List[object]]::new()
            foreach ($cl in @($Context.Lookups.clusters)) {
                if ([string](Get-WtField $cl 'platformId') -ceq $Id) {
                    $cnKey = ([string]$cl.name).ToLowerInvariant()
                    if ($targetClsByName.ContainsKey($cnKey)) {
                        $dupClMap[[string]$cl.id] = $targetClsByName[$cnKey]
                        continue
                    }
                    Set-WtField $cl 'platformId' $ReplaceWithId
                    $targetClsByName[$cnKey] = [string]$cl.id
                }
                $keptCls.Add($cl)
            }
            if ($dupClMap.Count -gt 0) {
                Set-WtField $Context.Lookups 'clusters' $keptCls.ToArray()
                $osClChanged = $false
                $osClCopies = [Collections.Generic.List[object]]::new()
                foreach ($raw in @($Context.OsRaw)) {
                    $rec = $raw
                    if ((Test-WtRecordObject $raw) -and -not (Test-WtDeleted $raw)) {
                        $v = Get-WtField $raw 'vmSpec'
                        $cid = if ($v) { [string](Get-WtField $v 'clusterId') } else { '' }
                        if ($cid -and $dupClMap.ContainsKey($cid)) {
                            $rec = Copy-WtItem $raw
                            Set-WtField $rec.vmSpec 'clusterId' $dupClMap[$cid]
                            Set-WtItemEdited $rec $at
                            $osClChanged = $true
                        }
                    }
                    $osClCopies.Add($rec)
                }
                if ($osClChanged) {
                    $Context.OsStore = Save-WtStore -Store $Context.OsStore -Items $osClCopies.ToArray()
                    $Context.OsRaw = @($Context.OsStore.Items)
                    $Context.OsStamp = Get-WtStoreStamp 'infra/os'
                    Rebuild-WtInfraOsIndex $Context
                }
            }
        }
    }

    $remaining = @($Context.Lookups.$Table | Where-Object { [string]$_.id -cne $Id })
    Set-WtField $Context.Lookups $Table $remaining
    Save-WtInfraLookupsStore $Context

    # 랙 삭제/치환 시 상면도(infra/floor)에 배치된 랙 참조도 정합성을 맞춘다.
    if ($Table -eq 'racks') {
        Initialize-WtInfraFloor $Context
        if (-not $Context.FloorError) {
            foreach ($flPlan in @($Context.FloorItems)) {
                $flItems = @((Get-WtField $flPlan 'items'))
                $flTouched = $false
                $keptFl = [Collections.Generic.List[object]]::new()
                $hasRep = $false
                if ($ReplaceWithId) {
                    foreach ($fi in $flItems) {
                        if ([string](Get-WtField $fi 'kind') -ceq 'rack' -and [string](Get-WtField $fi 'rackId') -ceq $ReplaceWithId) { $hasRep = $true; break }
                    }
                }
                foreach ($fi in $flItems) {
                    if ([string](Get-WtField $fi 'kind') -ceq 'rack' -and [string](Get-WtField $fi 'rackId') -ceq $Id) {
                        $flTouched = $true
                        if ($ReplaceWithId -and -not $hasRep) {
                            $fiCopy = Copy-WtItem $fi
                            Set-WtField $fiCopy 'rackId' $ReplaceWithId
                            Set-WtField $fiCopy 'label' (Get-WtInfraLookupName $Context 'racks' $ReplaceWithId)
                            $keptFl.Add($fiCopy)
                            $hasRep = $true
                        }
                        continue
                    }
                    $keptFl.Add($fi)
                }
                if ($flTouched) {
                    $planCopy = Copy-WtItem $flPlan
                    Set-WtField $planCopy 'items' $keptFl.ToArray()
                    [void](Save-WtInfraFloorPlan -Context $Context -Plan $planCopy)
                }
            }
        }
    }
    [pscustomobject]@{ Ok = $true; RefCount = $refs; Message = '' }
}

# ---- HW 레코드 · 계산 · 저장
function New-WtInfraHwRecord {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$Category = '서버',
        [string]$ModelId = '',
        [string]$Name = ''
    )
    $model = if ($ModelId -and $Context.Catalog.ModelsById.ContainsKey($ModelId)) { $Context.Catalog.ModelsById[$ModelId] } else { $null }
    if ($model) { $Category = [string]$model.category }
    $at = Get-WtStamp
    $defaultLoc = if (@($Context.Lookups.locations).Count) { [string]$Context.Lookups.locations[0].id } else { '' }
    $defaultRack = if (@($Context.Lookups.racks).Count) { [string]$Context.Lookups.racks[0].id } else { '' }
    $defaultOwner = if (@($Context.Lookups.owners).Count) { [string]$Context.Lookups.owners[0].id } else { '' }
    $defaultStatus = if (@($Context.Lookups.statuses).Count) { [string]$Context.Lookups.statuses[0].id } else { 'st-op' }

    $slots = @()
    if ($model -and @((Get-WtField $model 'slotPreset')).Count) {
        $slots = @(foreach ($sp in @($model.slotPreset)) {
            [pscustomobject][ordered]@{ slot = [string]$sp.name; minCpu = [int]$sp.minCpu; partId = ''; note = '' }
        })
    }
    $bays = @()
    $bayPreset = if ($model) { Get-WtField $model 'bayPreset' } else { $null }
    if ($bayPreset -and [int]$bayPreset.count -gt 0) {
        $bays = @(for ($bi = 1; $bi -le [int]$bayPreset.count; $bi++) {
            [pscustomobject][ordered]@{ bay = $bi; partId = '' }
        })
    }

    $mountSide = if ($model -and [string](Get-WtField $model 'defaultMount')) { [string]$model.defaultMount } else { '앞뒤 전체' }
    $psuQty = if ($model) { [int](Get-WtField $model 'psuCount') } else { 2 }
    $psuRed = if ($model -and [string](Get-WtField $model 'psuRedundancy')) { [string]$model.psuRedundancy } else { '1+1' }
    $cpuQty = if ($model -and [int]$model.maxCpu -gt 0) { [Math]::Min(2, [int]$model.maxCpu) } else { 0 }

    [pscustomobject][ordered]@{
        id = 'hw-' + (New-WtId)
        created = $at; updated = $at; rev = 0; deleted = $null
        name = $Name
        statusId = $defaultStatus
        category = $Category
        modelId = $ModelId
        locationId = $defaultLoc
        rackId = $defaultRack
        uStart = 1
        mountSide = $mountSide
        ownerId = $defaultOwner
        companyId = ''
        businessId = ''
        assetNo = ''
        serial = ''
        mgmtIp = ''
        systemGroup = ''
        chainNo = ''
        compute = [pscustomobject][ordered]@{
            cpuPartId = ''; cpuQty = $cpuQty
            ramPartId = ''; ramQty = 0
            gpuPartId = ''; gpuQty = 0
        }
        slots = $slots
        bays = $bays
        raids = @()
        storage = [pscustomobject][ordered]@{
            controllerCount = 2; usableTB = ''; poolSummary = ''
        }
        network = [pscustomobject][ordered]@{
            optics = @()
            sanFabric = ''
            activeLicensePorts = ''
        }
        pdu = [pscustomobject][ordered]@{
            feed = 'A계통'; amp = ''; pduType = ''; outletSummary = ''
        }
        power = [pscustomobject][ordered]@{
            psuPartId = ''; psuQty = $psuQty; redundancy = $psuRed; measuredW = ''
        }
        firmware = [pscustomobject][ordered]@{
            bios = ''; bmc = ''; raid = ''; nic = ''; other = ''
        }
        maintenance = [pscustomobject][ordered]@{
            introducedDate = ''; warrantyEnd = ''; maintainerId = ''; maStart = ''; maEnd = ''; maContract = ''
            eosConfirmed = ''; eoslConfirmed = ''
        }
        note = ''
    }
}

function Apply-WtInfraModelToHwDraft($Context, $Draft, [string]$ModelId) {
    Set-WtField $Draft 'modelId' $ModelId
    if (-not $ModelId -or -not $Context.Catalog.ModelsById.ContainsKey($ModelId)) { return }
    $model = $Context.Catalog.ModelsById[$ModelId]
    Set-WtField $Draft 'category' ([string]$model.category)
    if ([string](Get-WtField $model 'defaultMount')) { Set-WtField $Draft 'mountSide' ([string]$model.defaultMount) }

    # 기존 슬롯 장착 매핑 보존
    $oldSlots = @{}
    foreach ($s in @((Get-WtField $Draft 'slots'))) {
        if ($s -and [string]$s.slot) { $oldSlots[[string]$s.slot] = $s }
    }
    $newSlots = @(foreach ($sp in @((Get-WtField $model 'slotPreset'))) {
        $prev = $oldSlots[[string]$sp.name]
        [pscustomobject][ordered]@{
            slot = [string]$sp.name
            minCpu = [int]$sp.minCpu
            partId = if ($prev) { [string]$prev.partId } else { '' }
            note = if ($prev) { [string]$prev.note } else { '' }
        }
    })
    Set-WtField $Draft 'slots' $newSlots

    # 기존 베이 장착 매핑 보존
    $oldBays = @{}
    foreach ($b in @((Get-WtField $Draft 'bays'))) {
        if ($b) { $oldBays[[int]$b.bay] = [string]$b.partId }
    }
    $bp = Get-WtField $model 'bayPreset'
    $maxBays = if ($bp -and [int]$bp.count -gt 0) { [int]$bp.count } else { 0 }
    $newBays = if ($maxBays -gt 0) {
        @(for ($bi = 1; $bi -le $maxBays; $bi++) {
            [pscustomobject][ordered]@{ bay = $bi; partId = $(if ($oldBays.ContainsKey($bi)) { $oldBays[$bi] } else { '' }) }
        })
    } else { @() }
    Set-WtField $Draft 'bays' $newBays

    # 베이 수가 줄어든 모델로 바꿀 때 RAID의 범위 초과 베이 번호를 정리하고 빈 껍데기는 제거한다.
    if ($maxBays -eq 0) {
        Set-WtField $Draft 'raids' @()
    } else {
        $prunedRaids = [Collections.Generic.List[object]]::new()
        foreach ($r in @((Get-WtField $Draft 'raids'))) {
            $rc = Copy-WtItem $r
            $hadAnyBay = ([string](Get-WtField $rc 'bays') -ne '') -or ([string](Get-WtField $rc 'spareBays') -ne '')
            foreach ($bField in 'bays', 'spareBays') {
                $rawSpec = [string](Get-WtField $rc $bField)
                if (-not $rawSpec) { continue }
                $validNums = [Collections.Generic.SortedSet[int]]::new()
                foreach ($seg in ($rawSpec -split ',')) {
                    $st = $seg.Trim()
                    if ($st -match '^(\d+)\s*-\s*(\d+)$') {
                        $lo = [int]$Matches[1]; $hi = [Math]::Min($maxBays, [int]$Matches[2])
                        for ($n = $lo; $n -le $hi; $n++) { if ($n -ge 1) { [void]$validNums.Add($n) } }
                    } elseif ($st -match '^\d+$') {
                        $n = [int]$st
                        if ($n -ge 1 -and $n -le $maxBays) { [void]$validNums.Add($n) }
                    }
                }
                Set-WtField $rc $bField (($validNums | ForEach-Object { [string]$_ }) -join ',')
            }
            $hasValidBay = ([string](Get-WtField $rc 'bays') -ne '') -or ([string](Get-WtField $rc 'spareBays') -ne '')
            if ($hadAnyBay -and -not $hasValidBay) { continue }
            $prunedRaids.Add($rc)
        }
        Set-WtField $Draft 'raids' $prunedRaids.ToArray()
    }

    $comp = Get-WtField $Draft 'compute'
    if ($comp) {
        $maxCpu = [int](Get-WtField $model 'maxCpu')
        $mCat = [string](Get-WtField $model 'category')
        if ($maxCpu -le 0 -or $mCat -notin '서버', 'GPU 서버') {
            Set-WtField $comp 'cpuPartId' ''; Set-WtField $comp 'cpuQty' 0
            Set-WtField $comp 'ramPartId' ''; Set-WtField $comp 'ramQty' 0
            Set-WtField $comp 'gpuPartId' ''; Set-WtField $comp 'gpuQty' 0
        } else {
            if ([int]$comp.cpuQty -gt $maxCpu) { Set-WtField $comp 'cpuQty' $maxCpu }
            elseif ([int]$comp.cpuQty -lt 1) { Set-WtField $comp 'cpuQty' 1 }
            if ($mCat -cne 'GPU 서버') {
                Set-WtField $comp 'gpuPartId' ''; Set-WtField $comp 'gpuQty' 0
            }
        }
    }
    $pwr = Get-WtField $Draft 'power'
    if ($pwr) {
        Set-WtField $pwr 'psuQty' ([int](Get-WtField $model 'psuCount'))
        if ([string](Get-WtField $model 'psuRedundancy')) { Set-WtField $pwr 'redundancy' ([string]$model.psuRedundancy) }
    }
}

# 관리 IP 목록: 대표(mgmtIp, mgmtRole) 뒤에 추가 IP(extraMgmtIps). 빈 IP는 뺀다
function Get-WtInfraMgmtIps($Hw) {
    $list = [Collections.Generic.List[object]]::new()
    $ip = [string](Get-WtField $Hw 'mgmtIp')
    if ($ip) { $list.Add([pscustomobject]@{ Role = [string](Get-WtField $Hw 'mgmtRole'); Ip = $ip }) }
    foreach ($x in @((Get-WtField $Hw 'extraMgmtIps'))) {
        if ($x -and [string]$x.ip) { $list.Add([pscustomobject]@{ Role = [string]$x.role; Ip = [string]$x.ip }) }
    }
    $list.ToArray()
}

# 내보내기 한 칸: 하나면 IP만(예전과 같음), 여럿이면 'IP (역할)'을 쉼표로 잇는다
function Format-WtInfraMgmtIps($Hw) {
    $ips = @(Get-WtInfraMgmtIps $Hw)
    if ($ips.Count -le 1) { return $(if ($ips.Count) { $ips[0].Ip } else { '' }) }
    @($ips | ForEach-Object { if ($_.Role) { "$($_.Ip) ($($_.Role))" } else { $_.Ip } }) -join ', '
}

function Get-WtInfraHwSizeU($Context, $Hw) {
    $mid = [string](Get-WtField $Hw 'modelId')
    if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) {
        return [int](Get-WtField $Context.Catalog.ModelsById[$mid] 'sizeU')
    }
    0
}

function Get-WtInfraHwSlotStates($Context, $Hw, [switch]$InstalledOnly) {
    $comp = Get-WtField $Hw 'compute'
    $cpuQty = if ($comp) { [int](Get-WtField $comp 'cpuQty') } else { 0 }
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $presetMap = @{}
    if ($model) {
        foreach ($sp in @((Get-WtField $model 'slotPreset'))) { $presetMap[[string]$sp.name] = [int]$sp.minCpu }
    }
    $res = [Collections.Generic.List[object]]::new()
    foreach ($sl in @((Get-WtField $Hw 'slots'))) {
        $pidVal = [string](Get-WtField $sl 'partId')
        if ($InstalledOnly -and !$pidVal) { continue }
        $sname = [string]$sl.slot
        $reqCpu = if ($presetMap.ContainsKey($sname)) { $presetMap[$sname] } else { [int](Get-WtField $sl 'minCpu') }
        $enabled = ($reqCpu -le 0) -or ($cpuQty -ge $reqCpu)
        $part = $null
        if ($pidVal -and $Context.Catalog.PartsById.ContainsKey($pidVal)) { $part = $Context.Catalog.PartsById[$pidVal] }
        $ports = if ($part) { @((Get-WtField $part 'ports')) -join ', ' } else { '' }
        $res.Add([pscustomobject][ordered]@{
            Slot = $sname
            MinCpu = $reqCpu
            Enabled = $enabled
            PartId = $pidVal
            PartName = if ($part) { Get-WtInfraPartLabel $part } else { '' }
            Ports = $ports
            Note = [string](Get-WtField $sl 'note')
        })
    }
    $res.ToArray()
}

function Get-WtInfraHwHotSpareBays($Hw) {
    $set = [Collections.Generic.HashSet[int]]::new()
    foreach ($r in @((Get-WtField $Hw 'raids'))) {
        $txt = [string](Get-WtField $r 'spareBays')
        foreach ($m in [regex]::Matches($txt, '\d+')) { [void]$set.Add([int]$m.Value) }
    }
    , $set
}

function Get-WtInfraHwPower($Context, $Hw) {
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $partsById = $Context.Catalog.PartsById

    $chassisW = if ($model) { [int](Get-WtField $model 'chassisBaseW') } else { 0 }
    $dc = $chassisW
    $breakdown = [Collections.Generic.List[object]]::new()
    if ($chassisW -gt 0) { $breakdown.Add([pscustomobject]@{ Item = '섀시 기본'; Qty = 1; UnitW = $chassisW; TotalW = $chassisW }) }

    $hwCat = [string](Get-WtField $Hw 'category')
    $comp = Get-WtField $Hw 'compute'
    if ($comp -and $hwCat -in '서버', 'GPU 서버') {
        $compPairs = @(
            @{ IdKey = 'cpuPartId'; QtyKey = 'cpuQty'; Label = 'CPU' }
            @{ IdKey = 'ramPartId'; QtyKey = 'ramQty'; Label = 'RAM' }
        )
        if ($hwCat -ceq 'GPU 서버') {
            $compPairs += @{ IdKey = 'gpuPartId'; QtyKey = 'gpuQty'; Label = 'GPU' }
        }
        foreach ($pair in $compPairs) {
            $pidVal = [string](Get-WtField $comp $pair.IdKey)
            $qty = [int](Get-WtField $comp $pair.QtyKey)
            if ($pidVal -and $qty -gt 0 -and $partsById.ContainsKey($pidVal)) {
                $uw = [int](Get-WtField $partsById[$pidVal] 'powerW')
                $tw = $uw * $qty
                $dc += $tw
                $breakdown.Add([pscustomobject]@{ Item = "$($pair.Label): $(Get-WtInfraPartLabel $partsById[$pidVal])"; Qty = $qty; UnitW = $uw; TotalW = $tw })
            }
        }
    }

    $slotW = 0; $slotCount = 0
    foreach ($sl in @(Get-WtInfraHwSlotStates $Context $Hw -InstalledOnly)) {
        if ($sl.Enabled -and $sl.PartId -and $partsById.ContainsKey($sl.PartId)) {
            $uw = [int](Get-WtField $partsById[$sl.PartId] 'powerW')
            $slotW += $uw; $slotCount++
        }
    }
    if ($slotW -gt 0) { $dc += $slotW; $breakdown.Add([pscustomobject]@{ Item = '슬롯 카드 합계'; Qty = $slotCount; UnitW = 0; TotalW = $slotW }) }

    $diskW = 0; $diskCount = 0
    foreach ($b in @((Get-WtField $Hw 'bays'))) {
        $pidVal = [string](Get-WtField $b 'partId')
        if ($pidVal -and $partsById.ContainsKey($pidVal)) {
            $diskW += [int](Get-WtField $partsById[$pidVal] 'powerW'); $diskCount++
        }
    }
    if ($diskW -gt 0) { $dc += $diskW; $breakdown.Add([pscustomobject]@{ Item = '디스크 합계'; Qty = $diskCount; UnitW = 0; TotalW = $diskW }) }

    $acEst = if ($dc -gt 0) { [int][Math]::Round($dc / 0.90) } else { 0 }
    $pwr = Get-WtField $Hw 'power'
    $psuPartId = if ($pwr) { [string](Get-WtField $pwr 'psuPartId') } else { '' }
    $psuQty = if ($pwr) { [int](Get-WtField $pwr 'psuQty') } else { 0 }
    $red = if ($pwr) { [string](Get-WtField $pwr 'redundancy') } else { '1+1' }
    $psuRatedW = if ($psuPartId -and $partsById.ContainsKey($psuPartId)) { [int](Get-WtField $partsById[$psuPartId] 'ratedW') } else { 0 }

    $activePsus = if ($psuQty -le 0) {
        0
    } else {
        switch ($red) {
            '1+1' { if ($psuQty -lt 2) { 0 } else { [int][Math]::Floor($psuQty / 2) } }
            '2+2' { if ($psuQty -lt 2) { 0 } else { [int][Math]::Floor($psuQty / 2) } }
            '6+6' { if ($psuQty -lt 2) { 0 } else { [int][Math]::Floor($psuQty / 2) } }
            '3+1' { if ($psuQty -lt 2) { 0 } else { $psuQty - 1 } }
            'N+1' { if ($psuQty -lt 2) { 0 } else { $psuQty - 1 } }
            default { $psuQty }
        }
    }
    $safeLimitW = $psuRatedW * $activePsus

    $measuredRaw = if ($pwr) { [string](Get-WtField $pwr 'measuredW') } else { '' }
    $measuredNum = 0
    $hasMeasured = [int]::TryParse($measuredRaw.Trim(), [ref]$measuredNum) -and $measuredNum -gt 0
    $effectiveW = if ($hasMeasured) { $measuredNum } else { $acEst }

    [pscustomobject][ordered]@{
        DcW = $dc
        AcEstW = $acEst
        MeasuredW = if ($hasMeasured) { $measuredNum } else { $null }
        EffectiveW = $effectiveW
        PsuRatedW = $psuRatedW
        PsuQty = $psuQty
        Redundancy = $red
        SafeLimitW = $safeLimitW
        OverLimit = ($safeLimitW -gt 0 -and $effectiveW -gt $safeLimitW)
        Breakdown = $breakdown.ToArray()
    }
}

function Get-WtInfraRecordSignature($Record) {
    if ($null -eq $Record) { return '' }
    ConvertTo-Json -InputObject $Record -Depth 20 -Compress
}

# 저장할 한 행만 교체한다. 모르는 행과 원래 순서는 그대로 둔다.
function Copy-WtInfraRows([object[]]$Rows, $Value, [string]$Id, [string]$Key='id') {
    for ($i=0; $i -lt $Rows.Count; $i++) {
        if ((Test-WtRecordObject $Rows[$i]) -and [string](Get-WtField $Rows[$i] $Key) -ceq $Id) { break }
    }
    $result=[object[]]::new([Math]::Max($Rows.Count,$i+1))
    if ($Rows.Count) { [array]::Copy($Rows,$result,$Rows.Count) }
    $result[$i]=$Value
    ,$result
}

function Save-WtInfraRecordCore {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        [Parameter(Mandatory)]$Draft,
        $Before = $null
    )
    $storeName = "infra/$Kind"
    $storeProp = if ($Kind -eq 'hw') { 'HwStore' } else { 'OsStore' }
    $stampProp = if ($Kind -eq 'hw') { 'HwStamp' } else { 'OsStamp' }
    $rawProp = if ($Kind -eq 'hw') { 'HwRaw' } else { 'OsRaw' }
    $errProp = if ($Kind -eq 'hw') { 'HwError' } else { 'OsError' }

    if ($Context.$storeProp.State -eq 'error') {
        throw "$storeName 저장소를 읽지 못해 저장할 수 없습니다: $($Context.$errProp)"
    }

    $idVal = [string](Get-WtField $Draft 'id')
    if (-not $idVal) {
        $idVal = "${Kind}-" + (New-WtId)
        Set-WtField $Draft 'id' $idVal
    }
    $at = Get-WtStamp
    $toSave = Copy-WtItem $Draft
    if (-not [string](Get-WtField $toSave 'created')) { Set-WtField $toSave 'created' $at }
    Set-WtItemEdited $toSave $at

    # 외부 변경 또는 같은 세션 내 치환으로 최신본이 $Before와 달라졌으면 덮어쓰지 않고 충돌을 알린다.
    # 충돌 예외 시 Context 내부 상태가 반만 갱신되지 않도록 지역 변수에서 먼저 검사한다.
    $workStore = $Context.$storeProp
    $workRaw = @($Context.$rawProp)
    $nowStamp = Get-WtStoreStamp $storeName
    if ($nowStamp -cne $Context.$stampProp) {
        $reopened = Open-WtStore $storeName 1
        if ($reopened.State -eq 'error') {
            $Context.$storeProp = $reopened
            $Context.$errProp = [string]$reopened.Error
            throw "$storeName 파일이 외부에서 손상되어 저장할 수 없습니다: $($reopened.Error)"
        }
        $workStore = $reopened
        $workRaw = if ($reopened.State -eq 'ok') { @($reopened.Items) } else { @() }
    }
    if ($null -ne $Before) {
        $diskRec = $null
        foreach ($x in $workRaw) {
            if ((Test-WtRecordObject $x) -and [string](Get-WtField $x 'id') -ceq $idVal) { $diskRec = $x; break }
        }
        if ($null -eq $diskRec -or (Get-WtInfraRecordSignature $diskRec) -cne (Get-WtInfraRecordSignature $Before)) {
            throw "다른 곳에서 같은 항목('$idVal')을 먼저 수정했습니다. 새로고침 후 다시 확인하세요."
        }
    }

    $nextArr=Copy-WtInfraRows $workRaw $toSave $idVal
    $newHandle = Save-WtStore -Store $workStore -Items $nextArr
    $Context.$storeProp = $newHandle
    $Context.$rawProp = @($newHandle.Items)
    $Context.$stampProp = Get-WtStoreStamp $storeName
    if ($Kind -eq 'hw') { Rebuild-WtInfraHwIndex $Context } else { Rebuild-WtInfraOsIndex $Context }
    $toSave
}

function Save-WtInfraHwRecord {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Draft, $Before = $null)
    if ([string]::IsNullOrWhiteSpace([string](Get-WtField $Draft 'name'))) { throw '장비명을 입력하세요.' }
    Save-WtInfraRecordCore -Context $Context -Kind 'hw' -Draft $Draft -Before $Before
}

function Remove-WtInfraHwRecord {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)][string]$Id)
    Initialize-WtInfraOs $Context
    $target = $Context.HwById[$Id]
    if (-not $target) { throw '삭제할 장비를 찾지 못했습니다.' }
    $copy = Copy-WtItem $target
    Set-WtField $copy 'deleted' (Get-WtStamp)
    [void](Save-WtInfraRecordCore -Context $Context -Kind 'hw' -Draft $copy -Before $target)
}

# ---- OS / VM 레코드 · 집계 · 저장
function New-WtInfraOsRecord {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$HostType = '물리 OS',
        [string]$Hostname = ''
    )
    $at = Get-WtStamp
    $defaultStatus = if (@($Context.Lookups.statuses).Count) { [string]$Context.Lookups.statuses[0].id } else { 'st-op' }
    $defaultOwner = if (@($Context.Lookups.owners).Count) { [string]$Context.Lookups.owners[0].id } else { '' }

    [pscustomobject][ordered]@{
        id = 'os-' + (New-WtId)
        created = $at; updated = $at; rev = 0; deleted = $null
        hostname = $Hostname
        statusId = $defaultStatus
        hostType = $HostType
        hwId = ''
        osCatalogId = ''
        arch = 'x86_64'
        kernel = ''
        companyId = ''
        businessId = ''
        ownerId = $defaultOwner
        role = ''
        vmSpec = [pscustomobject][ordered]@{
            platformId = ''; clusterId = ''; hostOsId = ''
            vcpu = 0; vramGB = 0; vdiskGB = 0; datastoreId = ''; vmTools = ''
        }
        networks = @()
        mounts = @()
        swList = @()
        license = [pscustomobject][ordered]@{
            licType = ''; licKey = ''; qty = ''; eosConfirmed = ''; eoslConfirmed = ''
        }
        note = ''
    }
}

function Get-WtInfraHypervisorSummary($Context, [string]$HostOsId) {
    $vms = if ($Context.VmsByHostId.ContainsKey($HostOsId)) { @($Context.VmsByHostId[$HostOsId]) } else { @() }
    $vcpuSum = 0; $vramSum = 0
    foreach ($vm in $vms) {
        $vs = Get-WtField $vm 'vmSpec'
        if ($vs) {
            $vcpuSum += [int](Get-WtField $vs 'vcpu')
            $vramSum += [int](Get-WtField $vs 'vramGB')
        }
    }
    $physCores = 0; $physRamGB = 0
    $hostOs = $Context.OsById[$HostOsId]
    if ($hostOs) {
        $hwid = [string](Get-WtField $hostOs 'hwId')
        if ($hwid -and $Context.HwById.ContainsKey($hwid)) {
            $hw = $Context.HwById[$hwid]
            $comp = Get-WtField $hw 'compute'
            if ($comp) {
                $cpuId = [string](Get-WtField $comp 'cpuPartId')
                if ($cpuId -and $Context.Catalog.PartsById.ContainsKey($cpuId)) {
                    $physCores = [int](Get-WtField $Context.Catalog.PartsById[$cpuId] 'cores') * [int](Get-WtField $comp 'cpuQty')
                }
                $ramId = [string](Get-WtField $comp 'ramPartId')
                if ($ramId -and $Context.Catalog.PartsById.ContainsKey($ramId)) {
                    $physRamGB = [int](Get-WtField $Context.Catalog.PartsById[$ramId] 'capacityGB') * [int](Get-WtField $comp 'ramQty')
                }
            }
        }
    }
    [pscustomobject][ordered]@{
        VmCount = $vms.Count
        Vms = $vms
        VcpuTotal = $vcpuSum
        VramTotalGB = $vramSum
        PhysCores = $physCores
        PhysRamGB = $physRamGB
        VcpuRatio = if ($physCores -gt 0) { [Math]::Round($vcpuSum / $physCores, 2) } else { 0 }
        VramPct = if ($physRamGB -gt 0) { [Math]::Round(($vramSum / $physRamGB) * 100, 1) } else { 0 }
    }
}

function Get-WtInfraDynamicKernels($Context, [string]$OsCatalogId = '') {
    $family = ''
    if ($OsCatalogId -and $Context.Catalog.OsById.ContainsKey($OsCatalogId)) {
        $family = [string](Get-WtField $Context.Catalog.OsById[$OsCatalogId] 'family')
    }
    $freq = @{}
    foreach ($os in $Context.OsItems) {
        $k = ([string](Get-WtField $os 'kernel')).Trim()
        if (-not $k) { continue }
        if ($family) {
            $cid = [string](Get-WtField $os 'osCatalogId')
            $fam = if ($cid -and $Context.Catalog.OsById.ContainsKey($cid)) { [string](Get-WtField $Context.Catalog.OsById[$cid] 'family') } else { '' }
            if ($fam -and $fam -cne $family) { continue }
        }
        if ($freq.ContainsKey($k)) { $freq[$k]++ } else { $freq[$k] = 1 }
    }
    @($freq.GetEnumerator() | Sort-Object -Property @{ Expression = { $_.Value }; Descending = $true }, @{ Expression = { $_.Key }; Ascending = $true } | ForEach-Object { $_.Key })
}

function Find-WtInfraDuplicateIps($Context, [string]$Ip, [string]$ExcludeOsId = '') {
    $target = $Ip.Trim()
    if (-not $target) { return @() }
    $hits = [Collections.Generic.List[string]]::new()
    foreach ($os in $Context.OsItems) {
        if ($ExcludeOsId -and [string]$os.id -ceq $ExcludeOsId) { continue }
        foreach ($net in @((Get-WtField $os 'networks'))) {
            if (([string](Get-WtField $net 'ip')).Trim() -ieq $target) {
                $hits.Add([string]$os.hostname)
                break
            }
        }
    }
    $hits.ToArray()
}

function Save-WtInfraOsRecord {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Draft, $Before = $null)
    if ([string]::IsNullOrWhiteSpace([string](Get-WtField $Draft 'hostname'))) { throw '호스트명을 입력하세요.' }
    Save-WtInfraRecordCore -Context $Context -Kind 'os' -Draft $Draft -Before $Before
}

function Remove-WtInfraOsRecord {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)][string]$Id)
    $target = $Context.OsById[$Id]
    if (-not $target) { throw '삭제할 OS/VM을 찾지 못했습니다.' }
    $copy = Copy-WtItem $target
    Set-WtField $copy 'deleted' (Get-WtStamp)
    [void](Save-WtInfraRecordCore -Context $Context -Kind 'os' -Draft $copy -Before $target)
}

# ---- 2단계: 선번장 (infra/cables) 단일 레코드 · 충돌 검사 · O(1) 인덱스
function Get-WtInfraPortKey([string]$DevId, [string]$PortName) {
    "$($DevId.Trim())|$($PortName.Trim().ToLowerInvariant())"
}

function Rebuild-WtInfraCableIndex($Context) {
    $byId = @{}
    $byDev = @{}
    $portIdx = @{}
    $active = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Context.CablesRaw)) {
        if (-not (Test-WtRecordObject $entry)) { continue }
        if (Test-WtDeleted $entry) { continue }
        $cid = [string](Get-WtField $entry 'id')
        if (-not $cid) { continue }
        $byId[$cid] = $entry
        $active.Add($entry)

        $aId = [string](Get-WtField $entry 'aDevId')
        $aP = ([string](Get-WtField $entry 'aPort')).Trim()
        $bId = [string](Get-WtField $entry 'bDevId')
        $bP = ([string](Get-WtField $entry 'bPort')).Trim()

        if ($aId) {
            if (-not $byDev.ContainsKey($aId)) { $byDev[$aId] = [Collections.Generic.List[object]]::new() }
            $byDev[$aId].Add($entry)
            if ($aP) { $portIdx[(Get-WtInfraPortKey $aId $aP)] = $entry }
        }
        if ($bId) {
            if ($bId -cne $aId) {
                if (-not $byDev.ContainsKey($bId)) { $byDev[$bId] = [Collections.Generic.List[object]]::new() }
                $byDev[$bId].Add($entry)
            }
            if ($bP) { $portIdx[(Get-WtInfraPortKey $bId $bP)] = $entry }
        }
    }
    $devMap = @{}
    foreach ($dk in $byDev.Keys) { $devMap[$dk] = $byDev[$dk].ToArray() }
    $Context.CablesById = $byId
    $Context.CablesItems = $active.ToArray()
    $Context.CablesByDevId = $devMap
    $Context.CablePortIndex = $portIdx
}

function Initialize-WtInfraCables($Context, [switch]$Force) {
    Initialize-WtInfraHw $Context -Force:$Force
    $stampBefore = Get-WtStoreStamp 'infra/cables'
    if ($Context.CablesLoaded -and !$Force -and $stampBefore -ceq $Context.CablesStamp) { return }
    $st = Open-WtStore 'infra/cables' 1
    $Context.CablesStore = $st
    $Context.CablesError = if ($st.State -eq 'error') { [string]$st.Error } else { '' }
    $Context.CablesRaw = if ($st.State -eq 'ok') { @($st.Items) } else { @() }
    $Context.CablesStamp = $stampBefore
    Rebuild-WtInfraCableIndex $Context
    $Context.CablesLoaded = $true
}

function New-WtInfraCableRecord {
    param(
        [string]$ADevId = '',
        [string]$APort = '',
        [string]$BDevId = '',
        [string]$BPort = '',
        [string]$Use = '서비스',
        [string]$Label = '',
        [string]$Media = '',
        [string]$Note = ''
    )
    $at = Get-WtStamp
    [pscustomobject][ordered]@{
        id = 'cb-' + (New-WtId)
        created = $at; updated = $at; rev = 0; deleted = $null
        label = $Label
        use = if ($Use) { $Use } else { '서비스' }
        media = $Media
        aDevId = $ADevId
        aPort = $APort
        bDevId = $BDevId
        bPort = $BPort
        note = $Note
    }
}

function Get-WtInfraDeviceCables($Context, [string]$DevId, [switch]$FromIndex) {
    if (-not $DevId) { return @() }
    if (!$FromIndex -or !$Context.CablesLoaded) { Initialize-WtInfraCables $Context }
    $rawList = if ($Context.CablesByDevId.ContainsKey($DevId)) { @($Context.CablesByDevId[$DevId]) } else { @() }
    $out = [Collections.Generic.List[object]]::new()
    foreach ($cb in $rawList) {
        $aId = [string](Get-WtField $cb 'aDevId')
        $bId = [string](Get-WtField $cb 'bDevId')
        $aP = [string](Get-WtField $cb 'aPort')
        $bP = [string](Get-WtField $cb 'bPort')
        if ($aId -ceq $DevId) {
            $peer = if ($bId -and $Context.HwById.ContainsKey($bId)) { $Context.HwById[$bId] } else { $null }
            $out.Add([pscustomobject][ordered]@{
                Cable = $cb; Id = [string]$cb.id; Label = [string]$cb.label; Use = [string]$cb.use; Media = [string]$cb.media
                MyPort = $aP; PeerDevId = $bId; PeerDevName = $(if ($peer) { [string]$peer.name } else { $bId })
                PeerPort = $bP; Note = [string]$cb.note; End = 'A'
            })
        }
        if ($bId -ceq $DevId) {
            $peer = if ($aId -and $Context.HwById.ContainsKey($aId)) { $Context.HwById[$aId] } else { $null }
            $out.Add([pscustomobject][ordered]@{
                Cable = $cb; Id = [string]$cb.id; Label = [string]$cb.label; Use = [string]$cb.use; Media = [string]$cb.media
                MyPort = $bP; PeerDevId = $aId; PeerDevName = $(if ($peer) { [string]$peer.name } else { $aId })
                PeerPort = $aP; Note = [string]$cb.note; End = 'B'
            })
        }
    }
    $out.ToArray()
}

function Test-WtInfraCableConflict {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$ADevId = '',
        [string]$APort = '',
        [string]$BDevId = '',
        [string]$BPort = '',
        [string]$ExcludeCableId = ''
    )
    Initialize-WtInfraCables $Context
    $aDev = $ADevId.Trim(); $aPt = $APort.Trim()
    $bDev = $BDevId.Trim(); $bPt = $BPort.Trim()
    if (-not $aDev -or -not $aPt) { return [pscustomobject]@{ Ok = $false; Message = '출발 장비와 출발 포트를 입력하세요.'; ConflictCable = $null } }
    if (-not $bDev -or -not $bPt) { return [pscustomobject]@{ Ok = $false; Message = '도착 장비와 도착 포트를 입력하세요.'; ConflictCable = $null } }
    if ($aDev -ceq $bDev -and $aPt -ieq $bPt) {
        return [pscustomobject]@{ Ok = $false; Message = '같은 장비의 같은 포트는 자기 자신과 연결할 수 없습니다.'; ConflictCable = $null }
    }
    foreach ($sidePair in @(@($aDev, $aPt), @($bDev, $bPt))) {
        $key = Get-WtInfraPortKey $sidePair[0] $sidePair[1]
        if ($Context.CablePortIndex.ContainsKey($key)) {
            $hit = $Context.CablePortIndex[$key]
            if (-not $ExcludeCableId -or [string]$hit.id -cne $ExcludeCableId) {
                $dName = if ($Context.HwById.ContainsKey($sidePair[0])) { [string]$Context.HwById[$sidePair[0]].name } else { $sidePair[0] }
                $cLbl = if ([string]$hit.label) { [string]$hit.label } else { [string]$hit.id }
                return [pscustomobject]@{
                    Ok = $false
                    Message = "$dName 포트 '$($sidePair[1])'에 이미 다른 케이블($cLbl)이 연결되어 있습니다."
                    ConflictCable = $hit
                }
            }
        }
    }
    [pscustomobject]@{ Ok = $true; Message = ''; ConflictCable = $null }
}

function Get-WtInfraSuggestedCableLabel($Context, [string]$ADevId, [string]$Use = '서비스') {
    Initialize-WtInfraCables $Context
    $rackCode = 'R00'
    if ($ADevId -and $Context.HwById.ContainsKey($ADevId)) {
        $rkName = Get-WtInfraLookupName $Context 'racks' ([string]$Context.HwById[$ADevId].rackId)
        if ($rkName -match '([A-Za-z0-9]+)$') { $rackCode = $Matches[1].ToUpperInvariant() }
    }
    $useCode = switch ($Use) {
        '서비스' { 'SVC' }
        '관리' { 'MGMT' }
        '백업' { 'BAK' }
        '스토리지' { 'SAN' }
        '인터커넥트' { 'IC' }
        '콘솔' { 'CON' }
        '전원' { 'PWR' }
        default { 'ETC' }
    }
    $prefix = "$rackCode-$useCode-"
    $usedNums = [Collections.Generic.HashSet[int]]::new()
    foreach ($cb in $Context.CablesItems) {
        $lbl = [string]$cb.label
        if ($lbl.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) {
            $rest = $lbl.Substring($prefix.Length)
            $numVal = 0
            if ([int]::TryParse($rest, [ref]$numVal)) { [void]$usedNums.Add($numVal) }
        }
    }
    $nextNo = 1
    while ($usedNums.Contains($nextNo)) { $nextNo++ }
    "{0}{1:D2}" -f $prefix, $nextNo
}

function Save-WtInfraCableRecord {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)]$Draft,
        $Before = $null,
        [switch]$SkipConflictCheck
    )
    Initialize-WtInfraCables $Context
    if ($Context.CablesStore.State -eq 'error') {
        throw "infra/cables 저장소를 읽지 못해 저장할 수 없습니다: $($Context.CablesError)"
    }

    $workStore = $Context.CablesStore
    $workRaw = @($Context.CablesRaw)
    $nowStamp = Get-WtStoreStamp 'infra/cables'
    if ($nowStamp -cne $Context.CablesStamp) {
        $reopened = Open-WtStore 'infra/cables' 1
        if ($reopened.State -eq 'error') {
            $Context.CablesStore = $reopened
            $Context.CablesError = [string]$reopened.Error
            throw "infra/cables 파일이 외부에서 손상되어 저장할 수 없습니다: $($reopened.Error)"
        }
        $Context.CablesStore = $reopened
        $Context.CablesRaw = if ($reopened.State -eq 'ok') { @($reopened.Items) } else { @() }
        $Context.CablesStamp = $nowStamp
        Rebuild-WtInfraCableIndex $Context
        $workStore = $reopened
        $workRaw = @($Context.CablesRaw)
    }

    $idVal = [string](Get-WtField $Draft 'id')
    if (-not $idVal) { $idVal = 'cb-' + (New-WtId); Set-WtField $Draft 'id' $idVal }

    if ($null -ne $Before) {
        $diskRec = $null
        foreach ($x in $workRaw) {
            if ((Test-WtRecordObject $x) -and [string](Get-WtField $x 'id') -ceq $idVal) { $diskRec = $x; break }
        }
        if ($null -eq $diskRec -or (Get-WtInfraRecordSignature $diskRec) -cne (Get-WtInfraRecordSignature $Before)) {
            throw "다른 곳에서 같은 케이블('$idVal')을 먼저 수정했습니다. 새로고침 후 다시 확인하세요."
        }
    }

    if (-not $SkipConflictCheck -and -not (Test-WtDeleted $Draft)) {
        $chk = Test-WtInfraCableConflict -Context $Context -ADevId ([string]$Draft.aDevId) -APort ([string]$Draft.aPort) `
            -BDevId ([string]$Draft.bDevId) -BPort ([string]$Draft.bPort) -ExcludeCableId $idVal
        if (-not $chk.Ok) { throw $chk.Message }
    }

    $at = Get-WtStamp
    $toSave = Copy-WtItem $Draft
    Set-WtField $toSave 'aPort' (([string]$toSave.aPort).Trim())
    Set-WtField $toSave 'bPort' (([string]$toSave.bPort).Trim())
    Set-WtField $toSave 'label' (([string]$toSave.label).Trim())
    if (-not [string](Get-WtField $toSave 'created')) { Set-WtField $toSave 'created' $at }
    Set-WtItemEdited $toSave $at

    $nextArr=Copy-WtInfraRows $workRaw $toSave $idVal
    $newHandle = Save-WtStore -Store $workStore -Items $nextArr
    $Context.CablesStore = $newHandle
    $Context.CablesRaw = @($newHandle.Items)
    $Context.CablesStamp = Get-WtStoreStamp 'infra/cables'
    Rebuild-WtInfraCableIndex $Context
    $toSave
}

function Remove-WtInfraCableRecord {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)][string]$Id)
    Initialize-WtInfraCables $Context
    $target = $Context.CablesById[$Id]
    if (-not $target) { throw '삭제할 케이블을 찾지 못했습니다.' }
    $copy = Copy-WtItem $target
    Set-WtField $copy 'deleted' (Get-WtStamp)
    [void](Save-WtInfraCableRecord -Context $Context -Draft $copy -Before $target -SkipConflictCheck)
}

# ---- 2단계: 전산실 60x60cm 엑세스 플로어 상면도 (infra/floor)
function Rebuild-WtInfraFloorIndex($Context) {
    $byLoc = @{}
    $active = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Context.FloorRaw)) {
        if (-not (Test-WtRecordObject $entry)) { continue }
        if (Test-WtDeleted $entry) { continue }
        $locId = [string](Get-WtField $entry 'locationId')
        if (-not $locId) { continue }
        $byLoc[$locId] = $entry
        $active.Add($entry)
    }
    $Context.FloorByLocId = $byLoc
    $Context.FloorItems = $active.ToArray()
}

function Initialize-WtInfraFloor($Context, [switch]$Force) {
    Initialize-WtInfraHw $Context -Force:$Force
    $stampBefore = Get-WtStoreStamp 'infra/floor'
    if ($Context.FloorLoaded -and !$Force -and $stampBefore -ceq $Context.FloorStamp) { return }
    $st = Open-WtStore 'infra/floor' 1
    $Context.FloorStore = $st
    $Context.FloorError = if ($st.State -eq 'error') { [string]$st.Error } else { '' }
    $Context.FloorRaw = if ($st.State -eq 'ok') { @($st.Items) } else { @() }
    $Context.FloorStamp = $stampBefore
    Rebuild-WtInfraFloorIndex $Context
    $Context.FloorLoaded = $true
}

function Get-WtInfraFloorPlan($Context, [string]$LocationId) {
    Initialize-WtInfraFloor $Context
    if ($LocationId -and $Context.FloorByLocId.ContainsKey($LocationId)) {
        return $Context.FloorByLocId[$LocationId]
    }
    $at = Get-WtStamp
    $cleanLoc = if ($LocationId) { ([regex]::Replace($LocationId.ToLowerInvariant(), '[^a-z0-9-]+', '-')).Trim('-') } else { 'default' }
    [pscustomobject][ordered]@{
        id = "fl-$cleanLoc"
        created = $at; updated = $at; rev = 0; deleted = $null
        locationId = $LocationId
        cols = 16
        rows = 12
        tileCm = 60
        items = @()
        aisles = @()
    }
}

function Test-WtInfraFloorPlacement {
    param(
        [Parameter(Mandatory)]$Plan,
        [int]$X,
        [int]$Y,
        [int]$W = 1,
        [int]$H = 2,
        [string]$ExcludeItemId = ''
    )
    $cols = [Math]::Max(4, [int](Get-WtField $Plan 'cols'))
    $rows = [Math]::Max(4, [int](Get-WtField $Plan 'rows'))
    if ($W -lt 1 -or $H -lt 1) {
        return [pscustomobject]@{ Ok = $false; Message = '타일 크기는 1 이상이어야 합니다.'; OverlapItem = $null }
    }
    if ($X -lt 0 -or $Y -lt 0 -or ($X + $W) -gt $cols -or ($Y + $H) -gt $rows) {
        return [pscustomobject]@{ Ok = $false; Message = "상면도 격자 범위(0..$($cols - 1), 0..$($rows - 1))를 벗어났습니다."; OverlapItem = $null }
    }
    foreach ($it in @((Get-WtField $Plan 'items'))) {
        if ($ExcludeItemId -and [string]$it.id -ceq $ExcludeItemId) { continue }
        $ix = [int]$it.x; $iy = [int]$it.y; $iw = [Math]::Max(1, [int]$it.w); $ih = [Math]::Max(1, [int]$it.h)
        $overlap = ($X -lt ($ix + $iw)) -and (($X + $W) -gt $ix) -and ($Y -lt ($iy + $ih)) -and (($Y + $H) -gt $iy)
        if ($overlap) {
            return [pscustomobject]@{ Ok = $false; Message = "다른 배치 항목('$([string]$it.label)')과 타일이 겹칩니다."; OverlapItem = $it }
        }
    }
    [pscustomobject]@{ Ok = $true; Message = ''; OverlapItem = $null }
}

function Save-WtInfraFloorPlan {
    param([Parameter(Mandatory)]$Context, [Parameter(Mandatory)]$Plan)
    Initialize-WtInfraFloor $Context
    if ($Context.FloorStore.State -eq 'error') {
        throw "infra/floor 저장소를 읽지 못해 저장할 수 없습니다: $($Context.FloorError)"
    }
    $locId = [string](Get-WtField $Plan 'locationId')
    if (-not $locId) { throw '상면도 위치 ID가 없습니다.' }
    $cols = [int](Get-WtField $Plan 'cols')
    $rows = [int](Get-WtField $Plan 'rows')
    if ($cols -lt 4 -or $cols -gt 60 -or $rows -lt 4 -or $rows -gt 60) {
        throw '상면도 타일 수는 가로/세로 4~60 범위로 입력하세요.'
    }

    $workStore = $Context.FloorStore
    $workRaw = @($Context.FloorRaw)
    $nowStamp = Get-WtStoreStamp 'infra/floor'
    if ($nowStamp -cne $Context.FloorStamp) {
        $reopened = Open-WtStore 'infra/floor' 1
        if ($reopened.State -eq 'error') {
            $Context.FloorStore = $reopened
            $Context.FloorError = [string]$reopened.Error
            throw "infra/floor 파일이 외부에서 손상되어 저장할 수 없습니다: $($reopened.Error)"
        }
        $workStore = $reopened
        $workRaw = if ($reopened.State -eq 'ok') { @($reopened.Items) } else { @() }
    }

    # 격자 크기는 처음 저장할 때만 정한다(줄여서 항목이 격자 밖에 남는 일을 막는다)
    foreach ($x in $workRaw) {
        if ((Test-WtRecordObject $x) -and -not (Test-WtDeleted $x) -and [string](Get-WtField $x 'locationId') -ceq $locId) {
            if ([int](Get-WtField $x 'cols') -ne $cols -or [int](Get-WtField $x 'rows') -ne $rows) { throw '이미 저장된 상면도의 격자 크기는 바꿀 수 없습니다.' }
            break
        }
    }

    $at = Get-WtStamp
    $toSave = Copy-WtItem $Plan
    Set-WtField $toSave 'tileCm' 60
    if (-not [string](Get-WtField $toSave 'created')) { Set-WtField $toSave 'created' $at }
    Set-WtItemEdited $toSave $at

    $nextArr=Copy-WtInfraRows $workRaw $toSave $locId locationId
    $newHandle = Save-WtStore -Store $workStore -Items $nextArr
    $Context.FloorStore = $newHandle
    $Context.FloorRaw = @($newHandle.Items)
    $Context.FloorStamp = Get-WtStoreStamp 'infra/floor'
    Rebuild-WtInfraFloorIndex $Context
    $toSave
}

function Set-WtInfraFloorRackPlacement {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$LocationId,
        [Parameter(Mandatory)][string]$RackId,
        [int]$X = 0,
        [int]$Y = 0,
        [int]$W = 1,
        [int]$H = 2,
        [string]$Facing = 'N'
    )
    $plan = Copy-WtItem (Get-WtInfraFloorPlan $Context $LocationId)
    $existing = $null
    foreach ($it in @($plan.items)) {
        if ([string]$it.kind -ceq 'rack' -and [string]$it.rackId -ceq $RackId) { $existing = $it; break }
    }
    $exId = if ($existing) { [string]$existing.id } else { '' }
    $chk = Test-WtInfraFloorPlacement -Plan $plan -X $X -Y $Y -W $W -H $H -ExcludeItemId $exId
    if (-not $chk.Ok) { throw $chk.Message }
    $rName = Get-WtInfraLookupName $Context 'racks' $RackId
    $dir = if ($Facing -in $script:floorFacings) { $Facing } else { 'N' }
    if ($existing) {
        Set-WtField $existing 'x' $X; Set-WtField $existing 'y' $Y
        Set-WtField $existing 'w' $W; Set-WtField $existing 'h' $H
        Set-WtField $existing 'facing' $dir; Set-WtField $existing 'label' $rName
    } else {
        $newItem = [pscustomobject][ordered]@{
            id = 'fi-' + (New-WtId); kind = 'rack'; rackId = $RackId; facilityType = ''
            label = $rName; x = $X; y = $Y; w = $W; h = $H; facing = $dir
        }
        Set-WtField $plan 'items' (@($plan.items) + @($newItem))
    }
    Save-WtInfraFloorPlan -Context $Context -Plan $plan
}

function Add-WtInfraFloorFacility {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$LocationId,
        [string]$FacilityType = '항온항습기',
        [Parameter(Mandatory)][string]$Label,
        [int]$X = 0,
        [int]$Y = 0,
        [int]$W = 2,
        [int]$H = 2,
        [string]$Facing = 'S'
    )
    $trimmed = $Label.Trim()
    if (-not $trimmed) { throw '설비 이름을 입력하세요.' }
    $plan = Copy-WtItem (Get-WtInfraFloorPlan $Context $LocationId)
    $chk = Test-WtInfraFloorPlacement -Plan $plan -X $X -Y $Y -W $W -H $H
    if (-not $chk.Ok) { throw $chk.Message }
    $dir = if ($Facing -in $script:floorFacings) { $Facing } else { 'S' }
    $newItem = [pscustomobject][ordered]@{
        id = 'fi-' + (New-WtId); kind = 'facility'; rackId = ''; facilityType = $FacilityType
        label = $trimmed; x = $X; y = $Y; w = $W; h = $H; facing = $dir
    }
    Set-WtField $plan 'items' (@($plan.items) + @($newItem))
    Save-WtInfraFloorPlan -Context $Context -Plan $plan
}

# 통로는 배경 영역이라 다른 항목과 겹쳐도 되고 격자 범위만 본다
function Assert-WtInfraAisleBounds($Plan, [int]$X, [int]$Y, [int]$W, [int]$H) {
    $cols = [int]$Plan.cols; $rows = [int]$Plan.rows
    if ($W -lt 1 -or $H -lt 1 -or $X -lt 0 -or $Y -lt 0 -or ($X + $W) -gt $cols -or ($Y + $H) -gt $rows) {
        throw '통로 영역이 상면도 격자 범위를 벗어났습니다.'
    }
}

function Add-WtInfraFloorAisle {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$LocationId,
        [ValidateSet('cold', 'hot')][string]$Kind = 'cold',
        [string]$Label = '',
        [int]$X = 0,
        [int]$Y = 0,
        [int]$W = 4,
        [int]$H = 2
    )
    $plan = Copy-WtItem (Get-WtInfraFloorPlan $Context $LocationId)
    Assert-WtInfraAisleBounds $plan $X $Y $W $H
    $lbl = if ($Label.Trim()) { $Label.Trim() } elseif ($Kind -eq 'cold') { '냉기 통로' } else { '열기 통로' }
    $aisle = [pscustomobject][ordered]@{
        id = 'ai-' + (New-WtId); kind = $Kind; label = $lbl; x = $X; y = $Y; w = $W; h = $H
    }
    Set-WtField $plan 'aisles' (@((Get-WtField $plan 'aisles')) + @($aisle))
    Save-WtInfraFloorPlan -Context $Context -Plan $plan
}

function Move-WtInfraFloorItem {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$LocationId,
        [Parameter(Mandatory)][string]$ItemId,
        [int]$NewX,
        [int]$NewY,
        [int]$NewW = 0,
        [int]$NewH = 0,
        [string]$NewFacing = ''
    )
    $plan = Copy-WtItem (Get-WtInfraFloorPlan $Context $LocationId)
    $target = $null; $isAisle = $false
    foreach ($it in @($plan.items)) {
        if ([string]$it.id -ceq $ItemId) { $target = $it; break }
    }
    if (-not $target) {
        foreach ($ai in @((Get-WtField $plan 'aisles'))) {
            if ([string]$ai.id -ceq $ItemId) { $target = $ai; $isAisle = $true; break }
        }
    }
    if (-not $target) { throw '이동할 상면도 항목을 찾지 못했습니다.' }
    $tw = if ($NewW -gt 0) { $NewW } else { [Math]::Max(1, [int]$target.w) }
    $th = if ($NewH -gt 0) { $NewH } else { [Math]::Max(1, [int]$target.h) }
    if ($isAisle) { Assert-WtInfraAisleBounds $plan $NewX $NewY $tw $th }
    else {
        $chk = Test-WtInfraFloorPlacement -Plan $plan -X $NewX -Y $NewY -W $tw -H $th -ExcludeItemId $ItemId
        if (-not $chk.Ok) { throw $chk.Message }
    }
    Set-WtField $target 'x' $NewX
    Set-WtField $target 'y' $NewY
    Set-WtField $target 'w' $tw
    Set-WtField $target 'h' $th
    if (-not $isAisle -and $NewFacing -and $NewFacing -in $script:floorFacings) { Set-WtField $target 'facing' $NewFacing }
    Save-WtInfraFloorPlan -Context $Context -Plan $plan
}

function Remove-WtInfraFloorItem {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$LocationId,
        [Parameter(Mandatory)][string]$ItemId
    )
    $plan = Copy-WtItem (Get-WtInfraFloorPlan $Context $LocationId)
    $nextItems = @($plan.items | Where-Object { [string]$_.id -cne $ItemId })
    $nextAisles = @((Get-WtField $plan 'aisles') | Where-Object { [string]$_.id -cne $ItemId })
    Set-WtField $plan 'items' $nextItems
    Set-WtField $plan 'aisles' $nextAisles
    Save-WtInfraFloorPlan -Context $Context -Plan $plan
}

Export-ModuleMember -Function Get-WtInfraConstants, Get-WtInfraDefaultLookups, New-WtInfraContext,
    Initialize-WtInfraLookups, Initialize-WtInfraHw, Initialize-WtInfraOs,
    Get-WtInfraLookupEntry, Get-WtInfraLookupName, Get-WtInfraStatusInfo,
    Add-WtInfraLookupItem, Add-WtInfraLookupBatch, Rename-WtInfraLookupItem, Get-WtInfraLookupRefCount, Remove-WtInfraLookupItem,
    New-WtInfraHwRecord, Apply-WtInfraModelToHwDraft, Get-WtInfraMgmtIps, Format-WtInfraMgmtIps, Get-WtInfraHwSizeU, Get-WtInfraHwSlotStates, Get-WtInfraHwHotSpareBays, Get-WtInfraHwPower,
    Save-WtInfraHwRecord, Remove-WtInfraHwRecord,
    New-WtInfraOsRecord, Get-WtInfraHypervisorSummary, Get-WtInfraDynamicKernels, Find-WtInfraDuplicateIps,
    Save-WtInfraOsRecord, Remove-WtInfraOsRecord,
    Get-WtInfraPortKey, Initialize-WtInfraCables, New-WtInfraCableRecord, Get-WtInfraDeviceCables,
    Test-WtInfraCableConflict, Get-WtInfraSuggestedCableLabel, Save-WtInfraCableRecord, Remove-WtInfraCableRecord,
    Initialize-WtInfraFloor, Get-WtInfraFloorPlan, Test-WtInfraFloorPlacement, Save-WtInfraFloorPlan,
    Set-WtInfraFloorRackPlacement, Add-WtInfraFloorFacility, Add-WtInfraFloorAisle, Move-WtInfraFloorItem, Remove-WtInfraFloorItem
