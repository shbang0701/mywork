# 순수 PowerShell 변경 이력(Diff) 및 직전 상태 복원. git.exe를 쓰지 않는다.
# Storage.psm1은 슬래시 1단계(a/b)까지만 허용하므로 이력 저장소는 infra-history/hw-<id>, infra-history/os-<id>를 사용한다.

$ErrorActionPreference = 'Stop'

$script:maxDiffEntries = 50
$script:maxSnapshots = 10

function Get-WtInfraHistoryStoreName {
    param(
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        [Parameter(Mandatory)][string]$Id
    )
    $clean = ([regex]::Replace($Id.ToLowerInvariant(), '[^a-z0-9-]+', '-')).Trim('-')
    if (-not $clean) { throw "유효하지 않은 항목 ID입니다: $Id" }
    if ($clean.StartsWith("$Kind-")) { "infra-history/$clean" } else { "infra-history/$Kind-$clean" }
}

function Format-WtInfraDiffScalar($Context, [string]$FieldKey, $Value) {
    $str = if ($null -eq $Value) { '' } else { [string]$Value }
    if (-not $str) { return '' }
    if (-not $Context) { return $str }
    switch ($FieldKey) {
        'statusId' { return Get-WtInfraLookupName $Context 'statuses' $str }
        'locationId' { return Get-WtInfraLookupName $Context 'locations' $str }
        'rackId' { return Get-WtInfraLookupName $Context 'racks' $str }
        'ownerId' { return Get-WtInfraLookupName $Context 'owners' $str }
        'companyId' { return Get-WtInfraLookupName $Context 'companies' $str }
        'businessId' { return Get-WtInfraLookupName $Context 'businesses' $str }
        'maintenance.maintainerId' { return Get-WtInfraLookupName $Context 'maintainers' $str }
        'vmSpec.platformId' { return Get-WtInfraLookupName $Context 'platforms' $str }
        'vmSpec.clusterId' { return Get-WtInfraLookupName $Context 'clusters' $str }
        'vmSpec.datastoreId' { return Get-WtInfraLookupName $Context 'datastores' $str }
        'modelId' {
            if ($Context.Catalog.ModelsById.ContainsKey($str)) { return Get-WtInfraModelLabel $Context.Catalog.ModelsById[$str] }
            return $str
        }
        'osCatalogId' {
            if ($Context.Catalog.OsById.ContainsKey($str)) { return [string]$Context.Catalog.OsById[$str].name }
            return $str
        }
        'hwId' {
            if ($Context.HwById.ContainsKey($str)) { return [string]$Context.HwById[$str].name }
            return $str
        }
        'vmSpec.hostOsId' {
            if ($Context.OsById.ContainsKey($str)) { return [string]$Context.OsById[$str].hostname }
            return $str
        }
        { $_ -in 'compute.cpuPartId', 'compute.ramPartId', 'compute.gpuPartId', 'power.psuPartId' } {
            if ($Context.Catalog.PartsById.ContainsKey($str)) { return Get-WtInfraPartLabel $Context.Catalog.PartsById[$str] }
            return $str
        }
        default { return $str }
    }
}

function Add-WtInfraScalarDiff($List, $Context, [string]$Path, [string]$Label, $BeforeVal, $AfterVal) {
    $bRaw = if ($null -eq $BeforeVal) { '' } else { [string]$BeforeVal }
    $aRaw = if ($null -eq $AfterVal) { '' } else { [string]$AfterVal }
    if ($bRaw -ceq $aRaw) { return }
    $bDisp = Format-WtInfraDiffScalar $Context $Path $BeforeVal
    $aDisp = Format-WtInfraDiffScalar $Context $Path $AfterVal
    $diffKind = if (-not $bRaw) { '+' } elseif (-not $aRaw) { '-' } else { '~' }
    $List.Add([pscustomobject][ordered]@{ Path = $Path; Label = $Label; Kind = $diffKind; Before = $bDisp; After = $aDisp })
}

function Compare-WtInfraKeyedList($List, [string]$SectionPath, [string]$SectionLabel, [object[]]$BeforeArr, [object[]]$AfterArr, [scriptblock]$GetKey, [scriptblock]$FormatRow) {
    $bMap = [ordered]@{}
    foreach ($r in @($BeforeArr)) {
        if (-not (Test-WtRecordObject $r)) { continue }
        $k = [string](& $GetKey $r)
        if ($k) { $bMap[$k] = [string](& $FormatRow $r) }
    }
    $aMap = [ordered]@{}
    foreach ($r in @($AfterArr)) {
        if (-not (Test-WtRecordObject $r)) { continue }
        $k = [string](& $GetKey $r)
        if ($k) { $aMap[$k] = [string](& $FormatRow $r) }
    }
    foreach ($k in $aMap.Keys) {
        if (-not $bMap.Contains($k)) {
            $List.Add([pscustomobject][ordered]@{ Path = "$SectionPath[$k]"; Label = "$SectionLabel ($k)"; Kind = '+'; Before = ''; After = $aMap[$k] })
        } elseif ($bMap[$k] -cne $aMap[$k]) {
            $List.Add([pscustomobject][ordered]@{ Path = "$SectionPath[$k]"; Label = "$SectionLabel ($k)"; Kind = '~'; Before = $bMap[$k]; After = $aMap[$k] })
        }
    }
    foreach ($k in $bMap.Keys) {
        if (-not $aMap.Contains($k)) {
            $List.Add([pscustomobject][ordered]@{ Path = "$SectionPath[$k]"; Label = "$SectionLabel ($k)"; Kind = '-'; Before = $bMap[$k]; After = '' })
        }
    }
}

function Get-WtInfraNestedValue($Obj, [string]$Path) {
    if (-not $Obj) { return $null }
    $cur = $Obj
    foreach ($seg in ($Path -split '\.')) {
        if ($null -eq $cur) { return $null }
        $cur = Get-WtField $cur $seg
    }
    $cur
}

function Compare-WtInfraRecord {
    param(
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        $Before,
        [Parameter(Mandatory)]$After,
        $Context = $null
    )
    $diffs = [Collections.Generic.List[object]]::new()
    if ($Kind -eq 'hw') {
        $fields = @(
            @('name', '장비명'), @('statusId', '상태'), @('category', '분류'), @('modelId', '모델'),
            @('locationId', '위치'), @('rackId', '랙'), @('uStart', 'U 시작'), @('mountSide', '실장 위치'),
            @('ownerId', '관리 주체'), @('companyId', '계열사'), @('businessId', '업무'),
            @('assetNo', '자산번호'), @('serial', '시리얼'), @('mgmtIp', '관리 IP'), @('mgmtRole', '관리 IP 역할'),
            @('systemGroup', '소속 본체'), @('chainNo', '체인 번호'),
            @('compute.cpuPartId', 'CPU 모델'), @('compute.cpuQty', 'CPU 수량'),
            @('compute.ramPartId', '메모리 모델'), @('compute.ramQty', '메모리 수량'),
            @('compute.gpuPartId', 'GPU 모델'), @('compute.gpuQty', 'GPU 수량'),
            @('storage.controllerCount', '컨트롤러 수'), @('storage.usableTB', '가용 용량(TB)'), @('storage.poolSummary', '풀/RAID 방식'),
            @('network.sanFabric', 'SAN 패브릭'), @('network.activeLicensePorts', '활성 라이선스 포트'),
            @('pdu.feed', '전원 계통'), @('pdu.amp', '정격 전류'), @('pdu.pduType', 'PDU 방식'), @('pdu.outletSummary', '아울렛 요약'),
            @('power.psuPartId', 'PSU 모델'), @('power.psuQty', 'PSU 수량'), @('power.redundancy', '이중화'), @('power.measuredW', '실측 전력(W)'),
            @('firmware.bios', 'BIOS'), @('firmware.bmc', 'BMC/iLO/iDRAC'), @('firmware.raid', 'RAID 펌웨어'), @('firmware.nic', 'NIC 펌웨어'), @('firmware.other', '기타 펌웨어'),
            @('maintenance.introducedDate', '도입일'), @('maintenance.warrantyEnd', '워런티 만료'), @('maintenance.maintainerId', '유지보수 업체'),
            @('maintenance.maStart', 'MA 시작'), @('maintenance.maEnd', 'MA 만료'), @('maintenance.maContract', 'MA 계약번호'),
            @('maintenance.eosConfirmed', '확정 EoS'), @('maintenance.eoslConfirmed', '확정 EoSL'),
            @('note', '비고')
        )
        foreach ($f in $fields) {
            Add-WtInfraScalarDiff $diffs $Context $f[0] $f[1] (Get-WtInfraNestedValue $Before $f[0]) (Get-WtInfraNestedValue $After $f[0])
        }
        $ctxRef = $Context
        $fmtSlot = {
            param($r)
            $pidVal = [string](Get-WtField $r 'partId')
            $pname = if ($pidVal -and $ctxRef -and $ctxRef.Catalog.PartsById.ContainsKey($pidVal)) { Get-WtInfraPartLabel $ctxRef.Catalog.PartsById[$pidVal] } else { $pidVal }
            $nt = [string](Get-WtField $r 'note')
            if ($nt) { "$pname ($nt)" } else { $pname }
        }
        Compare-WtInfraKeyedList $diffs 'slots' '슬롯' (Get-WtField $Before 'slots') (Get-WtField $After 'slots') { param($r) [string](Get-WtField $r 'slot') } $fmtSlot
        $fmtBay = {
            param($r)
            $pidVal = [string](Get-WtField $r 'partId')
            if ($pidVal -and $ctxRef -and $ctxRef.Catalog.PartsById.ContainsKey($pidVal)) { Get-WtInfraPartLabel $ctxRef.Catalog.PartsById[$pidVal] } else { $pidVal }
        }
        Compare-WtInfraKeyedList $diffs 'bays' '베이' (Get-WtField $Before 'bays') (Get-WtField $After 'bays') { param($r) "Bay $(Get-WtField $r 'bay')" } $fmtBay
        $fmtRaid = {
            param($r)
            "$(Get-WtField $r 'controller') / $(Get-WtField $r 'level') / 베이:$(Get-WtField $r 'bays') / 스페어:$(Get-WtField $r 'spareBays') / $(Get-WtField $r 'size') / $(Get-WtField $r 'cachePolicy')"
        }
        Compare-WtInfraKeyedList $diffs 'raids' 'RAID' (Get-WtField $Before 'raids') (Get-WtField $After 'raids') { param($r) [string](Get-WtField $r 'name') } $fmtRaid
        Compare-WtInfraKeyedList $diffs 'extraMgmtIps' '추가 관리 IP' (Get-WtField $Before 'extraMgmtIps') (Get-WtField $After 'extraMgmtIps') { param($r) [string](Get-WtField $r 'ip') } { param($r) "$(Get-WtField $r 'role') $(Get-WtField $r 'ip')".Trim() }
        Compare-WtInfraKeyedList $diffs 'portMeta' '포트' (Get-WtField $Before 'portMeta') (Get-WtField $After 'portMeta') { param($r) [string](Get-WtField $r 'port') } { param($r) "MAC:$(Get-WtField $r 'mac') / WWPN:$(Get-WtField $r 'wwpn')" }
    } else {
        $fields = @(
            @('hostname', '호스트명'), @('statusId', '상태'), @('hostType', '유형'), @('hwId', '물리 HW'),
            @('osCatalogId', 'OS'), @('arch', '아키텍처'), @('kernel', '커널 / 빌드'),
            @('companyId', '계열사'), @('businessId', '업무'), @('ownerId', '관리 주체'), @('role', '역할'),
            @('vmSpec.platformId', '플랫폼'), @('vmSpec.clusterId', '클러스터'), @('vmSpec.hostOsId', '호스트 하이퍼바이저'),
            @('vmSpec.vcpu', 'vCPU'), @('vmSpec.vramGB', 'vRAM(GB)'), @('vmSpec.vdiskGB', 'vDisk(GB)'),
            @('vmSpec.datastoreId', '데이터스토어'), @('vmSpec.vmTools', 'VM Tools'),
            @('license.licType', '라이선스 방식'), @('license.licKey', '라이선스 키'), @('license.qty', '라이선스 수량'),
            @('license.eosConfirmed', '확정 EoS'), @('license.eoslConfirmed', '확정 EoSL'),
            @('note', '비고')
        )
        foreach ($f in $fields) {
            Add-WtInfraScalarDiff $diffs $Context $f[0] $f[1] (Get-WtInfraNestedValue $Before $f[0]) (Get-WtInfraNestedValue $After $f[0])
        }
        $ctxRef = $Context
        $fmtNet = {
            param($r)
            $purp = if ($ctxRef) { Get-WtInfraLookupName $ctxRef 'netPurposes' ([string](Get-WtField $r 'purposeId')) } else { [string](Get-WtField $r 'purposeId') }
            $vlan = if ($ctxRef) { Get-WtInfraLookupName $ctxRef 'vlans' ([string](Get-WtField $r 'vlanId')) } else { [string](Get-WtField $r 'vlanId') }
            "$purp | $(Get-WtField $r 'ip')/$(Get-WtField $r 'prefix') | GW:$(Get-WtField $r 'gateway') | $(Get-WtField $r 'nic') | $vlan | $(Get-WtField $r 'note')"
        }
        Compare-WtInfraKeyedList $diffs 'networks' '네트워크' (Get-WtField $Before 'networks') (Get-WtField $After 'networks') {
            param($r)
            $ipVal = [string](Get-WtField $r 'ip')
            if ($ipVal) { $ipVal } else { [string](Get-WtField $r 'nic') }
        } $fmtNet
        $fmtMnt = {
            param($r)
            $mt = if ($ctxRef) { Get-WtInfraLookupName $ctxRef 'mountTypes' ([string](Get-WtField $r 'sourceTypeId')) } else { [string](Get-WtField $r 'sourceTypeId') }
            $fs = if ($ctxRef) { Get-WtInfraLookupName $ctxRef 'fsTypes' ([string](Get-WtField $r 'fsId')) } else { [string](Get-WtField $r 'fsId') }
            "$mt | $fs | $(Get-WtField $r 'sizeGB')GB | $(Get-WtField $r 'sourceRef') | $(Get-WtField $r 'note')"
        }
        Compare-WtInfraKeyedList $diffs 'mounts' '마운트' (Get-WtField $Before 'mounts') (Get-WtField $After 'mounts') { param($r) [string](Get-WtField $r 'path') } $fmtMnt
        $fmtSw = {
            param($r)
            "ver:$(Get-WtField $r 'version') | port:$(Get-WtField $r 'port') | $(Get-WtField $r 'note')"
        }
        $swKey = {
            param($r)
            $sid = [string](Get-WtField $r 'swId')
            if ($sid -and $ctxRef -and $ctxRef.Catalog.SwById.ContainsKey($sid)) { [string]$ctxRef.Catalog.SwById[$sid].name } else { $sid }
        }
        Compare-WtInfraKeyedList $diffs 'swList' 'SW' (Get-WtField $Before 'swList') (Get-WtField $After 'swList') $swKey $fmtSw
    }
    $diffs.ToArray()
}

function Get-WtInfraHistory {
    param(
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        [Parameter(Mandatory)][string]$Id
    )
    $storeName = Get-WtInfraHistoryStoreName -Kind $Kind -Id $Id
    $st = Open-WtStore $storeName 1
    if ($st.State -eq 'error') {
        return [pscustomobject]@{ Store = $st; Items = @(); Error = [string]$st.Error }
    }
    [pscustomobject]@{ Store = $st; Items = @($st.Items); Error = '' }
}

function Add-WtInfraHistoryEntry {
    param(
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        [Parameter(Mandatory)][string]$Id,
        [string]$WorkKind = '구성 변경',
        [string]$Summary = '',
        [string]$TicketNo = '',
        [object[]]$Diffs = @(),
        $SnapshotBefore = $null
    )
    $storeName = Get-WtInfraHistoryStoreName -Kind $Kind -Id $Id
    $st = Open-WtStore $storeName 1
    if ($st.State -eq 'error') {
        throw "이력 저장소($storeName)를 읽지 못했습니다: $($st.Error)"
    }
    $entry = [pscustomobject][ordered]@{
        id = 'h-' + (New-WtId)
        date = Get-WtStamp
        kind = $WorkKind
        summary = $Summary
        ticketNo = $TicketNo
        diffs = @(Copy-WtItem $Diffs)
        snapshot = if ($null -ne $SnapshotBefore) { Copy-WtItem $SnapshotBefore } else { $null }
    }
    # 최신 항목이 앞에 오도록 정렬. Diff 최대 50건, 스냅샷 최근 10건 유지.
    $list = [Collections.Generic.List[object]]::new()
    $list.Add($entry)
    foreach ($old in @($st.Items)) {
        if ($list.Count -ge $script:maxDiffEntries) { break }
        $copy = Copy-WtItem $old
        if ($list.Count -ge $script:maxSnapshots) { Set-WtField $copy 'snapshot' $null }
        $list.Add($copy)
    }
    [void](Save-WtStore -Store $st -Items $list.ToArray())
    $entry
}

function Restore-WtInfraHistorySnapshot {
    param([Parameter(Mandatory)]$HistoryEntry)
    $snap = Get-WtField $HistoryEntry 'snapshot'
    if ($null -eq $snap) { throw '이 이력에는 복원용 스냅샷이 남아 있지 않습니다.' }
    Copy-WtItem $snap
}

Export-ModuleMember -Function Get-WtInfraHistoryStoreName, Compare-WtInfraRecord, Get-WtInfraHistory,
    Add-WtInfraHistoryEntry, Restore-WtInfraHistorySnapshot
