# 인프라 2단계 도면 · 랙 실장도 · 상면도 · VM 구성도 순수 데이터/배치 모델.
# WPF에 의존하지 않으므로 화면 렌더링(InfraDiagramView)과 내보내기(InfraExport)가 동일한 SSOT 모델을 공유한다.

$ErrorActionPreference = 'Stop'

$script:useStyleMap = [ordered]@{
    '서비스'     = [pscustomobject]@{ Key = 'svc';  Name = '서비스';     BrushKey = 'Diagram.Use.Svc';  Hex = '#2F6DB5' }
    '관리'       = [pscustomobject]@{ Key = 'mgmt'; Name = '관리';       BrushKey = 'Diagram.Use.Mgmt'; Hex = '#0B7C7C' }
    '백업'       = [pscustomobject]@{ Key = 'bak';  Name = '백업';       BrushKey = 'Diagram.Use.Bak';  Hex = '#377F3F' }
    '스토리지'   = [pscustomobject]@{ Key = 'san';  Name = '스토리지';   BrushKey = 'Diagram.Use.San';  Hex = '#BF5B14' }
    '인터커넥트' = [pscustomobject]@{ Key = 'ic';   Name = '인터커넥트'; BrushKey = 'Diagram.Use.Ic';   Hex = '#7A55B3' }
    '콘솔'       = [pscustomobject]@{ Key = 'con';  Name = '콘솔';       BrushKey = 'Diagram.Use.Con';  Hex = '#5E6B78' }
    '전원'       = [pscustomobject]@{ Key = 'pwr';  Name = '전원';       BrushKey = 'Diagram.Use.Pwr';  Hex = '#C73E3A' }
    '기타'       = [pscustomobject]@{ Key = 'etc';  Name = '기타';       BrushKey = 'Diagram.Use.Con';  Hex = '#5E6B78' }
}

function Get-WtInfraUseStyle([string]$Use) {
    if ($Use -and $script:useStyleMap.Contains($Use)) { return $script:useStyleMap[$Use] }
    $script:useStyleMap['기타']
}

function Get-WtInfraUsePalette {
    @(foreach ($k in '서비스', '관리', '백업', '스토리지', '인터커넥트', '콘솔', '전원') { $script:useStyleMap[$k] })
}

function Get-WtInfraCategoryStyle([string]$Category, [bool]$IsOtherTeam = $false) {
    if ($IsOtherTeam) {
        return [pscustomobject]@{ FillKey = 'Diagram.Cat.OtherBg'; StrokeKey = 'Diagram.Line'; FillHex = '#EEF0F3'; StrokeHex = '#8C99A8' }
    }
    switch ($Category) {
        'GPU 서버'          { [pscustomobject]@{ FillKey = 'Diagram.Cat.GpuBg';     StrokeKey = 'Diagram.Use.Ic';  FillHex = '#EDE7F6'; StrokeHex = '#7A55B3' } }
        '서버'              { [pscustomobject]@{ FillKey = 'Diagram.Cat.ServerBg';  StrokeKey = 'Diagram.Use.Svc'; FillHex = '#E8F2FC'; StrokeHex = '#2F6DB5' } }
        '스토리지'          { [pscustomobject]@{ FillKey = 'Diagram.Cat.StorageBg'; StrokeKey = 'Diagram.Use.San'; FillHex = '#FDF1E6'; StrokeHex = '#BF5B14' } }
        '디스크 선반 (DAE)' { [pscustomobject]@{ FillKey = 'Diagram.Cat.DaeBg';     StrokeKey = 'Diagram.Use.San'; FillHex = '#FAF4EE'; StrokeHex = '#BF5B14' } }
        '네트워크 스위치'   { [pscustomobject]@{ FillKey = 'Diagram.Cat.SwitchBg';  StrokeKey = 'Diagram.Use.Bak'; FillHex = '#E6F4EC'; StrokeHex = '#377F3F' } }
        'SAN 스위치'        { [pscustomobject]@{ FillKey = 'Diagram.Cat.SanBg';     StrokeKey = 'Diagram.Use.San'; FillHex = '#FCECE4'; StrokeHex = '#BF5B14' } }
        default             { [pscustomobject]@{ FillKey = 'Diagram.Cat.OtherBg';   StrokeKey = 'Diagram.Line';    FillHex = '#EEF0F3'; StrokeHex = '#8C99A8' } }
    }
}

function Expand-WtInfraBaySpec([string]$Spec, [int]$MaxBay = 999) {
    $nums = [Collections.Generic.SortedSet[int]]::new()
    if (-not $Spec) { return @() }
    foreach ($seg in ($Spec -split ',')) {
        $st = $seg.Trim()
        if ($st -match '^(\d+)\s*-\s*(\d+)$') {
            $lo = [Math]::Max(1, [int]$Matches[1])
            $hi = [Math]::Min($MaxBay, [int]$Matches[2])
            for ($n = $lo; $n -le $hi; $n++) { [void]$nums.Add($n) }
        } elseif ($st -match '^\d+$') {
            $n = [int]$st
            if ($n -ge 1 -and $n -le $MaxBay) { [void]$nums.Add($n) }
        }
    }
    @($nums)
}

function Get-WtInfraDiskShortLabel($Part) {
    if (-not $Part) { return '' }
    $capGB = [int](Get-WtField $Part 'capacityGB')
    if ($capGB -ge 1000) {
        $tb = [Math]::Round($capGB / 1000.0, 2)
        if ($tb -eq [Math]::Floor($tb)) { return "$([int]$tb)T" }
        return "${tb}T"
    }
    if ($capGB -gt 0) { return "${capGB}G" }
    $pname = [string](Get-WtField $Part 'name')
    if ($pname -match '([0-9]+(?:\.[0-9]+)?\s*[TG]B)') { return ($Matches[1] -replace 'B$', '' -replace '\s+', '') }
    if ($pname.Length -gt 8) { return $pname.Substring(0, 8) }
    $pname
}

function Get-WtInfraSlotPortNames([string]$SlotName, [int]$SlotIndex, $Part) {
    if (-not $Part) { return @() }
    $portSpecs = @((Get-WtField $Part 'ports') | Where-Object { $_ })
    if (-not $portSpecs.Count) { return @() }
    $totalPorts = 0
    foreach ($ps in $portSpecs) {
        $s = [string]$ps
        if ($s -match '(?i)internal') { continue }
        if ($s -match '(?i)x\s*(\d+)') { $totalPorts += [int]$Matches[1] }
        elseif ($s -match '(?i)(\d+)\s*P\b') { $totalPorts += [int]$Matches[1] }
        else { $totalPorts += 1 }
    }
    if ($totalPorts -le 0) { return @() }
    $prefix = if ($SlotName -match '(?i)SP\s*([AB]).*Module\s*(\d+)') { "SP$($Matches[1])-IO$($Matches[2])" }
        elseif ($SlotName -match '(?i)SP\s*([AB]).*Mezz') { "SP$($Matches[1])-MZ" }
        elseif ($SlotName -match '(?i)Node\s*([AB]).*Module\s*(\d+)') { "N$($Matches[1])-IO$($Matches[2])" }
        elseif ($SlotName -match '(?i)Canister\s*(\d+)') { "C$($Matches[1])-HIC" }
        elseif ($SlotName -match '(?i)OCP.*?(?:Slot\s*\d+\s*\((OCP\d+)\)|OCP\s*(\d+))') {
            $tag = if ($Matches[1]) { $Matches[1] } else { "OCP$($Matches[2])" }
            $tag.ToUpperInvariant()
        }
        elseif ($SlotName -match '(?i)OCP|FlexibleLOM|rNDC|AIOM') { 'OCP' }
        elseif ($SlotName -match '(?i)Slot\s*(\d+)') { "S$($Matches[1])" }
        elseif ($SlotName -match '(?i)#(\d+)') { "S$($Matches[1])" }
        else { "S$($SlotIndex + 1)" }
    @(for ($pi = 1; $pi -le $totalPorts; $pi++) { "$prefix-P$pi" })
}

function Get-WtInfraFixedRearModules($Model, [string]$Category) {
    $mods = [Collections.Generic.List[object]]::new()
    if (-not $Model) { return @() }
    $fixed = @((Get-WtField $Model 'fixedPorts') | Where-Object { $_ })
    $mgmtPorts = [Collections.Generic.List[string]]::new()
    $lomPorts = [Collections.Generic.List[string]]::new()
    $sasPorts = [Collections.Generic.List[string]]::new()
    $conPorts = [Collections.Generic.List[string]]::new()
    $spNext = 0   # SP 고정 포트 묶음이 여럿이면(10GBASE-T + CNA) 번호를 이어 붙인다. 첫 묶음 이름은 그대로

    foreach ($fp in $fixed) {
        $text = [string]$fp
        if ($Category -in '네트워크 스위치', 'SAN 스위치') {
            if ($text -match '(?i)Mgmt|OOB') {
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 1 }
                for ($k = 0; $k -lt $cnt; $k++) { $mgmtPorts.Add("mgmt$k") }
            } elseif ($text -match '(?i)Console|RS-232') {
                if ($conPorts.Count -eq 0) { $conPorts.Add('con0') }
            } elseif ($text -match '(?i)Stack') {
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 2 }
                for ($k = 1; $k -le $cnt; $k++) { $sasPorts.Add("stack$k") }
            }
            continue
        }
        if ($Category -eq '디스크 선반 (DAE)') {
            if ($text -match '(?i)LCC\s*([AB])') {
                $lcc = $Matches[1].ToUpperInvariant()
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 2 }
                for ($k = 1; $k -le $cnt; $k++) { $sasPorts.Add("LCC-$lcc-$k") }
            }
            continue
        }
        if ($Category -eq '스토리지') {
            if ($text -match '(?i)(SP|Node|Canister)\s*(A/B|1/2).*Mgmt') {
                $mgmtPorts.Add('SPA-MGMT'); $mgmtPorts.Add('SPB-MGMT')
            } elseif ($text -match '(?i)(SP|Node|Canister)\s*(A/B|1/2).*SAS') {
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 2 }
                for ($k = 0; $k -lt $cnt; $k++) { $sasPorts.Add("SPA-SAS$k"); $sasPorts.Add("SPB-SAS$k") }
            } elseif ($text -match '(?i)(SP|Node|Canister)\s*(A/B|1/2).*(10G|25G|CNA|1GbE)') {
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [Math]::Min(4, [int]$Matches[1]) } else { 2 }
                for ($k = $spNext; $k -lt $spNext + $cnt; $k++) { $lomPorts.Add("SPA-P$k"); $lomPorts.Add("SPB-P$k") }
                $spNext += $cnt
            } elseif ($text -match '(?i)iDRAC|BMC|Service') {
                if (-not $mgmtPorts.Contains('BMC')) { $mgmtPorts.Add('BMC') }
            } elseif ($text -match '(?i)10GbE|1GbE') {
                $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 1 }
                for ($k = 1; $k -le $cnt; $k++) { $lomPorts.Add("ETH$($lomPorts.Count + 1)") }
            } elseif ($text -match '(?i)Serial|Console') {
                if (-not $conPorts.Contains('COM1')) { $conPorts.Add('COM1') }
            }
            continue
        }
        # 서버 / GPU 서버
        if ($text -match '(?i)iLO\d*|iDRAC\d*|iRMC|XCC\d*|IPMI') {
            $bmcName = if ($text -match '(?i)(iLO\d*|iDRAC\d*|iRMC|XCC\d*|IPMI)') { $Matches[1] } else { 'BMC' }
            $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 1 }
            if ($cnt -eq 1) { $mgmtPorts.Add($bmcName) }
            else { for ($k = 1; $k -le $cnt; $k++) { $mgmtPorts.Add("$bmcName-$k") } }
        } elseif ($text -match '(?i)LOM|Core.*LAN|10GBASE-T') {
            $cnt = if ($text -match '(?i)x\s*(\d+)') { [int]$Matches[1] } else { 2 }
            for ($k = 1; $k -le $cnt; $k++) { $lomPorts.Add("LOM$($lomPorts.Count + 1)") }
        } elseif ($text -match '(?i)Serial|RS-232|\bCOM\b') {
            if (-not $conPorts.Contains('COM1')) { $conPorts.Add('COM1') }
        }
    }

    if ($lomPorts.Count) {
        $mods.Add([pscustomobject]@{ Title = $(if ($Category -eq '스토리지') { '내장 포트 (SP A/B)' } else { 'LOM 내장 포트' }); Kind = 'fixed'; PortNames = $lomPorts.ToArray() })
    }
    if ($sasPorts.Count) {
        $sasTitle = if ($Category -eq '디스크 선반 (DAE)') { 'LCC A / B (SAS)' } elseif ($Category -eq '스토리지') { 'SAS 확장 (SP A/B)' } else { '스택 포트' }
        $mods.Add([pscustomobject]@{ Title = $sasTitle; Kind = 'fixed'; PortNames = $sasPorts.ToArray() })
    }
    if ($mgmtPorts.Count -or $conPorts.Count) {
        $mc = @($mgmtPorts) + @($conPorts)
        $mods.Add([pscustomobject]@{ Title = '관리 / 콘솔'; Kind = 'fixed'; PortNames = $mc })
    }
    $mods.ToArray()
}

function Get-WtInfraSwitchFrontSpec($Model, [string]$Category, [object[]]$DevCables) {
    $isSan = ($Category -ceq 'SAN 스위치')
    $isIb = $false
    $prefix = if ($isSan) { 'fc1/' } else { 'Eth1/' }
    $portCount = 0
    if ($Model) {
        $mName = [string](Get-WtField $Model 'modelName')
        if ($mName -match '(?i)SB7800|InfiniBand') { $isIb = $true; $prefix = 'ib1/' }
        foreach ($fp in @((Get-WtField $Model 'fixedPorts'))) {
            $s = [string]$fp
            if ($s -match '(?i)Rear|Mgmt|Console|USB|Stack') { continue }
            if ($s -match '(?i)Expansion Slot') { continue }
            if ($s -match '(?i)x\s*(\d+)') { $portCount += [int]$Matches[1] }
        }
        # MDS 9132T (16 fixed + 16 expansion = 32)
        if ($mName -match '9132T' -and $portCount -lt 32) { $portCount = 32 }
    }
    if ($portCount -le 0) { $portCount = 24 }
    # 연결된 케이블에 더 큰 번호 포트가 있으면 수용한다.
    foreach ($cb in $DevCables) {
        if ([string]$cb.MyPort -match '(\d+)$') {
            $n = [int]$Matches[1]
            if ($n -gt $portCount -and $n -le 64) { $portCount = $n }
        }
    }
    if ($portCount -gt 56) { $portCount = 56 }
    $ports = @(for ($i = 1; $i -le $portCount; $i++) {
        [pscustomobject]@{ Index = $i; Name = "$prefix$i" }
    })
    [pscustomobject]@{
        Prefix = $prefix
        IsSan = $isSan
        IsIb = $isIb
        GroupSize = if ($isSan) { 8 } else { 12 }
        Ports = $ports
    }
}

# 장비 1대의 전면도 + 후면도 + 3종 번호 규칙 포트맵 통합 모델
function Get-WtInfraHwLayoutSpec($Context, $Hw) {
    Initialize-WtInfraCables $Context
    $hwId = [string](Get-WtField $Hw 'id')
    $devCables = @(Get-WtInfraDeviceCables $Context $hwId -FromIndex)
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $sizeU = Get-WtInfraHwSizeU $Context $Hw
    $uStartVal = [int](Get-WtField $Hw 'uStart')
    $mountSideVal = [string](Get-WtField $Hw 'mountSide')
    if ($sizeU -le 0 -and $uStartVal -ge 1 -and $mountSideVal -in '앞뒤 전체', '전면', '후면', '') { $sizeU = 1 }
    $cat = [string](Get-WtField $Hw 'category')
    $layoutTpl = if ($model) { [string](Get-WtField $model 'layoutTemplate') } else { 'generic' }
    $ownerName = Get-WtInfraLookupName $Context 'owners' ([string](Get-WtField $Hw 'ownerId'))
    $rackName = Get-WtInfraLookupName $Context 'racks' ([string](Get-WtField $Hw 'rackId'))
    $locName = Get-WtInfraLookupName $Context 'locations' ([string](Get-WtField $Hw 'locationId'))
    $modelLabel = if ($model) { Get-WtInfraModelLabel $model } else { $mid }
    $isOtherTeam = ($ownerName -and $ownerName -cne '인프라팀' -and $ownerName -cne '사내 인프라팀')

    $cableByPort = @{}
    foreach ($dc in $devCables) {
        $pk = ([string]$dc.MyPort).Trim().ToLowerInvariant()
        if ($pk -and -not $cableByPort.ContainsKey($pk)) { $cableByPort[$pk] = $dc }
    }
    $matchedPortKeys = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $allPortNames = [Collections.Generic.List[string]]::new()
    $allPortSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $addPortSuggest = {
        param([string]$pName)
        if ($pName -and $allPortSet.Add($pName)) { $allPortNames.Add($pName) }
    }

    $isSwitch = ($cat -in '네트워크 스위치', 'SAN 스위치') -or ($layoutTpl -in 'sw1u', 'san1u')
    $isPduOrPatch = ($cat -in 'PDU', '패치패널')
    $isNumberPrinted = ($isSwitch -or $isPduOrPatch)

    # ---- 전면 구성
    $frontKind = 'minimal'
    $frontSwitch = $null
    $frontBays = @()
    $frontBayCols = 0
    $frontBayRows = 0
    $frontRaidGroups = @()
    $frontOutlets = @()

    if ($isSwitch) {
        $frontKind = 'switch'
        $swSpec = Get-WtInfraSwitchFrontSpec $model $cat $devCables
        $swPortObjs = [Collections.Generic.List[object]]::new()
        foreach ($sp in $swSpec.Ports) {
            & $addPortSuggest $sp.Name
            $pk = $sp.Name.ToLowerInvariant()
            $cb = if ($cableByPort.ContainsKey($pk)) { $cableByPort[$pk] } else { $null }
            if ($cb) { [void]$matchedPortKeys.Add($pk) }
            $uStyle = if ($cb) { Get-WtInfraUseStyle $cb.Use } else { $null }
            $swPortObjs.Add([pscustomobject][ordered]@{
                Index = $sp.Index; Name = $sp.Name; DrawNo = $sp.Index; Connected = ($null -ne $cb)
                Cable = $cb; Use = $(if ($cb) { $cb.Use } else { '' })
                UseBrushKey = $(if ($uStyle) { $uStyle.BrushKey } else { '' })
                UseHex = $(if ($uStyle) { $uStyle.Hex } else { '' })
            })
        }
        $frontSwitch = [pscustomobject]@{
            Prefix = $swSpec.Prefix; IsSan = $swSpec.IsSan; GroupSize = $swSpec.GroupSize; Ports = $swPortObjs.ToArray()
        }
    } elseif ($isPduOrPatch) {
        $frontKind = 'pdu'
        $outCnt = 24
        foreach ($dc in $devCables) {
            if ([string]$dc.MyPort -match '(\d+)$') {
                $n = [int]$Matches[1]
                if ($n -gt $outCnt -and $n -le 48) { $outCnt = $n }
            }
        }
        $outPrefix = if ($cat -ceq 'PDU') { '#' } else { 'P' }
        $outList = [Collections.Generic.List[object]]::new()
        for ($oi = 1; $oi -le $outCnt; $oi++) {
            $pName = "$outPrefix$oi"
            & $addPortSuggest $pName
            $pk = $pName.ToLowerInvariant()
            $cb = if ($cableByPort.ContainsKey($pk)) { $cableByPort[$pk] } else { $null }
            if ($cb) { [void]$matchedPortKeys.Add($pk) }
            $uStyle = if ($cb) { Get-WtInfraUseStyle $cb.Use } else { $null }
            $outList.Add([pscustomobject][ordered]@{
                Index = $oi; Name = $pName; DrawNo = $oi; Connected = ($null -ne $cb)
                Cable = $cb; Use = $(if ($cb) { $cb.Use } else { '' })
                UseBrushKey = $(if ($uStyle) { $uStyle.BrushKey } else { '' })
                UseHex = $(if ($uStyle) { $uStyle.Hex } else { '' })
            })
        }
        $frontOutlets = $outList.ToArray()
    } else {
        $rawBays = @((Get-WtField $Hw 'bays'))
        if ($rawBays.Count -gt 0) {
            $frontKind = 'bays'
            $spares = Get-WtInfraHwHotSpareBays $Hw
            $bayCount = $rawBays.Count
            $frontBayRows = if ($bayCount -le 12) { 1 } else { 2 }
            $frontBayCols = [int][Math]::Ceiling($bayCount / [double]$frontBayRows)
            $bayPosMap = @{}
            $bayObjs = [Collections.Generic.List[object]]::new()
            for ($bi = 0; $bi -lt $bayCount; $bi++) {
                $b = $rawBays[$bi]
                $bno = [int](Get-WtField $b 'bay')
                if ($bno -le 0) { $bno = $bi + 1 }
                $pidVal = [string](Get-WtField $b 'partId')
                $part = if ($pidVal -and $Context.Catalog.PartsById.ContainsKey($pidVal)) { $Context.Catalog.PartsById[$pidVal] } else { $null }
                $rowIdx = [int][Math]::Floor($bi / $frontBayCols)
                $colIdx = $bi % $frontBayCols
                $bayPosMap[$bno] = @{ Row = $rowIdx; Col = $colIdx }
                $shortCapVal = if ($part) { Get-WtInfraDiskShortLabel $part }
                    elseif ($pidVal -match '(\d+)[gG]') { "$($Matches[1])G" }
                    elseif ($pidVal -match '(\d+)[tT]') { "$($Matches[1])T" }
                    elseif ($pidVal) { 'DISK' } else { '' }
                $bayObjs.Add([pscustomobject][ordered]@{
                    No = $bno; Row = $rowIdx; Col = $colIdx
                    PartId = $pidVal; PartName = $(if ($part) { Get-WtInfraPartLabel $part } else { $pidVal })
                    ShortCap = $shortCapVal
                    Filled = ($null -ne $part -or [bool]$pidVal)
                    IsSpare = $spares.Contains($bno)
                })
            }
            $frontBays = $bayObjs.ToArray()

            # RAID 굵은 바깥쪽 테두리 영역 계산 (행별 연속 베이 그룹으로 분할)
            $rGroups = [Collections.Generic.List[object]]::new()
            foreach ($r in @((Get-WtField $Hw 'raids'))) {
                $rBays = @(Expand-WtInfraBaySpec ([string](Get-WtField $r 'bays')) $bayCount)
                if (-not $rBays.Count) { continue }
                $byRow = @{}
                foreach ($bn in $rBays) {
                    if (-not $bayPosMap.ContainsKey($bn)) { continue }
                    $pos = $bayPosMap[$bn]
                    if (-not $byRow.ContainsKey($pos.Row)) { $byRow[$pos.Row] = [Collections.Generic.List[int]]::new() }
                    $byRow[$pos.Row].Add($pos.Col)
                }
                $rLabelParts = @([string]$r.name, [string]$r.level) | Where-Object { $_ }
                $rLabel = $rLabelParts -join ' / '
                foreach ($rRow in ($byRow.Keys | Sort-Object)) {
                    $colsSorted = @($byRow[$rRow] | Sort-Object -Unique)
                    $segStart = $colsSorted[0]; $segPrev = $colsSorted[0]
                    for ($ci = 1; $ci -le $colsSorted.Count; $ci++) {
                        if ($ci -lt $colsSorted.Count -and $colsSorted[$ci] -eq ($segPrev + 1)) {
                            $segPrev = $colsSorted[$ci]
                            continue
                        }
                        $rGroups.Add([pscustomobject][ordered]@{
                            Name = [string]$r.name; Level = [string]$r.level; Size = [string]$r.size
                            Row = $rRow; StartCol = $segStart; EndCol = $segPrev; Label = $rLabel
                        })
                        if ($ci -lt $colsSorted.Count) { $segStart = $colsSorted[$ci]; $segPrev = $colsSorted[$ci] }
                    }
                }
            }
            $frontRaidGroups = $rGroups.ToArray()
        }
    }

    # ---- 후면 모듈 구성 (블록 조합형)
    $rearModDrafts = [Collections.Generic.List[object]]::new()
    $slotStates = @(Get-WtInfraHwSlotStates $Context $Hw)
    for ($si = 0; $si -lt $slotStates.Count; $si++) {
        $ss = $slotStates[$si]
        $shortSlot = ($ss.Slot -replace '\s*\([^)]*\)', '').Trim()
        if (-not $shortSlot) { $shortSlot = $ss.Slot }
        if (-not $ss.Enabled) {
            $rearModDrafts.Add([pscustomobject]@{ Title = "$shortSlot (CPU $($ss.MinCpu) 필요)"; Kind = 'locked'; Sub = $ss.Slot; SlotRaw = $ss.Slot; PortNames = @() })
        } elseif (-not $ss.PartId) {
            $rearModDrafts.Add([pscustomobject]@{ Title = "$shortSlot (빈)"; Kind = 'empty'; Sub = $ss.Slot; SlotRaw = $ss.Slot; PortNames = @() })
        } else {
            $partObj = if ($Context.Catalog.PartsById.ContainsKey($ss.PartId)) { $Context.Catalog.PartsById[$ss.PartId] } else { $null }
            $pNames = @(Get-WtInfraSlotPortNames $ss.Slot $si $partObj)
            $shortPart = if ($partObj) { [string]$partObj.name } else { $ss.PartName }
            if ($shortPart.Length -gt 24) { $shortPart = $shortPart.Substring(0, 24) }
            $rearModDrafts.Add([pscustomobject]@{ Title = "$shortSlot ($shortPart)"; Kind = 'slot'; Sub = $ss.PartName; SlotRaw = $ss.Slot; PortNames = $pNames })
        }
    }

    foreach ($fm in @(Get-WtInfraFixedRearModules $model $cat)) {
        $rearModDrafts.Add([pscustomobject]@{ Title = $fm.Title; Kind = $fm.Kind; Sub = ''; SlotRaw = ''; PortNames = $fm.PortNames })
    }

    # 가변 PSU 1~12개 자동 반영
    if (-not $isPduOrPatch) {
        $pwrObj = Get-WtField $Hw 'power'
        $psuQty = if ($pwrObj) { [int](Get-WtField $pwrObj 'psuQty') } else { 0 }
        if ($psuQty -le 0 -and $model) { $psuQty = [int](Get-WtField $model 'psuCount') }
        $psuQty = [Math]::Max(0, [Math]::Min(12, $psuQty))
        if ($psuQty -gt 0) {
            $psuPartId = if ($pwrObj) { [string](Get-WtField $pwrObj 'psuPartId') } else { '' }
            $psuRated = if ($psuPartId -and $Context.Catalog.PartsById.ContainsKey($psuPartId)) { [int](Get-WtField $Context.Catalog.PartsById[$psuPartId] 'ratedW') } else { 0 }
            $redTxt = if ($pwrObj) { [string](Get-WtField $pwrObj 'redundancy') } else { '' }
            $psuMeta = @($(if ($psuRated -gt 0) { "${psuRated}W" }), $redTxt) | Where-Object { $_ }
            $psuTitle = if ($psuQty -eq 1) { 'PSU 1' } else { "PSU 1-$psuQty" }
            if ($psuMeta.Count) { $psuTitle += " ($($psuMeta -join ', '))" }
            $psuNames = @(for ($pi = 1; $pi -le $psuQty; $pi++) { "PSU$pi" })
            $rearModDrafts.Add([pscustomobject]@{ Title = $psuTitle; Kind = 'psu'; Sub = ''; SlotRaw = ''; PortNames = $psuNames })
        }
    }

    # 후면 모듈 포트에 케이블 연결 매칭 + 도면 번호 부여
    $nextDrawNo = if ($isNumberPrinted) { 901 } else { 1 }
    $rearModules = [Collections.Generic.List[object]]::new()
    $portRows = [Collections.Generic.List[object]]::new()

    if ($frontSwitch) {
        foreach ($sp in $frontSwitch.Ports) {
            if ($sp.Connected) {
                $portRows.Add([pscustomobject][ordered]@{
                    DrawNo = $sp.DrawNo; Face = '전면'; PortName = $sp.Name; Cable = $sp.Cable
                    Use = $sp.Use; UseBrushKey = $sp.UseBrushKey; UseHex = $sp.UseHex
                })
            }
        }
    }
    foreach ($op in $frontOutlets) {
        if ($op.Connected) {
            $portRows.Add([pscustomobject][ordered]@{
                DrawNo = $op.DrawNo; Face = '전면'; PortName = $op.Name; Cable = $op.Cable
                Use = $op.Use; UseBrushKey = $op.UseBrushKey; UseHex = $op.UseHex
            })
        }
    }

    foreach ($md in $rearModDrafts) {
        $pObjs = [Collections.Generic.List[object]]::new()
        foreach ($pn in @($md.PortNames)) {
            & $addPortSuggest $pn
            $pk = $pn.ToLowerInvariant()
            $cb = if ($cableByPort.ContainsKey($pk)) { $cableByPort[$pk] } else { $null }
            $dNo = 0
            $uStyle = $null
            if ($cb) {
                [void]$matchedPortKeys.Add($pk)
                $dNo = $nextDrawNo; $nextDrawNo++
                $uStyle = Get-WtInfraUseStyle $cb.Use
                $portRows.Add([pscustomobject][ordered]@{
                    DrawNo = $dNo; Face = '후면'; PortName = $pn; Cable = $cb
                    Use = $cb.Use; UseBrushKey = $uStyle.BrushKey; UseHex = $uStyle.Hex
                })
            }
            $pObjs.Add([pscustomobject][ordered]@{
                Name = $pn; DrawNo = $dNo; Connected = ($null -ne $cb); Cable = $cb
                Use = $(if ($cb) { $cb.Use } else { '' })
                UseBrushKey = $(if ($uStyle) { $uStyle.BrushKey } else { '' })
                UseHex = $(if ($uStyle) { $uStyle.Hex } else { '' })
            })
        }
        $rearModules.Add([pscustomobject][ordered]@{
            Title = $md.Title; Kind = $md.Kind; Sub = $md.Sub; SlotRaw = $md.SlotRaw; Ports = $pObjs.ToArray()
        })
    }

    # 수동 입력된 커스텀 포트명 케이블도 누락 없이 추가 모듈로 표시한다.
    $unmatched = [Collections.Generic.List[object]]::new()
    foreach ($dc in $devCables) {
        $pk = ([string]$dc.MyPort).Trim().ToLowerInvariant()
        if ($pk -and -not $matchedPortKeys.Contains($pk)) {
            [void]$matchedPortKeys.Add($pk)
            & $addPortSuggest ([string]$dc.MyPort)
            $dNo = $nextDrawNo; $nextDrawNo++
            $uStyle = Get-WtInfraUseStyle $dc.Use
            $unmatched.Add([pscustomobject][ordered]@{
                Name = [string]$dc.MyPort; DrawNo = $dNo; Connected = $true; Cable = $dc
                Use = $dc.Use; UseBrushKey = $uStyle.BrushKey; UseHex = $uStyle.Hex
            })
            $portRows.Add([pscustomobject][ordered]@{
                DrawNo = $dNo; Face = $(if ($isSwitch) { '전면' } else { '후면' }); PortName = [string]$dc.MyPort; Cable = $dc
                Use = $dc.Use; UseBrushKey = $uStyle.BrushKey; UseHex = $uStyle.Hex
            })
        }
    }
    if ($unmatched.Count) {
        $rearModules.Add([pscustomobject][ordered]@{
            Title = '연결 포트'; Kind = 'extra'; Sub = ''; SlotRaw = ''; Ports = $unmatched.ToArray()
        })
    }

    # 실제 장비 섀시 구획(RearLayout): layoutTemplate 기준 실물 뒷면 배치 구조 생성
    $rearModArr = $rearModules.ToArray()
    $rearKind = if ($isSwitch) { 'sw1u' }
        elseif ($cat -ceq '스토리지' -or $layoutTpl -ceq 'unity2u') { 'unity2u' }
        elseif ($cat -ceq '디스크 선반 (DAE)' -or $layoutTpl -ceq 'dae2u') { 'dae2u' }
        elseif ($cat -ceq 'GPU 서버' -or $layoutTpl -ceq 'srv4u' -or $sizeU -ge 4) { 'srv4u' }
        elseif ($layoutTpl -ceq 'srv1u' -or ($cat -ceq '서버' -and $sizeU -eq 1)) { 'srv1u' }
        elseif ($layoutTpl -ceq 'srv2u' -or $cat -ceq '서버') { 'srv2u' }
        else { 'generic' }

    $psuMod = $null
    $sysMods = [Collections.Generic.List[object]]::new()
    $slotMods = [Collections.Generic.List[object]]::new()
    foreach ($rm in $rearModArr) {
        $slotIdentity = "$($rm.SlotRaw) $($rm.Title)"
        if ($rm.Kind -ceq 'psu') { $psuMod = $rm }
        elseif ($rm.Kind -in 'fixed', 'extra' -or ($slotIdentity -match '(?i)OCP|FlexibleLOM|rNDC|AIOM|Mezz')) { $sysMods.Add($rm) }
        else { $slotMods.Add($rm) }
    }

    $riserGroups = [Collections.Generic.List[object]]::new()
    if ($rearKind -eq 'srv2u' -and $slotMods.Count -gt 0) {
        $rBuckets = [ordered]@{}
        for ($ri = 0; $ri -lt $slotMods.Count; $ri++) {
            $sm = $slotMods[$ri]
            $full = "$($sm.SlotRaw) $($sm.Title) $($sm.Sub)"
            $rKey = if ($full -match '(?i)Primary|\bR1[A-Z]?\b|Riser\s*1|Riser\s*Right') { 'Riser 1 (Primary)' }
                elseif ($full -match '(?i)Secondary|\bR2[A-Z]?\b|Riser\s*2|Riser\s*Left') { 'Riser 2 (Secondary)' }
                elseif ($full -match '(?i)Tertiary|\bR3[A-Z]?\b|\bR4[A-Z]?\b|Riser\s*3|System\s*Board|\bBoard\b') { 'Riser 3 (Tertiary)' }
                else {
                    $colN = [int][Math]::Floor($ri * 3 / [Math]::Max(3, $slotMods.Count)) + 1
                    "Riser $colN"
                }
            if (-not $rBuckets.Contains($rKey)) { $rBuckets[$rKey] = [Collections.Generic.List[object]]::new() }
            $rBuckets[$rKey].Add($sm)
        }
        foreach ($rk in $rBuckets.Keys) {
            $riserGroups.Add([pscustomobject][ordered]@{ Title = $rk; Slots = $rBuckets[$rk].ToArray() })
        }
    }

    $spAMods = [Collections.Generic.List[object]]::new()
    $spBMods = [Collections.Generic.List[object]]::new()
    if ($rearKind -eq 'unity2u') {
        foreach ($rm in $rearModArr) {
            if ($rm.Kind -ceq 'psu') { continue }
            $aPorts = @($rm.Ports | Where-Object { $_.Name -match '(?i)^SPA|^N1|^C1' })
            $bPorts = @($rm.Ports | Where-Object { $_.Name -match '(?i)^SPB|^N2|^C2' })
            if ($aPorts.Count -gt 0 -and $bPorts.Count -gt 0) {
                $cleanTitle = ($rm.Title -replace '\s*\(SP A/B\)', '').Trim()
                $spAMods.Add([pscustomobject][ordered]@{ Title = $cleanTitle; Kind = $rm.Kind; Sub = ''; SlotRaw = $rm.SlotRaw; Ports = $aPorts })
                $spBMods.Add([pscustomobject][ordered]@{ Title = $cleanTitle; Kind = $rm.Kind; Sub = ''; SlotRaw = $rm.SlotRaw; Ports = $bPorts })
                continue
            }
            $tAll = "$($rm.SlotRaw) $($rm.Title) $($rm.Sub)"
            if ($aPorts.Count -gt 0 -or ($tAll -match '(?i)\bSP\s*A\b|Node\s*A|Canister\s*1' -and $tAll -notmatch '(?i)SP\s*A/B|Node\s*A/B|Canister\s*1/2')) {
                $spAMods.Add($rm)
            } elseif ($bPorts.Count -gt 0 -or $tAll -match '(?i)\bSP\s*B\b|Node\s*B|Canister\s*2') {
                $spBMods.Add($rm)
            } else {
                $spAMods.Add($rm)
            }
        }
    }

    $rearLayout = [pscustomobject][ordered]@{
        Kind = $rearKind
        Risers = $riserGroups.ToArray()
        SlotMods = $slotMods.ToArray()
        SystemMods = $sysMods.ToArray()
        PsuMod = $psuMod
        SpAMods = $spAMods.ToArray()
        SpBMods = $spBMods.ToArray()
        FanCount = if ($rearKind -eq 'sw1u') { 4 } else { 0 }
    }

    $sortedRows = @($portRows | Sort-Object DrawNo)
    [pscustomobject][ordered]@{
        Hw = $Hw; Id = $hwId; Name = [string]$Hw.name; Category = $cat; SizeU = $sizeU
        ModelLabel = $modelLabel; OwnerName = $ownerName; IsOtherTeam = $isOtherTeam
        LocationName = $locName; RackName = $rackName; UStart = $uStartVal
        MountSide = $mountSideVal; LayoutTemplate = $layoutTpl
        FrontKind = $frontKind; FrontSwitch = $frontSwitch; FrontBays = $frontBays
        FrontBayCols = $frontBayCols; FrontBayRows = $frontBayRows; FrontRaidGroups = $frontRaidGroups
        FrontOutlets = $frontOutlets
        RearModules = $rearModArr
        RearLayout = $rearLayout
        PortRows = $sortedRows
        AllPortNames = $allPortNames.ToArray()
        CableCount = $devCables.Count
    }
}

# 장비 1대의 포트 목록. 도면 모델(Get-WtInfraHwLayoutSpec)을 만들지 않고 같은 이름 규칙으로 계산한다.
# Group: 묶음 제목, Slot: 슬롯 이름(고정 포트는 ''), Disabled: CPU가 모자라 못 쓰는 슬롯의 포트, PartName: 슬롯 카드 이름
function Get-WtInfraHwPortEntries($Context, $Hw) {
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $cat = [string](Get-WtField $Hw 'category')
    $tpl = if ($model) { [string](Get-WtField $model 'layoutTemplate') } else { 'generic' }
    $out = [Collections.Generic.List[object]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $add = {
        param([string]$Group, [string]$Slot, [string]$Name, [bool]$Disabled, [string]$PartName)
        if ($Name -and $seen.Add($Name)) { $out.Add([pscustomobject]@{ Group = $Group; Slot = $Slot; Name = $Name; Disabled = $Disabled; PartName = $PartName }) }
    }

    if (($cat -in '네트워크 스위치', 'SAN 스위치') -or ($tpl -in 'sw1u', 'san1u')) {
        $devCables = @(Get-WtInfraDeviceCables $Context ([string](Get-WtField $Hw 'id')))
        foreach ($sp in (Get-WtInfraSwitchFrontSpec $model $cat $devCables).Ports) { & $add '전면 포트' '' $sp.Name $false '' }
    } elseif ($cat -in 'PDU', '패치패널') {
        $pfx = if ($cat -ceq 'PDU') { '#' } else { 'P' }
        $grp = if ($cat -ceq 'PDU') { '아울렛' } else { '패치 포트' }
        for ($oi = 1; $oi -le 24; $oi++) { & $add $grp '' "$pfx$oi" $false '' }
    }
    foreach ($fm in @(Get-WtInfraFixedRearModules $model $cat)) {
        foreach ($pn in @($fm.PortNames)) { & $add $fm.Title '' $pn $false '' }
    }
    $slotStates = @(Get-WtInfraHwSlotStates $Context $Hw)
    for ($si = 0; $si -lt $slotStates.Count; $si++) {
        $ss = $slotStates[$si]
        if (-not $ss.PartId -or -not $Context.Catalog.PartsById.ContainsKey($ss.PartId)) { continue }
        foreach ($pn in @(Get-WtInfraSlotPortNames $ss.Slot $si $Context.Catalog.PartsById[$ss.PartId])) { & $add $ss.Slot $ss.Slot $pn (-not $ss.Enabled) $ss.PartName }
    }
    if ($cat -notin 'PDU', '패치패널') {
        $pwrObj = Get-WtField $Hw 'power'
        $pq = if ($pwrObj) { [int](Get-WtField $pwrObj 'psuQty') } else { 0 }
        if ($pq -le 0 -and $model) { $pq = [int](Get-WtField $model 'psuCount') }
        $pq = [Math]::Max(0, [Math]::Min(12, $pq))
        for ($pi = 1; $pi -le $pq; $pi++) { & $add '전원' '' "PSU$pi" $false '' }
    }
    $out.ToArray()
}

# 케이블 모달의 포트 후보: 쓸 수 있는 모델 포트 + 이미 케이블이 꽂힌 직접 입력 포트(string[] 계약 유지)
function Get-WtInfraHwPorts($Context, [string]$HwId) {
    if (-not $HwId -or -not $Context.HwById.ContainsKey($HwId)) { return @() }
    $names = [Collections.Generic.List[string]]::new()
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($pe in @(Get-WtInfraHwPortEntries $Context $Context.HwById[$HwId])) {
        if (-not $pe.Disabled -and $seen.Add($pe.Name)) { $names.Add($pe.Name) }
    }
    foreach ($dc in @(Get-WtInfraDeviceCables $Context $HwId)) {
        $pn = [string]$dc.MyPort
        if ($pn -and $seen.Add($pn)) { $names.Add($pn) }
    }
    $names.ToArray()
}

# ---- 랙 실장도 모델 (O(K) 인덱스 조회 + Stamp 캐시, 앞/뒤 분리, 복수 0U PDU, U 겹침/초과 경고)
function Get-WtInfraRackLayout($Context, [string]$RackId, [switch]$SkipInit) {
    if (-not $SkipInit) { Initialize-WtInfraHw $Context }
    $cacheKey = "$($Context.HwStamp)|$($Context.LookupsStamp)"
    if ($Context.RackLayoutCacheKey -cne $cacheKey) {
        $Context.RackLayoutCache = @{}
        $Context.RackLayoutCacheKey = $cacheKey
    }
    if ($RackId -and $Context.RackLayoutCache.ContainsKey($RackId)) { return $Context.RackLayoutCache[$RackId] }

    $rackEntry = Get-WtInfraLookupEntry $Context 'racks' $RackId
    $rackName = if ($rackEntry) { [string]$rackEntry.name } else { $RackId }
    $locId = if ($rackEntry) { [string](Get-WtField $rackEntry 'locationId') } else { '' }
    $locName = Get-WtInfraLookupName $Context 'locations' $locId
    $totalU = if ($rackEntry -and [int](Get-WtField $rackEntry 'totalU') -gt 0) { [int]$rackEntry.totalU } else { 42 }

    $uDevs = [Collections.Generic.List[object]]::new()
    $leftPdus = [Collections.Generic.List[object]]::new()
    $rightPdus = [Collections.Generic.List[object]]::new()
    $shelfDevs = [Collections.Generic.List[object]]::new()
    $floorDevs = [Collections.Generic.List[object]]::new()

    $frontOcc = @{}   # U -> List[deviceEntry]
    $rearOcc = @{}    # U -> List[deviceEntry]
    $totalDcW = 0
    $totalEffW = 0
    $infraCnt = 0
    $otherCnt = 0
    $warnings = [Collections.Generic.List[string]]::new()

    $rackHws = if ($RackId -and $Context.HwByRackId.ContainsKey($RackId)) { @($Context.HwByRackId[$RackId]) } else { @() }
    foreach ($hw in $rackHws) {
        $ms = [string](Get-WtField $hw 'mountSide')
        $sizeU = Get-WtInfraHwSizeU $Context $hw
        $uStart = [int](Get-WtField $hw 'uStart')
        if ($sizeU -le 0 -and $uStart -ge 1 -and $ms -in '앞뒤 전체', '전면', '후면', '') { $sizeU = 1 }
        $mid = [string](Get-WtField $hw 'modelId')
        $mLabel = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { Get-WtInfraModelLabel $Context.Catalog.ModelsById[$mid] } else { '' }
        $ownName = Get-WtInfraLookupName $Context 'owners' ([string](Get-WtField $hw 'ownerId'))
        $isOther = ($ownName -and $ownName -cne '인프라팀' -and $ownName -cne '사내 인프라팀')
        $pwr = Get-WtInfraHwPower $Context $hw
        $totalDcW += $pwr.DcW
        $totalEffW += $pwr.EffectiveW
        if ($pwr.OverLimit) {
            $warnings.Add("$($hw.name): 적용 전력($($pwr.EffectiveW)W)이 PSU 안전 한도($($pwr.SafeLimitW)W)를 초과합니다.")
        }

        $entry = [pscustomobject][ordered]@{
            Hw = $hw; Id = [string]$hw.id; Name = [string]$hw.name; Category = [string]$hw.category
            ModelLabel = $mLabel; OwnerName = $ownName; IsOtherTeam = $isOther
            UStart = $uStart; UEnd = $(if ($sizeU -gt 0) { $uStart + $sizeU - 1 } else { 0 })
            SizeU = $sizeU; MountSide = $ms; Power = $pwr
            Style = (Get-WtInfraCategoryStyle ([string]$hw.category) $isOther)
            HasOverlap = $false; OutOfRange = $false
            Feed = $(if ($hw.pdu) { [string](Get-WtField $hw.pdu 'feed') } else { '' })
        }

        if ($ms -ceq '0U 좌') { $leftPdus.Add($entry); continue }
        if ($ms -ceq '0U 우') { $rightPdus.Add($entry); continue }
        if ($ms -ceq '선반') { $shelfDevs.Add($entry); continue }
        if ($ms -ceq '바닥 (타워)') { $floorDevs.Add($entry); continue }
        if ($sizeU -le 0) {
            # 0U 장비인데 좌/우 지정 안 된 경우 좌측 PDU로 수용
            if ([string]$hw.category -ceq 'PDU') { $leftPdus.Add($entry) } else { $shelfDevs.Add($entry) }
            continue
        }

        if ($isOther) { $otherCnt++ } else { $infraCnt++ }
        if ($uStart -lt 1 -or $entry.UEnd -gt $totalU) {
            $entry.OutOfRange = $true
            $warnings.Add("$($entry.Name): U$uStart~$($entry.UEnd) 위치가 랙 크기(${totalU}U) 범위를 벗어났습니다.")
        }
        $onFront = ($ms -in '앞뒤 전체', '전면', '')
        $onRear = ($ms -in '앞뒤 전체', '후면', '')
        for ($u = [Math]::Max(1, $uStart); $u -le [Math]::Min($totalU, $entry.UEnd); $u++) {
            if ($onFront) {
                if (-not $frontOcc.ContainsKey($u)) { $frontOcc[$u] = [Collections.Generic.List[object]]::new() }
                $frontOcc[$u].Add($entry)
            }
            if ($onRear) {
                if (-not $rearOcc.ContainsKey($u)) { $rearOcc[$u] = [Collections.Generic.List[object]]::new() }
                $rearOcc[$u].Add($entry)
            }
        }
        $uDevs.Add($entry)
    }

    # 앞면 / 뒷면 별도 U 겹침 판정 (앞 1U 스위치 + 뒤 1U 수평 PDU 같은 U 동시 장착은 정상 허용)
    $overlapPairs = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($sideInfo in @(@('전면', $frontOcc), @('후면', $rearOcc))) {
        $sideName = $sideInfo[0]; $occMap = $sideInfo[1]
        foreach ($uKey in ($occMap.Keys | Sort-Object)) {
            $listAtU = $occMap[$uKey]
            if ($listAtU.Count -gt 1) {
                foreach ($de in $listAtU) { $de.HasOverlap = $true }
                $names = (@($listAtU | ForEach-Object { $_.Name } | Sort-Object) -join ', ')
                $sig = "$sideName|$names"
                if ($overlapPairs.Add($sig)) {
                    $warnings.Add("U 겹침 ($sideName U$uKey): $names")
                }
            }
        }
    }

    $usedAny = [Collections.Generic.HashSet[int]]::new()
    foreach ($k in $frontOcc.Keys) { [void]$usedAny.Add($k) }
    foreach ($k in $rearOcc.Keys) { [void]$usedAny.Add($k) }

    $sortedU = @($uDevs | Sort-Object -Property @{ Expression = 'UStart'; Descending = $true }, Name)
    $frontList = @($sortedU.Where({ $_.MountSide -in '앞뒤 전체', '전면', '' }))
    $rearList = @($sortedU.Where({ $_.MountSide -in '앞뒤 전체', '후면', '' }))

    $result = [pscustomobject][ordered]@{
        RackId = $RackId; RackName = $rackName; LocationId = $locId; LocationName = $locName; TotalU = $totalU
        AllUDevices = $sortedU; FrontDevices = $frontList; RearDevices = $rearList
        LeftPdus = $leftPdus.ToArray(); RightPdus = $rightPdus.ToArray()
        ShelfDevices = $shelfDevs.ToArray(); FloorDevices = $floorDevs.ToArray()
        UsedU = $usedAny.Count; UsedUFront = $frontOcc.Count; UsedURear = $rearOcc.Count
        UsedPct = if ($totalU -gt 0) { [int][Math]::Min(100, [Math]::Round(($usedAny.Count / [double]$totalU) * 100)) } else { 0 }
        TotalDcW = $totalDcW; TotalEffectiveW = $totalEffW; TotalKw = [Math]::Round($totalEffW / 1000.0, 2)
        InfraCount = $infraCnt; OtherCount = $otherCnt
        Warnings = $warnings.ToArray()
    }
    if ($RackId) { $Context.RackLayoutCache[$RackId] = $result }
    $result
}

# ---- 상면도용 위치별 랙 집계 모델
function Get-WtInfraFloorMetrics($Context, [string]$LocationId) {
    # 상면도를 읽을 때 장비와 기준 정보까지 같은 읽기 동작에서 확인한다.
    $plan = Invoke-WtReadAction { Get-WtInfraFloorPlan $Context $LocationId }
    $locRacks = @(foreach ($rack in $Context.Lookups.racks) { if ([string]$rack.locationId -ceq $LocationId) { $rack } })
    $metricsByRack = @{}
    $totalDevs = 0
    $totalW = 0
    foreach ($rk in $locRacks) {
        $rl = Get-WtInfraRackLayout $Context ([string]$rk.id) -SkipInit
        $metricsByRack[[string]$rk.id] = $rl
        $totalDevs += $rl.AllUDevices.Count
        $totalW += $rl.TotalEffectiveW
    }
    $placedIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($it in @((Get-WtField $plan 'items'))) {
        if ([string]$it.kind -ceq 'rack' -and [string]$it.rackId) { [void]$placedIds.Add([string]$it.rackId) }
    }
    $unplaced = @($locRacks.Where({ -not $placedIds.Contains([string]$_.id) }))

    [pscustomobject][ordered]@{
        LocationId = $LocationId
        LocationName = (Get-WtInfraLookupName $Context 'locations' $LocationId)
        Plan = $plan
        Racks = $locRacks
        UnplacedRacks = $unplaced
        RackMetricsById = $metricsByRack
        TotalRacks = $locRacks.Count
        PlacedRacks = $placedIds.Count
        TotalDevices = $totalDevs
        TotalKw = [Math]::Round($totalW / 1000.0, 2)
    }
}

# ---- VM 구성도 모델 (os.json SSOT -> 플랫폼 / 클러스터 / 호스트 / VM / 데이터스토어)
function Test-WtInfraDateExpired([string]$DateStr) {
    if (-not $DateStr) { return $false }
    $dt = [datetime]::MinValue
    if ([datetime]::TryParseExact($DateStr.Trim(), 'yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$dt)) {
        return ($dt.Date -lt [datetime]::Today)
    }
    $false
}

function Get-WtInfraVmTopology($Context) {
    Initialize-WtInfraOs $Context
    $hostsById = @{}
    foreach ($o in $Context.OsItems) {
        if ([string]$o.hostType -ceq '하이퍼바이저') { $hostsById[[string]$o.id] = $o }
    }

    # 호스트별 대표 플랫폼/클러스터 추론 (호스트 자체 vmSpec 또는 소속 VM의 vmSpec에서)
    $hostClusterMap = @{}
    foreach ($hid in $hostsById.Keys) {
        $hObj = $hostsById[$hid]
        $vs = Get-WtField $hObj 'vmSpec'
        $pfId = if ($vs) { [string](Get-WtField $vs 'platformId') } else { '' }
        $clId = if ($vs) { [string](Get-WtField $vs 'clusterId') } else { '' }
        $childVms = if ($Context.VmsByHostId.ContainsKey($hid)) { @($Context.VmsByHostId[$hid]) } else { @() }
        if (-not $clId -and $childVms.Count) {
            foreach ($cv in $childVms) {
                $cvs = Get-WtField $cv 'vmSpec'
                if ($cvs -and [string](Get-WtField $cvs 'clusterId')) {
                    $clId = [string]$cvs.clusterId
                    if (-not $pfId) { $pfId = [string](Get-WtField $cvs 'platformId') }
                    break
                }
            }
        }
        if (-not $pfId) {
            if ($childVms.Count -and $childVms[0].vmSpec -and [string]$childVms[0].vmSpec.platformId) {
                $pfId = [string]$childVms[0].vmSpec.platformId
            } else {
                $catId = [string](Get-WtField $hObj 'osCatalogId')
                if ($catId -like 'os-esxi*') { $pfId = 'pf-vmware' }
                elseif ($catId -like 'os-citrix*') { $pfId = 'pf-citrix' }
            }
        }
        $hostClusterMap[$hid] = @{ PlatformId = $pfId; ClusterId = $clId }
    }

    $clusterBuckets = [ordered]@{}
    $ensureBucket = {
        param([string]$pfId, [string]$clId)
        $key = "$pfId|$clId"
        if (-not $clusterBuckets.Contains($key)) {
            $clName = if ($clId) { Get-WtInfraLookupName $Context 'clusters' $clId } else { '미지정 클러스터' }
            $pfName = if ($pfId) { Get-WtInfraLookupName $Context 'platforms' $pfId } else { '가상화' }
            $clusterBuckets[$key] = [pscustomobject][ordered]@{
                Key = $key; PlatformId = $pfId; PlatformName = $pfName; ClusterId = $clId; ClusterName = $clName
                Hosts = [Collections.Generic.List[object]]::new()
                UnassignedVms = [Collections.Generic.List[object]]::new()
                DatastoreMap = [ordered]@{}
            }
        }
        $clusterBuckets[$key]
    }

    $makeVmNode = {
        param($vmObj, $bucket)
        $vs = Get-WtField $vmObj 'vmSpec'
        $osCatId = [string](Get-WtField $vmObj 'osCatalogId')
        $osCat = if ($osCatId -and $Context.Catalog.OsById.ContainsKey($osCatId)) { $Context.Catalog.OsById[$osCatId] } else { $null }
        $osName = if ($osCat) { [string]$osCat.name } else { $osCatId }
        $lic = Get-WtField $vmObj 'license'
        $eoslDate = if ($lic -and [string](Get-WtField $lic 'eoslConfirmed')) { [string]$lic.eoslConfirmed } elseif ($osCat) { [string](Get-WtField $osCat 'refEoSL') } else { '' }
        $nets = @((Get-WtField $vmObj 'networks'))
        $firstIp = if ($nets.Count) { [string]$nets[0].ip } else { '' }
        $swNames = @(foreach ($s in @((Get-WtField $vmObj 'swList'))) {
            $sid = [string]$s.swId
            if ($sid -and $Context.Catalog.SwById.ContainsKey($sid)) { [string]$Context.Catalog.SwById[$sid].name } elseif ($sid) { $sid }
        })
        $swSummary = if ($swNames.Count -eq 0) { '' } elseif ($swNames.Count -le 2) { $swNames -join ', ' } else { "$(($swNames[0..1]) -join ', ') 외 $($swNames.Count - 2)" }
        $dsId = if ($vs) { [string](Get-WtField $vs 'datastoreId') } else { '' }
        $dsName = Get-WtInfraLookupName $Context 'datastores' $dsId
        $vdisk = if ($vs) { [int](Get-WtField $vs 'vdiskGB') } else { 0 }
        if ($dsId -and $bucket) {
            if (-not $bucket.DatastoreMap.Contains($dsId)) {
                $bucket.DatastoreMap[$dsId] = [pscustomobject][ordered]@{ Id = $dsId; Name = $dsName; VmCount = 0; TotalDiskGB = 0 }
            }
            $bucket.DatastoreMap[$dsId].VmCount++
            $bucket.DatastoreMap[$dsId].TotalDiskGB += $vdisk
        }
        [pscustomobject][ordered]@{
            Os = $vmObj; Id = [string]$vmObj.id; Hostname = [string]$vmObj.hostname
            OsName = $osName; PrimaryIp = $firstIp
            Vcpu = if ($vs) { [int](Get-WtField $vs 'vcpu') } else { 0 }
            VramGB = if ($vs) { [int](Get-WtField $vs 'vramGB') } else { 0 }
            VdiskGB = $vdisk; DatastoreName = $dsName
            BusinessName = (Get-WtInfraLookupName $Context 'businesses' ([string]$vmObj.businessId))
            SwSummary = $swSummary
            Status = (Get-WtInfraStatusInfo $Context ([string]$vmObj.statusId))
            EoslDate = $eoslDate
            IsEoslExpired = (Test-WtInfraDateExpired $eoslDate)
        }
    }

    foreach ($hid in ($hostsById.Keys | Sort-Object { [string]$hostsById[$_].hostname })) {
        $hObj = $hostsById[$hid]
        $hc = $hostClusterMap[$hid]
        $bucket = & $ensureBucket $hc.PlatformId $hc.ClusterId
        $hvSum = Get-WtInfraHypervisorSummary $Context $hid
        $hwId = [string](Get-WtField $hObj 'hwId')
        $hwObj = if ($hwId -and $Context.HwById.ContainsKey($hwId)) { $Context.HwById[$hwId] } else { $null }
        $rackName = if ($hwObj) { Get-WtInfraLookupName $Context 'racks' ([string]$hwObj.rackId) } else { '' }
        $mLabel = if ($hwObj -and $hwObj.modelId -and $Context.Catalog.ModelsById.ContainsKey([string]$hwObj.modelId)) { Get-WtInfraModelLabel $Context.Catalog.ModelsById[[string]$hwObj.modelId] } else { '' }
        $nets = @((Get-WtField $hObj 'networks'))
        $firstIp = if ($nets.Count) { [string]$nets[0].ip } else { '' }
        $vmNodes = @(foreach ($vm in ($hvSum.Vms | Sort-Object hostname)) { & $makeVmNode $vm $bucket })
        $bucket.Hosts.Add([pscustomobject][ordered]@{
            Os = $hObj; Id = $hid; Hostname = [string]$hObj.hostname; PrimaryIp = $firstIp
            HwId = $hwId; HwName = $(if ($hwObj) { [string]$hwObj.name } else { '' })
            RackName = $rackName; UStart = $(if ($hwObj) { [int]$hwObj.uStart } else { 0 }); ModelLabel = $mLabel
            Summary = $hvSum; Vms = $vmNodes
        })
    }

    # 호스트 미지정 VM 수집
    foreach ($o in ($Context.OsItems | Where-Object { [string]$_.hostType -ceq 'VM' } | Sort-Object hostname)) {
        $vs = Get-WtField $o 'vmSpec'
        $hostRef = if ($vs) { [string](Get-WtField $vs 'hostOsId') } else { '' }
        if ($hostRef -and $hostsById.ContainsKey($hostRef)) { continue }
        $pfId = if ($vs) { [string](Get-WtField $vs 'platformId') } else { '' }
        $clId = if ($vs) { [string](Get-WtField $vs 'clusterId') } else { '' }
        $bucket = & $ensureBucket $pfId $clId
        $bucket.UnassignedVms.Add((& $makeVmNode $o $bucket))
    }

    $clusters = [Collections.Generic.List[object]]::new()
    $totalHosts = 0; $totalVms = 0
    foreach ($b in $clusterBuckets.Values) {
        $vmCnt = $b.UnassignedVms.Count
        $vcpuCnt = 0; $vramCnt = 0
        foreach ($h in $b.Hosts) {
            $vmCnt += $h.Vms.Count
            $vcpuCnt += $h.Summary.VcpuTotal
            $vramCnt += $h.Summary.VramTotalGB
        }
        foreach ($uv in $b.UnassignedVms) { $vcpuCnt += $uv.Vcpu; $vramCnt += $uv.VramGB }
        $totalHosts += $b.Hosts.Count
        $totalVms += $vmCnt
        $clusters.Add([pscustomobject][ordered]@{
            Key = $b.Key; PlatformId = $b.PlatformId; PlatformName = $b.PlatformName
            ClusterId = $b.ClusterId; ClusterName = $b.ClusterName
            Hosts = $b.Hosts.ToArray(); UnassignedVms = $b.UnassignedVms.ToArray()
            Datastores = @($b.DatastoreMap.Values)
            HostCount = $b.Hosts.Count; VmCount = $vmCnt; VcpuTotal = $vcpuCnt; VramTotalGB = $vramCnt
        })
    }

    [pscustomobject][ordered]@{
        Clusters = $clusters.ToArray()
        ClusterCount = $clusters.Count
        HostCount = $totalHosts
        VmCount = $totalVms
    }
}

Export-ModuleMember -Function Get-WtInfraUseStyle, Get-WtInfraUsePalette, Get-WtInfraCategoryStyle,
    Expand-WtInfraBaySpec, Get-WtInfraDiskShortLabel, Get-WtInfraHwLayoutSpec, Get-WtInfraHwPortEntries, Get-WtInfraHwPorts,
    Get-WtInfraRackLayout, Get-WtInfraFloorMetrics, Test-WtInfraDateExpired, Get-WtInfraVmTopology
