<#
.SYNOPSIS
    인프라 모듈(HW / OS / VM / SW)의 저장, 기준 정보, 카탈로그, 파서, Diff/이력, 성능, 화면을 임시 데이터로 검사한다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 창을 띄우지 않으며 실제 데이터 폴더(문서\WorkTool)를 쓰지 않는다.
    모든 테스트 데이터는 가짜 값이다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/infra/Test-Infra.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Workflows.psm1') -Force -DisableNameChecking
foreach ($file in 'Infra', 'InfraCableView', 'InfraCatalog', 'InfraData', 'InfraDiagramModel', 'InfraDiagramView', 'InfraDiff', 'InfraExport', 'InfraHwView', 'InfraOsView', 'InfraParser', 'InfraUi') {
    Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking
}

$test = New-WtTestData 'infra'
try {
    # ---- 1. 초기 로드 · 기준 정보 고정 ID · 이름 변경 · 삭제 보호 --------------------------------
    $ctx = New-WtInfraContext
    Initialize-WtInfraHw $ctx
    Wait-WtTestWrites
    Assert-WtTest '인프라 초기화: 기본 기준 정보와 내장 카탈로그를 읽고 O(1) 인덱스를 만든다' (
        $ctx.LookupsLoaded -and -not $ctx.LookupsReadOnly -and $ctx.Catalog.Models.Count -ge 20 -and
        $ctx.Catalog.Parts.Count -ge 25 -and $ctx.Catalog.OsList.Count -ge 15 -and $ctx.Catalog.SwList.Count -ge 10 -and
        $ctx.Catalog.SwById['sw-ontune'].vendor -ceq '팀스톤')

    $loc2 = Add-WtInfraLookupItem -Context $ctx -Table 'locations' -Name 'DC2 전산실'
    $batch = Add-WtInfraLookupBatch -Context $ctx -Table 'racks' -MultilineText "DC2-R01`nDC2-R022`nDC2-R01`n" -Extra @{ locationId = $loc2.id }
    Assert-WtTest '기준 정보 일괄 추가: 중복 제외 후 새 랙만 추가한다' ($batch.Added -eq 2 -and $batch.Skipped -eq 1)
    $rackTypo = @($ctx.Lookups.racks | Where-Object { $_.name -ceq 'DC2-R022' })[0]
    $rackOk = @($ctx.Lookups.racks | Where-Object { $_.name -ceq 'DC2-R01' })[0]

    # HW 생성 · 슬롯 CPU 제약 · 전력 계산 · 저장
    $hw1 = New-WtInfraHwRecord -Context $ctx -ModelId 'm-hpe-dl380g10-8sff' -Name 'SRV-01'
    $hw1.locationId = $loc2.id
    $hw1.rackId = $rackTypo.id
    $hw1.uStart = 10
    $hw1.compute.cpuPartId = 'p-cpu-4214r'
    $hw1.compute.cpuQty = 1
    $hw1.compute.ramPartId = 'p-ram-32g-3200'
    $hw1.compute.ramQty = 4
    $hw1.slots[0].partId = 'p-nic-x710-2p10g'
    $hw1.slots[3].partId = 'p-hba-qle2772-32g'  # Slot 4 (minCpu = 2)
    $hw1.bays[0].partId = 'p-dsk-960g-sata'
    $hw1.bays[1].partId = 'p-dsk-960g-sata'
    $hw1.bays[2].partId = 'p-dsk-960g-sata'
    $hw1.raids = @([pscustomobject][ordered]@{
        name = 'VD0'; controller = 'HW RAID'; level = 'RAID 1'; bays = '1-2'; spareBays = '3'; size = '960GB'; cachePolicy = ''
    })
    $hw1.power.psuPartId = 'p-psu-800w'
    $hw1.power.psuQty = 2
    $hw1.power.redundancy = '1+1'

    $slots1Cpu = @(Get-WtInfraHwSlotStates $ctx $hw1)
    Assert-WtTest 'HW 슬롯 CPU 제약: CPU 1개일 때 minCpu=2 슬롯이 비활성화된다' (
        $slots1Cpu[0].Enabled -and -not $slots1Cpu[3].Enabled -and $slots1Cpu[0].Ports -ceq '10G SFP+ x2')
    $hw1.compute.cpuQty = 2
    $slots2Cpu = @(Get-WtInfraHwSlotStates $ctx $hw1)
    Assert-WtTest 'HW 슬롯 CPU 제약: CPU 2개로 늘리면 minCpu=2 슬롯이 활성화된다' ($slots2Cpu[3].Enabled)

    $spares = Get-WtInfraHwHotSpareBays $hw1
    Assert-WtTest 'HW 물리 디스크 베이: RAID 예비 베이 지정에서 예비 역할이 자동 파생된다' ($spares.Contains(3) -and -not $spares.Contains(1))

    $pwr1 = Get-WtInfraHwPower $ctx $hw1
    # 공식 스펙 DC: chassis 90 + cpu 100*2 + ram 7*4 + slot(X710 5 + QLE2772 13) + disk 4*3 = 90+200+28+18+12 = 348W, AC = round(348/0.9)=387W
    Assert-WtTest 'HW 전력 계산: DC 합계 · AC 추정(90%) · 1+1 PSU 안전 한도 계산이 맞다' (
        $pwr1.DcW -eq 348 -and $pwr1.AcEstW -eq 387 -and $pwr1.SafeLimitW -eq 800 -and -not $pwr1.OverLimit)

    $savedHw1 = Save-WtInfraHwRecord -Context $ctx -Draft $hw1
    Wait-WtTestWrites
    Assert-WtTest 'HW 크기(U): 레코드에 sizeU를 중복 저장하지 않고 모델에서 읽기 전용 파생한다' (
        $null -eq (Get-WtField $savedHw1 'sizeU') -and (Get-WtInfraHwSizeU $ctx $savedHw1) -eq 2)

    # GPU 서버 4 PSU (2+2) + XE9780 10U / 12 PSU (6+6) + 같은 랙 복수 0U PDU 4개 등록
    $gpu = New-WtInfraHwRecord -Context $ctx -ModelId 'm-smci-as4125gs-tnrt2' -Name 'GPU-NODE-01'
    $gpu.locationId = $loc2.id; $gpu.rackId = $rackTypo.id; $gpu.uStart = 20
    $gpu.compute.cpuPartId = 'p-cpu-9354'; $gpu.compute.cpuQty = 2
    $gpu.compute.gpuPartId = 'p-gpu-h100-sxm5'; $gpu.compute.gpuQty = 8
    $gpu.power.psuPartId = 'p-psu-3000w'; $gpu.power.psuQty = 4; $gpu.power.redundancy = '2+2'
    $gpuPwr = Get-WtInfraHwPower $ctx $gpu
    Assert-WtTest 'GPU 서버 4 PSU (2+2): 안전 한도 6000W 및 한도 초과 감지' (
        $gpuPwr.SafeLimitW -eq 6000 -and $gpuPwr.AcEstW -gt 6000 -and $gpuPwr.OverLimit)
    $null = Save-WtInfraHwRecord -Context $ctx -Draft $gpu

    $xe = New-WtInfraHwRecord -Context $ctx -ModelId 'm-dell-xe9780-16e3s' -Name 'AI-XE9780-01'
    $xe.compute.cpuPartId = 'p-cpu-6767p'; $xe.compute.cpuQty = 2
    $xe.compute.gpuPartId = 'p-gpu-b200-sxm'; $xe.compute.gpuQty = 8
    $xe.power.psuPartId = 'p-psu-3200w'
    $xePwr = Get-WtInfraHwPower $ctx $xe
    Assert-WtTest 'XE9780 공식 사양: 10U · 12 PSU (6+6) · 안전 한도 19200W 계산' (
        (Get-WtInfraHwSizeU $ctx $xe) -eq 10 -and $xe.power.psuQty -eq 12 -and $xe.power.redundancy -ceq '6+6' -and $xePwr.SafeLimitW -eq 19200)

    foreach ($pIdx in 1..4) {
        $pduRec = New-WtInfraHwRecord -Context $ctx -ModelId 'm-generic-pdu-0u' -Name "PDU-0$pIdx"
        $pduRec.locationId = $loc2.id; $pduRec.rackId = $rackTypo.id
        $pduRec.mountSide = if ($pIdx -le 2) { '0U 좌' } else { '0U 우' }
        $pduRec.pdu.feed = if ($pIdx % 2 -eq 1) { 'A계통' } else { 'B계통' }
        $null = Save-WtInfraHwRecord -Context $ctx -Draft $pduRec
    }
    Assert-WtTest '복수 0U PDU: 한 랙에 0U 좌/우 PDU 4대 이상 등록된다' (
        @($ctx.HwItems | Where-Object { $_.rackId -ceq $rackTypo.id -and $_.category -ceq 'PDU' }).Count -eq 4)

    # 고정 ID 이름 변경 (단일 파일 저장만으로 전 장비 반영)
    [void](Rename-WtInfraLookupItem -Context $ctx -Table 'racks' -Id $rackTypo.id -NewName 'DC2-R02')
    Assert-WtTest '기준 정보 고정 ID 이름 변경: lookups 1파일만 바꿔도 모든 장비에 즉시 반영된다' (
        (Get-WtInfraLookupName $ctx 'racks' $ctx.HwById[$savedHw1.id].rackId) -ceq 'DC2-R02')

    # 사용 중인 기준 정보 삭제 차단 + 대체 치환 후 삭제
    $blockedDel = Remove-WtInfraLookupItem -Context $ctx -Table 'racks' -Id $rackTypo.id
    Assert-WtTest '기준 정보 삭제 보호: 사용 중인 랙은 대체 항목 없이 삭제가 차단된다' (
        -not $blockedDel.Ok -and $blockedDel.RefCount -eq 6)
    $replacedDel = Remove-WtInfraLookupItem -Context $ctx -Table 'racks' -Id $rackTypo.id -ReplaceWithId $rackOk.id
    Assert-WtTest '기준 정보 치환 삭제: 참조 장비를 대체 랙으로 옮긴 뒤 삭제한다' (
        $replacedDel.Ok -and $ctx.HwById[$savedHw1.id].rackId -ceq $rackOk.id)

    # ---- 2. 외부 수정 충돌 감지 (낙관적 잠금) -----------------------------------------------------
    $beforeConflict = $ctx.HwById[$savedHw1.id]
    $editConflict = Copy-WtItem $beforeConflict
    $editConflict.note = '내 수정'
    # 외부에서 파일 변경 흉내
    $extStore = Open-WtStore 'infra/hw' 1
    $extItems = @(Copy-WtItem $extStore.Items)
    foreach ($ei in $extItems) { if ($ei.id -ceq $savedHw1.id) { $ei.note = '외부 수정' } }
    [void](Save-WtStore -Store $extStore -Items $extItems)
    Wait-WtTestWrites
    $conflictMsg = ''
    try { [void](Save-WtInfraHwRecord -Context $ctx -Draft $editConflict -Before $beforeConflict) } catch { $conflictMsg = $_.Exception.Message }
    Assert-WtTest '단건 CoW 충돌 방어: 같은 항목이 외부에서 바뀐 경우 덮어쓰지 않고 예외를 낸다' ($conflictMsg -like '*먼저 수정*')
    Initialize-WtInfraHw $ctx -Force

    # ---- 3. 손상된 lookups.json 폴백 보호 (원본 덮어쓰기 금지) ------------------------------------
    $corruptTest = New-WtTestData 'infra-corrupt'
    try {
        $badPath = Get-WtStorePath 'infra/lookups'
        [void][IO.Directory]::CreateDirectory((Split-Path $badPath -Parent))
        [IO.File]::WriteAllText($badPath, '{ broken json !!!', [Text.UTF8Encoding]::new($false))
        $badCtx = New-WtInfraContext
        Initialize-WtInfraHw $badCtx
        $saveBlocked = ''
        try { [void](Add-WtInfraLookupItem -Context $badCtx -Table 'locations' -Name '새위치') } catch { $saveBlocked = $_.Exception.Message }
        Assert-WtTest '손상 lookups.json 보호: 읽기 전용 기본 폴백으로 표시하고 원본을 절대 덮어쓰지 않는다' (
            $badCtx.LookupsReadOnly -and $badCtx.LookupsError -and $saveBlocked -like '*읽기 전용*' -and
            [IO.File]::ReadAllText($badPath) -ceq '{ broken json !!!')
    } finally {
        Remove-WtTestData $corruptTest
        Set-WtAppRoot $test.App
        Initialize-WtInfraHw $ctx -Force
    }

    # ---- 4. 공개 카탈로그 오프라인 가져오기 · 로컬 항목 보존 · 중복 ID 거부 ----------------------
    $catTmp = Join-Path $test.Root 'import-sw.json'
    [IO.File]::WriteAllText($catTmp, (@{
        kind = 'sw'
        items = @(
            @{ id = 'sw-custom-ref'; cat = '모니터링'; vendor = '샘플벤더'; name = 'SampleMonitor'; defaultPort = '9100'; pkgKeys = @('samplemon') }
        )
    } | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
    $localId = Save-WtInfraLocalCatalogItem -Catalog $ctx.Catalog -Kind 'sw' -Item ([pscustomobject]@{
        id = 'sw-local-only'; cat = '내부'; vendor = '자체'; name = 'LocalTool'; defaultPort = '9999'; pkgKeys = @('localtool')
    })
    $impRes = Import-WtInfraCatalogFile -Catalog $ctx.Catalog -Path $catTmp
    Assert-WtTest '카탈로그 오프라인 가져오기: 공개 항목을 반영하고 로컬 추가 항목을 유지한다' (
        $impRes.Kind -ceq 'sw' -and $impRes.Added -eq 1 -and
        $ctx.Catalog.SwById.ContainsKey('sw-custom-ref') -and $ctx.Catalog.SwById.ContainsKey($localId))

    $dupCatTmp = Join-Path $test.Root 'import-dup.json'
    [IO.File]::WriteAllText($dupCatTmp, (@{
        kind = 'sw'
        items = @(
            @{ id = 'sw-dup'; name = 'A' }
            @{ id = 'sw-dup'; name = 'B' }
        )
    } | ConvertTo-Json -Depth 5), [Text.UTF8Encoding]::new($false))
    $dupErr = ''
    try { [void](Import-WtInfraCatalogFile -Catalog $ctx.Catalog -Path $dupCatTmp) } catch { $dupErr = $_.Exception.Message }
    Assert-WtTest '카탈로그 가져오기 검증: 파일 안 중복 ID를 거부한다' ($dupErr -like '*중복된 id*')

    # 단일 원소 JSON 배열([{...}]) 가져오기 회귀 검사
    $singleArrTmp = Join-Path $test.Root 'import-single.json'
    [IO.File]::WriteAllText($singleArrTmp, '[{"id":"sw-one-arr","cat":"기타","vendor":"샘플","name":"SingleArrSw","defaultPort":"","pkgKeys":["singlearr"]}]', [Text.UTF8Encoding]::new($false))
    $singleRes = Import-WtInfraCatalogFile -Catalog $ctx.Catalog -Path $singleArrTmp
    Assert-WtTest '카탈로그 가져오기: 항목 1개짜리 JSON 배열도 정상 가져온다' (
        $singleRes.Kind -ceq 'sw' -and $singleRes.Total -eq 1 -and $ctx.Catalog.SwById.ContainsKey('sw-one-arr'))

    # 모델 베이 수 축소 시 RAID 범위 초과 베이 정리 회귀 검사
    $shrinkHw = New-WtInfraHwRecord -Context $ctx -ModelId 'm-dell-r750-16sff' -Name 'SHRINK-01'
    $shrinkHw.raids = @([pscustomobject][ordered]@{ name = 'VD0'; controller = 'HW RAID'; level = 'RAID 6'; bays = '1-12'; spareBays = '15,16'; size = '10TB'; cachePolicy = '' })
    Apply-WtInfraModelToHwDraft $ctx $shrinkHw 'm-hpe-dl380g10-8sff'
    Assert-WtTest '모델 변경: 베이 수 축소 시 RAID의 범위 초과 베이 번호를 정리한다' (
        $shrinkHw.bays.Count -eq 8 -and $shrinkHw.raids[0].bays -ceq '1,2,3,4,5,6,7,8' -and $shrinkHw.raids[0].spareBays -ceq '')

    # ---- 5. OS / VM 관리 · 하이퍼바이저 집계 · 동적 커널 수집 ------------------------------------
    Initialize-WtInfraOs $ctx
    $hv = New-WtInfraOsRecord -Context $ctx -HostType '하이퍼바이저' -Hostname 'ESXI-01'
    $hv.hwId = $savedHw1.id
    $hv.osCatalogId = 'os-esxi80'
    $hv.kernel = '8.0.3-24022510'
    $hv.networks = @([pscustomobject]@{ purposeId = 'np-mgmt'; ip = '10.10.1.11'; prefix = '24'; gateway = '10.10.1.1'; nic = 'vmk0'; vlanId = ''; note = '' })
    $savedHv = Save-WtInfraOsRecord -Context $ctx -Draft $hv

    $vm1 = New-WtInfraOsRecord -Context $ctx -HostType 'VM' -Hostname 'WAS-01'
    $vm1.osCatalogId = 'os-rhel9'; $vm1.kernel = '5.14.0-427.el9.x86_64'
    $vm1.vmSpec.platformId = 'pf-vmware'; $vm1.vmSpec.hostOsId = $savedHv.id
    $vm1.vmSpec.vcpu = 8; $vm1.vmSpec.vramGB = 32; $vm1.vmSpec.vdiskGB = 200
    $vm1.networks = @([pscustomobject]@{ purposeId = 'np-svc'; ip = '10.10.1.21'; prefix = '24'; gateway = '10.10.1.1'; nic = 'ens192'; vlanId = ''; note = '기존비고' })
    $savedVm1 = Save-WtInfraOsRecord -Context $ctx -Draft $vm1

    $vm2 = New-WtInfraOsRecord -Context $ctx -HostType 'VM' -Hostname 'WAS-02'
    $vm2.osCatalogId = 'os-rhel9'; $vm2.kernel = '5.14.0-427.el9.x86_64'
    $vm2.vmSpec.platformId = 'pf-vmware'; $vm2.vmSpec.hostOsId = $savedHv.id
    $vm2.vmSpec.vcpu = 4; $vm2.vmSpec.vramGB = 16; $vm2.vmSpec.vdiskGB = 100
    $savedVm2 = Save-WtInfraOsRecord -Context $ctx -Draft $vm2

    $hvSum = Get-WtInfraHypervisorSummary $ctx $savedHv.id
    Assert-WtTest '하이퍼바이저 자동 집계: 소속 VM 수 · vCPU · vRAM 및 물리 대비 할당률이 맞다' (
        $hvSum.VmCount -eq 2 -and $hvSum.VcpuTotal -eq 12 -and $hvSum.VramTotalGB -eq 48 -and
        $hvSum.PhysCores -eq 24 -and $hvSum.PhysRamGB -eq 128 -and $hvSum.VcpuRatio -eq 0.5)

    $kernels = @(Get-WtInfraDynamicKernels $ctx 'os-rhel9')
    Assert-WtTest '동적 커널 콤보 수집: 같은 OS 계열 커널을 빈도순으로 수집한다' (
        $kernels.Count -eq 1 -and $kernels[0] -ceq '5.14.0-427.el9.x86_64')

    # ---- 6. 5개 OS 프로파일 단일 명령어 파서 · 기본 검사 · 선택 반영 -----------------------------
    $rhelDraft = Copy-WtItem $savedVm1
    $dfOut = @"
Filesystem     Type     Size  Used Avail Use% Mounted on
devtmpfs       devtmpfs 16G     0   16G   0% /dev
/dev/sda2      xfs      100G  20G   80G  20% /
/dev/mapper/mpatha xfs  500G 100G  400G  20% /data
tmpfs          tmpfs    16G     0   16G   0% /run
"@
    $dfRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rhelDraft -Item 'mounts' -OutputText $dfOut
    Assert-WtTest 'Linux df -PTh 파서: tmpfs/devtmpfs 제외하고 /와 /data를 파싱한다' (
        -not $dfRes.Errors.Count -and $dfRes.Parsed.Count -eq 2 -and
        $dfRes.Parsed[0].path -ceq '/' -and $dfRes.Parsed[0].sizeGB -eq 100 -and $dfRes.Parsed[1].sizeGB -eq 500)
    $appliedM = Apply-WtInfraParsedPreview -OsDraft $rhelDraft -Item 'mounts' -PreviewRows $dfRes.Preview
    Assert-WtTest '파서 초안 적용: 체크된 마운트 2건이 Draft에만 반영된다' ($appliedM -eq 2 -and $rhelDraft.mounts.Count -eq 2)

    $ipOut = @"
1: lo    inet 127.0.0.1/8 scope host lo
2: ens192    inet 10.10.1.21/24 brd 10.10.1.255 scope global ens192
3: ens224    inet 10.10.1.11/24 brd 10.10.1.255 scope global ens224
"@
    $ipRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rhelDraft -Item 'networks' -OutputText $ipOut
    Assert-WtTest 'Linux ip addr 파서: lo 제외 및 타 서버(ESXI-01) 중복 IP 경고를 띄운다' (
        -not $ipRes.Errors.Count -and $ipRes.Parsed.Count -eq 2 -and ($ipRes.Warnings -join ' ') -like '*ESXI-01*')

    $rpmOut = @"
bash-5.1.8-9.el9.x86_64
ontune-agent-4.2.1-1.el9.x86_64
httpd-2.4.57-5.el9.x86_64
"@
    $rpmRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rhelDraft -Item 'sw' -OutputText $rpmOut
    Assert-WtTest 'Linux rpm -qa 파서: 카탈로그 pkgKeys로 ontune · Apache를 동적 매칭한다' (
        $rpmRes.Parsed.Count -eq 2 -and ($rpmRes.Parsed.swId -contains 'sw-ontune') -and ($rpmRes.Parsed.swId -contains 'sw-httpd'))

    # Debian dpkg -l
    $debDraft = New-WtInfraOsRecord -Context $ctx -HostType 'VM' -Hostname 'UBU-01'
    $debDraft.osCatalogId = 'os-ubuntu2204'
    $dpkgOut = @"
ii  nginx                          1.18.0-6ubuntu14.4          amd64        small web server
ii  v3net-linux                    3.5.12                      amd64        antivirus
"@
    $dpkgRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $debDraft -Item 'sw' -OutputText $dpkgOut
    Assert-WtTest 'Ubuntu dpkg -l 파서: nginx · V3 버전을 파싱한다' (
        $dpkgRes.Parsed.Count -eq 2 -and ($dpkgRes.Parsed | Where-Object swId -ceq 'sw-nginx')[0].version -ceq '1.18.0-6ubuntu14.4')

    # HP-UX 줄바꿈 bdf
    $hpDraft = New-WtInfraOsRecord -Context $ctx -HostType '물리 OS' -Hostname 'HPUX-01'
    $hpDraft.osCatalogId = 'os-hpux1131'
    $bdfOut = @"
Filesystem          kbytes    used   avail %used Mounted on
/dev/vg00/lvol3    20971520 5242880 15728640   25% /
/dev/vg01/lvol_very_long_name
                   104857600 20971520 83886080   20% /oracle
"@
    $bdfRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $hpDraft -Item 'mounts' -OutputText $bdfOut
    Assert-WtTest 'HP-UX bdf 파서: 긴 디바이스명 줄바꿈을 합쳐 GB로 변환한다' (
        -not $bdfRes.Errors.Count -and $bdfRes.Parsed.Count -eq 2 -and
        $bdfRes.Parsed[0].sizeGB -eq 20 -and $bdfRes.Parsed[1].path -ceq '/oracle' -and $bdfRes.Parsed[1].sizeGB -eq 100)

    # Windows wmic / ipconfig / OS 불일치 경고
    $winDraft = New-WtInfraOsRecord -Context $ctx -HostType 'VM' -Hostname 'WIN-01'
    $winDraft.osCatalogId = 'os-win2022'
    $wmicOut = @"
DeviceID  FileSystem  Size
C:        NTFS        536870912000
D:        NTFS        1073741824000
"@
    $winMntRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winDraft -Item 'mounts' -OutputText $wmicOut
    $ipcfgOut = @"
이더넷 어댑터 Ethernet0:
   IPv4 주소 . . . . . . . . . : 10.20.30.40
   서브넷 마스크 . . . . . . . : 255.255.255.0
   기본 게이트웨이 . . . . . . : 10.20.30.1

이더넷 어댑터 Ethernet1:
   미디어 상태 . . . . . . . . : 미디어 연결 끊김
"@
    $winNetRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winDraft -Item 'networks' -OutputText $ipcfgOut
    $mismatchRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winDraft -Item 'networks' -OutputText $ipOut
    $winSwCmd = (@(Get-WtInfraCommandSpecs 'windows' | Where-Object Item -ceq 'sw')[0]).Command
    Assert-WtTest 'Windows 파서: VM 가상 디스크 분류 · 연결 끊긴 어댑터 제외 · 안전한 레지스트리 SW 명령어 · OS 불일치 경고' (
        $winMntRes.Parsed.Count -eq 2 -and $winMntRes.Parsed[0].sizeGB -eq 500 -and
        (Get-WtInfraLookupName $ctx 'mountTypes' $winMntRes.Parsed[0].sourceTypeId) -ceq '가상 디스크' -and
        $winNetRes.Parsed.Count -eq 1 -and $winNetRes.Parsed[0].nic -like '*Ethernet0*' -and $winNetRes.Parsed[0].prefix -ceq '24' -and
        $winSwCmd -notlike '*wmic product*' -and ($mismatchRes.Warnings -join ' ') -like '*Windows인데 Linux*')

    # HW + OS 공동 참조 기준 정보 치환 삭제 회귀 검사 + 네트워크/마운트 note Diff 감지
    $tmpOwner = Add-WtInfraLookupItem -Context $ctx -Table 'owners' -Name '임시팀'
    $hwOwnBefore = $ctx.HwById[$savedHw1.id]
    $hwOwnEdit = Copy-WtItem $hwOwnBefore; $hwOwnEdit.ownerId = $tmpOwner.id
    $null = Save-WtInfraHwRecord -Context $ctx -Draft $hwOwnEdit -Before $hwOwnBefore
    $osOwnBefore = $ctx.OsById[$savedVm2.id]
    $osOwnEdit = Copy-WtItem $osOwnBefore; $osOwnEdit.ownerId = $tmpOwner.id
    $null = Save-WtInfraOsRecord -Context $ctx -Draft $osOwnEdit -Before $osOwnBefore
    $bothRep = Remove-WtInfraLookupItem -Context $ctx -Table 'owners' -Id $tmpOwner.id -ReplaceWithId 'own-infra'
    Assert-WtTest '기준 정보 공동 치환: HW와 OS가 함께 참조하는 항목도 모두 치환 후 삭제한다' (
        $bothRep.Ok -and $ctx.HwById[$savedHw1.id].ownerId -ceq 'own-infra' -and $ctx.OsById[$savedVm2.id].ownerId -ceq 'own-infra')

    $noteBefore = Copy-WtItem $savedVm1
    $noteAfter = Copy-WtItem $savedVm1
    $noteAfter.networks[0].note = '비고변경'
    $noteDiffs = @(Compare-WtInfraRecord -Kind 'os' -Before $noteBefore -After $noteAfter -Context $ctx)
    Assert-WtTest 'OS Diff: 네트워크 행의 비고만 수정해도 변경 1건으로 감지한다' ($noteDiffs.Count -eq 1)

    # ---- 7. 순수 PowerShell Diff · 이력 저장(1슬래시 경로) · 직전 복원 왕복 ---------------------
    $vmBefore = $ctx.OsById[$savedVm1.id]
    $vmAfter = Copy-WtItem $vmBefore
    $vmAfter.kernel = '5.14.0-503.el9.x86_64'
    $vmAfter.mounts = @($rhelDraft.mounts)
    $diffs = @(Compare-WtInfraRecord -Kind 'os' -Before $vmBefore -After $vmAfter -Context $ctx)
    Assert-WtTest '순수 PowerShell Diff: 커널 변경(~)과 마운트 추가(+)를 정확히 계산한다' (
        $diffs.Count -eq 3 -and (@($diffs | Where-Object Path -ceq 'kernel')[0].Kind -ceq '~'))

    $histStoreName = Get-WtInfraHistoryStoreName -Kind 'os' -Id $savedVm1.id
    Assert-WtTest '이력 저장소 경로: Storage.psm1 슬래시 1단계 규칙(infra-history/*)을 지킨다' (
        $histStoreName -cmatch '\Ainfra-history/[a-z0-9-]+\z' -and (Get-WtStorePath $histStoreName))

    $null = Save-WtInfraOsRecord -Context $ctx -Draft $vmAfter -Before $vmBefore
    $null = Add-WtInfraHistoryEntry -Kind 'os' -Id $savedVm1.id -WorkKind 'OS 패치' -Summary '커널 업그레이드' -TicketNo 'T-0001' -Diffs $diffs -SnapshotBefore $vmBefore
    Wait-WtTestWrites

    $histRead = Get-WtInfraHistory -Kind 'os' -Id $savedVm1.id
    $restored = Restore-WtInfraHistorySnapshot -HistoryEntry $histRead.Items[0]
    Assert-WtTest '이력 복원 왕복: 직전 스냅샷으로 커널과 마운트가 정확히 되돌아온다' (
        $histRead.Items.Count -eq 1 -and $restored.kernel -ceq '5.14.0-427.el9.x86_64' -and $restored.mounts.Count -eq 0)

    # ---- 8. 200대 규모 로드 · 인덱스 · 검색 성능 기준 확인 ---------------------------------------
    $perfTest = New-WtTestData 'infra-perf'
    try {
        $pCtx = New-WtInfraContext
        Initialize-WtInfraHw $pCtx
        $bulkHw = @(for ($i = 1; $i -le 200; $i++) {
            $h = New-WtInfraHwRecord -Context $pCtx -ModelId 'm-dell-r750-16sff' -Name ("SRV-{0:D3}" -f $i)
            $h.mgmtIp = "10.99.$([int][Math]::Floor($i / 250)).$($i % 250 + 1)"
            $h.uStart = ($i % 38) + 1
            $h
        })
        $pCtx.HwStore = Save-WtStore -Store $pCtx.HwStore -Items $bulkHw
        Wait-WtTestWrites

        $freshCtx = New-WtInfraContext
        $swLoad = [Diagnostics.Stopwatch]::StartNew()
        Initialize-WtInfraHw $freshCtx
        $swLoad.Stop()

        $swLookup = [Diagnostics.Stopwatch]::StartNew()
        $found = 0
        for ($i = 1; $i -le 200; $i++) {
            if ($freshCtx.HwById.ContainsKey($bulkHw[$i - 1].id)) { $found++ }
        }
        $swLookup.Stop()
        Assert-WtTest "성능 기준(200대): 로드/인덱스 $($swLoad.ElapsedMilliseconds)ms (< 1500ms), O(1) 조회 200회 $($swLookup.ElapsedMilliseconds)ms (< 50ms)" (
            $freshCtx.HwItems.Count -eq 200 -and $found -eq 200 -and $swLoad.ElapsedMilliseconds -lt 1500 -and $swLookup.ElapsedMilliseconds -lt 50)
    } finally {
        Remove-WtTestData $perfTest
        Set-WtAppRoot $test.App
    }

    # ---- 8.5 실전 엣지케이스 · 파서 · 모델전환 · 카탈로그 병합 회귀 검사 -------------------------
    $ctx = New-WtInfraContext
    Initialize-WtInfraHw $ctx
    Initialize-WtInfraOs $ctx
    $loc1 = $ctx.Lookups.locations[0]

    # (a) GPU 서버 -> SAN 스위치 전환 시 잔여 RAM/GPU 제거 + 전력 정상화 + 0/1 PSU 이중화 0W
    $xeSw = New-WtInfraHwRecord -Context $ctx -ModelId 'm-dell-xe9780-16e3s' -Name 'SW-SWITCH-TEST'
    $xeSw.compute.cpuPartId = 'p-cpu-6767p'; $xeSw.compute.cpuQty = 2
    $xeSw.compute.ramPartId = 'p-ram-128g-4800'; $xeSw.compute.ramQty = 16
    $xeSw.compute.gpuPartId = 'p-gpu-b200-sxm'; $xeSw.compute.gpuQty = 8
    $xeSw.raids = @([pscustomobject][ordered]@{ name = 'VD-OUT'; controller = 'HW RAID'; level = 'RAID 5'; bays = '12-15'; spareBays = '16'; size = '30TB'; cachePolicy = '' })
    Apply-WtInfraModelToHwDraft $ctx $xeSw 'm-dell-r640-10sff'
    Assert-WtTest '모델 전환: GPU->일반 서버 전환 시 잔여 GPU 제거 + 범위 밖 RAID 빈 껍데기 삭제' (
        $xeSw.compute.gpuQty -eq 0 -and -not $xeSw.compute.gpuPartId -and @($xeSw.raids).Count -eq 0)
    Apply-WtInfraModelToHwDraft $ctx $xeSw 'm-ibm-san24b-6'
    $sanPwr = Get-WtInfraHwPower $ctx $xeSw
    Assert-WtTest '모델 전환: 서버->SAN 스위치 전환 시 RAM/GPU 잔여 전력 미오염' (
        $xeSw.compute.ramQty -eq 0 -and $sanPwr.DcW -lt 200)
    $xeSw.power.psuPartId = 'p-psu-800w'; $xeSw.power.psuQty = 0; $xeSw.power.redundancy = '1+1'
    $zeroPsuPwr = Get-WtInfraHwPower $ctx $xeSw
    $xeSw.power.psuQty = 1; $xeSw.power.redundancy = '1+1'
    $oneRedPsuPwr = Get-WtInfraHwPower $ctx $xeSw
    Assert-WtTest 'PSU 경계값: psuQty=0 또는 1개에 1+1 설정 시 SafeLimitW=0' (
        $zeroPsuPwr.SafeLimitW -eq 0 -and $oneRedPsuPwr.SafeLimitW -eq 0)

    # (b) 카탈로그 증분 가져오기 시 기존 catalog-ref 보존
    $catTmp1 = Join-Path $test.Root 'cat-inc-1.json'
    $catTmp2 = Join-Path $test.Root 'cat-inc-2.json'
    [IO.File]::WriteAllText($catTmp1, '[{"id":"sw-inc-a","cat":"기타","vendor":"V","name":"IncA","defaultPort":"","pkgKeys":["inca"]}]', [Text.UTF8Encoding]::new($false))
    [IO.File]::WriteAllText($catTmp2, '[{"id":"sw-inc-b","cat":"기타","vendor":"V","name":"IncB","defaultPort":"","pkgKeys":["incb"]}]', [Text.UTF8Encoding]::new($false))
    [void](Import-WtInfraCatalogFile -Catalog $ctx.Catalog -Path $catTmp1 -Kind 'sw')
    [void](Import-WtInfraCatalogFile -Catalog $ctx.Catalog -Path $catTmp2 -Kind 'sw')
    Assert-WtTest '카탈로그 증분 가져오기: 1건 패치 파일 가져와도 이전 공개 항목이 유지된다' (
        $ctx.Catalog.SwById.ContainsKey('sw-inc-a') -and $ctx.Catalog.SwById.ContainsKey('sw-inc-b'))

    # (c) 실전 파서 회귀 (한국어 ver, HP-UX bdf NFS/netstat prefix 보존/swlist 주석, Ubuntu dpkg rc/설명, Windows multi-IP+GW+SW, Linux docker0/공백경로/512M/rpm subpkg, ESXi)
    $winOs = New-WtInfraOsRecord -Context $ctx -HostType '물리 OS' -Hostname 'WIN-KR-01'
    $winOs.osCatalogId = 'os-win2022'
    $krVer = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winOs -Item 'kernel' -OutputText 'Microsoft Windows [버전 10.0.20348.2402]'
    Assert-WtTest '파서(Windows 한글 ver): 버전 숫자만 추출된다' ($krVer.Parsed -ceq '10.0.20348.2402')
    $winMultiIp = @"
Ethernet adapter Prod-NIC1:
   IPv4 Address. . . . . . . . . . . : 10.60.1.10
   Subnet Mask . . . . . . . . . . . : 255.255.255.0
   IPv4 Address. . . . . . . . . . . : 10.60.1.11
   Subnet Mask . . . . . . . . . . . : 255.255.255.0
   Default Gateway . . . . . . . . . : fe80::1%12
                                       10.60.1.1
"@
    $winIpRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winOs -Item 'networks' -OutputText $winMultiIp
    Assert-WtTest '파서(Windows ipconfig): 단일 NIC 멀티 IP와 IPv6 뒤 IPv4 게이트웨이를 모두 보존한다' (
        $winIpRes.Parsed.Count -eq 2 -and $winIpRes.Parsed[0].ip -ceq '10.60.1.10' -and $winIpRes.Parsed[1].ip -ceq '10.60.1.11' -and $winIpRes.Parsed[0].gateway -ceq '10.60.1.1')
    $winSwOut = "MariaDB 10.11 | 10.11.8`nMicrosoft Build of OpenJDK 17 | 17.0.12`nOracle Database 19c | 19.21.0`nApache Tomcat 9.0 Tomcat9 (remove only) | 9.0.85"
    $winSwRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $winOs -Item 'sw' -OutputText $winSwOut
    $tomRow = @($winSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-tomcat' })[0]
    Assert-WtTest '파서(Windows SW): MariaDB/OpenJDK/Oracle 매칭 및 Tomcat 버전 9.0.85 정확 추출' (
        $winSwRes.Parsed.Count -ge 4 -and $null -ne $tomRow -and $tomRow.version -ceq '9.0.85')

    $hpOs = New-WtInfraOsRecord -Context $ctx -HostType '물리 OS' -Hostname 'HPUX-01'
    $hpOs.osCatalogId = 'os-hpux1131'
    $hpOs.networks = @([pscustomobject][ordered]@{ purposeId = 'np-svc'; ip = '10.50.1.10'; prefix = '24'; gateway = ''; nic = 'lan0'; vlanId = ''; note = '' })
    $hpBdf = "Filesystem kbytes used avail %used Mounted on`n10.20.80.10:/vol/nas_backup_very_long_export_path`n  209715200 104857600 104857600 50% /nas_bkp`n/dev/vg00/lvol3 20971520 5242880 15728640 25% /"
    $hpBdfRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $hpOs -Item 'mounts' -OutputText $hpBdf
    $hpNfsRow = @($hpBdfRes.Parsed | Where-Object { $_.path -ceq '/nas_bkp' })[0]
    $hpNetRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $hpOs -Item 'networks' -OutputText "Name Mtu Network Address`nlan0 1500 10.50.1.0 10.50.1.10"
    $hpSwRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $hpOs -Item 'sw' -OutputText "# Contacting target `"nginx-hpux-01`"`nVRTSnbclt 10.2.0.1 NetBackup"
    Assert-WtTest '파서(HP-UX): 줄바꿈 NFS bdf + netstat prefix 보존(=) + swlist #주석 오탐 차단' (
        $null -ne $hpNfsRow -and $hpNfsRow.fsId -ceq 'fs-nfs' -and $hpNetRes.Preview[0].Tag -ceq '=' -and $hpNetRes.Preview[0].Value.prefix -ceq '24' -and
        @($hpSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-nginx' }).Count -eq 0 -and @($hpSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-netbackup' }).Count -eq 1)

    $debOs = New-WtInfraOsRecord -Context $ctx -HostType '물리 OS' -Hostname 'UBU-01'
    $debOs.osCatalogId = 'os-ubuntu2404'
    $debSwOut = "rc  nginx  1.24.0-2ubuntu7 amd64 nginx web server`nii  python3-psycopg2  2.9.5-1build1 amd64 Python 3 module for PostgreSQL`nii  docker-ce  5:27.1.1-1~ubuntu amd64 Docker Engine"
    $debSwRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $debOs -Item 'sw' -OutputText $debSwOut
    Assert-WtTest '파서(Ubuntu dpkg): rc 미설치 및 설명문 PostgreSQL 오탐 차단' (
        $debSwRes.Parsed.Count -eq 1 -and $debSwRes.Parsed[0].swId -ceq 'sw-docker')

    $rpmOs = New-WtInfraOsRecord -Context $ctx -HostType 'VM' -Hostname 'RHEL-VM-01'
    $rpmOs.osCatalogId = 'os-rhel9'
    $rpmOs.mounts = @([pscustomobject][ordered]@{ path = '/app'; sourceTypeId = 'mt-vmdk'; fsId = 'fs-xfs'; sizeGB = 300; sourceRef = '/dev/sdb1'; note = '' })
    $rpmSwOut = "httpd-tools-2.4.57-5.el9.x86_64`npostgresql-private-libs-13.11-1.el9.x86_64`npostgresql15-server-15.4-1PGDG.rhel9.x86_64`njava-11-openjdk-headless-11.0.22.0.7-2.el9.x86_64"
    $rpmSwRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rpmOs -Item 'sw' -OutputText $rpmSwOut
    $pgRow = @($rpmSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-postgres' })[0]
    $jdkRow = @($rpmSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-openjdk' })[0]
    $linDfOut = "Filesystem Type Size Used Avail Use% Mounted on`n/dev/sda1 vfat 512M 10M 502M 2% /boot/efi`n/dev/sdb1 xfs 300G 100G 200G 34% /app`n/dev/sdc1 ext3 100G 20G 80G 20% /mnt/backup disk`ntmpfs tmpfs 16G 0 16G 0% /dev/shm`noverlay overlay 500G 20G 480G 4% /var/lib/docker/overlay2/abc123/merged`n/dev/sdd1 xfs 1T 100G 900G 10% /var/lib/docker"
    $linDfRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rpmOs -Item 'mounts' -OutputText $linDfOut
    $linIpRes = ConvertFrom-WtInfraCommandOutput -Context $ctx -OsDraft $rpmOs -Item 'networks' -OutputText "1: lo inet 127.0.0.1/8 scope host lo`n2: docker0 inet 172.17.0.1/16 scope global docker0`n3: cali12ab inet 169.254.1.1/32 scope global cali12ab`n4: ens192 inet 10.10.1.21/24 scope global ens192"
    $esxiSpecs = @(Get-WtInfraCommandSpecs 'esxi')
    Assert-WtTest '파서(RHEL/Linux/ESXi): rpm 서브패키지 차단 + OpenJDK 버전 + 전체 보기 제외 분류(/dev/shm, overlay2, docker0, cali*) + /var/lib/docker 보존 + 중복IP 미체크 + ESXi 프로파일' (
        @($rpmSwRes.Parsed | Where-Object { $_.swId -ceq 'sw-httpd' }).Count -eq 0 -and $pgRow.version -ceq '15.4-1PGDG.rhel9' -and $jdkRow.version -ceq '11.0.22.0.7-2.el9' -and
        @($linDfRes.Parsed | Where-Object { $_.path -ceq '/mnt/backup disk' }).Count -eq 1 -and
        @($linDfRes.Parsed | Where-Object { $_.path -ceq '/var/lib/docker' }).Count -eq 1 -and
        @($linDfRes.Parsed | Where-Object { $_.path -ceq '/app' })[0].sourceTypeId -ceq 'mt-vmdk' -and
        $linDfRes.ExcludedPreview.Count -eq 2 -and (@($linDfRes.ExcludedPreview | Where-Object { $_.Checked }).Count -eq 0) -and
        $linDfRes.Warnings.Count -eq 0 -and $linIpRes.Parsed.Count -eq 1 -and $linIpRes.ExcludedPreview.Count -eq 3 -and
        $linIpRes.Preview[0].Checked -eq $false -and $esxiSpecs[0].Command -ceq 'vmware -vl')
    # 전체 보기에서 제외 항목(/dev/shm)을 수동 체크하면 초안에 정상 반영
    $shmRow = @($linDfRes.ExcludedPreview | Where-Object { $_.Key -ceq '/dev/shm' })[0]
    $shmRow.Checked = $true
    $appliedAll = Apply-WtInfraParsedPreview -OsDraft $rpmOs -Item 'mounts' -PreviewRows (@($linDfRes.Preview) + @($linDfRes.ExcludedPreview))
    Assert-WtTest '파서(전체 보기): 제외 항목(/dev/shm)을 수동 체크하면 초안에 포함된다' (
        $appliedAll -gt 0 -and @($rpmOs.mounts | Where-Object { $_.path -ceq '/dev/shm' }).Count -eq 1)

    # (d) 위치 치환 삭제 시 동명 랙 병합(중복 랙 방지)
    $dupLoc = Add-WtInfraLookupItem -Context $ctx -Table 'locations' -Name '임시전산실'
    $dupRack1 = Add-WtInfraLookupItem -Context $ctx -Table 'racks' -Name 'DUP-RACK-01' -Extra @{ locationId = $loc1.id }
    $dupRack2 = Add-WtInfraLookupItem -Context $ctx -Table 'racks' -Name 'DUP-RACK-01' -Extra @{ locationId = $dupLoc.id }
    [void](Remove-WtInfraLookupItem -Context $ctx -Table 'locations' -Id $dupLoc.id -ReplaceWithId $loc1.id)
    $sameNamedRacks = @($ctx.Lookups.racks | Where-Object { $_.locationId -ceq $loc1.id -and $_.name -ceq 'DUP-RACK-01' })
    Assert-WtTest '기준 정보 병합: 위치 치환 삭제 시 동명 랙이 중복 생성되지 않는다' ($sameNamedRacks.Count -eq 1)

    # ---- 9. WPF 화면 · 생명주기 · 슬롭 0건 검사 (창 띄우지 않음) ---------------------------------
    if (Test-WtTestWpf) {
        $part = Get-WtPart -Parent 'workflows' -Id 'infra'
        Assert-WtTest '업무 탭 등록: infra 모듈이 workflows 아래 등록된다' ($null -ne $part -and $part.Title -ceq '인프라')

        $infraMod = Get-Module Infra
        & $infraMod { $script:ctx = $null }
        $listEl = & $part.NewList
        $viewEl = & $part.NewView
        foreach ($el in @($listEl, $viewEl)) {
            $el.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
            $el.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        }
        & $part.Refresh

        $timerBefore = & $infraMod { $script:searchTimer }
        & $part.Refresh
        $timerAfter = & $infraMod { $script:searchTimer }
        $indexed = Invoke-WtReadAction {
            & $infraMod { Update-WtInfraDetail }
            !(& (Get-Module Storage) { @($script:readAction.Keys -like 'wt.stamp:*').Count })
        }
        Assert-WtTest '장비 상세 선택은 이미 읽은 OS와 케이블 인덱스만 쓴다' $indexed
        Assert-WtTest '검색 타이머 수명: Refresh를 여러 번 불러도 타이머가 1개만 유지된다' (
            $null -ne $timerBefore -and [object]::ReferenceEquals($timerBefore, $timerAfter))

        # 편집 중 입력칸에 타이핑 -> SavePending + Refresh 왕복 후에도 입력값 유지 확인
        & $infraMod { Start-WtInfraEdit }
        $findTextBoxes = {
            param($root)
            $found = [Collections.Generic.List[object]]::new()
            $walk = {
                param($el)
                if ($el -is [System.Windows.Controls.TextBox]) { $found.Add($el) }
                foreach ($ch in [System.Windows.LogicalTreeHelper]::GetChildren($el)) {
                    if ($ch -is [System.Windows.DependencyObject]) { & $walk $ch }
                }
            }
            & $walk $root
            $found.ToArray()
        }
        $editBoxes = @(& $findTextBoxes $viewEl)
        $noteBox = $editBoxes[-1]
        $noteBox.Text = '모듈왕복유지테스트'
        $spRes = & $part.SavePending
        & $part.Refresh
        $draftAfterRoundTrip = & $infraMod { [string]$script:state.Draft.note }
        $pendingExit = & $part.ConfirmExit.Pending
        Assert-WtTest '편집 계약: 모듈 전환 왕복 후에도 입력 중인 칸의 값이 유지되고 ConfirmExit가 미저장을 감지한다' (
            $spRes -eq $true -and $pendingExit -eq $true -and (& $infraMod { $script:state.Editing }) -and
            $draftAfterRoundTrip -ceq '모듈왕복유지테스트')

        # 검색 콤보 실제 선택 콜백 회귀 검사 (스코프 오류 없이 라벨 + OnChange 동작)
        $comboChangedTo = ''
        $testCombo = New-WtInfraSearchCombo -Options @(
            [pscustomobject]@{ Value = 'v1'; Label = '옵션1'; Sub = '설명' }
            [pscustomobject]@{ Value = 'v2'; Label = '옵션2'; Sub = '' }
        ) -SelectedValue 'v1' -OnChange { param($v) $script:comboChangedTo = $v }
        & $testCombo.State.SelectValue $testCombo.State 'v2'
        Assert-WtTest '검색 콤보: 선택 시 스코프 오류 없이 라벨과 값이 갱신된다' (
            (& $testCombo.GetValue) -ceq 'v2' -and $testCombo.State.Display.Text -ceq '옵션2')

        # 화면 텍스트 슬롭 0건 점검 (HW 보기, HW 편집, OS 보기, OS 매트릭스)
        $slopPatterns = @('추후 ', '필수 에이전트', '점검 완료', '벤더 영업 담당자', '자동 생성', '·')
        $checkNoSlop = {
            param($rootEl, [string]$label)
            $texts = @(Get-WtTestTexts $rootEl)
            $hits = @(foreach ($t in $texts) {
                foreach ($pat in $slopPatterns) {
                    if ($t -like "*$pat*") { "${label}: '$t'" }
                }
            })
            $hits
        }
        $slopHits = [Collections.Generic.List[string]]::new()
        foreach ($h in (& $checkNoSlop $viewEl 'HW편집')) { $slopHits.Add($h) }
        & $infraMod { $script:state.Editing = $false; $script:state.Draft = $null; Update-WtInfraDetail }
        foreach ($h in (& $checkNoSlop $viewEl 'HW보기')) { $slopHits.Add($h) }
        & $infraMod { Initialize-WtInfraOs (Get-WtInfraContext); $script:state.Mode = 'os'; $script:state.SelectedOsId = (Get-WtInfraContext).OsItems[0].id; Update-WtInfraDetail }
        foreach ($h in (& $checkNoSlop $viewEl 'OS보기')) { $slopHits.Add($h) }
        & $infraMod { $script:state.OsSubView = 'matrix'; Update-WtInfraDetail }
        foreach ($h in (& $checkNoSlop $viewEl 'OS매트릭스')) { $slopHits.Add($h) }
        Assert-WtTest '화면 품질: HW/OS 화면에 불필요한 안내 문구 · 슬롭 배지 · 가운뎃점이 0건이다' ($slopHits.Count -eq 0) ($slopHits -join '; ')

        # 실제 Measure/Arrange/UpdateLayout으로 가상화 DataTemplate(왼쪽 목록 · OS 매트릭스 · 검색 콤보) 실체화 확인
        $measureHost = {
            param($el, [double]$w, [double]$h)
            $el.Measure([System.Windows.Size]::new($w, $h))
            $el.Arrange([System.Windows.Rect]::new(0, 0, $w, $h))
            $el.UpdateLayout()
        }
        & $measureHost $listEl 240 600
        & $measureHost $viewEl 760 600
        & $infraMod { Initialize-WtInfraOs (Get-WtInfraContext); $script:state.Mode = 'os'; $script:state.OsSubView = 'matrix'; Update-WtInfraList; Update-WtInfraDetail }
        & $measureHost $listEl 240 600
        & $measureHost $viewEl 760 600
        $testCombo.State.ListBox.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $testCombo.State.ListBox.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        & $testCombo.State.RebuildList $testCombo.State ''
        & $measureHost $testCombo.State.ListBox 260 200
        Assert-WtTest '가상화 DataTemplate 실체화: 1024px 창 폭에서 왼쪽 목록 · OS 매트릭스 · 검색 콤보 레이아웃 오류 없음' (
            $listEl.ActualWidth -gt 0 -and $viewEl.ActualWidth -gt 0 -and $testCombo.State.ListBox.Items.Count -ge 2)

        # 스토리지 분류 편집 화면에 확장 I/O 모듈 슬롯 UI 포함 확인 + Editable ComboBox 0건 확인
        $stoHw = New-WtInfraHwRecord -Context $ctx -ModelId 'm-dell-unity-xt480' -Name 'STO-EDIT-CHK'
        $stoEditView = Build-WtInfraHwDetailView -Context $ctx -Hw $stoHw -Editing $true
        $stoEditTexts = @(Get-WtTestTexts $stoEditView.Root)
        $editableHits = @(Get-ChildItem (Join-Path $PSScriptRoot '*.psm1') | Select-String -Pattern '-Editable\b')
        Assert-WtTest '스토리지 I/O 편집 UI 존재 및 빈 칸 유발 Editable ComboBox 0건' (
            ($stoEditTexts -contains '확장 I/O 모듈') -and $editableHits.Count -eq 0)
    }

    # ---- 10. 2단계 선번장 SSOT · 양방향 파생 · 충돌 차단 · 타팀 자유 포트 -----------------------
    $ctx2 = New-WtInfraContext
    Initialize-WtInfraHw $ctx2
    Initialize-WtInfraOs $ctx2
    Initialize-WtInfraCables $ctx2
    Initialize-WtInfraFloor $ctx2

    $s2Loc = $ctx2.Lookups.locations[0]
    $s2Rack = Add-WtInfraLookupItem -Context $ctx2 -Table 'racks' -Name 'DC1-R10' -Extra @{ locationId = $s2Loc.id; totalU = 42 }
    $s2RackExtra = Add-WtInfraLookupItem -Context $ctx2 -Table 'racks' -Name 'DC1-R11' -Extra @{ locationId = $s2Loc.id; totalU = 42 }
    $s2Cl = Add-WtInfraLookupItem -Context $ctx2 -Table 'clusters' -Name 'PROD-CL01' -Extra @{ platformId = 'pf-vmware' }
    $s2Ds = Add-WtInfraLookupItem -Context $ctx2 -Table 'datastores' -Name 'DS-NVME-01'

    $s2Srv = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-hpe-dl380g10-8sff' -Name 'S2-SRV-01'
    $s2Srv.locationId = $s2Loc.id; $s2Srv.rackId = $s2Rack.id; $s2Srv.uStart = 10
    $s2Srv.compute.cpuPartId = 'p-cpu-4214r'; $s2Srv.compute.cpuQty = 2
    $s2Srv.compute.ramPartId = 'p-ram-32g-3200'; $s2Srv.compute.ramQty = 8
    $s2Srv.slots[0].partId = 'p-nic-x710-2p10g'
    $s2Srv.slots[3].partId = 'p-hba-qle2772-32g'
    $s2Srv.bays[0].partId = 'p-dsk-960g-sata'; $s2Srv.bays[1].partId = 'p-dsk-960g-sata'; $s2Srv.bays[2].partId = 'p-dsk-960g-sata'
    $s2Srv.raids = @([pscustomobject][ordered]@{ name = 'VD0'; controller = 'HW RAID'; level = 'RAID 1'; bays = '1-2'; spareBays = '3'; size = '960GB'; cachePolicy = '' })
    $s2Srv.power.psuPartId = 'p-psu-800w'; $s2Srv.power.psuQty = 2; $s2Srv.power.redundancy = '1+1'
    $s2Srv = Save-WtInfraHwRecord -Context $ctx2 -Draft $s2Srv

    # 타팀 네트워크 스위치 (모델 미지정 최소 입력 + 자유 포트명 테스트)
    $s2Sw = New-WtInfraHwRecord -Context $ctx2 -Category '네트워크 스위치' -Name 'NET-TOR-01'
    $s2Sw.locationId = $s2Loc.id; $s2Sw.rackId = $s2Rack.id; $s2Sw.uStart = 40; $s2Sw.mountSide = '전면'
    $s2Sw.ownerId = 'own-net'
    $s2Sw = Save-WtInfraHwRecord -Context $ctx2 -Draft $s2Sw

    # 같은 U40 후면 수평 1U PDU (전면 스위치와 U 겹침 아님!)
    $s2RearPdu = New-WtInfraHwRecord -Context $ctx2 -Category 'PDU' -Name 'PDU-H-40'
    $s2RearPdu.locationId = $s2Loc.id; $s2RearPdu.rackId = $s2Rack.id; $s2RearPdu.uStart = 40; $s2RearPdu.mountSide = '후면'
    $s2RearPdu = Save-WtInfraHwRecord -Context $ctx2 -Draft $s2RearPdu

    # 12 PSU GPU 서버 (가변 PSU 도면 검증용) + 복수 0U PDU 4개
    $s2Xe = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-dell-xe9780-16e3s' -Name 'S2-GPU-XE'
    $s2Xe.locationId = $s2Loc.id; $s2Xe.rackId = $s2Rack.id; $s2Xe.uStart = 20
    $s2Xe.compute.cpuPartId = 'p-cpu-6767p'; $s2Xe.compute.cpuQty = 2
    $s2Xe.compute.gpuPartId = 'p-gpu-b200-sxm'; $s2Xe.compute.gpuQty = 8
    $s2Xe.power.psuPartId = 'p-psu-3200w'
    $s2Xe = Save-WtInfraHwRecord -Context $ctx2 -Draft $s2Xe

    foreach ($pi in 1..4) {
        $p0 = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-generic-pdu-0u' -Name "S2-PDU-0$pi"
        $p0.locationId = $s2Loc.id; $p0.rackId = $s2Rack.id
        $p0.mountSide = if ($pi -le 2) { '0U 좌' } else { '0U 우' }
        $p0.pdu.feed = if ($pi % 2 -eq 1) { 'A계통' } else { 'B계통' }
        $null = Save-WtInfraHwRecord -Context $ctx2 -Draft $p0
    }

    # 케이블 1건 등록 -> 양방향 자동 파생, 라벨 제안, 포트 중복 차단, 자기 자신 차단
    $sug1 = Get-WtInfraSuggestedCableLabel $ctx2 $s2Srv.id '서비스'
    $cb1 = New-WtInfraCableRecord -ADevId $s2Srv.id -APort 'S1-P1' -BDevId $s2Sw.id -BPort 'Gi1/0/24' -Use '서비스' -Label $sug1 -Media '10G SFP+ OM4'
    $savedCb1 = Save-WtInfraCableRecord -Context $ctx2 -Draft $cb1
    $sug2 = Get-WtInfraSuggestedCableLabel $ctx2 $s2Srv.id '서비스'
    $srvCables = @(Get-WtInfraDeviceCables $ctx2 $s2Srv.id)
    $swCables = @(Get-WtInfraDeviceCables $ctx2 $s2Sw.id)
    $dupChk = Test-WtInfraCableConflict -Context $ctx2 -ADevId $s2Srv.id -APort 'S1-P1' -BDevId $s2Sw.id -BPort 'Eth1/2'
    $selfChk = Test-WtInfraCableConflict -Context $ctx2 -ADevId $s2Srv.id -APort 'S1-P2' -BDevId $s2Srv.id -BPort 'S1-P2'
    $editSelfChk = Test-WtInfraCableConflict -Context $ctx2 -ADevId $s2Srv.id -APort 'S1-P1' -BDevId $s2Sw.id -BPort 'Gi1/0/24' -ExcludeCableId $savedCb1.id
    Assert-WtTest '선번장 SSOT: 단건 저장 양방향 파생 · 포트 충돌 차단 · 자기 루프 차단 · 라벨 증분 제안' (
        $srvCables.Count -eq 1 -and $swCables.Count -eq 1 -and
        $srvCables[0].PeerDevId -ceq $s2Sw.id -and $srvCables[0].PeerPort -ceq 'Gi1/0/24' -and
        $swCables[0].PeerDevId -ceq $s2Srv.id -and $swCables[0].MyPort -ceq 'Gi1/0/24' -and
        -not $dupChk.Ok -and -not $selfChk.Ok -and $editSelfChk.Ok -and $sug1 -cne $sug2)

    # ---- 10.5 구형 hw.json 하위 호환 · 선택 필드(portMeta / extraMgmtIps) Diff · 저장 ----------------
    $legacyBefore = $ctx2.HwById[$s2Srv.id]
    $legacyEdit = Copy-WtItem $legacyBefore; $legacyEdit.note = '구형 레코드 수정'
    $legacySaved = Save-WtInfraHwRecord -Context $ctx2 -Draft $legacyEdit -Before $legacyBefore
    $pmBefore = $ctx2.HwById[$s2Srv.id]
    $pmAfter = Copy-WtItem $pmBefore
    Set-WtField $pmAfter 'portMeta' @([pscustomobject][ordered]@{ port = 'S1-P1'; mac = '02:00:00:00:00:01' })
    $pmDiffs = @(Compare-WtInfraRecord -Kind 'hw' -Before $pmBefore -After $pmAfter -Context $ctx2)
    $null = Save-WtInfraHwRecord -Context $ctx2 -Draft $pmAfter -Before $pmBefore
    $ipBefore = $ctx2.HwById[$s2Srv.id]
    $ipAfter = Copy-WtItem $ipBefore
    Set-WtField $ipAfter 'extraMgmtIps' @([pscustomobject][ordered]@{ role = 'BMC-2'; ip = '10.0.0.11' })
    $ipDiffs = @(Compare-WtInfraRecord -Kind 'hw' -Before $ipBefore -After $ipAfter -Context $ctx2)
    $null = Save-WtInfraHwRecord -Context $ctx2 -Draft $ipAfter -Before $ipBefore
    Wait-WtTestWrites
    Initialize-WtInfraHw $ctx2 -Force
    $reloaded = $ctx2.HwById[$s2Srv.id]
    Assert-WtTest 'HW 선택 필드: 구형 레코드는 새 필드 없이 다시 저장되고, MAC만 / 추가 관리 IP만 바꿔도 Diff로 잡혀 저장된다' (
        $null -eq $legacySaved.PSObject.Properties['portMeta'] -and $null -eq $legacySaved.PSObject.Properties['extraMgmtIps'] -and
        $pmDiffs.Count -eq 1 -and $pmDiffs[0].Path -ceq 'portMeta[S1-P1]' -and $ipDiffs.Count -eq 1 -and $ipDiffs[0].Path -ceq 'extraMgmtIps[10.0.0.11]' -and
        $reloaded.portMeta[0].mac -ceq '02:00:00:00:00:01' -and (Format-WtInfraMgmtIps $reloaded) -ceq '10.0.0.11') "pm=$($pmDiffs.Count) ip=$($ipDiffs.Count)"

    # ---- 11. 장비 전면/후면 도면 모델 (베이/RAID 굵은 테두리, 실물 후면 구획, CPU 잠금, 12 PSU, 스위치 자유 포트) ----
    $s2Sto = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-dell-unity-xt480' -Name 'S2-STO-01'
    $s2Sto.locationId = $s2Loc.id; $s2Sto.rackId = $s2Rack.id; $s2Sto.uStart = 4
    $s2Sto = Save-WtInfraHwRecord -Context $ctx2 -Draft $s2Sto

    $srvSpec = Get-WtInfraHwLayoutSpec $ctx2 $s2Srv
    $xeSpec = Get-WtInfraHwLayoutSpec $ctx2 $s2Xe
    $swSpec = Get-WtInfraHwLayoutSpec $ctx2 $s2Sw
    $stoSpec = Get-WtInfraHwLayoutSpec $ctx2 $s2Sto
    $srv1CpuDraft = Copy-WtItem $s2Srv; $srv1CpuDraft.compute.cpuQty = 1
    $srv1CpuSpec = Get-WtInfraHwLayoutSpec $ctx2 $srv1CpuDraft
    $xePsuMod = @($xeSpec.RearModules | Where-Object { $_.Kind -ceq 'psu' })[0]
    Assert-WtTest '장비 전면/후면 도면 모델: RAID 테두리 · 예비 베이 · CPU 1개 잠금 · 실물 후면 구획(srv2u/unity2u/sw1u/srv4u) · 12 PSU · 스위치 자유 포트 수용' (
        $srvSpec.FrontKind -ceq 'bays' -and $srvSpec.FrontBays.Count -eq 8 -and $srvSpec.FrontBays[2].IsSpare -and
        $srvSpec.FrontRaidGroups.Count -eq 1 -and $srvSpec.FrontRaidGroups[0].StartCol -eq 0 -and $srvSpec.FrontRaidGroups[0].EndCol -eq 1 -and
        $srvSpec.PortRows.Count -eq 1 -and $srvSpec.PortRows[0].DrawNo -eq 1 -and
        $srvSpec.RearLayout.Kind -ceq 'srv2u' -and $srvSpec.RearLayout.Risers.Count -eq 3 -and
        $stoSpec.RearLayout.Kind -ceq 'unity2u' -and $stoSpec.RearLayout.SpAMods.Count -ge 1 -and $stoSpec.RearLayout.SpBMods.Count -ge 1 -and
        $swSpec.RearLayout.Kind -ceq 'sw1u' -and $swSpec.RearLayout.FanCount -eq 4 -and
        $xeSpec.RearLayout.Kind -ceq 'srv4u' -and
        @($srv1CpuSpec.RearModules | Where-Object { $_.Kind -ceq 'locked' }).Count -ge 1 -and
        $xePsuMod.Ports.Count -eq 12 -and $swSpec.FrontKind -ceq 'switch' -and
        @($swSpec.PortRows | Where-Object { $_.PortName -ceq 'Gi1/0/24' }).Count -eq 1)

    # Unity 350F: SP 고정 포트 묶음이 둘(10GBASE-T, CNA)이어도 SPA-P* 이름이 겹치지 않는다
    $uni = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-dell-unity-350f' -Name 'S2-UNITY-350F'
    $uniNames = @((Get-WtInfraHwLayoutSpec $ctx2 $uni).RearModules | ForEach-Object { $_.Ports } | ForEach-Object { $_.Name })
    $uniDup = @($uniNames | Group-Object | Where-Object Count -gt 1)
    $uniEntries = @(Get-WtInfraHwPortEntries $ctx2 $uni)
    $srvPorts = @(Get-WtInfraHwPorts $ctx2 $s2Srv.id)
    Assert-WtTest '포트 이름 규칙: Unity 350F SP A/B 포트 중복 0건(SPA-P0~P3), 경량 포트 목록 · string[] 포트 후보 계약 유지' (
        $uniDup.Count -eq 0 -and ($uniNames -ccontains 'SPA-P3') -and ($uniNames -ccontains 'SPB-P3') -and
        @($uniEntries | Where-Object { $_.Name -ceq 'SPA-P0' -and $_.Group }).Count -eq 1 -and
        ($srvPorts -ccontains 'S1-P1') -and ($srvPorts -ccontains 'PSU1') -and @($srvPorts | Where-Object { $_ -isnot [string] }).Count -eq 0) ($uniDup.Name -join ',')

    # ---- 12. 랙 실장도 모델 (전면/후면 분리, 복수 0U PDU 4대, U 겹침 및 범위 초과 경고) ----------
    $rlOk = Get-WtInfraRackLayout $ctx2 $s2Rack.id
    $u40Sw = @($rlOk.FrontDevices | Where-Object { $_.Id -ceq $s2Sw.id })[0]
    $u40Pdu = @($rlOk.RearDevices | Where-Object { $_.Id -ceq $s2RearPdu.id })[0]
    Assert-WtTest '랙 실장도 정상 배치: 같은 U 전면 스위치 + 후면 PDU 동시 허용, 0U PDU 좌2 우2, 타팀 구분 및 전력 합계' (
        -not $u40Sw.HasOverlap -and -not $u40Pdu.HasOverlap -and
        $rlOk.LeftPdus.Count -eq 2 -and $rlOk.RightPdus.Count -eq 2 -and
        $rlOk.OtherCount -eq 1 -and $rlOk.TotalEffectiveW -gt 0 -and $rlOk.TotalKw -gt 0)

    # 겹침 + 범위 초과 장비 추가 확인
    $ovSrv = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-dell-r640-10sff' -Name 'S2-OVERLAP'
    $ovSrv.locationId = $s2Loc.id; $ovSrv.rackId = $s2Rack.id; $ovSrv.uStart = 10
    $ovSrv = Save-WtInfraHwRecord -Context $ctx2 -Draft $ovSrv
    $oorSrv = New-WtInfraHwRecord -Context $ctx2 -ModelId 'm-hpe-dl380g10-8sff' -Name 'S2-OOR'
    $oorSrv.locationId = $s2Loc.id; $oorSrv.rackId = $s2Rack.id; $oorSrv.uStart = 42
    $oorSrv = Save-WtInfraHwRecord -Context $ctx2 -Draft $oorSrv
    $rlWarn = Get-WtInfraRackLayout $ctx2 $s2Rack.id
    Assert-WtTest '랙 실장도 경고: 전면 U 겹침과 42U 범위 초과를 정확히 경고한다' (
        ($rlWarn.Warnings -join ' ') -like '*U 겹침*' -and ($rlWarn.Warnings -join ' ') -like '*범위를 벗어났습니다*')
    # 경고 테스트 장비 정리
    Remove-WtInfraHwRecord -Context $ctx2 -Id $ovSrv.id
    Remove-WtInfraHwRecord -Context $ctx2 -Id $oorSrv.id

    # ---- 13. 60x60cm 엑세스 플로어 상면도 모델 · 이동/충돌 · 랙 삭제 정합성 ----------------------
    $flPlan0 = Get-WtInfraFloorPlan $ctx2 $s2Loc.id
    [void](Set-WtInfraFloorRackPlacement -Context $ctx2 -LocationId $s2Loc.id -RackId $s2Rack.id -X 1 -Y 1 -W 1 -H 2 -Facing 'N')
    [void](Add-WtInfraFloorFacility -Context $ctx2 -LocationId $s2Loc.id -FacilityType '항온항습기' -Label 'CRAC-01' -X 4 -Y 1 -W 2 -H 2)
    [void](Add-WtInfraFloorAisle -Context $ctx2 -LocationId $s2Loc.id -Kind 'cold' -Label '냉기 통로 A' -X 1 -Y 3 -W 6 -H 2)
    $flOverlapErr = ''
    try { [void](Set-WtInfraFloorRackPlacement -Context $ctx2 -LocationId $s2Loc.id -RackId $s2RackExtra.id -X 1 -Y 2 -W 1 -H 2) } catch { $flOverlapErr = $_.Exception.Message }
    $flAfterPlace = Get-WtInfraFloorPlan $ctx2 $s2Loc.id
    $rkItem = @($flAfterPlace.items | Where-Object { $_.rackId -ceq $s2Rack.id })[0]
    [void](Move-WtInfraFloorItem -Context $ctx2 -LocationId $s2Loc.id -ItemId $rkItem.id -NewX 2 -NewY 1 -NewFacing 'E')
    $flMetrics = Get-WtInfraFloorMetrics $ctx2 $s2Loc.id
    $movedItem = @($flMetrics.Plan.items | Where-Object { $_.id -ceq $rkItem.id })[0]
    Assert-WtTest '60x60 상면도: 타일 60cm · 랙/설비/통로 배치 · 겹침 차단 · 드래그 이동/회전 · 랙 전력/장비 요약' (
        $flPlan0.tileCm -eq 60 -and $flOverlapErr -like '*겹칩니다*' -and
        $movedItem.x -eq 2 -and $movedItem.facing -ceq 'E' -and
        $flMetrics.RackMetricsById.ContainsKey($s2Rack.id) -and $flMetrics.UnplacedRacks.Count -ge 1 -and $flMetrics.TotalKw -gt 0)

    # 통로 이동 · 격자 크기 고정 · 회전 충돌 시 그대로
    $flAisle = @($flMetrics.Plan.aisles)[0]
    [void](Move-WtInfraFloorItem -Context $ctx2 -LocationId $s2Loc.id -ItemId $flAisle.id -NewX 2 -NewY 5 -NewW 5)
    $aisleOutErr = ''
    try { [void](Move-WtInfraFloorItem -Context $ctx2 -LocationId $s2Loc.id -ItemId $flAisle.id -NewX 14 -NewY 5) } catch { $aisleOutErr = $_.Exception.Message }
    $gridErr = ''
    $gridTry = Copy-WtItem (Get-WtInfraFloorPlan $ctx2 $s2Loc.id); $gridTry.cols = [int]$gridTry.cols + 2
    try { [void](Save-WtInfraFloorPlan -Context $ctx2 -Plan $gridTry) } catch { $gridErr = $_.Exception.Message }
    [void](Set-WtInfraFloorRackPlacement -Context $ctx2 -LocationId $s2Loc.id -RackId $s2RackExtra.id -X 3 -Y 1 -W 1 -H 2)
    $rotErr = ''
    try { [void](Move-WtInfraFloorItem -Context $ctx2 -LocationId $s2Loc.id -ItemId $rkItem.id -NewX 2 -NewY 1 -NewW 2 -NewH 1 -NewFacing 'S') } catch { $rotErr = $_.Exception.Message }
    $flAfter = Get-WtInfraFloorPlan $ctx2 $s2Loc.id
    $aisleNow = @($flAfter.aisles | Where-Object { $_.id -ceq $flAisle.id })[0]
    $rackNow = @($flAfter.items | Where-Object { $_.id -ceq $rkItem.id })[0]
    Assert-WtTest '상면도 편집: 통로 이동 · 크기(격자 경계만 검사) · 저장된 격자 크기 변경 차단 · 회전 충돌 시 방향/크기 유지' (
        $aisleNow.x -eq 2 -and $aisleNow.y -eq 5 -and $aisleNow.w -eq 5 -and $aisleOutErr -like '*범위*' -and $gridErr -like '*바꿀 수 없습니다*' -and
        $rotErr -like '*겹칩니다*' -and $rackNow.facing -ceq 'E' -and $rackNow.w -eq 1 -and $rackNow.h -eq 2 -and [int]$flAfter.cols -eq [int]$flPlan0.cols) "rot=$rotErr grid=$gridErr"

    # ---- 14. VM 구성도 모델 (os.json SSOT, EoSL 만료, 미지정 VM, 공유 데이터스토어) --------------
    $s2Hv = New-WtInfraOsRecord -Context $ctx2 -HostType '하이퍼바이저' -Hostname 'S2-ESXI-01'
    $s2Hv.hwId = $s2Srv.id; $s2Hv.osCatalogId = 'os-esxi80'
    $s2Hv.vmSpec.platformId = 'pf-vmware'; $s2Hv.vmSpec.clusterId = $s2Cl.id
    $s2Hv.networks = @([pscustomobject]@{ purposeId = 'np-mgmt'; ip = '10.88.1.10'; prefix = '24'; gateway = '10.88.1.1'; nic = 'vmk0'; vlanId = ''; note = '' })
    $s2Hv = Save-WtInfraOsRecord -Context $ctx2 -Draft $s2Hv

    $s2VmOk = New-WtInfraOsRecord -Context $ctx2 -HostType 'VM' -Hostname 'S2-APP-01'
    $s2VmOk.osCatalogId = 'os-rhel9'
    $s2VmOk.vmSpec.platformId = 'pf-vmware'; $s2VmOk.vmSpec.clusterId = $s2Cl.id; $s2VmOk.vmSpec.hostOsId = $s2Hv.id
    $s2VmOk.vmSpec.vcpu = 8; $s2VmOk.vmSpec.vramGB = 32; $s2VmOk.vmSpec.vdiskGB = 200; $s2VmOk.vmSpec.datastoreId = $s2Ds.id
    $s2VmOk = Save-WtInfraOsRecord -Context $ctx2 -Draft $s2VmOk

    $s2VmOld = New-WtInfraOsRecord -Context $ctx2 -HostType 'VM' -Hostname 'S2-OLD-01'
    $s2VmOld.osCatalogId = 'os-rhel6'
    $s2VmOld.vmSpec.platformId = 'pf-vmware'; $s2VmOld.vmSpec.clusterId = $s2Cl.id; $s2VmOld.vmSpec.hostOsId = $s2Hv.id
    $s2VmOld.vmSpec.vcpu = 4; $s2VmOld.vmSpec.vramGB = 16; $s2VmOld.vmSpec.vdiskGB = 100; $s2VmOld.vmSpec.datastoreId = $s2Ds.id
    $s2VmOld = Save-WtInfraOsRecord -Context $ctx2 -Draft $s2VmOld

    $s2VmOrph = New-WtInfraOsRecord -Context $ctx2 -HostType 'VM' -Hostname 'S2-ORPHAN-01'
    $s2VmOrph.osCatalogId = 'os-rhel9'
    $s2VmOrph.vmSpec.platformId = 'pf-vmware'; $s2VmOrph.vmSpec.clusterId = $s2Cl.id; $s2VmOrph.vmSpec.vcpu = 2; $s2VmOrph.vmSpec.vramGB = 8
    $s2VmOrph = Save-WtInfraOsRecord -Context $ctx2 -Draft $s2VmOrph

    $vmTopo = Get-WtInfraVmTopology $ctx2
    $prodCl = @($vmTopo.Clusters | Where-Object { $_.ClusterId -ceq $s2Cl.id })[0]
    $oldNode = @($prodCl.Hosts[0].Vms | Where-Object { $_.Hostname -ceq 'S2-OLD-01' })[0]
    Assert-WtTest 'VM 구성도 모델: 클러스터 · 호스트 · VM · EoSL 만료 감지 · 호스트 미지정 VM · 공유 데이터스토어' (
        $null -ne $prodCl -and $prodCl.HostCount -eq 1 -and $prodCl.VmCount -eq 3 -and
        $oldNode.IsEoslExpired -and $prodCl.UnassignedVms.Count -eq 1 -and $prodCl.Datastores.Count -eq 1 -and
        $prodCl.Datastores[0].Name -ceq 'DS-NVME-01')

    # ---- 15. 순수 .NET Excel (.xlsx) 내보내기 구조 무결성 검증 (상면도 · VM 구성도 시트 포함) -----
    $customProf = Get-WtInfraExportDefaultProfile
    $customProf.HwColumns[0].Header = '장비식별명'
    $customProf.HwColumns[2].Enabled = $false
    $xlsxBytes = ConvertTo-WtInfraXlsx -Context $ctx2 -Profile $customProf -RackIds @($s2Rack.id) -HwIds @($s2Srv.id, $s2Sw.id)
    Assert-WtTest '순수 .NET Excel(.xlsx): 비어있지 않은 ZIP 시그니처(PK) 바이트를 생성한다' (
        $xlsxBytes.Length -gt 2000 -and $xlsxBytes[0] -eq 0x50 -and $xlsxBytes[1] -eq 0x4B)

    $ms = [IO.MemoryStream]::new($xlsxBytes)
    $xmlErrors = [Collections.Generic.List[string]]::new()
    $mergeOverlaps = 0
    $hasGray125 = $false
    $hasCustomHeader = $false
    $sheetNames = [Collections.Generic.List[string]]::new()
    $sheetNameTooLong = $false
    try {
        $za = [IO.Compression.ZipArchive]::new($ms, [IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($ent in $za.Entries) {
                if ($ent.FullName -notlike '*.xml' -and $ent.FullName -notlike '*.rels') { continue }
                $sr = [IO.StreamReader]::new($ent.Open(), [Text.Encoding]::UTF8)
                try { $xmlTxt = $sr.ReadToEnd() } finally { $sr.Dispose() }
                try {
                    $xd = [xml]$xmlTxt
                    if ($ent.FullName -ceq 'xl/styles.xml') {
                        $fills = $xd.GetElementsByTagName('patternFill')
                        if ($fills.Count -ge 2 -and $fills[1].GetAttribute('patternType') -ceq 'gray125') { $hasGray125 = $true }
                    } elseif ($ent.FullName -ceq 'xl/workbook.xml') {
                        foreach ($sn in $xd.GetElementsByTagName('sheet')) {
                            $sname = $sn.GetAttribute('name')
                            $sheetNames.Add($sname)
                            if ($sname.Length -gt 31) { $sheetNameTooLong = $true }
                        }
                    } elseif ($ent.FullName -like 'xl/worksheets/sheet*.xml') {
                        if ($ent.FullName -ceq 'xl/worksheets/sheet1.xml' -and $xmlTxt.Contains('장비식별명') -and -not $xmlTxt.Contains('>분류<')) {
                            $hasCustomHeader = $true
                        }
                        $occ = [Collections.Generic.HashSet[string]]::new()
                        foreach ($mc in $xd.GetElementsByTagName('mergeCell')) {
                            $ref = $mc.GetAttribute('ref')
                            if ($ref -match '^([A-Z]+)(\d+):([A-Z]+)(\d+)$') {
                                $cToN = { param([string]$col) $n = 0; foreach ($ch in $col.ToCharArray()) { $n = $n * 26 + ([int]$ch - 64) }; $n }
                                $c1 = & $cToN $Matches[1]; $r1 = [int]$Matches[2]; $c2 = & $cToN $Matches[3]; $r2 = [int]$Matches[4]
                                for ($rr = $r1; $rr -le $r2; $rr++) {
                                    for ($cc = $c1; $cc -le $c2; $cc++) {
                                        if (-not $occ.Add("${rr}:${cc}")) { $mergeOverlaps++ }
                                    }
                                }
                            }
                        }
                    }
                } catch { $xmlErrors.Add("$($ent.FullName): $($_.Exception.Message)") }
            }
        } finally { $za.Dispose() }
    } finally { $ms.Dispose() }

    $hasFloorSheet = @($sheetNames | Where-Object { $_ -like '상면도_*' }).Count -ge 1
    $hasVmSheet = $sheetNames.Contains('VM구성도')
    Assert-WtTest '순수 .NET Excel(.xlsx) XML 무결성: 모든 XML 유효 · fills[1]=gray125 · 병합 겹침 0 · 시트명 31자 이내 · 상면도/VM 시트 포함 · 커스텀 칼럼 반영' (
        $xmlErrors.Count -eq 0 -and $hasGray125 -and $hasCustomHeader -and $sheetNames.Count -ge 8 -and
        $hasFloorSheet -and $hasVmSheet -and -not $sheetNameTooLong -and $mergeOverlaps -eq 0) (($xmlErrors -join '; ') + " sheets=$($sheetNames -join ',')")

    # ---- 15.5 전 모듈 AST 클로저 안전성 및 200대/20랙 도면 연산 성능 기준 -----------------------
    $closureBugs = [Collections.Generic.List[string]]::new()
    $gluedVars = [Collections.Generic.List[string]]::new()
    foreach ($mf in (Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.psm1')) {
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($mf.FullName, [ref]$null, [ref]$null)
        # "$total건"은 $total 뒤에 건이 붙은 글이 아니라 이름이 total건인 빈 변수다. 한글이 붙으면 $($total)건으로 쓴다
        foreach ($str in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)) {
            foreach ($nv in $str.NestedExpressions) {
                if ($nv -is [System.Management.Automation.Language.VariableExpressionAst] -and $nv.VariablePath.UserPath -match '[가-힣]') { $gluedVars.Add("$($mf.Name):$($nv.Extent.StartLineNumber) $($nv.Extent.Text)") }
            }
        }
        $definedFns = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($fn in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
            [void]$definedFns.Add($fn.Name)
        }
        $exportedFns = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($cmd in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -ieq 'Export-ModuleMember' }, $true)) {
            $el = $cmd.CommandElements
            for ($ei = 1; $ei -lt $el.Count; $ei++) {
                if ($el[$ei] -is [System.Management.Automation.Language.CommandParameterAst] -and $el[$ei].ParameterName -ieq 'Function' -and ($ei + 1) -lt $el.Count) {
                    foreach ($tok in ($el[$ei + 1].Extent.Text -split '[\s,@()''"]+')) {
                        if ($tok) { [void]$exportedFns.Add($tok) }
                    }
                }
            }
        }
        foreach ($inv in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $args[0].Member.Extent.Text -ieq 'GetNewClosure' }, $true)) {
            foreach ($call in $inv.Expression.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true)) {
                $cname = $call.GetCommandName()
                if ($cname -and $definedFns.Contains($cname) -and -not $exportedFns.Contains($cname)) {
                    $closureBugs.Add("$($mf.Name):$($call.Extent.StartLineNumber) -> $cname")
                }
            }
        }
    }
    Assert-WtTest 'AST 클로저 안전성: infra/*.psm1 전체에서 GetNewClosure 안 비공개 함수 호출 0건' ($closureBugs.Count -eq 0) ($closureBugs -join '; ')
    Assert-WtTest '화면 글: 문자열 안 변수 이름에 한글이 붙어 빈 글이 되는 곳 0건' ($gluedVars.Count -eq 0) ($gluedVars -join '; ')

    $perf2Test = New-WtTestData 'infra-stage2-perf'
    try {
        $p2Ctx = New-WtInfraContext
        Initialize-WtInfraHw $p2Ctx; Initialize-WtInfraCables $p2Ctx; Initialize-WtInfraFloor $p2Ctx
        $p2Loc = $p2Ctx.Lookups.locations[0]
        $p2Racks = @(for ($ri = 1; $ri -le 20; $ri++) {
            Add-WtInfraLookupItem -Context $p2Ctx -Table 'racks' -Name ("PERF-R{0:D2}" -f $ri) -Extra @{ locationId = $p2Loc.id; totalU = 42 }
        })
        $p2Bulk = @(for ($di = 0; $di -lt 200; $di++) {
            $h = New-WtInfraHwRecord -Context $p2Ctx -ModelId 'm-hpe-dl380g10-8sff' -Name ("P2-SRV-{0:D3}" -f ($di + 1))
            $h.locationId = $p2Loc.id
            $h.rackId = [string]$p2Racks[$di % 20].id
            $h.uStart = ([int][Math]::Floor($di / 20) * 3) + 1
            $h.compute.cpuPartId = 'p-cpu-4214r'; $h.compute.cpuQty = 2
            $h.power.psuPartId = 'p-psu-800w'; $h.power.psuQty = 2
            $h
        })
        $p2Ctx.HwStore = Save-WtStore -Store $p2Ctx.HwStore -Items $p2Bulk
        Wait-WtTestWrites
        Initialize-WtInfraHw $p2Ctx -Force
        $swCold = [Diagnostics.Stopwatch]::StartNew()
        $fmCold = Get-WtInfraFloorMetrics $p2Ctx ([string]$p2Loc.id)
        $swCold.Stop()
        $swHot = [Diagnostics.Stopwatch]::StartNew()
        $fmHot = Get-WtInfraFloorMetrics $p2Ctx ([string]$p2Loc.id)
        $swHot.Stop()
        $swFace = [Diagnostics.Stopwatch]::StartNew()
        $faceBench = Get-WtInfraHwLayoutSpec $p2Ctx $p2Ctx.HwItems[0]
        $swFace.Stop()
        Assert-WtTest "2단계 성능 기준(200대/20랙): 상면도 초기 $($swCold.ElapsedMilliseconds)ms (<1500ms), 캐시 재조회 $($swHot.ElapsedMilliseconds)ms (<50ms), 전면/후면 1대 $($swFace.ElapsedMilliseconds)ms (<100ms)" (
            $fmCold.TotalDevices -eq 200 -and $fmHot.TotalDevices -eq 200 -and $null -ne $faceBench.RearLayout -and
            $swCold.ElapsedMilliseconds -lt 1500 -and $swHot.ElapsedMilliseconds -lt 50 -and $swFace.ElapsedMilliseconds -lt 100)
    } finally {
        Remove-WtTestData $perf2Test
        Set-WtAppRoot $test.App
    }

    # ---- 16. 2단계 WPF 화면 5종 렌더링 · 1024px 레이아웃 · 슬롭/가운뎃점/원시색 0건 --------------
    if (Test-WtTestWpf) {
        $s2SlopHits = [Collections.Generic.List[string]]::new()
        $s2LayoutOk = $true
        & $infraMod {
            $script:ctx = $null
            $script:state.Editing = $false; $script:state.Draft = $null
            $script:state.SelectedHwId = ''; $script:state.SelectedRackId = ''; $script:state.SelectedLocationId = ''
        }
        foreach ($dTab in 'floor', 'rack', 'face', 'cables', 'vm') {
            & $infraMod { param($tb) Open-WtInfraDiagramTab -Tab $tb } $dTab
            & $measureHost $listEl 240 600
            & $measureHost $viewEl 760 600
            if ($viewEl.ActualWidth -le 0) { $s2LayoutOk = $false }
            foreach ($h in (& $checkNoSlop $viewEl "도면-$dTab")) { $s2SlopHits.Add($h) }
        }
        # 모든 장비 유형(서버/스토리지/스위치/GPU)의 전면/후면 WPF 렌더 무오류 확인
        foreach ($chkHw in @($s2Srv, $s2Sto, $s2Sw, $s2Xe)) {
            $fvBuilt = Build-WtInfraFaceView -Context $ctx2 -Hw $chkHw
            $fvBuilt.Root.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
            $fvBuilt.Root.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
            & $measureHost $fvBuilt.Root 760 600
            if ($fvBuilt.Root.ActualWidth -le 0) { $s2LayoutOk = $false }
        }
        $rawHexHits = @(Get-ChildItem (Join-Path $PSScriptRoot 'InfraCableView.psm1'), (Join-Path $PSScriptRoot 'InfraDiagramView.psm1') |
            Select-String -Pattern '#[0-9A-Fa-f]{6}\b')
        Assert-WtTest '2단계 WPF 화면 5종(상면도/랙/전면후면/선번장/VM): 1024px 레이아웃 정상 · 슬롭/가운뎃점 0건 · 원시 hex 0건' (
            $s2LayoutOk -and $s2SlopHits.Count -eq 0 -and $rawHexHits.Count -eq 0) (($s2SlopHits -join '; ') + " hex=$($rawHexHits.Count)")

        # 휠: 화면 스크롤 안의 표(가로 전용 스크롤) 위에서 굴려도 바깥 화면이 세로로 스크롤한다
        $wheelPage = New-WtPage
        $wheelPage.Root.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $wheelPage.Root.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        foreach ($wi in 1..3) { [void](Add-WtChild $wheelPage.Panel (New-WtInfraTable -Columns @(@{ Header = '이름'; Width = '*' }) -Rows @(1..12 | ForEach-Object { , @("행 $_") }))) }
        & $measureHost $wheelPage.Root 400 220
        $wheelTarget = $wheelPage.Panel.Children[0].Content
        $sendWheel = {
            param($target, [switch]$NoPreview)
            $events = if ($NoPreview) { @([Windows.UIElement]::MouseWheelEvent) } else { @([Windows.UIElement]::PreviewMouseWheelEvent, [Windows.UIElement]::MouseWheelEvent) }
            foreach ($ev in $events) { $a = [Windows.Input.MouseWheelEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, -120); $a.RoutedEvent = $ev; $target.RaiseEvent($a); if ($a.Handled) { break } }
            & $measureHost $wheelPage.Root 400 220
        }
        & $sendWheel $wheelTarget -NoPreview
        $wheelSwallowed = $wheelPage.Root.VerticalOffset
        & $sendWheel $wheelTarget
        Assert-WtTest '휠: 표(안쪽 가로 스크롤) 위 세로 휠이 바깥 화면을 스크롤한다(대조군: 넘기지 않으면 안쪽이 먹음)' (
            $wheelSwallowed -eq 0 -and $wheelPage.Root.VerticalOffset -gt 0) "전=$wheelSwallowed 뒤=$($wheelPage.Root.VerticalOffset)"

        # 선번장 필터: 위치 / 랙 / 장비 / 용도 / 분류(같은 쪽 장비가 모두 만족) + 장비 필터 상태 연동
        $null = Save-WtInfraCableRecord -Context $ctx2 -Draft (New-WtInfraCableRecord -ADevId $s2Sto.id -APort 'SPA-P0' -BDevId $s2Sw.id -BPort 'Gi1/0/1' -Use '관리' -Label 'R10-MGMT-01')
        $cv = Build-WtInfraCableView -Context $ctx2 -FilterDevId $s2Srv.id
        $cv.Root.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $cv.Root.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $cvs = $cv.State
        $cvCount = { @($cvs.List.ItemsSource).Count }
        $nDev = & $cvCount
        & $cvs.Dev.SetValue ''; & $cvs.Refresh $cvs; $nAll = & $cvCount
        $cvs.Use.SelectedItem = '관리'; $nUse = & $cvCount; $cvs.Use.SelectedIndex = 0
        $cvs.Cat.SelectedItem = '스토리지'; $nCatSto = & $cvCount
        & $cvs.Dev.SetValue $s2Sw.id; & $cvs.Refresh $cvs; $nSameSide = & $cvCount
        & $cvs.Dev.SetValue ''; $cvs.Cat.SelectedItem = '서버'; & $cvs.Rack.SetValue $s2Rack.id; & $cvs.Refresh $cvs; $nSrvRack = & $cvCount
        $cvs.Cat.SelectedIndex = 0; & $cvs.Rack.SetValue $s2RackExtra.id; & $cvs.Refresh $cvs; $nEmptyRack = & $cvCount
        & $cvs.Rack.SetValue ''; & $cvs.Loc.SetValue $s2Loc.id; & $cvs.Refresh $cvs; $nLoc = & $cvCount
        & $measureHost $cv.Root 760 600
        $cvTexts = @(Get-WtTestTexts $cv.Root)
        & $infraMod { param($id) Invoke-WtInfraJump 'cables' $id -Direct } $s2Srv.id
        $cfJump = & $infraMod { $script:state.CableFilterDevId }
        & $infraMod { Open-WtInfraDiagramTab -Tab 'cables' }
        $cfDirect = & $infraMod { $script:state.CableFilterDevId }
        Assert-WtTest '선번장 필터: 장비 1 / 전체 2 / 용도 1 / 분류 1 / 같은 쪽 조건 0 / 서버+랙 1 / 빈 랙 0 / 위치 2, 라벨 열 없음, [선번장] 이동은 장비 필터 · 직접 진입은 전체' (
            $nDev -eq 1 -and $nAll -eq 2 -and $nUse -eq 1 -and $nCatSto -eq 1 -and $nSameSide -eq 0 -and $nSrvRack -eq 1 -and $nEmptyRack -eq 0 -and $nLoc -eq 2 -and
            -not ($cvTexts -contains '라벨') -and $cfJump -ceq $s2Srv.id -and $cfDirect -ceq '') "dev=$nDev all=$nAll use=$nUse cat=$nCatSto same=$nSameSide srvRack=$nSrvRack empty=$nEmptyRack loc=$nLoc"

        # HW 상세: 슬롯 및 포트(연결 상대 · MAC), 연결된 케이블 섹션 없음, 편집 동기화가 구형 레코드에 새 필드를 넣지 않음
        $hwView = Build-WtInfraHwDetailView -Context $ctx2 -Hw $ctx2.HwById[$s2Srv.id]
        $hwView.Root.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $hwView.Root.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        & $measureHost $hwView.Root 760 600
        # 글자만 있는 버튼(링크)은 Content가 문자열이라 TextBlock 목록에 없다
        $collectBtnTexts = {
            param($el)
            if ($el -is [System.Windows.Controls.Button] -and $el.Content -is [string]) { $el.Content }
            foreach ($ch in [System.Windows.LogicalTreeHelper]::GetChildren($el)) { if ($ch -is [System.Windows.DependencyObject]) { & $collectBtnTexts $ch } }
        }
        $hwTexts = @(Get-WtTestTexts $hwView.Root) + @(& $collectBtnTexts $hwView.Root)
        $legacySw = Copy-WtItem $ctx2.HwById[$s2Sw.id]
        $swEdit = Build-WtInfraHwDetailView -Context $ctx2 -Hw $legacySw -Editing $true
        & $swEdit.Sync
        $swDiffs = @(Compare-WtInfraRecord -Kind 'hw' -Before $ctx2.HwById[$s2Sw.id] -After $legacySw -Context $ctx2)
        Assert-WtTest 'HW 상세: 슬롯 및 포트에 연결 상대 · MAC 표시, 연결된 케이블 섹션 제거, 편집 동기화가 구형 레코드에 새 필드를 넣지 않음' (
            ($hwTexts -contains '슬롯 및 포트') -and ($hwTexts -contains 'NET-TOR-01 / Gi1/0/24') -and ($hwTexts -contains '02:00:00:00:00:01') -and
            -not @($hwTexts | Where-Object { $_ -like '연결된 케이블*' }).Count -and $swDiffs.Count -eq 0 -and
            $null -eq $legacySw.PSObject.Properties['portMeta'] -and $null -eq $legacySw.PSObject.Properties['mgmtRole'] -and $null -eq $legacySw.PSObject.Properties['extraMgmtIps']) (($swDiffs | ForEach-Object Path) -join ',')

        # 상면도 우클릭 메뉴 · 머리 버튼 제거 · 열기 이동 확인 · 통로 드래그
        $openLog = [Collections.Generic.List[object]]::new()
        $flView = Build-WtInfraFloorView -Context $ctx2 -LocationId $s2Loc.id -Callbacks @{
            OnJumpRack = { param($rid, $direct) $openLog.Add(@{ Id = $rid; Direct = $direct }) }
        }
        $flTexts = @(Get-WtTestTexts $flView.Root)
        $aisleNode = @($flView.State.Nodes.Values | Where-Object { $_.IsAisle })[0]
        $menuHeads = & (Get-Module InfraDiagramView) {
            param($fs, $rid, $aNode)
            $m1 = [System.Windows.Controls.ContextMenu]::new(); Add-WtInfraFloorNodeItems $m1 $fs $fs.Nodes[$rid]
            $m2 = [System.Windows.Controls.ContextMenu]::new(); Add-WtInfraFloorCreateItems $m2 $fs 0 0
            Invoke-WtInfraFloorCommand @{ Fs = $fs; Cmd = 'open'; Item = $fs.Nodes[$rid].Obj }
            $origAx = [int]$aNode.Obj.x; $origAy = [int]$aNode.Obj.y
            $fs.Drag.Active = $true; $fs.Drag.Moved = $true; $fs.Drag.Item = $aNode.Obj; $fs.Drag.El = $aNode.El
            $fs.Drag.OrigX = $origAx; $fs.Drag.OrigY = $origAy; $fs.Drag.LastX = $origAx + 1; $fs.Drag.LastY = $origAy
            & $script:onFloorUp $aNode.El $null
            $movedAx = [int]$aNode.Obj.x
            [void](Move-WtInfraFloorItem -Context $fs.Context -LocationId $fs.LocationId -ItemId ([string]$aNode.Obj.id) -NewX $origAx -NewY $origAy)
            @{
                Rack = @($m1.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [string]$_.Header })
                Empty = @($m2.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [string]$_.Header })
                AisleMoved = ($movedAx -eq ($origAx + 1))
            }
        } $flView.State $rkItem.id $aisleNode
        Assert-WtTest '상면도 메뉴 · 통로 드래그: [+ 배치] 없음, 랙 열기 확인 경로, 통로 드래그 이동 저장' (
            -not ($flTexts -contains '배치') -and
            $openLog.Count -eq 1 -and $openLog[0].Id -ceq $s2Rack.id -and $null -eq $openLog[0].Direct -and
            $menuHeads.AisleMoved -and
            ($menuHeads.Rack -join '|') -ceq '랙 실장도 열기|이동|90도 회전|크기 변경|배치 해제' -and
            ($menuHeads.Empty[0]) -ceq '새 랙 생성' -and ($menuHeads.Empty[-1]) -ceq '통로 추가' -and $menuHeads.Empty.Count -eq 4) (($menuHeads.Rack + $menuHeads.Empty) -join '|')

        # 화면 틀: 1024 x 640 창의 오른쪽 폭(720)에서 가로로 넘치지 않고, 편집의 [저장]은 본문 스크롤 밖에 있어 내려도 보인다
        $frameViews = [ordered]@{
            'HW 보기' = (Build-WtInfraHwDetailView -Context $ctx2 -Hw $ctx2.HwById[$s2Srv.id]).Root
            'HW 편집' = (Build-WtInfraHwDetailView -Context $ctx2 -Hw (Copy-WtItem $ctx2.HwById[$s2Srv.id]) -Editing $true).Root
            'OS 보기' = (Build-WtInfraOsDetailView -Context $ctx2 -Os $ctx2.OsItems[0]).Root
            '전면/후면' = (Build-WtInfraFaceView -Context $ctx2 -Hw $ctx2.HwById[$s2Srv.id]).Root
            '스위치 전면' = (Build-WtInfraFaceView -Context $ctx2 -Hw $ctx2.HwById[$s2Sw.id]).Root
            '랙' = (Build-WtInfraRackView -Context $ctx2 -RackId $s2Rack.id).Root
            '선번장' = (Build-WtInfraCableView -Context $ctx2).Root
            'VM' = (Build-WtInfraVmView -Context $ctx2).Root
        }
        $visualAll = {
            param($el, [type]$type)
            if ($el -is $type) { $el }
            for ($vi = 0; $vi -lt [System.Windows.Media.VisualTreeHelper]::GetChildrenCount($el); $vi++) { & $visualAll ([System.Windows.Media.VisualTreeHelper]::GetChild($el, $vi)) $type }
        }
        $overflow = [Collections.Generic.List[string]]::new()
        foreach ($fk in $frameViews.Keys) {
            $frameViews[$fk].Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $frameViews[$fk].Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
            & $measureHost $frameViews[$fk] 720 576
            & $measureHost $frameViews[$fk] 720 576
            foreach ($fsv in @(& $visualAll $frameViews[$fk] ([System.Windows.Controls.ScrollViewer]))) { if ($fsv.ScrollableWidth -gt 0.5) { $overflow.Add("$fk +$([Math]::Round($fsv.ScrollableWidth))") } }
        }
        $saveBtn = @(& $visualAll $frameViews['HW 편집'] ([System.Windows.Controls.Button]) | Where-Object { $_.Content -is [string] -and $_.Content -ceq '저장' })[0]
        $upEl = $saveBtn; $inScroll = $false
        while ($upEl) { if ($upEl -is [System.Windows.Controls.ScrollViewer]) { $inScroll = $true }; $upEl = [System.Windows.Media.VisualTreeHelper]::GetParent($upEl) }
        Assert-WtTest '화면 틀: 1024px 창 폭에서 가로 넘침 0건, 편집 [저장]은 본문 스크롤 밖' ($overflow.Count -eq 0 -and $saveBtn -and -not $inScroll) ($overflow -join '; ')

        # 탭을 직접 바꾸면 보던 것을 잇는다: 장비 -> 그 랙 -> 그 전산실의 그 랙
        $flow = & $infraMod {
            param($hwId)
            $script:state.SelectedHwId = $hwId; $script:state.SelectedRackId = ''; $script:state.SelectedLocationId = ''; $script:state.SelectedFloorItemId = ''
            Sync-WtInfraFocus 'face' 'rack'
            $rackNow = $script:state.SelectedRackId
            Sync-WtInfraFocus 'rack' 'floor'
            @{ Rack = $rackNow; Loc = $script:state.SelectedLocationId; Item = $script:state.SelectedFloorItemId }
        } $s2Srv.id
        Assert-WtTest '맥락 연결: 장비에서 랙 탭은 그 장비의 랙, 상면도 탭은 그 전산실에서 그 랙을 고른다' (
            $flow.Rack -ceq $s2Rack.id -and $flow.Loc -ceq $s2Loc.id -and $flow.Item -ceq $rkItem.id) "$($flow.Rack) / $($flow.Loc) / $($flow.Item)"

        & $part.OnExit
        $timerClosed = & $infraMod { $null -eq $script:searchTimer }
        Assert-WtTest '종료 정리: OnExit에서 검색 타이머를 중지하고 해제한다' $timerClosed
    } else {
        Write-Host 'SKIP 인프라 WPF 화면 검사 (Windows STA에서만)'
    }
} finally {
    Remove-WtTestData $test
}
