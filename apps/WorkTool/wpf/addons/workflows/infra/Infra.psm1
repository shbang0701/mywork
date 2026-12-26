# @wt-part {"id":"infra","title":"인프라","icon":59248,"order":30,"settings":true}
# 업무 탭의 인프라 모듈(HW / OS / VM / SW / 선번장 / 전면도 / 후면도 / 랙 실장도 / 60x60 상면도 / VM 구성도 / 내보내기).
# 설계는 docs/plans/infra-design.md. 왼쪽 목록(New-WtInfraList)과 오른쪽 화면(New-WtInfraView)을 Workflows.psm1 틀에 등록한다.
# - 보기 모드는 읽기 전용, 편집 모드에서만 단건 Draft를 수정한다.
# - SavePending에서는 작성 중 Draft를 자동 커밋하지 않으며, ConfirmExit에서 미저장 Draft를 확인한다.
# - 검색 150ms 디바운스 타이머는 NewList에서 1개만 만들고 OnExit에서 정리한다.

$ErrorActionPreference = 'Stop'

Register-WtSettingDefault 'infra.outFolder' ''
Register-WtSettingDefault 'infra.exportProfile' ''

$script:ctx = $null
$script:listUi = @{}
$script:viewUi = @{}
$script:searchTimer = $null
$script:state = @{
    Mode = 'hw'             # 'hw' | 'os' | 'diagram'
    OsSubView = 'detail'    # 'detail' | 'matrix'
    DiagramTab = 'face'     # 'floor' | 'rack' | 'face' | 'cables' | 'vm'
    Query = ''
    FilterCat = '전체'
    SelectedHwId = ''
    SelectedOsId = ''
    SelectedRackId = ''
    SelectedLocationId = ''
    SelectedPort = ''
    CableFilterDevId = ''   # 선번장 장비 필터. 직접 들어가면 전체, 장비 화면의 [선번장]에서 오면 그 장비
    RackSide = 'both'
    InfraOnlyHi = $false
    SelectedFloorItemId = ''
    VmPlatformId = ''
    VmClusterId = ''
    VmQuery = ''
    Editing = $false
    IsNew = $false
    Before = $null
    Draft = $null
    CurrentSync = $null
}

function Get-WtInfraContext {
    if (-not $script:ctx) { $script:ctx = New-WtInfraContext }
    $script:ctx
}

function Sync-WtInfraActiveDraft {
    if ($script:state.Editing -and $script:state.CurrentSync) {
        & $script:state.CurrentSync
    }
}

function Test-WtInfraDirtyDraft {
    if (-not $script:state.Editing -or $null -eq $script:state.Draft) { return $false }
    Sync-WtInfraActiveDraft
    if ($script:state.IsNew) { return $true }
    $diffs = @(Compare-WtInfraRecord -Kind $script:state.Mode -Before $script:state.Before -After $script:state.Draft -Context (Get-WtInfraContext))
    $diffs.Count -gt 0
}

function Confirm-WtInfraDiscardIfDirty {
    if (-not (Test-WtInfraDirtyDraft)) {
        $script:state.Editing = $false; $script:state.IsNew = $false
        $script:state.Before = $null; $script:state.Draft = $null; $script:state.CurrentSync = $null
        return $true
    }
    $choice = Read-WtSaveChoice '저장하지 않은 인프라 편집 내용이 있습니다.'
    if ($choice -eq 'cancel') { return $false }
    if ($choice -eq 'save') { return (Invoke-WtInfraSaveDraft) }
    $script:state.Editing = $false; $script:state.IsNew = $false
    $script:state.Before = $null; $script:state.Draft = $null; $script:state.CurrentSync = $null
    $true
}

# 링크로 다른 화면에 넘어갈 때 한 번만 묻는다. 미저장 초안이 있으면 그 확인(저장 / 저장 안 함 / 취소)이 이동 확인을 대신한다.
function Confirm-WtInfraJump([string]$TargetLabel) {
    if (Test-WtInfraDirtyDraft) { return (Confirm-WtInfraDiscardIfDirty) }
    if (-not (Show-WtConfirm '화면 이동' "'$TargetLabel' 화면으로 이동할까요?" '이동' '취소')) { return $false }
    Confirm-WtInfraDiscardIfDirty
}

# 화면 링크(OnJump*)의 공통 처리. -Direct면 묻지 않는다(검사 · 내부 호출용).
function Invoke-WtInfraJump {
    param(
        [Parameter(Mandatory)][ValidateSet('face', 'rack', 'floor', 'cables', 'vm', 'hw', 'os')][string]$To,
        [string]$Id = '',
        [string]$Port = '',
        [string]$ClusterId = '',
        [switch]$Direct
    )
    $ctx = Get-WtInfraContext
    $hwName = if ($To -in 'face', 'cables', 'hw' -and $Id -and $ctx.HwById.ContainsKey($Id)) { [string]$ctx.HwById[$Id].name } else { $Id }
    $label = switch ($To) {
        'face' { "$hwName 전면/후면" }
        'rack' { "$(Get-WtInfraLookupName $ctx 'racks' $Id) 랙 실장도" }
        'floor' { "$(Get-WtInfraLookupName $ctx 'locations' $Id) 상면도" }
        'cables' { if ($Id) { "$hwName 선번장" } else { '선번장' } }
        'vm' { 'VM 구성도' }
        'hw' { "$hwName HW 상세" }
        'os' {
            if (!$ctx.OsLoaded) { Initialize-WtInfraOs $ctx }
            $osName = if ($ctx.OsById.ContainsKey($Id)) { [string]$ctx.OsById[$Id].hostname } else { $Id }
            "$osName OS 상세"
        }
    }
    if ($Direct) { if (-not (Confirm-WtInfraDiscardIfDirty)) { return } }
    elseif (-not (Confirm-WtInfraJump $label)) { return }
    switch ($To) {
        'face' { Open-WtInfraDiagramTab -Tab 'face' -HwId $Id -Port $Port }
        'rack' { Open-WtInfraDiagramTab -Tab 'rack' -RackId $Id }
        'floor' { Open-WtInfraDiagramTab -Tab 'floor' -LocationId $Id }
        'cables' { Open-WtInfraDiagramTab -Tab 'cables' -HwId $Id }
        'vm' { Open-WtInfraDiagramTab -Tab 'vm' -PlatformId $Id -ClusterId $ClusterId }
        'hw' {
            Initialize-WtInfraMode $ctx 'hw'
            $script:state.Mode = 'hw'; $script:state.SelectedHwId = $Id
            Set-WtInfraModeVisual 'hw'; Update-WtInfraFilterChoices; Update-WtInfraList; Update-WtInfraDetail
        }
        'os' {
            Initialize-WtInfraMode $ctx 'os'
            $script:state.Mode = 'os'; $script:state.OsSubView = 'detail'; $script:state.SelectedOsId = $Id
            Set-WtInfraModeVisual 'os'; Update-WtInfraFilterChoices; Update-WtInfraList; Update-WtInfraDetail
        }
    }
}

function Invoke-WtInfraSaveDraft {
    if (-not $script:state.Editing -or $null -eq $script:state.Draft) { return $true }
    Sync-WtInfraActiveDraft
    $ctx = Get-WtInfraContext
    $mode = $script:state.Mode
    $draft = $script:state.Draft
    $before = $script:state.Before
    $isNew = $script:state.IsNew

    $targetName = if ($mode -eq 'hw') { [string]$draft.name } else { [string]$draft.hostname }
    if ([string]::IsNullOrWhiteSpace($targetName)) {
        Show-WtMessage $(if ($mode -eq 'hw') { '장비명을 입력하세요.' } else { '호스트명을 입력하세요.' }) '인프라' 'Warning'
        return $false
    }

    $diffs = if ($isNew) { @() } else { @(Compare-WtInfraRecord -Kind $mode -Before $before -After $draft -Context $ctx) }
    if (-not $isNew -and -not $diffs.Count) {
        $script:state.Editing = $false; $script:state.Draft = $null; $script:state.Before = $null; $script:state.CurrentSync = $null
        Update-WtInfraDetail
        return $true
    }

    $commit = Show-WtInfraSaveCommitModal -Context $ctx -TargetName $targetName -Diffs $diffs -IsNew:$isNew
    if (-not $commit.Accepted) { return $false }

    try {
        $saved = if ($mode -eq 'hw') {
            Save-WtInfraHwRecord -Context $ctx -Draft $draft -Before $(if ($isNew) { $null } else { $before })
        } else {
            Save-WtInfraOsRecord -Context $ctx -Draft $draft -Before $(if ($isNew) { $null } else { $before })
        }
    } catch {
        Show-WtMessage $_.Exception.Message '인프라 저장' 'Warning'
        return $false
    }

    try {
        [void](Add-WtInfraHistoryEntry -Kind $mode -Id ([string]$saved.id) -WorkKind $commit.WorkKind -Summary $commit.Summary -TicketNo $commit.TicketNo -Diffs $diffs -SnapshotBefore $(if ($isNew) { $null } else { $before }))
    } catch {
        Show-WtMessage "본문은 저장되었으나 변경 이력 기록에 실패했습니다: $($_.Exception.Message)" '인프라' 'Warning'
    }

    if ($mode -eq 'hw') { $script:state.SelectedHwId = [string]$saved.id } else { $script:state.SelectedOsId = [string]$saved.id }
    $script:state.Editing = $false; $script:state.IsNew = $false
    $script:state.Before = $null; $script:state.Draft = $null; $script:state.CurrentSync = $null
    Update-WtInfraList
    Update-WtInfraDetail
    $true
}

function Open-WtInfraExportDialog {
    Sync-WtInfraActiveDraft
    $ctx = Get-WtInfraContext
    Initialize-WtInfraHw $ctx
    $hwId = $script:state.SelectedHwId
    if (-not $hwId -and $ctx.HwItems.Count) { $hwId = [string]$ctx.HwItems[0].id }
    $rkId = $script:state.SelectedRackId
    if (-not $rkId -and $hwId -and $ctx.HwById.ContainsKey($hwId)) { $rkId = [string]$ctx.HwById[$hwId].rackId }
    if (-not $rkId -and @($ctx.Lookups.racks).Count) { $rkId = [string]$ctx.Lookups.racks[0].id }
    $locId = $script:state.SelectedLocationId
    if (-not $locId -and $hwId -and $ctx.HwById.ContainsKey($hwId)) { $locId = [string]$ctx.HwById[$hwId].locationId }
    if (-not $locId -and @($ctx.Lookups.locations).Count) { $locId = [string]$ctx.Lookups.locations[0].id }
    Show-WtInfraExportModal -Context $ctx -CurrentRackId $rkId -CurrentHwId $hwId -CurrentLocationId $locId
}

function Open-WtInfraDiagramTab {
    param(
        [Parameter(Mandatory)][ValidateSet('floor', 'rack', 'face', 'cables', 'vm')][string]$Tab,
        [string]$HwId = '',
        [string]$Port = '',
        [string]$RackId = '',
        [string]$LocationId = '',
        [string]$PlatformId = '',
        [string]$ClusterId = ''
    )
    if (-not (Confirm-WtInfraDiscardIfDirty)) { return }
    $ctx = Get-WtInfraContext
    Initialize-WtInfraHw $ctx
    if ($Tab -in 'face', 'cables') { Initialize-WtInfraCables $ctx }
    if ($Tab -eq 'floor') { Initialize-WtInfraFloor $ctx }
    if ($Tab -eq 'vm') { Initialize-WtInfraOs $ctx }

    $script:state.Mode = 'diagram'
    $script:state.DiagramTab = $Tab
    if ($Tab -eq 'cables') { $script:state.CableFilterDevId = $HwId }
    if ($HwId) { $script:state.SelectedHwId = $HwId }
    if ($PSBoundParameters.ContainsKey('Port')) { $script:state.SelectedPort = $Port }
    if ($RackId) { $script:state.SelectedRackId = $RackId }
    if ($LocationId) { $script:state.SelectedLocationId = $LocationId; $script:state.SelectedFloorItemId = '' }
    if ($PSBoundParameters.ContainsKey('PlatformId')) { $script:state.VmPlatformId = $PlatformId }
    if ($PSBoundParameters.ContainsKey('ClusterId')) { $script:state.VmClusterId = $ClusterId }

    Set-WtInfraModeVisual 'diagram'
    Update-WtInfraFilterChoices
    Update-WtInfraList
    Update-WtInfraDetail
}

# 편집을 새로 열었을 때 첫 칸(이름)에 커서를 둔다. 값을 바꿔 다시 그릴 때는 옮기지 않는다
function Set-WtInfraEditFocus {
    if (-not $script:viewUi.EditPanel) { return }
    [void]$script:viewUi.EditPanel.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded, [Action]{
        if ($script:viewUi.EditPanel) { [void]$script:viewUi.EditPanel.MoveFocus([Windows.Input.TraversalRequest]::new('First')) }
    })
}

function Start-WtInfraCreate {
    if (-not (Confirm-WtInfraDiscardIfDirty)) { return }
    $ctx = Get-WtInfraContext
    if ($script:state.Mode -eq 'diagram') {
        if ($script:state.DiagramTab -eq 'cables') {
            Initialize-WtInfraCables $ctx
            Show-WtInfraCableModal -Context $ctx -DefaultADevId $script:state.CableFilterDevId -DefaultAPort '' -OnSaved {
                Update-WtInfraList; Update-WtInfraDetail
            }
            return
        }
        $targetMode = if ($script:state.DiagramTab -eq 'vm') { 'os' } else { 'hw' }
        $script:state.Mode = $targetMode
        Set-WtInfraModeVisual $targetMode
        Update-WtInfraFilterChoices
    }
    if ($script:state.Mode -eq 'hw') {
        Initialize-WtInfraHw $ctx
        $script:state.Draft = New-WtInfraHwRecord -Context $ctx
    } else {
        Initialize-WtInfraOs $ctx
        $script:state.OsSubView = 'detail'
        $script:state.Draft = New-WtInfraOsRecord -Context $ctx
    }
    $script:state.Editing = $true
    $script:state.IsNew = $true
    $script:state.Before = $null
    Update-WtInfraDetail
    Set-WtInfraEditFocus
}

function Start-WtInfraEdit {
    $ctx = Get-WtInfraContext
    if ($script:state.Mode -eq 'hw') {
        $rec = $ctx.HwById[$script:state.SelectedHwId]
        if (-not $rec) { return }
        $script:state.Before = $rec
        $script:state.Draft = Copy-WtItem $rec
    } elseif ($script:state.Mode -eq 'os') {
        $rec = $ctx.OsById[$script:state.SelectedOsId]
        if (-not $rec) { return }
        $script:state.Before = $rec
        $script:state.Draft = Copy-WtItem $rec
    } else { return }
    $script:state.Editing = $true
    $script:state.IsNew = $false
    Update-WtInfraDetail
    Set-WtInfraEditFocus
}

function Invoke-WtInfraDeleteCurrent {
    $ctx = Get-WtInfraContext
    if ($script:state.Mode -eq 'hw') {
        $rec = $ctx.HwById[$script:state.SelectedHwId]
        if (-not $rec) { return }
        Initialize-WtInfraOs $ctx
        Initialize-WtInfraCables $ctx
        $linked = if ($ctx.OsByHwId.ContainsKey([string]$rec.id)) { @($ctx.OsByHwId[[string]$rec.id]).Count } else { 0 }
        $cabCnt = @(Get-WtInfraDeviceCables $ctx ([string]$rec.id)).Count
        $notes = [Collections.Generic.List[string]]::new()
        if ($linked -gt 0) { $notes.Add("연결 OS/VM $($linked)건") }
        if ($cabCnt -gt 0) { $notes.Add("연결 케이블 $($cabCnt)건") }
        $msg = if ($notes.Count) { "'$($rec.name)'에 $($notes -join ', ')이 있습니다. 삭제할까요?" } else { "'$($rec.name)' 장비를 삭제할까요?" }
        if (-not (Show-WtConfirm '장비 삭제' $msg '삭제' '취소')) { return }
        Remove-WtInfraHwRecord -Context $ctx -Id ([string]$rec.id)
        $script:state.SelectedHwId = ''
    } elseif ($script:state.Mode -eq 'os') {
        $rec = $ctx.OsById[$script:state.SelectedOsId]
        if (-not $rec) { return }
        $childVms = if ([string]$rec.hostType -ceq '하이퍼바이저' -and $ctx.VmsByHostId.ContainsKey([string]$rec.id)) { @($ctx.VmsByHostId[[string]$rec.id]).Count } else { 0 }
        $msg = if ($childVms -gt 0) { "'$($rec.hostname)' 하이퍼바이저에 소속 VM이 $($childVms)대 있습니다. 삭제할까요?" } else { "'$($rec.hostname)' 항목을 삭제할까요?" }
        if (-not (Show-WtConfirm 'OS / VM 삭제' $msg '삭제' '취소')) { return }
        Remove-WtInfraOsRecord -Context $ctx -Id ([string]$rec.id)
        $script:state.SelectedOsId = ''
    } else { return }
    Update-WtInfraList
    Update-WtInfraDetail
}

function Invoke-WtInfraRestoreFromHistory($HistoryEntry) {
    try {
        $snap = Restore-WtInfraHistorySnapshot -HistoryEntry $HistoryEntry
    } catch {
        Show-WtMessage $_.Exception.Message '복원' 'Warning'; return
    }
    $ctx = Get-WtInfraContext
    $cur = if ($script:state.Mode -eq 'hw') { $ctx.HwById[$script:state.SelectedHwId] } else { $ctx.OsById[$script:state.SelectedOsId] }
    if (-not $cur) { return }
    Set-WtField $snap 'rev' ([int](Get-WtField $cur 'rev'))
    $script:state.Before = $cur
    $script:state.Draft = $snap
    $script:state.Editing = $true
    $script:state.IsNew = $false
    Update-WtInfraDetail
}

# ---- 왼쪽 목록 갱신
function Set-WtInfraModeVisual([string]$TargetMode) {
    if (-not $script:listUi.Seg) { return }
    $row = $script:listUi.Seg.Child
    if (-not ($row -is [Windows.Controls.Panel])) { return }
    $script:listUi.SuppressMode = $true
    try {
        foreach ($rb in $row.Children) {
            if ($rb -is [Windows.Controls.RadioButton] -and $rb.Tag) {
                $rb.IsChecked = ([string]$rb.Tag.Value -ceq $TargetMode)
            }
        }
    } finally { $script:listUi.SuppressMode = $false }
}

function Update-WtInfraFilterChoices {
    if (-not $script:listUi.Filter) { return }
    $cb = $script:listUi.Filter
    $showFilter = ($script:state.Mode -in 'hw', 'os') -or ($script:state.Mode -eq 'diagram' -and $script:state.DiagramTab -in 'face', 'cables')
    if ($script:listUi.FilterRow) {
        $script:listUi.FilterRow.Visibility = if ($showFilter) { 'Visible' } else { 'Collapsed' }
    }
    if (-not $showFilter) { return }
    $script:listUi.SuppressFilter = $true
    try {
        $cb.Items.Clear()
        [void]$cb.Items.Add('전체')
        if ($script:state.Mode -eq 'os') {
            foreach ($t in (Get-WtInfraConstants).HostTypes) { [void]$cb.Items.Add($t) }
        } else {
            foreach ($c in (Get-WtInfraConstants).HwCategories) { [void]$cb.Items.Add($c) }
        }
        $cb.SelectedItem = if ($cb.Items.Contains($script:state.FilterCat)) { $script:state.FilterCat } else { '전체' }
        $script:state.FilterCat = [string]$cb.SelectedItem
    } finally { $script:listUi.SuppressFilter = $false }
}

# 목록 한 줄. 운영 중인 것이 대부분이라 상태 배지는 그 밖의 상태에만 붙여 이상한 것이 눈에 띄게 한다
function New-WtInfraListRow([string]$Id, [string]$Name, [string]$Sub = '', [string]$Side = '', $Status = $null) {
    $calm = -not $Status -or $Status.Tone -eq 'ok'
    [pscustomobject]@{
        Id = $Id; Name = $Name; Sub = $Sub; Side = $Side
        StatusName = $(if ($calm) { '' } else { $Status.Name }); StatusTone = $(if ($calm) { '' } else { $Status.Tone })
    }
}

function Set-WtInfraListSelection($List,$Field,$Cache,$InCables) {
    $id=[string]$script:state[$Field]
    $selected=$Cache.ById[$id]
    if (!$selected -and $Cache.Rows.Count -and !$InCables -and $Field -ne 'VmClusterId' -and
        ($Field -in 'SelectedRackId','SelectedLocationId' -or (!$id -and !$script:state.Editing))) {
        $selected=$Cache.Rows[0]
        $script:state[$Field]=$selected.Id
    }
    if ($List.SelectedItem -ne $selected) {
        $List.SelectedItem=$selected
        if ($selected) { $List.ScrollIntoView($selected) }
    }
}

function Update-WtInfraList {
    if (-not $script:listUi.Head) { return }
    $ctx = Get-WtInfraContext
    $lb = $script:listUi.ListBox
    $q = $script:state.Query.Trim()
    $fCat = $script:state.FilterCat
    $script:listUi.SuppressSelect = $true
    try {
        $rows = [Collections.Generic.List[object]]::new()
        $listMode = if ($script:state.Mode -eq 'diagram') {
            switch ($script:state.DiagramTab) {
                'rack' { 'racks' }
                'floor' { 'locations' }
                'vm' { 'clusters' }
                default { 'hw' }
            }
        } else { $script:state.Mode }

        $inCables = $script:state.Mode -eq 'diagram' -and $script:state.DiagramTab -eq 'cables'
        $field=switch ($listMode) {
            hw { if ($inCables) { 'CableFilterDevId' } else { 'SelectedHwId' } }
            os { 'SelectedOsId' }
            racks { 'SelectedRackId' }
            locations { 'SelectedLocationId' }
            clusters { 'VmClusterId' }
        }
        # 자료와 검색 조건이 같으면 표를 떼지 않고 고른 줄만 맞춘다.
        $cache=$script:listUi.LastRows
        $stamp=@($listMode,$script:state.Mode,$q,$fCat,$ctx.HwStamp,$ctx.OsStamp,$ctx.LookupsStamp) -join '|'
        if ($cache -and $cache.Key -ceq $stamp -and [object]::ReferenceEquals($cache.Models,$ctx.Catalog.ModelsById) -and
            [object]::ReferenceEquals($cache.Os,$ctx.Catalog.OsById) -and [object]::ReferenceEquals($cache.Rows,$lb.ItemsSource)) {
            Set-WtInfraListSelection $lb $field $cache $inCables
            return
        }
        if ($listMode -eq 'hw') {
            foreach ($hw in $ctx.HwItems) {
                if ($fCat -and $fCat -ne '전체' -and [string]$hw.category -cne $fCat) { continue }
                $rackName = Get-WtInfraLookupName $ctx 'racks' ([string]$hw.rackId)
                $locName = Get-WtInfraLookupName $ctx 'locations' ([string]$hw.locationId)
                $mLabel = if ($hw.modelId -and $ctx.Catalog.ModelsById.ContainsKey([string]$hw.modelId)) { Get-WtInfraModelLabel $ctx.Catalog.ModelsById[[string]$hw.modelId] } else { '' }
                if ($q) {
                    $compName = Get-WtInfraLookupName $ctx 'companies' ([string]$hw.companyId)
                    $bizName = Get-WtInfraLookupName $ctx 'businesses' ([string]$hw.businessId)
                    $extraIps = @((Get-WtField $hw 'extraMgmtIps') | ForEach-Object { "$($_.role) $($_.ip)" }) -join ' '
                    $hay = "$($hw.name) $mLabel $locName $rackName $($hw.mgmtIp) $($hw.mgmtRole) $extraIps $($hw.serial) $($hw.assetNo) $compName $bizName $($hw.category)"
                    if ($hay.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                }
                $spot = if ($rackName) { "$rackName $(if ([int]$hw.uStart -gt 0) { "U$($hw.uStart)" } else { '0U' })" } elseif ($locName) { $locName } else { '위치 미입력' }
                $rowObj = New-WtInfraListRow ([string]$hw.id) ([string]$hw.name) $spot ([string]$hw.category) (Get-WtInfraStatusInfo $ctx ([string]$hw.statusId))
                $rows.Add($rowObj)
            }
        } elseif ($listMode -eq 'os') {
            foreach ($os in $ctx.OsItems) {
                if ($fCat -and $fCat -ne '전체' -and [string]$os.hostType -cne $fCat) { continue }
                $osName = if ($os.osCatalogId -and $ctx.Catalog.OsById.ContainsKey([string]$os.osCatalogId)) { [string]$ctx.Catalog.OsById[[string]$os.osCatalogId].name } else { '' }
                $netArr = @((Get-WtField $os 'networks'))
                $firstIp = if ($netArr.Count) { [string]$netArr[0].ip } else { '' }
                if ($q) {
                    $allIps = @($netArr | ForEach-Object { [string]$_.ip }) -join ' '
                    $compName = Get-WtInfraLookupName $ctx 'companies' ([string]$os.companyId)
                    $bizName = Get-WtInfraLookupName $ctx 'businesses' ([string]$os.businessId)
                    $hay = "$($os.hostname) $osName $allIps $compName $bizName $($os.hostType) $($os.role) $($os.kernel)"
                    if ($hay.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                }
                $rowObj = New-WtInfraListRow ([string]$os.id) ([string]$os.hostname) $(if ($firstIp) { $firstIp } else { 'IP 미입력' }) ([string]$os.hostType) (Get-WtInfraStatusInfo $ctx ([string]$os.statusId))
                $rows.Add($rowObj)
            }
        } elseif ($listMode -eq 'racks') {
            foreach ($rk in @($ctx.Lookups.racks)) {
                $rid = [string]$rk.id; $rname = [string]$rk.name
                $lname = Get-WtInfraLookupName $ctx 'locations' ([string](Get-WtField $rk 'locationId'))
                if ($q -and "$rname $lname".IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                $dc = if ($ctx.HwByRackId.ContainsKey($rid)) { $ctx.HwByRackId[$rid].Count } else { 0 }
                $tu = if ([int](Get-WtField $rk 'totalU') -gt 0) { [int]$rk.totalU } else { 42 }
                $rowObj = New-WtInfraListRow $rid $rname $lname "${tu}U, 장비 $($dc)대"
                $rows.Add($rowObj)
            }
        } elseif ($listMode -eq 'locations') {
            foreach ($loc in @($ctx.Lookups.locations)) {
                $lid = [string]$loc.id; $lname = [string]$loc.name
                if ($q -and $lname.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                $rkCnt = @($ctx.Lookups.racks | Where-Object { [string](Get-WtField $_ 'locationId') -ceq $lid }).Count
                $rowObj = New-WtInfraListRow $lid $lname "랙 $($rkCnt)대"
                $rows.Add($rowObj)
            }
        } elseif ($listMode -eq 'clusters') {
            $allRow = New-WtInfraListRow '' '전체 클러스터' '모든 가상화 플랫폼'
            $rows.Add($allRow)
            foreach ($cl in @($ctx.Lookups.clusters)) {
                $cid = [string]$cl.id; $cname = [string]$cl.name
                $pname = Get-WtInfraLookupName $ctx 'platforms' ([string](Get-WtField $cl 'platformId'))
                if ($q -and "$cname $pname".IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
                $rowObj = New-WtInfraListRow $cid $cname $pname
                $rows.Add($rowObj)
            }
        }
        $byId=[Collections.Generic.Dictionary[string,object]]::new([StringComparer]::Ordinal)
        foreach ($row in $rows) { $byId[$row.Id]=$row }
        $cache=$script:listUi.LastRows=@{ Key=$stamp; Rows=$rows.ToArray(); ById=$byId; Models=$ctx.Catalog.ModelsById; Os=$ctx.Catalog.OsById }
        $lb.ItemsSource=$cache.Rows
        Set-WtInfraListSelection $lb $field $cache $inCables
        $script:listUi.Head.Count.Text = "  $($rows.Count)"
        $script:listUi.MatrixBtn.Visibility = if ($script:state.Mode -eq 'os') { 'Visible' } else { 'Collapsed' }
        $script:listUi.Empty.Text = if ($q -or ($fCat -and $fCat -ne '전체')) { '맞는 항목이 없습니다.' } else { '등록된 항목이 없습니다.' }
        $script:listUi.Empty.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
    } finally { $script:listUi.SuppressSelect = $false }
}

# ---- 오른쪽 화면 갱신
function Update-WtInfraBanner {
    if (-not $script:viewUi.Banner) { return }
    $ctx = Get-WtInfraContext
    $errs = [Collections.Generic.List[string]]::new()
    if ($ctx.LookupsReadOnly) { $errs.Add("기준 정보 파일 오류(읽기 전용): $($ctx.LookupsError)") }
    if ($ctx.HwError) { $errs.Add("HW 파일 오류: $($ctx.HwError)") }
    if ($ctx.OsError) { $errs.Add("OS 파일 오류: $($ctx.OsError)") }
    if ($ctx.CablesError) { $errs.Add("선번장 파일 오류: $($ctx.CablesError)") }
    if ($ctx.FloorError) { $errs.Add("상면도 파일 오류: $($ctx.FloorError)") }
    if ($ctx.Catalog -and $ctx.Catalog.Error) { $errs.Add("카탈로그 파일 오류: $($ctx.Catalog.Error)") }
    if ($errs.Count) {
        $script:viewUi.Banner.Text.Text = ($errs -join ' / ')
        $script:viewUi.Banner.Root.Visibility = 'Visible'
    } else {
        $script:viewUi.Banner.Root.Visibility = 'Collapsed'
    }
}

function Set-WtInfraDiagramSubVisual([string]$Tab) {
    $script:viewUi.SuppressDiagramTab = $true
    try { foreach ($rb in $script:viewUi.DiagramTabs.Children) { $rb.IsChecked = ([string]$rb.Tag -ceq $Tab) } }
    finally { $script:viewUi.SuppressDiagramTab = $false }
}

# 보던 것을 다음 화면으로 잇는다: 장비를 보다가 랙 탭을 누르면 그 장비의 랙, 상면도를 누르면 그 전산실과 랙이 보인다.
# HW와 OS / VM도 서로 물린 것끼리 이어진다. 이어질 것이 없으면 전에 고른 것을 그대로 둔다
function Sync-WtInfraFocus([string]$From, [string]$To) {
    $ctx = Get-WtInfraContext
    $st = $script:state
    if ($From -eq 'os' -and $ctx.OsById -and $ctx.OsById.ContainsKey($st.SelectedOsId)) {
        $os = $ctx.OsById[$st.SelectedOsId]
        $hostId = [string](Get-WtField (Get-WtField $os 'vmSpec') 'hostOsId')
        $hwId = [string](Get-WtField $os 'hwId')
        if (-not $hwId -and $hostId -and $ctx.OsById.ContainsKey($hostId)) { $hwId = [string](Get-WtField $ctx.OsById[$hostId] 'hwId') }
        if ($hwId -and $ctx.HwById.ContainsKey($hwId)) { $st.SelectedHwId = $hwId }
    } elseif ($From -in 'hw', 'face') {
        $hw = $ctx.HwById[$st.SelectedHwId]
        if ($hw -and [string]$hw.rackId) { $st.SelectedRackId = [string]$hw.rackId }
        if ($hw -and [string]$hw.locationId) { $st.SelectedLocationId = [string]$hw.locationId }
        if ($To -eq 'os' -and $ctx.OsByHwId.ContainsKey($st.SelectedHwId)) {
            $linked = @($ctx.OsByHwId[$st.SelectedHwId])
            if (-not @($linked | Where-Object { [string]$_.id -ceq $st.SelectedOsId }).Count) { $st.SelectedOsId = [string]$linked[0].id }
        }
    } elseif ($From -eq 'rack') {
        $rk = $ctx.Lookups.racks | Where-Object { [string]$_.id -ceq $st.SelectedRackId } | Select-Object -First 1
        if ($rk -and [string](Get-WtField $rk 'locationId')) { $st.SelectedLocationId = [string]$rk.locationId }
    }
    if ($To -ne 'floor' -and $From -ne 'floor') { return }
    $items = @((Get-WtField (Get-WtInfraFloorPlan $ctx $st.SelectedLocationId) 'items'))
    if ($To -eq 'floor') {
        $spot = $items | Where-Object { $_ -and [string](Get-WtField $_ 'rackId') -and [string]$_.rackId -ceq $st.SelectedRackId } | Select-Object -First 1
        $st.SelectedFloorItemId = if ($spot) { [string]$spot.id } else { '' }
    } else {
        $spot = $items | Where-Object { $_ -and [string]$_.id -ceq $st.SelectedFloorItemId } | Select-Object -First 1
        if ($spot -and [string](Get-WtField $spot 'rackId')) { $st.SelectedRackId = [string]$spot.rackId }
    }
}

function Show-WtInfraEmptyView([string]$Text, [string]$AddText) {
    $addBtn = New-WtButton $AddText -Kind Primary
    $addBtn.Add_Click({ Start-WtInfraCreate })
    $card = New-WtCard
    $card.Child = (New-WtEmptyState $Text @($addBtn)).Root
    $script:viewUi.Host.Content = $card
}

function Update-WtInfraDetail {
    if (-not $script:viewUi.Host) { return }
    $ctx = Get-WtInfraContext
    Update-WtInfraBanner
    $script:state.CurrentSync = $null

    $script:viewUi.TabStrip.Visibility = if ($script:state.Mode -eq 'diagram') { 'Visible' } else { 'Collapsed' }

    if ($script:state.Mode -eq 'diagram') {
        Set-WtInfraDiagramSubVisual $script:state.DiagramTab
        $dTab = $script:state.DiagramTab
        switch ($dTab) {
            'cables' {
                $built = Build-WtInfraCableView -Context $ctx -FilterDevId $script:state.CableFilterDevId -Callbacks @{
                    OnJumpFace = { param($hid, $prt) Invoke-WtInfraJump 'face' $hid $prt }
                    OnFilterDev = { param($hid) $script:state.CableFilterDevId = $hid; Update-WtInfraList }
                    OnChanged = { Update-WtInfraList }
                }
                $script:viewUi.Host.Content = $built.Root
            }
            'face' {
                $hwObj = if ($script:state.SelectedHwId -and $ctx.HwById.ContainsKey($script:state.SelectedHwId)) { $ctx.HwById[$script:state.SelectedHwId] } elseif ($ctx.HwItems.Count) { $ctx.HwItems[0] } else { $null }
                if ($hwObj) { $script:state.SelectedHwId = [string]$hwObj.id }
                $built = Build-WtInfraFaceView -Context $ctx -Hw $hwObj -SelectedPort $script:state.SelectedPort -Callbacks @{
                    OnRememberPort = {
                        param($prt)
                        $script:state.SelectedPort = $prt
                    }
                    OnJumpFace = { param($hid, $prt) Invoke-WtInfraJump 'face' $hid $prt }
                    OnJumpHw = { param($hid) Invoke-WtInfraJump 'hw' $hid }
                    OnJumpRack = { param($rid) Invoke-WtInfraJump 'rack' $rid }
                    OnJumpFloor = { param($lid) Invoke-WtInfraJump 'floor' $lid }
                    OnJumpCables = { param($hid) Invoke-WtInfraJump 'cables' $hid }
                }
                $script:viewUi.Host.Content = $built.Root
            }
            'rack' {
                $built = Build-WtInfraRackView -Context $ctx -RackId $script:state.SelectedRackId -Side $script:state.RackSide -InfraOnlyHi $script:state.InfraOnlyHi -Callbacks @{
                    OnChangeSide = { param($sd) $script:state.RackSide = $sd; Update-WtInfraDetail }
                    OnToggleInfraOnly = { param($flag) $script:state.InfraOnlyHi = [bool]$flag; Update-WtInfraDetail }
                    OnJumpFace = { param($hid, $prt) Invoke-WtInfraJump 'face' $hid $prt }
                    OnJumpFloor = { param($lid) Invoke-WtInfraJump 'floor' $lid }
                }
                $script:viewUi.Host.Content = $built.Root
            }
            'floor' {
                $built = Build-WtInfraFloorView -Context $ctx -LocationId $script:state.SelectedLocationId -SelectedItemId $script:state.SelectedFloorItemId -Callbacks @{
                    OnRememberFloorItem = { param($iid) $script:state.SelectedFloorItemId = $iid }
                    OnJumpRack = { param($rid) Invoke-WtInfraJump 'rack' $rid }
                    OnChanged = { Update-WtInfraList; Update-WtInfraDetail }
                }
                $script:viewUi.Host.Content = $built.Root
            }
            'vm' {
                $built = Build-WtInfraVmView -Context $ctx -PlatformFilter $script:state.VmPlatformId -ClusterFilter $script:state.VmClusterId -Query $script:state.VmQuery -Callbacks @{
                    OnFilterChange = {
                        param($pf, $cl, $vq)
                        $script:state.VmPlatformId = $pf
                        $script:state.VmClusterId = $cl
                        $script:state.VmQuery = $vq
                        Update-WtInfraList
                        Update-WtInfraDetail
                    }
                    OnRememberQuery = { param($vq) $script:state.VmQuery = $vq }
                    OnJumpOs = { param($oid) Invoke-WtInfraJump 'os' $oid }
                    OnJumpHw = { param($hid) Invoke-WtInfraJump 'hw' $hid }
                }
                $script:viewUi.Host.Content = $built.Root
            }
        }
        return
    }

    if ($script:state.Mode -eq 'os' -and $script:state.OsSubView -eq 'matrix' -and -not $script:state.Editing) {
        $mv = Build-WtInfraOsMatrixView -Context $ctx -OnSelectOs {
            param($oid)
            $script:state.OsSubView = 'detail'
            $script:state.SelectedOsId = $oid
            Update-WtInfraList
            Update-WtInfraDetail
        } -OnBack {
            $script:state.OsSubView = 'detail'
            Update-WtInfraDetail
        }
        $script:viewUi.Host.Content = $mv.Root
        return
    }

    if ($script:state.Mode -eq 'hw') {
        # 목록과 상세는 진입할 때 준비한 같은 판의 장비, OS, 케이블 인덱스를 본다.
        $target = if ($script:state.Editing) { $script:state.Draft } else { $ctx.HwById[$script:state.SelectedHwId] }
        if (-not $target) {
            Show-WtInfraEmptyView '등록된 하드웨어가 없습니다.' '하드웨어 추가'
            return
        }
        $built = Build-WtInfraHwDetailView -Context $ctx -Hw $target -Editing $script:state.Editing -Callbacks @{
            OnStartEdit = { Start-WtInfraEdit }
            OnDelete = { Invoke-WtInfraDeleteCurrent }
            OnSave = { [void](Invoke-WtInfraSaveDraft) }
            OnCancel = { [void](Confirm-WtInfraDiscardIfDirty); Update-WtInfraDetail }
            OnRestore = { param($entry) Invoke-WtInfraRestoreFromHistory $entry }
            OnJumpOs = { param($oid) Invoke-WtInfraJump 'os' $oid }
            OnJumpFace = { param($hid, $prt) Invoke-WtInfraJump 'face' $hid $prt }
            OnJumpRack = { param($rid) Invoke-WtInfraJump 'rack' $rid }
            OnJumpFloor = { param($lid) Invoke-WtInfraJump 'floor' $lid }
            OnCableChanged = { Update-WtInfraDetail }
            OnModelChanged = {
                param($newMid)
                Sync-WtInfraActiveDraft
                Apply-WtInfraModelToHwDraft $ctx $script:state.Draft $newMid
                Update-WtInfraDetail
            }
            OnCategoryChanged = {
                param($nextCat)
                Sync-WtInfraActiveDraft
                Set-WtField $script:state.Draft 'category' $nextCat
                Update-WtInfraDetail
            }
            OnRerender = { Sync-WtInfraActiveDraft; Update-WtInfraDetail }
        }
        $script:state.CurrentSync = $built.Sync
        $script:viewUi.Host.Content = $built.Root
        $script:viewUi.EditPanel = $built.Panel
    } else {
        $target = if ($script:state.Editing) { $script:state.Draft } else { $ctx.OsById[$script:state.SelectedOsId] }
        if (-not $target) {
            Show-WtInfraEmptyView '등록된 OS / VM이 없습니다.' 'OS / VM 추가'
            return
        }
        $built = Build-WtInfraOsDetailView -Context $ctx -Os $target -Editing $script:state.Editing -Callbacks @{
            OnStartEdit = { Start-WtInfraEdit }
            OnDelete = { Invoke-WtInfraDeleteCurrent }
            OnSave = { [void](Invoke-WtInfraSaveDraft) }
            OnCancel = { [void](Confirm-WtInfraDiscardIfDirty); Update-WtInfraDetail }
            OnRestore = { param($entry) Invoke-WtInfraRestoreFromHistory $entry }
            OnSyncBeforeModal = { Sync-WtInfraActiveDraft }
            OnHostTypeChanged = {
                param($nextType)
                Sync-WtInfraActiveDraft
                Set-WtField $script:state.Draft 'hostType' $nextType
                Update-WtInfraDetail
            }
            OnRerender = { Update-WtInfraDetail }
            OnJumpHw = { param($hwid) Invoke-WtInfraJump 'hw' $hwid }
            OnJumpRack = { param($rid) Invoke-WtInfraJump 'rack' $rid }
            OnJumpFloor = { param($lid) Invoke-WtInfraJump 'floor' $lid }
            OnJumpOs = { param($oid) Invoke-WtInfraJump 'os' $oid }
            OnJumpVmMap = { param($pf, $cl) Invoke-WtInfraJump 'vm' $pf -ClusterId $cl }
        }
        $script:state.CurrentSync = $built.Sync
        $script:viewUi.Host.Content = $built.Root
        $script:viewUi.EditPanel = $built.Panel
    }
}

# ---- 왼쪽 목록 · 오른쪽 화면 생성 (Workflows.psm1 계약)
# 목록 머리의 더 보기: 날마다 쓰지 않는 것들을 이름이 보이는 메뉴에 모은다
$script:moreMenuCmd = {
    param($cmd)
    if ($cmd -eq 'export') { Open-WtInfraExportDialog; return }
    Sync-WtInfraActiveDraft
    $ctx = Get-WtInfraContext
    Initialize-WtInfraHw $ctx
    if ($cmd -eq 'lookups') { Show-WtInfraLookupsModal -Context $ctx -OnChanged { Update-WtInfraList; Update-WtInfraDetail } }
    else { Show-WtInfraCatalogModal -Context $ctx -OnChanged { Update-WtInfraList; Update-WtInfraDetail } }
}

function New-WtInfraList {
    $dock = [Windows.Controls.DockPanel]::new()
    $dock.LastChildFill = $true

    $addBtn = New-WtButton '' -Kind Icon -Icon 0xE710 -ToolTip '추가 (Ctrl+N)'
    $addBtn.Add_Click({ Start-WtInfraCreate })
    $moreBtn = New-WtButton '' -Kind Icon -Icon 0xE712 -ToolTip '더 보기'
    [Windows.Automation.AutomationProperties]::SetName($addBtn, '추가')
    [Windows.Automation.AutomationProperties]::SetName($moreBtn, '더 보기')
    $moreBtn.ContextMenu = New-WtHomePinContextMenu
    foreach ($m in @(@('Excel 내보내기', 'export'), @('기준 정보', 'lookups'), @('참조 카탈로그', 'catalog'))) {
        [void]$moreBtn.ContextMenu.Items.Add((New-WtMenuItem $m[0] $script:moreMenuCmd $m[1]))
    }
    $moreBtn.Add_Click({ param($s, $e) Open-WtButtonMenu $s })

    $head = New-WtPartListHead '인프라' @($addBtn, $moreBtn) '0'
    [Windows.Controls.DockPanel]::SetDock($head.Root, 'Top')
    [void]$dock.Children.Add($head.Root)

    $ctrlStack = New-WtStack Vertical 8
    $ctrlStack.Margin = [Windows.Thickness]::new(12, 4, 12, 8)

    $seg = New-WtSegmented @(@('hw', 'HW'), @('os', 'OS/VM'), @('diagram', '도면')) 'hw' 'infra-mode-seg' {
        param($val)
        if ($script:listUi.SuppressMode -or $script:state.Mode -ceq $val) { return }
        if (-not (Confirm-WtInfraDiscardIfDirty)) { Set-WtInfraModeVisual $script:state.Mode; return }
        $ctx = Get-WtInfraContext
        Initialize-WtInfraMode $ctx $val
        Sync-WtInfraFocus $(if ($script:state.Mode -eq 'diagram') { $script:state.DiagramTab } else { $script:state.Mode }) $(if ($val -eq 'diagram') { $script:state.DiagramTab } else { $val })
        $script:state.Mode = $val
        $script:state.OsSubView = 'detail'
        $script:state.FilterCat = '전체'
        $script:state.CableFilterDevId = ''
        Update-WtInfraFilterChoices
        Update-WtInfraList
        Update-WtInfraDetail
    }
    $seg.HorizontalAlignment = 'Stretch'
    if ($seg.Child -is [Windows.Controls.Panel]) {
        $segGrid = [Windows.Controls.Grid]::new()
        $weights = @(0.85, 1.3, 0.85)
        for ($ci = 0; $ci -lt $weights.Count; $ci++) {
            $cd = [Windows.Controls.ColumnDefinition]::new()
            $cd.Width = [Windows.GridLength]::new($weights[$ci], 'Star')
            $segGrid.ColumnDefinitions.Add($cd)
        }
        $origChildren = @($seg.Child.Children)
        $seg.Child.Children.Clear()
        for ($ci = 0; $ci -lt $origChildren.Count; $ci++) {
            $rb = $origChildren[$ci]
            if ($rb -is [Windows.Controls.Control]) {
                $rb.Padding = [Windows.Thickness]::new(4, 0, 4, 0)
                $rb.HorizontalAlignment = 'Stretch'
            }
            [Windows.Controls.Grid]::SetColumn($rb, [Math]::Min($ci, 2))
            [void]$segGrid.Children.Add($rb)
        }
        $seg.Child = $segGrid
    }
    [void](Add-WtChild $ctrlStack $seg)

    $search = New-WtSearchBox '검색' -Compact
    [void](Add-WtChild $ctrlStack $search.Root)

    $filterRow = [Windows.Controls.DockPanel]::new()
    $matrixBtn = New-WtButton '전체 표' -Kind Link -ToolTip 'OS / VM과 설치 SW를 한 표로 보기'
    $matrixBtn.Visibility = 'Collapsed'
    $matrixBtn.Margin = [Windows.Thickness]::new(4, 0, -4, 0)
    $matrixBtn.Add_Click({
        if (-not (Confirm-WtInfraDiscardIfDirty)) { return }
        $script:state.OsSubView = if ($script:state.OsSubView -eq 'matrix') { 'detail' } else { 'matrix' }
        Update-WtInfraDetail
    })
    [Windows.Controls.DockPanel]::SetDock($matrixBtn, 'Right')
    $filterCb = New-WtInfraComboBox @('전체') '전체'
    [Windows.Automation.AutomationProperties]::SetName($filterCb, '분류')
    [void]$filterRow.Children.Add($matrixBtn)
    [void]$filterRow.Children.Add($filterCb)
    [void](Add-WtChild $ctrlStack $filterRow)

    [Windows.Controls.DockPanel]::SetDock($ctrlStack, 'Top')
    [void]$dock.Children.Add($ctrlStack)

    $empty = New-WtText '' 'T.Sub'
    $empty.Margin = [Windows.Thickness]::new(20, 8, 12, 0)
    $empty.Visibility = 'Collapsed'
    [Windows.Controls.DockPanel]::SetDock($empty, 'Top')
    [void]$dock.Children.Add($empty)

    $lb = [Windows.Controls.ListBox]::new()
    Set-WtStyle $lb 'List'
    $lb.Margin = [Windows.Thickness]::new(8, 0, 8, 8)
    $lb.SetResourceReference([Windows.Controls.ItemsControl]::ItemContainerStyleProperty, 'Row.TwoLine')
    $lb.ItemTemplate = ConvertFrom-WtXaml @"
<DataTemplate {NS}>
  <StackPanel>
    <DockPanel>
      $(Get-WtInfraStatusChipXaml 'DockPanel.Dock="Right" Margin="8,0,0,0"')
      <TextBlock Text="{Binding Name}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center"/>
    </DockPanel>
    <DockPanel>
      <TextBlock DockPanel.Dock="Right" Text="{Binding Side}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" Margin="8,0,0,0"/>
      <TextBlock Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
    </DockPanel>
  </StackPanel>
</DataTemplate>
"@
    [void]$dock.Children.Add($lb)

    # 검색 디바운스 타이머는 뷰당 1개만 생성한다(Refresh 재등록 금지).
    if ($script:searchTimer) { $script:searchTimer.Stop() }
    $script:searchTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:searchTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:searchTimer.Add_Tick({
        $script:searchTimer.Stop()
        Update-WtInfraList
    })

    $search.Box.Add_TextChanged({
        param($s, $e)
        $script:state.Query = $s.Text
        if ($script:searchTimer) { $script:searchTimer.Stop(); $script:searchTimer.Start() }
    })

    $filterCb.Add_SelectionChanged({
        param($s, $e)
        if ($script:listUi.SuppressFilter) { return }
        $script:state.FilterCat = [string]$s.SelectedItem
        Update-WtInfraList
    })

    $lb.Add_SelectionChanged({
        param($s, $e)
        if ($script:listUi.SuppressSelect) { return }
        if ($null -eq $s.SelectedItem) { return }
        $nextId = [string]$s.SelectedItem.Id
        if (-not (Confirm-WtInfraDiscardIfDirty)) { Update-WtInfraList; return }
        if ($script:state.Mode -eq 'hw') {
            $script:state.SelectedHwId = $nextId
        } elseif ($script:state.Mode -eq 'os') {
            $script:state.SelectedOsId = $nextId; $script:state.OsSubView = 'detail'
        } elseif ($script:state.Mode -eq 'diagram') {
            switch ($script:state.DiagramTab) {
                'rack' { $script:state.SelectedRackId = $nextId }
                'floor' { $script:state.SelectedLocationId = $nextId; $script:state.SelectedFloorItemId = '' }
                'vm' { $script:state.VmClusterId = $nextId }
                'cables' { $script:state.SelectedHwId = $nextId; $script:state.CableFilterDevId = $nextId }
                default { $script:state.SelectedHwId = $nextId; $script:state.SelectedPort = '' }
            }
        }
        Update-WtInfraDetail
    })

    $script:listUi = @{
        Root = $dock; Head = $head; Seg = $seg; ListBox = $lb; SearchBox = $search.Box
        Filter = $filterCb; FilterRow = $filterRow; MatrixBtn = $matrixBtn; Empty = $empty
        SuppressSelect = $false; SuppressFilter = $false; SuppressMode = $false
    }
    Update-WtInfraFilterChoices
    $dock
}

function New-WtInfraView {
    $dock = [Windows.Controls.DockPanel]::new()
    $dock.LastChildFill = $true
    $banner = New-WtInfraBanner '' 'err'
    [Windows.Controls.DockPanel]::SetDock($banner.Root, 'Top')
    [void]$dock.Children.Add($banner.Root)

    # 도면 탭 줄: 머리 카드 위에 붙는다. 화면을 옮겨도 이 줄과 머리는 제자리에 있다
    $strip = [Windows.Controls.Border]::new()
    Set-WtStyle $strip 'Page.TabStrip'
    $strip.Visibility = 'Collapsed'
    $stripDock = [Windows.Controls.DockPanel]::new()
    $expBtn = New-WtButton '내보내기' -Kind Link -ToolTip '도면과 표를 Excel로 내보내기'
    $expBtn.VerticalAlignment = 'Center'
    $expBtn.Add_Click({ Open-WtInfraExportDialog })
    [Windows.Controls.DockPanel]::SetDock($expBtn, 'Right')
    [void]$stripDock.Children.Add($expBtn)
    $tabRow = New-WtStack Horizontal
    foreach ($t in @(@('floor', '상면도'), @('rack', '랙 실장도'), @('face', '전면/후면'), @('cables', '선번장'), @('vm', 'VM 구성'))) {
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Page.Tab'
        $rb.GroupName = 'infra-diagram-tab'; $rb.Content = $t[1]; $rb.Tag = $t[0]
        $rb.Add_Checked({
            param($s, $e)
            if ($script:viewUi.SuppressDiagramTab -or $script:state.DiagramTab -ceq $s.Tag) { return }
            if (-not (Confirm-WtInfraDiscardIfDirty)) { Set-WtInfraDiagramSubVisual $script:state.DiagramTab; return }
            Sync-WtInfraFocus $script:state.DiagramTab $s.Tag
            Open-WtInfraDiagramTab -Tab $s.Tag
        })
        [void]$tabRow.Children.Add($rb)
    }
    [void]$stripDock.Children.Add($tabRow)
    $strip.Child = $stripDock
    [Windows.Controls.DockPanel]::SetDock($strip, 'Top')
    [void]$dock.Children.Add($strip)

    $contentHost = [Windows.Controls.ContentControl]::new()
    $contentHost.Focusable = $false
    [void]$dock.Children.Add($contentHost)

    $script:viewUi = @{
        Root = $dock; Banner = $banner; TabStrip = $strip; DiagramTabs = $tabRow
        Host = $contentHost; SuppressDiagramTab = $false
    }
    $dock
}

function Update-WtInfraView {
    if ($script:state.Editing) { Sync-WtInfraActiveDraft; return }
    $st=$script:state
    $key=@($st.Mode,$st.DiagramTab,$st.Query,$st.FilterCat,$st.OsSubView,$st.SelectedHwId,$st.SelectedOsId,
        $st.SelectedRackId,$st.SelectedLocationId,$st.CableFilterDevId,$st.VmClusterId,$st.VmQuery) -join '|'
    Invoke-WtCachedView $script:viewUi $key -Dirty { $script:state.Editing } -Refresh { Update-WtInfraContent }
}

function Initialize-WtInfraMode($Context, [string]$Mode) {
    Invoke-WtReadAction {
        if ($Mode -ne 'diagram' -or $script:state.DiagramTab -eq 'vm') { Initialize-WtInfraOs $Context }
        if ($Mode -ne 'os') { Initialize-WtInfraCables $Context }
        if ($Mode -eq 'diagram' -and $script:state.DiagramTab -eq 'floor') { Initialize-WtInfraFloor $Context }
    }
}

function Update-WtInfraContent {
    Initialize-WtInfraMode (Get-WtInfraContext) $script:state.Mode
    Update-WtInfraList
    Update-WtInfraDetail
}

function Invoke-WtInfraKey($Key, $Modifiers) {
    if ($Modifiers -eq [Windows.Input.ModifierKeys]::Control) {
        if ($Key -eq 'N') { Start-WtInfraCreate; return $true }
        if ($Key -eq 'S' -and $script:state.Editing) { [void](Invoke-WtInfraSaveDraft); return $true }
    }
    if ($Key -eq 'Escape' -and $script:state.Editing) {
        [void](Confirm-WtInfraDiscardIfDirty)
        Update-WtInfraDetail
        return $true
    }
    $false
}

function Save-WtInfraPending {
    # 모듈 전환 시 작성 중 Draft를 파일로 자동 커밋하지 않되, 입력 중인 칸의 값을 초안에 동기화해 보존한다.
    Sync-WtInfraActiveDraft
    $true
}

function Test-WtInfraExitPending { Test-WtInfraDirtyDraft }

function Confirm-WtInfraExit { Confirm-WtInfraDiscardIfDirty }

function Stop-WtInfra {
    Stop-WtInfraCableTimer
    if ($script:searchTimer) {
        $script:searchTimer.Stop()
        $script:searchTimer = $null
    }
}

# 설정 → 기능 → 업무의 인프라 묶음
function New-WtInfraSettingRows {
    $folder = New-WtFolderSetting (Get-WtInfraOutFolder) '인프라 내보내기 폴더' { param($picked) Set-WtSetting 'infra.outFolder' $picked }
    @{ Group = '인프라'; Label = '내보내기 폴더'; Control = $folder; Note = '운영현황 · 선번장 · 도면을 이 폴더에 새 파일로 저장합니다.' }
}

Register-WtPart -Parent 'workflows' -Id 'infra' -Title '인프라' -Icon 0xE770 -Order 30 `
    -NewList { New-WtInfraList } `
    -NewView { New-WtInfraView } `
    -Refresh { Update-WtInfraView } `
    -PageKey { param($Key, $Modifiers) Invoke-WtInfraKey $Key $Modifiers } `
    -SavePending { Save-WtInfraPending } `
    -ConfirmExit @{ Pending = { Test-WtInfraExitPending }; Confirm = { Confirm-WtInfraExit } } `
    -OnExit { Stop-WtInfra } `
    -SettingRows { New-WtInfraSettingRows } `
    -Help @(
        '전산실 하드웨어(HW), OS/VM, 설치 SW와 선번장, 전면/후면 도면, 랙 실장도, 60x60 상면도, VM 구성도를 JSON으로 통합 관리합니다.'
        '케이블 1건만 기록하면 양쪽 장비 전면/후면 도면과 포트 연결표에 양방향으로 자동 반영되며 포트 중복 연결을 막습니다.'
        'Office나 Python 없이 순수 .NET으로 운영현황/선번장/VM/상면도/랙/장비 도면을 통합 Excel(.xlsx) 파일로 내보냅니다.'
    ) `
    -Shortcuts @(
        @('Ctrl + N', '새 항목 추가'),
        @('Ctrl + S', '편집 내용 저장'),
        @('Esc', '편집 취소'),
        @('Enter', '선번장에서 고른 케이블 수정'),
        @('Delete', '선번장에서 고른 케이블 삭제')
    )

Export-ModuleMember -Function @()
