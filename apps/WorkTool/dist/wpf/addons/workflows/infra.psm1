# @wt-part {"id":"infra","title":"인프라","icon":59248,"order":30,"settings":true}
# WorkTool 새 버전(WPF) — workflows/infra 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\workflows\infra\Infra.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.Infra' -ScriptBlock {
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

function Confirm-WtInfraJump([string]$TargetLabel) {
    if (Test-WtInfraDirtyDraft) { return (Confirm-WtInfraDiscardIfDirty) }
    if (-not (Show-WtConfirm '화면 이동' "'$TargetLabel' 화면으로 이동할까요?" '이동' '취소')) { return $false }
    Confirm-WtInfraDiscardIfDirty
}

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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\Infra.psm1 끝 ----

# ---- addons\workflows\infra\InfraCableView.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraCableView' -ScriptBlock {
# 인프라 선번장(케이블 / 포트 연결) 목록 화면 및 추가/수정 모달.
# 색 · 글꼴 · 크기는 core/Theme.psm1과 core/Ui.psm1 리소스만 사용한다.

$ErrorActionPreference = 'Stop'

function Get-WtInfraDevicePortOptions($Context, [string]$DevId, [string]$ExcludeCableId = '') {
    if (-not $DevId -or -not $Context.HwById.ContainsKey($DevId)) { return @() }
    $ports = @(Get-WtInfraHwPorts $Context $DevId)
    $out = [Collections.Generic.List[object]]::new()
    foreach ($pn in $ports) {
        $key = Get-WtInfraPortKey $DevId $pn
        $sub = ''
        if ($Context.CablePortIndex.ContainsKey($key)) {
            $hit = $Context.CablePortIndex[$key]
            if (-not $ExcludeCableId -or [string]$hit.id -cne $ExcludeCableId) {
                $peerId = if ([string]$hit.aDevId -ceq $DevId) { [string]$hit.bDevId } else { [string]$hit.aDevId }
                $peerName = if ($Context.HwById.ContainsKey($peerId)) { [string]$Context.HwById[$peerId].name } else { $peerId }
                $sub = "연결됨 ($peerName)"
            }
        }
        $out.Add([pscustomobject]@{ Value = $pn; Label = $pn; Sub = $sub })
    }
    $out.ToArray()
}

function Show-WtInfraCableModal {
    param(
        [Parameter(Mandatory)]$Context,
        $Existing = $null,
        [string]$DefaultADevId = '',
        [string]$DefaultAPort = '',
        [scriptblock]$OnSaved = $null
    )
    Initialize-WtInfraCables $Context
    $const = Get-WtInfraConstants
    $isEdit = ($null -ne $Existing)
    $exclId = if ($isEdit) { [string]$Existing.id } else { '' }
    $initADev = if ($isEdit) { [string]$Existing.aDevId } else { $DefaultADevId }
    $initAPort = if ($isEdit) { [string]$Existing.aPort } else { $DefaultAPort }
    $initBDev = if ($isEdit) { [string]$Existing.bDevId } else { '' }
    $initBPort = if ($isEdit) { [string]$Existing.bPort } else { '' }
    $initUse = if ($isEdit -and [string]$Existing.use) { [string]$Existing.use } else { '서비스' }

    $devOpts = @(foreach ($h in ($Context.HwItems | Sort-Object name)) {
        $rkName = Get-WtInfraLookupName $Context 'racks' ([string]$h.rackId)
        $subParts = @($rkName, [string]$h.category) | Where-Object { $_ }
        [pscustomobject]@{ Value = [string]$h.id; Label = [string]$h.name; Sub = ($subParts -join ' / ') }
    })
    $mediaOpts = @($const.CableMedia | ForEach-Object { [pscustomobject]@{ Value = $_; Label = $_; Sub = '' } })

    $modal = New-WtEditModal $(if ($isEdit) { '케이블 수정' } else { '케이블 추가' }) 640 396
    $outer = [Windows.Controls.StackPanel]::new()
    $outer.Margin = [Windows.Thickness]::new(16)
    $errBanner = New-WtInfraBanner '' 'err'
    $errBanner.Root.Margin = [Windows.Thickness]::new(0, 0, 0, 12)
    [void]$outer.Children.Add($errBanner.Root)

    $portHint = '고르거나 직접 입력'
    $fAPort = New-WtInfraSearchCombo -Options (Get-WtInfraDevicePortOptions $Context $initADev $exclId) -SelectedValue $initAPort -Placeholder $portHint -AllowCustom
    $fADev = New-WtInfraSearchCombo -Options $devOpts -SelectedValue $initADev -OnChange ({
        param($newId)
        & $fAPort.SetOptions (Get-WtInfraDevicePortOptions $Context $newId $exclId)
    }.GetNewClosure())
    $fBPort = New-WtInfraSearchCombo -Options (Get-WtInfraDevicePortOptions $Context $initBDev $exclId) -SelectedValue $initBPort -Placeholder $portHint -AllowCustom
    $fBDev = New-WtInfraSearchCombo -Options $devOpts -SelectedValue $initBDev -OnChange ({
        param($newId)
        & $fBPort.SetOptions (Get-WtInfraDevicePortOptions $Context $newId $exclId)
    }.GetNewClosure())
    $fUse = New-WtInfraComboBox $const.CableUses $initUse
    $fMedia = New-WtInfraSearchCombo -Options $mediaOpts -SelectedValue $(if ($isEdit) { [string]$Existing.media } else { '' }) -Placeholder $portHint -AllowEmpty -AllowCustom
    $fLabel = New-WtInfraTextBox $(if ($isEdit) { [string]$Existing.label } else { '' }) -Mono
    $fNote = New-WtInfraTextBox $(if ($isEdit) { [string]$Existing.note } else { '' })

    $labelDock = [Windows.Controls.DockPanel]::new()
    $suggestBtn = New-WtButton '제안' -ToolTip '랙과 용도로 다음 라벨 번호 채우기'
    $suggestBtn.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    [Windows.Controls.DockPanel]::SetDock($suggestBtn, 'Right')
    [void]$labelDock.Children.Add($suggestBtn)
    [void]$labelDock.Children.Add($fLabel)
    $suggestBtn.Add_Click({
        $ad = & $fADev.GetValue
        $uVal = if ($fUse.SelectedItem) { [string]$fUse.SelectedItem } else { '서비스' }
        $fLabel.Text = Get-WtInfraSuggestedCableLabel $Context $ad $uVal
    }.GetNewClosure())

    [void]$outer.Children.Add((New-WtInfraKvGrid @(
        @{ Label = '장비 A'; Control = $fADev.Root }
        @{ Label = '포트 A'; Control = $fAPort.Root }
        @{ Label = '장비 B'; Control = $fBDev.Root }
        @{ Label = '포트 B'; Control = $fBPort.Root }
        @{ Label = '용도'; Control = $fUse }
        @{ Label = '케이블 매체'; Control = $fMedia.Root }
        @{ Label = '케이블 라벨'; Control = $labelDock }
        @{ Label = '비고'; Control = $fNote }
    ) 2))
    $modal.Body.Child = $outer

    Add-WtInfraModalButtons $modal '저장' ({
        $useVal = if ($fUse.SelectedItem) { [string]$fUse.SelectedItem } else { '서비스' }
        $vals = [ordered]@{
            aDevId = & $fADev.GetValue; aPort = (& $fAPort.GetValue).Trim(); bDevId = & $fBDev.GetValue; bPort = (& $fBPort.GetValue).Trim()
            use = $useVal; label = $fLabel.Text.Trim(); media = (& $fMedia.GetValue).Trim(); note = $fNote.Text.Trim()
        }
        try {
            $draft = if ($isEdit) {
                $cp = Copy-WtItem $Existing
                foreach ($k in $vals.Keys) { Set-WtField $cp $k $vals[$k] }
                $cp
            } else {
                New-WtInfraCableRecord -ADevId $vals.aDevId -APort $vals.aPort -BDevId $vals.bDevId -BPort $vals.bPort -Use $vals.use -Label $vals.label -Media $vals.media -Note $vals.note
            }
            [void](Save-WtInfraCableRecord -Context $Context -Draft $draft -Before $Existing)
            $modal.Window.Close()
            if ($OnSaved) { & $OnSaved }
        } catch {
            $errBanner.Text.Text = $_.Exception.Message
            $errBanner.Root.Visibility = 'Visible'
        }
    }.GetNewClosure())
    Set-WtInfraFirstFocus $modal.Window $(if (-not $initADev) { $fADev.Button } elseif (-not $initAPort) { $fAPort.Button } else { $fBDev.Button })
    [void]$modal.Window.ShowDialog()
}

# ---- 선번장 목록 (케이블 1가닥 = 1행)
$script:cableTimer = $null

function Stop-WtInfraCableTimer {
    if ($script:cableTimer) { $script:cableTimer.Stop(); $script:cableTimer = $null }
}

function New-WtInfraCableRow($Cable, $DevInfo) {
    $aId = [string]$Cable.aDevId; $bId = [string]$Cable.bDevId
    $a = $DevInfo[$aId]; $b = $DevInfo[$bId]
    $aName = if ($a) { $a.Name } else { $aId }
    $bName = if ($b) { $b.Name } else { $bId }
    $aRk = if ($a) { $a.RackName } else { '' }
    $bRk = if ($b) { $b.RackName } else { '' }
    $lbl = [string]$Cable.label; $note = [string]$Cable.note; $media = [string]$Cable.media
    $tipLines = @($(if ($lbl) { "라벨: $lbl" }), $(if ($media) { "매체: $media" }), $(if ($note) { "비고: $note" })) | Where-Object { $_ }
    [pscustomobject]@{
        Id = [string]$Cable.id; Cable = $Cable
        Use = [string]$Cable.use; UseKey = (Get-WtInfraUseStyle ([string]$Cable.use)).Key
        ADevId = $aId; ADevName = $aName; ADevTip = $(if ($aRk) { "$aName ($aRk)" } else { $aName }); APort = [string]$Cable.aPort
        BDevId = $bId; BDevName = $bName; BDevTip = $(if ($bRk) { "$bName ($bRk)" } else { $bName }); BPort = [string]$Cable.bPort
        Media = $media
        Tip = $(if ($tipLines) { $tipLines -join "`n" } else { $null })
        Hay = "$lbl $($Cable.use) $aName $($Cable.aPort) $bName $($Cable.bPort) $media $note $aRk $bRk"
    }
}

function Get-WtInfraCableColumns {
    $mono = 'FontFamily="{DynamicResource Font.Mono}" Style="{DynamicResource T.Body}"'
    $dye = 'Fill="{Binding (TextElement.Foreground), ElementName=Wire}"'
    $icon = { param($tag, $code, $tip, $margin) "<Button Tag=`"$tag`" Style=`"{DynamicResource Btn.Icon}`" Foreground=`"{DynamicResource B.Text.Tertiary}`" Margin=`"$margin`" ToolTip=`"$tip`" AutomationProperties.Name=`"$tip`"><TextBlock Text=`"&#x$code;`" Style=`"{DynamicResource T.Icon}`"/></Button>" }
    @(
        @{ Header = '용도'; Wide = '104'; Narrow = '92'; Cell = "<DockPanel {COL}><Ellipse Width=`"8`" Height=`"8`" Margin=`"0,0,8,0`" VerticalAlignment=`"Center`" $dye/><TextBlock Text=`"{Binding Use}`" Style=`"{DynamicResource T.Body}`" TextWrapping=`"NoWrap`" TextTrimming=`"CharacterEllipsis`" VerticalAlignment=`"Center`"/></DockPanel>" }
        @{ Header = '장비 A'; Wide = '*'; Narrow = '*'; Cell = '<Button {COL} Tag="jumpA" Content="{Binding ADevName}" Style="{DynamicResource Table.Link}" Margin="-4,0,8,0" ToolTip="{Binding ADevTip}"/>' }
        @{ Header = '포트 A'; Wide = '112'; Narrow = '92'; Align = 'Right'; Cell = "<TextBlock {COL} Text=`"{Binding APort}`" $mono HorizontalAlignment=`"Right`" TextWrapping=`"NoWrap`" TextTrimming=`"CharacterEllipsis`" VerticalAlignment=`"Center`"/>" }
        @{ Header = ''; Wide = '72'; Narrow = '40'; Cell = "<Grid {COL} Margin=`"8,0`" VerticalAlignment=`"Center`"><Rectangle Height=`"2`" Margin=`"3,0`" $dye/><Ellipse Width=`"6`" Height=`"6`" HorizontalAlignment=`"Left`" $dye/><Ellipse Width=`"6`" Height=`"6`" HorizontalAlignment=`"Right`" $dye/></Grid>" }
        @{ Header = '포트 B'; Wide = '112'; Narrow = '92'; Cell = "<TextBlock {COL} Text=`"{Binding BPort}`" $mono TextWrapping=`"NoWrap`" TextTrimming=`"CharacterEllipsis`" VerticalAlignment=`"Center`" Margin=`"0,0,8,0`"/>" }
        @{ Header = '장비 B'; Wide = '*'; Narrow = '*'; Cell = '<Button {COL} Tag="jumpB" Content="{Binding BDevName}" Style="{DynamicResource Table.Link}" Margin="-4,0,8,0" ToolTip="{Binding BDevTip}"/>' }
        @{ Header = '매체'; Wide = '136'; Narrow = '0'; Cell = '<TextBlock {COL} Text="{Binding Media}" Style="{DynamicResource T.Sub}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis" VerticalAlignment="Center" Margin="0,0,8,0"/>' }
        @{ Header = ''; Wide = '64'; Narrow = '64'; Cell = "<StackPanel {COL} Orientation=`"Horizontal`" HorizontalAlignment=`"Right`" VerticalAlignment=`"Center`">$(& $icon 'edit' 'E70F' '케이블 수정 (Enter)' '0')$(& $icon 'del' 'E74D' '케이블 삭제 (Delete)' '4,0,-4,0')</StackPanel>" }
    )
}
$script:cableTriggers = @(foreach ($u in @(@('svc', 'Svc'), @('mgmt', 'Mgmt'), @('bak', 'Bak'), @('san', 'San'), @('ic', 'Ic'), @('pwr', 'Pwr'))) {
    "<DataTrigger Binding=`"{Binding UseKey}`" Value=`"$($u[0])`"><Setter TargetName=`"Wire`" Property=`"TextElement.Foreground`" Value=`"{DynamicResource Diagram.Use.$($u[1])}`"/></DataTrigger>"
}) -join ''

function Build-WtInfraCableView {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$FilterDevId = '',
        [hashtable]$Callbacks = @{}
    )
    Initialize-WtInfraCables $Context
    $const = Get-WtInfraConstants

    $devInfo = @{}
    foreach ($h in $Context.HwItems) {
        $rid = [string]$h.rackId
        $lid = [string]$h.locationId
        if (-not $lid -and $rid) { $lid = [string](Get-WtField (Get-WtInfraLookupEntry $Context 'racks' $rid) 'locationId') }
        $devInfo[[string]$h.id] = @{ Name = [string]$h.name; RackId = $rid; LocId = $lid; Cat = [string]$h.category; RackName = (Get-WtInfraLookupName $Context 'racks' $rid) }
    }
    $allDevOpts = @(foreach ($h in ($Context.HwItems | Sort-Object name)) {
        [pscustomobject]@{ Value = [string]$h.id; Label = [string]$h.name; Sub = $devInfo[[string]$h.id].RackName }
    })

    $addBtn = New-WtButton '케이블 추가' -Kind Primary
    $page = New-WtInfraPage -Title '전체 케이블' -Crumbs @(@{ Text = '선번장' }) -Actions @($addBtn) -Fill -UnderTabs

    $search = New-WtSearchBox '장비, 포트, 라벨 검색'
    $locPick = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'locations') -Placeholder '전체 위치' -AllowEmpty
    $rackPick = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'racks') -Placeholder '전체 랙' -AllowEmpty
    $devPick = New-WtInfraSearchCombo -Options $allDevOpts -SelectedValue $FilterDevId -Placeholder '전체 장비' -AllowEmpty
    $useCb = New-WtInfraComboBox (@('전체 용도') + @($const.CableUses)) '전체 용도'
    $catCb = New-WtInfraComboBox (@('전체 분류') + @($const.HwCategories)) '전체 분류'
    $resetBtn = New-WtButton '초기화' -Kind Link
    $resetBtn.Margin = [Windows.Thickness]::new(4, 0, -12, 0)
    [void]$page.Panel.Children.Add((New-WtInfraFilterBar @($search.Root, $locPick.Root, $rackPick.Root, $devPick.Root, $useCb, $catCb) @(1.7, 1.1, 1, 1.3, 1, 1.1) $resetBtn 820))

    $table = New-WtInfraListTable -Key 'cables' -Columns (Get-WtInfraCableColumns) -Triggers $script:cableTriggers `
        -RowAttr 'x:Name="Wire" ToolTip="{Binding Tip}" TextElement.Foreground="{DynamicResource Diagram.Use.Con}"'
    $listBox = $table.List
    [void]$page.Panel.Children.Add($table.Head)
    $emptyBtn = New-WtButton '케이블 추가'
    $emptyState = New-WtEmptyState '등록된 케이블이 없습니다.' @($emptyBtn)
    $emptyState.Root.Visibility = 'Collapsed'
    $bodyGrid = [Windows.Controls.Grid]::new()
    [void]$bodyGrid.Children.Add($listBox)
    [void]$bodyGrid.Children.Add($emptyState.Root)
    [void]$page.Panel.Children.Add($bodyGrid)

    $vs = @{
        Ctx = $Context; Cb = $Callbacks; DevInfo = $devInfo; AllDevOpts = $allDevOpts; RowById = @{}; Busy = $false
        Search = $search.Box; Loc = $locPick; Rack = $rackPick; Dev = $devPick; Use = $useCb; Cat = $catCb
        List = $listBox; Page = $page; Empty = $emptyState; EmptyBtn = $emptyBtn
    }
    $vs.Refresh = {
        param($vs)
        if ($vs.Busy) { return }
        $q = $vs.Search.Text.Trim()
        $uF = [string]$vs.Use.SelectedItem; if ($uF -ceq '전체 용도') { $uF = '' }
        $cF = [string]$vs.Cat.SelectedItem; if ($cF -ceq '전체 분류') { $cF = '' }
        $lF = & $vs.Loc.GetValue; $rF = & $vs.Rack.GetValue; $dF = & $vs.Dev.GetValue
        $sideOn = [bool]($lF -or $rF -or $dF -or $cF)
        $src = if (-not $dF) { $vs.Ctx.CablesItems } elseif ($vs.Ctx.CablesByDevId.ContainsKey($dF)) { $vs.Ctx.CablesByDevId[$dF] } else { @() }
        $rows = [Collections.Generic.List[object]]::new()
        foreach ($cb in $src) {
            $row = $vs.RowById[[string]$cb.id]
            if (-not $row) { continue }
            if ($uF -and $row.Use -cne $uF) { continue }
            if ($sideOn) {
                $hit = $false
                foreach ($side in $row.ADevId, $row.BDevId) {
                    $d = $vs.DevInfo[$side]
                    if ($d -and (-not $dF -or $side -ceq $dF) -and (-not $rF -or $d.RackId -ceq $rF) -and (-not $lF -or $d.LocId -ceq $lF) -and (-not $cF -or $d.Cat -ceq $cF)) { $hit = $true; break }
                }
                if (-not $hit) { continue }
            }
            if ($q -and $row.Hay.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
            $rows.Add($row)
        }
        $vs.List.ItemsSource = $rows.ToArray()
        $total = $vs.Ctx.CablesItems.Count
        $vs.Page.Title.Text = if ($dF -and $vs.DevInfo[$dF]) { $vs.DevInfo[$dF].Name } else { '전체 케이블' }
        $vs.Page.Sub.Text = if ($rows.Count -eq $total) { "$($total)건" } else { "$($total)건 중 $($rows.Count)건" }
        $vs.Empty.Root.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
        $vs.Empty.Text.Text = if ($total) { '조건에 맞는 케이블이 없습니다.' } else { '등록된 케이블이 없습니다.' }
        $vs.EmptyBtn.Content = if ($total) { '필터 초기화' } else { '케이블 추가' }
    }
    $vs.Rebuild = {
        param($vs)
        $map = @{}
        foreach ($cb in $vs.Ctx.CablesItems) { $map[[string]$cb.id] = New-WtInfraCableRow $cb $vs.DevInfo }
        $vs.RowById = $map
        & $vs.Refresh $vs
    }
    $vs.SyncDevOptions = {
        param($vs)
        $lF = & $vs.Loc.GetValue; $rF = & $vs.Rack.GetValue
        $opts = @(foreach ($o in $vs.AllDevOpts) {
            $d = $vs.DevInfo[$o.Value]
            if ((-not $rF -or $d.RackId -ceq $rF) -and (-not $lF -or $d.LocId -ceq $lF)) { $o }
        })
        & $vs.Dev.SetOptions $opts
        $cur = & $vs.Dev.GetValue
        if ($cur -and -not @($opts | Where-Object { $_.Value -ceq $cur }).Count) {
            & $vs.Dev.SetValue ''
            if ($vs.Cb.OnFilterDev) { & $vs.Cb.OnFilterDev '' }
        }
    }
    $vs.OnLoc = {
        param($vs, $v)
        $rOpts = if ($v) { Get-WtInfraLookupOptions $vs.Ctx 'racks' 'locationId' $v } else { Get-WtInfraLookupOptions $vs.Ctx 'racks' }
        & $vs.Rack.SetOptions $rOpts
        $cur = & $vs.Rack.GetValue
        if ($cur -and -not @($rOpts | Where-Object { $_.Value -ceq $cur }).Count) { & $vs.Rack.SetValue '' }
        & $vs.SyncDevOptions $vs
        & $vs.Refresh $vs
    }
    $vs.OnRack = { param($vs, $v) & $vs.SyncDevOptions $vs; & $vs.Refresh $vs }
    $vs.OnDev = { param($vs, $v) if ($vs.Cb.OnFilterDev) { & $vs.Cb.OnFilterDev $v }; & $vs.Refresh $vs }
    $vs.AfterSave = { param($vs) & $vs.Rebuild $vs; if ($vs.Cb.OnChanged) { & $vs.Cb.OnChanged } }
    $vs.OnSaved = { & $vs.AfterSave $vs }.GetNewClosure()
    $vs.Add = { param($vs) Show-WtInfraCableModal -Context $vs.Ctx -DefaultADevId (& $vs.Dev.GetValue) -OnSaved $vs.OnSaved }
    $vs.Edit = { param($vs, $row) Show-WtInfraCableModal -Context $vs.Ctx -Existing $row.Cable -OnSaved $vs.OnSaved }
    $vs.Delete = {
        param($vs, $row)
        $what = if ([string]$row.Cable.label) { [string]$row.Cable.label } else { "$($row.ADevName) - $($row.BDevName)" }
        if (-not (Show-WtConfirm '케이블 삭제' "'$what' 연결을 삭제할까요?" '삭제' '취소')) { return }
        try {
            Remove-WtInfraCableRecord -Context $vs.Ctx -Id $row.Id
            & $vs.AfterSave $vs
        } catch { Show-WtMessage $_.Exception.Message '선번장' 'Warning' }
    }
    $vs.Reset = {
        param($vs)
        $vs.Busy = $true
        try {
            $vs.Search.Text = ''; $vs.Use.SelectedIndex = 0; $vs.Cat.SelectedIndex = 0
            & $vs.Loc.SetValue ''; & $vs.Rack.SetValue ''; & $vs.Dev.SetValue ''
            & $vs.Rack.SetOptions (Get-WtInfraLookupOptions $vs.Ctx 'racks')
            & $vs.Dev.SetOptions $vs.AllDevOpts
        } finally { $vs.Busy = $false }
        if ($vs.Cb.OnFilterDev) { & $vs.Cb.OnFilterDev '' }
        & $vs.Refresh $vs
    }
    $locPick.State.OnChange = { param($v) & $vs.OnLoc $vs $v }.GetNewClosure()
    $rackPick.State.OnChange = { param($v) & $vs.OnRack $vs $v }.GetNewClosure()
    $devPick.State.OnChange = { param($v) & $vs.OnDev $vs $v }.GetNewClosure()
    foreach ($cbx in $useCb, $catCb) {
        $cbx.Tag = $vs
        $cbx.Add_SelectionChanged({ param($s, $e) & $s.Tag.Refresh $s.Tag })
    }
    foreach ($b in $addBtn, $resetBtn, $emptyBtn) { $b.Tag = $vs }
    $addBtn.Add_Click({ param($s, $e) & $s.Tag.Add $s.Tag })
    $resetBtn.Add_Click({ param($s, $e) & $s.Tag.Reset $s.Tag })
    $emptyBtn.Add_Click({ param($s, $e) if ($s.Tag.Ctx.CablesItems.Count) { & $s.Tag.Reset $s.Tag } else { & $s.Tag.Add $s.Tag } })

    Stop-WtInfraCableTimer
    $script:cableTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:cableTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:cableTimer.Tag = $vs
    $script:cableTimer.Add_Tick({ param($s, $e) $s.Stop(); & $s.Tag.Refresh $s.Tag })
    $search.Box.Add_TextChanged({ if ($script:cableTimer) { $script:cableTimer.Stop(); $script:cableTimer.Start() } })

    $listBox.Tag = $vs
    $listBox.Add_KeyDown({
        param($s, $e)
        if ($null -eq $s.SelectedItem -or $e.OriginalSource -is [Windows.Controls.Button]) { return }
        if ($e.Key -eq 'Enter') { $e.Handled = $true; & $s.Tag.Edit $s.Tag $s.SelectedItem }
        elseif ($e.Key -eq 'Delete') { $e.Handled = $true; & $s.Tag.Delete $s.Tag $s.SelectedItem }
    })
    $listBox.Add_MouseDoubleClick({
        param($s, $e)
        $src = $e.OriginalSource -as [Windows.DependencyObject]
        while ($src -and $src -isnot [Windows.Controls.ListBoxItem]) {
            if ($src -is [Windows.Controls.Primitives.ButtonBase]) { return }
            $src = if ($src -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($src) } else { [Windows.LogicalTreeHelper]::GetParent($src) }
        }
        if ($src) { & $s.Tag.Edit $s.Tag $src.DataContext }
    })
    $listBox.AddHandler(
        [Windows.Controls.Primitives.ButtonBase]::ClickEvent,
        [Windows.RoutedEventHandler]({
            param($s, $e)
            $btn = $e.OriginalSource -as [Windows.Controls.Button]
            if (-not $btn -or -not $btn.Tag) { return }
            $row = $btn.DataContext
            if (-not $row) { return }
            $vs = $s.Tag
            $e.Handled = $true
            switch ([string]$btn.Tag) {
                'jumpA' { if ($vs.Cb.OnJumpFace -and $row.ADevId) { & $vs.Cb.OnJumpFace $row.ADevId $row.APort } }
                'jumpB' { if ($vs.Cb.OnJumpFace -and $row.BDevId) { & $vs.Cb.OnJumpFace $row.BDevId $row.BPort } }
                'edit' { & $vs.Edit $vs $row }
                'del' { & $vs.Delete $vs $row }
            }
        })
    )

    & $vs.Rebuild $vs
    @{ Root = $page.Root; State = $vs }
}

Export-ModuleMember -Function Get-WtInfraDevicePortOptions, Show-WtInfraCableModal, Build-WtInfraCableView, Stop-WtInfraCableTimer
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraCableView.psm1 끝 ----

# ---- addons\workflows\infra\InfraCatalog.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraCatalog' -ScriptBlock {
# 인프라 참조 카탈로그(모델 · 파트 · OS · SW). 공개 벤더 스펙 기본값 + 오프라인 가져오기(catalog-ref) + 로컬 추가(catalog-local) 병합.
# 외부 통신을 하지 않는다. 사용자가 내려받은 JSON을 Read-WtJsonFile로 검사한 뒤 infra/catalog-ref에만 저장한다.
# 기본 카탈로그 원본: docs/catalog/*.json (제조사 공식 사양 및 수명주기 기준).

$ErrorActionPreference = 'Stop'
$script:starterCache = $null
$script:starterJson = @'
{"models":[{"id":"m-dell-r540-12lff","category":"서버","vendor":"Dell","modelName":"PowerEdge R540","variant":"12x3.5 LFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":95,"slotPreset":[{"name":"Slot 1 (LOM Mezzanine x8)","minCpu":1},{"name":"Slot 2 (Riser Right FH/LP)","minCpu":1},{"name":"Slot 3 (Riser Left LP)","minCpu":2},{"name":"Slot 4 (System Board LP)","minCpu":2},{"name":"Slot 5 (System Board LP)","minCpu":1},{"name":"Slot 6 (System Board LP)","minCpu":1}],"bayPreset":{"count":12,"form":"3.5 LFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r640-10sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R640","variant":"10x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[{"name":"Slot 1 (R1A LP/HL x16)","minCpu":1},{"name":"Slot 2 (R1A LP/HL x16)","minCpu":1},{"name":"Slot 3 (R2A LP/HL x16)","minCpu":2},{"name":"rNDC (내장 네트워크)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r740-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R740","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (R1B FH/FL x8)","minCpu":1},{"name":"Slot 2 (R1B FH/FL x8)","minCpu":1},{"name":"Slot 3 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 4 (R2A FH/FL x16)","minCpu":2},{"name":"Slot 5 (R2A FH/FL x8)","minCpu":2},{"name":"Slot 6 (R2A LP/HL x8)","minCpu":2},{"name":"Slot 7 (R3A FH/FL x8)","minCpu":2},{"name":"Slot 8 (R3A FH/FL x16)","minCpu":2},{"name":"rNDC (내장 네트워크)","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 3.0 x2","VGA","Serial"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R750","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[{"name":"Slot 1 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 2 (R1B FH/HL x8)","minCpu":1},{"name":"Slot 3 (R2A LP/HL x16)","minCpu":1},{"name":"Slot 4 (R3B FH/HL x8)","minCpu":2},{"name":"Slot 5 (R3B FH/HL x8)","minCpu":2},{"name":"Slot 6 (R2A LP/HL x16)","minCpu":2},{"name":"Slot 7 (R4B FH/HL x8)","minCpu":2},{"name":"Slot 8 (R4B FH/HL x8)","minCpu":2},{"name":"OCP 3.0 SFF x8","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750xa-8sff","category":"GPU 서버","vendor":"Dell","modelName":"PowerEdge R750xa","variant":"8x2.5 SFF (4xDW GPU)","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":180,"slotPreset":[{"name":"Slot 3 (Rear R2A LP/HL x16)","minCpu":2},{"name":"Slot 4 (Rear R3B FH/HL x8)","minCpu":2},{"name":"Slot 5 (Rear R3B FH/HL x8)","minCpu":2},{"name":"Slot 6 (Rear R2A LP/HL x16)","minCpu":2},{"name":"Slot 31 (Front GPU Left FH/FL x16)","minCpu":2},{"name":"Slot 32 (Front GPU Left FH/FL x16)","minCpu":2},{"name":"Slot 33 (Front GPU Right FH/FL x16)","minCpu":2},{"name":"Slot 34 (Front GPU Right FH/FL x16)","minCpu":2},{"name":"OCP 3.0 x8","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r750xs-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R750xs","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (Board LP x16)","minCpu":1},{"name":"Slot 2 (Board LP Gen3 x4)","minCpu":1},{"name":"Slot 3 (Riser LP)","minCpu":2},{"name":"Slot 4 (Riser LP)","minCpu":2},{"name":"Slot 5 (Board LP x16)","minCpu":2},{"name":"Slot 6 (Board LP x16)","minCpu":2},{"name":"OCP 3.0 x16","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iDRAC9 (1G RJ45)","LOM 1G x2","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r660xs-10sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R660xs","variant":"10x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":90,"slotPreset":[{"name":"Slot 1 (R1a LP/HL x16)","minCpu":1},{"name":"Slot 2 (R2a LP/HL x8)","minCpu":2},{"name":"Slot 3 (R2a LP/HL x8)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-r760xs-16sff","category":"서버","vendor":"Dell","modelName":"PowerEdge R760xs","variant":"16x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[{"name":"Slot 1 (Board Gen4 LP x16)","minCpu":1},{"name":"Slot 2 (Board Gen4 LP x8)","minCpu":1},{"name":"Slot 3 (R1C Gen5 LP x16)","minCpu":2},{"name":"Slot 4 (R1C Gen5 LP x16)","minCpu":2},{"name":"Slot 5 (Board Gen4 LP x16)","minCpu":2},{"name":"Slot 6 (Board Gen4 LP x16)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iDRAC9 (1G RJ45)","USB 2.0","USB 3.0","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-xe9780-16e3s","category":"GPU 서버","vendor":"Dell","modelName":"PowerEdge XE9780","variant":"10U Air (16xE3.S NVMe / 8xHGX B200)","sizeU":10,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":12,"psuRedundancy":"6+6","chassisBaseW":800,"slotPreset":[{"name":"Slot 1 (OCP 3.0 SFF Gen5 x8)","minCpu":2},{"name":"Slot 2 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 3 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 4 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 5 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 6 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 7 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 8 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 9 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 10 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 11 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 12 (Gen5 x16 FH/HL)","minCpu":2},{"name":"Slot 13 (Gen5 x16 FH/HL)","minCpu":2}],"bayPreset":{"count":16,"form":"E3.S","iface":"NVMe"},"fixedPorts":["iDRAC10 Front RJ45 x2","iDRAC Direct USB-C","USB-A 2.0","Mini DisplayPort"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl360g9-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL360 Gen9","variant":"8x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":75,"slotPreset":[{"name":"Slot 1 (Primary FH 3/4 x16)","minCpu":1},{"name":"Slot 2 (Primary LP x8)","minCpu":1},{"name":"Slot 3 (Secondary LP x16)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iLO4 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl360g10-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL360 Gen10","variant":"8x2.5 SFF","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[{"name":"Slot 1 (Primary FH 3/4 x16)","minCpu":1},{"name":"Slot 2 (Primary LP x8)","minCpu":1},{"name":"Slot 3 (Secondary LP x16)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO5 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g10-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen10","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":90,"slotPreset":[{"name":"Slot 1 (Primary FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary FH/FL x8)","minCpu":2},{"name":"Slot 8 (Tertiary FH/FL x8)","minCpu":2},{"name":"FlexibleLOM","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iLO5 (1G RJ45)","LOM 1G x4","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g10p-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen10 Plus","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":100,"slotPreset":[{"name":"Slot 1 (Primary Gen4 FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary Gen4 FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary Gen4 FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary Gen4 FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary Gen4 FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary Gen4 FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary Gen4 FH/FL x16)","minCpu":2},{"name":"OCP 3.0","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO5 (1G RJ45)","USB 3.0 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-dl380g11-8sff","category":"서버","vendor":"HPE","modelName":"ProLiant DL380 Gen11","variant":"8x2.5 SFF","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":105,"slotPreset":[{"name":"Slot 1 (Primary Gen5 FH/FL x8)","minCpu":1},{"name":"Slot 2 (Primary Gen5 FH/FL x16)","minCpu":1},{"name":"Slot 3 (Primary Gen5 FH/HL x8)","minCpu":1},{"name":"Slot 4 (Secondary Gen5 FH/FL x8)","minCpu":2},{"name":"Slot 5 (Secondary Gen5 FH/FL x16)","minCpu":2},{"name":"Slot 6 (Secondary Gen5 FH/HL x8)","minCpu":2},{"name":"Slot 7 (Tertiary Gen5 FH/FL x16)","minCpu":2},{"name":"Slot 8 (Tertiary Gen4 FH/FL x16)","minCpu":2},{"name":"OCP 3.0 Slot 14 (OCP1)","minCpu":1},{"name":"OCP 3.0 Slot 15 (OCP2)","minCpu":2}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["iLO6 (1G RJ45)","USB 3.2 Gen1 x2","VGA"],"refEoS":"","refEoSL":""},{"id":"m-hpe-rx2660-8sff","category":"서버","vendor":"HPE","modelName":"Integrity rx2660","variant":"8x2.5 SFF (Itanium)","sizeU":2,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":140,"slotPreset":[{"name":"Slot 1 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 2 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 3 (PCI-X 133/266)","minCpu":1}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["iLO2 MP LAN (10/100)","Core LAN 1G x2","RS-232 x2","USB 2.0 x2","VGA"],"refEoS":"2012-06-30","refEoSL":""},{"id":"m-hpe-rx6600-16sff","category":"서버","vendor":"HPE","modelName":"Integrity rx6600","variant":"7U 16x2.5 SFF (Itanium)","sizeU":7,"maxCpu":4,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":350,"slotPreset":[{"name":"Slot 1 (Core I/O PCI-X 66)","minCpu":1},{"name":"Slot 2 (Core I/O PCI-X 66)","minCpu":1},{"name":"Slot 3 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 4 (PCIe x8 / PCI-X 266)","minCpu":1},{"name":"Slot 5 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 6 (PCIe x8 / PCI-X 133)","minCpu":1},{"name":"Slot 7 (PCI-X 133/66)","minCpu":1},{"name":"Slot 8 (PCI-X 133/66)","minCpu":1},{"name":"Slot 9 (PCI-X 66 Short)","minCpu":1},{"name":"Slot 10 (PCI-X 66 Short)","minCpu":1}],"bayPreset":{"count":16,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["iLO2 MP LAN (10/100)","Core I/O LAN 1G x2","RS-232 x2","USB 2.0 x2"],"refEoS":"2012-06-30","refEoSL":""},{"id":"m-lenovo-sr630v3-10sff","category":"서버","vendor":"Lenovo","modelName":"ThinkSystem SR630 V3","variant":"10x2.5 SFF AnyBay","sizeU":1,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":85,"slotPreset":[{"name":"Slot 1 (Riser 1 LP x16)","minCpu":1},{"name":"Slot 2 (Riser 1 LP/FHHL x16)","minCpu":1},{"name":"Slot 3 (Riser 2 LP/FHHL x16)","minCpu":2},{"name":"Slot 6 (Rear OCP 3.0 SFF x16)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA/NVMe"},"fixedPorts":["XCC2 (1G RJ45)","USB 3.2 Gen1 x3","VGA"],"refEoS":"","refEoSL":""},{"id":"m-smci-as4125gs-tnrt2","category":"GPU 서버","vendor":"Supermicro","modelName":"A+ Server AS-4125GS-TNRT2","variant":"4U 24x2.5 SFF (10xDW GPU)","sizeU":4,"maxCpu":2,"defaultMount":"앞뒤 전체","layoutTemplate":"srv4u","psuCount":4,"psuRedundancy":"2+2","chassisBaseW":320,"slotPreset":[{"name":"AIOM / OCP 3.0 x16","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #1","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #2","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #3","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #4","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #5","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #6","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #7","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #8","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #9","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #10","minCpu":2},{"name":"PCIe 5.0 x16 FHFL #11","minCpu":2}],"bayPreset":{"count":24,"form":"2.5 SFF","iface":"NVMe/SATA/SAS"},"fixedPorts":["IPMI (1G RJ45)","10GBASE-T RJ45 x2","USB x2","VGA","COM"],"refEoS":"","refEoSL":""},{"id":"m-fujitsu-rx1330m6-10sff","category":"서버","vendor":"Fujitsu","modelName":"PRIMERGY RX1330 M6","variant":"10x2.5 SFF","sizeU":1,"maxCpu":1,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":55,"slotPreset":[{"name":"Slot 1 (PCIe 5.0 x8 LP)","minCpu":1},{"name":"Slot 2 (PCIe 4.0 x4 LP)","minCpu":1},{"name":"Slot 3 (PCIe 5.0 x8 LP)","minCpu":1}],"bayPreset":{"count":10,"form":"2.5 SFF","iface":"SAS/SATA"},"fixedPorts":["iRMC S6 (1G RJ45)","LOM 1G x2","USB 3.2 Gen1 x4","VGA"],"refEoS":"","refEoSL":""},{"id":"m-fujitsu-rx1330m6-4lff","category":"서버","vendor":"Fujitsu","modelName":"PRIMERGY RX1330 M6","variant":"4x3.5 LFF","sizeU":1,"maxCpu":1,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":55,"slotPreset":[{"name":"Slot 1 (PCIe 5.0 x8 LP)","minCpu":1},{"name":"Slot 2 (PCIe 4.0 x4 LP)","minCpu":1},{"name":"Slot 3 (PCIe 5.0 x8 LP)","minCpu":1}],"bayPreset":{"count":4,"form":"3.5 LFF","iface":"SAS/SATA"},"fixedPorts":["iRMC S6 (1G RJ45)","LOM 1G x2","USB 3.2 Gen1 x4","Front USB-C","VGA"],"refEoS":"","refEoSL":""},{"id":"m-dell-powerscale-f600","category":"스토리지","vendor":"Dell","modelName":"PowerScale F600","variant":"1U Node (8x2.5 NVMe)","sizeU":1,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"srv1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":467,"slotPreset":[{"name":"Client Frontend NIC (25G/100G x2)","minCpu":0},{"name":"Cluster Backend NIC (IB / 40-100GbE x2)","minCpu":0}],"bayPreset":{"count":8,"form":"2.5 SFF","iface":"NVMe"},"fixedPorts":["iDRAC (1G RJ45)","1GbE RJ45 x4","Serial Console"],"refEoS":"2025-08-01","refEoSL":""},{"id":"m-dell-powerstore-1000t","category":"스토리지","vendor":"Dell","modelName":"PowerStore 1000T","variant":"2U Base (21 Data NVMe + 2 NVRAM)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":650,"slotPreset":[{"name":"Node A I/O Module 0","minCpu":0},{"name":"Node A I/O Module 1","minCpu":0},{"name":"Node B I/O Module 0","minCpu":0},{"name":"Node B I/O Module 1","minCpu":0}],"bayPreset":{"count":21,"form":"2.5 SFF","iface":"NVMe"},"fixedPorts":["Node A/B 10G/25GbE x4","Node A/B Mgmt 1G","Node A/B Service 1G","Node A/B mini-SAS HD x2"],"refEoS":"2024-02-02","refEoSL":"2029-02-02"},{"id":"m-dell-unity-350f","category":"스토리지","vendor":"Dell","modelName":"Unity 350F","variant":"2U All Flash DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":480,"slotPreset":[{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS SSD"},"fixedPorts":["SP A/B 10GBASE-T x2","SP A/B CNA x2","SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G"],"refEoS":"2020-07-31","refEoSL":"2026-07-31"},{"id":"m-dell-unity-xt380","category":"스토리지","vendor":"Dell","modelName":"Unity XT 380","variant":"2U Hybrid DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":500,"slotPreset":[{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["SP A/B CNA x2","SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G"],"refEoS":"2028-01-28","refEoSL":""},{"id":"m-dell-unity-xt480","category":"스토리지","vendor":"Dell","modelName":"Unity XT 480","variant":"2U Hybrid DPE (25x2.5 SFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":540,"slotPreset":[{"name":"SP A Mezzanine 4P","minCpu":0},{"name":"SP A I/O Module 0","minCpu":0},{"name":"SP A I/O Module 1","minCpu":0},{"name":"SP B Mezzanine 4P","minCpu":0},{"name":"SP B I/O Module 0","minCpu":0},{"name":"SP B I/O Module 1","minCpu":0}],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["SP A/B 12G SAS x2","SP A/B Mgmt/Service 1G","USB 3.0"],"refEoS":"2028-01-28","refEoSL":""},{"id":"m-dell-unity-dae-25sff","category":"디스크 선반 (DAE)","vendor":"Dell","modelName":"Unity 2U 25-Drive DAE","variant":"25x2.5 SFF","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"dae2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":180,"slotPreset":[],"bayPreset":{"count":25,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["LCC A 12G mini-SAS HD x2","LCC B 12G mini-SAS HD x2"],"refEoS":"","refEoSL":""},{"id":"m-dell-unity-dae-15lff","category":"디스크 선반 (DAE)","vendor":"Dell","modelName":"Unity 3U 15-Drive DAE","variant":"15x3.5 LFF","sizeU":3,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"dae2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":140,"slotPreset":[],"bayPreset":{"count":15,"form":"3.5 LFF","iface":"SAS"},"fixedPorts":["LCC A 12G mini-SAS HD x2","LCC B 12G mini-SAS HD x2"],"refEoS":"","refEoSL":""},{"id":"m-ibm-fs5010-24sff","category":"스토리지","vendor":"IBM","modelName":"FlashSystem 5010 (2072-2H4)","variant":"2U 24x2.5 SFF","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"unity2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":250,"slotPreset":[{"name":"Canister 1 HIC","minCpu":0},{"name":"Canister 2 HIC","minCpu":0}],"bayPreset":{"count":24,"form":"2.5 SFF","iface":"SAS"},"fixedPorts":["Canister 1/2 1GbE RJ45 x2","Canister 1/2 12G SAS x1","USB"],"refEoS":"2021-04-10","refEoSL":"2026-12-31"},{"id":"m-quantum-dxi4800","category":"스토리지","vendor":"Quantum","modelName":"DXi4800","variant":"2U Base Node (12x3.5 LFF)","sizeU":2,"maxCpu":0,"defaultMount":"앞뒤 전체","layoutTemplate":"srv2u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":300,"slotPreset":[{"name":"Network Slot 1","minCpu":0},{"name":"Network Slot 2","minCpu":0},{"name":"Network Slot 3","minCpu":0},{"name":"Network Slot 4","minCpu":0}],"bayPreset":{"count":12,"form":"3.5 LFF","iface":"NL-SAS"},"fixedPorts":["10GbE x2","1GbE x1","Service 1GbE","iDRAC","Serial","VGA","USB 2.0 x2"],"refEoS":"","refEoSL":""},{"id":"m-dell-s5232f-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S5232F-ON","variant":"32x100G QSFP28 + 2x10G SFP+","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":360,"slotPreset":[],"bayPreset":null,"fixedPorts":["100GbE QSFP28 x32","10GbE SFP+ x2","Rear OOB Mgmt 1G","Rear RS-232 Console","Micro-USB Console"],"refEoS":"2026-06-08","refEoSL":"2031-06-07"},{"id":"m-dell-s5224f-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S5224F-ON","variant":"24x25G SFP28 + 4x100G QSFP28","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":200,"slotPreset":[],"bayPreset":null,"fixedPorts":["25GbE SFP28 x24","100GbE QSFP28 x4","Rear OOB Mgmt 1G","Rear RS-232 Console","Micro-USB Console"],"refEoS":"2026-06-08","refEoSL":"2031-06-07"},{"id":"m-dell-s4148t-on","category":"네트워크 스위치","vendor":"Dell","modelName":"PowerSwitch S4148T-ON","variant":"48x10GBASE-T + 2x40G + 4x100G","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":320,"slotPreset":[],"bayPreset":null,"fixedPorts":["10GBASE-T RJ45 x48","40GbE QSFP+ x2","100GbE QSFP28 x4","Rear OOB Mgmt 1G","Console"],"refEoS":"","refEoSL":""},{"id":"m-dell-s3148","category":"네트워크 스위치","vendor":"Dell","modelName":"Networking S3148","variant":"48x1G RJ45 + 2x1G Combo + 2x10G SFP+","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":75,"slotPreset":[],"bayPreset":null,"fixedPorts":["1G RJ45 x48","1G SFP Combo x2","10GbE SFP+ x2","OOB Mgmt 1G","RS-232 Console","Rear Stack 21G x2"],"refEoS":"2023-12-29","refEoSL":"2028-12-28"},{"id":"m-nvidia-sb7800","category":"네트워크 스위치","vendor":"NVIDIA / Mellanox","modelName":"Switch-IB 2 SB7800","variant":"36x100G EDR InfiniBand QSFP28","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":136,"slotPreset":[],"bayPreset":null,"fixedPorts":["EDR IB 100G QSFP28 x36","Rear Mgmt 1G RJ45","Rear RS-232 Console","USB 2.0"],"refEoS":"2023-04-30","refEoSL":""},{"id":"m-cisco-mds9132t","category":"SAN 스위치","vendor":"Cisco","modelName":"MDS 9132T (DS-C9132T-K9)","variant":"16P Fixed + 16P Slot (Max 32P 32G FC)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[],"bayPreset":null,"fixedPorts":["32G FC SFP+ x16 (Base 8)","16P FC Expansion Slot x1","OOB Mgmt 1G x2","RS-232 Console","USB"],"refEoS":"","refEoSL":""},{"id":"m-ibm-san24b-6","category":"SAN 스위치","vendor":"IBM","modelName":"SAN24B-6 (Brocade G610 OEM)","variant":"24P 32G FC (Single Fixed PSU)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":1,"psuRedundancy":"단독","chassisBaseW":63,"slotPreset":[],"bayPreset":null,"fixedPorts":["32G FC SFP+ x24 (Base 8)","Mgmt 1G RJ45","RS-232 Console","USB"],"refEoS":"2022-05-24","refEoSL":""},{"id":"m-brocade-ds6510b","category":"SAN 스위치","vendor":"Dell / Brocade","modelName":"Connectrix DS-6510B (Brocade 6510)","variant":"48P 16G FC (Base 24)","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"san1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":110,"slotPreset":[],"bayPreset":null,"fixedPorts":["16G FC SFP+ x48 (Base 24)","Mgmt 10/100 RJ45","RS-232 Console","USB"],"refEoS":"2020-04-17","refEoSL":"2025-06-17"},{"id":"m-generic-sw-1u","category":"네트워크 스위치","vendor":"범용","modelName":"범용 1U 스위치 (타팀 관리)","variant":"1U","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"sw1u","psuCount":2,"psuRedundancy":"1+1","chassisBaseW":80,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-pdu-0u","category":"PDU","vendor":"범용","modelName":"범용 0U 수직 PDU","variant":"0U 수직","sizeU":0,"maxCpu":0,"defaultMount":"0U 좌","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-pdu-1u","category":"PDU","vendor":"범용","modelName":"범용 1U 수평 PDU","variant":"1U 수평","sizeU":1,"maxCpu":0,"defaultMount":"후면","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""},{"id":"m-generic-patch-1u","category":"패치패널","vendor":"범용","modelName":"범용 1U 패치패널","variant":"24P / 48P","sizeU":1,"maxCpu":0,"defaultMount":"전면","layoutTemplate":"generic","psuCount":0,"psuRedundancy":"단독","chassisBaseW":0,"slotPreset":[],"bayPreset":null,"fixedPorts":[],"refEoS":"","refEoSL":""}],"parts":[{"id":"p-cpu-4214r","cat":"CPU","vendor":"Intel","name":"Xeon Silver 4214R (12C, 2.4GHz)","pn":"","spare":"","powerW":100,"cores":12},{"id":"p-cpu-4314","cat":"CPU","vendor":"Intel","name":"Xeon Silver 4314 (16C, 2.4GHz)","pn":"","spare":"","powerW":135,"cores":16},{"id":"p-cpu-5218","cat":"CPU","vendor":"Intel","name":"Xeon Gold 5218 (16C, 2.3GHz)","pn":"","spare":"","powerW":125,"cores":16},{"id":"p-cpu-6248r","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6248R (24C, 3.0GHz)","pn":"","spare":"","powerW":205,"cores":24},{"id":"p-cpu-6338","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6338 (32C, 2.0GHz)","pn":"","spare":"","powerW":205,"cores":32},{"id":"p-cpu-6430","cat":"CPU","vendor":"Intel","name":"Xeon Gold 6430 (32C, 2.1GHz)","pn":"","spare":"","powerW":270,"cores":32},{"id":"p-cpu-6740e","cat":"CPU","vendor":"Intel","name":"Xeon 6740E (96C, 2.4GHz)","pn":"","spare":"","powerW":250,"cores":96},{"id":"p-cpu-6767p","cat":"CPU","vendor":"Intel","name":"Xeon 6767P (64C, 2.4GHz)","pn":"","spare":"","powerW":350,"cores":64},{"id":"p-cpu-6780e","cat":"CPU","vendor":"Intel","name":"Xeon 6780E (144C, 2.2GHz)","pn":"","spare":"","powerW":330,"cores":144},{"id":"p-cpu-6979p","cat":"CPU","vendor":"Intel","name":"Xeon 6979P (120C, 2.1GHz)","pn":"","spare":"","powerW":500,"cores":120},{"id":"p-cpu-9354","cat":"CPU","vendor":"AMD","name":"EPYC 9354 (32C, 3.25GHz)","pn":"","spare":"","powerW":280,"cores":32},{"id":"p-cpu-9554","cat":"CPU","vendor":"AMD","name":"EPYC 9554 (64C, 3.1GHz)","pn":"","spare":"","powerW":360,"cores":64},{"id":"p-cpu-itanium-9140m","cat":"CPU","vendor":"Intel","name":"Itanium 2 9140M (2C, 1.66GHz)","pn":"","spare":"","powerW":104,"cores":2},{"id":"p-cpu-itanium-9150m","cat":"CPU","vendor":"Intel","name":"Itanium 2 9150M (2C, 1.66GHz)","pn":"","spare":"","powerW":104,"cores":2},{"id":"p-ram-16g-2666","cat":"RAM","vendor":"범용","name":"16GB DDR4-2666 RDIMM","pn":"","spare":"","powerW":5,"capacityGB":16},{"id":"p-ram-32g-3200","cat":"RAM","vendor":"범용","name":"32GB DDR4-3200 RDIMM","pn":"","spare":"","powerW":7,"capacityGB":32},{"id":"p-ram-64g-3200","cat":"RAM","vendor":"범용","name":"64GB DDR4-3200 RDIMM","pn":"","spare":"","powerW":9,"capacityGB":64},{"id":"p-ram-64g-4800","cat":"RAM","vendor":"범용","name":"64GB DDR5-4800 RDIMM","pn":"","spare":"","powerW":8,"capacityGB":64},{"id":"p-ram-128g-4800","cat":"RAM","vendor":"범용","name":"128GB DDR5-4800 RDIMM","pn":"","spare":"","powerW":10,"capacityGB":128},{"id":"p-gpu-a100-80g","cat":"GPU","vendor":"NVIDIA","name":"A100 80GB PCIe","pn":"","spare":"","powerW":300},{"id":"p-gpu-l40s-48g","cat":"GPU","vendor":"NVIDIA","name":"L40S 48GB PCIe","pn":"","spare":"","powerW":350},{"id":"p-gpu-h100-pcie","cat":"GPU","vendor":"NVIDIA","name":"H100 80GB PCIe","pn":"","spare":"","powerW":350},{"id":"p-gpu-h100-sxm5","cat":"GPU","vendor":"NVIDIA","name":"H100 80GB SXM5","pn":"","spare":"","powerW":700},{"id":"p-gpu-h200-sxm","cat":"GPU","vendor":"NVIDIA","name":"H200 141GB SXM","pn":"","spare":"","powerW":700},{"id":"p-gpu-b200-sxm","cat":"GPU","vendor":"NVIDIA","name":"HGX B200 180GB SXM6","pn":"","spare":"","powerW":1000},{"id":"p-nic-bcm57416-2p10g","cat":"NIC","vendor":"Broadcom","name":"BCM57416 2P 10GBASE-T","pn":"BCM957416A4160C","spare":"","powerW":16,"ports":["10GBASE-T x2"]},{"id":"p-nic-x710-2p10g","cat":"NIC","vendor":"Intel","name":"X710-DA2 2P 10GbE SFP+","pn":"","spare":"","powerW":5,"ports":["10G SFP+ x2"]},{"id":"p-nic-e810-2p25g","cat":"NIC","vendor":"Intel","name":"E810-XXVDA2 2P 25GbE SFP28","pn":"","spare":"","powerW":14,"ports":["25G SFP28 x2"]},{"id":"p-nic-cx6-2p100g","cat":"NIC","vendor":"NVIDIA","name":"ConnectX-6 Dx 2P 100GbE QSFP56","pn":"MCX623106AN-CDAT","spare":"","powerW":27,"ports":["100G QSFP56 x2"]},{"id":"p-nic-cx7-1p400g","cat":"NIC","vendor":"NVIDIA","name":"ConnectX-7 1P 400GbE/NDR OSFP","pn":"MCX75310AAS-NEAT","spare":"","powerW":25,"ports":["400G OSFP x1"]},{"id":"p-hba-qle2772-32g","cat":"HBA","vendor":"Marvell / QLogic","name":"QLE2772 2P 32G FC HBA","pn":"R2E09A","spare":"","powerW":13,"ports":["32G FC x2"]},{"id":"p-hba-lpe35002-32g","cat":"HBA","vendor":"Broadcom / Emulex","name":"LPe35002 2P 32G FC HBA","pn":"","spare":"","powerW":12,"ports":["32G FC x2"]},{"id":"p-raid-h740p","cat":"RAID","vendor":"Dell","name":"PERC H740P (8GB Cache)","pn":"","spare":"","powerW":14,"ports":["Internal SAS/SATA"]},{"id":"p-raid-h755","cat":"RAID","vendor":"Dell","name":"PERC H755 Adapter (8GB Cache)","pn":"","spare":"","powerW":14,"ports":["Internal SAS/SATA/NVMe"]},{"id":"p-raid-p408i","cat":"RAID","vendor":"HPE","name":"Smart Array P408i-a SR Gen10 (2GB)","pn":"804331-B21","spare":"","powerW":13,"ports":["Internal SAS/SATA"]},{"id":"p-raid-mr416i","cat":"RAID","vendor":"HPE","name":"MR416i-o Gen11 OCP 3.0 (8GB)","pn":"P47781-B21","spare":"","powerW":14,"ports":["Internal SAS/SATA/NVMe"]},{"id":"p-dsk-480g-sata","cat":"DISK","vendor":"범용","name":"480GB SATA RI SSD (2.5 SFF)","pn":"","spare":"","powerW":3,"capacityGB":480},{"id":"p-dsk-960g-sata","cat":"DISK","vendor":"범용","name":"960GB SATA MU SSD (2.5 SFF)","pn":"","spare":"","powerW":4,"capacityGB":960},{"id":"p-dsk-1.2t-sas10k","cat":"DISK","vendor":"Seagate","name":"1.2TB 10K SAS HDD (2.5 SFF)","pn":"ST1200MM0009","spare":"","powerW":7,"capacityGB":1200},{"id":"p-dsk-3.84t-sata","cat":"DISK","vendor":"Samsung","name":"PM893 3.84TB SATA SSD (2.5 SFF)","pn":"","spare":"","powerW":3,"capacityGB":3840},{"id":"p-dsk-3.84t-nvme","cat":"DISK","vendor":"범용","name":"3.84TB U.2 NVMe SSD (2.5 SFF)","pn":"","spare":"","powerW":14,"capacityGB":3840},{"id":"p-dsk-15.36t-nvme","cat":"DISK","vendor":"Solidigm","name":"D7-P5520 15.36TB U.2 NVMe SSD","pn":"SSDPF2KX153T11Z","spare":"","powerW":20,"capacityGB":15360},{"id":"p-dsk-3.84t-e3s","cat":"DISK","vendor":"범용","name":"3.84TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":14,"capacityGB":3840},{"id":"p-dsk-7.68t-e3s","cat":"DISK","vendor":"범용","name":"7.68TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":16,"capacityGB":7680},{"id":"p-dsk-15.36t-e3s","cat":"DISK","vendor":"범용","name":"15.36TB E3.S NVMe SSD (Gen5)","pn":"","spare":"","powerW":20,"capacityGB":15360},{"id":"p-dsk-18t-sas-lff","cat":"DISK","vendor":"Seagate","name":"Exos X18 18TB 7.2K SAS HDD (3.5 LFF)","pn":"ST18000NM004J","spare":"","powerW":10,"capacityGB":18000},{"id":"p-io-unity-fc32-4p","cat":"IO","vendor":"Dell","name":"Unity 4P 32G FC I/O Module","pn":"","spare":"","powerW":18,"ports":["32G FC x4"]},{"id":"p-io-unity-25g-4p","cat":"IO","vendor":"Dell","name":"Unity 4P 25GbE SFP28 I/O Module","pn":"","spare":"","powerW":20,"ports":["25G SFP28 x4"]},{"id":"p-opt-sfpp-10g-sr","cat":"OPTIC","vendor":"Intel","name":"10GBASE-SR SFP+ (E10GSFPSR)","pn":"E10GSFPSR","spare":"","powerW":1},{"id":"p-opt-sfp28-25g-sr","cat":"OPTIC","vendor":"범용","name":"25GBASE-SR SFP28","pn":"","spare":"","powerW":1},{"id":"p-opt-qsfp28-100g-sr4","cat":"OPTIC","vendor":"NVIDIA","name":"100GBASE-SR4 QSFP28 (MMA1B00-C100D)","pn":"MMA1B00-C100D","spare":"","powerW":2},{"id":"p-opt-osfp-400g-dr4","cat":"OPTIC","vendor":"NVIDIA","name":"400G DR4 OSFP (MMS4X00-NS400)","pn":"MMS4X00-NS400","spare":"","powerW":9},{"id":"p-opt-fc32g-sw","cat":"OPTIC","vendor":"범용","name":"32G FC SW SFP+","pn":"","spare":"","powerW":1},{"id":"p-psu-550w","cat":"PSU","vendor":"범용","name":"550W AC PSU","pn":"","spare":"","powerW":0,"ratedW":550},{"id":"p-psu-750w","cat":"PSU","vendor":"범용","name":"750W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":750},{"id":"p-psu-800w","cat":"PSU","vendor":"범용","name":"800W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":800},{"id":"p-psu-1100w","cat":"PSU","vendor":"범용","name":"1100W Platinum/Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":1100},{"id":"p-psu-1400w","cat":"PSU","vendor":"범용","name":"1400W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":1400},{"id":"p-psu-1600w","cat":"PSU","vendor":"범용","name":"1600W Platinum PSU","pn":"","spare":"","powerW":0,"ratedW":1600},{"id":"p-psu-2000w","cat":"PSU","vendor":"범용","name":"2000W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2000},{"id":"p-psu-2400w","cat":"PSU","vendor":"범용","name":"2400W Platinum/Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2400},{"id":"p-psu-2800w","cat":"PSU","vendor":"범용","name":"2800W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":2800},{"id":"p-psu-3000w","cat":"PSU","vendor":"범용","name":"3000W Titanium PSU","pn":"","spare":"","powerW":0,"ratedW":3000},{"id":"p-psu-3200w","cat":"PSU","vendor":"Dell","name":"3200W Titanium PSU (XE9780)","pn":"","spare":"","powerW":0,"ratedW":3200}],"os":[{"id":"os-rhel6","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 6.10","defaultArch":"x86_64","refEoS":"2020-11-30","refEoSL":"2024-06-30"},{"id":"os-rhel7","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 7.9","defaultArch":"x86_64","refEoS":"2024-06-30","refEoSL":"2029-05-31"},{"id":"os-rhel8","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 8.10","defaultArch":"x86_64","refEoS":"2029-05-31","refEoSL":"2033-05-31"},{"id":"os-rhel9","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9 (9.x)","defaultArch":"x86_64","refEoS":"2032-05-31","refEoSL":"2036-05-31"},{"id":"os-rhel94","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.4 (EUS)","defaultArch":"x86_64","refEoS":"2026-04-30","refEoSL":"2028-04-30"},{"id":"os-rhel96","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.6 (EUS)","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2029-05-31"},{"id":"os-rhel98","family":"Linux","profile":"rhel","vendor":"Red Hat","name":"RHEL 9.8 (EUS)","defaultArch":"x86_64","refEoS":"2028-05-31","refEoSL":"2030-05-31"},{"id":"os-rocky8","family":"Linux","profile":"rhel","vendor":"Rocky Linux Project","name":"Rocky Linux 8.10","defaultArch":"x86_64","refEoS":"2024-05-31","refEoSL":"2029-05-31"},{"id":"os-rocky9","family":"Linux","profile":"rhel","vendor":"Rocky Linux Project","name":"Rocky Linux 9","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2032-05-31"},{"id":"os-ubuntu2004","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 20.04 LTS","defaultArch":"x86_64","refEoS":"2025-05-31","refEoSL":"2030-05-31"},{"id":"os-ubuntu2204","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 22.04 LTS","defaultArch":"x86_64","refEoS":"2027-05-31","refEoSL":"2032-05-31"},{"id":"os-ubuntu2404","family":"Linux","profile":"debian","vendor":"Canonical","name":"Ubuntu 24.04 LTS","defaultArch":"x86_64","refEoS":"2029-05-31","refEoSL":"2034-05-31"},{"id":"os-sles15","family":"Linux","profile":"suse","vendor":"SUSE","name":"SLES 15 SP7","defaultArch":"x86_64","refEoS":"2031-07-31","refEoSL":"2034-07-31"},{"id":"os-hpux1131","family":"UNIX","profile":"hpux","vendor":"HPE","name":"HP-UX 11i v3 (B.11.31)","defaultArch":"ia64","refEoS":"2025-12-31","refEoSL":"2028-12-31"},{"id":"os-onefs9","family":"Storage","profile":"onefs","vendor":"Dell Technologies","name":"PowerScale OneFS 9.13.1 LTS","defaultArch":"x86_64","refEoS":"2028-04-30","refEoSL":""},{"id":"os-win2012r2","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2012 R2 Standard","defaultArch":"x86_64","refEoS":"2018-10-09","refEoSL":"2023-10-10"},{"id":"os-win2016","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2016 Standard","defaultArch":"x86_64","refEoS":"2022-01-11","refEoSL":"2027-01-12"},{"id":"os-win2019","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2019 Standard","defaultArch":"x86_64","refEoS":"2024-01-09","refEoSL":"2029-01-09"},{"id":"os-win2022","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2022 Standard","defaultArch":"x86_64","refEoS":"2026-10-13","refEoSL":"2031-10-14"},{"id":"os-win2025","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows Server 2025 Standard","defaultArch":"x86_64","refEoS":"2029-11-13","refEoSL":"2034-11-14"},{"id":"os-win10-ltsc1809","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows 10 Enterprise LTSC 2019 (1809)","defaultArch":"x86_64","refEoS":"2024-01-09","refEoSL":"2029-01-09"},{"id":"os-win10-20h2","family":"Windows","profile":"windows","vendor":"Microsoft","name":"Windows 10 20H2","defaultArch":"x86_64","refEoS":"2023-05-09","refEoSL":""},{"id":"os-esxi67","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 6.7","defaultArch":"x86_64","refEoS":"2022-10-15","refEoSL":"2023-11-15"},{"id":"os-esxi70","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 7.0","defaultArch":"x86_64","refEoS":"2025-10-02","refEoSL":"2027-04-02"},{"id":"os-esxi80","family":"Hypervisor","profile":"esxi","vendor":"VMware by Broadcom","name":"VMware ESXi 8.0","defaultArch":"x86_64","refEoS":"2027-10-11","refEoSL":"2029-10-11"},{"id":"os-citrix82","family":"Hypervisor","profile":"rhel","vendor":"Citrix (Cloud Software Group)","name":"Citrix Hypervisor 8.2 LTSR CU1 (8.2.1)","defaultArch":"x86_64","refEoS":"2025-06-25","refEoSL":"2025-06-25"}],"sw":[{"id":"sw-hiware","cat":"보안","vendor":"넷앤드","name":"HIWARE Agent","defaultPort":"","pkgKeys":["hiware","hwsagent","netand"]},{"id":"sw-ontune","cat":"모니터링","vendor":"팀스톤","name":"ontune Agent","defaultPort":"20001","pkgKeys":["ontune","teemstone"]},{"id":"sw-v3","cat":"백신","vendor":"안랩","name":"V3 Net for Linux / Windows","defaultPort":"","pkgKeys":["v3net","ahnlab","V3 Net"]},{"id":"sw-netbackup","cat":"백업","vendor":"Veritas","name":"NetBackup Client","defaultPort":"1556","pkgKeys":["VRTSnbclt","VRTSpbx","netbackup"]},{"id":"sw-httpd","cat":"WEB","vendor":"Apache","name":"Apache HTTP Server","defaultPort":"80, 443","pkgKeys":["httpd","apache2","Apache HTTP Server"]},{"id":"sw-nginx","cat":"WEB","vendor":"F5 / Nginx","name":"Nginx","defaultPort":"80, 443","pkgKeys":["nginx"]},{"id":"sw-webtob","cat":"WEB","vendor":"티맥스소프트","name":"WebtoB","defaultPort":"80, 443","pkgKeys":["webtob"]},{"id":"sw-tomcat","cat":"WAS","vendor":"Apache","name":"Apache Tomcat","defaultPort":"8080","pkgKeys":["tomcat","Apache Tomcat"]},{"id":"sw-jeus","cat":"WAS","vendor":"티맥스소프트","name":"JEUS","defaultPort":"8088","pkgKeys":["jeus"]},{"id":"sw-postgres","cat":"DB","vendor":"PostgreSQL","name":"PostgreSQL","defaultPort":"5432","pkgKeys":["postgresql-server","postgresql","PostgreSQL"]},{"id":"sw-mariadb","cat":"DB","vendor":"MariaDB","name":"MariaDB","defaultPort":"3306","pkgKeys":["mariadb-server","MariaDB-server","MariaDB"]},{"id":"sw-oracle","cat":"DB","vendor":"Oracle","name":"Oracle Database","defaultPort":"1521","pkgKeys":["oracle-database","Oracle Database"]},{"id":"sw-openjdk","cat":"런타임","vendor":"OpenJDK","name":"OpenJDK","defaultPort":"","pkgKeys":["java-1.8.0-openjdk","java-11-openjdk","java-17-openjdk","java-21-openjdk","openjdk-","OpenJDK"]},{"id":"sw-docker","cat":"컨테이너","vendor":"Docker","name":"Docker Engine","defaultPort":"","pkgKeys":["docker-ce","docker.io"]},{"id":"sw-cuda","cat":"GPU","vendor":"NVIDIA","name":"NVIDIA CUDA Toolkit","defaultPort":"","pkgKeys":["cuda-toolkit","cuda-runtime"]},{"id":"sw-nvdriver","cat":"GPU","vendor":"NVIDIA","name":"NVIDIA GPU Driver","defaultPort":"","pkgKeys":["nvidia-driver","nvidia-dkms"]},{"id":"sw-slurm","cat":"HPC","vendor":"SchedMD","name":"Slurm Workload Manager","defaultPort":"6817, 6818","pkgKeys":["slurm","slurmd"]}]}
'@

function Get-WtInfraStarterCatalog {
    if ($null -eq $script:starterCache) {
        $script:starterCache = $script:starterJson | ConvertFrom-Json -DateKind String
    }
    $script:starterCache
}

function Merge-WtInfraCatalogList([object[]]$BaseItems, [object[]]$RefItems, [object[]]$LocalItems) {
    $ordered = [Collections.Generic.List[object]]::new()
    $index = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    foreach ($layer in @(
        @{ Source = 'builtin'; Items = $BaseItems }
        @{ Source = 'ref'; Items = $RefItems }
        @{ Source = 'local'; Items = $LocalItems }
    )) {
        foreach ($entry in @($layer.Items)) {
            if (-not (Test-WtRecordObject $entry)) { continue }
            $eid = [string](Get-WtField $entry 'id')
            if (-not $eid) { continue }
            $copy = Copy-WtItem $entry
            Set-WtField $copy '_source' $layer.Source
            if ($index.ContainsKey($eid)) {
                $ordered[$index[$eid]] = $copy
            } else {
                $index[$eid] = $ordered.Count
                $ordered.Add($copy)
            }
        }
    }
    $ordered.ToArray()
}

function Get-WtInfraCatalogRecord($Store) {
    $empty = [pscustomobject][ordered]@{ models = @(); parts = @(); os = @(); sw = @() }
    if (-not $Store -or $Store.State -ne 'ok' -or -not @($Store.Items).Count) { return $empty }
    $first = $Store.Items[0]
    if (-not (Test-WtRecordObject $first)) { return $empty }
    [pscustomobject][ordered]@{
        models = @((Get-WtField $first 'models'))
        parts = @((Get-WtField $first 'parts'))
        os = @((Get-WtField $first 'os'))
        sw = @((Get-WtField $first 'sw'))
    }
}

function Update-WtInfraCatalogIndex($Catalog) {
    $starter = Get-WtInfraStarterCatalog
    $refDoc = Get-WtInfraCatalogRecord $Catalog.RefStore
    $localDoc = Get-WtInfraCatalogRecord $Catalog.LocalStore
    $Catalog.Models = @(Merge-WtInfraCatalogList $starter.models $refDoc.models $localDoc.models)
    $Catalog.Parts = @(Merge-WtInfraCatalogList $starter.parts $refDoc.parts $localDoc.parts)
    $Catalog.OsList = @(Merge-WtInfraCatalogList $starter.os $refDoc.os $localDoc.os)
    $Catalog.SwList = @(Merge-WtInfraCatalogList $starter.sw $refDoc.sw $localDoc.sw)

    $mMap = @{}; foreach ($m in $Catalog.Models) { $mMap[[string]$m.id] = $m }
    $pMap = @{}; foreach ($p in $Catalog.Parts) { $pMap[[string]$p.id] = $p }
    $oMap = @{}; foreach ($o in $Catalog.OsList) { $oMap[[string]$o.id] = $o }
    $sMap = @{}; foreach ($s in $Catalog.SwList) { $sMap[[string]$s.id] = $s }

    $Catalog.ModelsById = $mMap
    $Catalog.PartsById = $pMap
    $Catalog.OsById = $oMap
    $Catalog.SwById = $sMap
}

function Open-WtInfraCatalog {
    $refStore = Open-WtStore 'infra/catalog-ref' 1
    $localStore = Open-WtStore 'infra/catalog-local' 1
    $errors = [Collections.Generic.List[string]]::new()
    if ($refStore.State -eq 'error') { $errors.Add("catalog-ref: $($refStore.Error)") }
    if ($localStore.State -eq 'error') { $errors.Add("catalog-local: $($localStore.Error)") }

    $catalog = [pscustomobject][ordered]@{
        RefStore = $refStore
        LocalStore = $localStore
        Error = ($errors -join ' / ')
        Models = @()
        Parts = @()
        OsList = @()
        SwList = @()
        ModelsById = @{}
        PartsById = @{}
        OsById = @{}
        SwById = @{}
    }
    Update-WtInfraCatalogIndex $catalog
    $catalog
}

function Resolve-WtInfraImportKind($RawDoc, [string]$RequestedKind) {
    if ($RequestedKind -and $RequestedKind -in 'models', 'parts', 'os', 'sw') { return $RequestedKind }
    $docKind = [string](Get-WtField $RawDoc 'kind')
    if ($docKind -in 'models', 'parts', 'os', 'sw') { return $docKind }
    $arr = if ($RawDoc -is [array]) { $RawDoc }
        elseif ($null -ne (Get-WtField $RawDoc 'items')) { @((Get-WtField $RawDoc 'items')) }
        elseif ((Test-WtRecordObject $RawDoc) -and [string](Get-WtField $RawDoc 'id')) { @($RawDoc) }
        else { @() }
    $sample = @($arr | Where-Object { Test-WtRecordObject $_ })[0]
    if (-not $sample) { return '' }
    if ($null -ne (Get-WtField $sample 'modelName')) { return 'models' }
    if ($null -ne (Get-WtField $sample 'profile')) { return 'os' }
    if ($null -ne (Get-WtField $sample 'pkgKeys')) { return 'sw' }
    if ($null -ne (Get-WtField $sample 'cat')) { return 'parts' }
    ''
}

function Import-WtInfraCatalogFile {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][string]$Path,
        [ValidateSet('', 'models', 'parts', 'os', 'sw')][string]$Kind = ''
    )
    if ($Catalog.RefStore.State -eq 'error') {
        throw "공개 카탈로그 저장소를 읽지 못해 가져올 수 없습니다: $($Catalog.RefStore.Error)"
    }
    $raw = Read-WtJsonFile -Path $Path
    if ($null -eq $raw) { throw 'JSON 파일 내용이 비어 있습니다.' }

    $resolvedKind = Resolve-WtInfraImportKind $raw $Kind
    if (-not $resolvedKind) { throw '카탈로그 종류(models, parts, os, sw)를 판별하지 못했습니다.' }

    $incoming = if ($raw -is [array]) { @($raw) }
        elseif ($null -ne (Get-WtField $raw 'items')) { @((Get-WtField $raw 'items')) }
        elseif ($null -ne (Get-WtField $raw $resolvedKind)) { @((Get-WtField $raw $resolvedKind)) }
        elseif ((Test-WtRecordObject $raw) -and [string](Get-WtField $raw 'id')) { @($raw) }
        else { @() }
    if (-not $incoming.Count) { throw '가져올 항목이 없습니다.' }

    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $clean = [Collections.Generic.List[object]]::new()
    for ($idx = 0; $idx -lt $incoming.Count; $idx++) {
        $row = $incoming[$idx]
        if (-not (Test-WtRecordObject $row)) { throw "$($idx + 1)번째 항목이 올바른 JSON 객체가 아닙니다." }
        $rid = [string](Get-WtField $row 'id')
        if ([string]::IsNullOrWhiteSpace($rid)) { throw "$($idx + 1)번째 항목에 id가 없습니다." }
        if (-not $seen.Add($rid)) { throw "가져올 파일 안에 중복된 id가 있습니다: $rid" }
        $labelField = if ($resolvedKind -eq 'models') { 'modelName' } else { 'name' }
        if ([string]::IsNullOrWhiteSpace([string](Get-WtField $row $labelField))) {
            throw "항목 '$rid'에 $labelField 값이 없습니다."
        }
        $clean.Add((Copy-WtItem $row))
    }

    $currentRef = Get-WtInfraCatalogRecord $Catalog.RefStore
    $mergedMap = [ordered]@{}
    foreach ($old in @($currentRef.$resolvedKind)) {
        $oid = [string](Get-WtField $old 'id')
        if ($oid) { $mergedMap[$oid] = $old }
    }
    $addedCount = 0; $updatedCount = 0
    foreach ($row in $clean) {
        $rid = [string]$row.id
        if ($mergedMap.Contains($rid)) { $updatedCount++ } else { $addedCount++ }
        $mergedMap[$rid] = $row
    }

    Set-WtField $currentRef $resolvedKind @($mergedMap.Values)
    $Catalog.RefStore = Save-WtStore -Store $Catalog.RefStore -Items @($currentRef)
    Update-WtInfraCatalogIndex $Catalog

    [pscustomobject][ordered]@{
        Kind = $resolvedKind
        Added = $addedCount
        Updated = $updatedCount
        Total = $clean.Count
        StoredTotal = $mergedMap.Count
    }
}

function Save-WtInfraLocalCatalogItem {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][ValidateSet('models', 'parts', 'os', 'sw')][string]$Kind,
        [Parameter(Mandatory)]$Item
    )
    if ($Catalog.LocalStore.State -eq 'error') {
        throw "로컬 카탈로그 저장소를 읽지 못해 저장할 수 없습니다: $($Catalog.LocalStore.Error)"
    }
    $copy = Copy-WtItem $Item
    $cid = [string](Get-WtField $copy 'id')
    if ([string]::IsNullOrWhiteSpace($cid)) {
        $prefix = switch ($Kind) { 'models' { 'm-loc-' } 'parts' { 'p-loc-' } 'os' { 'os-loc-' } default { 'sw-loc-' } }
        $cid = $prefix + (New-WtId)
        Set-WtField $copy 'id' $cid
    }
    $labelField = if ($Kind -eq 'models') { 'modelName' } else { 'name' }
    if ([string]::IsNullOrWhiteSpace([string](Get-WtField $copy $labelField))) {
        throw "$labelField 값을 입력하세요."
    }

    $doc = Get-WtInfraCatalogRecord $Catalog.LocalStore
    $list = [Collections.Generic.List[object]]::new()
    $replaced = $false
    foreach ($existing in @($doc.$Kind)) {
        if ([string](Get-WtField $existing 'id') -ceq $cid) {
            $list.Add($copy)
            $replaced = $true
        } else {
            $list.Add($existing)
        }
    }
    if (-not $replaced) { $list.Add($copy) }

    Set-WtField $doc $Kind $list.ToArray()
    $Catalog.LocalStore = Save-WtStore -Store $Catalog.LocalStore -Items @($doc)
    Update-WtInfraCatalogIndex $Catalog
    $cid
}

function Get-WtInfraModelLabel($Model) {
    if (-not $Model) { return '' }
    $parts = [Collections.Generic.List[string]]::new()
    $v = [string](Get-WtField $Model 'vendor')
    $m = [string](Get-WtField $Model 'modelName')
    $var = [string](Get-WtField $Model 'variant')
    if ($v -and $v -ne '범용') { $parts.Add($v) }
    if ($m) { $parts.Add($m) }
    $base = $parts -join ' '
    if ($var) { "$base ($var)" } else { $base }
}

function Get-WtInfraPartLabel($Part) {
    if (-not $Part) { return '' }
    $v = [string](Get-WtField $Part 'vendor')
    $n = [string](Get-WtField $Part 'name')
    if ($v -and $v -ne '범용') { "$v $n" } else { $n }
}

function Find-WtInfraCatalogItems {
    param(
        [Parameter(Mandatory)]$Catalog,
        [Parameter(Mandatory)][ValidateSet('models', 'parts', 'os', 'sw')][string]$Kind,
        [string]$Query = '',
        [string]$Category = ''
    )
    $source = switch ($Kind) {
        'models' { $Catalog.Models }
        'parts' { $Catalog.Parts }
        'os' { $Catalog.OsList }
        'sw' { $Catalog.SwList }
    }
    $q = $Query.Trim()
    $catFilter = $Category.Trim()
    $out = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($source)) {
        if ($catFilter) {
            $entryCat = switch ($Kind) {
                'models' { [string](Get-WtField $entry 'category') }
                'os' { [string](Get-WtField $entry 'family') }
                default { [string](Get-WtField $entry 'cat') }
            }
            if ($entryCat -cne $catFilter) { continue }
        }
        if ($q) {
            $haystack = switch ($Kind) {
                'models' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'modelName') $(Get-WtField $entry 'variant') $(Get-WtField $entry 'category')" }
                'parts' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'pn') $(Get-WtField $entry 'spare') $(Get-WtField $entry 'cat')" }
                'os' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'family') $(Get-WtField $entry 'profile')" }
                'sw' { "$(Get-WtField $entry 'vendor') $(Get-WtField $entry 'name') $(Get-WtField $entry 'cat') $(@((Get-WtField $entry 'pkgKeys')) -join ' ')" }
            }
            if ($haystack.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) { continue }
        }
        $out.Add($entry)
    }
    $out.ToArray()
}

Export-ModuleMember -Function Get-WtInfraStarterCatalog, Open-WtInfraCatalog, Import-WtInfraCatalogFile, Save-WtInfraLocalCatalogItem,
    Get-WtInfraModelLabel, Get-WtInfraPartLabel, Find-WtInfraCatalogItems
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraCatalog.psm1 끝 ----

# ---- addons\workflows\infra\InfraData.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraData' -ScriptBlock {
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

function Get-WtInfraMgmtIps($Hw) {
    $list = [Collections.Generic.List[object]]::new()
    $ip = [string](Get-WtField $Hw 'mgmtIp')
    if ($ip) { $list.Add([pscustomobject]@{ Role = [string](Get-WtField $Hw 'mgmtRole'); Ip = $ip }) }
    foreach ($x in @((Get-WtField $Hw 'extraMgmtIps'))) {
        if ($x -and [string]$x.ip) { $list.Add([pscustomobject]@{ Role = [string]$x.role; Ip = [string]$x.ip }) }
    }
    $list.ToArray()
}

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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraData.psm1 끝 ----

# ---- addons\workflows\infra\InfraDiagramModel.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraDiagramModel' -ScriptBlock {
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
        if ($mName -match '9132T' -and $portCount -lt 32) { $portCount = 32 }
    }
    if ($portCount -le 0) { $portCount = 24 }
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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraDiagramModel.psm1 끝 ----

# ---- addons\workflows\infra\InfraDiagramView.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraDiagramView' -ScriptBlock {
# 인프라 2단계 도면 화면(전면/후면도, 랙 실장도, 60x60 상면도, VM 구성도) 및 순수 .NET Excel 내보내기 모달.
# - 색 · 글꼴 · 크기는 core/Theme.psm1 · core/Ui.psm1 리소스(Diagram.*, B.*, F.*, T.*)만 사용한다.
# - 모든 버튼/마우스 핸들러는 .GetNewClosure() 대신 Tag 패턴을 써서 동적 모듈 할당과 내부 함수 누락 오류를 원천 차단한다.
# - 누르는 그림(포트 · 장비)은 Diagram.Button 스타일 하나를 쓰고, 처리기도 모듈에 하나씩만 만들어 나눠 쓴다. 포트/상면도 타일 선택은 전체 화면을 다시 그리지 않고 부분 갱신한다.

$ErrorActionPreference = 'Stop'

# ---- 공용 도면 부품 및 설정 도우미
function Get-WtInfraOutFolder {
    $val = ([string](Get-WtSetting 'infra.outFolder')).Trim()
    if ($val) { return $val }
    [IO.Path]::Combine([Environment]::GetFolderPath('MyDocuments'), 'WorkTool-내보내기')
}

function Get-WtInfraSavedExportProfile {
    $def = Get-WtInfraExportDefaultProfile
    $raw = ([string](Get-WtSetting 'infra.exportProfile')).Trim()
    if (-not $raw) { return $def }
    try {
        $parsed = $raw | ConvertFrom-Json -Depth 10
        $hwCols = @((Get-WtField $parsed 'HwColumns'))
        $osCols = @((Get-WtField $parsed 'OsColumns'))
        if ($hwCols.Count -gt 0 -and $osCols.Count -gt 0) {
            return [pscustomobject][ordered]@{ HwColumns = $hwCols; OsColumns = $osCols }
        }
    } catch { }
    $def
}

function New-WtInfraInk([string]$Text, [double]$Size = 10, [string]$Brush = 'Diagram.SubText', [switch]$Strong, [switch]$Mono) {
    $tb = [Windows.Controls.TextBlock]::new()
    $tb.Text = $Text; $tb.FontSize = $Size
    $tb.TextWrapping = 'NoWrap'; $tb.TextTrimming = 'CharacterEllipsis'; $tb.VerticalAlignment = 'Center'
    if ($Strong) { $tb.FontWeight = 'SemiBold' }
    Set-WtResource $tb 'FontFamily' $(if ($Mono) { 'Font.Mono' } else { 'Font.UI' })
    Set-WtResource $tb 'Foreground' $Brush
    $tb
}

function New-WtInfraPlate([string]$Fill, [string]$Stroke, $Child = $null, [double]$Radius = 3, [double]$Line = 1) {
    $bd = [Windows.Controls.Border]::new()
    $bd.CornerRadius = [Windows.CornerRadius]::new($Radius)
    $bd.BorderThickness = [Windows.Thickness]::new($Line)
    Set-WtResource $bd 'Background' $Fill
    Set-WtResource $bd 'BorderBrush' $Stroke
    if ($Child) { $bd.Child = $Child }
    $bd
}

function New-WtInfraRow([object[]]$Items, [double[]]$Weights = @(), [double]$Gap = 6) {
    $grid = [Windows.Controls.Grid]::new()
    for ($i = 0; $i -lt $Items.Count; $i++) {
        if ($i) {
            $gc = [Windows.Controls.ColumnDefinition]::new(); $gc.Width = [Windows.GridLength]::new($Gap)
            $grid.ColumnDefinitions.Add($gc)
        }
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $cd.Width = [Windows.GridLength]::new($(if ($Weights.Count) { $Weights[$i] } else { 1 }), 'Star')
        $grid.ColumnDefinitions.Add($cd)
        [Windows.Controls.Grid]::SetColumn($Items[$i], $grid.ColumnDefinitions.Count - 1)
        [void]$grid.Children.Add($Items[$i])
    }
    $grid
}

function New-WtInfraTapeBadge([string]$Text) {
    if (-not $Text) { return $null }
    $bd = New-WtInfraPlate 'Diagram.TapeBg' 'Diagram.TapeBorder' (New-WtInfraInk $Text 11 'Diagram.Ink' -Mono) 2
    $bd.Padding = [Windows.Thickness]::new(6, 1, 6, 1)
    $bd.HorizontalAlignment = 'Left'
    $bd.ToolTip = $Text
    $bd
}

function New-WtInfraDrawNoBadge([int]$DrawNo, [string]$BrushKey) {
    $no = New-WtInfraInk ([string]$DrawNo) 11 'B.OnAccent' -Strong -Mono
    $no.HorizontalAlignment = 'Center'
    $key = if ($BrushKey) { $BrushKey } else { 'Diagram.Use.Con' }
    $bd = New-WtInfraPlate $key $key $no 3
    $bd.MinWidth = 28; $bd.Height = 20
    $bd.Padding = [Windows.Thickness]::new(4, 0, 4, 0)
    $bd.HorizontalAlignment = 'Left'
    $bd
}

function New-WtInfraLegendBar([object[]]$PortRows) {
    $row = New-WtStack Horizontal 16
    $row.VerticalAlignment = 'Center'; $row.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    $used = @($PortRows | ForEach-Object { $_.Use })
    foreach ($u in (Get-WtInfraUsePalette)) { if ($u.Name -in $used) { [void](Add-WtChild $row (New-WtInfraUseMark $u.Name 'T.Sub')) } }
    $row
}

function Set-WtInfraPortVisual($BorderEl, [bool]$Connected, [string]$BrushKey, [bool]$Selected) {
    $BorderEl.BorderThickness = if ($Selected) { [Windows.Thickness]::new(2) } else { [Windows.Thickness]::new(1) }
    if ($Connected -and $BrushKey) {
        Set-WtResource $BorderEl 'Background' $BrushKey
        Set-WtResource $BorderEl 'BorderBrush' $(if ($Selected) { 'Diagram.Ink' } else { $BrushKey })
    } else {
        Set-WtResource $BorderEl 'Background' 'Diagram.Paper'
        Set-WtResource $BorderEl 'BorderBrush' $(if ($Selected) { 'B.Accent' } else { 'Diagram.Line' })
    }
}

function Get-WtInfraPortTip($Port) {
    if (-not $Port.Connected) { return "$($Port.Name) (미연결)" }
    $c = $Port.Cable
    $tip = "$($Port.Name) ($($Port.Use)) -> $($c.PeerDevName) $($c.PeerPort)"
    if ($c.Label) { $tip += " [$($c.Label)]" }
    $tip
}

$script:onPortPick = { param($s, $e) Switch-WtInfraFaceSelection $s.Tag.State $s.Tag.Port }

function New-WtInfraPortButton {
    param(
        [Parameter(Mandatory)]$Port,
        [string]$Text = '',
        [double]$Width = 0,
        [double]$Height = 20,
        $FaceState = $null
    )
    $btn = [Windows.Controls.Button]::new()
    Set-WtStyle $btn 'Diagram.Button'
    if ($Width) { $btn.Width = $Width }
    $btn.Height = $Height
    $btn.ToolTip = Get-WtInfraPortTip $Port
    [Windows.Automation.AutomationProperties]::SetName($btn, $btn.ToolTip)

    $live = $Port.Connected -and $Port.UseBrushKey
    $ink = New-WtInfraInk $Text 11 $(if ($live) { 'B.OnAccent' } else { 'Diagram.SubText' }) -Strong:$live -Mono
    $ink.HorizontalAlignment = 'Center'; $ink.TextTrimming = 'None'
    $bd = New-WtInfraPlate 'Diagram.Paper' 'Diagram.Line' $ink 3
    Set-WtInfraPortVisual $bd $Port.Connected $Port.UseBrushKey ($FaceState -and $FaceState.SelectedPort -ieq $Port.Name)
    $btn.Content = $bd

    if ($FaceState) {
        $FaceState.PortNodes[$Port.Name.ToLowerInvariant()] = @{ Border = $bd; Connected = $Port.Connected; BrushKey = $Port.UseBrushKey; Name = $Port.Name }
        $btn.Tag = @{ State = $FaceState; Port = $Port.Name }
        $btn.Add_Click($script:onPortPick)
    }
    $btn
}

# ---- 1. 장비 전면도 / 후면도 화면 (실물 섀시 구획 + 부분 포트 선택 갱신)
function Update-WtInfraFaceSelection($FaceState, [string]$PortName) {
    $prev = [string]$FaceState.SelectedPort
    if ($prev) {
        $prevK = $prev.ToLowerInvariant()
        if ($FaceState.PortNodes.ContainsKey($prevK)) {
            $pn = $FaceState.PortNodes[$prevK]
            Set-WtInfraPortVisual $pn.Border $pn.Connected $pn.BrushKey $false
        }
        if ($FaceState.RowMarks.ContainsKey($prevK)) { Set-WtInfraRowMark $FaceState.RowMarks[$prevK] $false }
    }
    $FaceState.SelectedPort = $PortName
    if ($FaceState.Callbacks.OnRememberPort) { & $FaceState.Callbacks.OnRememberPort $PortName }

    if ($PortName) {
        $newK = $PortName.ToLowerInvariant()
        if ($FaceState.PortNodes.ContainsKey($newK)) {
            $pn2 = $FaceState.PortNodes[$newK]
            Set-WtInfraPortVisual $pn2.Border $pn2.Connected $pn2.BrushKey $true
        }
        if ($FaceState.RowMarks.ContainsKey($newK)) { Set-WtInfraRowMark $FaceState.RowMarks[$newK] $true }
    }
}

function Set-WtInfraRowMark($RowLine, [bool]$On) {
    if (-not $On) {
        $RowLine.ClearValue([Windows.Controls.Border]::BackgroundProperty); $RowLine.Child = $null
        return
    }
    Set-WtResource $RowLine 'Background' 'B.Bg.Selected'
    $bar = New-WtInfraPlate 'B.Accent' 'B.Accent' $null 1.5 0
    $bar.Width = 3; $bar.Height = 16; $bar.HorizontalAlignment = 'Left'
    $RowLine.Child = $bar
}

function Switch-WtInfraFaceSelection($FaceState, [string]$PortName) {
    Update-WtInfraFaceSelection $FaceState $(if ($FaceState.SelectedPort -ieq $PortName) { '' } else { $PortName })
}

function New-WtInfraChassis($Body, [switch]$Rear) {
    $grid = [Windows.Controls.Grid]::new()
    foreach ($w in @([Windows.GridLength]::new(16), [Windows.GridLength]::new(1, 'Star'), [Windows.GridLength]::new(16))) {
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = $w
        $grid.ColumnDefinitions.Add($cd)
    }
    foreach ($side in 0, 2) {
        $holes = [Windows.Controls.Grid]::new()
        foreach ($at in 'Top', 'Bottom') {
            $hole = New-WtInfraPlate 'Diagram.Paper' 'Diagram.Line' $null 3
            $hole.Width = 6; $hole.Height = 6; $hole.VerticalAlignment = $at
            $hole.Margin = [Windows.Thickness]::new(0, 8, 0, 8)
            [void]$holes.Children.Add($hole)
        }
        $ear = New-WtInfraPlate 'Diagram.Disk' 'Diagram.Line' $holes 0
        $ear.CornerRadius = if ($side) { [Windows.CornerRadius]::new(0, 3, 3, 0) } else { [Windows.CornerRadius]::new(3, 0, 0, 3) }
        [Windows.Controls.Grid]::SetColumn($ear, $side)
        [void]$grid.Children.Add($ear)
    }
    $frame = New-WtInfraPlate $(if ($Rear) { 'Diagram.ChassisRear' } else { 'Diagram.Chassis' }) 'Diagram.Navy' $Body 0
    $frame.Padding = [Windows.Thickness]::new(8)
    [Windows.Controls.Grid]::SetColumn($frame, 1)
    [void]$grid.Children.Add($frame)
    Set-WtInfraArrowGroup $grid
    $grid
}

function New-WtInfraRearTile($Mod, $FaceState, [string]$StripPrefix = '') {
    $label = ([string]$Mod.Title -replace '\s*\(.*$', '' -replace '\s*내장 포트$', '').Trim()
    if ($StripPrefix -and $label.StartsWith($StripPrefix)) { $label = $label.Substring($StripPrefix.Length).Trim() }
    $part = switch ($Mod.Kind) {
        'slot' { [string]$Mod.Sub }
        'psu' { if ([string]$Mod.Title -match '\(([^)]*)\)') { $Matches[1] } }
        'locked' { 'CPU 증설 필요' }
        'empty' { '비어 있음' }
        default { if ([string]$Mod.Title -match '내장 포트') { '내장 포트' } }
    }
    $dock = [Windows.Controls.DockPanel]::new()
    if ($Mod.Ports.Count) {
        $wrap = [Windows.Controls.WrapPanel]::new()
        $wrap.VerticalAlignment = 'Center'
        foreach ($pt in $Mod.Ports) {
            $cell = [Windows.Controls.StackPanel]::new()
            $cell.Margin = [Windows.Thickness]::new(4, 0, 0, 0)
            $idle = if ($Mod.Kind -eq 'psu') { 'AC' } else { '' }
            [void]$cell.Children.Add((New-WtInfraPortButton -Port $pt -Text $(if ($pt.Connected) { [string]$pt.DrawNo } else { $idle }) -Width 36 -FaceState $FaceState))
            $nm = New-WtInfraInk $pt.Name 10 'Diagram.SubText' -Mono
            $nm.HorizontalAlignment = 'Center'
            [void]$cell.Children.Add($nm)
            [void]$wrap.Children.Add($cell)
        }
        [Windows.Controls.DockPanel]::SetDock($wrap, 'Right')
        [void]$dock.Children.Add($wrap)
    }
    $names = [Windows.Controls.StackPanel]::new()
    $names.VerticalAlignment = 'Center'
    [void]$names.Children.Add((New-WtInfraInk $label 11 $(if ($Mod.Kind -in 'empty', 'locked') { 'Diagram.SubText' } else { 'Diagram.Navy' }) -Strong:($Mod.Kind -notin 'empty', 'locked')))
    if ($part) { [void]$names.Children.Add((New-WtInfraInk $part 10 $(if ($Mod.Kind -eq 'locked') { 'Diagram.WarnFg' } else { 'Diagram.SubText' }))) }
    [void]$dock.Children.Add($names)

    $look = switch ($Mod.Kind) {
        'locked' { @('Diagram.WarnBg', 'Diagram.WarnFg') }
        'empty' { @('Diagram.Chassis', 'Diagram.MutedLine') }
        default { @('Diagram.Paper', 'Diagram.Line') }
    }
    $bd = New-WtInfraPlate $look[0] $look[1] $dock 3
    $bd.MinHeight = 44
    $bd.Padding = [Windows.Thickness]::new(8, 3, 6, 3)
    $bd.ToolTip = if ($Mod.Sub) { "$label - $($Mod.Sub)" } else { $label }
    $bd
}

function New-WtInfraRearRow([object[]]$Mods, $FaceState, [string]$StripPrefix = '') {
    $tiles = @(foreach ($m in $Mods) { New-WtInfraRearTile $m $FaceState $StripPrefix })
    New-WtInfraRow $tiles @(foreach ($m in $Mods) { 2.6 + $m.Ports.Count }) 6
}

function New-WtInfraRearBank([object[]]$Mods, $FaceState, [int]$Columns = 3) {
    $grid = [Windows.Controls.Primitives.UniformGrid]::new()
    $grid.Columns = [Math]::Max(1, [Math]::Min($Columns, $Mods.Count))
    $grid.Margin = [Windows.Thickness]::new(-3)
    foreach ($m in $Mods) {
        $tile = New-WtInfraRearTile $m $FaceState
        $tile.Margin = [Windows.Thickness]::new(3)
        [void]$grid.Children.Add($tile)
    }
    $grid
}

function Build-WtInfraRearChassis($Spec, $FaceState) {
    $rl = $Spec.RearLayout
    $body = New-WtStack Vertical 6
    $psu = @(if ($rl.PsuMod) { $rl.PsuMod })
    if ($rl.Kind -eq 'srv2u' -and $rl.Risers.Count -gt 0) {
        $boxes = @(foreach ($rg in $rl.Risers) {
            $col = New-WtStack Vertical 4
            [void](Add-WtChild $col (New-WtInfraInk $rg.Title 10))
            foreach ($sm in $rg.Slots) { [void](Add-WtChild $col (New-WtInfraRearTile $sm $FaceState)) }
            $box = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.MutedLine' $col 3
            $box.Padding = [Windows.Thickness]::new(6, 4, 6, 6)
            $box
        })
        [void](Add-WtChild $body (New-WtInfraRow $boxes @() 6))
        [void](Add-WtChild $body (New-WtInfraRearRow ($psu + @($rl.SystemMods)) $FaceState))
    } elseif ($rl.Kind -eq 'unity2u') {
        foreach ($sp in @(@('SP A', $rl.SpAMods), @('SP B', $rl.SpBMods))) {
            if (-not @($sp[1]).Count) { continue }
            $col = New-WtStack Vertical 4
            [void](Add-WtChild $col (New-WtInfraInk "$($sp[0]) 컨트롤러" 10))
            [void](Add-WtChild $col (New-WtInfraRearRow @($sp[1]) $FaceState $sp[0]))
            $box = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.MutedLine' $col 3
            $box.Padding = [Windows.Thickness]::new(6, 4, 6, 6)
            [void](Add-WtChild $body $box)
        }
        if ($psu.Count) { [void](Add-WtChild $body (New-WtInfraRearRow $psu $FaceState)) }
    } elseif ($rl.Kind -eq 'sw1u') {
        $fans = [Windows.Controls.StackPanel]::new(); $fans.Orientation = 'Horizontal'
        for ($fi = 1; $fi -le 4; $fi++) {
            $fanInk = New-WtInfraInk "FAN$fi" 10 'Diagram.SubText' -Mono
            $fanInk.HorizontalAlignment = 'Center'
            $fan = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.MutedLine' $fanInk 3
            $fan.Width = 44; $fan.MinHeight = 44; $fan.Margin = [Windows.Thickness]::new(0, 0, 4, 0)
            [void]$fans.Children.Add($fan)
        }
        $swDock = [Windows.Controls.DockPanel]::new()
        [Windows.Controls.DockPanel]::SetDock($fans, 'Left')
        [void]$swDock.Children.Add($fans)
        $mods = @($rl.SystemMods) + $psu
        if ($mods.Count) { [void]$swDock.Children.Add((New-WtInfraRearRow $mods $FaceState)) }
        [void](Add-WtChild $body $swDock)
    } else {
        if (@($rl.SlotMods).Count) { [void](Add-WtChild $body (New-WtInfraRearBank @($rl.SlotMods) $FaceState)) }
        $sys = @($rl.SystemMods)
        $psuPorts = if ($psu.Count) { $psu[0].Ports.Count } else { 0 }
        if ($sys.Count -and $psuPorts -le 4) { [void](Add-WtChild $body (New-WtInfraRearRow ($psu + $sys) $FaceState)) }
        else {
            if ($sys.Count) { [void](Add-WtChild $body (New-WtInfraRearRow $sys $FaceState)) }
            if ($psu.Count) { [void](Add-WtChild $body (New-WtInfraRearRow $psu $FaceState)) }
        }
        if (-not $body.Children.Count) { [void](Add-WtChild $body (New-WtInfraInk '후면 모듈 정보가 없습니다.' 11)) }
    }
    New-WtInfraChassis $body -Rear
}

function New-WtInfraFrontBays($Spec) {
    $cols = [Math]::Max(1, $Spec.FrontBayCols)
    $outer = New-WtStack Vertical 4
    for ($ri = 0; $ri -lt [Math]::Max(1, $Spec.FrontBayRows); $ri++) {
        $grid = [Windows.Controls.Grid]::new()
        for ($ci = 0; $ci -lt $cols; $ci++) { $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new()) }
        foreach ($i in 0, 1) {
            $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto
            $grid.RowDefinitions.Add($rd)
        }
        foreach ($b in @($Spec.FrontBays | Where-Object { $_.Row -eq $ri })) {
            $st = [Windows.Controls.StackPanel]::new(); $st.VerticalAlignment = 'Center'
            $lines = @(New-WtInfraInk ([string]$b.No) 10 'Diagram.SubText' -Mono)
            if ($b.Filled) { $lines += New-WtInfraInk $b.ShortCap 11 'Diagram.Ink' -Strong }
            if ($b.IsSpare) { $lines += New-WtInfraInk '스페어' 10 'Diagram.Navy' -Strong }
            foreach ($ln in $lines) { $ln.HorizontalAlignment = 'Center'; [void]$st.Children.Add($ln) }
            $look = if (-not $b.Filled) { @('Diagram.Paper', 'Diagram.MutedLine') } elseif ($b.IsSpare) { @('Diagram.TapeBg', 'Diagram.TapeBorder') } else { @('Diagram.Disk', 'Diagram.Line') }
            $tile = New-WtInfraPlate $look[0] $look[1] $st 2
            $tile.Height = 56
            $tile.Margin = [Windows.Thickness]::new(4)
            $tile.ToolTip = if ($b.Filled) { "Bay $($b.No): $($b.PartName)$(if ($b.IsSpare) { ' (스페어)' })" } else { "Bay $($b.No): 빈 베이" }
            [Windows.Controls.Grid]::SetColumn($tile, $b.Col)
            [void]$grid.Children.Add($tile)
        }
        foreach ($rg in @($Spec.FrontRaidGroups | Where-Object { $_.Row -eq $ri })) {
            $span = $rg.EndCol - $rg.StartCol + 1
            $ring = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.Navy' $null 4 2
            $ring.Background = $null
            $ring.Margin = [Windows.Thickness]::new(1); $ring.IsHitTestVisible = $false
            $tag = [Windows.Controls.StackPanel]::new()
            $detail = (@($rg.Level, $rg.Size) | Where-Object { $_ }) -join ', '
            $tag.Children.Add((New-WtInfraInk $rg.Name 11 'Diagram.Navy' -Strong)) | Out-Null
            if ($detail) { [void]$tag.Children.Add((New-WtInfraInk $detail 10 'Diagram.Navy')) }
            foreach ($ln in $tag.Children) { $ln.TextWrapping = 'Wrap'; $ln.TextAlignment = 'Center' }
            $tag.Margin = [Windows.Thickness]::new(0, 2, 0, 0)
            [Windows.Controls.Grid]::SetRow($tag, 1)
            foreach ($el in $ring, $tag) {
                [Windows.Controls.Grid]::SetColumn($el, $rg.StartCol); [Windows.Controls.Grid]::SetColumnSpan($el, $span)
                [void]$grid.Children.Add($el)
            }
        }
        [void](Add-WtChild $outer $grid)
    }
    $wrap = New-WtInfraRow @($outer, [Windows.Controls.Border]::new()) @(1000, 1) 0
    $wrap.ColumnDefinitions[0].MaxWidth = $cols * 76
    $wrap
}

function New-WtInfraFrontPorts([object[]]$Ports, [int]$GroupSize, $FaceState, [switch]$Outlets) {
    $grid = [Windows.Controls.Grid]::new()
    $perRow = if ($Outlets) { 12 } else { [int][Math]::Ceiling($Ports.Count / 2.0) }
    $colAt = [Collections.Generic.List[int]]::new()
    for ($ci = 0; $ci -lt $perRow; $ci++) {
        if ($ci -and $GroupSize -and -not (($ci * 2) % $GroupSize)) {
            $gc = [Windows.Controls.ColumnDefinition]::new(); $gc.Width = [Windows.GridLength]::new(8)
            $grid.ColumnDefinitions.Add($gc)
        }
        $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
        $colAt.Add($grid.ColumnDefinitions.Count - 1)
    }
    $rowCnt = if ($Outlets) { [int][Math]::Ceiling($Ports.Count / [double]$perRow) } else { 2 }
    for ($ri = 0; $ri -lt $rowCnt; $ri++) {
        $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto
        $grid.RowDefinitions.Add($rd)
    }
    for ($i = 0; $i -lt $Ports.Count; $i++) {
        $pb = New-WtInfraPortButton -Port $Ports[$i] -Text $(if ($Outlets) { $Ports[$i].Name } else { [string]$Ports[$i].DrawNo }) -Height 24 -FaceState $FaceState
        $pb.Margin = [Windows.Thickness]::new(1.5)
        $rowNo = if ($Outlets) { [int][Math]::Floor($i / $perRow) } else { $i % 2 }
        $colNo = if ($Outlets) { $i % $perRow } else { [int][Math]::Floor($i / 2) }
        [Windows.Controls.Grid]::SetRow($pb, $rowNo)
        [Windows.Controls.Grid]::SetColumn($pb, $colAt[$colNo])
        [void]$grid.Children.Add($pb)
    }
    $grid
}

function Build-WtInfraFaceView {
    param(
        [Parameter(Mandatory)]$Context,
        $Hw,
        [string]$SelectedPort = '',
        [hashtable]$Callbacks = @{}
    )
    if (-not $Hw) {
        $page = New-WtInfraPage -Title '전면/후면' -Fill -UnderTabs
        [void]$page.Panel.Children.Add((New-WtEmptyState '왼쪽 목록에서 장비를 고르세요.' @()).Root)
        return @{ Root = $page.Root }
    }

    $spec = Get-WtInfraHwLayoutSpec $Context $Hw
    $faceState = @{ Context = $Context; HwId = $spec.Id; SelectedPort = $SelectedPort; Callbacks = $Callbacks; PortNodes = @{}; RowMarks = @{} }

    $jumps = @(foreach ($j in @(@('HW 상세', 'OnJumpHw'), @('선번장', 'OnJumpCables'))) {
        $jb = New-WtButton $j[0]
        Set-WtInfraCallback $jb $Callbacks $j[1] $spec.Id
        $jb
    })
    $sub = (@($spec.Category, $(if ($spec.SizeU -gt 0) { "$($spec.SizeU)U" }), $spec.ModelLabel) | Where-Object { $_ }) -join ', '
    $page = New-WtInfraPage -Title $spec.Name -Crumbs @(Get-WtInfraHwCrumbs $Context $Hw $Callbacks) -Sub $sub -Actions $jumps -UnderTabs `
        -Badges @(New-WtInfraStatusBadge $Context ([string](Get-WtField $Hw 'statusId')))
    $panel = $page.Panel

    $front = switch ($spec.FrontKind) {
        'bays' { New-WtInfraFrontBays $spec }
        'switch' { New-WtInfraFrontPorts @($spec.FrontSwitch.Ports) ([Math]::Max(4, [int]$spec.FrontSwitch.GroupSize)) $faceState }
        'pdu' { New-WtInfraFrontPorts @($spec.FrontOutlets) 0 $faceState -Outlets }
        default { New-WtInfraInk $(if ($spec.ModelLabel) { "$($spec.ModelLabel) (베이 정보 없음)" } else { '베이 정보 없음' }) 11 }
    }
    $portsInFront = $spec.FrontKind -in 'switch', 'pdu'
    $legend = New-WtInfraLegendBar $spec.PortRows
    [void](Add-WtInfraSection $panel '전면' @(if ($portsInFront) { $legend }) (New-WtInfraChassis $front))
    if ($spec.FrontKind -ne 'pdu' -or @($spec.RearModules).Count) {
        [void](Add-WtInfraSection $panel '후면' @(if (-not $portsInFront) { $legend }) (Build-WtInfraRearChassis $spec $faceState))
    }

    if (-not $spec.PortRows.Count) {
        [void](Add-WtInfraSection $panel '포트 연결표' @() (New-WtText '연결된 케이블이 없습니다.' 'T.Sub'))
        return @{ Root = $page.Root }
    }
    $faces = @($spec.PortRows | ForEach-Object { $_.Face } | Select-Object -Unique)
    $tableRows = [Collections.Generic.List[object]]::new()
    $rowPorts = @{}
    foreach ($face in $faces) {
        $onFace = @($spec.PortRows | Where-Object { $_.Face -ceq $face })
        if ($faces.Count -gt 1) { $tableRows.Add(@{ Group = $face; Right = "$($onFace.Count)건" }) }
        foreach ($pr in $onFace) {
            $cb = $pr.Cable
            $own = New-WtInfraLinkButton $pr.PortName
            Set-WtResource $own 'FontFamily' 'Font.Mono'; Set-WtResource $own 'Foreground' 'B.Text.Primary'
            $own.ToolTip = '도면에서 강조'
            $own.Tag = @{ State = $faceState; Port = $pr.PortName }
            $own.Add_Click($script:onPortPick)
            $peer = New-WtInfraLinkButton "$($cb.PeerDevName) / $($cb.PeerPort)"
            if ($cb.PeerDevId) { Set-WtInfraCallback $peer $Callbacks 'OnJumpFace' @($cb.PeerDevId, $cb.PeerPort) }
            $rowPorts[$tableRows.Count] = $pr.PortName.ToLowerInvariant()
            $tableRows.Add(@((New-WtInfraDrawNoBadge $pr.DrawNo $pr.UseBrushKey), $own, (New-WtInfraUseMark $pr.Use), $peer, (New-WtInfraTapeBadge $cb.Label), [string]$cb.Media))
        }
    }
    $table = New-WtInfraTable -Columns @(
        @{ Header = '번호'; Width = 56 }
        @{ Header = '포트'; Width = 112 }
        @{ Header = '용도'; Width = 112 }
        @{ Header = '연결 상대'; Width = '*'; MinWidth = 160 }
        @{ Header = '케이블 라벨'; Width = 128 }
        @{ Header = '매체'; Width = 128; Sub = $true }
    ) -Rows $tableRows.ToArray()
    foreach ($ri in $rowPorts.Keys) { $faceState.RowMarks[$rowPorts[$ri]] = $table.Tag[$ri] }
    [void](Add-WtInfraSection $panel '포트 연결표' @() $table -Count "$($spec.PortRows.Count)건")

    if ($SelectedPort) { Update-WtInfraFaceSelection $faceState $SelectedPort }
    @{ Root = $page.Root }
}

# ---- 2. 랙 실장도 화면 (추가 설정 없는 자동 파생 조회 뷰)
function New-WtInfraRackCabinetControl {
    param(
        [Parameter(Mandatory)]$Layout,
        [Parameter(Mandatory)][ValidateSet('front', 'rear')][string]$ViewSide,
        [bool]$InfraOnlyHi = $false,
        $Callbacks = @{}
    )
    $uPx = 22.0; $railW = 28.0; $totalH = $Layout.TotalU * $uPx
    $devs = if ($ViewSide -eq 'front') { $Layout.FrontDevices } else { $Layout.RearDevices }
    $place = { param($el, [double]$left, [double]$top, [double]$right) $el.VerticalAlignment = 'Top'; $el.Margin = [Windows.Thickness]::new($left, $top, $right, 0) }

    $body = [Windows.Controls.Grid]::new()
    $body.Height = $totalH
    foreach ($side in 'Left', 'Right') {
        $rail = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.Line' $null 0 0
        $rail.HorizontalAlignment = $side
        $rail.Width = if ($side -eq 'Left') { $railW } else { 10 }
        $rail.BorderThickness = if ($side -eq 'Left') { [Windows.Thickness]::new(0, 0, 1, 0) } else { [Windows.Thickness]::new(1, 0, 0, 0) }
        [void]$body.Children.Add($rail)
    }
    $gridLines = [Windows.Controls.Border]::new()
    $gridLines.IsHitTestVisible = $false
    Set-WtResource $gridLines 'Background' 'Diagram.RackGridLines'
    [void]$body.Children.Add($gridLines)
    $uInk = New-WtInfraInk ((@($Layout.TotalU..1) -join "`n")) 10 'Diagram.SubText' -Mono
    $uInk.LineHeight = $uPx; $uInk.LineStackingStrategy = 'BlockLineHeight'; $uInk.TextAlignment = 'Center'
    $uInk.Width = $railW; $uInk.HorizontalAlignment = 'Left'
    & $place $uInk 0 0 0
    [void]$body.Children.Add($uInk)

    foreach ($d in $devs) {
        if ($d.UStart -lt 1 -or $d.UEnd -gt $Layout.TotalU) { continue }
        $isWarn = ($d.HasOverlap -or $d.OutOfRange)
        $btn = [Windows.Controls.Button]::new()
        $btn.Height = [Math]::Max(18.0, $d.SizeU * $uPx - 2)
        Set-WtStyle $btn 'Diagram.Button'
        [Windows.Automation.AutomationProperties]::SetName($btn, "$($d.Name) U$($d.UStart)")
        if ($InfraOnlyHi -and $d.IsOtherTeam) { $btn.Opacity = 0.32 }
        $tipLines = @(
            "$($d.Name) ($($d.Category))"
            "위치: U$($d.UStart)~U$($d.UEnd) ($($d.SizeU)U, $($d.MountSide))"
            if ($d.ModelLabel) { "모델: $($d.ModelLabel)" }
            if ($d.OwnerName) { "관리 주체: $($d.OwnerName)" }
            "적용 전력: $('{0:N0}' -f $d.Power.EffectiveW) W"
            if ($d.HasOverlap) { '같은 면에서 U 위치가 겹칩니다.' }
        )
        $btn.ToolTip = ($tipLines -join "`n")

        $dock = [Windows.Controls.DockPanel]::new()
        $tall = $d.SizeU -ge 4
        $dock.Margin = [Windows.Thickness]::new(8, $(if ($tall) { 6 } else { 0 }), 8, 0)
        $dock.VerticalAlignment = if ($tall) { 'Top' } else { 'Center' }
        $side = New-WtInfraInk $(if ($d.SizeU -ge 2) { "$($d.SizeU)U, $('{0:N0}' -f $d.Power.EffectiveW) W" } else { "$($d.SizeU)U" }) 10 $(if ($isWarn) { 'Diagram.WarnFg' } else { 'Diagram.SubText' })
        $side.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        [Windows.Controls.DockPanel]::SetDock($side, 'Right'); [void]$dock.Children.Add($side)
        $names = [Windows.Controls.StackPanel]::new(); $names.VerticalAlignment = 'Center'
        [void]$names.Children.Add((New-WtInfraInk $(if ($d.HasOverlap) { "[겹침] $($d.Name)" } else { $d.Name }) 11 $(if ($isWarn) { 'Diagram.WarnFg' } else { 'Diagram.Ink' }) -Strong))
        $detail = (@($d.ModelLabel, $(if ($d.IsOtherTeam) { $d.OwnerName })) | Where-Object { $_ }) -join ' / '
        if ($d.SizeU -ge 2 -and $detail) { [void]$names.Children.Add((New-WtInfraInk $detail 10)) }
        [void]$dock.Children.Add($names)

        $dashed = $d.IsOtherTeam -and -not $isWarn
        $plate = if ($isWarn) { New-WtInfraPlate 'Diagram.WarnBg' 'Diagram.WarnFg' $dock 2 } else { New-WtInfraPlate $d.Style.FillKey $d.Style.StrokeKey $dock 2 $(if ($dashed) { 0 } else { 1 }) }
        if ($dashed) {
            $dash = [Windows.Shapes.Rectangle]::new()
            $dash.RadiusX = 2; $dash.RadiusY = 2; $dash.IsHitTestVisible = $false
            $dash.StrokeDashArray = [Windows.Media.DoubleCollection]::new([double[]]@(4.0, 3.0))
            Set-WtResource $dash 'Stroke' $d.Style.StrokeKey
            $stackEl = [Windows.Controls.Grid]::new()
            [void]$stackEl.Children.Add($plate); [void]$stackEl.Children.Add($dash)
            $btn.Content = $stackEl
        } else { $btn.Content = $plate }
        Set-WtInfraCallback $btn $Callbacks 'OnJumpFace' @($d.Id, '')
        & $place $btn ($railW + 3) (($Layout.TotalU - $d.UEnd) * $uPx + 1) 13
        [void]$body.Children.Add($btn)
    }

    $caption = New-WtInfraInk $(if ($ViewSide -eq 'front') { '전면' } else { '후면' }) 12 'B.OnAccent' -Strong
    $caption.HorizontalAlignment = 'Center'
    $head = New-WtInfraPlate 'Diagram.Navy' 'Diagram.Navy' $caption 0 0
    $head.Height = 24
    Set-WtInfraArrowGroup $body
    $stack = [Windows.Controls.StackPanel]::new()
    [void]$stack.Children.Add($head); [void]$stack.Children.Add($body)
    New-WtInfraPlate 'Diagram.Paper' 'Diagram.Navy' $stack 0 1
}

function New-WtInfraPduRailColumn([object[]]$Pdus, [string]$SideLabel, [int]$TotalU, $Callbacks) {
    $row = New-WtStack Horizontal 4
    foreach ($p in $Pdus) {
        $feed = ([string]$p.Feed -replace '계통$', '').Trim()
        $col = New-WtStack Vertical 8
        $col.HorizontalAlignment = 'Center'; $col.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
        if ($feed) {
            $feedInk = New-WtInfraInk $(if ($feed.Length -gt 2) { $feed.Substring(0, 2) } else { $feed }) 10 'B.OnAccent' -Strong
            $feedInk.HorizontalAlignment = 'Center'
            $tag = New-WtInfraPlate 'Diagram.Use.Con' 'Diagram.Use.Con' $feedInk 2 0
            $tag.Width = 20; $tag.Height = 16
            [void](Add-WtChild $col $tag)
        }
        $name = New-WtInfraInk $p.Name 11 'Diagram.Ink' -Strong
        $name.TextTrimming = 'None'
        $name.LayoutTransform = [Windows.Media.RotateTransform]::new(-90)
        [void](Add-WtChild $col $name)
        $btn = [Windows.Controls.Button]::new()
        $btn.Width = 26; $btn.Height = $TotalU * 22.0 + 26
        Set-WtStyle $btn 'Diagram.Button'
        [Windows.Automation.AutomationProperties]::SetName($btn, "$($p.Name) $SideLabel")
        $btn.ToolTip = (@($p.Name, $SideLabel, $p.Feed, $p.ModelLabel) | Where-Object { $_ }) -join ', '
        $btn.Content = New-WtInfraPlate 'Diagram.Chassis' 'Diagram.Line' $col 2
        Set-WtInfraCallback $btn $Callbacks 'OnJumpFace' @($p.Id, '')
        [void](Add-WtChild $row $btn)
    }
    $row
}

function New-WtInfraJumpFaceLink($Device, $Callbacks) {
    $lnk = New-WtInfraLinkButton $Device.Name
    Set-WtInfraCallback $lnk $Callbacks 'OnJumpFace' @($Device.Id, '')
    $lnk
}

function Build-WtInfraRackView {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$RackId = '',
        [string]$Side = 'both',
        [bool]$InfraOnlyHi = $false,
        [hashtable]$Callbacks = @{}
    )
    if (-not $RackId -and @($Context.Lookups.racks).Count -gt 0) { $RackId = [string]$Context.Lookups.racks[0].id }
    if (-not $RackId) {
        $page = New-WtInfraPage -Title '랙 실장도' -Fill -UnderTabs
        [void]$page.Panel.Children.Add((New-WtEmptyState '등록된 랙이 없습니다. 상면도에서 랙을 만드세요.' @()).Root)
        return @{ Root = $page.Root }
    }

    $rl = Get-WtInfraRackLayout $Context $RackId
    $floorBtn = New-WtButton '상면도'
    if ($rl.LocationId) { Set-WtInfraCallback $floorBtn $Callbacks 'OnJumpFloor' $rl.LocationId } else { $floorBtn.IsEnabled = $false; $floorBtn.ToolTip = '랙의 위치가 정해지지 않았습니다.' }
    $crumbs = @(if ($rl.LocationName) { @{ Text = $rl.LocationName; Cb = $Callbacks; Name = 'OnJumpFloor'; Arg = $rl.LocationId } })
    $page = New-WtInfraPage -Title $rl.RackName -Crumbs $crumbs -Sub "랙, $($rl.TotalU)U" -Actions @($floorBtn) -UnderTabs
    $panel = $page.Panel

    $pduCnt = $rl.LeftPdus.Count + $rl.RightPdus.Count
    [void]$panel.Children.Add((New-WtInfraFactStrip @(
        @{ Label = '사용 U'; Value = "$($rl.UsedU) / $($rl.TotalU)"; Percent = $rl.UsedPct; Plain = $true; Note = "빈 자리 $($rl.TotalU - $rl.UsedU)U" }
        @{ Label = '적용 전력'; Value = "$($rl.TotalKw) kW"; Note = "DC $('{0:N0}' -f $rl.TotalDcW) W" }
        @{ Label = '실장 장비'; Value = "$($rl.AllUDevices.Count)대"; Note = "인프라 $($rl.InfraCount), 타팀 $($rl.OtherCount)" }
        @{ Label = '0U PDU'; Value = "$($pduCnt)대"; Note = $(if ($pduCnt) { "좌 $($rl.LeftPdus.Count), 우 $($rl.RightPdus.Count)" }) }
    )))
    if ($rl.Warnings.Count) {
        $warn = New-WtInfraBanner ($rl.Warnings -join "`n") 'warn'
        $warn.Root.Margin = [Windows.Thickness]::new(12, 0, 12, 12)
        [void]$panel.Children.Add($warn.Root)
    }

    $hiCheck = [Windows.Controls.CheckBox]::new()
    Set-WtStyle $hiCheck 'Check'
    $hiCheck.Content = '인프라팀 장비 강조'; $hiCheck.IsChecked = $InfraOnlyHi
    $hiCheck.Margin = [Windows.Thickness]::new(0, 0, 12, 0)
    $hiCheck.Tag = $Callbacks
    $hiCheck.Add_Checked({ param($s, $e) if ($s.Tag.OnToggleInfraOnly) { & $s.Tag.OnToggleInfraOnly $true } })
    $hiCheck.Add_Unchecked({ param($s, $e) if ($s.Tag.OnToggleInfraOnly) { & $s.Tag.OnToggleInfraOnly $false } })
    $sideSeg = New-WtInfraSwitch @(@('front', '전면'), @('rear', '후면'), @('both', '양면')) $Side 'infra-rack-side' $Callbacks.OnChangeSide
    $sideSeg.Margin = [Windows.Thickness]::new(0, 0, 12, 0)

    $elev = [Windows.Controls.DockPanel]::new()
    foreach ($edge in @(@('Left', $rl.LeftPdus, '0U 좌'), @('Right', $rl.RightPdus, '0U 우'))) {
        if (-not $edge[1].Count) { continue }
        $rail = New-WtInfraPduRailColumn $edge[1] $edge[2] $rl.TotalU $Callbacks
        $rail.Margin = if ($edge[0] -eq 'Left') { [Windows.Thickness]::new(0, 0, 8, 0) } else { [Windows.Thickness]::new(8, 0, 0, 0) }
        [Windows.Controls.DockPanel]::SetDock($rail, $edge[0])
        [void]$elev.Children.Add($rail)
    }
    $cabs = @(foreach ($vs in 'front', 'rear') { if ($Side -in $vs, 'both') { New-WtInfraRackCabinetControl -Layout $rl -ViewSide $vs -InfraOnlyHi $InfraOnlyHi -Callbacks $Callbacks } })
    $cabRow = New-WtInfraRow $cabs @() 16
    if ($cabs.Count -eq 1) { $cabRow.MaxWidth = 560 }
    [void]$elev.Children.Add($cabRow)
    $legend = [Windows.Controls.WrapPanel]::new()
    foreach ($cat in @($rl.AllUDevices | ForEach-Object { $_.Category } | Select-Object -Unique)) {
        $style = Get-WtInfraCategoryStyle $cat $false
        $item = New-WtStack Horizontal 6
        $item.Margin = [Windows.Thickness]::new(0, 0, 16, 0)
        $sw = New-WtInfraPlate $style.FillKey $style.StrokeKey $null 2
        $sw.Width = 12; $sw.Height = 12; $sw.VerticalAlignment = 'Center'
        [void](Add-WtChild $item $sw)
        [void](Add-WtChild $item (New-WtText $cat 'T.Sub'))
        [void]$legend.Children.Add($item)
    }
    if ($rl.OtherCount) { [void]$legend.Children.Add((New-WtText '점선: 타팀 장비' 'T.Sub')) }
    [void](Add-WtInfraSection $panel '실장도' @($hiCheck, $sideSeg) @($elev, $legend))

    if ($rl.AllUDevices.Count) {
        $devRows = @(foreach ($d in $rl.AllUDevices) {
            $spot = if ($d.SizeU -gt 1) { "U$($d.UStart)-$($d.UEnd)" } else { "U$($d.UStart)" }
            if ($d.HasOverlap -or $d.OutOfRange) {
                $mark = New-WtStack Horizontal 6
                [void](Add-WtChild $mark (New-WtText $spot 'T.Body'))
                [void](Add-WtChild $mark (New-WtInfraBadge $(if ($d.HasOverlap) { '겹침' } else { '초과' }) 'err'))
                $spot = $mark
            }
            , @($spot, (New-WtInfraJumpFaceLink $d $Callbacks), $d.ModelLabel, $d.MountSide, $d.OwnerName, "$('{0:N0}' -f $d.Power.EffectiveW) W")
        })
        [void](Add-WtInfraSection $panel '실장 장비' @() (New-WtInfraTable -Columns @(
            @{ Header = 'U'; Width = 104 }
            @{ Header = '장비명'; Width = '*'; MinWidth = 132 }
            @{ Header = '모델'; Width = '1.4*'; MinWidth = 160; Sub = $true }
            @{ Header = '실장 면'; Width = 92 }
            @{ Header = '관리 주체'; Width = 92 }
            @{ Header = '적용 전력'; Width = 88; Align = 'Right' }
        ) -Rows $devRows) -Count "$($rl.AllUDevices.Count)대")
    }

    $extraDevs = @($rl.LeftPdus) + @($rl.RightPdus) + @($rl.ShelfDevices) + @($rl.FloorDevices)
    if ($extraDevs.Count) {
        $exRows = @(foreach ($ed in $extraDevs) { , @($ed.MountSide, (New-WtInfraJumpFaceLink $ed $Callbacks), $ed.ModelLabel, $ed.Category, $(if ($ed.Feed) { $ed.Feed } else { $ed.OwnerName })) })
        [void](Add-WtInfraSection $panel '0U PDU, 선반, 바닥 장비' @() (New-WtInfraTable -Columns @(
            @{ Header = '배치'; Width = 104 }
            @{ Header = '장비명'; Width = '*'; MinWidth = 132 }
            @{ Header = '모델'; Width = '1.4*'; MinWidth = 160; Sub = $true }
            @{ Header = '분류'; Width = 136 }
            @{ Header = '계통, 주체'; Width = 136 }
        ) -Rows $exRows) -Count "$($extraDevs.Count)대")
    }
    @{ Root = $page.Root }
}

# ---- 3. 60x60cm 엑세스 플로어 상면도 화면 (DrawingBrush 1-Element 격자 + 우클릭 메뉴 + 부분 갱신)
function Find-WtInfraFreeFloorTile($Plan, [int]$W = 1, [int]$H = 2) {
    $cols = [Math]::Max(4, [int](Get-WtField $Plan 'cols'))
    $rows = [Math]::Max(4, [int](Get-WtField $Plan 'rows'))
    for ($ry = 0; $ry -le ($rows - $H); $ry++) {
        for ($rx = 0; $rx -le ($cols - $W); $rx++) {
            $chk = Test-WtInfraFloorPlacement -Plan $Plan -X $rx -Y $ry -W $W -H $H
            if ($chk.Ok) { return @{ X = $rx; Y = $ry } }
        }
    }
    @{ X = 0; Y = 0 }
}

function Get-WtInfraFloorStartTile($Plan, [int]$X, [int]$Y, [int]$W, [int]$H) {
    if ($X -ge 0 -and $Y -ge 0) { return @{ X = $X; Y = $Y } }
    Find-WtInfraFreeFloorTile $Plan $W $H
}

function Show-WtInfraFloorFormModal($Context, [string]$LocationId, $Plan, [string]$Title, [string]$Accept, [object[]]$Pairs, $Fields, $Start, [int]$W, [int]$H, [scriptblock]$OnOk, [scriptblock]$OnSaved) {
    $modal = New-WtModal $Title
    foreach ($p in @(@('X', ($Start.X + 1)), @('Y', ($Start.Y + 1)), @('W', $W), @('H', $H))) { $Fields[$p[0]] = New-WtInfraTextBox ([string]$p[1]) }
    [void](Add-WtChild $modal.Body (New-WtInfraKvGrid (@($Pairs) + @(
        @{ Label = '시작 열'; Control = $Fields.X }; @{ Label = '시작 행'; Control = $Fields.Y }
        @{ Label = '가로 (타일)'; Control = $Fields.W }; @{ Label = '세로 (타일)'; Control = $Fields.H }
    )) 2))
    $Fields.Ctx = $Context; $Fields.LocId = $LocationId; $Fields.Plan = $Plan; $Fields.Modal = $modal; $Fields.OnSaved = $OnSaved
    Add-WtInfraModalButtons $modal $Accept $OnOk $Fields
    $first = $Pairs[0].Control
    if ($first -is [Windows.Controls.Panel]) { $first = $first.Children[0] }
    Set-WtInfraFirstFocus $modal.Window $first
    [void]$modal.Window.ShowDialog()
}

function Read-WtInfraFloorRect($T, [int]$DefW, [int]$DefH) {
    $px = 1; $py = 1; $pw = $DefW; $ph = $DefH
    [void][int]::TryParse($T.X.Text.Trim(), [ref]$px); [void][int]::TryParse($T.Y.Text.Trim(), [ref]$py)
    [void][int]::TryParse($T.W.Text.Trim(), [ref]$pw); [void][int]::TryParse($T.H.Text.Trim(), [ref]$ph)
    @{ X = $px - 1; Y = $py - 1; W = $pw; H = $ph }
}

function Set-WtInfraModalError($Modal, [string]$Text) {
    $Modal.Error.Text = $Text
    $Modal.Error.Visibility = 'Visible'
}

function Show-WtInfraFloorNewRackModal($Context, [string]$LocationId, $Plan, [scriptblock]$OnSaved, [int]$X = -1, [int]$Y = -1) {
    $f = @{ Name = New-WtInfraTextBox ''; U = New-WtInfraTextBox '42'; Face = New-WtInfraComboBox (Get-WtInfraConstants).FloorFacings 'N' }
    Show-WtInfraFloorFormModal $Context $LocationId $Plan '새 랙' '만들기' @(
        @{ Label = '랙 이름'; Control = $f.Name }; @{ Label = '랙 크기 (U)'; Control = $f.U }
        @{ Label = '전면 방향'; Control = $f.Face }; @{ Label = '타일 하나'; Value = '60 x 60 cm' }
    ) $f (Get-WtInfraFloorStartTile $Plan $X $Y 1 2) 1 2 {
        param($s, $e)
        $t = $s.Tag
        $rName = $t.Name.Text.Trim()
        if (-not $rName) { Set-WtInfraModalError $t.Modal '랙 이름을 입력하세요.'; [void]$t.Name.Focus(); return }
        $tu = 42; [void][int]::TryParse($t.U.Text.Trim(), [ref]$tu); if ($tu -lt 1 -or $tu -gt 60) { $tu = 42 }
        $r = Read-WtInfraFloorRect $t 1 2
        $chk = Test-WtInfraFloorPlacement -Plan $t.Plan -X $r.X -Y $r.Y -W $r.W -H $r.H
        if (-not $chk.Ok) { Set-WtInfraModalError $t.Modal $chk.Message; return }
        try { $newRack = Add-WtInfraLookupItem -Context $t.Ctx -Table 'racks' -Name $rName -Extra @{ locationId = $t.LocId; totalU = $tu } }
        catch { Set-WtInfraModalError $t.Modal $_.Exception.Message; return }
        $t.Modal.Window.DialogResult = $true
        try { [void](Set-WtInfraFloorRackPlacement -Context $t.Ctx -LocationId $t.LocId -RackId ([string]$newRack.id) -X $r.X -Y $r.Y -W $r.W -H $r.H -Facing ([string]$t.Face.SelectedItem)) }
        catch { Show-WtMessage "랙은 만들었지만 배치하지 못했습니다: $($_.Exception.Message)`n미배치 랙 배치로 다시 놓으세요." '상면도' 'Warning' }
        if ($t.OnSaved) { & $t.OnSaved }
    } $OnSaved
}

function Show-WtInfraFloorPlaceRackModal($Context, [string]$LocationId, $Plan, [object[]]$UnplacedRacks, [string]$DefaultRackId = '', [scriptblock]$OnSaved = $null, [int]$X = -1, [int]$Y = -1) {
    $opts = @(foreach ($r in $UnplacedRacks) { [pscustomobject]@{ Value = [string]$r.id; Label = [string]$r.name; Sub = "$(if ([int](Get-WtField $r 'totalU') -gt 0) { "$($r.totalU)U" } else { '42U' })" } })
    $selVal = if ($DefaultRackId) { $DefaultRackId } elseif ($opts.Count) { [string]$opts[0].Value } else { '' }
    $f = @{ Rack = New-WtInfraSearchCombo -Options $opts -SelectedValue $selVal; Face = New-WtInfraComboBox (Get-WtInfraConstants).FloorFacings 'N' }
    Show-WtInfraFloorFormModal $Context $LocationId $Plan '미배치 랙 배치' '배치' @(
        @{ Label = '랙'; Control = $f.Rack.Root }; @{ Label = '전면 방향'; Control = $f.Face }
    ) $f (Get-WtInfraFloorStartTile $Plan $X $Y 1 2) 1 2 {
        param($s, $e)
        $t = $s.Tag
        $rkId = & $t.Rack.GetValue
        if (-not $rkId) { Set-WtInfraModalError $t.Modal '배치할 랙을 고르세요.'; return }
        $r = Read-WtInfraFloorRect $t 1 2
        try {
            [void](Set-WtInfraFloorRackPlacement -Context $t.Ctx -LocationId $t.LocId -RackId $rkId -X $r.X -Y $r.Y -W $r.W -H $r.H -Facing ([string]$t.Face.SelectedItem))
            $t.Modal.Window.DialogResult = $true
            if ($t.OnSaved) { & $t.OnSaved }
        } catch { Set-WtInfraModalError $t.Modal $_.Exception.Message }
    } $OnSaved
}

function Show-WtInfraFloorFacilityModal($Context, [string]$LocationId, $Plan, [scriptblock]$OnSaved, [int]$X = -1, [int]$Y = -1) {
    $types = (Get-WtInfraConstants).FacilityTypes
    $f = @{ Type = New-WtInfraComboBox $types $types[0]; Label = New-WtInfraTextBox '항온항습기-01' }
    Show-WtInfraFloorFormModal $Context $LocationId $Plan '설비 추가' '추가' @(
        @{ Label = '종류'; Control = $f.Type }; @{ Label = '표시 이름'; Control = $f.Label }
    ) $f (Get-WtInfraFloorStartTile $Plan $X $Y 2 2) 2 2 {
        param($s, $e)
        $t = $s.Tag
        $r = Read-WtInfraFloorRect $t 2 2
        try {
            [void](Add-WtInfraFloorFacility -Context $t.Ctx -LocationId $t.LocId -FacilityType ([string]$t.Type.SelectedItem) -Label $t.Label.Text.Trim() -X $r.X -Y $r.Y -W $r.W -H $r.H)
            $t.Modal.Window.DialogResult = $true
            if ($t.OnSaved) { & $t.OnSaved }
        } catch { Set-WtInfraModalError $t.Modal $_.Exception.Message }
    } $OnSaved
}

function Show-WtInfraFloorAisleModal($Context, [string]$LocationId, $Plan, [scriptblock]$OnSaved, [int]$X = -1, [int]$Y = -1) {
    $start = if ($X -ge 0 -and $Y -ge 0) { @{ X = $X; Y = $Y } } else { @{ X = 0; Y = 2 } }
    $f = @{ Kind = New-WtInfraComboBox @('냉기 통로', '열기 통로') '냉기 통로'; Label = New-WtInfraTextBox '냉기 통로 A' }
    Show-WtInfraFloorFormModal $Context $LocationId $Plan '통로 추가' '추가' @(
        @{ Label = '구분'; Control = $f.Kind }; @{ Label = '표시 이름'; Control = $f.Label }
    ) $f $start 6 2 {
        param($s, $e)
        $t = $s.Tag
        $r = Read-WtInfraFloorRect $t 6 2
        $kindVal = if ([string]$t.Kind.SelectedItem -eq '열기 통로') { 'hot' } else { 'cold' }
        try {
            [void](Add-WtInfraFloorAisle -Context $t.Ctx -LocationId $t.LocId -Kind $kindVal -Label $t.Label.Text.Trim() -X $r.X -Y $r.Y -W $r.W -H $r.H)
            $t.Modal.Window.DialogResult = $true
            if ($t.OnSaved) { & $t.OnSaved }
        } catch { Set-WtInfraModalError $t.Modal $_.Exception.Message }
    } $OnSaved
}

function Show-WtInfraFloorGridModal($Context, $Plan, [scriptblock]$OnSaved) {
    $modal = New-WtModal '상면도 격자 크기'
    $fCols = New-WtInfraTextBox ([string]$Plan.cols); $fRows = New-WtInfraTextBox ([string]$Plan.rows)
    [void](Add-WtChild $modal.Body (New-WtInfraKvGrid @(
        @{ Label = '가로 타일 수 (4~60)'; Control = $fCols }; @{ Label = '세로 타일 수 (4~60)'; Control = $fRows }
    ) 2))
    [void](Add-WtChild $modal.Body (New-WtText '타일 하나는 60 x 60 cm이고, 저장한 뒤에는 바꿀 수 없습니다.' 'T.Sub'))
    Add-WtInfraModalButtons $modal '적용' {
        param($s, $e)
        $t = $s.Tag
        $nc = 16; $nr = 12
        [void][int]::TryParse($t.Cols.Text.Trim(), [ref]$nc); [void][int]::TryParse($t.Rows.Text.Trim(), [ref]$nr)
        try {
            $cp = Copy-WtItem $t.Plan
            Set-WtField $cp 'cols' $nc; Set-WtField $cp 'rows' $nr
            [void](Save-WtInfraFloorPlan -Context $t.Ctx -Plan $cp)
            $t.Modal.Window.DialogResult = $true
            if ($t.OnSaved) { & $t.OnSaved }
        } catch { Set-WtInfraModalError $t.Modal $_.Exception.Message }
    } @{ Ctx = $Context; Plan = $Plan; Modal = $modal; OnSaved = $OnSaved; Cols = $fCols; Rows = $fRows }
    Set-WtInfraFirstFocus $modal.Window $fCols
    [void]$modal.Window.ShowDialog()
}

function Set-WtInfraFloorNodeVisual($NodeInfo, [bool]$Selected) {
    if ($NodeInfo.IsAisle) {
        $NodeInfo.StrokeEl.StrokeThickness = if ($Selected) { 2 } else { 1 }
        Set-WtResource $NodeInfo.StrokeEl 'Stroke' $(if ($Selected) { 'B.Accent' } else { $NodeInfo.BaseStroke })
    } else {
        $NodeInfo.BorderEl.BorderThickness = if ($Selected) { [Windows.Thickness]::new(2) } else { [Windows.Thickness]::new(1) }
        Set-WtResource $NodeInfo.BorderEl 'BorderBrush' $(if ($Selected) { 'B.Accent' } else { $NodeInfo.BaseStroke })
    }
}

function Select-WtInfraFloorNode($Fs, [string]$ItemId) {
    $prev = [string]$Fs.SelectedItemId
    if ($prev -and $Fs.Nodes.ContainsKey($prev)) { Set-WtInfraFloorNodeVisual $Fs.Nodes[$prev] $false }
    $Fs.SelectedItemId = $ItemId
    if ($ItemId -and $Fs.Nodes.ContainsKey($ItemId)) { Set-WtInfraFloorNodeVisual $Fs.Nodes[$ItemId] $true }
    if ($Fs.Callbacks.OnRememberFloorItem) { & $Fs.Callbacks.OnRememberFloorItem $ItemId }
}

function Get-WtInfraFloorTip($Fs, $Item, [bool]$IsAisle) {
    $iw = [Math]::Max(1, [int]$Item.w); $ih = [Math]::Max(1, [int]$Item.h)
    $pos = "위치: 열 $([int]$Item.x + 1), 행 $([int]$Item.y + 1) / $($iw * 60)x$($ih * 60)cm"
    if ($IsAisle) { return "$($Item.label)`n$pos" }
    $rid = [string]$Item.rackId
    $rm = if ([string]$Item.kind -ceq 'rack' -and $rid -and $Fs.Fm.RackMetricsById.ContainsKey($rid)) { $Fs.Fm.RackMetricsById[$rid] } else { $null }
    if (-not $rm) { return "$($Item.label) ($($Item.facilityType))`n$pos" }
    $tip = @(
        "$($rm.RackName) ($($Fs.Fm.LocationName))"
        "장비 수: 인프라 $($rm.InfraCount)대 / 타팀 $($rm.OtherCount)대"
        "사용 U: $($rm.UsedU) / $($rm.TotalU)U ($($rm.UsedPct)%)"
        "적용 전력: $($rm.TotalEffectiveW) W ($($rm.TotalKw) kW)"
        "0U PDU: 좌 $($rm.LeftPdus.Count) / 우 $($rm.RightPdus.Count)"
        "$pos / 전면 $($Item.facing)"
        '더블클릭하면 랙 실장도로 이동합니다.'
    )
    if ($rm.Warnings.Count) { $tip += "경고: $($rm.Warnings -join ' / ')" }
    $tip -join "`n"
}

function Update-WtInfraFloorAfterMove($Fs, $Saved, [string]$ItemId) {
    $Fs.Plan = $Saved
    foreach ($obj in @(@((Get-WtField $Saved 'items')) + @((Get-WtField $Saved 'aisles')))) {
        if (-not $obj -or -not $Fs.Nodes.ContainsKey([string]$obj.id)) { continue }
        $n = $Fs.Nodes[[string]$obj.id]
        $n.Obj = $obj; $n.El.Tag.Item = $obj
    }
    $node = $Fs.Nodes[$ItemId]
    Set-WtInfraFloorSpot $Fs $node.El ([int]$node.Obj.x) ([int]$node.Obj.y)
    $node.El.ToolTip = Get-WtInfraFloorTip $Fs $node.Obj $node.IsAisle
    $Fs.ErrBanner.Root.Visibility = 'Collapsed'
}

function Invoke-WtInfraFloorCommand($V) {
    $fs = $V.Fs; $it = $V.Item; $ctx = $fs.Context; $loc = $fs.LocationId; $cb = $fs.Callbacks
    try {
        switch ($V.Cmd) {
            'open' { if ($cb.OnJumpRack) { & $cb.OnJumpRack ([string]$it.rackId) }; return }
            'move' {
                $saved = Move-WtInfraFloorItem -Context $ctx -LocationId $loc -ItemId ([string]$it.id) -NewX ([int]$it.x + $V.Dx) -NewY ([int]$it.y + $V.Dy)
                Update-WtInfraFloorAfterMove $fs $saved ([string]$it.id)
                return
            }
            'rotate' {
                $next = switch ([string]$it.facing) { 'N' { 'E' } 'E' { 'S' } 'S' { 'W' } default { 'N' } }
                [void](Move-WtInfraFloorItem -Context $ctx -LocationId $loc -ItemId ([string]$it.id) -NewX ([int]$it.x) -NewY ([int]$it.y) -NewW ([Math]::Max(1, [int]$it.h)) -NewH ([Math]::Max(1, [int]$it.w)) -NewFacing $next)
            }
            'size' { [void](Move-WtInfraFloorItem -Context $ctx -LocationId $loc -ItemId ([string]$it.id) -NewX ([int]$it.x) -NewY ([int]$it.y) -NewW $V.W -NewH $V.H) }
            'remove' {
                if ($V.Confirm -and -not (Show-WtConfirm $V.Confirm "'$($it.label)' 항목을 삭제할까요?" '삭제' '취소')) { return }
                [void](Remove-WtInfraFloorItem -Context $ctx -LocationId $loc -ItemId ([string]$it.id))
                if ($cb.OnRememberFloorItem) { & $cb.OnRememberFloorItem '' }
            }
            'new-rack' { Show-WtInfraFloorNewRackModal $ctx $loc $fs.Plan $cb.OnChanged $V.X $V.Y; return }
            'place-rack' { Show-WtInfraFloorPlaceRackModal $ctx $loc $fs.Plan $fs.Fm.UnplacedRacks '' $cb.OnChanged $V.X $V.Y; return }
            'facility' { Show-WtInfraFloorFacilityModal $ctx $loc $fs.Plan $cb.OnChanged $V.X $V.Y; return }
            'aisle' { Show-WtInfraFloorAisleModal $ctx $loc $fs.Plan $cb.OnChanged $V.X $V.Y; return }
            'grid' { Show-WtInfraFloorGridModal $ctx $fs.Plan $cb.OnChanged; return }
        }
        if ($cb.OnChanged) { & $cb.OnChanged }
    } catch {
        $fs.ErrBanner.Text.Text = $_.Exception.Message
        $fs.ErrBanner.Root.Visibility = 'Visible'
    }
}
$script:floorCmd = { param($v) Invoke-WtInfraFloorCommand $v }

function Add-WtInfraFloorMenuItem($Menu, [string]$Text, [hashtable]$V, [bool]$Enabled = $true, [switch]$Danger, [switch]$Checked) {
    $mi = New-WtMenuItem $Text $script:floorCmd $V -Danger:$Danger -Checked:$Checked
    $mi.IsEnabled = $Enabled
    [void]$Menu.Items.Add($mi)
}

function Add-WtInfraFloorCreateItems($Menu, $Fs, [int]$X, [int]$Y) {
    if ($Fs.IsNewPlan) {
        Add-WtInfraFloorMenuItem $Menu '격자 크기 설정' @{ Fs = $Fs; Cmd = 'grid' }
        [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    }
    $unplaced = $Fs.Fm.UnplacedRacks.Count
    Add-WtInfraFloorMenuItem $Menu '새 랙 생성' @{ Fs = $Fs; Cmd = 'new-rack'; X = $X; Y = $Y }
    Add-WtInfraFloorMenuItem $Menu "미배치 랙 배치 ($unplaced)" @{ Fs = $Fs; Cmd = 'place-rack'; X = $X; Y = $Y } ($unplaced -gt 0)
    Add-WtInfraFloorMenuItem $Menu '설비 추가' @{ Fs = $Fs; Cmd = 'facility'; X = $X; Y = $Y }
    Add-WtInfraFloorMenuItem $Menu '통로 추가' @{ Fs = $Fs; Cmd = 'aisle'; X = $X; Y = $Y }
}

function Add-WtInfraFloorNodeItems($Menu, $Fs, $Node) {
    $it = $Node.Obj
    $isRack = -not $Node.IsAisle -and [string]$it.kind -ceq 'rack'
    if ($isRack -and [string]$it.rackId) {
        Add-WtInfraFloorMenuItem $Menu '랙 실장도 열기' @{ Fs = $Fs; Cmd = 'open'; Item = $it }
        [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    }
    $mv = New-WtSubmenuItem '이동'
    foreach ($d in @(@('위', 0, -1), @('아래', 0, 1), @('왼쪽', -1, 0), @('오른쪽', 1, 0))) {
        Add-WtInfraFloorMenuItem $mv $d[0] @{ Fs = $Fs; Cmd = 'move'; Item = $it; Dx = $d[1]; Dy = $d[2] }
    }
    [void]$Menu.Items.Add($mv)
    if (-not $Node.IsAisle) { Add-WtInfraFloorMenuItem $Menu '90도 회전' @{ Fs = $Fs; Cmd = 'rotate'; Item = $it } }
    $w = [Math]::Max(1, [int]$it.w); $h = [Math]::Max(1, [int]$it.h)
    $sizes = if ($Node.IsAisle) { @(@('가로 늘리기', ($w + 1), $h), @('가로 줄이기', ($w - 1), $h), @('세로 늘리기', $w, ($h + 1)), @('세로 줄이기', $w, ($h - 1))) }
        else { @(@('1x2', 1, 2), @('2x2', 2, 2), @('2x1', 2, 1), @('1x1', 1, 1)) }
    $sz = New-WtSubmenuItem '크기 변경'
    foreach ($z in $sizes) {
        Add-WtInfraFloorMenuItem $sz $z[0] @{ Fs = $Fs; Cmd = 'size'; Item = $it; W = $z[1]; H = $z[2] } ($z[1] -ge 1 -and $z[2] -ge 1) -Checked:(-not $Node.IsAisle -and $z[1] -eq $w -and $z[2] -eq $h)
    }
    [void]$Menu.Items.Add($sz)
    [void]$Menu.Items.Add([Windows.Controls.Separator]::new())
    $rmText = if ($Node.IsAisle) { '통로 삭제' } elseif ($isRack) { '배치 해제' } else { '설비 삭제' }
    Add-WtInfraFloorMenuItem $Menu $rmText @{ Fs = $Fs; Cmd = 'remove'; Item = $it; Confirm = $(if ($isRack) { '' } else { $rmText }) } -Danger
}

function Update-WtInfraFloorScale($Fs) {
    $sv = $Fs.Scroll
    if ($sv.ActualWidth -le 0 -or $sv.ActualHeight -le 0) { return }
    $fit = [Math]::Min($sv.ActualWidth / $Fs.Canvas.Width, $sv.ActualHeight / $Fs.Canvas.Height)
    if ($fit -lt 0.74) { $fit = [Math]::Min(($sv.ActualWidth - 14) / $Fs.Canvas.Width, 1.0) }
    $fit = [Math]::Max(0.74, [Math]::Min(1.5, [Math]::Floor($fit * 50) / 50))
    $Fs.Canvas.LayoutTransform = [Windows.Media.ScaleTransform]::new($fit, $fit)
}

function New-WtInfraFloorAisleNode($Fs, $Aisle) {
    $isCold = ([string]$Aisle.kind -ceq 'cold')
    $tone = if ($isCold) { 'Cold' } else { 'Hot' }
    $el = [Windows.Controls.Grid]::new()
    [void]$el.Children.Add((New-WtInfraPlate "Diagram.Aisle.${tone}Bg" "Diagram.Aisle.${tone}Bg" $null 3 0))
    $dash = [Windows.Shapes.Rectangle]::new()
    $dash.RadiusX = 3; $dash.RadiusY = 3
    $dash.StrokeDashArray = [Windows.Media.DoubleCollection]::new([double[]]@(4.0, 3.0))
    Set-WtResource $dash 'Stroke' "Diagram.Aisle.${tone}Border"
    [void]$el.Children.Add($dash)
    $name = New-WtInfraInk ([string]$Aisle.label) 12 "Diagram.Aisle.${tone}Fg" -Strong
    $name.HorizontalAlignment = 'Center'
    [void]$el.Children.Add($name)
    @{ IsAisle = $true; Obj = $Aisle; El = $el; StrokeEl = $dash; BaseStroke = "Diagram.Aisle.${tone}Border" }
}

$script:onFloorDown = {
    param($s, $e)
    $e.Handled = $true
    $fs = $s.Tag.Fs; $itemObj = $s.Tag.Item
    if ($e.ClickCount -eq 2 -and [string]$itemObj.kind -ceq 'rack' -and [string]$itemObj.rackId) {
        if ($fs.Callbacks.OnJumpRack) { & $fs.Callbacks.OnJumpRack ([string]$itemObj.rackId) }
        return
    }
    if ($fs.Hover) { $fs.Hover.Visibility = 'Collapsed' }
    $d = $fs.Drag
    $d.Active = $true; $d.Moved = $false; $d.Item = $itemObj; $d.El = $s
    $d.StartPt = $e.GetPosition($fs.Canvas)
    $d.OrigX = [int]$itemObj.x; $d.OrigY = [int]$itemObj.y; $d.LastX = [int]$itemObj.x; $d.LastY = [int]$itemObj.y
    [void]$s.CaptureMouse()
}
$script:onFloorMove = {
    param($s, $e)
    $fs = $s.Tag.Fs; $d = $fs.Drag
    if (-not $d.Active -or -not [object]::ReferenceEquals($d.El, $s)) { return }
    $pt = $e.GetPosition($fs.Canvas)
    $dx = $pt.X - $d.StartPt.X; $dy = $pt.Y - $d.StartPt.Y
    if (-not $d.Moved -and [Math]::Abs($dx) -lt 6 -and [Math]::Abs($dy) -lt 6) { return }
    $d.Moved = $true
    $curW = [Math]::Max(1, [int]$d.Item.w); $curH = [Math]::Max(1, [int]$d.Item.h)
    $d.LastX = [Math]::Max(0, [Math]::Min($fs.Cols - $curW, $d.OrigX + [int][Math]::Round($dx / $fs.TilePx)))
    $d.LastY = [Math]::Max(0, [Math]::Min($fs.Rows - $curH, $d.OrigY + [int][Math]::Round($dy / $fs.TilePx)))
    Set-WtInfraFloorSpot $fs $s $d.LastX $d.LastY
}
$script:onFloorUp = {
    param($s, $e)
    $fs = $s.Tag.Fs; $d = $fs.Drag
    if (-not $d.Active -or -not [object]::ReferenceEquals($d.El, $s)) { return }
    $d.Active = $false; $s.ReleaseMouseCapture()
    $itemId = [string]$d.Item.id
    if ($d.Moved -and ($d.LastX -ne $d.OrigX -or $d.LastY -ne $d.OrigY)) {
        try {
            $saved = Move-WtInfraFloorItem -Context $fs.Context -LocationId $fs.LocationId -ItemId $itemId -NewX $d.LastX -NewY $d.LastY
            Update-WtInfraFloorAfterMove $fs $saved $itemId
        } catch {
            Set-WtInfraFloorSpot $fs $s $d.OrigX $d.OrigY
            $fs.ErrBanner.Text.Text = $_.Exception.Message; $fs.ErrBanner.Root.Visibility = 'Visible'
        }
    }
    Select-WtInfraFloorNode $fs $itemId
}

function New-WtInfraFloorItemNode($Fs, $Item) {
    $isRack = ([string]$Item.kind -ceq 'rack')
    $rid = [string]$Item.rackId
    $rm = if ($isRack -and $rid -and $Fs.Fm.RackMetricsById.ContainsKey($rid)) { $Fs.Fm.RackMetricsById[$rid] } else { $null }
    $hasWarn = ($rm -and $rm.Warnings.Count -gt 0)
    $baseStroke = if (-not $isRack) { 'Diagram.Line' } elseif ($hasWarn) { 'Diagram.WarnFg' } else { 'Diagram.Use.Svc' }
    $inner = [Windows.Controls.Grid]::new()
    if ($rm -and $rm.UsedPct -gt 0) {
        $fill = New-WtInfraPlate $(if ($hasWarn) { 'Diagram.WarnBg' } else { 'Diagram.Cat.ServerBg' }) 'Diagram.Paper' $null 0 0
        $fill.VerticalAlignment = 'Bottom'; $fill.Margin = [Windows.Thickness]::new(0, 0, 1, 0)
        $fill.Height = ([Math]::Max(1, [int]$Item.h) * $Fs.TilePx - 6) * $rm.UsedPct / 100.0
        [void]$inner.Children.Add($fill)
    }
    if ($isRack) {
        $strip = New-WtInfraPlate $baseStroke $baseStroke $null 0 0
        switch ([string]$Item.facing) {
            'S' { $strip.Height = 4; $strip.VerticalAlignment = 'Bottom' }
            'W' { $strip.Width = 4; $strip.HorizontalAlignment = 'Left' }
            'E' { $strip.Width = 4; $strip.HorizontalAlignment = 'Right' }
            default { $strip.Height = 4; $strip.VerticalAlignment = 'Top' }
        }
        [void]$inner.Children.Add($strip)
    }
    $text = [Windows.Controls.StackPanel]::new()
    $text.VerticalAlignment = 'Center'; $text.Margin = [Windows.Thickness]::new(2, 4, 2, 4)
    $name = New-WtInfraInk $(if ($rm) { $rm.RackName } else { [string]$Item.label }) 12 $(if ($hasWarn) { 'Diagram.WarnFg' } else { 'Diagram.Ink' }) -Strong
    $lines = @($name
        if ($rm) {
            New-WtInfraInk "$($rm.UsedU)/$($rm.TotalU)U" 11
            if ([int]$Item.h -ge 2 -or [int]$Item.w -ge 2) { New-WtInfraInk "$([Math]::Round($rm.TotalKw, 1)) kW" 11 }
        } elseif (-not $isRack -and [string]$Item.facilityType) { New-WtInfraInk ([string]$Item.facilityType) 11 })
    foreach ($ln in $lines) { $ln.TextAlignment = 'Center'; $ln.TextWrapping = 'Wrap'; [void]$text.Children.Add($ln) }
    [void]$inner.Children.Add($text)
    $veil = [Windows.Controls.Border]::new(); Set-WtStyle $veil 'Diagram.Veil'
    [void]$inner.Children.Add($veil)

    $el = New-WtInfraPlate $(if (-not $isRack) { 'Diagram.Grid' } else { 'Diagram.Paper' }) $baseStroke $inner 2
    @{ IsAisle = $false; Obj = $Item; El = $el; BorderEl = $el; BaseStroke = $baseStroke }
}

function Set-WtInfraFloorSpot($Fs, $El, [int]$X, [int]$Y) {
    [Windows.Controls.Canvas]::SetLeft($El, $Fs.PadL + $X * $Fs.TilePx + 2)
    [Windows.Controls.Canvas]::SetTop($El, $Fs.PadT + $Y * $Fs.TilePx + 2)
}

function Get-WtInfraFloorTileAt($Fs, $Point) {
    @{
        X = [Math]::Max(0, [Math]::Min($Fs.Cols - 1, [int][Math]::Floor($Point.X / $Fs.TilePx)))
        Y = [Math]::Max(0, [Math]::Min($Fs.Rows - 1, [int][Math]::Floor($Point.Y / $Fs.TilePx)))
        Node = $null
    }
}

function Build-WtInfraFloorView {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$LocationId = '',
        [string]$SelectedItemId = '',
        [hashtable]$Callbacks = @{}
    )
    if (-not $LocationId -and @($Context.Lookups.locations).Count -gt 0) { $LocationId = [string]$Context.Lookups.locations[0].id }
    if (-not $LocationId) {
        $page = New-WtInfraPage -Title '상면도' -Fill -UnderTabs
        [void]$page.Panel.Children.Add((New-WtEmptyState '등록된 전산실이 없습니다. 기준 정보에서 위치를 추가하세요.' @()).Root)
        return @{ Root = $page.Root }
    }

    $fm = Get-WtInfraFloorMetrics $Context $LocationId
    $plan = $fm.Plan
    $cols = [Math]::Max(4, [int]$plan.cols); $rows = [Math]::Max(4, [int]$plan.rows)
    $errBanner = New-WtInfraBanner '' 'err'
    $errBanner.Root.Margin = [Windows.Thickness]::new(20, 12, 20, 0)
    $floorState = @{
        Context = $Context; LocationId = $LocationId; Plan = $plan; Fm = $fm; Callbacks = $Callbacks
        IsNewPlan = -not $Context.FloorByLocId.ContainsKey($LocationId)
        SelectedItemId = ''; Nodes = @{}; ErrBanner = $errBanner; MenuAt = $null
        TilePx = 50.0; PadL = 28.0; PadT = 24.0; Cols = $cols; Rows = $rows; Canvas = $null; GridBg = $null; Scroll = $null; Hover = $null
        Drag = @{ Active = $false; Moved = $false; Item = $null; El = $null; StartPt = $null; OrigX = 0; OrigY = 0; LastX = 0; LastY = 0 }
    }

    $unplaced = $fm.UnplacedRacks.Count
    $sub = "랙 $($fm.PlacedRacks)대, 장비 $($fm.TotalDevices)대, $($fm.TotalKw) kW, 타일 $cols x $rows ($([Math]::Round($cols * 0.6, 1)) x $([Math]::Round($rows * 0.6, 1)) m)"
    $page = New-WtInfraPage -Title $fm.LocationName -Crumbs @(@{ Text = '상면도' }) -Sub $sub -Fill -UnderTabs `
        -Badges @($(if ($unplaced) { New-WtInfraBadge "미배치 랙 $unplaced" 'warn' }))
    $dock = $page.Panel
    [Windows.Controls.DockPanel]::SetDock($errBanner.Root, 'Top')
    [void]$dock.Children.Add($errBanner.Root)

    $legend = New-WtStack Horizontal 16
    $legend.Margin = [Windows.Thickness]::new(20, 0, 20, 12)
    foreach ($lg in @(@('Diagram.Use.Svc', '전면', 16, 4), @('Diagram.Cat.ServerBg', '사용 U', 12, 12), @('Diagram.WarnFg', '확인 필요', 16, 4))) {
        $key = New-WtStack Horizontal 6
        $sw = New-WtInfraPlate $lg[0] $(if ($lg[3] -eq 12) { 'Diagram.Use.Svc' } else { $lg[0] }) $null 1 $(if ($lg[3] -eq 12) { 1 } else { 0 })
        $sw.Width = $lg[2]; $sw.Height = $lg[3]; $sw.VerticalAlignment = 'Center'
        [void](Add-WtChild $key $sw); [void](Add-WtChild $key (New-WtText $lg[1] 'T.Sub'))
        [void](Add-WtChild $legend $key)
    }
    [Windows.Controls.DockPanel]::SetDock($legend, 'Bottom')
    [void]$dock.Children.Add($legend)

    $tilePx = $floorState.TilePx; $padL = $floorState.PadL; $padT = $floorState.PadT
    $canvas = [Windows.Controls.Canvas]::new()
    $canvas.Width = $padL + $cols * $tilePx + 2; $canvas.Height = $padT + $rows * $tilePx + 2
    $canvas.VerticalAlignment = 'Top'
    Set-WtResource $canvas 'Background' 'Diagram.Paper'
    $floorState.Canvas = $canvas

    $gridBg = New-WtInfraPlate 'Diagram.FloorTile' 'Diagram.Navy' $null 0
    $gridBg.Width = $cols * $tilePx; $gridBg.Height = $rows * $tilePx
    $gridBg.ToolTip = '우클릭해서 랙, 설비, 통로 놓기'
    [Windows.Controls.Canvas]::SetLeft($gridBg, $padL); [Windows.Controls.Canvas]::SetTop($gridBg, $padT)
    [void]$canvas.Children.Add($gridBg)
    $floorState.GridBg = $gridBg

    foreach ($axis in 'X', 'Y') {
        $cnt = if ($axis -eq 'X') { $cols } else { $rows }
        for ($i = 0; $i -lt $cnt; $i++) {
            $no = New-WtInfraInk ([string]($i + 1)) 11
            $no.TextAlignment = if ($axis -eq 'X') { 'Center' } else { 'Right' }
            $no.Width = if ($axis -eq 'X') { $tilePx } else { $padL - 8 }
            [Windows.Controls.Canvas]::SetLeft($no, $(if ($axis -eq 'X') { $padL + $i * $tilePx } else { 0 }))
            [Windows.Controls.Canvas]::SetTop($no, $(if ($axis -eq 'X') { 4 } else { $padT + $i * $tilePx + 17 }))
            [void]$canvas.Children.Add($no)
        }
    }

    $plus = New-WtIcon 0xE710; Set-WtResource $plus 'Foreground' 'B.Accent.Text'
    $hover = New-WtInfraPlate 'B.Bg.Selected' 'B.Accent' $plus 2
    $hover.Width = $tilePx - 4; $hover.Height = $tilePx - 4; $hover.IsHitTestVisible = $false; $hover.Visibility = 'Collapsed'
    [void]$canvas.Children.Add($hover)
    $floorState.Hover = $hover
    $gridBg.Tag = $floorState
    $gridBg.Add_MouseMove({
        param($s, $e)
        $fs = $s.Tag
        if ($fs.Drag.Active) { return }
        $at = Get-WtInfraFloorTileAt $fs ($e.GetPosition($s))
        Set-WtInfraFloorSpot $fs $fs.Hover $at.X $at.Y
        $fs.Hover.Visibility = 'Visible'
    })
    $gridBg.Add_MouseLeave({ param($s, $e) $s.Tag.Hover.Visibility = 'Collapsed' })

    $nodes = @(
        foreach ($ai in @((Get-WtField $plan 'aisles'))) { if ($ai) { New-WtInfraFloorAisleNode $floorState $ai } }
        foreach ($it in @((Get-WtField $plan 'items'))) { if ($it) { New-WtInfraFloorItemNode $floorState $it } }
    )
    foreach ($n in $nodes) {
        $n.El.Width = [Math]::Max(1, [int]$n.Obj.w) * $tilePx - 4
        $n.El.Height = [Math]::Max(1, [int]$n.Obj.h) * $tilePx - 4
        $n.El.Cursor = [Windows.Input.Cursors]::Hand
        $n.El.ToolTip = Get-WtInfraFloorTip $floorState $n.Obj $n.IsAisle
        $n.El.Tag = @{ Fs = $floorState; Item = $n.Obj }
        $n.El.Add_MouseLeftButtonDown($script:onFloorDown)
        $n.El.Add_MouseMove($script:onFloorMove)
        $n.El.Add_MouseLeftButtonUp($script:onFloorUp)
        Set-WtInfraFloorSpot $floorState $n.El ([int]$n.Obj.x) ([int]$n.Obj.y)
        $floorState.Nodes[[string]$n.Obj.id] = $n
        [void]$canvas.Children.Add($n.El)
    }

    $canvas.Tag = $floorState
    $canvas.ContextMenu = New-WtHomePinContextMenu
    $canvas.Add_PreviewMouseRightButtonDown({
        param($s, $e)
        $fs = $s.Tag
        $at = Get-WtInfraFloorTileAt $fs ($e.GetPosition($fs.GridBg))
        $d = $e.OriginalSource -as [Windows.DependencyObject]
        while ($d -and -not [object]::ReferenceEquals($d, $s)) {
            if ($d -is [Windows.FrameworkElement] -and $d.Tag -is [hashtable] -and $d.Tag.ContainsKey('Item')) { $at.Node = $fs.Nodes[[string]$d.Tag.Item.id]; break }
            $d = if ($d -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($d) } else { [Windows.LogicalTreeHelper]::GetParent($d) }
        }
        $fs.MenuAt = $at
    })
    $canvas.Add_ContextMenuOpening({
        param($s, $e)
        $fs = $s.Tag; $menu = $s.ContextMenu; $at = $fs.MenuAt
        $menu.Items.Clear()
        if (-not $at) { $e.Handled = $true; return }
        if ($at.Node) {
            Select-WtInfraFloorNode $fs ([string]$at.Node.Obj.id)
            Add-WtInfraFloorNodeItems $menu $fs $at.Node
        } else {
            Add-WtInfraFloorCreateItems $menu $fs $at.X $at.Y
        }
    })

    $scroll = [Windows.Controls.ScrollViewer]::new()
    $scroll.HorizontalScrollBarVisibility = 'Auto'; $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.Focusable = $false
    $scroll.Margin = [Windows.Thickness]::new(12, 12, 8, 8)
    $scroll.Content = $canvas
    $scroll.Tag = $floorState
    $floorState.Scroll = $scroll
    $scroll.Add_SizeChanged({ param($s, $e) Update-WtInfraFloorScale $s.Tag })
    [void]$dock.Children.Add($scroll)

    if ($SelectedItemId -and $floorState.Nodes.ContainsKey($SelectedItemId)) { Select-WtInfraFloorNode $floorState $SelectedItemId }
    @{ Root = $page.Root; State = $floorState }
}

# ---- 4. VM 구성도 화면 (os.json SSOT 자동 파생 조회 뷰)
function New-WtInfraAllocBar([string]$Label, [string]$RightText, [double]$Percent, [double]$WarnAt, [double]$ErrAt, [switch]$Ticks) {
    $stack = New-WtStack Vertical 4
    $top = [Windows.Controls.DockPanel]::new()
    $right = New-WtText $RightText 'T.Sub'; $right.TextWrapping = 'NoWrap'
    Set-WtResource $right 'Foreground' 'B.Text.Primary'
    [Windows.Controls.DockPanel]::SetDock($right, 'Right')
    [void]$top.Children.Add($right)
    [void]$top.Children.Add((New-WtText $Label 'T.Sub'))
    [void](Add-WtChild $stack $top)
    $track = [Windows.Controls.Grid]::new()
    $bar = New-WtInfraMeter $Percent -WarnAt $WarnAt -ErrAt $ErrAt
    Set-WtResource $bar 'Background' 'B.Border.Default'
    [void]$track.Children.Add($bar)
    if ($Ticks) {
        $marks = [Windows.Controls.Primitives.UniformGrid]::new(); $marks.Rows = 1; $marks.IsHitTestVisible = $false
        foreach ($i in 1..4) {
            $mk = [Windows.Controls.Border]::new()
            $mk.BorderThickness = [Windows.Thickness]::new(0, 0, $(if ($i -lt 4) { 2 } else { 0 }), 0)
            Set-WtResource $mk 'BorderBrush' 'B.Bg.Subtle'
            [void]$marks.Children.Add($mk)
        }
        [void]$track.Children.Add($marks)
        $stack.ToolTip = '한 칸이 물리 코어의 1배, 끝이 4배입니다.'
    }
    [void](Add-WtChild $stack $track)
    $stack
}

function New-WtInfraVmCard($VmNode, $Callbacks) {
    $line = {
        param([string]$Left, $Side, [switch]$Mono)
        $dp = [Windows.Controls.DockPanel]::new()
        if ($Side) { [Windows.Controls.DockPanel]::SetDock($Side, 'Right'); [void]$dp.Children.Add($Side) }
        $tb = New-WtText $Left 'T.Sub'; $tb.TextWrapping = 'NoWrap'; $tb.TextTrimming = 'CharacterEllipsis'
        if ($Mono) { Set-WtResource $tb 'FontFamily' 'Font.Mono' }
        if ($Left.Length -gt 24) { $tb.ToolTip = $Left }
        [void]$dp.Children.Add($tb)
        $dp
    }
    $stack = [Windows.Controls.StackPanel]::new()
    $top = [Windows.Controls.DockPanel]::new(); $top.Height = 24
    if ($VmNode.Status.Name -and $VmNode.Status.Tone -ne 'ok') {
        $mark = New-WtInfraBadge $VmNode.Status.Name $VmNode.Status.Tone
        [Windows.Controls.DockPanel]::SetDock($mark, 'Right'); [void]$top.Children.Add($mark)
    }
    $vmLink = New-WtInfraLinkButton $VmNode.Hostname
    Set-WtResource $vmLink 'FontWeight' 'F.BodyStrong.Weight'
    Set-WtInfraCallback $vmLink $Callbacks 'OnJumpOs' $VmNode.Id
    [void]$top.Children.Add($vmLink)
    [void]$stack.Children.Add($top)
    [void]$stack.Children.Add((& $line $(if ($VmNode.PrimaryIp) { $VmNode.PrimaryIp } else { 'IP 미입력' }) $null -Mono:([bool]$VmNode.PrimaryIp)))
    $eosl = $null
    if ($VmNode.IsEoslExpired) {
        $eosl = New-WtText 'EoSL 만료' 'T.Error'; $eosl.TextWrapping = 'NoWrap'
        $eosl.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        $eosl.ToolTip = "EoSL $($VmNode.EoslDate)"
    }
    [void]$stack.Children.Add((& $line $VmNode.OsName $eosl))
    $biz = if ($VmNode.BusinessName) { New-WtText $VmNode.BusinessName 'T.CaptionMuted' } else { $null }
    if ($biz) { $biz.TextWrapping = 'NoWrap'; $biz.Margin = [Windows.Thickness]::new(8, 0, 0, 0) }
    [void]$stack.Children.Add((& $line "$($VmNode.Vcpu) vCPU, $($VmNode.VramGB) GB" $biz))

    $card = New-WtInfraPlate 'B.Bg.Surface' $(if ($VmNode.IsEoslExpired) { 'B.Status.Error.Icon' } else { 'B.Border.Default' }) $stack 4
    $card.Padding = [Windows.Thickness]::new(12, 6, 12, 8)
    $card.Margin = [Windows.Thickness]::new(0, 0, 8, 8)
    $card
}

function New-WtInfraVmGrid([object[]]$VmNodes, $Callbacks) {
    $grid = [Windows.Controls.Primitives.UniformGrid]::new()
    $grid.Columns = 3; $grid.VerticalAlignment = 'Top'
    foreach ($vm in $VmNodes) { [void]$grid.Children.Add((New-WtInfraVmCard $vm $Callbacks)) }
    $grid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { $s.Columns = [Math]::Max(1, [int][Math]::Floor($e.NewSize.Width / 200)) } })
    $grid
}

function New-WtInfraVmTier($Left, $Right) {
    $grid = [Windows.Controls.Grid]::new()
    foreach ($w in @([Windows.GridLength]::new(248), [Windows.GridLength]::new(1, 'Star'))) {
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = $w; $grid.ColumnDefinitions.Add($cd)
    }
    $Left.VerticalAlignment = 'Top'
    $Right.Margin = [Windows.Thickness]::new(16, 0, -8, 0)
    [Windows.Controls.Grid]::SetColumn($Right, 1)
    [void]$grid.Children.Add($Left); [void]$grid.Children.Add($Right)
    $grid
}

function New-WtInfraVmHostCard($HostNode, $Callbacks) {
    $sum = $HostNode.Summary
    $nameBtn = New-WtInfraLinkButton $HostNode.Hostname
    Set-WtResource $nameBtn 'FontWeight' 'F.BodyStrong.Weight'
    Set-WtInfraCallback $nameBtn $Callbacks 'OnJumpOs' $HostNode.Id
    $body = New-WtStack Vertical 8
    $idBox = [Windows.Controls.StackPanel]::new()
    $top = [Windows.Controls.DockPanel]::new(); $top.Height = 24
    $cnt = New-WtText "VM $($HostNode.Vms.Count)" 'T.Sub'; $cnt.VerticalAlignment = 'Center'
    [Windows.Controls.DockPanel]::SetDock($cnt, 'Right')
    [void]$top.Children.Add($cnt); [void]$top.Children.Add($nameBtn)
    [void]$idBox.Children.Add($top)
    if ($HostNode.PrimaryIp) {
        $ip = New-WtText $HostNode.PrimaryIp 'T.Sub'; Set-WtResource $ip 'FontFamily' 'Font.Mono'
        [void]$idBox.Children.Add($ip)
    }
    if ($HostNode.HwName) {
        $hwBtn = New-WtButton "$($HostNode.HwName)$(if ($HostNode.RackName) { " ($($HostNode.RackName))" })" -ToolTip 'HW 상세'
        Set-WtStyle $hwBtn 'Crumb'
        $hwBtn.HorizontalAlignment = 'Left'
        Set-WtInfraCallback $hwBtn $Callbacks 'OnJumpHw' $HostNode.HwId
        [void]$idBox.Children.Add($hwBtn)
    }
    [void](Add-WtChild $body $idBox)
    $cpuText = if ($sum.PhysCores -gt 0) { "$($sum.VcpuTotal) / $($sum.PhysCores)코어, $($sum.VcpuRatio)배" } else { "$($sum.VcpuTotal)" }
    [void](Add-WtChild $body (New-WtInfraAllocBar 'vCPU' $cpuText (25.0 * [double]$sum.VcpuRatio) 75 100 -Ticks))
    $ramText = if ($sum.PhysRamGB -gt 0) { "$($sum.VramTotalGB) / $($sum.PhysRamGB) GB, $($sum.VramPct)%" } else { "$($sum.VramTotalGB) GB" }
    [void](Add-WtChild $body (New-WtInfraAllocBar 'vRAM' $ramText ([double]$sum.VramPct) 80 95))
    $card = New-WtInfraPlate 'B.Bg.Subtle' 'B.Border.Strong' $body 4
    $card.Padding = [Windows.Thickness]::new(12, 6, 12, 12)
    $card
}

function Update-WtInfraVmBody($Vs) {
    $panel = $Vs.Body
    $panel.Children.Clear()
    $q = $Vs.Q.Trim()
    $has = { param($texts) foreach ($t in $texts) { if ([string]$t -and ([string]$t).IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }; $false }
    $hostCnt = 0; $vmCnt = 0; $expired = 0
    foreach ($cl in $Vs.Topo.Clusters) {
        if (($Vs.Pf -and $cl.PlatformId -cne $Vs.Pf) -or ($Vs.Cl -and $cl.ClusterId -cne $Vs.Cl)) { continue }
        $tiers = New-WtStack Vertical 16
        foreach ($h in $cl.Hosts) {
            $hostHit = -not $q -or (& $has @($h.Hostname, $h.PrimaryIp, $h.HwName))
            $vms = @(if ($hostHit) { $h.Vms } else { $h.Vms | Where-Object { & $has @($_.Hostname, $_.PrimaryIp, $_.OsName, $_.BusinessName) } })
            if (-not $hostHit -and -not $vms.Count) { continue }
            $hostCnt++; $vmCnt += $vms.Count; $expired += @($vms | Where-Object { $_.IsEoslExpired }).Count
            $right = if ($vms.Count) { New-WtInfraVmGrid $vms $Vs.Cb } else { New-WtText '소속 VM이 없습니다.' 'T.Sub' }
            [void](Add-WtChild $tiers (New-WtInfraVmTier (New-WtInfraVmHostCard $h $Vs.Cb) $right))
        }
        $free = @(if (-not $q) { $cl.UnassignedVms } else { $cl.UnassignedVms | Where-Object { & $has @($_.Hostname, $_.PrimaryIp, $_.OsName, $_.BusinessName) } })
        if ($free.Count) {
            $vmCnt += $free.Count; $expired += @($free | Where-Object { $_.IsEoslExpired }).Count
            $freeHead = New-WtText '호스트 미지정' 'T.H2'
            Add-WtInfraCaptionRun $freeHead "VM $($free.Count)"
            $freeCard = New-WtInfraPlate 'B.Status.Warning.Bg' 'B.Status.Warning.Icon' $freeHead 4
            $freeCard.Padding = [Windows.Thickness]::new(12, 6, 12, 6)
            [void](Add-WtChild $tiers (New-WtInfraVmTier $freeCard (New-WtInfraVmGrid $free $Vs.Cb)))
        }
        if (-not $tiers.Children.Count) { continue }
        if ($cl.Datastores.Count) {
            $stoName = New-WtText '공유 스토리지' 'T.H2'
            $stoCard = New-WtInfraPlate 'Diagram.StgBarBg' 'Diagram.StgBarBorder' $stoName 4
            $stoCard.Padding = [Windows.Thickness]::new(12, 6, 12, 6)
            $chips = [Windows.Controls.WrapPanel]::new()
            foreach ($ds in $cl.Datastores) {
                $dsText = New-WtText $ds.Name 'T.Body'; $dsText.TextWrapping = 'NoWrap'
                Add-WtInfraCaptionRun $dsText "VM $($ds.VmCount), $('{0:N0}' -f $ds.TotalDiskGB) GB"
                $chip = New-WtInfraPlate 'Diagram.StgBarBg' 'Diagram.StgBarBorder' $dsText 4
                $chip.Padding = [Windows.Thickness]::new(12, 6, 12, 6); $chip.Margin = [Windows.Thickness]::new(0, 0, 8, 8)
                [void]$chips.Children.Add($chip)
            }
            [void](Add-WtChild $tiers (New-WtInfraVmTier $stoCard $chips))
        }
        $meta = @($cl.PlatformName, "호스트 $($cl.HostCount)", "VM $($cl.VmCount)", "$($cl.VcpuTotal) vCPU", "$('{0:N0}' -f $cl.VramTotalGB) GB") | Where-Object { $_ }
        [void](Add-WtInfraSection $panel $cl.ClusterName @() $tiers -Count ($meta -join ', '))
    }
    $Vs.Page.Sub.Text = "호스트 $hostCnt, VM $vmCnt$(if ($expired) { ", EoSL 만료 $expired" })"
    if (-not $panel.Children.Count) {
        $none = (New-WtEmptyState $(if ($q -or $Vs.Pf -or $Vs.Cl) { '조건에 맞는 호스트나 VM이 없습니다.' } else { '등록된 하이퍼바이저나 VM이 없습니다.' }) @()).Root
        $none.Margin = [Windows.Thickness]::new(0, 48, 0, 0)
        [void]$panel.Children.Add($none)
    }
}

function Build-WtInfraVmView {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$PlatformFilter = '',
        [string]$ClusterFilter = '',
        [string]$Query = '',
        [hashtable]$Callbacks = @{}
    )
    $clName = Get-WtInfraLookupName $Context 'clusters' $ClusterFilter
    $pfId = $PlatformFilter
    if (-not $pfId -and $ClusterFilter) { $pfId = [string](Get-WtField (Get-WtInfraLookupEntry $Context 'clusters' $ClusterFilter) 'platformId') }
    $pfName = Get-WtInfraLookupName $Context 'platforms' $pfId
    $page = New-WtInfraPage -Title $(if ($clName) { $clName } else { '전체 클러스터' }) -Fill -UnderTabs `
        -Crumbs @(@{ Text = 'VM 구성' }; if ($pfName) { @{ Text = $pfName } })
    $vs = @{ Page = $page; Topo = (Get-WtInfraVmTopology $Context); Cb = $Callbacks; Pf = $PlatformFilter; Cl = $ClusterFilter; Q = $Query; Body = $null; Timer = $null }

    $search = New-WtSearchBox '호스트, IP, OS, 업무 검색'
    $search.Box.Text = $Query
    $pfPick = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'platforms') -SelectedValue $PlatformFilter -Placeholder '전체 플랫폼' -AllowEmpty
    $pfPick.State.OnChange = { param($v) if ($vs.Cb.OnFilterChange) { & $vs.Cb.OnFilterChange $v '' $vs.Q } }.GetNewClosure()
    $clOpts = if ($PlatformFilter) { Get-WtInfraLookupOptions $Context 'clusters' 'platformId' $PlatformFilter } else { Get-WtInfraLookupOptions $Context 'clusters' }
    $clPick = New-WtInfraSearchCombo -Options $clOpts -SelectedValue $ClusterFilter -Placeholder '전체 클러스터' -AllowEmpty
    $clPick.State.OnChange = { param($v) if ($vs.Cb.OnFilterChange) { & $vs.Cb.OnFilterChange $vs.Pf $v $vs.Q } }.GetNewClosure()
    [void]$page.Panel.Children.Add((New-WtInfraFilterBar @($search.Root, $pfPick.Root, $clPick.Root) @(1.6, 1, 1)))

    $vs.Timer = [Windows.Threading.DispatcherTimer]::new()
    $vs.Timer.Interval = [TimeSpan]::FromMilliseconds(150)
    $vs.Timer.Tag = $vs
    $vs.Timer.Add_Tick({ param($s, $e) $s.Stop(); Update-WtInfraVmBody $s.Tag })
    $search.Box.Tag = @{ Hint = $search.Box.Tag; Vs = $vs }
    $search.Box.Add_TextChanged({
        param($s, $e)
        $t = $s.Tag
        $t.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' }
        $t.Vs.Q = $s.Text
        if ($t.Vs.Cb.OnRememberQuery) { & $t.Vs.Cb.OnRememberQuery $s.Text }
        $t.Vs.Timer.Stop(); $t.Vs.Timer.Start()
    })

    $sv = [Windows.Controls.ScrollViewer]::new()
    $sv.VerticalScrollBarVisibility = 'Auto'; $sv.HorizontalScrollBarVisibility = 'Disabled'; $sv.Focusable = $false
    $body = [Windows.Controls.StackPanel]::new()
    Set-WtStyle $body 'Page.Body'
    $sv.Content = $body
    $vs.Body = $body
    [void]$page.Panel.Children.Add($sv)
    Update-WtInfraVmBody $vs
    @{ Root = $page.Root }
}

# ---- 5. 순수 .NET Excel (.xlsx) 내보내기 모달 + 열 구성 설정
function Sync-WtInfraColumnRows($St) {
    $target = $St[$St.Kind]
    for ($i = 0; $i -lt $St.Controls.Count -and $i -lt $target.Count; $i++) {
        $c = $St.Controls[$i]
        Set-WtField $target[$i] 'Enabled' ([bool]$c.Check.IsChecked)
        $title = $c.Header.Text.Trim()
        if ($title) { Set-WtField $target[$i] 'Header' $title }
    }
}

function Update-WtInfraColumnRows($St) {
    $target = $St[$St.Kind]
    $St.Controls = @()
    $rows = @(for ($i = 0; $i -lt $target.Count; $i++) {
        $col = $target[$i]
        $key = [string](Get-WtField $col 'Key')
        $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Check'
        $check.IsChecked = [bool](Get-WtField $col 'Enabled')
        $check.Content = $(if ($St.Names["$($St.Kind)|$key"]) { $St.Names["$($St.Kind)|$key"] } else { $key })
        $box = New-WtInfraTextBox ([string](Get-WtField $col 'Header'))
        $St.Controls += @{ Check = $check; Header = $box }
        $moves = New-WtStack Horizontal 4
        foreach ($m in @(@(-1, 0xE70E, '위로'), @(1, 0xE70D, '아래로'))) {
            $mb = New-WtButton '' -Kind Icon -Icon $m[1] -ToolTip $m[2]
            [Windows.Automation.AutomationProperties]::SetName($mb, "$($check.Content) $($m[2])")
            $mb.IsEnabled = ($i + $m[0]) -ge 0 -and ($i + $m[0]) -lt $target.Count
            $mb.Tag = @{ St = $St; From = $i; To = $i + $m[0] }
            $mb.Add_Click({
                param($s, $e)
                $d = $s.Tag
                Sync-WtInfraColumnRows $d.St
                $lst = $d.St[$d.St.Kind]
                $lst[$d.From], $lst[$d.To] = $lst[$d.To], $lst[$d.From]
                Update-WtInfraColumnRows $d.St
            })
            [void](Add-WtChild $moves $mb)
        }
        , @($check, $box, $moves)
    })
    $table = New-WtInfraTable -Columns @(
        @{ Header = '항목'; Width = 208 }
        @{ Header = 'Excel 열 제목'; Width = '*'; MinWidth = 220 }
        @{ Header = '순서'; Width = 88; Align = 'Right' }
    ) -Rows $rows
    $table.Margin = [Windows.Thickness]::new(4, 0, 8, 8)
    $St.Scroll.Content = $table
}

function Set-WtInfraColumnList($St, $ExportProfile) {
    foreach ($pair in @(@('hw', 'HwColumns'), @('os', 'OsColumns'))) {
        $St[$pair[0]].Clear()
        foreach ($c in $ExportProfile.($pair[1])) { $St[$pair[0]].Add((Copy-WtItem $c)) }
    }
}

function Show-WtInfraColumnProfileModal([scriptblock]$OnSaved = $null) {
    $modal = New-WtEditModal 'Excel 열 구성' 680 600
    $dock = [Windows.Controls.DockPanel]::new()
    $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $st = @{ Kind = 'hw'; hw = [Collections.Generic.List[object]]::new(); os = [Collections.Generic.List[object]]::new(); Names = @{}; Controls = @(); Scroll = $sv }
    $def = Get-WtInfraExportDefaultProfile
    foreach ($c in $def.HwColumns) { $st.Names["hw|$($c.Key)"] = [string]$c.Header }
    foreach ($c in $def.OsColumns) { $st.Names["os|$($c.Key)"] = [string]$c.Header }
    Set-WtInfraColumnList $st (Get-WtInfraSavedExportProfile)

    $bar = [Windows.Controls.DockPanel]::new()
    $bar.Margin = [Windows.Thickness]::new(16, 12, 16, 8)
    $resetBtn = New-WtButton '기본값으로' -Kind Link
    $resetBtn.Margin = [Windows.Thickness]::new(0, 0, -12, 0)
    $resetBtn.Tag = $st
    $resetBtn.Add_Click({ param($s, $e) Set-WtInfraColumnList $s.Tag (Get-WtInfraExportDefaultProfile); Update-WtInfraColumnRows $s.Tag })
    [Windows.Controls.DockPanel]::SetDock($resetBtn, 'Right')
    [void]$bar.Children.Add($resetBtn)
    [void]$bar.Children.Add((New-WtInfraSwitch @(@('hw', 'HW 현황'), @('os', 'OS / VM 현황')) 'hw' 'infra-col-prof-seg' {
        param($val, $stt)
        if (-not $stt.Scroll.Content) { return }
        Sync-WtInfraColumnRows $stt; $stt.Kind = $val; Update-WtInfraColumnRows $stt
    } $st))
    [Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    [void]$dock.Children.Add($bar)
    [void]$dock.Children.Add($sv)
    Update-WtInfraColumnRows $st
    $modal.Body.Child = $dock
    Add-WtInfraModalButtons $modal '저장' {
        param($s, $e)
        $t = $s.Tag
        Sync-WtInfraColumnRows $t.St
        $obj = [pscustomobject][ordered]@{ HwColumns = $t.St.hw.ToArray(); OsColumns = $t.St.os.ToArray() }
        Set-WtSetting 'infra.exportProfile' (ConvertTo-Json -InputObject $obj -Depth 8 -Compress)
        $t.Win.Close()
        if ($t.OnSaved) { & $t.OnSaved }
    } @{ St = $st; Win = $modal.Window; OnSaved = $OnSaved }
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraExportModal {
    param(
        [Parameter(Mandatory)]$Context,
        [string]$CurrentRackId = '',
        [string]$CurrentHwId = '',
        [string]$CurrentLocationId = ''
    )
    Initialize-WtInfraHw $Context; Initialize-WtInfraOs $Context; Initialize-WtInfraCables $Context; Initialize-WtInfraFloor $Context
    $curRackName = if ($CurrentRackId) { Get-WtInfraLookupName $Context 'racks' $CurrentRackId } else { '' }
    $curHwObj = if ($CurrentHwId -and $Context.HwById.ContainsKey($CurrentHwId)) { $Context.HwById[$CurrentHwId] } else { $null }

    $modal = New-WtEditModal 'Excel 내보내기' 640 456
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)

    $chks = @{}
    $cols = @(foreach ($group in @(
        @(@('Hw', '운영현황 HW'), @('Os', '운영현황 OS / VM'), @('Cables', '선번장')),
        @(@('Floor', '상면도'), @('Racks', '랙 실장도')),
        @(@('Faces', '장비 전면/후면'), @('Vm', 'VM 구성도'))
    )) {
        $col = New-WtStack Vertical 8
        foreach ($cd in $group) {
            $cb = [Windows.Controls.CheckBox]::new(); Set-WtStyle $cb 'Check'
            $cb.Content = $cd[1]; $cb.IsChecked = $true; $cb.Margin = [Windows.Thickness]::new(0)
            $chks[$cd[0]] = $cb; [void](Add-WtChild $col $cb)
        }
        $col
    })
    $colBtn = New-WtButton '열 구성' -Kind Link -ToolTip '운영현황 시트의 열과 제목, 순서'
    $colBtn.Add_Click({ param($s, $e) Show-WtInfraColumnProfileModal })
    [void](Add-WtInfraSection $box '시트' @($colBtn) (New-WtInfraRow $cols @() 16))

    $scopeItems = [Collections.Generic.List[string]]::new()
    $scopeItems.Add('전체')
    if ($CurrentRackId -and $curRackName) { $scopeItems.Add("현재 랙 ($curRackName)") }
    if ($curHwObj) { $scopeItems.Add("현재 장비 ($($curHwObj.name))") }
    $scopeCb = New-WtInfraComboBox $scopeItems.ToArray() '전체'
    $fFolder = New-WtInfraTextBox (Get-WtInfraOutFolder)
    $folderRow = [Windows.Controls.DockPanel]::new()
    foreach ($bd in @(@('open', 0xE8A7, '폴더 열기'), @('pick', 0xE838, '폴더 고르기'))) {
        $fb = New-WtButton '' -Icon $bd[1] -ToolTip $bd[2]
        $fb.Width = 32; $fb.Padding = [Windows.Thickness]::new(0)
        $fb.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
        [Windows.Automation.AutomationProperties]::SetName($fb, $bd[2])
        $fb.Tag = @{ Box = $fFolder; Do = $bd[0] }
        $fb.Add_Click({ param($s, $e) Invoke-WtInfraFolderButton $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($fb, 'Right')
        [void]$folderRow.Children.Add($fb)
    }
    [void]$folderRow.Children.Add($fFolder)
    [void](Add-WtInfraSection $box '범위와 저장 위치' @() (New-WtInfraKvGrid @(
        @{ Label = '도면 범위'; Control = $scopeCb }
        @{ Label = '저장 폴더'; Control = $folderRow }
    ) 2 -Weights 1, 1.8))

    $doneText = New-WtText '' 'T.Body'; $doneText.TextWrapping = 'NoWrap'; $doneText.TextTrimming = 'CharacterEllipsis'; $doneText.VerticalAlignment = 'Center'
    $doneBtns = New-WtStack Horizontal 0
    $openBtn = New-WtButton '파일 열기' -Kind Link; $showBtn = New-WtButton '폴더에서 보기' -Kind Link
    foreach ($b in $openBtn, $showBtn) { [void]$doneBtns.Children.Add($b) }
    [Windows.Controls.DockPanel]::SetDock($doneBtns, 'Right')
    $doneRow = [Windows.Controls.DockPanel]::new()
    [void]$doneRow.Children.Add($doneBtns); [void]$doneRow.Children.Add($doneText)
    $doneCard = [Windows.Controls.Border]::new()
    Set-WtResource $doneCard 'CornerRadius' 'F.Radius.Control'
    $doneCard.Padding = [Windows.Thickness]::new(12, 6, 0, 6); $doneCard.Margin = [Windows.Thickness]::new(12, 0, 12, 12)
    $doneCard.Child = $doneRow; $doneCard.Visibility = 'Collapsed'
    [void]$box.Children.Add($doneCard)
    $modal.Body.Child = $box

    $es = @{
        Ctx = $Context; Folder = $fFolder; Chks = $chks; Scope = $scopeCb; CurRackId = $CurrentRackId; CurHw = $curHwObj
        Card = $doneCard; Text = $doneText; Btns = $doneBtns; LastPath = ''
    }
    $openBtn.Tag = $es; $showBtn.Tag = $es
    $openBtn.Add_Click({ param($s, $e) if ($s.Tag.LastPath) { Open-WtPath -Path $s.Tag.LastPath } })
    $showBtn.Add_Click({ param($s, $e) if ($s.Tag.LastPath) { Open-WtPath -Path $s.Tag.LastPath -Reveal } })
    Add-WtInfraModalButtons $modal 'Excel 만들기' { param($s, $e) Start-WtInfraExport $s.Tag } $es
    $modal.Buttons.Children[1].Content = '닫기'
    [void]$modal.Window.ShowDialog()
}

function Invoke-WtInfraFolderButton($T) {
    $dir = $T.Box.Text.Trim()
    if ($T.Do -eq 'open') {
        if (-not $dir) { return }
        if (-not [IO.Directory]::Exists($dir)) { try { [void][IO.Directory]::CreateDirectory($dir) } catch { } }
        Open-WtPath -Path $dir
        return
    }
    $picked = ''
    $ofdType = 'Microsoft.Win32.OpenFolderDialog' -as [type]
    if ($ofdType) {
        $dlg = $ofdType::new(); $dlg.Title = '내보내기 폴더 선택'
        if ($dir -and [IO.Directory]::Exists($dir)) { $dlg.InitialDirectory = $dir }
        if ($dlg.ShowDialog() -eq $true) { $picked = [string]$dlg.FolderName }
    } else { $picked = Read-WtName '저장 폴더' '전체 경로' '' $dir }
    if ($picked) { $T.Box.Text = $picked; Set-WtSetting 'infra.outFolder' $picked }
}

function Set-WtInfraExportResult($Es, [string]$Text, [string]$Path = '') {
    $Es.LastPath = $Path
    $Es.Text.Text = $Text; $Es.Text.ToolTip = $(if ($Path) { $Path } else { $Text })
    $Es.Btns.Visibility = if ($Path) { 'Visible' } else { 'Collapsed' }
    $tone = if ($Path) { 'Success' } else { 'Error' }
    Set-WtResource $Es.Card 'Background' "B.Status.$tone.Bg"
    Set-WtResource $Es.Text 'Foreground' "B.Status.$tone.Text"
    $Es.Card.Visibility = 'Visible'
}

function Start-WtInfraExport($Es) {
    $dir = $Es.Folder.Text.Trim()
    if (-not $dir) { $dir = Get-WtInfraOutFolder }
    Set-WtSetting 'infra.outFolder' $dir
    $inc = @{}
    foreach ($k in $Es.Chks.Keys) { $inc[$k] = [bool]$Es.Chks[$k].IsChecked }
    if (-not @($inc.Values | Where-Object { $_ }).Count) { Set-WtInfraExportResult $Es '시트를 하나 이상 고르세요.'; return }
    $scope = [string]$Es.Scope.SelectedItem
    $rkIds = @(); $hwIds = @()
    if ($scope -like '현재 랙*' -and $Es.CurRackId) {
        $rkIds = @($Es.CurRackId)
        $hwIds = @(if ($Es.Ctx.HwByRackId.ContainsKey($Es.CurRackId)) { $Es.Ctx.HwByRackId[$Es.CurRackId] | ForEach-Object { [string]$_.id } })
    } elseif ($scope -like '현재 장비*' -and $Es.CurHw) {
        $hwIds = @([string]$Es.CurHw.id)
        if ([string]$Es.CurHw.rackId) { $rkIds = @([string]$Es.CurHw.rackId) }
    }
    try {
        $bytes = ConvertTo-WtInfraXlsx -Context $Es.Ctx -Include $inc -RackIds $rkIds -HwIds $hwIds -Profile (Get-WtInfraSavedExportProfile)
        [void](Start-WtOutputFile -Folder $dir -Stem "인프라현황_$(Get-Date -Format 'yyyyMMdd')_" -Extension '.xlsx' -Bytes $bytes -Context $Es -WaitMs 1500 -OnDone {
            param($res)
            if ($res.Error) { Set-WtInfraExportResult $res.Context "저장하지 못했습니다: $($res.Error)" }
            else { Set-WtInfraExportResult $res.Context "저장했습니다: $([IO.Path]::GetFileName($res.Path))" ([string]$res.Path) }
        })
    } catch { Set-WtInfraExportResult $Es "만들지 못했습니다: $($_.Exception.Message)" }
}

Export-ModuleMember -Function Get-WtInfraOutFolder, Get-WtInfraSavedExportProfile, New-WtInfraTapeBadge,
    New-WtInfraLegendBar, Build-WtInfraFaceView, Build-WtInfraRackView, Build-WtInfraFloorView, Build-WtInfraVmView,
    Show-WtInfraFloorNewRackModal, Show-WtInfraFloorPlaceRackModal, Show-WtInfraFloorFacilityModal,
    Show-WtInfraFloorAisleModal, Show-WtInfraFloorGridModal, Show-WtInfraColumnProfileModal, Show-WtInfraExportModal
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraDiagramView.psm1 끝 ----

# ---- addons\workflows\infra\InfraDiff.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraDiff' -ScriptBlock {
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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraDiff.psm1 끝 ----

# ---- addons\workflows\infra\InfraExport.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraExport' -ScriptBlock {
# 순수 .NET OpenXML(.xlsx) 통합 문서 내보내기.
# Office COM과 Python을 전혀 쓰지 않는다(System.IO.Compression.ZipArchive + XML 문자열).
# 파일 쓰기는 호출 측에서 core/Storage.psm1의 Start-WtOutputFile로 처리한다.

$ErrorActionPreference = 'Stop'

$script:exportZipTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
$script:xmlBad = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]')
$script:xmlBadControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:xmlBadPair = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')

function ConvertTo-WtInfraXmlText([string]$Text) {
    if ($null -eq $Text) { return '' }
    if ($script:xmlBad.IsMatch($Text)) {
        $Text = $script:xmlBadPair.Replace($script:xmlBadControl.Replace($Text, ''), [string][char]0xFFFD)
    }
    [Security.SecurityElement]::Escape($Text)
}

function Get-WtInfraColLetter([int]$ColIndex) {
    $n = $ColIndex
    $letters = ''
    while ($n -gt 0) {
        $rem = ($n - 1) % 26
        $letters = [char](65 + $rem) + $letters
        $n = [int][Math]::Floor(($n - 1) / 26)
    }
    $letters
}

function Get-WtInfraSafeSheetName([string]$RawName, [Collections.Generic.HashSet[string]]$UsedNames) {
    $clean = ([regex]::Replace(([string]$RawName).Trim(), '[\\/?*\[\]:]', '_')).Trim("'")
    if (-not $clean) { $clean = 'Sheet' }
    if ($clean.Length -gt 31) { $clean = $clean.Substring(0, 31) }
    $cand = $clean
    $idx = 2
    while (-not $UsedNames.Add($cand)) {
        $suf = " ($idx)"
        $maxBase = 31 - $suf.Length
        $base = if ($clean.Length -gt $maxBase) { $clean.Substring(0, $maxBase) } else { $clean }
        $cand = "$base$suf"
        $idx++
    }
    $cand
}

# ---- 기본 운영현황 엑셀 컬럼 매핑 프로필 (사용자 정의 헤더/순서 지원)
function Get-WtInfraExportDefaultProfile {
    $mk = {
        param([string]$k, [string]$h, [double]$w, [bool]$num = $false, [bool]$mono = $false)
        [pscustomobject][ordered]@{ Key = $k; Header = $h; Width = $w; Num = $num; Mono = $mono; Enabled = $true }
    }
    [pscustomobject][ordered]@{
        HwColumns = @(
            (& $mk 'name' '장비명' 18 $false $false)
            (& $mk 'status' '상태' 10 $false $false)
            (& $mk 'category' '분류' 14 $false $false)
            (& $mk 'model' '모델' 28 $false $false)
            (& $mk 'location' '위치' 14 $false $false)
            (& $mk 'rack' '랙' 12 $false $false)
            (& $mk 'uStart' 'U 시작' 8 $true $false)
            (& $mk 'sizeU' '크기(U)' 8 $true $false)
            (& $mk 'mountSide' '실장 위치' 11 $false $false)
            (& $mk 'owner' '관리 주체' 12 $false $false)
            (& $mk 'company' '계열사' 12 $false $false)
            (& $mk 'business' '업무' 14 $false $false)
            (& $mk 'mgmtIp' '관리 IP' 15 $false $true)
            (& $mk 'serial' '시리얼' 18 $false $true)
            (& $mk 'assetNo' '자산번호' 14 $false $true)
            (& $mk 'cpu' 'CPU' 24 $false $false)
            (& $mk 'ramGB' 'RAM(GB)' 10 $true $false)
            (& $mk 'gpu' 'GPU' 20 $false $false)
            (& $mk 'disks' '디스크' 16 $false $false)
            (& $mk 'raids' 'RAID' 22 $false $false)
            (& $mk 'psu' 'PSU' 18 $false $false)
            (& $mk 'effectiveW' '적용 전력(W)' 12 $true $false)
            (& $mk 'introducedDate' '도입일' 12 $false $false)
            (& $mk 'warrantyEnd' '워런티 만료' 12 $false $false)
            (& $mk 'maintainer' '유지보수 업체' 14 $false $false)
            (& $mk 'maEnd' 'MA 만료' 12 $false $false)
            (& $mk 'eosl' 'EoSL' 12 $false $false)
            (& $mk 'note' '비고' 24 $false $false)
        )
        OsColumns = @(
            (& $mk 'hostname' '호스트명' 18 $false $true)
            (& $mk 'hostType' '유형' 12 $false $false)
            (& $mk 'status' '상태' 10 $false $false)
            (& $mk 'hwName' '물리 HW' 16 $false $false)
            (& $mk 'osName' 'OS' 24 $false $false)
            (& $mk 'arch' '아키텍처' 10 $false $false)
            (& $mk 'kernel' '커널 / 빌드' 24 $false $true)
            (& $mk 'platform' '플랫폼' 16 $false $false)
            (& $mk 'cluster' '클러스터' 16 $false $false)
            (& $mk 'hostOs' '하이퍼바이저' 16 $false $false)
            (& $mk 'vcpu' 'vCPU' 8 $true $false)
            (& $mk 'vramGB' 'vRAM(GB)' 10 $true $false)
            (& $mk 'vdiskGB' 'vDisk(GB)' 10 $true $false)
            (& $mk 'datastore' '데이터스토어' 16 $false $false)
            (& $mk 'primaryIp' '대표 IP' 15 $false $true)
            (& $mk 'allIps' '전체 IP' 24 $false $true)
            (& $mk 'mounts' '마운트 요약' 26 $false $false)
            (& $mk 'swList' '설치 SW' 28 $false $false)
            (& $mk 'owner' '관리 주체' 12 $false $false)
            (& $mk 'company' '계열사' 12 $false $false)
            (& $mk 'business' '업무' 14 $false $false)
            (& $mk 'role' '역할' 16 $false $false)
            (& $mk 'eosl' 'EoSL' 12 $false $false)
            (& $mk 'note' '비고' 24 $false $false)
        )
    }
}

# ---- OpenXML 스타일 팔레트 (infra-kit xlkit.py P 기준)

function Get-WtInfraUseStyleIndex([string]$Use) {
    switch ($Use) {
        '서비스'     { 14 }
        '관리'       { 15 }
        '백업'       { 16 }
        '스토리지'   { 17 }
        '인터커넥트' { 18 }
        '콘솔'       { 19 }
        '전원'       { 20 }
        default      { 19 }
    }
}

function Get-WtInfraRackCatStyleIndex([string]$Category, [bool]$IsOtherTeam, [bool]$HasWarn) {
    if ($HasWarn) { return 8 }
    if ($IsOtherTeam) { return 26 }
    switch ($Category) {
        'GPU 서버'          { 23 }
        '서버'              { 22 }
        '스토리지'          { 24 }
        '디스크 선반 (DAE)' { 24 }
        '네트워크 스위치'   { 25 }
        'SAN 스위치'        { 24 }
        default             { 26 }
    }
}

function New-WtInfraXlsxStylesXml {
    $fills = @(
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        foreach ($rgb in '1F3A5F','FFF1BF','EEF2F6','F8D3D0','E4E9EF','C3CCD6','FFFFFF','FCF2DE',
                         '2F6DB5','0B7C7C','377F3F','BF5B14','7A55B3','5E6B78','C73E3A',
                         'F6F8FA','E8F2FC','EDE7F6','FDF1E6','E6F4EC','EEF0F3') {
            '<fill><patternFill patternType="solid"><fgColor rgb="FF{0}"/><bgColor indexed="64"/></patternFill></fill>' -f $rgb
        }
    )
    $fonts = @(
        '<font><sz val="9"/><color rgb="FF1E2A36"/><name val="맑은 고딕"/></font>'                       # 0 body
        '<font><b/><sz val="9"/><color rgb="FFFFFFFF"/><name val="맑은 고딕"/></font>'                   # 1 head white
        '<font><sz val="9"/><color rgb="FF1E2A36"/><name val="Consolas"/></font>'                        # 2 mono
        '<font><b/><sz val="9"/><color rgb="FF1E2A36"/><name val="Consolas"/></font>'                    # 3 mono bold
        '<font><b/><sz val="13"/><color rgb="FF1F3A5F"/><name val="맑은 고딕"/></font>'                  # 4 title
        '<font><b/><sz val="10"/><color rgb="FF1F3A5F"/><name val="맑은 고딕"/></font>'                  # 5 section
        '<font><b/><sz val="9"/><color rgb="FF9B1C17"/><name val="맑은 고딕"/></font>'                   # 6 warn
        '<font><b/><sz val="8.5"/><color rgb="FF1E2A36"/><name val="맑은 고딕"/></font>'                 # 7 bold small
        '<font><sz val="8"/><color rgb="FF677789"/><name val="맑은 고딕"/></font>'                       # 8 muted
        '<font><b/><sz val="8.5"/><color rgb="FF8A5300"/><name val="맑은 고딕"/></font>'                 # 9 spare/lock
        '<font><sz val="8.5"/><color rgb="FF4E5D6C"/><name val="Consolas"/></font>'                      # 10 u number
        '<font><sz val="8.5"/><color rgb="FF4E5D6C"/><name val="맑은 고딕"/></font>'                     # 11 other team
        '<font><sz val="7.5"/><color rgb="FF4E5D6C"/><name val="Consolas"/></font>'                      # 12 port sub
    )
    $borders = @(
        '<border><left/><right/><top/><bottom/><diagonal/></border>'  # 0 none
        '<border><left style="thin"><color rgb="FFD5DCE4"/></left><right style="thin"><color rgb="FFD5DCE4"/></right><top style="thin"><color rgb="FFD5DCE4"/></top><bottom style="thin"><color rgb="FFD5DCE4"/></bottom><diagonal/></border>'  # 1 thin grid
        '<border><left style="thin"><color rgb="FF8C99A8"/></left><right style="thin"><color rgb="FF8C99A8"/></right><top style="thin"><color rgb="FF8C99A8"/></top><bottom style="thin"><color rgb="FF8C99A8"/></bottom><diagonal/></border>'  # 2 solid box
        '<border><left style="dashed"><color rgb="FF8C99A8"/></left><right style="dashed"><color rgb="FF8C99A8"/></right><top style="dashed"><color rgb="FF8C99A8"/></top><bottom style="dashed"><color rgb="FF8C99A8"/></bottom><diagonal/></border>'  # 3 dashed
        '<border><left/><right/><top style="medium"><color rgb="FF1E2A36"/></top><bottom/><diagonal/></border>'  # 4 raid top bar
    )
    $formats=@(
        @(1,2,1,'center',1), @(0,0,1,'left',1), @(0,0,1,'right'), @(2,0,1,'left') # 1~4 표
        @(3,3,2,'center'), @(4,0,0,'left'), @(5,4,1,'left'), @(6,5,2,'center',1)  # 5~8 라벨·제목·경고
        @(7,6,2,'left',1), @(7,7,2,'center',1), @(8,8,3,'center')                  # 9~11 모듈·디스크·빈 베이
        @(9,9,2,'center',1), @(7,0,4,'center')                                      # 12~13 예비·RAID
        foreach ($fillId in 10..16) { ,@(1,$fillId,2,'center') }                    # 14~20 연결
        ,@(10,17,1,'center')                                                        # 21 랙 번호
        foreach ($fillId in 18..21) { ,@(7,$fillId,2,'left',1) }                    # 22~25 장비
        @(11,22,3,'left',1), @(12,0,0,'center'), @(9,9,3,'left',1)                   # 26~28 기타·포트·잠금
    )
    $xfs = @(
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>'
        foreach ($format in $formats) {
            $font,$fill,$border,$align,$wrap=$format
            $apply = ' applyFont="1"'
            if ($fill) { $apply += ' applyFill="1"' }
            if ($border) { $apply += ' applyBorder="1"' }
            $line = if ($wrap) { ' wrapText="1"' } else { '' }
            '<xf numFmtId="0" fontId="{0}" fillId="{1}" borderId="{2}" xfId="0"{3} applyAlignment="1"><alignment horizontal="{4}" vertical="center"{5}/></xf>' -f $font,$fill,$border,$apply,$align,$line
        }
    )
    "<styleSheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`">" +
    "<fonts count=`"$($fonts.Count)`">$($fonts -join '')</fonts>" +
    "<fills count=`"$($fills.Count)`">$($fills -join '')</fills>" +
    "<borders count=`"$($borders.Count)`">$($borders -join '')</borders>" +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    "<cellXfs count=`"$($xfs.Count)`">$($xfs -join '')</cellXfs>" +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
}

# ---- 시트 빌더 (겹침 없는 병합 · 행 정렬 보장)
function New-WtInfraSheetBuilder([string]$Name) {
    [pscustomobject][ordered]@{
        Name = $Name
        Rows = @{}               # rowNum(1-based) -> @{ Height = 0; Cells = @{ colNum -> @{ Value; Style; IsNum } } }
        ColWidths = @{}          # colNum(1-based) -> double
        Merges = [Collections.Generic.List[string]]::new()
        MergedCells = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        FreezeRow = 0
        AutoFilterRef = ''
    }
}

function Set-WtInfraSheetCell($Sheet, [int]$Row, [int]$Col, $Value, [int]$Style = 0, [switch]$Num) {
    if ($Row -lt 1 -or $Col -lt 1) { return }
    if (-not $Sheet.Rows.ContainsKey($Row)) {
        $Sheet.Rows[$Row] = @{ Height = 0.0; Cells = @{} }
    }
    $Sheet.Rows[$Row].Cells[$Col] = @{ Value = $Value; Style = $Style; IsNum = [bool]$Num }
}

function Set-WtInfraSheetRowHeight($Sheet, [int]$Row, [double]$HeightPt) {
    if (-not $Sheet.Rows.ContainsKey($Row)) { $Sheet.Rows[$Row] = @{ Height = $HeightPt; Cells = @{} } }
    else { $Sheet.Rows[$Row].Height = $HeightPt }
}

function Add-WtInfraSheetMerge($Sheet, [int]$R1, [int]$C1, [int]$R2, [int]$C2) {
    if ($R2 -lt $R1 -or $C2 -lt $C1) { return $false }
    if ($R1 -eq $R2 -and $C1 -eq $C2) { return $true }
    for ($rr = $R1; $rr -le $R2; $rr++) {
        for ($cc = $C1; $cc -le $C2; $cc++) {
            if ($Sheet.MergedCells.Contains("${rr}:${cc}")) { return $false }
        }
    }
    for ($rr = $R1; $rr -le $R2; $rr++) {
        for ($cc = $C1; $cc -le $C2; $cc++) {
            [void]$Sheet.MergedCells.Add("${rr}:${cc}")
        }
    }
    $ref = "$(Get-WtInfraColLetter $C1)$R1`:$(Get-WtInfraColLetter $C2)$R2"
    $Sheet.Merges.Add($ref)
    $true
}

function ConvertTo-WtInfraSheetXml($Sheet) {
    $sb = [Text.StringBuilder]::new(4096)
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0">')
    if ($Sheet.FreezeRow -gt 0) {
        $topCell = "A$($Sheet.FreezeRow + 1)"
        [void]$sb.Append("<pane ySplit=`"$($Sheet.FreezeRow)`" topLeftCell=`"$topCell`" activePane=`"bottomLeft`" state=`"frozen`"/>")
    }
    [void]$sb.Append('</sheetView></sheetViews>')
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="18"/>')

    if ($Sheet.ColWidths.Count -gt 0) {
        [void]$sb.Append('<cols>')
        foreach ($ck in ($Sheet.ColWidths.Keys | Sort-Object)) {
            $wVal = [Math]::Round([double]$Sheet.ColWidths[$ck], 2).ToString([Globalization.CultureInfo]::InvariantCulture)
            [void]$sb.Append("<col min=`"$ck`" max=`"$ck`" width=`"$wVal`" customWidth=`"1`"/>")
        }
        [void]$sb.Append('</cols>')
    }

    [void]$sb.Append('<sheetData>')
    foreach ($rk in ($Sheet.Rows.Keys | Sort-Object)) {
        $rowInfo = $Sheet.Rows[$rk]
        $htAttr = if ($rowInfo.Height -gt 0) { " ht=`"$($rowInfo.Height.ToString([Globalization.CultureInfo]::InvariantCulture))`" customHeight=`"1`"" } else { '' }
        [void]$sb.Append("<row r=`"$rk`"$htAttr>")
        foreach ($ck in ($rowInfo.Cells.Keys | Sort-Object)) {
            $cell = $rowInfo.Cells[$ck]
            $addr = "$(Get-WtInfraColLetter $ck)$rk"
            $stAttr = if ($cell.Style -gt 0) { " s=`"$($cell.Style)`"" } else { '' }
            $val = $cell.Value
            if ($cell.IsNum -and $null -ne $val -and [string]$val -ne '') {
                $numVal = 0.0
                if ([double]::TryParse(([string]$val), [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$numVal)) {
                    [void]$sb.Append("<c r=`"$addr`"$stAttr><v>$($numVal.ToString([Globalization.CultureInfo]::InvariantCulture))</v></c>")
                    continue
                }
            }
            $txt = ConvertTo-WtInfraXmlText ([string]$val)
            if ($txt.Length -eq 0) {
                [void]$sb.Append("<c r=`"$addr`"$stAttr/>")
            } else {
                [void]$sb.Append("<c r=`"$addr`"$stAttr t=`"inlineStr`"><is><t xml:space=`"preserve`">$txt</t></is></c>")
            }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')

    if ($Sheet.AutoFilterRef) {
        [void]$sb.Append("<autoFilter ref=`"$($Sheet.AutoFilterRef)`"/>")
    }
    if ($Sheet.Merges.Count -gt 0) {
        [void]$sb.Append("<mergeCells count=`"$($Sheet.Merges.Count)`">")
        foreach ($m in $Sheet.Merges) { [void]$sb.Append("<mergeCell ref=`"$m`"/>") }
        [void]$sb.Append('</mergeCells>')
    }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>')
    [void]$sb.Append('<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>')
    [void]$sb.Append('</worksheet>')
    $sb.ToString()
}

# ---- 각 시트 생성 함수
function Get-WtInfraHwFieldValue($Context, $Hw, [string]$Key) {
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $comp = Get-WtField $Hw 'compute'
    $maint = Get-WtField $Hw 'maintenance'
    $pwrRaw = Get-WtField $Hw 'power'
    switch ($Key) {
        'name'           { [string]$Hw.name }
        'status'         { (Get-WtInfraStatusInfo $Context ([string]$Hw.statusId)).Name }
        'category'       { [string]$Hw.category }
        'model'          { if ($model) { Get-WtInfraModelLabel $model } else { $mid } }
        'location'       { Get-WtInfraLookupName $Context 'locations' ([string]$Hw.locationId) }
        'rack'           { Get-WtInfraLookupName $Context 'racks' ([string]$Hw.rackId) }
        'uStart'         { [int](Get-WtField $Hw 'uStart') }
        'sizeU'          { Get-WtInfraHwSizeU $Context $Hw }
        'mountSide'      { [string]$Hw.mountSide }
        'owner'          { Get-WtInfraLookupName $Context 'owners' ([string]$Hw.ownerId) }
        'company'        { Get-WtInfraLookupName $Context 'companies' ([string]$Hw.companyId) }
        'business'       { Get-WtInfraLookupName $Context 'businesses' ([string]$Hw.businessId) }
        'mgmtIp'         { Format-WtInfraMgmtIps $Hw }
        'serial'         { [string]$Hw.serial }
        'assetNo'        { [string]$Hw.assetNo }
        'cpu'            {
            if ($comp -and $comp.cpuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.cpuPartId)) {
                "$(Get-WtInfraPartLabel $Context.Catalog.PartsById[[string]$comp.cpuPartId]) x $($comp.cpuQty)"
            } else { '' }
        }
        'ramGB'          {
            if ($comp -and $comp.ramPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.ramPartId)) {
                [int](Get-WtField $Context.Catalog.PartsById[[string]$comp.ramPartId] 'capacityGB') * [int]$comp.ramQty
            } else { '' }
        }
        'gpu'            {
            if ($comp -and $comp.gpuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.gpuPartId)) {
                "$(Get-WtInfraPartLabel $Context.Catalog.PartsById[[string]$comp.gpuPartId]) x $($comp.gpuQty)"
            } else { '' }
        }
        'disks'          {
            $bays = @((Get-WtField $Hw 'bays'))
            if (-not $bays.Count) { '' } else { "$(@($bays | Where-Object { [string]$_.partId }).Count) / $($bays.Count)" }
        }
        'raids'          {
            (@((Get-WtField $Hw 'raids') | ForEach-Object { "$($_.name) $($_.level) ($($_.bays))" })) -join '; '
        }
        'psu'            {
            if ($pwrRaw -and [int]$pwrRaw.psuQty -gt 0) {
                $pl = if ($pwrRaw.psuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$pwrRaw.psuPartId)) { [string]$Context.Catalog.PartsById[[string]$pwrRaw.psuPartId].name } else { '' }
                "$pl x$($pwrRaw.psuQty) ($($pwrRaw.redundancy))".Trim()
            } else { '' }
        }
        'effectiveW'     { (Get-WtInfraHwPower $Context $Hw).EffectiveW }
        'introducedDate' { if ($maint) { [string](Get-WtField $maint 'introducedDate') } else { '' } }
        'warrantyEnd'    { if ($maint) { [string](Get-WtField $maint 'warrantyEnd') } else { '' } }
        'maintainer'     { if ($maint) { Get-WtInfraLookupName $Context 'maintainers' ([string](Get-WtField $maint 'maintainerId')) } else { '' } }
        'maEnd'          { if ($maint) { [string](Get-WtField $maint 'maEnd') } else { '' } }
        'eosl'           {
            if ($maint -and [string](Get-WtField $maint 'eoslConfirmed')) { [string]$maint.eoslConfirmed }
            elseif ($model) { [string](Get-WtField $model 'refEoSL') } else { '' }
        }
        'note'           { [string]$Hw.note }
        default          { [string](Get-WtField $Hw $Key) }
    }
}

function Get-WtInfraOsFieldValue($Context, $Os, [string]$Key) {
    $osCatId = [string](Get-WtField $Os 'osCatalogId')
    $osCat = if ($osCatId -and $Context.Catalog.OsById.ContainsKey($osCatId)) { $Context.Catalog.OsById[$osCatId] } else { $null }
    $vs = Get-WtField $Os 'vmSpec'
    $lic = Get-WtField $Os 'license'
    $nets = @((Get-WtField $Os 'networks'))
    switch ($Key) {
        'hostname'  { [string]$Os.hostname }
        'hostType'  { [string]$Os.hostType }
        'status'    { (Get-WtInfraStatusInfo $Context ([string]$Os.statusId)).Name }
        'hwName'    { if ($Os.hwId -and $Context.HwById.ContainsKey([string]$Os.hwId)) { [string]$Context.HwById[[string]$Os.hwId].name } else { '' } }
        'osName'    { if ($osCat) { [string]$osCat.name } else { $osCatId } }
        'arch'      { [string]$Os.arch }
        'kernel'    { [string]$Os.kernel }
        'platform'  { if ($vs) { Get-WtInfraLookupName $Context 'platforms' ([string]$vs.platformId) } else { '' } }
        'cluster'   { if ($vs) { Get-WtInfraLookupName $Context 'clusters' ([string]$vs.clusterId) } else { '' } }
        'hostOs'    { if ($vs -and $vs.hostOsId -and $Context.OsById.ContainsKey([string]$vs.hostOsId)) { [string]$Context.OsById[[string]$vs.hostOsId].hostname } else { '' } }
        'vcpu'      { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vcpu } else { '' } }
        'vramGB'    { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vramGB } else { '' } }
        'vdiskGB'   { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vdiskGB } else { '' } }
        'datastore' { if ($vs) { Get-WtInfraLookupName $Context 'datastores' ([string]$vs.datastoreId) } else { '' } }
        'primaryIp' { if ($nets.Count) { [string]$nets[0].ip } else { '' } }
        'allIps'    { (@($nets | ForEach-Object { "$([string]$_.ip)$(if ($_.prefix) { "/$($_.prefix)" })" })) -join ', ' }
        'mounts'    { (@((Get-WtField $Os 'mounts') | ForEach-Object { "$([string]$_.path)($([string]$_.sizeGB)G)" })) -join ', ' }
        'swList'    {
            (@((Get-WtField $Os 'swList') | ForEach-Object {
                $sid = [string]$_.swId
                if ($sid -and $Context.Catalog.SwById.ContainsKey($sid)) { [string]$Context.Catalog.SwById[$sid].name } else { $sid }
            })) -join ', '
        }
        'owner'     { Get-WtInfraLookupName $Context 'owners' ([string]$Os.ownerId) }
        'company'   { Get-WtInfraLookupName $Context 'companies' ([string]$Os.companyId) }
        'business'  { Get-WtInfraLookupName $Context 'businesses' ([string]$Os.businessId) }
        'role'      { [string]$Os.role }
        'eosl'      {
            if ($lic -and [string](Get-WtField $lic 'eoslConfirmed')) { [string]$lic.eoslConfirmed }
            elseif ($osCat) { [string](Get-WtField $osCat 'refEoSL') } else { '' }
        }
        'note'      { [string]$Os.note }
        default     { [string](Get-WtField $Os $Key) }
    }
}

function Build-WtInfraInventorySheet($Context, [object[]]$Columns, [string]$SheetName, [switch]$Os) {
    $activeCols = @($Columns | Where-Object { $en = Get-WtField $_ 'Enabled'; $null -eq $en -or [bool]$en })
    if (-not $activeCols.Count) { $activeCols = @($Columns) }
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 1
    Set-WtInfraSheetRowHeight $sh 1 24
    for ($ci = 0; $ci -lt $activeCols.Count; $ci++) {
        $colDef = $activeCols[$ci]
        $wVal = Get-WtField $colDef 'Width'
        $sh.ColWidths[$ci + 1] = if ($wVal) { [double]$wVal } else { 15.0 }
        Set-WtInfraSheetCell $sh 1 ($ci + 1) ([string](Get-WtField $colDef 'Header')) 1
    }
    $r = 2
    $items = $Os ? $Context.OsItems : $Context.HwItems
    foreach ($item in $items) {
        Set-WtInfraSheetRowHeight $sh $r 20
        for ($ci = 0; $ci -lt $activeCols.Count; $ci++) {
            $colDef = $activeCols[$ci]
            $colKey = [string](Get-WtField $colDef 'Key')
            $val = if ($Os) { Get-WtInfraOsFieldValue $Context $item $colKey } else { Get-WtInfraHwFieldValue $Context $item $colKey }
            $isNum = [bool](Get-WtField $colDef 'Num')
            $isMono = [bool](Get-WtField $colDef 'Mono')
            $st = if ($isNum) { 3 } elseif ($isMono) { 4 } else { 2 }
            if ($Os -and $colKey -ceq 'eosl' -and (Test-WtInfraDateExpired ([string]$val))) { $st = 8 }
            Set-WtInfraSheetCell $sh $r ($ci + 1) $val $st -Num:$isNum
        }
        $r++
    }
    if ($activeCols.Count -gt 0) {
        $sh.AutoFilterRef = "A1:$(Get-WtInfraColLetter $activeCols.Count)$([Math]::Max(1, $r - 1))"
    }
    $sh
}

function Build-WtInfraCableSheet($Context, [string]$SheetName) {
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 1
    Set-WtInfraSheetRowHeight $sh 1 24
    $headers = @(
        @('번호', 7), @('케이블 라벨', 18), @('용도', 12), @('출발 장비', 18), @('출발 랙/U', 14), @('출발 포트', 14),
        @('도착 장비', 18), @('도착 랙/U', 14), @('도착 포트', 14), @('규격', 18), @('비고', 24)
    )
    for ($ci = 0; $ci -lt $headers.Count; $ci++) {
        $sh.ColWidths[$ci + 1] = [double]$headers[$ci][1]
        Set-WtInfraSheetCell $sh 1 ($ci + 1) $headers[$ci][0] 1
    }
    $r = 2; $seq = 1
    foreach ($cb in $Context.CablesItems) {
        Set-WtInfraSheetRowHeight $sh $r 20
        $aHw = if ($cb.aDevId -and $Context.HwById.ContainsKey([string]$cb.aDevId)) { $Context.HwById[[string]$cb.aDevId] } else { $null }
        $bHw = if ($cb.bDevId -and $Context.HwById.ContainsKey([string]$cb.bDevId)) { $Context.HwById[[string]$cb.bDevId] } else { $null }
        $aName = if ($aHw) { [string]$aHw.name } else { [string]$cb.aDevId }
        $bName = if ($bHw) { [string]$bHw.name } else { [string]$cb.bDevId }
        $aLoc = if ($aHw) { "$(Get-WtInfraLookupName $Context 'racks' ([string]$aHw.rackId)) U$($aHw.uStart)" } else { '' }
        $bLoc = if ($bHw) { "$(Get-WtInfraLookupName $Context 'racks' ([string]$bHw.rackId)) U$($bHw.uStart)" } else { '' }
        Set-WtInfraSheetCell $sh $r 1 $seq 3 -Num
        Set-WtInfraSheetCell $sh $r 2 ([string]$cb.label) 5
        Set-WtInfraSheetCell $sh $r 3 ([string]$cb.use) (Get-WtInfraUseStyleIndex ([string]$cb.use))
        Set-WtInfraSheetCell $sh $r 4 $aName 2
        Set-WtInfraSheetCell $sh $r 5 $aLoc 2
        Set-WtInfraSheetCell $sh $r 6 ([string]$cb.aPort) 4
        Set-WtInfraSheetCell $sh $r 7 $bName 2
        Set-WtInfraSheetCell $sh $r 8 $bLoc 2
        Set-WtInfraSheetCell $sh $r 9 ([string]$cb.bPort) 4
        Set-WtInfraSheetCell $sh $r 10 ([string]$cb.media) 2
        Set-WtInfraSheetCell $sh $r 11 ([string]$cb.note) 2
        $r++; $seq++
    }
    $sh.AutoFilterRef = "A1:K$([Math]::Max(1, $r - 1))"
    $sh
}

function Build-WtInfraRackSheet($Context, [string]$RackId, [string]$SheetName) {
    $rl = Get-WtInfraRackLayout $Context $RackId
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.ColWidths[1] = 10; $sh.ColWidths[2] = 6; $sh.ColWidths[3] = 30; $sh.ColWidths[4] = 24; $sh.ColWidths[5] = 10
    $sh.ColWidths[6] = 3; $sh.ColWidths[7] = 8; $sh.ColWidths[8] = 20; $sh.ColWidths[9] = 24; $sh.ColWidths[10] = 10
    $sh.ColWidths[11] = 12; $sh.ColWidths[12] = 12

    Set-WtInfraSheetRowHeight $sh 1 26
    Set-WtInfraSheetCell $sh 1 1 "$($rl.RackName) 실장도 ($($rl.TotalU)U / $($rl.LocationName))" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 5)

    Set-WtInfraSheetRowHeight $sh 2 22
    Set-WtInfraSheetCell $sh 2 1 '0U 좌' 1
    Set-WtInfraSheetCell $sh 2 2 'U' 1
    Set-WtInfraSheetCell $sh 2 3 '전면 실장' 1
    Set-WtInfraSheetCell $sh 2 4 '후면 실장' 1
    Set-WtInfraSheetCell $sh 2 5 '0U 우' 1

    for ($u = $rl.TotalU; $u -ge 1; $u--) {
        $rowIdx = 3 + ($rl.TotalU - $u)
        Set-WtInfraSheetRowHeight $sh $rowIdx 16
        Set-WtInfraSheetCell $sh $rowIdx 2 $u 21 -Num
        Set-WtInfraSheetCell $sh $rowIdx 3 '' 2
        Set-WtInfraSheetCell $sh $rowIdx 4 '' 2
    }

    if ($rl.LeftPdus.Count) {
        $lpText = (@($rl.LeftPdus | ForEach-Object { "$($_.Name) ($($_.Feed))" })) -join "`n"
        Set-WtInfraSheetCell $sh 3 1 $lpText 20
        [void](Add-WtInfraSheetMerge $sh 3 1 (2 + $rl.TotalU) 1)
    }
    if ($rl.RightPdus.Count) {
        $rpText = (@($rl.RightPdus | ForEach-Object { "$($_.Name) ($($_.Feed))" })) -join "`n"
        Set-WtInfraSheetCell $sh 3 5 $rpText 14
        [void](Add-WtInfraSheetMerge $sh 3 5 (2 + $rl.TotalU) 5)
    }

    foreach ($sidePair in @(@($rl.FrontDevices, 3), @($rl.RearDevices, 4))) {
        $devArr = $sidePair[0]; $colNo = [int]$sidePair[1]
        foreach ($d in $devArr) {
            if ($d.UStart -lt 1 -or $d.UEnd -gt $rl.TotalU) { continue }
            $topRow = 3 + ($rl.TotalU - $d.UEnd)
            $botRow = 3 + ($rl.TotalU - $d.UStart)
            $stIdx = Get-WtInfraRackCatStyleIndex $d.Category $d.IsOtherTeam ($d.HasOverlap -or $d.OutOfRange)
            $lbl = "$($d.Name) ($($d.SizeU)U)"
            if ($d.IsOtherTeam) { $lbl += " [$($d.OwnerName)]" }
            if ($d.HasOverlap) { $lbl = "[겹침] $lbl" }
            if (Add-WtInfraSheetMerge $sh $topRow $colNo $botRow $colNo) {
                for ($rr = $topRow; $rr -le $botRow; $rr++) { Set-WtInfraSheetCell $sh $rr $colNo $(if ($rr -eq $topRow) { $lbl } else { '' }) $stIdx }
            } else {
                Set-WtInfraSheetCell $sh $topRow $colNo $lbl 8
            }
        }
    }

    Set-WtInfraSheetCell $sh 2 7 '랙 요약' 7
    [void](Add-WtInfraSheetMerge $sh 2 7 2 12)
    $sumRows = @(
        @('랙 이름', $rl.RackName, '위치', $rl.LocationName)
        @('사용 U', "$($rl.UsedU) / $($rl.TotalU)U ($($rl.UsedPct)%)", '장비 수', "인프라 $($rl.InfraCount) / 타팀 $($rl.OtherCount)")
        @('적용 전력', "$($rl.TotalEffectiveW) W ($($rl.TotalKw) kW)", '0U PDU', "좌 $($rl.LeftPdus.Count) / 우 $($rl.RightPdus.Count)")
    )
    $sr = 3
    foreach ($srow in $sumRows) {
        Set-WtInfraSheetCell $sh $sr 7 $srow[0] 9
        Set-WtInfraSheetCell $sh $sr 8 $srow[1] 2
        [void](Add-WtInfraSheetMerge $sh $sr 8 $sr 9)
        Set-WtInfraSheetCell $sh $sr 10 $srow[2] 9
        Set-WtInfraSheetCell $sh $sr 11 $srow[3] 2
        [void](Add-WtInfraSheetMerge $sh $sr 11 $sr 12)
        $sr++
    }
    if ($rl.Warnings.Count) {
        foreach ($w in $rl.Warnings) {
            Set-WtInfraSheetCell $sh $sr 7 $w 8
            [void](Add-WtInfraSheetMerge $sh $sr 7 $sr 12)
            $sr++
        }
    }
    $sr++
    $devHeaders = @('U', '장비명', '모델', '크기', '관리 주체', '전력(W)')
    for ($hi = 0; $hi -lt $devHeaders.Count; $hi++) { Set-WtInfraSheetCell $sh $sr (7 + $hi) $devHeaders[$hi] 1 }
    $sr++
    foreach ($d in $rl.AllUDevices) {
        Set-WtInfraSheetCell $sh $sr 7 "U$($d.UStart)" 21
        Set-WtInfraSheetCell $sh $sr 8 $d.Name 2
        Set-WtInfraSheetCell $sh $sr 9 $d.ModelLabel 2
        Set-WtInfraSheetCell $sh $sr 10 "$($d.SizeU)U" 3
        Set-WtInfraSheetCell $sh $sr 11 $d.OwnerName 2
        Set-WtInfraSheetCell $sh $sr 12 $d.Power.EffectiveW 3 -Num
        $sr++
    }
    $sh
}

function Build-WtInfraFaceSheet($Context, $Hw, [string]$SheetName) {
    $spec = Get-WtInfraHwLayoutSpec $Context $Hw
    $sh = New-WtInfraSheetBuilder $SheetName
    for ($c = 1; $c -le 12; $c++) { $sh.ColWidths[$c] = 12.0 }
    $sh.ColWidths[1] = 8; $sh.ColWidths[2] = 12; $sh.ColWidths[3] = 14; $sh.ColWidths[4] = 12
    $sh.ColWidths[5] = 18; $sh.ColWidths[6] = 18; $sh.ColWidths[7] = 14; $sh.ColWidths[8] = 18

    $r = 1
    Set-WtInfraSheetRowHeight $sh $r 26
    Set-WtInfraSheetCell $sh $r 1 "$($spec.Name) - $($spec.ModelLabel)" 6
    [void](Add-WtInfraSheetMerge $sh $r 1 $r 10)
    $r++

    $uInfo = if ($spec.SizeU -gt 0) { "$($spec.RackName) U$($spec.UStart) ($($spec.SizeU)U)" } else { "$($spec.RackName) 0U" }
    Set-WtInfraSheetCell $sh $r 1 '위치' 9; Set-WtInfraSheetCell $sh $r 2 "$($spec.LocationName) / $uInfo" 2; [void](Add-WtInfraSheetMerge $sh $r 2 $r 4)
    Set-WtInfraSheetCell $sh $r 5 '관리 IP' 9; Set-WtInfraSheetCell $sh $r 6 (Format-WtInfraMgmtIps $Hw) 4; [void](Add-WtInfraSheetMerge $sh $r 6 $r 7)
    Set-WtInfraSheetCell $sh $r 8 '시리얼' 9; Set-WtInfraSheetCell $sh $r 9 ([string]$Hw.serial) 4; [void](Add-WtInfraSheetMerge $sh $r 9 $r 10)
    $r += 2

    Set-WtInfraSheetCell $sh $r 1 '전면도 (Front)' 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 10); $r++
    if ($spec.FrontKind -eq 'bays' -and $spec.FrontBays.Count) {
        for ($rowIdx = 0; $rowIdx -lt $spec.FrontBayRows; $rowIdx++) {
            $rowBays = @($spec.FrontBays | Where-Object { $_.Row -eq $rowIdx } | Sort-Object Col)
            Set-WtInfraSheetRowHeight $sh $r 26
            foreach ($b in $rowBays) {
                $cc = $b.Col + 1
                if ($cc -gt 12) { continue }
                $txt = if ($b.Filled) { "B$($b.No)`n$($b.ShortCap)$(if ($b.IsSpare) { ' 스페어' })" } else { "B$($b.No)`n빈" }
                $st = if (-not $b.Filled) { 11 } elseif ($b.IsSpare) { 12 } else { 10 }
                Set-WtInfraSheetCell $sh $r $cc $txt $st
            }
            $r++
            $rowRaids = @($spec.FrontRaidGroups | Where-Object { $_.Row -eq $rowIdx })
            if ($rowRaids.Count) {
                Set-WtInfraSheetRowHeight $sh $r 18
                foreach ($rg in $rowRaids) {
                    $c1 = $rg.StartCol + 1; $c2 = [Math]::Min(12, $rg.EndCol + 1)
                    Set-WtInfraSheetCell $sh $r $c1 $rg.Label 13
                    [void](Add-WtInfraSheetMerge $sh $r $c1 $r $c2)
                }
                $r++
            }
        }
    } elseif ($spec.FrontKind -eq 'switch' -and $spec.FrontSwitch) {
        $ports = @($spec.FrontSwitch.Ports)
        $perRow = 12
        for ($i = 0; $i -lt $ports.Count; $i += $perRow) {
            Set-WtInfraSheetRowHeight $sh $r 20
            Set-WtInfraSheetRowHeight $sh ($r + 1) 14
            for ($k = 0; $k -lt $perRow -and ($i + $k) -lt $ports.Count; $k++) {
                $p = $ports[$i + $k]
                $st = if ($p.Connected) { Get-WtInfraUseStyleIndex $p.Use } else { 11 }
                Set-WtInfraSheetCell $sh $r ($k + 1) $p.DrawNo $st -Num
                Set-WtInfraSheetCell $sh ($r + 1) ($k + 1) $p.Name 27
            }
            $r += 2
        }
    } elseif ($spec.FrontKind -eq 'pdu' -and $spec.FrontOutlets.Count) {
        $perRow = 12
        for ($i = 0; $i -lt $spec.FrontOutlets.Count; $i += $perRow) {
            Set-WtInfraSheetRowHeight $sh $r 20
            for ($k = 0; $k -lt $perRow -and ($i + $k) -lt $spec.FrontOutlets.Count; $k++) {
                $op = $spec.FrontOutlets[$i + $k]
                $st = if ($op.Connected) { Get-WtInfraUseStyleIndex $op.Use } else { 11 }
                Set-WtInfraSheetCell $sh $r ($k + 1) $op.Name $st
            }
            $r++
        }
    } else {
        Set-WtInfraSheetCell $sh $r 1 '전면 구성 정보 없음' 2; [void](Add-WtInfraSheetMerge $sh $r 1 $r 6); $r++
    }
    $r++

    Set-WtInfraSheetCell $sh $r 1 '후면도 (Rear)' 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 10); $r++
    foreach ($mod in $spec.RearModules) {
        $mStyle = if ($mod.Kind -eq 'locked') { 28 } elseif ($mod.Kind -eq 'empty') { 11 } else { 9 }
        Set-WtInfraSheetRowHeight $sh $r 18
        Set-WtInfraSheetCell $sh $r 1 $mod.Title $mStyle
        [void](Add-WtInfraSheetMerge $sh $r 1 $r 3)
        if ($mod.Ports.Count) {
            $colCursor = 4
            $subRow = $r + 1
            Set-WtInfraSheetRowHeight $sh $subRow 14
            foreach ($p in $mod.Ports) {
                if ($colCursor -gt 12) {
                    $r += 2; $subRow = $r + 1; $colCursor = 4
                    Set-WtInfraSheetRowHeight $sh $r 18; Set-WtInfraSheetRowHeight $sh $subRow 14
                }
                $pStyle = if ($p.Connected) { Get-WtInfraUseStyleIndex $p.Use } else { 11 }
                $pDisp = if ($p.DrawNo -gt 0) { [string]$p.DrawNo } else { '' }
                Set-WtInfraSheetCell $sh $r $colCursor $pDisp $pStyle
                Set-WtInfraSheetCell $sh $subRow $colCursor $p.Name 27
                $colCursor++
            }
            $r += 2
        } else {
            $r++
        }
    }
    $r++

    Set-WtInfraSheetCell $sh $r 1 "포트 연결 표 ($($spec.PortRows.Count)건)" 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 9); $r++
    $pHeads = @('번호', '면', '포트명', '용도', '케이블 라벨', '상대 장비', '상대 포트', '규격', '비고')
    Set-WtInfraSheetRowHeight $sh $r 22
    for ($hi = 0; $hi -lt $pHeads.Count; $hi++) { Set-WtInfraSheetCell $sh $r ($hi + 1) $pHeads[$hi] 1 }
    $r++
    foreach ($pr in $spec.PortRows) {
        Set-WtInfraSheetRowHeight $sh $r 20
        Set-WtInfraSheetCell $sh $r 1 $pr.DrawNo (Get-WtInfraUseStyleIndex $pr.Use) -Num
        Set-WtInfraSheetCell $sh $r 2 $pr.Face 2
        Set-WtInfraSheetCell $sh $r 3 $pr.PortName 4
        Set-WtInfraSheetCell $sh $r 4 $pr.Use 2
        Set-WtInfraSheetCell $sh $r 5 ([string]$pr.Cable.Label) 5
        Set-WtInfraSheetCell $sh $r 6 ([string]$pr.Cable.PeerDevName) 2
        Set-WtInfraSheetCell $sh $r 7 ([string]$pr.Cable.PeerPort) 4
        Set-WtInfraSheetCell $sh $r 8 ([string]$pr.Cable.Media) 2
        Set-WtInfraSheetCell $sh $r 9 ([string]$pr.Cable.Note) 2
        $r++
    }
    $sh
}

function Build-WtInfraFloorSheet($Context, [string]$LocationId, [string]$SheetName) {
    $fm = Get-WtInfraFloorMetrics $Context $LocationId
    $plan = $fm.Plan
    $cols = [Math]::Max(4, [int]$plan.cols)
    $rows = [Math]::Max(4, [int]$plan.rows)
    $sh = New-WtInfraSheetBuilder $SheetName

    $sh.ColWidths[1] = 5.0
    for ($c = 1; $c -le $cols; $c++) { $sh.ColWidths[$c + 1] = 8.5 }
    Set-WtInfraSheetRowHeight $sh 1 26
    $wM = [Math]::Round($cols * 0.6, 1); $hM = [Math]::Round($rows * 0.6, 1)
    Set-WtInfraSheetCell $sh 1 1 "$($fm.LocationName) 상면도 (${cols}x${rows} 타일, ${wM}m x ${hM}m, 60x60cm)" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 ([Math]::Min($cols + 1, 14)))

    Set-WtInfraSheetRowHeight $sh 2 18
    Set-WtInfraSheetCell $sh 2 1 '' 9
    for ($c = 1; $c -le $cols; $c++) { Set-WtInfraSheetCell $sh 2 ($c + 1) $c 9 -Num }

    for ($r = 1; $r -le $rows; $r++) {
        $er = $r + 2
        Set-WtInfraSheetRowHeight $sh $er 26
        Set-WtInfraSheetCell $sh $er 1 $r 9 -Num
        for ($c = 1; $c -le $cols; $c++) { Set-WtInfraSheetCell $sh $er ($c + 1) '' 11 }
    }

    foreach ($it in @((Get-WtField $plan 'items'))) {
        $r1 = 3 + [int]$it.y; $c1 = 2 + [int]$it.x
        $r2 = [Math]::Min($rows + 2, $r1 + [Math]::Max(1, [int]$it.h) - 1)
        $c2 = [Math]::Min($cols + 1, $c1 + [Math]::Max(1, [int]$it.w) - 1)
        $isRack = ([string]$it.kind -ceq 'rack')
        $rm = if ($isRack -and $it.rackId -and $fm.RackMetricsById.ContainsKey([string]$it.rackId)) { $fm.RackMetricsById[[string]$it.rackId] } else { $null }
        $st = if (-not $isRack) { 9 } elseif ($rm -and $rm.Warnings.Count -gt 0) { 8 } else { 22 }
        $txt = if ($rm) { "$($rm.RackName)`n$($rm.UsedU)/$($rm.TotalU)U`n$([Math]::Round($rm.TotalKw, 1))kW" } else { [string]$it.label }
        if (Add-WtInfraSheetMerge $sh $r1 $c1 $r2 $c2) {
            for ($rr = $r1; $rr -le $r2; $rr++) {
                for ($cc = $c1; $cc -le $c2; $cc++) {
                    Set-WtInfraSheetCell $sh $rr $cc $(if ($rr -eq $r1 -and $cc -eq $c1) { $txt } else { '' }) $st
                }
            }
        }
    }

    foreach ($ai in @((Get-WtField $plan 'aisles'))) {
        $r1 = 3 + [int]$ai.y; $c1 = 2 + [int]$ai.x
        $r2 = [Math]::Min($rows + 2, $r1 + [Math]::Max(1, [int]$ai.h) - 1)
        $c2 = [Math]::Min($cols + 1, $c1 + [Math]::Max(1, [int]$ai.w) - 1)
        $st = if ([string]$ai.kind -ceq 'cold') { 22 } else { 28 }
        if (Add-WtInfraSheetMerge $sh $r1 $c1 $r2 $c2) {
            for ($rr = $r1; $rr -le $r2; $rr++) {
                for ($cc = $c1; $cc -le $c2; $cc++) {
                    Set-WtInfraSheetCell $sh $rr $cc $(if ($rr -eq $r1 -and $cc -eq $c1) { [string]$ai.label } else { '' }) $st
                }
            }
        }
    }

    $sr = $rows + 4
    Set-WtInfraSheetCell $sh $sr 1 '배치 랙 요약' 7
    [void](Add-WtInfraSheetMerge $sh $sr 1 $sr 8)
    $sr++
    $hdrs = @('랙 이름', '좌표(열,행)', '크기(cm)', '방향', '장비(인프라/타팀)', '사용 U', '적용 전력(W)', '전력(kW)')
    for ($hi = 0; $hi -lt $hdrs.Count; $hi++) { Set-WtInfraSheetCell $sh $sr ($hi + 1) $hdrs[$hi] 1 }
    $sr++
    foreach ($it in @((Get-WtField $plan 'items') | Where-Object { [string]$_.kind -ceq 'rack' })) {
        $rm = if ($it.rackId -and $fm.RackMetricsById.ContainsKey([string]$it.rackId)) { $fm.RackMetricsById[[string]$it.rackId] } else { $null }
        Set-WtInfraSheetCell $sh $sr 1 $(if ($rm) { $rm.RackName } else { [string]$it.label }) 2
        Set-WtInfraSheetCell $sh $sr 2 "$($it.x + 1), $($it.y + 1)" 4
        Set-WtInfraSheetCell $sh $sr 3 "$([int]$it.w * 60)x$([int]$it.h * 60)" 4
        Set-WtInfraSheetCell $sh $sr 4 ([string]$it.facing) 3
        Set-WtInfraSheetCell $sh $sr 5 $(if ($rm) { "$($rm.InfraCount) / $($rm.OtherCount)" } else { '-' }) 3
        Set-WtInfraSheetCell $sh $sr 6 $(if ($rm) { "$($rm.UsedU)/$($rm.TotalU)U" } else { '-' }) 3
        Set-WtInfraSheetCell $sh $sr 7 $(if ($rm) { $rm.TotalEffectiveW } else { 0 }) 3 -Num
        Set-WtInfraSheetCell $sh $sr 8 $(if ($rm) { $rm.TotalKw } else { 0 }) 3 -Num
        $sr++
    }
    $sh
}

function Build-WtInfraVmSheet($Context, [string]$SheetName) {
    $topo = Get-WtInfraVmTopology $Context
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 2
    $widths = @(16, 16, 16, 15, 16, 18, 15, 22, 8, 10, 10, 16, 12, 12)
    for ($i = 0; $i -lt $widths.Count; $i++) { $sh.ColWidths[$i + 1] = $widths[$i] }

    Set-WtInfraSheetRowHeight $sh 1 26
    Set-WtInfraSheetCell $sh 1 1 "VM 구성도 (클러스터 $($topo.ClusterCount) / 호스트 $($topo.HostCount) / VM $($topo.VmCount))" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 $widths.Count)

    Set-WtInfraSheetRowHeight $sh 2 22
    $hdrs = @('플랫폼', '클러스터', '호스트', '호스트 IP', '물리 HW', 'VM 호스트명', 'VM IP', 'OS', 'vCPU', 'vRAM(GB)', 'vDisk(GB)', '데이터스토어', '상태', 'EoSL')
    for ($hi = 0; $hi -lt $hdrs.Count; $hi++) { Set-WtInfraSheetCell $sh 2 ($hi + 1) $hdrs[$hi] 1 }

    $r = 3
    foreach ($cl in $topo.Clusters) {
        foreach ($h in $cl.Hosts) {
            if ($h.Vms.Count -eq 0) {
                Set-WtInfraSheetRowHeight $sh $r 20
                Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
                Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
                Set-WtInfraSheetCell $sh $r 3 $h.Hostname 4
                Set-WtInfraSheetCell $sh $r 4 $h.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 5 "$($h.HwName)$(if ($h.RackName) { " ($($h.RackName))" })" 2
                Set-WtInfraSheetCell $sh $r 6 '(소속 VM 없음)' 2
                $r++; continue
            }
            foreach ($vm in $h.Vms) {
                Set-WtInfraSheetRowHeight $sh $r 20
                Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
                Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
                Set-WtInfraSheetCell $sh $r 3 $h.Hostname 4
                Set-WtInfraSheetCell $sh $r 4 $h.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 5 "$($h.HwName)$(if ($h.RackName) { " ($($h.RackName))" })" 2
                Set-WtInfraSheetCell $sh $r 6 $vm.Hostname 4
                Set-WtInfraSheetCell $sh $r 7 $vm.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 8 $vm.OsName 2
                Set-WtInfraSheetCell $sh $r 9 $vm.Vcpu 3 -Num
                Set-WtInfraSheetCell $sh $r 10 $vm.VramGB 3 -Num
                Set-WtInfraSheetCell $sh $r 11 $vm.VdiskGB 3 -Num
                Set-WtInfraSheetCell $sh $r 12 $vm.DatastoreName 2
                Set-WtInfraSheetCell $sh $r 13 $vm.Status.Name 2
                Set-WtInfraSheetCell $sh $r 14 $vm.EoslDate $(if ($vm.IsEoslExpired) { 8 } else { 2 })
                $r++
            }
        }
        foreach ($uvm in $cl.UnassignedVms) {
            Set-WtInfraSheetRowHeight $sh $r 20
            Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
            Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
            Set-WtInfraSheetCell $sh $r 3 '(호스트 미지정)' 2
            Set-WtInfraSheetCell $sh $r 4 '' 4
            Set-WtInfraSheetCell $sh $r 5 '' 2
            Set-WtInfraSheetCell $sh $r 6 $uvm.Hostname 4
            Set-WtInfraSheetCell $sh $r 7 $uvm.PrimaryIp 4
            Set-WtInfraSheetCell $sh $r 8 $uvm.OsName 2
            Set-WtInfraSheetCell $sh $r 9 $uvm.Vcpu 3 -Num
            Set-WtInfraSheetCell $sh $r 10 $uvm.VramGB 3 -Num
            Set-WtInfraSheetCell $sh $r 11 $uvm.VdiskGB 3 -Num
            Set-WtInfraSheetCell $sh $r 12 $uvm.DatastoreName 2
            Set-WtInfraSheetCell $sh $r 13 $uvm.Status.Name 2
            Set-WtInfraSheetCell $sh $r 14 $uvm.EoslDate $(if ($uvm.IsEoslExpired) { 8 } else { 2 })
            $r++
        }
    }
    $sh.AutoFilterRef = "A2:$(Get-WtInfraColLetter $widths.Count)$([Math]::Max(2, $r - 1))"
    $sh
}

function ConvertTo-WtInfraXlsx {
    param(
        [Parameter(Mandatory)]$Context,
        [hashtable]$Include = $null,
        [switch]$IncludeHw,
        [switch]$IncludeOs,
        [switch]$IncludeCables,
        [switch]$IncludeRack,
        [switch]$IncludeFace,
        [switch]$IncludeFloor,
        [switch]$IncludeVm,
        [string]$RackId = '',
        [string]$HwId = '',
        [string[]]$RackIds = @(),
        [string[]]$HwIds = @(),
        $Profile = $null,
        [object[]]$HwColumns = $null,
        [object[]]$OsColumns = $null
    )
    Initialize-WtInfraHw $Context
    Initialize-WtInfraOs $Context
    Initialize-WtInfraCables $Context
    Initialize-WtInfraFloor $Context

    $defProf = Get-WtInfraExportDefaultProfile
    $profHw = if ($Profile) { @((Get-WtField $Profile 'HwColumns')) } else { @() }
    $profOs = if ($Profile) { @((Get-WtField $Profile 'OsColumns')) } else { @() }
    $hwCols = if ($HwColumns -and $HwColumns.Count) { $HwColumns } elseif ($profHw.Count) { $profHw } else { $defProf.HwColumns }
    $osCols = if ($OsColumns -and $OsColumns.Count) { $OsColumns } elseif ($profOs.Count) { $profOs } else { $defProf.OsColumns }

    $anySwitch = $IncludeHw -or $IncludeOs -or $IncludeCables -or $IncludeRack -or $IncludeFace -or $IncludeFloor -or $IncludeVm
    if ($null -ne $Include) {
        $doHw = [bool]$Include['Hw']
        $doOs = [bool]$Include['Os']
        $doCables = [bool]$Include['Cables']
        $doRack = [bool]$Include['Racks'] -or [bool]$Include['Rack']
        $doFace = [bool]$Include['Faces'] -or [bool]$Include['Face']
        $doFloor = [bool]$Include['Floor']
        $doVm = [bool]$Include['Vm']
    } elseif ($anySwitch) {
        $doHw = [bool]$IncludeHw; $doOs = [bool]$IncludeOs; $doCables = [bool]$IncludeCables
        $doRack = [bool]$IncludeRack; $doFace = [bool]$IncludeFace
        $doFloor = [bool]$IncludeFloor; $doVm = [bool]$IncludeVm
    } else {
        $doHw = $true; $doOs = $true; $doCables = $true; $doRack = $true; $doFace = $true; $doFloor = $true; $doVm = $true
    }

    $rkSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($r in @($RackIds)) { if ($r) { [void]$rkSet.Add($r) } }
    if ($RackId) { [void]$rkSet.Add($RackId) }
    $hwSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($h in @($HwIds)) { if ($h) { [void]$hwSet.Add($h) } }
    if ($HwId) { [void]$hwSet.Add($HwId) }

    $sheets = [Collections.Generic.List[object]]::new()
    $usedNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

    if ($doHw) {
        $sheets.Add((Build-WtInfraInventorySheet $Context $hwCols (Get-WtInfraSafeSheetName '운영현황_HW' $usedNames)))
    }
    if ($doOs) {
        $sheets.Add((Build-WtInfraInventorySheet -Os $Context $osCols (Get-WtInfraSafeSheetName '운영현황_OS_VM' $usedNames)))
    }
    if ($doCables) {
        $sheets.Add((Build-WtInfraCableSheet $Context (Get-WtInfraSafeSheetName '선번장' $usedNames)))
    }
    if ($doVm) {
        $sheets.Add((Build-WtInfraVmSheet $Context (Get-WtInfraSafeSheetName 'VM구성도' $usedNames)))
    }
    if ($doFloor) {
        foreach ($loc in @($Context.Lookups.locations)) {
            $sn = Get-WtInfraSafeSheetName "상면도_$($loc.name)" $usedNames
            $sheets.Add((Build-WtInfraFloorSheet $Context ([string]$loc.id) $sn))
        }
    }
    if ($doRack) {
        $targetRacks = if ($rkSet.Count -gt 0) {
            @($Context.Lookups.racks | Where-Object { $rkSet.Contains([string]$_.id) })
        } else {
            @($Context.Lookups.racks)
        }
        foreach ($rk in $targetRacks) {
            $sn = Get-WtInfraSafeSheetName "랙_$($rk.name)" $usedNames
            $sheets.Add((Build-WtInfraRackSheet $Context ([string]$rk.id) $sn))
        }
    }
    if ($doFace) {
        $targetHws = if ($hwSet.Count -gt 0) {
            @($Context.HwItems | Where-Object { $hwSet.Contains([string]$_.id) } | Sort-Object uStart -Descending)
        } elseif ($rkSet.Count -gt 0) {
            @($Context.HwItems | Where-Object { $rkSet.Contains([string]$_.rackId) } | Sort-Object uStart -Descending)
        } else {
            @($Context.HwItems | Select-Object -First 20)
        }
        foreach ($hw in $targetHws) {
            $uSt = [int](Get-WtField $hw 'uStart')
            $msVal = [string](Get-WtField $hw 'mountSide')
            $uPrefix = if ($uSt -ge 1 -and $msVal -notin '0U 좌', '0U 우', '선반', '바닥 (타워)') { "U$uSt " } else { '0U ' }
            $sn = Get-WtInfraSafeSheetName "$uPrefix$($hw.name)" $usedNames
            $sheets.Add((Build-WtInfraFaceSheet $Context $hw $sn))
        }
    }

    if (-not $sheets.Count) {
        $sheets.Add((Build-WtInfraInventorySheet $Context $hwCols (Get-WtInfraSafeSheetName '운영현황_HW' $usedNames)))
    }

    $ctOverrides = [Text.StringBuilder]::new()
    $wbSheets = [Text.StringBuilder]::new()
    $wbRels = [Text.StringBuilder]::new()
    $parts = [ordered]@{}

    for ($i = 0; $i -lt $sheets.Count; $i++) {
        $num = $i + 1
        $rid = "rId$($num + 1)"
        $sObj = $sheets[$i]
        $escapedName = ConvertTo-WtInfraXmlText $sObj.Name
        [void]$ctOverrides.Append("<Override PartName=`"/xl/worksheets/sheet$num.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>")
        [void]$wbSheets.Append("<sheet name=`"$escapedName`" sheetId=`"$num`" r:id=`"$rid`"/>")
        [void]$wbRels.Append("<Relationship Id=`"$rid`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$num.xml`"/>")
        $parts["xl/worksheets/sheet$num.xml"] = ConvertTo-WtInfraSheetXml $sObj
    }

    $parts['[Content_Types].xml'] = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        $ctOverrides.ToString() +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
        '</Types>'

    $parts['_rels/.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'

    $parts['xl/workbook.xml'] = '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        "<sheets>$($wbSheets.ToString())</sheets></workbook>"

    $parts['xl/_rels/workbook.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        $wbRels.ToString() + '</Relationships>'

    $parts['xl/styles.xml'] = New-WtInfraXlsxStylesXml
    $parts['docProps/core.xml'] = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>WorkTool</dc:creator><cp:lastModifiedBy>WorkTool</cp:lastModifiedBy></cp:coreProperties>'
    $parts['docProps/app.xml'] = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>WorkTool</Application></Properties>'

    $mem = [IO.MemoryStream]::new()
    try {
        $zip = [IO.Compression.ZipArchive]::new($mem, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $utf8 = [Text.UTF8Encoding]::new($false)
            foreach ($entryName in $parts.Keys) {
                $ent = $zip.CreateEntry($entryName, [IO.Compression.CompressionLevel]::Optimal)
                $ent.LastWriteTime = $script:exportZipTime
                $xmlBytes = $utf8.GetBytes("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n$($parts[$entryName])")
                $st = $ent.Open()
                try { $st.Write($xmlBytes, 0, $xmlBytes.Length) } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
        , $mem.ToArray()
    } finally { $mem.Dispose() }
}

Export-ModuleMember -Function Get-WtInfraExportDefaultProfile, ConvertTo-WtInfraXlsx
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraExport.psm1 끝 ----

# ---- addons\workflows\infra\InfraHwView.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraHwView' -ScriptBlock {
# 하드웨어(HW) 상세 보기 · 편집 화면 및 펌웨어 · 유지보수 · 전력 · 베이/RAID 모달.
# 보기 모드는 100% 읽기 전용, 편집 모드에서만 Draft를 수정하고 [저장] 한 곳에서 Diff/이력/저장을 실행한다.

$ErrorActionPreference = 'Stop'

function Get-WtInfraLookupOptions($Context, [string]$Table, [string]$ParentKey = '', [string]$ParentVal = '') {
    $out = [Collections.Generic.List[object]]::new()
    foreach ($entry in @($Context.Lookups.$Table)) {
        if ($ParentKey -and $ParentVal -and ([string](Get-WtField $entry $ParentKey) -cne $ParentVal)) { continue }
        $sub = ''
        if ($Table -eq 'racks') { $sub = Get-WtInfraLookupName $Context 'locations' ([string](Get-WtField $entry 'locationId')) }
        elseif ($Table -eq 'clusters') { $sub = Get-WtInfraLookupName $Context 'platforms' ([string](Get-WtField $entry 'platformId')) }
        $out.Add([pscustomobject]@{ Value = [string]$entry.id; Label = [string]$entry.name; Sub = $sub })
    }
    $out.ToArray()
}

function Get-WtInfraModelOptions($Context, [string]$Category = '') {
    $items = if ($Category) { Find-WtInfraCatalogItems -Catalog $Context.Catalog -Kind 'models' -Category $Category } else { $Context.Catalog.Models }
    @(foreach ($m in $items) {
        [pscustomobject]@{ Value = [string]$m.id; Label = (Get-WtInfraModelLabel $m); Sub = "$($m.category) / $($m.sizeU)U" }
    })
}

function Get-WtInfraPartOptions($Context, [string[]]$Cats = @()) {
    $out = [Collections.Generic.List[object]]::new()
    foreach ($p in $Context.Catalog.Parts) {
        if ($Cats.Count -and [string]$p.cat -notin $Cats) { continue }
        $subParts = @($p.cat)
        if ([int]$p.powerW -gt 0) { $subParts += "$($p.powerW)W" }
        if ([int](Get-WtField $p 'ratedW') -gt 0) { $subParts += "정격 $($p.ratedW)W" }
        $out.Add([pscustomobject]@{ Value = [string]$p.id; Label = (Get-WtInfraPartLabel $p); Sub = ($subParts -join ' / ') })
    }
    $out.ToArray()
}

# ---- HW 보조 모달 (펌웨어 · 유지보수 · 전력 · 베이/RAID 편집)
function Show-WtInfraHwFirmwareModal($Hw, [bool]$Editable = $false, [scriptblock]$OnApply = $null) {
    $fw = Get-WtField $Hw 'firmware'
    $fields = [ordered]@{ bios = 'BIOS'; bmc = 'BMC, iLO, iDRAC'; raid = 'RAID 컨트롤러'; nic = 'NIC, HBA'; other = '기타' }
    $modal = New-WtEditModal "$($Hw.name) 펌웨어" 520 $(if ($Editable) { 344 } else { 360 })
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(16)
    if (-not $Editable) {
        [void]$box.Children.Add((New-WtInfraFacts @(, @(foreach ($k in $fields.Keys) { @{ Label = $fields[$k]; Value = [string](Get-WtField $fw $k); Mono = $true } })) 136))
        Add-WtInfraModalButtons $modal
    } else {
        $f = @{}
        [void]$box.Children.Add((New-WtInfraKvGrid @(foreach ($k in $fields.Keys) { $f[$k] = New-WtInfraTextBox ([string](Get-WtField $fw $k)) -Mono; @{ Label = $fields[$k]; Control = $f[$k] } }) 2))
        Add-WtInfraModalButtons $modal '적용' {
            param($s, $e)
            $t = $s.Tag
            foreach ($k in $t.F.Keys) { Set-WtField $t.Fw $k $t.F[$k].Text.Trim() }
            $t.W.Close()
            if ($t.OnApply) { & $t.OnApply }
        } @{ W = $modal.Window; Fw = $fw; F = $f; OnApply = $OnApply }
        Set-WtInfraFirstFocus $modal.Window $f.bios
    }
    $modal.Body.Child = $box
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraHwMaintModal($Context, $Hw, [bool]$Editable = $false, [scriptblock]$OnApply = $null) {
    $m = Get-WtField $Hw 'maintenance'
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $refEoS = if ($model) { [string](Get-WtField $model 'refEoS') } else { '' }
    $refEoSL = if ($model) { [string](Get-WtField $model 'refEoSL') } else { '' }
    $val = { param($k) [string](Get-WtField $m $k) }

    $modal = New-WtEditModal "$($Hw.name) 유지보수" 640 $(if ($Editable) { 520 } else { 440 })
    $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)
    if (-not $Editable) {
        [void](Add-WtInfraSection $box '도입' @() (New-WtInfraFacts @(
            @(, @{ Label = '도입일'; Value = (& $val 'introducedDate') }),
            @(, @{ Label = '제조사 워런티'; Value = (& $val 'warrantyEnd') })
        ) 96))
        [void](Add-WtInfraSection $box '유지보수 계약' @() (New-WtInfraFacts @(
            @(@{ Label = '업체'; Value = (Get-WtInfraLookupName $Context 'maintainers' (& $val 'maintainerId')) }, @{ Label = '계약번호'; Value = (& $val 'maContract') }),
            @(@{ Label = '시작일'; Value = (& $val 'maStart') }, @{ Label = '만료일'; Value = (& $val 'maEnd') })
        ) 96))
        [void](Add-WtInfraSection $box 'EoS / EoSL' @() (New-WtInfraFacts @(
            @(@{ Label = '확정 EoS'; Value = (& $val 'eosConfirmed') }, @{ Label = '확정 EoSL'; Value = (& $val 'eoslConfirmed') }),
            @(@{ Label = '참고 EoS'; Value = $refEoS }, @{ Label = '참고 EoSL'; Value = $refEoSL })
        ) 96))
        Add-WtInfraModalButtons $modal
    } else {
        $f = @{}
        foreach ($k in 'introducedDate', 'warrantyEnd', 'maContract', 'maStart', 'maEnd', 'eosConfirmed', 'eoslConfirmed') { $f[$k] = New-WtInfraTextBox (& $val $k) }
        $fMaint = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'maintainers') -SelectedValue (& $val 'maintainerId') -AllowEmpty
        [void](Add-WtInfraSection $box '도입' @() (New-WtInfraKvGrid @(
            @{ Label = '도입일'; Control = $f.introducedDate }
            @{ Label = '제조사 워런티 만료'; Control = $f.warrantyEnd }
        ) 2))
        [void](Add-WtInfraSection $box '유지보수 계약' @() (New-WtInfraKvGrid @(
            @{ Label = '업체'; Control = $fMaint.Root }
            @{ Label = '계약번호'; Control = $f.maContract }
            @{ Label = '시작일'; Control = $f.maStart }
            @{ Label = '만료일'; Control = $f.maEnd }
        ) 2))
        [void](Add-WtInfraSection $box 'EoS / EoSL' @() (New-WtInfraKvGrid @(
            @{ Label = "확정 EoS$(if ($refEoS) { " (참고 $refEoS)" })"; Control = $f.eosConfirmed }
            @{ Label = "확정 EoSL$(if ($refEoSL) { " (참고 $refEoSL)" })"; Control = $f.eoslConfirmed }
        ) 2))
        Add-WtInfraModalButtons $modal '적용' {
            param($s, $e)
            $t = $s.Tag
            foreach ($k in $t.F.Keys) { Set-WtField $t.M $k $t.F[$k].Text.Trim() }
            Set-WtField $t.M 'maintainerId' (& $t.Maint.GetValue)
            $t.W.Close()
            if ($t.OnApply) { & $t.OnApply }
        } @{ W = $modal.Window; M = $m; F = $f; Maint = $fMaint; OnApply = $OnApply }
        Set-WtInfraFirstFocus $modal.Window $f.introducedDate
    }
    $sv.Content = $box
    $modal.Body.Child = $sv
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraHwPowerModal($Context, $Hw) {
    $pwr = Get-WtInfraHwPower $Context $Hw
    $w = { param($n) "$('{0:N0}' -f $n) W" }
    $used = if ($null -ne $pwr.MeasuredW) { $pwr.MeasuredW } else { $pwr.AcEstW }
    $modal = New-WtEditModal "$($Hw.name) 전력" 640 ([Math]::Max(360, [Math]::Min(600, 272 + 32 * $pwr.Breakdown.Count)))
    $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)
    $applied = @{ Label = "적용 전력 ($(if ($null -ne $pwr.MeasuredW) { '실측' } else { '추정' }))"; Value = (& $w $used) }
    if ($pwr.SafeLimitW -gt 0) { $applied.Percent = 100.0 * $used / $pwr.SafeLimitW; $applied.Note = "한도의 $([int][Math]::Round($applied.Percent))%" }
    [void]$box.Children.Add((New-WtInfraFactStrip @(
        $applied
        @{ Label = '이중화 안전 한도'; Value = $(if ($pwr.SafeLimitW -gt 0) { & $w $pwr.SafeLimitW } else { 'PSU 미입력' }); Note = $(if ($pwr.SafeLimitW -gt 0) { "$('{0:N0}' -f $pwr.PsuRatedW) W x $($pwr.PsuQty), $($pwr.Redundancy)" }) }
        @{ Label = '계산'; Value = "DC $(& $w $pwr.DcW)"; Note = "AC 추정 $(& $w $pwr.AcEstW) (효율 90%)" }
    )))
    if ($pwr.OverLimit) {
        $bn = (New-WtInfraBanner '적용 전력이 PSU 이중화 안전 한도를 넘습니다.' 'warn').Root
        $bn.Margin = [Windows.Thickness]::new(12, 0, 12, 12)
        [void]$box.Children.Add($bn)
    }
    if ($pwr.Breakdown.Count) {
        [void](Add-WtInfraSection $box '부품별 DC 전력' @() (New-WtInfraTable -Columns @(
            @{ Header = '항목'; Width = '*'; MinWidth = 220 }
            @{ Header = '수량'; Width = 72; Align = 'Right' }
            @{ Header = '하나'; Width = 88; Align = 'Right' }
            @{ Header = '합계'; Width = 96; Align = 'Right' }
        ) -Rows @(foreach ($b in $pwr.Breakdown) { , @($b.Item, "$($b.Qty)", $(if ($b.UnitW -gt 0) { & $w $b.UnitW } else { '' }), (& $w $b.TotalW)) })))
    }
    $sv.Content = $box
    $modal.Body.Child = $sv
    Add-WtInfraModalButtons $modal
    [void]$modal.Window.ShowDialog()
}

function Get-WtInfraBayTargets([string]$Text, $Combos) {
    $set = [Collections.Generic.HashSet[int]]::new()
    foreach ($n in $(if ($Text.Trim()) { Expand-WtInfraBaySpec $Text } else { $Combos | ForEach-Object { $_.Bay } })) { [void]$set.Add([int]$n) }
    , $set
}

function Sync-WtInfraRaidRows($Rs) {
    for ($i = 0; $i -lt $Rs.Rows.Count -and $i -lt $Rs.List.Count; $i++) {
        $ed = $Rs.Rows[$i]
        $Rs.List[$i] = [pscustomobject][ordered]@{
            name = $ed.Name.Text.Trim()
            controller = [string]$ed.Ctrl.SelectedItem
            level = (& $ed.Lvl.GetValue)
            bays = $ed.Bays.Text.Trim()
            spareBays = $ed.Spare.Text.Trim()
            size = $ed.Size.Text.Trim()
            cachePolicy = $ed.Cache.Text.Trim()
        }
    }
}

function Update-WtInfraRaidRows($Rs) {
    $Rs.Rows.Clear()
    $rows = @(for ($i = 0; $i -lt $Rs.List.Count; $i++) {
        $r = $Rs.List[$i]
        $lvlOpts = @($Rs.Const.RaidLevels | ForEach-Object { [pscustomobject]@{ Value = $_; Label = $_; Sub = '' } })
        $ed = @{
            Name = New-WtInfraTextBox ([string](Get-WtField $r 'name'))
            Ctrl = New-WtInfraComboBox $Rs.Const.RaidControllers ([string](Get-WtField $r 'controller'))
            Lvl = New-WtInfraSearchCombo -Options $lvlOpts -SelectedValue ([string](Get-WtField $r 'level')) -AllowCustom
            Bays = New-WtInfraTextBox ([string](Get-WtField $r 'bays'))
            Spare = New-WtInfraTextBox ([string](Get-WtField $r 'spareBays'))
            Size = New-WtInfraTextBox ([string](Get-WtField $r 'size'))
            Cache = New-WtInfraTextBox ([string](Get-WtField $r 'cachePolicy'))
        }
        $Rs.Rows.Add($ed)
        $del = New-WtButton '' -Kind Icon -Icon 0xE74D -ToolTip 'RAID 삭제'
        [Windows.Automation.AutomationProperties]::SetName($del, "$($i + 1)행 RAID 삭제")
        Set-WtResource $del 'Foreground' 'B.Text.Tertiary'
        $del.Tag = @{ Rs = $Rs; Index = $i }
        $del.Add_Click({ param($s, $e) $t = $s.Tag; Sync-WtInfraRaidRows $t.Rs; $t.Rs.List.RemoveAt($t.Index); Update-WtInfraRaidRows $t.Rs })
        , @($ed.Name, $ed.Lvl.Root, $ed.Bays, $ed.Spare, $ed.Size, $ed.Ctrl, $ed.Cache, $del)
    })
    $Rs.Host.Child = if ($rows.Count) {
        New-WtInfraTable -Columns @(
            @{ Header = '이름'; Width = '1.2*'; MinWidth = 120 }
            @{ Header = '레벨'; Width = 136 }
            @{ Header = '베이'; Width = 96 }
            @{ Header = '스페어'; Width = 88 }
            @{ Header = '용량'; Width = 112 }
            @{ Header = '제어'; Width = 136 }
            @{ Header = '캐시, 정책'; Width = '*'; MinWidth = 112 }
            @{ Header = ''; Width = 48; Align = 'Right' }
        ) -Rows $rows
    } else {
        $none = New-WtText 'RAID 구성이 없습니다.' 'T.CaptionMuted'
        $none.Margin = [Windows.Thickness]::new(12, 8, 12, 0)
        $none
    }
}

function Show-WtInfraHwRaidModal($Context, $Draft, [scriptblock]$OnApply) {
    $modal = New-WtEditModal "$($Draft.name) 베이 / RAID" 920 640
    $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)

    $rs = @{ List = [Collections.Generic.List[object]]::new(); Rows = [Collections.Generic.List[object]]::new(); Const = (Get-WtInfraConstants); Host = [Windows.Controls.Border]::new() }
    foreach ($r in @((Get-WtField $Draft 'raids'))) { if ($r) { $rs.List.Add((Copy-WtItem $r)) } }
    $rs.Host.Tag = 'table'
    Update-WtInfraRaidRows $rs
    $addBtn = New-WtButton 'RAID 추가' -Kind Link -Icon 0xE710
    $addBtn.Tag = $rs
    $addBtn.Add_Click({
        param($s, $e)
        $rs = $s.Tag
        Sync-WtInfraRaidRows $rs
        $rs.List.Add([pscustomobject][ordered]@{ name = "VD$($rs.List.Count)"; controller = 'HW RAID'; level = 'RAID 1'; bays = ''; spareBays = ''; size = ''; cachePolicy = '' })
        Update-WtInfraRaidRows $rs
        [void]$rs.Rows[-1].Name.Focus()
    })
    [void](Add-WtInfraSection $box 'RAID 구성' @($addBtn) $rs.Host)

    $diskOpts = Get-WtInfraPartOptions $Context @('DISK')
    $bayCombos = [Collections.Generic.List[object]]::new()
    $bays = @((Get-WtField $Draft 'bays') | Where-Object { $_ })
    if ($bays.Count) {
        $bulkDisk = New-WtInfraSearchCombo -Options $diskOpts -Placeholder '디스크' -AllowEmpty
        $bulkRange = New-WtInfraTextBox ''
        $bulkBtn = New-WtButton '한꺼번에 넣기'
        $bulk = New-WtInfraKvGrid @(
            @{ Label = '디스크'; Control = $bulkDisk.Root }
            @{ Label = '베이 (1-8, 12. 비우면 전체)'; Control = $bulkRange }
            @{ Label = ' '; Control = $bulkBtn }
        ) 3 -Weights 3, 2, 1.2
        $pairs = @(foreach ($b in $bays) {
            $c = New-WtInfraSearchCombo -Options $diskOpts -SelectedValue ([string]$b.partId) -Placeholder '비어 있음' -AllowEmpty
            $bayCombos.Add(@{ Bay = [int]$b.bay; Combo = $c })
            @{ Label = "베이 $($b.bay)"; Control = $c.Root }
        })
        $bulkBtn.Tag = @{ Disk = $bulkDisk; Range = $bulkRange; Combos = $bayCombos }
        $bulkBtn.Add_Click({
            param($s, $e)
            $t = $s.Tag
            $part = & $t.Disk.GetValue
            $targets = Get-WtInfraBayTargets $t.Range.Text $t.Combos
            foreach ($bc in $t.Combos) { if ($targets.Contains($bc.Bay)) { & $bc.Combo.SetValue $part } }
        })
        [void](Add-WtInfraSection $box '디스크 베이' @() @($bulk, (New-WtInfraKvGrid $pairs 3)) -Count "$($bays.Count)개")
    }
    $sv.Content = $box
    $modal.Body.Child = $sv

    Add-WtInfraModalButtons $modal '적용' {
        param($s, $e)
        $t = $s.Tag
        Sync-WtInfraRaidRows $t.Rs
        Set-WtField $t.Draft 'bays' @(foreach ($bc in $t.BayCombos) { [pscustomobject][ordered]@{ bay = $bc.Bay; partId = (& $bc.Combo.GetValue) } })
        Set-WtField $t.Draft 'raids' @($t.Rs.List | Where-Object { $_.name -or $_.bays })
        $t.Window.Close()
        if ($t.OnApply) { & $t.OnApply }
    } @{ Rs = $rs; BayCombos = $bayCombos; Draft = $Draft; Window = $modal.Window; OnApply = $OnApply }
    [void]$modal.Window.ShowDialog()
}

# ---- HW 메인 뷰 렌더러 (읽기 전용 / 편집 모드)
function Set-WtInfraOptionalField($Obj, [string]$Name, $Value) {
    $empty = ($null -eq $Value) -or ($Value -is [string] -and -not $Value) -or ($Value -is [array] -and $Value.Count -eq 0)
    if (-not $empty) { Set-WtField $Obj $Name $Value; return }
    if ($Obj -is [Collections.IDictionary]) { $Obj.Remove($Name) }
    elseif ($Obj.PSObject.Properties[$Name]) { $Obj.PSObject.Properties.Remove($Name) }
}

function Get-WtInfraShortSlotName([string]$Slot) {
    $short = ($Slot -replace '\s*\([^)]*\)', '').Trim()
    if ($short) { $short } else { $Slot }
}

function Get-WtInfraHwPortGroups($Context, $Hw) {
    $hwId = [string](Get-WtField $Hw 'id')
    $cab = @{}
    foreach ($dc in @(Get-WtInfraDeviceCables $Context $hwId -FromIndex)) {
        $k = Get-WtInfraPortKey $hwId ([string]$dc.MyPort)
        if (-not $cab.ContainsKey($k)) { $cab[$k] = $dc }
    }
    $meta = [ordered]@{}
    foreach ($pm in @((Get-WtField $Hw 'portMeta'))) {
        if ($pm -and [string]$pm.port) { $meta[(Get-WtInfraPortKey $hwId ([string]$pm.port))] = $pm }
    }
    $notes = @{}
    foreach ($ss in @(Get-WtInfraHwSlotStates $Context $Hw)) { if ($ss.Note) { $notes[$ss.Slot] = $ss.Note } }
    $groups = [ordered]@{}
    $known = [Collections.Generic.HashSet[string]]::new()
    $add = {
        param([string]$Key, [string]$Sub, [string]$Tip, [string]$Name, [bool]$Disabled)
        if (-not $groups.Contains($Key)) { $groups[$Key] = @{ Name = $Key; Sub = $Sub; Tip = $Tip; Ports = [Collections.Generic.List[object]]::new() } }
        $k = Get-WtInfraPortKey $hwId $Name
        [void]$known.Add($k)
        $groups[$Key].Ports.Add(@{ Name = $Name; Disabled = $Disabled; Cable = $cab[$k]; Meta = $meta[$k] })
    }
    foreach ($pe in @(Get-WtInfraHwPortEntries $Context $Hw)) {
        if ($pe.Slot) {
            $sub = if ($notes.ContainsKey($pe.Slot)) { "$($pe.PartName) ($($notes[$pe.Slot]))" } else { $pe.PartName }
            & $add (Get-WtInfraShortSlotName $pe.Slot) $sub "$($pe.Slot)`n$sub" $pe.Name $pe.Disabled
        } else {
            & $add $pe.Group '' '' $pe.Name $false
        }
    }
    foreach ($k in @($cab.Keys)) { if (-not $known.Contains($k)) { & $add '기타 포트' '' '' ([string]$cab[$k].MyPort) $false } }
    foreach ($k in @($meta.Keys)) { if (-not $known.Contains($k)) { & $add '기타 포트' '' '' ([string]$meta[$k].port) $false } }
    @($groups.Values)
}

function New-WtInfraHwJumpLink([string]$Text, $Callbacks, [string]$HwId, [string]$Port, [switch]$Own) {
    $lnk = New-WtInfraLinkButton $Text
    if ($Own) {
        Set-WtResource $lnk 'FontFamily' 'Font.Mono'
        Set-WtResource $lnk 'Foreground' 'B.Text.Primary'
        $lnk.ToolTip = '도면에서 보기'
    }
    if ($HwId) { Set-WtInfraCallback $lnk $Callbacks 'OnJumpFace' @($HwId, $Port) }
    $lnk
}

$script:onPortCable = {
    param($s, $e)
    $t = $s.Tag
    if ($t.Cable) { Show-WtInfraCableModal -Context $t.Ps.Ctx -Existing $t.Cable.Cable -OnSaved $t.Ps.Cb.OnCableChanged }
    else { Show-WtInfraCableModal -Context $t.Ps.Ctx -DefaultADevId $t.Ps.HwId -DefaultAPort $t.Port -OnSaved $t.Ps.Cb.OnCableChanged }
}

function New-WtInfraHwPortRow($Ps, $Port) {
    $metaTxt = if ($Port.Meta) { (@([string]$Port.Meta.mac, [string]$Port.Meta.wwpn) | Where-Object { $_ }) -join ' / ' } else { '' }
    if ($Port.Disabled) { $cells = @((New-WtInfraQuietText $Port.Name), '', (New-WtInfraQuietText 'CPU 증설 필요'), $metaTxt, '') }
    else {
        $c = $Port.Cable
        $peer = if ($c) { New-WtInfraHwJumpLink "$($c.PeerDevName) / $($c.PeerPort)" $Ps.Cb $c.PeerDevId $c.PeerPort } else { New-WtInfraQuietText '미연결' }
        $act = New-WtButton '' -Kind Icon -Icon $(if ($c) { 0xE70F } else { 0xE71B }) -ToolTip $(if ($c) { '케이블 수정' } else { '케이블 연결' })
        Set-WtResource $act 'Foreground' 'B.Text.Tertiary'
        [Windows.Automation.AutomationProperties]::SetName($act, "$($Port.Name) $($act.ToolTip)")
        $act.Tag = @{ Ps = $Ps; Port = $Port.Name; Cable = $c }
        $act.Add_Click($script:onPortCable)
        $cells = @((New-WtInfraHwJumpLink $Port.Name $Ps.Cb $Ps.HwId $Port.Name -Own), (New-WtInfraUseMark $(if ($c) { $c.Use } else { '' })), $peer, $metaTxt, $act)
    }
    if ($Ps.HasMeta) { , $cells } else { , @($cells[0], $cells[1], $cells[2], $cells[4]) }
}

function Update-WtInfraHwPortTable($Ps) {
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($g in $Ps.Groups) {
        $ports = @($g.Ports)
        $linked = @($ports | Where-Object { $_.Cable }).Count
        $rows.Add(@{ Group = $g.Name; Note = $g.Sub; Tip = $g.Tip; Right = "$linked / $($ports.Count) 연결" })
        $hidden = 0
        if ($ports.Count -gt 12 -and -not $Ps.Expanded.ContainsKey($g.Name)) {
            $shown = @($ports | Where-Object { $_.Cable -or $_.Meta })
            $hidden = $ports.Count - $shown.Count
            $ports = $shown
        }
        foreach ($p in $ports) { $rows.Add((New-WtInfraHwPortRow $Ps $p)) }
        if ($hidden -gt 0) {
            $more = New-WtInfraLinkButton "미연결 $($hidden)개"
            $more.ToolTip = '미연결 포트 펼치기'
            $more.Tag = @{ Ps = $Ps; Group = $g.Name }
            $more.Add_Click({ param($s, $e) $s.Tag.Ps.Expanded[$s.Tag.Group] = $true; Update-WtInfraHwPortTable $s.Tag.Ps })
            $rows.Add(@($more))
        }
    }
    $cols = @(
        @{ Header = '포트'; Width = 128 }
        @{ Header = '용도'; Width = 120 }
        @{ Header = '연결 상대'; Width = '*'; MinWidth = 180 }
        if ($Ps.HasMeta) { @{ Header = 'MAC / WWPN'; Width = 176; Mono = $true } }
        @{ Header = ''; Width = 48; Align = 'Right' }
    )
    $Ps.Host.Child = New-WtInfraTable -Columns $cols -Rows $rows.ToArray()
}

function Add-WtInfraHwPortSection($Panel, $Context, $Hw, $Callbacks, $Groups) {
    $slots = @(Get-WtInfraHwSlotStates $Context $Hw)
    $idle = @($slots | Where-Object { $_.Enabled -and -not $_.PartId } | ForEach-Object { Get-WtInfraShortSlotName $_.Slot })
    $locked = @($slots | Where-Object { -not $_.Enabled -and -not $_.PartId } | ForEach-Object { Get-WtInfraShortSlotName $_.Slot })
    $sum = @($(if ($idle.Count) { "빈 슬롯 $($idle -join ', ')" }), $(if ($locked.Count) { "CPU 증설 필요 $($locked -join ', ')" })) | Where-Object { $_ }
    $content = [Collections.Generic.List[object]]::new()
    if ($Groups.Count) {
        $tableHost = [Windows.Controls.Border]::new()
        $tableHost.Tag = 'table'
        $hasMeta = [bool]@($Groups | ForEach-Object { $_.Ports } | Where-Object { $_.Meta }).Count
        $ps = @{ Ctx = $Context; HwId = [string]$Hw.id; Cb = $Callbacks; Groups = $Groups; HasMeta = $hasMeta; Expanded = @{}; Host = $tableHost }
        Update-WtInfraHwPortTable $ps
        $content.Add($tableHost)
    } else { $content.Add((New-WtText '포트 정보가 없습니다.' 'T.Sub')) }
    if ($sum) { $content.Add((New-WtText ($sum -join ' / ') 'T.CaptionMuted')) }
    $addBtn = New-WtButton '케이블 추가' -Kind Link -Icon 0xE710
    $addBtn.Tag = @{ Ctx = $Context; HwId = [string]$Hw.id; Cb = $Callbacks }
    $addBtn.Add_Click({ param($s, $e) Show-WtInfraCableModal -Context $s.Tag.Ctx -DefaultADevId $s.Tag.HwId -OnSaved $s.Tag.Cb.OnCableChanged })
    [void](Add-WtInfraSection $Panel '슬롯 및 포트' @($addBtn) $content.ToArray())
}

function New-WtInfraSlotEditTable($Context, $Hw, [string[]]$Cats, [string]$SlotHeader, [string]$PartHeader, [scriptblock]$OnChange) {
    $opts = Get-WtInfraPartOptions $Context $Cats
    $eds = [Collections.Generic.List[object]]::new()
    $rows = @(foreach ($ss in @(Get-WtInfraHwSlotStates $Context $Hw)) {
        $sc = New-WtInfraSearchCombo -Options $opts -SelectedValue $ss.PartId -AllowEmpty -OnChange $OnChange
        $sn = New-WtInfraTextBox $ss.Note
        $ports = [string]$ss.Ports
        if (-not $ss.Enabled) {
            $sc.Button.IsEnabled = $false; $sn.IsEnabled = $false
            $ports = New-WtInfraQuietText "CPU $($ss.MinCpu)개 필요"
        }
        $eds.Add(@{ Slot = $ss.Slot; MinCpu = $ss.MinCpu; Combo = $sc; Note = $sn })
        $short = Get-WtInfraShortSlotName $ss.Slot
        $slotTb = New-WtText $short 'T.Body'
        $slotTb.TextWrapping = 'NoWrap'; $slotTb.TextTrimming = 'CharacterEllipsis'; $slotTb.ToolTip = $ss.Slot
        if ($ss.Slot -match '\(([^)]*)\)') { Add-WtInfraCaptionRun $slotTb $Matches[1] }
        , @($slotTb, $sc.Root, $ports, $sn)
    })
    if (-not $rows.Count) { return $null }
    @{
        Eds = $eds.ToArray()
        Table = New-WtInfraTable -Columns @(
            @{ Header = $SlotHeader; Width = 192 }
            @{ Header = $PartHeader; Width = '*'; MinWidth = 220 }
            @{ Header = '포트'; Width = 120 }
            @{ Header = '비고'; Width = 152 }
        ) -Rows $rows
    }
}

function Add-WtInfraMgmtIpRow($St, [string]$Role, [string]$Ip) {
    $row = [Windows.Controls.DockPanel]::new()
    $row.LastChildFill = $false
    $roleBox = New-WtInfraTextBox $Role
    $roleBox.Width = 152; $roleBox.ToolTip = '역할 (iLO, SP A)'
    $ipBox = New-WtInfraTextBox $Ip -Mono
    $ipBox.Width = 208; $ipBox.Margin = [Windows.Thickness]::new(8, 0, 4, 0)
    $delBtn = New-WtButton '' -Kind Icon -Icon 0xE711 -ToolTip '관리 IP 빼기'
    $delBtn.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($roleBox, '관리 IP 역할')
    [Windows.Automation.AutomationProperties]::SetName($ipBox, '관리 IP')
    foreach ($el in $roleBox, $ipBox, $delBtn) { [void]$row.Children.Add($el) }
    if ($St.Rows.Count) { $row.Margin = [Windows.Thickness]::new(0, 8, 0, 0) }
    $ref = @{ Role = $roleBox; Ip = $ipBox; Root = $row }
    $delBtn.Tag = @{ St = $St; Ref = $ref }
    $delBtn.Add_Click({
        param($s, $e)
        $t = $s.Tag
        [void]$t.St.Rows.Remove($t.Ref)
        [void]$t.St.Panel.Children.Remove($t.Ref.Root)
        if (-not $t.St.Rows.Count) { Add-WtInfraMgmtIpRow $t.St '' '' }
    })
    $St.Rows.Add($ref)
    [void]$St.Panel.Children.Add($row)
}

function New-WtInfraMgmtIpEditor($Hw) {
    $box = New-WtStack Vertical 4
    [void](Add-WtChild $box (New-WtText '관리 IP (역할, 주소)' 'T.Sub'))
    $panel = [Windows.Controls.StackPanel]::new()
    [void](Add-WtChild $box $panel)
    $st = @{ Panel = $panel; Rows = [Collections.Generic.List[object]]::new() }
    Add-WtInfraMgmtIpRow $st ([string](Get-WtField $Hw 'mgmtRole')) ([string](Get-WtField $Hw 'mgmtIp'))
    foreach ($x in @((Get-WtField $Hw 'extraMgmtIps'))) { if ($x) { Add-WtInfraMgmtIpRow $st ([string]$x.role) ([string]$x.ip) } }
    $addBtn = New-WtButton '관리 IP 추가' -Kind Link -Icon 0xE710
    $addBtn.HorizontalAlignment = 'Left'
    $addBtn.Margin = [Windows.Thickness]::new(-12, 0, 0, 0)
    $addBtn.Tag = $st
    $addBtn.Add_Click({ param($s, $e) Add-WtInfraMgmtIpRow $s.Tag '' ''; [void]$s.Tag.Rows[-1].Role.Focus() })
    [void](Add-WtChild $box $addBtn)
    @{ Root = $box; State = $st }
}

$script:hwMenuCmd = {
    param($v)
    if ($v.Cmd -eq 'fw') { Show-WtInfraHwFirmwareModal $v.Hw $v.Edit } else { Show-WtInfraHwMaintModal $v.Ctx $v.Hw $v.Edit }
}
function New-WtInfraHwMoreButton($Context, $Hw, [bool]$Editable) {
    $btn = New-WtButton '' -Kind Icon -Icon 0xE712 -ToolTip '펌웨어, 유지보수'
    [Windows.Automation.AutomationProperties]::SetName($btn, '더 보기')
    $btn.ContextMenu = New-WtHomePinContextMenu
    [void]$btn.ContextMenu.Items.Add((New-WtMenuItem '펌웨어' $script:hwMenuCmd @{ Cmd = 'fw'; Ctx = $Context; Hw = $Hw; Edit = $Editable }))
    [void]$btn.ContextMenu.Items.Add((New-WtMenuItem '유지보수' $script:hwMenuCmd @{ Cmd = 'ma'; Ctx = $Context; Hw = $Hw; Edit = $Editable }))
    $btn.Add_Click({ param($s, $e) Open-WtButtonMenu $s -Right })
    $btn
}

# ---- 보기 화면
function Get-WtInfraCatalogLabel($Context, [string]$PartId, [int]$Qty = 0) {
    if (-not $PartId) { return '' }
    $name = if ($Context.Catalog.PartsById.ContainsKey($PartId)) { Get-WtInfraPartLabel $Context.Catalog.PartsById[$PartId] } else { $PartId }
    if ($Qty -gt 0) { "$name x $Qty" } else { $name }
}

function Get-WtInfraHwFacts($Context, $Hw, $Groups, $Pwr, $Callbacks) {
    $cat = [string](Get-WtField $Hw 'category')
    $facts = [Collections.Generic.List[object]]::new()
    if ($cat -in 'PDU', '패치패널') {
        $pd = Get-WtField $Hw 'pdu'
        if ($cat -eq 'PDU') { $facts.Add(@{ Label = '전원 계통'; Value = $(if ([string]$pd.feed) { [string]$pd.feed } else { '미입력' }); Note = (@([string]$pd.amp, [string]$pd.pduType) | Where-Object { $_ }) -join ', ' }) }
    } elseif ($cat -eq '디스크 선반 (DAE)') {
        $owner = [string](Get-WtField $Hw 'systemGroup')
        if ($owner -and $Context.HwById.ContainsKey($owner)) { $owner = [string]$Context.HwById[$owner].name }
        $facts.Add(@{ Label = '소속 본체'; Value = $(if ($owner) { $owner } else { '미입력' }); Note = $(if ([string]$Hw.chainNo) { "체인 $($Hw.chainNo)" }) })
    } else {
        $ips = @(Get-WtInfraMgmtIps $Hw)
        $more = @($ips | Select-Object -Skip 1 | ForEach-Object { if ($_.Role) { "$($_.Role) $($_.Ip)" } else { $_.Ip } })
        $facts.Add(@{ Label = '관리 IP'; Value = $(if ($ips.Count) { $ips[0].Ip } else { '미입력' }); Note = (@($(if ($ips.Count) { $ips[0].Role })) + $more) })
    }

    $ports = @($Groups | ForEach-Object { $_.Ports })
    if ($ports.Count) {
        $linked = @($ports | Where-Object { $_.Cable })
        $uses = @($linked | Group-Object { $_.Cable.Use } | Sort-Object Count -Descending | ForEach-Object { "$($_.Name) $($_.Count)" })
        $facts.Add(@{ Label = $(if ($cat -eq 'PDU') { '연결 아울렛' } else { '연결 포트' }); Value = "$($linked.Count) / $($ports.Count)"; Note = $uses })
    }
    if ($cat -notin 'PDU', '패치패널') {
        $w = if ($null -ne $Pwr.MeasuredW) { $Pwr.MeasuredW } else { $Pwr.AcEstW }
        $kind = if ($null -ne $Pwr.MeasuredW) { '실측' } else { '추정' }
        $fact = @{ Label = "적용 전력 ($kind)"; Value = $(if ($w) { "$('{0:N0}' -f $w) W" } else { '미입력' }) }
        if ($Pwr.SafeLimitW -gt 0) {
            $fact.Percent = 100.0 * $w / $Pwr.SafeLimitW
            $fact.Note = if ($Pwr.OverLimit) { "안전 한도 $('{0:N0}' -f $Pwr.SafeLimitW) W 초과" } else { "안전 한도 $('{0:N0}' -f $Pwr.SafeLimitW) W의 $([int][Math]::Round($fact.Percent))%" }
        }
        $facts.Add($fact)
    }
    if ($cat -in '서버', 'GPU 서버' -and $Context.OsLoaded) {
        $osList = @(if ($Context.OsByHwId.ContainsKey([string]$Hw.id)) { $Context.OsByHwId[[string]$Hw.id] })
        if ($osList.Count -eq 1) {
            $lnk = New-WtInfraLinkButton ([string]$osList[0].hostname)
            Set-WtResource $lnk 'FontSize' 'F.Subtitle'; Set-WtResource $lnk 'FontWeight' 'F.Subtitle.Weight'
            Set-WtInfraCallback $lnk $Callbacks 'OnJumpOs' ([string]$osList[0].id)
            $facts.Add(@{ Label = 'OS / VM'; Value = $lnk; Note = [string]$osList[0].hostType })
        } else {
            $facts.Add(@{ Label = 'OS / VM'; Value = $(if ($osList.Count) { "$($osList.Count)대" } else { '없음' }); Note = @($osList | ForEach-Object { [string]$_.hostname }) })
        }
    } elseif ($cat -eq '스토리지') {
        $sto = Get-WtField $Hw 'storage'
        $facts.Add(@{ Label = '가용 용량'; Value = $(if ([string]$sto.usableTB) { "$($sto.usableTB) TB" } else { '미입력' }); Note = [string]$sto.poolSummary })
    } elseif ($cat -eq '디스크 선반 (DAE)') {
        $bays = @((Get-WtField $Hw 'bays'))
        $facts.Add(@{ Label = '디스크'; Value = "$(@($bays | Where-Object { [string]$_.partId }).Count) / $($bays.Count)"; Note = '장착 / 베이' })
    } elseif ($cat -eq 'SAN 스위치') {
        $net = Get-WtField $Hw 'network'
        $facts.Add(@{ Label = 'SAN 패브릭'; Value = $(if ([string]$net.sanFabric) { [string]$net.sanFabric } else { '미입력' }); Note = $(if ([string]$net.activeLicensePorts) { "활성 라이선스 $($net.activeLicensePorts)포트" }) })
    }
    $facts.ToArray()
}

function Get-WtInfraHwBayRows($Context, $Hw) {
    $spares = Get-WtInfraHwHotSpareBays $Hw
    $raidOf = @{}
    foreach ($r in @((Get-WtField $Hw 'raids'))) { foreach ($n in @(Expand-WtInfraBaySpec ([string]$r.bays))) { $raidOf[[int]$n] = [string]$r.name } }
    $runs = [Collections.Generic.List[object]]::new()
    foreach ($mb in @((Get-WtField $Hw 'bays') | Where-Object { [string]$_.partId } | Sort-Object { [int]$_.bay })) {
        $bayNo = [int]$mb.bay
        $role = if ($spares.Contains($bayNo)) { '스페어' } elseif ($raidOf.ContainsKey($bayNo)) { $raidOf[$bayNo] } else { '' }
        $last = if ($runs.Count) { $runs[$runs.Count - 1] } else { $null }
        if ($last -and $last.To -eq $bayNo - 1 -and $last.Part -ceq [string]$mb.partId -and $last.Role -ceq $role) { $last.To = $bayNo }
        else { $runs.Add(@{ From = $bayNo; To = $bayNo; Part = [string]$mb.partId; Role = $role }) }
    }
    foreach ($run in $runs) {
        , @($(if ($run.To -gt $run.From) { "$($run.From)-$($run.To)" } else { "$($run.From)" }), (Get-WtInfraCatalogLabel $Context $run.Part), "$($run.To - $run.From + 1)", $run.Role)
    }
}

function Add-WtInfraHwViewSections($Panel, $Context, $Hw, $Model, $Callbacks) {
    $cat = [string](Get-WtField $Hw 'category')
    $sizeU = Get-WtInfraHwSizeU $Context $Hw
    $groups = @(Get-WtInfraHwPortGroups $Context $Hw)
    $pwr = Get-WtInfraHwPower $Context $Hw
    [void]$Panel.Children.Add((New-WtInfraFactStrip @(Get-WtInfraHwFacts $Context $Hw $groups $pwr $Callbacks)))

    $spec = [Collections.Generic.List[object]]::new()
    $spec.Add(@{ Label = '모델'; Value = $(if ($Model) { Get-WtInfraModelLabel $Model } else { [string]$Hw.modelId }) })
    $spec.Add(@{ Label = '크기, 실장'; Value = ((@($(if ($sizeU -gt 0) { "$($sizeU)U" } else { '0U' }), [string]$Hw.mountSide) | Where-Object { $_ }) -join ', ') })
    if ($cat -in '서버', 'GPU 서버') {
        $comp = Get-WtField $Hw 'compute'
        $ramId = [string]$comp.ramPartId
        $ramGB = if ($ramId -and $Context.Catalog.PartsById.ContainsKey($ramId)) { [int](Get-WtField $Context.Catalog.PartsById[$ramId] 'capacityGB') * [int]$comp.ramQty } else { 0 }
        $spec.Add(@{ Label = 'CPU'; Value = (Get-WtInfraCatalogLabel $Context ([string]$comp.cpuPartId) ([int]$comp.cpuQty)) })
        $spec.Add(@{ Label = '메모리'; Value = "$(Get-WtInfraCatalogLabel $Context $ramId ([int]$comp.ramQty))$(if ($ramGB) { " ($ramGB GB)" })" })
        if ($cat -eq 'GPU 서버' -or [string]$comp.gpuPartId) { $spec.Add(@{ Label = 'GPU'; Value = (Get-WtInfraCatalogLabel $Context ([string]$comp.gpuPartId) ([int]$comp.gpuQty)) }) }
    } elseif ($cat -eq '스토리지') {
        $sto = Get-WtField $Hw 'storage'
        $spec.Add(@{ Label = '컨트롤러'; Value = $(if ([string]$sto.controllerCount) { "$($sto.controllerCount)개" }) })
        $spec.Add(@{ Label = '풀, RAID'; Value = [string]$sto.poolSummary })
    } elseif ($cat -in '네트워크 스위치', 'SAN 스위치') {
        $spec.Add(@{ Label = '고정 포트'; Value = $(if ($Model) { @((Get-WtField $Model 'fixedPorts')) -join ', ' }) })
    } elseif ($cat -in 'PDU', '패치패널') {
        $spec.Add(@{ Label = $(if ($cat -eq 'PDU') { '아울렛' } else { '포트 요약' }); Value = [string](Get-WtField (Get-WtField $Hw 'pdu') 'outletSummary') })
    }
    $spec.Add(@{ Label = '시리얼'; Value = [string]$Hw.serial; Mono = $true })
    $spec.Add(@{ Label = '자산번호'; Value = [string]$Hw.assetNo; Mono = $true })
    $oper = @(
        @{ Label = '업무'; Value = (Get-WtInfraLookupName $Context 'businesses' ([string]$Hw.businessId)) }
        @{ Label = '관리 주체'; Value = (Get-WtInfraLookupName $Context 'owners' ([string]$Hw.ownerId)) }
        @{ Label = '계열사'; Value = (Get-WtInfraLookupName $Context 'companies' ([string]$Hw.companyId)) }
        @{ Label = '유지보수'; Value = (Get-WtInfraHwMaintText $Context $Hw) }
    )
    [void](Add-WtInfraSection $Panel '기본 정보' @(New-WtInfraHwMoreButton $Context $Hw $false) (New-WtInfraFacts @($spec.ToArray(), $oper)))

    Add-WtInfraHwPortSection $Panel $Context $Hw $Callbacks $groups

    if ($cat -in '서버', 'GPU 서버', '스토리지', '디스크 선반 (DAE)') {
        $bays = @((Get-WtField $Hw 'bays'))
        $raids = @((Get-WtField $Hw 'raids'))
        $bayRows = @(Get-WtInfraHwBayRows $Context $Hw)
        $content = @(
            if ($raids.Count) {
                New-WtInfraTable -Columns @(
                    @{ Header = 'RAID'; Width = '*'; MinWidth = 96 }
                    @{ Header = '레벨'; Width = 88 }
                    @{ Header = '베이'; Width = 88 }
                    @{ Header = '스페어'; Width = 76 }
                    @{ Header = '용량'; Width = 96 }
                    @{ Header = '제어'; Width = 96 }
                    @{ Header = '캐시, 정책'; Width = '*'; MinWidth = 112 }
                ) -Rows @(foreach ($r in $raids) { , @([string]$r.name, [string]$r.level, [string]$r.bays, [string]$r.spareBays, [string]$r.size, [string]$r.controller, [string]$r.cachePolicy) })
            }
            if ($bayRows.Count) {
                New-WtInfraTable -Columns @(
                    @{ Header = '베이'; Width = 88 }
                    @{ Header = '디스크'; Width = '*'; MinWidth = 220 }
                    @{ Header = '수량'; Width = 72; Align = 'Right' }
                    @{ Header = '소속'; Width = 160 }
                ) -Rows $bayRows
            }
        )
        if ($bays.Count -or $raids.Count) {
            $mountedCnt = @($bays | Where-Object { [string]$_.partId }).Count
            if (-not $content.Count) { $content = @(New-WtText '장착한 디스크가 없습니다.' 'T.Sub') }
            [void](Add-WtInfraSection $Panel '스토리지 및 RAID' @() $content -Count $(if ($bays.Count) { "디스크 $mountedCnt / $($bays.Count) 장착" } else { '' }))
        }
    }

    if ($cat -notin 'PDU', '패치패널') {
        $raw = Get-WtField $Hw 'power'
        $pwBtn = New-WtButton '전력 상세' -Kind Link
        $pwBtn.Tag = @{ Ctx = $Context; Hw = $Hw }
        $pwBtn.Add_Click({ param($s, $e) Show-WtInfraHwPowerModal $s.Tag.Ctx $s.Tag.Hw })
        [void](Add-WtInfraSection $Panel '전원' @($pwBtn) (New-WtInfraFacts @(, @(
            @{ Label = 'PSU'; Value = (Get-WtInfraCatalogLabel $Context ([string]$raw.psuPartId) ([int]$raw.psuQty)) }
            @{ Label = '이중화'; Value = [string]$raw.redundancy }
        ))))
    }

    if ($Context.OsLoaded -and $Context.OsByHwId.ContainsKey([string]$Hw.id)) {
        $osRows = @(foreach ($lo in @($Context.OsByHwId[[string]$Hw.id])) {
            $jumpBtn = New-WtInfraLinkButton ([string]$lo.hostname)
            Set-WtInfraCallback $jumpBtn $Callbacks 'OnJumpOs' ([string]$lo.id)
            $osName = if ($lo.osCatalogId -and $Context.Catalog.OsById.ContainsKey([string]$lo.osCatalogId)) { [string]$Context.Catalog.OsById[[string]$lo.osCatalogId].name } else { '' }
            , @($jumpBtn, [string]$lo.hostType, $osName, (New-WtInfraStatusCell $Context ([string]$lo.statusId)))
        })
        [void](Add-WtInfraSection $Panel '연결된 OS / VM' @() (New-WtInfraTable -Columns @(
            @{ Header = '호스트명'; Width = '*'; MinWidth = 160 }
            @{ Header = '유형'; Width = 128 }
            @{ Header = 'OS'; Width = 224 }
            @{ Header = '상태'; Width = 88 }
        ) -Rows $osRows) -Count "$($osRows.Count)")
    }

    if ([string]$Hw.note) { [void](Add-WtInfraSection $Panel '비고' @() (New-WtText ([string]$Hw.note) 'T.Body')) }
}

function Get-WtInfraHwMaintText($Context, $Hw) {
    $m = Get-WtField $Hw 'maintenance'
    if (-not $m) { return '' }
    $who = Get-WtInfraLookupName $Context 'maintainers' ([string](Get-WtField $m 'maintainerId'))
    $end = [string](Get-WtField $m 'maEnd')
    if (-not $end) { $end = [string](Get-WtField $m 'warrantyEnd') }
    (@($who, $(if ($end) { "$($end)까지" })) | Where-Object { $_ }) -join ', '
}

# ---- 편집 화면
function Add-WtInfraHwEditSections($Panel, $Context, $Hw, $Model, $Callbacks) {
    $const = Get-WtInfraConstants
    $mid = [string](Get-WtField $Hw 'modelId')
    $cat = [string](Get-WtField $Hw 'category')
    $sizeU = Get-WtInfraHwSizeU $Context $Hw
    $fName = New-WtInfraTextBox ([string]$Hw.name)
    $fStatus = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'statuses') -SelectedValue ([string]$Hw.statusId)
    $fCat = New-WtInfraComboBox $const.HwCategories $cat
    $fModel = New-WtInfraSearchCombo -Options (Get-WtInfraModelOptions $Context) -SelectedValue $mid -AllowEmpty -OnChange ({
        param($newMid)
        if ($Callbacks.OnModelChanged) { & $Callbacks.OnModelChanged $newMid }
    }.GetNewClosure())
    $curLocId = [string]$Hw.locationId
    $rackOpts = if ($curLocId) { Get-WtInfraLookupOptions $Context 'racks' 'locationId' $curLocId } else { Get-WtInfraLookupOptions $Context 'racks' }
    $fRack = New-WtInfraSearchCombo -Options $rackOpts -SelectedValue ([string]$Hw.rackId) -AllowEmpty
    $fLoc = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'locations') -SelectedValue $curLocId -AllowEmpty -OnChange ({
        param($newLocId)
        $filteredRacks = if ($newLocId) { Get-WtInfraLookupOptions $Context 'racks' 'locationId' $newLocId } else { Get-WtInfraLookupOptions $Context 'racks' }
        & $fRack.SetOptions $filteredRacks
        $curR = & $fRack.GetValue
        if ($curR -and -not @($filteredRacks | Where-Object { [string]$_.Value -ceq $curR }).Count) {
            & $fRack.SetValue ''
        }
    }.GetNewClosure())
    $fUStart = New-WtInfraTextBox ([string]$Hw.uStart)
    $fMount = New-WtInfraComboBox $const.MountSides ([string]$Hw.mountSide)
    $fOwner = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'owners') -SelectedValue ([string]$Hw.ownerId) -AllowEmpty
    $fComp = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'companies') -SelectedValue ([string]$Hw.companyId) -AllowEmpty
    $fBiz = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'businesses') -SelectedValue ([string]$Hw.businessId) -AllowEmpty
    $fIps = New-WtInfraMgmtIpEditor $Hw
    $fSer = New-WtInfraTextBox ([string]$Hw.serial) -Mono
    $fAsset = New-WtInfraTextBox ([string]$Hw.assetNo) -Mono

    $fCat.Add_SelectionChanged({
        param($s, $e)
        $nextCat = [string]$s.SelectedItem
        if ($nextCat -and $nextCat -cne [string]$Hw.category -and $Callbacks.OnCategoryChanged) {
            & $Callbacks.OnCategoryChanged $nextCat
        }
    }.GetNewClosure())

    [void](Add-WtInfraSection $Panel '기본 정보' @(New-WtInfraHwMoreButton $Context $Hw $true) @(
        (New-WtInfraKvGrid @(
            @{ Label = '장비명'; Control = $fName }
            @{ Label = '상태'; Control = $fStatus.Root }
            @{ Label = '업무'; Control = $fBiz.Root }
            @{ Label = '분류'; Control = $fCat }
            @{ Label = '모델'; Control = $fModel.Root }
            @{ Label = '크기 (모델 자동)'; Value = $(if ($sizeU -gt 0) { "$($sizeU)U" } else { '0U' }) }
            @{ Label = '위치'; Control = $fLoc.Root }
            @{ Label = '랙'; Control = $fRack.Root }
            @{ Label = 'U 시작'; Control = $fUStart }
            @{ Label = '실장 위치'; Control = $fMount }
            @{ Label = '관리 주체'; Control = $fOwner.Root }
            @{ Label = '계열사'; Control = $fComp.Root }
            @{ Label = '시리얼'; Control = $fSer }
            @{ Label = '자산번호'; Control = $fAsset }
        ) 3)
        $fIps.Root
    ))

    $edRefs = @{
        Name = $fName; Status = $fStatus; Cat = $fCat; Model = $fModel; Loc = $fLoc; Rack = $fRack
        UStart = $fUStart; Mount = $fMount; Owner = $fOwner; Comp = $fComp; Biz = $fBiz
        Ips = $fIps.State; Ser = $fSer; Asset = $fAsset; Slots = @(); PortMeta = @()
    }

    if ($cat -in '서버', 'GPU 서버') {
        $comp = Get-WtField $Hw 'compute'
        $maxCpu = if ($Model -and [int]$Model.maxCpu -gt 0) { [int]$Model.maxCpu } else { 4 }
        $cpuQtyOpts = @(1..$maxCpu | ForEach-Object { [string]$_ })
        $fCpu = New-WtInfraSearchCombo -Options (Get-WtInfraPartOptions $Context @('CPU')) -SelectedValue ([string]$comp.cpuPartId) -AllowEmpty
        $fCpuQty = New-WtInfraComboBox $cpuQtyOpts ([string]([Math]::Max(1, [int]$comp.cpuQty)))
        $fRam = New-WtInfraSearchCombo -Options (Get-WtInfraPartOptions $Context @('RAM')) -SelectedValue ([string]$comp.ramPartId) -AllowEmpty
        $fRamQty = New-WtInfraTextBox ([string]$comp.ramQty)
        $fGpu = New-WtInfraSearchCombo -Options (Get-WtInfraPartOptions $Context @('GPU')) -SelectedValue ([string]$comp.gpuPartId) -AllowEmpty
        $fGpuQty = New-WtInfraTextBox ([string]$comp.gpuQty)
        $compPairs = @(
            @{ Label = 'CPU 모델'; Control = $fCpu.Root }
            @{ Label = '수량'; Control = $fCpuQty }
            @{ Label = '메모리 모델'; Control = $fRam.Root }
            @{ Label = '수량'; Control = $fRamQty }
        )
        if ($cat -eq 'GPU 서버') {
            $compPairs += @{ Label = 'GPU 모델'; Control = $fGpu.Root }
            $compPairs += @{ Label = '수량'; Control = $fGpuQty }
        }
        [void](Add-WtInfraSection $Panel '컴퓨트' @() (New-WtInfraKvGrid $compPairs 2 -Weights 3, 1))
        $edRefs.Cpu = $fCpu; $edRefs.CpuQty = $fCpuQty; $edRefs.Ram = $fRam; $edRefs.RamQty = $fRamQty
        $edRefs.Gpu = $fGpu; $edRefs.GpuQty = $fGpuQty

        $fCpuQty.Add_SelectionChanged({
            param($s, $e)
            $nq = 1
            if ([int]::TryParse([string]$s.SelectedItem, [ref]$nq) -and $nq -ne [int]$Hw.compute.cpuQty) {
                Set-WtField $Hw.compute 'cpuQty' $nq
                if ($Callbacks.OnRerender) { & $Callbacks.OnRerender }
            }
        }.GetNewClosure())

        $slotEd = New-WtInfraSlotEditTable $Context $Hw @('NIC', 'HBA', 'RAID', 'GPU', 'IO') '슬롯' '장착 파트' $Callbacks.OnRerender
        if ($slotEd) {
            $edRefs.Slots = $slotEd.Eds
            [void](Add-WtInfraSection $Panel '슬롯 및 카드' @() $slotEd.Table)
        }
    } elseif ($cat -eq '스토리지') {
        $sto = Get-WtField $Hw 'storage'
        $fCtrlCnt = New-WtInfraTextBox ([string]$sto.controllerCount)
        $fUsable = New-WtInfraTextBox ([string]$sto.usableTB)
        $fPool = New-WtInfraTextBox ([string]$sto.poolSummary)
        [void](Add-WtInfraSection $Panel '컨트롤러 및 용량' @() (New-WtInfraKvGrid @(
            @{ Label = '컨트롤러 수'; Control = $fCtrlCnt }
            @{ Label = '가용 용량 (TB)'; Control = $fUsable }
            @{ Label = '풀 / RAID 방식'; Control = $fPool }
        ) 3))
        $edRefs.CtrlCnt = $fCtrlCnt; $edRefs.UsableTB = $fUsable; $edRefs.PoolSummary = $fPool

        $slotEd = New-WtInfraSlotEditTable $Context $Hw @('IO', 'NIC', 'HBA') '모듈 위치' '장착 모듈' $Callbacks.OnRerender
        if ($slotEd) {
            $edRefs.Slots = $slotEd.Eds
            [void](Add-WtInfraSection $Panel '확장 I/O 모듈' @() $slotEd.Table)
        }
    } elseif ($cat -eq '디스크 선반 (DAE)') {
        $stoOpts = @($Context.HwItems | Where-Object { $_.category -eq '스토리지' -and $_.id -cne $Hw.id } | ForEach-Object { [pscustomobject]@{ Value = [string]$_.id; Label = [string]$_.name; Sub = '' } })
        $fParent = New-WtInfraSearchCombo -Options $stoOpts -SelectedValue ([string]$Hw.systemGroup) -AllowEmpty
        $fChain = New-WtInfraTextBox ([string]$Hw.chainNo)
        [void](Add-WtInfraSection $Panel '선반 소속' @() (New-WtInfraKvGrid @(
            @{ Label = '소속 본체'; Control = $fParent.Root }
            @{ Label = '체인 번호'; Control = $fChain }
        ) 2 -Weights 3, 1))
        $edRefs.SystemGroup = $fParent; $edRefs.ChainNo = $fChain
    } elseif ($cat -eq 'SAN 스위치') {
        $net = Get-WtField $Hw 'network'
        $fFab = New-WtInfraComboBox @('', 'Fabric A', 'Fabric B') ([string]$net.sanFabric)
        $fActP = New-WtInfraTextBox ([string]$net.activeLicensePorts)
        [void](Add-WtInfraSection $Panel 'SAN 구성' @() (New-WtInfraKvGrid @(
            @{ Label = 'SAN 패브릭'; Control = $fFab }
            @{ Label = '활성 라이선스 포트 수'; Control = $fActP }
        ) 3))
        $edRefs.SanFabric = $fFab; $edRefs.ActiveLicPorts = $fActP
    } elseif ($cat -in 'PDU', '패치패널') {
        $pd = Get-WtField $Hw 'pdu'
        $fFeed = New-WtInfraComboBox @('A계통', 'B계통', '단독') ([string]$pd.feed)
        $fAmp = New-WtInfraTextBox ([string]$pd.amp)
        $fPType = New-WtInfraTextBox ([string]$pd.pduType)
        $fOut = New-WtInfraTextBox ([string]$pd.outletSummary)
        [void](Add-WtInfraSection $Panel '전원 배분' @() (New-WtInfraKvGrid @(
            @{ Label = '전원 계통'; Control = $fFeed }
            @{ Label = '정격 전류'; Control = $fAmp }
            @{ Label = '방식'; Control = $fPType }
            @{ Label = '아울렛 요약'; Control = $fOut }
        ) 2))
        $edRefs.Feed = $fFeed; $edRefs.Amp = $fAmp; $edRefs.PduType = $fPType; $edRefs.Outlet = $fOut
    }

    $metaRefs = [Collections.Generic.List[object]]::new()
    $metaRows = [Collections.Generic.List[object]]::new()
    foreach ($g in @(Get-WtInfraHwPortGroups $Context $Hw)) {
        if ($g.Name -in '전면 포트', '아울렛', '패치 포트', '전원') { continue }
        $open = @($g.Ports | Where-Object { -not $_.Disabled })
        if (-not $open.Count) { continue }
        $metaRows.Add(@{ Group = $g.Name; Note = $g.Sub; Tip = $g.Tip })
        foreach ($p in $open) {
            $macBox = New-WtInfraTextBox $(if ($p.Meta) { [string]$p.Meta.mac } else { '' }) -Mono
            $wwBox = New-WtInfraTextBox $(if ($p.Meta) { [string]$p.Meta.wwpn } else { '' }) -Mono
            $metaRefs.Add(@{ Port = $p.Name; Mac = $macBox; Wwpn = $wwBox })
            $metaRows.Add(@($p.Name, $macBox, $wwBox))
        }
    }
    if ($metaRefs.Count) {
        $edRefs.PortMeta = $metaRefs.ToArray()
        [void](Add-WtInfraSection $Panel '포트 MAC / WWPN' @() (New-WtInfraTable -Columns @(
            @{ Header = '포트'; Width = 128; Mono = $true }
            @{ Header = 'MAC'; Width = '*'; MinWidth = 176 }
            @{ Header = 'WWPN'; Width = '*'; MinWidth = 216 }
        ) -Rows $metaRows.ToArray()))
    }

    if ($cat -in '서버', 'GPU 서버', '스토리지', '디스크 선반 (DAE)') {
        $raidEditBtn = New-WtButton '베이 / RAID 편집' -Kind Link
        $raidEditBtn.Tag = @{ Ctx = $Context; Hw = $Hw; Cb = $Callbacks }
        $raidEditBtn.Add_Click({ param($s, $e) Show-WtInfraHwRaidModal $s.Tag.Ctx $s.Tag.Hw $s.Tag.Cb.OnRerender })
        $mountedCnt = @((Get-WtField $Hw 'bays') | Where-Object { [string]$_.partId }).Count
        $totalBays = @((Get-WtField $Hw 'bays')).Count
        $raidCnt = @((Get-WtField $Hw 'raids')).Count
        [void](Add-WtInfraSection $Panel '스토리지 및 RAID' @($raidEditBtn) (New-WtText "디스크 $mountedCnt / $totalBays 장착, RAID $raidCnt 구성" 'T.Body'))
    }

    if ($cat -notin 'PDU', '패치패널') {
        $pwrRaw = Get-WtField $Hw 'power'
        $fPsu = New-WtInfraSearchCombo -Options (Get-WtInfraPartOptions $Context @('PSU')) -SelectedValue ([string]$pwrRaw.psuPartId) -AllowEmpty
        $psuQtyOpts = @('1', '2', '4', '6', '8', '12' | ForEach-Object { [pscustomobject]@{ Value = $_; Label = $_; Sub = '' } })
        $fPsuQty = New-WtInfraSearchCombo -Options $psuQtyOpts -SelectedValue ([string]$pwrRaw.psuQty) -AllowCustom
        $fRed = New-WtInfraComboBox $const.PsuRedundancies ([string]$pwrRaw.redundancy)
        $fMeas = New-WtInfraTextBox ([string]$pwrRaw.measuredW)
        [void](Add-WtInfraSection $Panel '전원' @() (New-WtInfraKvGrid @(
            @{ Label = 'PSU 모델'; Control = $fPsu.Root }
            @{ Label = '수량'; Control = $fPsuQty.Root }
            @{ Label = '이중화'; Control = $fRed }
            @{ Label = '실측 전력 (W)'; Control = $fMeas }
        ) 4 -Weights 3, 1, 1, 1))
        $edRefs.Psu = $fPsu; $edRefs.PsuQty = $fPsuQty; $edRefs.Red = $fRed; $edRefs.MeasuredW = $fMeas
    }

    $fNote = New-WtInfraTextBox ([string]$Hw.note) -MultiLine -MinHeight 72
    [void](Add-WtInfraSection $Panel '비고' @() $fNote)
    $edRefs.Note = $fNote

    $edRefs.SyncFn = {
        param($Hw, $R)
        Set-WtField $Hw 'name' $R.Name.Text.Trim()
        Set-WtField $Hw 'statusId' (& $R.Status.GetValue)
        if ($R.Cat.SelectedItem) { Set-WtField $Hw 'category' ([string]$R.Cat.SelectedItem) }
        Set-WtField $Hw 'modelId' (& $R.Model.GetValue)
        Set-WtField $Hw 'locationId' (& $R.Loc.GetValue)
        Set-WtField $Hw 'rackId' (& $R.Rack.GetValue)
        $uParsed = 0; if ([int]::TryParse($R.UStart.Text.Trim(), [ref]$uParsed)) { Set-WtField $Hw 'uStart' $uParsed }
        if ($R.Mount.SelectedItem) { Set-WtField $Hw 'mountSide' ([string]$R.Mount.SelectedItem) }
        Set-WtField $Hw 'ownerId' (& $R.Owner.GetValue)
        Set-WtField $Hw 'companyId' (& $R.Comp.GetValue)
        Set-WtField $Hw 'businessId' (& $R.Biz.GetValue)
        Set-WtField $Hw 'serial' $R.Ser.Text.Trim()
        Set-WtField $Hw 'assetNo' $R.Asset.Text.Trim()
        Set-WtField $Hw 'note' $R.Note.Text.Trim()

        $ipRows = @($R.Ips.Rows | Where-Object { $_.Ip.Text.Trim() })
        Set-WtField $Hw 'mgmtIp' $(if ($ipRows.Count) { $ipRows[0].Ip.Text.Trim() } else { '' })
        Set-WtInfraOptionalField $Hw 'mgmtRole' $(if ($ipRows.Count) { $ipRows[0].Role.Text.Trim() } else { '' })
        $extras = @($ipRows | Select-Object -Skip 1 | ForEach-Object { [pscustomobject][ordered]@{ role = $_.Role.Text.Trim(); ip = $_.Ip.Text.Trim() } })
        Set-WtInfraOptionalField $Hw 'extraMgmtIps' $extras

        if ($R.PortMeta.Count) {
            $edited = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($m in $R.PortMeta) { [void]$edited.Add($m.Port) }
            $nextMeta = [Collections.Generic.List[object]]::new()
            foreach ($pm in @((Get-WtField $Hw 'portMeta'))) { if ($pm -and [string]$pm.port -and -not $edited.Contains([string]$pm.port)) { $nextMeta.Add($pm) } }
            foreach ($m in $R.PortMeta) {
                $mac = $m.Mac.Text.Trim(); $ww = $m.Wwpn.Text.Trim()
                if (-not $mac -and -not $ww) { continue }
                $o = [ordered]@{ port = $m.Port }
                if ($mac) { $o.mac = $mac }
                if ($ww) { $o.wwpn = $ww }
                $nextMeta.Add([pscustomobject]$o)
            }
            Set-WtInfraOptionalField $Hw 'portMeta' $nextMeta.ToArray()
        }

        if ($R.Cpu) {
            Set-WtField $Hw.compute 'cpuPartId' (& $R.Cpu.GetValue)
            $cq = 1; [void][int]::TryParse([string]$R.CpuQty.SelectedItem, [ref]$cq); Set-WtField $Hw.compute 'cpuQty' $cq
            Set-WtField $Hw.compute 'ramPartId' (& $R.Ram.GetValue)
            $rq = 0; [void][int]::TryParse($R.RamQty.Text.Trim(), [ref]$rq); Set-WtField $Hw.compute 'ramQty' $rq
            if ($R.Gpu) {
                Set-WtField $Hw.compute 'gpuPartId' (& $R.Gpu.GetValue)
                $gq = 0; [void][int]::TryParse($R.GpuQty.Text.Trim(), [ref]$gq); Set-WtField $Hw.compute 'gpuQty' $gq
            }
        }
        if ($R.Slots.Count) {
            $nextSlots = @(foreach ($se in $R.Slots) {
                [pscustomobject][ordered]@{ slot = $se.Slot; minCpu = $se.MinCpu; partId = (& $se.Combo.GetValue); note = $se.Note.Text.Trim() }
            })
            Set-WtField $Hw 'slots' $nextSlots
        }
        if ($R.CtrlCnt) {
            $cc = 2; [void][int]::TryParse($R.CtrlCnt.Text.Trim(), [ref]$cc); Set-WtField $Hw.storage 'controllerCount' $cc
            Set-WtField $Hw.storage 'usableTB' $R.UsableTB.Text.Trim()
            Set-WtField $Hw.storage 'poolSummary' $R.PoolSummary.Text.Trim()
        }
        if ($R.SystemGroup) {
            Set-WtField $Hw 'systemGroup' (& $R.SystemGroup.GetValue)
            Set-WtField $Hw 'chainNo' $R.ChainNo.Text.Trim()
        }
        if ($R.SanFabric) {
            Set-WtField $Hw.network 'sanFabric' ([string]$R.SanFabric.SelectedItem)
            Set-WtField $Hw.network 'activeLicensePorts' $R.ActiveLicPorts.Text.Trim()
        }
        if ($R.Feed) {
            Set-WtField $Hw.pdu 'feed' ([string]$R.Feed.SelectedItem)
            Set-WtField $Hw.pdu 'amp' $R.Amp.Text.Trim()
            Set-WtField $Hw.pdu 'pduType' $R.PduType.Text.Trim()
            Set-WtField $Hw.pdu 'outletSummary' $R.Outlet.Text.Trim()
        }
        if ($R.Psu) {
            Set-WtField $Hw.power 'psuPartId' (& $R.Psu.GetValue)
            $pq = 2; [void][int]::TryParse((& $R.PsuQty.GetValue).Trim(), [ref]$pq); Set-WtField $Hw.power 'psuQty' $pq
            Set-WtField $Hw.power 'redundancy' ([string]$R.Red.SelectedItem)
            Set-WtField $Hw.power 'measuredW' $R.MeasuredW.Text.Trim()
        }
    }
    { & $edRefs.SyncFn $Hw $edRefs }.GetNewClosure()
}

function New-WtInfraHwActionButton([string]$Text, [string]$CbName, $Callbacks, [string]$Kind = 'Default', [int]$Icon = 0) {
    $btn = if ($Icon) { New-WtButton '' -Kind Icon -Icon $Icon -ToolTip $Text } else { New-WtButton $Text -Kind $Kind }
    if ($Icon) { [Windows.Automation.AutomationProperties]::SetName($btn, $Text) }
    Set-WtInfraCallback $btn $Callbacks $CbName @()
    $btn
}

function Build-WtInfraHwDetailView {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)]$Hw,
        [bool]$Editing = $false,
        [hashtable]$Callbacks = @{}
    )
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    if (!$Context.CablesLoaded) { Initialize-WtInfraCables $Context }

    $actions = if ($Editing) {
        @((New-WtInfraHwActionButton '저장' 'OnSave' $Callbacks 'Primary'), (New-WtInfraHwActionButton '취소' 'OnCancel' $Callbacks))
    } else {
        $faceBtn = New-WtButton '도면' -ToolTip '전면/후면 도면'
        Set-WtInfraCallback $faceBtn $Callbacks 'OnJumpFace' @([string]$Hw.id, '')
        $hiBtn = New-WtButton '변경 이력'
        $hiBtn.Tag = @{ Cb = $Callbacks; Hw = $Hw }
        $hiBtn.Add_Click({ param($s, $e) Show-WtInfraHistoryModal -Kind 'hw' -Id ([string]$s.Tag.Hw.id) -Title ([string]$s.Tag.Hw.name) -OnRestore $s.Tag.Cb.OnRestore })
        @($faceBtn, $hiBtn, (New-WtInfraHwActionButton '편집' 'OnStartEdit' $Callbacks -Icon 0xE70F), (New-WtInfraHwActionButton '삭제' 'OnDelete' $Callbacks -Icon 0xE74D))
    }
    $page = New-WtInfraPage -Title $(if ([string]$Hw.name) { [string]$Hw.name } else { '새 하드웨어' }) `
        -Crumbs @(Get-WtInfraHwCrumbs $Context $Hw $Callbacks) -Sub ([string](Get-WtField $Hw 'category')) -Actions $actions `
        -Badges @((New-WtInfraStatusBadge $Context ([string](Get-WtField $Hw 'statusId'))), $(if ($Editing) { New-WtInfraBadge '편집 중' 'info' }))

    if ($Editing) { return @{ Root = $page.Root; Sync = (Add-WtInfraHwEditSections $page.Panel $Context $Hw $model $Callbacks); Panel = $page.Panel } }
    Add-WtInfraHwViewSections $page.Panel $Context $Hw $model $Callbacks
    @{ Root = $page.Root; Sync = $null }
}

Export-ModuleMember -Function Get-WtInfraLookupOptions, Get-WtInfraModelOptions, Get-WtInfraPartOptions,
    Show-WtInfraHwFirmwareModal, Show-WtInfraHwMaintModal, Show-WtInfraHwPowerModal, Show-WtInfraHwRaidModal,
    Build-WtInfraHwDetailView
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraHwView.psm1 끝 ----

# ---- addons\workflows\infra\InfraOsView.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraOsView' -ScriptBlock {
# OS / VM / SW 상세 보기 · 편집 화면, 전체 목록 / SW 필터 조회, 2단계 명령어 출력 가져오기 모달, 라이선스/EoSL 모달.

$ErrorActionPreference = 'Stop'

function Get-WtInfraOsCatalogOptions($Context) {
    @(foreach ($o in $Context.Catalog.OsList) {
        [pscustomobject]@{ Value = [string]$o.id; Label = [string]$o.name; Sub = "$($o.family) / $($o.profile)" }
    })
}

function Get-WtInfraSwCatalogOptions($Context) {
    @(foreach ($s in $Context.Catalog.SwList) {
        [pscustomobject]@{ Value = [string]$s.id; Label = [string]$s.name; Sub = "$($s.cat) / $($s.vendor)" }
    })
}

function Get-WtInfraHwLinkOptions($Context) {
    @(foreach ($h in $Context.HwItems) {
        $rackName = Get-WtInfraLookupName $Context 'racks' ([string]$h.rackId)
        [pscustomobject]@{ Value = [string]$h.id; Label = [string]$h.name; Sub = "$($h.category) / $rackName" }
    })
}

function Get-WtInfraHypervisorOptions($Context, [string]$ExcludeId = '') {
    @(foreach ($o in $Context.OsItems) {
        if ([string]$o.hostType -cne '하이퍼바이저' -or [string]$o.id -ceq $ExcludeId) { continue }
        [pscustomobject]@{ Value = [string]$o.id; Label = [string]$o.hostname; Sub = [string]$o.role }
    })
}

# ---- OS 라이선스 / EoSL 모달
function Show-WtInfraOsLicenseModal($Context, $Os, [bool]$Editable = $false, [scriptblock]$OnApply = $null) {
    $lic = Get-WtField $Os 'license'
    $cid = [string](Get-WtField $Os 'osCatalogId')
    $osCat = if ($cid -and $Context.Catalog.OsById.ContainsKey($cid)) { $Context.Catalog.OsById[$cid] } else { $null }
    $refEoS = if ($osCat) { [string](Get-WtField $osCat 'refEoS') } else { '' }
    $refEoSL = if ($osCat) { [string](Get-WtField $osCat 'refEoSL') } else { '' }
    $val = { param($k) [string](Get-WtField $lic $k) }

    $modal = New-WtEditModal "$($Os.hostname) 라이선스 / EoSL" 560 $(if ($Editable) { 384 } else { 360 })
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)
    if (-not $Editable) {
        [void](Add-WtInfraSection $box '라이선스' @() (New-WtInfraFacts @(, @(
            @{ Label = '방식'; Value = (& $val 'licType') }
            @{ Label = '수량'; Value = (& $val 'qty') }
            @{ Label = '키, 계약'; Value = (& $val 'licKey'); Mono = $true }
        ))))
        [void](Add-WtInfraSection $box 'EoS / EoSL' @() (New-WtInfraFacts @(
            @(@{ Label = '확정 EoS'; Value = (& $val 'eosConfirmed') }, @{ Label = '확정 EoSL'; Value = (& $val 'eoslConfirmed') }),
            @(@{ Label = '참고 EoS'; Value = $refEoS }, @{ Label = '참고 EoSL'; Value = $refEoSL })
        )))
        Add-WtInfraModalButtons $modal
    } else {
        $f = @{}
        foreach ($k in 'licType', 'qty', 'licKey', 'eosConfirmed', 'eoslConfirmed') { $f[$k] = New-WtInfraTextBox (& $val $k) -Mono:($k -eq 'licKey') }
        [void](Add-WtInfraSection $box '라이선스' @() (New-WtInfraKvGrid @(
            @{ Label = '방식'; Control = $f.licType }
            @{ Label = '수량'; Control = $f.qty }
            @{ Label = '키, 계약'; Control = $f.licKey }
        ) 3 -Weights 2, 1, 3))
        [void](Add-WtInfraSection $box 'EoS / EoSL' @() (New-WtInfraKvGrid @(
            @{ Label = '확정 EoS'; Control = $f.eosConfirmed }
            @{ Label = '확정 EoSL'; Control = $f.eoslConfirmed }
            @{ Label = '참고 EoS'; Value = $(if ($refEoS) { $refEoS } else { '없음' }) }
            @{ Label = '참고 EoSL'; Value = $(if ($refEoSL) { $refEoSL } else { '없음' }) }
        ) 2))
        Add-WtInfraModalButtons $modal '적용' {
            param($s, $e)
            $t = $s.Tag
            foreach ($k in $t.F.Keys) { Set-WtField $t.Lic $k $t.F[$k].Text.Trim() }
            $t.W.Close()
            if ($t.OnApply) { & $t.OnApply }
        } @{ W = $modal.Window; Lic = $lic; F = $f; OnApply = $OnApply }
        Set-WtInfraFirstFocus $modal.Window $f.licType
    }
    $modal.Body.Child = $box
    [void]$modal.Window.ShowDialog()
}

# ---- 2단계 명령어 출력 가져오기 모달 (편집 모드 전용, Draft에만 반영)
function Show-WtInfraImportItemModal($Context, $OsDraft, $Spec, [scriptblock]$OnApplied) {
    $modal = New-WtEditModal "$($OsDraft.hostname) $($Spec.Title)" 760 600
    $dock = [Windows.Controls.DockPanel]::new()
    $dock.Margin = [Windows.Thickness]::new(16)

    $cmdRow = [Windows.Controls.DockPanel]::new()
    $copyBtn = New-WtButton '복사' -Icon 0xE8C8
    $copyBtn.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $copyBtn.Tag = [string]$Spec.Command
    $copyBtn.Add_Click({
        param($s, $e)
        try { [Windows.Clipboard]::SetText([string]$s.Tag); $s.Content = New-WtButtonContent '복사됨' 0xE73E } catch { }
    })
    [Windows.Controls.DockPanel]::SetDock($copyBtn, 'Right')
    [void]$cmdRow.Children.Add($copyBtn)
    [void]$cmdRow.Children.Add((New-WtInfraTextBox ([string]$Spec.Command) -Mono -ReadOnly))

    $inputBox = New-WtInfraTextBox '' -MultiLine -MinHeight 128 -Mono
    $inputBox.MaxHeight = 160
    $inputBox.HorizontalScrollBarVisibility = 'Auto'
    $inputBox.TextWrapping = 'NoWrap'
    $top = New-WtInfraKvGrid @(
        @{ Label = '서버에서 실행할 명령'; Control = $cmdRow }
        @{ Label = '출력 붙여넣기'; Control = $inputBox }
    ) 1

    $actionBar = New-WtStack Horizontal 16
    $actionBar.Margin = [Windows.Thickness]::new(0, 12, 0, 8)
    $checkBtn = New-WtButton '검사'
    $showAllCb = [Windows.Controls.CheckBox]::new()
    Set-WtStyle $showAllCb 'Check'
    $showAllCb.Content = '제외된 것도 보기'
    $showAllCb.VerticalAlignment = 'Center'
    $showAllCb.Visibility = 'Collapsed'
    [void](Add-WtChild $actionBar $checkBtn)
    [void](Add-WtChild $actionBar $showAllCb)
    foreach ($el in $top, $actionBar) { [Windows.Controls.DockPanel]::SetDock($el, 'Top'); [void]$dock.Children.Add($el) }

    $resultHost = [Windows.Controls.ScrollViewer]::new()
    $resultHost.VerticalScrollBarVisibility = 'Auto'; $resultHost.Focusable = $false
    $resultHost.Margin = [Windows.Thickness]::new(-12, 0, -12, 0)
    [void]$dock.Children.Add($resultHost)

    $state = @{ Parsed = $null; Checkboxes = @(); Render = $null }
    $modal.Body.Child = $dock
    Add-WtInfraModalButtons $modal '초안에 적용' ({
        if (-not $state.Parsed) { return }
        foreach ($item in $state.Checkboxes) { $item.Row.Checked = [bool]$item.Box.IsChecked }
        $allRows = @($state.Parsed.Preview) + @($state.Parsed.ExcludedPreview)
        $applied = Apply-WtInfraParsedPreview -OsDraft $OsDraft -Item $Spec.Item -PreviewRows $allRows
        $modal.Window.Close()
        if ($applied -gt 0 -and $OnApplied) { & $OnApplied }
    }.GetNewClosure())
    $applyBtn = $modal.Buttons.Children[0]
    $applyBtn.IsEnabled = $false
    $applyBtn.ToolTip = '출력을 붙여넣고 검사하면 적용할 수 있습니다.'

    $state.Render = {
        param($st)
        $res = $st.Parsed
        if (-not $res) { return }
        foreach ($item in $st.Checkboxes) { $item.Row.Checked = [bool]$item.Box.IsChecked }

        $resStack = [Windows.Controls.StackPanel]::new()
        foreach ($msg in (@($res.Errors | ForEach-Object { @{ Text = $_; Tone = 'err' } }) + @($res.Warnings | ForEach-Object { @{ Text = $_; Tone = 'warn' } }))) {
            $bn = (New-WtInfraBanner $msg.Text $msg.Tone).Root
            $bn.Margin = [Windows.Thickness]::new(12, 0, 12, 8)
            [void]$resStack.Children.Add($bn)
        }
        $shown = if ([bool]$showAllCb.IsChecked) { @($res.Preview) + @($res.ExcludedPreview) } else { @($res.Preview) }
        $cbs = [Collections.Generic.List[object]]::new()
        if ($shown.Count) {
            $rows = @(foreach ($pr in $shown) {
                $cb = [Windows.Controls.CheckBox]::new()
                Set-WtStyle $cb 'Check'
                $cb.IsChecked = [bool]$pr.Checked
                $cbs.Add(@{ Box = $cb; Row = $pr })
                , @($cb, (New-WtInfraDiffBadge $pr.Tag), $pr.Label, $pr.Before, $pr.After)
            })
            [void]$resStack.Children.Add((New-WtInfraTable -Columns @(
                @{ Header = '적용'; Width = 56 }
                @{ Header = '변경'; Width = 72 }
                @{ Header = '항목'; Width = 144 }
                @{ Header = '기존'; Width = '*'; MinWidth = 130; Sub = $true }
                @{ Header = '결과'; Width = '*'; MinWidth = 150 }
            ) -Rows $rows))
        }
        $st.Checkboxes = $cbs.ToArray()
        $resultHost.Content = $resStack
        $applyBtn.IsEnabled = (-not $res.Errors.Count -and ($res.Preview.Count -gt 0 -or $res.ExcludedPreview.Count -gt 0))
        $applyBtn.ToolTip = if ($applyBtn.IsEnabled) { $null } else { '적용할 내용이 없습니다.' }
    }.GetNewClosure()

    $checkBtn.Add_Click({
        $res = ConvertFrom-WtInfraCommandOutput -Context $Context -OsDraft $OsDraft -Item $Spec.Item -OutputText $inputBox.Text
        $state.Checkboxes = @()
        $state.Parsed = $res
        $showAllCb.IsChecked = $false
        $showAllCb.Visibility = if ($res.ExcludedPreview.Count -gt 0) { 'Visible' } else { 'Collapsed' }
        & $state.Render $state
    }.GetNewClosure())
    $showAllCb.Add_Checked({ & $state.Render $state }.GetNewClosure())
    $showAllCb.Add_Unchecked({ & $state.Render $state }.GetNewClosure())
    Set-WtInfraFirstFocus $modal.Window $inputBox
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraImportHubModal($Context, $OsDraft, [scriptblock]$OnApplied) {
    $prof = Get-WtInfraOsProfile $Context $OsDraft
    $modal = New-WtEditModal "$($OsDraft.hostname) 명령어 ($prof)" 680 360
    $rows = @(foreach ($sp in @(Get-WtInfraCommandSpecs $prof)) {
        $curCount = switch ($sp.Item) {
            'kernel' { [int][bool][string]$OsDraft.kernel }
            'mounts' { @((Get-WtField $OsDraft 'mounts')).Count }
            'networks' { @((Get-WtField $OsDraft 'networks')).Count }
            'sw' { @((Get-WtField $OsDraft 'swList')).Count }
        }
        $openBtn = New-WtInfraLinkButton '출력 넣기'
        $openBtn.Tag = $sp
        $openBtn.Add_Click({
            param($s, $e)
            Show-WtInfraImportItemModal $Context $OsDraft $s.Tag $OnApplied
        }.GetNewClosure())
        , @($sp.Title, $sp.Command, $(if ($curCount) { "$($curCount)건" } else { '' }), $openBtn)
    })
    $box = New-WtInfraTable -Columns @(
        @{ Header = '항목'; Width = 168 }
        @{ Header = '명령어'; Width = '*'; MinWidth = 200; Mono = $true }
        @{ Header = '입력됨'; Width = 72; Align = 'Right' }
        @{ Header = ''; Width = 96 }
    ) -Rows $rows
    $box.Margin = [Windows.Thickness]::new(4, 4, 4, 0)
    $box.VerticalAlignment = 'Top'
    $modal.Body.Child = $box
    Add-WtInfraModalButtons $modal
    [void]$modal.Window.ShowDialog()
}

# ---- OS / VM 행 추가·편집 모달 (네트워크 / 마운트 / SW)
function Show-WtInfraNetRowModal($Context, $Existing = $null, [scriptblock]$OnSave = $null) {
    $modal = New-WtModal $(if ($Existing) { '네트워크 수정' } else { '네트워크 추가' })
    $cur = { param($k, $def) if ($Existing) { [string]$Existing.$k } else { $def } }
    $fPurp = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'netPurposes') -SelectedValue (& $cur 'purposeId' '') -AllowEmpty
    $fIp = New-WtInfraTextBox (& $cur 'ip' '') -Mono
    $fPref = New-WtInfraTextBox (& $cur 'prefix' '24') -Mono
    $fGw = New-WtInfraTextBox (& $cur 'gateway' '') -Mono
    $fNic = New-WtInfraTextBox (& $cur 'nic' '') -Mono
    $fVlan = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'vlans') -SelectedValue (& $cur 'vlanId' '') -AllowEmpty
    $fNote = New-WtInfraTextBox (& $cur 'note' '')
    [void](Add-WtChild $modal.Body (New-WtInfraKvGrid @(
        @{ Label = 'IP'; Control = $fIp }
        @{ Label = 'Prefix'; Control = $fPref }
        @{ Label = '게이트웨이'; Control = $fGw }
        @{ Label = '용도'; Control = $fPurp.Root }
        @{ Label = 'NIC'; Control = $fNic }
        @{ Label = 'VLAN'; Control = $fVlan.Root }
        @{ Label = '비고'; Control = $fNote }
    ) 2))
    Add-WtInfraModalButtons $modal '적용' ({
        $ipVal = $fIp.Text.Trim()
        if (-not $ipVal) { $modal.Error.Text = 'IP를 입력하세요.'; $modal.Error.Visibility = 'Visible'; [void]$fIp.Focus(); return }
        $row = [pscustomobject][ordered]@{
            purposeId = (& $fPurp.GetValue); ip = $ipVal; prefix = $fPref.Text.Trim()
            gateway = $fGw.Text.Trim(); nic = $fNic.Text.Trim(); vlanId = (& $fVlan.GetValue); note = $fNote.Text.Trim()
        }
        $modal.Window.DialogResult = $true
        if ($OnSave) { & $OnSave $row }
    }.GetNewClosure())
    Set-WtInfraFirstFocus $modal.Window $fIp
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraMountRowModal($Context, $Existing = $null, [scriptblock]$OnSave = $null) {
    $modal = New-WtModal $(if ($Existing) { '마운트 수정' } else { '마운트 추가' })
    $cur = { param($k) if ($Existing) { [string]$Existing.$k } else { '' } }
    $fPath = New-WtInfraTextBox (& $cur 'path') -Mono
    $fType = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'mountTypes') -SelectedValue (& $cur 'sourceTypeId') -AllowEmpty
    $fFs = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'fsTypes') -SelectedValue (& $cur 'fsId') -AllowEmpty
    $fSize = New-WtInfraTextBox (& $cur 'sizeGB')
    $fSrc = New-WtInfraTextBox (& $cur 'sourceRef') -Mono
    $fNote = New-WtInfraTextBox (& $cur 'note')
    [void](Add-WtChild $modal.Body (New-WtInfraKvGrid @(
        @{ Label = '마운트 경로'; Control = $fPath }
        @{ Label = '유형'; Control = $fType.Root }
        @{ Label = '파일시스템'; Control = $fFs.Root }
        @{ Label = '크기 (GB)'; Control = $fSize }
        @{ Label = '소스'; Control = $fSrc }
        @{ Label = '비고'; Control = $fNote }
    ) 2))
    Add-WtInfraModalButtons $modal '적용' ({
        $pVal = $fPath.Text.Trim()
        if (-not $pVal) { $modal.Error.Text = '마운트 경로를 입력하세요.'; $modal.Error.Visibility = 'Visible'; [void]$fPath.Focus(); return }
        $sz = 0; [void][int]::TryParse($fSize.Text.Trim(), [ref]$sz)
        $row = [pscustomobject][ordered]@{
            path = $pVal; sourceTypeId = (& $fType.GetValue); fsId = (& $fFs.GetValue)
            sizeGB = $sz; sourceRef = $fSrc.Text.Trim(); note = $fNote.Text.Trim()
        }
        $modal.Window.DialogResult = $true
        if ($OnSave) { & $OnSave $row }
    }.GetNewClosure())
    Set-WtInfraFirstFocus $modal.Window $fPath
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraSwRowModal($Context, $Existing = $null, [scriptblock]$OnSave = $null) {
    $modal = New-WtModal $(if ($Existing) { '설치 SW 수정' } else { '설치 SW 추가' })
    $cur = { param($k) if ($Existing) { [string]$Existing.$k } else { '' } }
    $fSw = New-WtInfraSearchCombo -Options (Get-WtInfraSwCatalogOptions $Context) -SelectedValue (& $cur 'swId')
    $fVer = New-WtInfraTextBox (& $cur 'version') -Mono
    $fPort = New-WtInfraTextBox (& $cur 'port') -Mono
    $fNote = New-WtInfraTextBox (& $cur 'note')
    [void](Add-WtChild $modal.Body (New-WtInfraKvGrid @(
        @{ Label = 'SW'; Control = $fSw.Root }
        @{ Label = '버전'; Control = $fVer }
        @{ Label = '포트'; Control = $fPort }
        @{ Label = '비고'; Control = $fNote }
    ) 2))
    Add-WtInfraModalButtons $modal '적용' ({
        $sid = & $fSw.GetValue
        if (-not $sid) { $modal.Error.Text = 'SW를 선택하세요.'; $modal.Error.Visibility = 'Visible'; [void]$fSw.Button.Focus(); return }
        $row = [pscustomobject][ordered]@{
            swId = $sid; version = $fVer.Text.Trim(); port = $fPort.Text.Trim(); note = $fNote.Text.Trim()
        }
        $modal.Window.DialogResult = $true
        if ($OnSave) { & $OnSave $row }
    }.GetNewClosure())
    Set-WtInfraFirstFocus $modal.Window $fSw.Button
    [void]$modal.Window.ShowDialog()
}

# ---- 네트워크 · 마운트 · 설치 SW 목록 (보기와 편집이 같은 열을 쓴다)
$script:osLists = @{
    networks = @{
        Title = '네트워크'
        Columns = @(
            @{ Header = '용도'; Width = 88 }
            @{ Header = 'IP / Prefix'; Width = 176; Mono = $true }
            @{ Header = '게이트웨이'; Width = 128; Mono = $true }
            @{ Header = 'NIC'; Width = 96; Mono = $true }
            @{ Header = 'VLAN'; Width = '*'; MinWidth = 96 }
        )
        Cells = { param($c, $n) @((Get-WtInfraLookupName $c 'netPurposes' ([string]$n.purposeId)), "$([string]$n.ip)$(if ($n.prefix) { "/$($n.prefix)" })", [string]$n.gateway, [string]$n.nic, (Get-WtInfraLookupName $c 'vlans' ([string]$n.vlanId))) }
        Modal = { param($c, $x, $f) Show-WtInfraNetRowModal $c $x $f }
    }
    mounts = @{
        Title = '파일시스템 / 마운트'
        Columns = @(
            @{ Header = '경로'; Width = 136; Mono = $true }
            @{ Header = '유형'; Width = 120 }
            @{ Header = 'FS'; Width = 72 }
            @{ Header = '크기'; Width = 96; Align = 'Right' }
            @{ Header = '소스'; Width = '1.6*'; MinWidth = 160; Mono = $true }
        )
        Cells = { param($c, $m) @([string]$m.path, (Get-WtInfraLookupName $c 'mountTypes' ([string]$m.sourceTypeId)), (Get-WtInfraLookupName $c 'fsTypes' ([string]$m.fsId)), $(if ([int]$m.sizeGB -gt 0) { "$('{0:N0}' -f [int]$m.sizeGB) GB" } else { '' }), [string]$m.sourceRef) }
        Modal = { param($c, $x, $f) Show-WtInfraMountRowModal $c $x $f }
    }
    swList = @{
        Title = '설치 SW'
        Columns = @(
            @{ Header = 'SW'; Width = '1.4*'; MinWidth = 160 }
            @{ Header = '분류'; Width = 104; Sub = $true }
            @{ Header = '버전'; Width = 120; Mono = $true }
            @{ Header = '포트'; Width = 96; Mono = $true }
        )
        Cells = {
            param($c, $s)
            $sc = if ($s.swId -and $c.Catalog.SwById.ContainsKey([string]$s.swId)) { $c.Catalog.SwById[[string]$s.swId] } else { $null }
            @($(if ($sc) { [string]$sc.name } else { [string]$s.swId }), $(if ($sc) { [string]$sc.cat } else { '' }), [string]$s.version, [string]$s.port)
        }
        Modal = { param($c, $x, $f) Show-WtInfraSwRowModal $c $x $f }
    }
}

function Edit-WtInfraOsListRow($Ls, [int]$Index) {
    if ($Ls.Cb.OnSyncBeforeModal) { & $Ls.Cb.OnSyncBeforeModal }
    $items = [Collections.Generic.List[object]]::new()
    foreach ($x in @((Get-WtField $Ls.Os $Ls.Field))) { if ($null -ne $x) { $items.Add($x) } }
    $cur = if ($Index -ge 0) { $items[$Index] } else { $null }
    & $script:osLists[$Ls.Field].Modal $Ls.Ctx $cur ({
        param($row)
        if ($Index -ge 0) { $items[$Index] = $row } else { $items.Add($row) }
        Set-WtField $Ls.Os $Ls.Field $items.ToArray()
        if ($Ls.Cb.OnRerender) { & $Ls.Cb.OnRerender }
    }.GetNewClosure())
}

function Remove-WtInfraOsListRow($Ls, [int]$Index) {
    if ($Ls.Cb.OnSyncBeforeModal) { & $Ls.Cb.OnSyncBeforeModal }
    $items = @((Get-WtField $Ls.Os $Ls.Field))
    Set-WtField $Ls.Os $Ls.Field @(for ($i = 0; $i -lt $items.Count; $i++) { if ($i -ne $Index) { $items[$i] } })
    if ($Ls.Cb.OnRerender) { & $Ls.Cb.OnRerender }
}

$script:onOsListRow = { param($s, $e) $t = $s.Tag; if ($t.Do -eq 'edit') { Edit-WtInfraOsListRow $t.Ls $t.Index } else { Remove-WtInfraOsListRow $t.Ls $t.Index } }

function Add-WtInfraOsListSection($Panel, $Context, $Os, [string]$Field, [bool]$Editable, $Callbacks) {
    $def = $script:osLists[$Field]
    $items = @((Get-WtField $Os $Field) | Where-Object { $null -ne $_ })
    $ls = @{ Ctx = $Context; Os = $Os; Field = $Field; Cb = $Callbacks }
    $hasNote = [bool]@($items | Where-Object { [string]$_.note }).Count
    $rows = @(for ($i = 0; $i -lt $items.Count; $i++) {
        $cells = @(& $def.Cells $Context $items[$i])
        if ($hasNote) { $cells += [string]$items[$i].note }
        if ($Editable) {
            $acts = New-WtStack Horizontal 4
            foreach ($a in @(@('edit', 0xE70F, '수정'), @('del', 0xE74D, '삭제'))) {
                $ab = New-WtButton '' -Kind Icon -Icon $a[1] -ToolTip $a[2]
                [Windows.Automation.AutomationProperties]::SetName($ab, "$($def.Title) $($i + 1)행 $($a[2])")
                Set-WtResource $ab 'Foreground' 'B.Text.Tertiary'
                $ab.Tag = @{ Ls = $ls; Index = $i; Do = $a[0] }
                $ab.Add_Click($script:onOsListRow)
                [void](Add-WtChild $acts $ab)
            }
            $cells += $acts
        }
        , $cells
    })
    $actions = @(if ($Editable) {
        $addBtn = New-WtButton '추가' -Kind Link -Icon 0xE710
        [Windows.Automation.AutomationProperties]::SetName($addBtn, "$($def.Title) 추가")
        $addBtn.Tag = $ls
        $addBtn.Add_Click({ param($s, $e) Edit-WtInfraOsListRow $s.Tag -1 })
        $addBtn
    })
    $content = if ($items.Count) {
        New-WtInfraTable -Columns @(
            $def.Columns
            if ($hasNote) { @{ Header = '비고'; Width = '*'; MinWidth = 96; Sub = $true } }
            if ($Editable) { @{ Header = ''; Width = 80; Align = 'Right' } }
        ) -Rows $rows
    } else { New-WtText '없음' 'T.CaptionMuted' }
    [void](Add-WtInfraSection $Panel $def.Title $actions $content -Count $(if ($items.Count) { "$($items.Count)" } else { '' }))
}

# ---- OS / VM 상세 및 편집 화면
function Get-WtInfraOsCrumbs($Context, $Os, $Callbacks) {
    if ([string](Get-WtField $Os 'hostType') -ceq 'VM') {
        $vs = Get-WtField $Os 'vmSpec'
        $pfId = [string](Get-WtField $vs 'platformId'); $clId = [string](Get-WtField $vs 'clusterId'); $hostId = [string](Get-WtField $vs 'hostOsId')
        $pfName = Get-WtInfraLookupName $Context 'platforms' $pfId
        $clName = Get-WtInfraLookupName $Context 'clusters' $clId
        return @(
            if ($pfName) { @{ Text = $pfName; Cb = $Callbacks; Name = 'OnJumpVmMap'; Arg = @($pfId, '') } }
            if ($clName) { @{ Text = $clName; Cb = $Callbacks; Name = 'OnJumpVmMap'; Arg = @($pfId, $clId) } }
            if ($hostId -and $Context.OsById.ContainsKey($hostId)) { @{ Text = [string]$Context.OsById[$hostId].hostname; Cb = $Callbacks; Name = 'OnJumpOs'; Arg = $hostId } }
        )
    }
    $hwId = [string](Get-WtField $Os 'hwId')
    if (-not $hwId -or -not $Context.HwById.ContainsKey($hwId)) { return @() }
    $hw = $Context.HwById[$hwId]
    @(Get-WtInfraHwCrumbs $Context $hw $Callbacks | Select-Object -First 2) + @(@{ Text = [string]$hw.name; Cb = $Callbacks; Name = 'OnJumpHw'; Arg = $hwId })
}

function Get-WtInfraEoslLeft([string]$DateText) {
    $d = [datetime]::MinValue
    if (-not [datetime]::TryParse($DateText, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None, [ref]$d)) { return '' }
    $days = ($d.Date - (Get-Date).Date).Days
    if ($days -lt 0) { return '만료' }
    if ($days -lt 60) { return "$($days)일 남음" }
    if ($days -lt 730) { return "$([Math]::Floor($days / 30.4))개월 남음" }
    "$([Math]::Floor($days / 365.25))년 남음"
}

function Get-WtInfraOsFacts($Context, $Os, $OsCat, $Hv, $Callbacks) {
    $ht = [string](Get-WtField $Os 'hostType')
    $nets = @((Get-WtField $Os 'networks') | Where-Object { $_ -and [string]$_.ip })
    $others = @($nets | Select-Object -Skip 1 | ForEach-Object { "$(Get-WtInfraLookupName $Context 'netPurposes' ([string]$_.purposeId)) $($_.ip)".Trim() })
    $facts = [Collections.Generic.List[object]]::new()
    $facts.Add(@{ Label = '대표 IP'; Value = $(if ($nets.Count) { [string]$nets[0].ip } else { '미입력' }); Note = $others })
    if ($ht -ceq 'VM') {
        $vs = Get-WtField $Os 'vmSpec'
        $ds = Get-WtInfraLookupName $Context 'datastores' ([string](Get-WtField $vs 'datastoreId'))
        $facts.Add(@{ Label = '할당 자원'; Value = "$([int]$vs.vcpu) vCPU, $([int]$vs.vramGB) GB"; Note = @($(if ([int]$vs.vdiskGB) { "디스크 $('{0:N0}' -f [int]$vs.vdiskGB) GB" }), $ds) })
    } elseif ($Hv) {
        $facts.Add(@{ Label = '소속 VM'; Value = "$($Hv.VmCount)대"; Note = ((@($(if ($Hv.PhysCores -gt 0) { "vCPU $($Hv.VcpuRatio)배" }), $(if ($Hv.PhysRamGB -gt 0) { "vRAM $($Hv.VramPct)%" })) | Where-Object { $_ }) -join ', ') })
    } else {
        $hwId = [string](Get-WtField $Os 'hwId')
        $hwName = if ($hwId -and $Context.HwById.ContainsKey($hwId)) { [string]$Context.HwById[$hwId].name } else { '' }
        $facts.Add(@{ Label = '물리 HW'; Value = $(if ($hwName) { $hwName } else { '미지정' }) })
    }
    $lic = Get-WtField $Os 'license'
    $fixed = [string](Get-WtField $lic 'eoslConfirmed')
    $eosl = if ($fixed) { $fixed } elseif ($OsCat) { [string](Get-WtField $OsCat 'refEoSL') } else { '' }
    $expired = $eosl -and (Test-WtInfraDateExpired $eosl)
    $left = if ($eosl) { Get-WtInfraEoslLeft $eosl } else { '' }
    $eoslFact = @{ Label = 'EoSL'; Value = $(if ($eosl) { $eosl } else { '미입력' }); Note = $(if ($eosl) { (@($(if ($expired) { '만료' } else { $left }), $(if (-not $fixed) { '참고값' })) | Where-Object { $_ }) -join ', ' }) }
    if ($expired) {
        $val = New-WtText $eosl 'Fact.Value'; Set-WtResource $val 'Foreground' 'B.Status.Error.Text'
        $eoslFact.Value = $val
    }
    $facts.Add($eoslFact)
    $sws = @((Get-WtField $Os 'swList') | Where-Object { $null -ne $_ })
    $names = @($sws | ForEach-Object { $sid = [string]$_.swId; if ($Context.Catalog.SwById.ContainsKey($sid)) { [string]$Context.Catalog.SwById[$sid].name } else { $sid } })
    $facts.Add(@{ Label = '설치 SW'; Value = $(if ($sws.Count) { "$($sws.Count)개" } else { '없음' }); Note = $names })
    $facts.ToArray()
}

function Add-WtInfraOsViewSections($Panel, $Context, $Os, $OsCat, $Callbacks) {
    $ht = [string](Get-WtField $Os 'hostType')
    $hv = if ($ht -ceq '하이퍼바이저') { Get-WtInfraHypervisorSummary $Context ([string]$Os.id) } else { $null }
    [void]$Panel.Children.Add((New-WtInfraFactStrip @(Get-WtInfraOsFacts $Context $Os $OsCat $hv $Callbacks)))

    [void](Add-WtInfraSection $Panel '기본 정보' @(New-WtInfraOsLicenseButton $Context $Os $false) (New-WtInfraFacts @(
        @(
            @{ Label = 'OS'; Value = $(if ($OsCat) { [string]$OsCat.name } else { [string]$Os.osCatalogId }) }
            @{ Label = '커널, 빌드'; Value = [string]$Os.kernel; Mono = $true }
            @{ Label = '아키텍처'; Value = [string]$Os.arch }
            @{ Label = '역할'; Value = [string]$Os.role }
        ),
        @(
            @{ Label = '업무'; Value = (Get-WtInfraLookupName $Context 'businesses' ([string]$Os.businessId)) }
            @{ Label = '관리 주체'; Value = (Get-WtInfraLookupName $Context 'owners' ([string]$Os.ownerId)) }
            @{ Label = '계열사'; Value = (Get-WtInfraLookupName $Context 'companies' ([string]$Os.companyId)) }
        )
    )))

    if ($ht -ceq 'VM') {
        $vs = Get-WtField $Os 'vmSpec'
        $hostId = [string](Get-WtField $vs 'hostOsId')
        $hostName = if ($hostId -and $Context.OsById.ContainsKey($hostId)) { [string]$Context.OsById[$hostId].hostname } else { '' }
        $hostLink = if ($hostName) { New-WtInfraOsJumpLink $hostName $Callbacks 'OnJumpOs' $hostId } else { $null }
        [void](Add-WtInfraSection $Panel '하드웨어 스펙' @() (New-WtInfraFacts @(
            @(
                @{ Label = 'vCPU'; Value = $(if ([int]$vs.vcpu) { "$($vs.vcpu)" }) }
                @{ Label = 'vRAM'; Value = $(if ([int]$vs.vramGB) { "$($vs.vramGB) GB" }) }
                @{ Label = 'vDisk'; Value = $(if ([int]$vs.vdiskGB) { "$('{0:N0}' -f [int]$vs.vdiskGB) GB" }) }
                @{ Label = 'VM Tools'; Value = [string]$vs.vmTools }
            ),
            @(
                @{ Label = '호스트'; Value = $hostName; Control = $hostLink }
                @{ Label = '클러스터'; Value = (Get-WtInfraLookupName $Context 'clusters' ([string]$vs.clusterId)) }
                @{ Label = '플랫폼'; Value = (Get-WtInfraLookupName $Context 'platforms' ([string]$vs.platformId)) }
                @{ Label = '스토어'; Value = (Get-WtInfraLookupName $Context 'datastores' ([string]$vs.datastoreId)) }
            )
        )))
    } else {
        $hwId = [string](Get-WtField $Os 'hwId')
        $hw = if ($hwId -and $Context.HwById.ContainsKey($hwId)) { $Context.HwById[$hwId] } else { $null }
        if ($hw) {
            $comp = Get-WtField $hw 'compute'
            $part = { param($id) if ($id -and $Context.Catalog.PartsById.ContainsKey([string]$id)) { $Context.Catalog.PartsById[[string]$id] } }
            $cpu = & $part $comp.cpuPartId; $ram = & $part $comp.ramPartId
            [void](Add-WtInfraSection $Panel '하드웨어 스펙' @() (New-WtInfraFacts @(
                @(
                    @{ Label = '물리 HW'; Control = (New-WtInfraOsJumpLink ([string]$hw.name) $Callbacks 'OnJumpHw' $hwId) }
                    @{ Label = '모델'; Value = $(if ($hw.modelId -and $Context.Catalog.ModelsById.ContainsKey([string]$hw.modelId)) { Get-WtInfraModelLabel $Context.Catalog.ModelsById[[string]$hw.modelId] }) }
                ),
                @(
                    @{ Label = 'CPU'; Value = $(if ($cpu) { "$(Get-WtInfraPartLabel $cpu) x $($comp.cpuQty)" }) }
                    @{ Label = '메모리'; Value = $(if ($ram) { "$('{0:N0}' -f ([int]$ram.capacityGB * [int]$comp.ramQty)) GB" }) }
                )
            )))
        } else { [void](Add-WtInfraSection $Panel '하드웨어 스펙' @() (New-WtText '연결된 물리 HW가 없습니다.' 'T.CaptionMuted')) }
    }

    if ($hv) {
        $vmRows = @(foreach ($vm in $hv.Vms) {
            $spec = Get-WtField $vm 'vmSpec'
            $vmOs = if ($vm.osCatalogId -and $Context.Catalog.OsById.ContainsKey([string]$vm.osCatalogId)) { [string]$Context.Catalog.OsById[[string]$vm.osCatalogId].name } else { '' }
            , @((New-WtInfraOsJumpLink ([string]$vm.hostname) $Callbacks 'OnJumpOs' ([string]$vm.id)), $vmOs, "$($spec.vcpu)", "$($spec.vramGB) GB", (New-WtInfraStatusCell $Context ([string]$vm.statusId)))
        })
        $sum = @($(if ($hv.PhysCores -gt 0) { "vCPU $($hv.VcpuTotal) / $($hv.PhysCores)코어 ($($hv.VcpuRatio)배)" }), $(if ($hv.PhysRamGB -gt 0) { "vRAM $($hv.VramTotalGB) / $($hv.PhysRamGB) GB ($($hv.VramPct)%)" })) | Where-Object { $_ }
        $content = if ($vmRows.Count) {
            New-WtInfraTable -Columns @(
                @{ Header = '호스트명'; Width = '*'; MinWidth = 150 }
                @{ Header = 'OS'; Width = '1.3*'; MinWidth = 160 }
                @{ Header = 'vCPU'; Width = 80; Align = 'Right' }
                @{ Header = 'vRAM'; Width = 96; Align = 'Right' }
                @{ Header = '상태'; Width = 96 }
            ) -Rows $vmRows
        } else { New-WtText '소속 VM이 없습니다.' 'T.CaptionMuted' }
        [void](Add-WtInfraSection $Panel '소속 VM' @() $content -Count ((@("$($hv.VmCount)대") + $sum) -join ', '))
    }

    foreach ($field in 'networks', 'mounts', 'swList') { Add-WtInfraOsListSection $Panel $Context $Os $field $false $Callbacks }
    if ([string]$Os.note) { [void](Add-WtInfraSection $Panel '비고' @() (New-WtText ([string]$Os.note) 'T.Body')) }
}

function New-WtInfraOsJumpLink([string]$Text, $Callbacks, [string]$CbName, [string]$Id) {
    $lnk = New-WtInfraLinkButton $Text
    Set-WtInfraCallback $lnk $Callbacks $CbName $Id
    $lnk
}

function New-WtInfraOsLicenseButton($Context, $Os, [bool]$Editable) {
    $btn = New-WtButton '라이선스 / EoSL' -Kind Link
    $btn.Tag = @{ Ctx = $Context; Os = $Os; Edit = $Editable }
    $btn.Add_Click({ param($s, $e) Show-WtInfraOsLicenseModal $s.Tag.Ctx $s.Tag.Os $s.Tag.Edit })
    $btn
}

function Add-WtInfraOsEditSections($Panel, $Context, $Os, $Callbacks) {
    $const = Get-WtInfraConstants
    $ht = [string](Get-WtField $Os 'hostType')
    $osCatId = [string](Get-WtField $Os 'osCatalogId')
    $plain = { param($vals) @($vals | ForEach-Object { [pscustomobject]@{ Value = $_; Label = $_; Sub = '' } }) }
    $fHost = New-WtInfraTextBox ([string]$Os.hostname) -Mono
    $fStatus = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'statuses') -SelectedValue ([string]$Os.statusId)
    $fType = New-WtInfraComboBox $const.HostTypes $ht
    $fOsCat = New-WtInfraSearchCombo -Options (Get-WtInfraOsCatalogOptions $Context) -SelectedValue $osCatId -AllowEmpty
    $fArch = New-WtInfraSearchCombo -Options (& $plain @('x86_64', 'aarch64', 'ia64', 'ppc64le')) -SelectedValue ([string]$Os.arch) -AllowCustom
    $fKernel = New-WtInfraSearchCombo -Options (& $plain @(Get-WtInfraDynamicKernels $Context $osCatId)) -SelectedValue ([string]$Os.kernel) -Placeholder '고르거나 직접 입력' -AllowEmpty -AllowCustom
    $fOwner = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'owners') -SelectedValue ([string]$Os.ownerId) -AllowEmpty
    $fComp = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'companies') -SelectedValue ([string]$Os.companyId) -AllowEmpty
    $fBiz = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'businesses') -SelectedValue ([string]$Os.businessId) -AllowEmpty
    $fRole = New-WtInfraTextBox ([string]$Os.role)

    $fType.Add_SelectionChanged({
        param($s, $e)
        $nt = [string]$s.SelectedItem
        if ($nt -and $nt -cne [string]$Os.hostType -and $Callbacks.OnHostTypeChanged) {
            & $Callbacks.OnHostTypeChanged $nt
        }
    }.GetNewClosure())

    [void](Add-WtInfraSection $Panel '기본 정보' @(New-WtInfraOsLicenseButton $Context $Os $true) (New-WtInfraKvGrid @(
        @{ Label = '호스트명'; Control = $fHost }
        @{ Label = '상태'; Control = $fStatus.Root }
        @{ Label = '업무'; Control = $fBiz.Root }
        @{ Label = '유형'; Control = $fType }
        @{ Label = '역할'; Control = $fRole }
        @{ Label = '관리 주체'; Control = $fOwner.Root }
        @{ Label = 'OS'; Control = $fOsCat.Root }
        @{ Label = '커널 / 빌드'; Control = $fKernel.Root }
        @{ Label = '계열사'; Control = $fComp.Root }
        @{ Label = '아키텍처'; Control = $fArch.Root }
    ) 3))

    $edRefs = @{
        Host = $fHost; Status = $fStatus; Type = $fType; OsCat = $fOsCat; Arch = $fArch
        Kernel = $fKernel; Owner = $fOwner; Comp = $fComp; Biz = $fBiz; Role = $fRole
    }

    if ($ht -ceq 'VM') {
        $vs = Get-WtField $Os 'vmSpec'
        $curPfId = [string]$vs.platformId
        $clOpts = if ($curPfId) { Get-WtInfraLookupOptions $Context 'clusters' 'platformId' $curPfId } else { Get-WtInfraLookupOptions $Context 'clusters' }
        $fCl = New-WtInfraSearchCombo -Options $clOpts -SelectedValue ([string]$vs.clusterId) -AllowEmpty
        $fPf = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'platforms') -SelectedValue $curPfId -AllowEmpty -OnChange ({
            param($newPfId)
            $filteredCls = if ($newPfId) { Get-WtInfraLookupOptions $Context 'clusters' 'platformId' $newPfId } else { Get-WtInfraLookupOptions $Context 'clusters' }
            & $fCl.SetOptions $filteredCls
            $curC = & $fCl.GetValue
            if ($curC -and -not @($filteredCls | Where-Object { [string]$_.Value -ceq $curC }).Count) {
                & $fCl.SetValue ''
            }
        }.GetNewClosure())
        $fHv = New-WtInfraSearchCombo -Options (Get-WtInfraHypervisorOptions $Context ([string]$Os.id)) -SelectedValue ([string]$vs.hostOsId) -AllowEmpty
        $fVcpu = New-WtInfraTextBox ([string]$vs.vcpu)
        $fVram = New-WtInfraTextBox ([string]$vs.vramGB)
        $fVdisk = New-WtInfraTextBox ([string]$vs.vdiskGB)
        $fDs = New-WtInfraSearchCombo -Options (Get-WtInfraLookupOptions $Context 'datastores') -SelectedValue ([string]$vs.datastoreId) -AllowEmpty
        $fTools = New-WtInfraTextBox ([string]$vs.vmTools)
        [void](Add-WtInfraSection $Panel '하드웨어 스펙' @() (New-WtInfraKvGrid @(
            @{ Label = 'vCPU'; Control = $fVcpu }
            @{ Label = 'vRAM (GB)'; Control = $fVram }
            @{ Label = 'vDisk (GB)'; Control = $fVdisk }
            @{ Label = '플랫폼'; Control = $fPf.Root }
            @{ Label = '클러스터'; Control = $fCl.Root }
            @{ Label = '호스트 하이퍼바이저'; Control = $fHv.Root }
            @{ Label = '데이터스토어'; Control = $fDs.Root }
            @{ Label = 'VM Tools'; Control = $fTools }
        ) 3))
        $edRefs.Pf = $fPf; $edRefs.Cl = $fCl; $edRefs.Hv = $fHv; $edRefs.Vcpu = $fVcpu
        $edRefs.Vram = $fVram; $edRefs.Vdisk = $fVdisk; $edRefs.Ds = $fDs; $edRefs.Tools = $fTools
    } else {
        $fHw = New-WtInfraSearchCombo -Options (Get-WtInfraHwLinkOptions $Context) -SelectedValue ([string]$Os.hwId) -AllowEmpty
        [void](Add-WtInfraSection $Panel '하드웨어 스펙' @() (New-WtInfraKvGrid @(@{ Label = '연결 물리 HW'; Control = $fHw.Root }) 3))
        $edRefs.Hw = $fHw
    }

    foreach ($field in 'networks', 'mounts', 'swList') { Add-WtInfraOsListSection $Panel $Context $Os $field $true $Callbacks }

    $fNote = New-WtInfraTextBox ([string]$Os.note) -MultiLine -MinHeight 72
    [void](Add-WtInfraSection $Panel '비고' @() $fNote)
    $edRefs.Note = $fNote

    {
        Set-WtField $Os 'hostname' $edRefs.Host.Text.Trim()
        Set-WtField $Os 'statusId' (& $edRefs.Status.GetValue)
        if ($edRefs.Type.SelectedItem) { Set-WtField $Os 'hostType' ([string]$edRefs.Type.SelectedItem) }
        Set-WtField $Os 'osCatalogId' (& $edRefs.OsCat.GetValue)
        Set-WtField $Os 'arch' (& $edRefs.Arch.GetValue)
        Set-WtField $Os 'kernel' (& $edRefs.Kernel.GetValue)
        Set-WtField $Os 'ownerId' (& $edRefs.Owner.GetValue)
        Set-WtField $Os 'companyId' (& $edRefs.Comp.GetValue)
        Set-WtField $Os 'businessId' (& $edRefs.Biz.GetValue)
        Set-WtField $Os 'role' $edRefs.Role.Text.Trim()
        Set-WtField $Os 'note' $edRefs.Note.Text.Trim()
        if ($edRefs.Hw) {
            Set-WtField $Os 'hwId' (& $edRefs.Hw.GetValue)
        }
        if ($edRefs.Pf) {
            Set-WtField $Os.vmSpec 'platformId' (& $edRefs.Pf.GetValue)
            Set-WtField $Os.vmSpec 'clusterId' (& $edRefs.Cl.GetValue)
            Set-WtField $Os.vmSpec 'hostOsId' (& $edRefs.Hv.GetValue)
            $vc = 0; [void][int]::TryParse($edRefs.Vcpu.Text.Trim(), [ref]$vc); Set-WtField $Os.vmSpec 'vcpu' $vc
            $vr = 0; [void][int]::TryParse($edRefs.Vram.Text.Trim(), [ref]$vr); Set-WtField $Os.vmSpec 'vramGB' $vr
            $vd = 0; [void][int]::TryParse($edRefs.Vdisk.Text.Trim(), [ref]$vd); Set-WtField $Os.vmSpec 'vdiskGB' $vd
            Set-WtField $Os.vmSpec 'datastoreId' (& $edRefs.Ds.GetValue)
            Set-WtField $Os.vmSpec 'vmTools' $edRefs.Tools.Text.Trim()
        }
    }.GetNewClosure()
}

function Build-WtInfraOsDetailView {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)]$Os,
        [bool]$Editing = $false,
        [hashtable]$Callbacks = @{}
    )
    $ht = [string](Get-WtField $Os 'hostType')
    $osCatId = [string](Get-WtField $Os 'osCatalogId')
    $osCat = if ($osCatId -and $Context.Catalog.OsById.ContainsKey($osCatId)) { $Context.Catalog.OsById[$osCatId] } else { $null }

    $act = {
        param([string]$Text, [string]$Do, [string]$Kind = 'Default', [int]$Icon = 0)
        $b = if ($Icon) { New-WtButton '' -Kind Icon -Icon $Icon -ToolTip $Text } else { New-WtButton $Text -Kind $Kind }
        if ($Icon) { [Windows.Automation.AutomationProperties]::SetName($b, $Text) }
        $b.Tag = @{ Do = $Do; Ctx = $Context; Os = $Os; Cb = $Callbacks }
        $b.Add_Click({ param($s, $e) Invoke-WtInfraOsAction $s.Tag })
        $b
    }
    $actions = if ($Editing) {
        @((& $act '명령어' 'import'), (& $act '저장' 'OnSave' 'Primary'), (& $act '취소' 'OnCancel'))
    } else {
        @($(if ($ht -in '하이퍼바이저', 'VM') { & $act 'VM 구성도' 'vmmap' }), (& $act '변경 이력' 'history'), (& $act '편집' 'OnStartEdit' 'Default' 0xE70F), (& $act '삭제' 'OnDelete' 'Default' 0xE74D)) | Where-Object { $_ }
    }
    $page = New-WtInfraPage -Title $(if ([string]$Os.hostname) { [string]$Os.hostname } else { '새 OS / VM' }) -Crumbs @(Get-WtInfraOsCrumbs $Context $Os $Callbacks) `
        -Sub $ht -Actions @($actions) `
        -Badges @((New-WtInfraStatusBadge $Context ([string]$Os.statusId)), $(if ($Editing) { New-WtInfraBadge '편집 중' 'info' }))

    if ($Editing) { return @{ Root = $page.Root; Sync = (Add-WtInfraOsEditSections $page.Panel $Context $Os $Callbacks); Panel = $page.Panel } }
    Add-WtInfraOsViewSections $page.Panel $Context $Os $osCat $Callbacks
    @{ Root = $page.Root; Sync = $null }
}

function Invoke-WtInfraOsAction($T) {
    switch ($T.Do) {
        'vmmap' {
            $vs = Get-WtField $T.Os 'vmSpec'
            if ($T.Cb.OnJumpVmMap) { & $T.Cb.OnJumpVmMap ([string](Get-WtField $vs 'platformId')) ([string](Get-WtField $vs 'clusterId')) }
        }
        'history' { Show-WtInfraHistoryModal -Kind 'os' -Id ([string]$T.Os.id) -Title ([string]$T.Os.hostname) -OnRestore $T.Cb.OnRestore }
        'import' {
            if ($T.Cb.OnSyncBeforeModal) { & $T.Cb.OnSyncBeforeModal }
            Show-WtInfraImportHubModal $T.Ctx $T.Os $T.Cb.OnRerender
        }
        default { $fn = $T.Cb[$T.Do]; if ($fn) { & $fn } }
    }
}

# ---- 전체 표 / SW 필터 조회 (포함 / 미포함)
function Get-WtInfraMatrixColumns {
    $text = { param($path, $style, $more) "<TextBlock {COL} Text=`"{Binding $path}`" ToolTip=`"{Binding $path}`" Style=`"{DynamicResource $style}`" $more TextWrapping=`"NoWrap`" TextTrimming=`"CharacterEllipsis`" VerticalAlignment=`"Center`" Margin=`"0,0,12,0`"/>" }
    @(
        @{ Header = '호스트명'; Wide = '180'; Narrow = '136'; Cell = '<Button {COL} Content="{Binding Hostname}" Style="{DynamicResource Table.Link}" Margin="-4,0,8,0"/>' }
        @{ Header = '유형'; Wide = '96'; Narrow = '88'; Cell = (& $text 'HostType' 'T.Sub' '') }
        @{ Header = 'OS'; Wide = '*'; Narrow = '*'; Cell = (& $text 'OsName' 'T.Body' '') }
        @{ Header = '대표 IP'; Wide = '144'; Narrow = '128'; Cell = (& $text 'FirstIp' 'T.Body' 'FontFamily="{DynamicResource Font.Mono}"') }
        @{ Header = '상태'; Wide = '88'; Narrow = '68'; Cell = (Get-WtInfraStatusChipXaml '{COL} HorizontalAlignment="Left"') }
        @{ Header = '설치 SW'; Wide = '1.5*'; Narrow = '1.2*'; Cell = (& $text 'SwSummary' 'T.Sub' '') }
    )
}

function Build-WtInfraOsMatrixView {
    param(
        [Parameter(Mandatory)]$Context,
        [scriptblock]$OnSelectOs = $null,
        [scriptblock]$OnBack = $null
    )
    $actions = @(if ($OnBack) {
        $backBtn = New-WtButton '상세 보기' -Icon 0xE76B
        $backBtn.Tag = $OnBack
        $backBtn.Add_Click({ param($s, $e) & $s.Tag })
        $backBtn
    })
    $page = New-WtInfraPage -Title '전체 표' -Crumbs @(@{ Text = 'OS / VM' }) -Actions $actions -Fill

    $typeCb = New-WtInfraComboBox (@('전체 유형') + @((Get-WtInfraConstants).HostTypes)) '전체 유형'
    $swPick = New-WtInfraSearchCombo -Options (Get-WtInfraSwCatalogOptions $Context) -Placeholder '전체 SW' -AllowEmpty
    $vs = @{ Ctx = $Context; Type = $typeCb; Sw = $swPick; SwMode = '포함'; List = $null; Page = $page; OnSelect = $OnSelectOs }
    $modeSw = New-WtInfraSwitch @(@('포함', '설치됨'), @('미포함', '설치 안 됨')) '포함' 'infra-sw-mode' ({ param($v) $vs.SwMode = $v; if ($vs.List) { & $vs.Refresh } }.GetNewClosure())
    $modeSw.IsEnabled = $false; $modeSw.ToolTip = 'SW를 먼저 고르세요.'
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($modeSw, $true)
    $modeSw.Opacity = 0.5
    $modeSw.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    [void]$page.Panel.Children.Add((New-WtInfraFilterBar @($typeCb, $swPick.Root) @(1, 1.6) $modeSw))

    $table = New-WtInfraListTable -Key 'os-matrix' -Columns (Get-WtInfraMatrixColumns)
    $empty = (New-WtEmptyState '조건에 맞는 OS / VM이 없습니다.' @()).Root
    $empty.Visibility = 'Collapsed'
    $body = [Windows.Controls.Grid]::new()
    [void]$body.Children.Add($table.List); [void]$body.Children.Add($empty)
    [void]$page.Panel.Children.Add($table.Head)
    [void]$page.Panel.Children.Add($body)
    $listBox = $table.List

    $refreshMatrix = {
        $tFilter = [string]$vs.Type.SelectedItem
        $swTarget = & $vs.Sw.GetValue
        $rows = [Collections.Generic.List[object]]::new()
        foreach ($o in $vs.Ctx.OsItems) {
            if ($tFilter -and $tFilter -ne '전체 유형' -and [string]$o.hostType -cne $tFilter) { continue }
            $swIds = @((Get-WtField $o 'swList') | Where-Object { $_ } | ForEach-Object { [string]$_.swId })
            if ($swTarget -and ($swTarget -cin $swIds) -ne ($vs.SwMode -eq '포함')) { continue }
            $osName = if ($o.osCatalogId -and $vs.Ctx.Catalog.OsById.ContainsKey([string]$o.osCatalogId)) { [string]$vs.Ctx.Catalog.OsById[[string]$o.osCatalogId].name } else { '' }
            $firstIp = if (@((Get-WtField $o 'networks')).Count) { [string]$o.networks[0].ip } else { '' }
            $stInfo = Get-WtInfraStatusInfo $vs.Ctx ([string]$o.statusId)
            $swNames = @(foreach ($sid in $swIds) { if ($sid -and $vs.Ctx.Catalog.SwById.ContainsKey($sid)) { [string]$vs.Ctx.Catalog.SwById[$sid].name } elseif ($sid) { $sid } })
            $rows.Add([pscustomobject]@{
                Id = [string]$o.id; Hostname = [string]$o.hostname; HostType = [string]$o.hostType
                OsName = $osName; FirstIp = $firstIp; StatusName = $stInfo.Name; StatusTone = $stInfo.Tone
                SwSummary = ($swNames -join ', ')
            })
        }
        $total = $vs.Ctx.OsItems.Count
        $vs.Page.Sub.Text = if ($rows.Count -eq $total) { "$($total)대" } else { "$($total)대 중 $($rows.Count)대" }
        $vs.List.ItemsSource = $rows.ToArray()
        $empty.Visibility = if ($rows.Count) { 'Collapsed' } else { 'Visible' }
    }.GetNewClosure()
    $vs.Refresh = $refreshMatrix
    $vs.List = $listBox

    $typeCb.Add_SelectionChanged({ & $refreshMatrix }.GetNewClosure())
    $swPick.State.OnChange = {
        param($v)
        $modeSw.IsEnabled = [bool]$v; $modeSw.Opacity = if ($v) { 1 } else { 0.5 }
        $modeSw.ToolTip = if ($v) { $null } else { 'SW를 먼저 고르세요.' }
        & $refreshMatrix
    }.GetNewClosure()
    $listBox.Tag = $vs
    $listBox.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]({
        param($s, $e)
        $btn = $e.OriginalSource -as [Windows.Controls.Button]
        if ($btn -and $btn.DataContext -and $s.Tag.OnSelect) { $e.Handled = $true; & $s.Tag.OnSelect ([string]$btn.DataContext.Id) }
    }))
    $listBox.Add_MouseDoubleClick({ param($s, $e) if ($null -ne $s.SelectedItem -and $s.Tag.OnSelect) { & $s.Tag.OnSelect ([string]$s.SelectedItem.Id) } })
    $listBox.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Enter' -and $null -ne $s.SelectedItem -and $s.Tag.OnSelect) { $e.Handled = $true; & $s.Tag.OnSelect ([string]$s.SelectedItem.Id) } })

    & $refreshMatrix
    @{ Root = $page.Root; Refresh = $refreshMatrix }
}

Export-ModuleMember -Function Get-WtInfraOsCatalogOptions, Get-WtInfraSwCatalogOptions, Get-WtInfraHwLinkOptions,
    Get-WtInfraHypervisorOptions, Show-WtInfraOsLicenseModal, Show-WtInfraImportItemModal, Show-WtInfraImportHubModal,
    Show-WtInfraNetRowModal, Show-WtInfraMountRowModal, Show-WtInfraSwRowModal,
    Build-WtInfraOsDetailView, Build-WtInfraOsMatrixView
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraOsView.psm1 끝 ----

# ---- addons\workflows\infra\InfraParser.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraParser' -ScriptBlock {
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

    $entries = [Collections.Generic.List[object]]::new()
    foreach ($line in $rawLines) {
        if ($line.StartsWith('#')) { continue }
        switch ($Profile) {
            'debian' {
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
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraParser.psm1 끝 ----

# ---- addons\workflows\infra\InfraUi.psm1 ----
New-Module -Name 'WorkTool.addon.workflows.infra.InfraUi' -ScriptBlock {
# 인프라 공용 UI 부품 및 공용 모달(검색 콤보, 상태 배지, 키-값 그리드, 저장 Diff, 변경 이력, 기준 정보, 카탈로그).
# 색 · 글꼴 · 크기는 core/Theme.psm1과 core/Ui.psm1 리소스만 사용한다. 설명 문구와 로드맵 배지는 넣지 않는다.

$ErrorActionPreference = 'Stop'

function New-WtInfraBadge([string]$Text, [string]$Tone = 'neutral') {
    if (-not $Text) { return $null }
    $pair = switch ($Tone) {
        'ok' { @('Status.Success.Bg', 'Status.Success.Text') }
        'warn' { @('Status.Warning.Bg', 'Status.Warning.Text') }
        'err' { @('Status.Error.Bg', 'Status.Error.Text') }
        'info' { @('Status.Info.Bg', 'Status.Info.Text') }
        default { @('Status.Neutral.Bg', 'Status.Neutral.Text') }
    }
    New-WtTag -Text $Text -Bg $pair[0] -Fg $pair[1]
}

function New-WtInfraDiffBadge([string]$Kind) {
    switch ($Kind) {
        '+' { New-WtInfraBadge '추가' 'ok' }
        '-' { New-WtInfraBadge '삭제' 'err' }
        '~' { New-WtInfraBadge '변경' 'warn' }
        default { New-WtInfraBadge $Kind 'neutral' }
    }
}

function New-WtInfraStatusBadge($Context, [string]$StatusId) {
    $info = Get-WtInfraStatusInfo $Context $StatusId
    if (-not $info.Name) { return $null }
    New-WtInfraBadge $info.Name $info.Tone
}

function New-WtInfraStatusCell($Context, [string]$StatusId) {
    $info = Get-WtInfraStatusInfo $Context $StatusId
    if ($info.Tone -ne 'ok') { return (New-WtInfraStatusBadge $Context $StatusId) }
    $tb = New-WtText $info.Name 'T.Sub'
    $tb.TextWrapping = 'NoWrap'
    $tb
}

function New-WtInfraTextBox([string]$Value = '', [switch]$MultiLine, [double]$MinHeight = 0, [switch]$Mono, [switch]$ReadOnly) {
    $tb = [Windows.Controls.TextBox]::new()
    Set-WtStyle $tb 'Input'
    $tb.Text = if ($null -eq $Value) { '' } else { $Value }
    $tb.IsReadOnly = [bool]$ReadOnly
    if ($Mono) { Set-WtResource $tb 'FontFamily' 'Font.Mono' }
    if ($MultiLine) {
        $tb.AcceptsReturn = $true
        $tb.TextWrapping = 'Wrap'
        $tb.VerticalContentAlignment = 'Top'
        $tb.VerticalScrollBarVisibility = 'Auto'
        $tb.Padding = [Windows.Thickness]::new(10, 8, 10, 8)
        if ($MinHeight -gt 0) { $tb.MinHeight = $MinHeight } else { $tb.MinHeight = 76 }
    } elseif ($MinHeight -gt 0) {
        $tb.MinHeight = $MinHeight
    }
    $tb
}

function New-WtInfraHintBox([string]$Hint, [string]$Value = '') {
    $grid = [Windows.Controls.Grid]::new()
    $box = New-WtInfraTextBox $Value
    $ghost = New-WtText $Hint 'Input.Hint'
    $ghost.Margin = [Windows.Thickness]::new(13, 0, 0, 0)
    $ghost.Visibility = if ($Value) { 'Collapsed' } else { 'Visible' }
    $box.Tag = $ghost
    $box.Add_TextChanged({ param($s, $e) $s.Tag.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' } })
    [void]$grid.Children.Add($box); [void]$grid.Children.Add($ghost)
    @{ Root = $grid; Box = $box }
}

function New-WtInfraComboBox([object[]]$Choices, [string]$Selected = '') {
    $cb = [Windows.Controls.ComboBox]::new()
    Set-WtStyle $cb 'Combo'
    foreach ($ch in @($Choices)) { [void]$cb.Items.Add([string]$ch) }
    if ($Selected) { $cb.SelectedItem = $Selected }
    $cb
}

function New-WtInfraLinkButton([string]$Text) {
    $btn = New-WtButton $Text
    Set-WtStyle $btn 'Table.Link'
    if ($Text.Length -gt 16) { $btn.ToolTip = $Text }
    $btn
}

function New-WtInfraBanner([string]$Text = '', [string]$Tone = 'err') {
    $border = [Windows.Controls.Border]::new()
    Set-WtResource $border 'CornerRadius' 'F.Radius.Control'
    $bg = if ($Tone -eq 'warn') { 'B.Status.Warning.Bg' } else { 'B.Status.Error.Bg' }
    $fg = if ($Tone -eq 'warn') { 'B.Status.Warning.Text' } else { 'B.Status.Error.Text' }
    Set-WtResource $border 'Background' $bg
    $border.Padding = [Windows.Thickness]::new(12, 8, 12, 8)
    $border.Margin = [Windows.Thickness]::new(0, 0, 0, 8)
    $label = New-WtText $Text 'T.Sub'
    Set-WtResource $label 'Foreground' $fg
    $label.TextWrapping = 'Wrap'
    $border.Child = $label
    $border.Visibility = if ($Text) { 'Visible' } else { 'Collapsed' }
    @{ Root = $border; Text = $label }
}

function New-WtInfraUseMark([string]$Use, [string]$Style = 'T.Body') {
    if (-not $Use) { return '' }
    $row = New-WtStack Horizontal 8
    $dot = [Windows.Controls.Border]::new()
    $dot.Width = 8; $dot.Height = 8; $dot.VerticalAlignment = 'Center'
    $dot.CornerRadius = [Windows.CornerRadius]::new(4)
    Set-WtResource $dot 'Background' (Get-WtInfraUseStyle $Use).BrushKey
    [void](Add-WtChild $row $dot)
    $name = New-WtText $Use $Style
    $name.TextWrapping = 'NoWrap'; $name.VerticalAlignment = 'Center'
    [void](Add-WtChild $row $name)
    $row
}

# ---- 화면 틀: 고정 머리 + 본문 카드 한 장 (디자인 README 8절 「인프라 모듈」)
function Get-WtInfraHwCrumbs($Context, $Hw, $Callbacks) {
    $locId = [string](Get-WtField $Hw 'locationId'); $rackId = [string](Get-WtField $Hw 'rackId')
    $locName = Get-WtInfraLookupName $Context 'locations' $locId
    $rackName = Get-WtInfraLookupName $Context 'racks' $rackId
    $sizeU = Get-WtInfraHwSizeU $Context $Hw
    $uStart = [int](Get-WtField $Hw 'uStart'); $side = [string](Get-WtField $Hw 'mountSide')
    if ($sizeU -le 0 -and $uStart -ge 1 -and $side -in '앞뒤 전체', '전면', '후면', '') { $sizeU = 1 }
    $uText = if ($sizeU -le 0) { $side } elseif ($uStart -le 0) { '' } elseif ($sizeU -gt 1) { "U$uStart-$($uStart + $sizeU - 1)" } else { "U$uStart" }
    @(
        if ($locName) { @{ Text = $locName; Cb = $Callbacks; Name = 'OnJumpFloor'; Arg = $locId } }
        if ($rackName) { @{ Text = $rackName; Cb = $Callbacks; Name = 'OnJumpRack'; Arg = $rackId } }
        if ($rackName -and $uText) { @{ Text = $uText } }
    )
}

$script:onCallback = {
    param($s, $e)
    $t = $s.Tag
    $fn = if ($t.Cb) { $t.Cb[$t.Name] } else { $null }
    if ($fn) { $a = @($t.Arg); & $fn @a }
}
function Set-WtInfraCallback($Button, $Callbacks, [string]$Name, $Arg = $null) {
    $Button.Tag = @{ Cb = $Callbacks; Name = $Name; Arg = $Arg }
    $Button.Add_Click($script:onCallback)
}

function New-WtInfraPage {
    param(
        [string]$Title,
        [object[]]$Crumbs = @(),
        [object[]]$Badges = @(),
        [string]$Sub = '',
        [object[]]$Actions = @(),
        [switch]$Fill,
        [switch]$UnderTabs
    )
    $root = [Windows.Controls.DockPanel]::new()
    $head = [Windows.Controls.Border]::new()
    Set-WtStyle $head $(if ($UnderTabs) { 'Page.HeadJoined' } else { 'Page.Head' })
    $headDock = [Windows.Controls.DockPanel]::new()
    if ($Actions.Count) {
        $actBar = New-WtStack Horizontal 8
        $actBar.VerticalAlignment = 'Center'
        $actBar.Margin = [Windows.Thickness]::new(16, 0, 0, 0)
        foreach ($act in $Actions) { $act.VerticalAlignment = 'Center'; [void](Add-WtChild $actBar $act) }
        [Windows.Controls.DockPanel]::SetDock($actBar, 'Right')
        [void]$headDock.Children.Add($actBar)
    }

    $idCol = New-WtStack Vertical 4
    $idCol.VerticalAlignment = 'Center'
    $crumbRow = New-WtStack Horizontal
    $crumbRow.MinHeight = 16
    foreach ($cr in $Crumbs) {
        if ($crumbRow.Children.Count) {
            $sep = New-WtIcon 0xE76C; Set-WtStyle $sep 'Crumb.Sep'
            [void]$crumbRow.Children.Add($sep)
        }
        if ($cr.Name -and $cr.Cb -and $cr.Cb[$cr.Name]) {
            $cb = New-WtButton $cr.Text
            Set-WtStyle $cb 'Crumb'
            $cb.Tag = $cr
            $cb.Add_Click($script:onCallback)
            [void]$crumbRow.Children.Add($cb)
        } else { [void]$crumbRow.Children.Add((New-WtText $cr.Text 'Crumb.Text')) }
    }
    [void](Add-WtChild $idCol $crumbRow)

    $nameRow = [Windows.Controls.Grid]::new()
    $nameRow.HorizontalAlignment = 'Left'; $nameRow.MinHeight = 28
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(1, 'Star')
    $c2 = [Windows.Controls.ColumnDefinition]::new(); $c2.Width = [Windows.GridLength]::Auto
    $nameRow.ColumnDefinitions.Add($c1); $nameRow.ColumnDefinitions.Add($c2)
    $titleTb = New-WtText $Title 'T.Title'
    $titleTb.TextWrapping = 'NoWrap'; $titleTb.TextTrimming = 'CharacterEllipsis'; $titleTb.VerticalAlignment = 'Center'
    if ($Title.Length -gt 20) { $titleTb.ToolTip = $Title }
    [void]$nameRow.Children.Add($titleTb)
    $markRow = New-WtStack Horizontal 8
    $markRow.VerticalAlignment = 'Center'; $markRow.Margin = [Windows.Thickness]::new(12, 0, 0, 0)
    foreach ($bd in $Badges) { if ($bd) { [void](Add-WtChild $markRow $bd) } }
    $subTb = New-WtText $Sub 'T.Sub'
    $subTb.TextWrapping = 'NoWrap'; $subTb.VerticalAlignment = 'Center'
    [void](Add-WtChild $markRow $subTb)
    [Windows.Controls.Grid]::SetColumn($markRow, 1)
    [void]$nameRow.Children.Add($markRow)
    [void](Add-WtChild $idCol $nameRow)
    [void]$headDock.Children.Add($idCol)
    $head.Child = $headDock
    [Windows.Controls.DockPanel]::SetDock($head, 'Top')
    [void]$root.Children.Add($head)

    $sheet = [Windows.Controls.Border]::new()
    Set-WtStyle $sheet 'Page.Sheet'
    $sv = $null
    if ($Fill) {
        $panel = [Windows.Controls.DockPanel]::new()
        $sheet.Child = $panel
    } else {
        $sv = [Windows.Controls.ScrollViewer]::new()
        $sv.VerticalScrollBarVisibility = 'Auto'; $sv.HorizontalScrollBarVisibility = 'Disabled'; $sv.Focusable = $false
        $panel = [Windows.Controls.StackPanel]::new()
        Set-WtStyle $panel 'Page.Body'
        $sv.Content = $panel
        $sheet.Child = $sv
    }
    [void]$root.Children.Add($sheet)
    @{ Root = $root; Head = $head; Title = $titleTb; Sub = $subTb; Panel = $panel; Scroll = $sv; Sheet = $sheet }
}

function Add-WtInfraSection($Panel, [string]$Title, [object[]]$Actions = @(), $Content = $null, [string]$Count = '') {
    $root = [Windows.Controls.Border]::new()
    Set-WtStyle $root $(if ($Panel.Children.Count) { 'Page.Section' } else { 'Page.SectionFirst' })
    $body = [Windows.Controls.StackPanel]::new()
    $titleTb = $null
    if ($Title) {
        $head = [Windows.Controls.DockPanel]::new()
        Set-WtStyle $head 'Page.SectionHead'
        if ($Actions.Count) {
            $actBar = New-WtStack Horizontal 4
            foreach ($act in $Actions) { $act.VerticalAlignment = 'Center'; [void](Add-WtChild $actBar $act) }
            [Windows.Controls.DockPanel]::SetDock($actBar, 'Right')
            [void]$head.Children.Add($actBar)
        }
        $titleTb = New-WtText $Title 'T.H2'
        $titleTb.VerticalAlignment = 'Center'
        if ($Count) { Add-WtInfraCaptionRun $titleTb $Count 'B.Text.Tertiary' }
        [void]$head.Children.Add($titleTb)
        [void]$body.Children.Add($head)
    }
    foreach ($el in @($Content)) {
        if ($null -eq $el) { continue }
        $isTable = $el -is [Windows.Controls.ScrollViewer] -or $el.Tag -eq 'table'
        $side = if ($isTable) { 0 } else { 12 }
        $top = if ($body.Children.Count -gt 1) { 12 } elseif ($isTable -or -not $Title) { 0 } else { 8 }
        $el.Margin = [Windows.Thickness]::new($side, $top, $side, 0)
        [void]$body.Children.Add($el)
    }
    $root.Child = $body
    [void]$Panel.Children.Add($root)
    @{ Root = $root; Body = $body; Title = $titleTb }
}

function Add-WtInfraCaptionRun($TextBlock, [string]$Text, [string]$Brush = 'B.Text.Secondary') {
    $run = [Windows.Documents.Run]::new("  $Text")
    $run.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption')
    $run.SetResourceReference([Windows.Documents.TextElement]::FontWeightProperty, 'F.Caption.Weight')
    $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, $Brush)
    $TextBlock.Inlines.Add($run)
}

function New-WtInfraSwitch([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnChange, $State = $null) {
    $box = [Windows.Controls.Border]::new()
    Set-WtStyle $box 'Page.Switch'
    $row = New-WtStack Horizontal
    foreach ($o in $Options) {
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Page.SwitchItem'
        $rb.GroupName = $Group; $rb.Content = $o[1]; $rb.IsChecked = ($o[0] -eq $Selected)
        $rb.Tag = @{ Value = $o[0]; OnChange = $OnChange; State = $State }
        $rb.Add_Checked({ param($s, $e) $t = $s.Tag; if ($t.OnChange) { & $t.OnChange $t.Value $t.State } })
        [void]$row.Children.Add($rb)
    }
    $box.Child = $row
    $box
}

function New-WtInfraMeter([double]$Percent, [switch]$Plain, [double]$WarnAt = 80, [double]$ErrAt = 100) {
    $bar = [Windows.Controls.ProgressBar]::new()
    Set-WtStyle $bar 'Meter'
    $bar.Value = [Math]::Min(100, [Math]::Max(0, $Percent))
    if ($Plain) { return $bar }
    if ($Percent -ge $ErrAt) { Set-WtResource $bar 'Foreground' 'B.Status.Error.Icon' }
    elseif ($Percent -ge $WarnAt) { Set-WtResource $bar 'Foreground' 'B.Status.Warning.Icon' }
    $bar
}

function New-WtInfraFactStrip([object[]]$Facts) {
    $grid = [Windows.Controls.Grid]::new()
    $grid.Margin = [Windows.Thickness]::new(0, 12, 0, 12)
    for ($i = 0; $i -lt $Facts.Count; $i++) {
        $fact = $Facts[$i]
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = [Windows.GridLength]::new(1, 'Star')
        $grid.ColumnDefinitions.Add($cd)
        $cell = [Windows.Controls.Border]::new()
        Set-WtStyle $cell $(if ($i) { 'Fact.Cell' } else { 'Fact.CellFirst' })
        $st = New-WtStack Vertical 2
        $lbl = New-WtText $fact.Label 'T.Sub'; $lbl.TextWrapping = 'NoWrap'
        [void](Add-WtChild $st $lbl)
        if ($fact.Value -is [Windows.FrameworkElement]) {
            $pull = if ($fact.Value -is [Windows.Controls.Button]) { -4 } else { 0 }
            $fact.Value.Margin = [Windows.Thickness]::new($pull, 2, $pull, 0)
            [void]$st.Children.Add($fact.Value)
        }
        else {
            $val = New-WtText ([string]$fact.Value) 'Fact.Value'
            if (([string]$fact.Value).Length -gt 12) { $val.ToolTip = [string]$fact.Value }
            [void](Add-WtChild $st $val)
        }
        if ($null -ne $fact.Percent) {
            $bar = New-WtInfraMeter $fact.Percent -Plain:([bool]$fact.Plain)
            $bar.Margin = [Windows.Thickness]::new(0, 2, 0, 2)
            [void](Add-WtChild $st $bar)
        }
        $items = @($fact.Note | Where-Object { $_ })
        if ($items.Count) {
            $note = [Windows.Controls.WrapPanel]::new()
            $note.MaxHeight = 32 * (Get-WtFontScale)
            for ($k = 0; $k -lt $items.Count; $k++) {
                $piece = New-WtText "$($items[$k])$(if ($k -lt $items.Count - 1) { ',' })" 'T.CaptionMuted'
                $piece.TextTrimming = 'CharacterEllipsis'
                if ($items.Count -gt 1) { $piece.TextWrapping = 'NoWrap'; $piece.Margin = [Windows.Thickness]::new(0, 0, 4, 0) }
                [void]$note.Children.Add($piece)
            }
            $whole = $items -join ', '
            if ($whole.Length -gt 36) { $note.ToolTip = $whole; $note.Background = [Windows.Media.Brushes]::Transparent }
            [void](Add-WtChild $st $note)
        }
        $cell.Child = $st
        [Windows.Controls.Grid]::SetColumn($cell, $i)
        [void]$grid.Children.Add($cell)
    }
    $grid
}

function New-WtInfraFacts([object[]]$Groups, [double]$LabelWidth = 88) {
    $labelW = [Math]::Round($LabelWidth * (Get-WtFontScale))
    $grid = [Windows.Controls.Grid]::new()
    $missing = [Collections.Generic.List[string]]::new()
    for ($gi = 0; $gi -lt $Groups.Count; $gi++) {
        $cd = [Windows.Controls.ColumnDefinition]::new(); $cd.Width = [Windows.GridLength]::new(1, 'Star')
        $grid.ColumnDefinitions.Add($cd)
        $side = [Windows.Controls.Grid]::new()
        if ($gi) { $side.Margin = [Windows.Thickness]::new(32, 0, 0, 0) }
        $lc = [Windows.Controls.ColumnDefinition]::new(); $lc.Width = [Windows.GridLength]::new($labelW)
        $vc = [Windows.Controls.ColumnDefinition]::new(); $vc.Width = [Windows.GridLength]::new(1, 'Star')
        $side.ColumnDefinitions.Add($lc); $side.ColumnDefinitions.Add($vc)
        foreach ($pair in $Groups[$gi]) {
            $isCtl = $pair.Control -is [Windows.FrameworkElement]
            if (-not $isCtl -and [string]::IsNullOrWhiteSpace([string]$pair.Value)) { $missing.Add([string]$pair.Label); continue }
            $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto; $rd.MinHeight = 28
            $side.RowDefinitions.Add($rd)
            $lbl = New-WtText ([string]$pair.Label) 'T.Body'
            Set-WtResource $lbl 'Foreground' 'B.Text.Tertiary'
            $lbl.TextWrapping = 'NoWrap'
            $lbl.Margin = [Windows.Thickness]::new(0, 4, 8, 4)
            $val = if ($isCtl) { $pair.Control } else {
                $tb = New-WtText ([string]$pair.Value) 'T.Body'
                if ($pair.Mono) { Set-WtResource $tb 'FontFamily' 'Font.Mono' }
                $tb
            }
            $holder = [Windows.Controls.Border]::new()
            $holder.Padding = [Windows.Thickness]::new(0, $(if ($val -is [Windows.Controls.Button]) { 2 } else { 4 }), 0, 0)
            $val.VerticalAlignment = 'Top'
            $holder.Child = $val
            $ri = $side.RowDefinitions.Count - 1
            [Windows.Controls.Grid]::SetRow($lbl, $ri)
            [Windows.Controls.Grid]::SetRow($holder, $ri); [Windows.Controls.Grid]::SetColumn($holder, 1)
            [void]$side.Children.Add($lbl); [void]$side.Children.Add($holder)
        }
        [Windows.Controls.Grid]::SetColumn($side, $gi)
        [void]$grid.Children.Add($side)
    }
    if (-not $missing.Count) { return $grid }
    $outer = New-WtStack Vertical 8
    [void](Add-WtChild $outer $grid)
    [void](Add-WtChild $outer (New-WtText "미입력  $($missing -join ', ')" 'T.CaptionMuted'))
    $outer
}

function New-WtInfraKvGrid([object[]]$Pairs, [int]$Columns = 2, [double[]]$Weights = @()) {
    $grid = [Windows.Controls.Grid]::new()
    for ($c = 0; $c -lt $Columns; $c++) {
        $colDef = [Windows.Controls.ColumnDefinition]::new()
        $colDef.Width = [Windows.GridLength]::new($(if ($Weights.Count) { $Weights[$c] } else { 1 }), 'Star')
        $grid.ColumnDefinitions.Add($colDef)
    }
    $gap = 16.0 / $Columns
    for ($i = 0; $i -lt $Pairs.Count; $i++) {
        $pair = $Pairs[$i]
        $colIdx = $i % $Columns
        $rowIdx = [int][Math]::Floor($i / $Columns)
        if ($colIdx -eq 0) {
            $rowDef = [Windows.Controls.RowDefinition]::new()
            $rowDef.Height = [Windows.GridLength]::Auto
            $grid.RowDefinitions.Add($rowDef)
        }
        $cell = New-WtStack Vertical 4
        $cell.Margin = [Windows.Thickness]::new($gap * $colIdx, $(if ($rowIdx) { 12 } else { 0 }), $gap * ($Columns - 1 - $colIdx), 0)
        $lbl = New-WtText ([string]$pair.Label) 'T.Sub'
        $lbl.TextWrapping = 'NoWrap'; $lbl.TextTrimming = 'CharacterEllipsis'
        [void](Add-WtChild $cell $lbl)
        if ($pair.Control -is [Windows.UIElement] -and $pair.Control -isnot [Windows.Controls.TextBlock]) {
            [void](Add-WtChild $cell $pair.Control)
            $field = $pair.Control
            if ($field -is [Windows.Controls.Panel]) { $field = @($field.Children | Where-Object { $_ -is [Windows.Controls.TextBox] }) + @($field.Children | Where-Object { $_ -is [Windows.Controls.Control] }) | Select-Object -First 1 }
            if ($field) { [Windows.Automation.AutomationProperties]::SetName($field, [string]$pair.Label) }
        } else {
            $valTb = if ($pair.Control) { $pair.Control } else { New-WtText ([string]$pair.Value) 'T.Body' }
            if ($pair.Mono) { Set-WtResource $valTb 'FontFamily' 'Font.Mono' }
            $valTb.VerticalAlignment = 'Center'
            $line = [Windows.Controls.Border]::new()
            Set-WtResource $line 'MinHeight' 'F.Height.Control'
            $line.Child = $valTb
            [void](Add-WtChild $cell $line)
        }
        [Windows.Controls.Grid]::SetColumn($cell, $colIdx)
        [Windows.Controls.Grid]::SetRow($cell, $rowIdx)
        [void]$grid.Children.Add($cell)
    }
    $grid
}

$script:onComboClick = { param($s, $e) & $s.Tag.Open $s.Tag }
$script:onComboKey = { param($s, $e) if ($e.Key -in 'Down', 'F4') { & $s.Tag.Open $s.Tag; $e.Handled = $true } }
$script:onComboSearch = {
    param($s, $e)
    $info = $s.Tag
    $info.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' }
    & $info.State.RebuildList $info.State $s.Text
}
$script:onComboSearchKey = {
    param($s, $e)
    $st = $s.Tag.State
    if ($e.Key -eq 'Escape') { $st.Popup.IsOpen = $false; [void]$st.Button.Focus(); $e.Handled = $true }
    elseif ($e.Key -eq 'Enter' -and $st.Filtered.Count -gt 0) {
        & $st.SelectValue $st ([string]$st.Filtered[0].Value)
        $e.Handled = $true
    } elseif ($e.Key -eq 'Down' -and $st.ListBox.Items.Count) {
        $st.ListBox.SelectedIndex = 0
        $st.ListBox.UpdateLayout()
        $first = $st.ListBox.ItemContainerGenerator.ContainerFromIndex(0)
        if ($first) { [void]$first.Focus() } else { [void]$st.ListBox.Focus() }
        $e.Handled = $true
    }
}
$script:onComboPick = {
    param($s, $e)
    if ($null -ne $s.SelectedItem) { & $s.Tag.SelectValue $s.Tag ([string]$s.SelectedItem.Value) }
}
$script:onComboListKey = {
    param($s, $e)
    $st = $s.Tag
    if ($e.Key -eq 'Enter' -and $null -ne $s.SelectedItem) {
        & $st.SelectValue $st ([string]$s.SelectedItem.Value); $e.Handled = $true
    } elseif ($e.Key -eq 'Escape') {
        $st.Popup.IsOpen = $false; [void]$st.Button.Focus(); $e.Handled = $true
    }
}
$script:onTableSize = { param($s, $e) if ($e.WidthChanged) { $s.Content.MaxWidth = [Math]::Max([double]$s.Content.Tag, $e.NewSize.Width) } }

$script:comboItemTemplate = $null
function Get-WtInfraComboItemTemplate {
    if ($script:comboItemTemplate) { return $script:comboItemTemplate }
    $script:comboItemTemplate = ConvertFrom-WtXaml @'
<DataTemplate {NS}>
  <StackPanel Margin="0,4,0,4">
    <TextBlock Text="{Binding Label}" Style="{DynamicResource T.Body}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
    <TextBlock x:Name="SubText" Text="{Binding Sub}" Style="{DynamicResource T.CaptionMuted}" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </StackPanel>
  <DataTemplate.Triggers><DataTrigger Binding="{Binding Sub}" Value=""><Setter TargetName="SubText" Property="Visibility" Value="Collapsed"/></DataTrigger></DataTemplate.Triggers>
</DataTemplate>
'@
    $script:comboItemTemplate
}

function New-WtInfraSearchCombo {
    param(
        [object[]]$Options = @(),
        [string]$SelectedValue = '',
        [string]$Placeholder = '선택',
        [switch]$AllowEmpty,
        [switch]$AllowCustom,
        [scriptblock]$OnChange = $null
    )
    $state = @{
        Options = @($Options)
        Value = $SelectedValue
        Placeholder = if ($Placeholder) { $Placeholder } else { '선택' }
        AllowEmpty = [bool]$AllowEmpty
        AllowCustom = [bool]$AllowCustom
        OnChange = $OnChange
        Filtered = @()
    }

    $root = [Windows.Controls.Grid]::new()
    $btn = [Windows.Controls.Button]::new()
    Set-WtStyle $btn 'Combo.Button'
    $disp = [Windows.Controls.TextBlock]::new()
    $disp.TextTrimming = 'CharacterEllipsis'
    $btn.Content = $disp

    $popup = [Windows.Controls.Primitives.Popup]::new()
    $popup.PlacementTarget = $btn
    $popup.Placement = 'Bottom'
    $popup.VerticalOffset = 4
    $popup.StaysOpen = $false
    $popup.AllowsTransparency = $true

    $popBorder = [Windows.Controls.Border]::new()
    Set-WtResource $popBorder 'Background' 'B.Bg.Raised'
    Set-WtResource $popBorder 'BorderBrush' 'B.Border.Default'
    Set-WtResource $popBorder 'CornerRadius' 'F.Radius.Overlay'
    $popBorder.BorderThickness = [Windows.Thickness]::new(1)
    $popBorder.Padding = [Windows.Thickness]::new(8)
    $popBorder.MinWidth = 260
    $popBorder.MaxWidth = 460

    $popStack = New-WtStack Vertical 8
    $search = New-WtSearchBox '검색' -Compact
    [void](Add-WtChild $popStack $search.Root)

    $listBox = [Windows.Controls.ListBox]::new()
    Set-WtStyle $listBox 'List'
    $listBox.MaxHeight = 256
    $listBox.ItemTemplate = Get-WtInfraComboItemTemplate
    [void](Add-WtChild $popStack $listBox)

    $popBorder.Child = $popStack
    $popup.Child = $popBorder

    $state.Button = $btn
    $state.Display = $disp
    $state.Popup = $popup
    $state.SearchBox = $search.Box
    $state.ListBox = $listBox

    $refreshLabel = {
        param($st)
        $cur = [string]$st.Value
        $found = $null
        foreach ($o in $st.Options) { if ([string]$o.Value -ceq $cur) { $found = $o; break } }
        $shown = if ($found) { [string]$found.Label } else { $cur }
        if ($shown) {
            $st.Display.Text = $shown
            $st.Display.ClearValue([Windows.Controls.TextBlock]::ForegroundProperty)
            $st.Button.ToolTip = $shown
        } else {
            $st.Display.Text = [string]$st.Placeholder
            Set-WtResource $st.Display 'Foreground' 'B.Text.Tertiary'
            $st.Button.ToolTip = $null
        }
    }

    $rebuildList = {
        param($st, [string]$FilterText)
        $q = $FilterText.Trim()
        $rows = [Collections.Generic.List[object]]::new()
        if ($st.AllowEmpty -and -not $q) {
            $rows.Add([pscustomobject]@{ Value = ''; Label = '(선택 안 함)'; Sub = '' })
        }
        $exactFound = $false
        foreach ($opt in $st.Options) {
            $lbl = [string]$opt.Label
            $sub = [string]$opt.Sub
            if ($q -and $lbl.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0 -and $sub.IndexOf($q, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
                continue
            }
            if ($q -and ($lbl -ieq $q -or [string]$opt.Value -ieq $q)) { $exactFound = $true }
            $rows.Add([pscustomobject]@{ Value = [string]$opt.Value; Label = $lbl; Sub = $sub })
        }
        if ($st.AllowCustom -and $q -and -not $exactFound) {
            $rows.Add([pscustomobject]@{ Value = $q; Label = $q; Sub = '직접 입력' })
        }
        $st.Filtered = $rows.ToArray()
        $st.ListBox.ItemsSource = $st.Filtered
    }

    $selectValue = {
        param($st, [string]$Val)
        $changed = ($st.Value -cne $Val)
        $st.Value = $Val
        & $st.RefreshLabel $st
        $st.Popup.IsOpen = $false
        [void]$st.Button.Focus()
        if ($changed -and $st.OnChange) { & $st.OnChange $Val }
    }

    $openList = {
        param($st)
        $st.Popup.Child.MinWidth = [Math]::Max(260, $st.Button.ActualWidth)
        $st.SearchBox.Text = ''
        & $st.RebuildList $st ''
        $st.Popup.IsOpen = $true
        [void]$st.SearchBox.Focus()
    }

    $state.RefreshLabel = $refreshLabel
    $state.RebuildList = $rebuildList
    $state.SelectValue = $selectValue
    $state.Open = $openList

    $btn.Tag = $state
    $btn.Add_Click($script:onComboClick)
    $btn.Add_PreviewKeyDown($script:onComboKey)
    $search.Box.Tag = @{ Hint = $search.Box.Tag; State = $state }
    $search.Box.Add_TextChanged($script:onComboSearch)
    $search.Box.Add_PreviewKeyDown($script:onComboSearchKey)
    $listBox.Tag = $state
    $listBox.Add_MouseLeftButtonUp($script:onComboPick)
    $listBox.Add_KeyDown($script:onComboListKey)

    [void]$root.Children.Add($btn)
    [void]$root.Children.Add($popup)
    & $refreshLabel $state

    [pscustomobject]@{
        Root = $root
        Button = $btn
        Popup = $popup
        State = $state
        GetValue = { [string]$state.Value }.GetNewClosure()
        SetValue = { param([string]$V) $state.Value = $V; & $refreshLabel $state }.GetNewClosure()
        SetOptions = { param([object[]]$Opts) $state.Options = @($Opts); & $refreshLabel $state }.GetNewClosure()
    }
}

function New-WtInfraTable {
    param(
        [Parameter(Mandatory)][object[]]$Columns,
        [object[]]$Rows = @()
    )
    $sv = [Windows.Controls.ScrollViewer]::new()
    $sv.HorizontalScrollBarVisibility = 'Auto'
    $sv.VerticalScrollBarVisibility = 'Disabled'
    $sv.Focusable = $false
    Enable-WtParentMouseWheel $sv

    $scale = Get-WtFontScale
    $grid = [Windows.Controls.Grid]::new()
    $minSum = 0.0
    $fixedW = @(foreach ($col in $Columns) {
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $w = $col.Width
        $minW = if ($col.MinWidth) { [double]$col.MinWidth * $scale } else { 0 }
        if ($w -is [string]) {
            $weight = 1.0; if ($w.Length -gt 1) { $weight = [double]$w.TrimEnd('*') }
            $cd.Width = [Windows.GridLength]::new($weight, 'Star')
            $cd.MinWidth = $minW; $minSum += $minW; 0
        } else {
            $px = [Math]::Round([double]$w * $scale)
            $cd.Width = [Windows.GridLength]::new($px); $minSum += $px; $px
        }
        $grid.ColumnDefinitions.Add($cd)
    })
    $grid.Tag = $minSum
    $sv.Add_SizeChanged($script:onTableSize)

    $headRow = [Windows.Controls.RowDefinition]::new(); $headRow.Height = [Windows.GridLength]::Auto
    $grid.RowDefinitions.Add($headRow)
    $headLine = [Windows.Controls.Border]::new()
    Set-WtStyle $headLine 'Table.Head'
    [Windows.Controls.Grid]::SetColumnSpan($headLine, $Columns.Count)
    [void]$grid.Children.Add($headLine)
    for ($ci = 0; $ci -lt $Columns.Count; $ci++) {
        if (-not $Columns[$ci].Header) { continue }
        $ht = New-WtText ([string]$Columns[$ci].Header) 'Table.HeadText'
        $ht.TextWrapping = 'NoWrap'
        if ($Columns[$ci].Align -eq 'Right') { $ht.HorizontalAlignment = 'Right' }
        [Windows.Controls.Grid]::SetColumn($ht, $ci)
        [void]$grid.Children.Add($ht)
    }

    $lines = [Collections.Generic.List[object]]::new()
    $hasInput = $false
    for ($ri = 0; $ri -lt $Rows.Count; $ri++) {
        $row = $Rows[$ri]
        $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto; $rd.MinHeight = 32
        $grid.RowDefinitions.Add($rd)
        $line = [Windows.Controls.Border]::new()
        Set-WtStyle $line 'Table.GroupHead'
        if ($ri -eq $Rows.Count - 1) { $line.BorderThickness = [Windows.Thickness]::new(0) }
        [Windows.Controls.Grid]::SetColumnSpan($line, $Columns.Count)
        [Windows.Controls.Grid]::SetRow($line, $ri + 1)
        [void]$grid.Children.Add($line)
        $lines.Add($line)

        if ($row -is [hashtable]) {
            $dock = [Windows.Controls.DockPanel]::new()
            if ($row.Right) {
                $rt = New-WtText ([string]$row.Right) 'T.CaptionMuted'
                $rt.VerticalAlignment = 'Center'; $rt.Margin = [Windows.Thickness]::new(12, 0, 12, 0)
                [Windows.Controls.DockPanel]::SetDock($rt, 'Right')
                [void]$dock.Children.Add($rt)
            }
            $gt = New-WtText ([string]$row.Group) 'T.H2'
            $gt.TextWrapping = 'NoWrap'; $gt.TextTrimming = 'CharacterEllipsis'; $gt.VerticalAlignment = 'Center'
            $gt.Margin = [Windows.Thickness]::new(12, 0, 0, 0)
            if ($row.Note) { Add-WtInfraCaptionRun $gt ([string]$row.Note) }
            if ($row.Tip) { $gt.ToolTip = [string]$row.Tip }
            [void]$dock.Children.Add($gt)
            $line.Child = $dock
            continue
        }
        $cells = @($row)
        for ($ci = 0; $ci -lt $Columns.Count; $ci++) {
            $cellVal = if ($ci -lt $cells.Count) { $cells[$ci] } else { $null }
            if ($null -eq $cellVal -or $cellVal -is [string] -and -not $cellVal) { continue }
            $col = $Columns[$ci]
            $isRight = $col.Align -eq 'Right'
            if ($cellVal -is [Windows.FrameworkElement]) {
                $isInput = $cellVal -is [Windows.Controls.TextBox] -or $cellVal -is [Windows.Controls.ComboBox] -or $cellVal -is [Windows.Controls.Grid]
                $el = [Windows.Controls.Border]::new()
                $vPad = if ($isInput) { 4 } else { 1 }
                if ($isInput) { $hasInput = $true }
                $el.Padding = [Windows.Thickness]::new(12, $vPad, $(if ($col.Header) { 12 } else { 8 }), $vPad)
                $cellVal.VerticalAlignment = 'Center'
                if ($isRight) { $cellVal.HorizontalAlignment = 'Right' }
                $el.Child = $cellVal
            } else {
                $txt = [string]$cellVal
                $el = New-WtText $txt $(if ($col.Sub) { 'Table.CellSub' } else { 'Table.Cell' })
                if ($isRight) { $el.HorizontalAlignment = 'Right' }
                if ($col.Mono) { Set-WtResource $el 'FontFamily' 'Font.Mono'; $el.Padding = [Windows.Thickness]::new(0, 1, 0, 0) }
                if ($txt.Length -gt $(if ($fixedW[$ci]) { ($fixedW[$ci] - 24) / 8 } else { 16 })) { $el.ToolTip = $txt }
            }
            [Windows.Controls.Grid]::SetColumn($el, $ci)
            [Windows.Controls.Grid]::SetRow($el, $ri + 1)
            [void]$grid.Children.Add($el)
        }
    }

    if (-not $hasInput) { Set-WtInfraArrowGroup $grid }
    $sv.Tag = $lines
    $sv.Content = $grid
    $sv
}

function Set-WtInfraArrowGroup($Element) {
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($Element, 'Once')
    [Windows.Input.KeyboardNavigation]::SetDirectionalNavigation($Element, 'Contained')
}

function New-WtInfraQuietText([string]$Text) {
    $tb = New-WtText $Text 'T.Body'
    Set-WtResource $tb 'Foreground' 'B.Text.Tertiary'
    $tb.TextWrapping = 'NoWrap'
    $tb
}

function New-WtInfraFilterBar([object[]]$Items, [double[]]$Weights = @(), $Tail = $null, [double]$WrapAt = 0) {
    $grid = [Windows.Controls.Grid]::new()
    $grid.Tag = @{ Items = $Items; Weights = $Weights; Tail = $Tail; WrapAt = $WrapAt; PerRow = 0 }
    foreach ($el in $Items) { $el.VerticalAlignment = 'Center'; [void]$grid.Children.Add($el) }
    if ($Tail) { $Tail.VerticalAlignment = 'Center'; [void]$grid.Children.Add($Tail) }
    Set-WtInfraFilterLayout $grid ([double]::MaxValue)
    $grid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Set-WtInfraFilterLayout $s $e.NewSize.Width } })
    $bar = [Windows.Controls.Border]::new()
    $bar.Padding = [Windows.Thickness]::new(20, 12, 20, 12)
    $bar.BorderThickness = [Windows.Thickness]::new(0, 0, 0, 1)
    Set-WtResource $bar 'BorderBrush' 'B.Border.Default'
    $bar.Child = $grid
    [Windows.Controls.DockPanel]::SetDock($bar, 'Top')
    $bar
}

function Set-WtInfraFilterLayout($Grid, [double]$Width) {
    $t = $Grid.Tag
    $perRow = if ($Width -ge $t.WrapAt) { $t.Items.Count } else { [int][Math]::Ceiling($t.Items.Count / 2.0) }
    if ($t.PerRow -eq $perRow) { return }
    $t.PerRow = $perRow
    $Grid.ColumnDefinitions.Clear(); $Grid.RowDefinitions.Clear()
    for ($i = 0; $i -lt $perRow; $i++) {
        $cd = [Windows.Controls.ColumnDefinition]::new()
        $cd.Width = [Windows.GridLength]::new($(if ($t.Weights.Count -and $perRow -eq $t.Items.Count) { $t.Weights[$i] } else { 1 }), 'Star')
        $Grid.ColumnDefinitions.Add($cd)
    }
    $tailCol = [Windows.Controls.ColumnDefinition]::new(); $tailCol.Width = [Windows.GridLength]::Auto
    $Grid.ColumnDefinitions.Add($tailCol)
    for ($i = 0; $i -lt $t.Items.Count; $i++) {
        $rowNo = [int][Math]::Floor($i / $perRow); $colNo = $i % $perRow
        if (-not $colNo) {
            $rd = [Windows.Controls.RowDefinition]::new(); $rd.Height = [Windows.GridLength]::Auto
            $Grid.RowDefinitions.Add($rd)
        }
        $t.Items[$i].Margin = [Windows.Thickness]::new($(if ($colNo) { 8 } else { 0 }), $(if ($rowNo) { 8 } else { 0 }), 0, 0)
        [Windows.Controls.Grid]::SetRow($t.Items[$i], $rowNo); [Windows.Controls.Grid]::SetColumn($t.Items[$i], $colNo)
    }
    if ($t.Tail) { [Windows.Controls.Grid]::SetColumn($t.Tail, $perRow) }
}

function Get-WtInfraStatusChipXaml([string]$Attr = '') {
    $tones = foreach ($p in @(@('warn', 'Warning'), @('err', 'Error'), @('info', 'Info'))) {
        "<DataTrigger Binding=`"{Binding StatusTone}`" Value=`"$($p[0])`"><Setter Property=`"Background`" Value=`"{DynamicResource B.Status.$($p[1]).Bg}`"/><Setter Property=`"TextElement.Foreground`" Value=`"{DynamicResource B.Status.$($p[1]).Text}`"/></DataTrigger>"
    }
    @"
<Border $Attr CornerRadius="{DynamicResource F.Radius.Control}" MinHeight="{DynamicResource F.Height.Chip}" Padding="8,0" VerticalAlignment="Center">
  <Border.Style><Style TargetType="Border">
    <Setter Property="Background" Value="{DynamicResource B.Status.Neutral.Bg}"/><Setter Property="TextElement.Foreground" Value="{DynamicResource B.Status.Neutral.Text}"/>
    <Style.Triggers>$($tones -join '')<DataTrigger Binding="{Binding StatusTone}" Value="ok"><Setter Property="Background" Value="Transparent"/><Setter Property="TextElement.Foreground" Value="{DynamicResource B.Text.Secondary}"/></DataTrigger><DataTrigger Binding="{Binding StatusName}" Value=""><Setter Property="Visibility" Value="Collapsed"/></DataTrigger></Style.Triggers>
  </Style></Border.Style>
  <TextBlock Text="{Binding StatusName}" FontFamily="{DynamicResource Font.UI}" FontSize="{DynamicResource F.Caption}" TextWrapping="NoWrap" VerticalAlignment="Center"/>
</Border>
"@
}

$script:listTemplates = @{}
function New-WtInfraListTable {
    param([Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][object[]]$Columns, [string]$RowAttr = '', [string]$Triggers = '', [double]$NarrowAt = 820)
    if (-not $script:listTemplates[$Key]) {
        $pair = @{}
        foreach ($size in 'Wide', 'Narrow') {
            $defs = ($Columns | ForEach-Object { "<ColumnDefinition Width=`"$($_[$size])`"/>" }) -join ''
            $cells = for ($i = 0; $i -lt $Columns.Count; $i++) { if ([string]$Columns[$i][$size] -ne '0') { $Columns[$i].Cell.Replace('{COL}', "Grid.Column=`"$i`"") } }
            $pair[$size] = ConvertFrom-WtXaml "<DataTemplate {NS}><Grid Background=`"Transparent`" $RowAttr><Grid.ColumnDefinitions>$defs</Grid.ColumnDefinitions>$($cells -join '')</Grid><DataTemplate.Triggers>$Triggers</DataTemplate.Triggers></DataTemplate>"
        }
        $script:listTemplates[$Key] = $pair
    }
    $headGrid = [Windows.Controls.Grid]::new()
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        $headGrid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
        $ht = New-WtText ([string]$Columns[$i].Header) 'Table.HeadText'
        $ht.Margin = [Windows.Thickness]::new(0); $ht.TextWrapping = 'NoWrap'
        if ($Columns[$i].Align) { $ht.HorizontalAlignment = $Columns[$i].Align }
        [Windows.Controls.Grid]::SetColumn($ht, $i)
        [void]$headGrid.Children.Add($ht)
    }
    $head = [Windows.Controls.Border]::new()
    Set-WtStyle $head 'Table.Head'
    $head.Padding = [Windows.Thickness]::new(12, 0, 12, 0); $head.Margin = [Windows.Thickness]::new(8, 0, 8, 0)
    $head.Child = $headGrid
    [Windows.Controls.DockPanel]::SetDock($head, 'Top')
    $list = [Windows.Controls.ListBox]::new()
    Set-WtStyle $list 'List'
    $list.Margin = [Windows.Thickness]::new(7, 0, 7, 8)
    Register-WtTableHead $head $list
    $table = @{ Head = $head; List = $list; HeadGrid = $headGrid; Columns = $Columns; Templates = $script:listTemplates[$Key]; NarrowAt = $NarrowAt; Size = '' }
    Set-WtInfraListLayout $table ([double]::MaxValue)
    $headGrid.Tag = $table
    $headGrid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Set-WtInfraListLayout $s.Tag $e.NewSize.Width } })
    $table
}

function Set-WtInfraListLayout($Table, [double]$Width) {
    $size = if ($Width -ge $Table.NarrowAt) { 'Wide' } else { 'Narrow' }
    if ($Table.Size -ceq $size) { return }
    $Table.Size = $size
    $conv = [Windows.GridLengthConverter]::new()
    for ($i = 0; $i -lt $Table.Columns.Count; $i++) {
        $w = [string]$Table.Columns[$i][$size]
        $Table.HeadGrid.ColumnDefinitions[$i].Width = $conv.ConvertFromInvariantString($w)
        $Table.HeadGrid.Children[$i].Visibility = if ($w -eq '0') { 'Collapsed' } else { 'Visible' }
    }
    $Table.List.ItemTemplate = $Table.Templates[$size]
}

function Add-WtInfraModalButtons($Modal, [string]$Accept = '', [scriptblock]$OnAccept = $null, $State = $null) {
    if ($Accept) {
        $ok = New-WtButton $Accept -Kind Primary
        $ok.IsDefault = $true; $ok.Tag = $State
        $ok.Margin = [Windows.Thickness]::new(0, 0, 8, 0)
        $ok.Add_Click($OnAccept)
        [void]$Modal.Buttons.Children.Add($ok)
    }
    $no = New-WtButton $(if ($Accept) { '취소' } else { '닫기' })
    $no.IsCancel = $true; $no.Tag = $Modal.Window
    $no.Add_Click({ param($s, $e) $s.Tag.Close() })
    [void]$Modal.Buttons.Children.Add($no)
}

function Set-WtInfraFirstFocus($Window, $Element) {
    $Window.Add_ContentRendered({ [void]$Element.Focus() }.GetNewClosure())
}

# ---- 저장 확인(Diff 커밋) 모달
function New-WtInfraDiffTable([object[]]$Diffs) {
    New-WtInfraTable -Columns @(
        @{ Header = '변경'; Width = 72 }
        @{ Header = '항목'; Width = 152 }
        @{ Header = '이전'; Width = '*'; MinWidth = 140; Sub = $true }
        @{ Header = '이후'; Width = '*'; MinWidth = 140 }
    ) -Rows @(foreach ($d in $Diffs) { , @((New-WtInfraDiffBadge $d.Kind), $d.Label, $d.Before, $d.After) })
}

function Show-WtInfraSaveCommitModal {
    param(
        [Parameter(Mandatory)]$Context,
        [Parameter(Mandatory)][string]$TargetName,
        [object[]]$Diffs = @(),
        [switch]$IsNew
    )
    $hasDiff = -not $IsNew -and $Diffs.Count -gt 0
    $modal = New-WtEditModal "$TargetName 저장" 680 $(if ($hasDiff) { [Math]::Min(600, 320 + 32 * $Diffs.Count) } else { 360 })
    $kinds = @($Context.Lookups.logKinds | ForEach-Object { [string]$_.name })
    if (-not $kinds.Count) { $kinds = @('구성 변경', 'OS 재설치', 'OS 패치', 'SW 변경', '증설 / 작업') }
    $kindCb = New-WtInfraComboBox $kinds $kinds[0]
    $ticketTb = New-WtInfraTextBox ''
    $summaryTb = New-WtInfraTextBox ''

    $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $box = [Windows.Controls.StackPanel]::new()
    $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)
    [void](Add-WtInfraSection $box '이력에 남길 내용' @() (New-WtInfraKvGrid @(
        @{ Label = '작업 구분'; Control = $kindCb }
        @{ Label = '티켓번호'; Control = $ticketTb }
        @{ Label = '메모'; Control = $summaryTb }
    ) 3 -Weights 1, 1, 2))
    if ($hasDiff) { [void](Add-WtInfraSection $box '변경 내역' @() (New-WtInfraDiffTable $Diffs) -Count "$($Diffs.Count)건") }
    $sv.Content = $box
    $modal.Body.Child = $sv

    $result = @{ Accepted = $false; WorkKind = ''; Summary = ''; TicketNo = '' }
    Add-WtInfraModalButtons $modal '저장' {
        param($s, $e)
        $t = $s.Tag
        $t.Result.Accepted = $true
        $t.Result.WorkKind = [string]$t.Kind.SelectedItem
        $t.Result.TicketNo = $t.Ticket.Text.Trim()
        $t.Result.Summary = $t.Summary.Text.Trim()
        $t.Window.Close()
    } @{ Window = $modal.Window; Result = $result; Kind = $kindCb; Ticket = $ticketTb; Summary = $summaryTb }
    Set-WtInfraFirstFocus $modal.Window $summaryTb
    [void]$modal.Window.ShowDialog()
    [pscustomobject]$result
}

# ---- 변경 이력(Diff · 복원) 모달
function Show-WtInfraHistoryModal {
    param(
        [Parameter(Mandatory)][ValidateSet('hw', 'os')][string]$Kind,
        [Parameter(Mandatory)][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [scriptblock]$OnRestore = $null
    )
    $hist = Get-WtInfraHistory -Kind $Kind -Id $Id
    $count = @($hist.Items).Count
    $modal = New-WtEditModal "$Title 변경 이력" 780 $(if ($count) { 560 } else { 360 })
    if ($hist.Error) {
        $bn = (New-WtInfraBanner $hist.Error 'err').Root
        $bn.Margin = [Windows.Thickness]::new(16); $bn.VerticalAlignment = 'Top'
        $modal.Body.Child = $bn
    } elseif (-not $count) {
        $modal.Body.Child = (New-WtEmptyState '기록된 변경 이력이 없습니다.' @()).Root
    } else {
        $sv = [Windows.Controls.ScrollViewer]::new(); $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
        $box = [Windows.Controls.StackPanel]::new()
        $box.Margin = [Windows.Thickness]::new(4, 0, 4, 0)
        foreach ($entry in $hist.Items) {
            $when = ([string]$entry.date).Replace('T', ' ')
            if ($when.Length -gt 16) { $when = $when.Substring(0, 16) }
            $actions = @(if ($null -ne (Get-WtField $entry 'snapshot') -and $OnRestore) {
                $restBtn = New-WtButton '이 작업 직전으로 복원' -Kind Link
                $restBtn.Tag = @{ Window = $modal.Window; Entry = $entry; OnRestore = $OnRestore }
                $restBtn.Add_Click({
                    param($s, $e)
                    $t = $s.Tag
                    if (Show-WtConfirm '복원' '이 작업 직전 상태로 복원할까요?' '복원' '취소') {
                        $t.Window.Close()
                        & $t.OnRestore $t.Entry
                    }
                })
                $restBtn
            })
            $diffs = @((Get-WtField $entry 'diffs') | Where-Object { $_ })
            $content = @(
                if ([string]$entry.summary) { New-WtText ([string]$entry.summary) 'T.Body' }
                if ($diffs.Count) { New-WtInfraDiffTable $diffs }
            )
            $meta = (@([string]$entry.kind, [string]$entry.ticketNo) | Where-Object { $_ }) -join ', '
            [void](Add-WtInfraSection $box $when $actions $content -Count $meta)
        }
        $sv.Content = $box
        $modal.Body.Child = $sv
    }
    Add-WtInfraModalButtons $modal
    [void]$modal.Window.ShowDialog()
}

# ---- 기준 정보 관리 모달
$script:toneNames = [ordered]@{ ok = '정상'; warn = '주의'; err = '이상'; info = '안내'; neutral = '중립' }

function Show-WtInfraLookupsModal {
    param([Parameter(Mandatory)]$Context, [scriptblock]$OnChanged = $null)
    $tables = @(
        @('statuses', '상태'), @('locations', '위치'), @('racks', '랙'),
        @('owners', '관리 주체'), @('companies', '계열사'), @('businesses', '업무'),
        @('maintainers', '유지보수 업체'), @('platforms', '가상화 플랫폼'), @('clusters', '클러스터'),
        @('datastores', '데이터스토어'), @('vlans', 'VLAN'), @('netPurposes', '네트워크 용도'),
        @('mountTypes', '마운트 유형'), @('fsTypes', '파일시스템'), @('logKinds', '작업 구분')
    )
    $modal = New-WtEditModal '기준 정보' 780 584
    $dock = [Windows.Controls.DockPanel]::new()
    $leftList = [Windows.Controls.ListBox]::new()
    Set-WtStyle $leftList 'List'
    $leftList.Width = 184; $leftList.Margin = [Windows.Thickness]::new(8)
    foreach ($t in $tables) {
        $li = [Windows.Controls.ListBoxItem]::new()
        $li.Content = $t[1]; $li.Tag = $t[0]
        [void]$leftList.Items.Add($li)
    }
    $leftEdge = [Windows.Controls.Border]::new()
    $leftEdge.BorderThickness = [Windows.Thickness]::new(0, 0, 1, 0)
    Set-WtResource $leftEdge 'BorderBrush' 'B.Border.Default'
    $leftEdge.Child = $leftList
    [Windows.Controls.DockPanel]::SetDock($leftEdge, 'Left')
    [void]$dock.Children.Add($leftEdge)
    $rightPanel = [Windows.Controls.DockPanel]::new()
    [void]$dock.Children.Add($rightPanel)

    $state = @{ Table = 'statuses'; Names = $tables; Context = $Context; OnChanged = $OnChanged; Right = $rightPanel; Input = $null }
    $leftList.Tag = $state
    $leftList.Add_SelectionChanged({
        param($s, $e)
        if ($s.SelectedItem -isnot [Windows.Controls.ListBoxItem]) { return }
        $s.Tag.Table = [string]$s.SelectedItem.Tag
        Update-WtInfraLookupPane $s.Tag
    })
    $leftList.SelectedIndex = 0
    $modal.Body.Child = $dock
    Add-WtInfraModalButtons $modal
    Set-WtInfraFirstFocus $modal.Window $state.Input
    [void]$modal.Window.ShowDialog()
}

function Invoke-WtInfraLookupChange($St, [scriptblock]$Change) {
    try {
        & $Change
        if ($St.OnChanged) { & $St.OnChanged }
        Update-WtInfraLookupPane $St
        [void]$St.Input.Focus()
        return $true
    } catch { Show-WtMessage $_.Exception.Message '기준 정보' 'Warning'; return $false }
}

function Get-WtInfraLookupExtra($St) {
    $extra = @{}
    if ($St.Tone) { $extra.tone = @($script:toneNames.Keys)[[Math]::Max(0, $St.Tone.SelectedIndex)] }
    if ($St.Parent) { $extra[$(if ($St.Table -eq 'racks') { 'locationId' } else { 'platformId' })] = & $St.Parent.GetValue }
    $extra
}

function Update-WtInfraLookupPane($St) {
    $St.Right.Children.Clear()
    $ctx = $St.Context; $tbl = $St.Table
    $writable = -not $ctx.LookupsReadOnly
    if (-not $writable) {
        $bn = (New-WtInfraBanner "기준 정보 파일 손상으로 읽기 전용 상태입니다: $($ctx.LookupsError)" 'err').Root
        $bn.Margin = [Windows.Thickness]::new(16, 16, 16, 0)
        [Windows.Controls.DockPanel]::SetDock($bn, 'Top')
        [void]$St.Right.Children.Add($bn)
    }

    $hinted = New-WtInfraHintBox '새 항목 이름'
    $nameBox = $hinted.Box
    [Windows.Automation.AutomationProperties]::SetName($nameBox, '새 항목 이름')
    $St.Input = $nameBox; $St.Tone = $null; $St.Parent = $null
    $fields = [Collections.Generic.List[object]]::new(); $fields.Add($hinted.Root)
    if ($tbl -eq 'statuses') {
        $St.Tone = New-WtInfraComboBox @($script:toneNames.Values) '정상'
        $St.Tone.ToolTip = '배지 색'; $St.Tone.IsEnabled = $writable
        $fields.Add($St.Tone)
    } elseif ($tbl -in 'racks', 'clusters') {
        $parents = @($ctx.Lookups.$(if ($tbl -eq 'racks') { 'locations' } else { 'platforms' }) | ForEach-Object { @{ Value = [string]$_.id; Label = [string]$_.name; Sub = '' } })
        $St.Parent = New-WtInfraSearchCombo -Options $parents -SelectedValue $(if ($parents.Count) { [string]$parents[0].Value } else { '' })
        $St.Parent.Button.IsEnabled = $writable
        $fields.Add($St.Parent.Root)
    }
    $btns = New-WtStack Horizontal 8
    $btns.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $addBtn = New-WtButton '추가' -Kind Primary; $addBtn.IsDefault = $true
    $batchBtn = New-WtButton '여러 줄 추가'
    foreach ($b in $addBtn, $batchBtn) { $b.Tag = $St; $b.IsEnabled = $writable; [void](Add-WtChild $btns $b) }
    $nameBox.IsEnabled = $writable
    $addBtn.Add_Click({
        param($s, $e)
        $st = $s.Tag
        if (-not $st.Input.Text.Trim()) { [void]$st.Input.Focus(); return }
        [void](Invoke-WtInfraLookupChange $st { [void](Add-WtInfraLookupItem -Context $st.Context -Table $st.Table -Name $st.Input.Text -Extra (Get-WtInfraLookupExtra $st)) })
    })
    $batchBtn.Add_Click({ param($s, $e) Show-WtInfraLookupBatchModal $s.Tag })
    [void]$St.Right.Children.Add((New-WtInfraFilterBar $fields.ToArray() @(1.4, 1) $btns))

    $sv = [Windows.Controls.ScrollViewer]::new()
    $sv.VerticalScrollBarVisibility = 'Auto'; $sv.Focusable = $false
    $extraHead = switch ($tbl) { 'statuses' { '배지 색' } 'racks' { '위치' } 'clusters' { '플랫폼' } default { '' } }
    $rows = @(foreach ($entry in @($ctx.Lookups.$tbl)) {
        $extraTxt = switch ($tbl) {
            'statuses' { $script:toneNames[[string](Get-WtField $entry 'tone')] }
            'racks' { Get-WtInfraLookupName $ctx 'locations' ([string](Get-WtField $entry 'locationId')) }
            'clusters' { Get-WtInfraLookupName $ctx 'platforms' ([string](Get-WtField $entry 'platformId')) }
        }
        $acts = New-WtStack Horizontal 4
        foreach ($a in @(@('ren', 0xE70F, '이름 변경'), @('del', 0xE74D, '삭제'))) {
            $ab = New-WtButton '' -Kind Icon -Icon $a[1] -ToolTip $a[2]
            [Windows.Automation.AutomationProperties]::SetName($ab, "$($entry.name) $($a[2])")
            Set-WtResource $ab 'Foreground' 'B.Text.Tertiary'
            $ab.IsEnabled = $writable
            $ab.Tag = @{ St = $St; Do = $a[0]; Id = [string]$entry.id; Name = [string]$entry.name }
            $ab.Add_Click({ param($s, $e) Invoke-WtInfraLookupRow $s.Tag })
            [void](Add-WtChild $acts $ab)
        }
        $name = if ($tbl -eq 'statuses') { New-WtInfraBadge ([string]$entry.name) ([string](Get-WtField $entry 'tone')) } else { [string]$entry.name }
        , @(if ($extraHead) { @($name, $extraTxt, $acts) } else { @($name, $acts) })
    })
    $table = New-WtInfraTable -Columns @(
        @{ Header = '이름'; Width = '*'; MinWidth = 180 }
        if ($extraHead) { @{ Header = $extraHead; Width = 176; Sub = $true } }
        @{ Header = ''; Width = 80; Align = 'Right' }
    ) -Rows $rows
    $table.Margin = [Windows.Thickness]::new(8, 0, 12, 8)
    $sv.Content = $table
    [void]$St.Right.Children.Add($sv)
}

function Show-WtInfraLookupBatchModal($St) {
    $bm = New-WtModal '여러 줄 추가'
    $box = New-WtInfraTextBox '' -MultiLine -MinHeight 160
    [void](Add-WtChild $bm.Body (New-WtInfraKvGrid @(@{ Label = '한 줄에 이름 하나'; Control = $box }) 1))
    Add-WtInfraModalButtons $bm '추가' {
        param($s, $e)
        $d = $s.Tag
        $added = @{}
        $ok = Invoke-WtInfraLookupChange $d.St { $added.Res = Add-WtInfraLookupBatch -Context $d.St.Context -Table $d.St.Table -MultilineText $d.Box.Text -Extra (Get-WtInfraLookupExtra $d.St) }
        if (-not $ok) { return }
        $d.W.DialogResult = $true
        Show-WtMessage "추가 $($added.Res.Added)건, 중복 제외 $($added.Res.Skipped)건" '기준 정보'
    } @{ W = $bm.Window; Box = $box; St = $St }
    Set-WtInfraFirstFocus $bm.Window $box
    [void]$bm.Window.ShowDialog()
}

function Invoke-WtInfraLookupRow($T) {
    $st = $T.St
    if ($T.Do -eq 'ren') {
        $next = Read-WtName '이름 변경' '이름' '' $T.Name
        if (-not $next -or $next -ceq $T.Name) { return }
        [void](Invoke-WtInfraLookupChange $st { [void](Rename-WtInfraLookupItem -Context $st.Context -Table $st.Table -Id $T.Id -NewName $next) })
        return
    }
    try { $chk = Remove-WtInfraLookupItem -Context $st.Context -Table $st.Table -Id $T.Id }
    catch { Show-WtMessage $_.Exception.Message '기준 정보' 'Warning'; return }
    if ($chk.Ok) { [void](Invoke-WtInfraLookupChange $st { }); return }
    $others = @($st.Context.Lookups.($st.Table) | Where-Object { [string]$_.id -cne $T.Id } | ForEach-Object { @{ Value = [string]$_.id; Label = [string]$_.name; Sub = '' } })
    if (-not $others.Count) { Show-WtMessage "$($chk.Message) 대체할 다른 항목이 없습니다." '기준 정보' 'Warning'; return }
    $rm = New-WtModal "'$($T.Name)' 삭제"
    [void](Add-WtChild $rm.Body (New-WtText "$($chk.RefCount)곳에서 쓰고 있습니다. 대신 넣을 항목을 고르세요." 'T.Body'))
    $repCombo = New-WtInfraSearchCombo -Options $others -SelectedValue ([string]$others[0].Value)
    [void](Add-WtChild $rm.Body $repCombo.Root)
    Add-WtInfraModalButtons $rm '바꾸고 삭제' {
        param($s, $e)
        $d = $s.Tag
        $done = Invoke-WtInfraLookupChange $d.St { [void](Remove-WtInfraLookupItem -Context $d.St.Context -Table $d.St.Table -Id $d.Id -ReplaceWithId (& $d.Combo.GetValue)) }
        if ($done) { $d.W.DialogResult = $true }
    } @{ W = $rm.Window; Combo = $repCombo; St = $st; Id = $T.Id }
    [void]$rm.Window.ShowDialog()
}

# ---- 카탈로그 조회 · 오프라인 JSON 가져오기 · 로컬 추가 모달
$script:catalogCols = @{
    models = @(@('분류', '136'), @('제조사', '112'), @('모델명', '*'), @('크기', '64'), @('출처', '64'))
    parts = @(@('분류', '72'), @('제조사', '136'), @('파트명', '*'), @('전력', '104'), @('출처', '64'))
    os = @(@('계열', '112'), @('프로파일', '96'), @('OS 이름', '*'), @('참고 EoSL', '112'), @('출처', '64'))
    sw = @(@('분류', '104'), @('제조사', '136'), @('SW 이름', '*'), @('기본 포트', '104'), @('출처', '64'))
}

function Update-WtInfraCatalogList($St) {
    if ($St.Shown -cne $St.Kind) {
        $i = 0
        $cols = @(foreach ($c in $script:catalogCols[$St.Kind]) {
            $i++
            $style = if ($i -eq 3) { 'T.Body' } else { 'T.Sub' }
            @{ Header = $c[0]; Wide = $c[1]; Narrow = $c[1]; Cell = "<TextBlock {COL} Text=`"{Binding C$i}`" ToolTip=`"{Binding C$i}`" Style=`"{DynamicResource $style}`" TextWrapping=`"NoWrap`" TextTrimming=`"CharacterEllipsis`" VerticalAlignment=`"Center`" Margin=`"0,0,12,0`"/>" }
        })
        $table = New-WtInfraListTable -Key "catalog-$($St.Kind)" -Columns $cols -NarrowAt 0
        $St.Pane.Children.Clear()
        [void]$St.Pane.Children.Add($table.Head); [void]$St.Pane.Children.Add($table.List)
        $St.List = $table.List; $St.Shown = $St.Kind
    }
    $rows = @(foreach ($x in @(Find-WtInfraCatalogItems -Catalog $St.Context.Catalog -Kind $St.Kind -Query $St.Query)) {
        $src = switch ([string](Get-WtField $x '_source')) { 'local' { '로컬' } 'ref' { '공개' } default { '기본' } }
        $v = switch ($St.Kind) {
            'models' { @([string]$x.category, [string]$x.vendor, (Get-WtInfraModelLabel $x), "$($x.sizeU)U") }
            'parts' { @([string]$x.cat, [string]$x.vendor, [string]$x.name, $(if ([string]$x.cat -ceq 'PSU' -and [int]$x.ratedW -gt 0) { "정격 $('{0:N0}' -f [int]$x.ratedW) W" } elseif ([int]$x.powerW) { "$([int]$x.powerW) W" } else { '' })) }
            'os' { @([string]$x.family, [string]$x.profile, [string]$x.name, [string]$x.refEoSL) }
            default { @([string]$x.cat, [string]$x.vendor, [string]$x.name, [string]$x.defaultPort) }
        }
        [pscustomobject]@{ C1 = $v[0]; C2 = $v[1]; C3 = $v[2]; C4 = $v[3]; C5 = $src }
    })
    $St.List.ItemsSource = $rows
    $St.Status.Text = "$('{0:N0}' -f $rows.Count)건"
}

function Show-WtInfraCatalogModal {
    param([Parameter(Mandatory)]$Context, [scriptblock]$OnChanged = $null)
    $modal = New-WtEditModal '참조 카탈로그' 860 600
    $dock = [Windows.Controls.DockPanel]::new()
    $pane = [Windows.Controls.DockPanel]::new()
    $state = @{ Kind = 'models'; Query = ''; Context = $Context; OnChanged = $OnChanged; Pane = $pane; Shown = ''; List = $null; Status = $modal.Status }

    $seg = New-WtInfraSwitch @(@('models', '모델'), @('parts', '파트'), @('os', 'OS'), @('sw', 'SW')) 'models' 'infra-cat-seg' {
        param($val, $st)
        $st.Kind = $val
        if ($st.List) { Update-WtInfraCatalogList $st }
    } $state
    $search = New-WtSearchBox '이름, 제조사 검색'
    $search.Box.Tag = @{ Hint = $search.Box.Tag; St = $state }
    $search.Box.Add_TextChanged({
        param($s, $e)
        $s.Tag.Hint.Visibility = if ($s.Text) { 'Collapsed' } else { 'Visible' }
        $s.Tag.St.Query = $s.Text
        Update-WtInfraCatalogList $s.Tag.St
    })
    $btns = New-WtStack Horizontal 8
    $btns.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $addBtn = New-WtButton '항목 추가'; $impBtn = New-WtButton '파일 가져오기' -ToolTip '카탈로그 JSON 파일로 갱신'
    foreach ($b in $addBtn, $impBtn) { $b.Tag = $state; [void](Add-WtChild $btns $b) }
    $addBtn.Add_Click({ param($s, $e) Show-WtInfraCatalogItemModal $s.Tag })
    $impBtn.Add_Click({
        param($s, $e)
        $st = $s.Tag
        $dlg = [Microsoft.Win32.OpenFileDialog]::new()
        $dlg.Filter = 'JSON 파일 (*.json)|*.json|모든 파일 (*.*)|*.*'
        $dlg.Title = '카탈로그 JSON 선택'
        if ($dlg.ShowDialog() -ne $true) { return }
        try {
            $res = Import-WtInfraCatalogFile -Catalog $st.Context.Catalog -Path $dlg.FileName
            Update-WtInfraCatalogList $st
            if ($st.OnChanged) { & $st.OnChanged }
            Show-WtMessage "가져오기 완료 ($($res.Kind)): 추가 $($res.Added)건 / 갱신 $($res.Updated)건 (총 $($res.Total)건)" '참조 카탈로그'
        } catch { Show-WtMessage $_.Exception.Message '참조 카탈로그' 'Warning' }
    })
    $bar = New-WtInfraFilterBar @($search.Root) @() $btns
    $barDock = [Windows.Controls.DockPanel]::new()
    $inner = $bar.Child; $bar.Child = $null
    $seg.Margin = [Windows.Thickness]::new(0, 0, 16, 0)
    [Windows.Controls.DockPanel]::SetDock($seg, 'Left')
    [void]$barDock.Children.Add($seg); [void]$barDock.Children.Add($inner)
    $bar.Child = $barDock
    [void]$dock.Children.Add($bar)
    [void]$dock.Children.Add($pane)
    Update-WtInfraCatalogList $state
    $modal.Body.Child = $dock
    Add-WtInfraModalButtons $modal
    Set-WtInfraFirstFocus $modal.Window $search.Box
    [void]$modal.Window.ShowDialog()
}

function Show-WtInfraCatalogItemModal($St) {
    $kind = $St.Kind
    $lm = New-WtModal $(switch ($kind) { 'models' { '모델 추가' } 'parts' { '파트 추가' } 'os' { 'OS 추가' } default { 'SW 추가' } })
    $f = @{ Vendor = New-WtInfraTextBox ''; Name = New-WtInfraTextBox ''; A = $null; B = New-WtInfraTextBox ''; C = New-WtInfraTextBox '' }
    $f.A = switch ($kind) {
        'models' { New-WtInfraComboBox (Get-WtInfraConstants).HwCategories '서버' }
        'parts' { New-WtInfraComboBox @('CPU', 'RAM', 'NIC', 'HBA', 'RAID', 'GPU', 'DISK', 'PSU', 'IO') 'NIC' }
        'os' { New-WtInfraComboBox @('rhel', 'debian', 'suse', 'hpux', 'esxi', 'onefs', 'windows') 'rhel' }
        default { New-WtInfraTextBox '' }
    }
    $pairs = @(
        @{ Label = $(if ($kind -eq 'os') { '프로파일' } else { '분류' }); Control = $f.A }
        @{ Label = '제조사'; Control = $f.Vendor }
        @{ Label = $(switch ($kind) { 'models' { '모델명' } 'parts' { '파트명' } 'os' { 'OS 이름' } default { 'SW 이름' } }); Control = $f.Name }
        @{ Label = $(switch ($kind) { 'models' { '크기 (U)' } 'parts' { '전력, PSU는 정격 (W)' } 'os' { '참고 EoSL' } default { '기본 포트' } }); Control = $f.B }
        if ($kind -eq 'parts') { @{ Label = '규격 (코어, GB, 포트)'; Control = $f.C } }
    )
    [void](Add-WtChild $lm.Body (New-WtInfraKvGrid $pairs 2))
    Add-WtInfraModalButtons $lm '저장' {
        param($s, $e)
        $d = $s.Tag
        $x = $d.F
        $vendor = $x.Vendor.Text.Trim(); $name = $x.Name.Text.Trim(); $b = $x.B.Text.Trim()
        $a = if ($x.A -is [Windows.Controls.ComboBox]) { [string]$x.A.SelectedItem } else { $x.A.Text.Trim() }
        if (-not $name) { $d.Modal.Error.Text = '이름을 입력하세요.'; $d.Modal.Error.Visibility = 'Visible'; [void]$x.Name.Focus(); return }
        $num = 0; [void][int]::TryParse($b, [ref]$num)
        $obj = switch ($d.Kind) {
            'models' { [ordered]@{ id = ''; category = $a; vendor = $vendor; modelName = $name; variant = ''; sizeU = $(if ($num -gt 0) { $num } else { 1 }); maxCpu = 2; defaultMount = '앞뒤 전체'; layoutTemplate = 'generic'; psuCount = 2; psuRedundancy = '1+1'; chassisBaseW = 100; slotPreset = @(); bayPreset = $null; fixedPorts = @(); refEoS = ''; refEoSL = '' } }
            'parts' {
                $isPsu = $a -ceq 'PSU'
                $p = [ordered]@{ id = ''; cat = $a; vendor = $vendor; name = $name; pn = ''; spare = ''; powerW = $(if ($isPsu) { 0 } else { $num }); ratedW = $(if ($isPsu) { $num } else { 0 }) }
                $spec = $x.C.Text.Trim(); $specNum = 0
                if ($a -ceq 'CPU' -and [int]::TryParse($spec, [ref]$specNum)) { $p.cores = $specNum }
                elseif ($a -in 'RAM', 'DISK' -and [int]::TryParse($spec, [ref]$specNum)) { $p.capacityGB = $specNum }
                elseif ($a -in 'NIC', 'HBA', 'RAID', 'IO' -and $spec) { $p.ports = @($spec -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
                $p
            }
            'os' {
                $family = switch ($a) { 'windows' { 'Windows' } 'hpux' { 'UNIX' } 'esxi' { 'Hypervisor' } 'onefs' { 'Storage' } default { 'Linux' } }
                [ordered]@{ id = ''; family = $family; profile = $a; vendor = $vendor; name = $name; defaultArch = 'x86_64'; refEoS = ''; refEoSL = $b }
            }
            default { [ordered]@{ id = ''; cat = $(if ($a) { $a } else { '기타' }); vendor = $vendor; name = $name; defaultPort = $b; pkgKeys = @() } }
        }
        try {
            [void](Save-WtInfraLocalCatalogItem -Catalog $d.St.Context.Catalog -Kind $d.Kind -Item ([pscustomobject]$obj))
            $d.Modal.Window.DialogResult = $true
            Update-WtInfraCatalogList $d.St
            if ($d.St.OnChanged) { & $d.St.OnChanged }
        } catch { $d.Modal.Error.Text = $_.Exception.Message; $d.Modal.Error.Visibility = 'Visible' }
    } @{ Modal = $lm; F = $f; Kind = $kind; St = $St }
    Set-WtInfraFirstFocus $lm.Window $f.Vendor
    [void]$lm.Window.ShowDialog()
}

Export-ModuleMember -Function New-WtInfraBadge, New-WtInfraDiffBadge, New-WtInfraStatusBadge, New-WtInfraStatusCell, New-WtInfraTextBox, New-WtInfraHintBox, New-WtInfraComboBox,
    New-WtInfraLinkButton, New-WtInfraBanner, New-WtInfraUseMark, New-WtInfraQuietText, Set-WtInfraArrowGroup, Get-WtInfraHwCrumbs, Set-WtInfraCallback, New-WtInfraPage, Add-WtInfraSection,
    Add-WtInfraCaptionRun, New-WtInfraSwitch, New-WtInfraMeter, New-WtInfraFactStrip, New-WtInfraFacts, New-WtInfraKvGrid, New-WtInfraSearchCombo, New-WtInfraTable,
    New-WtInfraFilterBar, Get-WtInfraStatusChipXaml, New-WtInfraListTable, Add-WtInfraModalButtons, Set-WtInfraFirstFocus,
    Show-WtInfraSaveCommitModal, Show-WtInfraHistoryModal, Show-WtInfraLookupsModal, Show-WtInfraCatalogModal
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\workflows\infra\InfraUi.psm1 끝 ----

Export-ModuleMember -Function @()
