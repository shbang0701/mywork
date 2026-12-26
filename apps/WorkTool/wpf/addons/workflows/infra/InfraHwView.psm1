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

# 베이 범위(1-8, 12)를 번호 묶음으로 읽는다. 비우면 전체다
function Get-WtInfraBayTargets([string]$Text, $Combos) {
    $set = [Collections.Generic.HashSet[int]]::new()
    foreach ($n in $(if ($Text.Trim()) { Expand-WtInfraBaySpec $Text } else { $Combos | ForEach-Object { $_.Bay } })) { [void]$set.Add([int]$n) }
    , $set
}

# 화면에 친 RAID 줄을 목록에 옮긴다(줄을 더하거나 뺄 때 다시 그리기 전에 부른다)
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

    # RAID가 위: 논리 구성을 정하고 아래에서 베이마다 디스크를 넣는다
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
# 선택 필드는 값이 있을 때만 둔다(예전 레코드에 빈 칸을 덧붙이지 않는다)
function Set-WtInfraOptionalField($Obj, [string]$Name, $Value) {
    $empty = ($null -eq $Value) -or ($Value -is [string] -and -not $Value) -or ($Value -is [array] -and $Value.Count -eq 0)
    if (-not $empty) { Set-WtField $Obj $Name $Value; return }
    if ($Obj -is [Collections.IDictionary]) { $Obj.Remove($Name) }
    elseif ($Obj.PSObject.Properties[$Name]) { $Obj.PSObject.Properties.Remove($Name) }
}

# 슬롯 이름의 괄호 설명을 뺀 짧은 이름 (Slot 1 (R1A LP/HL x16) -> Slot 1)
function Get-WtInfraShortSlotName([string]$Slot) {
    $short = ($Slot -replace '\s*\([^)]*\)', '').Trim()
    if ($short) { $short } else { $Slot }
}

# 슬롯 및 포트: 묶음(내장 포트 / 슬롯 카드 / SP / 스위치 고정 포트 / 기타 포트)별 포트와 케이블 · MAC/WWPN.
# 케이블은 CablesByDevId 인덱스(Get-WtInfraDeviceCables)로만 찾는다. 모델에 없는 포트의 케이블 · 메타는 '기타 포트'에 남긴다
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
        # 이 장비의 포트 이름은 표의 첫 칸이라 본문 글자색으로 두고, 상대 장비 링크만 강조색으로 남긴다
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
    # MAC / WWPN은 적어 둔 포트가 있을 때만 열을 둔다
    if ($Ps.HasMeta) { , $cells } else { , @($cells[0], $cells[1], $cells[2], $cells[4]) }
}

# 포트가 많은 묶음(스위치 전면 · PDU 아울렛)은 연결된 포트만 먼저 보이고, 펼칠 때 나머지 행을 만든다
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
        # 펼칠 때 표만 갈아 끼우는 자리. Tag가 table이면 구역이 표처럼 여백 없이 둔다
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

# 서버 슬롯 · 스토리지 확장 I/O 모듈 편집 표(공통)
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
        # Slot 4 (Secondary FH/FL x16): 괄호 안 규격은 작은 글로 낮춰 이름이 먼저 읽히게 한다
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

# 관리 IP 편집 목록: 첫 줄이 대표(mgmtIp, mgmtRole), 나머지가 extraMgmtIps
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

# 기본 정보 오른쪽 ⋯: 펌웨어 · 유지보수(보기 모드는 읽기, 편집 모드는 초안에 적용)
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

# 맨 위 요약 줄: 접속 주소 · 연결 · 전력 · 올라간 OS처럼 매번 먼저 보는 것만 4칸까지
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

# 같은 디스크 · 같은 RAID가 이어진 베이는 한 줄로 묶는다 (Bay 3-22)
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

    # 기본 정보: 왼쪽은 장비 자체, 오른쪽은 운영 쪽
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

# 기본 정보에 한 줄로 보일 유지보수: 업체와 만료일. 자세한 것은 ⋯ 유지보수에 있다
function Get-WtInfraHwMaintText($Context, $Hw) {
    $m = Get-WtField $Hw 'maintenance'
    if (-not $m) { return '' }
    $who = Get-WtInfraLookupName $Context 'maintainers' ([string](Get-WtField $m 'maintainerId'))
    $end = [string](Get-WtField $m 'maEnd')
    if (-not $end) { $end = [string](Get-WtField $m 'warrantyEnd') }
    (@($who, $(if ($end) { "$($end)까지" })) | Where-Object { $_ }) -join ', '
}

# ---- 편집 화면
# 입력 칸을 그리고, 칸의 값을 초안에 옮기는 스크립트 블록(Sync)을 돌려준다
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

    # 한 줄이 한 가지 일이다: 이름 · 모델 · 자리 · 운영 · 자산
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

    # 포트 MAC / WWPN (케이블 추가 · 수정은 보기 모드에서만: 편집을 취소했는데 케이블만 저장되는 일을 막는다)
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

    # 입력 칸 -> 초안. 모듈 안 스크립트 블록이라 비공개 함수를 부를 수 있다(클로저는 이것만 부른다)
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

        # 관리 IP: IP가 있는 첫 줄이 대표, 나머지는 추가 IP
        $ipRows = @($R.Ips.Rows | Where-Object { $_.Ip.Text.Trim() })
        Set-WtField $Hw 'mgmtIp' $(if ($ipRows.Count) { $ipRows[0].Ip.Text.Trim() } else { '' })
        Set-WtInfraOptionalField $Hw 'mgmtRole' $(if ($ipRows.Count) { $ipRows[0].Role.Text.Trim() } else { '' })
        $extras = @($ipRows | Select-Object -Skip 1 | ForEach-Object { [pscustomobject][ordered]@{ role = $_.Role.Text.Trim(); ip = $_.Ip.Text.Trim() } })
        Set-WtInfraOptionalField $Hw 'extraMgmtIps' $extras

        # 포트 MAC / WWPN: 값이 있는 포트만, 표에 없는 포트의 기존 메타는 그대로 둔다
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

    # 머리 단추: 보기 [도면] [변경 이력] [편집] [삭제], 편집 [저장] [취소]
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
