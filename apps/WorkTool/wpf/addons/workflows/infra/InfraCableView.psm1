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
    # 포트에서 열었으면 A쪽은 이미 정해져 있으니 B부터 고른다
    Set-WtInfraFirstFocus $modal.Window $(if (-not $initADev) { $fADev.Button } elseif (-not $initAPort) { $fAPort.Button } else { $fBDev.Button })
    [void]$modal.Window.ShowDialog()
}

# ---- 선번장 목록 (케이블 1가닥 = 1행)
$script:cableTimer = $null

# 검색 지연 타이머 정리(화면을 다시 만들 때 · 모듈 종료 때)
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

# 표의 열. 좁은 창에서는 매체 열을 접는다(매체는 행 툴팁에도 있다). 용도 색은 행 글자색 하나로 정하고 점 · 선이 그것을 따른다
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

    # 행 표시 · 필터용 장비 정보는 화면을 만들 때 한 번만 계산한다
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
                # 위치 · 랙 · 장비 · 분류는 A나 B 한쪽 장비가 모두 만족해야 한다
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
        # 제목은 거른 장비, 옆 글은 건수라 목록이 무엇인지 머리만 봐도 안다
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

    # 검색은 150ms 지연. 타이머는 화면당 1개
    Stop-WtInfraCableTimer
    $script:cableTimer = [Windows.Threading.DispatcherTimer]::new()
    $script:cableTimer.Interval = [TimeSpan]::FromMilliseconds(150)
    $script:cableTimer.Tag = $vs
    $script:cableTimer.Add_Tick({ param($s, $e) $s.Stop(); & $s.Tag.Refresh $s.Tag })
    $search.Box.Add_TextChanged({ if ($script:cableTimer) { $script:cableTimer.Stop(); $script:cableTimer.Start() } })

    $listBox.Tag = $vs
    # 고른 줄은 Enter나 두 번 누르기로 고치고 Delete로 지운다. 줄 안의 링크 · 단추에 온 키는 그 단추가 쓴다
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
