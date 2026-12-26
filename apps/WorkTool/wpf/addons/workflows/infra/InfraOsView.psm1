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

# 줄 하나를 고치거나(-Index) 더한다(-1). 저장은 화면의 [저장]이 하고 여기서는 초안의 목록만 바꾼다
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
# 경로: VM은 플랫폼 › 클러스터 › 호스트, 나머지는 물린 장비의 전산실 › 랙 › 장비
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

# EoSL까지 남은 기간. 읽지 못하는 날짜는 빈 글이다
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

    # 하드웨어 스펙: VM은 가상 자원과 놓인 곳, 나머지는 물린 장비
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

# 입력 칸을 그리고, 칸의 값을 초안에 옮기는 스크립트 블록(Sync)을 돌려준다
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
        # 자원 석 칸, 놓인 곳 석 칸, 나머지. 넣는 순서가 vCenter 화면과 같다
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

    # 머리 단추는 HW와 같다: 보기 [VM 구성도] [변경 이력] [편집] [삭제], 편집 [명령어] [저장] [취소]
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
    # 고른 SW가 깔린 것 | 안 깔린 것. SW를 고르기 전에는 뜻이 없어 쓸 수 없게 둔다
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
    # 이름 링크 · 두 번 누르기 · Enter 모두 그 OS의 상세로 간다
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
