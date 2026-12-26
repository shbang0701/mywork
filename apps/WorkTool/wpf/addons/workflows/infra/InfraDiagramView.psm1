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

# 도면 안의 작은 글(10~11). 화면 글자가 아니라 그림의 일부라 글자 크기 설정을 따르지 않는다
function New-WtInfraInk([string]$Text, [double]$Size = 10, [string]$Brush = 'Diagram.SubText', [switch]$Strong, [switch]$Mono) {
    $tb = [Windows.Controls.TextBlock]::new()
    $tb.Text = $Text; $tb.FontSize = $Size
    $tb.TextWrapping = 'NoWrap'; $tb.TextTrimming = 'CharacterEllipsis'; $tb.VerticalAlignment = 'Center'
    if ($Strong) { $tb.FontWeight = 'SemiBold' }
    Set-WtResource $tb 'FontFamily' $(if ($Mono) { 'Font.Mono' } else { 'Font.UI' })
    Set-WtResource $tb 'Foreground' $Brush
    $tb
}

# 도면 안의 네모 하나(베이 · 슬롯 · 섀시)
function New-WtInfraPlate([string]$Fill, [string]$Stroke, $Child = $null, [double]$Radius = 3, [double]$Line = 1) {
    $bd = [Windows.Controls.Border]::new()
    $bd.CornerRadius = [Windows.CornerRadius]::new($Radius)
    $bd.BorderThickness = [Windows.Thickness]::new($Line)
    Set-WtResource $bd 'Background' $Fill
    Set-WtResource $bd 'BorderBrush' $Stroke
    if ($Child) { $bd.Child = $Child }
    $bd
}

# 가로 한 줄: 요소를 폭 비율대로 놓고 사이를 $Gap만큼 띄운다. 창 폭에 맞춰 늘고 줄어 가로 스크롤이 생기지 않는다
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

# 도면의 포트 번호와 같은 색 · 같은 숫자라 그림과 표를 잇는다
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

# 범례: 이 도면에 실제로 쓰인 용도만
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

# 포트 툴팁: 상대 장비 / 포트 / 용도 / 라벨
function Get-WtInfraPortTip($Port) {
    if (-not $Port.Connected) { return "$($Port.Name) (미연결)" }
    $c = $Port.Cable
    $tip = "$($Port.Name) ($($Port.Use)) -> $($c.PeerDevName) $($c.PeerPort)"
    if ($c.Label) { $tip += " [$($c.Label)]" }
    $tip
}

$script:onPortPick = { param($s, $e) Switch-WtInfraFaceSelection $s.Tag.State $s.Tag.Port }

# 포트 하나. -Width가 0이면 놓인 칸을 채운다(스위치 전면처럼 창 폭에 맞춰 줄어드는 자리)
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

# 연결표의 고른 줄: 목록과 같은 선택 바탕 + 왼쪽 3 x 16 막대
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

# 같은 포트를 다시 누르면 선택을 푼다(도면 포트 · 연결표 포트 공통)
function Switch-WtInfraFaceSelection($FaceState, [string]$PortName) {
    Update-WtInfraFaceSelection $FaceState $(if ($FaceState.SelectedPort -ieq $PortName) { '' } else { $PortName })
}

# 섀시 틀: 양쪽 랙 이어 + 본체. 앞뒤가 같은 폭이라 두 그림이 같은 자리에 겹쳐 보인다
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

# 후면 모듈 한 칸: 왼쪽 이름 · 파트, 오른쪽 포트. 빈 슬롯도 같은 높이라 라이저끼리 줄이 맞는다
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

# 모듈 여러 칸을 한 줄에. 폭은 포트 수에 비례한다
function New-WtInfraRearRow([object[]]$Mods, $FaceState, [string]$StripPrefix = '') {
    $tiles = @(foreach ($m in $Mods) { New-WtInfraRearTile $m $FaceState $StripPrefix })
    New-WtInfraRow $tiles @(foreach ($m in $Mods) { 2.6 + $m.Ports.Count }) 6
}

# 같은 폭 칸으로 여러 줄(GPU 서버 · 일반 장비의 슬롯 뱅크)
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
        # 2U 서버: 위에 라이저 3열, 아래에 PSU와 내장 I/O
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
        # 듀얼 컨트롤러 스토리지: SP A 위, SP B 아래로 대칭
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
        # 1U 스위치: 냉각 팬 4개 + 관리/콘솔 + PSU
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
        # 1U 서버 · GPU 서버 · DAE · 일반: 슬롯 뱅크 위, 내장 I/O와 PSU 아래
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

# 전면 디스크 베이: 폭은 창에 맞춰 줄고, RAID는 묶음 테두리와 아래 두 줄 이름으로 알아본다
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
            # 빈 베이는 번호만 둔다. 디스크가 있는 베이만 용량 글자가 있어 채운 곳이 바로 보인다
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
    # 베이 하나가 76보다 넓어지지 않게 하고, 남는 폭은 오른쪽 빈 패널로 둔다
    $wrap = New-WtInfraRow @($outer, [Windows.Controls.Border]::new()) @(1000, 1) 0
    $wrap.ColumnDefinitions[0].MaxWidth = $cols * 76
    $wrap
}

# 스위치 전면 2단 포트(위 홀수 · 아래 짝수)와 PDU 아울렛. 폭은 창에 맞춰 준다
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
    # 범례는 포트가 그려진 쪽 제목 줄 오른쪽에 한 번만 둔다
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
# 랙 한 면. 폭은 놓인 자리를 채우고 높이는 U당 22(Diagram.RackGridLines)로 고정이다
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
    # U 번호는 글 하나에 줄 높이 22로 넣는다(U마다 요소를 만들지 않음)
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
        # 큰 장비는 이름을 위에 둬서 스크롤로 아래가 잘려도 무엇인지 보인다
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

        # 다른 팀 장비는 점선 테두리다(색만으로 가리지 않는다)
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

# 0U PDU 기둥: 위쪽에 계통과 이름을 둬서 스크롤하지 않아도 어느 PDU인지 보인다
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

    # 0U PDU - 앞면 - 뒷면 - 0U PDU. 캐비닛이 남는 폭을 나눠 갖는다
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

# 모달의 시작 칸: 우클릭한 칸이 있으면 그 칸 그대로(다른 빈자리로 옮기지 않는다), 없으면 첫 빈자리
function Get-WtInfraFloorStartTile($Plan, [int]$X, [int]$Y, [int]$W, [int]$H) {
    if ($X -ge 0 -and $Y -ge 0) { return @{ X = $X; Y = $Y } }
    Find-WtInfraFreeFloorTile $Plan $W $H
}

# 상면도 모달 네 가지의 공통 틀: 고유 칸 + 시작 열 · 행 · 가로 · 세로. $OnOk는 단추 Tag(칸 · 컨텍스트)로 저장하고, 오류는 창 안에 보인다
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

# 모달의 시작 열 · 행(1부터) · 가로 · 세로 칸을 0부터 시작하는 좌표로 읽는다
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
        # 랙(기준 정보)과 배치(상면도)는 따로 저장된다. 배치만 실패하면 미배치 랙으로 남는다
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

# 격자 크기는 처음 저장하기 전에 한 번만 정한다(저장된 상면도는 Save-WtInfraFloorPlan이 크기 변경을 막는다)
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

# 단순 이동은 다시 그리지 않고 노드 자료 · 캔버스 좌표 · 툴팁만 바꾼다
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

# 상면도 메뉴 명령. 메뉴 항목의 값(@{ Fs; Cmd; Item; ... })으로 부른다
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
                # 너비 · 높이 교환과 방향 변경을 한 번에 저장한다. 겹치면 그대로 두고 오류만 보인다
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

# 빈 칸 우클릭 메뉴. X/Y는 우클릭한 칸(0부터)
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

# 랙 · 설비 · 통로 우클릭 메뉴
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

# 창에 맞춘 배율. 도면 글자(11)가 8보다 작아지지 않는 0.74까지만 줄이고, 그래도 넘치면 스크롤한다
function Update-WtInfraFloorScale($Fs) {
    $sv = $Fs.Scroll
    if ($sv.ActualWidth -le 0 -or $sv.ActualHeight -le 0) { return }
    $fit = [Math]::Min($sv.ActualWidth / $Fs.Canvas.Width, $sv.ActualHeight / $Fs.Canvas.Height)
    if ($fit -lt 0.74) { $fit = [Math]::Min(($sv.ActualWidth - 14) / $Fs.Canvas.Width, 1.0) }
    # 타일 50이 정수 픽셀이 되게 1/50 단위로 맞춰 격자선이 흐려지지 않게 한다
    $fit = [Math]::Max(0.74, [Math]::Min(1.5, [Math]::Floor($fit * 50) / 50))
    $Fs.Canvas.LayoutTransform = [Windows.Media.ScaleTransform]::new($fit, $fit)
}

# 통로 한 구역: 옅은 바탕 + 점선. 색과 이름을 같이 보인다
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

# 랙 · 설비 · 통로의 누르기 · 끌기 · 두 번 누르기. 끄는 동안에는 좌표만 바꾸고 놓을 때 한 번 저장한다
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

# 랙 · 설비 한 칸. 랙은 아래에서부터 사용 U만큼 채우고, 전면 쪽에 띠를 둔다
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

# 타일 좌표(0부터)에 놓는다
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

    # 60x60cm 엑세스 플로어 격자 (DrawingBrush 타일 패턴 1개)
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

    # 축 번호: 글 하나씩 가로 · 세로로 늘어놓는다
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

    # 빈 칸 올림 표시: 놓을 수 있는 자리임을 + 하나로 보인다. 마우스가 다른 칸으로 갈 때만 옮긴다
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

    # 우클릭: 누른 칸 · 항목을 먼저 기억하고(미리 보기 단계), 메뉴가 열릴 때 그 대상에 맞는 항목을 채운다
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
# 할당 막대: 이름 · 숫자 한 줄 + 막대. $Ticks면 물리 코어의 1 · 2 · 3배 자리에 눈금을 둔다(막대 끝 = 4배)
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

# VM 한 칸: 이름 · IP · OS · 크기 네 줄로 고정해 칸 높이를 맞춘다. EoSL이 지난 것만 빨간 테두리와 글자를 붙인다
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

# 칸 폭이 200 아래로 내려가지 않게 열 수를 정하는 묶음
function New-WtInfraVmGrid([object[]]$VmNodes, $Callbacks) {
    $grid = [Windows.Controls.Primitives.UniformGrid]::new()
    $grid.Columns = 3; $grid.VerticalAlignment = 'Top'
    foreach ($vm in $VmNodes) { [void]$grid.Children.Add((New-WtInfraVmCard $vm $Callbacks)) }
    $grid.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { $s.Columns = [Math]::Max(1, [int][Math]::Floor($e.NewSize.Width / 200)) } })
    $grid
}

# 한 단: 왼쪽 주체(호스트 · 미지정 · 스토리지) 248, 오른쪽 그에 딸린 것. 모든 단의 왼쪽 폭이 같아 줄이 맞는다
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

# 거른 결과를 본문에 다시 그린다. 검색 칸은 그대로라 치는 동안 커서가 유지된다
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

    # 치는 대로 150ms 뒤에 거른다. 한 번 울리고 스스로 멈추는 타이머라 화면이 바뀌어도 남지 않는다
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
# 화면에 친 표시 여부 · 열 제목을 목록에 옮긴다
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
    # 항목 이름은 기본 열 제목을 쓴다(저장된 필드 이름을 화면에 내보이지 않는다)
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

    # 시트: 표 3장 | 도면 4장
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

    # 만든 뒤에만 보이는 결과 줄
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

# 결과 줄: 됐으면 열기 단추까지, 안 됐으면 이유만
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
