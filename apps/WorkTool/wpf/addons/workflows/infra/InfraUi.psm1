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

# 바뀐 종류: 기호만으로는 뜻이 안 보여 낱말로 쓴다 (+ 추가 · ~ 변경 · - 삭제)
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

# 표 칸의 상태: 운영은 조용한 글자, 그 밖의 상태만 색 배지라 이상한 것이 눈에 띈다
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

# 비어 있을 때 예시 글자를 겹쳐 보이는 입력 칸. @{ Root = 화면에 넣을 요소; Box = TextBox }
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

# 표 · 라벨-값 안의 링크. 글자가 이웃 칸과 같은 x에서 시작하고, 넘치면 말줄임이라 긴 글은 툴팁으로 본다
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

# 연결 용도: 색점 8 + 이름(색만으로 가리지 않는다)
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
# 장비 위치 경로: 전산실(상면도) › 랙(랙 실장도) › U 위치
function Get-WtInfraHwCrumbs($Context, $Hw, $Callbacks) {
    $locId = [string](Get-WtField $Hw 'locationId'); $rackId = [string](Get-WtField $Hw 'rackId')
    $locName = Get-WtInfraLookupName $Context 'locations' $locId
    $rackName = Get-WtInfraLookupName $Context 'racks' $rackId
    $sizeU = Get-WtInfraHwSizeU $Context $Hw
    $uStart = [int](Get-WtField $Hw 'uStart'); $side = [string](Get-WtField $Hw 'mountSide')
    # 크기를 모르는 장비도 U에 꽂혀 있으면 1U로 본다(도면 모델과 같은 규칙)
    if ($sizeU -le 0 -and $uStart -ge 1 -and $side -in '앞뒤 전체', '전면', '후면', '') { $sizeU = 1 }
    $uText = if ($sizeU -le 0) { $side } elseif ($uStart -le 0) { '' } elseif ($sizeU -gt 1) { "U$uStart-$($uStart + $sizeU - 1)" } else { "U$uStart" }
    @(
        if ($locName) { @{ Text = $locName; Cb = $Callbacks; Name = 'OnJumpFloor'; Arg = $locId } }
        if ($rackName) { @{ Text = $rackName; Cb = $Callbacks; Name = 'OnJumpRack'; Arg = $rackId } }
        if ($rackName -and $uText) { @{ Text = $uText } }
    )
}

# Tag의 @{ Cb; Name; Arg }대로 화면 콜백을 부르는 누르기 처리기. 경로 · 표 안 링크 · 머리 단추가 모두 이것 하나를 쓴다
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

# 화면 하나. 머리(경로 · 제목 · 단추)는 고정하고 본문 카드 안에서만 스크롤해서, 화면을 옮겨도 자리가 그대로다.
# Crumbs: @{ Text; Cb; Name; Arg }. Cb[Name]이 있으면 누를 수 있고 Arg(여럿이면 배열)를 넘긴다. -Fill: 본문이 스크롤 없이 카드를 채운다(목록 · 상면도). -UnderTabs: 도면 탭 줄 아래에 붙는다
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

    # 제목은 남는 폭에서 말줄임, 배지는 제목 바로 뒤 (왼쪽 맞춤 Grid의 별 폭 열은 내용만큼만 넓어진다)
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

# 본문 구역 하나를 $Panel 끝에 넣는다(첫 구역은 위 선 없음). $Content는 요소 하나나 여럿이고,
# 표(ScrollViewer 또는 Tag가 table인 자리)는 칸 글자가 구역 제목과 같은 x가 되도록 여백 없이 둔다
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

# 제목 뒤에 붙는 작은 글(개수 · 보조 설명)
function Add-WtInfraCaptionRun($TextBlock, [string]$Text, [string]$Brush = 'B.Text.Secondary') {
    $run = [Windows.Documents.Run]::new("  $Text")
    $run.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption')
    $run.SetResourceReference([Windows.Documents.TextElement]::FontWeightProperty, 'F.Caption.Weight')
    $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, $Brush)
    $TextBlock.Inlines.Add($run)
}

# 도면 안 보기 전환(전면 | 후면 | 양면): 옅은 바탕 안에서 고른 것만 흰 면. 고르면 & $OnChange 값 $State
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

# 한도 대비 막대. 80%부터 주의색, 100%부터 오류색이다(숫자는 부르는 쪽이 같이 보인다). -Plain: 많아도 문제가 아닌 양(사용 U)
function New-WtInfraMeter([double]$Percent, [switch]$Plain, [double]$WarnAt = 80, [double]$ErrAt = 100) {
    $bar = [Windows.Controls.ProgressBar]::new()
    Set-WtStyle $bar 'Meter'
    $bar.Value = [Math]::Min(100, [Math]::Max(0, $Percent))
    if ($Plain) { return $bar }
    if ($Percent -ge $ErrAt) { Set-WtResource $bar 'Foreground' 'B.Status.Error.Icon' }
    elseif ($Percent -ge $WarnAt) { Set-WtResource $bar 'Foreground' 'B.Status.Warning.Icon' }
    $bar
}

# 상세 화면 맨 위 요약 줄. Facts: @{ Label; Value(글자 또는 요소); Note(글자 하나 또는 여럿); Percent; Plain }. Percent가 있으면 한도 대비 막대를 둔다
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
            # 링크는 올림 바탕이 글자보다 좌우 4 넓다. 그만큼 당겨 이름과 같은 x에서 시작하게 한다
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
            # 여럿이면 항목 사이에서만 줄을 바꾼다(한글은 낱말 가운데서도 끊긴다). 두 줄이 넘으면 나머지는 툴팁으로 본다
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

# 보기 화면의 라벨-값. $Groups의 배열 하나가 열 하나다: @{ Label; Value | Control; Mono }.
# 빈 값은 줄을 두지 않고 끝에 이름만 모은다. 값은 자르지 않고 다음 줄로 넘긴다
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

# 입력 폼: 라벨 위 · 칸 아래. 칸이 아닌 값은 입력 칸 높이에 맞춰 글자 줄을 맞춘다. -Weights: 열 폭 비율(모델 3 · 수량 1)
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
        # 열 사이 16을 칸마다 나눠서 모든 칸 폭을 같게 한다
        $cell.Margin = [Windows.Thickness]::new($gap * $colIdx, $(if ($rowIdx) { 12 } else { 0 }), $gap * ($Columns - 1 - $colIdx), 0)
        $lbl = New-WtText ([string]$pair.Label) 'T.Sub'
        $lbl.TextWrapping = 'NoWrap'; $lbl.TextTrimming = 'CharacterEllipsis'
        [void](Add-WtChild $cell $lbl)
        if ($pair.Control -is [Windows.UIElement] -and $pair.Control -isnot [Windows.Controls.TextBlock]) {
            [void](Add-WtChild $cell $pair.Control)
            # 화면 읽기 프로그램이 칸 이름을 읽게 라벨을 칸에 붙인다. 검색 콤보 · 단추 딸린 칸은 묶음 안의 입력 칸을 찾는다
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

# 검색 콤보 목록 줄(두 줄: 이름 + 설명). 화면마다 콤보가 많아 한 번만 만든다
# 처리기도 하나씩만 둔다. 스크립트 블록을 이벤트 처리기로 바꾸는 데 하나에 0.6ms쯤 들어, 칸이나 줄마다 새로 만들면 화면이 그만큼 늦게 뜬다
# (같은 블록은 처음 한 번만 바꾼다). WPF 형식을 앞에 적지 않아야 화면 없는 환경의 자료 검사에서도 모듈을 불러올 수 있다
$script:onComboClick = { param($s, $e) & $s.Tag.Open $s.Tag }
# 고르기 칸처럼 ↓ · F4로도 연다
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

# 검색 가능한 선택 콤보박스. Options: @(@{ Value; Label; Sub }).
# AllowEmpty면 (없음) 선택 가능, AllowCustom이면 목록에 없는 검색어를 그대로 값으로 선택 가능(커널 동적 입력용).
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
    # 글자색은 단추를 따른다(비활성이면 흐린 글자). 고른 값이 없을 때만 예시 글자색을 쓴다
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
    # ↓는 글 상자가 먼저 먹어서 미리 보기 단계에서 받는다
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

# 읽기 표(디자인 README 7절 「표」). Columns: @{ Header; Width('*' · '2*' · 숫자); MinWidth; Align; Mono; Sub }.
# 행은 칸 배열이거나 묶음 머리 @{ Group; Note; Right; Tip }다. 빈 칸은 비워 두고, 넘친 글자는 말줄임 + 툴팁이다.
# 폭이 최소 폭 합보다 좁을 때만 가로로 스크롤한다. 돌려준 요소의 Tag는 행 바탕(Border) 목록이라 고른 줄을 칠할 때 쓴다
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
    # 가로 스크롤 안에서는 별 폭 열이 내용만큼 늘어난다. 보이는 폭으로 묶어 말줄임이 먼저 되게 한다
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

# 링크 · 포트가 많은 묶음은 Tab 한 번으로 지나가고, 안에서는 방향 키로 옮긴다(포트 48개를 Tab으로 하나씩 지나지 않게)
function Set-WtInfraArrowGroup($Element) {
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($Element, 'Once')
    [Windows.Input.KeyboardNavigation]::SetDirectionalNavigation($Element, 'Contained')
}

# 표에서 값이 없거나 고를 수 없음을 알리는 흐린 글
function New-WtInfraQuietText([string]$Text) {
    $tb = New-WtText $Text 'T.Body'
    Set-WtResource $tb 'Foreground' 'B.Text.Tertiary'
    $tb.TextWrapping = 'NoWrap'
    $tb
}

# 목록 화면의 거르는 줄. 넓으면 한 줄, 좁으면 같은 폭 칸으로 두 줄이다. $Tail(초기화)은 늘 첫 줄 오른쪽 끝에 있다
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

# 목록 줄 안의 상태 칩(행 자료의 StatusName · StatusTone). 운영은 바탕 없는 글자라 이상한 상태만 색이 보인다. 이름이 비면 자리도 접는다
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

# 가상화 목록 표(선번장 · 전체 표): 머리와 행이 같은 열을 쓴다. 열 폭은 넓은 창 · 좁은 창 두 벌이고 폭이 0인 열은 접는다.
# Columns: @{ Header; Wide; Narrow; Align; Cell }. Cell은 XAML이고 {COL} 자리에 열 번호가 들어간다. -RowAttr: 행 Grid의 속성, -Triggers: 행 템플릿 트리거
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
    # 목록 틀의 안쪽 여백 1만큼 넓혀 행 글자가 머리 글자와 같은 x가 되게 한다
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

# 편집 모달의 아래 단추. $Accept를 주면 [$Accept] [취소], 안 주면 [닫기] 하나다. Enter는 주 단추, Esc는 취소 · 닫기.
# $OnAccept는 단추의 Tag($State)를 받아 스스로 창을 닫는다(값이 틀리면 열어 둔다)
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

# 창이 뜬 뒤 처음 칠 칸에 커서를 둔다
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

# 바꾼 뒤 공통 처리: 화면에 알리고 표를 다시 그린다
function Invoke-WtInfraLookupChange($St, [scriptblock]$Change) {
    try {
        & $Change
        if ($St.OnChanged) { & $St.OnChanged }
        Update-WtInfraLookupPane $St
        [void]$St.Input.Focus()
        return $true
    } catch { Show-WtMessage $_.Exception.Message '기준 정보' 'Warning'; return $false }
}

# 새 항목에 붙일 값: 상태는 색, 랙은 위치, 클러스터는 플랫폼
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

    # 더하기 줄: 이름을 치고 Enter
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
    # 쓰는 곳이 있으면 대신할 항목을 고르게 한다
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
# 종류마다 다섯 열: 제목과 폭. 행 자료는 C1~C5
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

# 카탈로그에 없는 모델 · 파트 · OS · SW를 이 PC에만 더한다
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
