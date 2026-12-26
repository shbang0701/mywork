# 설정·도움말의 창 내용. 타이틀바 톱니바퀴 · 물음표 버튼으로 각각 새 창에 연다.
# 짜임(디자인 7절 「갈래와 하위 탭」): 왼쪽 갈래 200 + 오른쪽 머리 · 하위 탭 줄 · 카드들. 갈래의 내용은 처음 고를 때 만든다.
# 이벤트 처리기는 $script: 변수와 보낸 요소의 Tag만 쓴다 (Shell.psm1 머리말 참고).

$ErrorActionPreference = 'Stop'

$script:appVersion = ''   # build\Build-Bundle.ps1이 묶음을 만든 날짜를 써넣는다. 비면 원본이다
$script:opacityLabel = $null
$script:opacityTimer = $null
$script:pendingOpacity = 100
$script:opacityNote = $null
$script:firstWorkSetup = $null

# ---- 창 짜임
# $Sections: @{ Name; Icon; Build = { } → @{ Right(머리 오른쪽 끝, 선택); Tabs(하위 탭 줄, 선택); Body = 요소들 } }
# 돌려주는 요소의 Tag: @{ Tabs = TabControl; Find = 찾기 칸(있을 때) }
function New-WtTabbedPage([string]$Title, [object[]]$Sections) {
    $root = [Windows.Controls.Grid]::new()
    $tabs = [Windows.Controls.TabControl]::new()
    Set-WtStyle $tabs 'Util.NavHost'
    $tabs.Tag = $Title
    $root.Tag = @{ Tabs = $tabs; Find = $null; Notice = $null }
    [Windows.Automation.AutomationProperties]::SetName($tabs, "$Title 갈래")
    foreach ($section in $Sections) {
        $item = [Windows.Controls.TabItem]::new()
        Set-WtStyle $item 'Util.NavItem'
        $item.Header = $section.Name
        $item.Resources['Util.Glyph'] = [string][char]$section.Icon
        $item.Tag = @{ Build = $section.Build; Root = $root }
        [void]$tabs.Items.Add($item)
    }
    $tabs.Add_SelectionChanged({
            param($s, $e)
            if (![object]::ReferenceEquals($s, $e.OriginalSource)) { return }
            $selected = $s.SelectedItem
            Hide-WtSettingNotice
            if (!$selected.Tag) { return }
            $build = $selected.Tag; $selected.Tag = $null
            $selected.Content = New-WtUtilityView ([string]$selected.Header) (& $build.Build $build.Root)
        })
    $tabs.SelectedIndex = 0
    [void]$root.Children.Add($tabs)
    $root
}
# 갈래 하나의 오른쪽: 머리 56 · 하위 탭 줄 · 스크롤 면. 스크롤 면이 첫 포커스 자리라 맨 위(스크롤 0)부터 보인다 (Page.TabScroll)
function New-WtUtilityView([string]$Title, $Parts) {
    $view = [Windows.Controls.DockPanel]::new()
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($view, 'Local')
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Util.Head'
    if ($Parts.Right) { $Parts.Right.VerticalAlignment = 'Center'; [Windows.Controls.DockPanel]::SetDock($Parts.Right, 'Right'); [void]$head.Children.Add($Parts.Right) }
    $name = New-WtText $Title 'T.Title'; $name.VerticalAlignment = 'Center'
    [void]$head.Children.Add($name)
    $order = 2
    foreach ($bar in $head, $Parts.Tabs) {
        if (!$bar) { continue }
        [Windows.Controls.DockPanel]::SetDock($bar, 'Top'); [Windows.Input.KeyboardNavigation]::SetTabIndex($bar, $order++); [void]$view.Children.Add($bar)
    }
    $scroll = [Windows.Controls.ScrollViewer]::new()
    Set-WtStyle $scroll 'Page.TabScroll'
    $scroll.TabIndex = 1
    [Windows.Automation.AutomationProperties]::SetName($scroll, $Title)
    $body = $Parts.Body
    if ($body -isnot [Windows.Controls.StackPanel]) {
        $body = New-WtStack; Set-WtStyle $body 'Util.Body'
        foreach ($element in @($Parts.Body)) { [void]$body.Children.Add($element) }
    }
    $scroll.Content = $body
    $view.Tag = $scroll
    [void]$view.Children.Add($scroll)
    $view
}
function Select-WtPageTab($Page, [string]$Tab) {
    if (-not $Page.Tag -or -not $Page.Tag.Tabs) { return }
    foreach ($item in $Page.Tag.Tabs.Items) {
        if ([string]$item.Header -ceq $Tab) { $Page.Tag.Tabs.SelectedItem = $item; return }
    }
}
# 하위 탭 줄: 고르면 & $OnPick '값'. 결과: @{ Root; Buttons(값 → 단추) }
function New-WtUtilityTabs([object[]]$Options, [string]$Selected, [string]$Group, [scriptblock]$OnPick) {
    $box = [Windows.Controls.Border]::new(); Set-WtStyle $box 'Util.Tabs'
    $wrap = [Windows.Controls.WrapPanel]::new(); $box.Child = $wrap
    $buttons = [ordered]@{}
    foreach ($option in $Options) {
        $button = [Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Util.Tab'
        $button.GroupName = $Group; $button.Content = $option[1]; $button.IsChecked = $option[0] -ceq $Selected
        $button.Resources['Util.Count'] = ''
        $button.Tag = @{ Value = $option[0]; OnPick = $OnPick }
        $button.Add_Click({ param($s, $e) & $s.Tag.OnPick $s.Tag.Value })
        [void]$wrap.Children.Add($button); $buttons[$option[0]] = $button
    }
    @{ Root = $box; Buttons = $buttons }
}
# 묶음 이름 줄: 이름 … 동작(Action = @{ Text; Click })
function New-WtUtilityGroup([string]$Title, $Action) {
    $head = [Windows.Controls.DockPanel]::new(); Set-WtStyle $head 'Util.Group'
    if ($Action) {
        $link = New-WtButton ([string]$Action.Text); Set-WtStyle $link 'Checklist.ActionLink'; $link.Margin = '8,0,-5,0'
        $link.Tag = $Action.Click; $link.Add_Click({ param($s, $e) & $s.Tag })
        [Windows.Automation.AutomationProperties]::SetName($link, [string]$Action.Text)
        [Windows.Controls.DockPanel]::SetDock($link, 'Right'); [void]$head.Children.Add($link)
    }
    $name = New-WtText $Title 'T.Strong'; $name.VerticalAlignment = 'Center'; [void]$head.Children.Add($name)
    $head
}
# 흰 카드 한 장에 행들을 쌓는다. 첫 설정 행은 위 선이 없다
function New-WtUtilityCard([object[]]$Rows) {
    $card = [Windows.Controls.Border]::new(); Set-WtStyle $card 'Util.Card'
    $col = New-WtStack; $card.Child = $col
    foreach ($row in $Rows) {
        if (!$col.Children.Count -and $row -is [Windows.Controls.Border] -and $row.Tag -is [Windows.Controls.TextBlock]) { Set-WtStyle $row 'Setting.RowFirst' }
        [void]$col.Children.Add($row)
    }
    $card
}

# ---- 설정
# 100%는 글자를 또렷하게 그리는 보통 창, 그 아래는 투명 창이다. 둘 사이를 오가면 다시 시작해야 적용된다
function Update-WtOpacityNote([double]$Percent) {
    $note = if (-not (Test-WtOpacityNeedsRestart $Percent)) { '' } elseif ($Percent -lt 100) { 'WorkTool을 다시 시작하면 적용됩니다.' } else { '다시 시작하면 글자가 더 또렷해집니다.' }
    $script:opacityNote.Text = $note
    $script:opacityNote.Visibility = if ($note) { 'Visible' } else { 'Collapsed' }
}

# 설정 행: 이름은 왼쪽, 값은 오른쪽 끝. 설명은 이름의 툴팁이다. Tag에 이름 요소를 둔다.
# -Setup: 첫 설정 화면의 행(라벨 옆에 값). 부모에 SetIsSharedSizeScope를 켜면 라벨 칸 폭이 맞는다
function New-WtSettingRow([string]$Label, $Control, [string]$Note, [switch]$Setup) {
    $grid = [Windows.Controls.Grid]::new()
    $labelColumn = [Windows.Controls.ColumnDefinition]::new(); $labelColumn.Width = [Windows.GridLength]::Auto
    $grid.ColumnDefinitions.Add($labelColumn); $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
    $text = New-WtText $Label $(if ($Setup) { 'Setting.Label' } else { 'Setting.Name' })
    if ($Note) { $text.ToolTip = $Note }
    [void]$grid.Children.Add($text)
    $Control.VerticalAlignment = 'Center'
    $Control.HorizontalAlignment = if ($Setup) { 'Left' } else { 'Right' }
    [Windows.Controls.Grid]::SetColumn($Control, 1)
    [void]$grid.Children.Add($Control)
    if ($Setup) { $labelColumn.SharedSizeGroup = 'WtSettingLabels'; Set-WtStyle $grid 'Setup.Row'; $grid.Tag = $text; return $grid }
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Setting.Row'
    $row.Child = $grid; $row.Tag = $text
    $row
}

# 기능이 등록한 설정 행을 묶음 이름(처음 나온 순서)마다 이름 줄 + 카드 하나로 만든다. 만들지 못한 행은 오류 한 줄
function New-WtAddonSettingGroups([object[]]$Rows) {
    $groups = [ordered]@{}
    foreach ($row in @($Rows)) {
        if (!$row) { continue }
        if ($row.Error) { $text = New-WtText "$($row.Label) 설정을 만들지 못했습니다. $($row.Error)" 'T.Error'; $text.Margin = '8,4,8,8'; $text; continue }
        $key = "g:$($row.Group)"
        if (!$groups.Contains($key)) { $groups[$key] = @{ Name = $row.Group; Action = $null; Rows = [Collections.Generic.List[object]]::new() } }
        if ($row.Action) { $groups[$key].Action = $row.Action }
        $groups[$key].Rows.Add($(if ($row.Wide) { $row.Wide } else { New-WtSettingRow $row.Label $row.Control $row.Note }))
    }
    foreach ($group in $groups.Values) {
        if ($group.Name) { New-WtUtilityGroup $group.Name $group.Action }
        New-WtUtilityCard $group.Rows.ToArray()
    }
}

# 되돌릴 수 있는 일을 한 뒤 설정 창 아래에 10초 보이는 줄. 기능이 등록한 설정(SettingRows)도 부른다. 창이 없으면 아무것도 하지 않는다
$script:settingNotice = $null
# $OnUndo는 $Value를 받는다. 모듈의 $script: 값과 안쪽 함수를 그대로 쓰도록 GetNewClosure로 감싸지 않는다
function Show-WtSettingNotice([string]$Text, [scriptblock]$OnUndo, $Value) {
    $root = $script:settingsRoot
    if (!$root) { return }
    Hide-WtSettingNotice
    $bar = [Windows.Controls.Border]::new(); Set-WtStyle $bar 'Setting.Notice'; $bar.Margin = '192,0,0,0'
    $dock = New-WtStack Horizontal 8; $dock.VerticalAlignment = 'Center'; $bar.Child = $dock
    $label = New-WtText $Text 'T.Sub'; $label.VerticalAlignment = 'Center'; [void](Add-WtChild $dock $label)
    [Windows.Automation.AutomationProperties]::SetLiveSetting($label, 'Polite')
    if ($OnUndo) {
        $undo = New-WtButton '실행 취소'; Set-WtStyle $undo 'Checklist.ActionLink'; $undo.Tag = @{ Do = $OnUndo; Value = $Value }
        $undo.Add_Click({ param($s, $e) $action = $s.Tag; Hide-WtSettingNotice; & $action.Do $action.Value })
        [void](Add-WtChild $dock $undo)
    }
    $timer = [Windows.Threading.DispatcherTimer]::new(); $timer.Interval = [TimeSpan]::FromSeconds(10)
    $timer.Add_Tick({ Hide-WtSettingNotice })
    $script:settingNotice = @{ Root = $root; Bar = $bar; Timer = $timer; Undo = $undo }
    [void]$root.Children.Add($bar); $timer.Start()
}
function Hide-WtSettingNotice {
    $notice = $script:settingNotice
    if (!$notice) { return }
    $script:settingNotice = $null
    $notice.Timer.Stop(); [void]$notice.Root.Children.Remove($notice.Bar)
}

function New-WtGeneralSection {
    # 파스텔: 이름과 견본. 색·모양은 공통 자원만 참조한다.
    $swatches = [Windows.Controls.WrapPanel]::new(); $swatches.HorizontalAlignment = 'Right'
    $current = [string](Get-WtSetting 'theme.color')
    $palettes = Get-WtPalette
    if (-not $palettes.Contains($current)) { $current = @($palettes.Keys)[0] }
    foreach ($key in $palettes.Keys) {
        $p = $palettes[$key]
        $rb = [Windows.Controls.RadioButton]::new()
        Set-WtStyle $rb 'Swatch'
        $rb.Margin = '8,2,0,2'
        $rb.GroupName = 'WtTheme'
        $rb.Tag = $key
        $rb.Content = $p.Label
        Set-WtResource $rb 'Background' ("B.Accent." + (Get-Culture).TextInfo.ToTitleCase($key))
        $rb.IsChecked = ($key -eq $current)
        $rb.Add_Checked({
            param($s, $e)
            Set-WtSetting 'theme.color' ([string]$s.Tag)
        })
        [void]$swatches.Children.Add($rb)
    }

    # 창 투명도: 끌면 바로 보이고, 손을 떼고 잠시 뒤 저장한다
    $op = New-WtStack Horizontal 12
    $slider = [Windows.Controls.Slider]::new()
    Set-WtStyle $slider 'Range'
    [Windows.Automation.AutomationProperties]::SetName($slider, '불투명도')
    $slider.Minimum = 60
    $slider.Maximum = 100
    $slider.TickFrequency = 5
    $slider.IsSnapToTickEnabled = $true
    $slider.Width = 240
    $slider.Value = [double](Get-WtSetting 'ui.opacity')
    $slider.VerticalAlignment = 'Center'
    $script:opacityLabel = New-WtPercentText ([int]$slider.Value)
    if (-not $script:opacityTimer) {
        $script:opacityTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:opacityTimer.Interval = [TimeSpan]::FromMilliseconds(500)
        $script:opacityTimer.Add_Tick({
                param($s, $e)
                $s.Stop()
                Set-WtSetting 'ui.opacity' ([int]$script:pendingOpacity)
            })
    }
    $slider.Add_ValueChanged({
            param($s, $e)
            $script:pendingOpacity = [int]$e.NewValue
            $script:opacityLabel.Text = '{0}%' -f $script:pendingOpacity
            Set-WtOpacity $script:pendingOpacity
            Update-WtOpacityNote $script:pendingOpacity
            $script:opacityTimer.Stop()
            $script:opacityTimer.Start()
        })
    [void](Add-WtChild $op $slider)
    [void](Add-WtChild $op $script:opacityLabel)
    $opCol = New-WtStack Vertical 4
    [void](Add-WtChild $opCol $op)
    $script:opacityNote = New-WtText '' 'T.Sub'; $script:opacityNote.HorizontalAlignment = 'Right'
    [void](Add-WtChild $opCol $script:opacityNote)
    Update-WtOpacityNote $slider.Value

    $seg = New-WtSegmented @(@('s', '작게'), @('m', '보통'), @('l', '크게')) ([string](Get-WtSetting 'ui.fontScale')) 'WtFont' {
        param($value) Set-WtSetting 'ui.fontScale' $value
    }
    $close = New-WtSegmented @(@('exit', '끝내기'), @('tray', '트레이로 숨기기')) $(if (Get-WtSetting 'window.closeToTray') { 'tray' } else { 'exit' }) 'WtClose' {
        param($value) Set-WtSetting 'window.closeToTray' ($value -eq 'tray')
    }
    @{ Body = @(
            (New-WtUtilityGroup '모양')
            (New-WtUtilityCard @((New-WtSettingRow '색' $swatches), (New-WtSettingRow '불투명도' $opCol '60% ~ 100%'), (New-WtSettingRow '글자 크기' $seg)))
            (New-WtUtilityGroup '창')
            (New-WtUtilityCard @(, (New-WtSettingRow '닫기 단추 (X)' $close '트레이로 숨긴 뒤 끝내려면 트레이 아이콘을 우클릭하고 종료를 누르세요.')))
        ) }
}
# 막대 옆의 값. 값이 바뀌어도 막대가 움직이지 않게 폭을 고정한다
function New-WtPercentText([int]$Value) {
    $text = New-WtText "$Value%" 'T.Strong'; $text.VerticalAlignment = 'Center'; $text.MinWidth = 40; $text.TextAlignment = 'Right'
    $text
}

# ---- 설정 → 알림: 알람 잠시 끄기 · 다시 알림 · 알람 소리 · 소리 파일 · 볼륨 (값은 core\Notice.psm1이 읽는다)
$script:noticeUi = $null        # 처리기가 쓰는 칸 묶음(처리기 안에서는 $script: 변수와 Tag만 쓴다)
$script:volumeTimer = $null
$script:pendingVolume = 70
$script:noticeHandler = $false

function New-WtNoticeSection {
    $pauseBox = New-WtStack Horizontal 8
    $snooze = [Windows.Controls.ComboBox]::new(); Set-WtStyle $snooze 'Setting.Combo'
    $current = [int](Get-WtSetting 'notice.snooze')
    $choices = @(5, 10, 15, 30)
    foreach ($m in $choices) { [void]$snooze.Items.Add("${m}분 뒤") }
    if ($choices -notcontains $current) { [void]$snooze.Items.Add("${current}분 뒤") }
    $snooze.SelectedItem = "${current}분 뒤"
    $snooze.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Set-WtSetting 'notice.snooze' ([int](([string]$s.SelectedItem) -replace '분 뒤$', '')) } })
    [Windows.Automation.AutomationProperties]::SetName($snooze, '다시 알림')

    $soundOn = [Windows.Controls.CheckBox]::new(); Set-WtStyle $soundOn 'Check'
    $soundOn.Content = '켜기'; $soundOn.IsChecked = [bool](Get-WtSetting 'notice.sound')
    $soundOn.Add_Click({ param($s, $e) Set-WtSetting 'notice.sound' ([bool]$s.IsChecked); Update-WtNoticeSoundRow })
    [Windows.Automation.AutomationProperties]::SetName($soundOn, '알람 소리 켜기')

    $file = [Windows.Controls.ComboBox]::new(); Set-WtStyle $file 'Setting.ComboWide'
    foreach ($name in @(Get-WtNoticeSounds)) { [void]$file.Items.Add([IO.Path]::GetFileNameWithoutExtension($name)) }
    $selected = [IO.Path]::GetFileNameWithoutExtension((Get-WtNoticeSoundName))
    if ($selected -and -not $file.Items.Contains($selected)) { [void]$file.Items.Add($selected) }
    $file.SelectedItem = $selected
    $file.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Set-WtSetting 'notice.soundFile' ("$($s.SelectedItem).wav") } })
    [Windows.Automation.AutomationProperties]::SetName($file, '알람 소리 파일')

    # 볼륨: 끌면 글자만 바로 바꾸고, 손을 떼고 잠시 뒤 저장한다(불투명도와 같음)
    $volumeRow = New-WtStack Horizontal 12
    $slider = [Windows.Controls.Slider]::new(); Set-WtStyle $slider 'Range'
    [Windows.Automation.AutomationProperties]::SetName($slider, '알람 볼륨')
    $slider.Minimum = 0; $slider.Maximum = 100; $slider.TickFrequency = 5; $slider.IsSnapToTickEnabled = $true
    $slider.Width = 240; $slider.VerticalAlignment = 'Center'
    $slider.Value = [double](Get-WtSetting 'notice.volume')
    $volumeText = New-WtPercentText ([int]$slider.Value)
    $preview = New-WtButton '들어 보기' -Icon 0xE768
    $preview.Add_Click({ param($s, $e) $ui = $script:noticeUi; [void](Invoke-WtNoticeSound -File ("$($ui.File.SelectedItem).wav") -Volume $ui.Volume.Value -Force) })
    if (-not $script:volumeTimer) {
        $script:volumeTimer = [Windows.Threading.DispatcherTimer]::new()
        $script:volumeTimer.Interval = [TimeSpan]::FromMilliseconds(500)
        $script:volumeTimer.Add_Tick({ param($s, $e) $s.Stop(); Set-WtSetting 'notice.volume' ([int]$script:pendingVolume) })
    }
    $slider.Add_ValueChanged({
            param($s, $e)
            $script:pendingVolume = [int]$e.NewValue
            if ($script:noticeUi) { $script:noticeUi.VolumeText.Text = '{0}%' -f $script:pendingVolume }
            $script:volumeTimer.Stop(); $script:volumeTimer.Start()
        })
    foreach ($child in $slider, $volumeText, $preview) { [void](Add-WtChild $volumeRow $child) }

    $script:noticeUi = @{ SoundOn = $soundOn; File = $file; Volume = $slider; VolumeText = $volumeText; Preview = $preview; Pause = $pauseBox }
    Update-WtNoticeSoundRow
    Update-WtNoticePauseRow
    if (-not $script:noticeHandler) {
        # 트레이 · 상태 줄 · 알람 창에서 잠시 끄거나 켜도 열린 설정 창의 줄을 맞춘다
        Register-WtSettingHandler { param($key, $value) if ($key -ceq 'notice.pausedUntil') { Update-WtNoticePauseRow } }
        $script:noticeHandler = $true
    }
    @{ Body = @(
            (New-WtUtilityCard @((New-WtSettingRow '알람 잠시 끄기' $pauseBox '끈 동안 울릴 알람은 버립니다.'), (New-WtSettingRow '다시 알림' $snooze)))
            (New-WtUtilityGroup '소리')
            (New-WtUtilityCard @((New-WtSettingRow '알람 소리' $soundOn), (New-WtSettingRow '소리 파일' $file), (New-WtSettingRow '볼륨' $volumeRow)))
        ) }
}

# 알람 소리를 끄면 소리 · 볼륨 · 들어 보기는 비활성, 이유는 툴팁
function Update-WtNoticeSoundRow {
    $ui = $script:noticeUi
    if (-not $ui) { return }
    $on = [bool]$ui.SoundOn.IsChecked
    foreach ($control in $ui.File, $ui.Volume, $ui.Preview) {
        $control.IsEnabled = $on
        $control.ToolTip = if ($on) { $null } else { '알람 소리를 켜면 바꿀 수 있습니다.' }
        [Windows.Controls.ToolTipService]::SetShowOnDisabled($control, $true)
    }
}

# 켜져 있으면 1시간 · 오늘 하루 · 다시 켤 때까지, 끈 동안은 「알람 꺼짐 ~ 15:30」 + 다시 켜기
function Update-WtNoticePauseRow {
    $ui = $script:noticeUi
    if (-not $ui) { return }
    $box = $ui.Pause
    $box.Children.Clear()
    $state = Get-WtNoticePause
    if ($state.Paused) {
        $box.Tag = [double]12
        $text = New-WtText $state.Text 'T.Body'; $text.VerticalAlignment = 'Center'
        [void](Add-WtChild $box $text)
        $resume = New-WtButton '다시 켜기'
        $resume.Add_Click({ [void](Set-WtNoticePause off) })
        [void](Add-WtChild $box $resume)
        return
    }
    $box.Tag = [double]8
    foreach ($mode in @(@('hour', '1시간'), @('today', '오늘 하루'), @('manual', '다시 켤 때까지'))) {
        $button = New-WtButton $mode[1]
        $button.Tag = $mode[0]
        $button.Add_Click({ param($s, $e) [void](Set-WtNoticePause ([string]$s.Tag)) })
        [void](Add-WtChild $box $button)
    }
}

# ---- 설정 → 기능: 켜고 끄기와 그 기능의 설정을 한곳에 둔다
# 하위 탭 이름은 등록 목록에서만 오고(코어에 기능 이름을 쓰지 않는다), 설정 행은 그 탭을 누를 때 그 기능 것만 부른다(모듈도 그때 읽는다)
$script:featureUi = $null
function New-WtFeatureSection {
    $addons = @(Get-WtAddon -All | Where-Object { -not $_.Required })
    $column = New-WtStack; Set-WtStyle $column 'Util.Body'
    $tabs = New-WtUtilityTabs (@(, @('*', '전체')) + @($addons | ForEach-Object { , @($_.Id, $_.Title) })) '*' 'WtFeature' { param($id) Show-WtFeature $id }
    $script:featureUi = @{ Addons = $addons; Host = $column; Tabs = $tabs; Selected = '*'; Checks = [ordered]@{}; All = $null; Count = $null; Rows = $null }
    Show-WtFeature '*'
    @{ Tabs = $tabs.Root; Body = $column }
}
function Get-WtDisabledFeatures { @(Get-WtSetting 'addons.disabled' | Where-Object { $_ }) }
# 등록되지 않은(빠진) 기능의 꺼짐 표시는 남긴다. 설정은 한 번만 쓴다
function Set-WtDisabledFeatures([string[]]$Ids) {
    $known = @($script:featureUi.Addons.Id)
    Set-WtSetting 'addons.disabled' @(@(Get-WtDisabledFeatures | Where-Object { $_ -notin $known }) + @($Ids | Where-Object { $_ }))
}
function New-WtFeatureCheck([string]$Text, [string]$Style, $Content) {
    $check = [Windows.Controls.CheckBox]::new(); Set-WtStyle $check $Style
    $check.Content = if ($Content) { $Content } else { $Text }
    [Windows.Automation.AutomationProperties]::SetName($check, $Text)
    $check
}
function Show-WtFeature([string]$Id) {
    $ui = $script:featureUi
    Hide-WtSettingNotice
    $ui.Tabs.Buttons[$Id].IsChecked = $true
    $ui.Selected = $Id; $ui.Host.Children.Clear(); $ui.Checks = [ordered]@{}; $ui.All = $ui.Rows = $null
    $view = $ui.Host.Parent
    if ($view -is [Windows.Controls.ScrollViewer]) { $view.ScrollToTop() }
    $off = Get-WtDisabledFeatures
    if ($Id -ceq '*') {
        $line = [Windows.Controls.DockPanel]::new()
        $ui.Count = New-WtText '' 'T.CaptionMuted'; $ui.Count.VerticalAlignment = 'Center'; [Windows.Documents.Typography]::SetNumeralAlignment($ui.Count, 'Tabular')
        [Windows.Controls.DockPanel]::SetDock($ui.Count, 'Right'); [void]$line.Children.Add($ui.Count); [void]$line.Children.Add((New-WtText '모든 기능' 'T.Strong'))
        $ui.All = New-WtFeatureCheck '모든 기능' 'Setting.FeatureFirst' $line
        $ui.All.Resources['Setting.Corner'] = [Windows.CornerRadius]::new(8, 8, 0, 0)
        # 일부만 켜져 있으면 모두 켠다. WPF가 먼저 바꾼 체크 상태 대신 저장된 값으로 정한다
        $ui.All.Add_Click({ $f = $script:featureUi; Set-WtDisabledFeatures $(if (@(Get-WtDisabledFeatures | Where-Object { $_ -in $f.Addons.Id }).Count) { @() } else { $f.Addons.Id }); Update-WtFeatureChecks })
        $rows = @($ui.All)
        foreach ($a in $ui.Addons) {
            $check = New-WtFeatureCheck $a.Title 'Setting.Feature'
            if ($a.Description) { $check.ToolTip = $a.Description }
            $check.Tag = $a.Id
            $check.Add_Click({
                    $f = $script:featureUi
                    Set-WtDisabledFeatures @($f.Checks.Values | Where-Object { -not $_.IsChecked } | ForEach-Object { [string]$_.Tag })
                    Update-WtFeatureChecks
                })
            $ui.Checks[$a.Id] = $check; $rows += $check
        }
        $rows[-1].Resources['Setting.Corner'] = if ($rows.Count -eq 1) { [Windows.CornerRadius]::new(8) } else { [Windows.CornerRadius]::new(0, 0, 8, 8) }
        [void]$ui.Host.Children.Add((New-WtUtilityCard $rows))
        Update-WtFeatureChecks
        return
    }
    $addon = @($ui.Addons | Where-Object { $_.Id -ceq $Id })[0]
    $use = New-WtFeatureCheck "$($addon.Title) 사용" 'Setting.FeatureFirst'
    $use.Resources['Setting.Corner'] = [Windows.CornerRadius]::new(8)
    $use.ToolTip = '끄면 메뉴 · 홈 · 알림에서 빠집니다. 데이터는 그대로 남습니다.'
    $use.Tag = $Id; $use.IsChecked = $Id -notin $off
    $use.Add_Click({
            param($s, $e)
            $f = $script:featureUi; $id = [string]$s.Tag
            $rest = @(Get-WtDisabledFeatures | Where-Object { $_ -in $f.Addons.Id -and $_ -cne $id })
            Set-WtDisabledFeatures $(if ($s.IsChecked) { $rest } else { $rest + $id })
            Update-WtFeatureRows
        })
    $ui.Checks[$Id] = $use
    $ui.Rows = New-WtStack
    [void]$ui.Host.Children.Add((New-WtUtilityCard @(, $use))); [void]$ui.Host.Children.Add($ui.Rows)
    Update-WtFeatureRows
}
function Update-WtFeatureChecks {
    $ui = $script:featureUi; $off = Get-WtDisabledFeatures
    foreach ($check in $ui.Checks.Values) { $check.IsChecked = [string]$check.Tag -notin $off }
    $total = $ui.Checks.Count; $on = @($ui.Checks.Values | Where-Object IsChecked).Count
    $ui.All.IsChecked = if ($on -eq $total) { $true } elseif ($on) { $null } else { $false }
    $ui.All.ToolTip = if ($on -eq $total) { '모두 끄기' } else { '모두 켜기' }
    $ui.Count.Text = if ($on -eq $total) { "${total}개 켜짐" } else { "${total}개 중 ${on}개 켜짐" }
}
# 꺼진 기능은 설정을 부르지 않고 비운다
function Update-WtFeatureRows {
    $ui = $script:featureUi
    $ui.Rows.Children.Clear()
    if ($ui.Selected -in (Get-WtDisabledFeatures)) { return }
    foreach ($element in @(New-WtAddonSettingGroups @(Get-WtAddonSettingRows -AddonId $ui.Selected))) { [void]$ui.Rows.Children.Add($element) }
}

function New-WtDataSection {
    $root = Get-WtDataRoot
    $path = New-WtText $root 'Setting.Path'; $path.ToolTip = $root
    $open = New-WtButton '폴더 열기' -Icon 0xE838
    $open.Tag = $root
    $open.Add_Click({ param($s, $e) Open-WtPath ([string]$s.Tag) })

    $legacy = Find-WtLegacyFolder
    $found = New-WtText $(if ($legacy) { $legacy } else { '찾지 못함' }) $(if ($legacy) { 'Setting.Path' } else { 'T.CaptionMuted' })
    if ($legacy) { $found.ToolTip = $legacy }
    $pick = New-WtButton '위치 고르기'
    $pick.Add_Click({
            $dlg = [Windows.Forms.FolderBrowserDialog]::new()
            $dlg.Description = '예전 WorkTool의 data 폴더를 고르세요 (memo.csv · schedule.csv · attendance.csv가 있는 폴더)'
            if ($dlg.ShowDialog() -eq [Windows.Forms.DialogResult]::OK) {
                Set-WtSetting 'legacy.path' $dlg.SelectedPath
                Select-WtPage '_settings' -Tab '데이터' -Refresh
            }
        })
    $again = New-WtButton '다시 가져오기'
    $again.IsEnabled = [bool]$legacy
    if (-not $legacy) { $again.ToolTip = '예전 데이터 위치를 먼저 고르세요.' }
    $again.Add_Click({
            $tabs = @(Get-WtAddon -All | Where-Object { $_.ImportLegacy } | ForEach-Object { $_.Title }) -join ' · '
            if (-not (Confirm-WtYesNo "예전 WorkTool 데이터로 새 버전의 데이터($tabs)를 다시 채웁니다.`n새 버전에서 쓰거나 고친 내용은 사라집니다 (지금 파일은 .bak으로 하나 남음). 계속할까요?")) { return }
            try {
                $r = Import-WtLegacyData -Force
                Reset-WtViews
                Select-WtPage '_settings' -Tab '데이터' -Refresh
                Show-WtMessage ("가져왔습니다: {0}" -f ($r.Tabs -join ', '))
            } catch { Show-WtError $_ '다시 가져오기' }
        })
    @{ Body = @(, (New-WtUtilityCard @(
                (New-WtSettingRow '데이터 폴더' (New-WtValueLine $path @($open)) '앱 폴더의 datapath.txt 첫 줄에 데이터 경로를 적으세요.')
                (New-WtSettingRow '예전 데이터 가져오기' (New-WtValueLine $found @($pick, $again)))
            ))) }
}
# 길 수 있는 글(경로) + 단추들. 폭이 모자라면 글만 말줄임한다. 기능이 등록하는 폴더 설정도 같은 모양이다
function New-WtValueLine($Text, [object[]]$Buttons) {
    $dock = [Windows.Controls.DockPanel]::new()
    for ($i = $Buttons.Count - 1; $i -ge 0; $i--) {
        $Buttons[$i].Margin = '8,0,0,0'; [Windows.Controls.DockPanel]::SetDock($Buttons[$i], 'Right'); [void]$dock.Children.Add($Buttons[$i])
    }
    $Text.VerticalAlignment = 'Center'; $Text.HorizontalAlignment = 'Right'; [void]$dock.Children.Add($Text)
    $dock
}

# 폴더 한 줄: 경로 + [바꾸기]. 기능이 등록하는 폴더 설정이 같이 쓴다. 고르면 & $OnPick '경로'
$script:pickFolder = {   # 검사가 바꿔 끼운다
    param([string]$Title, [string]$Current)
    $dialog = [Microsoft.Win32.OpenFolderDialog]::new(); $dialog.Title = $Title
    if ($Current -and [IO.Directory]::Exists($Current)) { $dialog.InitialDirectory = $Current }
    if ($dialog.ShowDialog() -eq $true) { $dialog.FolderName }
}
function New-WtFolderSetting([string]$Current, [string]$Name, [scriptblock]$OnPick) {
    $path = New-WtText $Current 'Setting.Path'; $path.ToolTip = $Current
    [Windows.Automation.AutomationProperties]::SetName($path, $Name)
    $change = New-WtButton '바꾸기'; $change.Tag = @{ Path = $path; Name = $Name; OnPick = $OnPick }
    [Windows.Automation.AutomationProperties]::SetName($change, "$Name 바꾸기")
    $change.Add_Click({
            param($s, $e)
            $t = $s.Tag; $picked = [string](& $script:pickFolder "$($t.Name) 고르기" $t.Path.Text)
            if ($picked) { & $t.OnPick $picked; $t.Path.Text = $t.Path.ToolTip = $picked }
        })
    New-WtValueLine $path @($change)
}

function New-WtHoursSection {
    $work = New-WtWorkHoursForm
    @{ Body = @($work.Root) }
}

function New-WtSettingsPage {
    $page = New-WtTabbedPage '설정' @(
        @{ Name = '일반'; Icon = 0xE9E9; Build = { New-WtGeneralSection } }
        @{ Name = '알림'; Icon = 0xEA8F; Build = { New-WtNoticeSection } }
        @{ Name = '업무시간'; Icon = 0xE823; Build = { New-WtHoursSection } }
        @{ Name = '휴무일'; Icon = 0xE8BF; Build = { New-WtHolidaySection } }
        @{ Name = '기능'; Icon = 0xE8A9; Build = { New-WtFeatureSection } }
        @{ Name = '데이터'; Icon = 0xEDA2; Build = { New-WtDataSection } })
    $script:settingsRoot = $page
    $page
}

# ---- 휴무일: 공휴일 자동 채우기 · 해마다 목록 · 더하기 · 이름 바꾸기 · 지우기 (저장은 core\Calendar.psm1)
# 일정 · 근태 탭을 꺼도 휴무일은 계산에 쓰이므로 설정 화면(코어)에 둔다. 일정 달력 우클릭으로는 회사 휴무만 넣는다(개인 휴무는 여기서).
$script:holidayUi = $null
$script:holidayKinds = [ordered]@{ public = '공휴일'; company = '회사 휴무'; personal = '개인 휴무' }

function New-WtHolidaySection {
    $auto = [Windows.Controls.CheckBox]::new(); Set-WtStyle $auto 'Check'
    $auto.Content = '자동으로 넣기'; $auto.IsChecked = [bool](Get-WtSetting 'holidays.auto')
    [Windows.Automation.AutomationProperties]::SetName($auto, '공휴일 자동으로 넣기')
    $auto.Add_Click({ param($s, $e) Set-WtSetting 'holidays.auto' ([bool]$s.IsChecked); Update-WtHolidayTable })
    $again = New-WtButton '다시 계산' -Kind Link -ToolTip '고른 해의 자동 공휴일을 계산대로 다시 넣습니다. 지운 자동 공휴일도 다시 들어옵니다.'
    $again.Add_Click({ Invoke-WtHolidayFill -Force; Update-WtHolidayTable })
    $line = New-WtStack Horizontal 8
    foreach ($child in $again, $auto) { $child.VerticalAlignment = 'Center'; [void](Add-WtChild $line $child) }
    $bar = [Windows.Controls.DockPanel]::new(); Set-WtStyle $bar 'Holiday.Bar'
    $add = New-WtButton '휴무일 추가' -Icon 0xE710; $add.Add_Click({ Show-WtHolidayDialog })
    [Windows.Controls.DockPanel]::SetDock($add, 'Right'); [void]$bar.Children.Add($add)
    $nav = New-WtStack Horizontal 4; $nav.VerticalAlignment = 'Center'
    $yearText = New-WtText '' 'Holiday.Year'
    foreach ($step in -1, 0, 1) {
        if ($step -eq 0) { [void](Add-WtChild $nav $yearText); continue }
        $tip = if ($step -lt 0) { '이전 해' } else { '다음 해' }
        $b = New-WtButton '' -Kind Icon -Icon $(if ($step -lt 0) { 0xE76B } else { 0xE76C }) -ToolTip $tip
        [Windows.Automation.AutomationProperties]::SetName($b, $tip); $b.Tag = $step
        $b.Add_Click({ param($s, $e) $script:holidayUi.Year += [int]$s.Tag; Update-WtHolidayTable })
        [void](Add-WtChild $nav $b)
    }
    [void]$bar.Children.Add($nav)
    $table = New-WtStack Vertical; Set-WtStyle $table 'Table.Simple'
    $script:holidayUi = @{ Year = [datetime]::Today.Year; YearText = $yearText; Table = $table }
    Update-WtHolidayTable
    @{ Body = @(
            (New-WtUtilityCard @(, (New-WtSettingRow '공휴일' $line '설 · 추석 · 대체공휴일을 포함합니다.')))
            (New-WtUtilityCard @($bar, $table))
        ) }
}

# 자동 공휴일 채우기. -Force는 고른 해를 계산대로 다시 맞춘다(설정을 꺼 두었어도 한다)
function Invoke-WtHolidayFill([switch]$Force) {
    try {
        $r = Update-WtAutoHolidays -Years @($script:holidayUi.Year) -Force:$Force
        if (-not $r.Success) { throw $r.Reason }
    } catch { Show-WtMessage "공휴일을 넣지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
}

# 고른 해의 표. 자동으로 넣기가 켜져 있으면 처음 보는 해도 채운다(한 번만, 지운 날은 되살리지 않음)
function Update-WtHolidayTable {
    $ui = $script:holidayUi; if (-not $ui) { return }
    $ui.YearText.Text = "$($ui.Year)년"
    if ([bool](Get-WtSetting 'holidays.auto')) { try { [void](Update-WtAutoHolidays -Years @($ui.Year)) } catch { } }
    $table = $ui.Table; $table.Children.Clear()
    $data = Get-WtHolidayData
    if ($data.Error) { [void](Add-WtChild $table (New-WtText $data.Error 'T.Error')); return }
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Table.Head'
    $head.Child = New-WtHolidayRowGrid @('날짜', '이름', '종류', '넣은 곳') 'Table.HeadText'
    [void](Add-WtChild $table $head)
    $rows = @($data.Entries | Where-Object { $_.State -in 'ok', 'readonly' -and $_.Date -and $_.Date.Year -eq $ui.Year } | Sort-Object Date, Kind)
    foreach ($entry in $rows) {
        $origin = Get-WtField $entry.Item 'origin'
        $from = if (Test-WtRecordObject $origin) { [string](Get-WtField $origin 'from') } else { '' }
        $where = switch ($from) { 'auto' { '자동' } 'paste' { '붙여 넣기' } default { '직접' } }
        $kind = if ($script:holidayKinds.Contains($entry.Kind)) { $script:holidayKinds[$entry.Kind] } else { $entry.Kind }
        $row = [Windows.Controls.Border]::new(); Set-WtStyle $row 'Table.Row'
        $row.Child = New-WtHolidayRowGrid @((Format-WtDate $entry.Date -Kind table -Year none), $entry.Name, $kind, $where) 'Table.Cell'   # 해는 표 위 해 이동 줄에 있다
        [Windows.Automation.AutomationProperties]::SetName($row, "$(Format-WtDate $entry.Date -Kind text) $($entry.Name) $kind")
        $row.Tag = $entry
        $menu = New-WtContextMenu
        foreach ($action in '이름 바꾸기', '지우기') {
            $item = [Windows.Controls.MenuItem]::new(); $item.Header = $action; $item.Tag = @{ Entry = $entry; Action = $action }
            $item.IsEnabled = $entry.State -eq 'ok'
            $item.Add_Click({ param($s, $e) if ($s.Tag.Action -eq '지우기') { Remove-WtHolidayEntry $s.Tag.Entry } else { Show-WtHolidayDialog -Entry $s.Tag.Entry } })
            [void]$menu.Items.Add($item)
        }
        $row.ContextMenu = $menu
        $row.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Delete' -and $s.Tag.State -eq 'ok') { Remove-WtHolidayEntry $s.Tag; $e.Handled = $true } elseif ($e.Key -eq 'F2' -and $s.Tag.State -eq 'ok') { Show-WtHolidayDialog -Entry $s.Tag; $e.Handled = $true } })
        [void](Add-WtChild $table $row)
    }
    if (-not $rows.Count) { [void](Add-WtChild $table (New-WtText '이 해에는 휴무일이 없습니다.' 'Table.Empty')) }
    Update-WtNavBadges
}
# 표 한 줄: 날짜 110 · 이름(나머지) · 종류 110 · 넣은 곳 90. 머리 줄과 같은 칸을 쓴다
function New-WtHolidayRowGrid([string[]]$Values, [string]$Style) {
    $grid = [Windows.Controls.Grid]::new()
    $widths = @(110, -1, 110, 90)
    for ($i = 0; $i -lt $widths.Count; $i++) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        $column.Width = if ($widths[$i] -lt 0) { [Windows.GridLength]::new(1, 'Star') } else { [Windows.GridLength]::new($widths[$i]) }
        $grid.ColumnDefinitions.Add($column)
        $text = New-WtText $Values[$i] $(if ($Style -eq 'Table.Cell' -and $i -in 2, 3) { 'Table.CellSub' } else { $Style })
        [Windows.Controls.Grid]::SetColumn($text, $i); [void]$grid.Children.Add($text)
    }
    $grid
}
function Remove-WtHolidayEntry($Entry) {
    try {
        $r = Set-WtHolidayDate (Get-WtHolidayData).Store $Entry.DateText $Entry.Kind -Enabled $false
        if (-not $r.Success) { throw $r.Reason }
    } catch { Show-WtMessage "휴무일을 지우지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtHolidayTable
}

# 휴무일 추가(날짜 ~ 끝 날짜, 이름, 종류) 또는 이름 바꾸기(-Entry). 하루 하나씩 저장한다(연휴는 날마다 한 항목)
function Show-WtHolidayDialog($Entry) {
    $dialog = New-WtModal $(if ($Entry) { '휴무일 이름 바꾸기' } else { '휴무일 추가' })
    $fields = @{}
    $today = [datetime]::Today
    $first = if ($script:holidayUi -and $script:holidayUi.Year -ne $today.Year) { [datetime]::new($script:holidayUi.Year, 1, 1) } else { $today }
    if (-not $Entry) {
        [void](Add-WtChild $dialog.Body (New-WtText '날짜' 'Setting.Label'))
        $range = New-WtStack Horizontal 8
        foreach ($key in 'From', 'To') {
            $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.Width = 140; $box.Text = ConvertTo-WtDateText $first
            [Windows.Automation.AutomationProperties]::SetName($box, $(if ($key -eq 'From') { '시작 날짜' } else { '끝 날짜' }))
            $fields[$key] = $box; [void](Add-WtChild $range $box)
            if ($key -eq 'From') { $dash = New-WtText '~' 'Schedule.RangeDash'; [void](Add-WtChild $range $dash) }
        }
        [void](Add-WtChild $dialog.Body $range)
    }
    [void](Add-WtChild $dialog.Body (New-WtText '이름' 'Setting.Label'))
    $name = [Windows.Controls.TextBox]::new(); Set-WtStyle $name 'Input'; $name.Text = if ($Entry) { $Entry.Name } else { '회사 휴무' }
    [Windows.Automation.AutomationProperties]::SetName($name, '이름'); $fields.Name = $name
    [void](Add-WtChild $dialog.Body $name)
    if (-not $Entry) {
        [void](Add-WtChild $dialog.Body (New-WtText '종류' 'Setting.Label'))
        $kind = [Windows.Controls.ComboBox]::new(); Set-WtStyle $kind 'Combo'
        foreach ($k in $script:holidayKinds.Keys) { [void]$kind.Items.Add($script:holidayKinds[$k]) }
        $kind.SelectedIndex = 1; [Windows.Automation.AutomationProperties]::SetName($kind, '종류'); $fields.Kind = $kind
        [void](Add-WtChild $dialog.Body $kind)
    }
    $ok = New-WtButton $(if ($Entry) { '바꾸기' } else { '추가' }) -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Fields = $fields; Entry = $Entry; Error = $dialog.Error }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({
        param($s, $e)
        $w = $s.Tag
        $reason = Save-WtHolidayDialog $w.Tag.Fields $w.Tag.Entry
        if ($reason) { $w.Tag.Error.Text = $reason; $w.Tag.Error.Visibility = 'Visible' } else { $w.DialogResult = $true }
    })
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) $f = $s.Tag.Fields; $target = if ($f.From) { $f.From } else { $f.Name }; [void]$target.Focus(); $target.SelectAll() })
    if ($dialog.Window.ShowDialog() -eq $true) { Update-WtHolidayTable }
}
# 대화상자 값 저장. 틀리면 이유를 돌려준다(저장 안 함)
function Save-WtHolidayDialog($Fields, $Entry) {
    $name = $Fields.Name.Text.Trim()
    if (-not $name) { return '이름을 입력하세요.' }
    try {
        if ($Entry) {
            $r = Set-WtHolidayDate (Get-WtHolidayData).Store $Entry.DateText $Entry.Kind -Name $name -Note $Entry.Note
            if (-not $r.Success) { return $r.Reason }
            return ''
        }
        $from = ConvertFrom-WtDateText $Fields.From.Text.Trim(); $to = ConvertFrom-WtDateText $Fields.To.Text.Trim()
        if (-not $from) { return '시작 날짜를 확인하세요. 예: 2026-12-31' }
        if (-not $to -or $to -lt $from) { return '끝 날짜를 확인하세요. 시작 날짜와 같거나 뒤여야 합니다.' }
        if (($to - $from).Days -gt 30) { return '한 번에 31일까지 넣을 수 있습니다.' }
        $kind = @($script:holidayKinds.Keys)[$Fields.Kind.SelectedIndex]
        $store = (Get-WtHolidayData).Store
        for ($d = $from; $d -le $to; $d = $d.AddDays(1)) {
            $r = Set-WtHolidayDate $store (ConvertTo-WtDateText $d) $kind -Name $name
            if (-not $r.Success) { return $r.Reason }
            $store = $r.Store
        }
        if ($script:holidayUi) { $script:holidayUi.Year = $from.Year }
        ''
    } catch { $_.Exception.Message }
}

# ---- 업무시간: 첫 설정과 일반 설정이 같은 입력 · 검사를 사용한다.
# 시각 칸은 0900 · 9:00 · 9도 09:00으로 읽는다(core\Records ConvertFrom-WtTimeInput, 일정 · 근태 폼과 같음). 못 읽는 글은 그대로 넘겨 칸 아래 오류
function Get-WtWorkFormHours($Form) {
    $hours = @{ 'work.days' = @($Form.Days | Where-Object IsChecked | ForEach-Object { [int]$_.Tag.Day }) }
    foreach ($k in $Form.Boxes.Keys) {
        $text = $Form.Boxes[$k].Text; $time = ConvertFrom-WtTimeInput $text
        $hours[$k] = if ($null -ne $time) { $time } else { $text }
    }
    $hours
}

function Update-WtWorkForm($Form, [switch]$Save) {
    if ($Form.Loading) { return $false }
    $hours = Get-WtWorkFormHours $Form
    $errors = Get-WtWorkHoursErrors $hours
    foreach ($k in $Form.Errors.Keys) {
        $message = if ($errors.Contains($k)) { [string]$errors[$k] } else { '' }
        $Form.Errors[$k].Text = $message
        $Form.Errors[$k].Visibility = if ($message) { 'Visible' } else { 'Collapsed' }
        if ($Form.Boxes.ContainsKey($k)) {
            $box = $Form.Boxes[$k]
            $binding = $box.GetBindingExpression([Windows.FrameworkElement]::DataContextProperty)
            if ($message) {
                $errorInfo = [Windows.Controls.ValidationError]::new([Windows.Controls.ExceptionValidationRule]::new(), $binding, $message, $null)
                [Windows.Controls.Validation]::MarkInvalid($binding, $errorInfo)
            } else { [Windows.Controls.Validation]::ClearInvalid($binding) }
        }
    }
    Update-WtHalfDayHint $Form $hours $errors
    if ($errors.Count) { return $false }
    if ($Save) { Set-WtWorkHours $hours -From $Form.From }
    $true
}

# 반차 나누는 시각 옆 안내: 지금 값으로 계산한 오전 · 오후 반차 시간대(비우면 자동). 틀린 칸이 있으면 비운다
function Update-WtHalfDayHint($Form, [hashtable]$Hours, $Errors) {
    if (-not $Form.HalfHint) { return }
    if (@($Errors.Keys | Where-Object { $_ -cne 'work.days' }).Count) { $Form.HalfHint.Text = ''; return }
    $split = Get-WtHalfDaySplit $Hours
    $auto = if ($Hours['work.halfDay']) { '' } else { ' (자동)' }
    $Form.HalfHint.Text = "오전 반차 $($Hours['work.start']) ~ $split · 오후 반차 $split ~ $($Hours['work.end'])$auto"
}

function Reset-WtWorkForm($Form) {
    $Form.Loading = $true
    try {
        $hours = if ($Form.FirstSetup) { Get-WtWorkHours -Defaults } else { Get-WtWorkHours -From $Form.From }
        if ($null -eq $hours) { $Form.From = ''; $hours = Get-WtWorkHours -From '' }
        foreach ($cb in $Form.Days) { $cb.IsChecked = $hours['work.days'] -contains $cb.Tag.Day }
        foreach ($k in $Form.Boxes.Keys) { $Form.Boxes[$k].Text = $hours[$k] }
    } finally { $Form.Loading = $false }
    [void](Update-WtWorkForm $Form)
}

# ---- 업무시간 기간(설계 15.1): 적용 기간 고르기 · 새 기간 · 기간 지우기
# 기간 목록 @{ From; Label }. 「처음부터」 다음에 적용 시작일 순. 끝 날짜는 다음 기간 앞날, 오늘 적용되는 기간에 「 · 지금」
function Get-WtWorkPeriodChoices {
    $periods = @(Get-WtWorkPeriods)
    $current = [string](Get-WtWorkHours)['work.from']
    $froms = @('') + @($periods | ForEach-Object { $_.From })
    for ($i = 0; $i -lt $froms.Count; $i++) {
        $label = if ($froms[$i]) { "$($froms[$i])부터" } else { '처음부터' }
        if ($i + 1 -lt $froms.Count) { $label += ' ~ ' + (ConvertTo-WtDateText (ConvertFrom-WtDateText $froms[$i + 1]).AddDays(-1)) }
        if ($froms[$i] -ceq $current) { $label += ' · 지금' }
        [pscustomobject]@{ From = $froms[$i]; Label = $label }
    }
}

# 기간 고르기 칸을 다시 채우고 From 기간을 고른다(없으면 오늘 적용되는 기간)
function Update-WtWorkPeriodPicker($Form, [string]$From) {
    if (-not $Form.Periods) { return }
    $choices = @(Get-WtWorkPeriodChoices)
    if ($From -cnotin @($choices | ForEach-Object { $_.From })) { $From = [string](Get-WtWorkHours)['work.from'] }
    $Form.Loading = $true
    try {
        $Form.Periods.Items.Clear(); $Form.PeriodFroms = @($choices | ForEach-Object { $_.From })
        foreach ($c in $choices) { [void]$Form.Periods.Items.Add($c.Label) }
        $Form.Periods.SelectedIndex = [array]::IndexOf($Form.PeriodFroms, $From)
    } finally { $Form.Loading = $false }
    $Form.From = $From
    $Form.RemovePeriod.Visibility = if ($From) { 'Visible' } else { 'Collapsed' }
    Reset-WtWorkForm $Form
}

# 새 기간: 적용 시작일을 받아 그날 규칙을 복사해 더하고, 그 기간을 고른다
function Show-WtWorkPeriodDialog($Form) {
    $dialog = New-WtModal '새 업무시간 기간'
    [void](Add-WtChild $dialog.Body (New-WtText '적용 시작일' 'Setting.Label'))
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.Width = 160; $box.HorizontalAlignment = 'Left'
    $box.Text = ConvertTo-WtDateText ([datetime]::Today); [Windows.Automation.AutomationProperties]::SetName($box, '적용 시작일')
    [void](Add-WtChild $dialog.Body $box)
    [void](Add-WtChild $dialog.Body (New-WtText '그날부터 새 규칙을 씁니다. 처음 값은 그날 쓰던 규칙을 복사하니 아래에서 고치세요.' 'T.Sub'))
    $ok = New-WtButton '추가' -Kind Primary; $ok.IsDefault = $true
    $cancel = New-WtButton '취소'; $cancel.IsCancel = $true
    $dialog.Window.Tag = @{ Box = $box; Error = $dialog.Error; From = '' }
    $ok.Tag = $dialog.Window
    $ok.Add_Click({
        param($s, $e)
        $w = $s.Tag; $from = $w.Tag.Box.Text.Trim()
        try { Add-WtWorkPeriod $from; $w.Tag.From = $from; $w.DialogResult = $true }
        catch { $w.Tag.Error.Text = $_.Exception.Message; $w.Tag.Error.Visibility = 'Visible' }
    })
    [void](Add-WtChild $dialog.Buttons $ok); [void](Add-WtChild $dialog.Buttons $cancel)
    $dialog.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Box.Focus(); $s.Tag.Box.SelectAll() })
    if ($dialog.Window.ShowDialog() -eq $true) { Update-WtWorkPeriodPicker $Form $dialog.Window.Tag.From }
}

# 고른 기간을 지운다(묻고 나서). 그 기간의 날은 앞 기간 규칙을 따른다
function Remove-WtWorkPeriodChoice($Form) {
    if (-not $Form.From) { return }
    if (-not (Confirm-WtYesNo "$(Format-WtDate $Form.From -Kind text -Year auto)부터의 업무시간 기간을 지울까요?`n그 기간의 날은 앞 기간의 규칙으로 계산합니다.")) { return }
    try { Remove-WtWorkPeriod $Form.From } catch { Show-WtMessage "기간을 지우지 못했습니다. $($_.Exception.Message)" 'WorkTool' 'Warning' }
    Update-WtWorkPeriodPicker $Form ''
}

# 설정 창과 첫 설정 화면이 같은 칸을 쓴다. 설정 창은 카드(적용 기간 · 일하는 시간), 첫 설정은 카드 한 장 안의 짧은 행이다
function New-WtWorkHoursForm([switch]$FirstSetup) {
    $col = New-WtStack Vertical
    $form = @{ Root = $col; Boxes = @{}; Errors = @{}; Days = @(); FirstSetup = [bool]$FirstSetup; Loading = $true; Start = $null
        From = ''; Periods = $null; PeriodFroms = @(); RemovePeriod = $null; HalfHint = $null }
    if ($FirstSetup) { [Windows.Controls.Grid]::SetIsSharedSizeScope($col, $true) } else {
        Set-WtStyle $col 'Util.Body'
        # 적용 기간: 고른 기간의 규칙을 아래에서 고친다. 새 기간은 적용 시작일을 받는다(설계 15.1)
        $periodRow = New-WtStack Horizontal 8
        $picker = [Windows.Controls.ComboBox]::new(); Set-WtStyle $picker 'Combo'; $picker.Width = 240; $picker.Tag = $form
        [Windows.Automation.AutomationProperties]::SetName($picker, '적용 기간')
        [Windows.Automation.AutomationProperties]::SetAutomationId($picker, 'Settings-WorkPeriod')
        $picker.Add_SelectionChanged({
                param($s, $e)
                $f = $s.Tag
                if ($f.Loading -or $s.SelectedIndex -lt 0) { return }
                $f.From = $f.PeriodFroms[$s.SelectedIndex]
                $f.RemovePeriod.Visibility = if ($f.From) { 'Visible' } else { 'Collapsed' }
                Reset-WtWorkForm $f
            })
        $add = New-WtButton '새 기간'; $add.Tag = $form; $add.Add_Click({ param($s, $e) Show-WtWorkPeriodDialog $s.Tag })
        $remove = New-WtButton '기간 지우기' -Kind Danger; $remove.Tag = $form; $remove.Add_Click({ param($s, $e) Remove-WtWorkPeriodChoice $s.Tag })
        $form.Periods = $picker; $form.RemovePeriod = $remove
        foreach ($c in $picker, $add, $remove) { [void](Add-WtChild $periodRow $c) }
        [void]$col.Children.Add((New-WtUtilityCard @(, (New-WtSettingRow '적용 기간' $periodRow))))
    }
    $rows = [Collections.Generic.List[object]]::new()
    $daysRow = New-WtStack Horizontal
    $dayNames = @('월', '화', '수', '목', '금', '토', '일')
    for ($n = 1; $n -le 7; $n++) {
        $cb = [Windows.Controls.CheckBox]::new(); Set-WtStyle $cb 'Setting.Day'
        $cb.Content = $dayNames[$n - 1]; $cb.ToolTip = "$($dayNames[$n - 1])요일"
        if ($n -eq 1) { $cb.Margin = '0' }
        [Windows.Automation.AutomationProperties]::SetName($cb, "$($dayNames[$n - 1])요일 근무")
        $cb.Tag = @{ Form = $form; Day = $n }
        $cb.Add_Click({ param($s, $e) [void](Update-WtWorkForm $s.Tag.Form -Save:(-not $s.Tag.Form.FirstSetup)) })
        $form.Days += $cb
        [void]$daysRow.Children.Add($cb)
    }
    $rows.Add(@('요일', (Add-WtWorkErrors $form $daysRow @('work.days'))))
    foreach ($pair in @(@('업무', 'work.start', '시작 시각', 'work.end', '끝 시각'), @('점심', 'work.lunchStart', '점심 시작 시각', 'work.lunchEnd', '점심 끝 시각'))) {
        $line = New-WtStack Horizontal 8
        [void](Add-WtChild $line (New-WtWorkTimeBox $form $pair[1] $pair[2]))
        $dash = New-WtText '~' 'Schedule.RangeDash'; [void](Add-WtChild $line $dash)
        [void](Add-WtChild $line (New-WtWorkTimeBox $form $pair[3] $pair[4]))
        $rows.Add(@($pair[0], (Add-WtWorkErrors $form $line @($pair[1], $pair[3]))))
    }
    # 반차 나누는 시각은 설정 창에만(첫 설정은 짧게 둔다). 비우면 자동이고, 옆에 지금 값으로 계산한 시간대를 보인다
    if (-not $FirstSetup) {
        $line = New-WtStack Horizontal 12
        $form.HalfHint = New-WtText '' 'T.CaptionMuted'; $form.HalfHint.VerticalAlignment = 'Center'
        [void](Add-WtChild $line $form.HalfHint); [void](Add-WtChild $line (New-WtWorkTimeBox $form 'work.halfDay' '반차 나누는 시각'))
        $rows.Add(@('반차 나누는 시각', (Add-WtWorkErrors $form $line @('work.halfDay'))))
        [void]$col.Children.Add((New-WtUtilityGroup '일하는 시간'))
        [void]$col.Children.Add((New-WtUtilityCard @($rows | ForEach-Object { New-WtSettingRow $_[0] $_[1] })))
    } else {
        foreach ($row in $rows) { [void]$col.Children.Add((New-WtSettingRow $row[0] $row[1] -Setup)) }
        $start = New-WtButton '시작' -Kind Primary
        $start.HorizontalAlignment = 'Left'
        $start.Margin = [Windows.Thickness]::new(0, 12, 0, 0)
        $start.Tag = $form
        $start.Add_Click({ param($s, $e) if (Update-WtWorkForm $s.Tag -Save) { [void](Close-WtFirstWorkSetup) } })
        $form.Start = $start
        [void]$col.Children.Add($start)
    }
    $col.Tag = $form
    # 다시 보일 때 기간 목록도 새로 읽는다(다른 곳에서 기간이 바뀌었을 수 있다)
    $col.Add_Loaded({ param($s, $e) if ($s.Tag.Periods) { Update-WtWorkPeriodPicker $s.Tag $s.Tag.From } else { Reset-WtWorkForm $s.Tag } })
    if ($form.Periods) { Update-WtWorkPeriodPicker $form '' } else { Reset-WtWorkForm $form }
    $form
}
function New-WtWorkTimeBox($Form, [string]$Key, [string]$Name) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Setting.Time'
    [Windows.Automation.AutomationProperties]::SetName($box, $Name)
    $box.Tag = $Form
    # 별도 바인딩에 오류를 연결한다. Text를 직접 바꾸는 UIA 입력도 바인딩을 끊지 않는다.
    $binding = [Windows.Data.Binding]::new()
    $binding.Source = [pscustomobject]@{ Field = $Key }
    [void]$box.SetBinding([Windows.FrameworkElement]::DataContextProperty, $binding)
    $box.Add_TextChanged({ param($s, $e) [void](Update-WtWorkForm $s.Tag) })
    Register-WtTimeInput $box   # 떠날 때 0900 → 09:00 (아래 저장보다 먼저)
    $box.Add_LostKeyboardFocus({ param($s, $e) if (-not $s.Tag.FirstSetup) { [void](Update-WtWorkForm $s.Tag -Save) } })
    $box.Add_KeyDown({
            param($s, $e)
            if ($e.Key -eq 'Return' -and -not $s.Tag.FirstSetup) { Update-WtTimeInput $s; [void](Update-WtWorkForm $s.Tag -Save); $e.Handled = $true }
        })
    $Form.Boxes[$Key] = $box
    $box
}
# 칸(들) 아래의 오류 줄. 설정 창에서는 값처럼 오른쪽 끝에 맞춘다
function Add-WtWorkErrors($Form, $Control, [string[]]$Keys) {
    $group = New-WtStack Vertical 4
    if (-not $Form.FirstSetup) { $Control.HorizontalAlignment = 'Right' }
    [void](Add-WtChild $group $Control)
    foreach ($key in $Keys) {
        $text = New-WtText '' 'T.Error'; $text.Visibility = 'Collapsed'
        if (-not $Form.FirstSetup) { $text.HorizontalAlignment = 'Right' }
        [Windows.Automation.AutomationProperties]::SetLiveSetting($text, 'Polite')
        $Form.Errors[$key] = $text
        [void](Add-WtChild $group $text)
    }
    $group
}

# 창 안의 본문을 덮는다. 제목 줄은 남기며 메뉴 · 단축키로 설정을 건너뛰지 못한다.
function Show-WtFirstWorkSetup($Window, [string]$HomePage) {
    if ($script:firstWorkSetup -or -not (Test-WtWorkSetupRequired)) { return }
    $page = New-WtPage
    # 다른 화면과 같이 파스텔 바탕 위의 흰 카드 한 장에 담는다
    $card = New-WtCard
    Set-WtStyle $card 'Setup.Card'
    $page.Root.Content = $card
    $card.Child = $page.Panel
    $close = New-WtButton -Kind Icon -Icon 0xE711 -ToolTip '닫기 (Esc)'
    [Windows.Automation.AutomationProperties]::SetName($close, '업무시간 닫기')
    $close.Add_Click({ [void](Close-WtFirstWorkSetup -UseDefaults) })
    $heading = New-WtPageHeader '업무시간' -Right $close
    $heading.Margin = [Windows.Thickness]::new(0, 0, 0, 16)
    [void](Add-WtChild $page.Panel $heading)
    $form = New-WtWorkHoursForm -FirstSetup
    [void](Add-WtChild $page.Panel $form.Root)
    $overlay = [Windows.Controls.Border]::new()
    Set-WtResource $overlay Background 'B.Bg.Canvas'
    $overlay.Child = $page.Root
    [Windows.Controls.Grid]::SetRow($overlay, 1)
    $grid = $Window.Content.Child
    $actions = @(foreach ($name in 'CaptureButton','HelpButton','SettingsButton') {
        $button = $Window.FindName($name)
        if ($button) { @{ Button = $button; Enabled = $button.IsEnabled }; $button.IsEnabled = $false }
    })
    $script:firstWorkSetup = @{ Window = $Window; Grid = $grid; Overlay = $overlay; Form = $form; Home = $HomePage; Actions = $actions }
    [void]$grid.Children.Add($overlay)
    [Windows.Input.KeyboardNavigation]::SetTabNavigation($overlay, 'Cycle')
    [void]$form.Boxes['work.start'].Focus()
}

# 닫기 · Esc는 편집 중인 값 대신 기본값을 저장한다. 셸의 X도 같은 통로를 사용한다.
function Close-WtFirstWorkSetup([switch]$UseDefaults) {
    if (-not $script:firstWorkSetup) { return $false }
    if ($UseDefaults) {
        Set-WtWorkHours (Get-WtWorkHours -Defaults)
    }
    $setup = $script:firstWorkSetup
    [void]$setup.Grid.Children.Remove($setup.Overlay)
    foreach ($action in $setup.Actions) { $action.Button.IsEnabled = $action.Enabled }
    $script:firstWorkSetup = $null
    Select-WtPage $setup.Home
    $true
}

function Invoke-WtWorkSetupKey($Event) {
    if (-not $script:firstWorkSetup) { return $false }
    if ($Event.Key -eq 'Escape') { [void](Close-WtFirstWorkSetup -UseDefaults); $Event.Handled = $true; return $true }
    # 첫 설정 중에는 셸의 화면 전환 단축키만 막는다. 입력칸의 Ctrl+A · C · V는 유지한다.
    $ctrl = [Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Control
    if ($Event.Key -in 'F1', 'F11' -or ($ctrl -and ($Event.Key -in 'B', 'OemComma' -or ($Event.Key -ge 'D1' -and $Event.Key -le 'D9')))) {
        $Event.Handled = $true
        return $true
    }
    $false
}

# ---- 도움말
# 키 글 하나를 키캡으로: 「Ctrl + F / F3」 → [Ctrl][F] 또는 [F3]. 탭이 등록한 글의 표기(Ctrl+S · 「 · 」로 나눈 키)도 같은 모양으로 읽는다
function New-WtKeyCaps([string]$Keys) {
    $wrap = [Windows.Controls.WrapPanel]::new(); $wrap.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($wrap, $Keys)
    $first = $true
    foreach ($one in [regex]::Split($Keys, ' (?:/|·) ')) {
        if (-not $first) { [void]$wrap.Children.Add((New-WtText '또는' 'Key.Or')) }
        $first = $false
        foreach ($part in (Split-WtKeyText $one)) {
            if ($part -in '~', '→') { $text = New-WtText $part 'Key.Or'; $text.Margin = '0,0,4,0'; [void]$wrap.Children.Add($text); continue }
            $cap = [Windows.Controls.Border]::new(); Set-WtStyle $cap 'Key.Cap'
            $cap.Child = New-WtText $(if ($part -ceq ',') { ', 쉼표' } else { $part }) 'Key.Text'
            [void]$wrap.Children.Add($cap)
        }
    }
    $wrap
}
function Split-WtKeyText([string]$Text) {
    foreach ($part in [regex]::Split($Text.Trim(), ' \+ ')) {
        if ($part -match '^(.+) ~ (.+)$') { $Matches[1]; '~'; $Matches[2]; continue }
        if ($part -match '^\S.* → \S') { $n = 0; foreach ($step in $part -split ' → ') { if ($n++) { '→' }; $step }; continue }
        while ($part -match '^(Ctrl|Alt|Shift)\+(.+)$') { $Matches[1]; $part = $Matches[2] }
        $part
    }
}

# 탭이 등록한 단축키를 주제(처음 나온 순서)별로 모은다. 불러오지 않은 탭은 이때 불러온다. 실패한 탭은 Error
function Get-WtShortcutGroup($Addon) {
    try { $shortcuts = @(Get-WtAddonShortcuts $Addon) } catch { return [pscustomobject]@{ Id = $Addon.Id; Title = [string]$Addon.Title; Rows = @(); Error = $_.Exception.Message } }
    $rows = @(foreach ($s in $shortcuts) {
            if (@($s).Count -lt 2) { continue }
            [pscustomobject]@{ Key = [string]$s[0]; What = [string]$s[1]; Topic = $(if (@($s).Count -gt 2) { [string]$s[2] } else { '' }) }
        })
    $topics = [Collections.Generic.List[string]]::new()
    foreach ($r in $rows) { if (-not $topics.Contains($r.Topic)) { $topics.Add($r.Topic) } }
    [pscustomobject]@{ Id = $Addon.Id; Title = [string]$Addon.Title; Error = ''; Rows = @(foreach ($t in $topics) { $rows | Where-Object { $_.Topic -ceq $t } }) }
}

$script:keyUi = $null
$script:commonTab = '공통 · 전역'
function New-WtKeySection($Root) {
    # 하위 탭: 아직 불러오지 않은 탭은 이름만 두고, 불러온 탭은 단축키가 있을 때만 둔다
    $addons = @(Get-WtAddon | Where-Object {
        $_.Lazy -or $_.Shortcuts.Count -or @(Get-WtPart -Parent $_.Id | Where-Object { $_.Lazy -or $_.Shortcuts.Count }).Count
    })
    $body = New-WtStack; Set-WtStyle $body 'Util.Body'
    $tabs = New-WtUtilityTabs (@(, @('*', $script:commonTab)) + @($addons | ForEach-Object { , @($_.Id, $_.Title) })) '*' 'WtHelpKeys' { param($id) $script:keyUi.Selected = $id; $script:keyUi.Search.Clear(); Update-WtKeyList -Top }
    $search = New-WtSearchBox '키 · 하는 일 찾기'
    $search.Root.Width = 280
    $search.Box.ToolTip = '모든 탭에서 찾습니다. (Ctrl+F)'
    [Windows.Automation.AutomationProperties]::SetName($search.Box, '단축키 찾기')
    $timer = New-WtPollTimer { $script:keyUi.Timer.Stop(); Update-WtKeyList -Top }
    $timer.Interval = [TimeSpan]::FromMilliseconds(120)
    $script:keyUi = @{ Addons = $addons; Body = $body; Tabs = $tabs; Search = $search.Box; Selected = '*'; Groups = @{}; Timer = $timer }
    $search.Box.Add_TextChanged({ $script:keyUi.Timer.Stop(); $script:keyUi.Timer.Start() })
    $search.Box.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Escape' -and $s.Text) { $s.Clear(); $script:keyUi.Timer.Stop(); Update-WtKeyList; $e.Handled = $true } })
    $Root.Tag.Find = $search.Box
    Update-WtKeyList
    @{ Right = $search.Root; Tabs = $tabs.Root; Body = $body }
}
# 공통 · 전역 줄. 전역 키는 Windows 바로 가기에 사용자가 다는 것이라 만드는 법으로 이어 준다
function Get-WtCommonKeyGroups {
    $capture = Get-WtQuickCapture
    $global = @(, @('Ctrl + Alt + W', 'WorkTool 열기 · 숨기기'))
    if ($capture -and $capture.QuickCapture.Key) { $global += , @($capture.QuickCapture.Key, $capture.QuickCapture.Name) }
    $common = @()
    if ($capture) { $common += , @('Ctrl + Shift + M', $capture.QuickCapture.Name) }
    $common += @('Ctrl + 1 ~ 9', '메뉴 순서대로 화면 이동'), @('Ctrl + Shift + B', '사이드바 접기 · 펼치기'), @('F1', '도움말'), @('Ctrl + ,', '설정'), @('F11', '전체 화면 (Esc로 나가기)')
    @{ Title = '전역 바로 가기 키'; Icon = 0xE774; Badge = '다른 앱에서도'; On = $true; Link = $true; Word = '전역'; Rows = @($global | ForEach-Object { [pscustomobject]@{ Key = $_[0]; What = $_[1]; Topic = '' } }) }
    @{ Title = '앱 공통'; Icon = 0xE737; Badge = 'WorkTool 창에서'; Word = '공통'; Rows = @($common | ForEach-Object { [pscustomobject]@{ Key = $_[0]; What = $_[1]; Topic = '' } }) }
}
function Test-WtKeyHit($Row, [string]$Word, [string]$Query) {
    if (-not $Query) { return $true }
    "$($Row.Key) $($Row.Key.Replace(' ', '')) $($Row.What) $($Row.Topic) $Word".Contains($Query, [StringComparison]::OrdinalIgnoreCase)
}
function Update-WtKeyList([switch]$Top) {
    $ui = $script:keyUi; $query = $ui.Search.Text.Trim()
    $ui.Body.Children.Clear()
    if ($Top -and $ui.Body.Parent -is [Windows.Controls.ScrollViewer]) { $ui.Body.Parent.ScrollToTop() }
    $counts = @{ '*' = 0 }
    if ($query -or $ui.Selected -ceq '*') {
        foreach ($group in (Get-WtCommonKeyGroups)) {
            $rows = @($group.Rows | Where-Object { Test-WtKeyHit $_ $group.Word $query }); $counts['*'] += $rows.Count
            if ($rows.Count) { [void]$ui.Body.Children.Add((New-WtKeyCard $group.Title $rows $query $group)) }
        }
    }
    foreach ($addon in $ui.Addons) {
        if (-not $query -and $ui.Selected -cne $addon.Id) { continue }
        if (-not $ui.Groups.ContainsKey($addon.Id)) { $ui.Groups[$addon.Id] = Get-WtShortcutGroup $addon }
        $group = $ui.Groups[$addon.Id]; $counts[$addon.Id] = 0
        if ($group.Error) { $card = New-WtUtilityCard @(); [void]$card.Child.Children.Add((New-WtKeyNote "$($group.Title) 단축키를 읽지 못했습니다. $($group.Error)")); [void]$ui.Body.Children.Add($card); continue }
        $rows = @($group.Rows | Where-Object { Test-WtKeyHit $_ $group.Title $query }); $counts[$addon.Id] = $rows.Count
        foreach ($topic in @($rows | ForEach-Object Topic | Select-Object -Unique)) {
            $title = if ($query) { $group.Title + $(if ($topic) { " › $topic" }) } elseif ($topic) { $topic } else { $group.Title }
            [void]$ui.Body.Children.Add((New-WtKeyCard $title @($rows | Where-Object { $_.Topic -ceq $topic }) $query))
        }
    }
    if (-not $ui.Body.Children.Count) {
        $card = New-WtUtilityCard @(); [void]$card.Child.Children.Add((New-WtKeyNote $(if ($query) { '찾은 단축키가 없습니다.' } else { '단축키가 없습니다.' }))); [void]$ui.Body.Children.Add($card)
    }
    foreach ($id in $ui.Tabs.Buttons.Keys) {
        $button = $ui.Tabs.Buttons[$id]
        $button.IsChecked = -not $query -and $id -ceq $ui.Selected
        $button.Resources['Util.Count'] = if ($query) { [string]$counts[$id] } else { '' }
        $button.IsEnabled = -not $query -or $counts[$id] -gt 0
    }
}
function New-WtKeyNote([string]$Text) { $note = New-WtText $Text 'T.Sub'; $note.Margin = '20,24'; $note }
# 카드 머리: 아이콘 · 이름 · 배지 … 만드는 법
function New-WtUtilityCardHead([string]$Title, $Look) {
    $head = [Windows.Controls.Border]::new(); Set-WtStyle $head 'Util.CardHead'
    $dock = [Windows.Controls.DockPanel]::new(); $head.Child = $dock
    if ($Look.Link) {
        $link = New-WtButton '만드는 법'; Set-WtStyle $link 'Checklist.ActionLink'; $link.Add_Click({ Select-WtPageTab $script:helpRoot '정보' })
        [Windows.Controls.DockPanel]::SetDock($link, 'Right'); [void]$dock.Children.Add($link)
    }
    $line = New-WtStack Horizontal 8; $line.VerticalAlignment = 'Center'
    if ($Look.Icon) { $icon = New-WtIcon $Look.Icon; Set-WtStyle $icon 'T.NavIcon'; [void](Add-WtChild $line $icon) }
    $name = New-WtText $Title 'T.Strong'; $name.VerticalAlignment = 'Center'; [void](Add-WtChild $line $name)
    if ($Look.Badge) {
        $badge = [Windows.Controls.Border]::new(); Set-WtStyle $badge $(if ($Look.On) { 'Util.Badge.On' } else { 'Util.Badge' })
        $label = New-WtText $Look.Badge 'T.Sub'; $label.VerticalAlignment = 'Center'; if ($Look.On) { Set-WtResource $label Foreground 'B.Text.Primary' }
        $badge.Child = $label; [void]$line.Children.Add($badge)
    }
    [void]$dock.Children.Add($line)
    $head
}
function New-WtKeyCard([string]$Title, [object[]]$Rows, [string]$Query, $Look) {
    $card = New-WtUtilityCard @((New-WtUtilityCardHead $Title $Look))
    $first = $true
    foreach ($r in $Rows) {
        $row = [Windows.Controls.Border]::new(); Set-WtStyle $row $(if ($first) { 'Key.RowFirst' } else { 'Key.Row' }); $first = $false
        $grid = [Windows.Controls.Grid]::new()
        $keys = [Windows.Controls.ColumnDefinition]::new(); $keys.Width = [Windows.GridLength]::new(232); $grid.ColumnDefinitions.Add($keys); $grid.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new())
        [void]$grid.Children.Add((New-WtKeyCaps $r.Key))
        $what = New-WtText '' 'T.Body'; $what.VerticalAlignment = 'Center'; [Windows.Controls.Grid]::SetColumn($what, 1)
        $at = if ($Query) { $r.What.IndexOf($Query, [StringComparison]::OrdinalIgnoreCase) } else { -1 }
        if ($at -lt 0) { $what.Text = $r.What } else {
            $what.Inlines.Add($r.What.Substring(0, $at))
            $hit = [Windows.Documents.Run]::new($r.What.Substring($at, $Query.Length)); $hit.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty, 'Key.Hit'); $what.Inlines.Add($hit)
            $what.Inlines.Add($r.What.Substring($at + $Query.Length))
        }
        [void]$grid.Children.Add($what); $row.Child = $grid; [void]$card.Child.Children.Add($row)
    }
    $card
}

# ---- 도움말 → 탭 안내: 켜진 탭이 등록한 글(Help)과 카드(HelpCard)
function New-WtAddonHelpSection {
    $cards = foreach ($a in @(Get-WtAddon)) {
        $body = New-WtStack Vertical 4; $body.Margin = '20,12'
        try {
            foreach ($line in @(Get-WtAddonHelp $a)) { [void](Add-WtChild $body (New-WtText $line 'T.Body')) }
            if ($a.HelpCard) {
                foreach ($el in @(& $a.HelpCard)) { if ($el -is [Windows.UIElement]) { [void](Add-WtChild $body $el) } }
            }
        } catch {
            [void](Add-WtChild $body (New-WtText "$($a.Title) 도움말을 만들지 못했습니다: $($_.Exception.Message)" 'T.Sub'))
        }
        if ($body.Children.Count) { New-WtUtilityCard @((New-WtUtilityCardHead $a.Title @{ Icon = $a.Icon }), $body) }
    }
    @{ Body = @($cards) }
}

# ---- 도움말 → 정보
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다(사용자 클립보드를 건드리지 않게)
function Get-WtAppVersion { if ($script:appVersion) { "버전 $($script:appVersion)" } else { '개발 원본' } }

# 이름 200 · 글(경로) · 단추 한 줄
function New-WtInfoRow($Name, [string]$Text, $Button, [switch]$First) {
    $row = [Windows.Controls.Border]::new(); Set-WtStyle $row $(if ($First) { 'Setting.RowFirst' } else { 'Setting.Row' })
    $grid = [Windows.Controls.Grid]::new(); $row.Child = $grid
    foreach ($width in 200, 0, -1) {
        $column = [Windows.Controls.ColumnDefinition]::new()
        $column.Width = if ($width -gt 0) { [Windows.GridLength]::new($width) } elseif ($width) { [Windows.GridLength]::Auto } else { [Windows.GridLength]::new(1, 'Star') }
        $grid.ColumnDefinitions.Add($column)
    }
    $path = [Windows.Controls.Border]::new(); Set-WtStyle $path 'Info.Path'; $path.Child = New-WtText $Text 'Info.PathText'; $path.Margin = '0,0,16,0'
    $Name.VerticalAlignment = 'Center'
    [Windows.Controls.Grid]::SetColumn($path, 1); [Windows.Controls.Grid]::SetColumn($Button, 2)
    foreach ($element in $Name, $path, $Button) { [void]$grid.Children.Add($element) }
    $row
}
function New-WtCopyButton([string]$Text, [string]$Name, [string]$ToolTip) {
    $copy = New-WtButton '복사' -Icon 0xE8C8 -ToolTip $ToolTip
    $copy.MinWidth = 92; $copy.VerticalAlignment = 'Center'
    $copy.Tag = @{ Text = $Text; Timer = $null }
    [Windows.Automation.AutomationProperties]::SetName($copy, $Name)
    $copy.Add_Click({ param($s, $e) Copy-WtLaunchTarget $s })
    $copy
}
<#
「바로 가기 키」 묶음: 바탕 화면 바로 가기에 붙여 넣을 「대상」 글 · [복사]와 만드는 법.
보이기(코어)와, 빠른 적기를 등록한 켜진 탭이 있으면 그 줄. 앱은 바로 가기를 만들거나 단축키를 등록하지 않는다
(사용자가 Windows 기본 「바로 가기 키」를 직접 단다). 대상 글은 Get-WtLaunchTarget(core\Shell.psm1)이 만든다
#>
function New-WtLaunchKeyCards {
    $items = @(@{ Label = 'WorkTool 열기 · 숨기기'; Key = 'Ctrl + Alt + W'; Target = (Get-WtLaunchTarget) })
    $capture = Get-WtQuickCapture
    if ($capture) { $items += @{ Label = $capture.QuickCapture.Name; Key = $capture.QuickCapture.Key; Target = (Get-WtLaunchTarget -QuickCapture) } }
    if (-not $items[0].Target) { return }
    $slow = $false; $long = $false; $rows = @()
    foreach ($item in $items) {
        if (-not $item.Target) { continue }
        if (-not $item.Target.Fast) { $slow = $true }
        if ($item.Target.TooLong) { $long = $true }
        $name = New-WtStack Vertical 4; [void](Add-WtChild $name (New-WtText $item.Label 'T.Body'))
        if ($item.Key) { [void](Add-WtChild $name (New-WtKeyCaps $item.Key)) }
        $rows += New-WtInfoRow $name $item.Target.Text (New-WtCopyButton $item.Target.Text "$($item.Label) 대상 복사" '대상 글을 복사합니다.') -First:(-not $rows.Count)
    }
    $iconPath = if (Get-Command Get-WtShortcutIconPath -ErrorAction Ignore) { Get-WtShortcutIconPath } else { $null }
    if ($iconPath) { $rows += New-WtInfoRow (New-WtText '바로 가기 아이콘' 'T.Body') $iconPath (New-WtCopyButton $iconPath '바로 가기 아이콘 경로 복사' '아이콘 파일 경로를 복사합니다.') }
    New-WtUtilityGroup '바로 가기 키'
    New-WtUtilityCard $rows

    $steps = @(
        , @('바로 가기 만들기', '바탕 화면 빈 곳 우클릭 → 새로 만들기 → 바로 가기')
        , @('대상 붙여 넣기', '「항목 위치」에 위 대상을 넣고 다음 → 이름 → 마침')
        , @('키 지정', '속성 → 「바로 가기 키」 칸에서 권하는 키 누르기')
        , @('실행을 최소화로', '「실행」 → 「최소화」로 콘솔 창을 가립니다')
        if ($iconPath) { , @('아이콘 바꾸기', '「아이콘 변경」 → 「찾아보기」에 위 아이콘 경로 넣기') }
        , @('확인 누르기', '바로 가기는 바탕 화면이나 시작 메뉴에 두세요'))
    $grid = [Windows.Controls.Primitives.UniformGrid]::new(); $grid.Columns = 3; $grid.Margin = '20,16,-4,0'
    $n = 0
    foreach ($step in $steps) {
        $n++
        $line = [Windows.Controls.DockPanel]::new(); $line.Margin = '0,0,24,16'
        $circle = [Windows.Controls.Border]::new(); Set-WtStyle $circle 'Info.Number'; $circle.Child = New-WtText ([string]$n) 'Info.NumberText'
        [Windows.Controls.DockPanel]::SetDock($circle, 'Left'); [void]$line.Children.Add($circle)
        $text = New-WtStack Vertical 2; $text.Margin = '10,2,0,0'
        [void](Add-WtChild $text (New-WtText $step[0] 'T.Body')); [void](Add-WtChild $text (New-WtText $step[1] 'T.Sub'))
        [void]$line.Children.Add($text); [void]$grid.Children.Add($line)
    }
    # 창이 좁으면 두 열로
    $grid.Add_SizeChanged({ param($s, $e) $columns = if ($e.NewSize.Width -lt 852) { 2 } else { 3 }; if ($s.Columns -ne $columns) { $s.Columns = $columns } })
    $notes = New-WtStack Vertical 4; $notes.Margin = '20,0,20,16'
    if ($long) { [void](Add-WtChild $notes (New-WtText '대상이 260자를 넘어 바로 가기에 다 들어가지 않습니다. 앱 폴더를 더 짧은 경로로 옮기세요.' 'T.Error')) }
    if ($slow) { [void](Add-WtChild $notes (New-WtText '같은 폴더에 worktool.zip의 Start-WorkTool-Launcher.ps1을 두면 키를 누른 뒤 더 빨리 뜹니다.' 'T.Sub')) }
    New-WtUtilityGroup '만드는 법'
    New-WtUtilityCard @(@($grid) + $(if ($notes.Children.Count) { $notes }))
}

# [복사]: 대상 글을 클립보드에 넣고 단추 글을 2초 동안 「복사함」으로 바꾼다
function Copy-WtLaunchTarget($Button) {
    try { & $script:setClipboard ([string]$Button.Tag.Text) }
    catch { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
    $Button.Content = New-WtButtonContent '복사함' 0xE73E
    if (-not $Button.Tag.Timer) {
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromSeconds(2)
        $timer.Tag = $Button
        $timer.Add_Tick({ param($s, $e) $s.Stop(); $s.Tag.Content = New-WtButtonContent '복사' 0xE8C8 })
        $Button.Tag.Timer = $timer
    }
    $Button.Tag.Timer.Stop(); $Button.Tag.Timer.Start()
}

function New-WtInfoSection {
    $about = [Windows.Controls.Border]::new(); Set-WtStyle $about 'Setting.RowFirst'; $about.Padding = '20,16'
    $line = New-WtStack Horizontal 16; $about.Child = $line
    $logo = [Windows.Controls.Border]::new(); Set-WtStyle $logo 'Info.Logo'; $logo.Child = New-WtText 'W' 'Info.LogoText'; [void](Add-WtChild $line $logo)
    $name = New-WtStack; $name.VerticalAlignment = 'Center'
    [void]$name.Children.Add((New-WtText 'WorkTool' 'T.Dialog'))
    [void]$name.Children.Add((New-WtText "$(Get-WtAppVersion) · PowerShell $($PSVersionTable.PSVersion)" 'T.Sub'))
    [void](Add-WtChild $line $name)
    $root = Get-WtDataRoot
    $open = New-WtButton '데이터 폴더 열기' -Icon 0xE838; $open.VerticalAlignment = 'Center'; $open.Tag = $root; $open.Add_Click({ param($s, $e) Open-WtPath ([string]$s.Tag) })
    $card = New-WtUtilityCard @(); foreach ($row in $about, (New-WtInfoRow (New-WtText '데이터 폴더' 'T.Body') $root $open)) { [void]$card.Child.Children.Add($row) }
    @{ Body = @(@($card) + @(New-WtLaunchKeyCards)) }
}

function New-WtHelpPage {
    $page = New-WtTabbedPage '도움말' @(
        @{ Name = '단축키'; Icon = 0xE765; Build = { param($root) New-WtKeySection $root } }
        @{ Name = '탭 안내'; Icon = 0xE736; Build = { New-WtAddonHelpSection } }
        @{ Name = '정보'; Icon = 0xE946; Build = { New-WtInfoSection } })
    $script:helpRoot = $page
    # 어느 갈래에 있든 Ctrl+F는 단축키 찾기로 간다
    $page.Add_PreviewKeyDown({
            param($s, $e)
            if ($e.Key -ne 'F' -or (Get-WtKeyModifiers) -ne 'Control') { return }
            Select-WtPageTab $s '단축키'; $s.UpdateLayout()
            [void](Set-WtInputFocus $s.Tag.Find); $e.Handled = $true
        })
    $page
}

Export-ModuleMember -Function New-WtSettingsPage, New-WtHelpPage, Select-WtPageTab, Show-WtFirstWorkSetup, Close-WtFirstWorkSetup, Invoke-WtWorkSetupKey, Show-WtSettingNotice, New-WtFolderSetting
