# 공유폴더 모듈의 창 셋: 편집(새로 만들기와 같은 창), 변경 이력, AD에서 가져오기. 설계는 docs/plans/shares-design.md
# 창은 값만 모으고 자료 함수를 부른다. 저장하거나 반영한 뒤 화면에서 할 일(OnSaved, OnRemoved, OnApplied)은 부른 화면이 정한다.
# 만드는 함수(New-)와 띄우는 함수(Show-)를 나눴다. 검사는 만들기만 하고 내용을 숨김 호스트에 붙여 본다.

$ErrorActionPreference = 'Stop'

$script:editor = $null    # 떠 있는 편집 창
$script:history = $null   # 떠 있는 변경 이력 창
$script:sync = $null      # 떠 있는 가져오기 창
$script:setClipboard = { param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다
$script:busyText = '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'

# ---- 창 틀: 공통 대화상자(New-WtModal)의 가운데를 늘고 줄게 바꾼다. 화면이 낮으면 가운데(Middle)만 줄어든다
function New-WtShareModal([string]$Title, [double]$Width) {
    $d = New-WtModal $Title
    $d.Window.Width = $Width; $d.Window.MaxHeight = [Math]::Max(480, [Windows.SystemParameters]::WorkArea.Height - 48)
    $bar = $d.Buttons.Parent; $d.Window.Content.Children.Clear()
    $grid = [Windows.Controls.Grid]::new(); $grid.Margin = [Windows.Thickness]::new(24)
    foreach ($height in 'Auto', '*', 'Auto') { $row = [Windows.Controls.RowDefinition]::new(); $row.Height = $height; $grid.RowDefinitions.Add($row) }
    $d.Top = [Windows.Controls.DockPanel]::new(); $d.Heading.TextWrapping = 'NoWrap'; $d.Heading.Margin = [Windows.Thickness]::new(0); [void]$d.Top.Children.Add($d.Heading)
    $d.Sub = [Windows.Controls.TextBlock]::new(); Set-WtStyle $d.Sub 'Share.Line'; $d.Sub.Margin = [Windows.Thickness]::new(12, 2, 0, 0); [void]$d.Top.Children.Add($d.Sub)
    $d.Middle = [Windows.Controls.Grid]::new(); $bar.Margin = [Windows.Thickness]::new(0, 24, 0, 0)
    [Windows.Controls.Grid]::SetRow($d.Middle, 1); [Windows.Controls.Grid]::SetRow($bar, 2)
    foreach ($part in $d.Top, $d.Middle, $bar) { [void]$grid.Children.Add($part) }
    $d.Window.Content = $grid
    $d
}
function Copy-WtShareDialogText($Button, [string]$Text) {
    try { & $script:setClipboard $Text } catch { return $script:busyText }
    if (-not $script:copyTimer) { $script:copyTimer = New-WtPollTimer { Reset-WtShareDialogCopied }; $script:copyTimer.Interval = [TimeSpan]::FromSeconds(2) }
    Reset-WtShareDialogCopied
    # 글자 단추는 글이, 값 단추는 아이콘이 바뀐다
    $script:copied = @{ Button = $Button; Text = $(if ($Button.Content -ceq $Text) { $null } else { $Button.Content }) }
    if ($script:copied.Text) { $Button.MinWidth = $Button.ActualWidth; $Button.Content = '복사함' }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Button, '복사함'); $script:copyTimer.Start()
    ''
}
function Reset-WtShareDialogCopied {
    if (-not $script:copied) { return }
    $script:copyTimer.Stop(); $button = $script:copied.Button
    if ($script:copied.Text) { $button.Content = $script:copied.Text; $button.ClearValue([Windows.FrameworkElement]::MinWidthProperty) }
    $button.ClearValue([Windows.Automation.AutomationProperties]::ItemStatusProperty); $script:copied = $null
}

# ---- 편집. 공유폴더는 id로 알아보므로 이름, 경로, 그룹 이름을 바꿔도 이력과 최초 생성일이 이어진다
<#
$Id가 비면 새로 만들기. $Field는 처음 커서를 둘 칸(path, groups). 결과: @{ Window; Fields(칸 이름 → 칸); Groups(그룹 줄); Save; Cancel; Remove; ErrorText; … }
고친 채 닫으면 저장할지 묻는다. 저장할 때는 글을 고친 칸만 넘긴다(보이는 용량은 반올림한 것일 수 있다)
#>
function New-WtShareEditor($Data, [string]$Id, [string]$DomainId, [string]$Field, [scriptblock]$OnSaved, [scriptblock]$OnRemoved) {
    $folder = if ($Id) { $Data.FolderById[$Id] }
    $ed = New-WtShareModal ($folder ? '공유폴더 편집' : '새 공유폴더') 720
    $ed.Sub.Visibility = 'Collapsed'
    $ed.Data = $Data; $ed.Folder = $folder; $ed.OnSaved = $OnSaved; $ed.OnRemoved = $OnRemoved; $ed.Done = $false; $ed.After = $null; $ed.Filling = $true
    $ed.Fields = [ordered]@{}; $ed.Cells = @{}; $ed.Groups = [Collections.Generic.List[object]]::new()
    $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.HorizontalScrollBarVisibility = 'Disabled'; $scroll.Focusable = $false; $scroll.Margin = [Windows.Thickness]::new(-8, 16, -12, 0)
    $body = New-WtStack; $body.Margin = [Windows.Thickness]::new(8, 0, 12, 2); $scroll.Content = $body; [void]$ed.Middle.Children.Add($scroll)
    $grid = [Windows.Controls.Grid]::new(); [void]$body.Children.Add($grid)
    foreach ($i in 0..6) { $c = [Windows.Controls.ColumnDefinition]::new(); if ($i % 2) { $c.Width = 16 }; $grid.ColumnDefinitions.Add($c) }
    foreach ($i in 0..2) { $r = [Windows.Controls.RowDefinition]::new(); $r.Height = 'Auto'; $grid.RowDefinitions.Add($r) }
    $ed.ErrorText = New-WtText '' 'T.Error'; $ed.ErrorText.Margin = [Windows.Thickness]::new(0, 4, 0, 0); $ed.ErrorText.Visibility = 'Collapsed'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ed.ErrorText, 'Assertive')

    $today = [datetime]::Today.ToString('yyyy-MM-dd')
    $value = $folder ? $folder : @{ domain = $DomainId; created = $today }
    foreach ($spec in @('path', '공유 경로', 0, 0, 2, '예: \\NAS-01\Sales_Share', 400), @('name', '이름 (필수)', 0, 2, 2, '', 100), @('owner', '관리자', 1, 0, 2, '예: 홍길동 gdhong@corp.example', 200), @('domain', '도메인', 1, 2, 1),
        @('storage', '스토리지', 1, 3, 1, '', 100), @('used', '사용량', 2, 0, 1, '예: 412 GB', 20), @('quota', '할당량', 2, 1, 1, '예: 500 GB', 20), @('created', '최초 생성일', 2, 2, 1, '예: 2019-03-14', 10)) {
        $key = $spec[0]
        if ($key -ceq 'domain') { $control = $box = New-WtShareDomainBox $Data ([string]$value.domain) }
        else {
            $text = if ($key -cin 'used', 'quota') { Format-WtShareSize $value.$key } else { [string]$value.$key }
            $control, $box = New-WtShareTextBox $spec[1] $text $spec[5] $spec[6]
        }
        Add-WtShareField $ed $grid $key $spec[1] $control $box $spec[2] $spec[3] $spec[4]
    }
    $ed.Fields.created.ToolTip = '날짜를 모르면 2019나 2019-03처럼 적어도 됩니다.'

    $head = New-WtSectionHead '권한 그룹'; $head.Root.Margin = [Windows.Thickness]::new(0, 16, 0, 0); [void]$body.Children.Add($head.Root)
    $ed.AddGroup = Add-WtSectionAction $head '그룹 추가' { param($x) Add-WtShareGroupRow $x @{ right = 'r'; name = '' } -Focus; Update-WtShareGroupRows $x } $ed
    $ed.GroupBox = New-WtStack; $ed.GroupBox.Margin = [Windows.Thickness]::new(0, 4, 0, 0); [void]$body.Children.Add($ed.GroupBox)
    $ed.NoGroup = New-WtText '연결된 그룹이 없습니다.' 'T.CaptionMuted'; $ed.NoGroup.Margin = [Windows.Thickness]::new(0, 4, 0, 4); [void]$body.Children.Add($ed.NoGroup)
    $ed.GroupHome = New-WtStack; [void]$body.Children.Add($ed.GroupHome); $ed.Cells.groups = $ed.GroupHome
    if ($folder) { foreach ($right in (Get-WtShareRights).Keys) { foreach ($link in $folder.groups) { if ($link.right -ceq $right) { Add-WtShareGroupRow $ed @{ id = $link.id; right = $link.right; name = [string]$Data.Groups[[string]$link.id].name } } } } }
    else { foreach ($right in 'w', 'r') { Add-WtShareGroupRow $ed @{ right = $right; name = '' } } }
    Update-WtShareGroupRows $ed

    $head = New-WtSectionHead '비고'; $head.Root.Margin = [Windows.Thickness]::new(0, 16, 0, 0); [void]$body.Children.Add($head.Root)
    $memo = [Windows.Controls.TextBox]::new(); Set-WtStyle $memo 'Form.Note'; $memo.MinHeight = 76; $memo.MaxLength = 4000; $memo.Text = [string]$value.memo; $memo.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    [Windows.Automation.AutomationProperties]::SetName($memo, '비고')
    $hold = New-WtStack; [void]$hold.Children.Add($memo); [void]$body.Children.Add($hold); $ed.Fields.memo = $memo; $ed.Cells.memo = $hold

    # 경로와 다르게 지은 이름과 스토리지는 경로를 바꿔도 건드리지 않는다
    $parts = Split-WtSharePath ([string]$value.path)
    $ed.Own = @{ name = $ed.Fields.name.Text -cne $parts.Name; storage = $ed.Fields.storage.Text -cne $parts.Storage }
    $ed.Fields.path.Tag = $ed.Fields.name.Tag = $ed.Fields.storage.Tag = $ed
    $ed.Fields.path.Add_TextChanged({ param($s, $e)
            $x = $s.Tag; $parts = Split-WtSharePath $s.Text
            $x.Filling = $true
            try { foreach ($key in 'Name', 'Storage') { if (-not $x.Own[$key]) { $x.Fields[$key].Text = $parts[$key] } } } finally { $x.Filling = $false }
        })
    $ed.Fields.name.Add_TextChanged({ param($s, $e) if (-not $s.Tag.Filling) { $s.Tag.Own.name = $true } })
    $ed.Fields.storage.Add_TextChanged({ param($s, $e) if (-not $s.Tag.Filling) { $s.Tag.Own.storage = $true } })
    # 칸의 글을 고치면 오류 표시가 사라진다
    $body.Tag = $ed
    $body.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) if ($s.Tag.ErrorText.Text) { Show-WtShareEditorError $s.Tag '' } })
    foreach ($box in $ed.Fields.Values) { if ($box -is [Windows.Controls.TextBox] -and $box -ne $ed.Fields.created) { [Windows.Controls.ToolTipService]::SetIsEnabled($box, $false) } }

    if ($folder) {
        $ed.Remove = New-WtButton '공유폴더 삭제' Danger; $ed.Remove.Margin = [Windows.Thickness]::new(-13, 0, 0, 0); $ed.Remove.Tag = $ed
        $ed.Remove.Add_Click({ param($s, $e) Remove-WtShareEditorFolder $s.Tag }); [void](Add-WtChild $ed.LeftButtons $ed.Remove)
    }
    $ed.Save = New-WtButton '저장' Primary; $ed.Cancel = New-WtButton '취소'; $ed.Save.IsDefault = $ed.Cancel.IsCancel = $true; $ed.Save.Tag = $ed.Window.Tag = $ed
    $ed.Save.Add_Click({ param($s, $e) [void](Save-WtShareEditor $s.Tag) })
    [void](Add-WtChild $ed.Buttons $ed.Save); [void](Add-WtChild $ed.Buttons $ed.Cancel)
    $ed.Window.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled = $true; [void](Save-WtShareEditor $s.Tag) } })
    $ed.Window.Add_Closing({ param($s, $e)
            $x = $s.Tag
            if ($x.Done -or -not (Test-WtShareEditorChanged $x)) { return }
            switch (Read-WtSaveChoice '') {
                'save' { $e.Cancel = $true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal, [Action[object]]{ param($editor) [void](Save-WtShareEditor $editor) }, $x) }
                'discard' { $x.Done = $true }
                default { $e.Cancel = $true }
            }
        })
    $ed.First = if ($Field -ceq 'groups') { if (-not $ed.Groups.Count) { Add-WtShareGroupRow $ed @{ right = 'w'; name = '' }; Update-WtShareGroupRows $ed }; $ed.Groups[0].Box } else { $ed.Fields.path }
    $ed.Window.Add_ContentRendered({ param($s, $e) [void]$s.Tag.First.Focus() })
    $ed.Filling = $false
    $ed.Start = Get-WtShareEditorValues $ed
    $ed
}
function New-WtShareTextBox([string]$Name, [string]$Text, [string]$Hint, [int]$Max) {
    $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Form.Input'; $box.MaxLength = $Max; $box.Text = $Text
    [Windows.Automation.AutomationProperties]::SetName($box, $Name)
    if (-not $Hint) { return $box, $box }
    $slot = [Windows.Controls.Grid]::new(); [void]$slot.Children.Add($box)
    $note = New-WtText $Hint 'Input.Hint'; $note.TextWrapping = 'NoWrap'; $note.TextTrimming = 'CharacterEllipsis'; $note.Visibility = $Text ? 'Collapsed' : 'Visible'; [void]$slot.Children.Add($note)
    $box.Add_TextChanged({ param($s, $e) $s.Parent.Children[1].Visibility = $s.Text ? 'Collapsed' : 'Visible' })
    $slot, $box
}
function New-WtShareDomainBox($Data, [string]$Value) {
    $box = [Windows.Controls.ComboBox]::new(); Set-WtStyle $box 'Combo'; $box.SelectedValuePath = 'Tag'
    [Windows.Automation.AutomationProperties]::SetName($box, '도메인')
    $choices = @(if (-not $Data.DomainById.ContainsKey($Value)) { @{ id = ''; name = '없음' } }; $Data.Domains)
    foreach ($choice in $choices) { $item = [Windows.Controls.ComboBoxItem]::new(); $item.Content = $choice.name; $item.Tag = [string]$choice.id; [void]$box.Items.Add($item) }
    $box.SelectedValue = $Value
    if ($box.SelectedIndex -lt 0) { $box.SelectedIndex = 0 }
    $box
}
function Add-WtShareField($Editor, $Grid, [string]$Key, [string]$Label, $Control, $Box, [int]$Row, [int]$Column, [int]$Span) {
    $cell = New-WtStack; if ($Row) { $cell.Margin = [Windows.Thickness]::new(0, 16, 0, 0) }
    [void]$cell.Children.Add((New-WtText $Label 'Form.Label')); [void]$cell.Children.Add($Control)
    [Windows.Controls.Grid]::SetRow($cell, $Row); [Windows.Controls.Grid]::SetColumn($cell, $Column * 2); [Windows.Controls.Grid]::SetColumnSpan($cell, $Span * 2 - 1)
    [void]$Grid.Children.Add($cell)
    $Editor.Fields[$Key] = $Box; $Editor.Cells[$Key] = $cell
}
# 그룹 한 줄: 권한, 이름, 빼기. 이름이 _W로 끝나면 읽기/쓰기, _R로 끝나면 읽기가 저절로 골라진다
function Add-WtShareGroupRow($Editor, $Group, [switch]$Focus) {
    $rights = Get-WtShareRights
    $line = [Windows.Controls.Grid]::new(); foreach ($width in 156, 16, 0, 16, 28) { $c = [Windows.Controls.ColumnDefinition]::new(); if ($width) { $c.Width = $width }; $line.ColumnDefinitions.Add($c) }
    $combo = [Windows.Controls.ComboBox]::new(); Set-WtStyle $combo 'Combo'; $combo.SelectedValuePath = 'Tag'; [Windows.Automation.AutomationProperties]::SetName($combo, '권한')
    foreach ($key in $rights.Keys) { $item = [Windows.Controls.ComboBoxItem]::new(); $item.Content = $rights[$key]; $item.Tag = $key; [void]$combo.Items.Add($item) }
    $combo.SelectedValue = $Group.right
    $slot, $box = New-WtShareTextBox 'AD 그룹 이름' ([string]$Group.name) ($Group.right -ceq 'w' ? '예: SG_Sales_W' : '예: SG_Sales_R') 256
    $drop = New-WtButton '' -Kind Icon -ToolTip '그룹 빼기'; $icon = New-WtIcon 0xE711; $icon.FontSize = 10; $drop.Content = $icon; $drop.VerticalAlignment = 'Center'
    [Windows.Automation.AutomationProperties]::SetName($drop, '그룹 빼기')
    $row = @{ Id = [string]$Group.id; Root = $line; Right = $combo; Box = $box; Drop = $drop; Hint = $slot.Children[1]; Editor = $Editor }
    $combo.Tag = $box.Tag = $drop.Tag = $row
    $box.Add_TextChanged({ param($s, $e) $right = Get-WtShareRight $s.Text.Trim(); if ($right) { $s.Tag.Right.SelectedValue = $right } })
    $combo.Add_SelectionChanged({ param($s, $e) $s.Tag.Hint.Text = $s.SelectedValue -ceq 'w' ? '예: SG_Sales_W' : '예: SG_Sales_R'; Show-WtShareEditorError $s.Tag.Editor '' })
    $drop.Add_Click({ param($s, $e) $x = $s.Tag.Editor; [void]$x.Groups.Remove($s.Tag); Show-WtShareEditorError $x ''; Update-WtShareGroupRows $x; [void]$x.AddGroup.Focus() })
    $at = 0; foreach ($part in $combo, $slot, $drop) { [Windows.Controls.Grid]::SetColumn($part, $at); $at += 2; [void]$line.Children.Add($part) }
    $Editor.Groups.Add($row)
    if ($Focus) { [void]$Editor.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input, [Action[object]]{ param($x) $x.BringIntoView(); [void]$x.Focus() }, $box) }
}
function Update-WtShareGroupRows($Editor) {
    $Editor.GroupBox.Children.Clear()
    foreach ($row in $Editor.Groups) { $row.Root.Margin = [Windows.Thickness]::new(0, $(if ($Editor.GroupBox.Children.Count) { 8 } else { 0 }), 0, 0); [void]$Editor.GroupBox.Children.Add($row.Root) }
    $Editor.NoGroup.Visibility = $Editor.Groups.Count ? 'Collapsed' : 'Visible'
}
# 칸마다 지금 글. 그룹은 이름을 적은 줄만
function Get-WtShareEditorValues($Editor) {
    $values = [ordered]@{}
    foreach ($key in $Editor.Fields.Keys) { $box = $Editor.Fields[$key]; $values[$key] = if ($box -is [Windows.Controls.ComboBox]) { [string]$box.SelectedValue } else { $box.Text.Trim() } }
    $values.groups = @(foreach ($row in $Editor.Groups) { if ($row.Box.Text.Trim()) { "$($row.Id)`t$($row.Right.SelectedValue)`t$($row.Box.Text.Trim())" } }) -join "`n"
    $values
}
function Test-WtShareEditorChanged($Editor) { $now = Get-WtShareEditorValues $Editor; foreach ($key in $now.Keys) { if ($now[$key] -cne $Editor.Start[$key]) { return $true } }; $false }
# 오류 한 줄을 틀린 칸 바로 아래로 옮긴다. 빈 글이면 지운다
function Show-WtShareEditorError($Editor, [string]$Reason, [string]$Field) {
    foreach ($box in $Editor.Fields.Values) { Set-WtInputError $box '' }
    foreach ($row in $Editor.Groups) { Set-WtInputError $row.Box '' }
    $Editor.ErrorText.Text = $Reason; $Editor.ErrorText.Visibility = $Reason ? 'Visible' : 'Collapsed'
    if (-not $Reason) { return }
    $cell = $Editor.Cells[$Field] ?? $Editor.GroupHome
    if ($Editor.ErrorText.Parent) { $Editor.ErrorText.Parent.Children.Remove($Editor.ErrorText) }
    [void]$cell.Children.Add($Editor.ErrorText)
    $box = $Editor.Fields[$Field]
    if ($Field -ceq 'groups') { foreach ($row in $Editor.Groups) { $name = $row.Box.Text.Trim(); if ($name -and $Reason.StartsWith("$name ")) { $box = $row.Box } } }   # 두 번 넣은 그룹이면 뒤의 것
    if ($box) { Set-WtInputError $box $Reason; [void](Set-WtInputFocus $box) }
    $Editor.ErrorText.BringIntoView()
}
function Save-WtShareEditor($Editor) {
    $now = Get-WtShareEditorValues $Editor; $fields = @{}; $isNew = -not $Editor.Folder
    foreach ($key in $now.Keys) { if ($isNew -or $now[$key] -cne $Editor.Start[$key]) { $fields[$key] = $now[$key] } }
    if ($fields.ContainsKey('groups')) { $fields.groups = @(foreach ($row in $Editor.Groups) { @{ id = $row.Id; right = [string]$row.Right.SelectedValue; name = $row.Box.Text.Trim() } }) }
    if ($fields.Count) {
        $result = Save-WtShareFolder $Editor.Data ([string]$Editor.Folder.id) $fields $Editor.Folder
        if (-not $result.Success) { Show-WtShareEditorError $Editor $result.Reason $result.Field; return $false }
    } else { $result = @{ Value = $Editor.Folder; Undo = $null } }
    Complete-WtShareEditor $Editor { & $Editor.OnSaved $result $isNew }.GetNewClosure()
    $true
}
function Remove-WtShareEditorFolder($Editor) {
    $result = Remove-WtShareFolder $Editor.Data $Editor.Folder.id
    if (-not $result.Success) { Show-WtShareEditorError $Editor $result.Reason; return }
    Complete-WtShareEditor $Editor { & $Editor.OnRemoved $result }.GetNewClosure()
}
# 창을 닫고 나서 할 일. 창이 떠 있으면 다 닫힌 뒤에 부른다
function Complete-WtShareEditor($Editor, [scriptblock]$After) {
    $Editor.Done = $true
    if ($Editor.Window.IsVisible) { $Editor.After = $After; $Editor.Window.Close() } else { & $After }
}
function Show-WtShareEditor($Editor) {
    $script:editor = $Editor
    try { Show-WtModal $Editor.Window } finally { $script:editor = $null }
    if ($Editor.After) { & $Editor.After }
}
function Test-WtShareEditorDirty { [bool]($script:editor -and -not $script:editor.Done -and (Test-WtShareEditorChanged $script:editor)) }
# 앱을 끝내기 전에 묻는다. 저장하거나 버렸으면 $true
function Close-WtShareEditor {
    $ed = $script:editor
    if (-not $ed) { return $true }
    if (Test-WtShareEditorChanged $ed) {
        switch (Read-WtSaveChoice '공유폴더 편집 창에 저장하지 않은 내용이 있습니다.') { 'save' { return (Save-WtShareEditor $ed) } 'discard' { } default { return $false } }
    }
    $ed.Done = $true
    if ($ed.Window.IsVisible) { $ed.Window.Close() }
    $true
}

# ---- 변경 이력: 왼쪽에서 고르고 오른쪽에서 바뀐 것을 본다. 보기만 하는 기록이라 복원은 없다. 맨 아래는 늘 최초 생성이고 그 날짜만 고친다
function New-WtShareHistoryWindow($Data, [string]$Id, [int]$Index) {
    $h = New-WtShareModal '변경 이력' 800
    $h.Data = $Data; $h.Id = $Id; $h.Sub.Text = $Data.FolderById[$Id].name; Set-WtStyle $h.Sub 'Sync.Sub'; $h.Sub.Margin = [Windows.Thickness]::new(8, 4, 0, 0)
    $xaml = @'
<Border {NS} Style="{DynamicResource Diff.Frame}" Margin="0,12,0,0">
  <DockPanel>
    <Border DockPanel.Dock="Left" Style="{DynamicResource Diff.Left}"><ListBox x:Name="List" Style="{DynamicResource Diff.Log}" AutomationProperties.Name="변경 이력"/></Border>
    <Grid>
      <ItemsControl x:Name="Rows" Style="{DynamicResource Diff.List}"/>
      <TextBlock x:Name="Empty" Style="{DynamicResource T.CaptionMuted}" Margin="20,16" Visibility="Collapsed"/>
      <StackPanel x:Name="BornPane" Margin="20,8,16,12" Visibility="Collapsed">
        <Border Height="{DynamicResource F.Height.Control}" BorderBrush="{DynamicResource B.Border.Muted}" BorderThickness="0,0,0,1"><TextBlock Style="{DynamicResource T.Strong}" Text="최초 생성일" VerticalAlignment="Center"/></Border>
        <StackPanel Orientation="Horizontal" Margin="0,12,0,0"><Grid Width="160"><TextBox x:Name="Born" Style="{DynamicResource Form.Input}" MaxLength="10" AutomationProperties.Name="최초 생성일" ToolTipService.IsEnabled="False"/><TextBlock x:Name="Hint" Style="{DynamicResource Input.Hint}" Text="예: 2019-03-14"/></Grid>
          <Button x:Name="BornSave" Style="{DynamicResource Btn}" Content="저장" Margin="8,0,0,0"/></StackPanel>
        <TextBlock x:Name="BornBad" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
        <TextBlock Style="{DynamicResource T.CaptionMuted}" Margin="0,8,0,0" Text="날짜를 모르면 2019나 2019-03처럼 적어도 됩니다."/>
      </StackPanel>
    </Grid>
  </DockPanel>
</Border>
'@
    $frame = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $frame $xaml; foreach ($key in $parts.Keys) { $h[$key] = $parts[$key] }
    # 높이 400은 보이지 않는 버팀이 잡고, 화면이 낮으면 목록이 줄어든다
    $strut = [Windows.Controls.Border]::new(); $strut.Height = 412; $strut.Visibility = 'Hidden'
    $h.Frame = $frame; [void]$h.Middle.Children.Add($strut); [void]$h.Middle.Children.Add($frame)
    $h.List.Tag = $h.Born.Tag = $h.BornSave.Tag = $h.Window.Tag = $h
    $h.List.Add_SelectionChanged({ param($s, $e) if ($s.SelectedItem) { Update-WtShareHistoryRows $s.Tag } })
    $h.List.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) $s.SelectedIndex = $s.Items.Count - 1; $x = $s.Tag; $x.Frame.UpdateLayout(); [void](Set-WtInputFocus $x.Born) })
    $h.Born.Add_TextChanged({ param($s, $e) $x = $s.Tag; $x.Hint.Visibility = $s.Text ? 'Collapsed' : 'Visible'; Set-WtInputError $s ''; $x.BornBad.Visibility = 'Collapsed'; $x.BornSave.Content = '저장' })
    $h.BornSave.Add_Click({ param($s, $e) Save-WtShareHistoryBorn $s.Tag })
    $h.Born.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Save-WtShareHistoryBorn $s.Tag } })
    $h.CloseButton = New-WtButton '닫기'; $h.CloseButton.IsCancel = $true; [void](Add-WtChild $h.Buttons $h.CloseButton)
    try { $h.Entries = @(Get-WtShareHistory $Data $Id); $h.Problem = '' } catch { $h.Entries = @(); $h.Problem = $_.Exception.Message }
    Update-WtShareHistoryList $h ([Math]::Min([Math]::Max(0, $Index), $h.Entries.Count))
    $h.Window.Add_ContentRendered({ param($s, $e) $x = $s.Tag; $box = $x.List.ItemContainerGenerator.ContainerFromIndex($x.List.SelectedIndex); if ($box) { [void]$box.Focus() } else { [void]$x.List.Focus() } })
    $h
}
function Update-WtShareHistoryList($Window, [int]$Index) {
    $created = [string]$Window.Data.FolderById[$Window.Id].created
    $Window.List.ItemsSource = @(
        foreach ($entry in $Window.Entries) { [pscustomobject]@{ Born = $false; Title = [string]$entry.title; Sub = "$(Format-WtShareTime $entry.at)  $($entry.kind)"; Entry = $entry } }
        [pscustomobject]@{ Born = $true; Title = '최초 생성'; Sub = $(if ($created) { $created } else { '날짜 없음' }); Entry = $null }
    )
    $Window.List.SelectedIndex = $Index
}
function Update-WtShareHistoryRows($Window) {
    $item = $Window.List.SelectedItem
    $Window.BornPane.Visibility = $item.Born ? 'Visible' : 'Collapsed'
    if ($item.Born) {
        $Window.Born.Text = [string]$Window.Data.FolderById[$Window.Id].created
        $Window.Rows.ItemsSource = $null; $Window.Empty.Text = $Window.Problem; $Window.Empty.Visibility = 'Collapsed'
        if ($Window.Problem) { $Window.BornBad.Text = $Window.Problem; $Window.BornBad.Visibility = 'Visible' }
        return
    }
    $rows = @($item.Entry.rows); $sec = $null; $list = [Collections.Generic.List[object]]::new()
    foreach ($row in $rows) {
        if ($row.sec -cne $sec) {
            $sec = $row.sec; $note = ''
            if ($row.who) { $own = @($rows | Where-Object { $_.sec -ceq $sec }); $note = @(foreach ($pair in @('추가', '+'), @('제거', '-')) { $n = @($own | Where-Object op -CEQ $pair[1]).Count; if ($n) { "$($pair[0]) $n" } }) -join ', ' }
            $list.Add([pscustomobject]@{ Head = $true; Label = $sec; Note = $note; Op = ''; Before = ''; Arrow = ''; After = '' })
        }
        $list.Add([pscustomobject]@{ Head = $false; Label = [string]$row.label; Note = ''; Op = $(if ($row.op -ceq '-') { '−' } else { [string]$row.op }); Before = [string]$row.before; Arrow = $(if ($row.before -and $row.after) { ' → ' } else { '' }); After = [string]$row.after })
    }
    $Window.Rows.ItemsSource = $list.ToArray()
    $Window.Empty.Text = '이때부터 바뀐 것을 기록합니다.'; $Window.Empty.Visibility = $list.Count ? 'Collapsed' : 'Visible'
}
function Save-WtShareHistoryBorn($Window) {
    $result = Set-WtShareCreated $Window.Data $Window.Id $Window.Born.Text
    if (-not $result.Success) {
        Set-WtInputError $Window.Born $result.Reason; $Window.BornBad.Text = $result.Reason; $Window.BornBad.Visibility = 'Visible'; [void](Set-WtInputFocus $Window.Born)
        return
    }
    Update-WtShareHistoryList $Window $Window.Entries.Count
    $Window.BornSave.Content = '저장함'
}
function Show-WtShareHistory($Window) { $script:history = $Window; try { Show-WtModal $Window.Window } finally { $script:history = $null } }

# ---- AD에서 가져오기: 도메인 하나를 통째로 읽는 명령어 → 결과 파일 → 바뀌는 것 → 반영
<#
결과: @{ Window; Command(글); File(저장되는 파일 단추); Pick; Drop; List; Sticky; Apply; Told; … }
상태는 Plan 하나다: 없으면 결과를 넣는 자리, 있으면 바뀌는 것. 읽는 중이면 Job이 있다. 읽기와 비교는 화면 밖에서 하고(Start-WtShareAdCompare), 창을 닫거나 다른 파일을 고르면 버린다
#>
function New-WtShareSyncWindow($Data, [string]$DomainId, [string]$First, [scriptblock]$OnApplied) {
    $y = New-WtShareModal 'AD에서 가져오기' 800
    $y.Data = $Data; $y.DomainId = $DomainId; $y.First = $First; $y.OnApplied = $OnApplied; $y.Plan = $null; $y.Job = $null; $y.Rows = @(); $y.After = $null
    foreach ($height in 'Auto', '*') { $row = [Windows.Controls.RowDefinition]::new(); $row.Height = $height; $y.Middle.RowDefinitions.Add($row) }
    $xaml = @'
<StackPanel {NS} Margin="0,12,0,0">
  <Grid x:Name="CommandHead"/>
  <RichTextBox x:Name="Command" Style="{DynamicResource Sync.Command}" AutomationProperties.Name="AD 서버에서 실행할 명령어"/>
  <DockPanel Margin="0,4,0,0" Height="24"><TextBlock DockPanel.Dock="Left" Style="{DynamicResource T.CaptionMuted}" Text="저장되는 파일" VerticalAlignment="Center" Margin="0,0,4,0"/><Button x:Name="File" Style="{DynamicResource Share.Copy}" ToolTip="누르면 복사합니다."/></DockPanel>
</StackPanel>
'@
    $top = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $top $xaml; foreach ($key in $parts.Keys) { $y[$key] = $parts[$key] }
    $y.CommandTitle = New-WtSectionHead '' 'AD는 읽기만 하고 결과를 파일로 저장합니다.'; [void]$y.CommandHead.Children.Add($y.CommandTitle.Root)
    $y.CopyCommand = Add-WtSectionAction $y.CommandTitle '명령어 복사' { param($x) Show-WtShareSyncTold $x (Copy-WtShareDialogText $x.CopyCommand (Get-WtShareAdCommand $x.Data $x.DomainId)) } $y
    $y.File.Tag = $y; $y.File.Add_Click({ param($s, $e) Show-WtShareSyncTold $s.Tag (Copy-WtShareDialogText $s $s.Content) })
    [void]$y.Middle.Children.Add($top)

    $xaml = @'
<Grid {NS} Margin="0,12,0,0">
  <Border Height="480" Visibility="Hidden"/>
  <DockPanel x:Name="Before">
    <Grid x:Name="BeforeHead" DockPanel.Dock="Top"/>
    <Border x:Name="Drop" Style="{DynamicResource Sync.Drop}">
      <StackPanel HorizontalAlignment="Center" VerticalAlignment="Center">
        <StackPanel x:Name="PickBox"><ContentControl x:Name="PickSlot" Focusable="False" HorizontalAlignment="Center"/><TextBlock Style="{DynamicResource T.CaptionMuted}" Text="파일을 끌어다 놓아도 됩니다." HorizontalAlignment="Center" Margin="0,8,0,0"/></StackPanel>
        <TextBlock x:Name="Busy" Style="{DynamicResource T.Sub}" Text="읽는 중…" HorizontalAlignment="Center" Visibility="Collapsed" AutomationProperties.LiveSetting="Polite"/>
        <TextBlock x:Name="Bad" Style="{DynamicResource T.Error}" MaxWidth="560" TextAlignment="Center" HorizontalAlignment="Center" Margin="0,8,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
      </StackPanel>
    </Border>
  </DockPanel>
  <DockPanel x:Name="Result" Visibility="Collapsed">
    <Grid x:Name="ResultHead" DockPanel.Dock="Top"/>
    <Grid>
      <ListBox x:Name="List" Style="{DynamicResource Sync.List}" AutomationProperties.Name="바뀌는 것"/>
      <ContentControl x:Name="Sticky" Focusable="False" ContentTemplate="{DynamicResource Sync.NewHead}" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Bottom" Visibility="Collapsed"/>
      <Border x:Name="Over" Style="{DynamicResource Sync.Over}"/>
    </Grid>
  </DockPanel>
</Grid>
'@
    $area = ConvertFrom-WtXaml $xaml; $parts = Get-WtNamedElements $area $xaml; foreach ($key in $parts.Keys) { $y[$key] = $parts[$key] }
    [Windows.Controls.Grid]::SetRow($area, 1); [void]$y.Middle.Children.Add($area); $y.Area = $area
    [void]$y.BeforeHead.Children.Add((New-WtSectionHead '결과 파일').Root)
    $y.Pick = New-WtButton '파일에서 불러오기' -Icon 0xE838; $y.Pick.Tag = $y; $y.Pick.Add_Click({ param($s, $e) Select-WtShareSyncFile $s.Tag }); $y.PickSlot.Content = $y.Pick
    $y.ResultTitle = New-WtSectionHead '바뀌는 것'; [void]$y.ResultHead.Children.Add($y.ResultTitle.Root)
    $y.Sums = New-WtStack Horizontal 8; $y.Sums.VerticalAlignment = 'Center'; [void]$y.ResultTitle.Title.Parent.Children.Add($y.Sums); $y.Sums.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    $y.From = New-WtText '' 'Sync.Sub'; $y.From.Margin = [Windows.Thickness]::new(0, 0, 4, 0); [void](Add-WtChild $y.ResultTitle.Actions $y.From)
    $y.Again = Add-WtSectionAction $y.ResultTitle '파일에서 불러오기' { param($x) Select-WtShareSyncFile $x } $y
    $y.List.Tag = $y.Sticky.Tag = $y
    # 체크와 모두 선택은 이미 읽은 결과만 바꾼다. 묶음의 켜짐(State.Tag)이 바뀌면 보이는 줄이 저절로 따라온다
    foreach ($part in $y.List, $y.Sticky) { $part.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent, [Windows.RoutedEventHandler]{ param($s, $e) Invoke-WtShareSyncClick $s.Tag $e.OriginalSource }) }
    $y.List.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler]{ param($s, $e) Set-WtShareSyncPath $s.Tag $e.OriginalSource.DataContext $e.OriginalSource.Text })
    $y.List.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{ param($s, $e) Update-WtShareSyncSticky $s.Tag })

    $y.Told = New-WtText '' 'T.CaptionMuted'; $y.Told.VerticalAlignment = 'Center'; $y.Told.MaxWidth = 520; [Windows.Automation.AutomationProperties]::SetLiveSetting($y.Told, 'Polite'); [void](Add-WtChild $y.LeftButtons $y.Told)
    $y.Apply = New-WtButton '반영' Primary; $y.Cancel = New-WtButton '취소'; $y.Apply.IsDefault = $y.Cancel.IsCancel = $true; $y.Apply.Tag = $y.Window.Tag = $y
    $y.Apply.Add_Click({ param($s, $e) Complete-WtShareSync $s.Tag })
    [void](Add-WtChild $y.Buttons $y.Apply); [void](Add-WtChild $y.Buttons $y.Cancel)
    $w = $y.Window; $w.AllowDrop = $true
    # 글 칸이 먼저 받아 거절하지 않게 내려오는 이벤트에서 받는다
    $w.Add_PreviewDragOver({ param($s, $e) if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { $e.Effects = 'Copy'; $e.Handled = $true; Set-WtShareSyncOver $s.Tag $true } })
    $w.Add_PreviewDragLeave({ param($s, $e) Set-WtShareSyncOver $s.Tag $false })
    $w.Add_PreviewDrop({ param($s, $e) Set-WtShareSyncOver $s.Tag $false; if ($e.Data.GetDataPresent([Windows.DataFormats]::FileDrop)) { $e.Handled = $true; Read-WtShareSyncFile $s.Tag ([string]@($e.Data.GetData([Windows.DataFormats]::FileDrop))[0]) } })
    $w.Add_Closed({ param($s, $e) Stop-WtShareSyncRead $s.Tag })
    $w.Add_ContentRendered({ param($s, $e) [void]$s.Tag.Pick.Focus() })
    Update-WtShareSyncHead $y
    Show-WtShareSyncBefore $y
    $y
}
# 창 머리의 도메인과 명령어. 처음 쓸 때는 도메인을 모르므로 제목만 보인다
function Update-WtShareSyncHead($Sync) {
    $domain = $Sync.Data.DomainById[$Sync.DomainId]
    $Sync.Sub.Inlines.Clear()
    if ($domain) {
        $Sync.Sub.Inlines.Add([Windows.Documents.Run]::new("$($domain.name) "))
        $run = [Windows.Documents.Run]::new([string]$domain.fqdn); $run.SetResourceReference([Windows.Documents.TextElement]::FontSizeProperty, 'F.Caption'); $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty, 'B.Text.Tertiary'); $Sync.Sub.Inlines.Add($run)
    }
    $Sync.CommandTitle.Title.Text = "$($domain.run ? $domain.run : 'AD 서버')에서 실행할 명령어"
    $doc = [Windows.Documents.FlowDocument]::new(); $doc.PagePadding = [Windows.Thickness]::new(0)
    foreach ($line in (Get-WtShareAdCommand $Sync.Data $Sync.DomainId).Split("`r`n")) {
        $p = [Windows.Documents.Paragraph]::new([Windows.Documents.Run]::new($line)); $p.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty, 'Sync.CommandLine'); $doc.Blocks.Add($p)
    }
    $Sync.Command.Document = $doc
    $Sync.File.Content = $domain ? (Get-WtShareAdResultPath $domain.fqdn) : (Get-WtShareAdResultPath '도메인 주소')
    $Sync.File.IsEnabled = [bool]$domain
}
function Set-WtShareSyncOver($Sync, [bool]$On) { $Sync.Drop.Tag = $On ? 'over' : $null; $Sync.Over.Visibility = $On ? 'Visible' : 'Collapsed' }
function Show-WtShareSyncTold($Sync, [string]$Reason) { if ($Reason) { $Sync.Told.Text = $Reason; Set-WtStyle $Sync.Told 'T.Error' } }
# 결과를 넣는 자리: 고르기 전, 읽는 중, 읽지 못함
function Show-WtShareSyncBefore($Sync, [string]$Problem, [switch]$Reading) {
    $Sync.Plan = $null; $Sync.Rows = @(); $Sync.List.ItemsSource = $null
    $Sync.Before.Visibility = 'Visible'; $Sync.Result.Visibility = 'Collapsed'
    $Sync.PickBox.Visibility = $Reading ? 'Collapsed' : 'Visible'; $Sync.Busy.Visibility = $Reading ? 'Visible' : 'Collapsed'
    $Sync.Bad.Text = $Problem; $Sync.Bad.Visibility = $Problem ? 'Visible' : 'Collapsed'
    Update-WtShareSyncGate $Sync
    if (-not $Reading) { [void]$Sync.Pick.Focus() }
}
function Open-WtShareFileDialog {
    $picker = [Microsoft.Win32.OpenFileDialog]::new(); $picker.Filter = '명령어 결과 (*.txt, *.csv)|*.txt;*.csv|모든 파일|*.*'
    if ($picker.ShowDialog()) { $picker.FileName }
}
function Select-WtShareSyncFile($Sync) { $path = Open-WtShareFileDialog; if ($path) { Read-WtShareSyncFile $Sync $path } }
function Stop-WtShareSyncRead($Sync) { if ($Sync.Job) { Stop-WtWork $Sync.Job; $Sync.Job = $null } }
# 80ms 안에 끝나면 바로 그리고, 더 걸리면 읽는 중을 보인다
function Read-WtShareSyncFile($Sync, [string]$Path) {
    Stop-WtShareSyncRead $Sync
    $Sync.Reading = $true
    $job = Start-WtShareAdCompare $Path (New-WtShareAdSnapshot $Sync.Data $Sync.DomainId $Sync.First) { param($w) Complete-WtShareSyncRead $w } $Sync 80
    if ($job.Finished) { return }
    $Sync.Job = $job
    Show-WtShareSyncBefore $Sync -Reading
}
function Complete-WtShareSyncRead($Work) {
    $y = $Work.Context; $y.Job = $null; $plan = $Work.Result
    if ($Work.State -cne 'done') { Show-WtShareSyncBefore $y "파일을 읽지 못했습니다. $($Work.Error)"; return }
    if ($plan.Error) { Show-WtShareSyncBefore $y $plan.Error; return }
    if (-not $plan.Domain.IsNew) { Show-WtShareSyncResult $y $plan; return }
    # 대장에 없는 도메인이면 이름을 물어 더하고 이어서 보인다. 거둔 작업의 처리가 끝난 뒤에 묻는다
    $y.Pending = $plan
    [void]$y.Window.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal, [Action[object]]{ param($sync) Add-WtShareSyncDomain $sync }, $y)
}
function Add-WtShareSyncDomain($Sync) {
    $plan = $Sync.Pending; $Sync.Pending = $null
    if (-not $plan) { return }
    $note = "$($plan.Domain.Fqdn)은 대장에 없는 도메인입니다. 목록에 보일 이름을 적으세요."; $name = ''
    while ($true) {
        $name = Read-WtName '도메인 이름' '도메인 이름' $note $name
        if (-not $name) { Show-WtShareSyncBefore $Sync "$($plan.Domain.Fqdn)의 이름을 정하지 않아 넣지 않았습니다."; return }
        $made = Add-WtShareDomain $Sync.Data $name $plan.Domain.Fqdn
        if ($made.Success) { break }
        $note = $made.Reason
    }
    $plan.Domain.Id = $made.Value.id; $plan.Domain.Name = $made.Value.name; $plan.Domain.IsNew = $false
    $Sync.DomainId = $made.Value.id
    Update-WtShareSyncHead $Sync
    Show-WtShareSyncResult $Sync $plan
}

# ---- 바뀌는 것: 그룹, 사람, 새 공유폴더를 한 목록에 한 줄씩 펼친다. 묶음 안에 목록을 또 넣으면 보이는 줄만 만드는 것이 풀린다
# 묶음 하나의 상태. Tag는 켜짐, IsEnabled가 꺼져 있으면 틀린 줄이고 ToolTip이 이유다. 값이 바뀌면 이것을 보는 줄이 저절로 다시 그려진다
function New-WtShareSyncState([object]$On) { $state = [Windows.FrameworkContentElement]::new(); $state.Tag = $On; $state }
function Show-WtShareSyncResult($Sync, $Plan) {
    $Sync.Plan = $Plan; $rights = Get-WtShareRights
    $rows = [Collections.Generic.List[object]]::new(); $gap = [pscustomobject]@{ Kind = 'gap' }
    foreach ($group in $Plan.Groups) {
        if ($rows.Count) { $rows.Add($gap) }
        $state = New-WtShareSyncState ([bool]$group.Selected); $title = $group.FolderNames -join ', '; $right = $rights[$group.Right]
        $rows.Add([pscustomobject]@{ Kind = 'group'; State = $state; Title = $title; Right = $right; Group = $group.Name; Count = $(if ($group.Joins) { "새 그룹 $($group.After)명" } else { "$($group.Before) → $($group.After)명" }); Name = "$title $right $($group.Name) 반영"; Item = $group })
        if ($group.Wiped) { $rows.Add([pscustomobject]@{ Kind = 'warn'; Title = '모두 빠지는 결과입니다. 맞으면 체크하세요.'; Tip = $null }) }
        foreach ($line in $group.Lines) { $line.State = $state }   # 줄은 비교 작업이 만들어 둔 것을 그대로 쓴다
        $rows.AddRange([object[]]$group.Lines)
    }
    if ($Plan.PeopleCount) {
        if ($rows.Count) { $rows.Add($gap) }
        $state = New-WtShareSyncState ([bool]$Plan.PeopleSelected)
        $rows.Add([pscustomobject]@{ Kind = 'group'; State = $state; Title = '사람 정보'; Right = ''; Group = ''; Count = "$($Plan.PeopleCount)명"; Name = '사람 정보 반영'; Item = $null })
        foreach ($line in $Plan.People) { $line.State = $state }
        $rows.AddRange([object[]]$Plan.People)
    }
    $lost = @($Plan.Missing); $few = $lost.Count -gt 4 ? "$($lost[0..2] -join ', ') 외 $($lost.Count - 3)개" : $lost -join ', '
    foreach ($note in @($(if ($Plan.Same.Count) { @{ Text = "그룹 $($Plan.Same.Count)개는 그대로입니다." } }), $(if ($lost.Count) { @{ Text = "${few}: 결과에 없어 그대로 둡니다."; Tip = $lost -join "`n" } }))) {
        if (-not $note) { continue }
        if ($rows.Count) { $rows.Add($gap) }
        $rows.Add([pscustomobject]@{ Kind = 'note'; Title = $note.Text; Tip = $note.Tip })
    }
    $Sync.NewRows = @(); $Sync.HeadRow = $null
    if ($Plan.NewFolders.Count) {
        if ($rows.Count) { $rows.Add($gap); $rows.Add($gap) }
        $Sync.HeadRow = [pscustomobject]@{ Kind = 'head'; State = (New-WtShareSyncState '모두 선택'); Title = '대장에 없는 공유폴더'; Count = "$($Plan.NewFolders.Count)개" }
        $Sync.HeadAt = $rows.Count; $rows.Add($Sync.HeadRow)
        $Sync.NewRows = @(foreach ($new in $Plan.NewFolders) {
                [pscustomobject]@{ Kind = 'new'; State = (New-WtShareSyncState ([bool]$new.Selected)); Title = $new.Key; Count = @(foreach ($line in $new.Groups) { "$($rights[$line.Right]) $($line.Members.Count)명" }) -join ', '; Path = [string]$new.Path; Name = "$($new.Key) 등록"; PathName = "$($new.Key) 공유 경로"; Item = $new }
            })
        $rows.AddRange([object[]]$Sync.NewRows)
    }
    $Sync.Rows = $rows; $Sync.Sticky.Content = $Sync.HeadRow
    $Sync.List.ItemsSource = $rows.ToArray()
    $Sync.Sums.Children.Clear(); $sums = @()
    foreach ($pair in @('+', $Plan.Totals.Added, 'Sync.Added', '추가'), @('−', $Plan.Totals.Removed, 'Sync.Removed', '제거'), @('~', $Plan.Totals.Changed, 'Sync.Changed', '변경')) { if ($pair[1]) { [void](Add-WtChild $Sync.Sums (New-WtText "$($pair[0])$($pair[1])" $pair[2])); $sums += "$($pair[3]) $($pair[1])" } }
    if (-not $sums.Count) { [void](Add-WtChild $Sync.Sums (New-WtText '없음' 'Sync.Sub')) }
    [Windows.Automation.AutomationProperties]::SetName($Sync.List, "바뀌는 것 $($sums -join ', ')".Trim())
    $Sync.From.Text = "$($Plan.File.Name), $(Format-WtShareTime (Get-WtStamp $Plan.File.Modified))"
    $Sync.Before.Visibility = 'Collapsed'; $Sync.Result.Visibility = 'Visible'
    Update-WtShareSyncGate $Sync
    $Sync.List.UpdateLayout(); Update-WtShareSyncSticky $Sync
    [void]($Sync.Apply.IsEnabled ? $Sync.Apply : $Sync.Again).Focus()
}
# 새 공유폴더의 제목 줄은 아래 끝에 붙어 있다가 제자리에 오면 목록의 것이 보인다. 바뀐 것이 많아도 놓치지 않는다
function Update-WtShareSyncSticky($Sync) {
    $show = $false; $scroll = Get-WtVisualChild $Sync.List ([Windows.Controls.ScrollViewer])
    if ($Sync.HeadRow -and $scroll) {
        # 스크롤 값은 아직 만들지 않은 줄의 높이를 어림한 것이라 쓰지 않는다. 만들어진 줄이면 놓인 자리로, 아니면 만들어진 줄보다 뒤인지로 안다
        $box = $Sync.List.ItemContainerGenerator.ContainerFromIndex($Sync.HeadAt)
        if ($box) { $show = $box.TranslatePoint([Windows.Point]::new(0, $box.ActualHeight), $scroll).Y -gt $scroll.ViewportHeight + 0.5 }
        else { $panel = Get-WtVisualChild $scroll ([Windows.Controls.VirtualizingStackPanel]); $show = $panel -and $panel.Children.Count -and $Sync.List.ItemContainerGenerator.IndexFromContainer($panel.Children[0]) -lt $Sync.HeadAt }
    }
    $Sync.Sticky.Visibility = $show ? 'Visible' : 'Collapsed'
}
function Invoke-WtShareSyncClick($Sync, $Source) {
    $row = $Source.DataContext
    switch -CaseSensitive ([string]$Source.Tag) {
        'group' { if ($row.Item) { $row.Item.Selected = [bool]$row.State.Tag } else { $Sync.Plan.PeopleSelected = [bool]$row.State.Tag } }
        'new' { $row.Item.Selected = [bool]$row.State.Tag }
        'all' { $on = @($Sync.NewRows | Where-Object { -not $_.Item.Selected }).Count -gt 0; foreach ($new in $Sync.NewRows) { $new.State.Tag = $new.Item.Selected = $on } }
        default { return }
    }
    Update-WtShareSyncGate $Sync
}
# 경로를 적으면 저절로 체크한다. 줄이 스크롤로 다시 쓰일 때도 불리므로 글이 정말 달라졌을 때만 한다
function Set-WtShareSyncPath($Sync, $Row, [string]$Text) {
    if ($Row.Kind -cne 'new' -or [string]$Row.Item.Path -ceq $Text) { return }
    $Row.Item.Path = $Text
    if (-not $Row.State.IsEnabled) { $Row.State.IsEnabled = $true; $Row.State.ToolTip = $null }
    if ($Text.Trim() -and -not $Row.Item.Selected) { $Row.State.Tag = $Row.Item.Selected = $true }
    Update-WtShareSyncGate $Sync
}
# 반영 단추와 그 옆의 말
function Update-WtShareSyncGate($Sync) {
    $plan = $Sync.Plan; $new = 0; $some = $false
    if ($plan) {
        foreach ($row in $Sync.NewRows) { if ($row.Item.Selected) { $new++ } }
        $some = [bool]($plan.PeopleCount -and $plan.PeopleSelected); foreach ($group in $plan.Groups) { if ($group.Selected) { $some = $true; break } }
        if ($Sync.HeadRow) { $Sync.HeadRow.State.Tag = $new -eq $Sync.NewRows.Count ? '모두 해제' : '모두 선택' }
    }
    $nothing = $plan -and -not $plan.Groups.Count -and -not $plan.PeopleCount
    $why = if (-not $plan) { '결과 파일을 먼저 불러오세요.' } elseif ($new -or $some -or ($nothing -and $plan.Same.Count)) { '' } else { '반영할 것을 하나 이상 체크하세요.' }
    $Sync.Apply.IsEnabled = -not $why; $Sync.Apply.ToolTip = $why ? $why : $null
    $Sync.Apply.Content = $plan -and -not $why -and -not $new -and -not $some ? '확인한 시각만 기록' : '반영'
    Set-WtStyle $Sync.Told 'T.CaptionMuted'
    $Sync.Told.Text = $new -or $some ? "$($new ? "공유폴더 ${new}개를 새로 넣습니다. " : '')대장만 바뀌고 AD는 그대로입니다." : ''
}
function Complete-WtShareSync($Sync) {
    if (-not $Sync.Plan) { return }
    # 수백 개를 한꺼번에 반영하면 1초쯤 걸린다
    $before = [Windows.Input.Mouse]::OverrideCursor; [Windows.Input.Mouse]::OverrideCursor = [Windows.Input.Cursors]::Wait
    try { $result = Apply-WtShareAdSync $Sync.Data $Sync.Plan } finally { [Windows.Input.Mouse]::OverrideCursor = $before }
    if (-not $result.Success) {
        $row = $null; if ($result.Field -clike 'path/*') { foreach ($new in $Sync.NewRows) { if ("path/$($new.Title)" -ceq $result.Field) { $row = $new } } }
        if (-not $row) { Show-WtShareSyncTold $Sync $result.Reason; return }
        $row.State.ToolTip = $result.Reason; $row.State.IsEnabled = $false
        $Sync.List.ScrollIntoView($row); $Sync.List.UpdateLayout()
        $box = $Sync.List.ItemContainerGenerator.ContainerFromItem($row); $edit = if ($box) { Get-WtVisualChild $box ([Windows.Controls.TextBox]) }
        if ($edit) { [void](Set-WtInputFocus $edit) }
        return
    }
    $after = { & $Sync.OnApplied $result }.GetNewClosure()
    if ($Sync.Window.IsVisible) { $Sync.After = $after; $Sync.Window.Close() } else { & $after }
}
function Show-WtShareSync($Sync) {
    $script:sync = $Sync
    try { Show-WtModal $Sync.Window } finally { $script:sync = $null; Stop-WtShareSyncRead $Sync }
    if ($Sync.After) { & $Sync.After }
}
# 앱을 끝낼 때: 읽던 것을 버리고 떠 있는 창을 닫는다
function Stop-WtShareDialogs {
    if ($script:sync) { Stop-WtShareSyncRead $script:sync }
    foreach ($open in $script:sync, $script:history) { if ($open -and $open.Window.IsVisible) { $open.Window.Close() } }
    if ($script:copyTimer) { $script:copyTimer.Stop() }
}

Export-ModuleMember -Function New-WtShareEditor, Save-WtShareEditor, Show-WtShareEditor, Test-WtShareEditorDirty, Close-WtShareEditor, New-WtShareHistoryWindow, Show-WtShareHistory,
    New-WtShareSyncWindow, Show-WtShareSync, Read-WtShareSyncFile, Stop-WtShareDialogs
