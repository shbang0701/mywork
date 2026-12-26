# 템플릿 목록 페이지와 설정 → 기능 → 티켓(컬럼 · 마감일 색 · 마감 임박 기준)
$ErrorActionPreference = 'Stop'

# ---- 템플릿 목록: 줄을 누르면 고치는 창이 열린다
function Show-WtTicketTemplateEditor($Data,$Template) {
    Show-WtTicketEditor (New-WtTicketEditor $Data template $Template -OnSaved { param($saved) Open-WtTicketTemplates (Get-WtTicketAppData) -Back; Set-WtTicketViewChanged -DeferBadge } -OnRemove {
        param($item)
        $data=Get-WtTicketAppData
        $result=Set-WtTicketTemplate $data -Id $item.id -Delete
        Open-WtTicketTemplates $data -Back
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Show-WtTicketNotice "「$($item.name)」 템플릿을 삭제했습니다." {
            param($id)
            $data=Get-WtTicketAppData
            $result=Restore-WtTicketTemplate $data $id
            Open-WtTicketTemplates $data -Back
            if (!$result.Success) { Show-WtTicketNotice $result.Reason }
        } $item.id
    })
}
function New-WtTicketTemplateRow($Columns,[string[]]$Cells,[switch]$Header) {
    $grid=[Windows.Controls.Grid]::new()
    for ($i=0; $i -lt $Columns.Count; $i++) {
        $col=[Windows.Controls.ColumnDefinition]::new()
        if ($Columns[$i].Width) { $col.Width=[Math]::Round((Get-WtFontScale)*$Columns[$i].Width) }
        $grid.ColumnDefinitions.Add($col)
        $cell=New-WtText $Cells[$i] ($Header ? 'Table.HeadText' : ($i ? 'Table.CellSub' : 'Table.Cell'))
        if (!$Header) { $cell.ToolTip=$Cells[$i] }
        $cell.TextTrimming='CharacterEllipsis'; $cell.TextWrapping='NoWrap'
        [Windows.Controls.Grid]::SetColumn($cell,$i)
        [void]$grid.Children.Add($cell)
    }
    $grid
}
function Open-WtTicketTemplates($Data,[switch]$Back) {
    if (!$Back) { Push-WtTicketHistory }
    $xaml=@'
<DockPanel {NS}>
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock Text="템플릿" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
  </DockPanel>
  <StackPanel x:Name="Offer" DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="28,8,16,16" Visibility="Collapsed"/>
  <Grid x:Name="Body" Margin="16,8,16,0"/>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Root=$root; $p.Data=$Data
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Add=Add-WtTicketIcon $p.Actions 0xE710 '새 템플릿' '새 템플릿 (Ctrl+N)' { param($data) Show-WtTicketTemplateEditor $data } $Data
    $templates=@(Get-WtTicketTemplates $Data)
    if ($templates.Count) {
        # 쓰는 자유 컬럼만 보인다
        $used=@(Get-WtTicketColumns $Data | Where-Object { $key=$_.key; @($templates | Where-Object { $_.$key }).Count })
        $columns=@(@{Name='이름'})+@($used | ForEach-Object { @{Name=$_.name; Width=136; Key=$_.key} })+@(@{Name='체크'; Width=72},@{Name='응답 폼'; Width=184})
        $replies=@{}; foreach ($form in (Get-WtTicketReplies $Data)) { $replies[$form.id]=$form.name }
        $table=[Windows.Controls.DockPanel]::new()
        $head=[Windows.Controls.Border]::new(); Set-WtStyle $head 'Ticket.Head'
        $p.Headers=New-WtTicketTemplateRow $columns @($columns.Name) -Header
        $head.Child=$p.Headers
        [Windows.Controls.DockPanel]::SetDock($head,'Top'); [void]$table.Children.Add($head)
        $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'List'
        [Windows.Automation.AutomationProperties]::SetName($list,'템플릿 목록')
        $list.SetResourceReference([Windows.Controls.ItemsControl]::ItemContainerStyleProperty,'Ticket.Row')
        $list.Tag=$p
        foreach ($t in $templates) {
            $item=[Windows.Controls.ListBoxItem]::new(); $item.Tag=$t
            [Windows.Automation.AutomationProperties]::SetName($item,$t.name)
            $cells=@($t.name)+@($used | ForEach-Object { Get-WtTicketClassName $Data $_.key $t.($_.key) })+@("$($t.checks.Count)줄",[string]$replies[[string]$t.reply])
            $item.Content=New-WtTicketTemplateRow $columns $cells
            [void]$list.Items.Add($item)
        }
        $list.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return' -and $s.SelectedItem) { $e.Handled=$true; Show-WtTicketTemplateEditor $s.Tag.Data $s.SelectedItem.Tag } })
        $list.Add_PreviewMouseLeftButtonDown({ param($s,$e) $s.Tag.Pressed=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource) })
        $list.Add_MouseLeftButtonUp({ param($s,$e)
            $item=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
            $pressed=$s.Tag.Pressed; $s.Tag.Pressed=$null
            if ($item -is [Windows.Controls.ListBoxItem] -and [object]::ReferenceEquals($item,$pressed)) { $e.Handled=$true; Show-WtTicketTemplateEditor $s.Tag.Data $item.Tag }
        })
        Register-WtTableHead $head $list
        [void]$table.Children.Add($list)
        [void]$p.Body.Children.Add($table)
        $list.SelectedIndex=0
        $p.List=$list
    } else { [void]$p.Body.Children.Add((New-WtEmptyState '템플릿이 없습니다.').Root) }
    # 이미 쓰던 사람에게 한 번만: 새로 시작한 사람은 처음부터 들어 있다
    if (!$Data.Starter) {
        $text=New-WtText '기본 템플릿 12개를 넣을 수 있습니다.' 'T.Sub'; $text.VerticalAlignment='Center'; [void]$p.Offer.Children.Add($text)
        foreach ($spec in @('넣기',$false),@('닫기',$true)) {
            $link=New-WtButton $spec[0]; Set-WtStyle $link ($spec[1] ? 'Checklist.ActionLinkMuted' : 'Checklist.ActionLink'); $link.Margin='8,0,0,0'
            $link.Tag=@{Data=$Data; Dismiss=$spec[1]}
            $link.Add_Click({ param($s,$e) Invoke-WtTicketStarter $s.Tag.Data -Dismiss:$s.Tag.Dismiss })
            [void]$p.Offer.Children.Add($link)
        }
        $p.Offer.Visibility='Visible'
    }
    $script:templatePage=$p
    Show-WtTicketPage 'templates' $root ($p.List ? $p.List.SelectedItem : $p.Add)
}
function Invoke-WtTicketStarter($Data,[switch]$Dismiss) {
    $result=if ($Dismiss) { Import-WtTicketStarterPack $Data -Dismiss } else { Import-WtTicketStarterPack $Data }
    Open-WtTicketTemplates $Data -Back
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    if ($Dismiss) { return }
    Set-WtTicketViewChanged -DeferBadge
    Show-WtTicketNotice "템플릿 $($result.Value.Templates)개와 응답 폼 $($result.Value.Replies)개를 넣었습니다." {
        param($data)
        $result=Import-WtTicketStarterPack $data -Undo
        Open-WtTicketTemplates $data -Back
        if (!$result.Success) { Show-WtTicketNotice $result.Reason } else { Set-WtTicketViewChanged -DeferBadge }
    } $Data
}

# ---- 설정 → 기능 → 티켓
$script:setupNames=[ordered]@{ status='상태'; created='생성일'; edited='수정일'; due='마감일'; done='완료일' }
$script:setupUi=$null
function New-WtTicketSettingRows {
    $data=Get-WtTicketAppData
    $broken=@($data.Setup,$data.Preferences | Where-Object State -eq 'error')[0]
    if ($broken) { throw $broken.Error }
    $table=New-WtStack; Set-WtStyle $table 'Setting.Table'
    $tints=New-WtStack Horizontal 8
    $days=[Windows.Controls.TextBox]::new(); Set-WtStyle $days 'Form.Input'; $days.Width=56; $days.MaxLength=2; $days.Text=[string]$data.Preferences.Due.days
    [Windows.Automation.AutomationProperties]::SetName($days,'마감 임박 기준 일수')
    $line=New-WtStack Horizontal 8; $unit=New-WtText '일 안'; $unit.VerticalAlignment='Center'; Set-WtResource $unit Foreground 'B.Text.Secondary'
    [void](Add-WtChild $line $days); [void](Add-WtChild $line $unit)
    $slot=[Windows.Controls.Grid]::new(); [void]$slot.Children.Add($tints)
    $script:setupUi=@{Data=$data; Table=$table; Tints=$tints; TintSlot=$slot; Days=$days; Rows=[ordered]@{}; TintButtons=[ordered]@{}; Fly=$null}
    # 맞는 숫자를 치는 대로 견본과 목록이 따라 바뀐다. 틀린 값은 저장하지 않고 칸을 떠날 때 전의 값으로 돌아간다
    $days.Add_TextChanged({ param($s,$e) Save-WtTicketDueDays $s })
    $days.Add_LostKeyboardFocus({ param($s,$e) $s.Text=[string]$script:setupUi.Data.Preferences.Due.days; Set-WtInputError $s '' })
    Update-WtTicketColumnTable
    Update-WtTicketTints
    @{ Group='컬럼'; Wide=$table; Action=@{ Text='컬럼 추가'; Click={ Show-WtTicketColumnDialog } } }
    @{ Label='마감일 색'; Control=$slot; Note='마감일 컬럼을 숨기면 번호에, 보이면 마감일에 칠합니다.' }
    @{ Label='마감 임박 기준'; Control=$line; Note='1 ~ 30일. 목록의 색과 필터가 같이 바뀝니다.' }
}

# 표: 기본 표시(체크) · 이름 · 선택 항목. 자유 컬럼과 사람 컬럼 줄은 누르면 편집 창
function New-WtTicketTableGrid([object[]]$Cells) {
    $grid=[Windows.Controls.Grid]::new()
    foreach ($width in 88,160,0,12) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($width) { $c.Width=$width }; $grid.ColumnDefinitions.Add($c) }
    for ($i=0; $i -lt $Cells.Count; $i++) { if ($Cells[$i]) { [Windows.Controls.Grid]::SetColumn($Cells[$i],$i); [void]$grid.Children.Add($Cells[$i]) } }
    $grid
}
function Get-WtTicketColumnSummary($Data,$Column) {
    $items=@(Get-WtTicketClasses $Data $Column.key)
    $top=$Column.parent ? (Get-WtTicketColumns $Data | Where-Object key -CEQ $Column.parent) : $null
    if ($top) { "$($top.name)별 $($items.Count)개" } elseif ($items.Count) { $items.name -join ', ' } else { '없음' }
}
function Update-WtTicketColumnTable([string]$Focus) {
    $ui=$script:setupUi; $data=$ui.Data
    $ui.Table.Children.Clear(); $ui.Rows=[ordered]@{}
    $head=[Windows.Controls.Border]::new(); Set-WtStyle $head 'Setting.TableHead'
    $head.Child=New-WtTicketTableGrid @('기본 표시','이름','선택 항목' | ForEach-Object { New-WtText $_ 'T.CaptionMuted' })
    foreach ($cell in $head.Child.Children) { $cell.VerticalAlignment='Center' }
    [void]$ui.Table.Children.Add($head)
    $free=@{}; foreach ($group in (Get-WtTicketColumns $data)) { $free[$group.key]=$group }
    $roles=@{}; foreach ($role in (Get-WtTicketRoles $data)) { $free[$role.key]=$roles[$role.key]=$role }
    $shown=@($data.Preferences.Columns.shown); $order=@($data.Preferences.Columns.order)
    foreach ($key in $order) {
        $column=$free[$key]; $name=$column ? $column.name : $script:setupNames[$key]
        if (!$name) { continue }
        $row=[Windows.Controls.Border]::new(); Set-WtStyle $row 'Setting.TableRow'
        if ($key -ceq $order[-1]) { $row.BorderThickness='0' }
        [Windows.Automation.AutomationProperties]::SetName($row,$name)
        $check=[Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Check'; $check.Margin='0'; $check.HorizontalAlignment='Left'; $check.Background=[Windows.Media.Brushes]::Transparent
        $check.Padding='0,0,8,0'
        $check.IsChecked=$key -in $shown; $check.Tag=$key
        [Windows.Automation.AutomationProperties]::SetName($check,"$name 기본 표시")
        $check.Add_Click({ param($s,$e) Set-WtTicketColumnShown $s.Tag ([bool]$s.IsChecked); $e.Handled=$true })
        $next=if ($column) { $icon=New-WtIcon 0xE76C; Set-WtStyle $icon 'Line.Glyph'; $icon }
        $grid=New-WtTicketTableGrid @($check,(New-WtText $name 'Setting.TableText'),$(if ($column) { New-WtText ($roles[$key] ? '연락처' : (Get-WtTicketColumnSummary $data $column)) 'Setting.TableSub' }),$next)
        $grip=[Windows.Controls.Border]::new(); Set-WtStyle $grip 'Setting.Grip'; $grip.ToolTip='끌어서 순서 바꾸기 (Alt+↑ · Alt+↓)'
        $mark=New-WtIcon 0xE76F; Set-WtStyle $mark 'Line.Glyph'; $grip.Child=$mark
        [Windows.Controls.DockPanel]::SetDock($grip,'Left')
        $dock=[Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add($grip); [void]$dock.Children.Add($grid)
        $row.Child=$dock
        $state=@{Key=$key; Column=$column; Row=$row; Check=$check; Grip=$grip}
        $row.Tag=$grip.Tag=$state
        if ($column) {
            $row.Cursor='Hand'
            $row.Add_MouseLeftButtonUp({ param($s,$e) if (!$script:setupUi.Drag) { $e.Handled=$true; Show-WtTicketColumnDialog $s.Tag.Key } })
        }
        $row.Add_PreviewKeyDown({ param($s,$e)
            $key=$e.Key -eq 'System' ? $e.SystemKey : $e.Key
            if ((Get-WtKeyModifiers) -eq 'Alt' -and $key -in 'Up','Down') { $e.Handled=$true; Move-WtTicketColumnRow $s.Tag.Key ($key -eq 'Up' ? -1 : 1) }
            elseif ($key -eq 'Return' -and $s.Tag.Column) { $e.Handled=$true; Show-WtTicketColumnDialog $s.Tag.Key }
        })
        $grip.Add_MouseLeftButtonDown({ param($s,$e) $e.Handled=$true; $script:setupUi.Drag=@{Key=$s.Tag.Key; To=-1}; [void]$s.CaptureMouse() })
        $grip.Add_MouseMove({ param($s,$e) if ($s.IsMouseCaptured) { Update-WtTicketColumnDrag ($e.GetPosition($script:setupUi.Table).Y) } })
        $grip.Add_MouseLeftButtonUp({ param($s,$e) $e.Handled=$true; $s.ReleaseMouseCapture(); Complete-WtTicketColumnDrag })
        $grip.Add_LostMouseCapture({ $script:setupUi.Drag=$null; Update-WtTicketDropLine -1 })
        $ui.Rows[$key]=$state
        [void]$ui.Table.Children.Add($row)
    }
    if ($Focus -and $ui.Rows[$Focus]) { $ui.Table.UpdateLayout(); [void]$ui.Rows[$Focus].Row.Focus() }
}
function Set-WtTicketColumnPreference([string[]]$Order,[string[]]$Shown) {
    $ui=$script:setupUi
    $result=Set-WtTicketPreferences $ui.Data -Columns @{order=$Order; shown=$Shown}
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return $false }
    Update-WtTicketAfterSetting
    $true
}
function Set-WtTicketColumnShown([string]$Key,[bool]$On) {
    $columns=$script:setupUi.Data.Preferences.Columns
    [void](Set-WtTicketColumnPreference $columns.order @(@($columns.shown | Where-Object { $_ -cne $Key })+@(if ($On) { $Key })))
}
function Move-WtTicketColumnTo([string]$Key,[int]$To) {
    $columns=$script:setupUi.Data.Preferences.Columns
    $order=[Collections.Generic.List[string]]::new([string[]]$columns.order)
    $from=$order.IndexOf($Key)
    if ($To -lt 0 -or $To -ge $order.Count -or $To -eq $from) { return }
    $order.RemoveAt($from); $order.Insert($To,$Key)
    if (Set-WtTicketColumnPreference $order.ToArray() $columns.shown) { Update-WtTicketColumnTable $Key }
}
function Move-WtTicketColumnRow([string]$Key,[int]$Step) { Move-WtTicketColumnTo $Key ([array]::IndexOf(@($script:setupUi.Data.Preferences.Columns.order),$Key)+$Step) }
# 끄는 동안 놓을 자리에 2 선을 보인다. 자리는 줄 가운데를 기준으로 정한다
function Update-WtTicketColumnDrag([double]$Y) {
    $ui=$script:setupUi
    if (!$ui.Drag) { return }
    $to=0
    foreach ($state in $ui.Rows.Values) {
        $top=$state.Row.TranslatePoint([Windows.Point]::new(0,0),$ui.Table).Y
        if ($Y -lt $top+$state.Row.ActualHeight/2) { break }
        $to++
    }
    $ui.Drag.To=$to
    Update-WtTicketDropLine $to
}
function Update-WtTicketDropLine([int]$At) {
    $ui=$script:setupUi
    if ($ui.DropLine) { $ui.DropLine.Host.Children.Remove($ui.DropLine.Line); $ui.DropLine=$null }
    if ($At -lt 0) { return }
    $states=@($ui.Rows.Values); $last=$At -ge $states.Count
    $target=$states[$last ? -1 : $At].Row.Child.Children[1]
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Setting.DropLine'; [Windows.Controls.Grid]::SetColumnSpan($line,4)
    $line.Margin=$last ? '-20,0,-20,-1' : '-20,-1,-20,0'; $line.VerticalAlignment=$last ? 'Bottom' : 'Top'
    [void]$target.Children.Add($line); $ui.DropLine=@{Host=$target; Line=$line}
}
function Complete-WtTicketColumnDrag {
    $ui=$script:setupUi; $drag=$ui.Drag
    $ui.Drag=$null; Update-WtTicketDropLine -1
    if (!$drag -or $drag.To -lt 0) { return }
    $from=[array]::IndexOf(@($ui.Data.Preferences.Columns.order),$drag.Key)
    Move-WtTicketColumnTo $drag.Key ($drag.To -gt $from ? $drag.To-1 : $drag.To)
}

# ---- 마감일 색과 임박 기준
function Get-WtTicketStageName([string]$Stage) { switch ($Stage) { late {'지남'} today {'오늘'} soon {"$($script:setupUi.Data.Preferences.Due.days)일 안"} } }
function Update-WtTicketTints {
    $ui=$script:setupUi; $due=$ui.Data.Preferences.Due
    if (!$ui.TintButtons.Count) {
        foreach ($stage in 'late','today','soon') {
            $button=[Windows.Controls.Button]::new(); Set-WtStyle $button 'Setting.Tint'; $button.Tag=$stage
            $box=[Windows.Controls.Border]::new(); Set-WtStyle $box 'Setting.TintBox'
            $label=New-WtText '' 'T.Sub'; $label.VerticalAlignment='Center'; $box.Child=$label
            $arrow=New-WtIcon 0xE70D; Set-WtStyle $arrow 'Line.Glyph'
            $line=New-WtStack Horizontal 8; [void](Add-WtChild $line $box); [void](Add-WtChild $line $arrow)
            $button.Content=$line
            $button.Add_Click({ param($s,$e) Open-WtTicketTint $s.Tag $s })
            $ui.TintButtons[$stage]=@{Button=$button; Box=$box; Label=$label}
            [void](Add-WtChild $ui.Tints $button)
        }
    }
    foreach ($stage in $ui.TintButtons.Keys) {
        $t=$ui.TintButtons[$stage]
        $t.Label.Text=Get-WtTicketStageName $stage
        $t.Box.Background=Get-WtColorBrush $due.$stage
        [Windows.Automation.AutomationProperties]::SetName($t.Button,"$($t.Label.Text) 색 고르기")
    }
}
function Get-WtTicketTintChoices {
    @{Name='살구'; Color=(Get-WtThemeColors)['Tint.Due']}
    $palette=Get-WtPalette
    foreach ($key in 'pink','yellow','green','sky','purple','gray') { @{Name=$palette[$key].Label; Color=$palette[$key].Tint} }
}
function Open-WtTicketTint([string]$Stage,$Anchor) {
    $ui=$script:setupUi
    if (!$ui.Fly) {
        $body=New-WtStack; $body.Margin='8'
        $ui.Swatches=New-WtStack Horizontal; [void]$body.Children.Add($ui.Swatches)
        $line=[Windows.Controls.DockPanel]::new(); $line.Margin='0,12,0,0'
        $apply=New-WtButton '넣기'; $apply.Margin='8,0,0,0'; [Windows.Controls.DockPanel]::SetDock($apply,'Right'); [void]$line.Children.Add($apply)
        $slot=[Windows.Controls.Grid]::new(); [void]$line.Children.Add($slot)
        $hex=[Windows.Controls.TextBox]::new(); Set-WtStyle $hex 'Form.Input'; Set-WtResource $hex 'FontFamily' 'Font.Mono'; $hex.MaxLength=7
        $hex.ToolTip='진한 색을 넣어도 은은하게 바꿉니다.'
        [Windows.Automation.AutomationProperties]::SetName($hex,'색 직접 넣기')
        $hint=New-WtText '#RRGGBB' 'Ticket.Hint'; $hex.Tag=$hint
        $hex.Add_TextChanged({ param($s,$e) $s.Tag.Visibility=$s.Text ? 'Collapsed' : 'Visible'; Set-WtInputError $s '' })
        $hex.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return') { $e.Handled=$true; Save-WtTicketTintText } })
        [void]$slot.Children.Add($hex); [void]$slot.Children.Add($hint); [void]$body.Children.Add($line)
        $apply.Add_Click({ Save-WtTicketTintText })
        $none=New-WtButton '색 없음'; Set-WtStyle $none 'Checklist.ActionLink'; $none.HorizontalAlignment='Left'; $none.Margin='-5,8,0,0'
        $none.Add_Click({ Save-WtTicketTint '' }); [void]$body.Children.Add($none)
        $ui.Hex=$hex; $ui.TintApply=$apply; $ui.TintNone=$none
        $ui.Fly=New-WtFly $ui.TintSlot $body 246
    }
    $ui.Stage=$Stage
    $now=[string]$ui.Data.Preferences.Due.$Stage
    $ui.Swatches.Children.Clear(); $known=$false
    foreach ($choice in (Get-WtTicketTintChoices)) {
        $on=$choice.Color -eq $now; if ($on) { $known=$true }
        $swatch=[Windows.Controls.Button]::new(); Set-WtStyle $swatch ($on ? 'Setting.Swatch.On' : 'Setting.Swatch')
        $swatch.Background=Get-WtColorBrush $choice.Color; $swatch.ToolTip=$choice.Name; $swatch.Tag=$choice.Color
        [Windows.Automation.AutomationProperties]::SetName($swatch,$choice.Name)
        $swatch.Add_Click({ param($s,$e) Save-WtTicketTint $s.Tag })
        [void]$ui.Swatches.Children.Add($swatch)
    }
    $ui.Swatches.Children[$ui.Swatches.Children.Count-1].Margin='0'
    $ui.Hex.Text=$now -and !$known ? $now : ''
    [void](Open-WtFly $ui.Fly $Anchor -Right)
}
function Save-WtTicketTintText {
    $hex=$script:setupUi.Hex; $text=$hex.Text.Trim(); if ($text -and !$text.StartsWith('#')) { $text="#$text" }
    try { $color=Resolve-WtTicketDueColor $text; if (!$color) { throw '색은 #RRGGBB 형식으로 입력해야 합니다.' } }
    catch { Set-WtInputError $hex $_.Exception.Message; [void](Set-WtInputFocus $hex); return }
    Save-WtTicketTint $color
}
function Save-WtTicketTint([string]$Color) {
    $ui=$script:setupUi
    $due=$ui.Data.Preferences.Due.Clone(); $due[$ui.Stage]=$Color
    Close-WtFly $ui.Fly -Focus
    $result=Set-WtTicketPreferences $ui.Data -Due $due
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketTints
    Update-WtTicketAfterSetting
}
function Save-WtTicketDueDays($Box) {
    $ui=$script:setupUi; $days=ConvertFrom-WtWhole ($Box.Text -match '^[0-9]{1,2}$' ? [int]$Box.Text : $null) 1 30
    Set-WtInputError $Box ($null -eq $days ? '1 ~ 30의 숫자를 넣으세요.' : '')
    if ($null -eq $days -or $days -eq $ui.Data.Preferences.Due.days) { return }
    $due=$ui.Data.Preferences.Due.Clone(); $due.days=[int]$days
    $result=Set-WtTicketPreferences $ui.Data -Due $due
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketTints
    Update-WtTicketAfterSetting
}

# ---- 컬럼 편집 창. 고르기 컬럼은 상위 컬럼을 고르면 왼쪽에서 상위 항목을 고르고 오른쪽에 그 하위 항목을 적는다
# 사람 컬럼은 항목이 없다. 추가할 때는 종류를 고르고, 편집할 때는 쓰는 곳을 보인다
function New-WtTicketColumnDialog([string]$Key) {
    $data=$script:setupUi.Data
    $columns=@(Get-WtTicketColumns $data)
    $role=$Key ? (Get-WtTicketRoles $data | Where-Object key -CEQ $Key) : $null
    $source=$role ?? ($Key ? ($columns | Where-Object key -CEQ $Key) : $null)
    $d=New-WtModal ($source ? '컬럼 편집' : '컬럼 추가')
    $d.Window.Width=640
    $d.Data=$data; $d.Key=$Key; $d.Source=$source; $d.Columns=$columns; $d.Done=$false; $d.Placed=@{}; $d.Person=[bool]$role
    $d.Body.Tag=[double]0; $d.Body.Margin='0,16,0,0'
    $isParent=$source -and @($columns | Where-Object parent -CEQ $Key).Count
    $tops=@($columns | Where-Object { $_.key -cne $Key -and !($_.parent -and $_.parent -cin $columns.key) })
    $d.Parent=($source.parent -and $source.parent -cin $tops.key) ? [string]$source.parent : ''
    # 상위가 정해져 있으면 상위 항목 아래에 보이는 것만 다룬다(뺀 상위 항목 아래는 자료가 그대로 둔다)
    $d.Items=[Collections.Generic.List[object]]::new()
    if ($source -and !$role) { foreach ($item in (Get-WtTicketClasses $data $Key)) { $d.Items.Add(@{Text=$item.name; Id=$item.id; Parent=($d.Parent ? [string]$item.parent : '')}) } }

    $grid=[Windows.Controls.Grid]::new()
    foreach ($i in 0..2) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i -eq 1) { $c.Width=16 }; $grid.ColumnDefinitions.Add($c) }
    $d.Name=[Windows.Controls.TextBox]::new(); Set-WtStyle $d.Name 'Form.Input'; $d.Name.MaxLength=20; $d.Name.Text=[string]$source.name
    [Windows.Automation.AutomationProperties]::SetName($d.Name,'이름')
    # 이유는 칸 아래에 있으므로 같은 글의 말풍선은 띄우지 않는다. 이름을 고치면 오류 표시를 지운다
    [Windows.Controls.ToolTipService]::SetIsEnabled($d.Name,$false)
    $d.Name.Add_TextChanged({ if ($script:columnDialog.NameError.Visibility -eq 'Visible') { Show-WtTicketColumnError $script:columnDialog '' } })
    $d.ParentBox=New-WtTicketCombo '상위 컬럼' '없음' @($tops | ForEach-Object { @{id=$_.key; name=$_.name} })
    $d.ParentBox.SelectedValue=$d.Parent
    if ($isParent) { $d.ParentBox.IsEnabled=$false; $d.ParentBox.ToolTip='다른 컬럼의 상위로 쓰고 있어 고를 수 없습니다.' }
    $second=if ($role) {
        $d.Usage=New-WtText (Get-WtTicketRoleUsageText $data $Key) 'Form.Value'
        @('쓰는 곳',$d.Usage)
    } elseif ($source) { @('상위 컬럼',$d.ParentBox) }
    else {
        $d.Kinds=New-WtSegmented @(@('choice','고르기'),@('person','사람')) 'choice' 'WtTicketColumnKind' { param($kind) Set-WtTicketColumnKind $script:columnDialog $kind } -Stretch
        @('종류',$d.Kinds)
    }
    $slot=0
    foreach ($pair in @('이름 (필수)',$d.Name),$second) {
        $cell=New-WtStack; [void]$cell.Children.Add((New-WtText $pair[0] 'Form.Label')); [void]$cell.Children.Add($pair[1])
        [Windows.Controls.Grid]::SetColumn($cell,$slot); $slot+=2; [void]$grid.Children.Add($cell)
    }
    $d.NameError=New-WtText '' 'T.Error'; $d.NameError.Visibility='Collapsed'; $d.NameError.Margin='0,4,0,0'; [void]$grid.Children[0].Children.Add($d.NameError)
    [void]$d.Body.Children.Add($grid)
    # 고르기 컬럼에만 있는 부분
    $d.Choice=New-WtStack; [void]$d.Body.Children.Add($d.Choice)
    if (!$source) {
        $cell=New-WtStack; $cell.Margin='0,16,0,0'; [void]$cell.Children.Add((New-WtText '상위 컬럼' 'Form.Label')); [void]$cell.Children.Add($d.ParentBox)
        [void]$d.Choice.Children.Add($cell)
    }
    $d.Panes=[Windows.Controls.Grid]::new(); $d.Panes.Margin='0,16,0,0'
    foreach ($i in 0..2) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i -eq 1) { $c.Width=16 }; $d.Panes.ColumnDefinitions.Add($c) }
    [void]$d.Choice.Children.Add($d.Panes)
    if ($role) { $d.Choice.Visibility='Collapsed' }
    $d.ErrorText=New-WtText '' 'T.Error'; $d.ErrorText.Visibility='Collapsed'; $d.ErrorText.Margin='0,4,0,0'; [void]$d.Body.Children.Add($d.ErrorText)
    if ($source) {
        $d.Remove=New-WtButton '컬럼 삭제' Danger -ToolTip '목록과 고르는 칸에서 빠집니다. 티켓에 적은 값은 남습니다.'
        if ($Key -ceq 'requester') { $d.Remove.IsEnabled=$false; $d.Remove.ToolTip='처음부터 있는 사람 컬럼이라 삭제할 수 없습니다.' }
        $d.Remove.Margin='-13,0,0,0'; $d.Remove.Tag=$d
        $d.Remove.Add_Click({ param($s,$e) $x=$s.Tag; $x.Done=$true; if ($x.Window.IsVisible) { $x.Window.Close() }; Remove-WtTicketColumnFrom $x.Key $x.Source.name })
        [void](Add-WtChild $d.LeftButtons $d.Remove)
    }
    $d.Save=New-WtButton '저장' Primary; $d.Cancel=New-WtButton '취소'
    $d.Save.IsDefault=$d.Cancel.IsCancel=$true
    $d.Save.Tag=$d.ParentBox.Tag=$d.Window.Tag=$d
    $d.Save.Add_Click({ param($s,$e) [void](Save-WtTicketColumnDialog $s.Tag) })
    [void](Add-WtChild $d.Buttons $d.Save); [void](Add-WtChild $d.Buttons $d.Cancel)
    $d.ParentBox.Add_SelectionChanged({ param($s,$e) Set-WtTicketColumnDialogParent $s.Tag ([string]$s.SelectedValue) })
    $d.Window.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; [void](Save-WtTicketColumnDialog $s.Tag) } })
    $d.Window.Add_Closing({ param($s,$e)
        $x=$s.Tag
        if ($x.Done -or $x.Initial -ceq (Get-WtTicketColumnDialogState $x)) { return }
        switch (Read-WtSaveChoice '') {
            save { $e.Cancel=$true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,[Action[object]]{ param($dialog) [void](Save-WtTicketColumnDialog $dialog) },$x) }
            discard { $x.Done=$true }
            default { $e.Cancel=$true }
        }
    })
    $d.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Name.Focus(); $s.Tag.Name.SelectAll() })
    Update-WtTicketColumnPanes $d
    $d.Initial=Get-WtTicketColumnDialogState $d
    $d
}
# 종류를 바꿔도 적던 이름과 항목은 남는다
function Set-WtTicketColumnKind($Dialog,[string]$Kind) {
    $Dialog.Person=$Kind -eq 'person'
    $Dialog.Choice.Visibility=$Dialog.Person ? 'Collapsed' : 'Visible'
    Show-WtTicketColumnError $Dialog ''
}
function Get-WtTicketRoleUsageText($Data,[string]$Key) {
    $usage=Get-WtTicketRoleUsage $Data $Key
    $parts=@(if ($usage.Tickets) { "티켓 $($usage.Tickets)개" }; if ($usage.Contacts) { "연락처 $($usage.Contacts)명" }; if ($usage.Replies) { "응답 폼 $($usage.Replies)개" })
    $parts.Count ? $parts -join ', ' : '없음'
}
function Get-WtTicketColumnDialogState($Dialog) {
    Sync-WtTicketColumnItems $Dialog
    ConvertTo-Json -Compress @($Dialog.Name.Text.Trim(),$Dialog.Person,$Dialog.Parent,$Dialog.LineEditor.Add.Text.Trim(),$Dialog.LineEditor.Box.Text,@($Dialog.Items | ForEach-Object { "$($_.Id)|$($_.Text)|$($_.Parent)" }))
}
# 오른쪽 칸의 줄(지금 상위 아래)을 전체 항목에 되돌려 넣는다. 다른 상위의 항목은 그대로 둔다
function Sync-WtTicketColumnItems($Dialog) {
    if (!$Dialog.LineEditor) { return }
    $others=@($Dialog.Items | Where-Object { $_.Parent -cne $Dialog.Now })
    foreach ($line in $Dialog.LineEditor.Lines) { $line.Parent=$Dialog.Now }
    $all=$others+$Dialog.LineEditor.Lines.ToArray()
    $Dialog.Items.Clear(); foreach ($item in $all) { $Dialog.Items.Add($item) }
}
function Get-WtTicketColumnParents($Dialog) { if ($Dialog.Parent) { Get-WtTicketClasses $Dialog.Data $Dialog.Parent } }
function Update-WtTicketColumnPanes($Dialog,[string]$Now) {
    $d=$Dialog
    $parents=@(Get-WtTicketColumnParents $d)
    $d.Now=if (!$d.Parent) { '' } elseif ($Now -and $Now -cin $parents.id) { $Now } elseif ($d.Now -and $d.Now -cin $parents.id) { $d.Now } else { [string]$parents[0].id }
    $d.Panes.Children.Clear(); $d.ParentRows=[ordered]@{}
    $column=0
    if ($d.Parent) {
        $left=New-WtStack; $top=$d.Columns | Where-Object key -CEQ $d.Parent
        [void]$left.Children.Add((New-WtText $top.name 'Form.Label'))
        $rows=New-WtStack; $rows.SetValue([Windows.Input.KeyboardNavigation]::DirectionalNavigationProperty,[Windows.Input.KeyboardNavigationMode]::Contained)
        foreach ($parent in $parents) {
            $count=@($d.Items | Where-Object Parent -CEQ $parent.id).Count
            $item=New-WtFlyItem $parent.name ($count ? "$count" : '') -On:($parent.id -ceq $d.Now)
            $item.Tag=@{Dialog=$d; Id=$parent.id}; $item.AllowDrop=$true
            $item.Add_Click({ param($s,$e) Select-WtTicketColumnParent $s.Tag.Dialog $s.Tag.Id })
            $item.Add_DragOver({ param($s,$e) $e.Effects=$e.Data.GetDataPresent('WtTicketColumnItem') -and $s.Tag.Id -cne $s.Tag.Dialog.Now ? 'Move' : 'None'; $e.Handled=$true })
            $item.Add_Drop({ param($s,$e) $e.Handled=$true; $line=$s.Tag.Dialog.Dragging; if ($line) { [void](Move-WtTicketColumnItem $s.Tag.Dialog $line $s.Tag.Id) } })
            $d.ParentRows[$parent.id]=$item
            [void]$rows.Children.Add($item)
        }
        if (!$parents.Count) { [void]$rows.Children.Add((New-WtText '상위 항목이 없습니다.' 'Fly.Group')) }
        [void]$left.Children.Add((New-WtTicketPane $rows)); [void]$d.Panes.Children.Add($left)
        $column=2
    }
    $d.Visible=[Collections.Generic.List[object]]::new()
    foreach ($item in $d.Items) { if ($item.Parent -ceq $d.Now) { $d.Visible.Add($item) } }
    $d.LineEditor=New-WtLineEditor $d.Visible '항목 추가' '항목 빼기' -MaxLength 50
    $d.LineEditor.Root.Tag=$d
    $d.LineEditor.Check={ param($text,$line) Test-WtTicketColumnItem $script:columnDialog $text $line }
    $d.LineEditor.OnError={ param($reason) Show-WtTicketColumnError $script:columnDialog $reason }
    $d.LineEditor.OnChange={ Update-WtTicketColumnCounts $script:columnDialog }
    $d.LineEditor.OnEdge={ param($line,$step) Move-WtTicketColumnItemAcross $script:columnDialog $line $step }
    $script:columnDialog=$d
    if ($d.Parent) {
        # 항목을 왼쪽 상위에 끌어 놓을 수 있다
        $d.LineEditor.Rows.Add_PreviewMouseLeftButtonDown({ param($s,$e) $script:columnDialog.DragFrom=$e.GetPosition($s); $script:columnDialog.DragRow=Get-WtTicketLineOf $e.OriginalSource })
        $d.LineEditor.Rows.Add_PreviewMouseMove({ param($s,$e)
            $x=$script:columnDialog
            if ($e.LeftButton -ne 'Pressed' -or !$x.DragRow -or $x.LineEditor.Editing) { return }
            if (($e.GetPosition($s)-$x.DragFrom).Length -lt 6) { return }
            $x.Dragging=$x.DragRow; $x.DragRow=$null
            try { [void][Windows.DragDrop]::DoDragDrop($s,[Windows.DataObject]::new('WtTicketColumnItem',$x.Dragging.Text),'Move') } finally { $x.Dragging=$null }
        })
    }
    $right=New-WtStack; [Windows.Controls.Grid]::SetColumn($right,$column); [Windows.Controls.Grid]::SetColumnSpan($right,3-$column)
    [void]$right.Children.Add((New-WtText '선택 항목' 'Form.Label')); [void]$right.Children.Add((New-WtTicketPane $d.LineEditor.Root))
    if ($d.Parent -and !$parents.Count) { $right.IsEnabled=$false }
    [void]$d.Panes.Children.Add($right)
}
function New-WtTicketPane($Content) {
    $pane=[Windows.Controls.Border]::new(); Set-WtStyle $pane 'Form.Pane'
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.Content=$Content
    $pane.Child=$scroll
    $pane
}
function Get-WtTicketLineOf($Source) {
    for ($node=$Source; $node -is [Windows.DependencyObject]; $node=[Windows.Media.VisualTreeHelper]::GetParent($node)) {
        if ($node -is [Windows.Controls.Border] -and $node.Tag -is [hashtable] -and $node.Tag.Line) { return $node.Tag.Line }
    }
}
# 이름의 오류는 이름 칸 아래, 항목의 오류는 항목 아래에 보인다
function Show-WtTicketColumnError($Dialog,[string]$Reason,$Control) {
    Set-WtInputError $Dialog.Name ''
    $Dialog.ErrorText.Visibility=$Dialog.NameError.Visibility='Collapsed'
    $line=$Control ? $Dialog.NameError : $Dialog.ErrorText
    $line.Text=$Reason; $line.Visibility=$Reason ? 'Visible' : 'Collapsed'
    if ($Control) { Set-WtInputError $Control $Reason; [void](Set-WtInputFocus $Control) }
}
function Test-WtTicketColumnItem($Dialog,[string]$Text,$Line) {
    foreach ($other in $Dialog.LineEditor.Lines) { if (![object]::ReferenceEquals($other,$Line) -and $other.Text -ieq $Text) { return '같은 이름의 항목이 있습니다.' } }
    if (!$Line -and $Dialog.LineEditor.Lines.Count -ge 100) { return '항목은 100개까지 쓸 수 있습니다.' }
    ''
}
function Update-WtTicketColumnCounts($Dialog) {
    if (!$Dialog.Parent) { return }
    $count=$Dialog.LineEditor.Lines.Count; $dock=$Dialog.ParentRows[$Dialog.Now].Content
    if ($dock.Children.Count -gt 1) { $dock.Children[0].Text=$count ? "$count" : ''; return }
    if (!$count) { return }
    $sub=New-WtText "$count" 'T.CaptionMuted'; $sub.VerticalAlignment='Center'; $sub.Margin='8,0,0,0'
    [Windows.Controls.DockPanel]::SetDock($sub,'Right'); $dock.Children.Insert(0,$sub)
}
function Select-WtTicketColumnParent($Dialog,[string]$Id) {
    if (!(Complete-WtLineEditor $Dialog.LineEditor)) { return }
    Sync-WtTicketColumnItems $Dialog
    Update-WtTicketColumnPanes $Dialog $Id
    $Dialog.Panes.UpdateLayout(); [void]$Dialog.ParentRows[$Id].Focus()
}
# 상위를 처음 정하면 모두 첫 상위 아래로. 저장하기 전에 되돌리면 있던 자리로 돌아간다
function Set-WtTicketColumnDialogParent($Dialog,[string]$Parent) {
    if ($Parent -ceq $Dialog.Parent) { return }
    [void](Close-WtLine $Dialog.LineEditor -Discard)
    Sync-WtTicketColumnItems $Dialog
    $places=[Collections.Generic.List[object]]::new(); foreach ($item in $Dialog.Items) { $places.Add(@($item,$item.Parent)) }
    $Dialog.Placed[$Dialog.Parent]=$places
    $Dialog.Parent=$Parent; $Dialog.Now=''
    $parents=@(Get-WtTicketColumnParents $Dialog)
    foreach ($item in $Dialog.Items) {
        $before=$Dialog.Placed[$Parent] | Where-Object { [object]::ReferenceEquals($_[0],$item) } | Select-Object -First 1
        $item.Parent=if (!$Parent) { '' } elseif ($before) { $before[1] } else { [string]$parents[0].id }
    }
    $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog
}
function Move-WtTicketColumnItem($Dialog,$Line,[string]$To,[switch]$First) {
    if ($To -ceq $Dialog.Now) { return $false }
    if (@($Dialog.Items | Where-Object { $_.Parent -ceq $To -and $_.Text -ieq $Line.Text }).Count) { Show-WtTicketColumnError $Dialog '옮길 곳에 같은 이름의 항목이 있습니다.'; return $false }
    Remove-WtLine $Dialog.LineEditor $Line
    Sync-WtTicketColumnItems $Dialog
    $Line.Parent=$To
    if ($First) { $Dialog.Items.Insert(0,$Line) } else { $Dialog.Items.Add($Line) }
    $now=$Dialog.Now; $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog $now
    $true
}
# 맨 끝에서 한 번 더 누르면 옆 상위로 넘어간다
function Move-WtTicketColumnItemAcross($Dialog,$Line,[int]$Step) {
    if (!$Dialog.Parent) { return }
    $ids=@($Dialog.ParentRows.Keys); $to=[array]::IndexOf($ids,$Dialog.Now)+$Step
    if ($to -lt 0 -or $to -ge $ids.Count -or !(Move-WtTicketColumnItem $Dialog $Line $ids[$to] -First:($Step -gt 0))) { return }
    $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog $ids[$to]
    $Dialog.Panes.UpdateLayout()
    $row=$Dialog.LineEditor.Rows.Children | Where-Object { [object]::ReferenceEquals($_.Tag.Line,$Line) } | Select-Object -First 1
    if ($row) { [void]$row.Tag.Text.Focus() }
}
function Save-WtTicketColumnDialog($Dialog) {
    $d=$Dialog; $name=$d.Name.Text.Trim(); $before=[string]$d.Source.name
    if (!$d.Person -and !(Complete-WtLineEditor $d.LineEditor)) { return $false }
    if (!$name) { Show-WtTicketColumnError $d '이름을 입력하세요.' $d.Name; return $false }
    $result=if ($d.Person) {
        $d.Key ? (Set-WtTicketColumn $d.Data rename $d.Key $name) : (Set-WtTicketColumn $d.Data add -Name $name -Kind person)
    } else {
        Sync-WtTicketColumnItems $d
        Save-WtTicketColumn $d.Data $d.Key $name $d.Parent @($d.Items | ForEach-Object { @{id=$_.Id; name=$_.Text; parent=$_.Parent} })
    }
    if (!$result.Success) { Show-WtTicketColumnError $d $result.Reason ($result.Reason -match '컬럼' ? $d.Name : $null); return $false }
    # 새 사람 컬럼도 목록에서 표시를 바꿔 둔 사람에게 바로 보인다(고르기 컬럼은 자료가 한다)
    $view=$d.Data.Preferences.View
    if ($d.Person -and !$d.Key -and $null -ne $view) { [void](Set-WtTicketPreferences $d.Data -View (@($view)+$result.Value.key)) }
    $d.Done=$true
    if ($d.Window.IsVisible) { $d.Window.Close() }
    Update-WtTicketColumnTable $result.Value.key
    Update-WtTicketAfterSetting
    if ($before -and $before -cne $name) { Show-WtTicketRenamed $result.Value.key $before $name }
    $true
}
# 응답 폼은 고치지 않는다. 옛 이름으로 쓴 {이름}도 자료가 계속 채운다
function Show-WtTicketRenamed([string]$Key,[string]$Before,[string]$Now) {
    $final=[int]$Now[-1]-0xAC00; $final=$final -ge 0 -and $final -lt 11172 ? $final % 28 : 0   # 끝 글자의 받침. 없거나 ㄹ(8)이면 「로」
    Show-WtSettingNotice "「$Before」 컬럼의 이름을 「$Now」$($final -in 0,8 ? '로' : '으로') 바꿨습니다." {
        param($old)
        $result=Set-WtTicketColumn $script:setupUi.Data rename $old.Key $old.Name
        if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
        Update-WtTicketColumnTable $old.Key
        Update-WtTicketAfterSetting
    } @{Key=$Key; Name=$Before}
}
function Show-WtTicketColumnDialog([string]$Key) { Show-WtModal (New-WtTicketColumnDialog $Key).Window }
# 묻지 않고 지우고 되돌릴 수 있게 한다. 티켓에 적은 값은 남는다
function Remove-WtTicketColumnFrom([string]$Key,[string]$Name) {
    $data=$script:setupUi.Data
    $before=@{Key=$Key; Order=@($data.Preferences.Columns.order); Shown=@($data.Preferences.Columns.shown); View=$data.Preferences.View}
    $left=(Get-WtTicketRoleUsage $data $Key).Tickets
    $result=Set-WtTicketColumn $data remove $Key
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketColumnTable
    Update-WtTicketAfterSetting
    Show-WtSettingNotice "「$Name」 컬럼을 삭제했습니다.$($left ? " 티켓 ${left}개에 남아 있습니다." : '')" {
        param($before)
        $data=$script:setupUi.Data
        $result=Set-WtTicketColumn $data restore $before.Key
        if ($result.Success) { $result=Set-WtTicketPreferences $data -Columns @{order=$before.Order; shown=$before.Shown} -View $before.View }
        if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
        Update-WtTicketColumnTable $before.Key
        Update-WtTicketAfterSetting
    } $before
}

Export-ModuleMember -Function Open-WtTicketTemplates, Show-WtTicketTemplateEditor, New-WtTicketSettingRows
