# 고치는 창 하나: 새 티켓 · 티켓 편집 · 템플릿 편집이 같이 쓴다(폭 720, 칸 세 열). 창 틀은 연락처 편집(TicketPeople.psm1)도 쓴다.
# 창은 값만 모으고, 저장한 뒤 할 일(OnSaved · OnRemove)은 부른 화면이 정한다.
$ErrorActionPreference = 'Stop'
$script:editor=$null   # 떠 있는 창

function New-WtTicketCombo([string]$Label,[string]$First,$Choices) {
    $box=[Windows.Controls.ComboBox]::new()
    Set-WtStyle $box 'Combo'
    $box.SelectedValuePath='Tag'
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($box,$true)
    [Windows.Automation.AutomationProperties]::SetName($box,$Label)
    Set-WtTicketComboItems $box $First $Choices
    $box
}
function Set-WtTicketComboItems($Box,[string]$First,$Choices,[string]$Value) {
    $Box.Items.Clear()
    foreach ($choice in @(@{id='';name=$First}) + @($Choices)) {
        if (!$choice) { continue }
        $option=[Windows.Controls.ComboBoxItem]::new()
        $option.Content=$choice.name
        $option.Tag=[string]$choice.id
        [void]$Box.Items.Add($option)
    }
    $Box.SelectedValue=$Value
    if ($Box.SelectedIndex -lt 0) { $Box.SelectedIndex=0 }
}
function ConvertTo-WtTicketFormDate([string]$Text) {
    $value=$Text.Trim()
    if (!$value) { return }
    if ($value -match '^\d{2}[-/]\d{2}$') { $value="$([datetime]::Today.Year)-" + $value.Replace('/','-') }
    $date=[datetime]::MinValue
    if ([datetime]::TryParseExact($value,[string[]]@('yyyy-MM-dd','yyyyMMdd'),[cultureinfo]::InvariantCulture,'None',[ref]$date)) { $date }
}

# ---- 창 틀: 큰 제목 아래에 같은 폭의 열을 두고(Add-WtTicketEditField), 맨 아래에 저장 · 취소와 왼쪽의 삭제를 둔다
function New-WtTicketEditorFrame([string]$Heading,[double]$Width,[int]$Across=3) {
    $ed=New-WtModal $Heading
    $ed.Window.Width=$Width
    $ed.Fields=[ordered]@{}; $ed.Done=$false; $ed.Slot=0; $ed.Across=$Across
    $ed.Body.Tag=[double]0; $ed.Body.Margin='0,16,0,0'
    $ed.Grid=[Windows.Controls.Grid]::new()
    foreach ($i in 0..($Across*2-2)) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i % 2) { $c.Width=16 }; $ed.Grid.ColumnDefinitions.Add($c) }
    [void]$ed.Body.Children.Add($ed.Grid)
    # 칸의 글을 고치면 오류 표시를 지운다
    $ed.Grid.Tag=$ed
    $ed.Grid.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,[Windows.Controls.TextChangedEventHandler]{ param($s,$e) if ($s.Tag.ErrorText.Text) { Show-WtTicketEditorError $s.Tag '' } })
    # 오류 한 줄은 틀린 칸 바로 아래로 옮겨 다닌다. 칸이 없는 오류는 부르는 쪽이 넣어 둔 자리에 보인다
    $ed.ErrorText=New-WtText '' 'T.Error'; $ed.ErrorText.Visibility='Collapsed'; $ed.ErrorText.Margin='0,4,0,0'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ed.ErrorText,'Assertive')
    $ed
}
<#
단추 줄과 닫기. 고친 채 닫으면 저장할지 묻고, 저장하지 못하면 닫지 않는다. 칸을 다 채운 뒤에 부른다
$What: 앱을 끝낼 때 묻는 글에 쓰는 이름. $Commit { param($Editor) } → 저장했으면 $true. $State { param($Editor) } → 지금 값을 이은 글
#>
function Complete-WtTicketEditorFrame($Editor,[string]$What,$First,[scriptblock]$Commit,[scriptblock]$State,[string]$RemoveText,[scriptblock]$OnRemove) {
    $ed=$Editor
    $ed.What=$What; $ed.First=$First; $ed.Commit=$Commit; $ed.State=$State; $ed.OnRemove=$OnRemove
    $ed.ErrorHome=$ed.ErrorText.Parent; $ed.ErrorAt=$ed.ErrorHome.Children.IndexOf($ed.ErrorText)
    # 이유는 칸 아래에 있으므로 같은 글의 말풍선은 띄우지 않는다(이유를 덮는다)
    foreach ($box in $ed.Fields.Values) { if ($box -is [Windows.Controls.TextBox]) { [Windows.Controls.ToolTipService]::SetIsEnabled($box,$false) } }
    if ($OnRemove) {
        $ed.Remove=New-WtButton $RemoveText Danger
        $ed.Remove.Margin='-13,0,0,0'; $ed.Remove.Tag=$ed
        $ed.Remove.Add_Click({ param($s,$e) $x=$s.Tag; Complete-WtTicketEditor $x { & $x.OnRemove $x.Item }.GetNewClosure() })
        [void](Add-WtChild $ed.LeftButtons $ed.Remove)
    }
    $ed.Save=New-WtButton '저장' Primary; $ed.Cancel=New-WtButton '취소'
    $ed.Save.IsDefault=$ed.Cancel.IsCancel=$true
    $ed.Save.Tag=$ed.Window.Tag=$ed
    $ed.Save.Add_Click({ param($s,$e) [void](& $s.Tag.Commit $s.Tag) })
    [void](Add-WtChild $ed.Buttons $ed.Save); [void](Add-WtChild $ed.Buttons $ed.Cancel)
    $ed.Window.MaxHeight=[Math]::Max(480,[Windows.SystemParameters]::WorkArea.Height-48)
    $ed.Window.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; [void](& $s.Tag.Commit $s.Tag) } })
    $ed.Window.Add_Closing({ param($s,$e)
        $x=$s.Tag
        if ($x.Done -or !(Test-WtTicketEditorChanged $x)) { return }
        switch (Read-WtSaveChoice '') {
            save { $e.Cancel=$true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,[Action[object]]{ param($editor) [void](& $editor.Commit $editor) },$x) }
            discard { $x.Done=$true }
            default { $e.Cancel=$true }
        }
    })
    $ed.Window.Add_ContentRendered({ param($s,$e) $x=$s.Tag; [void]$x.First.Focus(); if ($x.Item) { $x.First.SelectAll() } })
    $ed.Initial=& $State $ed
}

<#
$Mode: new(새 티켓) · edit(티켓 $Item 편집) · template(템플릿 $Item 편집, 없으면 새 템플릿)
결과: @{ Window; Title; Fields(이름 → 칸); Free(컬럼 키 → 고르기 칸); People(새 티켓의 사람 @{ Role; Contact; Name }); Lines; LineEditor; Save; Cancel; Remove; ErrorText; … }
#>
function New-WtTicketEditor($Data,[ValidateSet('new','edit','template')][string]$Mode,$Item,[scriptblock]$OnSaved,[scriptblock]$OnRemove) {
    $isTemplate=$Mode -eq 'template'
    $heading=switch ($Mode) { new {'새 티켓'} edit {'티켓 편집'} template { $Item ? '템플릿 편집' : '새 템플릿' } }
    $ed=New-WtTicketEditorFrame $heading 720
    $ed.Data=$Data; $ed.Mode=$Mode; $ed.Item=$Item; $ed.OnSaved=$OnSaved
    $ed.Free=[ordered]@{}; $ed.Filled=@{}
    $ed.Columns=@(Get-WtTicketColumns $Data)
    $title=[Windows.Controls.TextBox]::new(); Set-WtStyle $title 'Form.Input'; $title.MaxLength=$isTemplate ? 100 : 200
    $title.Text=$isTemplate ? $Item.name : $Item.title
    $ed.Fields.Title=$title
    if ($isTemplate) {
        Add-WtTicketEditField $ed '이름 (필수)' $title 2
        $ed.Fields.Reply=New-WtTicketCombo '응답 폼' '없음' @(Get-WtTicketReplies $Data)
        $ed.Fields.Reply.SelectedValue=[string]$Item.reply
        if ($ed.Fields.Reply.SelectedIndex -lt 0) { $ed.Fields.Reply.SelectedIndex=0 }
        Add-WtTicketEditField $ed '응답 폼' $ed.Fields.Reply
    } else {
        Add-WtTicketEditField $ed '제목 (필수)' $title 3
        $ed.Templates=@{}
        if ($Mode -eq 'new') {
            Add-WtTicketEditField $ed '사람' (New-WtTicketPeopleInput $ed) 3
            $templates=@(Get-WtTicketTemplates $Data)
            foreach ($template in $templates) { $ed.Templates[$template.id]=$template }
            $combo=New-WtTicketCombo '템플릿' '없음' $templates
            $combo.Tag=$ed
            $combo.Add_SelectionChanged({ param($s,$e) Use-WtTicketEditorTemplate $s.Tag })
        } else {
            $combo=New-WtTicketCombo '템플릿' ($Item.template.name ? $Item.template.name : '없음') @()
            $combo.IsEnabled=$false; $combo.ToolTip='만든 뒤에는 바꿀 수 없습니다.'
        }
        $ed.Fields.Template=$combo
        Add-WtTicketEditField $ed '템플릿' $combo 2
        Add-WtTicketEditField $ed '마감일' (New-WtTicketDueInput $ed ([string]$Item.due))
    }
    foreach ($column in $ed.Columns) {
        $combo=New-WtTicketCombo $column.name '없음' @()
        $combo.Tag=@{Editor=$ed; Key=$column.key}
        $ed.Free[$column.key]=$combo
        Add-WtTicketEditField $ed $column.name $combo
    }
    $ed.Applying=$true
    foreach ($column in $ed.Columns) { if (!(Get-WtTicketEditorParent $ed $column)) { Update-WtTicketEditorColumn $ed $column ([string]$Item.($column.key)) } }
    foreach ($column in $ed.Columns) { if (Get-WtTicketEditorParent $ed $column) { Update-WtTicketEditorColumn $ed $column ([string]$Item.($column.key)) } }
    $ed.Applying=$false
    foreach ($combo in $ed.Free.Values) {
        $combo.Add_SelectionChanged({ param($s,$e) if (!$s.Tag.Editor.Applying) { Update-WtTicketEditorChildren $s.Tag.Editor $s.Tag.Key } })
    }
    [void]$ed.Body.Children.Add($ed.ErrorText)   # 칸 아래, 체크 위

    $head=New-WtSectionHead '체크'; $head.Root.Margin='0,20,0,0'; [void]$ed.Body.Children.Add($head.Root)
    $sources=@(Get-WtRelatedSource)
    if ($sources.Count) {
        $ed.CheckImport=Add-WtSectionAction $head (Get-WtTicketImportLabel $sources) { param($e) Import-WtTicketEditorChecks $e } $ed '원본을 유지한 채 체크 항목 사본만 가져옵니다.'
        [Windows.Automation.AutomationProperties]::SetAutomationId($ed.CheckImport,'Ticket-EditorCheckImport')
    }
    $ed.Lines=[Collections.Generic.List[object]]::new()
    $checks=if ($isTemplate) { if ($Item) { Get-WtTicketTemplateChecks $Item } } elseif ($Item) { (Get-WtTicketEditorDetail $Data $Item.id).Checks }
    foreach ($line in $checks) { if ($line.text -is [string]) { $ed.Lines.Add((New-WtTicketEditorLine $line)) } }
    $ed.LineEditor=New-WtLineEditor $ed.Lines '줄 추가' '줄 빼기' -Notes -MaxLength 200
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.MaxHeight=320; $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.Margin='-8,0'
    $scroll.Content=$ed.LineEditor.Root
    [void]$ed.Body.Children.Add($scroll)

    Complete-WtTicketEditorFrame $ed '티켓' $title { param($e) Save-WtTicketEditor $e } { param($e) Get-WtTicketEditorState $e } `
        ($isTemplate ? '템플릿 삭제' : '티켓 삭제') ($Item ? $OnRemove : $null)
    $ed
}
function Get-WtTicketEditorDetail($Data,[string]$Id) { if ($Data.Detail.Id -ceq $Id) { $Data.Detail } else { Open-WtTicketDetail $Data $Id } }
function New-WtTicketEditorLine($Line,[switch]$Template) { @{Text=[string]$Line.text; Note=[string]$Line.note; At=$Line.at; Own=$false; Template=[bool]$Template} }

# 칸을 열에 차례로 놓는다. 자리가 모자라면 다음 줄로
function Add-WtTicketEditField($Editor,[string]$Label,$Control,[int]$Span=1) {
    $grid=$Editor.Grid; $across=$Editor.Across
    if ($Editor.Slot % $across + $Span -gt $across) { $Editor.Slot+=$across-$Editor.Slot % $across }
    $row=[Math]::Floor($Editor.Slot/$across)
    while ($grid.RowDefinitions.Count -le $row) { $r=[Windows.Controls.RowDefinition]::new(); $r.Height='Auto'; $grid.RowDefinitions.Add($r) }
    $cell=New-WtStack
    if ($row) { $cell.Margin='0,16,0,0' }
    $name=New-WtText $Label 'Form.Label'; $name.ToolTip=$Label.Length -gt 14 ? $Label : $null
    [void]$cell.Children.Add($name); [void]$cell.Children.Add($Control)
    if (![Windows.Automation.AutomationProperties]::GetName($Control)) { [Windows.Automation.AutomationProperties]::SetName($Control,$Label) }
    [Windows.Controls.Grid]::SetRow($cell,$row); [Windows.Controls.Grid]::SetColumn($cell,($Editor.Slot % $across)*2); [Windows.Controls.Grid]::SetColumnSpan($cell,$Span*2-1)
    [void]$grid.Children.Add($cell)
    $Editor.Slot+=$Span
}
function New-WtTicketDueInput($Editor,[string]$Text) {
    $xaml=@'
<Grid {NS} AutomationProperties.Name="마감일 칸">
  <TextBox x:Name="Due" Style="{DynamicResource Form.Input}" AutomationProperties.Name="마감일" Padding="8,0,32,0" Typography.NumeralAlignment="Tabular"/>
  <TextBlock x:Name="Hint" Text="없음" Style="{DynamicResource Ticket.Hint}"/>
  <Button x:Name="Calendar" Style="{DynamicResource Ticket.Calendar}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE787;" FontSize="14"/></Button>
</Grid>
'@
    $root=ConvertFrom-WtXaml $xaml
    $parts=Get-WtNamedElements $root $xaml
    $due=$parts.Due
    $due.Tag=$parts.Hint
    $due.Add_TextChanged({ param($s,$e) $s.Tag.Visibility=if ($s.Text) {'Collapsed'} else {'Visible'} })
    $due.Text=$Text
    $Editor.Fields.Due=$due; $Editor.Calendar=$parts.Calendar
    $popup=[Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen=$false; $popup.Placement='Bottom'; $popup.PlacementTarget=$root
    [void]$root.Children.Add($popup)
    $Editor.Picker=New-WtDayPicker $popup ({ param($date) $due.Text=$date.ToString('yyyy-MM-dd'); [void]$due.Focus() }.GetNewClosure())
    $parts.Calendar.Tag=$root.Tag=$Editor
    $parts.Calendar.Add_Click({ param($s,$e) Open-WtTicketEditorCalendar $s.Tag })
    $root.Add_PreviewKeyDown({ param($s,$e)
        if ($s.Tag.Picker.Popup.IsOpen) { return }
        if ($e.Key -eq 'F4' -or ($e.SystemKey -eq 'Down' -and (Get-WtKeyModifiers) -eq 'Alt')) { Open-WtTicketEditorCalendar $s.Tag; $e.Handled=$true }
    })
    $root
}
function Open-WtTicketEditorCalendar($Editor) { Open-WtDayPicker $Editor.Picker (ConvertTo-WtTicketFormDate $Editor.Fields.Due.Text) ([datetime]::Today) }

# ---- 사람: 고른 사람은 「역할: 이름」 칩이다. 칩의 글은 역할 고르기, ×는 빼기. 연락처는 저장할 때 만든다
function New-WtTicketPeopleInput($Editor) {
    $slot=[Windows.Controls.Grid]::new()
    $frame=[Windows.Controls.Border]::new(); Set-WtStyle $frame 'Ticket.Tokens'
    $wrap=[Windows.Controls.WrapPanel]::new(); $wrap.Margin='0,0,0,-4'; $frame.Child=$wrap
    $box=[Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Ticket.TokenInput'
    [Windows.Automation.AutomationProperties]::SetName($box,'사람 이름')
    [void]$wrap.Children.Add($box); [void]$slot.Children.Add($frame)
    $Editor.People=[Collections.Generic.List[object]]::new()
    $Editor.Tokens=$wrap; $Editor.PersonFrame=$frame; $Editor.PersonBox=$box
    $Editor.Finder=New-WtPersonFinder $slot $box $Editor.Data $frame { param($pick,$ed) Add-WtTicketToken $ed $pick } $Editor
    $Editor.RoleFly=New-WtRolePicker $slot
    $frame.Add_MouseLeftButtonDown({ param($s,$e) $e.Handled=$true; [void]$s.Child.Children[$s.Child.Children.Count-1].Focus() })
    $slot
}
function Update-WtTicketTokens($Editor) {
    $chips=$Editor.Tokens.Children
    while ($chips.Count -gt 1) { $chips.RemoveAt(0) }   # 글 칸은 남겨 두어 포커스를 잃지 않는다
    $names=@{}; foreach ($role in (Get-WtTicketRoles $Editor.Data)) { $names[$role.key]=$role.name }
    foreach ($person in $Editor.People) {
        $chip=New-WtFilterChip "$($names[$person.Role]): $($person.Name)" -Open
        $chip.Root.Margin='0,0,4,4'
        $chip.Open.ToolTip='역할 바꾸기'; $chip.Remove.ToolTip='빼기'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($person.Name) 빼기")
        $person.Chip=$chip.Root
        $chip.Open.Tag=$chip.Remove.Tag=@{Editor=$Editor; Person=$person}
        $chip.Open.Add_Click({ param($s,$e) Open-WtTicketTokenRole $s.Tag.Editor $s.Tag.Person })
        $chip.Remove.Add_Click({ param($s,$e) $x=$s.Tag; [void]$x.Editor.People.Remove($x.Person); Show-WtTicketEditorError $x.Editor ''; Update-WtTicketTokens $x.Editor; [void]$x.Editor.PersonBox.Focus() })
        $chips.Insert($chips.Count-1,$chip.Root)
    }
}
# 그 사람이 다른 칩으로 이미 들어 있는 역할들
function Get-WtTicketTokenTaken($Editor,$Person) {
    ,@(foreach ($other in $Editor.People) {
        if (![object]::ReferenceEquals($other,$Person) -and $other.Contact -ceq $Person.Contact -and ($Person.Contact -or $other.Name -ieq $Person.Name)) { $other.Role }
    })
}
function Add-WtTicketToken($Editor,$Pick) {
    $person=@{Contact=[string]$Pick.Contact.id; Name=($Pick.Contact ? $Pick.Contact.name : $Pick.Name); Role=''; Chip=$null}
    $taken=Get-WtTicketTokenTaken $Editor $person
    $role=Get-WtPersonRole $Editor.Data $Pick.Contact $taken
    if ($role.Key -cin $taken) { Show-WtTicketEditorError $Editor '같은 역할에 같은 연락처가 있습니다.' $Editor.PersonBox; return }
    Show-WtTicketEditorError $Editor ''
    $person.Role=$role.Key; $Editor.People.Add($person)
    $Editor.PersonBox.Clear()
    Update-WtTicketTokens $Editor
    if ($role.Ask) { Open-WtTicketTokenRole $Editor $person }
}
function Open-WtTicketTokenRole($Editor,$Person) {
    $Editor.Tokens.UpdateLayout()
    [void](Open-WtRolePicker $Editor.RoleFly $Editor.Data $Person.Chip $Person.Role (Get-WtTicketTokenTaken $Editor $Person) {
        param($key,$x)
        Show-WtTicketEditorError $x.Editor ''
        $x.Person.Role=$key
        Update-WtTicketTokens $x.Editor
    } @{Editor=$Editor; Person=$Person} $Editor.PersonBox)
}

# ---- 자유 컬럼: 하위는 상위를 고르기 전에 고를 수 없고, 상위를 바꾸면 비운다
function Get-WtTicketEditorParent($Editor,$Column) { if ($Column.parent) { $Editor.Columns | Where-Object key -CEQ $Column.parent | Select-Object -First 1 } }
function Update-WtTicketEditorColumn($Editor,$Column,[string]$Value) {
    $combo=$Editor.Free[$Column.key]
    $parent=Get-WtTicketEditorParent $Editor $Column
    $top=$parent ? [string]$Editor.Free[$parent.key].SelectedValue : ''
    if ($parent -and !$top -and !$Value) {
        Set-WtTicketComboItems $combo "$($parent.name) 먼저 고르기" @()
        $combo.IsEnabled=$false
        return
    }
    # 쓰던 값은 뺐거나 다른 상위로 옮긴 항목이어도 그대로 보인다
    $choices=@($parent ? (Get-WtTicketClasses $Editor.Data $Column.key -Parent $top | Where-Object { $top }) : (Get-WtTicketClasses $Editor.Data $Column.key))
    if ($Value -and $Value -cnotin $choices.id) { $choices+=@(Get-WtTicketClasses $Editor.Data $Column.key -All | Where-Object id -CEQ $Value) }
    Set-WtTicketComboItems $combo '없음' $choices $Value
    $combo.IsEnabled=$true
}
function Update-WtTicketEditorChildren($Editor,[string]$Key) {
    $Editor.Applying=$true
    try { foreach ($column in $Editor.Columns) { if ($column.parent -ceq $Key) { Update-WtTicketEditorColumn $Editor $column '' } } } finally { $Editor.Applying=$false }
}

# ---- 템플릿: 앞 템플릿이 채운 것만 바꾸고, 직접 쓰거나 고른 것은 그대로 둔다
function Test-WtTicketEditorOwn($Editor,[string]$Key) {
    $value=[string]$Editor.Free[$Key].SelectedValue
    if ($value -and $value -cne [string]$Editor.Filled[$Key]) { return $true }
    # 하위를 직접 골랐으면 그 상위도 직접 고른 것으로 친다
    foreach ($column in $Editor.Columns) { if ($column.parent -ceq $Key -and (Test-WtTicketEditorOwn $Editor $column.key)) { return $true } }
    $false
}
function Use-WtTicketEditorTemplate($Editor) {
    $template=$Editor.Templates[[string]$Editor.Fields.Template.SelectedValue]
    [void](Close-WtLine $Editor.LineEditor)
    $own=@($Editor.Columns | Where-Object { Test-WtTicketEditorOwn $Editor $_.key } | ForEach-Object key)
    $filled=@{Title=[string]$template.name}
    $Editor.Applying=$true
    try {
        foreach ($column in @($Editor.Columns | Sort-Object -Stable { [bool]$_.parent })) {
            $value=$column.key -cin $own ? [string]$Editor.Free[$column.key].SelectedValue : [string]$template.($column.key)
            if ($value -and $column.key -cnotin $own) {
                $parent=Get-WtTicketEditorParent $Editor $column
                $item=Get-WtTicketClasses $Editor.Data $column.key | Where-Object id -CEQ $value
                if (!$item -or ($parent -and $item.parent -cne [string]$Editor.Free[$parent.key].SelectedValue)) { $value='' }
            }
            Update-WtTicketEditorColumn $Editor $column $value
            if ($column.key -cnotin $own) { $filled[$column.key]=$value }
        }
    } finally { $Editor.Applying=$false }
    $title=$Editor.Fields.Title
    if (!$title.Text.Trim() -or $title.Text -ceq [string]$Editor.Filled.Title) { $title.Text=$filled.Title }
    $kept=@($Editor.Lines | Where-Object { !$_.Template -or $_.Own })
    $Editor.Lines.Clear()
    if ($template) { foreach ($line in (Get-WtTicketTemplateChecks $template)) { $Editor.Lines.Add((New-WtTicketEditorLine $line -Template)) } }
    foreach ($line in $kept) { $Editor.Lines.Add($line) }
    $Editor.Filled=$filled
    Update-WtLineEditor $Editor.LineEditor
}
function Import-WtTicketEditorChecks($Editor) {
    $picked=Select-WtTicketChecklistFromSource
    if ($null -eq $picked) { return }
    if ($picked.Error) { Show-WtTicketEditorError $Editor $picked.Error; return }
    Show-WtTicketEditorError $Editor ''
    [void](Close-WtLine $Editor.LineEditor)
    foreach ($text in $picked.Lines) { $line=New-WtTicketEditorLine @{text=$text}; $line.Own=$true; $Editor.Lines.Add($line) }
    Update-WtLineEditor $Editor.LineEditor
}

# ---- 저장
function Show-WtTicketEditorError($Editor,[string]$Reason,$Control) {
    foreach ($box in $Editor.Fields.Values) { Set-WtInputError $box '' }
    if ($Reason) {
        $cell=$Control
        while ($cell -and ![object]::ReferenceEquals($cell.Parent,$Editor.Grid)) { $cell=$cell.Parent }
        $Editor.ErrorText.Parent.Children.Remove($Editor.ErrorText)
        if ($cell) { [void]$cell.Children.Add($Editor.ErrorText) } else { $Editor.ErrorHome.Children.Insert($Editor.ErrorAt,$Editor.ErrorText) }
    }
    $Editor.ErrorText.Text=$Reason
    $Editor.ErrorText.Visibility=$Reason ? 'Visible' : 'Collapsed'
    # 사람 칸은 칩과 글 칸을 감싼 상자가 선을 그린다
    if ($Editor.PersonFrame) { $Editor.PersonFrame.Tag=$null }
    if ($Control -and [object]::ReferenceEquals($Control,$Editor.PersonBox)) { $Editor.PersonFrame.Tag='error'; [void]$Control.Focus(); return }
    if ($Control) { Set-WtInputError $Control $Reason; [void](Set-WtInputFocus $Control) }
}
function Get-WtTicketEditorState($Editor) {
    $lines=@(foreach ($line in $Editor.Lines) {
        if ([object]::ReferenceEquals($Editor.LineEditor.Editing,$line)) { "$($Editor.LineEditor.Box.Text.Trim())`t$($Editor.LineEditor.NoteBox.Text.TrimEnd())" } else { "$($line.Text)`t$($line.Note)" }
    }) + $Editor.LineEditor.Add.Text.Trim()
    $people=@(foreach ($person in $Editor.People) { "$($person.Role)`t$($person.Contact)`t$($person.Name)" })+[string]$Editor.PersonBox.Text
    ConvertTo-Json -Compress @(@($Editor.Fields.Values)+@($Editor.Free.Values) | ForEach-Object { $_ -is [Windows.Controls.TextBox] ? $_.Text.Trim() : [string]$_.SelectedValue }; $lines; $people)
}
function Test-WtTicketEditorChanged($Editor) { $Editor.Initial -cne (& $Editor.State $Editor) }
function Save-WtTicketEditor($Editor) {
    $fields=$Editor.Fields; $isTemplate=$Editor.Mode -eq 'template'
    if (!(Complete-WtLineEditor $Editor.LineEditor)) { return $false }
    $title=$fields.Title.Text.Trim()
    if (!$title) { Show-WtTicketEditorError $Editor ($isTemplate ? '이름을 입력하세요.' : '제목을 입력하세요.') $fields.Title; return $false }
    $values=@{}
    foreach ($key in $Editor.Free.Keys) { $values[$key]=[string]$Editor.Free[$key].SelectedValue }
    $checks=@($Editor.Lines | ForEach-Object { @{text=$_.Text; at=$_.At; note=$_.Note} })
    if ($isTemplate) {
        $result=Set-WtTicketTemplate $Editor.Data $title $checks -Id ([string]$Editor.Item.id) -Fields $values -Reply ([string]$fields.Reply.SelectedValue)
    } else {
        $due=ConvertTo-WtTicketFormDate $fields.Due.Text
        if ($fields.Due.Text.Trim() -and !$due) { Show-WtTicketEditorError $Editor "마감일은 $([datetime]::Today.ToString('yyyy-MM-dd'))처럼 입력하세요." $fields.Due; return $false }
        # 치다 만 이름은 말없이 버리지도, 연락처로 만들지도 않는다
        if ($Editor.PersonBox.Text) { Show-WtTicketEditorError $Editor '사람을 목록에서 고르거나 지우세요.' $Editor.PersonBox; return $false }
        $values.title=$title; $values.due=$due ? $due.ToString('yyyy-MM-dd') : ''
        # 사람은 새 티켓에서만 넣는다. 만든 뒤에는 티켓 화면에서 고친다
        $result=if ($Editor.Mode -eq 'new') {
            New-WtTicket $Editor.Data $values ([string]$fields.Template.SelectedValue) -Checks $checks -People @(foreach ($person in $Editor.People) { @{role=$person.Role; contact=$person.Contact; name=$person.Name} })
        } else { Set-WtTicketFields $Editor.Data $Editor.Item.id $values -Checks $checks }
    }
    if (!$result.Success) {
        $where=switch -Regex ($result.Reason) { '연락처' { $Editor.PersonBox; break } '이름|제목' { $fields.Title } }
        Show-WtTicketEditorError $Editor $result.Reason $where
        return $false
    }
    $value=$result.Value
    Complete-WtTicketEditor $Editor { if ($Editor.OnSaved) { & $Editor.OnSaved $value } }.GetNewClosure()
    $true
}
# 창을 닫고 나서 할 일. 창이 떠 있으면 다 닫힌 뒤에 부른다(포커스가 앱 창으로 돌아온 다음)
function Complete-WtTicketEditor($Editor,[scriptblock]$After) {
    $Editor.Done=$true
    if ($Editor.Window.IsVisible) { $Editor.After=$After; $Editor.Window.Close() } else { & $After }
}

# ---- 띄우기 · 끝내기 전 확인
function Show-WtTicketEditor($Editor) {
    $script:editor=$Editor
    try { Show-WtModal $Editor.Window } finally { $script:editor=$null }
    if ($Editor.After) { & $Editor.After }
}
function Test-WtTicketEditorDirty { [bool]($script:editor -and !$script:editor.Done -and (Test-WtTicketEditorChanged $script:editor)) }
# 앱을 끝내기 전에 묻는다. 저장하거나 버렸으면 $true
function Close-WtTicketEditor {
    $editor=$script:editor
    if (!$editor) { return $true }
    if (Test-WtTicketEditorChanged $editor) {
        switch (Read-WtSaveChoice "$($editor.What) 편집 창에 저장하지 않은 내용이 있습니다.") {
            save { return (& $editor.Commit $editor) }
            discard { }
            default { return $false }
        }
    }
    $editor.Done=$true
    if ($editor.Window.IsVisible) { $editor.Window.Close() }
    $true
}
Export-ModuleMember -Function New-WtTicketCombo, Set-WtTicketComboItems, ConvertTo-WtTicketFormDate, New-WtTicketEditor, Save-WtTicketEditor, Show-WtTicketEditor,
    Test-WtTicketEditorDirty, Close-WtTicketEditor, Open-WtTicketEditorCalendar,
    New-WtTicketEditorFrame, Complete-WtTicketEditorFrame, Add-WtTicketEditField, Show-WtTicketEditorError, Complete-WtTicketEditor
