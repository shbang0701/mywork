# 사람 부품(이름 찾기 · 역할 고르기 · 연락처 카드)과 연락처 목록 페이지 · 편집 창.
# 부품은 티켓 화면(TicketPage.psm1)과 새 티켓 창(TicketEdit.psm1)이 같이 쓴다. 자료는 TicketContacts.psm1 · TicketData.psm1의 함수만 거친다.
$ErrorActionPreference='Stop'
$script:page=$null      # 떠 있는 연락처 목록
$script:copied=$null    # 방금 복사한 단추
$script:setText={ param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다

# ---- 넣을 역할: 연락처의 역할이다. 없거나 지운 역할이면 컬럼 순서에서 아직 들어가지 않은($Taken) 첫 역할로 넣고 바로 고르게 한다(Ask)
function Get-WtPersonRole($Data,$Contact,[string[]]$Taken) {
    $keys=@(Get-WtTicketRoles $Data | ForEach-Object key)
    if ($Contact.role -cin $keys) { return @{Key=$Contact.role; Ask=$false} }
    @{Key=(@($keys | Where-Object { $_ -cnotin $Taken })[0] ?? $keys[0]); Ask=$true}
}

# ---- 펼침은 닫을 때 연 줄의 표시를 풀고, 포커스가 펼침 안에 있었으면 $Fly.Back으로 돌려준다
function New-WtPersonFly($Owner,$Content) {
    $fly=New-WtFly $Owner $Content
    $fly.OnClose={ param($f) $f.Anchor.Tag=$null; if ($f.Back -and $f.Panel.IsKeyboardFocusWithin) { [void]$f.Back.Focus() } }
    $fly
}
function New-WtRolePicker($Owner) {
    $scroll=[Windows.Controls.ScrollViewer]::new(); Set-WtStyle $scroll 'Fly.Scroll'
    $body=New-WtStack; $scroll.Content=$body
    $why=New-WtText '같은 역할에 같은 연락처가 있습니다.' 'T.Error'; $why.Margin='12,4,12,8'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($why,'Assertive')
    $content=New-WtStack; [void]$content.Children.Add($scroll); [void]$content.Children.Add($why)
    $fly=New-WtPersonFly $Owner $content
    $fly.Panel.MinWidth=160; $fly.Body=$body; $fly.Why=$why
    $fly
}
# 지금 역할($Now)이 골라져 있고 포커스도 거기에 있다. 고르면 & $OnPick 키 $Value. 열었으면 $true
# 그 사람이 이미 들어 있는 역할($Taken)을 고르면 바꾸지 않고, 면을 연 채 그 아래에 이유를 보인다
function Open-WtRolePicker($Fly,$Data,$Anchor,[string]$Now,[string[]]$Taken,[scriptblock]$OnPick,$Value,$Back) {
    $Fly.Body.Children.Clear(); $Fly.First=$null; $Fly.Back=$Back; $Fly.Why.Visibility='Collapsed'
    foreach ($role in (Get-WtTicketRoles $Data)) {
        $item=New-WtFlyItem $role.name -On:($role.key -ceq $Now)
        $item.Tag=@{Fly=$Fly; Key=$role.key; Taken=$role.key -cin $Taken; OnPick=$OnPick; Value=$Value}
        $item.Add_Click({ param($s,$e)
            $t=$s.Tag
            if ($t.Taken) { $t.Fly.Why.MaxWidth=[Math]::Max(120,$t.Fly.Body.ActualWidth-24); $t.Fly.Why.Visibility='Visible'; return }   # 면의 폭은 그대로 두고 줄을 바꾼다
            Close-WtFly $t.Fly; & $t.OnPick $t.Key $t.Value
        })
        if ($role.key -ceq $Now) { $Fly.First=$item }
        [void]$Fly.Body.Children.Add($item)
    }
    Open-WtFly $Fly $Anchor
}

<# ---- 이름 찾기: 치는 대로 이름 · 회사명 · 부서명에서 찾아 글 칸 아래에 보인다. 포커스는 늘 글 칸에 있다
고르면 & $OnPick @{ Contact } $Value, 맨 아래 「새 연락처로 추가」면 & $OnPick @{ Name } $Value. 글 칸은 부르는 쪽이 비운다
열려 있는 동안 면의 크기와 자리는 그대로다. 찾은 사람은 네 줄 자리에 놓이고 그 뒤는 스크롤한다 #>
function New-WtPersonFinder($Owner,$Box,$Data,$Anchor,[scriptblock]$OnPick,$Value) {
    $body=New-WtStack
    $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Fly.Contacts'
    [Windows.Automation.AutomationProperties]::SetName($list,'찾은 연락처')
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'
    $new=New-WtFlyItem ''; $new.Focusable=$false
    $slot=[Windows.Controls.Grid]::new(); $none=New-WtText '맞는 연락처가 없습니다.' 'Fly.Group'; $none.VerticalAlignment='Top'
    foreach ($part in $list,$none) { [void]$slot.Children.Add($part) }
    foreach ($part in $slot,$line,$new) { [void]$body.Children.Add($part) }
    $fly=New-WtFly $Owner $body
    $fly.Panel.Focusable=$false; $fly.First=$fly.Panel   # 포커스를 받지 않는 면을 주어, 펼침을 열어도 글 칸의 포커스와 커서가 그대로다
    # 친 글이 든 사람이 없으면 이만큼 뒤에 「새 연락처로 추가」를 고른다. 이름을 치는 사이에는 고른 줄이 오가지 않는다
    $settle=New-WtPollTimer { param($s,$e) Set-WtPersonFinderAt $s.Tag $s.Tag.List.Items.Count }
    $settle.Interval=[TimeSpan]::FromMilliseconds(400)
    $finder=@{Box=$Box; Data=$Data; Anchor=$Anchor; Fly=$fly; Slot=$slot; List=$list; None=$none; Line=$line; New=$new; At=0; IsNew=$false; Settle=$settle; OnPick=$OnPick; Value=$Value}
    $Box.Tag=$list.Tag=$new.Tag=$settle.Tag=$fly.Finder=$finder
    $fly.OnClose={ param($f) $f.Finder.Settle.Stop() }
    $Box.Add_TextChanged({ param($s,$e) Update-WtPersonFinder $s.Tag })
    $Box.Add_PreviewKeyDown({ param($s,$e)
        $f=$s.Tag
        if (!$f.Fly.IsOpen) {
            if ($e.Key -eq 'Down') { Update-WtPersonFinder $f; $e.Handled=$true }   # 닫은 목록을 다시 연다
            return
        }
        switch ([string]$e.Key) {
            Down { Set-WtPersonFinderAt $f ($f.At+1) }
            Up { Set-WtPersonFinderAt $f ($f.At-1) }
            Escape { Close-WtFly $f.Fly }
            { $_ -eq 'Return' -or ($_ -eq 'Tab' -and !(Get-WtKeyModifiers)) } { Complete-WtPersonFinder $f }
            default { return }
        }
        $e.Handled=$true
    })
    $list.Add_PreviewMouseLeftButtonUp({ param($s,$e)
        $row=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
        if ($row -isnot [Windows.Controls.ListBoxItem]) { return }
        $e.Handled=$true
        Set-WtPersonFinderAt $s.Tag $s.Items.IndexOf($row.Content)
        Complete-WtPersonFinder $s.Tag
    })
    $new.Add_Click({ param($s,$e) Set-WtPersonFinderAt $s.Tag $s.Tag.List.Items.Count; Complete-WtPersonFinder $s.Tag })
    $finder
}
function Update-WtPersonFinder($Finder) {
    $text=$Finder.Box.Text.Trim()
    if (!$text) { Close-WtFly $Finder.Fly; return }
    $hits=[object[]]@(Find-WtTicketContact $Finder.Data $text)
    if (!$Finder.Fly.IsOpen) { Set-WtPersonFinderSize $Finder; $Finder.List.ItemsSource=$null }
    # 찾은 사람이 앞과 같으면 줄을 다시 만들지 않는다
    if ($null -eq $Finder.List.ItemsSource -or ![Linq.Enumerable]::SequenceEqual([object[]]$Finder.List.ItemsSource,$hits)) { $Finder.List.ItemsSource=$hits }
    $Finder.None.Visibility=$hits.Count ? 'Collapsed' : 'Visible'
    $label="'$text' 새 연락처로 추가"
    $Finder.New.Content.Children[0].Text=$label
    [Windows.Automation.AutomationProperties]::SetName($Finder.New,$label)
    Set-WtPersonFinderAt $Finder 0
    $first=$hits[0]
    if ($first -and !@($first.name,$first.company,$first.dept | Where-Object { $_ -and $_.Contains($text,[StringComparison]::OrdinalIgnoreCase) }).Count) { $Finder.Settle.Start() }
    if (!$Finder.Fly.IsOpen) { [void](Open-WtFly $Finder.Fly $Finder.Anchor) }
}
# 면의 크기는 열 때 한 번 정한다. 연락처가 넷보다 적으면 그만큼만 잡고, 하나도 없으면 「새 연락처로 추가」만 둔다
function Set-WtPersonFinderSize($Finder) {
    $rows=0
    foreach ($contact in $Finder.Data.Contacts.Values) { if (!$contact.deleted -and ++$rows -eq 4) { break } }
    $Finder.Slot.Height=$rows*$Finder.New.MinHeight
    $Finder.Slot.Visibility=$Finder.Line.Visibility=$rows ? 'Visible' : 'Collapsed'
    $Finder.Fly.Panel.Width=[Math]::Clamp($Finder.Anchor.ActualWidth,160,360)
}
# 고른 줄. 찾은 사람 다음이 「새 연락처로 추가」다
function Set-WtPersonFinderAt($Finder,[int]$At) {
    $Finder.Settle.Stop()
    $count=$Finder.List.Items.Count
    $Finder.At=[Math]::Clamp($At,0,$count)
    $isNew=$Finder.At -eq $count
    $Finder.List.SelectedIndex=$isNew ? -1 : $Finder.At
    if ($isNew -ne $Finder.IsNew) { $Finder.IsNew=$isNew; Set-WtStyle $Finder.New ($isNew ? 'Fly.Item.On' : 'Fly.Item') }
    # 줄과 고른 표시를 한 번에 그린다
    if ($Finder.Fly.IsOpen) { $Finder.Fly.Panel.UpdateLayout() }
    if (!$isNew) { $Finder.List.ScrollIntoView($Finder.List.SelectedItem) }
}
function Complete-WtPersonFinder($Finder) {
    if ($Finder.Settle.IsEnabled) { Set-WtPersonFinderAt $Finder $Finder.List.Items.Count }   # 아직 옮기지 않았어도 없는 이름은 새 연락처다
    $contact=$Finder.List.SelectedItem
    $pick=$contact ? @{Contact=$contact} : @{Name=$Finder.Box.Text.Trim()}
    Close-WtFly $Finder.Fly
    & $Finder.OnPick $pick $Finder.Value
}

# ---- 누르면 복사: 2초 동안 체크로 바뀐다(Fly.Copy · Table.Copy가 ItemStatus를 보고 그린다). 복사하지 못하면 이유를 돌려준다
function Copy-WtContactValue($Button) {
    Reset-WtContactCopied
    try { & $script:setText ([string]$Button.Content) } catch { return '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' }
    if (!$script:copyTimer) { $script:copyTimer=New-WtPollTimer { Reset-WtContactCopied }; $script:copyTimer.Interval=[TimeSpan]::FromSeconds(2) }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Button,'복사함')
    $script:copied=$Button
    $script:copyTimer.Start()
}
function Reset-WtContactCopied {
    if (!$script:copied) { return }
    $script:copyTimer.Stop()
    $script:copied.ClearValue([Windows.Automation.AutomationProperties]::ItemStatusProperty)
    $script:copied=$null
}

# ---- 연락처 카드: 줄에 이미 있는 이름과 역할은 되풀이하지 않고, 값이 없는 줄은 두지 않는다
function New-WtContactCard($Owner) { $body=New-WtStack; $fly=New-WtPersonFly $Owner $body; $fly.Body=$body; $fly }
<# $On: @{ Tickets; Edit; Link; Failed } 누르면 & $On.이름 $Value(Failed는 이유를 앞에 준다). $Contact가 없으면(이어지지 않은 줄) 「연락처 만들기」만 있다 #>
function Open-WtContactCard($Fly,$Data,$Contact,$Anchor,[hashtable]$On,$Value,$Back) {
    $body=$Fly.Body; $body.Children.Clear(); $Fly.Back=$Back; $Fly.Panel.Width=$Anchor.ActualWidth
    $add={ param($item,$do) $item.Tag=@{Fly=$Fly; Do=$do; Value=$Value}; $item.Add_Click({ param($s,$e) $t=$s.Tag; Close-WtFly $t.Fly; & $t.Do $t.Value }); [void]$body.Children.Add($item) }
    $cut={ $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$body.Children.Add($line) }
    if ($Contact) {
        $place="$($Contact.company) $($Contact.dept)".Trim()
        if ($place) { $text=New-WtText $place 'Fly.Text'; $text.ToolTip=$place.Length -gt 18 ? $place : $null; [void]$body.Children.Add($text); & $cut }
        foreach ($text in $Contact.phone,$Contact.mail) {
            if (!$text) { continue }
            $copy=[Windows.Controls.Button]::new(); Set-WtStyle $copy 'Fly.Copy'; $copy.Content=$text; $copy.Tag=@{On=$On; Value=$Value}
            $copy.ToolTip=$text.Length -gt 30 ? "$text`n복사" : '복사'
            [Windows.Automation.AutomationProperties]::SetName($copy,"$text 복사")
            $copy.Add_Click({ param($s,$e) $why=Copy-WtContactValue $s; if ($why) { & $s.Tag.On.Failed $why $s.Tag.Value } })
            [void]$body.Children.Add($copy)
        }
        if ($Contact.phone -or $Contact.mail) { & $cut }
        & $add (New-WtFlyItem '티켓' "$((Find-WtTicket $Data '' @{person=$Contact.id}).Items.Count)") $On.Tickets
        & $add (New-WtFlyItem '연락처 편집') $On.Edit
    } else { & $add (New-WtFlyItem '연락처 만들기') $On.Link }
    Open-WtFly $Fly $Anchor
}

# ---- 연락처 편집 창: 짝끼리 한 줄(이름 · 역할, 회사명 · 부서명, 전화 · 메일), 비고만 두 열을 다 쓴다
function New-WtContactEditor($Data,$Contact,[scriptblock]$OnSaved,[scriptblock]$OnRemove) {
    $ed=New-WtTicketEditorFrame ($Contact ? '연락처 편집' : '새 연락처') 560 2
    $ed.Data=$Data; $ed.Item=$Contact; $ed.OnSaved=$OnSaved
    $roles=@(Get-WtTicketRoles $Data)
    foreach ($spec in @('name','이름 (필수)',100),@('role','역할'),@('company','회사명',100),@('dept','부서명',100),@('phone','전화',50),@('mail','메일',200),@('note','비고',1000)) {
        $key,$label,$max=$spec
        if ($key -eq 'role') {
            $box=New-WtTicketCombo $label '없음' @($roles | ForEach-Object { @{id=$_.key; name=$_.name} })
            $ed.Role=$Contact.role -cin $roles.key ? $Contact.role : ''   # 지운 역할은 없음으로 보이고, 고치지 않으면 자료에 남는다
            $box.SelectedValue=$ed.Role
        } else {
            $box=[Windows.Controls.TextBox]::new(); Set-WtStyle $box ($key -eq 'note' ? 'Form.Note' : 'Form.Input')
            $box.MaxLength=$max; $box.Text=[string]$Contact.$key
        }
        $ed.Fields[$key]=$box
        Add-WtTicketEditField $ed $label $box ($key -eq 'note' ? 2 : 1)
    }
    [void]$ed.Fields.name.Parent.Children.Add($ed.ErrorText)   # 이름 칸 아래
    Complete-WtTicketEditorFrame $ed '연락처' $ed.Fields.name { param($e) Save-WtContactEditor $e } `
        { param($e) @(foreach ($box in $e.Fields.Values) { $box -is [Windows.Controls.TextBox] ? $box.Text.Trim() : [string]$box.SelectedValue }) -join "`t" } '연락처 삭제' ($Contact ? $OnRemove : $null)
    $ed
}
function Save-WtContactEditor($Editor) {
    $fields=$Editor.Fields; $values=@{}
    foreach ($key in $fields.Keys) { if ($key -ne 'role') { $values[$key]=$fields[$key].Text } }
    if ([string]$fields.role.SelectedValue -cne $Editor.Role) { $values.role=[string]$fields.role.SelectedValue }
    if (!$values.name.Trim()) { Show-WtTicketEditorError $Editor '이름을 입력하세요.' $fields.name; return $false }
    $result=$Editor.Item ? (Set-WtTicketContact $Editor.Data edit $Editor.Item.id $values) : (Set-WtTicketContact $Editor.Data add -Fields $values)
    if (!$result.Success) { Show-WtTicketEditorError $Editor $result.Reason ($result.Reason -match '이름' ? $fields.name : $null); return $false }
    $contact=$result.Value
    Complete-WtTicketEditor $Editor { & $Editor.OnSaved $contact }.GetNewClosure()
    $true
}
# 고치거나 지운 것은 떠 있는 화면에 바로 보인다. $Tell { param($Text,$Undo,$Value) }는 부른 화면의 알림 줄이다
function Show-WtContactEditor($Data,$Contact,[scriptblock]$Tell,[scriptblock]$OnSaved={ Update-WtTicketAfterSetting }) {
    $removed={ param($contact) Remove-WtTicketContact $Data $contact $Tell }.GetNewClosure()
    Show-WtTicketEditor (New-WtContactEditor $Data $Contact -OnSaved $OnSaved -OnRemove $removed)
}
# 묻지 않고 지우고 되돌릴 수 있게 한다. 티켓에는 넣을 때의 이름이 남는다
function Remove-WtTicketContact($Data,$Contact,[scriptblock]$Tell) {
    $count=(Find-WtTicket $Data '' @{person=$Contact.id}).Items.Count
    $result=Set-WtTicketContact $Data delete $Contact.id
    if (!$result.Success) { & $Tell $result.Reason; return }
    Update-WtTicketAfterSetting
    & $Tell "「$($Contact.name)」 연락처를 삭제했습니다.$($count ? " 티켓 ${count}개에 이름이 남아 있습니다." : '')" {
        param($old)
        $result=Set-WtTicketContact $old.Data restore $old.Id
        if (!$result.Success) { & $old.Tell $result.Reason; return }
        Update-WtTicketAfterSetting $old.Id
    } @{Data=$Data; Id=$Contact.id; Tell=$Tell}
}

# ---- 연락처 목록: 티켓 목록과 같은 표 부품. 자동 정렬은 없다. 남는 폭은 메일이 쓴다
$script:columns=@(
    @{Key='name'; Name='이름'; Width=120; Field='name'; Kind='main'; Default=$true}
    @{Key='company'; Name='회사명'; Width=160; Field='company'; Kind='sub'; Default=$true}
    @{Key='dept'; Name='부서명'; Width=160; Field='dept'; Kind='sub'; Default=$true}
    @{Key='phone'; Name='전화'; Width=144; Field='phone'; Kind='copy'; Default=$true}
    @{Key='mail'; Name='메일'; Width=0; Field='mail'; Kind='copy'; Default=$true}
    @{Key='role'; Name='역할'; Width=136; Field='RoleName'; Kind='sub'; Default=$true}
    @{Key='note'; Name='비고'; Width=240; Field='note'; Kind='note'}
    @{Key='tickets'; Name='티켓'; Width=72; Field='Tickets'; Kind='act'}
)
function Get-WtTicketContactPage { $script:page }
function Open-WtTicketContacts($Data,[switch]$Back) {
    if (!$Back) { Push-WtTicketHistory }
    $xaml=@'
<Grid {NS} x:Name="Pages">
  <DockPanel>
    <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
      <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
      <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
      <TextBlock Text="연락처" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
      <TextBlock x:Name="CountText" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="8,2,0,0" Typography.NumeralAlignment="Tabular" AutomationProperties.LiveSetting="Polite"/>
    </DockPanel>
    <Grid DockPanel.Dock="Top" Margin="16,0,16,12">
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
      <Grid x:Name="SearchSlot" Width="360" VerticalAlignment="Top"/>
      <StackPanel x:Name="Tools" Grid.Column="1" Orientation="Horizontal" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Top" Margin="8,0,12,0"/>
      <WrapPanel x:Name="Conditions" Grid.Column="2" Margin="0,4,0,0"/>
    </Grid>
    <Grid Margin="16,0">
      <ScrollViewer x:Name="Across" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Disabled" HorizontalContentAlignment="Stretch" CanContentScroll="False" Focusable="False">
        <DockPanel x:Name="Table">
          <Border x:Name="Head" DockPanel.Dock="Top" Style="{DynamicResource Ticket.Head}"><Grid x:Name="Headers"/></Border>
          <ListBox x:Name="List" Style="{DynamicResource Ticket.Contacts}" AutomationProperties.Name="연락처 목록"/>
        </DockPanel>
      </ScrollViewer>
      <Grid x:Name="Empty" Margin="0,32,0,0" Visibility="Collapsed"/>
    </Grid>
  </DockPanel>
</Grid>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Data=$Data; $p.FilterField='company'
    $script:page=$p
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Add=Add-WtTicketIcon $p.Actions 0xE710 '새 연락처' '새 연락처 (N)' { Show-WtTicketContactNew }
    Add-WtTicketSearch $p '이름 · 회사명 · 부서명 · 전화 · 메일 · 역할 · 비고에서 찾습니다. (Ctrl+F)' { Update-WtTicketContactList }
    $p.Filter=Add-WtTicketIcon $p.Tools 0xE71C '필터' '필터' { Open-WtContactFilter }
    $p.Columns=Add-WtTicketIcon $p.Tools 0xE80A '컬럼' '컬럼' { Update-WtContactColumnFly; [void](Open-WtFly $script:page.ColumnFly $script:page.Columns) }
    Register-WtTicketTable $p { param($item) Show-WtContactPageEditor $script:page.Data.Contacts[$item.id] }
    # 전화 · 메일은 복사, 티켓은 그 사람의 티켓 목록. 줄을 여는 누름보다 단추가 먼저 받는다
    $p.List.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent,[Windows.RoutedEventHandler]{ param($s,$e)
        $button=$e.OriginalSource
        if ($button.Tag -eq 'Tickets') { Show-WtTicketsOfContact $button.DataContext.id; return }
        $why=Copy-WtContactValue $button
        if ($why) { Show-WtTicketNotice $why }
    })
    Update-WtTicketContactList
    Show-WtTicketPage 'contacts' $root
    if ($p.List.Items.Count) { $p.List.SelectedIndex=0 }
    [void]$root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]{
        $list=$script:page.List
        if (!$list.IsVisible -or $script:page.Pages.IsKeyboardFocusWithin) { return }
        [void]($list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex) ?? $list).Focus()
    })
}
function Set-WtContactOptions([hashtable]$Options) {
    $result=Set-WtTicketContactPreferences @Options
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
    Update-WtTicketContactList
    $true
}
function Get-WtContactFilter {
    $saved=(Get-WtTicketContactPreferences).filter; $filter=@{}
    $roles=@(Get-WtTicketRoles $script:page.Data | ForEach-Object key)
    foreach ($key in 'company','dept','role') {
        # 지운 역할은 조건에서 뺀다. 빈 글은 「없음」이다
        $values=@($saved.$key | Where-Object { $null -ne $_ -and ($key -ne 'role' -or !$_ -or $_ -cin $roles) })
        if ($values.Count) { $filter[$key]=$values }
    }
    $filter
}
function Update-WtContactColumns {
    $p=$script:page; $keys=@((Get-WtTicketContactPreferences).columns)
    if ($p.ColumnSignature -ceq ($keys -join '|')) { return }
    $p.ColumnSignature=$keys -join '|'
    $columns=@(foreach ($c in $script:columns) { if ($c.Key -eq 'name' -or $c.Key -in $keys) { $c.Clone() } })
    # 메일을 숨기면 비고, 비고도 없으면 이름이 남는 폭을 쓴다
    if ('mail' -notin $keys) { $rest='note' -in $keys ? 'note' : 'name'; foreach ($c in $columns) { if ($c.Key -eq $rest) { $c.Width=0 } } }
    $p.List.ItemTemplate=New-WtRowTemplate (Set-WtTicketHeaders $p $columns { param($key) Set-WtContactSort $key }) -FromItem
}
function Set-WtContactSort([string]$Key) {
    $sort=(Get-WtTicketContactPreferences).sort
    [void](Set-WtContactOptions @{Sort=@{column=$Key; direction=($sort.column -ceq $Key -and $sort.direction -eq 'asc' ? 'desc' : 'asc')}})
}
# $Select: 만들거나 고치거나 되살린 연락처. 그 줄을 고르고 포커스도 그 줄에 둔다
function Update-WtTicketContactList([string]$Select) {
    $p=$script:page; $data=$p.Data; $p.Debounce.Stop()
    $broken=$data.ContactStore.State -eq 'error'
    foreach ($button in $p.Add,$p.Filter,$p.Columns) { $button.IsEnabled=!$broken; if ($broken) { $button.ToolTip='연락처를 읽지 못해서 쓸 수 없습니다.' } }
    $p.Empty.Children.Clear()
    $p.Table.Visibility=$broken ? 'Hidden' : 'Visible'
    if ($broken) {
        $retry=New-WtButton '다시 시도'
        $retry.Add_Click({ Open-WtTicketContacts (Reset-WtTicketAppData) -Back })
        [void]$p.Empty.Children.Add((New-WtEmptyState $data.ContactStore.Error @($retry)).Root); $p.Empty.Visibility='Visible'
        return
    }
    Update-WtContactColumns
    $sort=(Get-WtTicketContactPreferences).sort; $filter=Get-WtContactFilter
    $chosen=$Select ? $Select : $p.List.SelectedItem.id; $at=$p.List.SelectedIndex
    # 티켓 수는 컬럼을 켰거나 그것으로 정렬할 때만, 이 화면을 여는 동안 한 번 센다(이 화면에서는 티켓이 바뀌지 않는다)
    if (!$p.Counts -and ($sort.column -eq 'tickets' -or 'tickets' -in $p.VisibleColumns.Key)) { $p.Counts=Get-WtTicketContactCounts $data }
    $rows=@(Get-WtTicketContacts $data $p.Search.Text $filter $sort.column $sort.direction $p.Counts)
    $p.List.ItemsSource=$rows
    foreach ($row in $rows) { if ($row.id -ceq $chosen) { $p.List.SelectedItem=$row; break } }
    # 고르던 줄을 지웠거나 고친 줄이 조건에서 빠졌으면 그 자리의 줄을 고른다
    if (!$p.List.SelectedItem -and $chosen -and ($Select -or $data.Contacts[$chosen].deleted)) { $p.List.SelectedIndex=[Math]::Min([Math]::Max($at,0),$rows.Count-1) }
    if ($Select) { Set-WtTicketRowFocus $p.List -Show }
    $total=0; foreach ($contact in $data.Contacts.Values) { if (!$contact.deleted) { $total++ } }
    $p.CountText.Text=$filter.Count -or $p.Search.Text.Trim() ? "${total}명 중 $($rows.Count)명" : "${total}명"
    $p.Empty.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    if (!$rows.Count) { [void]$p.Empty.Children.Add((New-WtEmptyState ($total ? '조건에 맞는 연락처가 없습니다.' : '연락처가 없습니다.')).Root) }
    $p.Conditions.Children.Clear()
    foreach ($field in (Get-WtContactFields)) {
        if (!$filter.ContainsKey($field.Key)) { continue }
        # 부서명은 회사명 하나를 골랐을 때만 회사명 없이 쓴다
        $names=@(foreach ($value in $filter[$field.Key]) {
            if ($field.Key -eq 'dept') { $company,$dept=$value -split "`n"; $filter.company.Count -eq 1 ? $dept : "$company $dept".Trim() }
            else { $field.Names[$value] ?? ($value ? $value : '없음') }
        })
        $chip=New-WtFilterChip "$($field.Name): $($names -join ', ')" -Open
        $chip.Root.Margin='0,0,4,4'
        $chip.Open.Tag=$chip.Remove.Tag=$field.Key
        $chip.Remove.ToolTip='조건 해제'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($field.Name) 조건 해제")
        $chip.Open.Add_Click({ param($s,$e) Open-WtContactFilter $s.Tag })
        $chip.Remove.Add_Click({ param($s,$e) $next=Get-WtContactFilter; $next.Remove($s.Tag); [void](Set-WtContactOptions @{Filter=$next}) })
        [void]$p.Conditions.Children.Add($chip.Root)
    }
    Set-WtStyle $p.Filter ($filter.Count ? 'Btn.Icon.On' : 'Btn.Icon')
    Update-WtTicketSortMarks $p $sort.column $sort.direction
}
function Show-WtContactPageEditor($Contact) {
    Show-WtContactEditor $script:page.Data $Contact { param($text,$undo,$value) Show-WtTicketNotice $text $undo $value } { param($saved) Set-WtTicketViewChanged -DeferBadge; Update-WtTicketContactList $saved.id }
}
function Show-WtTicketContactNew { if ($script:page.Add.IsEnabled) { Show-WtContactPageEditor } }

# ---- 필터: 회사명 · 부서명(회사명 아래로 묶음, 조건 값은 「회사명 줄바꿈 부서명」) · 역할. 값이 없는 연락처는 「없음」이고 조건 값은 빈 글이다
function Get-WtContactFields {
    $roles=@{}; foreach ($role in (Get-WtTicketRoles $script:page.Data)) { $roles[$role.key]=$role.name }
    @{Key='company'; Name='회사명'; Names=@{}}
    @{Key='dept'; Name='부서명'; Names=@{}}
    @{Key='role'; Name='역할'; Names=$roles}
}
# 회사명 → 부서명들. 회사명이 없는 것은 맨 뒤
function Get-WtContactPlaces {
    $places=[Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::CurrentCultureIgnoreCase)
    $none=[Collections.Generic.SortedSet[string]]::new([StringComparer]::CurrentCultureIgnoreCase); $blank=$false
    foreach ($contact in $script:page.Data.Contacts.Values) {
        if ($contact.deleted) { continue }
        if ($contact.company) {
            if (!$places.ContainsKey($contact.company)) { $places[$contact.company]=[Collections.Generic.SortedSet[string]]::new([StringComparer]::CurrentCultureIgnoreCase) }
            $depts=$places[$contact.company]
        } else { $blank=$true; $depts=$none }
        if ($contact.dept) { [void]$depts.Add($contact.dept) }
    }
    foreach ($company in $places.Keys) { @{Value=$company; Name=$company; Depts=$places[$company]} }
    if ($blank) { @{Value=''; Name='없음'; Depts=$none} }
}
function Get-WtContactChoices([string]$Field,[hashtable]$Filter) {
    $line={ param($text,$value,$group) [pscustomobject]@{Text=$text; Value=$value; Group=[bool]$group; On=(!$group -and $value -in $Filter[$Field])} }
    switch ($Field) {
        company { foreach ($place in (Get-WtContactPlaces)) { & $line $place.Name $place.Value } }
        dept {
            foreach ($place in (Get-WtContactPlaces)) {
                if (!$place.Depts.Count -or ($Filter.ContainsKey('company') -and $place.Value -notin $Filter.company)) { continue }
                & $line $place.Name '' $true
                foreach ($dept in $place.Depts) { & $line $dept "$($place.Value)`n$dept" }
            }
        }
        role { foreach ($role in (Get-WtTicketRoles $script:page.Data)) { & $line $role.name $role.key }; & $line '없음' '' }
    }
}
function Open-WtContactFilter([string]$Field) {
    $p=$script:page
    if (!$p.FilterFly) {
        $p.FilterRight=[Windows.Controls.ItemsControl]::new(); Set-WtStyle $p.FilterRight 'Fly.Checks'
        New-WtTicketFilterFly $p $p.FilterRight { if (Set-WtContactOptions @{Filter=@{}}) { Update-WtContactFilterFly } }
        $p.FilterRight.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent,[Windows.RoutedEventHandler]{ param($s,$e) Set-WtContactFilterChoice $e.OriginalSource.DataContext ([bool]$e.OriginalSource.IsChecked) })
    }
    $same=$p.FilterFly.IsOpen -and (!$Field -or $Field -ceq $p.FilterField)
    if ($Field) { $p.FilterField=$Field }
    Update-WtContactFilterFly
    if ($p.FilterFly.IsOpen -and !$same) { return }
    [void](Open-WtFly $p.FilterFly $p.Filter)
}
function Update-WtContactFilterFly([switch]$CountsOnly) {
    $p=$script:page; $filter=Get-WtContactFilter
    Set-WtTicketFilterLeft $p @(Get-WtContactFields) $filter $p.FilterField { param($key) $script:page.FilterField=$key; Update-WtContactFilterFly }
    if (!$CountsOnly) { $p.FilterRight.ItemsSource=@(Get-WtContactChoices $p.FilterField $filter) }
}
function Set-WtContactFilterChoice($Choice,[bool]$On) {
    $p=$script:page; $field=$p.FilterField; $next=Get-WtContactFilter
    $next[$field]=@(@($next[$field] | Where-Object { $null -ne $_ -and $_ -ine $Choice.Value }) + @(if ($On) { $Choice.Value }))
    # 고른 회사명 아래에 없는 부서 조건은 푼다
    if ($next.company.Count -and $next.dept.Count) { $next.dept=@($next.dept | Where-Object { ($_ -split "`n")[0] -in $next.company }) }
    foreach ($key in @($next.Keys)) { if (!$next[$key].Count) { $next.Remove($key) } }
    if (!(Set-WtContactOptions @{Filter=$next})) { return }
    $Choice.On=$On   # 스크롤로 다시 만든 줄도 지금 값을 보인다
    Update-WtContactFilterFly -CountsOnly
}

# ---- 컬럼: 이름은 늘 보이므로 여기에 없다
function Test-WtContactDefaultColumns {
    $keys=@((Get-WtTicketContactPreferences).columns)
    foreach ($c in $script:columns) { if ($c.Key -ne 'name' -and [bool]$c.Default -ne ($c.Key -in $keys)) { return $false } }
    $true
}
function Update-WtContactColumnFly {
    Set-WtTicketColumnFly $script:page @($script:columns | Where-Object Key -ne 'name') (Get-WtTicketContactPreferences).columns (Test-WtContactDefaultColumns) {
        param($key,$on)
        $keys=@(@((Get-WtTicketContactPreferences).columns | Where-Object { $_ -cne $key }) + @(if ($on) { $key }))
        if (Set-WtContactOptions @{Columns=$keys}) { $script:page.ColumnReset.IsEnabled=!(Test-WtContactDefaultColumns) }
    } { if (Set-WtContactOptions @{Columns=@($script:columns | Where-Object Default | ForEach-Object Key)}) { Update-WtContactColumnFly } }
}

Export-ModuleMember -Function Get-WtPersonRole, New-WtRolePicker, Open-WtRolePicker, New-WtPersonFinder, New-WtContactCard, Open-WtContactCard, New-WtContactEditor, Show-WtContactEditor, Remove-WtTicketContact,
    Get-WtTicketContactPage, Open-WtTicketContacts, Update-WtTicketContactList, Show-WtTicketContactNew
