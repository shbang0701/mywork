# 티켓 한 건의 페이지: 왼쪽은 기록과 입력 상자, 오른쪽 320은 정보 · 사람 · 체크 · 관련 티켓이다.
# 틀은 한 번만 만들고 티켓을 옮길 때 내용만 바꾼다. 구역마다 「제목 … 동작」 한 줄이고 머리에는 응답 폼 아이콘 하나만 둔다.
$ErrorActionPreference = 'Stop'
$script:activeDetail=$null

# ---- 다른 탭의 체크리스트 출처 조회 · 선택. 코어 등록 목록(Get-WtRelatedSource)만 경유한다.
function Get-WtTicketImportLabel([object[]]$Sources) {
    if ($Sources.Count -eq 1 -and $Sources[0].Name) { "$($Sources[0].Name)에서 가져오기" } else { '체크리스트 가져오기' }
}
function Select-WtTicketChecklistFromSource {
    $sources = @(Get-WtRelatedSource)
    if (!$sources.Count) { return $null }
    $src = $sources[0]
    if ($sources.Count -gt 1) {
        $rows = @($sources | ForEach-Object { @{ Title = $_.Name; Sub = "$($_.Name) 체크리스트"; Value = $_ } })
        $src = Read-WtListChoice '체크리스트 출처 고르기' $rows '선택' '출처 목록'
        if (!$src) { return $null }
    }
    $options=@{ ChecklistOnly=$true; AcceptLabel='가져오기' }
    $pickedKey = [string](@(& $src.Pick @() $options) | Select-Object -Last 1)
    if (!$pickedKey) { return $null }
    $hit=$options.Hit
    if (!$hit -or [string]$hit.Key -cne $pickedKey) {
        $found = @(& $src.Find ([string[]]@($pickedKey)))
        $hit = @($found | Where-Object { $_ -and [string]$_.Key -ceq $pickedKey })[0]
        if (!$hit -and $found.Count) { $hit = $found[0] }
    }
    if (!$hit -or $hit.Missing) { return @{ Error = '고른 항목을 찾을 수 없습니다.'; Lines = @() } }
    $lines = if ($hit.PSObject.Properties['Checklist']) {
        @($hit.Checklist | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    } else { @() }
    if (!$lines.Count) { return @{ Error = '가져올 체크리스트 항목이 없습니다.'; Lines = @() } }
    @{ Error = ''; Lines = [string[]]$lines }
}

# ---- 틀
function Add-WtTicketBackButton($Slot) {
    $back=New-WtButton '' Icon 0xE76B '뒤로 (Esc)'
    [Windows.Automation.AutomationProperties]::SetName($back,'뒤로')
    $back.Add_Click({ if (Save-WtTicketReplyPending) { Move-WtTicketBack } })
    [void]$Slot.Children.Add($back)
    $back
}
function New-WtTicketNumberText {
    $number=New-WtText '' 'T.CaptionMuted'
    [Windows.Documents.Typography]::SetNumeralAlignment($number,'Tabular')
    $number.VerticalAlignment='Center'
    $number.Margin='8,2,0,0'
    $number
}
function New-WtTicketDetailFrame([object[]]$Sources) {
    $xaml=@'
<DockPanel {NS} AllowDrop="True" Background="Transparent">
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DockPanel>
  <Grid x:Name="Body">
    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <Grid>
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Grid x:Name="RecordHead" Margin="52,4,24,0"/>
      <ListBox x:Name="Records" Grid.Row="1" Style="{DynamicResource Ticket.Records}" AutomationProperties.Name="기록"/>
      <TextBlock x:Name="NoRecords" Grid.Row="1" Text="기록이 없습니다." Style="{DynamicResource T.CaptionMuted}" Margin="52,12,24,0" VerticalAlignment="Top" Visibility="Collapsed"/>
      <Border x:Name="Notice" Grid.Row="1" Style="{DynamicResource Ticket.RecordNotice}" Visibility="Collapsed">
        <StackPanel Orientation="Horizontal"><TextBlock x:Name="NoticeText" Style="{DynamicResource Plan.NoticeText}" AutomationProperties.LiveSetting="Polite"/><Button x:Name="Undo" Content="실행 취소" Style="{DynamicResource Plan.NoticeUndo}"/></StackPanel>
      </Border>
      <Border x:Name="Composer" Grid.Row="2" Style="{DynamicResource Ticket.Composer}" Margin="52,0,24,16">
        <StackPanel>
          <WrapPanel x:Name="Chips" Margin="1,5,0,0"/>
          <DockPanel>
            <Button x:Name="Attach" DockPanel.Dock="Right" VerticalAlignment="Center" Style="{DynamicResource Btn.Icon}" AutomationProperties.Name="파일 붙이기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE723;"/></Button>
            <Grid VerticalAlignment="Center"><TextBox x:Name="Input" Style="{DynamicResource Input.Bare}" MaxLength="2000" AutomationProperties.Name="기록 추가"/>
              <TextBlock x:Name="Hint" Text="기록 추가" Style="{DynamicResource Line.AddHint}" Margin="2,0"/></Grid>
          </DockPanel>
        </StackPanel>
      </Border>
    </Grid>
    <Border Grid.Column="1" Style="{DynamicResource Ticket.Side}">
      <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
        <StackPanel Margin="24,4,16,16">
          <Grid x:Name="InfoHead"/><StackPanel x:Name="Info"/>
          <Grid x:Name="PeopleHead" Margin="0,20,0,0"/><StackPanel x:Name="People" Margin="-8,0,-8,0"/><StackPanel x:Name="PersonSlot" Visibility="Collapsed"><TextBox x:Name="PersonBox" Style="{DynamicResource Ticket.PersonAdd}" AutomationProperties.Name="사람 이름" ToolTipService.IsEnabled="False"/><TextBlock x:Name="PersonError" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/></StackPanel>
          <Grid x:Name="CheckHead" Margin="0,20,0,0"/><StackPanel x:Name="Checks" Margin="-8,0,0,0"/>
          <Grid x:Name="RelatedHead" Margin="0,20,0,0"/><StackPanel x:Name="Related" Margin="-8,0,-8,0"/>
        </StackPanel>
      </ScrollViewer>
    </Border>
  </Grid>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Root=$root
    $p.Attach.ToolTip="파일 붙이기`nCtrl+V와 끌어 놓기로 메일 · 그림 · 파일이 붙습니다."
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Number=New-WtTicketNumberText
    [void]$p.BackSlot.Children.Add($p.Number)
    $p.Reply=Add-WtTicketIcon $p.Actions 0xE715 '응답 폼' '응답 폼 (R)' { param($page) Open-WtTicketReplyPage $page.Data $page.Id } $p

    $head=New-WtSectionHead '기록'; [void]$p.RecordHead.Children.Add($head.Root)
    $p.Folder=Add-WtSectionAction $head '첨부 폴더 열기' { param($page) Open-WtTicketFolder $page } $p
    $head=New-WtSectionHead '정보'; [void]$p.InfoHead.Children.Add($head.Root)
    $p.Edit=Add-WtSectionAction $head '편집' { Show-WtTicketEdit } $p '티켓 편집 (E)'
    $head=New-WtSectionHead '사람'; [void]$p.PeopleHead.Children.Add($head.Root)
    $p.PersonAdd=Add-WtSectionAction $head '추가' { param($page) Open-WtTicketPersonAdd $page } $p '사람 추가 (P)'
    $head=New-WtSectionHead '체크'; [void]$p.CheckHead.Children.Add($head.Root); $p.CheckCount=$head.Note
    $p.CheckReset=Add-WtSectionAction $head '모두 해제' { param($page) Invoke-WtTicketResetChecks $page } $p -Muted
    [Windows.Automation.AutomationProperties]::SetAutomationId($p.CheckReset,'Ticket-CheckReset')
    if ($Sources.Count) {
        $p.CheckImport=Add-WtSectionAction $head (Get-WtTicketImportLabel $Sources) { param($page) Invoke-WtTicketImportChecks $page } $p '원본을 유지한 채 체크 항목 사본을 추가합니다.'
        [Windows.Automation.AutomationProperties]::SetAutomationId($p.CheckImport,'Ticket-CheckImport')
    }
    $head=New-WtSectionHead '관련 티켓'; [void]$p.RelatedHead.Children.Add($head.Root)
    $p.Relate=Add-WtSectionAction $head '추가' { param($page) Show-WtTicketRelationDialog $page } $p '관련 티켓 추가 (L)'

    $p.RecordMenu=New-WtTicketRecordMenu $p
    $p.Records.Tag=$p
    $style=[Windows.Style]::new([Windows.Controls.ListBoxItem],(Get-WtStyleDictionary Table)['Ticket.Record'])
    $style.Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::LoadedEvent,[Windows.RoutedEventHandler]{
        param($s,$e) if (!$s.Tag -and $s.HasContent) { Initialize-WtTicketRecordRow $s }
    }))
    $p.Records.ItemContainerStyle=$style
    New-WtTicketTimeFly $p
    New-WtTicketFileFly $p
    New-WtTicketPeopleParts $p
    Initialize-WtTicketInput $p
    $p
}

function Reset-WtTicketDetail($Page) {
    $Page.Timer.Stop()
    if ($Page.OpenMenu) { $Page.OpenMenu.IsOpen=$false }
    $Page.RecordMenu.PlacementTarget=$null
    $Page.Notice.Visibility='Collapsed'
    $Page.NoticeText.Text=''
    $Page.Undo.Tag=$null
    $Page.Undo.Visibility='Collapsed'
    if ($Page.Editor) { Close-WtTicketRecordEditor $Page.Editor.Tag -Leaving }
    Close-WtTicketPersonAdd $Page
    $Page.Records.SelectedIndex=-1
    $Page.Records.ItemsSource=$null
    $scroll=Get-WtVisualChild $Page.Records ([Windows.Controls.ScrollViewer])
    if ($scroll) { $scroll.ScrollToTop() }
    $Page.Composing=$false
    if ([Windows.Controls.Validation]::GetHasError($Page.Input)) { Set-WtInputError $Page.Input '' }
    $Page.Input.IsUndoEnabled=$false
    try {
        $Page.Draft=$Page.Drafts[$Page.Id] ?? @{Text=''; Chips=[Collections.Generic.List[object]]::new()}
        $Page.Input.Text=$Page.Draft.Text
        $Page.Input.Select(0,0)
        $Page.Hint.Visibility=$Page.Input.Text ? 'Collapsed' : 'Visible'
    } finally { $Page.Input.IsUndoEnabled=$true }
    Update-WtTicketDraftChips $Page
}
function Open-WtTicketDetailView($Data,[string]$Id,$Drafts) {
    $detail=Open-WtTicketDetail $Data $Id
    $sources=@(Get-WtRelatedSource)
    $signature=$sources.Name -join '|'
    $p=$script:activeDetail
    if (!$p -or $p.SourceSignature -cne $signature -or ![object]::ReferenceEquals($p.Data,$Data)) {
        if ($p) { $p.Timer.Stop() }
        $p=New-WtTicketDetailFrame $sources
        $p.SourceSignature=$signature
        $script:activeDetail=$p
    }
    $p.Id=$Id; $p.Data=$p.Finder.Data=$Data; $p.Drafts=$Drafts; $p.Detail=$detail
    Reset-WtTicketDetail $p
    $p.Number.Text=$Id
    if ($p.Failure) { $p.Root.Children.Remove($p.Failure); $p.Failure=$null; $p.Body.Visibility='Visible' }
    $p.Root.AllowDrop=$p.Reply.IsEnabled=$detail.State -ne 'error'
    $p.Title.Text=$p.Title.ToolTip=$Data.Rows[$Id].title
    if ($detail.State -eq 'error') {
        $retry=New-WtButton '다시 시도'
        $retry.Tag=$p
        $retry.Add_Click({ param($s,$e) Show-WtTicketDetail $s.Tag.Id })
        $p.Failure=(New-WtEmptyState $detail.Error @($retry)).Root
        $p.Body.Visibility='Collapsed'
        [void]$p.Root.Children.Add($p.Failure)
        $p.Draft=$null
        return $p
    }
    Update-WtTicketDetailView $p
    $p
}
# 편집 창에서 고친 뒤에도 부른다. 적던 기록 글은 건드리지 않는다
function Update-WtTicketDetailView($Page) {
    $Page.Detail=$Page.Data.Detail ?? $Page.Detail
    $Page.Title.Text=$Page.Title.ToolTip=$Page.Data.Rows[$Page.Id].title
    Update-WtTicketInfo $Page
    Update-WtTicketPeopleView $Page
    Update-WtTicketChecksView $Page
    Update-WtTicketRelationsView $Page
    Update-WtTicketRecordsView $Page
}
function Open-WtTicketFolder($Page) { Open-WtPath (Get-WtDataFolder "tickets/$($Page.Id)" -Create) }

# ---- 정보: 첫 줄은 상태(글자 셋, 지금 것만 칠함). 아래는 값이 있는 것만
function New-WtTicketInfoRow($Page,[string]$Name,$Control) {
    $row=[Windows.Controls.DockPanel]::new(); Set-WtStyle $row 'Ticket.InfoRow'
    [void]$row.Children.Add((New-WtText $Name 'Ticket.InfoLabel'))
    $Control.VerticalAlignment='Center'
    [void]$row.Children.Add($Control)
    [void]$Page.Info.Children.Add($row)
}
function Update-WtTicketInfo($Page) {
    $row=$Page.Data.Rows[$Page.Id]
    $Page.Info.Children.Clear()
    $line=New-WtStack Horizontal; $line.Margin='-6,0,0,0'
    $Page.Status=[ordered]@{}
    foreach ($key in 'open','hold','done') {
        $button=[Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Ticket.Status'
        $button.GroupName='WtTicketStatus'
        $button.Content=Get-WtTicketStatus $key
        $button.IsChecked=$row.status -ceq $key
        $button.Tag=@{Page=$Page; Status=$key}
        $button.Add_Click({ param($s,$e) Set-WtTicketStatusFrom $s.Tag.Page $s.Tag.Status })
        [void]$line.Children.Add($button); $Page.Status[$key]=$button
    }
    New-WtTicketInfoRow $Page '상태' $line
    $today=[datetime]::Today
    foreach ($group in (Get-WtTicketColumns $Page.Data)) {
        $value=Get-WtTicketClassName $Page.Data $group.key $row.($group.key)
        if ($value) { New-WtTicketInfoRow $Page $group.name (New-WtText $value) }
    }
    if ($row.due) {
        $text=New-WtText (Format-WtTicketDate $row.due $today)
        $brush=Get-WtColorBrush $Page.Data.Preferences.Due[(Get-WtTicketDueStage $row $today $Page.Data.Preferences.Due.days)]
        if ($brush -and $row.status -cne 'done') {
            $text.VerticalAlignment='Center'
            $tint=[Windows.Controls.Border]::new(); Set-WtStyle $tint 'Tint.Due'; $tint.Background=$brush; $tint.Child=$text
            $tint.ToolTip=Get-WtTicketDueTip $row $today
            New-WtTicketInfoRow $Page '마감일' $tint
        } else { New-WtTicketInfoRow $Page '마감일' $text }
    }
    New-WtTicketInfoRow $Page '생성일' (New-WtText "$(Format-WtTicketDate $row.created $today) $((ConvertFrom-WtStamp $row.created).ToString('HH:mm'))")
    if ($row.done) { New-WtTicketInfoRow $Page '완료일' (New-WtText "$(Format-WtTicketDate $row.done $today) $((ConvertFrom-WtStamp $row.done).ToString('HH:mm'))") }
}
function Set-WtTicketStatusFrom($Page,[string]$Status) {
    $now=$Page.Data.Rows[$Page.Id].status
    if ($Status -ceq $now) { return }
    $left=$Status -eq 'done' ? (Get-WtTicketUnchecked $Page.Detail) : 0
    $result=if ($left -and !(Show-WtConfirm "체크하지 않은 줄이 ${left}개 있습니다. 완료할까요?" '' '완료')) { $null } else { Set-WtTicketStatus $Page.Data $Page.Id $Status }
    if ($result.Success) { $Page.Detail=$Page.Data.Detail; Set-WtTicketViewChanged -DeferBadge }
    elseif ($result) { Show-WtRecordNotice $Page $result.Reason }
    Update-WtTicketInfo $Page   # 취소했거나 실패했으면 누른 표시도 지금 상태로 돌린다
    [void]$Page.Status[$Page.Data.Rows[$Page.Id].status].Focus()
}

# ---- 사람: 정보와 같은 두 열(역할 · 이름). 같은 역할이 이어지면 역할은 첫 줄에만 쓴다
# 이름을 누르면 연락처 카드, 역할을 누르면 역할 고르기, 줄 끝의 ×는 이 티켓에서 빼기
function New-WtTicketPeopleParts($Page) {
    $Page.CardFly=New-WtContactCard $Page.Body
    $Page.RoleFly=New-WtRolePicker $Page.Body
    $Page.Finder=New-WtPersonFinder $Page.PersonSlot $Page.PersonBox $Page.Data $Page.PersonBox { param($pick,$p) Add-WtTicketPersonFrom $p $pick } $Page
    $Page.PersonBox.Add_TextChanged({ param($s,$e) if ($s.Tag.Value.PersonError.Text) { Show-WtTicketPersonError $s.Tag.Value '' } })
    # 찾기 목록이 떠 있으면 Esc가 목록부터 닫는다. 그다음 Esc는 칸을 닫는다
    $Page.PersonBox.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Escape') { $e.Handled=$true; Close-WtTicketPersonAdd $s.Tag.Value; [void]$s.Tag.Value.PersonAdd.Focus() } })
    # 티켓의 다른 곳을 누르면 칸을 닫는다. 다른 앱에 다녀오는 동안(포커스가 없음)과 우클릭 메뉴는 그대로 둔다
    $Page.PersonBox.Add_LostKeyboardFocus({ param($s,$e)
        if ($e.NewFocus -and $e.NewFocus -isnot [Windows.Controls.Primitives.MenuBase] -and $e.NewFocus -isnot [Windows.Controls.MenuItem]) { Close-WtTicketPersonAdd $s.Tag.Value }
    })
}
function Update-WtTicketPeopleView($Page,[int]$Focus=-1) {
    $Page.People.Children.Clear()
    $Page.PersonRows=[Collections.Generic.List[object]]::new()
    $last=''; $target=$null
    foreach ($person in (Get-WtTicketPeople $Page.Data $Page.Data.Rows[$Page.Id])) {
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Ticket.Person'
        $row=@{Page=$Page; Person=$person; Line=$line; Role=$null; Name=$null; Remove=$null}
        $dock=[Windows.Controls.DockPanel]::new(); $dock.Tag=$row; $line.Child=$dock
        $line.Add_MouseLeftButtonUp({ param($s,$e) $e.Handled=$true; Open-WtTicketPersonCard $s.Child.Tag })   # 역할과 이름 사이의 빈 곳
        $remove=New-WtButton '' Icon 0xE711 '사람 빼기'; $remove.Content.FontSize=10; Set-WtStyle $remove 'Row.Remove'; $remove.Margin='4,0,4,0'
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($person.Name) 빼기")
        $remove.Add_Click({ param($s,$e) Remove-WtTicketPersonFrom $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $slot=[Windows.Controls.Grid]::new(); Set-WtStyle $slot 'Ticket.RoleSlot'
        $role=[Windows.Controls.Button]::new(); Set-WtStyle $role ($person.Role -ceq $last ? 'Ticket.Role.Same' : 'Ticket.Role')
        $role.Content=New-WtText $person.RoleName 'Ticket.RoleText'
        $role.ToolTip=$person.RoleName.Length -gt 6 ? "$($person.RoleName)`n역할 바꾸기" : '역할 바꾸기'
        [Windows.Automation.AutomationProperties]::SetName($role,"$($person.Name)의 역할 $($person.RoleName), 바꾸기")
        $role.Add_Click({ param($s,$e) Open-WtTicketPersonRole $s.Tag })
        [void]$slot.Children.Add($role); [void]$dock.Children.Add($slot)
        $name=[Windows.Controls.Button]::new(); Set-WtStyle $name 'Ticket.PersonName'
        $name.Content=New-WtText $person.Name 'Ticket.CheckText'; $name.ToolTip=$person.Name.Length -gt 10 ? $person.Name : $null
        [Windows.Automation.AutomationProperties]::SetName($name,"$($person.RoleName) $($person.Name)")
        $name.Add_Click({ param($s,$e) Open-WtTicketPersonCard $s.Tag })
        [void]$dock.Children.Add($name)
        $row.Role=$role; $row.Name=$name; $row.Remove=$remove
        $role.Tag=$name.Tag=$remove.Tag=$row
        # ×는 오른쪽에 붙이려고 먼저 넣었다. Tab은 보이는 순서(역할 → 이름 → ×)로 간다
        [Windows.Input.KeyboardNavigation]::SetTabNavigation($dock,'Local'); $role.TabIndex=0; $name.TabIndex=1; $remove.TabIndex=2
        $last=$person.Role
        $Page.PersonRows.Add($row); [void]$Page.People.Children.Add($line)
        if ($person.Index -eq $Focus) { $target=$row }
    }
    if ($target) { $Page.People.UpdateLayout(); [void]$target.Name.Focus() }
}
# 바꾸고 그 줄로 포커스를 옮긴다. 넣거나 역할을 바꾼 줄은 자료의 맨 끝에 놓인다
function Invoke-WtTicketPersonChange($Page,[hashtable]$Arguments) {
    $result=Set-WtTicketPerson $Page.Data $Page.Id @Arguments
    if (!$result.Success) {
        if ($Arguments.Action -eq 'add') { Show-WtTicketPersonError $Page $result.Reason } else { Show-WtRecordNotice $Page $result.Reason }
        return $false
    }
    $Page.Detail=$Page.Data.Detail
    $focus=switch ($Arguments.Action) { remove { -1 } link { $Arguments.Index } default { $result.Value.people.Count-1 } }
    Update-WtTicketPeopleView $Page $focus
    Set-WtTicketViewChanged -DeferBadge
    $true
}
function Open-WtTicketPersonAdd($Page) {
    $Page.PersonBox.Clear()
    $Page.PersonSlot.Visibility='Visible'
    $Page.PersonSlot.UpdateLayout(); $Page.PersonSlot.BringIntoView()
    # P를 누른 글자가 칸에 들어가지 않게 이번 키가 끝난 뒤에 옮긴다
    [void]$Page.PersonBox.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]{ [void]$script:activeDetail.PersonBox.Focus() })
}
# 넣지 못한 이유는 이름 칸 바로 아래에 보이고, 이름을 고치면 지운다
function Show-WtTicketPersonError($Page,[string]$Reason) {
    $Page.PersonError.Text=$Reason
    $Page.PersonError.Visibility=$Reason ? 'Visible' : 'Collapsed'
    Set-WtInputError $Page.PersonBox $Reason
    if ($Reason) { $Page.PersonSlot.UpdateLayout(); $Page.PersonSlot.BringIntoView() }
}
function Close-WtTicketPersonAdd($Page) {
    if ($Page.PersonSlot.Visibility -ne 'Visible') { return }
    $Page.PersonBox.Clear()
    $Page.PersonSlot.Visibility='Collapsed'
}
function Add-WtTicketPersonFrom($Page,$Pick) {
    $id=$Pick.Contact.id
    $taken=@(if ($id) { foreach ($row in $Page.PersonRows) { if ($row.Person.Contact -ceq $id) { $row.Person.Role } } })
    $role=Get-WtPersonRole $Page.Data $Pick.Contact $taken
    $arguments=@{Action='add'; Role=$role.Key}
    if ($id) { $arguments.Contact=$id } else { $arguments.Name=$Pick.Name }
    if (!(Invoke-WtTicketPersonChange $Page $arguments)) { return }
    Close-WtTicketPersonAdd $Page
    if ($role.Ask) { Open-WtTicketPersonRole @($Page.PersonRows | Sort-Object { $_.Person.Index })[-1] }
}
function Open-WtTicketPersonRole($Row) {
    $p=$Row.Page; $p.People.UpdateLayout()
    $taken=@(foreach ($other in $p.PersonRows) { if ($Row.Person.Contact -and $other.Person.Index -ne $Row.Person.Index -and $other.Person.Contact -ceq $Row.Person.Contact) { $other.Person.Role } })
    if (Open-WtRolePicker $p.RoleFly $p.Data $Row.Line $Row.Person.Role $taken { param($key,$row)
        if ($key -cne $row.Person.Role) { [void](Invoke-WtTicketPersonChange $row.Page @{Action='role'; Index=$row.Person.Index; Role=$key}) }
    } $Row $Row.Name) { $Row.Line.Tag='role' }
}
function Open-WtTicketPersonCard($Row) {
    $p=$Row.Page; $p.People.UpdateLayout()
    $contact=$Row.Person.Contact ? $p.Data.Contacts[$Row.Person.Contact] : $null
    if (Open-WtContactCard $p.CardFly $p.Data $contact $Row.Line @{
        Tickets={ param($row) Show-WtTicketsOfContact $row.Person.Contact }
        Edit={ param($row) Show-WtContactEditor $row.Page.Data $row.Page.Data.Contacts[$row.Person.Contact] { param($text,$undo,$value) Show-WtRecordNotice $script:activeDetail $text $undo $value } }
        Link={ param($row)
            if (Invoke-WtTicketPersonChange $row.Page @{Action='link'; Index=$row.Person.Index}) { Show-WtRecordNotice $row.Page "「$($row.Person.Name)」 연락처를 만들었습니다." }
        }
        Failed={ param($why,$row) Show-WtRecordNotice $row.Page $why }
    } $Row $Row.Name) { $Row.Line.Tag='card' }
}
function Remove-WtTicketPersonFrom($Row) {
    $p=$Row.Page; $index=$Row.Person.Index
    $line=Get-WtTicketPersonLine $p.Data $p.Id $index
    if (!(Invoke-WtTicketPersonChange $p @{Action='remove'; Index=$index})) { return }
    [void]$p.PersonAdd.Focus()   # 누른 단추가 줄과 함께 사라져도 포커스가 화면 밖으로 빠지지 않게(이어서 P · E가 먹는다)
    Show-WtRecordNotice $p "$($Row.Person.Name) 님을 뺐습니다." {
        param($old)
        $p=$script:activeDetail
        $result=Restore-WtTicketPerson $p.Data $old.Id $old.Index $old.Line
        if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
        if ($p.Id -ceq $old.Id) { $p.Detail=$p.Data.Detail; Update-WtTicketPeopleView $p }
        Set-WtTicketViewChanged -DeferBadge
    } @{Id=$p.Id; Index=$index; Line=$line}
}

# ---- 체크: 늘 한 줄. 상자를 누르면 완료, 글을 누르면(참고가 있을 때만) 참고 창
function Update-WtTicketChecksView($Page) {
    $Page.Checks.Children.Clear()
    $Page.CheckRows=[Collections.Generic.List[object]]::new()
    for ($i=0; $i -lt $Page.Detail.Checks.Count; $i++) {
        $line=$Page.Detail.Checks[$i]
        if ($line.text -isnot [string]) { continue }
        $row=@{Page=$Page; Index=$i; HasNote=[bool]([string]$line.note).Trim(); Text=$null; Time=$null; Box=$null}
        $dock=[Windows.Controls.DockPanel]::new(); $dock.Height=28
        $box=[Windows.Controls.CheckBox]::new(); Set-WtStyle $box 'Ticket.CheckBox'; $box.Tag=$row
        [Windows.Automation.AutomationProperties]::SetName($box,$line.text)
        $box.Add_Click({ param($s,$e) Set-WtTicketCheckFrom $s.Tag ([bool]$s.IsChecked) })
        [void]$dock.Children.Add($box)
        $time=New-WtText '' 'T.CaptionMuted'; $time.VerticalAlignment='Center'; $time.Margin='8,0,0,0'
        [Windows.Documents.Typography]::SetNumeralAlignment($time,'Tabular')
        [Windows.Controls.DockPanel]::SetDock($time,'Right')
        [void]$dock.Children.Add($time)
        if ($row.HasNote) {
            $text=[Windows.Controls.Button]::new(); $text.Content=$line.text; $text.Tag=$row
            [Windows.Automation.AutomationProperties]::SetName($text,$line.text)
            [Windows.Automation.AutomationProperties]::SetHelpText($text,'참고 보기')
            $text.Add_Click({ param($s,$e) Show-WtTicketNote $s.Tag.Page $s.Tag.Index })
        } else { $text=New-WtText $line.text 'Ticket.CheckText'; $text.ToolTip=$line.text }
        [void]$dock.Children.Add($text)
        $row.Box=$box; $row.Text=$text; $row.Time=$time
        Update-WtTicketCheckRow $row
        $Page.CheckRows.Add($row)
        [void]$Page.Checks.Children.Add($dock)
    }
    Update-WtTicketCheckCount $Page
}
function Update-WtTicketCheckRow($Row) {
    $line=$Row.Page.Detail.Checks[$Row.Index]
    $Row.Box.IsChecked=[bool]$line.at
    $Row.Time.Text=Format-WtTicketDate $line.at -Check
    Set-WtStyle $Row.Text (($Row.HasNote ? 'Ticket.NoteLine' : 'Ticket.CheckText')+($line.at ? '.Done' : ''))
}
function Update-WtTicketCheckCount($Page) {
    $done=@($Page.CheckRows | Where-Object { $_.Box.IsChecked }).Count
    $Page.CheckCount.Text=$Page.CheckRows.Count ? "$done/$($Page.CheckRows.Count)" : ''
    $Page.CheckReset.Visibility=$done ? 'Visible' : 'Collapsed'
}
function Set-WtTicketCheckFrom($Row,[bool]$Checked) {
    $page=$Row.Page
    $result=Set-WtTicketCheck $page.Data $page.Id $Row.Index $Checked
    if ($result.Success) { $page.Detail=$page.Data.Detail; Set-WtTicketViewChanged -DeferBadge }
    else { Show-WtRecordNotice $page $result.Reason }
    Update-WtTicketCheckRow $Row
    Update-WtTicketCheckCount $page
}
# 체크 목록을 통째로 바꾼 뒤 되돌리기. 앞의 목록을 그대로 다시 저장한다
function Set-WtTicketCheckList($Page,$Checks,[string]$Message) {
    $before=$Page.Detail.Checks
    $result=Set-WtTicketFields $Page.Data $Page.Id @{} -Checks @($Checks)
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    $Page.Detail=$Page.Data.Detail
    Update-WtTicketChecksView $Page
    Set-WtTicketViewChanged -DeferBadge
    if (!$Message) { return }
    Show-WtRecordNotice $Page $Message { param($old) $p=$script:activeDetail; if ($p.Id -ceq $old.Id) { Set-WtTicketCheckList $p $old.Checks } } @{Id=$Page.Id; Checks=$before}
}
function Invoke-WtTicketResetChecks($Page) {
    Set-WtTicketCheckList $Page @(foreach ($line in $Page.Detail.Checks) { @{text=$line.text; at=$null; note=$line.note} }) '체크를 모두 해제했습니다.'
}
function Invoke-WtTicketImportChecks($Page) {
    $picked=Select-WtTicketChecklistFromSource
    if ($null -eq $picked) { return }
    if ($picked.Error) { Show-WtRecordNotice $Page $picked.Error; return }
    Set-WtTicketCheckList $Page (@($Page.Detail.Checks)+@($picked.Lines | ForEach-Object { @{text=$_; at=$null; note=''} })) "체크 $($picked.Lines.Count)줄을 가져왔습니다."
}

# 참고 창: 메모 읽기 보기와 같은 마크다운 렌더러. 체크했는지와 상관없이 언제든 볼 수 있다
function New-WtTicketNoteDialog([string]$Title,[string]$Note) {
    Import-WtMarkdownCore
    $modal=New-WtCardModal '참고' 640 480
    $body=[Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Note.Body'
    $heading=New-WtText $Title 'T.Dialog'; $heading.Margin='0,0,8,12'
    [Windows.Controls.DockPanel]::SetDock($heading,'Top'); [void]$body.Children.Add($heading)
    $view=New-WtMarkdownView -Scroll -BaseDir (Get-WtDataRoot)
    [Windows.Automation.AutomationProperties]::SetName($view,'참고')
    Set-WtMarkdownText $view $Note
    [void]$body.Children.Add($view)
    $modal.Body.Child=$body
    $close=New-WtButton '닫기'; $close.IsCancel=$true
    [void]$modal.Buttons.Children.Add($close)
    $modal.View=$view; $modal.Heading=$heading; $modal.CloseText=$close
    $modal.Window.Tag=$view
    $modal.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Focus() })
    $modal
}
function Show-WtTicketNote($Page,[int]$Index) {
    $line=$Page.Detail.Checks[$Index]
    if (!([string]$line.note).Trim()) { return }
    try { [void](New-WtTicketNoteDialog $line.text $line.note).Window.ShowDialog() }
    catch { Show-WtRecordNotice $Page $_.Exception.Message }
}

# ---- 관련 티켓: 번호와 제목. 올리면 오른쪽 끝에 ×
function Update-WtTicketRelationsView($Page) {
    $Page.Related.Children.Clear()
    foreach ($other in (Get-WtTicketRelations $Page.Data $Page.Id)) {
        $row=[Windows.Controls.Border]::new(); Set-WtStyle $row 'Row.Soft'
        $dock=[Windows.Controls.DockPanel]::new(); $row.Child=$dock
        $target=@{Page=$Page; Id=$other.id}
        $remove=New-WtButton '' Icon 0xE711 '관련 빼기'; $remove.Content.FontSize=10; Set-WtStyle $remove 'Row.Remove'; $remove.Margin='4,0,4,0'
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($other.id) 관련 빼기")
        $remove.Tag=$target
        $remove.Add_Click({ param($s,$e) Remove-WtTicketRelationFrom $s.Tag.Page $s.Tag.Id })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $open=[Windows.Controls.Button]::new(); Set-WtStyle $open 'Row.Open'; $open.Tag=$target
        $open.ToolTip="$($other.title) · $(Get-WtTicketStatus $other.status)"
        [Windows.Automation.AutomationProperties]::SetName($open,"$($other.id) $($other.title)")
        $line=[Windows.Controls.DockPanel]::new(); $line.Margin='8,0,0,0'
        $number=New-WtText $other.id 'T.CaptionMuted'; $number.VerticalAlignment='Center'; $number.Margin='0,1,8,0'; [Windows.Documents.Typography]::SetNumeralAlignment($number,'Tabular')
        [void]$line.Children.Add($number)
        [void]$line.Children.Add((New-WtText $other.title ($other.status -ceq 'done' ? 'Ticket.CheckText.Done' : 'Ticket.CheckText')))
        $open.Content=$line
        $open.Add_Click({ param($s,$e) Open-WtTicketPage $s.Tag.Id })
        [void]$dock.Children.Add($open)
        [void]$Page.Related.Children.Add($row)
    }
}
function Remove-WtTicketRelationFrom($Page,[string]$Other) {
    $result=Set-WtTicketRelation $Page.Data $Page.Id $Other -Remove
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    Update-WtTicketRelationsView $Page
    Set-WtTicketViewChanged -DeferBadge
    Show-WtRecordNotice $Page "$Other 관련을 뺐습니다." {
        param($pair)
        $p=$script:activeDetail
        $result=Set-WtTicketRelation $p.Data $pair.Id $pair.Other
        if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
        if ($p.Id -ceq $pair.Id) { Update-WtTicketRelationsView $p }
        Set-WtTicketViewChanged -DeferBadge
    } @{Id=$Page.Id; Other=$Other}
}
# 번호를 외우지 않아도 되게 번호나 제목으로 찾아 고른다. 최근 만든 것부터 50건까지 보인다
function New-WtTicketRelationDialog($Page) {
    $d=New-WtModal '관련 티켓 추가'
    $d.Page=$Page
    $search=New-WtSearchBox '찾기'; $d.Box=$search.Box
    [Windows.Automation.AutomationProperties]::SetName($d.Box,'관련 티켓 찾기')
    [void](Add-WtChild $d.Body $search.Root)
    $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Memo.PickList'; $d.List=$list
    [Windows.Automation.AutomationProperties]::SetName($list,'티켓')
    [void](Add-WtChild $d.Body $list)
    $d.Empty=New-WtText '찾은 것이 없습니다.' 'T.Sub'; $d.Empty.Visibility='Collapsed'; [void](Add-WtChild $d.Body $d.Empty)
    $d.Accept=New-WtButton '추가' Primary; $d.Cancel=New-WtButton '취소'
    $d.Accept.IsDefault=$d.Cancel.IsCancel=$true
    foreach ($element in $d.Box,$list,$d.Accept) { if ($element -ne $d.Box) { $element.Tag=$d } }
    $d.Window.Tag=$d
    $d.Box.Add_TextChanged({ param($s,$e) Update-WtTicketRelationList $script:relationDialog })
    $d.Box.Add_PreviewKeyDown({
        param($s,$e)
        $dialog=$script:relationDialog
        $step=switch ($e.Key) { Down {1} Up {-1} default {0} }
        if (!$step -or !$dialog.List.Items.Count) { return }
        $dialog.List.SelectedIndex=[Math]::Clamp($dialog.List.SelectedIndex+$step,0,$dialog.List.Items.Count-1)
        $dialog.List.ScrollIntoView($dialog.List.SelectedItem)
        $e.Handled=$true
    })
    $accept={ param($s,$e) Complete-WtTicketRelation $s.Tag }
    $d.Accept.Add_Click($accept)
    $list.Add_MouseDoubleClick($accept)
    [void](Add-WtChild $d.Buttons $d.Accept); [void](Add-WtChild $d.Buttons $d.Cancel)
    $d.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Box.Focus() })
    $script:relationDialog=$d
    Update-WtTicketRelationList $d
    $d
}
function Update-WtTicketRelationList($Dialog) {
    $page=$Dialog.Page
    $found=Find-WtTicket $page.Data $Dialog.Box.Text @{} id desc $Dialog.Last
    if ($found.Reason) { return }   # 치는 중인 찾기 식은 앞 목록을 그대로 둔다
    $Dialog.Last=$found
    $skip=@($page.Id)+@($page.Data.Rows[$page.Id].related)
    $rows=[Collections.Generic.List[object]]::new()
    foreach ($item in $found.Items) {
        if ($item.id -cin $skip) { continue }
        $rows.Add([pscustomobject]@{Title=$item.title; Sub="$($item.id) · $(Get-WtTicketStatus $item.status)"; Value=$item.id; Linked=$false; LinkedShown='Collapsed'; Selectable=$true})
        if ($rows.Count -ge 50) { break }
    }
    $Dialog.List.ItemsSource=$rows
    $Dialog.List.SelectedIndex=$rows.Count ? 0 : -1
    $Dialog.List.Visibility=$rows.Count ? 'Visible' : 'Collapsed'
    $Dialog.Empty.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    $Dialog.Accept.IsEnabled=$rows.Count -gt 0
}
function Complete-WtTicketRelation($Dialog) {
    $item=$Dialog.List.SelectedItem
    if (!$item) { return }
    $p=$Dialog.Page
    $result=Set-WtTicketRelation $p.Data $p.Id $item.Value
    if (!$result.Success) { $Dialog.Error.Text=$result.Reason; $Dialog.Error.Visibility='Visible'; return }
    Update-WtTicketRelationsView $p
    Set-WtTicketViewChanged -DeferBadge
    if ($Dialog.Window.IsVisible) { $Dialog.Window.DialogResult=$true }
}
function Show-WtTicketRelationDialog($Page) { [void](New-WtTicketRelationDialog $Page).Window.ShowDialog() }

# ---- 기록: 시각 순. 날짜는 바뀌는 줄에만 쓴다. 화면에 들어온 줄만 만들고 편집 중인 줄은 가상화 대상에서 잠깐 뺀다
function Update-WtTicketRecordsView($Page,[string]$Select) {
    if ($Page.Editor) { Close-WtTicketRecordEditor $Page.Editor.Tag -Leaving }
    $scroll=Get-WtVisualChild $Page.Records ([Windows.Controls.ScrollViewer]); $offset=$scroll.VerticalOffset
    $rows=[Collections.Generic.List[object]]::new(); $last=''; $chosen=$null
    foreach ($record in (Get-WtTicketRecords $Page.Detail).Items) {
        $day=([string]$record.at).Substring(0,10)
        $row=@{Record=$record; Day=($day -cne $last ? (Format-WtTicketDate $day) : ''); Gap=($rows.Count -and $day -cne $last)}
        $last=$day
        $rows.Add($row)
        if ($Select -and $record.id -ceq $Select) { $chosen=$row }
    }
    $Page.RecordItems=$rows
    $Page.Records.ItemsSource=$rows
    $Page.NoRecords.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    if ($chosen) { $Page.Records.SelectedItem=$chosen; $Page.Records.ScrollIntoView($chosen) }
    elseif ($scroll) { $scroll.ScrollToVerticalOffset($offset) }
}
function Initialize-WtTicketRecordRow($Item) {
    $page=[Windows.Controls.ItemsControl]::ItemsControlFromItemContainer($Item).Tag
    $grid=Get-WtVisualChild $Item ([Windows.Controls.Grid])
    if (!$grid -or !$page) { return }
    $record=$Item.Content.Record
    $day,$time,$text,$more,$tag=$grid.Children
    $row=@{Grid=$grid; Page=$page; Record=$record; Item=$Item; Day=$day; Time=$time; Text=$text; More=$more; TagButton=$tag}
    $Item.Tag=$time.Tag=$more.Tag=$tag.Tag=$row
    if ($Item.Content.Gap) { $Item.Margin='0,8,0,0' }
    $day.Text=$Item.Content.Day
    $when=(ConvertFrom-WtStamp $record.at).DateTime
    $time.Content=$when.ToString('HH:mm')
    $time.ToolTip='시각 고치기'+$($record.entered ? "`n처음 적은 시각 $(Format-WtTicketDate $record.entered -Check)" : '')
    [Windows.Automation.AutomationProperties]::SetName($time,"$($when.ToString('HH:mm')) 시각 고치기")
    $time.Add_Click({ param($s,$e) Open-WtTicketTime $s.Tag $s })
    $names=@($record.files | ForEach-Object name)
    if ($record.text) { $text.Text=$record.text } else { $text.Text=$names -join ', '; Set-WtResource $text Foreground 'B.Text.Tertiary' }
    $tag.Visibility=$names.Count ? 'Visible' : 'Collapsed'
    if ($names.Count) {
        $tag.Content="첨부 $($names.Count)"; $tag.ToolTip=$names -join "`n"
        $tag.Add_Click({ param($s,$e) Open-WtTicketFiles $s.Tag $s; $e.Handled=$true })
    }
    $more.Add_Click({ param($s,$e)
        $p=$s.Tag.Page
        $p.Records.SelectedItem=$s.Tag.Item.Content
        $p.MenuRow=$s.Tag
        $s.ContextMenu=$p.RecordMenu
        Open-WtButtonMenu $s -Right
    })
    [Windows.Automation.AutomationProperties]::SetName($Item,"$($when.ToString('MM-dd HH:mm')) $($text.Text)")
    $Item.Add_KeyDown({param($s,$e)
        $r=$s.Tag
        if ($e.Key -eq 'Return' -and $r.Record.files.Count -and !$r.Page.Editor) { Open-WtTicketFiles $r $r.TagButton; $e.Handled=$true }
    })
    $Item.ContextMenu=$page.RecordMenu
    $Item.Add_ContextMenuOpening({ param($s,$e) $s.Tag.Page.MenuRow=$s.Tag; $s.Tag.Page.RecordMenu.Placement='MousePoint' })
}
function New-WtTicketRecordMenu($Page) {
    $menu=New-WtHomePinContextMenu
    $menu.Tag=$Page
    $menu.Add_Opened({ param($s,$e) $s.Tag.OpenMenu=$s })
    $menu.Add_Closed({ param($s,$e) if ($s.Tag.OpenMenu -eq $s) { $s.Tag.OpenMenu=$null } })
    [void]$menu.Items.Add((New-WtMenuItem '편집' { param($p) if ($p.MenuRow) { Edit-WtTicketRecordRow $p.MenuRow } } $Page -Icon 0xE70F))
    [void]$menu.Items.Add((New-WtMenuItem '시각 고치기' { param($p) if ($p.MenuRow) { Open-WtTicketTime $p.MenuRow $p.MenuRow.Time } } $Page -Icon 0xE823))
    [void]$menu.Items.Add((New-WtMenuItem '복사' { param($p) if ($p.MenuRow) { Set-WtTicketClipboardText $p.MenuRow.Record.text; Show-WtRecordNotice $p '기록을 복사했습니다.' } } $Page -Icon 0xE8C8))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '삭제' { param($p) if ($p.MenuRow) { Remove-WtTicketRecordRow $p.MenuRow } } $Page -Icon 0xE74D -Danger))
    $menu
}
function Set-WtTicketClipboardText([string]$Text) { [Windows.Clipboard]::SetText($Text) }
# 기록 하나를 바꾸고 다시 그린다. 실패하면 이유를 보이고 $null
function Invoke-WtTicketRecordChange($Page,[hashtable]$Arguments,[string]$Select) {
    $result=Set-WtTicketRecord $Page.Data $Page.Id @Arguments
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    $Page.Detail=$Page.Data.Detail
    Update-WtTicketRecordsView $Page $Select
    Set-WtTicketViewChanged -DeferBadge
    $result.Value
}
# 알림 줄의 실행 취소: 그 티켓을 아직 보고 있을 때만 되돌린다
function Show-WtRecordUndo($Page,[string]$Message,[hashtable]$Arguments) {
    Show-WtRecordNotice $Page $Message {
        param($old)
        $p=$script:activeDetail
        if ($p.Id -ceq $old.Id -and (Invoke-WtTicketRecordChange $p $old.Arguments $old.Arguments.RecordId)) { Hide-WtRecordNotice $p }
    } @{Id=$Page.Id; Arguments=$Arguments}
}
function Remove-WtTicketRecordRow($Row) {
    $p=$Row.Page; $id=$Row.Record.id
    if (!(Invoke-WtTicketRecordChange $p @{Action='delete'; RecordId=$id})) { return }
    Show-WtRecordUndo $p '기록을 삭제했습니다.' @{Action='restore'; RecordId=$id}
}
function Close-WtTicketRecordEditor($Row,[switch]$Leaving) {
    $Row.Grid.Children.Remove($Row.Page.Editor)
    $Row.Page.Editor=$null
    $Row.Text.Visibility='Visible'
    [Windows.Controls.VirtualizingPanel]::SetIsContainerVirtualizable($Row.Item,$true)
    if (!$Leaving) { [void]$Row.Item.Focus() }
}
function Edit-WtTicketRecordRow($Row) {
    $p=$Row.Page
    if ($p.Editor) { Close-WtTicketRecordEditor $p.Editor.Tag }
    $box=[Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Form.Input'
    $box.Height=28; $box.MinHeight=0; $box.Margin='-10,-4,0,-4'; $box.VerticalAlignment='Top'; $box.MaxLength=2000
    $box.Text=$Row.Record.text
    $box.Tag=$Row
    [Windows.Automation.AutomationProperties]::SetName($box,'기록 편집')
    $p.Editor=$box
    [Windows.Controls.VirtualizingPanel]::SetIsContainerVirtualizable($Row.Item,$false)
    $Row.Text.Visibility='Collapsed'
    [Windows.Controls.Grid]::SetColumn($box,2)
    [void]$Row.Grid.Children.Add($box)
    $box.Add_PreviewKeyDown({param($s,$e)
        if ($e.Key -notin 'Return','Escape') { return }
        $e.Handled=$true
        if ($e.Key -eq 'Escape') { Close-WtTicketRecordEditor $s.Tag; return }
        Save-WtTicketRecordEditor $s
    })
    # 다른 곳을 누르면 넣고 접는다(고친 글을 말없이 버리지 않는다)
    $box.Add_LostKeyboardFocus({param($s,$e)
        [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background,[Action[object]]{
            param($b) if ([object]::ReferenceEquals($b.Tag.Page.Editor,$b) -and !$b.IsKeyboardFocusWithin -and $b.IsVisible -and !$b.ContextMenu.IsOpen) { Save-WtTicketRecordEditor $b }
        },$s)
    })
    [void](Set-WtInputFocus $box)
    $box.SelectAll()
}
function Save-WtTicketRecordEditor($Box) {
    $r=$Box.Tag; $p=$r.Page
    if ($Box.Text -ceq $r.Record.text) { Close-WtTicketRecordEditor $r; return }
    $result=Set-WtTicketRecord $p.Data $p.Id edit -Text $Box.Text -RecordId $r.Record.id
    if (!$result.Success) { Set-WtInputError $Box $result.Reason; Show-WtRecordNotice $p $result.Reason; [void]$Box.Focus(); return }
    $p.Detail=$p.Data.Detail
    $p.Editor=$null
    Update-WtTicketRecordsView $p $r.Record.id
    Set-WtTicketViewChanged -DeferBadge
}

# ---- 시각 고치기: 저장하면 시각 순으로 다시 놓인다. 처음 적은 시각은 자료가 entered에 남긴다
function New-WtTicketTimeFly($Page) {
    $xaml=@'
<StackPanel {NS} Margin="8">
  <StackPanel Orientation="Horizontal">
    <Grid x:Name="DateSlot" Width="136">
      <TextBox x:Name="Date" Style="{DynamicResource Form.Input}" AutomationProperties.Name="기록 날짜" Typography.NumeralAlignment="Tabular"/>
      <Button x:Name="Calendar" Style="{DynamicResource Ticket.Calendar}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE787;" FontSize="14"/></Button>
    </Grid>
    <TextBox x:Name="Time" Style="{DynamicResource Form.Input}" Width="72" Margin="8,0" AutomationProperties.Name="기록 시각" Typography.NumeralAlignment="Tabular"/>
    <Button x:Name="Save" Style="{DynamicResource Btn}" Content="저장"/>
  </StackPanel>
  <TextBlock x:Name="Note" Style="{DynamicResource T.CaptionMuted}" Margin="0,8,0,0"/>
</StackPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $t=Get-WtNamedElements $root $xaml
    $t.Page=$Page
    $Page.TimeUi=$t
    $Page.TimeFly=New-WtFly $Page.Body $root
    $Page.TimeFly.First=$t.Time
    $t.Save.Tag=$t.Calendar.Tag=$root.Tag=$t
    $t.Save.Add_Click({ param($s,$e) Save-WtTicketTime $s.Tag })
    $popup=[Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen=$false; $popup.Placement='Bottom'; $popup.PlacementTarget=$t.DateSlot
    [void]$t.DateSlot.Children.Add($popup)
    $date=$t.Date
    $t.Picker=New-WtDayPicker $popup ({ param($day) $date.Text=$day.ToString('yyyy-MM-dd'); [void]$date.Focus() }.GetNewClosure())
    $t.Calendar.Add_Click({ param($s,$e) Open-WtDayPicker $s.Tag.Picker (ConvertTo-WtTicketFormDate $s.Tag.Date.Text) ([datetime]::Today) })
    $root.Add_KeyDown({ param($s,$e)
        if ($e.Key -eq 'Return') { $e.Handled=$true; Save-WtTicketTime $s.Tag }
        elseif ($e.Key -eq 'F4') { $e.Handled=$true; Open-WtDayPicker $s.Tag.Picker (ConvertTo-WtTicketFormDate $s.Tag.Date.Text) ([datetime]::Today) }
    })
}
function Open-WtTicketTime($Row,$Anchor) {
    $p=$Row.Page; $t=$p.TimeUi
    $when=(ConvertFrom-WtStamp $Row.Record.at).DateTime
    $t.Row=$Row
    $t.Date.Text=$when.ToString('yyyy-MM-dd'); $t.Time.Text=$when.ToString('HH:mm')
    Set-WtTicketTimeNote $t ''
    $p.Records.SelectedItem=$Row.Item.Content
    [void](Open-WtFly $p.TimeFly $Anchor)
}
function Set-WtTicketTimeNote($Ui,[string]$Reason) {
    $record=$Ui.Row.Record
    $Ui.Note.Text=$Reason ? $Reason : "처음 적은 시각($(Format-WtTicketDate ($record.entered ?? $record.at) -Check))도 남습니다."
    Set-WtStyle $Ui.Note ($Reason ? 'T.Error' : 'T.CaptionMuted')
}
function Save-WtTicketTime($Ui) {
    $row=$Ui.Row; $p=$row.Page; $record=$row.Record
    $date=ConvertTo-WtTicketFormDate $Ui.Date.Text; $time=ConvertFrom-WtTimeInput $Ui.Time.Text
    if (!$date) { Set-WtTicketTimeNote $Ui "날짜는 $([datetime]::Today.ToString('yyyy-MM-dd'))처럼 입력하세요."; [void](Set-WtInputFocus $Ui.Date); return }
    if ($null -eq $time) { Set-WtTicketTimeNote $Ui (Get-WtTimeInputHint); [void](Set-WtInputFocus $Ui.Time); return }
    $minute="$($date.ToString('yyyy-MM-dd'))T$time"
    if ($minute -gt [datetime]::Now.ToString('yyyy-MM-ddTHH:mm')) { Set-WtTicketTimeNote $Ui '앞으로의 시각은 넣을 수 없습니다.'; [void](Set-WtInputFocus $Ui.Time); return }
    Close-WtFly $p.TimeFly
    if (([string]$record.at).StartsWith($minute)) { return }
    # 화면은 분까지만 보이므로, 처음 적은 분으로 되돌리면 초까지 같은 처음 시각으로 돌린다
    $first=[string]($record.entered ?? $record.at)
    $at=$first.StartsWith($minute) ? $first : (Get-WtStamp ([datetime]::ParseExact($minute,'yyyy-MM-ddTHH:mm',[cultureinfo]::InvariantCulture)))
    $old=$record.at; $id=$record.id
    if (!(Invoke-WtTicketRecordChange $p @{Action='retime'; RecordId=$id; RecordAt=$at} $id)) { return }
    Show-WtRecordUndo $p '기록 시각을 고쳤습니다.' @{Action='retime'; RecordId=$id; RecordAt=$old}
}

# ---- 첨부 목록: 그 줄 아래에 펼친다. 이름은 열기, ×와 Delete는 그 파일만 빼기
function Get-WtTicketFileIcon([string]$Name) {
    switch -Regex ($Name) { '\.(msg|eml)$' { return 0xE715 } '\.(png|jpe?g|gif|bmp|webp)$' { return 0xE8B9 } default { return 0xE8A5 } }
}
function New-WtTicketFileFly($Page) {
    $Page.FileBody=New-WtStack
    $Page.FileFly=New-WtFly $Page.Body $Page.FileBody 400
}
function Open-WtTicketFiles($Row,$Anchor) {
    $p=$Row.Page
    $p.FileBody.Children.Clear(); $p.FileRows=[Collections.Generic.List[object]]::new()
    foreach ($file in $Row.Record.files) {
        $target=@{Row=$Row; Name=$file.name}
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Row.Soft'; $line.MinHeight=36
        $dock=[Windows.Controls.DockPanel]::new(); $line.Child=$dock
        $remove=New-WtButton '' Icon 0xE711 '이 첨부만 삭제 (Delete)'; $remove.Content.FontSize=10; $remove.Margin='4,0,4,0'; $remove.Tag=$target
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($file.name) 삭제")
        $remove.Add_Click({ param($s,$e) Remove-WtTicketRecordFile $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $open=[Windows.Controls.Button]::new(); Set-WtStyle $open 'Row.Open'; $open.Tag=$target
        [Windows.Automation.AutomationProperties]::SetName($open,"$($file.name) 열기")
        $content=[Windows.Controls.DockPanel]::new(); $content.Margin='12,0,0,0'
        $icon=New-WtIcon (Get-WtTicketFileIcon $file.name); Set-WtStyle $icon 'Menu.Icon'; $icon.Margin='0,0,12,0'; [void]$content.Children.Add($icon)
        $size=New-WtText (Format-WtTicketFileSize $file.size) 'T.CaptionMuted'; $size.VerticalAlignment='Center'; $size.Margin='12,0,0,0'; [Windows.Controls.DockPanel]::SetDock($size,'Right'); [void]$content.Children.Add($size)
        [void]$content.Children.Add((New-WtText $file.name 'Ticket.CheckText'))
        $open.Content=$content
        $open.Add_Click({ param($s,$e) $t=$s.Tag; Close-WtFly $t.Row.Page.FileFly; Open-WtPath (Get-WtTicketPath $t.Row.Page.Id $t.Name) -NotFound '파일이 없습니다.' })
        $open.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Delete') { $e.Handled=$true; Remove-WtTicketRecordFile $s.Tag } })
        [void]$dock.Children.Add($open)
        [void]$p.FileBody.Children.Add($line)
        $p.FileRows.Add(@{Open=$open; Remove=$remove; Name=$file.name})
    }
    $p.FileFly.First=$p.FileRows[0].Open
    $p.Records.SelectedItem=$Row.Item.Content
    [void](Open-WtFly $p.FileFly $Anchor -Right)
}
function Format-WtTicketFileSize([long]$Size) {
    if ($Size -ge 1MB) { '{0:0.#} MB' -f ($Size/1MB) } elseif ($Size -ge 1KB) { '{0:0} KB' -f ($Size/1KB) } else { "$Size B" }
}
# 묻지 않고 빼고 되돌릴 수 있게 한다. 글이 없는 기록에서 마지막 첨부를 빼면 기록도 같이 빠진다
function Remove-WtTicketRecordFile($Target) {
    $p=$Target.Row.Page; $id=$Target.Row.Record.id
    Close-WtFly $p.FileFly
    $line=Invoke-WtTicketRecordChange $p @{Action='removeFile'; RecordId=$id; FileName=$Target.Name} $id
    if (!$line) { return }
    $message=$line.deleted ? '기록을 삭제했습니다.' : "「$($Target.Name)」 첨부를 삭제했습니다."
    Show-WtRecordUndo $p $message @{Action='restoreFile'; RecordId=$id; FileName=@($line.removed)[-1].removedName}
}

# ---- 알림 줄: 입력 상자 위에 10초
function Show-WtRecordNotice($Page,[string]$Message,[scriptblock]$OnUndo,$Value) {
    $Page.Timer.Stop()
    $Page.NoticeText.Text=$Message
    $Page.Undo.Tag=$OnUndo ? @{Do=$OnUndo; Value=$Value} : $null
    $Page.Undo.Visibility=$OnUndo ? 'Visible' : 'Collapsed'
    $Page.Notice.Visibility='Visible'
    $Page.Timer.Start()
}
function Hide-WtRecordNotice($Page) { $Page.Timer.Stop(); $Page.Undo.Tag=$null; $Page.Notice.Visibility='Collapsed' }

# ---- 입력 상자: 글과 붙인 파일. 적던 것은 티켓마다 남는다
function Initialize-WtTicketInput($Page) {
    $Page.Timer=[Windows.Threading.DispatcherTimer]::new()
    $Page.Timer.Interval=[timespan]::FromSeconds(10)
    $Page.Timer.Tag=$Page
    $Page.Timer.Add_Tick({param($s,$e) Hide-WtRecordNotice $s.Tag })
    $Page.Undo.Add_Click({param($s,$e)
        $undo=$s.Tag
        Hide-WtRecordNotice $script:activeDetail
        if ($undo) { & $undo.Do $undo.Value }
    })
    $Page.Input.Tag=$Page
    $Page.Input.Add_TextChanged({param($s,$e)
        $p=$s.Tag
        if (!$p.Draft) { return }
        $p.Draft.Text=$s.Text
        if ($s.Text -or $p.Draft.Chips.Count) { $p.Drafts[$p.Id]=$p.Draft } else { $p.Drafts.Remove($p.Id) }
        $p.Hint.Visibility=$s.Text ? 'Collapsed' : 'Visible'
    })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($Page.Input,{
        param($s,$e) $s.Tag.Composing=$true
    })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputUpdateHandler($Page.Input,{
        param($s,$e) $s.Tag.Composing=[bool]$e.TextComposition.CompositionText
    })
    $Page.Input.AddHandler([Windows.Input.TextCompositionManager]::PreviewTextInputEvent,
        [Windows.Input.TextCompositionEventHandler]{param($s,$e) $s.Tag.Composing=$false},$true)
    $Page.Input.Add_LostKeyboardFocus({param($s,$e) $s.Tag.Composing=$false})
    $Page.Input.Add_PreviewKeyDown({param($s,$e)
        if ($e.Key -eq 'Return' -and !$s.Tag.Composing) { Save-WtTicketDraft $s.Tag; $e.Handled=$true }
    })
    $Page.Attach.Tag=$Page
    $Page.Attach.Add_Click({ param($s,$e)
        $paths=@(Open-WtTicketFileDialog)
        if ($paths.Count) { Add-WtTicketFiles $s.Tag $paths }
    })
    $Page.Root.Tag=$Page
    $Page.Root.Add_PreviewDragOver({param($s,$e)
        if (!$s.Tag.Draft -or !(Test-WtTicketDropData $e.Data)) { return }
        $e.Effects='Copy'; $e.Handled=$true
        Set-WtTicketDropLook $s.Tag $true
    })
    $Page.Root.Add_PreviewDragLeave({param($s,$e) Set-WtTicketDropLook $s.Tag $false })
    $Page.Root.Add_PreviewDrop({param($s,$e)
        Set-WtTicketDropLook $s.Tag $false
        if (!$s.Tag.Draft -or !(Test-WtTicketDropData $e.Data)) { return }
        $e.Handled=$true
        try { Add-WtTicketPayload $s.Tag (Get-WtClipboardPayload $e.Data) } catch { Show-WtRecordNotice $s.Tag $_.Exception.Message }
    })
}
function Test-WtTicketDropData($Data) { $Data.GetDataPresent([Windows.DataFormats]::FileDrop) -or $Data.GetDataPresent('FileGroupDescriptorW') }
function Set-WtTicketDropLook($Page,[bool]$On) {
    $Page.Composer.Tag=$On ? 'drop' : $null
    $Page.Hint.Text=$On ? '여기에 놓으면 붙습니다' : '기록 추가'
}
function Open-WtTicketFileDialog {
    $picker=[Microsoft.Win32.OpenFileDialog]::new()
    $picker.Multiselect=$true
    if ($picker.ShowDialog()) { $picker.FileNames }
}
function Update-WtTicketDraftChips($Page) {
    $Page.Chips.Children.Clear()
    $chips=$Page.Draft.Chips
    $Page.Chips.Visibility=$chips.Count ? 'Visible' : 'Collapsed'
    foreach ($chip in $chips) {
        $border=[Windows.Controls.Border]::new()
        Set-WtStyle $border ($chip.State -eq 'error' ? 'Ticket.DraftChipError' : 'Ticket.DraftChip')
        $border.ToolTip=$chip.Error ? $chip.Error : $chip.Name
        $panel=New-WtStack Horizontal
        $icon=New-WtIcon (Get-WtTicketFileIcon $chip.Name)
        Set-WtStyle $icon 'Menu.Icon'
        $icon.FontSize=12
        [void]$panel.Children.Add($icon)
        $label=New-WtText ($chip.State -eq 'pending' ? "$($chip.Name) · 복사 중" : $chip.Name) 'T.Sub'
        Set-WtResource $label Foreground 'B.Text.Primary'
        $label.VerticalAlignment='Center'
        $label.Margin='6,0,4,0'
        $label.MaxWidth=320
        $label.TextWrapping='NoWrap'
        $label.TextTrimming='CharacterEllipsis'
        [void]$panel.Children.Add($label)
        $close=New-WtButton ''
        Set-WtStyle $close 'Chip.Remove'
        $close.ClearValue([Windows.Controls.ContentControl]::ContentProperty)
        $close.ToolTip="$($chip.Name) 빼기"
        [Windows.Automation.AutomationProperties]::SetName($close,$close.ToolTip)
        $close.IsEnabled=$chip.State -ne 'pending'
        $close.Tag=@{Page=$Page; Chip=$chip}
        $close.Add_Click({param($s,$e)
            $p=$s.Tag.Page
            $c=$s.Tag.Chip
            if ($c.State -eq 'pending') { return }
            if ($c.State -eq 'ready') {
                $result=Remove-WtTicketAttachment $p.Data $p.Id $c.Name
                if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
            }
            [void]$p.Draft.Chips.Remove($c)
            if (!$p.Draft.Chips.Count -and !$p.Draft.Text) { $p.Drafts.Remove($p.Id) }
            Update-WtTicketDraftChips $p
        })
        [void]$panel.Children.Add($close)
        $border.Child=$panel
        [void]$Page.Chips.Children.Add($border)
    }
}
function Add-WtTicketDraftChip($Page,[string]$Name,[hashtable]$Arguments) {
    $chip=@{Name=$Name; Size=0; Error=''; State='pending'}
    $Page.Draft.Chips.Add($chip)
    $Page.Drafts[$Page.Id]=$Page.Draft
    Update-WtTicketDraftChips $Page
    $draft=$Page.Draft
    $update=${function:Complete-WtTicketDraftChip}
    $onDone={param($result) & $update $draft $chip $result}.GetNewClosure()
    Start-WtTicketAttachment $Page.Data $Page.Id @Arguments -OnDone $onDone
}
function Complete-WtTicketDraftChip($Draft,$Chip,$Result) {
    if ($Result.Success) {
        $Chip.Name=$Result.Name
        $Chip.Size=$Result.Size
        $Chip.State='ready'
    } else { $Chip.State='error'; $Chip.Error=$Result.Error }
    if ($script:activeDetail.Draft -eq $Draft) { Update-WtTicketDraftChips $script:activeDetail }
}
function Add-WtTicketFiles($Page,[string[]]$Paths) {
    if (!$Paths.Count -or $Paths.Count -gt 20) { Show-WtRecordNotice $Page '한 번에 파일을 1개에서 20개까지 붙일 수 있습니다.'; return }
    foreach ($path in $Paths) {
        $leaf=[IO.Path]::GetFileName($path.TrimEnd('\','/'))
        if (!$leaf) { $leaf='폴더' }
        Add-WtTicketDraftChip $Page $leaf @{Paths=@($path)}
    }
    $mail=@($Paths | Where-Object { $_ -match '\.(msg|eml)$' })[0]
    Set-WtTicketMailSubject $Page ($mail ? [IO.Path]::GetFileNameWithoutExtension($mail) : '')
}
# 메일이면 제목이 기록 글로 먼저 들어가 골라져 있다. 그대로 Enter를 치거나 바로 다른 글을 친다. 적던 글이 있으면 두고 커서만 옮긴다
function Set-WtTicketMailSubject($Page,[string]$Subject) {
    $fill=$Subject -and !$Page.Input.Text.Trim()
    if ($fill) { $Page.Input.Text=$Subject }
    [void]$Page.Input.Focus()
    if ($fill) { $Page.Input.SelectAll() } else { $Page.Input.Select($Page.Input.Text.Length,0) }
}
# 붙여 넣기와 끌어 놓기가 같이 쓴다
function Add-WtTicketPayload($Page,$Payload) {
    $box=$Page.Input
    $now=[datetime]::Now
    $stamp=$now.ToString('MM-dd HHmmss')
    switch ($Payload.Kind) {
        files { Add-WtTicketFiles $Page $Payload.Paths }
        file { Add-WtTicketDraftChip $Page $Payload.Name @{Bytes=$Payload.Bytes; FileName=$Payload.Name}; Set-WtTicketMailSubject $Page $Payload.Text }
        text {
            $text=$Payload.Text.Trim()
            if ($text.Length -gt 200 -or $text -match '[\r\n]') {
                Add-WtTicketDraftChip $Page "글 $stamp.txt" @{Text=$text; Now=$now}
            } elseif ($text) {
                if ((Get-WtTicketFocus) -ne $box) { [void](Set-WtInputFocus $box); $box.Select($box.Text.Length,0) }
                $at=$box.SelectionStart
                $box.SelectedText=$text
                $box.Select($at+$text.Length,0)
            }
        }
        image { Add-WtTicketDraftChip $Page "그림 $stamp.png" @{Bytes=$Payload.Bytes; Now=$now} }
        other { Show-WtRecordNotice $Page ($Payload.Reason ? $Payload.Reason : '붙여넣을 수 있는 것은 메일 · 그림 · 파일 · 글입니다.') }
    }
}
function Get-WtTicketFocus { [Windows.Input.Keyboard]::FocusedElement }
function Invoke-WtTicketPaste($Page) {
    $focus=Get-WtTicketFocus
    if (!$Page.Draft -or ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and $focus -ne $Page.Input)) { return $false }
    try { Add-WtTicketPayload $Page (Get-WtClipboardPayload) } catch { Show-WtRecordNotice $Page $_.Exception.Message }
    return $true
}
function Save-WtTicketDraft($Page) {
    $draft=$Page.Draft
    if ('pending' -in $draft.Chips.State) { Show-WtRecordNotice $Page '파일을 붙이는 중입니다. 잠시 후 다시 누르세요.'; return }
    if ('error' -in $draft.Chips.State) { Show-WtRecordNotice $Page '오류가 난 첨부를 먼저 빼세요.'; return }
    $text=$draft.Text.Trim()
    if (!$text -and !$draft.Chips.Count) { return }
    $result=Set-WtTicketRecord $Page.Data $Page.Id add -Text $text -Files $draft.Chips.ToArray()
    if (!$result.Success) { Set-WtInputError $Page.Input $result.Reason; Show-WtRecordNotice $Page $result.Reason; return }
    if ([Windows.Controls.Validation]::GetHasError($Page.Input)) { Set-WtInputError $Page.Input '' }
    $Page.Detail=$Page.Data.Detail
    $hadChips=$draft.Chips.Count -gt 0
    $draft.Chips.Clear()
    $Page.Input.Clear()
    $Page.Drafts.Remove($Page.Id)
    if ($hadChips) { Update-WtTicketDraftChips $Page }
    Update-WtTicketRecordsView $Page $result.Value.id
    Set-WtTicketViewChanged -DeferBadge
}
Export-ModuleMember -Function Open-WtTicketDetailView, Update-WtTicketDetailView, Update-WtTicketInfo, Update-WtTicketPeopleView, Open-WtTicketPersonAdd, Update-WtTicketRecordsView, Open-WtTicketFolder, Invoke-WtTicketPaste,
    Show-WtRecordNotice, New-WtTicketNoteDialog, Show-WtTicketNote, New-WtTicketRelationDialog, Show-WtTicketRelationDialog,
    Add-WtTicketBackButton, New-WtTicketNumberText, Get-WtTicketImportLabel, Select-WtTicketChecklistFromSource
