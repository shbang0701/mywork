# 응답 폼 페이지: 왼쪽은 넣는 것(값 표와 대장의 값, 또는 원문), 오른쪽은 나오는 것(작업, 메일). 일하는 순서대로 위에서 아래로 복사한다.
# 티켓에서 열면 티켓의 칸으로 저절로 채우고 쓴 값은 그 티켓에 남는다. 티켓 없이 열면 앱을 끌 때까지만 남는다.
# 오른쪽은 복사할 글을 만드는 함수(ConvertTo-WtTicketReply)가 준 조각을 그대로 그린다. 그래서 보이는 것과 복사되는 것이 늘 같다.
# 다른 탭의 대장은 이름으로만 안다(Get-WtValueSource). 폼이 그 이름을 하나라도 쓸 때만 고르는 칸이 나온다.
$ErrorActionPreference='Stop'
$script:reply=$null   # 떠 있는 페이지
$script:copied=@{}    # 복사한 것: 티켓/폼 → @{ 줄의 Key = 복사한 글 }. 값을 고쳐 글이 달라지면 그 줄의 체크만 풀린다. 앱을 끄면 사라진다
$script:setClipboardData={ param($Data) [Windows.Clipboard]::SetDataObject($Data,$true) }   # 검사가 바꿔 끼운다
$script:setClipboardText={ param($Text) [Windows.Clipboard]::SetText($Text) }
$script:bodyKey='본문'

function Open-WtTicketReplyPage($Data,[string]$Id,[string]$FormId,[switch]$Stay) {
    if (!$Stay) { Push-WtTicketHistory }
    $xaml=@'
<DockPanel {NS}>
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,16,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="8,0,0,0"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DockPanel>
  <Grid x:Name="Body">
    <Grid.ColumnDefinitions><ColumnDefinition Width="45*" MinWidth="320" MaxWidth="560"/><ColumnDefinition Width="55*"/></Grid.ColumnDefinitions>
    <Border x:Name="Side" Style="{DynamicResource Reply.Side}">
      <DockPanel Margin="52,4,0,0">
        <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Section.Head}" Margin="0,0,20,0">
          <StackPanel x:Name="FormActions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="8,0,-5,0"/>
          <Button x:Name="FormName" Style="{DynamicResource Reply.Name}" ToolTip="다른 응답 폼 고르기"/>
        </DockPanel>
        <Grid>
          <ScrollViewer x:Name="ValuePane" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
            <StackPanel Style="{DynamicResource Reply.Values}">
              <Border x:Name="SheetBox" Style="{DynamicResource Reply.Sheet}"><StackPanel x:Name="Sheet"/></Border>
              <TextBlock x:Name="NoValues" Text="채울 값이 없습니다." Style="{DynamicResource T.CaptionMuted}" Margin="0,12,0,0"/>
              <TextBlock x:Name="GapText" Style="{DynamicResource T.Error}" Margin="0,8,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
              <StackPanel x:Name="Ledgers"/>
            </StackPanel>
          </ScrollViewer>
          <DockPanel x:Name="SourcePane" Margin="0,0,20,16" Visibility="Collapsed">
            <DockPanel DockPanel.Dock="Top" Height="28" Margin="0,4,0,4">
              <StackPanel x:Name="GuideSlot" DockPanel.Dock="Right" Orientation="Horizontal" Margin="4,0,-5,0"/>
              <StackPanel x:Name="Tools" Orientation="Horizontal" Margin="-5,0,0,0"/>
            </DockPanel>
            <TextBlock x:Name="BadText" DockPanel.Dock="Bottom" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Polite"/>
            <Grid><Canvas x:Name="Marks" ClipToBounds="True" IsHitTestVisible="False" Margin="1"/><TextBox x:Name="Source" Style="{DynamicResource Reply.Source}" Background="Transparent" AutomationProperties.Name="응답 폼 원문"/></Grid>
          </DockPanel>
        </Grid>
      </DockPanel>
    </Border>
    <Grid x:Name="Out" Grid.Column="1">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition/></Grid.RowDefinitions>
      <ScrollViewer x:Name="RowPane" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"><StackPanel x:Name="Rows" Margin="24,4,16,0"/></ScrollViewer>
      <RichTextBox x:Name="Paper" Grid.Row="1" Style="{DynamicResource Mail.Page}" AutomationProperties.Name="메일 미리보기"/>
    </Grid>
  </Grid>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $r=Get-WtNamedElements $root $xaml
    $r.Root=$root; $r.Data=$Data; $r.Id=$Id; $r.FormId=$FormId; $r.Focus=''; $r.Editing=$false; $r.Cells=[ordered]@{}; $r.Picks=@{}; $r.Slots=@{}; $r.RowKeys=''; $r.Files=@{}; $r.Narrow=$false
    $script:reply=$r
    $r.Back=Add-WtTicketBackButton $r.BackSlot
    if ($Id) { $r.Number=New-WtTicketNumberText; $r.Number.Text=$Id; [void]$r.BackSlot.Children.Add($r.Number) }
    $r.Title.Text=$r.Title.ToolTip=$Id ? $Data.Rows[$Id].title : '응답 폼'
    $r.Actions.Tag=[double]8
    $r.Keep=New-WtButton '기록으로 남기기' -ToolTip ($Id ? '완성된 글을 이 티켓의 기록에 첨부합니다.' : '티켓에서 열면 쓸 수 있습니다.')
    $r.Keep.IsEnabled=[bool]$Id
    $r.Keep.Add_Click({ Save-WtTicketReplyRecord })
    $r.Copy=New-WtButton '본문 복사' Primary 0xE8C8 '서식을 그대로 Outlook에 붙입니다. (Ctrl+Enter)'
    [Windows.Automation.AutomationProperties]::SetName($r.Copy,'본문 복사')
    $r.Copy.Add_Click({ Copy-WtTicketReplyBody })
    [void](Add-WtChild $r.Actions $r.Keep); [void](Add-WtChild $r.Actions $r.Copy)

    $actions=@{Actions=$r.FormActions}; $r.FormActions.Tag=[double]4
    $r.Saved=New-WtText '' 'T.CaptionMuted'; $r.Saved.VerticalAlignment='Center'; $r.Saved.Visibility='Collapsed'; [void](Add-WtChild $r.FormActions $r.Saved)
    $r.Clear=Add-WtSectionAction $actions '값 비우기' { Clear-WtTicketReplyValues } $null '이 폼에 직접 쓴 값을 모두 비웁니다.' -Muted
    $r.EditLink=Add-WtSectionAction $actions '본문 편집' { Switch-WtTicketReplyEdit }
    $r.FormName.Add_Click({ Open-WtTicketReplyMenu })
    $r.FormName.Add_ContextMenuOpening({ param($s,$e) $e.Handled=$true; Open-WtTicketReplyMenu })
    Initialize-WtTicketReplyTools

    $r.Timer=New-WtPollTimer { [void](Save-WtTicketReplyPending) }
    $r.Timer.Interval=[TimeSpan]::FromMilliseconds(600)
    # 오른쪽은 치는 손이 잠깐 멈추면 다시 그린다. 글자마다 그리면 느린 PC에서 글자가 밀린다
    $r.OutTimer=New-WtPollTimer { Complete-WtTicketReplyOutput }
    $r.OutTimer.Interval=[TimeSpan]::FromMilliseconds(100)
    $r.Source.Add_TextChanged({
        $x=$script:reply
        if ($x.Loading -or !$x.Editing) { return }
        $x.Text=$x.Source.Text -replace '\r\n',"`n"
        $x.SourceDirty=$true; $x.Saved.Text='저장 중…'; $x.Timer.Stop(); $x.Timer.Start()
        $x.OutTimer.Stop(); $x.OutTimer.Start()
        Request-WtTicketReplyMarks
    })
    $r.Source.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent,[Windows.Controls.ScrollChangedEventHandler]{ Update-WtTicketReplyMarks })
    $r.Source.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'B' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; Add-WtTicketReplyText '**' '**' '굵은 글' } })
    # 복사할 줄이 많거나 창이 낮아도 메일 미리보기가 160은 남는다
    $r.Out.Add_SizeChanged({ param($s,$e)
        $x=$script:reply; $x.RowPane.MaxHeight=[Math]::Max(120,$s.ActualHeight-160)
        # 메일 표의 칸 폭은 글꼴과 남는 폭으로 정한다. 처음 놓일 때는 바로, 창 크기를 바꾸는 동안은 멈춘 뒤에 다시 그린다
        if (!$e.WidthChanged -or !$x.Made) { return }
        if ($e.PreviousSize.Width) { $x.OutTimer.Stop(); $x.OutTimer.Start() } else { Update-WtTicketReplyMail }
    })
    $r.Body.Add_SizeChanged({ param($s,$e)
        $narrow=$s.ActualWidth -lt 1144   # 창 폭 1200: 줄 끝의 덧글을 인원만으로 줄인다
        if ($narrow -ne $script:reply.Narrow) { $script:reply.Narrow=$narrow; if ($script:reply.Form) { Update-WtTicketReplyRows } }
    })
    Read-WtTicketReply
    Show-WtTicketPage 'reply' $root $(if ($r.Cells.Count) { @($r.Cells.Values)[0].Box } else { $r.FormName })
}

# 대장을 가진 탭을 처음 불러올 때만 기다림 커서를 보인다(0.8초 안팎). 이미 불러왔으면 바로 끝난다
function Invoke-WtTicketReplyLoad([scriptblock]$Work) {
    $lazy=@(Get-WtValueSource | Where-Object {
        if ($_.PartId) { (Get-WtPart $_.Parent $_.PartId).Lazy } else { (Get-WtAddon -Id $_.Parent).Lazy }
    }).Count
    if (!$lazy) { return (& $Work) }
    $before=[Windows.Input.Mouse]::OverrideCursor
    [Windows.Input.Mouse]::OverrideCursor=[Windows.Input.Cursors]::Wait
    try { & $Work } finally { [Windows.Input.Mouse]::OverrideCursor=$before }
}
# 폼과 값을 자료에서 다시 읽어 그린다
function Read-WtTicketReply {
    $r=$script:reply
    if ($r.Failure) { $r.Root.Children.Remove($r.Failure); $r.Failure=$null; $r.Body.Visibility='Visible' }
    $problem=''; $result=$null
    try { $result=Invoke-WtTicketReplyLoad { $x=Get-WtTicketReply $r.Data $r.FormId $r.Id; if (!$x -and $r.FormId) { $x=Get-WtTicketReply $r.Data '' $r.Id }; $x } } catch { $problem=$_.Exception.Message }
    $r.Copy.IsEnabled=[bool]$result; $r.Keep.IsEnabled=$result -and $r.Id
    if (!$result) {
        $add=New-WtButton '새 응답 폼'; $add.Add_Click({ Add-WtTicketReplyForm })
        $r.Failure=(New-WtEmptyState ($problem ? $problem : '응답 폼이 없습니다.') @($problem ? @() : $add)).Root
        $r.Body.Visibility='Collapsed'; [void]$r.Root.Children.Add($r.Failure); $r.Form=$null
        return
    }
    $r.Form=$result.Form; $r.FormId=$result.Form.id; $r.Text=[string]$result.Form.body
    $r.Manual=$result.Manual; $r.Values=$result.Values; $r.Sources=@($result.Sources); $r.Names=$result.Names; $r.Optional=$result.Optional
    $r.Blank=[Collections.Generic.List[string]]::new([string[]]@($result.Blank | Where-Object { $_ }))
    $r.ValuesDirty=$r.SourceDirty=$false
    $key="$($r.Id)/$($r.FormId)"; if (!$script:copied[$key]) { $script:copied[$key]=@{} }; $r.Done=$script:copied[$key]
    if ($r.Data.Preferences.LastReply -cne $r.FormId) { [void](Set-WtTicketPreferences $r.Data -LastReply $r.FormId) }
    $line=New-WtStack Horizontal 8
    $name=New-WtText $r.Form.name 'T.Strong'; $name.TextWrapping='NoWrap'; $name.TextTrimming='CharacterEllipsis'; $name.MaxWidth=240
    $arrow=New-WtIcon 0xE70D; Set-WtStyle $arrow 'Line.Glyph'
    [void](Add-WtChild $line $name); [void](Add-WtChild $line $arrow)
    $r.FormName.Content=$line
    [Windows.Automation.AutomationProperties]::SetName($r.FormName,"$($r.Form.name), 다른 응답 폼 고르기")
    if ($r.Editing) { Set-WtTicketReplyEditor }
    Update-WtTicketReplySheet
    Update-WtTicketReplyOutput $result
}
function Update-WtTicketReplyView { if ($script:reply.Form -and (Save-WtTicketReplyPending)) { Read-WtTicketReply } }

# ---- 값 표: 폼에 처음 나온 순서대로 한 줄씩. 대장이 주는 이름은 그 대장의 표에 모은다
function Test-WtTicketReplyGap([string]$Name) { $r=$script:reply; $Name -cnotin $r.Blank -and $Name -notin $r.Optional -and !([string]$r.Values[$Name]).Trim() }
function Update-WtTicketReplySheet {
    $r=$script:reply
    $r.Sheet.Children.Clear(); $r.Ledgers.Children.Clear(); $r.Cells=[ordered]@{}; $r.Picks=@{}
    $theirs=@{}; foreach ($source in $r.Sources) { foreach ($name in $source.Names) { $theirs[$name]=$source } }
    foreach ($name in $r.Names) { if (!$theirs[$name]) { Add-WtTicketReplyCell $r.Sheet $name } }
    $r.SheetBox.Visibility=$r.Sheet.Children.Count ? 'Visible' : 'Collapsed'
    foreach ($source in $r.Sources) { Add-WtTicketReplyLedger $source }
    $r.NoValues.Visibility=$r.Cells.Count ? 'Collapsed' : 'Visible'
    $r.GapText.Visibility='Collapsed'
    Update-WtTicketReplyCells
}
function Add-WtTicketReplyCell($Panel,[string]$Name,$Source) {
    $r=$script:reply
    $row=[Windows.Controls.Border]::new(); Set-WtStyle $row ($Panel.Children.Count ? 'Reply.Row' : 'Reply.RowFirst')
    $dock=[Windows.Controls.DockPanel]::new()
    $label=[Windows.Controls.Border]::new(); Set-WtStyle $label ($Source.Key ? 'Reply.LabelBare' : 'Reply.Label')
    $label.Child=New-WtText $Name 'Reply.LabelText'; $label.ToolTip=$Name.Length -gt 7 ? $Name : $null
    [Windows.Controls.DockPanel]::SetDock($label,'Left'); [void]$dock.Children.Add($label)
    $slot=[Windows.Controls.Grid]::new()
    $box=[Windows.Controls.TextBox]::new(); $box.Text=[string]$r.Values[$Name]; $box.Tag=$Name
    [Windows.Automation.AutomationProperties]::SetName($box,$Name)
    $box.Add_TextChanged({ param($s,$e) if (!$script:reply.Loading) { Set-WtTicketReplyValue $s.Tag $s.Text } })
    # 칸에 들어가면 오른쪽의 같은 자리를 옅게 칠한다
    $box.Add_GotKeyboardFocus({ param($s,$e) Set-WtTicketReplyFocus $s.Tag })
    $box.Add_PreviewKeyDown({ param($s,$e)
        if ($e.Key -ne 'Return' -or [int](Get-WtKeyModifiers)) { return }
        $e.Handled=$true
        # 표처럼 다음 칸으로. 대장에서 온 칸은 고칠 것이 없으므로 건너뛴다
        $names=@(foreach ($key in $script:reply.Cells.Keys) { if ($key -ceq $s.Tag -or !$script:reply.Cells[$key].Box.IsReadOnly) { $key } })
        $next=$names[([array]::IndexOf($names,[string]$s.Tag)+1) % $names.Count]
        [void](Set-WtInputFocus $script:reply.Cells[$next].Box)
    })
    $hint=New-WtText '' 'T.CaptionMuted'; $hint.Margin='12,0'; $hint.VerticalAlignment='Center'; $hint.IsHitTestVisible=$false
    $act=New-WtButton ''; $act.Tag=@{Name=$Name; Do=''}
    $act.Add_Click({ param($s,$e) Invoke-WtTicketReplyCell $s.Tag.Name $s.Tag.Do })
    foreach ($element in $box,$hint,$act) { [void]$slot.Children.Add($element) }
    [void]$dock.Children.Add($slot); $row.Child=$dock
    [void]$Panel.Children.Add($row)
    $r.Cells[$Name]=@{Row=$row; Box=$box; Skip=$act; Hint=$hint; Source=$Source; Look=''}
}
# 대장 하나: 이름, 읽기 전용, 고르는 칸, 값 표
function Add-WtTicketReplyLedger($Source) {
    $r=$script:reply
    # 고르는 칸은 240까지이고, 폭이 좁으면 이름 다음에 남는 만큼만 쓴다
    $xaml=@'
<Grid {NS} Margin="0,20,0,0" Height="{DynamicResource F.Height.Control}">
  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="0.01*"/><ColumnDefinition Width="240*" MaxWidth="240"/></Grid.ColumnDefinitions>
  <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,12,0"><TextBlock x:Name="Title" Style="{DynamicResource T.Strong}" TextWrapping="NoWrap"/><TextBlock x:Name="Note" Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center"/></StackPanel>
  <Button x:Name="Pick" Grid.Column="2" Style="{DynamicResource Reply.Pick}"/>
</Grid>
'@
    $head=ConvertFrom-WtXaml $xaml; $parts=Get-WtNamedElements $head $xaml; $pick=$parts.Pick
    $parts.Title.Text=$Source.Name; $parts.Note.Text=$Source.Key ? '읽기 전용' : ''
    $text=New-WtText ($Source.Key ? $Source.Title : "$($Source.Item) 고르기") 'Share.Line'
    if (!$Source.Key) { Set-WtResource $text Foreground 'B.Text.Tertiary' }
    $pick.Content=$text; $pick.Tag=$Source.Id
    [Windows.Automation.AutomationProperties]::SetName($pick,"$($Source.Name)에서 불러올 $($Source.Item)$($Source.Key ? ": $($Source.Title)" : '')")
    $pick.Add_Click({ param($s,$e) Open-WtTicketReplyPicker $s })
    [void]$r.Ledgers.Children.Add($head)
    if ($Source.Error) { $why=New-WtText $Source.Error 'T.Error'; $why.Margin='0,4,0,0'; [void]$r.Ledgers.Children.Add($why) }
    $box=[Windows.Controls.Border]::new(); Set-WtStyle $box ($Source.Key ? 'Reply.Auto' : 'Reply.Sheet')
    if (!$Source.Key) { $box.Margin='0,8,0,0' }
    $box.Child=New-WtStack; [void]$r.Ledgers.Children.Add($box)
    foreach ($name in $Source.Names) { Add-WtTicketReplyCell $box.Child $name $Source }
    $r.Picks[$Source.Id]=@{Button=$pick; Source=$Source; Note=$parts.Note; Box=$box}
}
# 칸 하나의 모습: given(대장의 값, 읽기 전용), own(이 응답에서 바꾼 값), blank(일부러 비움), gap(빈칸), empty(비워도 되는 빈칸)
function Get-WtTicketReplyState([string]$Name) {
    $r=$script:reply; $source=$r.Cells[$Name].Source
    if ($Name -cin $r.Blank) { return 'blank' }
    if ($source.Key -and ([string]$source.Values[$Name]).Trim()) { return ($r.Manual.ContainsKey($Name) ? 'own' : 'given') }
    if (Test-WtTicketReplyGap $Name) { return 'gap' }
    ([string]$r.Values[$Name]).Trim() ? '' : 'empty'
}
function Update-WtTicketReplyCell([string]$Name) {
    $r=$script:reply; $cell=$r.Cells[$Name]; $state=Get-WtTicketReplyState $Name
    $look=$state+([bool]$cell.Box.Text)
    if ($cell.Look -ceq $look) { return }
    $cell.Look=$look
    # 고르기 전에는 칸마다 재촉하지 않고 고르는 칸 하나만 칠한다
    $waits=$cell.Source -and !$cell.Source.Key
    Set-WtStyle $cell.Box $(if ($state -eq 'given') { 'Reply.Given' } elseif ($state -eq 'gap' -and !$waits) { 'Reply.Gap' } elseif ($cell.Source.Key) { 'Reply.Own' } else { 'Reply.Value' })
    $cell.Box.IsReadOnly=$state -eq 'given'
    $act=switch ($state) { given { '바꾸기','own','이 응답에서만 바꿉니다. 대장은 그대로입니다.' } own { '되돌리기','give','대장의 값으로 되돌립니다.' } blank { '되돌리기','fill',$null } gap { '비워 두기','skip',$null } }
    $cell.Skip.Visibility=$act ? 'Visible' : 'Collapsed'
    if ($act) {
        Set-WtStyle $cell.Skip ($state -eq 'own' ? 'Reply.Keep' : 'Reply.Skip')
        $cell.Skip.Content=$act[0]; $cell.Skip.Tag.Do=$act[1]; $cell.Skip.ToolTip=$act[2]
        [Windows.Automation.AutomationProperties]::SetName($cell.Skip,"$Name $($act[0])")
    }
    $cell.Hint.Text=$state -eq 'blank' ? '비워 둠' : ($Name -in $r.Optional ? '없으면 비움' : '')
    $cell.Hint.Visibility=$cell.Hint.Text -and !$cell.Box.Text ? 'Visible' : 'Collapsed'
}
function Update-WtTicketReplyCells([string]$Changed) {
    $r=$script:reply
    if ($Changed) { Update-WtTicketReplyCell $Changed }
    else { foreach ($name in $r.Cells.Keys) { Update-WtTicketReplyCell $name } }
    foreach ($pick in $r.Picks.Values) {
        if ($Changed -and $pick.Source -ne $r.Cells[$Changed].Source) { continue }
        $gap=!$pick.Source.Key -and $pick.Source.Names.Where({ Test-WtTicketReplyGap $_ }, 'First').Count
        Set-WtStyle $pick.Button ($gap ? 'Reply.Pick.Gap' : 'Reply.Pick')
    }
    $r.Clear.Visibility=!$r.Editing -and $r.Manual.Values.Where({ ([string]$_).Trim() }, 'First').Count ? 'Visible' : 'Collapsed'
}
function Start-WtTicketReplySave { $r=$script:reply; $r.ValuesDirty=$true; $r.Timer.Stop(); $r.Timer.Start(); $r.GapText.Visibility='Collapsed' }
function Set-WtTicketReplyFocus([string]$Name) { $r=$script:reply; if ($r.Focus -cne $Name) { $r.Focus=$Name; Update-WtTicketReplyRows; Update-WtTicketReplyMail } }
function Set-WtTicketReplyValue([string]$Name,[string]$Text) {
    $r=$script:reply
    if ([string]$r.Values[$Name] -ceq $Text) { return }
    $r.Values[$Name]=$r.Manual[$Name]=$Text
    [void]$r.Blank.Remove($Name)
    Start-WtTicketReplySave
    Update-WtTicketReplyCells $Name
    $r.OutTimer.Stop(); $r.OutTimer.Start()
}
# 칸 오른쪽의 동작: skip 비워 두기, fill 비운 것 되돌리기, own 이 응답에서만 바꾸기, give 대장의 값으로 되돌리기
function Invoke-WtTicketReplyCell([string]$Name,[string]$Do) {
    $r=$script:reply; $cell=$r.Cells[$Name]; $focus=$cell.Box
    switch ($Do) {
        skip { $r.Blank.Add($Name) }
        fill { [void]$r.Blank.Remove($Name) }
        own { $r.Manual[$Name]=[string]$r.Values[$Name] }
        give {
            [void]$r.Manual.Remove($Name); $r.Values[$Name]=[string]$cell.Source.Values[$Name]
            $r.Loading=$true; try { $cell.Box.Text=$r.Values[$Name] } finally { $r.Loading=$false }
        }
    }
    Start-WtTicketReplySave
    Update-WtTicketReplyCells
    Update-WtTicketReplyOutput
    if ($Do -eq 'skip') { foreach ($key in $r.Cells.Keys) { if ((Get-WtTicketReplyState $key) -eq 'gap') { $focus=$r.Cells[$key].Box; break } } }
    [void]$focus.Focus()
    if ($Do -eq 'own') { $focus.SelectAll() }
}
function Clear-WtTicketReplyValues {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $old=@{Id=$r.Id; FormId=$r.FormId; Manual=$r.Manual.Clone(); Blank=$r.Blank.ToArray()}
    $result=Set-WtTicketReplyValues $r.Data $r.FormId -Id $r.Id
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Read-WtTicketReply
    if ($r.Cells.Count) { [void]@($r.Cells.Values)[0].Box.Focus() }
    Show-WtTicketNotice '쓴 값을 비웠습니다.' {
        param($old)
        $r=$script:reply
        $result=Set-WtTicketReplyValues $r.Data $old.FormId -Values $old.Manual -Blank $old.Blank -Id $old.Id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        if ($r.Id -ceq $old.Id -and $r.FormId -ceq $old.FormId) { $r.ValuesDirty=$false; Read-WtTicketReply }
    } $old
}

# ---- 대장에서 고르기: 치면 바로 좁혀지고 Enter로 고른다
function Open-WtTicketReplyPicker($Button) {
    $r=$script:reply
    $source=@(Get-WtValueSource | Where-Object Id -CEQ $Button.Tag)[0]
    if (!$source) { Update-WtTicketReplyView; return }
    if (!$r.PickFly) {
        $body=New-WtStack
        $find=New-WtSearchBox '찾기'; [Windows.Automation.AutomationProperties]::SetName($find.Box,'찾기'); [void]$body.Children.Add($find.Root)
        $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Reply.Choices'; [void]$body.Children.Add($list)
        $none=New-WtText '' 'T.Sub'; $none.Margin='12,12,12,12'; [void]$body.Children.Add($none)
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'
        $drop=New-WtFlyItem '선택 안 함'
        foreach ($part in $line,$drop) { [void]$body.Children.Add($part) }
        $fly=New-WtFly $r.Body $body 336
        $fly.First=$find.Box
        $r.PickFly=$fly; $r.PickBox=$find.Box; $r.PickList=$list; $r.PickNone=$none; $r.PickLine=$line; $r.PickDrop=$drop
        $find.Box.Add_TextChanged({ if ($script:reply.PickFly.IsOpen) { Update-WtTicketReplyPicker } })
        $find.Box.Add_PreviewKeyDown({ param($s,$e)
            $list=$script:reply.PickList
            switch ([string]$e.Key) {
                Down { Step-WtTicketReplyPicker 1 }
                Up { Step-WtTicketReplyPicker -1 }
                Return { if ($list.SelectedItem) { Complete-WtTicketReplyPicker $list.SelectedItem.Key } }
                default { return }
            }
            $e.Handled=$true
        })
        $list.Add_PreviewMouseLeftButtonUp({ param($s,$e)
            $row=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
            if ($row -isnot [Windows.Controls.ListBoxItem] -or $row.Content.Head) { return }
            $e.Handled=$true; Complete-WtTicketReplyPicker $row.Content.Key
        })
        $drop.Add_Click({ Complete-WtTicketReplyPicker '' })
    }
    $r.PickSource=$source; $r.PickKey=[string]$r.Picks[$source.Id].Source.Key
    [Windows.Automation.AutomationProperties]::SetName($r.PickList,$source.Name)
    $r.PickBox.Text=''
    $r.PickDrop.Visibility=$r.PickLine.Visibility=$r.PickKey ? 'Visible' : 'Collapsed'
    Update-WtTicketReplyPicker
    [void](Open-WtFly $r.PickFly $Button -Right)
}
function Update-WtTicketReplyPicker {
    $r=$script:reply; $text=$r.PickBox.Text.Trim(); $why=''
    try { $hits=@(Invoke-WtTicketReplyLoad { & $r.PickSource.Find $text }) } catch { $hits=@(); $why=$_.Exception.Message }
    $group=$null; $at=-1; $rows=[Collections.Generic.List[object]]::new()
    foreach ($hit in $hits) {
        if ($hit.Group -cne $group) { $group=[string]$hit.Group; if ($group) { $rows.Add([pscustomobject]@{Head=$true;Title=$group;Sub='';Key=''}) } }
        if ($at -lt 0 -or $hit.Key -ceq $r.PickKey) { $at=$rows.Count }
        $rows.Add([pscustomobject]@{Head=$false;Title=[string]$hit.Title;Sub=[string]$hit.Sub;Key=[string]$hit.Key})
    }
    $r.PickList.ItemsSource=$rows.ToArray()
    $r.PickList.SelectedIndex=$at
    $r.PickList.Visibility=$hits.Count ? 'Visible' : 'Collapsed'
    $r.PickNone.Text=if ($why) { $why } elseif ($text) { "찾은 $(Join-WtTicketReplyParticle $r.PickSource.Item '이' '가') 없습니다." } else { "$(Join-WtTicketReplyParticle $r.PickSource.Name '이' '가') 비어 있습니다." }
    $r.PickNone.Visibility=$hits.Count ? 'Collapsed' : 'Visible'
    if ($at -ge 0) { $r.PickList.ScrollIntoView($r.PickList.SelectedItem) }
}
# 이름 뒤에 조사를 붙인다. 끝 글자에 받침이 있으면 앞의 것
function Join-WtTicketReplyParticle([string]$Text,[string]$Closed,[string]$Open) { $code=$Text ? [int]$Text[-1]-0xAC00 : -1; $Text+($code -ge 0 -and $code -lt 11172 -and $code % 28 ? $Closed : $Open) }
function Step-WtTicketReplyPicker([int]$Step) {
    $list=$script:reply.PickList
    for ($i=$list.SelectedIndex+$Step; $i -ge 0 -and $i -lt $list.Items.Count; $i+=$Step) { if (!$list.Items[$i].Head) { $list.SelectedIndex=$i; $list.ScrollIntoView($list.Items[$i]); return } }
}
# 고른 항목의 값이 먼저다. 이 티켓의 폼에 직접 쓴 같은 이름의 값은 비우고 되돌릴 수 있게 한다
function Complete-WtTicketReplyPicker([string]$Key) {
    $r=$script:reply; $source=$r.PickSource
    Close-WtFly $r.PickFly
    if ($Key -cne $r.PickKey) {
        if (!(Save-WtTicketReplyPending)) { return }
        $result=Invoke-WtTicketReplyLoad { Set-WtTicketReplySource $r.Data $source.Id $Key $r.Id }
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Read-WtTicketReply
        if ($result.Value.Cleared) {
            Show-WtTicketNotice "직접 쓴 값 $($result.Value.Cleared)개를 $($source.Name)의 값으로 바꿨습니다." {
                param($undo)
                $back=Restore-WtTicketReplySource $script:reply.Data $undo
                if (!$back.Success) { Show-WtTicketNotice $back.Reason; return }
                Read-WtTicketReply
            } $result.Value.Undo
        }
    }
    if ($r.Picks[$source.Id]) { [void]$r.Picks[$source.Id].Button.Focus() }
}

# ---- 나오는 것: 작업과 메일의 줄, 본문 미리보기
function Complete-WtTicketReplyOutput { if ($script:reply.OutTimer.IsEnabled) { Update-WtTicketReplyOutput } }
function Update-WtTicketReplyOutput($Made) {
    $r=$script:reply
    $r.OutTimer.Stop()
    if (!$r.Form) { return }
    $r.Made=$Made ?? (ConvertTo-WtTicketReply $r.Text $r.Values $r.Blank.ToArray())
    if ($r.Editing) {
        $bad=@($r.Made.Errors)
        $r.BadText.Text=$bad.Count -gt 1 ? "$($bad[0].Message) 외 $($bad.Count-1)곳" : [string]$bad[0].Message
        $r.BadText.Visibility=$bad.Count ? 'Visible' : 'Collapsed'
    }
    Update-WtTicketReplyRows
    Update-WtTicketReplyMail
    if (!$r.SourceDirty -and !$r.ValuesDirty) { Test-WtTicketReplyFiles }
}
function Test-WtTicketReplyDone([string]$Key) {
    $r=$script:reply; $now=$Key -ceq $script:bodyKey ? $r.Made.Html : (@($r.Made.Rows | Where-Object Key -CEQ $Key)[0]).Text
    [bool]$now -and $r.Done[$Key] -ceq $now
}
function New-WtTicketReplyRow($Row) {
    $xaml=@'
<Border {NS} Style="{DynamicResource Copy.Row}">
  <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="96"/><ColumnDefinition/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <Border x:Name="LabelBox"><TextBlock x:Name="Label"/></Border>
    <ScrollViewer Grid.Column="1" Style="{DynamicResource Copy.Scroll}"><TextBlock x:Name="Text"/></ScrollViewer>
    <TextBlock x:Name="Note" Grid.Column="2"/>
    <StackPanel Grid.Column="3" Orientation="Horizontal" Margin="4,0,0,0">
      <Button x:Name="Reveal" Style="{DynamicResource Copy.Button}" ToolTip="폴더에서 보기" AutomationProperties.Name="첨부 파일을 폴더에서 보기" Visibility="Collapsed"><TextBlock Style="{DynamicResource T.Icon}" FontSize="14" Text="&#xE838;"/></Button>
      <Button x:Name="Copy" ToolTipService.ShowOnDisabled="True"><TextBlock x:Name="Glyph" Style="{DynamicResource T.Icon}" FontSize="14"/></Button>
    </StackPanel>
  </Grid>
</Border>
'@
    $root=ConvertFrom-WtXaml $xaml
    $slot=Get-WtNamedElements $root $xaml
    $slot.Root=$root; $slot.Sig=''
    Set-WtStyle $slot.Text ($Row.Kind -eq 'work' ? 'Copy.Code' : 'Copy.Text')
    $slot.Copy.Tag=$Row.Key
    $slot.Copy.Add_Click({ param($s,$e) Copy-WtTicketReplyPart $s.Tag })
    if ($Row.Kind -eq 'files') {
        $slot.Reveal.Visibility='Visible'
        $slot.Reveal.Add_Click({ $row=@($script:reply.Made.Rows | Where-Object Kind -EQ files)[0]; if ($row.Files.Count) { Open-WtPath $row.Files[0] -Reveal -NotFound "첨부 파일을 찾지 못했습니다.`n$($row.Files[0])" } })
    }
    $slot
}
# 줄의 차례가 바뀔 때만 자리를 새로 짜고, 나머지는 달라진 줄의 글만 바꾼다. 누른 단추의 포커스가 남는다
function Update-WtTicketReplyRows {
    $r=$script:reply; $rows=@($r.Made.Rows)
    $keys=@($rows | ForEach-Object { "$($_.Kind):$($_.Key)" }) -join '|'
    if ($keys -cne $r.RowKeys) {
        $r.RowKeys=$keys; $r.Rows.Children.Clear(); $was=$r.Slots; $r.Slots=@{}
        foreach ($part in @(@{Name='작업'; Rows=@($rows | Where-Object Kind -EQ work)},@{Name='메일'; Rows=@($rows | Where-Object Kind -NE work)})) {
            if (!$part.Rows.Count) { continue }
            $head=New-WtSectionHead $part.Name; if ($r.Rows.Children.Count) { $head.Root.Margin='0,12,0,0' }
            [void]$r.Rows.Children.Add($head.Root)
            foreach ($row in $part.Rows) { $slot=$was["$($row.Kind):$($row.Key)"] ?? (New-WtTicketReplyRow $row); $r.Slots["$($row.Kind):$($row.Key)"]=$slot; [void]$r.Rows.Children.Add($slot.Root) }
        }
        $r.Rows.Margin=$rows.Count ? '24,4,16,0' : '0'
    }
    $sent=Test-WtTicketReplyDone $script:bodyKey
    foreach ($row in $rows) { Update-WtTicketReplyRow $r.Slots["$($row.Kind):$($row.Key)"] $row $sent }
    if ($r.CopySent -ne $sent) { $r.CopySent=$sent; $r.Copy.Content=New-WtButtonContent '본문 복사' ($sent ? 0xE73E : 0xE8C8) }
}
function Update-WtTicketReplyRow($Slot,$Row,[bool]$Sent) {
    $r=$script:reply
    $done=[bool]$Row.Text -and $r.Done[$Row.Key] -ceq $Row.Text
    $left=$Sent -and !$done -and $Row.Kind -in 'cc','files' -and ($Row.Text -or $Row.Gaps.Count)
    $lines=@($Row.Lines); $note=''; $noteTip=$null; $bad=$false
    if ($Row.Kind -in 'to','cc') {
        if (!$Row.Count -and !$Row.Gaps.Count) { $lines=@(,@(@{Gap="$($Row.Label)에 넣을 사람이 없습니다"})) }
        $note="$($Row.Count)명"
        if ($Row.Excluded.Count) { if (!$r.Narrow) { $note+=", 중복 $($Row.Excluded.Count) 제외" }; $noteTip="겹친 사람을 뺐습니다: $($Row.Excluded -join ', ')" }
    }
    $lost=@(if ($Row.Kind -eq 'files') { $Row.Files | Where-Object { $r.Files[$_] -eq 'missing' } })
    if ($lost.Count) { $note='파일을 찾지 못했습니다'; $bad=$true; $noteTip=$lost -join "`n" }
    elseif ($Row.Kind -eq 'files' -and @($Row.Files | Where-Object { $r.Files[$_] -eq 'unknown' }).Count) { $note='파일을 확인하지 못했습니다' }
    $sig=@($Row.Label,$done,$left,$note,(@(foreach ($line in $lines) { @(foreach ($part in $line) { "$($part.Text)`t$($part.Gap)`t$($part.Name -and $part.Name -ceq $r.Focus)" }) -join "`v" }) -join "`f")) -join "`n"
    if ($Slot.Sig -ceq $sig) { return }
    $Slot.Sig=$sig
    $Slot.Label.Text=$Row.Label; $Slot.Label.ToolTip=$Row.Label.Length -gt 12 ? $Row.Label : $null
    Set-WtStyle $Slot.LabelBox ($left ? 'Copy.Left' : 'Copy.LabelBox'); Set-WtStyle $Slot.Label ($left ? 'Copy.LabelLeft' : 'Copy.Label')
    $Slot.Text.Inlines.Clear(); $Slot.Text.ToolTip=$null
    if ($Row.Kind -eq 'files' -and $Row.Files.Count) {
        # 첨부는 파일 이름만 보이고 경로는 툴팁에 둔다
        $first=$true
        foreach ($path in $Row.Files) {
            if (!$first) { $Slot.Text.Inlines.Add([Windows.Documents.LineBreak]::new()) }; $first=$false
            $icon=[Windows.Documents.Run]::new([string][char]0xE8A5); $icon.SetResourceReference([Windows.Documents.TextElement]::FontFamilyProperty,'Font.Icon'); $icon.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Text.Secondary')
            $Slot.Text.Inlines.Add($icon); $Slot.Text.Inlines.Add([Windows.Documents.Run]::new('  '+($path -split '\\')[-1]))
        }
        $Slot.Text.ToolTip=$Row.Files -join "`n"
    } else {
        for ($i=0; $i -lt $lines.Count; $i++) {
            if ($i) { $Slot.Text.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            foreach ($part in $lines[$i]) { Add-WtTicketReplyRun $Slot.Text.Inlines $part }
        }
    }
    $Slot.Note.Text=$note; $Slot.Note.ToolTip=$noteTip; $Slot.Note.Visibility=$note ? 'Visible' : 'Collapsed'
    Set-WtStyle $Slot.Note ($bad ? 'Copy.NoteBad' : 'Copy.Note')
    Set-WtStyle $Slot.Copy ($done ? 'Copy.Done' : 'Copy.Button')
    $Slot.Glyph.Text=[string][char]($done ? 0xE73E : 0xE8C8)
    $Slot.Copy.IsEnabled=!$lost.Count -and ($Row.Text -or $Row.Gaps.Count -or $Row.NoAccount.Count)
    $Slot.Reveal.IsEnabled=$Row.Files.Count -gt 0
    $Slot.Copy.ToolTip=if ($lost.Count) { '파일을 찾지 못했습니다. 경로를 확인하세요.' } elseif (!$Slot.Copy.IsEnabled) { '복사할 것이 없습니다.' } elseif ($done) { '복사했습니다. 누르면 다시 복사합니다.' } elseif ($Row.Kind -eq 'files') { '파일 복사. 메일에 Ctrl+V로 첨부합니다.' } else { "$($Row.Label) 복사" }
    [Windows.Automation.AutomationProperties]::SetName($Slot.Copy,"$($Row.Label) $($done ? '복사함' : '복사')")
}
# 조각 하나를 글로. 빈 값은 이름을 주의 바탕으로, 지금 고치는 값의 자리는 옅은 바탕으로 칠한다
function Add-WtTicketReplyRun($Inlines,$Part) {
    $now=$Part.Name -and $Part.Name -ceq $script:reply.Focus
    if ($Part.Gap) { $run=[Windows.Documents.Run]::new(" $($Part.Gap) "); Set-WtTicketMailStyle $run ($now ? 'Mail.GapNow' : 'Mail.Gap'); $Inlines.Add($run); return }
    $first=$true
    foreach ($text in ([string]$Part.Text -split '\r?\n')) {
        if (!$first) { $Inlines.Add([Windows.Documents.LineBreak]::new()) }; $first=$false
        if (!$text) { continue }
        $run=[Windows.Documents.Run]::new($text)
        if ($now) { Set-WtTicketMailStyle $run 'Mail.Now' }
        if ($Part.Look) { $run.FontWeight='Bold' }
        if ($Part.Link) { $run.TextDecorations=[Windows.TextDecorations]::Underline; $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Mail.Link') }
        elseif ($Part.Look -eq 'red') { $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Mail.Red') }
        $Inlines.Add($run)
    }
}
function Set-WtTicketMailStyle($Element,[string]$Key) { $Element.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty,$Key) }
function New-WtTicketMailParagraph($Runs) {
    $p=[Windows.Documents.Paragraph]::new(); Set-WtTicketMailStyle $p 'Mail.P'
    foreach ($run in $Runs) { Add-WtTicketReplyRun $p.Inlines $run }
    $p
}
# 표의 칸 폭: 메일처럼 글에 맞춘다(문서의 표는 저절로 맞추지 않는다). 안쪽 여백 16 + 선 1 + 반올림 여유 1
function Measure-WtTicketMailCell($Runs) {
    $paper=$script:reply.Paper; $wide=0
    $face=[Windows.Media.Typeface]::new($paper.FontFamily,'Normal',$(if (@($Runs | Where-Object { $_.Look }).Count) { 'Bold' } else { 'Normal' }),'Normal')
    foreach ($line in ((@($Runs | ForEach-Object { $_.Gap ? " $($_.Gap) " : $_.Text }) -join '') -split '\r?\n')) {
        $wide=[Math]::Max($wide,[Windows.Media.FormattedText]::new($line,[cultureinfo]::CurrentUICulture,'LeftToRight',$face,$paper.FontSize,$paper.Foreground,1).WidthIncludingTrailingWhitespace)
    }
    [Math]::Ceiling($wide)+18
}
function Update-WtTicketReplyMail {
    $r=$script:reply
    $doc=[Windows.Documents.FlowDocument]::new(); Set-WtTicketMailStyle $doc 'Mail.Doc'
    $table=$null; $list=$null; $room=[Math]::Max(240,$r.Paper.ActualWidth-64)
    foreach ($block in $r.Made.Blocks) {
        if ($block.Kind -eq 'table') {
            $list=$null
            if (!$table) {
                $table=[Windows.Documents.Table]::new(); Set-WtTicketMailStyle $table 'Mail.Table'
                $table.RowGroups.Add([Windows.Documents.TableRowGroup]::new()); $doc.Blocks.Add($table); $widths=[Collections.Generic.List[double]]::new()
            }
            $row=[Windows.Documents.TableRow]::new(); $n=0
            foreach ($cell in $block.Cells) {
                $wide=Measure-WtTicketMailCell $cell
                if ($n -ge $widths.Count) { $widths.Add($wide); $table.Columns.Add([Windows.Documents.TableColumn]::new()) } elseif ($wide -gt $widths[$n]) { $widths[$n]=$wide }
                $table.Columns[$n].Width=$n ? [Math]::Max(80,[Math]::Min($widths[$n],$room-$widths[0])) : $widths[0]
                $td=[Windows.Documents.TableCell]::new((New-WtTicketMailParagraph $cell)); Set-WtTicketMailStyle $td ($n++ ? 'Mail.Td' : 'Mail.Th'); $row.Cells.Add($td)
            }
            $table.RowGroups[0].Rows.Add($row)
            continue
        }
        $table=$null
        if ($block.Kind -eq 'ol') {
            if (!$list) { $list=[Windows.Documents.List]::new(); Set-WtTicketMailStyle $list 'Mail.List'; $doc.Blocks.Add($list) }
            $list.ListItems.Add([Windows.Documents.ListItem]::new((New-WtTicketMailParagraph $block.Cells[0])))
            continue
        }
        $list=$null
        $doc.Blocks.Add((New-WtTicketMailParagraph $block.Cells[0]))
    }
    $offset=$r.Paper.VerticalOffset
    $r.Paper.Document=$doc
    if ($offset) { $r.Paper.ScrollToVerticalOffset($offset) }
}
# 첨부 파일이 있는지 화면 밖에서 본다. 한 번 본 경로는 이 페이지에서 다시 묻지 않는다. 응답 없는 서버면 모른다고만 하고 막지 않는다
function Test-WtTicketReplyFiles {
    $r=$script:reply
    $paths=@(foreach ($row in $r.Made.Rows) { if ($row.Kind -eq 'files') { foreach ($path in $row.Files) { if (!$r.Files[$path]) { $path } } } })
    if (!$paths.Count) { return }
    foreach ($path in $paths) { $r.Files[$path]='checking' }
    [void](Start-WtWork -Script { param($paths) foreach ($path in $paths) { [IO.File]::Exists($path) } } -ArgumentList @(,[string[]]$paths) -Key 'ticket-reply-files' -TimeoutMs 5000 -Context @{Page=$r; Paths=$paths} -OnDone {
        param($w)
        $page=$w.Context.Page; $found=@($w.Result)
        for ($i=0; $i -lt $w.Context.Paths.Count; $i++) { $page.Files[$w.Context.Paths[$i]]=if ($w.State -ne 'done') { 'unknown' } elseif ($found[$i]) { 'ok' } else { 'missing' } }
        if ([object]::ReferenceEquals($page,$script:reply) -and $page.Form) { Update-WtTicketReplyRows }
    })
}

# ---- 원문 편집: 왼쪽만 바뀌고 오른쪽 미리보기는 그대로 살아 있다
function Set-WtTicketReplyEditor {
    $r=$script:reply; $text=$r.Text -replace '\r?\n',"`r`n"
    if ($r.Source.Text -ceq $text) { return }
    $r.Loading=$true
    try { $r.Source.Text=$text } finally { $r.Loading=$false }
    Request-WtTicketReplyMarks
}
function Switch-WtTicketReplyEdit([switch]$Open) {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending)) { return }
    $r.Editing=$Open -or !$r.Editing
    $r.EditLink.Content=$r.Editing ? '편집 끝내기' : '본문 편집'
    [Windows.Automation.AutomationProperties]::SetName($r.EditLink,$r.EditLink.Content)
    $r.SourcePane.Visibility=$r.Saved.Visibility=$r.Editing ? 'Visible' : 'Collapsed'
    $r.ValuePane.Visibility=$r.Editing ? 'Collapsed' : 'Visible'
    $r.Focus=''
    if (!$r.Editing) { Read-WtTicketReply; [void]$r.EditLink.Focus(); return }
    $r.Saved.Text='저장됨'; $r.Clear.Visibility='Collapsed'
    Set-WtTicketReplyEditor
    Update-WtTicketReplyOutput
    Request-WtTicketReplyMarks
    [void]$r.Source.Focus(); $r.Source.Select(0,0)
}
# Esc: 편집 중이면 편집만 끝낸다
function Close-WtTicketReplyEdit { if (!$script:reply.Editing) { return $false }; Switch-WtTicketReplyEdit; $true }
function Initialize-WtTicketReplyTools {
    $r=$script:reply
    $tools=@(@('값','{ }','티켓과 대장이 주는 값 넣기',{ param($s,$e) Open-WtTicketReplyNames $s }),@('굵게','** **','굵게 (Ctrl+B)',{ Add-WtTicketReplyText '**' '**' '굵은 글' }),
        @('빨강','!! !!','빨간 굵은 글',{ Add-WtTicketReplyText '!!' '!!' '빨간 글' }),@('표','| |','표 한 줄',{ Add-WtTicketReplyText '| 이름 | ' ' |' '값' -Line }),@('쓰는 법','','쓰는 법',{ param($s,$e) Open-WtTicketReplyGuide $s }))
    $r.ToolButtons=@(foreach ($tool in $tools) {
        $button=New-WtButton '' -ToolTip $tool[2]; Set-WtStyle $button 'Reply.Tool'
        [Windows.Automation.AutomationProperties]::SetName($button,$tool[0])
        $line=New-WtStack Horizontal; $name=[Windows.Controls.TextBlock]::new(); $name.Text=$tool[0]; $name.VerticalAlignment='Center'; [void]$line.Children.Add($name)
        if ($tool[1]) { [void]$line.Children.Add((New-WtText $tool[1] 'Reply.ToolCode')) }
        $button.Content=$line; $button.Add_Click($tool[3])
        [void]($tool[1] ? $r.Tools : $r.GuideSlot).Children.Add($button)
        $button
    })
}
# 고른 글을 감싸거나 커서 자리에 넣는다. -Line이면 줄 맨 앞에서 시작한다
function Add-WtTicketReplyText([string]$Before,[string]$After,[string]$Middle,[switch]$Line) {
    $box=$script:reply.Source; $from=$box.SelectionStart
    $picked=$box.SelectedText ? $box.SelectedText : $Middle
    if ($Line -and $from -and $box.Text[$from-1] -ne "`n") { $Before="`r`n$Before" }
    $box.SelectedText="$Before$picked$After"
    [void]$box.Focus()
    if ($picked) { $box.Select($from+$Before.Length,$picked.Length) } else { $box.Select($from+$Before.Length+$After.Length,0) }
}
function New-WtTicketReplyFly([double]$Width) {
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.MaxHeight=384
    $scroll.Content=New-WtStack
    $fly=New-WtFly $script:reply.Body $scroll $Width; $fly.Rows=$scroll.Content
    $fly
}
# 넣을 수 있는 이름과 지금 값. 대장은 켜진 탭의 것만, 값은 고른 항목이 있을 때만 보인다
function Open-WtTicketReplyNames($Button) {
    $r=$script:reply
    if (!$r.NameFly) { $r.NameFly=New-WtTicketReplyFly 312 }
    $rows=$r.NameFly.Rows; $rows.Children.Clear()
    $add={ param($name,$value,$put)
        $note=([string]$value -split '\r?\n')[0]
        if (!$put) { $people=@($note -split ';' | ForEach-Object { ($_ -replace '\S+@\S+').Trim() } | Where-Object { $_ }); if ($note -match '@' -and $people.Count) { $note=$people -join ', ' } }
        $item=New-WtFlyItem $name $note
        if ($note) { $sub=$item.Content.Children[0]; $sub.MaxWidth=168; $sub.TextWrapping='NoWrap'; $sub.TextTrimming='CharacterEllipsis'; $sub.ToolTip=$note }
        $item.Tag=$name
        if ($put) { $item.Add_Click({ Close-WtFly $script:reply.NameFly; Add-WtTicketReplyText '{' '}' '새 값' }) }
        else { $item.Add_Click({ param($s,$e) Close-WtFly $script:reply.NameFly; Add-WtTicketReplyText "{$($s.Tag)}" '' '' }) }
        [void]$rows.Children.Add($item)
    }
    [void]$rows.Children.Add((New-WtText '티켓' 'Fly.Group'))
    foreach ($entry in (Get-WtTicketReplyNames $r.Data $r.Id)) { & $add $entry.Name $entry.Value }
    foreach ($source in (Get-WtValueSource)) {
        [void]$rows.Children.Add((New-WtText $source.Name 'Fly.Group'))
        $given=@($r.Sources | Where-Object Id -CEQ $source.Id)[0].Values
        foreach ($name in $source.Names) { & $add $name $(if ($given) { $given[$name] }) }
    }
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$rows.Children.Add($line)
    & $add '직접 쓸 값' '' $true
    [void](Open-WtFly $r.NameFly $Button)
}
$script:guide=@(@('{이름}','채울 값. 왼쪽 표에 한 줄이 생깁니다'),@('{이름?}','비면 그 줄이 빠집니다'),@('{이름.계정}','사람 값에서 계정만. .이름 .메일도 됩니다'),@('**글**','굵게'),@('!!글!!','빨간 굵은 글'),@('\\서버\공유','링크. 공백이 있으면 <\\서버\공유 폴더>'),
    @('| 이름 | 값 |','표 한 줄'),@('1. 글','번호'),@('작업: 이름','메일 위에 따로 복사할 칸. --- 줄까지'),@('수신: 참조: 제목: 첨부:','메일의 맨 앞 줄들'))
function Open-WtTicketReplyGuide($Button) {
    $r=$script:reply
    if (!$r.GuideFly) {
        $r.GuideFly=New-WtTicketReplyFly 440; $rows=$r.GuideFly.Rows; $rows.Margin='12,8'
        foreach ($pair in $script:guide) {
            $line=[Windows.Controls.DockPanel]::new(); $line.MinHeight=24
            $code=New-WtText $pair[0] 'Reply.GuideCode'; $code.Width=160; [Windows.Controls.DockPanel]::SetDock($code,'Left')
            [void]$line.Children.Add($code); [void]$line.Children.Add((New-WtText $pair[1] 'T.CaptionMuted')); [void]$rows.Children.Add($line)
        }
        $edge=[Windows.Controls.Border]::new(); Set-WtStyle $edge 'Fly.Divider'; $edge.Margin='0,4,0,8'; [void]$rows.Children.Add($edge)
        [void]$rows.Children.Add((New-WtText '「홍길동 gdhong@corp.example」처럼 메일이 든 값은 본문에서는 이름, 그 밖에서는 메일로 들어갑니다.' 'T.CaptionMuted'))
        $r.GuideFly.Panel.Focusable=$true; $r.GuideFly.Panel.FocusVisualStyle=$null; $r.GuideFly.First=$r.GuideFly.Panel
    }
    [void](Open-WtFly $r.GuideFly $Button -Right)
}
function Get-WtTicketReplyFlies { $r=$script:reply; if ($r) { $r.PickFly; $r.NameFly; $r.GuideFly } }
# 원문의 {값} 뒤 바탕. 글 칸 뒤의 면에 그린다. 글을 치면 자리가 정해진 뒤 한 번 다시 그린다
function Request-WtTicketReplyMarks {
    $r=$script:reply
    if ($r.MarkJob.Status -eq 'Pending') { return }
    $r.MarkJob=$r.Source.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded,[Action]{ Update-WtTicketReplyMarks })
}
function Update-WtTicketReplyMarks {
    $r=$script:reply
    $r.Marks.Children.Clear()
    if (!$r.Editing -or !$r.Source.ActualWidth) { return }
    $box=$r.Source
    foreach ($m in [regex]::Matches($box.Text,'\{[^\s{}$][^{}\r\n]{0,39}\}')) {
        # 줄 높이를 따로 정한 글 칸은 줄 번호를 틀리게 주므로 글자의 자리로만 본다. 값이 줄 끝에서 접히면 줄마다 하나씩 칠한다
        $at=$m.Index; $last=$at+$m.Length-1; $left=$box.GetRectFromCharacterIndex($at); $right=$box.GetRectFromCharacterIndex($last,$true)
        $spans=@(if ($left.Top -eq $right.Top) { ,@($left,$right) } else {
            for ($i=$at; $i -le $last; $i++) {
                $end=$box.GetRectFromCharacterIndex($i,$true)
                if ($end.Top -gt $left.Top) { ,@($left,$before); $left=$box.GetRectFromCharacterIndex($i); if ($left.Top -lt $end.Top) { $left=[Windows.Rect]::new($box.GetRectFromCharacterIndex($i+1).Left,$end.Top,0,$end.Height) } }
                $before=$end
            }
            ,@($left,$before)
        })
        foreach ($span in $spans) {
            $left,$right=$span
            if ($left.IsEmpty -or $right.IsEmpty -or $right.Left -le $left.Left -or $left.Bottom -lt 0 -or $left.Top -gt $box.ActualHeight) { continue }
            $mark=[Windows.Controls.Border]::new(); Set-WtStyle $mark 'Reply.Token'
            $mark.Width=$right.Left-$left.Left; $mark.Height=$left.Height+1
            [Windows.Controls.Canvas]::SetLeft($mark,$left.Left-1); [Windows.Controls.Canvas]::SetTop($mark,$left.Top-1); [void]$r.Marks.Children.Add($mark)
        }
    }
}

# ---- 저장: 치다가 멈추면 저절로. 떠나거나 복사하기 앞에서는 바로. 저장하지 못하면 $false
function Save-WtTicketReplyPending {
    $r=$script:reply
    if (!$r.Form) { return $true }
    $r.Timer.Stop()
    # 본문 저장은 새 이름과 대장 값을 합친 다음 한 번만 그린다.
    if (!$r.SourceDirty) { Complete-WtTicketReplyOutput }
    if ($r.SourceDirty) {
        $result=Set-WtTicketReply $r.Data save $r.FormId -Body $r.Text
        if (!$result.Success) { $r.Saved.Text='저장하지 못했습니다'; Show-WtTicketNotice $result.Reason; return $false }
        $r.SourceDirty=$false; $r.Form=$result.Value; $r.Saved.Text='저장됨'
        # 새로 생긴 이름은 티켓과 대장에서 채울 수 있다. 쓰던 값은 그대로 남는다
        $fresh=Get-WtTicketReply $r.Data $r.FormId $r.Id
        $r.Sources=@($fresh.Sources); $r.Names=$fresh.Names; $r.Optional=$fresh.Optional
        foreach ($name in $fresh.Values.Keys) { if (!$r.Values.ContainsKey($name)) { $r.Values[$name]=$fresh.Values[$name] } }
        Update-WtTicketReplySheet
        Update-WtTicketReplyOutput
    }
    if ($r.ValuesDirty) {
        $result=Set-WtTicketReplyValues $r.Data $r.FormId -Values $r.Manual -Blank $r.Blank.ToArray() -Id $r.Id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
        $r.ValuesDirty=$false
        Test-WtTicketReplyFiles
    }
    $true
}
function Stop-WtTicketReply { if ($script:reply) { [void](Save-WtTicketReplyPending); $script:reply.Timer.Stop(); $script:reply.OutTimer.Stop() } }

# ---- 복사와 기록: 그 글에 쓰는 값이 비었을 때만 멈추고 첫 빈칸으로 데려간다. 다른 줄의 빈칸은 막지 않는다
function Test-WtTicketReplyReady([string[]]$Gaps,[object[]]$NoAccount,[string]$Told) {
    $r=$script:reply
    if (!$Gaps.Count -and !$NoAccount.Count) { $r.GapText.Visibility='Collapsed'; return $true }
    if ($r.Editing) { Switch-WtTicketReplyEdit }
    $name=$Gaps.Count ? $Gaps[0] : $NoAccount[0].Name
    $cell=$r.Cells[$name]; $source=$cell.Source; $focus=$cell.Box
    if (!$Gaps.Count) { $why="「$name」에 계정을 알 수 없는 사람($(@($NoAccount[0].People) -join ', '))이 있어 $Told 않았습니다. 이름 뒤에 메일을 쓰세요." }
    elseif ($source -and !$source.Key) { $focus=$r.Picks[$source.Id].Button; $why="$(Join-WtTicketReplyParticle $source.Item '을' '를') 고르지 않아 $Told 않았습니다. 아래에서 고르거나 값을 직접 쓰세요." }
    else { $why="「$name」 값이 비어 있어 $Told 않았습니다." }
    $r.GapText.Text=$why; $r.GapText.Visibility='Visible'
    if ($focus) { $focus.BringIntoView(); [void]$focus.Focus() }
    $false
}
function Copy-WtTicketReplyPart([string]$Key) {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending)) { return }
    $row=@($r.Made.Rows | Where-Object Key -CEQ $Key)[0]
    if (!$row -or !(Test-WtTicketReplyReady $row.Gaps $row.NoAccount '복사하지') -or !$row.Text) { return }
    try {
        if ($row.Kind -eq 'files') {
            if (@($row.Files | Where-Object { $r.Files[$_] -eq 'missing' }).Count) { return }
            # 경로 글이 아니라 파일 자체를 넣는다. 메일에서 Ctrl+V를 누르면 첨부된다
            $files=[Collections.Specialized.StringCollection]::new(); $files.AddRange([string[]]$row.Files)
            $data=[Windows.DataObject]::new(); $data.SetFileDropList($files)
            & $script:setClipboardData $data
        } else { & $script:setClipboardText ([string]$row.Text) }
    } catch { Show-WtTicketNotice '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'; return }
    $r.Done[$Key]=$row.Text
    Update-WtTicketReplyRows
    if ($row.Kind -eq 'files') { Show-WtTicketNotice '첨부 파일을 복사했습니다. 메일에서 Ctrl+V를 누르면 첨부됩니다.' }
}
function Copy-WtTicketReplyBody {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending) -or !(Test-WtTicketReplyReady $r.Made.Gaps $r.Made.NoAccount '복사하지')) { return }
    try { & $script:setClipboardData (New-WtHtmlClipboardData $r.Made.Html $r.Made.Text) }
    catch { Show-WtTicketNotice '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'; return }
    $r.Done[$script:bodyKey]=$r.Made.Html
    Update-WtTicketReplyRows
    # 메일로 넘어가려는 순간에만 빠뜨린 것을 말한다. 막지는 않는다
    $left=@(foreach ($row in $r.Made.Rows) { if ($row.Kind -in 'cc','files' -and ($row.Text -or $row.Gaps.Count) -and !(Test-WtTicketReplyDone $row.Key)) { $row.Label } })
    Show-WtTicketNotice ($left.Count ? "본문을 복사했습니다. $($left -join '와 ')가 남았습니다." : '본문을 복사했습니다.')
}
function Save-WtTicketReplyRecord {
    $r=$script:reply
    if (!$r.Id -or !$r.Form -or !(Save-WtTicketReplyPending)) { return }
    # 새 규격의 폼은 본문만 다 찼으면 남긴다. 결재선을 아직 몰라도 본문은 완성일 수 있다
    if (!(Test-WtTicketReplyReady ($r.Made.Extended ? $r.Made.Gaps : $r.Made.Missing) $r.Made.NoAccount '기록으로 남기지')) { return }
    $result=Add-WtTicketReplyRecord $r.Data $r.Id $r.FormId
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Set-WtTicketViewChanged -DeferBadge
    Open-WtTicketRecord $r.Id $result.Value.id
}

# ---- 폼 고르기와 관리
function Open-WtTicketReplyMenu {
    $r=$script:reply
    $menu=New-WtHomePinContextMenu; $menu.MinWidth=240
    $forms=@(Get-WtTicketReplies $r.Data)
    foreach ($form in $forms) {
        $item=New-WtMenuItem $form.name { param($id) Select-WtTicketReplyForm $id -Edit:$script:reply.Editing } $form.id
        if ($form.id -ceq $r.FormId) { Set-WtStyle $item 'Menu.Item.Current' }
        [void]$menu.Items.Add($item)
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '새 응답 폼' { Add-WtTicketReplyForm }))
    [void]$menu.Items.Add((New-WtMenuItem '복사해서 만들기' { Add-WtTicketReplyForm -Copy }))
    [void]$menu.Items.Add((New-WtMenuItem '이름 바꾸기' { Rename-WtTicketReplyForm }))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    $remove=New-WtMenuItem '삭제' { Remove-WtTicketReplyForm } -Danger
    if ($forms.Count -lt 2) { $remove.IsEnabled=$false; $remove.ToolTip='응답 폼은 하나 이상 남겨 두세요.'; [Windows.Controls.ToolTipService]::SetShowOnDisabled($remove,$true) }
    [void]$menu.Items.Add($remove)
    $r.FormName.ContextMenu=$menu
    Open-WtButtonMenu $r.FormName
}
function Select-WtTicketReplyForm([string]$FormId,[switch]$Edit) {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $r.FormId=$FormId; $r.Focus=''
    Read-WtTicketReply
    if ([bool]$Edit -ne $r.Editing) { Switch-WtTicketReplyEdit }
    elseif ($r.Editing) { [void]$r.Source.Focus(); $r.Source.Select(0,0) }
    elseif ($r.Cells.Count) { [void]@($r.Cells.Values)[0].Box.Focus() }
}
function Add-WtTicketReplyForm([switch]$Copy) {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $name=Read-WtName ($Copy ? '복사해서 만들기' : '새 응답 폼') '이름' '' ($Copy ? "$($r.Form.name) 복사" : '')
    if (!$name) { return }
    $result=if ($Copy) { Set-WtTicketReply $r.Data copy $r.FormId $name } else { Set-WtTicketReply $r.Data add -Name $name -Body "수신: {요청자}`n제목: `n`n안녕하세요, {요청자}님.`n`n`n감사합니다." }
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Select-WtTicketReplyForm $result.Value.id -Edit
}
function Rename-WtTicketReplyForm {
    $r=$script:reply
    $name=Read-WtName '이름 바꾸기' '이름' '' $r.Form.name
    if (!$name -or $name -ceq $r.Form.name) { return }
    $result=Set-WtTicketReply $r.Data rename $r.FormId $name
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Update-WtTicketReplyView
}
function Remove-WtTicketReplyForm {
    $r=$script:reply; $form=$r.Form
    if (!(Save-WtTicketReplyPending)) { return }
    $result=Set-WtTicketReply $r.Data delete $form.id
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Select-WtTicketReplyForm ''
    Show-WtTicketNotice "「$($form.name)」 응답 폼을 삭제했습니다." {
        param($id)
        $result=Set-WtTicketReply $script:reply.Data restore $id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Select-WtTicketReplyForm $id
    } $form.id
}
Export-ModuleMember -Function Open-WtTicketReplyPage, Update-WtTicketReplyView, Save-WtTicketReplyPending, Copy-WtTicketReplyBody, Close-WtTicketReplyEdit, Get-WtTicketReplyFlies, Stop-WtTicketReply
