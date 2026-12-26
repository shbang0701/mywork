# 티켓 화면을 숨김 호스트에서 배치하고, 좌표 경로와 실제 등록된 콜백을 검사한다.
# 고치는 창과 펼침 면은 화면에 띄우지 않는다. 창은 Show-WtModal 자리에서 받아 그 안의 단추를 누르고, 펼침 면은 TestKit이 열린 것으로만 친다.
#Requires -Version 7.6
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore -LazyMarkdown
$test=New-WtTestData 'tickets-view'
$sources=[Collections.Generic.List[object]]::new()

function Mount-TicketTestView($View,[int]$Width=1224,[int]$Height=736) {
    $parameters=[Windows.Interop.HwndSourceParameters]::new('티켓 화면 검사')
    $parameters.WindowStyle=0
    $parameters.Width=$Width
    $parameters.Height=$Height
    $source=[Windows.Interop.HwndSource]::new($parameters)
    $sources.Add($source)
    $source.RootVisual=$View
    Sync-TicketTestView $View $Width $Height
}
function Sync-TicketTestView($View,[int]$Width=1224,[int]$Height=736) {
    $View.Measure([Windows.Size]::new($Width,$Height))
    $View.Arrange([Windows.Rect]::new(0,0,$Width,$Height))
    $View.UpdateLayout()
    [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{},'ApplicationIdle')
    $View.UpdateLayout()
}
# 창의 내용만 떼어 창과 같은 스타일로 배치한다
function Mount-TicketTestDialog($Dialog,[int]$Width,[int]$Height=0) {
    $body=$Dialog.Window.Content
    $Dialog.Window.Content=$null
    $body.Resources.MergedDictionaries.Add($Dialog.Window.Resources)
    if (!$Height) { $body.Measure([Windows.Size]::new($Width,[double]::PositiveInfinity)); $Height=[int][math]::Ceiling($body.DesiredSize.Height) }
    Mount-TicketTestView $body $Width $Height
    $body
}
function Sync-TicketTestDialog($Body,[int]$Width) {
    $Body.Measure([Windows.Size]::new($Width,[double]::PositiveInfinity))
    Sync-TicketTestView $Body $Width ([int][math]::Ceiling($Body.DesiredSize.Height))
}
function Mount-TicketTestFly($Fly,[int]$Width,[int]$Height) {
    $panel=$Fly.Panel; $Fly.Popup.Child=$null
    $panel.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $panel.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    Mount-TicketTestView $panel $Width $Height
    $panel
}
function Assert-TicketHit($View,$Control,[string]$Label) {
    $hit=Test-WtTestInputPath $View $Control $Control
    Assert-WtTest "숨김 좌표 · $Label" $hit.Ok $hit.Path
}
function Invoke-TicketClick($Control) {
    if ($Control -is [Windows.Controls.Primitives.ToggleButton] -and $Control -isnot [Windows.Controls.RadioButton]) { $Control.IsChecked=!$Control.IsChecked }
    $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent,$Control))
}
function Send-TicketTestKey($Control,$Key,[switch]$Preview) {
    $event=[Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,$sources[0],0,$Key)
    $event.RoutedEvent=$Preview ? [Windows.Input.Keyboard]::PreviewKeyDownEvent : [Windows.Input.Keyboard]::KeyDownEvent
    $Control.RaiseEvent($event)
    $event.Handled
}
# 왼쪽 단추를 누르고(Down) 뗀다(Up). 앱처럼 안쪽 요소에서 올라간다
function Send-TicketTestMouse($Down,$Up) {
    foreach ($step in @(@{At=$Down; Event=[Windows.Input.Mouse]::PreviewMouseDownEvent},@{At=$Up; Event=[Windows.Input.Mouse]::MouseUpEvent})) {
        if (!$step.At) { continue }
        $mouse=[Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice,0,'Left')
        $mouse.RoutedEvent=$step.Event
        $step.At.RaiseEvent($mouse)
    }
}
function Invoke-TicketMenu($Item) {
    $Item.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.MenuItem]::ClickEvent,$Item))
}
function Get-TicketTestPage { & $module { $script:page } }
function Get-TicketTestDetail { & $module { $script:detail } }
function Assert-TicketEscapeToList([string]$Page,[scriptblock]$OpenPage) {
    foreach ($route in 'PageKey','PreviewKeyDown') {
        & $OpenPage
        Assert-WtTest "$Page · $route 검사 시작 화면" ((Get-TicketTestPage) -ceq $Page)
        $escape=[Windows.Input.Key]::Escape
        $handled=$route -eq 'PageKey' ? (& $addon.PageKey $escape ([Windows.Input.ModifierKeys]::None)) : (Send-TicketTestKey $view $escape -Preview)
        Assert-WtTest "$Page · $route Esc로 목록 복귀" ($handled -and (Get-TicketTestPage) -ceq 'list')
    }
}
function Wait-TicketChips($Page) {
    $until=[datetime]::Now.AddSeconds(10)
    while ('pending' -in $Page.Draft.Chips.State -and [datetime]::Now -lt $until) {
        Update-WtWork
        Start-Sleep -Milliseconds 5
    }
    Assert-WtTest '첨부 작업 콜백 반환' ('pending' -notin $Page.Draft.Chips.State)
}
function Set-TicketQuery([string]$Text) {
    $ui.Search.Text=$Text
    Start-Sleep -Milliseconds 135
    Sync-TicketTestView $view
}
# 다음에 뜨는 고치는 창에서 할 일을 정한다. 창은 $spy.Editor에 남는다
function Use-TicketTestEditor([scriptblock]$Open,[scriptblock]$Act) {
    $spy.Act=$Act; $spy.Editor=$null
    & $Open
    $spy.Act=$null
    $spy.Editor
}
# 이름 찾기 칸에 치고 Enter로 고른 줄(기본은 첫 줄)을 넣는다
function Add-TicketTestPerson($Finder,[string]$Text,[int]$Down=0) {
    $Finder.Box.Text=$Text
    for ($i=0; $i -lt $Down; $i++) { [void](Send-TicketTestKey $Finder.Box Down -Preview) }
    [void](Send-TicketTestKey $Finder.Box Return -Preview)
}
function Get-TicketTestRow([int]$Index) { $list.ItemContainerGenerator.ContainerFromIndex($Index) }
function Get-TicketTestCells($Container) {
    $presenter=Get-WtVisualChild $Container ([Windows.Controls.ContentPresenter])
    ,@((Get-WtVisualChild $presenter ([Windows.Controls.Grid])).Children)
}
function Get-TicketTestRecord($Page,[int]$Index) { $Page.Records.ItemContainerGenerator.ContainerFromIndex($Index).Tag }

# ---- 1. 목록: 표 · 필터 · 컬럼 · 자동 정렬 · 마감일 색
function Test-TicketList {
    Assert-WtTest '기본 표 · 번호 · 제목 다음은 설정 순서대로' (($ui.VisibleColumns.Name -join ',') -ceq '번호,제목,대상,종류,상세,상태,생성일,완료일' -and
        $ui.Headers.Children.Count -eq 8 -and (& $addon.Badge) -eq 5000 -and $ui.CountText.Text -eq '10000개')
    Assert-WtTest '자동 정렬이 기본 · 켠 표시와 도움말 · 열 머리 화살표 없음' ($data.Preferences.Sort.auto -and $ui.Auto.Style -eq $view.FindResource('Btn.Icon.On') -and
        $ui.Auto.ToolTip -like '자동 정렬 켜짐*마감 촉박한 순*' -and @($ui.SortButtons.Values | Where-Object { $_.Tag.Arrow.Visibility -eq 'Visible' }).Count -eq 0)
    Assert-WtTest '자동 정렬 · 지난 것이 위, 완료는 맨 아래' ($list.Items[0].id -eq '009999' -and $list.Items[4997].id -eq '000001' -and $list.Items[4998].id -eq '000003' -and
        $list.Items[4999].id -eq '000005' -and $list.Items[5000].status -eq 'done') "$(@($list.Items[0,4996,4997,4998,4999,5000].id) -join ',')"
    foreach ($case in @(0,'late','지남'),@(4997,'today','오늘'),@(4998,'soon','2일 남음')) {
        $list.ScrollIntoView($list.Items[$case[0]]); Sync-TicketTestView $view
        $row=Get-TicketTestRow $case[0]; $cell=(Get-TicketTestCells $row)[0]
        Assert-WtTest "마감일 색 $($case[1]) · 마감일 컬럼을 숨기면 번호에만 칠하고 글로도 알린다" ($cell -is [Windows.Controls.Border] -and $cell.Child.Text -ceq $row.Tag.Id -and
            [object]::ReferenceEquals($cell.Background,(Get-WtColorBrush $data.Preferences.Due[$case[1]])) -and $row.Tag.DueTip -like "마감 *$($case[2])" -and $cell.ToolTip -ceq $row.Tag.DueTip)
    }
    foreach ($index in 4999,5000) {
        $list.ScrollIntoView($list.Items[$index]); Sync-TicketTestView $view
        $row=Get-TicketTestRow $index; $cells=Get-TicketTestCells $row; $done=$index -eq 5000
        Assert-WtTest ($done ? '완료 줄 · 색 없이 제목만 흐리게' : '마감이 없는 줄 · 색 없음') (!$cells[0].Background -and $cells[1].Text -ceq $list.Items[$index].title -and
            $cells[1].Foreground -eq $view.FindResource(($done ? 'B.Text.Tertiary' : 'B.Text.Primary')))
    }
    $list.ScrollIntoView($list.Items[0]); Sync-TicketTestView $view
    foreach ($key in 'Templates','Replies','Add','Filter','Columns','Auto') { Assert-TicketHit $view $ui[$key] $key }
    Assert-TicketHit $view $ui.SortButtons.id '번호 정렬'
    Assert-WtTest '아이콘 단추 · 이름과 도움말' (@('Templates','Replies','Add','Filter','Columns','Auto' | Where-Object {
        ![Windows.Automation.AutomationProperties]::GetName($ui[$_]) -or !$ui[$_].ToolTip }).Count -eq 0 -and $ui.Templates.ToolTip -like '*(T)' -and $ui.Replies.ToolTip -like '*(R)' -and $ui.Add.ToolTip -like '*(Ctrl+N)')

    # 열 머리 정렬은 자동 정렬을 끄고, 아이콘은 다시 켠다
    Invoke-TicketClick $ui.SortButtons.id
    Assert-WtTest '열 머리 · 자동 정렬이 꺼지고 그 열 오름차순' ($list.Items[0].id -eq '000001' -and !$data.Preferences.Sort.auto -and $ui.Auto.Style -eq $view.FindResource('Btn.Icon') -and
        $ui.SortButtons.id.Tag.Arrow.Visibility -eq 'Visible' -and $ui.SortButtons.id.Tag.Arrow.Text -eq [string][char]0xE70E -and $ui.Auto.ToolTip -eq '자동 정렬 꺼짐')
    Invoke-TicketClick $ui.SortButtons.id
    Assert-WtTest '같은 열을 다시 누르면 내림차순 · 기억' ($list.Items[0].id -eq '010000' -and (Get-WtTicketPreferences $data).Sort.direction -eq 'desc')
    Invoke-TicketClick $ui.Auto
    Assert-WtTest '자동 정렬 다시 켜기' ($list.Items[0].id -eq '009999' -and $data.Preferences.Sort.auto -and $ui.SortButtons.id.Tag.Arrow.Visibility -eq 'Collapsed')
    Invoke-TicketClick $ui.SortButtons.id; Invoke-TicketClick $ui.SortButtons.id

    # 찾기
    $ui.Search.Text='확인 9999'
    Assert-WtTest '찾기 120ms 대기 · 직전 결과 유지' ($ui.Debounce.Interval.TotalMilliseconds -eq 120 -and $ui.Debounce.IsEnabled -and $list.Items.Count -eq 10000)
    Set-TicketQuery '확인 9999'
    Assert-WtTest '찾기 결과 · 개수' ($list.Items.Count -eq 1 -and $ui.CountText.Text -eq '10000개 중 1개')
    Set-TicketQuery 'is:open'
    Assert-WtTest '틀린 식 · 이유 · 직전 행 유지' ([Windows.Controls.Validation]::GetHasError($ui.Search) -and
        [Windows.Controls.Validation]::GetErrors($ui.Search)[0].ErrorContent -and $list.Items.Count -eq 1)
    Set-TicketQuery '없는 글'
    Assert-WtTest '찾은 것이 없으면 빈 상태' (![Windows.Controls.Validation]::GetHasError($ui.Search) -and !$list.Items.Count -and '조건에 맞는 티켓이 없습니다.' -in @(Get-WtTestTexts $ui.Empty))
    Assert-WtTest '찾기 칸 Esc로 비우기' ((Send-TicketTestKey $ui.Search Escape -Preview) -and !$ui.Search.Text -and $list.Items.Count -eq 10000)
    Set-TicketQuery '확인'

    # 필터 펼침: 고르는 즉시 적용, 하위는 고른 상위 아래 것만
    Invoke-TicketClick $ui.Filter
    Assert-WtTest '필터 펼침 · 왼쪽 목록에 상태 · 자유 컬럼 · 마감일' ($ui.FilterFly.IsOpen -and $ui.FilterFly.Panel.Width -eq 392 -and
        (@($ui.FilterLeft.Children | ForEach-Object { [Windows.Automation.AutomationProperties]::GetName($_) }) -join ',') -ceq '상태,대상,종류,상세,마감일' -and
        (@($ui.FilterRight.Children | ForEach-Object { [Windows.Automation.AutomationProperties]::GetName($_) }) -join ',') -ceq '진행중,보류,완료' -and !$ui.FilterReset.IsEnabled)
    $flyView=Mount-TicketTestFly $ui.FilterFly 392 290
    Assert-TicketHit $flyView $ui.FilterLeft.Children[2] '필터 왼쪽 줄'
    Assert-TicketHit $flyView $ui.FilterRight.Children[0] '필터 고르기 줄'
    Invoke-TicketClick $ui.FilterRight.Children[0]
    Assert-WtTest '상태 고르면 바로 목록과 칩 · 왼쪽 개수' ($list.Items.Count -eq 5000 -and $ui.CountText.Text -eq '10000개 중 5000개' -and $ui.Conditions.Children.Count -eq 1 -and
        '상태: 진행중' -in @(Get-WtTestTexts $ui.Conditions) -and '1' -in @(Get-WtTestTexts $ui.FilterLeft.Children[0]) -and $ui.Filter.Style -eq $view.FindResource('Btn.Icon.On') -and $ui.FilterReset.IsEnabled)
    Invoke-TicketClick $ui.FilterLeft.Children[3]
    Assert-WtTest '하위 컬럼은 상위 항목별로 묶는다' ((@(Get-WtTestTexts $ui.FilterRight) -join ',') -ceq '요청,계정,권한,작업,점검')
    Invoke-TicketClick $ui.FilterRight.Children[1]
    Assert-WtTest '하위 조건 적용 · 값이 없는 티켓은 빠진다' (!$list.Items.Count -and $data.Preferences.Filter.class3 -contains 'x1')
    Invoke-TicketClick $ui.FilterLeft.Children[2]
    Invoke-TicketClick $ui.FilterRight.Children[1]
    Assert-WtTest '다른 상위를 고르면 맞지 않는 하위 조건이 풀린다' ($data.Preferences.Filter.class2 -contains 'y' -and !$data.Preferences.Filter.class3)
    Invoke-TicketClick $ui.FilterLeft.Children[3]
    Assert-WtTest '고른 상위 아래 항목만 보인다' ((@(Get-WtTestTexts $ui.FilterRight) -join ',') -ceq '작업,점검')
    Invoke-TicketClick $ui.FilterReset
    Assert-WtTest '초기화 · 모두 풀고 칩 없음' ($list.Items.Count -eq 10000 -and !$ui.Conditions.Children.Count -and $ui.Filter.Style -eq $view.FindResource('Btn.Icon'))
    Invoke-TicketClick $ui.FilterLeft.Children[4]
    Assert-WtTest '마감일 조건 다섯 · 임박 기준을 따른다' ((@(Get-WtTestTexts $ui.FilterRight) -join ',') -ceq '지남,오늘,3일 안,그 뒤,없음')
    Invoke-TicketClick $ui.FilterRight.Children[1]; Invoke-TicketClick $ui.FilterRight.Children[2]
    Assert-WtTest '마감일 오늘 + 임박' ((@($list.Items.id) -join ',') -ceq '000003,000001')
    & $module { Close-WtFly $script:ui.FilterFly }
    $chip=$ui.Conditions.Children[0]; Sync-TicketTestView $view
    $open=$chip.Child.Children[1].Children
    Assert-TicketHit $view $open[0] '조건 칩 글'
    Assert-TicketHit $view $open[1] '조건 칩 닫기'
    Invoke-TicketClick $open[0]
    Assert-WtTest '칩 글을 누르면 그 칸의 필터를 연다' ($ui.FilterFly.IsOpen -and $ui.FilterField -ceq 'due')
    Invoke-TicketClick $open[1]
    Assert-WtTest '칩 닫기 · 그 조건만 푼다' ($list.Items.Count -eq 10000 -and !$data.Preferences.Filter.due)
    & $module { Close-WtFly $script:ui.FilterFly }

    # 컬럼 펼침
    Invoke-TicketClick $ui.Columns
    $names=@($ui.ColumnBody.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] } | ForEach-Object { [Windows.Automation.AutomationProperties]::GetName($_) })
    Assert-WtTest '컬럼 펼침 · 설정 순서와 지금 표시' (($names -join ',') -ceq '대상,종류,상세,요청자,상태,생성일,수정일,마감일,완료일' -and !$ui.ColumnReset.IsEnabled -and
        (@($ui.ColumnBody.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] -and $_.IsChecked }).Tag -join ',') -ceq 'class1,class2,class3,status,created,done')
    $dueCheck=$ui.ColumnBody.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] -and $_.Tag -ceq 'due' }
    Invoke-TicketClick $dueCheck
    $list.ScrollIntoView($list.Items[1]); Sync-TicketTestView $view
    $cells=Get-TicketTestCells (Get-TicketTestRow 1)
    Assert-WtTest '마감일 컬럼을 켜면 색이 번호에서 마감일로 옮는다' ($ui.VisibleColumns.Key -contains 'due' -and $cells[0] -is [Windows.Controls.TextBlock] -and
        $cells[7] -is [Windows.Controls.Border] -and $cells[7].Child.Text -ceq (Format-WtTicketDate '2020-01-01') -and $cells[7].Background)
    Assert-WtTest '기본값으로가 켜진다 · 고른 표시를 기억한다' ($ui.ColumnReset.IsEnabled -and (Get-WtTicketPreferences $data).View -contains 'due')
    Invoke-TicketClick $ui.ColumnReset
    Assert-WtTest '기본값으로 · 설정의 기본 표시를 다시 따른다' ('due' -notin $ui.VisibleColumns.Key -and $null -eq $data.Preferences.View)
    & $module { Close-WtFly $script:ui.ColumnFly }

    # 줄은 한 번 눌러 연다. 누른 줄에서 뗐을 때만
    $list.ScrollIntoView($list.Items[0]); Sync-TicketTestView $view
    $first=Get-TicketTestCells (Get-TicketTestRow 0); $second=Get-TicketTestCells (Get-TicketTestRow 1)
    Send-TicketTestMouse $first[1] $second[1]
    Assert-WtTest '다른 줄에서 떼면 열지 않는다' ((Get-TicketTestPage) -ceq 'list')
    Send-TicketTestMouse $null $second[1]
    Assert-WtTest '다른 화면에서 누른 채 온 것은 열지 않는다' ((Get-TicketTestPage) -ceq 'list')
    Send-TicketTestMouse $second[1] $second[1]
    Assert-WtTest '한 번 누르면 그 티켓이 열린다' ((Get-TicketTestPage) -ceq 'detail' -and (Get-TicketTestDetail).Id -ceq $list.Items[1].id)
    [void](& $addon.PageKey Escape None)

    # 재활용 · 다시 붙이기 · 좁은 화면
    & $module { [void](Set-WtTicketListOptions @{Filter=@{status=@('open')}}) }
    $list.SelectedIndex=1999
    $list.ScrollIntoView($list.SelectedItem)
    Sync-TicketTestView $view
    $scroller=Get-WtVisualChild $list ([Windows.Controls.ScrollViewer])
    $offset=$scroller.VerticalOffset; $chosen=$list.SelectedItem.id
    $recycled=$list.ItemContainerGenerator.ContainerFromItem($list.SelectedItem)
    Assert-WtTest '재활용한 행은 현재 번호와 제목을 표시한다' ($recycled.Tag.Id -eq $chosen -and $recycled.Tag.Title -eq $list.SelectedItem.title -and
        [Windows.Automation.AutomationProperties]::GetName($recycled) -ceq "$chosen $($list.SelectedItem.title)")
    $sources[0].RootVisual=$null
    $sources[0].RootVisual=$view
    & $addon.Refresh $view
    Sync-TicketTestView $view
    Assert-WtTest '탭 재부착 · 검색 · 필터 · 선택 · 스크롤 유지' ($offset -gt 0 -and $scroller.VerticalOffset -eq $offset -and
        $list.SelectedItem.id -eq $chosen -and $ui.Search.Text -eq '확인' -and $ui.Conditions.Children.Count -eq 1)
    [void](Send-TicketTestKey $list Return)
    Assert-WtTest 'Enter로 고른 티켓 열기' ((Get-TicketTestDetail).Id -ceq $chosen)
    [void](& $addon.PageKey Left Alt)
    Sync-TicketTestView $view
    Assert-WtTest '티켓에서 돌아와도 자리 그대로' ((Get-TicketTestPage) -ceq 'list' -and $scroller.VerticalOffset -eq $offset -and $list.SelectedItem.id -eq $chosen)
    $long=(New-WtTicket $data @{title='확인 '+'긴 제목 '*35}).Value.id
    & $module { Update-WtTicketList }; $list.ScrollIntoView($data.Rows[$long]); Sync-TicketTestView $view
    $cells=Get-TicketTestCells $list.ItemContainerGenerator.ContainerFromItem($data.Rows[$long])
    Assert-WtTest '긴 제목은 줄임표로 줄고 표를 넓히지 않는다' ($ui.Across.ScrollableWidth -eq 0 -and $ui.Table.ActualWidth -eq $ui.Across.ActualWidth -and $cells[1].ActualWidth -lt 700) "$($ui.Table.ActualWidth)/$($ui.Across.ActualWidth) 제목 $($cells[1].ActualWidth)"
    [void](Set-WtTicketDeleted $data $long $true); & $module { Update-WtTicketList }
    Sync-TicketTestView $view 720 736
    $ui.Across.ScrollToRightEnd()
    Sync-TicketTestView $view 720 736
    $panel=Get-WtVisualChild $list ([Windows.Controls.VirtualizingStackPanel])
    Assert-WtTest '좁은 표 · 가로 이동과 세로 가상화 유지' ($ui.Across.HorizontalOffset -gt 0 -and $scroller.ScrollableHeight -gt 0 -and $panel.Children.Count -in (1..60))
    $ui.Across.ScrollToLeftEnd(); Sync-TicketTestView $view
    & $module { [void](Set-WtTicketListOptions @{Filter=@{}}) }
}

# ---- 2. 고치는 창: 새 티켓 · 템플릿 채우기 · 줄 편집
function Test-TicketEditor {
    Set-TicketQuery ''
    # 빈 창은 그냥 닫히고 묻지 않는다
    $ed=Use-TicketTestEditor { [void](& $addon.PageKey N Control) } { param($e) $spy.Dirty=& $addon.ConfirmExit.Pending; $e.Window.Close() }
    Assert-WtTest '새 티켓 창 · 폭 720 · 빈 창은 묻지 않고 닫는다' ($ed.Mode -eq 'new' -and $ed.Window.Width -eq 720 -and !$spy.Dirty -and !$spy.Asked -and !(& $addon.ConfirmExit.Pending))

    $ed=New-WtTicketEditor $data new
    $body=Mount-TicketTestDialog $ed 720
    $labels=@(foreach ($cell in $ed.Grid.Children) { $cell.Children[0].Text })
    Assert-WtTest '새 티켓 칸 · 제목, 사람, 템플릿 · 마감일, 자유 컬럼' (($labels -join ',') -ceq '제목 (필수),사람,템플릿,마감일,대상,종류,상세' -and
        $ed.Grid.RowDefinitions.Count -eq 4 -and $ed.Save.IsDefault -and $ed.Cancel.IsCancel -and !$ed.ContainsKey('Remove')) ($labels -join ',')
    foreach ($key in 'Save','Cancel','Calendar') { Assert-TicketHit $body $ed[$key] $key }
    foreach ($key in 'Title','Template') { Assert-TicketHit $body $ed.Fields[$key] $key }
    Assert-TicketHit $body $ed.PersonBox '사람 이름 칸'
    $lefts=@($ed.Fields.Title,$ed.Fields.Template,$ed.Free.class1 | ForEach-Object { $_.TranslatePoint([Windows.Point]::new(0,0),$body).X })
    Assert-WtTest '칸 왼쪽 줄 맞춤' (@($lefts | Sort-Object -Unique).Count -eq 1)
    Assert-WtTest '하위 컬럼 · 상위를 고르기 전에는 고를 수 없다' (!$ed.Free.class3.IsEnabled -and $ed.Free.class3.SelectedItem.Content -ceq '종류 먼저 고르기')
    [void](Save-WtTicketEditor $ed)
    Assert-WtTest '제목 누락 · 저장 거부' ([Windows.Controls.Validation]::GetHasError($ed.Fields.Title) -and $ed.ErrorText.Text -ceq '제목을 입력하세요.' -and !$ed.Done)
    $ed.Fields.Template.SelectedValue='t1'
    Assert-WtTest '템플릿 · 제목 · 컬럼 · 체크와 참고를 채운다' ($ed.Fields.Title.Text -ceq '기본' -and $ed.Free.class1.SelectedValue -eq 'a' -and $ed.Free.class2.SelectedValue -eq 'x' -and
        $ed.Free.class3.IsEnabled -and $ed.Free.class3.SelectedValue -eq 'x1' -and ($ed.Lines.Text -join ',') -ceq '접수,회신' -and $ed.Lines[0].Note -like '**주의***')
    $ed.Free.class2.SelectedValue='y'
    Assert-WtTest '상위를 바꾸면 하위를 비우고 그 아래 것만 보인다' (!$ed.Free.class3.SelectedValue -and ($ed.Free.class3.Items.Content -join ',') -ceq '없음,점검')
    $ed.Free.class2.SelectedValue='x'; $ed.Free.class1.SelectedValue='b'
    $ed.Fields.Template.SelectedValue='t2'
    Assert-WtTest '템플릿을 바꾸면 채운 것만 바뀌고 직접 고른 것은 남는다' ($ed.Free.class1.SelectedValue -eq 'b' -and $ed.Fields.Title.Text -ceq '추가' -and ($ed.Lines.Text -join ',') -ceq '확인')
    $ed.Fields.Title.Text='확인 새 티켓'
    $ed.Fields.Template.SelectedValue='t1'
    Assert-WtTest '직접 쓴 제목은 남는다' ($ed.Fields.Title.Text -ceq '확인 새 티켓' -and $ed.Lines.Count -eq 2)

    # 고치는 줄: 글을 누르면 그 자리에서 글과 참고를 같이 고친다
    $lines=$ed.LineEditor
    Sync-TicketTestDialog $body 720
    Assert-WtTest '줄 · 참고 첫 줄을 아래에 작게 보인다' ((@(Get-WtTestTexts $lines.Rows.Children[0]) -join '|') -like '*접수|*주의*' -and $lines.Rows.Children[0].Tag.Text.Content.Children.Count -eq 2 -and
        $lines.Rows.Children[1].Tag.Text.Content.Children.Count -eq 1)
    Assert-TicketHit $body $lines.Rows.Children[0].Tag.Text '체크 줄 글'
    Invoke-TicketClick $lines.Rows.Children[0].Tag.Text
    Assert-WtTest '줄을 누르면 글과 여러 줄 참고 칸' ($lines.Box.Text -ceq '접수' -and $lines.NoteBox.AcceptsReturn -and $lines.NoteBox.Text -like '*주의*' -and $lines.NoteBox.Tag.Text -ceq '참고 (마크다운)')
    $lines.Box.Text='접수 확인'; $lines.NoteBox.Text="``Get-Volume```n- 화면 첨부"
    Assert-WtTest 'Enter로 넣고 접는다' ((Send-TicketTestKey $lines.Box Return -Preview) -and !$lines.Editing -and $ed.Lines[0].Text -ceq '접수 확인' -and $ed.Lines[0].Note -like '*화면 첨부')
    Invoke-TicketClick $lines.Rows.Children[0].Tag.Text
    $lines.Box.Text='버릴 글'
    Assert-WtTest 'Esc는 그 줄만 되돌리고 창은 두기' ((Send-TicketTestKey $lines.Box Escape -Preview) -and $ed.Lines[0].Text -ceq '접수 확인')
    foreach ($text in '첫째','둘째','지울 줄') { $lines.Add.Text=$text; [void](Send-TicketTestKey $lines.Add Return -Preview) }
    Assert-WtTest '줄 추가 칸 Enter로 이어서 더한다' ($ed.Lines.Count -eq 5 -and !$lines.Add.Text)
    $spy.Modifiers='Shift'
    $lines.Add.Text='참고 달 줄'; [void](Send-TicketTestKey $lines.Add Return -Preview)
    Assert-WtTest '줄 추가 칸 Shift+Enter · 더하고 바로 참고 쓰기' ($lines.Editing -and $lines.Box.Text -ceq '참고 달 줄' -and $lines.NoteBox)
    $lines.NoteBox.Text='참고 글'; $spy.Modifiers='None'
    [void](Send-TicketTestKey $lines.Box Return -Preview)
    Invoke-TicketClick $lines.Rows.Children[4].Tag.Remove
    $spy.Modifiers='Alt'
    [void](Send-TicketTestKey $lines.Rows.Children[4].Tag.Text Up -Preview); [void](Send-TicketTestKey $lines.Rows.Children[3].Tag.Text Up -Preview)
    $spy.Modifiers='None'
    Assert-WtTest '줄 빼기 · Alt+위로 순서 바꾸기' (($ed.Lines.Text -join ',') -ceq '접수 확인,회신,참고 달 줄,첫째,둘째')
    $ed.Fields.Template.SelectedValue='t2'
    Assert-WtTest '템플릿을 다시 바꿔도 직접 쓰거나 고친 줄은 남는다' (($ed.Lines.Text -join ',') -ceq '확인,접수 확인,참고 달 줄,첫째,둘째' -and $ed.Fields.Title.Text -ceq '확인 새 티켓')

    # 마감일
    Assert-WtTest 'F4 · 달력 단추로 날짜 고르기' ((Send-TicketTestKey $ed.Fields.Due F4 -Preview) -and $spy.Calendar -eq 1 -and $ed.Fields.Due.Text -ceq [datetime]::Today.ToString('yyyy-MM-dd'))
    Invoke-TicketClick $ed.Calendar
    $ed.Fields.Due.Text='02-30'
    [void](Save-WtTicketEditor $ed)
    Assert-WtTest '마감일 오류 · 저장 거부' ($spy.Calendar -eq 2 -and [Windows.Controls.Validation]::GetHasError($ed.Fields.Due) -and $ed.ErrorText.Text -like '마감일은 *처럼 입력하세요.')
    $ed.Fields.Due.Text='12/21'
    Add-TicketTestPerson $ed.Finder '홍길동'; & (Get-Module TicketEdit) { param($e) Close-WtFly $e.RoleFly } $ed

    # 고친 창은 닫기 전에 묻는다
    & (Get-Module TicketEdit) { param($e) $script:editor=$e } $ed
    $spy.Choice='cancel'
    Assert-WtTest '고친 창 · 종료 취소' ((& $addon.ConfirmExit.Pending) -and !(& $addon.ConfirmExit.Confirm) -and $spy.Message -ceq '티켓 편집 창에 저장하지 않은 내용이 있습니다.' -and $spy.Asked -eq 1)
    $lines.Add.Text='치던 줄'; $spy.Choice='save'
    Assert-WtTest '종료 확인에서 저장' ((& $addon.ConfirmExit.Confirm) -and $ed.Done -and !(& $addon.ConfirmExit.Pending))
    & (Get-Module TicketEdit) { $script:editor=$null }
    & $module { Update-WtTicketList }
    $row=$data.Rows[($data.Next-1).ToString('D6')]; $detail=Open-WtTicketDetail $data $row.id
    Assert-WtTest '저장한 값 · 날짜 정규화 · 치던 줄까지 순서와 참고' ($row.title -ceq '확인 새 티켓' -and $row.due -ceq "$([datetime]::Today.Year)-12-21" -and $row.requester -ceq '홍길동' -and $data.Contacts[$row.people[0].contact].name -ceq '홍길동' -and $row.class1 -eq 'b' -and
        $row.template.id -eq 't2' -and ($detail.Checks.text -join ',') -ceq '확인,접수 확인,참고 달 줄,첫째,둘째,치던 줄' -and $detail.Checks[2].note -ceq '참고 글')

    # 창 안의 닫기: 버리기 · 취소
    foreach ($case in @('cancel',$false),@('discard',$true)) {
        $ed=New-WtTicketEditor $data new
        $ed.Fields.Title.Text='버릴 제목'; $spy.Choice=$case[0]; $asked=$spy.Asked
        $ed.Window.Close()
        Assert-WtTest "고친 창 닫기 · $($case[0])" ($spy.Asked -eq $asked+1 -and $ed.Done -eq $case[1])
    }
    # 저장하면 그 티켓을 열고 커서는 기록 칸
    $script:newEditor=$null
    [void](Use-TicketTestEditor { Invoke-TicketClick $ui.Add } { param($e) $e.Fields.Title.Text='이어서 열 티켓'; Invoke-TicketClick $e.Save })
    $p=Get-TicketTestDetail
    Assert-WtTest '새 티켓을 저장하면 바로 그 티켓' ((Get-TicketTestPage) -ceq 'detail' -and $p.Title.Text -ceq '이어서 열 티켓' -and $p.Number.Text -ceq $p.Id)
    [void](& $addon.PageKey Escape None)
    Assert-WtTest '돌아오면 새 줄이 골라져 있다' ($list.SelectedItem.title -ceq '이어서 열 티켓')
}

# ---- 3. 티켓 한 건: 정보 · 체크 · 참고 · 관련
function Test-TicketDetailSide {
    $script:ticket=(New-WtTicket $data @{title='서버 점검'; class1='a'; class2='x'; class3='x1'; requester='홍길동'; due='2020-05-01'} -Checks @(
        @{text='접수 확인'; note="**주의** 먼저 확인`n`n``whoami /groups```n`n| 이름 | 값 |`n|---|---|`n| 서버 | SRV-01 |`n`n``````powershell`nGet-Volume`n``````"},
        @{text='회신'; note=''},@{text='아주 긴 체크 줄은 오른쪽 폭을 넘으면 줄임표로 줄이고 두 줄로 늘어나지 않는다'; note='   '})).Value.id
    [void](Set-WtTicketClass $data class1 remove -Id 'a')
    Open-WtTicketPage $ticket
    $p=Get-TicketTestDetail
    Sync-TicketTestView $view
    Assert-WtTest '티켓 · 테두리 없이 루트에 포커스 허용' ($p.Root.Focusable -and $null -eq $p.Root.FocusVisualStyle)
    foreach ($key in 'Back','Reply','Input','Attach','Folder','Edit','Relate') { Assert-TicketHit $view $p[$key] $key }
    $names=@(foreach ($row in $p.Info.Children) { $row.Children[0].Text })
    Assert-WtTest '정보 · 상태가 첫 줄, 값이 있는 것만, 뺀 항목 이름 유지' (($names -join ',') -ceq '상태,대상,종류,상세,마감일,생성일' -and $p.Info.Children[1].Children[1].Text -ceq 'A')
    $tint=$p.Info.Children[4].Children[1]
    Assert-WtTest '정보 · 마감일 글자 뒤 색과 남은 날' ($tint -is [Windows.Controls.Border] -and [object]::ReferenceEquals($tint.Background,(Get-WtColorBrush $data.Preferences.Due.late)) -and $tint.ToolTip -like '마감 2020-05-01*일 지남')
    Assert-WtTest '입력 상자 왼쪽 52 · 오른쪽 칸 320(선 1 더해 321)' ($p.Composer.TranslatePoint([Windows.Point]::new(0,0),$p.Root).X -eq 52 -and $p.Body.ColumnDefinitions[1].ActualWidth -eq 321)

    # 상태: 글자 셋, 지금 것만 칠함
    Assert-TicketHit $view $p.Status.hold '상태 보류'
    Assert-WtTest '상태 셋 · 지금 것만' (($p.Status.Keys -join ',') -ceq 'open,hold,done' -and $p.Status.open.IsChecked -and !$p.Status.hold.IsChecked)
    Invoke-TicketClick $p.Status.hold
    Assert-WtTest '보류로 바꾸기' ($data.Rows[$ticket].status -eq 'hold' -and $p.Status.hold.IsChecked -and $p.Info.Children[4].Children[1] -is [Windows.Controls.Border])
    $spy.Accept=$false
    Invoke-TicketClick $p.Status.done
    Assert-WtTest '체크가 남으면 묻고, 취소하면 그대로' ($spy.Confirm -ceq '체크하지 않은 줄이 3개 있습니다. 완료할까요?' -and $data.Rows[$ticket].status -eq 'hold' -and $p.Status.hold.IsChecked -and !$p.Status.done.IsChecked)
    $spy.Accept=$true
    Invoke-TicketClick $p.Status.done
    Assert-WtTest '완료 · 완료일이 생기고 마감일 색이 빠진다' ($data.Rows[$ticket].done -and @(Get-WtTestTexts $p.Info) -contains '완료일' -and $p.Info.Children[4].Children[1] -is [Windows.Controls.TextBlock])
    Invoke-TicketClick $p.Status.open
    Assert-WtTest '다시 진행 · 완료일 비움' (!$data.Rows[$ticket].done -and @(Get-WtTestTexts $p.Info) -notcontains '완료일')

    # 체크: 늘 한 줄. 상자는 완료, 글은 참고가 있을 때만 참고 창
    Sync-TicketTestView $view
    $rows=$p.CheckRows
    Assert-WtTest '체크 · 줄 높이는 모두 한 줄(28)' (@($p.Checks.Children | Where-Object ActualHeight -ne 28).Count -eq 0 -and $rows.Count -eq 3 -and $p.CheckCount.Text -ceq '0/3')
    Assert-WtTest '참고가 있는 줄만 누를 수 있다(빈칸뿐인 참고는 없는 것) · 배지와 아이콘 없음' ($rows[0].HasNote -and $rows[0].Text -is [Windows.Controls.Button] -and
        $rows[1].Text -is [Windows.Controls.TextBlock] -and $rows[2].Text -is [Windows.Controls.TextBlock] -and '참고' -notin @(Get-WtTestTexts $p.Checks) -and
        (@(Get-WtTestTexts $p.Checks.Children[0]) -join '') -ceq '' -and $rows[0].Text.Content -ceq '접수 확인' -and $rows[0].Text.Cursor -eq [Windows.Input.Cursors]::Hand)
    Assert-TicketHit $view $rows[0].Box '체크 상자'
    Assert-TicketHit $view $rows[0].Text '참고가 있는 체크 글'
    Assert-WtTest '체크 상자 누르는 폭 · 글과 겹치지 않는다' ($rows[0].Box.ActualWidth -ge 28 -and $rows[0].Box.ActualHeight -ge 28 -and
        $rows[0].Text.TranslatePoint([Windows.Point]::new(0,0),$p.Checks).X -ge $rows[0].Box.ActualWidth)
    Assert-WtTest '체크 상자 접근성 이름' ([Windows.Automation.AutomationProperties]::GetName($rows[0].Box) -ceq '접수 확인' -and [Windows.Automation.AutomationProperties]::GetHelpText($rows[0].Text) -ceq '참고 보기')
    Assert-WtTest '긴 체크 줄 · 줄임표와 툴팁' ($rows[2].Text.TextTrimming -eq 'CharacterEllipsis' -and $rows[2].Text.TextWrapping -eq 'NoWrap' -and $rows[2].Text.ToolTip -like '아주 긴*')
    Wait-WtTestWrites
    foreach ($checked in $true,$false,$true) {
        $sw=[Diagnostics.Stopwatch]::StartNew()
        Invoke-TicketClick $rows[0].Box
        $sw.Stop()
        Assert-WtTest "체크 $checked · 시각과 개수 · 기록 없음 · $($sw.Elapsed.TotalMilliseconds.ToString('0.0'))ms" (
            [bool]$rows[0].Time.Text -eq $checked -and $p.CheckCount.Text -ceq "$([int]$checked)/3" -and !$p.Records.Items.Count -and [bool]$p.Detail.Checks[0].at -eq $checked -and $sw.Elapsed.TotalMilliseconds -le 60)
        Wait-WtTestWrites
    }
    $spy.Note=$null; $spy.Notes=0
    Invoke-TicketClick $rows[0].Text
    Assert-WtTest '완료한 줄도 글을 누르면 참고 · 체크는 그대로' ($spy.Notes -eq 1 -and $spy.Note.Title -ceq '접수 확인' -and $p.Detail.Checks[0].at)
    Assert-WtTest '글과 상자는 따로 눌린다' (!(Test-WtTestInputPath $view $rows[0].Text $rows[0].Box).Ok -and !(Test-WtTestInputPath $view $rows[1].Text $rows[1].Box).Ok)
    Send-TicketTestMouse $rows[1].Text $rows[1].Text
    Assert-WtTest '참고가 없는 글은 눌러도 아무 일 없다' ($spy.Notes -eq 1 -and !$p.Detail.Checks[1].at)
    Assert-WtTest '티켓을 보고 체크하는 동안 마크다운을 요청하지 않는다' (!(& (Get-Module Addons) { $script:markdownLoaded }))
    $note=New-WtTicketNoteDialog $spy.Note.Title $spy.Note.Text
    Assert-WtTest '티켓 참고를 열 때 메모와 독립적으로 마크다운을 준비한다' (
        (& (Get-Module Addons) { $script:markdownLoaded }) -and (Get-Module Markdown) -and (Get-Module Mermaid) -and (Get-Module Highlight))
    $document=$note.View.Document
    $kinds=@($document.Blocks | ForEach-Object { $_.GetType().Name })
    Assert-WtTest '참고 창 · 메모와 같은 마크다운(굵게 · 표 · 코드)' ($note.Heading.Text -ceq '접수 확인' -and $kinds.Count -ge 4 -and
        [Windows.Documents.TextRange]::new($document.ContentStart,$document.ContentEnd).Text -notmatch '\*\*|\|---' -and $note.CloseText.IsCancel) ($kinds -join ',')
    $note.Window.Close()

    # 모두 해제는 되돌릴 수 있다
    Invoke-TicketClick $p.CheckReset
    Assert-WtTest '모두 해제 · 알림과 실행 취소' ($p.CheckCount.Text -ceq '0/3' -and $p.CheckReset.Visibility -eq 'Collapsed' -and $p.NoticeText.Text -ceq '체크를 모두 해제했습니다.' -and $p.Detail.Checks[0].note -like '**주의***')
    Invoke-TicketClick $p.Undo
    Assert-WtTest '모두 해제 실행 취소' ($p.CheckCount.Text -ceq '1/3' -and $p.Detail.Checks[0].at)

    # 관련 티켓: 찾아서 고른다
    Invoke-TicketClick $p.Relate
    $relation=$spy.Relation
    Assert-WtTest '관련 창 · 최근 것부터 50건, 자기 티켓은 없다' ($relation.List.Items.Count -eq 50 -and $ticket -notin @($relation.List.Items.Value) -and $relation.List.SelectedIndex -eq 0 -and $relation.Accept.IsDefault)
    $body=Mount-TicketTestDialog $relation 480
    foreach ($key in 'Box','Accept','Cancel') { Assert-TicketHit $body $relation[$key] "관련 창 $key" }
    $relation.Box.Text='확인 77'
    Assert-WtTest '제목으로 찾기 · 번호와 상태를 같이 보인다' ($relation.List.Items[0].Title -like '확인 *77*' -and $relation.List.Items[0].Sub -like '00* · *') "$($relation.List.Items[0].Title) / $($relation.List.Items[0].Sub)"
    [void](Send-TicketTestKey $relation.Box Down -Preview)
    Assert-WtTest '찾기 칸에서 아래 화살표로 고르기' ($relation.List.SelectedIndex -eq 1)
    $relation.Box.Text='없는 글자'
    Assert-WtTest '관련 창 · 찾은 것이 없을 때' ($relation.Empty.Visibility -eq 'Visible' -and !$relation.Accept.IsEnabled)
    $relation.Box.Text='000007'
    Invoke-TicketClick $relation.Accept
    Assert-WtTest '번호로 찾아 추가 · 오른쪽에 바로' ($p.Related.Children.Count -eq 1 -and '확인 7' -in @(Get-WtTestTexts $p.Related) -and (Get-WtTicketRelations $data '000007').id -ceq $ticket) "$($relation.List.Items.Count) $($relation.Error.Text)"
    Invoke-TicketClick $p.Relate
    $spy.Relation.Box.Text='000007'
    Assert-WtTest '이미 걸린 티켓은 목록에 없다' (!$spy.Relation.List.Items.Count)
    Sync-TicketTestView $view
    $remove,$open=$p.Related.Children[0].Child.Children
    Assert-TicketHit $view $open '관련 티켓 줄'
    $firstFrame=$p.Root
    $p.Input.Text='첫 티켓 초안'
    $p.Composing=$true
    $p.Timer.Start(); $p.Notice.Visibility='Visible'; $p.Undo.Tag=@{Id='old'}
    Invoke-TicketClick $open
    $nextPage=Get-TicketTestDetail
    Assert-WtTest '같은 상세 틀에서 다른 번호의 초안 · 조합 · 알림 · 실행 취소 격리' (
        [object]::ReferenceEquals($firstFrame,$nextPage.Root) -and !$nextPage.Input.Text -and !$nextPage.Input.CanUndo -and
        !$nextPage.Composing -and !$nextPage.Timer.IsEnabled -and !$nextPage.Undo.Tag -and $nextPage.Notice.Visibility -eq 'Collapsed')
    Assert-WtTest '관련 줄 · 그 티켓으로 이동' ($nextPage.Id -ceq '000007')
    [void](& $addon.PageKey Escape None)
    $p=Get-TicketTestDetail
    Assert-WtTest '뒤로 · 직전 티켓과 적던 글' ($p.Id -eq $ticket -and $p.Input.Text -ceq '첫 티켓 초안')
    $p.Input.Clear()
    Invoke-TicketClick $p.Related.Children[0].Child.Children[0]
    Assert-WtTest '관련 빼기 · 양쪽에서 빠지고 되돌릴 수 있다' (!$p.Related.Children.Count -and !(Get-WtTicketRelations $data '000007') -and $p.Undo.Visibility -eq 'Visible')
    Invoke-TicketClick $p.Undo
    Assert-WtTest '관련 빼기 실행 취소' ($p.Related.Children.Count -eq 1)
}

# ---- 4. 기록: 적기 · 붙이기 · 시각 고치기 · 첨부 하나씩 빼기
function Test-TicketRecords {
    $p=Get-TicketTestDetail
    Assert-WtTest '기록이 없을 때 안내' ($p.NoRecords.Visibility -eq 'Visible')
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Assert-WtTest '빈 기록 무시' (!$p.Records.Items.Count)
    $p.Input.Text='확인'
    $composition=[Windows.Input.TextComposition]::new([Windows.Input.InputManager]::Current,$p.Input,'한')
    $compositionEvent=[Windows.Input.TextCompositionEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,$composition)
    $compositionEvent.RoutedEvent=[Windows.Input.TextCompositionManager]::PreviewTextInputStartEvent
    $p.Input.RaiseEvent($compositionEvent)
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Assert-WtTest '글자 조합 중 Enter는 기록을 저장하지 않는다' ($p.Composing -and !$p.Records.Items.Count -and $p.Input.Text -eq '확인')
    $compositionEvent.RoutedEvent=[Windows.Input.TextCompositionManager]::PreviewTextInputEvent
    $p.Input.RaiseEvent($compositionEvent)
    $spy.Focus=$p.Input
    $p.Input.Select(1,0)
    $spy.Payload=@{Kind='text';Text=' 앞 '}
    [void](& $addon.PageKey V Control)
    $spy.Focus=$null
    [void](& $addon.PageKey V Control)
    Assert-WtTest '짧은 글 커서에 삽입, 다른 곳에서는 끝에 삽입' ($p.Input.Text -eq '확앞인앞')
    $spy.Payload=@{Kind='other'}
    [void](& $addon.PageKey V Control)
    Assert-WtTest '지원하지 않는 붙여넣기 안내' ($p.NoticeText.Text -eq '붙여넣을 수 있는 것은 메일 · 그림 · 파일 · 글입니다.')
    $spy.Payload=@{Kind='files';Paths=@('x')*21}
    [void](& $addon.PageKey V Control)
    Assert-WtTest '한 번에 20개 제한' ($p.NoticeText.Text -like '*20개까지*' -and !$p.Chips.Children.Count)
    $spy.Picked=$test.App+'\'
    Invoke-TicketClick $p.Attach
    Assert-WtTest '끝에 구분자가 있는 폴더의 칩 이름' ($p.Draft.Chips[0].Name -ceq [IO.Path]::GetFileName($test.App))
    Assert-WtTest '복사 중 칩을 먼저 표시' ($p.Draft.Chips[0].State -eq 'pending' -and !(Get-WtVisualChild $p.Chips.Children[0] ([Windows.Controls.Button])).IsEnabled)
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Assert-WtTest '복사 중 저장 보류' ($p.NoticeText.Text -like '파일을 붙이는 중*')
    Wait-TicketChips $p
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Assert-WtTest '폴더 오류 칩과 저장 거부' ($p.Draft.Chips[0].State -eq 'error' -and $p.Chips.Children[0].ToolTip -like '*폴더*' -and $p.NoticeText.Text -eq '오류가 난 첨부를 먼저 빼세요.')
    Sync-TicketTestView $view
    $remove=Get-WtVisualChild $p.Chips.Children[0] ([Windows.Controls.Button])
    Assert-TicketHit $view $remove '오류 칩 닫기'
    Invoke-TicketClick $remove
    $largePath=Join-Path $test.App '한도.bin'
    $large=[IO.File]::Create($largePath)
    try { $large.SetLength(100MB+1) } finally { $large.Dispose() }
    $spy.Payload=@{Kind='files';Paths=@($largePath)}
    [void](& $addon.PageKey V Control)
    Wait-TicketChips $p
    Assert-WtTest '100MB를 넘긴 파일은 이유가 있는 오류 칩' ($p.Draft.Chips[0].State -eq 'error' -and $p.Chips.Children[0].ToolTip -like '*한도*')
    Invoke-TicketClick (Get-WtVisualChild $p.Chips.Children[0] ([Windows.Controls.Button]))
    $spy.Payload=@{Kind='text'; Text="첫째`n둘째"}
    [void](& $addon.PageKey V Control)
    $spy.Payload=@{Kind='text'; Text='가'*201}
    [void](& $addon.PageKey V Control)
    Wait-TicketChips $p
    $file=$p.Draft.Chips[0].Name
    $filePath=Get-WtTicketPath $ticket $file
    Assert-WtTest '여러 줄, 긴 한 줄 · 글 파일과 BOM' ($p.Chips.Children.Count -eq 2 -and $file -match '^글 .*\.txt$' -and
        [IO.File]::ReadAllText($filePath) -eq "첫째`n둘째" -and [Convert]::ToHexString([IO.File]::ReadAllBytes($filePath)[0..2]) -eq 'EFBBBF')
    Sync-TicketTestView $view
    $remove=Get-WtVisualChild $p.Chips.Children[0] ([Windows.Controls.Button])
    Assert-TicketHit $view $remove '붙임 칩 닫기'
    Invoke-TicketClick $remove
    Assert-WtTest '정상 칩 닫기 · removed로 이동' (![IO.File]::Exists($filePath) -and [IO.File]::Exists((Join-Path (Get-WtTicketPath $ticket) removed $file)))
    $sourceFile=Join-Path $test.App '확인.txt'
    [IO.File]::WriteAllText($sourceFile,'첨부 원본')
    $spy.Picked=$sourceFile
    Invoke-TicketClick $p.Attach
    $drop=[Windows.DataObject]::new()
    $drop.SetData([Windows.DataFormats]::FileDrop,[string[]]@($sourceFile))
    $dropArgs=[Windows.DragEventArgs].GetConstructors('Instance,NonPublic,Public') |
        Where-Object { $_.GetParameters().Count -eq 5 } | Select-Object -First 1
    foreach ($step in 'PreviewDragOverEvent','PreviewDragLeaveEvent','PreviewDropEvent') {
        $drag=$dropArgs.Invoke(@($drop,[Windows.DragDropKeyStates]::None,[Windows.DragDropEffects]::Copy,$p.Root,[Windows.Point]::new(0,0)))
        $drag.RoutedEvent=[Windows.DragDrop]::$step
        $p.Root.RaiseEvent($drag)
        if ($step -eq 'PreviewDragOverEvent') { Assert-WtTest '끌어 올리면 입력 상자가 놓을 자리를 알린다' ($drag.Handled -and $p.Hint.Text -ceq '여기에 놓으면 붙습니다' -and $p.Composer.Tag -ceq 'drop') }
    }
    Assert-WtTest '파일 놓기 · 등록한 드롭 처리기' ($drag.Handled -and $p.Hint.Text -ceq '기록 추가' -and !$p.Composer.Tag)
    $bitmap=[Windows.Media.Imaging.BitmapSource]::Create(1,1,96,96,[Windows.Media.PixelFormats]::Bgra32,$null,[byte[]](0,0,0,255),4)
    $clip=[Windows.DataObject]::new()
    $clip.SetData([Windows.DataFormats]::Bitmap,$bitmap)
    $spy.Payload=Get-WtClipboardPayload $clip
    [void](& $addon.PageKey V Control)
    $png=[Windows.DataObject]::new()
    $png.SetData('PNG',[IO.MemoryStream]::new($spy.Payload.Bytes))
    Assert-WtTest '비트맵과 PNG 스트림 판별' ($spy.Payload.Kind -eq 'image' -and (Get-WtClipboardPayload $png).Kind -eq 'image')
    $png.SetData('PNG',[byte[]](1,2,3))
    Assert-WtTest '손상된 PNG는 지원하지 않는 자료로 처리' ((Get-WtClipboardPayload $png).Kind -eq 'other')
    $png.SetData([Windows.DataFormats]::Bitmap,$bitmap)
    Assert-WtTest '손상된 PNG와 함께 온 비트맵 사용' ((Get-WtClipboardPayload $png).Kind -eq 'image')
    $clip.SetData([Windows.DataFormats]::UnicodeText,'셀')
    Assert-WtTest '비트맵과 함께 들어온 셀은 글 우선' ((Get-WtClipboardPayload $clip).Kind -eq 'text')
    $clip.SetData([Windows.DataFormats]::FileDrop,[string[]]@($sourceFile))
    $spy.Payload=Get-WtClipboardPayload $clip
    [void](& $addon.PageKey V Control)
    Assert-WtTest '파일 우선 · 빈 자료' ($spy.Payload.Kind -eq 'files' -and (Get-WtClipboardPayload -Data $null).Kind -eq 'empty')
    $asked=$spy.Asked
    Invoke-TicketClick $p.Back
    Open-WtTicketPage $ticket
    $p=Get-TicketTestDetail
    Wait-TicketChips $p
    $sources[0].RootVisual=$null
    $sources[0].RootVisual=$view
    & $addon.Refresh $view
    Assert-WtTest '페이지와 탭 왕복 · 적던 글, 사본 3개와 그림, 긴 글 유지' ($p.Draft.Chips.Count -eq 5 -and
        @($p.Draft.Chips | Where-Object State -ne 'ready').Count -eq 0 -and $p.Chips.Children.Count -eq 5 -and
        $p.Input.Text -eq '확앞인앞' -and $spy.Asked -eq $asked -and $p.Draft.Chips.Name -match '^그림 .*\.png$')
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Assert-WtTest '첨부와 글 저장 뒤 입력 상자 비움' (!$p.Input.Text -and !$p.Drafts.ContainsKey($ticket) -and $p.Records.Items.Count -eq 1 -and $p.NoRecords.Visibility -eq 'Collapsed')

    # 메일을 붙이면 제목이 기록 글로 먼저 들어가 골라져 있다
    $spy.Payload=@{Kind='file'; Name='승인 요청.msg'; Bytes=[byte[]](1..20); Text='승인 요청'}
    [void](& $addon.PageKey V Control)
    Wait-TicketChips $p
    Assert-WtTest '메일 · 제목이 기록 글로 들어가 골라진다' ($p.Input.Text -ceq '승인 요청' -and $p.Input.SelectedText -ceq '승인 요청' -and $p.Draft.Chips[0].Name -like '승인 요청*.msg')
    [void](Send-TicketTestKey $p.Input Return -Preview)
    Wait-WtTestWrites
    # 기록 시각은 초까지다. 앞 기록과 같은 초면 시각을 고쳤다 되돌린 뒤의 차례를 정할 수 없어 다음 초까지 기다린다
    $second=Get-WtStamp; while ((Get-WtStamp) -ceq $second) { Start-Sleep -Milliseconds 20 }
    $p.Input.Text='기록 한 줄'
    $sw=[Diagnostics.Stopwatch]::StartNew()
    [void](Send-TicketTestKey $p.Input Return -Preview)
    $sw.Stop()
    Assert-WtTest "기록 한 줄 추가 · $($sw.Elapsed.TotalMilliseconds.ToString('0.0'))ms" ($p.Records.Items.Count -eq 3 -and $sw.Elapsed.TotalMilliseconds -le 60)
    Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 0
    Assert-WtTest '기록은 보이는 행만 만들며 픽셀 단위로 스크롤한다' (
        $r.Record.id -ceq $p.Records.Items[0].Record.id -and $p.Records.ItemTemplate -and
        [Windows.Controls.VirtualizingPanel]::GetIsVirtualizing($p.Records) -and
        [Windows.Controls.VirtualizingPanel]::GetScrollUnit($p.Records) -eq 'Pixel' -and
        [Windows.Controls.VirtualizingPanel]::GetVirtualizationMode($p.Records) -eq 'Standard')
    Assert-WtTest '기록 줄 · 날짜는 바뀌는 줄에만, 첨부 개수, 첨부가 없으면 표시 없음' ($r.Day.Text -ceq (Format-WtTicketDate ([datetime]::Today.ToString('yyyy-MM-dd'))) -and
        !(Get-TicketTestRecord $p 1).Day.Text -and $r.TagButton.Content -ceq '첨부 5' -and (Get-TicketTestRecord $p 2).TagButton.Visibility -eq 'Collapsed')

    # 편집과 복사
    Assert-WtTest '기록 메뉴 · 편집, 시각, 복사, 삭제' ((@($p.RecordMenu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] }).Header -join ',') -ceq '편집,시각 고치기,복사,삭제')
    $p.MenuRow=$r
    Invoke-TicketMenu $p.RecordMenu.Items[0]
    $p.Editor.Text='취소할 글'
    $spy.Focus=$p.Editor
    Assert-WtTest '인라인 편집 중 단축키는 글 칸에 양보' (!(& $addon.PageKey V Control) -and !(& $addon.PageKey Escape None))
    [void](Send-TicketTestKey $p.Editor Escape -Preview)
    Assert-WtTest '인라인 Esc · 원래 기록 유지' (!$p.Editor -and $r.Record.text -eq '확앞인앞')
    Invoke-TicketMenu $p.RecordMenu.Items[0]
    $p.Editor.Text=('가'*2001)
    [void](Send-TicketTestKey $p.Editor Return -Preview)
    Assert-WtTest '기록 편집 오류 · 입력과 이유 유지' ([Windows.Controls.Validation]::GetHasError($p.Editor) -and $p.NoticeText.Text -like '*2000자*')
    $p.Editor.Text='고친 기록'
    [void](Send-TicketTestKey $p.Editor Return -Preview)
    $spy.Focus=$null
    Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 0; $p.MenuRow=$r
    Invoke-TicketMenu $p.RecordMenu.Items[2]
    Assert-WtTest '인라인 Enter · 복사' (!$p.Editor -and $spy.Copied -eq '고친 기록' -and $r.Text.Text -eq $spy.Copied)

    # 시각 고치기: 저장하면 시각 순으로 다시 놓이고 처음 시각이 남는다
    $last=Get-TicketTestRecord $p 2; $id=$last.Record.id; $first=$last.Record.at
    Assert-TicketHit $view $last.Time '기록 시각'
    Invoke-TicketClick $last.Time
    $t=$p.TimeUi
    Assert-WtTest '시각을 누르면 날짜와 시각 칸' ($p.TimeFly.IsOpen -and [object]::ReferenceEquals($p.TimeFly.Popup.PlacementTarget,$last.Time) -and $t.Date.Text -ceq ([string]$first).Substring(0,10) -and $t.Time.Text -ceq ([string]$first).Substring(11,5) -and $t.Note.Text -like '처음 적은 시각*도 남습니다.')
    $timeView=Mount-TicketTestFly $p.TimeFly 324 90
    foreach ($key in 'Date','Time','Save','Calendar') { Assert-TicketHit $timeView $t[$key] "시각 고치기 $key" }
    foreach ($case in @('Date','어제','날짜는 *'),@('Time','99:99','*'),@('Date',[datetime]::Today.AddDays(2).ToString('yyyy-MM-dd'),'앞으로의 시각은 넣을 수 없습니다.')) {
        $keep=$t[$case[0]].Text; $t[$case[0]].Text=$case[1]
        Invoke-TicketClick $t.Save
        Assert-WtTest "시각 고치기 거부 · $($case[1])" ($p.TimeFly.IsOpen -and $t.Note.Text -like $case[2] -and $t.Note.Text -notlike '처음 적은*' -and $p.Detail.Items[2].at -ceq $first)
        $t[$case[0]].Text=$keep
    }
    $t.Date.Text='2026-12-01'; $t.Time.Text='930'
    [void](Send-TicketTestKey $t.Time Return)
    Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 0
    Assert-WtTest '시각 저장 · 맨 위로 다시 놓이고 날짜가 나뉜다' (!$p.TimeFly.IsOpen -and $r.Record.id -ceq $id -and $r.Record.at -like '2026-12-01T09:30*' -and $r.Record.entered -ceq $first -and
        $r.Day.Text -ceq (Format-WtTicketDate '2026-12-01') -and (Get-TicketTestRecord $p 1).Day.Text -and $r.Time.ToolTip -like '*처음 적은 시각*' -and $p.Records.SelectedItem.Record.id -ceq $id -and $p.NoticeText.Text -ceq '기록 시각을 고쳤습니다.')
    Invoke-TicketClick $p.Undo
    Sync-TicketTestView $view
    Assert-WtTest '시각 고치기 실행 취소 · 처음 자리와 시각' ($p.Records.Items[2].Record.id -ceq $id -and $p.Records.Items[2].Record.at -ceq $first -and !$p.Records.Items[2].Record.entered)

    # 첨부: 줄 아래에 펼쳐 이름은 열기, ×와 Delete는 그것만 빼기
    $r=Get-TicketTestRecord $p 0
    Assert-TicketHit $view $r.TagButton '첨부 꼬리표'
    Invoke-TicketClick $r.TagButton
    Assert-WtTest '첨부 펼침 · 파일마다 한 줄' ($p.FileFly.IsOpen -and $p.FileRows.Count -eq 5 -and $p.FileFly.Panel.Width -eq 400 -and [object]::ReferenceEquals($p.FileFly.Popup.PlacementTarget,$r.TagButton))
    $fileView=Mount-TicketTestFly $p.FileFly 400 230
    Assert-TicketHit $fileView $p.FileRows[0].Open '첨부 열기'
    Assert-TicketHit $fileView $p.FileRows[0].Remove '첨부 하나 삭제'
    $name=$p.FileRows[0].Name; $path=Get-WtTicketPath $ticket $name
    Invoke-TicketClick $p.FileRows[0].Open
    Assert-WtTest '첨부 이름 · 파일 열기' ($spy.Path -eq $path -and $spy.NotFound -eq '파일이 없습니다.' -and !$p.FileFly.IsOpen)
    Invoke-TicketClick $r.TagButton
    Invoke-TicketClick $p.FileRows[0].Remove
    Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 0
    Assert-WtTest '첨부 하나만 삭제 · 나머지와 글은 그대로, 파일은 removed에 남는다' ($r.TagButton.Content -ceq '첨부 4' -and $r.Record.text -ceq '고친 기록' -and $name -notin $r.Record.files.name -and
        ![IO.File]::Exists($path) -and [IO.File]::Exists((Join-Path (Get-WtTicketPath $ticket) removed $name)) -and $p.NoticeText.Text -ceq "「$name」 첨부를 삭제했습니다.")
    Invoke-TicketClick $p.Undo
    Sync-TicketTestView $view
    Assert-WtTest '첨부 삭제 실행 취소' ((Get-TicketTestRecord $p 0).TagButton.Content -ceq '첨부 5' -and [IO.File]::Exists($path) -and $p.Notice.Visibility -eq 'Collapsed')
    $p.Records.SelectedItem=$p.Records.Items[1]
    [void](Send-TicketTestKey (Get-TicketTestRecord $p 1).Item Return)
    Assert-WtTest 'Enter로 첨부 펼침 · 포커스 첫 파일' ($p.FileFly.IsOpen -and $p.FileRows.Count -eq 1 -and [object]::ReferenceEquals($p.FileFly.First,$p.FileRows[0].Open))
    Assert-WtTest 'Delete로 그 첨부 빼기' ((Send-TicketTestKey $p.FileRows[0].Open Delete) -and !$p.Detail.Items[1].files.Count)
    Invoke-TicketClick $p.Undo
    # 글 없이 첨부뿐인 기록은 마지막 첨부와 함께 빠지고 함께 돌아온다
    $only=Join-Path $test.App '첨부만.txt'; [IO.File]::WriteAllText($only,'첨부만')
    $spy.Payload=@{Kind='files'; Paths=@($only)}
    [void](& $addon.PageKey V Control); Wait-TicketChips $p; $p.Input.Clear()
    [void](Send-TicketTestKey $p.Input Return -Preview); Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 3
    Assert-WtTest '첨부뿐인 기록 · 파일 이름이 글 자리에' ($r.Text.Text -ceq '첨부만.txt')
    Invoke-TicketClick $r.TagButton; Invoke-TicketClick $p.FileRows[0].Remove
    Assert-WtTest '마지막 첨부를 빼면 기록도 빠진다' ($p.Records.Items.Count -eq 3 -and $p.NoticeText.Text -ceq '기록을 삭제했습니다.')
    Invoke-TicketClick $p.Undo
    Assert-WtTest '기록과 첨부가 함께 돌아온다' ($p.Records.Items.Count -eq 4 -and [IO.File]::Exists((Get-WtTicketPath $ticket '첨부만.txt')))

    # 기록 삭제
    Sync-TicketTestView $view
    $r=Get-TicketTestRecord $p 0; $p.MenuRow=$r; $path=Get-WtTicketPath $ticket $r.Record.files[0].name
    Invoke-TicketMenu $p.RecordMenu.Items[4]
    Assert-WtTest '기록 삭제와 10초 알림' ($p.Records.Items.Count -eq 3 -and $p.Timer.IsEnabled -and $p.Timer.Interval.TotalSeconds -eq 10 -and
        $p.NoticeText.Text -eq '기록을 삭제했습니다.' -and ![IO.File]::Exists($path))
    Invoke-TicketClick $p.Undo
    Assert-WtTest '실행 취소 · 원래 위치의 줄과 파일 복원' ($p.Records.Items[0].Record.id -eq $r.Record.id -and [IO.File]::Exists($path))
    Invoke-TicketClick $p.Folder
    Assert-WtTest '첨부 폴더 열기' ($spy.Path -eq (Get-WtTicketPath $ticket))
}

# ---- 5. 편집 · 삭제 · 읽기 실패
function Test-TicketDetailEdit {
    $p=Get-TicketTestDetail
    $ed=New-WtTicketEditor $data edit $data.Rows[$ticket]
    Assert-WtTest '편집 창 · 템플릿은 못 바꾸고 뺀 항목과 체크 시각은 그대로 보인다' (!$ed.Fields.Template.IsEnabled -and $ed.Free.class1.SelectedValue -eq 'a' -and $ed.Free.class3.SelectedValue -eq 'x1' -and $ed.Lines.Count -eq 3 -and $ed.Lines[0].At)
    $ed.Free.class1.SelectedValue='b'
    $ed=Use-TicketTestEditor { Invoke-TicketClick $p.Edit } { param($e) $e.Fields.Title.Text='편집한 제목'; $e.Lines[1].Note='회신 양식'; $e.LineEditor.Add.Text='더한 줄'; $e.Fields.Due.Text=''; Invoke-TicketClick $e.Save }
    Assert-WtTest '편집 저장 · 제목 · 정보 · 체크 즉시 갱신, 체크 시각 유지' ($p.Title.Text -ceq '편집한 제목' -and @(Get-WtTestTexts $p.Info) -notcontains '마감일' -and $p.CheckRows.Count -eq 4 -and
        $p.CheckRows[0].Time.Text -and $p.CheckRows[1].HasNote -and $p.CheckCount.Text -ceq '1/4')
    $ed=Use-TicketTestEditor { Invoke-TicketClick $p.Edit } { param($e) Invoke-TicketClick $e.Remove }
    Assert-WtTest '창에서 티켓 삭제 · 목록과 실행 취소' ($data.Rows[$ticket].deleted -and (Get-TicketTestPage) -ceq 'list' -and $ui.NoticeTimer.IsEnabled -and $ui.NoticeTimer.Interval.TotalSeconds -eq 10 -and
        $ui.NoticeText.Text -ceq "$ticket 티켓을 삭제했습니다." -and $ui.NoticeUndo.Visibility -eq 'Visible')
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '티켓 삭제 실행 취소 · 목록 선택과 편집된 제목' (!$data.Rows[$ticket].deleted -and $list.SelectedItem.id -eq $ticket -and $list.SelectedItem.title -eq '편집한 제목' -and $ui.Notice.Visibility -eq 'Collapsed')

    Wait-WtTestWrites
    $brokenPath=Get-WtStorePath 'tickets/000007'
    $saved=[IO.File]::ReadAllText($brokenPath)
    [IO.File]::WriteAllText($brokenPath,'{')
    Open-WtTicketPage '000007'
    $failed=Get-TicketTestDetail
    $retry=Get-WtVisualChild $failed.Failure ([Windows.Controls.Button])
    Sync-TicketTestView $view
    $retry=Get-WtVisualChild $failed.Failure ([Windows.Controls.Button])
    Assert-WtTest '상세 읽기 실패 · 이유와 다시 시도만' ($retry.Content -eq '다시 시도' -and $failed.Body.Visibility -eq 'Collapsed' -and !$failed.Root.AllowDrop -and !$failed.Reply.IsEnabled -and (& $addon.PageKey E None) -and !$spy.Editor.Item.id.Equals('000007'))
    [IO.File]::WriteAllText($brokenPath,$saved)
    Invoke-TicketClick $retry
    $p=Get-TicketTestDetail
    Assert-WtTest '상세 다시 시도 · 기록 입력 복구' ($p.Detail.State -eq 'ok' -and $p.Body.Visibility -eq 'Visible' -and !$p.Failure -and $p.Root.AllowDrop)
    [void](& $addon.PageKey Left Alt)
    Assert-TicketEscapeToList detail { Open-WtTicketPage $ticket }
}

# ---- 6. 템플릿 목록과 기본 템플릿 안내
function Test-TicketTemplates {
    Assert-TicketEscapeToList templates { Invoke-TicketClick $ui.Templates }
    Invoke-TicketClick $ui.Templates
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    Sync-TicketTestView $view
    foreach ($key in 'Back','Add') { Assert-TicketHit $view $page[$key] "템플릿 목록 $key" }
    $cells=$page.List.Items[0].Content.Children
    Assert-WtTest '템플릿 표 · 쓰는 컬럼만, 이름순, 체크 수, 응답 폼' (($page.Headers.Children.Text -join ',') -ceq '이름,대상,종류,상세,체크,응답 폼' -and
        ($page.List.Items.Tag.id -join ',') -ceq 't1,t2' -and ($cells.Text -join ',') -ceq '기본,A,요청,계정,2줄,' -and $page.List.SelectedIndex -eq 0 -and $page.Headers.ColumnDefinitions[0].Width.IsStar)
    $texts=@(Get-WtTestTexts $page.Offer)
    Assert-WtTest '쓰던 사람에게 기본 템플릿 안내 한 줄' ($page.Offer.Visibility -eq 'Visible' -and '기본 템플릿 12개를 넣을 수 있습니다.' -in $texts)
    $put=$page.Offer.Children[1]; Assert-TicketHit $view $put '기본 템플릿 넣기'
    Invoke-TicketClick $put
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    Assert-WtTest '넣기 · 템플릿 12개와 응답 폼, 안내는 사라진다' ($page.List.Items.Count -eq 14 -and $page.Offer.Visibility -eq 'Collapsed' -and $ui.NoticeText.Text -like '템플릿 12개와 응답 폼 *개를 넣었습니다.')
    Invoke-TicketClick $ui.NoticeUndo
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    Assert-WtTest '넣기 실행 취소' ($page.List.Items.Count -eq 2 -and $page.Offer.Visibility -eq 'Visible')
    Invoke-TicketClick $page.Offer.Children[2]
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    Assert-WtTest '닫기 · 다시 묻지 않는다' ($page.Offer.Visibility -eq 'Collapsed' -and $page.List.Items.Count -eq 2 -and $data.Starter)

    # 새 템플릿
    $script:reply1=(Set-WtTicketReply $data add -Name '완료 안내' -Body "제목: [처리 완료] {제목}`n`n안녕하세요, {요청자}님.`n`n| 대상 | {서버} |`n| 조치 | {조치 내용} |`n`n1. 확인`n2. {조치 내용}`n`n감사합니다.").Value.id
    $ed=New-WtTicketEditor $data template
    $labels=@(foreach ($cell in $ed.Grid.Children) { $cell.Children[0].Text })
    Assert-WtTest '템플릿 창 · 이름, 응답 폼, 자유 컬럼' (($labels -join ',') -ceq '이름 (필수),응답 폼,대상,종류,상세' -and ($ed.Fields.Reply.Items.Content -join ',') -ceq '없음,완료 안내')
    [void](Save-WtTicketEditor $ed)
    Assert-WtTest '빈 이름 거부' ($ed.ErrorText.Text -ceq '이름을 입력하세요.' -and [Windows.Controls.Validation]::GetHasError($ed.Fields.Title))
    $ed.Fields.Title.Text=' 기본 '
    [void](Save-WtTicketEditor $ed)
    Assert-WtTest '겹치는 템플릿 이름 거부' ($ed.ErrorText.Text -like '*같은 이름*' -and !$ed.Done)
    $ed.Fields.Title.Text='줄 많은 양식'
    foreach ($i in 1..51) { $ed.LineEditor.Add.Text="줄 $i"; [void](Add-WtLineText $ed.LineEditor) }
    [void](Save-WtTicketEditor $ed)
    Assert-WtTest '체크 줄 50개를 넘으면 이유를 보이고 저장하지 않는다' ($ed.ErrorText.Text -like '*50개까지*' -and !$ed.Done)
    [void](Use-TicketTestEditor { [void](& $addon.PageKey N Control) } { param($e)
        $e.Fields.Title.Text='검사 양식'; $e.Fields.Reply.SelectedValue=$script:reply1; $e.Free.class2.SelectedValue='x'; $e.Free.class3.SelectedValue='x1'
        $e.LineEditor.Add.Text='접속 확인'; [void](Add-WtLineText $e.LineEditor); $e.Lines[0].Note="1. 로그오프`n2. 다시 로그인"
        $e.LineEditor.Add.Text='남은 글'; [void](Save-WtTicketEditor $e)
    })
    $script:made=Get-WtTicketTemplates $data | Where-Object name -CEQ '검사 양식'
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    Assert-WtTest '템플릿 저장 · 참고와 치던 줄, 응답 폼, 목록 즉시 갱신' (($made.checks -join ',') -ceq '접속 확인,남은 글' -and (Get-WtTicketTemplateChecks $made)[0].note -like '1. 로그오프*' -and $made.reply -ceq $reply1 -and
        ($page.List.Items | Where-Object { $_.Tag.id -ceq $made.id }).Content.Children[-1].Text -ceq '완료 안내')

    # 줄을 누르면 편집 창
    Sync-TicketTestView $view
    $item=$page.List.Items | Where-Object { $_.Tag.id -ceq $made.id }
    $ed=Use-TicketTestEditor { Send-TicketTestMouse $item.Content.Children[0] $item.Content.Children[0] } { param($e) $e.Fields.Title.Text='고친 양식'; Invoke-TicketClick $e.Save }
    Assert-WtTest '줄 한 번 눌러 편집' ($ed.Mode -eq 'template' -and $ed.Lines[0].Note -like '1. 로그오프*' -and '고친 양식' -in (Get-WtTicketTemplates $data).name)
    $page=& (Get-Module TicketSetup) { $script:templatePage }
    $page.List.SelectedItem=$page.List.Items | Where-Object { $_.Tag.id -ceq 't2' }
    $ed=Use-TicketTestEditor { [void](Send-TicketTestKey $page.List Return) } { param($e) Invoke-TicketClick $e.Remove }
    Assert-WtTest 'Enter로 열고 삭제 · 묻지 않고 되돌릴 수 있다' ($ed.Item.id -ceq 't2' -and 't2' -notin (Get-WtTicketTemplates $data).id -and $ui.NoticeText.Text -ceq '「추가」 템플릿을 삭제했습니다.' -and (Get-TicketTestPage) -ceq 'templates')
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '템플릿 삭제 실행 취소' ('t2' -in (Get-WtTicketTemplates $data).id -and (Get-TicketTestPage) -ceq 'templates')
    [void](& $addon.PageKey Escape None)
}

# ---- 7. 설정 → 기능 → 티켓: 컬럼 표 · 컬럼 창 · 마감일 색 · 임박 기준
function Test-TicketSettings {
    $setup=Get-Module TicketSetup
    $rows=@(Get-WtAddonSettingRows -AddonId tickets)
    Assert-WtTest '설정 묶음 · 컬럼 표와 추가, 마감일 색, 임박 기준' ($rows.Count -eq 3 -and $rows[0].Group -ceq '컬럼' -and $rows[0].Action.Text -ceq '컬럼 추가' -and ($rows[1..2].Label -join ',') -ceq '마감일 색,마감 임박 기준')
    $su=& $setup { $script:setupUi }
    $hold=New-WtStack; $hold.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $hold.Resources.MergedDictionaries.Add((Get-WtStyleDictionary)); $hold.Resources.MergedDictionaries.Add((Get-WtStyleDictionary Table))
    [void]$hold.Children.Add($su.Table); [void]$hold.Children.Add($su.TintSlot); [void]$hold.Children.Add($rows[2].Control)
    Mount-TicketTestView $hold 700 700
    Assert-WtTest '컬럼 표 · 순서, 기본 표시, 선택 항목' (($su.Rows.Keys -join ',') -ceq 'class1,class2,class3,requester,status,created,edited,due,done' -and $su.Rows.status.Check.IsChecked -and !$su.Rows.due.Check.IsChecked -and
        'B' -in @(Get-WtTestTexts $su.Rows.class1.Row) -and '종류별 3개' -in @(Get-WtTestTexts $su.Rows.class3.Row))
    Assert-TicketHit $hold $su.Rows.class1.Grip '컬럼 순서 손잡이'
    Assert-TicketHit $hold $su.Rows.class1.Check '컬럼 기본 표시'
    Invoke-TicketClick $su.Rows.due.Check
    Assert-WtTest '기본 표시 · 목록에 바로' ('due' -in $data.Preferences.Columns.shown -and 'due' -in $ui.VisibleColumns.Key -and $spy.Editor -and !$spy.Column)
    $spy.Modifiers='Alt'
    [void](Send-TicketTestKey $su.Rows.requester.Row Up -Preview)
    $spy.Modifiers='None'
    Assert-WtTest 'Alt+위로 컬럼 순서 바꾸기 · 목록 순서도' (($data.Preferences.Columns.order[0..3] -join ',') -ceq 'class1,class2,requester,class3' -and ($su.Rows.Keys -join ',') -like 'class1,class2,requester,class3*')
    $hold.UpdateLayout()
    & $setup { param($y)
        $script:setupUi.Drag=@{Key='requester'; To=-1}; Update-WtTicketColumnDrag $y
        $script:dropShown=[bool]$script:setupUi.DropLine; Complete-WtTicketColumnDrag
    } ($su.Rows.class1.Row.TranslatePoint([Windows.Point]::new(0,0),$su.Table).Y+2)
    Assert-WtTest '끌어서 맨 위로 · 끄는 동안 놓을 자리 선' ((& $setup { $script:dropShown }) -and $data.Preferences.Columns.order[0] -ceq 'requester' -and !$su.DropLine)
    & $setup { Move-WtTicketColumnTo 'requester' 3 }

    # 컬럼 창
    $top=New-WtTicketColumnDialogForTest 'class1'
    Assert-WtTest '상위 없는 컬럼 창 · 선택 항목만' ($top.Name.Text -ceq '대상' -and $top.Panes.Children.Count -eq 1 -and ($top.LineEditor.Lines.Text -join ',') -ceq 'B' -and $top.Remove)
    $d=New-WtTicketColumnDialogForTest 'class3'
    $body=Mount-TicketTestDialog $d 640
    Assert-WtTest '하위 컬럼 창 · 왼쪽 상위 항목과 개수, 오른쪽 그 아래 항목' ($d.ParentBox.SelectedValue -ceq 'class2' -and (@(Get-WtTestTexts $d.Panes.Children[0]) -join ',') -ceq '종류,2,요청,1,작업' -and ($d.LineEditor.Lines.Text -join ',') -ceq '계정,권한')
    foreach ($key in 'Name','ParentBox','Save','Cancel','Remove') { Assert-TicketHit $body $d[$key] "컬럼 창 $key" }
    $d.LineEditor.Add.Text='계정'; [void](Add-WtLineText $d.LineEditor)
    Assert-WtTest '같은 상위 아래 같은 이름 거부' ($d.ErrorText.Text -ceq '같은 이름의 항목이 있습니다.' -and $d.LineEditor.Lines.Count -eq 2)
    $d.LineEditor.Add.Text='백업'; [void](Add-WtLineText $d.LineEditor)
    Assert-WtTest '항목 추가 · 왼쪽 개수' ($d.ErrorText.Visibility -eq 'Collapsed' -and '3' -in @(Get-WtTestTexts $d.ParentRows.x))
    $line=$d.LineEditor.Lines[1]
    & $setup { param($dialog,$item) [void](Move-WtTicketColumnItem $dialog $item 'y') } $d $line
    Assert-WtTest '항목을 다른 상위로 옮기기' (($d.LineEditor.Lines.Text -join ',') -ceq '계정,백업' -and '2' -in @(Get-WtTestTexts $d.ParentRows.y))
    Invoke-TicketClick $d.ParentRows.y
    Assert-WtTest '왼쪽을 누르면 그 상위의 항목' ($d.Now -ceq 'y' -and ($d.LineEditor.Lines.Text -join ',') -ceq '점검,권한')
    $spy.Modifiers='Alt'
    [void](Send-TicketTestKey $d.LineEditor.Rows.Children[0].Tag.Text Up -Preview)
    $spy.Modifiers='None'
    Assert-WtTest '맨 위에서 Alt+위 · 앞 상위의 끝으로' ($d.Now -ceq 'x' -and ($d.LineEditor.Lines.Text -join ',') -ceq '계정,백업,점검')
    $d.Name.Text=' 대상 '
    [void](& $setup { param($dialog) Save-WtTicketColumnDialog $dialog } $d)
    Assert-WtTest '겹치는 컬럼 이름 거부 · 저장하지 않는다' (!$d.Done -and [Windows.Controls.Validation]::GetHasError($d.Name) -and ($data.Columns | Where-Object key -EQ class3).name -ceq '상세')
    $d.Name.Text='상세 분류'
    Assert-WtTest '컬럼 저장 · 설정 표와 목록 이름 즉시' ((& $setup { param($dialog) Save-WtTicketColumnDialog $dialog } $d) -and '상세 분류' -in @(Get-WtTestTexts $su.Table) -and $ui.SortButtons.class3.Tag.Caption.Text -ceq '상세 분류' -and
        ((Get-WtTicketClasses $data class3 -Parent x).name -join ',') -ceq '계정,백업,점검' -and ((Get-WtTicketClasses $data class3 -Parent y).name -join ',') -ceq '권한')
    $d=New-WtTicketColumnDialogForTest ''
    $d.Name.Text='장비'; $d.LineEditor.Add.Text='SRV'; $d.ParentBox.SelectedValue='class1'
    Assert-WtTest '상위를 정하면 왼쪽 목록이 생긴다' ($d.Panes.Children.Count -eq 2 -and $d.Now -ceq 'b')
    $d.LineEditor.Add.Text='SRV'
    Assert-WtTest '컬럼 추가 · 목록과 필터에 바로' ((& $setup { param($dialog) Save-WtTicketColumnDialog $dialog } $d) -and '장비' -in $ui.VisibleColumns.Name -and '장비' -in (& $module { Get-WtTicketFilterFields }).Name)
    $key=($data.Columns | Where-Object { $_.name -ceq '장비' }).key
    $d=New-WtTicketColumnDialogForTest $key
    Invoke-TicketClick $d.Remove
    Assert-WtTest '컬럼 삭제 · 묻지 않고 되돌리기' ('장비' -notin $ui.VisibleColumns.Name -and $spy.Setting -ceq '「장비」 컬럼을 삭제했습니다.')
    & $spy.SettingUndo.Do $spy.SettingUndo.Value
    Assert-WtTest '컬럼 삭제 실행 취소 · 자리와 항목' ('장비' -in $ui.VisibleColumns.Name -and (Get-WtTicketClasses $data $key).name -ceq 'SRV')
    [void](Set-WtTicketColumn $data remove $key); & $setup { Update-WtTicketColumnTable }

    # 마감일 색
    Assert-WtTest '마감일 색 견본 셋 · 이름은 기준을 따른다' ((@(Get-WtTestTexts $su.Tints | Where-Object { $_ -match '[가-힣]' }) -join ',') -ceq '지남,오늘,3일 안')
    Invoke-TicketClick $su.TintButtons.soon.Button
    $tintView=Mount-TicketTestFly $su.Fly 246 140
    Assert-WtTest '색 고르기 · 견본 일곱, 지금 색 표시' ($su.Swatches.Children.Count -eq 7 -and ($su.Swatches.Children.ToolTip -join ',') -ceq '살구,분홍,노랑,연두,하늘,보라,회색' -and @($su.Swatches.Children | Where-Object { $_.Style -eq $tintView.FindResource('Setting.Swatch.On') }).Count -eq 1) "$($su.Swatches.Children.ToolTip -join ',') $(@($su.Swatches.Children | Where-Object { $_.Style -eq $tintView.FindResource('Setting.Swatch.On') }).Count)"
    Assert-TicketHit $tintView $su.Swatches.Children[6] '마지막 색 견본'
    foreach ($key in 'Hex','TintApply','TintNone') { Assert-TicketHit $tintView $su[$key] "색 $key" }
    $su.Hex.Text='파랑'; Invoke-TicketClick $su.TintApply
    Assert-WtTest '색을 잘못 쓰면 이유' ([Windows.Controls.Validation]::GetHasError($su.Hex) -and $su.Fly.IsOpen)
    $su.Hex.Text='FF8800'; Invoke-TicketClick $su.TintApply
    Assert-WtTest '진한 색은 은은하게 바꿔 저장 · 견본도' ($data.Preferences.Due.soon -ceq (Resolve-WtTicketDueColor '#FF8800') -and [object]::ReferenceEquals($su.TintButtons.soon.Box.Background,(Get-WtColorBrush $data.Preferences.Due.soon)) -and !$su.Fly.IsOpen)
    Invoke-TicketClick $su.TintButtons.soon.Button; Invoke-TicketClick $su.TintNone
    Assert-WtTest '색 없음' ($data.Preferences.Due.soon -ceq '' -and !$su.TintButtons.soon.Box.Background)
    Invoke-TicketClick $su.TintButtons.soon.Button; Invoke-TicketClick $su.Swatches.Children[3]
    $colors=Get-WtThemeColors; $faint=[Collections.Generic.List[string]]::new()
    foreach ($swatch in $su.Swatches.Children) { if ((Get-WtContrast $swatch.Tag $colors['Text.Secondary']) -lt 5.5) { $faint.Add($swatch.ToolTip) } }
    Assert-WtTest '색 견본 위의 글자 대비 5.5:1 이상' (!$faint.Count) ($faint -join ',')

    # 임박 기준
    foreach ($bad in '0','31','a') { $su.Days.Text=$bad; Assert-WtTest "임박 기준 $bad 거부" ([Windows.Controls.Validation]::GetHasError($su.Days) -and $data.Preferences.Due.days -eq 3) }
    $su.Days.Text='1'
    Assert-WtTest '임박 기준 · 견본 이름과 목록 색에 바로' ($data.Preferences.Due.days -eq 1 -and $su.TintButtons.soon.Label.Text -ceq '1일 안' -and
        (& $module { Get-WtTicketFilterFields })[-1].Groups[0].Items[2].Name -ceq '1일 안')
    $su.Days.Text='3'
    Set-WtTicketPreferences $data -Columns @{order=$data.Preferences.Columns.order; shown=@($data.Preferences.Columns.shown | Where-Object { $_ -cne 'due' })} | Out-Null
}
function New-WtTicketColumnDialogForTest([string]$Key) { & (Get-Module TicketSetup) { param($k) New-WtTicketColumnDialog $k } $Key }

# ---- 8. 응답 폼
function Get-ReplyRuns($Inlines) { -join @(foreach ($run in $Inlines) { $run -is [Windows.Documents.LineBreak] ? "`n" : $run.Text }) }
function Test-TicketReply {
    $replyModule=Get-Module TicketReply
    [void](Set-WtTicketReply $data add -Name '짧은 안내' -Body '안내드립니다.')
    Assert-TicketEscapeToList reply { Invoke-TicketClick $ui.Replies }
    $id=(New-WtTicket $data @{title='권한 요청'; requester='홍길동'} $made.id).Value.id
    & $module { Update-WtTicketList }
    Open-WtTicketPage $id
    Invoke-TicketClick (Get-TicketTestDetail).Reply
    $r=& $replyModule { $script:reply }
    $draw={ & $replyModule { Complete-WtTicketReplyOutput }; Sync-TicketTestView $view }   # 치는 손이 멈춘 뒤의 그리기를 바로 부른다
    & $draw
    Assert-WtTest '티켓에서 열기: 템플릿이 정한 폼, 티켓 값 자동 채움' ((Get-TicketTestPage) -ceq 'reply' -and $r.FormId -ceq $reply1 -and ($r.Cells.Keys -join ',') -ceq '제목,요청자,서버,조치 내용' -and
        $r.Cells['요청자'].Box.Text -ceq '홍길동' -and $r.Cells['제목'].Box.Text -ceq '권한 요청' -and $r.Keep.IsEnabled)
    foreach ($key in 'Back','FormName','Keep','Copy','EditLink') { Assert-TicketHit $view $r[$key] "응답 폼 $key" }
    $subject=$r.Slots['subject:제목']
    Assert-TicketHit $view $subject.Copy '제목 복사'
    Assert-TicketHit $view $r.Cells['서버'].Box '값 칸'
    Assert-TicketHit $view $r.Cells['서버'].Skip '비워 두기'
    Assert-WtTest '빈 값 칸은 바탕으로 알린다' ($r.Cells['서버'].Box.Style -eq $view.FindResource('Reply.Gap') -and $r.Cells['요청자'].Box.Style -eq $view.FindResource('Reply.Value') -and $r.Cells['요청자'].Skip.Visibility -eq 'Collapsed')
    Assert-WtTest '앞 판의 폼에는 제목 줄만 있고 작업, 수신, 참조, 첨부, 대장은 보이지 않는다' ((@($r.Slots.Keys) -join ',') -ceq 'subject:제목' -and !$r.Ledgers.Children.Count)
    $mail={ & $draw; $doc=$r.Paper.Document; [Windows.Documents.TextRange]::new($doc.ContentStart,$doc.ContentEnd).Text }
    Assert-WtTest '미리보기: 제목 줄, 표, 번호, 빈 자리는 칸 이름' ((Get-ReplyRuns $subject.Text.Inlines) -ceq '[처리 완료] 권한 요청' -and (& $mail) -like '*안녕하세요, 홍길동님.*' -and (& $mail) -like '*조치 내용*' -and
        @($r.Paper.Document.Blocks | Where-Object { $_ -is [Windows.Documents.Table] }).Count -eq 1 -and @($r.Paper.Document.Blocks | Where-Object { $_ -is [Windows.Documents.List] })[0].ListItems.Count -eq 2)
    Copy-WtTicketReplyBody
    Assert-WtTest '빈 값이 있으면 복사하지 않고 첫 빈칸으로' ($r.GapText.Text -ceq '「서버」 값이 비어 있어 복사하지 않았습니다.' -and $r.GapText.Visibility -eq 'Visible' -and !$spy.Clip)
    Invoke-TicketClick $subject.Copy
    Assert-WtTest '빈칸은 그 값을 쓰는 줄만 막는다: 제목은 복사되고 체크로 남는다' ($spy.ClipText -ceq '[처리 완료] 권한 요청' -and $subject.Glyph.Text -ceq [string][char]0xE73E -and $subject.Copy.Style -eq $view.FindResource('Copy.Done') -and $r.GapText.Visibility -eq 'Collapsed')
    $r.Cells['서버'].Box.Text='SRV-01 | <b>'
    $r.Cells['조치 내용'].Box.Text="첫 줄`n둘째 줄"
    Assert-WtTest '글자마다 다시 그리지 않고 손이 멈추면 그린다' ($r.OutTimer.IsEnabled -and $r.OutTimer.Interval.TotalMilliseconds -le 200)
    Assert-WtTest '한 번 쓰면 같은 자리 모두: 값 안의 기호는 글자 그대로' ((& $mail) -like '*SRV-01 | <b>*' -and ([regex]::Matches((& $mail),'둘째 줄')).Count -eq 2 -and $r.GapText.Visibility -eq 'Collapsed' -and $r.Timer.IsEnabled)
    Assert-WtTest 'Enter는 다음 칸: Shift+Enter는 줄 바꾸기로 넘긴다' ((Send-TicketTestKey $r.Cells['서버'].Box Return -Preview) -and $(
        $spy.Modifiers='Shift'; $shift=Send-TicketTestKey $r.Cells['서버'].Box Return -Preview; $spy.Modifiers='None'; !$shift))
    [void](& $addon.PageKey Return Control)
    Assert-WtTest 'Ctrl+Enter로 본문 복사: 서식과 글, 단추에 체크' ($spy.Clip.GetDataPresent([Windows.DataFormats]::Html) -and $spy.Clip.GetData([Windows.DataFormats]::UnicodeText) -like '*SRV-01 | <b>*' -and $spy.Clip.GetData([Windows.DataFormats]::UnicodeText) -notlike '제목:*' -and
        $r.Copy.Content.Children[0].Text -ceq [string][char]0xE73E -and $ui.NoticeText.Text -ceq '본문을 복사했습니다.')
    $r.Cells['제목'].Box.Text='권한 요청 2'; & $draw
    Assert-WtTest '값을 고쳐 글이 달라지면 그 줄의 체크만 풀린다' ($subject.Glyph.Text -ceq [string][char]0xE8C8 -and $r.Copy.Content.Children[0].Text -ceq [string][char]0xE73E)
    $r.Cells['서버'].Box.Text=''
    Invoke-TicketClick $r.Cells['서버'].Skip
    Assert-WtTest '비워 두기: 빈 값으로 치지 않는다' ($r.Cells['서버'].Skip.Content -ceq '되돌리기' -and $r.Cells['서버'].Hint.Visibility -eq 'Visible' -and $r.Cells['서버'].Hint.Text -ceq '비워 둠' -and $r.Cells['서버'].Box.Style -eq $view.FindResource('Reply.Value') -and !$r.Made.Gaps.Count)
    [void](& $addon.PageKey Escape None)
    Assert-WtTest 'Esc로 티켓에 돌아가기 전에 저장' ((Get-TicketTestPage) -ceq 'detail' -and !$r.Timer.IsEnabled)
    [void](& $addon.PageKey R None)
    $r=& $replyModule { $script:reply }
    Assert-WtTest 'R로 다시 열기: 쓴 값과 비워 둔 자리가 그 티켓에 남는다' ($r.Cells['조치 내용'].Box.Text -like '첫 줄*' -and $r.Cells['서버'].Skip.Content -ceq '되돌리기' -and $r.Cells['서버'].Hint.Visibility -eq 'Visible')
    Invoke-TicketClick $r.Clear
    Assert-WtTest '값 비우기: 직접 쓴 값만 비우고 티켓의 값은 남는다' (!$r.Cells['조치 내용'].Box.Text -and $r.Cells['제목'].Box.Text -ceq '권한 요청' -and $r.Clear.Visibility -eq 'Collapsed' -and $ui.NoticeText.Text -ceq '쓴 값을 비웠습니다.')
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '값 비우기 실행 취소' ($r.Cells['조치 내용'].Box.Text -like '첫 줄*' -and $r.Cells['서버'].Skip.Content -ceq '되돌리기')

    # 본문 편집: 왼쪽만 바뀌고 오른쪽은 그대로 살아 있다
    Invoke-TicketClick $r.EditLink; Sync-TicketTestView $view
    Assert-WtTest '본문 편집: 왼쪽만 원문으로, 오른쪽 미리보기는 그대로' ($r.SourcePane.Visibility -eq 'Visible' -and $r.ValuePane.Visibility -eq 'Collapsed' -and $r.Source.Text -like '제목: *' -and $r.EditLink.Content -ceq '편집 끝내기' -and $r.Paper.IsEnabled -and $r.Paper.ActualHeight -gt 100 -and (& $mail) -like '*홍길동님*')
    foreach ($button in $r.ToolButtons) { Assert-TicketHit $view $button "원문 도구 $([Windows.Automation.AutomationProperties]::GetName($button))" }
    Assert-TicketHit $view $r.Source '원문 칸'
    Assert-WtTest '원문의 {값} 뒤에 옅은 바탕' ($r.Marks.Children.Count -eq [regex]::Matches($r.Source.Text,'\{[^}]+\}').Count) "$($r.Marks.Children.Count)개"
    $r.Source.Text=$r.Source.Text+"`r`n담당 {담당자}"
    Assert-WtTest '원문을 고치면 저장하기 전에도 오른쪽이 바로 바뀐다' ((& $mail) -like '*담당  담당자 *' -and $r.Timer.IsEnabled -and $r.Saved.Text -ceq '저장 중…')
    $r.Source.Text=$r.Source.Text+"`r`n끝 {닫지 않음"; & $draw
    Assert-WtTest '괄호 짝이 맞지 않으면 몇 번째 줄인지 알린다' ($r.BadText.Visibility -eq 'Visible' -and $r.BadText.Text -ceq "$($r.Source.LineCount)번째 줄의 { } 짝이 맞지 않습니다.") $r.BadText.Text
    $r.Source.Text=$r.Source.Text -replace '\r\n끝 \{닫지 않음'; & $draw
    $r.Source.Select($r.Source.Text.Length,0); Invoke-TicketClick $r.ToolButtons[1]; $bold=$r.Source.SelectedText
    $r.Source.Select($r.Source.Text.Length,0); Invoke-TicketClick $r.ToolButtons[3]; $line=$r.Source.Text
    Assert-WtTest '원문 도구: 고를 글을 넣고, 표는 새 줄에서 시작한다' ($bold -ceq '굵은 글' -and $line.EndsWith("담당 {담당자}**굵은 글**`r`n| 이름 | 값 |") -and $r.Source.SelectedText -ceq '값') $line
    $r.Source.Text=$line.Substring(0,$line.IndexOf('담당 {담당자}')+'담당 {담당자}'.Length); $r.Source.Select($r.Source.Text.Length,0)
    Invoke-TicketClick $r.ToolButtons[0]; $names=@($r.NameFly.Rows.Children | Where-Object { $_ -is [Windows.Controls.Button] } | ForEach-Object Tag)
    Assert-WtTest '값 넣기: 티켓이 주는 이름과 직접 쓸 값' ($r.NameFly.IsOpen -and '요청자' -cin $names -and '번호' -cin $names -and '대상' -cin $names -and $names[-1] -ceq '직접 쓸 값' -and !(& $addon.PageKey Escape None))
    & $replyModule { Close-WtFly $script:reply.NameFly }
    Invoke-TicketClick $r.ToolButtons[4]
    Assert-WtTest '쓰는 법: 펼침 하나에 모두' ($r.GuideFly.IsOpen -and $r.GuideFly.Rows.Children.Count -ge 11); & $replyModule { Close-WtFly $script:reply.GuideFly }
    Assert-WtTest 'Esc는 편집만 끝낸다: {이름}을 쓰면 값 칸이 생기고 쓰던 값은 남는다' ((& $addon.PageKey Escape None) -and (Get-TicketTestPage) -ceq 'reply' -and !$r.Editing -and '담당자' -in $r.Cells.Keys -and $r.Cells['조치 내용'].Box.Text -like '첫 줄*' -and
        (Get-WtTicketReplies $data | Where-Object id -CEQ $reply1).body -like '*{담당자}')
    Invoke-TicketClick $r.Keep
    Assert-WtTest '빈 값이 있으면 기록으로 남기지 않는다' ($r.GapText.Text -ceq '「담당자」 값이 비어 있어 기록으로 남기지 않았습니다.' -and (Get-TicketTestPage) -ceq 'reply')
    $r.Cells['담당자'].Box.Text='김철수'
    Invoke-TicketClick $r.Keep
    $p=Get-TicketTestDetail
    Assert-WtTest '기록으로 남기기: 티켓으로 돌아가 그 기록을 고른다' ((Get-TicketTestPage) -ceq 'detail' -and $p.Records.SelectedItem.Record.text -ceq '응답: 완료 안내' -and $p.Records.SelectedItem.Record.files.Count -eq 1)
    [void](& $addon.PageKey Escape None)

    # 폼 고르기와 관리
    [void](& $addon.PageKey R None)
    $r=& $replyModule { $script:reply }
    Assert-WtTest '티켓 없이 열기: 기록으로 남기기는 끈다' (!$r.Id -and !$r.Keep.IsEnabled -and $r.Title.Text -ceq '응답 폼' -and !$r.Cells['요청자'].Box.Text)
    $menu={ Invoke-TicketClick $r.FormName; $spy.Menu.ContextMenu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary)); $spy.Menu.ContextMenu.Items }
    $items=& $menu
    Assert-WtTest '폼 메뉴: 폼 목록과 관리' ((@($items | Where-Object { $_ -is [Windows.Controls.MenuItem] }).Header -join ',') -ceq '완료 안내,짧은 안내,새 응답 폼,복사해서 만들기,이름 바꾸기,삭제' -and [object]::ReferenceEquals($items[0].Style,$items[0].FindResource('Menu.Item.Current'))) (@($items | Where-Object { $_ -is [Windows.Controls.MenuItem] }).Header -join ',')
    Invoke-TicketMenu $items[1]; Sync-TicketTestView $view
    Assert-WtTest '다른 폼 고르기: 채울 값이 없으면 안내' ($r.Form.name -ceq '짧은 안내' -and $r.NoValues.Visibility -eq 'Visible' -and $r.SheetBox.Visibility -eq 'Collapsed' -and !$r.Rows.Children.Count -and $data.Preferences.LastReply -ceq $r.FormId)
    $spy.Name='새 양식'
    Invoke-TicketMenu ((& $menu) | Where-Object Header -CEQ '새 응답 폼')
    Assert-WtTest '새 응답 폼: 바로 본문 편집' ($r.Form.name -ceq '새 양식' -and $r.Editing)
    $spy.Name='짧은 안내'
    Invoke-TicketMenu ((& $menu) | Where-Object Header -CEQ '이름 바꾸기')
    Assert-WtTest '겹치는 이름 거부' ($r.Form.name -ceq '새 양식' -and $ui.Notice.Visibility -eq 'Visible' -and $ui.NoticeText.Text -like '*같은 이름*')
    $spy.Name='새 양식 복사'
    Invoke-TicketMenu ((& $menu) | Where-Object Header -CEQ '복사해서 만들기')
    Assert-WtTest '복사해서 만들기: 같은 본문의 새 폼' ($r.Form.name -ceq '새 양식 복사' -and $r.Editing -and $r.Form.body -ceq (Get-WtTicketReplies $data | Where-Object name -CEQ '새 양식').body)
    Invoke-TicketMenu ((& $menu) | Where-Object Header -CEQ '삭제')
    Assert-WtTest '응답 폼 삭제: 묻지 않고 되돌리기' ('새 양식 복사' -notin (Get-WtTicketReplies $data).name -and !$r.Editing -and $ui.NoticeText.Text -ceq '「새 양식 복사」 응답 폼을 삭제했습니다.')
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '응답 폼 삭제 실행 취소' ($r.Form.name -ceq '새 양식 복사')
    foreach ($name in '새 양식 복사','새 양식') { [void](Set-WtTicketReply $data delete (Get-WtTicketReplies $data | Where-Object name -CEQ $name).id) }
    [void](& $addon.PageKey Escape None)
}

# ---- 9. 사람: 티켓의 사람 묶음 · 연락처 카드 · 이름 찾기 · 새 티켓의 칩 · 목록의 사람 컬럼과 조건
function Get-TicketTestPeople($Page) { (@($Page.PersonRows | ForEach-Object { "$($_.Person.RoleName)=$($_.Person.Name)" }) -join ',') }
function Test-TicketPeople {
    $people=Get-Module TicketPeople
    & $people { param($state) $script:setText={ param($text) if ($script:probe.ClipFail) { throw '바쁨' }; $script:probe.ClipText=$text } } $spy
    $script:manager=(Set-WtTicketColumn $data add -Name '담당' -Kind person).Value.key
    $script:helper=(Set-WtTicketColumn $data add -Name '지원' -Kind person).Value.key
    $add={ param($name,$company,$dept,$role,$phone,$mail,$note) (Set-WtTicketContact $data add -Fields @{name=$name;company=$company;dept=$dept;role=$role;phone=$phone;mail=$mail;note=$note}).Value }
    $script:lee=& $add '이영희' '고객사 A' '정보보호팀' $manager '010-0000-0117' 'younghee.lee@example.com' "통화는 오후`n둘째 줄"
    $script:lee2=& $add '이영희' '협력사 D' '네트워크팀' $helper '010-0000-0171' '' ''
    $script:kang=& $add '강민호' '' '' '' '' '' ''
    $script:center=& $add '박센터' '이영상사' '인프라팀' $helper '' 'park@example.net' ''
    $script:asked=(New-WtTicket $data @{title='사람 확인'; requester='옛 요청자'}).Value.id
    & $module { Update-WtTicketAfterSetting }
    Open-WtTicketPage $asked
    $p=Get-TicketTestDetail; Sync-TicketTestView $view
    Assert-WtTest '정보에는 사람이 없고 사람 묶음이 따로 있다' ('요청자' -notin @(Get-WtTestTexts $p.Info) -and (Get-TicketTestPeople $p) -ceq '요청자=옛 요청자')
    $row=$p.PersonRows[0]
    foreach ($key in 'Role','Name','Remove') { Assert-TicketHit $view $row[$key] "사람 줄 $key" }
    Assert-TicketHit $view $p.PersonAdd '사람 추가'
    $next=[Windows.Input.TraversalRequest]::new('Next')
    [void]$row.Role.Focus(); [void]$row.Role.MoveFocus($next); $second=$row.Name.IsFocused; [void]$row.Name.MoveFocus($next)
    Assert-WtTest '사람 줄 Tab · 보이는 순서(역할 → 이름 → ×)' ($second -and $row.Remove.IsFocused)
    Assert-WtTest '사람 줄 28 · 역할과 이름이 정보의 두 열과 같은 자리' ($row.Line.ActualHeight -eq 28 -and
        $row.Role.Content.TranslatePoint([Windows.Point]::new(0,0),$p.Root).X -eq $p.Info.Children[1].Children[0].TranslatePoint([Windows.Point]::new(0,0),$p.Root).X -and
        $row.Name.TranslatePoint([Windows.Point]::new(0,0),$p.Root).X -eq $p.Info.Children[1].Children[1].TranslatePoint([Windows.Point]::new(0,0),$p.Root).X)
    Assert-WtTest '이름의 포커스 테두리는 첫 글자를 덮지 않는다' ($row.Name.FocusVisualStyle -eq $view.FindResource('Focus.Text'))

    # 이어지지 않은 줄: 카드에 연락처 만들기만
    Invoke-TicketClick $row.Name
    Assert-WtTest '이어지지 않은 줄 · 연락처 만들기만' ($p.CardFly.IsOpen -and $row.Line.Tag -ceq 'card' -and (@(Get-WtTestTexts $p.CardFly.Body) -join ',') -ceq '연락처 만들기')
    Invoke-TicketClick $p.CardFly.Body.Children[0]
    $made=$p.PersonRows[0].Person.Contact
    Assert-WtTest '연락처를 만들어 그 줄에 잇고 알린다' (!$p.CardFly.IsOpen -and $data.Contacts[$made].name -ceq '옛 요청자' -and $p.NoticeText.Text -ceq "「옛 요청자」 연락처를 만들었습니다.")

    # 이름 찾기
    [void](& $addon.PageKey P None); Sync-TicketTestView $view
    $f=$p.Finder
    Assert-WtTest 'P로 이름 칸을 연다' ($p.PersonSlot.Visibility -eq 'Visible' -and !$f.Fly.IsOpen)
    Assert-TicketHit $view $p.PersonBox '이름 칸'
    $f.Box.Text='이영'
    Assert-WtTest '찾기 · 이름으로 시작하는 사람이 먼저, 회사명에서 찾은 사람은 뒤' ($f.Fly.IsOpen -and (@($f.List.Items.id) -join ',') -ceq "$($lee.id),$($lee2.id),$($center.id)" -and $f.List.SelectedIndex -eq 0 -and
        (@(Get-WtTestTexts $f.New) -join '') -ceq "'이영' 새 연락처로 추가")
    $f.Fly.Panel.Measure([Windows.Size]::new(280,[double]::PositiveInfinity)); $tall=[int]$f.Fly.Panel.DesiredSize.Height
    $flyView=Mount-TicketTestFly $f.Fly 280 $tall
    $second=$f.List.ItemContainerGenerator.ContainerFromIndex(1)
    Assert-TicketHit $flyView $second '찾은 사람 줄'
    Assert-TicketHit $flyView $f.New '새 연락처로 추가'
    Assert-WtTest '찾은 줄에 회사명과 부서명' ((Get-WtVisualChild $second ([Windows.Controls.DockPanel])).Children[1].Inlines.Text -join '' -ceq '협력사 D 네트워크팀')
    foreach ($key in 'Down','Down','Down') { [void](Send-TicketTestKey $f.Box $key -Preview) }
    Assert-WtTest '아래 화살표는 새 연락처로 추가까지' ($f.List.SelectedIndex -eq -1 -and $f.New.Style -eq $flyView.FindResource('Fly.Item.On'))
    [void](Send-TicketTestKey $f.Box Up -Preview)
    Assert-WtTest '펼침이 열린 동안 Esc는 목록만 닫는다' ($f.List.SelectedIndex -eq 2 -and !(& $addon.PageKey Escape None) -and (Send-TicketTestKey $f.Box Escape -Preview) -and !$f.Fly.IsOpen -and $f.Box.Text -ceq '이영')
    # 한글 조합: 끝 글자가 바뀌는 동안 맞는 사람이 사라지지 않고, 면의 크기도 고른 줄도 그대로다
    $said=foreach ($text in 'ㅇ','이','잉','이여','이영','이영ㅎ','이영흐','이영희') {
        $f.Box.Text=$text; Sync-TicketTestView $flyView 280 $tall
        $flyView.Measure([Windows.Size]::new(280,[double]::PositiveInfinity))
        "$($f.List.Items[0].id -ceq $lee.id -and $f.List.Items[1].id -ceq $lee2.id)|$($flyView.DesiredSize.Height)|$($f.List.SelectedIndex)|$($f.New.Style -eq $flyView.FindResource('Fly.Item'))|$($f.None.Visibility)"
    }
    Assert-WtTest '치는 중에도 같은 사람 · 같은 크기 · 고른 줄 하나' (@($said | Sort-Object -Unique).Count -eq 1 -and $said[0] -ceq "True|$tall|0|True|Collapsed") ($said -join ', ')
    $kept=$f.List.ItemsSource; $f.Box.Text='이영흐'; $same=[object]::ReferenceEquals($kept,$f.List.ItemsSource)
    $f.Box.Text='이여'
    $waiting=$f.Settle.IsEnabled -and $f.List.SelectedIndex -eq 0
    Start-Sleep -Milliseconds 420; Sync-TicketTestView $flyView 280 $tall
    Assert-WtTest '맞는 사람이 없는 채로 멈추면 새 연락처로 추가를 고른다' ($same -and $waiting -and !$f.Settle.IsEnabled -and $f.List.SelectedIndex -eq -1 -and $f.New.Style -eq $flyView.FindResource('Fly.Item.On'))
    $f.Box.Text='ㅇ'; Sync-TicketTestView $flyView 280 $tall; $rows=Get-WtVisualChild $f.List ([Windows.Controls.ScrollViewer])
    Assert-WtTest '찾은 사람은 네 줄이 다 보이고 그 뒤는 스크롤' ($f.Slot.ActualHeight -eq 128 -and $rows.ActualHeight -eq 128) "$($f.Slot.ActualHeight)/$($rows.ActualHeight)/$($f.List.Items.Count)"
    $f.Box.Text='없는 이름'; Sync-TicketTestView $flyView 280 $tall; $flyView.Measure([Windows.Size]::new(280,[double]::PositiveInfinity))
    Assert-WtTest '맞는 사람이 없어도 면의 크기는 그대로' (!$f.List.Items.Count -and $f.None.Visibility -eq 'Visible' -and $flyView.DesiredSize.Height -eq $tall -and $f.List.SelectedIndex -eq -1)
    [void](Send-TicketTestKey $f.Box Escape -Preview)
    Assert-WtTest '한 번 더 누르면 칸을 닫고 티켓에 남는다' (!(& $addon.PageKey Escape None) -and (Send-TicketTestKey $f.Box Escape) -and $p.PersonSlot.Visibility -eq 'Collapsed' -and !$f.Box.Text -and (Get-TicketTestPage) -ceq 'detail')

    Invoke-TicketClick $p.PersonAdd
    Add-TicketTestPerson $f '이영희'
    Assert-WtTest 'Enter · 연락처의 역할로 바로 들어간다' ((Get-TicketTestPeople $p) -ceq '요청자=옛 요청자,담당=이영희' -and !$p.RoleFly.IsOpen -and $p.PersonSlot.Visibility -eq 'Collapsed')
    Invoke-TicketClick $p.PersonAdd
    Add-TicketTestPerson $f '이영희'
    Assert-WtTest '같은 역할에 두 번 넣지 않고 이유를 보인다 · 친 글은 남는다' ($p.PersonRows.Count -eq 2 -and $p.PersonError.Text -ceq '같은 역할에 같은 연락처가 있습니다.' -and $p.PersonError.Visibility -eq 'Visible' -and [Windows.Controls.Validation]::GetHasError($p.PersonBox) -and $f.Box.Text -ceq '이영희')
    # 마우스로 고르기: 누르고 뗀 줄이 들어간다
    $f.Box.Text='이영상사'; Sync-TicketTestView $flyView 280 $tall
    Assert-WtTest '이름을 고치면 이유가 사라진다' ($p.PersonError.Visibility -eq 'Collapsed' -and ![Windows.Controls.Validation]::GetHasError($p.PersonBox))
    $cell=(Get-WtVisualChild $f.List.ItemContainerGenerator.ContainerFromIndex(0) ([Windows.Controls.DockPanel])).Children[0]
    $mouse=[Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice,0,'Left'); $mouse.RoutedEvent=[Windows.Input.Mouse]::PreviewMouseUpEvent
    $cell.RaiseEvent($mouse)
    Assert-WtTest '줄을 눌러 넣기' ((Get-TicketTestPeople $p) -ceq '요청자=옛 요청자,담당=이영희,지원=박센터')

    # 역할이 없는 사람 · 새 이름: 첫 역할로 넣고 역할 고르기를 연다
    Invoke-TicketClick $p.PersonAdd
    Add-TicketTestPerson $f '강민'
    $line=$p.PersonRows | Where-Object { $_.Person.Name -ceq '강민호' }
    Assert-WtTest '역할이 없으면 첫 역할이 골라진 채 역할 고르기가 열린다' ($line.Person.Role -ceq 'requester' -and $p.RoleFly.IsOpen -and $line.Line.Tag -ceq 'role' -and [object]::ReferenceEquals($p.RoleFly.First,$p.RoleFly.Body.Children[0]) -and
        (@(Get-WtTestTexts $p.RoleFly.Body) -join ',') -ceq '요청자,담당,지원')
    $roleView=Mount-TicketTestFly $p.RoleFly 160 110
    Assert-TicketHit $roleView $p.RoleFly.Body.Children[2] '역할 줄'
    Invoke-TicketClick $p.RoleFly.Body.Children[2]
    # 이미 들어 있는 역할로는 바꾸지 않고 고르던 면에서 알린다
    [void](Set-WtTicketPerson $data $asked add -Role requester -Contact $lee.id); Update-WtTicketPeopleView $p; Sync-TicketTestView $view
    $twice=@($p.PersonRows | Where-Object { $_.Person.Contact -ceq $lee.id })
    Invoke-TicketClick $twice[1].Role; $flat=$p.RoleFly.Why.Visibility; Sync-TicketTestView $roleView 160 170
    $before=Get-TicketTestPeople $p; $p.NoticeText.Text=''
    Invoke-TicketClick $p.RoleFly.Body.Children[0]; Sync-TicketTestView $roleView 160 170
    $roleView.Measure([Windows.Size]::new([double]::PositiveInfinity,[double]::PositiveInfinity)); $wide=$roleView.DesiredSize.Width; Sync-TicketTestView $roleView 160 170
    Assert-WtTest '이미 있는 역할을 고르면 면을 연 채 그 안에 이유를 보인다' ($flat -eq 'Collapsed' -and $p.RoleFly.IsOpen -and $p.RoleFly.Why.Visibility -eq 'Visible' -and $p.RoleFly.Why.Text -ceq '같은 역할에 같은 연락처가 있습니다.' -and $wide -eq 160 -and
        (Get-TicketTestPeople $p) -ceq $before -and !$p.NoticeText.Text) "$flat/$wide"
    Invoke-TicketClick $p.RoleFly.Body.Children[1]
    Assert-WtTest '지금 역할을 고르면 그대로 닫는다' (!$p.RoleFly.IsOpen -and (Get-TicketTestPeople $p) -ceq $before)
    [void](Set-WtTicketPerson $data $asked remove $twice[0].Person.Index); Update-WtTicketPeopleView $p; Sync-TicketTestView $view
    Assert-WtTest '역할을 고르면 그 역할 자리로 간다' ((Get-TicketTestPeople $p) -ceq '요청자=옛 요청자,담당=이영희,지원=박센터,지원=강민호' -and !$p.RoleFly.IsOpen)
    [void]$p.Root.Focus(); Sync-TicketTestView $view   # 포커스가 있는 줄은 역할을 보인다
    Assert-WtTest '같은 역할이 이어지면 첫 줄에만 쓴다' ($p.PersonRows[2].Role.Opacity -eq 1 -and $p.PersonRows[3].Role.Opacity -eq 0 -and $p.PersonRows[3].Role.Style -eq $view.FindResource('Ticket.Role.Same'))
    Invoke-TicketClick $p.PersonAdd
    Add-TicketTestPerson $f '새로온 사람'
    Assert-WtTest '없는 이름은 연락처를 만들어 넣는다' ($p.PersonRows[1].Person.Name -ceq '새로온 사람' -and $data.Contacts[$p.PersonRows[1].Person.Contact].name -ceq '새로온 사람' -and $p.RoleFly.IsOpen)
    & $module { Close-WtTicketFlies }
    Send-TicketTestMouse $null $p.PersonRows[1].Role.Parent
    Assert-WtTest '역할과 이름 사이의 빈 곳을 눌러도 카드' ($p.CardFly.IsOpen -and $p.PersonRows[1].Line.Tag -ceq 'card')
    & $module { Close-WtTicketFlies }
    Assert-WtTest '닫으면 줄의 표시도 풀린다' (!$p.PersonRows[1].Line.Tag)

    # 카드
    $row=$p.PersonRows | Where-Object { $_.Person.Name -ceq '이영희' }
    Invoke-TicketClick $row.Name
    $card=$p.CardFly.Body.Children
    Assert-WtTest '카드 · 회사명과 부서명, 전화, 메일, 티켓 수, 편집. 비고는 없다' ((@($card | Where-Object { $_ -is [Windows.Controls.TextBlock] }).Text -join ',') -ceq '고객사 A 정보보호팀' -and
        (@($card | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Content -is [string] }).Content -join ',') -ceq '010-0000-0117,younghee.lee@example.com' -and (@($card | Where-Object { $_.Content -is [Windows.Controls.DockPanel] } | ForEach-Object { Get-WtTestTexts $_ }) -join ',') -ceq '1,티켓,연락처 편집')
    $cardView=Mount-TicketTestFly $p.CardFly 296 220
    foreach ($button in $card | Where-Object { $_ -is [Windows.Controls.Button] }) { Assert-TicketHit $cardView $button "카드 $([Windows.Automation.AutomationProperties]::GetName($button))" }
    $phone=$card | Where-Object { $_.Content -ceq '010-0000-0117' }
    Assert-WtTest '키보드로 열어도 복사 말풍선이 아래 줄을 가리지 않는다' ([Windows.Controls.ToolTipService]::GetShowsToolTipOnKeyboardFocus($phone) -eq $false -and $phone.ToolTip -ceq '복사')
    Invoke-TicketClick $phone
    Assert-WtTest '전화를 누르면 복사하고 체크로 알린다 · 카드는 그대로' ($spy.ClipText -ceq '010-0000-0117' -and $p.CardFly.IsOpen -and [Windows.Automation.AutomationProperties]::GetItemStatus($phone) -ceq '복사함' -and $phone.Template.FindName('Mark',$phone).Text -ceq [string][char]0xE73E)
    $spy.ClipFail=$true; Invoke-TicketClick ($card | Where-Object { $_.Content -like 'younghee*' }); $spy.ClipFail=$false
    Assert-WtTest '복사하지 못하면 이유' ($p.NoticeText.Text -like '클립보드를*' -and ![Windows.Automation.AutomationProperties]::GetItemStatus($phone))
    $ed=Use-TicketTestEditor { Invoke-TicketClick $card[$card.Count-1] } { param($e) $e.Fields.name.Text='이영주'; Invoke-TicketClick $e.Save }
    Assert-WtTest '카드에서 편집 · 바뀐 이름이 티켓에 바로' ($ed.Window.Width -eq 560 -and (Get-TicketTestPeople $p) -like '*담당=이영주*')

    # 빼기와 실행 취소: 연락처를 지워 이어지지 않은 줄도 그 자리로 그대로 돌아온다
    [void](Set-WtTicketContact $data delete $made); Update-WtTicketPeopleView $p
    $before=Get-TicketTestPeople $p; $contacts=$data.Contacts.Count
    Invoke-TicketClick $p.PersonRows[0].Remove
    Assert-WtTest '빼기 · 묻지 않고 되돌릴 수 있다' ((Get-TicketTestPeople $p) -notlike '*옛 요청자*' -and $p.NoticeText.Text -ceq '옛 요청자 님을 뺐습니다.' -and $p.Undo.Visibility -eq 'Visible')
    Assert-WtTest '빼기 · 포커스가 사람 추가 단추에 남는다' $p.PersonAdd.IsFocused
    Invoke-TicketClick $p.Undo
    Assert-WtTest '빼기 실행 취소 · 같은 자리, 연락처를 새로 만들지 않는다' ((Get-TicketTestPeople $p) -ceq $before -and $data.Contacts.Count -eq $contacts -and $data.Rows[$asked].people[0].contact -ceq $made)
    [void](Set-WtTicketContact $data restore $made)

    # 목록: 사람 컬럼 · 정렬 · 사람 조건
    Assert-WtTest '새 사람 컬럼은 마지막 사람 컬럼 바로 뒤' ((@($data.Preferences.Columns.order | Where-Object { $_ -cin (Get-WtTicketRoles $data).key }) -join ',') -ceq "requester,$manager,$helper" -and
        [array]::IndexOf($data.Preferences.Columns.order,$helper) -eq [array]::IndexOf($data.Preferences.Columns.order,'requester')+2)
    [void](& $addon.PageKey Escape None); Set-TicketQuery '사람 확인'
    $cells=Get-TicketTestCells (Get-TicketTestRow 0)
    $at=@($ui.VisibleColumns.Key).IndexOf($helper)
    Assert-WtTest '사람 컬럼 · 첫 이름과 나머지 수, 말풍선에는 모두' ($ui.VisibleColumns[$at].Name -ceq '지원' -and $cells[$at].Text -ceq '박센터 외 1' -and $cells[$at].ToolTip -ceq '박센터, 강민호')
    Set-TicketQuery '박센터'
    Assert-WtTest '사람 이름으로 찾기' ($list.Items.Count -eq 1 -and $list.Items[0].id -ceq $asked)
    Set-TicketQuery ''
    Invoke-TicketClick $ui.SortButtons[$helper]
    Assert-WtTest '사람 컬럼 정렬 · 이름이 있는 티켓이 위, 화살표' ($list.Items[0].id -ceq $asked -and $ui.SortButtons[$helper].Tag.Arrow.Visibility -eq 'Visible' -and !$data.Preferences.Sort.auto)
    $mark=$ui.SortButtons[$helper].Tag; $wide=foreach ($text in '지원 엔지니어','지원 엔지니어 담당 부서') {
        $mark.Caption.Text=$text; Sync-TicketTestView $view
        "$(& (Get-Module Ui) { param($t) Test-WtTextClipped $t } $mark.Caption)|$($mark.Arrow.TranslatePoint([Windows.Point]::new($mark.Arrow.ActualWidth,0),$ui.SortButtons[$helper]).X -le $ui.SortButtons[$helper].ActualWidth-12)"
    }
    $mark.Caption.Text='지원'
    Assert-WtTest '이름이 긴 열도 정렬 화살표가 보인다' ($wide[1] -ceq 'True|True') ($wide -join ',')
    # 창 폭 1280(이 화면 1224): 기본 컬럼에 사람 컬럼 셋을 다 켜도 세로 스크롤 막대까지 들어간다
    [void](Set-WtTicketColumn $data rename $manager '고객사 담당자'); [void](Set-WtTicketColumn $data rename $helper '지원 엔지니어')
    & $module { [void](Set-WtTicketListOptions @{View=@('requester')+@($script:data.Preferences.Columns.shown)}); Update-WtTicketAfterSetting }; Sync-TicketTestView $view
    $clear=foreach ($key in 'requester',$manager,$helper) {
        Invoke-TicketClick $ui.SortButtons[$key]; Sync-TicketTestView $view; $mark=$ui.SortButtons[$key].Tag
        !(& (Get-Module Ui) { param($t) Test-WtTextClipped $t } $mark.Caption) -and $mark.Arrow.TranslatePoint([Windows.Point]::new($mark.Arrow.ActualWidth,0),$ui.SortButtons[$key]).X -le $ui.SortButtons[$key].ActualWidth-12
    }
    $bar=(Get-WtVisualChild $list ([Windows.Controls.ScrollViewer])).ComputedVerticalScrollBarVisibility
    Assert-WtTest '1280에서 사람 컬럼 셋 · 옆으로 넘치지 않고 이름과 화살표가 다 보인다' ($ui.VisibleColumns.Count -eq 11 -and $bar -eq 'Visible' -and $ui.Across.ScrollableWidth -eq 0 -and @($clear | Where-Object { !$_ }).Count -eq 0) "$($ui.VisibleColumns.Count)/$bar/$($ui.Table.MinWidth)/$($ui.Across.ActualWidth)/$($clear -join ',')"
    [void](Set-WtTicketColumn $data rename $manager '담당'); [void](Set-WtTicketColumn $data rename $helper '지원')
    & $module { [void](Set-WtTicketListOptions @{View=$null}); Update-WtTicketAfterSetting }
    Invoke-TicketClick $ui.Auto
    & $module { [void](Set-WtTicketListOptions @{Filter=@{status=@('done')}}) }
    Open-WtTicketPage $asked
    $row=(Get-TicketTestDetail).PersonRows | Where-Object { $_.Person.Name -ceq '이영주' }
    Invoke-TicketClick $row.Name
    Invoke-TicketClick ($p.CardFly.Body.Children | Where-Object { [Windows.Automation.AutomationProperties]::GetName($_) -ceq '티켓' })
    Sync-TicketTestView $view
    $chip=$ui.Conditions.Children[0].Child.Children[1].Children
    Assert-WtTest '카드의 티켓 · 목록으로 가서 그 사람만, 다른 조건은 푼다' ((Get-TicketTestPage) -ceq 'list' -and $list.Items.Count -eq 1 -and $data.Preferences.Filter.Count -eq 1 -and '사람: 이영주 (고객사 A)' -in @(Get-WtTestTexts $ui.Conditions))
    Assert-WtTest '사람 칩의 글은 누를 수 없다 · 필터에도 사람 칸이 없다' ($chip[0] -is [Windows.Controls.TextBlock] -and '사람' -notin (& $module { Get-WtTicketFilterFields }).Name)
    Assert-TicketHit $view $chip[1] '사람 조건 풀기'
    Invoke-TicketClick $ui.Filter; Invoke-TicketClick $ui.FilterLeft.Children[0]; Invoke-TicketClick $ui.FilterRight.Children[0]
    Assert-WtTest '다른 조건을 더해도 사람 조건은 남는다' ($data.Preferences.Filter.person -ceq $lee.id -and $list.Items.Count -eq 1 -and $ui.Conditions.Children.Count -eq 2)
    & $module { Close-WtTicketFlies }
    $chips=@($ui.Conditions.Children | ForEach-Object { $_.Child.Children[1].Children[1] })
    Invoke-TicketClick ($chips | Where-Object Tag -CEQ 'person')
    Assert-WtTest '× · 사람 조건만 푼다' (!$data.Preferences.Filter.person -and $data.Preferences.Filter.status)
    & $module { [void](Set-WtTicketListOptions @{Filter=@{}}) }

    # 새 티켓: 칩으로 담고, 저장할 때 연락처를 만든다
    $contacts=$data.Contacts.Count
    $ed=New-WtTicketEditor $data new
    $body=Mount-TicketTestDialog $ed 720
    $names={ @($ed.Tokens.Children | Where-Object { $_ -is [Windows.Controls.Border] } | ForEach-Object { @(Get-WtTestTexts $_)[0] }) -join ',' }
    Add-TicketTestPerson $ed.Finder '이영주'; Add-TicketTestPerson $ed.Finder '처음 보는 사람'
    Assert-WtTest '새 티켓 · 역할: 이름 칩, 역할이 없으면 역할 고르기' ((& $names) -ceq '담당: 이영주,요청자: 처음 보는 사람' -and $ed.RoleFly.IsOpen -and [object]::ReferenceEquals($ed.RoleFly.Anchor,$ed.People[1].Chip))
    Invoke-TicketClick $ed.RoleFly.Body.Children[2]
    Assert-WtTest '칩의 역할 바꾸기' ((& $names) -ceq '담당: 이영주,지원: 처음 보는 사람' -and $data.Contacts.Count -eq $contacts)
    Add-TicketTestPerson $ed.Finder '이영주'
    Assert-WtTest '같은 역할의 같은 사람은 넣지 않는다' ($ed.People.Count -eq 2 -and $ed.ErrorText.Text -ceq '같은 역할에 같은 연락처가 있습니다.' -and $ed.PersonFrame.Tag -ceq 'error')
    $under={ param($cell) [object]::ReferenceEquals($ed.ErrorText.Parent,$ed.Grid.Children[$cell]) }
    $ed.Fields.Title.Text='확인 사람 티켓'
    Assert-WtTest '치다 만 이름이 있으면 저장하지 않고 알린다' (!(Save-WtTicketEditor $ed) -and $ed.ErrorText.Text -ceq '사람을 목록에서 고르거나 지우세요.' -and (& $under 1) -and !$ed.Done)
    $ed.PersonBox.Clear(); Sync-TicketTestDialog $body 720
    Assert-WtTest '글을 고치면 붉은 선과 이유가 사라진다' ($ed.ErrorText.Visibility -eq 'Collapsed' -and !$ed.PersonFrame.Tag)
    $ed.Fields.Title.Text=''; [void](Save-WtTicketEditor $ed); $first=& $under 0; $ed.Fields.Title.Text='확인 사람 티켓'
    Assert-WtTest '제목의 이유는 제목 아래 · 같은 글의 말풍선은 없다' ($first -and $ed.ErrorText.Visibility -eq 'Collapsed' -and ![Windows.Controls.ToolTipService]::GetIsEnabled($ed.Fields.Title) -and ![Windows.Controls.ToolTipService]::GetIsEnabled($ed.Fields.Due))
    $chip=$ed.People[0].Chip.Child.Children[1].Children
    Assert-TicketHit $body $chip[0] '사람 칩 글'; Assert-TicketHit $body $chip[1] '사람 칩 빼기'
    Invoke-TicketClick $chip[1]
    Assert-WtTest '칩 빼기 · 고친 창으로 친다' ((& $names) -ceq '지원: 처음 보는 사람' -and (& (Get-Module TicketEdit) { param($e) Test-WtTicketEditorChanged $e } $ed))
    [void](Save-WtTicketEditor $ed)
    $row=$data.Rows[($data.Next-1).ToString('D6')]
    Assert-WtTest '저장 · 그때 연락처를 만들고 요청자는 비운다' ($row.people.Count -eq 1 -and $row.people[0].role -ceq $helper -and !$row.requester -and $data.Contacts.Count -eq $contacts+1)
    $ed=New-WtTicketEditor $data edit $row
    Assert-WtTest '편집 창에는 사람 칸이 없고, 저장해도 사람이 남는다' (!$ed.PersonBox -and '사람' -notin @(foreach ($cell in $ed.Grid.Children) { $cell.Children[0].Text }) -and (Save-WtTicketEditor $ed) -and $data.Rows[$row.id].people.Count -eq 1)
    & $module { Update-WtTicketList }
}

# ---- 10. 연락처 목록과 편집 창
function Test-TicketContacts {
    foreach ($i in 1..300) { [void](Set-WtTicketContact $data add -Fields @{name="시험 $($i.ToString('000'))"; company="회사 $($i%40)"; dept='공통팀'}) }
    Assert-TicketEscapeToList contacts { Invoke-TicketClick $ui.Contacts }
    [void](& $addon.PageKey C None)
    $c=Get-WtTicketContactPage; Sync-TicketTestView $view
    $total=@($data.Contacts.Values | Where-Object { !$_.deleted }).Count
    $names={ @($c.List.Items.name) -join ',' }
    $cells={ param($index) $holder=$c.List.ItemContainerGenerator.ContainerFromIndex($index); Get-TicketTestCells $holder }
    Assert-WtTest '연락처 목록 · 기본 열, 이름 오름차순, 인원' ((Get-TicketTestPage) -ceq 'contacts' -and ($c.VisibleColumns.Name -join ',') -ceq '이름,회사명,부서명,전화,메일,역할' -and $c.CountText.Text -ceq "${total}명" -and
        $c.List.Items[0].name -ceq '강민호' -and $c.SortButtons.name.Tag.Arrow.Visibility -eq 'Visible' -and $c.SortButtons.name.Tag.Arrow.Text -ceq [string][char]0xE70E)
    $panel=Get-WtVisualChild $c.List ([Windows.Controls.VirtualizingStackPanel])
    Assert-WtTest '보이는 줄만 만든다' ($panel.Children.Count -in (1..60) -and $total -gt 300) "$($panel.Children.Count)/$total"
    foreach ($key in 'Back','Add','Search','Filter','Columns') { Assert-TicketHit $view $c[$key] "연락처 $key" }
    Assert-TicketHit $view $c.SortButtons.company '회사명 정렬'

    Sync-TicketTestView $view 968 576
    Assert-WtTest '가장 작은 창에서도 기본 열이 다 보인다' ($c.Across.ScrollableWidth -eq 0) "$($c.Table.ActualWidth)/$($c.Across.ActualWidth)"
    Sync-TicketTestView $view

    # 찾기: 비고까지
    $search={ param($text) $c.Search.Text=$text; Update-WtTicketContactList; Sync-TicketTestView $view }
    & $search '통화는'
    Assert-WtTest '비고에서도 찾고 인원을 알린다' ((& $names) -ceq '이영주' -and $c.CountText.Text -ceq "${total}명 중 1명")
    $row=& $cells 0
    Assert-WtTest '전화 · 메일 칸은 누르는 값' ($row[3] -is [Windows.Controls.Button] -and $row[3].Content -ceq '010-0000-0117' -and $row[4].Content -like 'younghee*')
    Assert-TicketHit $view $row[3] '전화 복사'
    Assert-TicketHit $view $row[4] '메일 복사'
    $spy.Editor=$null
    Send-TicketTestMouse $row[3] $null; Invoke-TicketClick $row[3]
    Assert-WtTest '전화를 누르면 복사만 하고 편집 창은 열지 않는다' ($spy.ClipText -ceq '010-0000-0117' -and !$spy.Editor -and [Windows.Automation.AutomationProperties]::GetItemStatus($row[3]) -ceq '복사함')
    $ed=Use-TicketTestEditor { Send-TicketTestMouse $row[1] $row[1] } { param($e) $e.Window.Close() }
    Assert-WtTest '줄의 나머지를 누르면 편집 창' ($ed.Item.id -ceq $lee.id -and $ed.ContainsKey('Remove'))
    & $search '없는 사람'
    Assert-WtTest '찾은 것이 없으면 빈 상태' ($c.Empty.Visibility -eq 'Visible' -and '조건에 맞는 연락처가 없습니다.' -in @(Get-WtTestTexts $c.Empty))
    [void](& $addon.PageKey F Control)
    [void](Send-TicketTestKey $c.Search Escape -Preview)
    Assert-WtTest 'Ctrl+F로 가서 Esc로 비우기 · 페이지는 그대로' ((Get-TicketTestPage) -ceq 'contacts' -and !$c.Search.Text -and $c.List.Items.Count -eq $total)

    # 편집 창
    $ed=New-WtContactEditor $data $data.Contacts[$lee.id] { param($contact) $spy.Saved=$contact } { }
    $body=Mount-TicketTestDialog $ed 560
    Assert-WtTest '편집 창 · 두 열, 비고만 두 열을 쓴다' ((@(foreach ($cell in $ed.Grid.Children) { $cell.Children[0].Text }) -join ',') -ceq '이름 (필수),역할,회사명,부서명,전화,메일,비고' -and $ed.Fields.note.AcceptsReturn -and
        $ed.Fields.note.ActualWidth -eq 512 -and $ed.Fields.name.ActualWidth -eq 248 -and $ed.Fields.role.SelectedValue -ceq $manager -and $ed.Save.IsDefault)
    foreach ($key in $ed.Fields.Keys) { Assert-TicketHit $body $ed.Fields[$key] "연락처 $key" }
    foreach ($key in 'Save','Cancel','Remove') { Assert-TicketHit $body $ed[$key] "연락처 창 $key" }
    $ed.Fields.name.Text=' '; [void](& $ed.Commit $ed)
    Assert-WtTest '이름이 비면 이름 칸 아래에 알린다' ($ed.ErrorText.Text -ceq '이름을 입력하세요.' -and [object]::ReferenceEquals($ed.ErrorText.Parent,$ed.Fields.name.Parent) -and !$ed.Done)
    $ed.Fields.name.Text='이영희'; $ed.Fields.company.Text='협력사 D'; $ed.Fields.dept.Text='네트워크팀'; [void](& $ed.Commit $ed)
    Assert-WtTest '이름 · 회사명 · 부서명이 모두 같으면 거부' ($ed.ErrorText.Text -like '*같은 연락처가 있습니다.' -and [Windows.Controls.Validation]::GetHasError($ed.Fields.name) -and !$ed.Done)
    $ed.Fields.dept.Text='네트워크'
    Assert-WtTest '회사명이나 부서명을 고쳐도 붉은 표시가 사라진다' ($ed.ErrorText.Visibility -eq 'Collapsed' -and ![Windows.Controls.Validation]::GetHasError($ed.Fields.name) -and ![Windows.Controls.ToolTipService]::GetIsEnabled($ed.Fields.name))
    [void](Set-WtTicketColumn $data remove $manager)
    $ed=New-WtContactEditor $data $data.Contacts[$lee.id] { } { }
    $ed.Fields.dept.Text='보안팀'
    Assert-WtTest '지운 역할은 없음으로 보이고 다른 칸을 고쳐도 자료에 남는다' (!$ed.Fields.role.SelectedValue -and (& $ed.Commit $ed) -and $data.Contacts[$lee.id].role -ceq $manager -and $data.Contacts[$lee.id].dept -ceq '보안팀')
    [void](Set-WtTicketColumn $data restore $manager)
    # 새로 만들면 그 줄이 골라져 있다
    $focused={ Sync-TicketTestView $view; $now=[Windows.Input.Keyboard]::FocusedElement; $now -is [Windows.Controls.ListBoxItem] ? $now.Content.name : [string]$now }
    [void](Use-TicketTestEditor { [void](& $addon.PageKey N None) } { param($e) $e.Fields.name.Text='하늘이'; $e.Fields.phone.Text='내선 7'; Invoke-TicketClick $e.Save })
    Assert-WtTest 'N으로 새 연락처 · 저장하면 그 줄을 고르고 포커스도 거기에' ($c.List.SelectedItem.name -ceq '하늘이' -and $c.CountText.Text -ceq "$($total+1)명" -and (& $focused) -ceq '하늘이') (& $focused)
    [void](Use-TicketTestEditor { [void](Send-TicketTestKey $c.List Return) } { param($e) $e.Fields.dept.Text='새 부서'; Invoke-TicketClick $e.Save })
    Assert-WtTest '고쳐도 포커스는 그 줄' ((& $focused) -ceq '하늘이' -and $c.List.SelectedItem.dept -ceq '새 부서')
    $at=$c.List.SelectedIndex; $next=$c.List.Items[$at+1] ?? $c.List.Items[$at-1]
    [void](Use-TicketTestEditor { [void](Send-TicketTestKey $c.List Return) } { param($e) Invoke-TicketClick $e.Remove })
    Assert-WtTest '삭제하면 그 자리의 줄이 이어받는다' ((& $focused) -ceq $next.name -and $c.List.SelectedItem.id -ceq $next.id) (& $focused)
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '되살리면 되살린 줄로' ((& $focused) -ceq '하늘이') (& $focused)
    $spy.Editor=$null
    Assert-WtTest 'Ctrl+N도 같다 · 삭제 단추는 없다' ((& $addon.PageKey N Control) -and $spy.Editor.Window -and !$spy.Editor.ContainsKey('Remove'))

    # 삭제와 실행 취소
    & $search '이영주'; [void](Send-TicketTestKey $c.Search Down -Preview)
    [void](Use-TicketTestEditor { [void](Send-TicketTestKey $c.List Return) } { param($e) Invoke-TicketClick $e.Remove })
    Assert-WtTest 'Enter로 열어 삭제 · 남은 티켓 수를 알린다' ($data.Contacts[$lee.id].deleted -and !$c.List.Items.Count -and $ui.NoticeText.Text -ceq "「이영주」 연락처를 삭제했습니다. 티켓 1개에 이름이 남아 있습니다." -and $ui.NoticeUndo.Visibility -eq 'Visible')
    Invoke-TicketClick $ui.NoticeUndo
    Assert-WtTest '삭제 실행 취소' (!$data.Contacts[$lee.id].deleted -and (& $names) -ceq '이영주')
    & $search ''

    # 필터: 부서명은 회사명 아래로 묶고, 많아도 보이는 줄만 만든다
    Invoke-TicketClick $c.Filter
    Assert-WtTest '필터 · 회사명, 부서명, 역할' ($c.FilterFly.IsOpen -and (@($c.FilterLeft.Children | ForEach-Object { [Windows.Automation.AutomationProperties]::GetName($_) }) -join ',') -ceq '회사명,부서명,역할' -and !$c.FilterReset.IsEnabled)
    $flyView=Mount-TicketTestFly $c.FilterFly 392 290
    $choice={ param($text) $c.FilterRight.ItemsSource | Where-Object { $_.Text -ceq $text -and !$_.Group } | Select-Object -First 1 }
    $check={ param($text) $item=& $choice $text; Get-WtVisualChild $c.FilterRight.ItemContainerGenerator.ContainerFromItem($item) ([Windows.Controls.CheckBox]) }
    $rows=Get-WtVisualChild $c.FilterRight ([Windows.Controls.VirtualizingStackPanel])
    Assert-WtTest '회사명 마흔이 넘어도 보이는 것만' ($c.FilterRight.ItemsSource.Count -gt 40 -and $rows.Children.Count -lt 30) "$($rows.Children.Count)/$($c.FilterRight.ItemsSource.Count)"
    $box=& $check '고객사 A'
    Assert-TicketHit $flyView $box '회사명 조건'
    Invoke-TicketClick $box
    Assert-WtTest '고르면 바로 목록과 칩 · 왼쪽 개수' ((& $names) -ceq '이영주' -and '회사명: 고객사 A' -in @(Get-WtTestTexts $c.Conditions) -and '1' -in @(Get-WtTestTexts $c.FilterLeft.Children[0]) -and $c.Filter.Style -eq $view.FindResource('Btn.Icon.On'))
    Invoke-TicketClick $c.FilterLeft.Children[1]; Sync-TicketTestView $flyView 392 290
    Assert-WtTest '부서명은 고른 회사명 아래 것만, 회사명으로 묶는다' ((@($c.FilterRight.ItemsSource | ForEach-Object { "$($_.Group)/$($_.Text)" }) -join ',') -ceq 'True/고객사 A,False/보안팀')
    Invoke-TicketClick (& $check '보안팀')
    Invoke-TicketClick $c.FilterLeft.Children[0]; Sync-TicketTestView $flyView 392 290
    Invoke-TicketClick (& $check '고객사 A'); Invoke-TicketClick (& $check '이영상사')
    Assert-WtTest '회사명을 바꾸면 맞지 않는 부서 조건이 풀린다' ((& $names) -ceq '박센터' -and !(Get-WtTicketContactPreferences).filter.dept)
    Invoke-TicketClick $c.FilterReset; Invoke-TicketClick $c.FilterLeft.Children[1]; Sync-TicketTestView $flyView 392 290
    $same=@($c.FilterRight.ItemsSource | Where-Object { $_.Text -ceq '공통팀' })
    Invoke-TicketClick (& $check '공통팀')
    Assert-WtTest '부서명은 회사명과 짝 · 다른 회사의 같은 부서는 걸리지 않는다' ($same.Count -eq 40 -and @($same | Where-Object On).Count -eq 1 -and @($c.List.Items.company | Sort-Object -Unique).Count -eq 1 -and
        "부서명: $($c.List.Items[0].company) 공통팀" -in @(Get-WtTestTexts $c.Conditions))
    Invoke-TicketClick $c.FilterReset; Invoke-TicketClick $c.FilterLeft.Children[2]; Sync-TicketTestView $flyView 392 290
    Invoke-TicketClick (& $check '없음')
    Assert-WtTest '역할이 없는 사람 · 없음도 조건이다' ('강민호' -in $c.List.Items.name -and '박센터' -notin $c.List.Items.name -and '역할: 없음' -in @(Get-WtTestTexts $c.Conditions))
    Invoke-TicketClick (& $check '지원')
    Assert-WtTest '없음과 다른 역할을 같이' ('강민호' -in $c.List.Items.name -and '박센터' -in $c.List.Items.name -and '이영주' -notin $c.List.Items.name)
    & $module { Close-WtTicketFlies }
    Sync-TicketTestView $view
    $chip=$c.Conditions.Children[0].Child.Children[1].Children
    Assert-TicketHit $view $chip[0] '연락처 조건 칩'
    Invoke-TicketClick $chip[0]
    Assert-WtTest '칩을 누르면 그 칸의 필터' ($c.FilterFly.IsOpen -and $c.FilterField -ceq 'role')
    & $module { Close-WtTicketFlies }

    # 컬럼과 정렬
    Invoke-TicketClick $c.Columns
    Assert-WtTest '컬럼 · 비고와 티켓은 꺼져 있다' ((@($c.ColumnBody.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] -and !$_.IsChecked }).Tag -join ',') -ceq 'note,tickets' -and !$c.ColumnReset.IsEnabled)
    foreach ($key in 'note','tickets') { Invoke-TicketClick ($c.ColumnBody.Children | Where-Object { $_.Tag -ceq $key }) }
    & $module { Close-WtTicketFlies }
    Invoke-TicketClick $c.SortButtons.tickets; Invoke-TicketClick $c.SortButtons.tickets
    $blank=@($c.List.Items.Tickets).IndexOf(0)
    Assert-WtTest '티켓 수는 켰을 때 한 번 세고, 0인 줄은 끝에' ($c.Counts[$lee.id] -eq 1 -and $blank -gt 0 -and !@($c.List.Items.Tickets)[-1])
    Assert-WtTest '켠 컬럼과 정렬' (($c.VisibleColumns.Key -join ',') -ceq 'name,company,dept,phone,mail,role,note,tickets' -and $c.List.Items[0].Tickets -gt 0 -and $c.SortButtons.tickets.Tag.Arrow.Text -ceq [string][char]0xE70D)
    [void](& $addon.PageKey Escape None); Wait-WtTestWrites; Initialize-WtSettings
    [void](& $addon.PageKey C None); $c=Get-WtTicketContactPage; Sync-TicketTestView $view
    Assert-WtTest '정렬 · 열 · 필터는 다시 켜도 남는다' ('tickets' -in $c.VisibleColumns.Key -and $c.SortButtons.tickets.Tag.Arrow.Visibility -eq 'Visible' -and '역할: 없음, 지원' -in @(Get-WtTestTexts $c.Conditions) -and '강민호' -in $c.List.Items.name)
    Invoke-TicketClick $c.Conditions.Children[0].Child.Children[1].Children[1]
    & $search '이영주'
    $row=& $cells 0
    Assert-WtTest '여러 줄 비고는 첫 줄만 · 줄 높이는 그대로' ($c.List.ItemContainerGenerator.ContainerFromIndex(0).ActualHeight -lt 34 -and $row[6].Text -like "*`n*")
    $c.List.ScrollIntoView($c.List.Items[0]); $c.Across.ScrollToRightEnd(); Sync-TicketTestView $view
    Assert-TicketHit $view $row[7] '티켓 수'
    Invoke-TicketClick $row[7]
    Assert-WtTest '티켓 수를 누르면 그 사람의 티켓' ((Get-TicketTestPage) -ceq 'list' -and $list.Items.Count -eq 1 -and $data.Preferences.Filter.person -ceq $lee.id)
    & $module { [void](Set-WtTicketListOptions @{Filter=@{}}) }
    # 읽지 못한 연락처
    $kept=$data.ContactStore
    $data.ContactStore=@{State='error'; Error='연락처를 읽지 못했습니다.'; Items=@()}
    [void](& $addon.PageKey C None); $c=Get-WtTicketContactPage; Sync-TicketTestView $view
    $retry=Get-WtVisualChild $c.Empty ([Windows.Controls.Button])
    Assert-WtTest '읽기 오류 · 이유와 다시 시도, 다른 단추는 비활성' ($retry.Content -ceq '다시 시도' -and !$c.Add.IsEnabled -and !$c.Filter.IsEnabled -and '연락처를 읽지 못했습니다.' -in @(Get-WtTestTexts $c.Empty) -and
        !@($c.Add,$c.Filter,$c.Columns | Where-Object { $_.ToolTip -cne '연락처를 읽지 못해서 쓸 수 없습니다.' -or ![Windows.Controls.ToolTipService]::GetShowOnDisabled($_) }).Count)
    $data.ContactStore=$kept
    [void](& $addon.PageKey Escape None)
}

# ---- 11. 설정의 사람 컬럼
function Test-TicketPeopleSettings {
    $setup=Get-Module TicketSetup
    [void]@(Get-WtAddonSettingRows -AddonId tickets)
    $su=& $setup { $script:setupUi }
    $save={ param($dialog) & $setup { param($d) Save-WtTicketColumnDialog $d } $dialog }
    Assert-WtTest '컬럼 표 · 사람 컬럼도 줄이고 선택 항목은 연락처' ($su.Rows[$manager].Column -and '연락처' -in @(Get-WtTestTexts $su.Rows[$manager].Row) -and '연락처' -in @(Get-WtTestTexts $su.Rows.requester.Row) -and $su.Rows.requester.Row.Cursor -eq [Windows.Input.Cursors]::Hand)
    $d=New-WtTicketColumnDialogForTest ''
    $body=Mount-TicketTestDialog $d 640
    $kinds=$d.Kinds.Child.Children
    Assert-WtTest '컬럼 추가 · 종류는 고르기가 먼저' (($kinds.Content -join ',') -ceq '고르기,사람' -and $kinds[0].IsChecked -and $d.Choice.Visibility -eq 'Visible')
    foreach ($kind in $kinds) { Assert-TicketHit $body $kind "종류 $($kind.Content)" }
    $d.Name.Text='종류'; $kinds[1].IsChecked=$true
    Assert-WtTest '사람을 고르면 항목 칸이 없다 · 적던 이름은 남는다' ($d.Choice.Visibility -eq 'Collapsed' -and $d.Name.Text -ceq '종류')
    [void](& $save $d)
    Assert-WtTest '이름이 겹치면 이름 칸 아래에 알리고 저장하지 않는다' (!$d.Done -and $d.NameError.Text -ceq '같은 이름의 컬럼이 있습니다.' -and $d.NameError.Visibility -eq 'Visible' -and [object]::ReferenceEquals($d.NameError.Parent,$d.Name.Parent) -and $d.ErrorText.Visibility -eq 'Collapsed')
    & $module { [void](Set-WtTicketListOptions @{View=@('status')}) }
    $d.Name.Text='협력사 영업'
    Assert-WtTest '이름을 고치면 이유가 사라진다 · 같은 글의 말풍선은 없다' ($d.NameError.Visibility -eq 'Collapsed' -and ![Windows.Controls.Validation]::GetHasError($d.Name) -and ![Windows.Controls.ToolTipService]::GetIsEnabled($d.Name))
    Assert-WtTest '사람 컬럼 추가 · 표시를 바꿔 둔 목록에도 바로 보인다' ((& $save $d) -and '협력사 영업' -in $ui.VisibleColumns.Name -and '협력사 영업' -in @(Get-WtTestTexts $su.Table))
    & $module { [void](Set-WtTicketListOptions @{View=$null}) }

    $d=New-WtTicketColumnDialogForTest $manager
    Assert-WtTest '사람 컬럼 편집 · 이름과 쓰는 곳만' ($d.Usage.Text -ceq '티켓 1개, 연락처 1명' -and $d.Choice.Visibility -eq 'Collapsed' -and !$d.Kinds -and $d.Remove.IsEnabled)
    $spy.Setting=$null
    $d.Name.Text='고객 담당'
    Assert-WtTest '이름 바꾸기 · 알림과 목록 이름' ((& $save $d) -and $spy.Setting -ceq "「담당」 컬럼의 이름을 「고객 담당」으로 바꿨습니다." -and '고객 담당' -in $ui.VisibleColumns.Name)
    & $spy.SettingUndo.Do $spy.SettingUndo.Value
    Assert-WtTest '이름 바꾸기 실행 취소' ('담당' -in $ui.VisibleColumns.Name -and '고객 담당' -notin @(Get-WtTestTexts $su.Table))
    $d=New-WtTicketColumnDialogForTest class1; $d.Name.Text='대상 기관'
    Assert-WtTest '고르기 컬럼의 이름을 바꿔도 같은 알림' ((& $save $d) -and $spy.Setting -ceq "「대상」 컬럼의 이름을 「대상 기관」으로 바꿨습니다.")
    & $spy.SettingUndo.Do $spy.SettingUndo.Value
    $d=New-WtTicketColumnDialogForTest requester
    Assert-WtTest '요청자는 삭제할 수 없고 이유를 보인다' (!$d.Remove.IsEnabled -and $d.Remove.ToolTip -like '*삭제할 수 없습니다.' -and [Windows.Controls.ToolTipService]::GetShowOnDisabled($d.Remove))
    $d=New-WtTicketColumnDialogForTest $manager
    Invoke-TicketClick $d.Remove
    Assert-WtTest '사람 컬럼 삭제 · 남은 티켓 수를 알린다' ($spy.Setting -ceq "「담당」 컬럼을 삭제했습니다. 티켓 1개에 남아 있습니다." -and '담당' -notin $ui.VisibleColumns.Name)
    Open-WtTicketPage $asked
    $p=Get-TicketTestDetail
    Assert-WtTest '티켓에는 그 역할 이름으로 남아 있다' ((Get-TicketTestPeople $p) -like '*담당=이영주')
    & $spy.SettingUndo.Do $spy.SettingUndo.Value
    Assert-WtTest '삭제 실행 취소 · 열린 티켓도 바로' ((Get-TicketTestPeople $p) -like '*담당=이영주,*' -and $su.Rows[$manager])
    [void](& $addon.PageKey Escape None)
}

# ---- 12. 키
function Test-TicketKeys {
    Assert-WtTest '목록 T · R · Ctrl+F' ((& $addon.PageKey T None) -and (Get-TicketTestPage) -ceq 'templates' -and (& $addon.PageKey Escape None) -and
        (& $addon.PageKey R None) -and (Get-TicketTestPage) -ceq 'reply' -and (& $addon.PageKey Escape None) -and (& $addon.PageKey F Control))
    $spy.Focus=[Windows.Controls.TextBox]::new()
    Assert-WtTest '글을 치는 중에는 글자 키를 듣지 않는다' (!(& $addon.PageKey T None) -and !(& $addon.PageKey R None) -and (Get-TicketTestPage) -ceq 'list')
    $spy.Focus=[Windows.Controls.ComboBox]::new()
    Assert-WtTest '고르기 칸에서도 듣지 않는다' (!(& $addon.PageKey T None))
    $spy.Focus=$null
    Invoke-TicketClick $ui.Filter
    Assert-WtTest '펼침이 열려 있으면 페이지 키를 듣지 않는다' (!(& $addon.PageKey T None) -and !(& $addon.PageKey Escape None))
    & $module { Close-WtFly $script:ui.FilterFly }
    Open-WtTicketPage $ticket
    $spy.Relation=$null; $spy.Editor=$null
    Assert-WtTest '티켓 E · L · Ctrl+Shift+O' ((& $addon.PageKey E None) -and $spy.Editor.Mode -eq 'edit' -and (& $addon.PageKey L None) -and $spy.Relation -and (& $addon.PageKey O 'Control, Shift') -and $spy.Path -eq (Get-WtTicketPath $ticket))
    Assert-WtTest '한글 입력 중에도 글자 키가 듣는다' ((& $module { Invoke-WtTicketsKey R None -Ime }) -and (Get-TicketTestPage) -ceq 'reply')
    [void](& $addon.PageKey Escape None); [void](& $addon.PageKey Escape None)
    $topics=@($addon.Shortcuts | ForEach-Object { $_[2] } | Select-Object -Unique)
    Assert-WtTest '단축키 주제와 도움말' (($topics -join ',') -ceq '목록,티켓,연락처,응답 폼,편집 창' -and $addon.Help.Count -ge 4 -and !@($addon.Help | Where-Object { $_ -match '분류 관리|더 보기' }).Count)
}

try {
    foreach ($file in Get-ChildItem $PSScriptRoot -Filter '*.psm1' | Sort-Object FullName) {
        Import-Module $file.FullName -Force -DisableNameChecking
        $raw=Get-Content $file.FullName -Raw
        Assert-WtTest "색 · 글꼴 상수 없음 · $($file.Name)" ($raw -notmatch '#[0-9A-Fa-f]{6}|Malgun|Segoe|Consolas')
        Assert-WtTest "공통 파일 열기와 작업 통로 · $($file.Name)" ($raw -notmatch
            'Invoke-Item|explorer\.exe|\[RunspaceFactory\]|\[PowerShell\]::Create|\[.*?Thread\]::new|Task\]::Run')
        Assert-WtTest "회사 고유 낱말 없음 · $($file.Name)" ($raw -notmatch '계열사')
    }
    $addon=Get-WtAddon tickets
    $module=Get-Module Tickets
    $reads=& (Get-Module Storage) { $script:storeGeneration }
    Assert-WtTest '등록 · 첫 배지 조회는 저장소를 열지 않는다' (
        $addon.Id -eq 'tickets' -and $addon.Group -eq '일과' -and $addon.Order -eq 25 -and $addon.Icon -eq 0xE9D5 -and
        $null -eq (& $addon.Badge) -and $reads -eq (& (Get-Module Storage) { $script:storeGeneration }))
    if (!(Test-WtTestWpf)) { Write-Host 'SKIP 숨김 화면 검사 (별도 STA 실행에서 확인)'; return }

    $view=New-WtTestView tickets
    Mount-TicketTestView $view
    Assert-WtTest '화면 생성과 배치만으로는 읽지 않는다' ($reads -eq (& (Get-Module Storage) { $script:storeGeneration }))
    $ui=& $module { $script:ui }
    $spy=@{Choice='cancel'; Asked=0; Calendar=0; Modifiers='None'}
    foreach ($name in 'Tickets','TicketEdit','TicketPage','TicketReply','TicketSetup','TicketPeople') {
        & (Get-Module $name) { param($state)
            $script:probe=$state
            function script:Read-WtSaveChoice($Text) { $script:probe.Asked++; $script:probe.Message=$Text; $script:probe.Choice }
            function script:Get-WtKeyModifiers { [Windows.Input.ModifierKeys]::($script:probe.Modifiers) }
            function script:Open-WtDayPicker($Picker,$Selected,$Today) { $script:probe.Calendar++; & $Picker.OnPick $Today }
            function script:Open-WtPath($Path,[string]$NotFound) { $script:probe.Path=$Path; $script:probe.NotFound=$NotFound }
            function script:Open-WtButtonMenu($Button,[switch]$Right) { $script:probe.Menu=$Button }
            function script:Show-WtConfirm($Title) { $script:probe.Confirm=$Title; $script:probe.Accept }
            function script:Read-WtName { $script:probe.Name }
            function script:Show-WtSettingNotice($Text,$OnUndo,$Value) { $script:probe.Setting=$Text; $script:probe.SettingUndo=@{Do=$OnUndo; Value=$Value} }
        } $spy
    }
    & (Get-Module Ui) { param($state) $script:keyProbe=$state; function script:Get-WtKeyModifiers { [Windows.Input.ModifierKeys]::($script:keyProbe.Modifiers) } } $spy
    & (Get-Module TicketEdit) { function script:Show-WtModal($Window) { $script:probe.Editor=$Window.Tag; if ($script:probe.Act) { & $script:probe.Act $Window.Tag } } }
    & (Get-Module TicketSetup) { function script:Show-WtModal($Window) { $script:probe.Column=$Window.Tag } }
    & $module { function script:Get-WtTicketFocusNow { $script:probe.Focus } }
    & (Get-Module TicketReply) { $script:setClipboardData={ param($Data) $script:probe.Clip=$Data }; $script:setClipboardText={ param($Text) $script:probe.ClipText=$Text } }
    & (Get-Module TicketPage) {
        function script:Get-WtClipboardPayload($Data) { $script:probe.Payload }
        function script:Get-WtTicketFocus { $script:probe.Focus }
        function script:Open-WtTicketFileDialog { $script:probe.Picked }
        function script:Set-WtTicketClipboardText($Text) { $script:probe.Copied=$Text }
        function script:Show-WtTicketNote($Page,[int]$Index) { $line=$Page.Detail.Checks[$Index]; $script:probe.Notes++; $script:probe.Note=@{Title=$line.text; Text=$line.note} }
        function script:Show-WtTicketRelationDialog($Page) { $script:probe.Relation=New-WtTicketRelationDialog $Page }
    }
    & $module { function script:Show-WtTicketRelationDialog($Page) { $script:probe.Relation=New-WtTicketRelationDialog $Page } }

    # 읽지 못한 자료: 이유와 다시 시도만
    [IO.File]::WriteAllText((Join-Path $test.Data 'tickets.json'),'{')
    & $addon.Refresh $view
    Sync-TicketTestView $view
    $retry=Get-WtVisualChild $ui.Empty ([Windows.Controls.Button])
    Assert-WtTest '손상된 목록 · 오류 이유와 다시 시도' ($retry.Content -eq '다시 시도' -and !$ui.Add.IsEnabled -and !$ui.Filter.IsEnabled -and
        $ui.Empty.Visibility -eq 'Visible' -and @(Get-WtTestTexts $ui.Empty).Count -gt 0)
    $stamp='2026-12-20T09:00:00+09:00'
    $fixture=@(foreach ($i in 1..10000) {
        @{ id=$i.ToString('D6'); title="확인 $i"; created=$stamp; edited=$stamp; requester=''; rev=0
            status=($i%2 ? 'open' : 'done'); due='2020-01-01'; done=($i%2 ? $null : $stamp); class1='a'; class2='x'; template=$null; related=@(); files=0; deleted=$null }
    })
    $fixture[0].due=[datetime]::Today.ToString('yyyy-MM-dd'); $fixture[2].due=[datetime]::Today.AddDays(2).ToString('yyyy-MM-dd'); $fixture[4].due=$null
    $axes=@(@{key='class1';name='대상';items=@(@{id='a';name='A'},@{id='b';name='B'},@{id='old';name='옛 항목';removed=$true})},
        @{key='class2';name='종류';items=@(@{id='x';name='요청'},@{id='y';name='작업';removed=$false})})
    $columns=@(@{key='class3';name='상세';parent='class2';items=@(@{id='x1';name='계정';parent='x'},@{id='x2';name='권한';parent='x'},@{id='y1';name='점검';parent='y'})})
    $templates=@(@{id='t2';name='추가';class1='a';class2='y';checks=@('확인')},
        @{id='t1';name='기본';class1='a';class2='x';class3='x1';checks=@('접수','회신');notes=@(@{check='접수';note="**주의** 먼저 확인`n자세히"});updated=$stamp},
        @{id='old';name='삭제됨';checks=@();deleted=$stamp})
    [IO.File]::WriteAllText((Join-Path $test.Data 'tickets.json'),(@{schema=1;next=10001;items=$fixture} | ConvertTo-Json -Depth 5 -Compress))
    [IO.File]::WriteAllText((Join-Path $test.Data 'ticket-setup.json'),'{')
    Invoke-TicketClick $retry
    Sync-TicketTestView $view
    Assert-WtTest '설정 읽기 오류 · 동작 단추 비활성' (!$ui.Templates.IsEnabled -and !$ui.Replies.IsEnabled -and $ui.Empty.Visibility -eq 'Visible' -and (& $addon.PageKey T None) -and (Get-TicketTestPage) -ceq 'list')
    $retry=Get-WtVisualChild $ui.Empty ([Windows.Controls.Button])
    [IO.File]::WriteAllText((Join-Path $test.Data 'ticket-setup.json'),(@{schema=1;classes=$axes;columns=$columns;items=$templates} | ConvertTo-Json -Depth 6 -Compress))
    [void][IO.Directory]::CreateDirectory((Join-Path $test.Data tickets))
    [IO.File]::WriteAllText((Join-Path $test.Data 'tickets/000007.json'),(@{schema=1;items=@();checks=@();ticket=$fixture[6]} | ConvertTo-Json -Depth 5 -Compress))
    Invoke-TicketClick $retry
    Sync-TicketTestView $view
    $data=& $module { $script:data }
    $list=$ui.List
    $panel=Get-WtVisualChild $list ([Windows.Controls.VirtualizingStackPanel])
    Assert-WtTest '1만 건 · 실제 행 1~60개 · 재활용' ($list.Items.Count -eq 10000 -and $panel.Children.Count -in (1..60) -and
        [Windows.Controls.VirtualizingPanel]::GetVirtualizationMode($list) -eq 'Recycling') "$($panel.Children.Count)개"
    $sw=[Diagnostics.Stopwatch]::StartNew()
    & $module { Update-WtTicketList }
    $sw.Stop()
    Sync-TicketTestView $view
    Write-Host "1만 건 전체 목록 갱신 반환 $($sw.ElapsedMilliseconds) ms · 배치 후 시각 행 $($panel.Children.Count)개"
    Assert-WtTest '1만 건 전체 목록 갱신이 150ms 안에 반환한다' ($sw.ElapsedMilliseconds -le 150)
    Sync-TicketTestView $view

    Test-TicketList
    Test-TicketEditor
    Test-TicketDetailSide
    Test-TicketRecords
    Test-TicketDetailEdit
    Test-TicketTemplates
    Test-TicketSettings
    Test-TicketReply
    Test-TicketPeople
    Test-TicketContacts
    Test-TicketPeopleSettings
    Test-TicketKeys
    Write-Host '티켓 화면 검사 PASS'
} finally {
    if ($addon.OnExit) { & $addon.OnExit }
    foreach ($source in $sources) { $source.RootVisual=$null; $source.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
