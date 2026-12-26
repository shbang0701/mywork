<#
.SYNOPSIS
    가짜 카드·달력 출처와 시험 저장소로 홈 배치·달 이동·바로 가기 상태를 확인한다.
.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/home/Test-Home.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'Home.psm1') -Force -DisableNameChecking
$test = New-WtTestData 'home'
$module = Get-Module Home
try {
    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 홈 화면 (Windows STA에서만)'; return }
    Register-WtAddon -Id 'test-before' -Title '앞' -NewView { New-WtText '가짜' } -HomeCard { New-WtText '앞 카드' } -HomeSlot main -HomeOrder 10
    Register-WtAddon -Id 'test-after' -Title '뒤' -NewView { New-WtText '가짜' } -HomeCard { New-WtText '뒤 카드' } -HomeSlot main -HomeOrder 30
    Register-WtAddon -Id 'test-side' -Title '옆' -NewView { New-WtText '가짜' } -CalendarHost -HomeCard { New-WtText '옆 카드' } -HomeSlot side -HomeOrder 20
    Register-WtAddon -Id 'test-head' -Title '머리' -NewView { New-WtText '가짜' } -HomeCard { New-WtText '머리 줄' } -HomeSlot head -HomeOrder 10
    $view = New-WtTestView home
    & $module { Update-WtHomeView }
    $layout = & $module { $script:layout }
    $held = @($layout.Head.Children[0],$layout.Main.Children[1],$layout.Side.Children[1])
    Set-WtSetting -UiState 'test.last' 'last' -Deferred
    & $module { Update-WtHomeView }
    Assert-WtTest '같은 자료로 홈에 다시 들어오면 세 구역의 카드를 유지한다' (
        [object]::ReferenceEquals($held[0],$layout.Head.Children[0]) -and [object]::ReferenceEquals($held[1],$layout.Main.Children[1]) -and
        [object]::ReferenceEquals($held[2],$layout.Side.Children[1]))
    $view.Measure([Windows.Size]::new(1080,744)); $view.Arrange([Windows.Rect]::new(0,0,1080,744)); $view.UpdateLayout()
    Assert-WtTest '홈: 카드 사이 8 · 오른쪽 320 · 머리 · main · side 자리와 순서' ($layout.Main.Parent.ColumnDefinitions[1].Width.Value -eq 8 -and $layout.Main.Parent.ColumnDefinitions[2].Width.Value -eq 320 -and $layout.Main.Children.Count -eq 3 -and
        (Get-WtTestTexts $layout.Main.Children[0]) -ceq '앞 카드' -and (Get-WtTestTexts $layout.Main.Children[2]) -ceq '뒤 카드' -and (Get-WtTestTexts $layout.Side.Children[1]) -ceq '옆 카드' -and
        $layout.Title.Text -and (Get-WtTestTexts $layout.Head.Children[0]) -ceq '머리 줄')
    Assert-WtTest '홈: 바로 가기 비어 있음은 한 줄' ((Get-WtTestTexts $layout.Main.Children[1]) -contains '자주 연 항목이 여기에 표시됩니다')
    $calendar = $layout.Side.Children[0]
    Assert-WtTest '홈: 작은 달력 7열 6주 · 40×32 42칸 · 색 설명' ($calendar.Child.Children[2].Columns -eq 7 -and $calendar.Child.Children[2].Rows -eq 6 -and
        $calendar.Child.Children[2].Children.Count -eq 42 -and $calendar.Child.Children[2].ActualWidth -eq 280 -and $calendar.Child.Children[2].ActualHeight -eq 192 -and
        (@(Get-WtTestTexts $calendar.Child.Children[3]) -join ',') -ceq '업무외,휴가,휴무일')
    # 카드는 양쪽 모두 내용 높이다: 마지막 카드도 늘어나지 않고 그 아래로 창 바탕이 보인다. 창이 낮으면 화면 전체가 스크롤된다
    $setPlace = { param($Height) $view.Measure([Windows.Size]::new(1080, $Height)); $view.Arrange([Windows.Rect]::new(0, 0, 1080, $Height)); $view.UpdateLayout() }
    $readColumn = { param($Panel) $last = $Panel.Children[$Panel.Children.Count - 1]; $bottom = $last.TranslatePoint([Windows.Point]::new(0, $last.ActualHeight), $view).Y
        [pscustomobject]@{ Last = $last; Bottom = $bottom; Natural = [Math]::Abs($last.ActualHeight + $last.Margin.Top + $last.Margin.Bottom - $last.DesiredSize.Height) -lt 1 } }
    Set-WtSetting 'addons.disabled' @('test-after', 'test-side')   # 바로 가기 · 작은 달력이 마지막 카드가 되게 한다
    foreach ($i in 1, 2) { Add-WtUse -Page test-before -Key "few-$i" -Title "적은 항목 $i" -Sub '시험' }
    & $module { Update-WtHomeView }; & $setPlace 744
    $mainEnd = & $readColumn $layout.Main; $sideEnd = & $readColumn $layout.Side
    $gap = $layout.Main.Children[1].TranslatePoint([Windows.Point]::new(0, 0), $layout.Main).Y - $layout.Main.Children[0].ActualHeight
    Assert-WtTest '홈: 바로 가기 2개면 왼쪽 · 오른쪽 마지막 카드가 내용 높이에서 끝나고 아래는 비며, 카드 사이는 8' (
        (Get-WtTestTexts $mainEnd.Last) -contains '바로 가기' -and $mainEnd.Natural -and $mainEnd.Last.ActualHeight -lt 140 -and $mainEnd.Bottom -lt 400 -and
        $sideEnd.Natural -and $sideEnd.Last.ActualHeight -gt 280 -and $sideEnd.Bottom -lt 500 -and [Math]::Abs($gap - 8) -lt 0.5 -and $view.ScrollableHeight -eq 0) (
        "왼쪽 $($mainEnd.Last.ActualHeight) 끝 $($mainEnd.Bottom) · 오른쪽 $($sideEnd.Last.ActualHeight) 끝 $($sideEnd.Bottom) · 사이 $gap · 스크롤 $($view.ScrollableHeight)")
    & $setPlace 260
    Assert-WtTest '홈: 창이 카드보다 낮으면 화면 전체가 스크롤되고 카드 높이는 그대로' ($view.ScrollableHeight -gt 0 -and $layout.Side.Children[0].ActualHeight -eq $sideEnd.Last.ActualHeight) "$($view.ScrollableHeight)"
    Set-WtSetting 'addons.disabled' @(); & $module { Update-WtHomeView }; & $setPlace 744
    $calendar = $layout.Side.Children[0]
    Assert-WtTest '홈: 날짜 제목은 문장 모양 · 홈 표시(IsHome)로 등록' ($layout.Title.Text -ceq (Format-WtDate ([datetime]::Today) -Kind text) -and $layout.Title.Text -cmatch '^\d+월 \d+일 .요일$' -and (Get-WtAddon -Id home).IsHome) $layout.Title.Text
    $firstCell=$calendar.Child.Children[2].Children[0]
    $firstDate=$firstCell.Tag.Date
    $oldMonth = & $module { $script:month }
    $previous = $calendar.Child.Children[0].Children[1].Children[0]
    $previous.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Button]::ClickEvent))
    Assert-WtTest '홈: 이전 달 단추가 달력만 이동' ((& $module { $script:month }) -eq $oldMonth.AddMonths(-1))
    Assert-WtTest '홈 달 이동 · 42칸 틀을 유지하고 날짜와 입력 대상을 교체한다' (
        [object]::ReferenceEquals($firstCell,$layout.Side.Children[0].Child.Children[2].Children[0]) -and
        $firstCell.Tag.Date -ne $firstDate -and [int]$firstCell.Content.Child.Text -eq $firstCell.Tag.Date.Day)
    # 사용한 항목 10개 중 최대 8개를 2열로 놓고, 고정하면 즉시 순서가 바뀐다.
    for ($i = 0; $i -lt 10; $i++) { Add-WtUse -Page test-before -Key ([string]$i) -Title ("항목 $i") -Sub '시험' }
    & $module { Update-WtHomeView }
    $grid = $layout.Main.Children[1].Child.Children[1]
    Assert-WtTest '홈: 바로 가기 2열 · 최대 8개 · 폭에 맞춘 높이 48' ($grid.Children.Count -eq 8 -and [Windows.Controls.Grid]::GetColumn($grid.Children[1]) -eq 2 -and $grid.ColumnDefinitions[0].Width.IsStar -and $grid.Children[0].Height -eq 48)
    $last = $grid.Children[7].Tag
    $otherCard = $layout.Main.Children[0]
    $menuItem = New-WtHomePinMenuItem $last -OnChange { & (Get-Module Home) { Update-WtHomeView } }
    $menuItem.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.MenuItem]::ClickEvent))
    Assert-WtTest '홈: 고정 메뉴는 저장하고 바로 다시 그린다' ((Test-WtHomePin $last.Page $last.Key) -and $layout.Main.Children[1].Child.Children[1].Children[0].Tag.Key -ceq $last.Key)
    $links = $layout.Links
    $tiles = $links.Card.Child
    $links.ReadView.Version = '지난 분'
    & $module { Update-WtHomeView }
    Assert-WtTest '고정은 바로 가기만 고치고 다음 분에 같은 결과면 타일도 그대로 쓴다' (
        [object]::ReferenceEquals($otherCard,$layout.Main.Children[0]) -and [object]::ReferenceEquals($tiles,$links.Card.Child))
    $beforeTab = Get-WtAddon -Id test-before
    $beforeTab.ShortcutExists = { param($Key) $Key -cne $last.Key }.GetNewClosure()
    $links.ReadView.Version = '지난 분'
    & $module { Update-WtHomeView }
    Assert-WtTest '저장 없이 사라진 대상은 다음 분에 바로 가기에서만 빠진다' (
        $last.Key -notin $links.Card.Tag.Key -and [object]::ReferenceEquals($otherCard,$layout.Main.Children[0]))
    $beforeTab.ShortcutExists = $null
    # 연 뒤 이름이 바뀐 항목: 탭이 -ShortcutTitle로 지금 이름을 알려 주면 그 이름을 그린다. 비거나 실패하면 연 때 이름(기록은 고치지 않음)
    Register-WtAddon -Id 'test-named' -Title '이름' -NewView { New-WtText '가짜' } -ShortcutTitle { param($Key) switch ($Key) { 'renamed' { '바뀐 이름' } 'blank' { '' } 'broken' { throw '실패' } } }
    foreach ($k in 'renamed', 'blank', 'broken') { Add-WtUse -Page test-named -Key $k -Title "연 때 $k" -Sub '시험' }
    $named = @{}; foreach ($s in @(Get-WtShortcuts -Max 200 | Where-Object Page -ceq 'test-named')) { $named[$s.Key] = $s.Title }
    & $module { Update-WtHomeView }
    $namedTile = @($layout.Main.Children[1].Child.Children[1].Children | Where-Object { $_.Tag.Key -ceq 'renamed' })[0]
    $stored = @((Open-WtStore 'shortcuts' 1).Items | Where-Object { $_.page -ceq 'test-named' -and $_.key -ceq 'renamed' })[0]
    Assert-WtTest '홈 바로 가기: 탭이 알려 준 지금 이름으로 그림 · 비거나 실패하면 연 때 이름 · 기록은 그대로 (메모 이름 바꿈, 11-22 실사용 9)' (
        $named.renamed -ceq '바뀐 이름' -and $named.blank -ceq '연 때 blank' -and $named.broken -ceq '연 때 broken' -and
        $namedTile -and (@(Get-WtTestTexts $namedTile) -contains '바뀐 이름') -and $stored.title -ceq '연 때 renamed') "$($named.renamed) / $($named.blank) / $($named.broken)"
    # 빈 시간 막대 · 지금 선 · 두 겹/넘침은 가짜 대상으로만 본다.
    $date = [datetime]::Today
    $timeline = New-WtTimeline @() $date test-before
    Update-WtTimelineNow $timeline.Timeline $date.AddHours(12)
    Assert-WtTest '시간 막대: 빈 상태에도 막대 · 지금 선 2×28 · 업무시간 기준 범위' ((Get-WtTestTexts $timeline.Card) -contains '오늘 일정 없음' -and
        $timeline.Timeline.Tag.Line.Width -eq 2 -and $timeline.Timeline.Tag.Line.Height -eq 28 -and $timeline.Timeline.Tag.Line.Visibility -eq 'Visible' -and
        $timeline.Timeline.Tag.Start -eq 480 -and $timeline.Timeline.Tag.End -eq 1200)
    $events = @(1..3 | ForEach-Object { [pscustomobject]@{ Id = [string]$_; Title = "겹침 $_"; Start = $date.AddHours(10); End = $date.AddHours(11); AllDay = $false; Alarm = $false; ToolTip = "상세 $_" } })
    $timeline = New-WtTimeline $events $date test-before
    $bars = @($timeline.Timeline.Children | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Visibility -eq 'Visible' })
    Assert-WtTest '시간 막대: 겹침은 두 줄 · 그 이상 +n · 상세 툴팁' ($bars.Count -eq 2 -and $bars[0].ToolTip -ceq '상세 1' -and (Get-WtTestTexts $timeline.Card) -contains '+1')
    $outside = [pscustomobject]@{ Id = 'outside'; Title = '양 끝 밖'; Start = $date.AddHours(7); End = $date.AddHours(21); AllDay = $false; Alarm = $false; ToolTip = '양 끝 밖 상세' }
    $timeline = New-WtTimeline @($outside) $date test-before
    $bar = @($timeline.Timeline.Children | Where-Object { $_ -is [Windows.Controls.Button] })[0]
    Assert-WtTest '시간 막대: 범위 양 끝 밖 일정은 양쪽 끝 표시' ($bar.Width -eq 584 -and $bar.Content.Width -eq 584 -and $bar.Content.Children.Count -eq 2 -and $bar.Content.Children[0].HorizontalAlignment -eq 'Left' -and $bar.Content.Children[1].HorizontalAlignment -eq 'Right')
    $timeline.Timeline.Measure([Windows.Size]::new(400, 116)); $timeline.Timeline.Arrange([Windows.Rect]::new(0, 0, 400, 116)); $timeline.Timeline.UpdateLayout()
    Assert-WtTest '시간 막대: 카드 폭이 바뀌면 막대도 그 폭에 맞춘다' ($bar.Width -eq 400 -and $bar.Content.Width -eq 400)
    # 지난 일정 · 다음 일정 · 뒤 일정을 지금 시각으로 나눈다.
    $day = @(9, 13, 15 | ForEach-Object { [pscustomobject]@{ Id = [string]$_; Title = "일정 $_"; Start = $date.AddHours($_); End = $date.AddHours($_ + 1); AllDay = $false; Alarm = $false; ToolTip = "상세 $_" } })
    $timeline = New-WtTimeline $day $date test-before
    Update-WtTimelineNow $timeline.Timeline $date.AddHours(12).AddMinutes(20)
    $weights = @($timeline.Timeline.Tag.Events | ForEach-Object { [string]$_.Caption.FontWeight }) -join ','
    Assert-WtTest '시간 막대: 다음 일정 하나만 굵게' ($weights -ceq 'Normal,SemiBold,Normal') $weights
    $spacingItems = @(9,11 | ForEach-Object { [pscustomobject]@{ Id = "gap-$_"; Title = '점검'; Start = $date.AddHours($_); End = $date.AddHours($_).AddMinutes(10); AllDay = $false; Alarm = $false; ToolTip = '점검 상세' } })
    $spacing = (New-WtTimeline $spacingItems $date test-before).Timeline
    $spacing.Measure([Windows.Size]::new(600,116)); $spacing.Arrange([Windows.Rect]::new(0,0,600,116)); $spacing.UpdateLayout()
    $state = $spacing.Tag; $first = $state.Events[0]; $second = $state.Events[1]
    $first.Caption.Measure([Windows.Size]::new([double]::PositiveInfinity,[double]::PositiveInfinity))
    $firstRight = [Windows.Controls.Canvas]::GetLeft($first.Caption) + $first.Caption.DesiredSize.Width
    foreach ($gap in 11.5,12.5) {
        $second.Start = $state.Start + ($firstRight + $gap) / 600 * ($state.End - $state.Start); $second.End = $second.Start + 10
        Set-WtTimelineLayout $spacing
        Assert-WtTest "시간 막대 이름 최소 간격 12: 간격 $gap 의 줄 배치" ($second.Caption.Visibility -eq 'Visible' -and [Windows.Controls.Canvas]::GetTop($second.Caption) -eq $(if ($gap -lt 12) { 88 } else { 70 }))
    }
    $captionItems = @(
        @('14:05','14:50','백업 로그 일일 점검'), @('15:20','16:10','SRV-01 펌웨어 적용 및 서비스 확인'),
        @('16:35','17:15','방화벽 정책 변경 검토'), @('17:45','18:25','주간 인프라 운영 보고')
    ) | ForEach-Object { [pscustomobject]@{ Id = $_[0]; Title = $_[2]; Start = $date.Add([timespan]::Parse($_[0])); End = $date.Add([timespan]::Parse($_[1])); AllDay = $false; Alarm = $false; ToolTip = $_[2] } }
    $captions = (New-WtTimeline $captionItems $date test-before).Timeline
    $captions.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $captions.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    foreach ($width in 600,856) {
        $captions.Measure([Windows.Size]::new($width,116)); $captions.Arrange([Windows.Rect]::new(0,0,$width,116)); $captions.UpdateLayout()
        Update-WtTimelineNow $captions $date.AddHours(15).AddMinutes(35)
        $gapOk = $true
        foreach ($top in 70,88) {
            $visible = @($captions.Tag.Events | Where-Object { $_.Caption.Visibility -eq 'Visible' -and [Windows.Controls.Canvas]::GetTop($_.Caption) -eq $top } | Sort-Object { [Windows.Controls.Canvas]::GetLeft($_.Caption) })
            for ($i = 1; $i -lt $visible.Count; $i++) {
                $left = $visible[$i-1].Caption; $right = $visible[$i].Caption
                $gapOk = $gapOk -and [Windows.Controls.Canvas]::GetLeft($right) - [Windows.Controls.Canvas]::GetLeft($left) - $left.DesiredSize.Width -ge 12
            }
        }
        Assert-WtTest "시간 막대 이름: 폭 $width 에서 같은 줄 간격 12 이상 · 넓은 창 마지막 이름 생략 유지" ($gapOk -and ($width -ne 856 -or $captions.Tag.Events[3].Caption.Visibility -eq 'Collapsed'))
    }
    # 11-22 실사용 보고 3: 20시 가까이 · 범위 밖 일정 이름은 오른쪽 끝에 맞추고, 두 줄 다 겹치면 생략, +n · 알람 종도 막대 범위 안.
    # 1분마다 다시 놓아도 같은 자리여야 한다(접힌 이름을 폭 0으로 재면 다시 놓을 때마다 보이는 이름이 번갈아 바뀌었다).
    # 값이 아니라 배치(Measure · Arrange) 뒤 글 · 아이콘이 실제로 놓인 자리로 본다
    $endItems = @(
        @('17:23', '17:53', '백업 로그 일일 점검', $false), @('18:38', '19:38', 'SRV-01 펌웨어 적용 및 서비스 확인', $true),
        @('19:30', '20:30', 'SRV-03 디스크 교체', $true), @('19:53', '20:20', '방화벽 정책 변경 검토', $false), @('21:03', '21:30', '주간 인프라 운영 보고', $false)
    ) | ForEach-Object { [pscustomobject]@{ Id = $_[0]; Title = $_[2]; Start = $date.Add([timespan]::Parse($_[0])); End = $date.Add([timespan]::Parse($_[1])); AllDay = $false; Alarm = $_[3]; ToolTip = $_[2] } }
    $placeOf = { param($Element) $p = $Element.TranslatePoint([Windows.Point]::new(0, 0), $endLine); [pscustomobject]@{ L = $p.X; R = $p.X + $Element.ActualWidth; T = $p.Y } }
    $readEnd = {
        $s = $endLine.Tag
        $names = @($s.Events | Where-Object { $_.Caption.Visibility -eq 'Visible' } | ForEach-Object { $r = & $placeOf $_.Caption; $r | Add-Member Id $_.Entry.Id -PassThru })
        $bells = @($s.Events | Where-Object { $_.Alarm -and $_.Alarm.Visibility -eq 'Visible' } | ForEach-Object { $r = & $placeOf $_.Alarm; $r | Add-Member Id $_.Entry.Id -PassThru })
        $more = if ($s.More.Visibility -eq 'Visible') { & $placeOf $s.More }
        [pscustomobject]@{ Names = $names; Bells = $bells; More = $more
            Key = (@($names | ForEach-Object { "$($_.Id)@$([Math]::Round($_.L, 1)),$($_.T)" }) + @($bells | ForEach-Object { "종$($_.Id)@$([Math]::Round($_.L, 1))" }) + @("+n@$(if ($more) { [Math]::Round($more.L, 1) })")) -join ' ' }
    }
    $endProblems = [System.Collections.Generic.List[string]]::new()
    $endAligned = 0   # 오른쪽 끝을 넘을 이름을 끝에 맞춰 보인 횟수(끝 맞춤이 실제로 일어났는지)
    # 보고 그림의 두 경우: 19:30 일정이 없으면 21:03 막대가 둘째 줄에 보이고, 있으면 셋째라 +1로 묶인다
    foreach ($set in @(@($endItems | Where-Object Id -ne '19:30'), $endItems)) {
      $endLine = (New-WtTimeline $set $date test-before).Timeline
      $endLine.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $endLine.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
      foreach ($width in 600, 1000, 1500) {
        foreach ($now in '18:53', '18:54', '19:28', '19:38') {
            $endLine.Measure([Windows.Size]::new($width, 116)); $endLine.Arrange([Windows.Rect]::new(0, 0, $width, 116)); $endLine.UpdateLayout()
            Update-WtTimelineNow $endLine $date.Add([timespan]::Parse($now)); $endLine.UpdateLayout()
            $first = & $readEnd
            Set-WtTimelineLayout $endLine; $endLine.UpdateLayout(); $second = & $readEnd
            Set-WtTimelineLayout $endLine; $endLine.UpdateLayout(); $third = & $readEnd
            $where = "일정 $($set.Count)개 폭 $width $now"
            $endAligned += @($second.Names | Where-Object { [Math]::Abs($_.R - $width) -lt 0.5 }).Count
            if ($first.Key -cne $second.Key -or $second.Key -cne $third.Key) { $endProblems.Add("$where 다시 놓으면 바뀜: [$($first.Key)] → [$($second.Key)] → [$($third.Key)]") }
            foreach ($n in $second.Names) { if ($n.L -lt -0.5 -or $n.R -gt $width + 0.5) { $endProblems.Add("$where 이름 $($n.Id) 범위 밖 $([Math]::Round($n.L, 1))..$([Math]::Round($n.R, 1))") } }
            foreach ($line in @($second.Names | Group-Object T)) {
                $row = @($line.Group | Sort-Object L)
                for ($i = 1; $i -lt $row.Count; $i++) { if ($row[$i].L - $row[$i - 1].R -lt 11.5) { $endProblems.Add("$where 이름 $($row[$i - 1].Id)·$($row[$i].Id) 간격 $([Math]::Round($row[$i].L - $row[$i - 1].R, 1))") } }
                if ($second.More -and [Math]::Abs([double]$line.Name - $second.More.T) -lt 0.5) {
                    foreach ($n in $row) { if ($n.R + 11.5 -gt $second.More.L) { $endProblems.Add("$where 이름 $($n.Id)가 +n에 붙음 $([Math]::Round($n.R, 1)) / +n $([Math]::Round($second.More.L, 1))") } }
                }
            }
            if ($second.More -and $second.More.R -gt $width + 0.5) { $endProblems.Add("$where +n 범위 밖") }
            foreach ($b in $second.Bells) { if ($b.L -lt -0.5 -or $b.R -gt $width + 0.5) { $endProblems.Add("$where 알람 종 $($b.Id) 범위 밖 $([Math]::Round($b.L, 1))..$([Math]::Round($b.R, 1))") } }
        }
      }
    }
    Assert-WtTest '시간 막대 끝(보고 3): 20시 근처 · 범위 밖 이름은 끝 맞춤 · 겹치면 생략, +n · 알람 종도 막대 안, 1분마다 다시 놓아도 같은 자리' (-not $endProblems.Count -and $endAligned -gt 0) "끝 맞춤 $endAligned · $($endProblems -join ' | ')"
    # 11-22 재확인: 밤(오늘 일정이 모두 범위 뒤)에 둘째 막대 이름이 빠지고 +n에도 안 셌다. PowerShell은 [Math]::Max(0, 636.67)을
    # 정수 판으로 불러 637을 돌려준다. 끝에 맞춘 자리가 올림되면 오른쪽 끝을 0.5px 안쪽으로 넘어 「안 들어감」으로 숨겼다(배율 150% 노트북).
    # 폭의 소수 부분을 바꿔 가며 배치 뒤 실제 자리로 본다: 막대 2개 = 이름 2개, 나머지는 +n, 이름은 끝 안
    $lateItems = @(
        @('21:11', '21:56', '백업 로그 일일 점검', $false), @('22:31', '23:08', 'SRV-01 펌웨어 적용 및 서비스 확인', $true),
        @('23:09', '23:30', '방화벽 정책 변경 검토', $false), @('23:31', '23:59', '주간 인프라 운영 보고', $false)
    ) | ForEach-Object { [pscustomobject]@{ Id = $_[0]; Title = $_[2]; Start = $date.Add([timespan]::Parse($_[0])); End = $date.Add([timespan]::Parse($_[1])); AllDay = $false; Alarm = $_[3]; ToolTip = $_[2] } }
    $endLine = (New-WtTimeline $lateItems $date test-before).Timeline
    $endLine.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $endLine.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $lateProblems = [System.Collections.Generic.List[string]]::new()
    foreach ($fraction in 0..9) {
        $width = 856 + $fraction / 10
        $endLine.Measure([Windows.Size]::new($width, 116)); $endLine.Arrange([Windows.Rect]::new(0, 0, $width, 116)); $endLine.UpdateLayout()
        Update-WtTimelineNow $endLine $date.Add([timespan]::Parse('22:41')); $endLine.UpdateLayout()
        $late = & $readEnd
        $bars = @($endLine.Tag.Events | Where-Object { $_.Button.Visibility -eq 'Visible' }).Count
        if ($late.Names.Count -ne $bars -or $endLine.Tag.More.Text -cne "+$($lateItems.Count - $bars)") { $lateProblems.Add("폭 $width 막대 $bars · 이름 $($late.Names.Count) · $($endLine.Tag.More.Text)") }
        foreach ($n in $late.Names) { if ($n.L -lt -0.5 -or $n.R -gt $width + 0.5) { $lateProblems.Add("폭 $width 이름 $($n.Id) 범위 밖 $([Math]::Round($n.R, 2))") } }
    }
    Assert-WtTest '시간 막대 밤(재확인): 일정이 모두 범위 뒤여도 쌓인 막대마다 이름 · 나머지는 +n, 폭 소수 부분과 상관없이' (-not $lateProblems.Count) ($lateProblems -join ' | ')
    # 11-24 실사용(그림 04): 낮 16:30 · 범위 08~20 · 1280×800 창(카드 안 폭 856)에서 오늘 일정 4개 · 막대 4개인데 이름은 3개, 넷째(18:40) 막대는 이름도 +n도 없었다.
    # 앞 두 이름(15:00 · 16:15)이 첫 줄과 둘째 줄을 차지하고 17:30 이름이 첫 줄을 이어 써서 18:40 이름은 놓을 줄이 없다. 이름을 못 놓으면 쓰지 않는 규칙은 맞지만
    # +n에는 숨긴 막대만 셌다(c68a4af의 [Math]::Max 정수 판 올림과 다른 원인: 반올림 없이도 두 줄이 다 찬다). 시험 자료(realistic-1122)의 제목 · 시각 · 알람 그대로,
    # 배치(Measure · Arrange, 화면처럼 UseLayoutRounding) 뒤 실제 자리로 본다: 일정마다 이름이 보이거나 +n에 세고, +n 툴팁에 그 일정이 있다. +n도 첫 줄 이름과 12 띄운다
    $dayItems = @(
        @('15:00', '15:45', '백업 로그 일일 점검', $false), @('16:15', '17:05', 'SRV-01 펌웨어 적용 및 서비스 확인', $true),
        @('17:30', '18:10', '방화벽 정책 변경 검토', $false), @('18:40', '19:20', '주간 인프라 운영 보고', $false)
    ) | ForEach-Object { [pscustomobject]@{ Id = $_[0]; Title = $_[2]; Start = $date.Add([timespan]::Parse($_[0])); End = $date.Add([timespan]::Parse($_[1])); AllDay = $false; Alarm = $_[3]; ToolTip = "$($_[0]) $($_[2])" } }
    $endLine = (New-WtTimeline $dayItems $date test-before).Timeline
    $endLine.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $endLine.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $endLine.UseLayoutRounding = $true
    $dayProblems = [System.Collections.Generic.List[string]]::new(); $dayReport = ''
    foreach ($width in 856, 856.4, 856.7, 600, 700, 800, 900, 1000, 1200) {
        $endLine.Measure([Windows.Size]::new($width, 116)); $endLine.Arrange([Windows.Rect]::new(0, 0, $width, 116)); $endLine.UpdateLayout()
        Update-WtTimelineNow $endLine $date.Add([timespan]::Parse('16:30')); $endLine.UpdateLayout()
        $dayRead = & $readEnd
        $s = $endLine.Tag
        $bars = @($s.Events | Where-Object { $_.Button.Visibility -eq 'Visible' }).Count
        $named = @($dayRead.Names | ForEach-Object Id)
        $moreCount = if ($dayRead.More) { [int]$s.More.Text.Substring(1) } else { 0 }
        $moreTips = @([string]$s.More.ToolTip -split "`n`n" | Where-Object { $_ })
        $missing = @($dayItems | Where-Object { $_.Id -notin $named } | ForEach-Object ToolTip)
        if ($width -eq 856) { $dayReport = "막대 $bars · 이름 $($named -join ',') · $(if ($dayRead.More) { $s.More.Text } else { '+n 없음' }) [$($moreTips -join ' / ')]" }
        if ($named.Count + $moreCount -ne $dayItems.Count -or ($missing -join '|') -cne ($moreTips -join '|')) {
            $dayProblems.Add("폭 $width 막대 $bars · 이름 $($named -join ',') · +n $moreCount [$($moreTips -join ' / ')] · 빠진 이름 [$($missing -join ' / ')]")
        }
        if ($dayRead.More) {
            foreach ($n in @($dayRead.Names | Where-Object { [Math]::Abs($_.T - $dayRead.More.T) -lt 0.5 })) {
                if ($n.R + 11.5 -gt $dayRead.More.L) { $dayProblems.Add("폭 $width 이름 $($n.Id)가 +n에 붙음 $([Math]::Round($n.R, 1)) / +n $([Math]::Round($dayRead.More.L, 1))") }
            }
            if ($dayRead.More.R -gt $width + 0.5) { $dayProblems.Add("폭 $width +n 범위 밖") }
        }
    }
    Assert-WtTest '시간 막대 낮(11-24 그림 04): 16:30 · 폭 856에 막대 4 · 이름 3 · 넷째(18:40)는 +1(툴팁에 그 일정), 둘레 폭에서도 이름을 못 놓은 일정은 모두 +n에' (
        -not $dayProblems.Count -and $dayReport -ceq '막대 4 · 이름 15:00,16:15,17:30 · +1 [18:40 주간 인프라 운영 보고]') "$dayReport | $($dayProblems -join ' | ')"
    $next = New-WtNextEventLine $day
    Update-WtNextEventLine $next $date.AddHours(12).AddMinutes(20)
    $soon = "$($next.Tag.Pill.Child.Text)|$($next.Tag.Title.Text)"
    Update-WtNextEventLine $next $date.AddHours(12).AddMinutes(50)
    $minutes = $next.Tag.Pill.Child.Text
    Update-WtNextEventLine $next $date.AddHours(13).AddMinutes(30)
    $running = $next.Tag.Pill.Child.Text
    Update-WtNextEventLine $next $date.AddHours(17)
    Assert-WtTest '다음 일정 줄: 남은 시간 · 진행 중 · 다 끝나면 숨김' ($soon -ceq '40분 후|13:00 일정 13' -and $minutes -ceq '10분 후' -and $running -ceq '진행 중' -and $next.Visibility -eq 'Collapsed') "$soon / $minutes / $running"
} finally { Stop-WtDataWrites -Milliseconds 3000; Stop-WtAllWork; Remove-WtTestData $test }
