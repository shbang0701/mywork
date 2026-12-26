<#
.SYNOPSIS
    공통 화면 부품을 숨김 호스트로 검사한다: 체크 줄 콜백·좌표 경로 · 표 낱말 폭·실제 경계·좁은 칸 가로 스크롤(좌표 경로 · 휠 · 복사 글) · 이름 묻는 창 · 저장 묻는 창(겹쳐 묻지 않음) · 폼 칸 값 · 입력칸 오류 · 단추 메뉴 자리 · 메뉴 항목(아이콘 자리 · 위험 항목) · 빈 화면 안내 · 펼침 면 · 고치는 줄 · 설정 · 도움말 갈래의 첫 포커스 · 설정 → 기능의 지연 로드 · 도움말 단축키 찾기 · 화면을 떼었다 붙였을 때의 스크롤 · 키보드로 연 메뉴와 멈춰 있는 마우스.
.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/tests/Test-Ui.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'TestKit.ps1')
Import-WtTestCore
if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 공통 화면 (Windows STA에서만)'; return }
$test = New-WtTestData 'ui'
$hostSource = $null
try {
    $root = [Windows.Controls.Border]::new()
    $root.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
    $baseStyles=Get-WtStyleDictionary Base
    $root.Resources.MergedDictionaries.Add($baseStyles)
    $initial=$baseStyles.Count
    $baseButton=$baseStyles['Btn']
    Assert-WtTest '첫 스타일 사전은 창과 공통 입력을 포함하고 비활성 화면은 제외한다' (
        $baseButton -and $baseStyles['Shell.NavItem'] -and $baseStyles['Input'] -and
        !$baseStyles['Md.View'] -and !$baseStyles['Ticket.Record'] -and !$baseStyles['Attendance.TableView'])
    foreach ($group in 'Editor','Table','Calendar') { [void](Get-WtStyleDictionary $group) }
    Assert-WtTest '표에 필요한 공용 스타일만 먼저 읽고 전용 문서, 대장, 찾기는 남겨 둔다' (
        $baseStyles['Plan.HeadTitle'] -and $baseStyles['Plan.Notice'] -and $baseStyles['Share.Line'] -and $baseStyles['Sync.Sub'] -and
        !$baseStyles['Plan.StepRow'] -and !$baseStyles['Share.Group'] -and !$baseStyles['Find.Bar'])
    $fullStyles=Get-WtStyleDictionary
    Assert-WtTest '전체 사전에는 분리한 문서, 대장, 찾기 스타일이 모두 있다' (
        $fullStyles['Plan.StepRow'] -and $fullStyles['Share.Group'] -and $fullStyles['Sync.List'] -and $fullStyles['Find.Bar'])
    Assert-WtTest '스타일 지연 등록은 기존 참조를 유지하고 순서에 상관없이 같은 사전으로 완성한다' (
        [object]::ReferenceEquals($baseStyles,$fullStyles) -and [object]::ReferenceEquals($baseButton,$fullStyles['Btn']) -and
        $initial -lt $fullStyles.Count -and $fullStyles['Md.View'] -and $fullStyles['Ticket.Record'] -and $fullStyles['Attendance.TableView'])
    $iconState = & (Get-Module Shell) {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        $script:window = [Windows.Window]::new()
        $captureWin = $null
        $oldColor = Get-WtSetting 'theme.color'
        try {
            Update-WtAppIcon
            $frame = $script:window.Icon
            $small = [Math]::Clamp([Windows.Forms.SystemInformation]::SmallIconSize.Width, 16, 64)
            $entry = $script:iconCache["$((Get-WtThemeColors).Accent)|$small"]
            $sizeCount = [BitConverter]::ToUInt16($entry.Bytes, 4)
            $captureWin = (New-WtCaptureWindow '아이콘 바인딩 검사').Window
            $boundInitial = [object]::ReferenceEquals($frame, $captureWin.Icon)
            Update-WtAppIcon
            $sameOnRepeat = [object]::ReferenceEquals($frame, $script:window.Icon)
            $nextColor = if ($oldColor -ceq 'green') { 'sky' } else { 'green' }
            Set-WtSetting 'theme.color' $nextColor
            Update-WtAppIcon
            $frameAfter = $script:window.Icon
            $boundUpdated = -not [object]::ReferenceEquals($frame, $frameAfter) -and [object]::ReferenceEquals($frameAfter, $captureWin.Icon)
            $frame.PixelWidth -eq 32 -and $sameOnRepeat -and $boundInitial -and $boundUpdated -and
                $sizeCount -eq @(32, $small | Sort-Object -Unique).Count -and
                $script:window.TaskbarItemInfo.Description -ceq 'WorkTool' -and $null -eq $script:window.TaskbarItemInfo.Overlay
        } finally {
            Set-WtSetting 'theme.color' $oldColor
            if ($captureWin) { $captureWin.Close() }
            if ($script:icon) { $script:icon.Dispose(); $script:icon = $null }
            $script:window.Close(); $script:window = $null
        }
    }
    Assert-WtTest '앱 아이콘: 시스템 트레이 · 창 크기만 포함, 같은 프레임 재사용 및 빠른 적기 창 아이콘 연동' $iconState
    $iconData=& (Get-Module Shell) { $script:iconCache.Values | Select-Object -First 1 }
    $iconProbe=[guid]::NewGuid().ToString('N')
    $iconFile=& (Get-Module Storage) { param($key) Get-WtIconCachePath $key } $iconProbe
    if ($iconFile) {
        Write-WtIconCache $iconProbe $iconData.Bytes
        [void](Wait-WtWork -All -Milliseconds 5000)
        $original=Read-WtIconCache $iconProbe
        Assert-WtTest '로컬 아이콘 바이트 재사용' ($original -and [Linq.Enumerable]::SequenceEqual([byte[]]$original,[byte[]]$iconData.Bytes))
        $corrupt=[IO.File]::ReadAllBytes($iconFile)
        $corrupt[-1]=$corrupt[-1] -bxor 1
        [IO.File]::WriteAllBytes($iconFile,$corrupt)
        Assert-WtTest '손상된 아이콘 캐시는 재생성 대상으로 돌린다' ($null -eq (Read-WtIconCache $iconProbe))
        if ([IO.Path]::GetDirectoryName($iconFile) -eq [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetTempPath()) -and
            [IO.Path]::GetFileName($iconFile) -cmatch '^worktool-icon-v1-[0-9A-F]{64}\.bin$') { [IO.File]::Delete($iconFile) }
    }
    $parameters = [Windows.Interop.HwndSourceParameters]::new('UI test')
    $parameters.WindowStyle = 0; $parameters.Width = 680; $parameters.Height = 600
    $hostSource = [Windows.Interop.HwndSource]::new($parameters); $hostSource.RootVisual = $root
    function Set-UiLayout([double]$Width = 544, [double]$Height = 500) {
        $root.Width = $Width; $root.Height = $Height
        for ($pass = 0; $pass -lt 3; $pass++) {
            $root.Measure([Windows.Size]::new($Width, $Height)); $root.Arrange([Windows.Rect]::new(0,0,$Width,$Height)); $root.UpdateLayout()
            [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
    }
    function Test-UiTableBounds($View, $Table) {
        $route = Test-WtTestInputPath -View $View -Element $Table -Target $Table
        $presenter = Get-WtVisualChild $View ([Windows.Controls.ScrollContentPresenter])
        $padding = $View.Document.PagePadding
        $left = $presenter.TranslatePoint([Windows.Point]::new(0,0),$View).X + $padding.Left
        $right = $presenter.TranslatePoint([Windows.Point]::new($presenter.ActualWidth,0),$View).X - $padding.Right
        [pscustomobject]@{ LaidOut = -not $route.Bounds.IsEmpty; Ok = -not $route.Bounds.IsEmpty -and $route.Bounds.Left -ge $left - 1 -and $route.Bounds.Right -le $right + 1;
            Detail = "표=$($route.Bounds.Left)..$($route.Bounds.Right), 내용=$left..$right" }
    }
    # 읽기 전체 문서와 편집 단위 문서가 같은 상자와 완료 글 스타일을 쓴다.
    foreach ($unitView in $false, $true) {
        $view = New-WtMarkdownView -OnTask { param($line, $element) $global:uiTaskLine = $line }
        $root.Child = $view
        $body = "- [x] 완료 항목`n- [ ] 다음 항목"
        if ($unitView) {
            $doc = [Windows.Documents.FlowDocument]::new(); $doc.Style = (Get-WtStyleDictionary)['Md.Doc']; $view.Document = $doc
            foreach ($unit in (Get-WtMarkdownUnits $body)) { $doc.Blocks.Add((New-WtMarkdownUnitSection $view $unit)) }
        } else { Set-WtMarkdownText $view $body }
        Set-UiLayout
        $boxes = [Collections.Generic.List[object]]::new(); $links = [Collections.Generic.List[object]]::new(); $texts = [Collections.Generic.List[object]]::new()
        $pointer = $view.Document.ContentStart
        while ($pointer) {
            if ($pointer.GetPointerContext('Forward') -eq 'ElementStart') {
                $element = $pointer.GetAdjacentElement('Forward')
                if ($element -is [Windows.Documents.Run] -and $element.Style -in (Get-WtStyleDictionary)['Md.TaskBox'], (Get-WtStyleDictionary)['Md.TaskBox.Done']) { $boxes.Add($element) }
                if ($element -is [Windows.Documents.Hyperlink] -and $element.ToolTip -ceq '완료 표시 / 해제') { $links.Add($element) }
                if ($element -is [Windows.Documents.Span] -and $element.Style -eq (Get-WtStyleDictionary)['Md.TaskDone']) { $texts.Add($element) }
            }
            $pointer = $pointer.GetNextContextPosition('Forward')
        }
        Assert-WtTest "체크리스트 공통 모양: 편집 단위=$unitView · 완료 글자 3차 · 취소선 없음" (
            $boxes.Count -eq 2 -and $texts.Count -eq 1 -and $texts[0].Foreground.Color -eq $root.FindResource('B.Text.Tertiary').Color -and $texts[0].TextDecorations.Count -eq 0)
        # 상자는 아이콘 글자: 완료 = 채운 상자(체크는 바탕색으로 비어 보임) E73D Accent, 미완료 = 빈 상자 E739 Border.Control, 16
        Assert-WtTest "체크리스트 상자: 편집 단위=$unitView · 완료 E73D Accent · 미완료 E739 Border.Control · 16 · 링크 안" (
            $boxes[0].Text -ceq [string][char]0xE73D -and $boxes[0].Foreground.Color -eq $root.FindResource('B.Accent').Color -and
            $boxes[1].Text -ceq [string][char]0xE739 -and $boxes[1].Foreground.Color -eq $root.FindResource('B.Border.Control').Color -and
            $boxes[0].FontSize -eq 16 -and $boxes[0].Parent -is [Windows.Documents.Hyperlink] -and $boxes[1].Parent -is [Windows.Documents.Hyperlink])
        $global:uiTaskLine = 0
        $links[0].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Documents.Hyperlink]::ClickEvent))
        Assert-WtTest "체크리스트 콜백: 편집 단위=$unitView · 줄 번호 유지" ($global:uiTaskLine -eq 1)
        foreach ($link in $links) {
            $route = Test-WtTestInputPath -View $view -Element $link.Inlines.FirstInline -Target $link
            Assert-WtTest "체크리스트 숨김 좌표 경로: 편집 단위=$unitView · Run 통과" $route.Ok $route.Path
        }
        $badBox = [Windows.Controls.CheckBox]::new(); $badBox.Style = (Get-WtStyleDictionary)['Check']
        $badBox.Width = 16; $badBox.Height = 16; $badBox.MinHeight = 16; $badBox.IsHitTestVisible = $false; $badBox.Focusable = $false
        $links[0].Inlines.Clear(); $links[0].Inlines.Add([Windows.Documents.InlineUIContainer]::new($badBox))
        Set-UiLayout
        $badRoute = Test-WtTestInputPath -View $view -Element $badBox -Target $links[0]
        Assert-WtTest "체크리스트 고장 대조군: 편집 단위=$unitView · CheckBox 경로=False" ($badRoute.Point -and $badRoute.Hit -and -not $badRoute.Ok -and -not $badRoute.Reached) $badRoute.Path
        Write-Host "대조군 CheckBox : 좌표=$($badRoute.Point) 경로=$($badRoute.Ok) 맞은 요소=$($badRoute.Hit.GetType().Name)"
        $global:uiTaskLine = 0; $links[0].RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Documents.Hyperlink]::ClickEvent))
        Assert-WtTest "체크리스트 고장 대조군 콜백: 편집 단위=$unitView · 경로 실패와 별개로 호출됨" ($global:uiTaskLine -eq 1)
    }
    $plain = New-WtMarkdownView; Set-WtMarkdownText $plain '- [ ] 표시만'
    $plainBox = $plain.Document.Blocks.FirstBlock.ListItems.FirstListItem.Blocks.FirstBlock.Inlines.FirstInline
    Assert-WtTest '체크리스트 OnTask 없음: 부착 전 링크·포커스 없음' ($plainBox -is [Windows.Documents.Run] -and $plainBox.Parent -isnot [Windows.Documents.Hyperlink] -and -not $plainBox.Focusable)
    $root.Child = $plain; Set-UiLayout
    $plainRoute = Test-WtTestInputPath -View $plain -Element $plainBox -Target $plainBox
    Assert-WtTest '체크리스트 OnTask 없음: 부착 뒤 표시 Run 도달 · 링크·포커스 없음' ($plainRoute.Ok -and $plainBox.Parent -isnot [Windows.Documents.Hyperlink] -and -not $plainBox.Focusable) $plainRoute.Path
    # 표는 가로 스크롤 칸 안의 문서다(값 문서 8절 메모 「표」). 칸이 넉넉하면 남는 열에서 폭을 가져와 글 폭을 채우고,
    # 모자라면 열을 낱말 최소 폭까지만 줄이고 표만 가로로 스크롤한다(11-24 사용자: 좁은 칸에서 내/부/망처럼 한 자씩 쪼개지던 것)
    foreach ($unitView in $false, $true) {
        $view = New-WtMarkdownView -Scroll; $root.Child = $view
        $body = "| 호스트 | 구간 | 확인 포트 | 담당 역할 |`n| --- | --- | --- | --- |`n| SRV-01 | 내부망 | 443, 5985 | 웹 앞단 |`n| SRV-02 | 내부망 | 5432 | 데이터베이스 |`n| NAS-01 | 백업망 | 445, 2049 | 소산 스토리지 |" +
            ((1..30 | ForEach-Object { "`n`n뒤 문단 $_" }) -join '')
        if ($unitView) {
            $doc = [Windows.Documents.FlowDocument]::new(); $doc.Style = (Get-WtStyleDictionary)['Md.Doc']; $view.Document = $doc
            foreach ($unit in (Get-WtMarkdownUnits $body)) { $doc.Blocks.Add((New-WtMarkdownUnitSection $view $unit)) }
            $holder = $doc.Blocks.FirstBlock.Blocks.FirstBlock
        } else { Set-WtMarkdownText $view $body; $holder = $view.Document.Blocks.FirstBlock }
        Assert-WtTest "표 칸: 편집 단위=$unitView · 블록 > 가로 스크롤 > 읽기 전용 상자 > 표" (
            $holder -is [Windows.Documents.BlockUIContainer] -and $holder.Child -is [Windows.Controls.ScrollViewer] -and $holder.Child.Content -is [Windows.Controls.RichTextBox] -and
            $holder.Child.Content.IsReadOnly -and $holder.Child.Content.Document.Blocks.FirstBlock -is [Windows.Documents.Table]) "맨 앞 블록=$($holder.GetType().Name)"
        $scroll = $holder.Child; $box = Get-WtMarkdownTableView $holder; $table = $box.Document.Blocks.FirstBlock
        Set-UiLayout
        $word = New-WtText '내부망' 'T.Body'; $word.FontSize = $view.Document.FontSize
        $word.Measure([Windows.Size]::new([double]::PositiveInfinity,[double]::PositiveInfinity))
        $minWord = [Math]::Ceiling($word.DesiredSize.Width) + 24
        # 열 폭은 값이 아니라 실제로 놓인 칸 글 시작 x(보기 좌표)로 잰다(값만 보면 표가 깨져도 통과했다, 11-17)
        $cellX = { @(foreach ($c in $table.RowGroups[0].Rows[1].Cells) { $box.TranslatePoint([Windows.Point]::new($c.ContentStart.GetCharacterRect('Forward').X, 0), $view).X }) }
        $laidOut = { param($x) $ok = $x.Count -eq 4; for ($k = 1; $k -lt $x.Count; $k++) { $ok = $ok -and $x[$k] -gt $x[$k - 1] + 8 }; $ok -and $x[3] -lt $view.ViewportWidth - 20 }
        # 한 칸 글이 한 줄인가: 처음 글자와 끝 글자의 줄(y)이 같다
        $oneLine = { param($cell) [Math]::Abs($cell.ContentStart.GetCharacterRect('Forward').Y - $cell.ContentEnd.GetCharacterRect('Backward').Y) -lt 1 }
        $starOk = { @($table.Columns | Where-Object { -not $_.Width.IsStar }).Count -eq 0 -and [Math]::Abs(($table.Columns | Measure-Object -Property { $_.Width.Value } -Sum).Sum - 10) -lt 0.01 }
        $x = & $cellX; $wide = $x[2] - $x[1]; $wideOk = & $laidOut $x
        $bounds = Test-UiTableBounds $view $table
        Assert-WtTest "표 실제 경계: 편집 단위=$unitView · 폭 544 내용 안" $bounds.Ok $bounds.Detail
        Set-UiLayout 400
        $x = & $cellX; $narrow = $x[2] - $x[1]; $narrowOk = & $laidOut $x
        $bounds = Test-UiTableBounds $view $table
        Assert-WtTest "표 실제 경계: 편집 단위=$unitView · 폭 400 내용 안" $bounds.Ok $bounds.Detail
        Assert-WtTest "표 낱말 최소 폭: 편집 단위=$unitView · 544/400 폭에서 내부망 한 덩어리 · 네 칸이 폭 안에 차례로" ($wideOk -and $narrowOk -and $wide -ge $minWord -and $narrow -ge $minWord) "wide=$wide narrow=$narrow min=$minWord"
        # 고정 폭(px)이면 문서 안쪽 폭 오차만큼 넘쳐 오른쪽 테두리가 잘리고, Star 값이 크면 첫 열이 다 가져간다 → 합 10의 비율
        Assert-WtTest "표 낱말 최소 폭: 편집 단위=$unitView · 열 폭은 합 10의 비율(Star)" (& $starOk)
        Assert-WtTest "표 칸: 편집 단위=$unitView · 넉넉하면 가로 스크롤 없음 · 상자 폭은 칸에 맞춤" ($scroll.ComputedHorizontalScrollBarVisibility -ne 'Visible' -and $scroll.ScrollableWidth -lt 1 -and [double]::IsNaN($box.Width)) "막대=$($scroll.ComputedHorizontalScrollBarVisibility) 넘침=$($scroll.ScrollableWidth) 폭=$($box.Width)"
        Set-UiLayout 180
        $x = & $cellX; $cells = $table.RowGroups[0].Rows[1].Cells
        Assert-WtTest "표 좁은 칸: 편집 단위=$unitView · 열은 최소 폭 그대로(내부망 한 줄) · 표만 가로 스크롤" (
            ($x[2] - $x[1]) -ge $minWord -and (& $oneLine $cells[1]) -and $scroll.ComputedHorizontalScrollBarVisibility -eq 'Visible' -and $scroll.ScrollableWidth -gt 0 -and (& $starOk)) "열=$($x[2] - $x[1]) 최소=$minWord 한 줄=$(& $oneLine $cells[1]) 막대=$($scroll.ComputedHorizontalScrollBarVisibility) 넘침=$($scroll.ScrollableWidth)"
        $scrollBounds = Test-WtTestInputPath -View $view -Element $scroll -Target $scroll
        $presenter = Get-WtVisualChild $view ([Windows.Controls.ScrollContentPresenter])
        $contentRight = $presenter.TranslatePoint([Windows.Point]::new($presenter.ActualWidth, 0), $view).X
        $outerScroll = Get-WtVisualChild $view ([Windows.Controls.ScrollViewer])
        Assert-WtTest "표 좁은 칸: 편집 단위=$unitView · 스크롤 칸은 글 폭 안(본문은 가로로 넘치지 않음)" ($scrollBounds.Bounds.Right -le $contentRight + 1 -and $outerScroll.ScrollableWidth -lt 1) "칸 오른쪽=$($scrollBounds.Bounds.Right) 내용 오른쪽=$contentRight 본문 넘침=$($outerScroll.ScrollableWidth)"
        # 실제 좌표 경로: 스크롤 전에는 마지막 열 글이 칸 밖(대조군), 끝까지 옮기면 그 글에 닿는다
        $lastRun = $cells[3].Blocks.FirstBlock.Inlines.FirstInline
        $before = Test-WtTestInputPath -View $view -Element $lastRun -Target $lastRun
        $scroll.ScrollToRightEnd(); Set-UiLayout 180
        $after = Test-WtTestInputPath -View $view -Element $lastRun -Target $lastRun
        Assert-WtTest "표 좁은 칸 숨김 좌표 경로: 편집 단위=$unitView · 가로로 옮긴 뒤 마지막 열 글 도달(옮기기 전 대조군=False)" (-not $before.Ok -and $after.Ok -and $scroll.HorizontalOffset -gt 0) "전=$($before.Path) / 뒤=$($after.Path)"
        $hit = Get-WtMarkdownPositionFromPoint $view $after.Point
        Assert-WtTest "표 좁은 칸: 편집 단위=$unitView · 보기 좌표 → 표 안 글 자리(옮긴 만큼 따라감)" ($hit -and [object]::ReferenceEquals($hit.Parent, $lastRun) -and [object]::ReferenceEquals((Get-WtMarkdownTableBlock $hit), $holder)) "자리=$($hit.Parent)"
        # 휠: 표 위에서 굴려도 본문이 세로로 스크롤한다(안쪽 상자가 먹지 않게 바깥으로 넘김). 실제 입력 순서대로 미리 보기 → 보통 이벤트
        $outerScroll.ScrollToTop(); Set-UiLayout 180
        $sendWheel = { param($target, [switch]$NoPreview)
            $events = if ($NoPreview) { @([Windows.UIElement]::MouseWheelEvent) } else { @([Windows.UIElement]::PreviewMouseWheelEvent, [Windows.UIElement]::MouseWheelEvent) }
            foreach ($ev in $events) { $a = [Windows.Input.MouseWheelEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, -120); $a.RoutedEvent = $ev; $target.RaiseEvent($a); if ($a.Handled) { break } }
            Set-UiLayout 180 }
        & $sendWheel $lastRun -NoPreview
        $swallowed = $outerScroll.VerticalOffset
        & $sendWheel $lastRun
        Assert-WtTest "표 좁은 칸 휠: 편집 단위=$unitView · 표 위 세로 휠은 본문 스크롤(대조군: 바깥으로 넘기지 않으면 안쪽 상자가 먹음)" ($swallowed -eq 0 -and $outerScroll.VerticalOffset -gt 0) "넘기기 전=$swallowed 뒤=$($outerScroll.VerticalOffset)"
        # Shift+휠은 실제 키 상태를 읽어 시험 호스트에서 누를 수 없다: 같은 처리 함수를 Shift로 부른다(콜백 검사)
        $scroll.ScrollToLeftEnd(); Set-UiLayout 180
        $shiftWheel = [Windows.Input.MouseWheelEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, -120); $shiftWheel.RoutedEvent = [Windows.UIElement]::PreviewMouseWheelEvent
        & (Get-Module Markdown) { param($s, $e) Invoke-WtMdTableWheel $s $e $true } $scroll $shiftWheel; Set-UiLayout 180
        Assert-WtTest "표 좁은 칸 Shift+휠(콜백): 편집 단위=$unitView · 한 칸에 48씩 가로로" ($shiftWheel.Handled -and [Math]::Abs($scroll.HorizontalOffset - 48) -lt 0.5) "가로=$($scroll.HorizontalOffset)"
        $all = $view.Selection; $all.Select($view.Document.ContentStart, $view.Document.ContentEnd)
        $copied = Get-WtMarkdownSelectedText $view
        Assert-WtTest "표 칸: 편집 단위=$unitView · 바깥에서 고른 글(복사)에 표 글이 칸은 탭 · 행은 줄로 들어감" ($copied.Contains("SRV-01`t내부망`t443, 5985`t웹 앞단") -and $copied.Contains('뒤 문단 1')) $copied.Substring(0, [Math]::Min(80, $copied.Length))
        $view.Selection.Select($view.Document.ContentStart, $view.Document.ContentStart)
        Set-UiLayout
        $x = & $cellX
        Assert-WtTest "표 낱말 최소 폭: 편집 단위=$unitView · 다시 넓히면 복원(가로 스크롤 끔)" ((& $laidOut $x) -and ($x[2] - $x[1]) -ge $minWord -and $scroll.ComputedHorizontalScrollBarVisibility -ne 'Visible' -and [double]::IsNaN($box.Width)) "막대=$($scroll.ComputedHorizontalScrollBarVisibility)"
        $tag = $table.Tag; $ratios = @($table.Columns | ForEach-Object { $_.Width.Value })
        try {
            $table.Tag = $null   # 고장 대조군의 폭을 정상 배치 함수가 고치지 않게 한다.
            foreach ($unit in 'Pixel','Star') {
                $budget = if ($unit -eq 'Pixel') { $view.ViewportWidth - 2 } else { 1000 }
                for ($i=0; $i -lt $table.Columns.Count; $i++) { $table.Columns[$i].Width = [Windows.GridLength]::new($ratios[$i] / 10 * $budget,$unit) }
                Set-UiLayout
                $bounds = Test-UiTableBounds $view $table
                Assert-WtTest "표 고장 대조군: 편집 단위=$unitView · $unit 실제 경계=False" ($bounds.LaidOut -and -not $bounds.Ok) $bounds.Detail
                Write-Host "대조군 $unit : 경계=$($bounds.Ok) $($bounds.Detail)"
            }
        } finally { $table.Tag = $tag; Set-WtDocumentTableWidths $table }
    }
    # 표 칸 안 문서도 둘레 글자색을 따른다(인용 안 표는 인용 색)
    $quoteView = New-WtMarkdownView; $root.Child = $quoteView
    Set-WtMarkdownText $quoteView "> 인용 글`n>`n> | 가 | 나 |`n> |---|---|`n> | 1 | 2 |"
    Set-UiLayout
    $quoteHolder = $quoteView.Document.Blocks.FirstBlock.Blocks.LastBlock
    $quoteBox = Get-WtMarkdownTableView $quoteHolder
    Assert-WtTest '표 칸: 인용 안 표 글자색 = 인용 글자색' ($quoteBox -and $quoteBox.Document.Foreground.Color -eq $quoteView.Document.Blocks.FirstBlock.Foreground.Color -and
        $quoteBox.Document.Foreground.Color -ne $quoteView.Document.Foreground.Color) "표=$($quoteBox.Document.Foreground) 인용=$($quoteView.Document.Blocks.FirstBlock.Foreground) 문서=$($quoteView.Document.Foreground)"
    # 읽기 보기에서 고르면 표 칸 글도 다른 글처럼 선택 색(11-24 사용자): 표를 지나는 고르기 · 표에서 시작하는 고르기 · 가로로 옮긴 표에서 끝나는 고르기.
    # 색은 숨김 호스트를 그린 그림의 픽셀(공백 넷 가운데)로 견준다. 끌기는 실제 배치 좌표로 처리 함수를 부른다(OS 입력은 아님)
    $selView = New-WtMarkdownView -Scroll; $selView.IsInactiveSelectionHighlightEnabled = $true; $root.Child = $selView
    $root.Background = [Windows.Media.Brushes]::White
    Set-WtMarkdownText $selView ("앞글ㄱ    ㄴ끝`n`n| 가 | 나 | 다 | 라 | 마 |`n|---|---|---|---|---|`n| ㄷ    ㄹ | 세째    칸 | 네번째칸입니다 | 다섯번째칸입니다 | ㅁ    ㅂ |`n`n뒤글ㅅ    ㅇ끝")
    Set-UiLayout 260
    $selHolder = @($selView.Document.Blocks | Where-Object { Get-WtMarkdownTableView $_ })[0]
    $selBox = Get-WtMarkdownTableView $selHolder; $selScroll = $selHolder.Child
    $markdown = Get-Module Markdown
    # $Box 문서에서 $Needle 글자 바로 뒤 공백 넷의 가운데(보기 좌표), -At이면 그 글자 왼쪽 끝 + 1
    function Get-UiTextPoint($Box, [string]$Needle, [switch]$At) {
        $tp = $Box.Document.ContentStart
        while ($tp) {
            if ($tp.GetPointerContext('Forward') -eq 'Text') {
                $k = $tp.GetTextInRun('Forward').IndexOf($Needle, [StringComparison]::Ordinal)
                if ($k -ge 0) {
                    $r = $tp.GetPositionAtOffset($(if ($At) { $k } else { $k + $Needle.Length + 2 })).GetCharacterRect('Forward')
                    return $Box.TranslatePoint([Windows.Point]::new($r.X + 1, $r.Y + $r.Height / 2), $selView)
                }
            }
            $tp = $tp.GetNextContextPosition('Forward')
        }
        throw "글 '$Needle' 없음"
    }
    function Get-UiPixel([Windows.Point]$Point) {
        $p = $selView.TranslatePoint($Point, $root)
        $bitmap = [Windows.Media.Imaging.RenderTargetBitmap]::new([int]$root.ActualWidth, [int]$root.ActualHeight, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
        $bitmap.Render($root)
        $pixel = [byte[]]::new(4); $bitmap.CopyPixels([Windows.Int32Rect]::new([int]$p.X, [int]$p.Y, 1, 1), $pixel, 4, 0)
        '#{0:X2}{1:X2}{2:X2}' -f $pixel[2], $pixel[1], $pixel[0]
    }
    function New-UiMouse([Windows.Point]$Point) {
        $o = [pscustomobject]@{ OriginalSource = $selView.InputHitTest($Point); Point = $Point; LeftButton = [Windows.Input.MouseButtonState]::Pressed; Handled = $false }
        $o | Add-Member ScriptMethod GetPosition { param($el) $this.Point }
        $o
    }
    $plainColor = Get-UiPixel (Get-UiTextPoint $selView '앞글ㄱ')
    # 키보드 전체 고르기(실제 선택 변경 경로)
    [void]$selView.Focus(); $selView.SelectAll(); Set-UiLayout 260
    $outerColor = Get-UiPixel (Get-UiTextPoint $selView '앞글ㄱ'); $innerColor = Get-UiPixel (Get-UiTextPoint $selBox 'ㄷ')
    Assert-WtTest '표 칸 선택 색: 전체 고르기 · 표 칸 글도 다른 글과 같은 선택 색' ($outerColor -ne $plainColor -and $innerColor -ceq $outerColor -and (Get-WtMarkdownSelectedText $selView).Contains('네번째칸입니다')) "바탕=$plainColor 본문=$outerColor 표=$innerColor"
    # 바깥에서 시작해 가로로 옮긴 표의 끝 칸 안에서 끝나는 고르기: 표 칸은 끝난 자리까지만
    $selView.Selection.Select($selView.Document.ContentStart, $selView.Document.ContentStart)
    $selScroll.ScrollToRightEnd(); Set-UiLayout 260
    [void]$selView.Focus()
    & $markdown { param($v, $e) Start-WtMdDrag $v $e } $selView (New-UiMouse (Get-UiTextPoint $selView '앞글' -At))
    & $markdown { param($v, $e) Update-WtMdDrag $v $e } $selView (New-UiMouse (Get-UiTextPoint $selBox 'ㅂ' -At))
    & $markdown { param($v) Stop-WtMdDrag $v } $selView
    Set-UiLayout 260
    $endColor = Get-UiPixel (Get-UiTextPoint $selBox 'ㅁ'); $outerColor = Get-UiPixel (Get-UiTextPoint $selView '앞글ㄱ'); $afterColor = Get-UiPixel (Get-UiTextPoint $selView '뒤글ㅅ')
    $copied = Get-WtMarkdownSelectedText $selView
    Assert-WtTest '표 칸 선택 색: 본문에서 가로로 옮긴 표 칸 안까지 끌기 · 그 자리까지 같은 색, 뒤 글은 그대로 · 고른 글(끝 글자 앞까지)' (
        $selScroll.HorizontalOffset -gt 0 -and $endColor -ceq $outerColor -and $outerColor -ne $plainColor -and $afterColor -ceq $plainColor -and $null -ne $selBox.Tag.Mark -and
        $copied.Contains('앞글') -and $copied.Contains('세째') -and $copied.Contains('ㅁ') -and -not $copied.Contains('ㅂ') -and -not $copied.Contains('뒤글')) "끝 칸=$endColor 본문=$outerColor 뒤=$afterColor 고른 글=[$copied]"
    # 표 칸 안에서 시작해 본문으로 나가는 고르기: 시작한 칸부터 표 끝까지 + 본문
    $selScroll.ScrollToLeftEnd(); Set-UiLayout 260
    & $markdown { param($v, $e) Start-WtMdDrag $v $e } $selView (New-UiMouse (Get-UiTextPoint $selBox '세째' -At))
    & $markdown { param($v, $e) Update-WtMdDrag $v $e } $selView (New-UiMouse (Get-UiTextPoint $selView 'ㅇ끝' -At))
    & $markdown { param($v) Stop-WtMdDrag $v } $selView
    Set-UiLayout 260
    $firstCell = Get-UiPixel (Get-UiTextPoint $selBox 'ㄷ'); $afterColor = Get-UiPixel (Get-UiTextPoint $selView '뒤글ㅅ'); $beforeColor = Get-UiPixel (Get-UiTextPoint $selView '앞글ㄱ')
    $startColor = Get-UiPixel (Get-UiTextPoint $selBox '세째')
    $copied = Get-WtMarkdownSelectedText $selView
    Assert-WtTest '표 칸 선택 색: 표 칸에서 시작해 본문으로 끌기 · 시작 칸부터 표 끝까지와 본문이 같은 색, 앞 칸 · 앞 글은 그대로 · 고른 글' (
        $afterColor -ne $plainColor -and $startColor -ceq $afterColor -and $firstCell -ceq $plainColor -and $beforeColor -ceq $plainColor -and $selView.IsKeyboardFocused -and
        $copied.StartsWith('세째') -and $copied.Contains('ㅂ') -and $copied.Contains('뒤글') -and -not $copied.Contains('ㄷ')) "첫 칸=$firstCell 시작 칸=$startColor 뒤 글=$afterColor 앞 글=$beforeColor 고른 글=[$copied]"
    # 새로 누르면 앞서 칠한 표 칸은 지운다
    & $markdown { param($v, $e) Start-WtMdDrag $v $e } $selView (New-UiMouse (Get-UiTextPoint $selView '앞글' -At))
    & $markdown { param($v) Stop-WtMdDrag $v } $selView
    Set-UiLayout 260
    Assert-WtTest '표 칸 선택 색: 새로 누르면 표 칸 칠을 지운다' (-not $selBox.Tag.Mark -and (Get-UiPixel (Get-UiTextPoint $selBox '세째')) -ceq $plainColor)
    $root.ClearValue([Windows.Controls.Border]::BackgroundProperty)
    $styles = Get-WtStyleDictionary
    function Get-UiBounds($Element) { $Element.TransformToAncestor($root).TransformBounds([Windows.Rect]::new(0, 0, $Element.ActualWidth, $Element.ActualHeight)) }
    # 이름 묻는 창(Read-WtName): 창은 띄우지 않고 만든 내용(New-WtNameDialog)을 숨김 호스트에 붙여 모양 · 결과 · 좌표 경로를 본다.
    # 결과는 누름 이벤트 콜백까지다. 실제 창 · OS 입력 · Enter/Esc(IsDefault · IsCancel)는 WPF 기본 동작이라 여기서 보지 않는다
    $render = [Windows.Window].GetMethod('OnContentRendered', [Reflection.BindingFlags]'Instance,NonPublic')
    $press = { param($Button) $Button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    foreach ($case in @(
            @{ Name = '설명 · 처음 글'; Title = '업무로 저장'; Label = '업무 이름'; Note = '왼쪽 목록에 보일 이름을 정하세요. 예: PM 점검 · 서버실'; Text = '서버 점검' },
            @{ Name = '빈 칸만'; Title = '보기 저장'; Label = '보기 이름'; Note = ''; Text = '' })) {
        $dialog = & (Get-Module Ui) { param($c) New-WtNameDialog $c.Title $c.Label $c.Note $c.Text } $case
        $window = $dialog.Window; $content = $window.Content; $window.Content = $null; $root.Child = $content; Set-UiLayout 480 400
        $heading = Get-UiBounds $content.Children[0]; $box = Get-UiBounds $dialog.Box; $save = Get-UiBounds $dialog.Save; $cancel = Get-UiBounds $dialog.Cancel
        $above = if ($case.Note) { (Get-UiBounds $dialog.Body.Children[0]).Bottom + 8 } else { $heading.Bottom + 12 }
        # 창 제목줄은 Windows 메시지 상자처럼 앱 이름만, 본문 큰 제목이 질문 · 할 일이다(같은 글이 두 번 보이지 않게, 11-24 실사용)
        Assert-WtTest "이름 묻는 창 ($($case.Name)): 창 제목줄 WorkTool · 본문 제목 · 설명 한 줄 · 칸 이름 · 처음 글 · [저장] 주 버튼(Enter) · [취소](Esc) · 오류 줄 숨김" (
            $window.Title -ceq 'WorkTool' -and $window.Width -eq 480 -and $content.Children[0].Text -ceq $case.Title -and
            $dialog.Body.Children.Count -eq $(if ($case.Note) { 2 } else { 1 }) -and
            (-not $case.Note -or ($dialog.Body.Children[0].Text -ceq $case.Note -and $dialog.Body.Children[0].Style -eq $styles['T.Sub'])) -and
            $dialog.Box.Style -eq $styles['Input'] -and [Windows.Automation.AutomationProperties]::GetName($dialog.Box) -ceq $case.Label -and $dialog.Box.Text -ceq $case.Text -and
            @($dialog.Buttons.Children).Count -eq 2 -and [object]::ReferenceEquals($dialog.Buttons.Children[0], $dialog.Save) -and $dialog.Save.Style -eq $styles['Btn.Primary'] -and
            $dialog.Save.IsDefault -and -not $dialog.Save.IsCancel -and $dialog.Cancel.IsCancel -and -not $dialog.Cancel.IsDefault -and $dialog.Error.Visibility -eq 'Collapsed') (@(Get-WtTestTexts $content) -join ' | ')
        Assert-WtTest "이름 묻는 창 ($($case.Name)): 칸은 설명 아래 8(설명 없으면 제목 아래 12) · 폭 가득 · 높이 32, 단추는 오른쪽 끝에 사이 8 · 칸 아래 24" (
            $box.Top -eq $above -and $box.Width -eq $heading.Width -and $box.Height -eq 32 -and
            $save.Right + 8 -eq $cancel.Left -and $cancel.Right -eq $heading.Right -and $save.Top - $box.Bottom -eq 24) "칸=$box 저장=$save 취소=$cancel 제목=$heading"
        [void]$render.Invoke($window, @([EventArgs]::Empty))
        Assert-WtTest "이름 묻는 창 ($($case.Name)): 열리면 칸에 포커스 · 처음 글을 모두 골라 둠" ($dialog.Box.IsFocused -and $dialog.Box.SelectionLength -eq $case.Text.Length) "포커스=$($dialog.Box.IsFocused) 고름=$($dialog.Box.SelectionLength)"
        foreach ($target in $dialog.Box, $dialog.Save, $dialog.Cancel) {
            $route = Test-WtTestInputPath -View $root -Element $target -Target $target
            Assert-WtTest "이름 묻는 창 ($($case.Name)) 숨김 좌표 경로: $(if ($target -is [Windows.Controls.TextBox]) { '칸' } else { $target.Content })" $route.Ok $route.Path
        }
        $dialog.Box.Text = '   '; & $press $dialog.Save; Set-UiLayout 480 400
        $blank = $dialog.Error.Visibility -eq 'Visible' -and $dialog.Error.Text -ceq '이름을 넣으세요.' -and $window.Tag.Result -ceq ''
        # 띄우지 않은 창이라 닫기(DialogResult)에서 멈춘다. 그 앞에서 결과를 남겼는지 본다
        $dialog.Box.Text = ' PM 점검 '; $closing = $false
        try { & $press $dialog.Save } catch { $closing = $_.Exception.Message -match 'DialogResult' }
        Assert-WtTest "이름 묻는 창 ($($case.Name)): 비우고 저장하면 오류 줄 · 결과 없음, 이름은 앞뒤 공백을 빼고 돌려준 뒤 닫는다" ($blank -and $window.Tag.Result -ceq 'PM 점검' -and $closing) "오류=$($dialog.Error.Text) 결과=[$($window.Tag.Result)] 닫기=$closing"
        $root.Child = $null
    }
    $dialog.Save.IsHitTestVisible = $false; $root.Child = $content; Set-UiLayout 480 400
    $badRoute = Test-WtTestInputPath -View $root -Element $dialog.Save -Target $dialog.Save
    Assert-WtTest '이름 묻는 창 고장 대조군: 누름을 받지 않는 [저장]은 좌표 경로=False' ($badRoute.Point -and -not $badRoute.Ok) $badRoute.Path
    $root.Child = $null
    # 저장 묻는 창(Read-WtSaveChoice, 고친 폼을 떠날 때): 띄우지 않고 만든 내용을 숨김 호스트에 붙여 모양 · 단추 순서 · 결과 · 좌표 경로를 본다
    # 제목 = 질문 「변경 내용을 저장할까요?」, [저장](주 · Enter) [저장 안 함] [취소](Esc), 주 버튼이 왼쪽(apps/design.md 13장). 실제 창 · OS 입력은 보지 않는다
    foreach ($case in @(@{ Pick = 'save'; Button = 'Save' }, @{ Pick = 'discard'; Button = 'Discard' })) {
        $choice = & (Get-Module Ui) { New-WtSaveChoiceDialog '「점검」 일정에서 고친 내용이 저장되지 않았습니다.' }
        $window = $choice.Window; $content = $window.Content; $window.Content = $null; $root.Child = $content; Set-UiLayout 480 300
        $buttons = @($choice.Buttons.Children)
        $save = Get-UiBounds $choice.Save; $discard = Get-UiBounds $choice.Discard; $cancel = Get-UiBounds $choice.Cancel; $heading = Get-UiBounds $content.Children[0]
        Assert-WtTest "저장 묻는 창: 창 제목줄 WorkTool · 본문 제목 질문 · 한 문장 · [저장] 주 버튼(Enter) · [저장 안 함] · [취소](Esc) 순서로 오른쪽 끝에 사이 8 · 처음 답은 취소" (
            $window.Title -ceq 'WorkTool' -and $content.Children[0].Text -ceq '변경 내용을 저장할까요?' -and
            (@(Get-WtTestTexts $choice.Body) -join '|') -ceq '「점검」 일정에서 고친 내용이 저장되지 않았습니다.' -and
            $buttons.Count -eq 3 -and (@($buttons | ForEach-Object { [string]$_.Content }) -join ',') -ceq '저장,저장 안 함,취소' -and
            $choice.Save.Style -eq $styles['Btn.Primary'] -and $choice.Discard.Style -eq $styles['Btn'] -and $choice.Cancel.Style -eq $styles['Btn'] -and
            $choice.Save.IsDefault -and -not $choice.Save.IsCancel -and $choice.Cancel.IsCancel -and -not $choice.Discard.IsDefault -and -not $choice.Discard.IsCancel -and
            $save.Right + 8 -eq $discard.Left -and $discard.Right + 8 -eq $cancel.Left -and $cancel.Right -eq $heading.Right -and $window.Tag.Choice -ceq 'cancel') "저장=$save 안 함=$discard 취소=$cancel"
        foreach ($target in $choice.Save, $choice.Discard, $choice.Cancel) {
            $route = Test-WtTestInputPath -View $root -Element $target -Target $target
            Assert-WtTest "저장 묻는 창 숨김 좌표 경로: $($target.Content)" $route.Ok $route.Path
        }
        [void]$render.Invoke($window, @([EventArgs]::Empty))
        $focused = $choice.Save.IsFocused
        # 띄우지 않은 창이라 닫기(DialogResult)에서 멈춘다. 그 앞에서 답을 남겼는지 본다
        $closing = $false
        try { & $press $choice[$case.Button] } catch { $closing = $_.Exception.Message -match 'DialogResult' }
        Assert-WtTest "저장 묻는 창: 열리면 [저장]에 포커스 · [$($choice[$case.Button].Content)] 누르면 답 $($case.Pick) · 닫기" ($focused -and $window.Tag.Choice -ceq $case.Pick -and $closing) "포커스=$focused 답=$($window.Tag.Choice) 닫기=$closing"
        $root.Child = $null
    }
    # 저장 묻는 창이 떠 있는 동안 또 물으면(트레이 → 종료 · 창이 뜨기 전에 온 클릭) 겹쳐 띄우지 않고 취소로 답한다.
    # 창은 띄우지 않는 가짜로 바꾼다: 가짜 창이 떠 있는 동안 한 번 더 묻고, 닫힌 뒤 다시 물으면 평소대로 창을 만든다
    $overlap = & (Get-Module Ui) {
        $realDialog = (Get-Item function:New-WtSaveChoiceDialog).ScriptBlock
        $script:fakeMade = 0; $script:fakeDepth = 0; $script:fakeNested = @()
        function script:New-WtSaveChoiceDialog([string]$Text) {
            $script:fakeMade++
            $fakeWindow = [pscustomobject]@{ Tag = @{ Choice = 'save' } }
            $fakeWindow | Add-Member ScriptMethod ShowDialog { $script:fakeDepth++; if ($script:fakeDepth -le 1) { $script:fakeNested += Read-WtSaveChoice '또 묻기' } }
            [pscustomobject]@{ Window = $fakeWindow }
        }
        try { $first = Read-WtSaveChoice '처음'; $later = Read-WtSaveChoice '닫힌 뒤'; "$first|$($script:fakeNested -join ',')|$later|$script:fakeMade" }
        finally { Set-Item function:script:New-WtSaveChoiceDialog $realDialog; $script:saveChoiceOpen = $false }
    }
    Assert-WtTest '저장 묻는 창: 떠 있는 동안 또 물으면 겹쳐 띄우지 않고 취소, 닫힌 뒤에는 다시 묻는다' ($overlap -ceq 'save|cancel|save|2') $overlap
    # 편집 폼 칸 값(Get-WtFormState, 고친 폼인지 볼 때): 이름 순 「이름=값」 줄. 고르기 칸은 고른 항목, 체크 상자 묶음은 고른 Tag
    $stateText = [Windows.Controls.TextBox]::new(); $stateText.Text = '점검'
    $stateCombo = [Windows.Controls.ComboBox]::new(); [void]$stateCombo.Items.Add('근무'); [void]$stateCombo.Items.Add('휴가'); $stateCombo.SelectedIndex = 1
    $stateCheck = [Windows.Controls.CheckBox]::new(); $stateCheck.IsChecked = $true
    $stateDays = [Windows.Controls.WrapPanel]::new()
    foreach ($tag in 'mon', 'tue', 'wed') { $dayCheck = [Windows.Controls.CheckBox]::new(); $dayCheck.Tag = $tag; $dayCheck.IsChecked = $tag -cne 'tue'; [void]$stateDays.Children.Add($dayCheck) }
    $stateFields = @{ title = $stateText; kind = $stateCombo; allDay = $stateCheck; days = $stateDays }
    $stateBefore = Get-WtFormState $stateFields
    $stateDays.Children[1].IsChecked = $true; $stateAfter = Get-WtFormState $stateFields
    Assert-WtTest '편집 폼 칸 값(Get-WtFormState): 이름 순 · 글 칸 · 고른 항목 · 체크 · 묶음의 고른 Tag, 체크 하나만 바꿔도 달라진다' (
        $stateBefore -ceq "allDay=True`ndays=mon,wed`nkind=휴가`ntitle=점검" -and $stateAfter -ceq "allDay=True`ndays=mon,tue,wed`nkind=휴가`ntitle=점검") "$stateBefore / $stateAfter"
    # 묶음은 체크 상자가 아니라 누르는 단추(ToggleButton)여도 같다: 일정 루틴 폼의 요일 단추(2026-12-06)
    $toggleDays = [Windows.Controls.Primitives.UniformGrid]::new()
    foreach ($tag in 1..3) { $dayToggle = [Windows.Controls.Primitives.ToggleButton]::new(); $dayToggle.Tag = $tag; $dayToggle.IsChecked = $tag -eq 2; [void]$toggleDays.Children.Add($dayToggle) }
    $toggleBefore = Get-WtFormState @{ days = $toggleDays }
    $toggleDays.Children[0].IsChecked = $true; $toggleAfter = Get-WtFormState @{ days = $toggleDays }
    Assert-WtTest '편집 폼 칸 값(Get-WtFormState): 누르는 단추 묶음도 켜진 Tag를 모은다' ($toggleBefore -ceq 'days=2' -and $toggleAfter -ceq 'days=1,2') "$toggleBefore / $toggleAfter"
    # 일정의 요일 단추 · 줄 끝 관련 메모 단추 모양(디자인 8절 일정): 한 줄 7칸 · 높이 32 · 사이 4, 켜면 강조색 채움 / 높이 24 · 바탕 없음 · 포커스 받음(표 안의 것은 안 받음)
    $dayRow = [Windows.Controls.Primitives.UniformGrid]::new(); Set-WtStyle $dayRow 'Schedule.DayRow'; $dayHost = [Windows.Controls.Border]::new(); $dayHost.Width = 256; $dayHost.Child = $dayRow
    foreach ($name in '월', '화', '수', '목', '금', '토', '일') { $dayToggle = [Windows.Controls.Primitives.ToggleButton]::new(); Set-WtStyle $dayToggle 'Schedule.DayToggle'; $dayToggle.Content = $name; [void]$dayRow.Children.Add($dayToggle) }
    $dayRow.Children[0].IsChecked = $true
    $linkButton = [Windows.Controls.Button]::new(); Set-WtStyle $linkButton 'Schedule.LinkCount'; $linkButton.Content = '1'
    $tableLink = [Windows.Controls.Button]::new(); Set-WtStyle $tableLink 'Schedule.TableLink'; $tableLink.Content = '1'
    $shapePanel = New-WtStack; $shapePanel.HorizontalAlignment = 'Left'; foreach ($x in $dayHost, $linkButton, $tableLink) { [void](Add-WtChild $shapePanel $x) }
    $root.Child = $shapePanel; Set-UiLayout 480 300
    $dayBounds = @($dayRow.Children | ForEach-Object { Get-UiBounds $_ })
    $dayGaps = @(1..6 | ForEach-Object { [Math]::Round($dayBounds[$_].Left - $dayBounds[$_ - 1].Right, 1) } | Sort-Object -Unique) -join ','
    $dayOnOff = "$($dayRow.Children[0].Background.Color -eq $root.FindResource('B.Accent').Color)|$($dayRow.Children[0].Foreground.Color -eq $root.FindResource('B.OnAccent').Color)|$($dayRow.Children[1].Background.Color -eq $root.FindResource('B.Bg.Surface').Color)"
    Assert-WtTest '요일 단추 모양: 폭 256에 7칸이 한 줄(사이 4, 높이 32, 글자가 잘리지 않음), 켠 날은 강조색 채움 + 흰 글자, 끈 날은 흰 면' (
        @($dayBounds | ForEach-Object { [Math]::Round($_.Top, 1) } | Sort-Object -Unique).Count -eq 1 -and $dayGaps -ceq '4' -and $dayBounds[0].Height -eq 32 -and
        [Math]::Round($dayBounds[0].Left, 1) -eq 0 -and [Math]::Round($dayBounds[6].Right, 1) -eq 256 -and $dayBounds[0].Width -ge 30 -and $dayOnOff -ceq 'True|True|True' -and
        $dayRow.Children[0].Focusable) "(사이 $dayGaps · 첫 칸 $($dayBounds[0]) · 끝 칸 $($dayBounds[6]) · $dayOnOff)"
    $linkBounds = Get-UiBounds $linkButton
    Assert-WtTest '관련 메모 단추 모양: 높이 24 · 바탕 없음 · 키보드 포커스를 받고, 표 줄 안의 것은 받지 않는다' (
        $linkBounds.Height -eq 24 -and $linkButton.Background.Color.A -eq 0 -and $linkButton.Focusable -and -not $tableLink.Focusable) "$linkBounds / $($linkButton.Focusable) / $($tableLink.Focusable)"
    $root.Child = $null
    # 여럿 중 하나 고르기 창(Read-WtListChoice): 창은 띄우지 않고 만든 내용(New-WtListChoiceDialog)을 본다. 두 줄 목록 · 첫 줄 고름 · [열기] 주 버튼(Enter) · [닫기](Esc)
    $choiceRows = @(@{ Title = '12-07 백업 정책 회의'; Sub = '오늘 10:12 · 안건: 보관 기간'; Value = 'k1' }, @{ Title = '백업 정책 초안'; Sub = '12-03 · 일일 증분'; Value = 'k2' }, @{ Title = '지난 회의 때 물어볼 것'; Sub = '12-01'; Value = 'k3' })
    $pick = & (Get-Module Ui) { param($r) New-WtListChoiceDialog '관련 메모 3' $r '열기' '관련 메모' } $choiceRows
    $window = $pick.Window; $content = $window.Content; $window.Content = $null; $root.Child = $content; Set-UiLayout 480 400
    $pickButtons = @($pick.Buttons.Children)
    $pickShape = "$($window.Title)|$($content.Children[0].Text)|$(@($pick.List.Items).Count)|$($pick.List.SelectedItem.Value)|$(@($pickButtons | ForEach-Object { [string]$_.Content }) -join ',')|$($pickButtons[0].IsDefault)|$($pickButtons[1].IsCancel)|$([Windows.Automation.AutomationProperties]::GetName($pick.List))"
    $pickHeight = [Math]::Round($pick.List.ActualHeight); $pickPrimary = $pick.Accept.Style -eq $styles['Btn.Primary']
    $pick.List.SelectedIndex = 1
    try { & $press $pick.Accept } catch { }   # 띄우지 않은 창이라 DialogResult 대입은 던진다. 고른 값은 그 앞에 적힌다
    $pickResult = [string]$window.Tag.Result
    $many = & (Get-Module Ui) { New-WtListChoiceDialog '관련 메모 9' @(1..9 | ForEach-Object { @{ Title = "메모 $_"; Sub = '12-01'; Value = $_ } }) }
    $manyContent = $many.Window.Content; $many.Window.Content = $null; $root.Child = $manyContent; Set-UiLayout 480 500
    Assert-WtTest '고르기 창: 창 제목줄 WorkTool · 본문 제목 · 두 줄 목록(줄 수만큼만 높고 240을 넘으면 안에서 스크롤) · 첫 줄을 골라 둠 · [열기] 주 버튼(Enter) · [닫기](Esc) · 누르면 고른 줄의 값' (
        $pickShape -ceq 'WorkTool|관련 메모 3|3|k1|열기,닫기|True|True|관련 메모' -and $pickHeight -gt 100 -and $pickHeight -lt 240 -and $pickResult -ceq 'k2' -and
        [Math]::Round($many.List.ActualHeight) -eq 240 -and $pickPrimary) "$pickShape / 높이 $pickHeight · $([Math]::Round($many.List.ActualHeight)) / $pickResult"
    $root.Child = $null
    # 대화상자 창틀(New-WtModal): 앱 창과 같은 32 제목 줄(표식 · WorkTool · 닫기) + 흰 본문 + 바깥 선 1. 띄우지 않고 창의 템플릿만 배치해 본다
    $framed = & (Get-Module Ui) { New-WtNameDialog '새 폴더' '폴더 이름' '' '점검' }
    $framedWindow = $framed.Window; $chrome = [Windows.Shell.WindowChrome]::GetWindowChrome($framedWindow); $framedRoot = [Windows.Media.VisualTreeHelper]::GetChild($framedWindow, 0)
    $framedRoot.Measure([Windows.Size]::new(480, [double]::PositiveInfinity)); $framedRoot.Arrange([Windows.Rect]::new(0, 0, 480, $framedRoot.DesiredSize.Height)); $framedRoot.UpdateLayout()
    $part = { param($name) $framedWindow.Template.FindName($name, $framedWindow) }
    $inFrame = { param($e) $e.TransformToAncestor($framedRoot).TransformBounds([Windows.Rect]::new(0, 0, $e.ActualWidth, $e.ActualHeight)) }
    $closeBox = & $inFrame $framed.Close; $bodyBox = & $inFrame $framedWindow.Content; $lineBox = & $inFrame (& $part 'WindowBorder')
    $global:uiModalClosing = 0; $framedWindow.Add_Closing({ $global:uiModalClosing++ })
    Assert-WtTest '대화상자 창틀: 앱 창과 같은 제목 줄 32(닫기 46 × 32 · 「닫기 (Esc)」) · 제목 WorkTool · 흰 본문 안쪽 24 · 바깥 선 1 · 끌기 32 · 폭 480 · 크기 고정 · 작업 표시줄 단추 없음' (
        $framedWindow.WindowStyle -eq 'None' -and $framedWindow.ResizeMode -eq 'NoResize' -and $framedWindow.SizeToContent -eq 'Height' -and $framedWindow.Width -eq 480 -and -not $framedWindow.ShowInTaskbar -and
        $framedWindow.WindowStartupLocation -eq 'CenterOwner' -and $chrome.CaptionHeight -eq 32 -and $chrome.GlassFrameThickness -eq [Windows.Thickness]::new(0) -and (& $part 'TitleText').Text -ceq 'WorkTool' -and
        "$($closeBox.Left),$($closeBox.Top),$($closeBox.Width),$($closeBox.Height)" -ceq '434,0,46,32' -and [string]$framed.Close.ToolTip -ceq '닫기 (Esc)' -and
        $bodyBox.Left -eq 24 -and $bodyBox.Top -eq 56 -and $bodyBox.Right -eq 456 -and $framedRoot.ActualHeight - $bodyBox.Bottom -eq 24 -and
        $lineBox.Width -eq 480 -and $lineBox.Height -eq $framedRoot.ActualHeight -and (& $part 'WindowBorder').BorderThickness -eq [Windows.Thickness]::new(1) -and
        (& $part 'WindowBorder').BorderBrush.Color -eq $root.FindResource('B.Border.Default').Color -and $framedWindow.Background.Color -eq $root.FindResource('B.Bg.Surface').Color) "닫기 $closeBox · 본문 $bodyBox · 바깥 $lineBox"
    & $press $framed.Close
    Assert-WtTest '대화상자 창틀: 제목 줄 닫기는 창을 닫고 답을 남기지 않는다(취소와 같음)' ($global:uiModalClosing -eq 1 -and $framedWindow.Tag.Result -ceq '') "닫힘=$($global:uiModalClosing) 답=[$($framedWindow.Tag.Result)]"
    Remove-Variable uiModalClosing -Scope Global
    # 입력 칸 우클릭 메뉴: 메뉴를 달지 않은 칸은 앱 모양의 편집 메뉴를 칸마다 따로 받고, 메뉴를 단 칸 · 일부러 뺀 칸은 그대로다. 메뉴를 열기 직전 이벤트만 올린다(실제 펼침 없음)
    $openInput = { param($box) $menuEvent = [Activator]::CreateInstance([Windows.Controls.ContextMenuEventArgs], [Reflection.BindingFlags]'NonPublic,Instance', $null, [object[]]@($box, $true, -1.0, -1.0), $null)
        $menuEvent.RoutedEvent = [Windows.Controls.ContextMenuService]::ContextMenuOpeningEvent; $box.RaiseEvent($menuEvent); if ($box.ContextMenu) { $box.ContextMenu.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.ContextMenu]::OpenedEvent)) }; -not $menuEvent.Handled }
    $boxes = @{}; $boxPanel = New-WtStack
    foreach ($key in 'Input', 'Reader', 'Plain', 'Own', 'None') { $boxes[$key] = [Windows.Controls.TextBox]::new(); $boxes[$key].Text = 'SRV-01'; if ($key -in 'Input', 'Reader') { Set-WtStyle $boxes[$key] $key }; [void]$boxPanel.Children.Add($boxes[$key]) }
    $ownMenu = New-WtHomePinContextMenu; $boxes.Own.ContextMenu = $ownMenu; $boxes.None.ContextMenu = $null
    $root.Child = $boxPanel; Set-UiLayout 480 300
    foreach ($key in 'Input', 'Reader') { $boxes[$key].SelectAll() }
    $opened = foreach ($key in 'Input', 'Reader', 'Plain', 'Own', 'None') { [int](& $openInput $boxes[$key]) }
    $menuLook = { param($box) @($box.ContextMenu.Items | ForEach-Object { if ($_ -is [Windows.Controls.Separator]) { '-' } else { "$($_.Header) $($_.InputGestureText)" } }) -join ',' }
    $can = { param($box, $name) $item = @($box.ContextMenu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] -and $_.Header -ceq $name })[0]; "$([int]$item.IsEnabled)$([string]$item.ToolTip)" }
    $editable = "$(& $can $boxes.Input '잘라내기')|$(& $can $boxes.Input '복사')|$(& $can $boxes.Input '모두 선택')"
    $readOnly = "$(& $can $boxes.Reader '잘라내기')|$(& $can $boxes.Reader '복사')|$(& $can $boxes.Reader '붙여넣기')|$(& $can $boxes.Reader '모두 선택')"
    $unselected = & $can $boxes.Plain '복사'
    # WPF가 누른 자리로 커서를 옮겨 고른 글이 풀리면, 열린 메뉴도 그 상태를 따른다(메뉴는 다시 만들지 않음)
    $firstMenu = $boxes.Input.ContextMenu; $boxes.Input.Select(0, 0); [void](& $openInput $boxes.Input); $moved = & $can $boxes.Input '잘라내기'
    Assert-WtTest '입력 칸 우클릭: 잘라내기 · 복사 · 붙여넣기 ─ 모두 선택(앱 메뉴 모양), 읽기 전용이면 고치는 항목만 꺼지고 이유를 말함, 칸마다 다른 메뉴, 달아 둔 메뉴 · 뺀 칸은 그대로' (
        ($opened -join '') -ceq '11111' -and (& $menuLook $boxes.Input) -ceq '잘라내기 Ctrl+X,복사 Ctrl+C,붙여넣기 Ctrl+V,-,모두 선택 Ctrl+A' -and (& $menuLook $boxes.Plain) -ceq (& $menuLook $boxes.Input) -and
        $boxes.Input.ContextMenu.ReadLocalValue([Windows.FrameworkElement]::StyleProperty).ResourceKey -ceq 'Home.PinMenu' -and $editable -ceq '1|1|1' -and $readOnly -ceq '0읽기만 할 수 있습니다|1|0읽기만 할 수 있습니다|1' -and $unselected -ceq '0글을 먼저 선택하세요' -and
        -not [object]::ReferenceEquals($boxes.Input.ContextMenu, $boxes.Reader.ContextMenu) -and [object]::ReferenceEquals($boxes.Input.ContextMenu, $firstMenu) -and $moved -ceq '0글을 먼저 선택하세요' -and
        [object]::ReferenceEquals($boxes.Own.ContextMenu, $ownMenu) -and -not $ownMenu.Items.Count -and $null -eq $boxes.None.ContextMenu) "$($opened -join '') · $(& $menuLook $boxes.Input) · 고치는 칸 $editable · 읽기 칸 $readOnly · 안 고름 $unselected · 풀림 $moved"
    $root.Child = $null
    # 나눔 버튼: 설정 · 메모 모드 줄 · 작업계획서 · 인프라 · 인쇄가 한 모양이고, 고른 칸을 바꿔도 칸 폭이 그대로다
    $segPanel = New-WtStack Vertical 8; $segShared = New-WtSegmented @(@('a', '작게'), @('b', '보통'), @('c', '트레이로 숨기기')) 'a' 'uiSeg' { }
    [void](Add-WtChild $segPanel $segShared); $segGroups = @($segShared)
    foreach ($pair in @('Memo.ModeStrip', 'Memo.ModeTab'), @('Plan.SideTabs', 'Plan.SideTab'), @('Page.Switch', 'Page.SwitchItem'), @('Print.SegBox', 'Print.Seg')) {
        $segBox = [Windows.Controls.Border]::new(); Set-WtStyle $segBox $pair[0]; $segRow = New-WtStack Horizontal; $segBox.Child = $segRow
        foreach ($text in '하나', '둘') { $segItem = [Windows.Controls.RadioButton]::new(); Set-WtStyle $segItem $pair[1]; $segItem.Content = $text; $segItem.GroupName = $pair[1]; $segItem.IsChecked = $text -ceq '하나'; [void]$segRow.Children.Add($segItem) }
        [void](Add-WtChild $segPanel $segBox); $segGroups += $segBox
    }
    $root.Child = $segPanel; Set-UiLayout 480 400
    $color = { param($key) $root.FindResource("B.$key").Color }
    $segWrong = @(foreach ($group in $segGroups) {
            $on, $off = $group.Child.Children[0], $group.Child.Children[1]; $strong = $root.FindResource('F.BodyStrong.Weight')
            if (-not ($group.Background.Color -eq (& $color 'Bg.Subtle') -and $group.Padding -eq [Windows.Thickness]::new(2) -and $group.CornerRadius -eq [Windows.CornerRadius]::new(4) -and
                    $on.Background.Color -eq (& $color 'Bg.Surface') -and $on.BorderBrush.Color -eq (& $color 'Border.Default') -and $on.BorderThickness -eq [Windows.Thickness]::new(1) -and
                    $on.Foreground.Color -eq (& $color 'Accent.Text') -and $on.FontWeight -eq $strong -and $off.Background.Color.A -eq 0 -and $off.BorderBrush.Color.A -eq 0 -and
                    $off.Foreground.Color -eq (& $color 'Text.Secondary') -and $off.FontWeight -ne $strong)) { "$($group.ActualHeight)" } })
    $segWidths = { @($segShared.Child.Children | ForEach-Object { $_.ActualWidth }) -join ',' }
    $segBefore = & $segWidths; $segShared.Child.Children[2].IsChecked = $true; Set-UiLayout 480 400
    Assert-WtTest '나눔 버튼: 다섯 곳이 같은 모양(옅은 바탕 안쪽 2, 고른 칸은 흰 면 + 선 1 + 강조 글자 600, 나머지는 투명 + 보조 글자)이고 고른 칸을 바꿔도 폭이 그대로 · 높이 32 · 28' (
        -not $segWrong.Count -and $segBefore -ceq (& $segWidths) -and (@($segGroups | ForEach-Object ActualHeight) -join ',') -ceq '32,28,28,28,32') "다름=$($segWrong -join ',') 폭 $segBefore → $(& $segWidths) · 높이 $(@($segGroups | ForEach-Object ActualHeight) -join ',')"
    $root.Child = $null
    # 표의 작은 글자(Table.CellSub 12)와 본문 글자(Table.Cell 14)의 기준선: 8배로 그려 글자 H의 아래 끝을 잰다(차이 0.5 이하)
    $lineRow = [Windows.Controls.Grid]::new(); $lineRow.Height = 32; $lineRow.VerticalAlignment = 'Top'; foreach ($n in 0, 1) { $lineRow.ColumnDefinitions.Add([Windows.Controls.ColumnDefinition]::new()) }
    $lineTexts = foreach ($n in 0, 1) { $lineText = New-WtText 'H' @('Table.Cell', 'Table.CellSub')[$n]; [Windows.Controls.Grid]::SetColumn($lineText, $n); [void]$lineRow.Children.Add($lineText); $lineText }
    $root.Child = $lineRow; Set-UiLayout 200 32
    $lineShot = [Windows.Media.Imaging.RenderTargetBitmap]::new(1600, 256, 768, 768, [Windows.Media.PixelFormats]::Pbgra32); $lineShot.Render($lineRow)
    $linePixels = [byte[]]::new(1600 * 4 * 256); $lineShot.CopyPixels($linePixels, 6400, 0)
    $lineEnds = foreach ($n in 0, 1) { $last = -1; for ($y = 255; $y -ge 0 -and $last -lt 0; $y--) { for ($x = 800 * $n; $x -lt 800 * $n + 400; $x += 2) { if ($linePixels[$y * 6400 + $x * 4 + 3] -gt 200) { $last = $y; break } } }; ($last + 1) / 8 }
    Assert-WtTest '표 글자 기준선: 작은 글자 칸은 줄 높이도 F.Caption(16)이라 본문 글자와 기준선 차이가 0.5 이하' (
        $lineTexts[1].LineHeight -eq 16 -and $lineEnds[0] -gt 16 -and [Math]::Abs($lineEnds[0] - $lineEnds[1]) -le 0.5) "본문 $($lineEnds[0]) · 작은 글자 $($lineEnds[1]) · 줄 높이 $($lineTexts[1].LineHeight)"
    $root.Child = $null
    # 편집 모달 창(New-WtEditModal): 창은 띄우지 않고 창 안 전체(Frame)를 숨김 호스트에 붙여 본다. 제목 줄 32 + 흰 카드(좌우 8) + 아래 줄 48(상태 글 왼쪽 16 · 단추 오른쪽 8)
    $modal = New-WtEditModal '메모' 760 600
    $modalWindow = $modal.Window; $frame = $modal.Frame; $modalWindow.Content = $null; $root.Child = $frame
    $modal.Status.Text = '저장됨'; $modalClose = New-WtButton '닫기'; [void](Add-WtChild $modal.Buttons $modalClose)
    Set-UiLayout 760 600
    $bodyBounds = Get-UiBounds $modal.Body; $statusBounds = Get-UiBounds $modal.Status; $buttonBounds = Get-UiBounds $modalClose; $chromeBounds = Get-UiBounds $modal.Close
    Assert-WtTest '편집 모달 창: 760 × 600(최소 480 × 360) · 크기 바꾸기 · 작업 표시줄 단추 없음 · 제목 줄 32(닫기 46 × 32, 툴팁 「닫기 (Esc)」) · 카드 좌우 8 · 아래 줄 48(상태 글 왼쪽 16 · 단추 오른쪽 8)' (
        $modalWindow.Title -ceq '메모' -and $modalWindow.Width -eq 760 -and $modalWindow.Height -eq 600 -and $modalWindow.MinWidth -eq 480 -and $modalWindow.MinHeight -eq 360 -and
        $modalWindow.ResizeMode -eq 'CanResize' -and -not $modalWindow.ShowInTaskbar -and $modal.Title.Text -ceq '메모' -and
        "$($bodyBounds.Left),$($bodyBounds.Top),$($bodyBounds.Right),$($bodyBounds.Bottom)" -ceq '8,32,752,552' -and $statusBounds.Left -eq 16 -and $buttonBounds.Right -eq 752 -and
        $buttonBounds.Top -ge 552 -and $buttonBounds.Bottom -le 600 -and "$($chromeBounds.Width)x$($chromeBounds.Height)" -ceq '46x32' -and $chromeBounds.Right -eq 760 -and $modal.Close.ToolTip -ceq '닫기 (Esc)' -and
        [Windows.Automation.AutomationProperties]::GetName($modal.Close) -ceq '창 닫기' -and $modal.Status.Style -eq $styles['EditModal.Status']) "(카드 $bodyBounds · 상태 $statusBounds · 단추 $buttonBounds · 창 닫기 $chromeBounds)"
    $root.Child = $null
    $small = New-WtEditModal '메모' 4000 3000
    $area = [Windows.SystemParameters]::WorkArea
    Assert-WtTest '편집 모달 창: 화면 작업 영역보다 크게 달라고 하면 가로 · 세로 32씩 작게 연다' ($small.Window.Width -eq $area.Width - 32 -and $small.Window.Height -eq $area.Height - 32) "$($small.Window.Width)x$($small.Window.Height) / $($area.Width)x$($area.Height)"
    # 입력칸 오류(Set-WtInputError): 글 바인딩이 없는 칸도 빨간 선 · 칸 안 오른쪽 오류 아이콘 · 이유 툴팁, 빈 문구로 지운다. 글 칸이 아니면 그대로
    $errorBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $errorBox 'Input'; $errorBox.Width = 240
    $plainCombo = [Windows.Controls.ComboBox]::new()
    $errorPanel = New-WtStack; [void](Add-WtChild $errorPanel $errorBox); [void](Add-WtChild $errorPanel $plainCombo)
    $root.Child = $errorPanel; Set-UiLayout 480 200
    Set-WtInputError $errorBox '시각을 확인하세요. 예: 09:00'; Set-WtInputError $plainCombo '고르세요.'; Set-UiLayout 480 200
    $icon = $errorBox.Template.FindName('ErrorIcon', $errorBox); $boxRect = Get-UiBounds $errorBox; $iconRect = Get-UiBounds $icon
    $marked = [Windows.Controls.Validation]::GetHasError($errorBox) -and $icon.Visibility -eq 'Visible' -and $errorBox.BorderBrush.Color -eq $root.FindResource('B.Status.Error.Icon').Color -and
        [string]$errorBox.ToolTip -ceq '시각을 확인하세요. 예: 09:00' -and $iconRect.Left -gt $boxRect.Left + $boxRect.Width / 2 -and $iconRect.Right -le $boxRect.Right -and -not [Windows.Controls.Validation]::GetHasError($plainCombo)
    Set-WtInputError $errorBox ''; Set-UiLayout 480 200
    Assert-WtTest '입력칸 오류: 빨간 선 · 칸 안 오른쪽 오류 아이콘 · 이유 툴팁, 빈 문구로 지움, 글 칸이 아니면 그대로' (
        $marked -and -not [Windows.Controls.Validation]::GetHasError($errorBox) -and $icon.Visibility -eq 'Collapsed' -and $errorBox.BorderBrush.Color -eq $root.FindResource('B.Border.Control').Color) "선=$($errorBox.BorderBrush) 아이콘=$($icon.Visibility) 칸=$boxRect 아이콘자리=$iconRect"
    $root.Child = $null

    # ---- 11-24 실사용 보고: 입력 칸 공통 동작 ----
    # 시각 칸 글(ConvertFrom-WtTimeInput): 0900 · 900 · 9:00 · 9도 09:00으로 받고, 틀린 글은 $null. 틀렸을 때 문구는 사람 말(HH:mm 같은 형식 기호 없음)
    $timeCases = [ordered]@{ '09:00' = '09:00'; '9:00' = '09:00'; '0900' = '09:00'; '900' = '09:00'; '9' = '09:00'; ' 22 ' = '22:00'; '2200' = '22:00'; '0' = '00:00'; '23:59' = '23:59'
        '2400' = $null; '9:60' = $null; '25' = $null; '09:0' = $null; '12345' = $null; 'abc' = $null; '' = $null; '9시' = $null; '9.00' = $null; '１２' = $null; '-9' = $null }
    $timeBad = @(foreach ($k in $timeCases.Keys) { $got = ConvertFrom-WtTimeInput $k; if ($got -cne $timeCases[$k]) { "[$k]→[$got]" } })
    Assert-WtTest '시각 칸 글: 0900 · 900 · 9:00 · 9 → 09:00, 틀린 글은 못 읽음, 문구는 「시각은 09:00처럼 입력하세요.」' (
        -not $timeBad.Count -and (Get-WtTimeInputHint) -ceq '시각은 09:00처럼 입력하세요.') ($timeBad -join ' ')
    # 한 줄 입력 칸에 Tab · Shift+Tab으로 들어가면 글 전체를 고른다(그림 01: Tab으로 들어간 시각 칸에 22:00을 쳐서 22:0009:00).
    # 실제 키 경로: Tab 키를 입력 관리자에 넣으면 WPF 키보드 이동이 포커스를 옮긴다. 키보드 상태(Tab이 눌려 있는지)만 검사용 값으로 바꾼다.
    # Shift+Tab은 WPF가 하는 대로 앞 칸으로 이동(MoveFocus Previous). 마우스 · 코드 포커스는 커서 그대로, 여러 줄 칸은 고르지 않는다
    $uiModule = Get-Module Ui
    & $uiModule { $script:testTab = $false; $script:testMods = [Windows.Input.ModifierKeys]::None
        $script:realTab = (Get-Item function:Test-WtTabNavigation).ScriptBlock; $script:realMods = (Get-Item function:Get-WtKeyModifiers).ScriptBlock
        function script:Test-WtTabNavigation { $script:testTab }
        function script:Get-WtKeyModifiers { $script:testMods } }
    $sendKey = { param([string]$Key) $a = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [Windows.Input.Key]$Key); $a.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent; [void][Windows.Input.InputManager]::Current.ProcessInput($a) }
    $keyForm = New-WtStack Vertical 8
    $titleBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $titleBox 'Input'; $titleBox.Text = '점검'
    $allDayCheck = [Windows.Controls.CheckBox]::new(); Set-WtStyle $allDayCheck 'Check'; $allDayCheck.Content = '하루 종일'
    $timeBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $timeBox 'Setting.Time'; $timeBox.Text = '09:00'
    $kindCombo = [Windows.Controls.ComboBox]::new(); Set-WtStyle $kindCombo 'Combo'; foreach ($v in '근무', '휴가') { [void]$kindCombo.Items.Add($v) }; $kindCombo.SelectedIndex = 0
    $noteBox = [Windows.Controls.TextBox]::new(); Set-WtStyle $noteBox 'Attendance.Note'; $noteBox.Text = '메모'
    foreach ($c in $titleBox, $allDayCheck, $timeBox, $kindCombo, $noteBox) { [void](Add-WtChild $keyForm $c) }
    $root.Child = $keyForm; Set-UiLayout 480 400
    try {
        & $uiModule { $script:testTab = $true }
        [void]$allDayCheck.Focus(); & $sendKey Tab
        $tabIn = "$($timeBox.IsKeyboardFocused)|$($timeBox.SelectedText)"
        [void]$allDayCheck.MoveFocus([Windows.Input.TraversalRequest]::new([Windows.Input.FocusNavigationDirection]::Previous))
        $shiftTabIn = "$($titleBox.IsKeyboardFocused)|$($titleBox.SelectedText)"
        [void]$kindCombo.Focus(); & $sendKey Tab
        $multiIn = "$($noteBox.IsKeyboardFocused)|$($noteBox.SelectionLength)"
        & $uiModule { $script:testTab = $false }
        $timeBox.CaretIndex = 2; [void]$titleBox.Focus(); [void]$timeBox.Focus()
        $codeIn = "$($timeBox.IsKeyboardFocused)|$($timeBox.SelectionLength)|$($timeBox.CaretIndex)"
        Assert-WtTest '한 줄 입력 칸 Tab(실제 키 경로) · Shift+Tab은 글 전체 선택(Input 바탕 스타일도), 여러 줄 칸 · 코드(마우스) 포커스는 커서 그대로' (
            $tabIn -ceq 'True|09:00' -and $shiftTabIn -ceq 'True|점검' -and $multiIn -ceq 'True|0' -and $codeIn -ceq 'True|0|2') "Tab $tabIn · Shift+Tab $shiftTabIn · 여러 줄 $multiIn · 코드 $codeIn"
        # 시각 칸(Register-WtTimeInput): 칸을 떠나면 0900 → 09:00, 못 읽는 글은 그대로(오류 표시는 저장하는 쪽)
        Register-WtTimeInput $timeBox
        $timeBox.Text = '0900'; [void]$timeBox.Focus(); [void]$titleBox.Focus(); $leftGood = $timeBox.Text
        $timeBox.Text = '9시'; [void]$timeBox.Focus(); [void]$titleBox.Focus(); $leftBad = $timeBox.Text
        $timeBox.Text = '930'; Update-WtTimeInput $timeBox; $direct = $timeBox.Text
        Assert-WtTest '시각 칸: 떠날 때 0900 → 09:00, 못 읽는 글은 그대로, 저장 전 Update-WtTimeInput도 같은 모양(930 → 09:30)' ($leftGood -ceq '09:00' -and $leftBad -ceq '9시' -and $direct -ceq '09:30') "$leftGood / $leftBad / $direct"
        # 폼 저장 키(Register-WtFormSaveKeys): 한 줄 칸 Enter · 어디서든 Ctrl+S는 저장, 여러 줄 칸 Enter는 줄 바꿈, 고르기 칸 · 체크 상자의 Enter는 저장 아님
        $global:uiSaves = 0
        Register-WtFormSaveKeys $keyForm { $global:uiSaves++ }
        [void]$titleBox.Focus(); & $sendKey Return; $enterSingle = $global:uiSaves
        $noteBox.CaretIndex = $noteBox.Text.Length; [void]$noteBox.Focus(); & $sendKey Return; $enterMulti = "$global:uiSaves|$($noteBox.Text -match "`n")"
        [void]$kindCombo.Focus(); & $sendKey Return; [void]$allDayCheck.Focus(); & $sendKey Return; $enterOther = $global:uiSaves
        & $uiModule { $script:testMods = [Windows.Input.ModifierKeys]::Control }
        [void]$allDayCheck.Focus(); & $sendKey S; [void]$noteBox.Focus(); & $sendKey S; $ctrlS = $global:uiSaves
        & $uiModule { $script:testMods = [Windows.Input.ModifierKeys]::Shift }
        [void]$titleBox.Focus(); & $sendKey Return; $shiftEnter = $global:uiSaves
        & $uiModule { $script:testMods = [Windows.Input.ModifierKeys]::None }
        Assert-WtTest '폼 저장 키(실제 키 경로): 한 줄 칸 Enter · 체크 상자 · 여러 줄 칸에서도 Ctrl+S는 저장, 여러 줄 칸 Enter는 줄 바꿈, 고르기 칸 · 체크 상자 Enter · Shift+Enter는 저장 아님' (
            $enterSingle -eq 1 -and $enterMulti -ceq '1|True' -and $enterOther -eq 1 -and $ctrlS -eq 3 -and $shiftEnter -eq 3) "$enterSingle / $enterMulti / $enterOther / $ctrlS / $shiftEnter"
        # 틀린 칸 포커스(Set-WtInputFocus): 글 칸은 글 전체 선택, 칸 묶음은 첫 칸, 끈 칸은 옮기지 않음
        $days = [Windows.Controls.Primitives.UniformGrid]::new(); $days.Columns = 2
        foreach ($n in '월', '화') { $d = [Windows.Controls.CheckBox]::new(); $d.Content = $n; [void]$days.Children.Add($d) }
        [void](Add-WtChild $keyForm $days); Set-UiLayout 480 400
        $timeBox.Text = '25:00'; [void]$titleBox.Focus()
        $focusText = "$(Set-WtInputFocus $timeBox)|$($timeBox.IsKeyboardFocused)|$($timeBox.SelectedText)"
        $focusGroup = "$(Set-WtInputFocus $days)|$($days.Children[0].IsKeyboardFocused)"
        $titleBox.IsEnabled = $false; $focusOff = "$(Set-WtInputFocus $titleBox)|$($days.Children[0].IsKeyboardFocused)"; $titleBox.IsEnabled = $true
        Assert-WtTest '틀린 칸 포커스: 글 칸은 포커스 + 글 전체 선택, 칸 묶음은 첫 칸, 끈 칸은 옮기지 않음' (
            $focusText -ceq 'True|True|25:00' -and $focusGroup -ceq 'True|True' -and $focusOff -ceq 'False|True') "$focusText / $focusGroup / $focusOff"
        # 설정 → 업무시간 시각 칸(그림 02와 같은 규칙): 830은 칸을 떠날 때, 1730은 Enter(실제 키 경로)로 저장하며 칸 글도 바뀐다. 못 읽는 글은 사람 말 오류 · 저장 안 함
        $root.Child = $null
        $workForm = & (Get-Module Pages) { New-WtWorkHoursForm }
        $root.Child = $workForm.Root; Set-UiLayout 680 600
        $startBox = $workForm.Boxes['work.start']; $endBox = $workForm.Boxes['work.end']
        $startBox.Text = '830'; [void]$startBox.Focus(); [void]$endBox.Focus()
        $leaveSave = "$($startBox.Text)|$((Get-WtWorkHours)['work.start'])"
        $endBox.Text = '1730'; [void]$endBox.Focus(); & $sendKey Return
        $enterSave = "$($endBox.Text)|$((Get-WtWorkHours)['work.end'])"
        $startBox.Text = '8시'; [void]$startBox.Focus(); [void]$endBox.Focus()
        $badSave = "$($workForm.Errors['work.start'].Text)|$((Get-WtWorkHours)['work.start'])|$([Windows.Controls.Validation]::GetHasError($startBox))"
        Set-WtWorkHours @{ 'work.days' = @(1, 2, 3, 4, 5); 'work.start' = '09:00'; 'work.end' = '18:00'; 'work.lunchStart' = '12:00'; 'work.lunchEnd' = '13:00'; 'work.halfDay' = '' }
        Assert-WtTest '설정 업무시간 시각 칸: 830 → 08:30(떠날 때) · 1730 → 17:30(Enter)으로 저장 · 칸 글도 바뀜, 못 읽는 글은 「시각은 09:00처럼 입력하세요.」 · 저장 안 함' (
            $leaveSave -ceq '08:30|08:30' -and $enterSave -ceq '17:30|17:30' -and $badSave -ceq '시각은 09:00처럼 입력하세요.|08:30|True') "$leaveSave / $enterSave / $badSave"
    } finally {
        $root.Child = $null
        & $uiModule { Set-Item function:script:Test-WtTabNavigation $script:realTab; Set-Item function:script:Get-WtKeyModifiers $script:realMods }
    }
    # 단추 펼침 메뉴 자리(Set-WtButtonMenuPlacement): 오른쪽 끝 단추는 메뉴 오른쪽 끝을 단추 오른쪽 끝에 맞춰 단추 바로 아래. 팝업은 띄우지 않고 WPF가 쓰는 배치 함수로 계산한다
    $edgeButton = New-WtButton '' -Kind Icon -Icon 0xE710; $edgeButton.HorizontalAlignment = 'Right'; $edgeButton.VerticalAlignment = 'Top'
    $edgeButton.ContextMenu = New-WtHomePinContextMenu
    foreach ($name in '새 일정', '새 루틴') { [void]$edgeButton.ContextMenu.Items.Add((New-WtMenuItem $name { })) }
    $edgeHost = [Windows.Controls.Grid]::new(); [void]$edgeHost.Children.Add($edgeButton)
    $root.Child = $edgeHost; Set-UiLayout 400 300
    $edgeMenu = $edgeButton.ContextMenu
    $edgeMenu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $edgeMenu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $sizeParameters = [Windows.Interop.HwndSourceParameters]::new('UI menu size'); $sizeParameters.WindowStyle = 0; $sizeParameters.Width = 300; $sizeParameters.Height = 300
    $sizeSource = [Windows.Interop.HwndSource]::new($sizeParameters)
    try { $sizeSource.RootVisual = $edgeMenu; $edgeMenu.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)); $edgeSize = $edgeMenu.DesiredSize }
    finally { $sizeSource.RootVisual = $null; $sizeSource.Dispose() }
    $edge = Get-UiBounds $edgeButton
    Set-WtButtonMenuPlacement $edgeButton -Right
    $placedRight = @($edgeMenu.CustomPopupPlacementCallback.Invoke($edgeSize, [Windows.Size]::new($edgeButton.ActualWidth, $edgeButton.ActualHeight), [Windows.Point]::new(0, 0)))[0].Point
    $rightOk = $edgeMenu.Placement -eq 'Custom' -and [object]::ReferenceEquals($edgeMenu.PlacementTarget, $edgeButton) -and
        [Math]::Abs($edge.Left + $placedRight.X + $edgeSize.Width - $edge.Right) -lt 0.5 -and [Math]::Abs($placedRight.Y - $edgeButton.ActualHeight) -lt 0.5 -and $edge.Left + $placedRight.X + $edgeSize.Width -le 400
    Set-WtButtonMenuPlacement $edgeButton
    Assert-WtTest '단추 펼침 메뉴 자리: -Right면 메뉴 오른쪽 끝을 단추 오른쪽 끝에 맞춰 바로 아래(창 안), 없으면 단추 아래(Bottom)' (
        $rightOk -and $edgeMenu.Placement -eq 'Bottom' -and $edge.Left + $edgeSize.Width -gt 400) "단추=$edge 메뉴=$edgeSize 자리=$placedRight"
    $root.Child = $null
    # 메뉴 항목(New-WtMenuItem · New-WtMenuCaption): 메뉴는 부모를 가질 수 없어서 공통 메뉴를 숨김 호스트의 맨 위 요소로 두고 연 것처럼 배치한다.
    # 누름은 UIA 누르기라 클릭과 같은 MenuItem 경로를 탄다. 팝업 창 · OS 입력은 보지 않는다
    $menu = New-WtHomePinContextMenu
    $menu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $menu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $global:uiMenuPicked = [Collections.Generic.List[object]]::new()
    $menuItems = @((New-WtMenuCaption '정렬'), (New-WtMenuItem '제목' { param($v) $global:uiMenuPicked.Add($v) } 'title' -Checked),
        (New-WtMenuItem '수정일' { param($v) $global:uiMenuPicked.Add($v.By) } @{ By = 'updated' }), (New-WtMenuItem '수동' { $global:uiMenuPicked.Add('값 없음') }))
    foreach ($item in $menuItems) { [void]$menu.Items.Add($item) }
    $invokeItem = { param($Item) ([Windows.Automation.Provider.IInvokeProvider]([Windows.Automation.Peers.MenuItemAutomationPeer]::new($Item).GetPattern([Windows.Automation.Peers.PatternInterface]::Invoke))).Invoke() }
    $menuParameters = [Windows.Interop.HwndSourceParameters]::new('UI menu test'); $menuParameters.WindowStyle = 0; $menuParameters.Width = 300; $menuParameters.Height = 300
    $menuSource = [Windows.Interop.HwndSource]::new($menuParameters)
    try {
        $menuSource.RootVisual = $menu
        [void]$menu.ApplyTemplate(); $menu.Measure([Windows.Size]::new(300, 300)); $menu.Arrange([Windows.Rect]::new(0, 0, 300, 300)); $menu.UpdateLayout()
        $headers = @($menuItems | ForEach-Object { [string]$_.Header }) -join ','
        Assert-WtTest '공통 메뉴 항목: 묶음 이름은 누를 수 없는 흐린 줄, 고른 항목은 앞에 ✓, 줄 높이 32' (
            $headers -ceq '정렬,✓ 제목,수정일,수동' -and -not $menuItems[0].IsEnabled -and @($menuItems[1..3] | Where-Object IsEnabled).Count -eq 3 -and
            $menuItems[0].Foreground.Color -eq $menu.FindResource('B.Text.Disabled').Color -and -not @($menuItems | Where-Object { $_.ActualHeight -ne 32 }).Count) "$headers / 높이 $(@($menuItems | ForEach-Object ActualHeight) -join ',')"
        foreach ($item in $menuItems[1..3]) {
            $route = Test-WtTestInputPath -View $menu -Element $item -Target $item
            Assert-WtTest "공통 메뉴 항목 숨김 좌표 경로: $($item.Header)" $route.Ok $route.Path
        }
        $captionRoute = Test-WtTestInputPath -View $menu -Element $menuItems[0] -Target $menuItems[0]
        Assert-WtTest '공통 메뉴 항목: 묶음 이름 자리를 눌러도 그 줄에 닿지 않는다 (좌표 경로=False)' ($captionRoute.Point -and -not $captionRoute.Ok) $captionRoute.Path
        foreach ($item in $menuItems[1..3]) { & $invokeItem $item }
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $captionBlocked = $false
        try { & $invokeItem $menuItems[0] } catch { $captionBlocked = $true }
        Assert-WtTest '공통 메뉴 항목: 누르면 그 항목의 값으로 한 번씩 부르고(값 없는 항목도), 묶음 이름은 누를 수 없다' (($global:uiMenuPicked -join ',') -ceq 'title,updated,값 없음' -and $captionBlocked) ($global:uiMenuPicked -join ',')
    } finally { $menuSource.Dispose() }
    # 11-24 둘째 판 그룹 D: 메뉴 항목 왼쪽 아이콘(Font.Icon 16 · B.Text.Secondary, 글자와 사이 12) · 위험 항목(글자 · 아이콘 Btn.Danger 빨강) · 하위 메뉴 머리 아이콘.
    # 아이콘 없는 항목은 자리를 잡지 않아 다른 탭 메뉴 모양(글자 왼쪽 12) 그대로다. 숨김 호스트에 배치해 실제 좌표를 잰다
    $findText = {
        param($Root, [string]$Text)
        $queue = [Collections.Generic.Queue[Windows.DependencyObject]]::new(); $queue.Enqueue($Root)
        while ($queue.Count) {
            $node = $queue.Dequeue()
            if ($node -is [Windows.Controls.TextBlock] -and $node.Text -ceq $Text) { return $node }
            for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($node); $i++) { $queue.Enqueue([Windows.Media.VisualTreeHelper]::GetChild($node, $i)) }
        }
    }
    $dangerProbe = New-WtButton '삭제' -Kind Danger
    $root.Child = $dangerProbe; Set-UiLayout
    $dangerColor = $dangerProbe.Foreground.Color
    $root.Child = $null
    $iconMenu = New-WtHomePinContextMenu
    $iconMenu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $iconMenu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $global:uiIconPicked = [Collections.Generic.List[object]]::new()
    $iconItems = @((New-WtMenuItem '새 탭에서 열기' { param($v) $global:uiIconPicked.Add($v) } 'open' -Icon 0xE8A7), (New-WtMenuItem '꺼진 항목' { } -Icon 0xE7B8),
        (New-WtSubmenuItem '폴더로 옮기기' -Icon 0xE8DE), (New-WtMenuItem '삭제' { param($v) $global:uiIconPicked.Add($v) } 'delete' -Icon 0xE74D -Danger),
        (New-WtMenuItem '꺼진 위험' { } -Icon 0xE74D -Danger), (New-WtMenuItem '아이콘 없음' { }))
    [void]$iconItems[2].Items.Add((New-WtMenuItem '폴더 없음' { }))
    $iconItems[1].IsEnabled = $false; $iconItems[4].IsEnabled = $false
    foreach ($item in $iconItems[0..2]) { [void]$iconMenu.Items.Add($item) }
    [void]$iconMenu.Items.Add([Windows.Controls.Separator]::new())
    foreach ($item in $iconItems[3..5]) { [void]$iconMenu.Items.Add($item) }
    $iconParameters = [Windows.Interop.HwndSourceParameters]::new('UI menu icon test'); $iconParameters.WindowStyle = 0; $iconParameters.Width = 320; $iconParameters.Height = 400
    $iconSource = [Windows.Interop.HwndSource]::new($iconParameters)
    try {
        $iconSource.RootVisual = $iconMenu
        [void]$iconMenu.ApplyTemplate(); $iconMenu.Measure([Windows.Size]::new(320, 400)); $iconMenu.Arrange([Windows.Rect]::new(0, 0, 320, 400)); $iconMenu.UpdateLayout()
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        $color = { param($Key) $iconMenu.FindResource($Key).Color }
        $rows = foreach ($item in $iconItems) {
            $text = & $findText $item ([string]$item.Header)
            $icon = $item.Icon
            [pscustomobject]@{ Name = [string]$item.Header; TextX = $text.TranslatePoint([Windows.Point]::new(0, 0), $item).X; Height = $item.ActualHeight; Text = $item.Foreground.Color
                IconX = if ($icon) { $icon.TranslatePoint([Windows.Point]::new(0, 0), $item).X } else { $null }; IconW = if ($icon) { $icon.ActualWidth } else { $null }
                IconColor = if ($icon) { $icon.Foreground.Color } else { $null }; IconFont = if ($icon) { "$($icon.FontFamily.Source)|$($icon.FontSize)" } else { '' } }
        }
        $detail = ($rows | ForEach-Object { "$($_.Name): 글자x=$($_.TextX) 아이콘x=$($_.IconX) 폭=$($_.IconW) 높이=$($_.Height)" }) -join ' / '
        $font = "$($iconMenu.FindResource('Font.Icon').Source)|$($iconMenu.FindResource('F.Icon'))"
        $withIcon = @($rows[0..4])
        Assert-WtTest '메뉴 아이콘 자리: 아이콘 왼쪽 12 · 폭 16 · 글자는 아이콘 뒤 12(40), 아이콘 없는 항목은 글자 왼쪽 12 그대로, 줄 높이 32' (
            -not @($withIcon | Where-Object { $_.IconX -ne 12 -or $_.IconW -ne 16 -or $_.TextX -ne 40 -or $_.IconFont -cne $font }).Count -and
            $rows[5].IconX -eq $null -and $rows[5].TextX -eq 12 -and -not @($rows | Where-Object { $_.Height -ne 32 }).Count) $detail
        Assert-WtTest '메뉴 아이콘 색: 보통 B.Text.Secondary, 위험은 글자 · 아이콘 모두 Btn.Danger 빨강, 꺼지면 둘 다 B.Text.Disabled' (
            $rows[0].IconColor -eq (& $color 'B.Text.Secondary') -and $rows[0].Text -eq (& $color 'B.Text.Primary') -and $rows[2].IconColor -eq (& $color 'B.Text.Secondary') -and
            $rows[1].IconColor -eq (& $color 'B.Text.Disabled') -and $rows[1].Text -eq (& $color 'B.Text.Disabled') -and
            $rows[3].Text -eq $dangerColor -and $rows[3].IconColor -eq $dangerColor -and $dangerColor -eq (& $color 'B.Status.Error.Text') -and
            $rows[4].Text -eq (& $color 'B.Text.Disabled') -and $rows[4].IconColor -eq (& $color 'B.Text.Disabled')) (($rows | ForEach-Object { "$($_.Name) 글자=$($_.Text) 아이콘=$($_.IconColor)" }) -join ' / ')
        $chevron = $iconItems[2].Template.FindName('SubmenuChevron', $iconItems[2])
        Assert-WtTest '메뉴 아이콘: 하위 메뉴 머리도 같은 자리 · 오른쪽 › 그대로' ($chevron -and $chevron.Text -ceq [string][char]0xE76C -and $chevron.IsVisible -and
            [object]::ReferenceEquals($iconItems[2].Style, $iconMenu.FindResource('Home.PinSubmenuItem')))
        foreach ($item in $iconItems[0], $iconItems[3]) {
            $route = Test-WtTestInputPath -View $iconMenu -Element $item.Icon -Target $item
            Assert-WtTest "메뉴 아이콘 숨김 좌표 경로: $($item.Header)의 아이콘 자리를 누르면 그 항목" $route.Ok $route.Path
        }
        foreach ($item in $iconItems[0], $iconItems[3]) { & $invokeItem $item }
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
        Assert-WtTest '메뉴 아이콘: 아이콘 · 위험 항목도 누르면 값으로 한 번씩 부른다' (($global:uiIconPicked -join ',') -ceq 'open,delete') ($global:uiIconPicked -join ',')
    } finally { $iconSource.Dispose() }
    # 빈 화면 안내(New-WtEmptyState): 가운데에 한 줄 + 버튼. 버튼 하나는 글 아래 12, 여럿이면 한 줄에 사이 8. 숨긴 버튼은 그 간격도 빠진다
    $middle = { param($r) ($r.Left + $r.Right) / 2 }
    $folderAdd = New-WtButton '폴더 추가' -Icon 0xE710
    $single = New-WtEmptyState '스크립트 폴더가 없습니다.' $folderAdd
    $root.Child = $single.Root; Set-UiLayout
    $line = Get-UiBounds $single.Text; $button = Get-UiBounds $folderAdd
    Assert-WtTest '빈 화면 안내: 한 줄(T.Sub)과 버튼이 가로 · 세로 가운데, 버튼은 글 아래 12' (
        $single.Text.Style -eq $styles['T.Sub'] -and $single.Text.Text -ceq '스크립트 폴더가 없습니다.' -and $single.Root.Children.Count -eq 2 -and
        [Math]::Abs((& $middle $line) - $root.Width / 2) -le 1 -and [Math]::Abs((& $middle $button) - $root.Width / 2) -le 1 -and
        $button.Top - $line.Bottom -eq 12 -and [Math]::Abs(($line.Top + $button.Bottom) / 2 - $root.Height / 2) -le 1) "글=$line 버튼=$button"
    $route = Test-WtTestInputPath -View $root -Element $folderAdd -Target $folderAdd
    Assert-WtTest '빈 화면 안내 숨김 좌표 경로: 폴더 추가' $route.Ok $route.Path
    $folderAdd.Visibility = 'Collapsed'; Set-UiLayout
    $alone = Get-UiBounds $single.Text
    Assert-WtTest '빈 화면 안내: 버튼을 숨기면 그 위 간격도 빠져 글만 가운데' ([Math]::Abs(($alone.Top + $alone.Bottom) / 2 - $root.Height / 2) -le 1) "글=$alone"
    $pair = @((New-WtButton '새 메모' -Icon 0xE710), (New-WtButton '빠른 이동' -Icon 0xE721))
    $double = New-WtEmptyState -Buttons $pair
    $double.Text.Text = '메모가 없습니다.'
    $root.Child = $double.Root; Set-UiLayout
    $first = Get-UiBounds $pair[0]; $second = Get-UiBounds $pair[1]; $line = Get-UiBounds $double.Text
    Assert-WtTest '빈 화면 안내: 버튼이 여럿이면 한 줄에 사이 8로 가운데, 글 아래 12 (글은 나중에 바꿔도 됨)' (
        $first.Top -eq $second.Top -and $second.Left - $first.Right -eq 8 -and [Math]::Abs(($first.Left + $second.Right) / 2 - $root.Width / 2) -le 1 -and
        $first.Top - $line.Bottom -eq 12 -and [Math]::Abs((& $middle $line) - $root.Width / 2) -le 1) "글=$line 버튼=$first $second"
    foreach ($target in $pair) {
        $route = Test-WtTestInputPath -View $root -Element $target -Target $target
        Assert-WtTest "빈 화면 안내 숨김 좌표 경로: $(@(Get-WtTestTexts $target)[-1])" $route.Ok $route.Path
    }
    $root.Child = $null
    # 설정 · 도움말 갈래(New-WtTabbedPage): 다른 갈래를 누르면 WPF가 그 내용의 첫 포커스 자리로 포커스를 옮긴다. 그 자리가
    # 스크롤 면이라 중간의 단추가 포커스를 받아 스크롤이 내려가지 않는다(11-22 실사용 보고 12: 도움말 → 탭 안내가 「근태」 부근부터 보였음).
    # 가짜 탭을 등록해 도움말 「탭 안내」 중간(설명 40줄 아래)에 누를 수 있는 단추를 두고, 머리 누름은 실제 처리(OnMouseLeftButtonDown → 포커스)를 탄다
    $savedAddons = & (Get-Module Addons) { , $script:addons.ToArray() }
    try {
        & (Get-Module Addons) { $script:addons.Clear() }
        Register-WtAddon -Id 'ui-help' -Title '가짜 탭' -Order 10 -NewView { } -Help @(1..40 | ForEach-Object { "가짜 설명 줄 $_" }) -HelpCard { New-WtButton '중간 단추' }
        $helpPage = New-WtHelpPage
        $root.Child = $helpPage; Set-UiLayout 944 640
        $tabs = $helpPage.Tag.Tabs
        $tabItem = @($tabs.Items | Where-Object { [string]$_.Header -ceq '탭 안내' })[0]
        [Windows.Input.Keyboard]::ClearFocus()
        $press = [Windows.Input.MouseButtonEventArgs]::new([Windows.Input.Mouse]::PrimaryDevice, 0, [Windows.Input.MouseButton]::Left)
        $press.RoutedEvent = [Windows.UIElement]::MouseLeftButtonDownEvent
        $tabItem.RaiseEvent($press); Set-UiLayout 944 640
        $scroll = $tabItem.Content.Tag
        $middle = @(foreach ($b in @(Get-WtVisualChild $scroll ([Windows.Controls.Button]))) { $b })[0]
        $focused = [Windows.Input.Keyboard]::FocusedElement
        Assert-WtTest '설정 · 도움말 갈래 숨김 배치: 다른 갈래를 누르면 맨 위(스크롤 0)부터 보이고, 첫 포커스는 스크롤 면(중간 단추 아님)' (
            [object]::ReferenceEquals($tabs.SelectedItem, $tabItem) -and $scroll.ScrollableHeight -gt 0 -and $scroll.VerticalOffset -eq 0 -and
            [object]::ReferenceEquals($focused, $scroll) -and $null -ne $middle -and -not $middle.IsKeyboardFocused -and
            $scroll.FocusVisualStyle -eq $styles['Focus.Inside']) "선택 $($tabs.SelectedItem.Header) · 스크롤 $($scroll.VerticalOffset)/$($scroll.ScrollableHeight) · 포커스 $(if ($focused) { $focused.GetType().Name })"
    } finally {
        $root.Child = $null
        & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach ($item in $items) { $script:addons.Add($item) } } $savedAddons
    }
    # 설정 → 기능: 하위 탭 이름은 등록 목록에서 오고, 모듈과 설정 행은 그 탭을 처음 누를 때만 읽는다. 전체는 세 상태 체크
    $uiAddonsDir = Join-Path $test.App 'addons'
    [void][IO.Directory]::CreateDirectory($uiAddonsDir)
    $lazySource = @'
# @wt-addon {"id":"lazy-id","title":"가짜 이름","icon":59425,"order":10,"hooks":["SettingRows"]}
Register-WtAddon -Id 'lazy-id' -Title '가짜 이름' -Order 10 -NewView {} -SettingRows { $global:uiRowCalls['lazy-id']++; @{ Group = '묶음'; Label = 'lazy-id 항목'; Control = [Windows.Controls.TextBox]::new(); Note = '도움말' } } -Shortcuts @(@('Ctrl + S', '저장하기', '가짜 주제'), @('Esc / Alt + ←', '뒤로', '다른 주제'))
'@
    foreach ($pair in @('ui-lazy-a', '가'), @('ui-lazy-b', '나')) { Set-Content (Join-Path $uiAddonsDir "$($pair[0]).psm1") ($lazySource.Replace('lazy-id', $pair[0]).Replace('가짜 이름', "가짜 $($pair[1])")) -Encoding utf8 }
    $savedAddons = & (Get-Module Addons) { , $script:addons.ToArray() }
    $pagesModule = Get-Module Pages; $global:uiRowCalls = @{ 'ui-lazy-a' = 0; 'ui-lazy-b' = 0 }
    $clickOn = { param($Control) if ($Control -is [Windows.Controls.CheckBox]) { $Control.IsChecked = -not $Control.IsChecked }; $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $Control)) }
    try {
        & (Get-Module Addons) { $script:addons.Clear() }
        Import-WtAddonDirectory $uiAddonsDir
        Register-WtAddon -Id 'ui-fail' -Title '가짜 고장' -Order 20 -NewView { } -SettingRows { throw '행 실패' }
        Register-WtAddon -Id 'ui-home' -Title '늘 켜짐' -Order 1 -NewView { } -Required
        $settingsPage = New-WtSettingsPage
        $root.Child = $settingsPage; Set-UiLayout 944 640
        $nav = $settingsPage.Tag.Tabs
        Assert-WtTest '설정 갈래 여섯: 첫 갈래만 만들고 나머지는 고를 때 만든다' (($nav.Items.Header -join ',') -ceq '일반,알림,업무시간,휴무일,기능,데이터' -and $nav.Items[0].Content -and -not @($nav.Items | Select-Object -Skip 1 | Where-Object Content).Count)
        foreach ($item in $nav.Items) { $route = Test-WtTestInputPath -View $root -Element $item -Target $item; Assert-WtTest "설정 갈래 숨김 좌표 경로: $($item.Header)" $route.Ok $route.Path }
        Select-WtPageTab $settingsPage '기능'; Set-UiLayout 944 640
        $feature = & $pagesModule { $script:featureUi }
        Assert-WtTest '설정 → 기능: 하위 탭은 등록 목록 그대로(늘 켜진 것 제외), 전체에서는 아무 모듈도 읽지 않는다' ((@($feature.Tabs.Buttons.Values | ForEach-Object Content) -join ',') -ceq '전체,가짜 가,가짜 나,가짜 고장' -and
            (Get-WtAddon -Id 'ui-lazy-a').Lazy -and (Get-WtAddon -Id 'ui-lazy-b').Lazy -and $feature.All.IsChecked -eq $true -and $feature.Count.Text -ceq '3개 켜짐') "$(@($feature.Tabs.Buttons.Values | ForEach-Object Content) -join ',')"
        foreach ($target in @($feature.All) + @($feature.Checks.Values) + @($feature.Tabs.Buttons.Values)) { $route = Test-WtTestInputPath -View $root -Element $target -Target $target; Assert-WtTest "설정 → 기능 숨김 좌표 경로: $([Windows.Automation.AutomationProperties]::GetName($target))$($target.Content)" $route.Ok $route.Path }
        & $clickOn $feature.Checks['ui-lazy-b']
        $someOff = "$($feature.All.IsChecked)|$($feature.Count.Text)|$(@(Get-WtSetting 'addons.disabled') -join ',')"
        & $clickOn $feature.All
        $allOn = "$($feature.All.IsChecked)|$(@(Get-WtSetting 'addons.disabled' | Where-Object { $_ }).Count)"
        & $clickOn $feature.All
        $allOff = "$($feature.All.IsChecked)|$($feature.Count.Text)|$(@($feature.Checks.Values | Where-Object IsChecked).Count)"
        & $clickOn $feature.All
        Assert-WtTest '설정 → 기능 → 전체: 일부만 켜지면 세 번째 상태(-), 누르면 모두 켜기 → 모두 끄기' ($someOff -ceq '|3개 중 2개 켜짐|ui-lazy-b' -and $allOn -ceq 'True|0' -and $allOff -ceq 'False|3개 중 0개 켜짐|0' -and $feature.All.IsChecked -eq $true) "$someOff / $allOn / $allOff"
        Set-WtSetting 'addons.disabled' @('gone-tab')
        & $clickOn $feature.Checks['ui-lazy-b']
        Assert-WtTest '설정 → 기능: 등록되지 않은 기능의 꺼짐 표시는 지우지 않는다' ((@(Get-WtSetting 'addons.disabled') -join ',') -ceq 'gone-tab,ui-lazy-b') "$(@(Get-WtSetting 'addons.disabled') -join ',')"
        Set-WtSetting 'addons.disabled' @()
        & $clickOn $feature.Tabs.Buttons['ui-lazy-a']; Set-UiLayout 944 640
        Assert-WtTest '설정 → 기능 → 하나: 누른 기능의 모듈과 설정 행만 읽는다' (-not (Get-WtAddon -Id 'ui-lazy-a').Lazy -and (Get-WtAddon -Id 'ui-lazy-b').Lazy -and $global:uiRowCalls['ui-lazy-a'] -eq 1 -and $global:uiRowCalls['ui-lazy-b'] -eq 0 -and
            'ui-lazy-a 항목' -in @(Get-WtTestTexts $feature.Host) -and '묶음' -in @(Get-WtTestTexts $feature.Host))
        & $clickOn $feature.Checks['ui-lazy-a']
        $offRows = $feature.Rows.Children.Count; $offList = @(Get-WtSetting 'addons.disabled') -join ','
        & $clickOn $feature.Checks['ui-lazy-a']
        Assert-WtTest '설정 → 기능 → 하나: 끄면 설정이 사라지고 켜면 다시 나온다' ($offRows -eq 0 -and $offList -ceq 'ui-lazy-a' -and $feature.Rows.Children.Count -eq 2 -and -not @(Get-WtSetting 'addons.disabled' | Where-Object { $_ }).Count)
        & $clickOn $feature.Tabs.Buttons['ui-fail']
        Assert-WtTest '설정 → 기능: 설정을 만들지 못한 기능은 이유 한 줄만 보인다' (@(Get-WtTestTexts $feature.Rows | Where-Object { $_ -like '가짜 고장 설정을 만들지 못했습니다. *행 실패*' }).Count -eq 1)
        $global:uiUndo = ''
        Show-WtSettingNotice '하나를 지웠습니다.' { param($v) $global:uiUndo = "$v" } '되돌릴 값'; Set-UiLayout 944 640
        $notice = & $pagesModule { $script:settingNotice }
        $route = Test-WtTestInputPath -View $root -Element $notice.Undo -Target $notice.Undo
        & $clickOn $notice.Undo
        Assert-WtTest '설정 알림 줄: 10초 · 실행 취소는 받은 값으로 되돌리고 줄을 거둔다' ($route.Ok -and $notice.Timer.Interval.TotalSeconds -eq 10 -and $global:uiUndo -ceq '되돌릴 값' -and -not (& $pagesModule { $script:settingNotice })) "$($route.Path) $global:uiUndo"
        # 도움말 → 단축키: 키캡 · 찾기(모든 탭) · 지연 로드
        $root.Child = $null
        $helpPage = New-WtHelpPage
        $root.Child = $helpPage; Set-UiLayout 944 640
        $keys = & $pagesModule { $script:keyUi }
        Assert-WtTest '도움말 → 단축키: 처음에는 공통 · 전역만, 다른 탭 모듈은 아직 읽지 않는다' ((@($keys.Tabs.Buttons.Values | ForEach-Object Content) -join ',') -ceq '공통 · 전역,가짜 가,가짜 나' -and (Get-WtAddon -Id 'ui-lazy-b').Lazy -and
            '전역 바로 가기 키' -in @(Get-WtTestTexts $keys.Body) -and '앱 공통' -in @(Get-WtTestTexts $keys.Body)) "$(@($keys.Tabs.Buttons.Values | ForEach-Object Content) -join ',')"
        & $clickOn $keys.Tabs.Buttons['ui-lazy-a']
        Assert-WtTest '도움말 → 단축키 → 탭: 주제마다 카드 하나, 키는 하나씩 키캡으로' ((@(Get-WtTestTexts $keys.Body) -join '|') -ceq '가짜 주제|Ctrl|S|저장하기|다른 주제|Esc|또는|Alt|←|뒤로') (@(Get-WtTestTexts $keys.Body) -join '|')
        $keys.Search.Text = '저장'
        & $pagesModule { $script:keyUi.Timer.Stop(); Update-WtKeyList -Top }
        $hits = @(Get-WtTestTexts $keys.Body)
        Assert-WtTest '단축키 찾기: 모든 탭에서 찾고 탭마다 개수를 보이며, 맞지 않는 탭은 고를 수 없다' ('가짜 가 › 가짜 주제' -in $hits -and '가짜 나 › 가짜 주제' -in $hits -and '뒤로' -notin $hits -and -not (Get-WtAddon -Id 'ui-lazy-b').Lazy -and
            $keys.Tabs.Buttons['ui-lazy-a'].Resources['Util.Count'] -ceq '1' -and $keys.Tabs.Buttons['*'].Resources['Util.Count'] -ceq '0' -and -not $keys.Tabs.Buttons['*'].IsEnabled) ($hits -join '|')
        $keys.Search.Text = 'ctrl+s'
        & $pagesModule { $script:keyUi.Timer.Stop(); Update-WtKeyList -Top }
        $byKey = @(Get-WtTestTexts $keys.Body | Where-Object { $_ -ceq '저장하기' }).Count
        $keys.Search.Text = '없는 키'
        & $pagesModule { $script:keyUi.Timer.Stop(); Update-WtKeyList -Top }
        $none = @(Get-WtTestTexts $keys.Body) -join ''
        $escape = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [Windows.Input.Key]::Escape); $escape.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
        $keys.Search.RaiseEvent($escape)
        Assert-WtTest '단축키 찾기: 띄어쓰지 않은 키 글도 찾고, 없으면 알리고, Esc는 찾기만 비운다' ($byKey -eq 2 -and $none -ceq '찾은 단축키가 없습니다.' -and $escape.Handled -and -not $keys.Search.Text -and '저장하기' -in @(Get-WtTestTexts $keys.Body)) "$byKey / $none"
        Select-WtPageTab $helpPage '정보'
        $infoTexts = @(Get-WtTestTexts $helpPage.Tag.Tabs.SelectedItem.Content)
        & $uiModule { $script:savedModifiers = ${function:Get-WtKeyModifiers}; function script:Get-WtKeyModifiers { [Windows.Input.ModifierKeys]::Control } }
        & $pagesModule { function script:Get-WtKeyModifiers { [Windows.Input.ModifierKeys]::Control } }
        $find = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [Windows.Input.Key]::F); $find.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
        $helpPage.RaiseEvent($find)
        & $pagesModule { Remove-Item Function:script:Get-WtKeyModifiers }; & $uiModule { Set-Item Function:script:Get-WtKeyModifiers $script:savedModifiers }
        Assert-WtTest '도움말 Ctrl+F: 어느 갈래에서든 단축키 찾기로 간다' ($find.Handled -and [string]$helpPage.Tag.Tabs.SelectedItem.Header -ceq '단축키')
        Assert-WtTest '도움말 → 정보: 원본은 「개발 원본」, 데이터 폴더와 PowerShell 버전' (@($infoTexts | Where-Object { $_ -like '개발 원본 · PowerShell *' }).Count -eq 1 -and (Get-WtDataRoot) -in $infoTexts) ($infoTexts -join '|')
    } finally {
        $root.Child = $null; Set-WtSetting 'addons.disabled' @()
        Remove-Variable uiRowCalls, uiUndo -Scope Global -ErrorAction Ignore
        foreach ($name in 'ui-lazy-a', 'ui-lazy-b') { Remove-Module $name -Force -ErrorAction Ignore }
        & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach ($item in $items) { $script:addons.Add($item) } } $savedAddons
    }
    # 펼침 면(New-WtFly): 앞 단추를 다시 누르면 닫히고, Esc는 펼침만 닫는다. 화면에는 띄우지 않는다
    $flyHost = [Windows.Controls.Grid]::new(); $flyButton = New-WtButton '펼치기'; [void]$flyHost.Children.Add($flyButton); $root.Child = $flyHost; Set-UiLayout 400 200
    $flyBody = New-WtStack; $flyItem = New-WtFlyItem '한 줄' '3' -On; [void]$flyBody.Children.Add($flyItem)
    $fly = New-WtFly $flyHost $flyBody 200; $fly.First = $flyItem; $flyClosed = @{ Count = 0 }; $fly.OnClose = { param($f) $flyClosed.Count++ }
    $opened = Open-WtFly $fly $flyButton -Right
    # 자리는 Popup이 물어볼 때 돌려준다: 아래 4, 못 들어가면 위 4. 150%에서는 화면 픽셀이라 1.5배다
    $spots = foreach ($scale in 1, 1.5) {
        $target = [Windows.Size]::new($flyButton.ActualWidth * $scale, $flyButton.ActualHeight * $scale)
        $at = @($fly.Popup.CustomPopupPlacementCallback.Invoke([Windows.Size]::new(200 * $scale, 100 * $scale), $target, [Windows.Point]::new(0, 0)) | ForEach-Object Point | Sort-Object Y -Descending)
        $at.Count -eq 2 -and $at[0].Y -eq $target.Height + 4 * $scale -and $at[1].Y -eq -104 * $scale -and $at[0].X -eq $target.Width - 200 * $scale
    }
    $area = [Windows.Rect]::new(0, 0, 1280, 1018); $ui6 = Get-Module Ui
    $sides = foreach ($spec in @(100, 200), @(890, 100), @(886, 100), @(400, 900)) { & $ui6 { param($a, $y, $h) Test-WtFlyAbove $a ([Windows.Rect]::new(900, $y, 280, 28)) $h } $area @spec }
    $place = "$($fly.IsOpen)|$($spots -join ',')|$($sides -join ',')"
    $again = Open-WtFly $fly $flyButton
    [void](Open-WtFly $fly $flyButton)
    $flyEscape = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [Windows.Input.Key]::Escape); $flyEscape.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
    $fly.Panel.RaiseEvent($flyEscape)
    Assert-WtTest '펼침 면: 단추 아래 4 · 오른쪽 맞춤, 다시 누르면 닫힘, Esc는 펼침만 닫음' ($opened -and $place -ceq 'True|True,True|False,True,False,False' -and -not $again -and $flyEscape.Handled -and -not $fly.IsOpen -and $flyClosed.Count -eq 2) "$opened / $place / $again / $($flyClosed.Count)"
    # 연 단추를 눌러 닫힌 뒤 한참 있다 떼도 다시 열지 않는다. 떼고 나서 새로 누르면 연다
    $pressOn = & $ui6 { ${function:Test-WtPressOn} }
    & $ui6 { function script:Test-WtPressOn($Element) { $true } }
    try {
        [void](Open-WtFly $fly $flyButton)
        [Windows.Controls.Primitives.Popup].GetMethod('OnClosed', [Reflection.BindingFlags]'Instance, NonPublic').Invoke($fly.Popup, @([EventArgs]::Empty))
        $fly.ClosedAt -= 1000
        $held = !$fly.IsOpen -and $fly.Held.IsEnabled -and -not (Open-WtFly $fly $flyButton)
        Assert-WtTest '펼침 면: 닫은 누름은 얼마나 길어도 다시 열지 않는다' ($held -and !$fly.Held.IsEnabled -and (Open-WtFly $fly $flyButton))
    } finally { & $ui6 { param($old) Set-Item function:script:Test-WtPressOn $old } $pressOn }
    Close-WtFly $fly
    $root.Child = $null
    # 화면 전환(Shell 가짜 탭): 떼었다 붙인 화면은 보던 스크롤 그대로다. 창의 스타일이 풀려 스크롤 틀이 새로 만들어지면 맨 위로 간다.
    # 창은 띄우지 않고, 창의 틀(shellXaml)을 숨김 호스트로 옮겨 실제 전환 함수(Select-WtPage)로 옮긴다
    $shellModule = Get-Module Shell
    $savedAddons = & (Get-Module Addons) { , $script:addons.ToArray() }
    $savedShell = & $shellModule { @{ Window = $script:window; Ui = $script:ui; Current = $script:current; Views = $script:views; Buttons = $script:navButtons } }
    $findScrolls = {
        param($Node)
        if ($Node -is [Windows.Controls.ScrollViewer] -and $Node.ScrollableHeight -gt 0) { $Node }
        for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Node); $i++) { & $findScrolls ([Windows.Media.VisualTreeHelper]::GetChild($Node, $i)) }
    }
    try {
        & (Get-Module Addons) { $script:addons.Clear() }
        $global:uiScroll = @{ Made = 0; Rows = @(1..200 | ForEach-Object { "줄 $_" }); List = $null }
        Register-WtAddon -Id 'ui-scroll' -Title '긴 화면' -Order 10 -Refresh { param($view) if ($global:uiScroll.Refill) { $global:uiScroll.List.ItemsSource = $global:uiScroll.Refill; $global:uiScroll.Refill = $null } } -NewView {
            $global:uiScroll.Made++
            $cells = [Windows.Controls.Primitives.UniformGrid]::new(); $cells.Columns = 3
            $list = [Windows.Controls.ListBox]::new(); $list.ItemsSource = $global:uiScroll.Rows; $global:uiScroll.List = $list
            $named = [Windows.Controls.ListBox]::new(); Set-WtStyle $named 'Plan.Outline'; $named.ItemsSource = $global:uiScroll.Rows
            $tree = [Windows.Controls.TreeView]::new(); foreach ($n in 1..200) { [void]$tree.Items.Add("가지 $n") }
            $stack = New-WtStack; foreach ($n in 1..200) { [void]$stack.Children.Add((New-WtText "글 $n")) }
            $scroll = [Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility = 'Auto'; $scroll.Content = $stack
            $box = [Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Input'; $box.AcceptsReturn = $true; $box.VerticalScrollBarVisibility = 'Auto'; $box.Text = 1..200 -join "`r`n"
            $grid = New-WtTaskGrid; $grid.Columns.Add(([Windows.Controls.DataGridTextColumn]@{ Header = '이름'; Binding = [Windows.Data.Binding]::new('Name') })); $grid.ItemsSource = @(1..200 | ForEach-Object { [pscustomobject]@{ Name = "행 $_" } })
            foreach ($x in $list, $named, $tree, $scroll, $box, $grid) { [void]$cells.Children.Add($x) }
            $cells
        }
        Register-WtAddon -Id 'ui-other' -Title '다른 화면' -Order 20 -IsHome -NewView { New-WtText '다른 화면' }
        & $shellModule {
            $script:window = ConvertFrom-WtXaml $script:shellXaml
            $script:window.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $script:window.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
            $script:ui = Get-WtNamedElements $script:window $script:shellXaml
            $script:current = $null; $script:views = @{}; $script:navButtons = @{}
        }
        $frame = & $shellModule { $x = $script:window.Content; $script:window.Content = $null; $x }
        $pageHost = & $shellModule { $script:ui.PageHost }
        $root.Child = $frame; Set-UiLayout 944 640
        $global:uiScroll.StatusCalls=0
        (Get-WtAddon -Id 'ui-scroll').StatusItems={
            $global:uiScroll.StatusCalls++
            [void](Get-WtStoreStamp 'ui-status')
            @{Key='next'; Text='다음'; Side='left'; HideOnHome=$true; Open=@{Id='ui-scroll'}}
        }
        Select-WtPage 'ui-other'
        $pendingNav=& $shellModule { $script:navUpdate }
        Select-WtPage 'ui-scroll'
        $batchNav=& $shellModule { $script:navUpdate }
        Assert-WtTest '화면 먼저 전환 · 연속 선택은 배지와 상태 줄 작업 한 번만 예약' (
            $pageHost.Content -and [object]::ReferenceEquals($pageHost.Content,(& $shellModule { $script:views['ui-scroll'].View })) -and
            [object]::ReferenceEquals($pendingNav,$batchNav) -and $batchNav.Status -eq 'Pending' -and !$global:uiScroll.StatusCalls)
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([action]{},[Windows.Threading.DispatcherPriority]::ApplicationIdle)
        Assert-WtTest '입력 뒤 마지막 화면의 상태 줄만 갱신' ($global:uiScroll.StatusCalls -eq 1 -and $batchNav.Status -eq 'Completed')
        Set-UiLayout 944 640
        $scrolls = @(& $findScrolls $pageHost)
        foreach ($s in $scrolls) { $s.ScrollToVerticalOffset(20) }
        Set-UiLayout 944 640
        $before = @($scrolls | ForEach-Object { $_.VerticalOffset }) -join ','
        Select-WtPage 'ui-other'; Set-UiLayout 944 640
        $hidden = & $shellModule { !$script:ui.StatusLeft.Children.Count }
        Select-WtPage 'ui-scroll'; Set-UiLayout 944 640
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([action]{},[Windows.Threading.DispatcherPriority]::ApplicationIdle)
        Assert-WtTest '일반 전환은 상태 조회 없이 홈의 숨김만 바로 바꾼다' (
            $hidden -and $global:uiScroll.StatusCalls -eq 1 -and (& $shellModule { $script:ui.StatusLeft.Children.Count -eq 1 }))
        Write-WtStore -Name 'ui-status' -Items @() -Deferred
        Select-WtPage 'ui-scroll'
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([action]{},[Windows.Threading.DispatcherPriority]::ApplicationIdle)
        Assert-WtTest '상태에서 읽은 자료가 바뀌면 다시 조회한다' ($global:uiScroll.StatusCalls -eq 2)
        $after = @($scrolls | ForEach-Object { $_.VerticalOffset }) -join ','
        Assert-WtTest '화면 전환: 다른 탭에 다녀와도 목록 · 이름 있는 스타일의 목록 · 트리 · 스크롤 칸 · 글 칸 · 표가 보던 자리 그대로' (
            $scrolls.Count -eq 6 -and $global:uiScroll.Made -eq 1 -and $after -ceq $before -and @($scrolls | Where-Object { $_.VerticalOffset -le 0 }).Count -eq 0) "$($scrolls.Count)개 · 전 $before · 뒤 $after"
        # 다녀오는 사이 목록을 다시 채웠으면 옛 자리를 되살리지 않는다(다시 채운 목록이 정하는 자리). 새로 만든 화면은 맨 위다
        $listScroll = Get-WtVisualChild $global:uiScroll.List ([Windows.Controls.ScrollViewer])
        $listScroll.ScrollToVerticalOffset(100); Set-UiLayout 944 640
        Select-WtPage 'ui-other'; Set-UiLayout 944 640
        $global:uiScroll.Refill = @('한 줄', '두 줄'); Select-WtPage 'ui-scroll'; Set-UiLayout 944 640
        $refilled = "$($listScroll.VerticalOffset)/$($listScroll.ScrollableHeight)"
        $global:uiScroll.List.ItemsSource = $global:uiScroll.Rows; Set-UiLayout 944 640
        $again = $listScroll.VerticalOffset
        $listScroll.ScrollToVerticalOffset(100); Set-UiLayout 944 640
        & $shellModule { $script:views = @{}; $script:current = $null }
        Select-WtPage 'ui-scroll'; Set-UiLayout 944 640
        $fresh = @(& $findScrolls $pageHost | ForEach-Object { $_.VerticalOffset }) -join ','
        Assert-WtTest '화면 전환: 다녀오는 사이 목록을 다시 채웠거나 화면을 새로 만들었으면 옛 자리를 되살리지 않는다' ($refilled -ceq '0/0' -and $again -eq 0 -and $global:uiScroll.Made -eq 2 -and $fresh -ceq '0,0,0,0,0,0') "$refilled / $again / $fresh"
        # 설정 · 도움말은 닫으면 창에서 떼고, 다시 열면 같은 화면을 새 창에 붙인다
        Register-WtAddon -Id 'ui-help-long' -Title '긴 설명' -Order 30 -NewView { } -Help @(1..60 | ForEach-Object { "가짜 설명 줄 $_" })
        $helpView = (& $shellModule { Get-WtPageView '_help' }).View
        $pageHost.Content = $helpView; Set-UiLayout 944 400
        $helpView.Tag.Tabs.SelectedIndex = 1; Set-UiLayout 944 400
        $helpScroll = @(& $findScrolls $helpView)[0]; $helpScroll.ScrollToVerticalOffset(120); Set-UiLayout 944 400
        $pageHost.Content = $null; Set-UiLayout 944 400
        $pageHost.Content = (& $shellModule { Get-WtPageView '_help' }).View; Set-UiLayout 944 400
        Assert-WtTest '화면 전환: 설정 · 도움말 화면도 닫았다 다시 열면 고른 갈래와 보던 자리 그대로' ($helpView.Tag.Tabs.SelectedIndex -eq 1 -and $helpScroll.VerticalOffset -eq 120 -and $helpScroll.IsVisible -eq $helpView.IsVisible) "$($helpScroll.VerticalOffset)"
        $pageHost.Content = $null
    } finally {
        $root.Child = $null; $global:uiScroll = $null
        & (Get-Module Addons) { param($items) $script:addons.Clear(); foreach ($item in $items) { $script:addons.Add($item) } } $savedAddons
        & $shellModule { param($s) $script:window = $s.Window; $script:ui = $s.Ui; $script:current = $s.Current; $script:views = $s.Views; $script:navButtons = $s.Buttons } $savedShell
    }

    # 키보드로 연 메뉴와 멈춰 있는 마우스. 팝업은 띄우지 않고, 열렸을 때 WPF가 올리는 이벤트(Opened · SubmenuOpened · Closed)와 마지막 입력 장치를 흉내 낸다
    $inputDevice = [Windows.Input.InputManager].GetProperty('MostRecentInputDevice')
    $setDevice = { param($Device) [void]$inputDevice.GetSetMethod($true).Invoke([Windows.Input.InputManager]::Current, @($Device)) }
    $keyboard = [Windows.Input.Keyboard]::PrimaryDevice; $mouse = [Windows.Input.Mouse]::PrimaryDevice
    $openMenu = { param($Menu) $Menu.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.ContextMenu]::OpenedEvent, $Menu)) }
    $closeMenu = { param($Menu) $Menu.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.ContextMenu]::ClosedEvent, $Menu)) }
    $openSub = { param($Item) $Item.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.MenuItem]::SubmenuOpenedEvent, $Item)) }
    $pressMenu = { param($Menu) $press = [Windows.Input.MouseButtonEventArgs]::new($mouse, 0, [Windows.Input.MouseButton]::Left); $press.RoutedEvent = [Windows.Input.Mouse]::PreviewMouseDownOutsideCapturedElementEvent; $Menu.RaiseEvent($press); $press.Handled }   # 안쪽을 막은 동안 WPF는 메뉴 위의 누름도 「잡은 것 밖」으로 본다
    $realPointer = & $uiModule { ${function:Get-WtPointerPosition} }; $realOver = & $uiModule { ${function:Test-WtPointerOver} }
    $realDevice = [Windows.Input.InputManager]::Current.MostRecentInputDevice
    try {
        & $uiModule { $script:testPointer = [Drawing.Point]::new(10, 10); function script:Get-WtPointerPosition { $script:testPointer }; $script:testOver = $false; function script:Test-WtPointerOver($Element) { $script:testOver } }
        $movePointer = { & $uiModule { $script:testPointer = [Drawing.Point]::new($script:testPointer.X + 5, 10); Step-WtMenuGuard } }
        $still = { & $uiModule { Step-WtMenuGuard } }
        # 공통 메뉴 둘 · 입력 칸의 기본 메뉴처럼 앱이 만들지 않은 메뉴
        $kinds = [ordered]@{ 공통 = (New-WtContextMenu); 홈 = (New-WtHomePinContextMenu); 기본 = [Windows.Controls.ContextMenu]::new() }
        # 메뉴의 안쪽만 막는다. 메뉴 자신(마우스를 잡는 것)을 막으면 WPF가 마우스 잡기를 놓아 키보드로 연 메뉴가 뜨자마자 닫힌다(11-30 노트북, 앱 전체)
        foreach ($menu in $kinds.Values) { $menu.BeginInit(); $menu.EndInit(); [void]$menu.ApplyTemplate() }
        $seesMouse = { param($Menu) if (-not $Menu.IsHitTestVisible) { 'X' } else { [int]([Windows.Media.VisualTreeHelper]::GetChild($Menu, 0).IsHitTestVisible) } }
        $seen = @(foreach ($name in $kinds.Keys) {
                $menu = $kinds[$name]
                & $setDevice $keyboard; & $openMenu $menu; $one = "$name$(& $seesMouse $menu)"
                & $still; $one += & $seesMouse $menu
                & $movePointer; $one += & $seesMouse $menu
                & $setDevice $mouse; & $openMenu $menu; "$one$(& $seesMouse $menu)"
            }) -join ' '
        Assert-WtTest '메뉴: 키보드로 열면 마우스가 실제로 움직일 때까지 멈춰 있는 마우스를 보지 않고, 마우스로 열면 바로 누를 수 있다' ($seen -ceq '공통0011 홈0011 기본0011') $seen
        # 키보드로 열고 닫은 뒤 마우스로 열기(움직이지 않고 우클릭만) · 열린 채 다른 메뉴를 마우스로 열기
        & $setDevice $keyboard; & $openMenu $kinds.공통; & $closeMenu $kinds.공통; $closed = & $seesMouse $kinds.공통
        & $setDevice $keyboard; & $openMenu $kinds.공통; & $setDevice $mouse; & $openMenu $kinds.홈
        $switched = "$(& $seesMouse $kinds.공통)$(& $seesMouse $kinds.홈)$([int](& $uiModule { $null -eq $script:menuGuard }))"
        # 움직이지 않고 누르기: 메뉴 위면 그 누름으로 풀고(닫히지 않게 처리됨) 떼는 것으로 항목이 눌린다. 메뉴 밖이면 그대로 두어 닫힌다
        & $setDevice $keyboard; & $openMenu $kinds.공통; & $uiModule { $script:testOver = $true }
        $pressOver = "$(& $pressMenu $kinds.공통)|$(& $seesMouse $kinds.공통)"
        & $setDevice $keyboard; & $openMenu $kinds.공통; & $uiModule { $script:testOver = $false }
        $pressOut = "$(& $pressMenu $kinds.공통)|$(& $seesMouse $kinds.공통)"
        & $setDevice $mouse; & $openMenu $kinds.공통; & $uiModule { $script:testOver = $true }
        $pressMouse = "$(& $pressMenu $kinds.공통)"
        Assert-WtTest '메뉴: 닫히거나 다른 메뉴를 마우스로 열면 풀리고, 움직이지 않고 눌러도 먹는다. 마우스로 연 메뉴의 누름은 건드리지 않는다' (
            $closed -eq 1 -and $switched -ceq '111' -and $pressOver -ceq 'True|1' -and $pressOut -ceq 'False|1' -and $pressMouse -ceq 'False') "$closed / $switched / $pressOver / $pressOut / $pressMouse"
        # 하위 메뉴: 펼침은 다른 창이라 따로 막는다. 마우스로 연 하위 메뉴 · 마우스를 움직인 뒤는 그대로
        $subMenu = New-WtHomePinContextMenu
        $subMenu.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $subMenu.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $head = New-WtSubmenuItem '폴더로 옮기기'; [void]$head.Items.Add((New-WtMenuItem '안' { })); $deep = New-WtSubmenuItem '더'; [void]$deep.Items.Add((New-WtMenuItem '깊이' { })); [void]$head.Items.Add($deep)
        [void]$subMenu.Items.Add($head)
        $subParameters = [Windows.Interop.HwndSourceParameters]::new('UI submenu test'); $subParameters.WindowStyle = 0; $subParameters.Width = 300; $subParameters.Height = 300
        $subSource = [Windows.Interop.HwndSource]::new($subParameters)
        try {
            $subSource.RootVisual = $subMenu; [void]$subMenu.ApplyTemplate(); $subMenu.Measure([Windows.Size]::new(300, 300)); $subMenu.Arrange([Windows.Rect]::new(0, 0, 300, 300)); $subMenu.UpdateLayout()
            $deep.Style = $subMenu.FindResource('Home.PinSubmenuItem'); [void]$deep.ApplyTemplate()
            $parts = @($head, $deep | ForEach-Object { $_.Template.FindName('PART_Popup', $_).Child })
            $show = { "$(& $seesMouse $subMenu)$(@($parts | ForEach-Object { [int]$_.IsHitTestVisible }) -join '')" }
            & $setDevice $keyboard; & $openMenu $subMenu; & $openSub $head; & $openSub $deep; $subKey = & $show
            & $movePointer; $subKey += ' ' + (& $show)
            & $setDevice $keyboard; & $openSub $head; $subKey += ' ' + (& $show)   # 움직인 뒤 다시 → 로 펼치면 그 펼침만
            & $closeMenu $subMenu; $subKey += ' ' + (& $show)
            & $setDevice $mouse; & $openMenu $subMenu; & $openSub $head; $subMouse = & $show
        } finally { $subSource.Dispose() }
        $global:uiFillCalls = [System.Collections.Generic.List[object]]::new()
        $lazy = New-WtSubmenuItem '넣기' -Fill { param($v) $global:uiFillCalls.Add($v); foreach ($n in 1..3) { New-WtMenuItem "$v $n" { } }; New-WtSubmenuItem '더' } -Value '값'
        $lazyBefore = "$($lazy.Items.Count)|$($global:uiFillCalls.Count)|$($lazy.HasItems)"
        $raiseSub = { param($item) $item.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::SubmenuOpenedEvent)) }
        & $raiseSub $lazy; & $raiseSub $lazy; & $raiseSub $lazy.Items[3]
        $lazyLook = "$lazyBefore / $($lazy.Items.Count)|$($global:uiFillCalls -join ',')|$($lazy.Items[0].Header)"
        Assert-WtTest '하위 메뉴: -Fill은 펼칠 때마다 항목을 새로 만들고, 만들 때와 그 안의 하위 메뉴를 펼칠 때는 부르지 않는다' ($lazyLook -ceq '1|0|True / 4|값,값|값 1') $lazyLook
        Assert-WtTest '하위 메뉴: 키보드로 펼치면 마우스가 움직일 때까지 그 펼침도 마우스를 보지 않고, 마우스로 펼치면 그대로' ($subKey -ceq '000 111 101 111' -and $subMouse -ceq '111') "$subKey / $subMouse"
        Assert-WtTest '메뉴: 켜 둔 지킴이가 남지 않는다' (& $uiModule { $null -eq $script:menuGuard })
    } finally {
        & $uiModule { param($p, $o) if ($script:menuGuard) { Stop-WtMenuGuard }; Set-Item function:script:Get-WtPointerPosition $p; Set-Item function:script:Test-WtPointerOver $o } $realPointer $realOver
        & $setDevice $realDevice
    }
    Write-Host '공통 화면 검사 PASS · FAIL 0'
} finally {
    if ($hostSource) { $hostSource.Dispose() }
    Stop-WtDataWrites -Milliseconds 3000; Stop-WtAllWork; Remove-WtTestData $test
}
