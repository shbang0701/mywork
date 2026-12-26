<#
.SYNOPSIS
    공유폴더 대장의 화면을 임시 데이터로 검사한다: 목록과 도메인 접기, 찾기와 필터, 권한 그룹, 구성원 표와 줄 색, 오른쪽 칸, 용량 갱신, 편집 창, 변경 이력 창, AD에서 가져오기 창, 실행 취소, 키.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다. 이름, 경로, 계정은 모두 가짜다.
    화면은 업무 탭의 틀에 얹어 숨김 호스트(WindowStyle=0인 HwndSource)에 배치한다. 창과 펼침 면은 화면에 띄우지 않는다: 창은 내용만 숨김 호스트에 붙이고, 펼침 면은 열린 것으로만 친다.
    좌표 경로는 숨김 호스트의 배치로 본다. 실제 마우스와 키, 끌어 놓기, 다른 배율은 이 검사가 보증하지 않는다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/shares/Test-SharesView.ps1
#>
#Requires -Version 7.6
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Workflows.psm1') -Force -DisableNameChecking
$files = 'Shares', 'SharesData', 'SharesDialog', 'SharesSync'
foreach ($file in $files) { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }
$module = Get-Module Shares; $dialogs = Get-Module SharesDialog
$test = New-WtTestData 'shares-view'
$hosts = [Collections.Generic.List[object]]::new()
$at = '2026-12-04T10:05:00+09:00'

# ---- 준비: 숨김 호스트, 누르기, 가짜 결과 파일
function Mount-ShareView($View, [int]$Width = 1224, [int]$Height = 736) {
    $parameters = [Windows.Interop.HwndSourceParameters]::new('공유폴더 화면 검사'); $parameters.WindowStyle = 0; $parameters.Width = $Width; $parameters.Height = $Height
    $source = [Windows.Interop.HwndSource]::new($parameters); $hosts.Add($source); $source.RootVisual = $View
    Sync-ShareView $View $Width $Height
}
function Sync-ShareView($View, [int]$Width = 1224, [int]$Height = 736) {
    foreach ($pass in 1, 2) {
        $View.Measure([Windows.Size]::new($Width, $Height)); $View.Arrange([Windows.Rect]::new(0, 0, $Width, $Height)); $View.UpdateLayout()
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, 'ApplicationIdle')
    }
}
# 창의 내용만 떼어 창과 같은 스타일로 배치한다. 화면 높이를 넘지 않는 만큼만
function Mount-ShareDialog($Dialog, [int]$Width, [int]$Height = 0) {
    $body = $Dialog.Window.Content; $Dialog.Window.Content = $null; $body.Resources.MergedDictionaries.Add($Dialog.Window.Resources)
    $body.Measure([Windows.Size]::new($Width, $(if ($Height) { $Height } else { [double]::PositiveInfinity }))); $tall = [int][Math]::Ceiling($body.DesiredSize.Height)
    Mount-ShareView $body $Width $tall
    @{ Body = $body; Width = $Width; Height = $tall }
}
function Invoke-ShareClick($Control) {
    if ($Control -is [Windows.Controls.Primitives.ToggleButton]) { $Control.IsChecked = -not $Control.IsChecked }
    $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $Control))
}
function Assert-ShareHit($View, $Control, [string]$Label) { $hit = Test-WtTestInputPath $View $Control $Control; Assert-WtTest "숨김 좌표: $Label" $hit.Ok $hit.Path }
function Send-ShareKey($Control, [string]$Key) {
    $event = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $hosts[0], 0, [Windows.Input.Key]$Key); $event.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
    $Control.RaiseEvent($event); $event.Handled
}
function Get-ShareChildren($Root, [type]$Type) {
    for ($i = 0; $i -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($Root); $i++) { $child = [Windows.Media.VisualTreeHelper]::GetChild($Root, $i); if ($child -is $Type) { $child }; Get-ShareChildren $child $Type }
}
function Get-ShareState([string]$Name) { & $module { param($n) Get-Variable $n -Scope Script -ValueOnly } $Name }
function Get-ShareTitles { @($list.Items | ForEach-Object { $_.IsHead ? "[$($_.Title)$($_.Shut ? " $($_.Count)" : '')]" : $_.Title }) -join ',' }
function Get-ShareListBox([string]$Title) { foreach ($row in $list.Items) { if ($row.Title -ceq $Title) { $list.ScrollIntoView($row); Sync-ShareView $view; return $list.ItemContainerGenerator.ContainerFromItem($row) } } }
function Get-ShareButton([string]$Title, [string]$Tag) { Get-ShareChildren (Get-ShareListBox $Title) ([Windows.Controls.Button]) | Where-Object Tag -CEQ $Tag }
function Get-ShareMemberBox([string]$Account) { foreach ($row in $ui.Members.Items) { if ($row.Account -ceq $Account) { $ui.Members.ScrollIntoView($row); Sync-ShareView $view; return $ui.Members.ItemContainerGenerator.ContainerFromItem($row) } } }
function Test-ShareBack($Box, [string]$Key) { [object]::ReferenceEquals($Box.Background, $view.FindResource($Key)) }
function Set-ShareQuery([string]$Text) { $listUi.Find.Text = $Text; & $module { Update-WtShareList } }
# 화면에 그려진 글. 단추의 글과 조각(Run)으로 만든 글도 읽는다
function Get-ShareTexts($Root) { @(Get-ShareChildren $Root ([Windows.Controls.TextBlock]) | Where-Object IsEnabled | ForEach-Object { [Windows.Documents.TextRange]::new($_.ContentStart, $_.ContentEnd).Text }) }
function Get-ShareInfo { Sync-ShareView $view; (Get-ShareTexts $ui.Info) -join '|' }
function Get-ShareFolder([string]$Name) { $data.Folders | Where-Object name -CEQ $Name }
function Wait-ShareRead($Sync) { $until = [datetime]::Now.AddSeconds(20); while ($Sync.Job -and [datetime]::Now -lt $until) { Update-WtWork; Start-Sleep -Milliseconds 5 }; [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, 'ApplicationIdle') }

$people = @{ yhpark = '박영희'; sgson = '손슬기'; drmin = '민들레'; prnam = '남푸름'; cskim = '김철수'; hnjung = '정하늘'; bdkang = '강바다'; yhlee = '이영희'; srpark = '박새롬' }
$off = 'sgson', 'drmin'
function New-ShareResult([Collections.IDictionary]$Groups, [string]$Fqdn = 'corp.example', [hashtable]$Dept = @{}, [string[]]$Off = $off) {
    $rows = @(foreach ($group in $Groups.Keys) { "`"$Fqdn`",`"$group`",,,,,"; foreach ($id in $Groups[$group]) { "`"$Fqdn`",`"$group`",`"$id`",`"$($people[$id] ?? $id)`",`"$($Dept[$id] ?? '영업1팀')`",`"$id@$Fqdn`",`"$($id -notin $Off)`"" } })
    (@('"Domain","Group","SamAccountName","Name","Department","Mail","Enabled"') + $rows + "`"$Fqdn`",`"#end`",,`"$($rows.Count)`",,,") -join "`r`n"
}
$script:fileCount = 0
function Save-ShareResult([string]$Text) { $path = Join-Path $test.Root "ad-shares-$(++$script:fileCount).txt"; [IO.File]::WriteAllText($path, $Text); $path }
$hqGroups = [ordered]@{ SG_Sales_W = 'yhpark', 'sgson', 'prnam'; SG_Sales_R = 'sgson', 'prnam', 'drmin', 'cskim', 'hnjung', 'bdkang'; SG_HR_W = @('yhpark'); SG_HR_R = 'sgson', 'cskim' }
function Add-ShareLedger {
    $script:hq = (Add-WtShareDomain $data '본사' 'corp.example').Value; $script:br = (Add-WtShareDomain $data '지사' 'sub.example').Value
    foreach ($pair in @($hq, $hqGroups, 'NAS-01'), @($br, ([ordered]@{ SG_Plant_W = @('cskim'); SG_Plant_R = @('hnjung') }), 'NAS-02')) {
        $plan = Compare-WtShareAdText (New-ShareResult $pair[1] $pair[0].fqdn) (New-WtShareAdSnapshot $data $pair[0].id)
        foreach ($new in $plan.NewFolders) { $new.Selected = $true; $new.Path = "\\$($pair[2])\$($new.Key -replace '^SG_')_Share" }
        $made = Apply-WtShareAdSync $data $plan $at; if (-not $made.Success) { throw $made.Reason }
    }
    foreach ($spec in @('Sales_Share', 500, 412, '박영희 yhpark@corp.example'), @('HR_Share', 300, 282, ''), @('Plant_Share', 100, 100, '')) {
        $made = Save-WtShareFolder $data (Get-ShareFolder $spec[0]).id @{ quota = "$($spec[1])"; used = "$($spec[2])"; owner = $spec[3]; created = '2019-03-14' } $null $at; if (-not $made.Success) { throw $made.Reason }
    }
}

try {
    # ---- 파일 규칙
    foreach ($file in $files) {
        $raw = Get-Content (Join-Path $PSScriptRoot "$file.psm1") -Raw
        Assert-WtTest "색, 글꼴 상수와 가운뎃점이 없다: $file" ($raw -notmatch '#[0-9A-Fa-f]{6}\b|Malgun|Segoe|Consolas' -and $raw -notmatch [char]0xB7)
    }
    $part = Get-WtPart -Parent workflows -Id shares
    Assert-WtTest '등록: 제목, 아이콘, 순서, 단축키, 도움말' ($part.Title -ceq '공유폴더' -and $part.Icon -eq 0xE8CE -and $part.Order -eq 40 -and $part.Help.Count -eq 3 -and $part.Shortcuts.Count -ge 6 -and
        -not @(@($part.Help) + @($part.Shortcuts | ForEach-Object { $_ }) | Where-Object { $_ -match [char]0xB7 }).Count)
    $declared = ([IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'SharesData.psm1'))[0] -replace '^# @wt-value ') | ConvertFrom-Json; $source = Get-WtValueSource | Where-Object Id -CEQ shares
    Assert-WtTest '값 공급자: 첫 줄의 선언과 등록이 글자까지 같다' ($source.Name -ceq $declared.name -and $source.Item -ceq $declared.item -and ($source.Names -join '|') -ceq ($declared.names -join '|'))
    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 공유폴더 화면 (Windows STA에서만)'; return }

    # ---- 화면 준비
    $spy = @{ Clip = ''; Choice = 'cancel'; Modals = @(); Act = $null; Name = '' }
    foreach ($m in $module, $dialogs) { & $m { param($s) $script:probe = $s; $script:setClipboard = { param($Text) $script:probe.Clip = $Text } } $spy }
    & $dialogs {
        function script:Show-WtModal($Window) { $script:probe.Modals += $Window.Tag; if ($script:probe.Act) { & $script:probe.Act $Window.Tag } }
        function script:Read-WtSaveChoice { $script:probe.Choice }
        function script:Read-WtName($Title, $Label, $Note) { $script:probe.Note = $Note; $script:probe.Name }
        function script:Open-WtShareFileDialog { $script:probe.File }
    }
    $script:hq = $null; $script:br = $null
    Set-WtSetting 'workflows.part' 'shares'
    $addon = Get-WtAddon workflows
    $view = New-WtTestView workflows; Mount-ShareView $view
    & $addon.Refresh $view; Sync-ShareView $view
    $ui = Get-ShareState ui; $listUi = Get-ShareState listUi; $list = $listUi.List; $data = Get-ShareState data

    # ---- 빈 대장
    $buttons = @(Get-ShareChildren $ui.State ([Windows.Controls.Button]))
    Assert-WtTest '빈 대장: 한 줄과 새로 만들기, 등록한 도메인도 없으면 AD에서 가져오기' ($ui.Page.Visibility -eq 'Collapsed' -and (Get-WtTestTexts $ui.State) -contains '공유폴더가 없습니다.' -and $buttons.Count -eq 2 -and $list.Items.Count -eq 0)
    Assert-ShareHit $view $buttons[0] '새로 만들기'; Assert-ShareHit $view $buttons[1] 'AD에서 가져오기'
    $spy.Act = { param($sync) $script:probeSync = $sync }
    Invoke-ShareClick $buttons[1]
    Assert-WtTest '처음 쓸 때의 가져오기 창: 도메인 없이 제목만, 명령어는 그대로 보인다' ($spy.Modals[-1].DomainId -ceq '' -and $spy.Modals[-1].Sub.Inlines.Count -eq 0 -and -not $spy.Modals[-1].File.IsEnabled)
    $spy.Act = $null

    Add-ShareLedger
    & $addon.Refresh $view; Sync-ShareView $view
    $sales = Get-ShareFolder 'Sales_Share'

    # ---- 왼쪽 목록
    Assert-WtTest '목록: 도메인으로 묶고 이름 순서, 개수' ((Get-ShareTitles) -ceq '[본사],HR_Share,Sales_Share,[지사],Plant_Share' -and $listUi.Head.Count.Text -ceq '  3') (Get-ShareTitles)
    Assert-WtTest '목록: 사용률과 90%부터 주의 아이콘' (($list.Items | Where-Object { -not $_.IsHead } | ForEach-Object { "$($_.Usage)$($_.Warn)" }) -join ',' -ceq '94%True,82%False,100%True')
    foreach ($title in '본사', '지사') { foreach ($tag in 'fold', 'fetch') { Assert-ShareHit $view (Get-ShareButton $title $tag) "$title $tag" } }
    Assert-WtTest '가져오기 단추: 툴팁에 이름과 마지막 시각' ((Get-ShareButton '본사' 'fetch').ToolTip -ceq "AD에서 가져오기`n마지막 12-04 10:05" -or (Get-ShareButton '본사' 'fetch').ToolTip -like "AD에서 가져오기`n마지막 *") (Get-ShareButton '본사' 'fetch').ToolTip
    Assert-WtTest '처음에는 첫 공유폴더를 보인다' ($ui.Title.Text -ceq 'HR_Share' -and $list.SelectedItem.Title -ceq 'HR_Share' -and $ui.Page.Visibility -eq 'Visible')
    $list.SelectedItem = $list.Items | Where-Object Title -CEQ 'Sales_Share'
    Assert-WtTest '줄을 고르면 그 공유폴더로 바뀌고 다음에 켤 때 기억한다' ($ui.Title.Text -ceq 'Sales_Share' -and $ui.Path.Content -ceq '\\NAS-01\Sales_Share' -and (Get-WtSetting 'shares.last') -ceq $sales.id)
    Invoke-ShareClick (Get-ShareButton '본사' 'fold')
    Assert-WtTest '도메인을 누르면 접히고 개수가 보인다. 보던 공유폴더가 그 안에 있다고 표시하고 설정에 저장한다' ((Get-ShareTitles) -ceq '[본사 2],[지사],Plant_Share' -and $list.Items[0].Here -and (Get-WtSetting 'shares.collapsed') -ceq $hq.id -and $listUi.Head.Count.Text -ceq '  3') (Get-ShareTitles)
    Sync-ShareView $view
    $texts = @(Get-ShareChildren (Get-ShareListBox '본사') ([Windows.Controls.TextBlock]) | Where-Object Visibility -EQ 'Visible' | ForEach-Object Text)
    Assert-WtTest '접힌 줄: 오른쪽 꺾쇠와 개수가 그려진다' ($texts -ccontains [string][char]0xE76C -and $texts -ccontains '2') ($texts -join ',')
    Set-ShareQuery 'sg_sales'
    Assert-WtTest '찾는 동안에는 모두 펼치고 그룹 이름으로도 찾는다. 맞는 것이 없는 도메인은 숨긴다' ((Get-ShareTitles) -ceq '[본사],Sales_Share' -and $listUi.Head.Count.Text -ceq '  1') (Get-ShareTitles)
    Invoke-ShareClick (Get-ShareButton '본사' 'fold')
    Assert-WtTest '찾는 동안 접은 것은 저장하지 않는다' ((Get-ShareTitles) -ceq '[본사 1]' -and (Get-WtSetting 'shares.collapsed') -ceq $hq.id)
    Set-ShareQuery '없는 이름'
    Assert-WtTest '찾은 것이 없으면 한 줄로 알린다' ($list.Items.Count -eq 0 -and $listUi.None.Visibility -eq 'Visible' -and $listUi.None.Text -ceq '찾은 공유폴더가 없습니다.')
    Assert-WtTest 'Esc로 찾는 글을 지우면 저장한 접힘으로 돌아온다' ((Send-ShareKey $listUi.Find 'Escape') -and (Get-ShareTitles) -ceq '[본사 2],[지사],Plant_Share') (Get-ShareTitles)
    $fold = Get-ShareButton '본사' 'fold'
    Assert-WtTest '→ 펼치기, ← 접기, 공유폴더에서 ←는 도메인 줄로' ((Send-ShareKey $fold 'Right') -and (Get-ShareTitles) -clike '`[본사`],HR_Share*' -and (Send-ShareKey (Get-ShareListBox 'HR_Share') 'Left') -and
        (Get-ShareTitles) -clike '`[본사`],HR_Share*' -and (Send-ShareKey (Get-ShareButton '본사' 'fold') 'Left') -and (Get-ShareTitles) -clike '`[본사 2`]*') (Get-ShareTitles)
    [void](Send-ShareKey (Get-ShareButton '본사' 'fold') 'Right')
    Assert-WtTest '↓: 도메인 줄에서 다음 공유폴더로 가면 페이지도 따라간다' ((Send-ShareKey (Get-ShareButton '본사' 'fold') 'Down') -and $ui.Title.Text -ceq 'HR_Share')

    # 필터
    Invoke-ShareClick $listUi.Filter
    $checks = @($listUi.FlyRows.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] })
    Assert-WtTest '필터: 도메인과 상태를 개수와 함께 고른다' ($listUi.Fly.IsOpen -and (@($checks | ForEach-Object { $_.Tag.Value }) -join ',') -ceq "$($hq.id),$($br.id),full,path,group" -and ($checks[2].Content.Children[0].Text) -ceq '2')
    Invoke-ShareClick $checks[2]
    Assert-WtTest '필터: 고르는 즉시 좁히고 아이콘이 켜진다' ((Get-ShareTitles) -ceq '[본사],HR_Share,[지사],Plant_Share' -and $listUi.Filter.Style -eq $view.FindResource('Btn.Icon.On')) (Get-ShareTitles)
    Assert-WtTest '펼침이 열려 있으면 화면 키를 듣지 않는다' (-not (& $part.PageKey 'E' 'None'))
    Invoke-ShareClick $listUi.FlyClear; & $module { Close-WtFly $script:listUi.Fly }
    Assert-WtTest '필터: 초기화' ((Get-ShareTitles) -ceq '[본사],HR_Share,Sales_Share,[지사],Plant_Share' -and $listUi.Filter.Style -eq $view.FindResource('Btn.Icon'))

    # ---- 상세: 권한 그룹, 구성원 표, 줄 색
    & $module { param($id) Open-WtShareFolder $id -Unfold } $sales.id; Sync-ShareView $view
    $groups = @($ui.Groups.Children)
    Assert-WtTest '권한: 읽기/쓰기부터 그룹 이름과 인원' ((@($groups | ForEach-Object { "$($_.Content.Label) $($_.Content.Name) $($_.Content.CountText)" }) -join ',') -ceq '읽기/쓰기 SG_Sales_W 3명,읽기 SG_Sales_R 6명')
    Assert-WtTest '구성원: 한 사람은 한 줄, 이름 순서, 보이는 줄만 만드는 표' ((@($ui.Members.Items.Name) -join ',') -ceq '강바다,김철수,남푸름,민들레,박영희,손슬기,정하늘' -and $ui.WhoCount.Text -ceq '7명' -and
        [Windows.Controls.VirtualizingPanel]::GetVirtualizationMode($ui.Members) -eq 'Recycling' -and (Get-WtVisualChild $ui.Members ([Windows.Controls.VirtualizingStackPanel]))) (@($ui.Members.Items.Name) -join ',')
    foreach ($key in 'Path', 'Who') { Assert-ShareHit $view $ui[$key] $key }
    Assert-ShareHit $view $ui.EditLink '편집'; Assert-ShareHit $view $ui.UsageLink '갱신'; Assert-ShareHit $view $groups[1] '권한 그룹 줄'; Assert-ShareHit $view (Get-ShareMemberBox 'cskim') '구성원 줄'
    Assert-WtTest '줄 색: 보통 사람은 흰 면, 두 권한에 모두 속하면 연노랑, 비활성이면 연회색' ((Test-ShareBack (Get-ShareMemberBox 'cskim') 'B.Bg.Surface') -and (Test-ShareBack (Get-ShareMemberBox 'prnam') 'B.Tint.Both.Row') -and (Test-ShareBack (Get-ShareMemberBox 'drmin') 'B.Tint.Off.Row'))
    $son = Get-ShareMemberBox 'sgson'
    Assert-WtTest '줄 색: 비활성과 중복이 겹치면 연회색이 먼저이고 툴팁에는 둘 다 있다' ($son.DataContext.Both -and -not $son.DataContext.Enabled -and (Test-ShareBack $son 'B.Tint.Off.Row') -and $son.ToolTip -ceq "비활성 계정`n읽기/쓰기, 읽기 두 그룹에 모두 속함") $son.ToolTip
    Assert-WtTest '줄 툴팁: 중복만, 비활성만' ((Get-ShareMemberBox 'prnam').ToolTip -ceq '읽기/쓰기, 읽기 두 그룹에 모두 속함' -and (Get-ShareMemberBox 'drmin').ToolTip -ceq '비활성 계정' -and -not (Get-ShareMemberBox 'cskim').ToolTip)
    Assert-WtTest '칸에는 칩을 두지 않는다: 칸은 모두 글자뿐이다' (-not @(Get-ShareChildren $son.Template.FindName('SelectedBar', $son).Parent ([Windows.Controls.Border]) | Where-Object { $_.Child -is [Windows.Controls.TextBlock] }).Count)
    Invoke-ShareClick $groups[1]
    Assert-WtTest '권한 줄을 누르면 그 그룹만 보이고 권한과 색은 폴더 전체 기준이다' ($ui.WhoCount.Text -ceq '6명' -and $ui.All.Visibility -eq 'Visible' -and $groups[1].Style -eq $view.FindResource('Share.Group.On') -and ($ui.Members.Items | Where-Object Account -CEQ 'prnam').Right -ceq 'w')
    Invoke-ShareClick $groups[1]
    Assert-WtTest '다시 누르면 전체로 돌아온다' ($ui.WhoCount.Text -ceq '7명' -and $ui.All.Visibility -eq 'Collapsed')
    $ui.Who.Text = '영업 kang'; & $module { Update-WtShareMembers }
    Assert-WtTest '구성원 찾기: 이름, 계정, 부서의 낱말이 모두 맞는 사람' ((@($ui.Members.Items.Account) -join ',') -ceq 'bdkang' -and $ui.WhoCount.Text -ceq '1명')
    $ui.Who.Text = '[없음]'; & $module { Update-WtShareMembers }
    Assert-WtTest '구성원 찾기: 없으면 한 줄' ($ui.NoMember.Text -ceq '찾은 구성원이 없습니다.' -and (Send-ShareKey $ui.Who 'Escape') -and $ui.WhoCount.Text -ceq '7명')
    Invoke-ShareClick $ui.Path
    Assert-WtTest '경로를 누르면 복사하고 그 자리가 체크로 바뀐다' ($spy.Clip -ceq '\\NAS-01\Sales_Share' -and [Windows.Automation.AutomationProperties]::GetItemStatus($ui.Path) -ceq '복사함' -and $ui.CopyTimer.IsEnabled)

    # ---- 오른쪽: 정보와 구성원
    $info = Get-ShareInfo
    Assert-WtTest '정보: 관리자는 이름, 용량은 숫자와 막대와 확인한 날. 비고가 없으면 구역도 없다' ($info -clike '*정보*본사 corp.example*NAS-01*관리자*박영희*용량*82%*412 GB / 500 GB*12-04 확인*남은 용량 88 GB*변경 이력*최초 생성*' -and $info -notlike '*비고*') $info
    $owner = @(Get-ShareChildren $ui.Info ([Windows.Controls.Button]) | Where-Object Content -CEQ '박영희')[0]
    Invoke-ShareClick $owner
    Assert-WtTest '관리자를 누르면 메일을 복사한다' ($spy.Clip -ceq 'yhpark@corp.example' -and $owner.ToolTip -like 'yhpark@corp.example*')
    $ui.Members.SelectedItem = $ui.Members.Items | Where-Object Account -CEQ 'sgson'; Sync-ShareView $view; $info = Get-ShareInfo
    Assert-WtTest '구성원을 누르면 오른쪽이 그 사람으로 바뀐다: 상태와 두 권한이 모두 나온다' ($info -clike '*손슬기*계정*sgson*상태*비활성*부서*영업1팀*메일*sgson@corp.example*소속 공유폴더*2개*HR_Share*Sales_Share*' -and $info -clike '*읽기/쓰기, 읽기*' -and $ui.CloseMember) $info
    Assert-WtTest '고른 줄은 색보다 선택 바탕과 파란 막대가 먼저다' ((Test-ShareBack (Get-ShareMemberBox 'sgson') 'B.Bg.Selected') -and (Get-ShareMemberBox 'sgson').Template.FindName('SelectedBar', (Get-ShareMemberBox 'sgson')).Visibility -eq 'Visible')
    $tints = @(Get-ShareChildren $ui.Info ([Windows.Controls.Border]) | Where-Object { $_.Child -is [Windows.Controls.TextBlock] -and $_.Background } | ForEach-Object { "$($_.Child.Text)=$([object]::ReferenceEquals($_.Background, $view.FindResource('B.Tint.Off')) ? '회색' : [object]::ReferenceEquals($_.Background, $view.FindResource('B.Tint.Both')) ? '노랑' : '?')" })
    Assert-WtTest '오른쪽의 표시: 비활성은 회색, 읽기/쓰기, 읽기는 노랑' (($tints -join ',') -ceq '비활성=회색,읽기/쓰기, 읽기=노랑') ($tints -join ',')
    Invoke-ShareClick $ui.OwnRows[0]; Sync-ShareView $view
    Assert-WtTest '소속 공유폴더를 누르면 옮겨 가고 고른 사람은 그대로다' ($ui.Title.Text -ceq 'HR_Share' -and (Get-ShareState member) -ceq "$($hq.id)/sgson" -and $ui.Members.SelectedItem.Account -ceq 'sgson' -and $list.SelectedItem.Title -ceq 'HR_Share' -and
        $ui.OwnRows[0].Style -eq $view.FindResource('Share.Own.On'))
    Assert-WtTest 'Esc로 구성원을 닫으면 정보로 돌아온다' ((& $part.PageKey 'Escape' 'None') -and -not (Get-ShareState member) -and (Get-ShareInfo) -clike '*정보*도메인*')
    $list.SelectedItem = $list.Items | Where-Object Title -CEQ 'Plant_Share'
    Assert-WtTest '왼쪽에서 다른 폴더를 고르면 사람은 풀린다. 한도에 닿으면 빨간 막대' (-not (Get-ShareState member) -and $(Sync-ShareView $view; (Get-WtVisualChild $ui.Info ([Windows.Controls.ProgressBar])).Foreground -eq $view.FindResource('B.Status.Error.Icon')))
    & $module { param($id) Set-WtSetting 'shares.collapsed' $id; $script:folded.Clear(); [void]$script:folded.Add($id); Update-WtShareList } $hq.id
    & $module { param($id) Open-WtShareFolder $id '' -Unfold } $sales.id
    Assert-WtTest '접은 도메인의 공유폴더로 옮겨 가면 그 도메인을 편다' ((Get-ShareTitles) -clike '`[본사`],HR_Share*' -and (Get-WtSetting 'shares.collapsed') -ceq '')
    Sync-ShareView $view 976 576
    Assert-WtTest '좁은 창: 오른쪽 280, 찾기 160' ($ui.Side.Width -eq 281 -and $ui.WhoSlot.Width -eq 160); Sync-ShareView $view

    # ---- 용량 갱신
    Invoke-ShareClick $ui.UsageLink
    Assert-WtTest '갱신: 창 없이 지금 숫자 둘을 보인다' ($ui.UsageFly.IsOpen -and $ui.Usage.Used.Text -ceq '412 GB' -and $ui.Usage.Quota.Text -ceq '500 GB')
    $ui.Usage.Used.Text = '많이'; Invoke-ShareClick $ui.Usage.Save
    Assert-WtTest '갱신: 틀린 칸과 이유를 알리고 닫지 않는다' ($ui.UsageFly.IsOpen -and $ui.Usage.Why.Text -ceq '용량은 500 GB나 1.5 TB처럼 입력하세요.' -and [Windows.Controls.Validation]::GetHasError($ui.Usage.Used))
    $ui.Usage.Used.Text = '0.46 TB'; Invoke-ShareClick $ui.Usage.Save
    Assert-WtTest '갱신: 저장하면 페이지와 목록이 바로 바뀌고 10초 실행 취소' (-not $ui.UsageFly.IsOpen -and (Get-ShareInfo) -clike '*94%*' -and ($list.Items | Where-Object Title -CEQ 'Sales_Share').Usage -ceq '94%' -and $ui.Notice.Visibility -eq 'Visible' -and
        $ui.NoticeText.Text -ceq '용량을 갱신했습니다.' -and $ui.NoticeTimer.Interval.TotalSeconds -eq 10 -and $ui.NoticeTimer.IsEnabled) (Get-ShareInfo)
    Assert-ShareHit $view $ui.NoticeUndo '실행 취소'
    Invoke-ShareClick $ui.NoticeUndo
    Assert-WtTest '갱신: 실행 취소로 숫자와 이력이 함께 돌아간다' ($data.FolderById[$sales.id].used -eq 412 -and $ui.Notice.Visibility -eq 'Collapsed' -and ($list.Items | Where-Object Title -CEQ 'Sales_Share').Usage -ceq '82%')

    # ---- 편집 창
    $spy.Modals = @()
    Assert-WtTest 'E로 편집 창' ((& $part.PageKey 'E' 'None') -and $spy.Modals.Count -eq 1 -and $spy.Modals[0].Folder.id -ceq $sales.id)
    $ed = $spy.Modals[0]; $mounted = Mount-ShareDialog $ed 720
    $labels = @(Get-WtTestTexts $mounted.Body)
    Assert-WtTest '편집: 칸 이름과 비고, 비고에 설명 글이 없다' (-not @('공유 경로', '이름 (필수)', '관리자', '도메인', '스토리지', '사용량', '할당량', '최초 생성일', '권한 그룹', '비고' | Where-Object { $_ -cnotin $labels }).Count -and $ed.Fields.memo.Parent.Children.Count -eq 1 -and $ed.Window.Width -eq 720)
    foreach ($key in 'Save', 'Cancel', 'Remove', 'AddGroup') { Assert-ShareHit $mounted.Body $ed[$key] "편집 $key" }
    Assert-WtTest '편집: 고친 것이 없으면 묻지 않고, 저장해도 아무것도 바뀌지 않는다' (-not (& $dialogs { param($e) Test-WtShareEditorChanged $e } $ed) -and (Save-WtShareEditor $ed) -and $ui.Notice.Visibility -eq 'Collapsed')
    $ed = New-WtShareEditor $data $sales.id $hq.id '' -OnSaved { param($r, $n) $spy.Saved = $r } -OnRemoved { param($r) $spy.Removed = $r }
    $ed.Fields.path.Text = '\\NAS-09\Sales_Team'
    Assert-WtTest '편집: 경로를 바꾸면 이름과 스토리지가 따라간다' ($ed.Fields.name.Text -ceq 'Sales_Team' -and $ed.Fields.storage.Text -ceq 'NAS-09')
    $ed.Fields.name.Text = '영업팀 폴더'; $ed.Fields.path.Text = '\\NAS-01\Sales_New'
    Assert-WtTest '편집: 직접 고친 이름은 덮어쓰지 않는다' ($ed.Fields.name.Text -ceq '영업팀 폴더' -and $ed.Fields.storage.Text -ceq 'NAS-01' -and (& $dialogs { param($e) Test-WtShareEditorChanged $e } $ed))
    & $dialogs { param($e) Add-WtShareGroupRow $e @{ right = 'r'; name = '' }; Update-WtShareGroupRows $e } $ed
    $row = $ed.Groups[2]; $row.Box.Text = 'SG_Extra_W'; $first = $row.Right.SelectedValue; $row.Box.Text = 'SG_Extra_R'; $second = $row.Right.SelectedValue; $row.Right.SelectedValue = 'w'
    Assert-WtTest '편집: 그룹 이름 끝의 _W, _R로 권한이 골라지고 직접 바꿀 수 있다' ($first -ceq 'w' -and $second -ceq 'r' -and $row.Right.SelectedValue -ceq 'w')
    $row.Box.Text = 'sg_sales_w'
    Assert-WtTest '편집: 같은 그룹을 두 번 넣으면 그 줄에 오류를 보이고 저장하지 않는다' (-not (Save-WtShareEditor $ed) -and $ed.ErrorText.Text -like '*두 번 넣었습니다.' -and [Windows.Controls.Validation]::GetHasError($row.Box) -and $data.FolderById[$sales.id].name -ceq 'Sales_Share')
    $row.Box.Text = 'SG_Extra_R'; $ed.Fields.used.Text = '큰'
    Assert-WtTest '편집: 틀린 칸 바로 아래에 이유' (-not (Save-WtShareEditor $ed) -and [object]::ReferenceEquals($ed.ErrorText.Parent, $ed.Cells.used) -and [Windows.Controls.Validation]::GetHasError($ed.Fields.used))
    $ed.Fields.used.Text = '412 GB'; $ed.Fields.memo.Text = "첫 줄`r`n둘째 줄"
    Assert-WtTest '편집: 고치면 오류가 사라지고 저장된다. 이름과 경로가 바뀌어도 같은 공유폴더다' ($ed.ErrorText.Visibility -eq 'Collapsed' -and (Save-WtShareEditor $ed) -and $spy.Saved.Value.id -ceq $sales.id -and $spy.Saved.Value.name -ceq '영업팀 폴더' -and $spy.Saved.Value.memo -like '첫 줄*' -and
        @(Get-WtShareHistory $data $sales.id)[0].kind -ceq '이름 변경') $ed.ErrorText.Text
    & $module { Update-WtShareScreen }
    Assert-WtTest '비고를 적으면 구역이 생긴다' ((Get-ShareInfo) -clike '*비고*첫 줄*' -and $ui.Title.Text -ceq '영업팀 폴더')

    # 새로 만들기, 삭제, 실행 취소. 화면이 붙인 할 일까지
    $spy.Act = { param($ed) $ed.Fields.path.Text = '\\NAS-01\New_Share'; $ed.Groups[0].Box.Text = 'SG_New_W'; [void](Save-WtShareEditor $ed) }
    Assert-WtTest 'Ctrl+N으로 만들면 바로 그 공유폴더가 보인다' ((& $part.PageKey 'N' 'Control') -and $ui.Title.Text -ceq 'New_Share' -and $list.SelectedItem.Title -ceq 'New_Share' -and $ui.NoticeText.Text -ceq 'New_Share 공유폴더를 만들었습니다.' -and
        $data.FolderById[(Get-ShareState id)].created -ceq [datetime]::Today.ToString('yyyy-MM-dd') -and $ui.NoMember.Text -ceq '구성원을 아직 가져오지 않았습니다.')
    $spy.Act = { param($ed) Invoke-ShareClick $ed.Remove }
    [void](& $part.PageKey 'E' 'None')
    Assert-WtTest '삭제하면 이웃 공유폴더를 보이고 실행 취소로 돌아온다' (-not (Get-ShareFolder 'New_Share') -and $ui.Title.Text -cne 'New_Share' -and $ui.NoticeText.Text -ceq 'New_Share 공유폴더를 삭제했습니다.' -and $(Invoke-ShareClick $ui.NoticeUndo; $ui.Title.Text -ceq 'New_Share'))
    $spy.Act = { param($ed) $ed.Groups.Clear(); [void](Save-WtShareEditor $ed) }
    [void](& $part.PageKey 'E' 'None'); $spy.Act = { param($ed) $spy.Field = $ed.First }
    Sync-ShareView $view
    Assert-WtTest '그룹이 없으면 한 줄과 그룹 추가. 누르면 그룹 칸에서 시작한다' ((Get-WtTestTexts $ui.Groups) -contains '연결된 AD 그룹이 없습니다.' -and $(Invoke-ShareClick (Get-WtVisualChild $ui.Groups ([Windows.Controls.Button])); [Windows.Automation.AutomationProperties]::GetName($spy.Field) -ceq 'AD 그룹 이름'))
    $spy.Act = $null

    # ---- 변경 이력 창
    $h = New-WtShareHistoryWindow $data $sales.id 0; $mounted = Mount-ShareDialog $h 800
    $buttons = @(Get-ShareChildren $mounted.Body ([Windows.Controls.Button]) | ForEach-Object { [string]$_.Content })
    Assert-WtTest '이력: 새것부터, 맨 아래는 최초 생성. 복원 단추는 없다' ($h.List.Items[0].Title -clike '이름 Sales_Share*' -and $h.List.Items[$h.List.Items.Count - 1].Title -ceq '최초 생성' -and $h.List.Items[$h.List.Items.Count - 2].Title -ceq '대장에 등록' -and -not @($buttons | Where-Object { $_ -match '복원|되돌리' }).Count -and $buttons -ccontains '닫기') ($buttons -join ',')
    Assert-WtTest '이력: 고른 것의 바뀐 앞뒤를 구역으로 묶어 보인다' ($h.Rows.Items[0].Head -and $h.Rows.Items[0].Label -ceq '정보' -and (@($h.Rows.Items | Where-Object Label -CEQ '이름')[0].Before) -ceq 'Sales_Share' -and @($h.Rows.Items | Where-Object Op -CEQ '~').Count -ge 2)
    $edit = @(Get-ShareChildren $h.List ([Windows.Controls.Button]) | Where-Object Visibility -EQ 'Visible'); Assert-WtTest '이력: 날짜 편집은 최초 생성 줄에만 있다' ($edit.Count -eq 1 -and $edit[0].DataContext.Born)
    Assert-ShareHit $mounted.Body $edit[0] '날짜 편집'
    Invoke-ShareClick $edit[0]; $h.Born.Text = '2030'; Invoke-ShareClick $h.BornSave
    Assert-WtTest '이력: 등록한 날보다 늦은 날짜는 받지 않고 이유를 보인다' ($h.BornPane.Visibility -eq 'Visible' -and $h.BornBad.Text -like '*보다 늦을 수 없습니다.' -and $data.FolderById[$sales.id].created -ceq '2019-03-14')
    $h.Born.Text = '2018-07'; Invoke-ShareClick $h.BornSave
    Assert-WtTest '이력: 최초 생성일은 그 자리에서 고치고 이력은 늘지 않는다' ($data.FolderById[$sales.id].created -ceq '2018-07' -and $h.List.Items[$h.List.Items.Count - 1].Sub -ceq '2018-07' -and @(Get-WtShareHistory $data $sales.id).Count -eq $h.Entries.Count -and $h.BornSave.Content -ceq '저장함')
    $h = New-WtShareHistoryWindow $data $sales.id 99
    Assert-WtTest '이력: 자리를 넘겨도 맨 아래를 고른다' ($h.List.SelectedItem.Born)

    # ---- AD에서 가져오기 창
    $spy.Applied = $null
    $y = New-WtShareSyncWindow $data $hq.id $sales.id -OnApplied { param($r) $spy.Applied = $r }; $mounted = Mount-ShareDialog $y 800
    $command = Get-WtShareAdCommand $data $hq.id
    Assert-WtTest '가져오기: 누른 도메인 이름만 보이고 고르는 칸은 없다' (($y.Sub.Inlines.Text -join '') -ceq '본사 corp.example' -and -not @(Get-ShareChildren $mounted.Body ([Windows.Controls.ComboBox])).Count)
    $shown = @($y.Command.Document.Blocks | ForEach-Object { [Windows.Documents.TextRange]::new($_.ContentStart, $_.ContentEnd).Text })
    Assert-WtTest '가져오기: 명령어 12줄이 글자까지 모두 보이고 안에서 스크롤하지 않는다' ($shown.Count -eq 12 -and ($shown -join "`r`n") -ceq $command -and (Get-WtVisualChild $y.Command ([Windows.Controls.ScrollViewer])).ScrollableHeight -le 0.5) "$($shown.Count)줄"
    Invoke-ShareClick $y.CopyCommand; $clip = $spy.Clip; Invoke-ShareClick $y.File
    Assert-WtTest '가져오기: 명령어와 저장되는 파일을 복사한다' ($clip -ceq $command -and $spy.Clip -ceq 'C:\temp\ad-shares-corp.example.txt')
    Assert-WtTest '가져오기: 결과는 파일로만 받는다. 넣기 전에는 반영이 꺼져 있고 이유가 있다' (-not $y.Apply.IsEnabled -and $y.Apply.ToolTip -ceq '결과 파일을 먼저 불러오세요.' -and $y.Window.AllowDrop -and -not @(Get-ShareChildren $mounted.Body ([Windows.Controls.TextBox])).Count)
    foreach ($key in 'Pick', 'CopyCommand', 'File', 'Cancel') { Assert-ShareHit $mounted.Body $y[$key] "가져오기 $key" }
    $tall = $mounted.Height
    Read-WtShareSyncFile $y (Save-ShareResult '엉뚱한 글'); Wait-ShareRead $y
    Assert-WtTest '가져오기: 명령어 결과가 아니면 그 자리에서 알린다' ($y.Bad.Visibility -eq 'Visible' -and $y.Bad.Text -like '명령어 결과가 아닙니다.*' -and -not $y.Apply.IsEnabled)
    Read-WtShareSyncFile $y (Join-Path $test.Root '없는 파일.txt'); Wait-ShareRead $y
    Assert-WtTest '가져오기: 읽지 못한 파일도 창을 닫지 않고 알린다' ($y.Bad.Text -like '파일을 읽지 못했습니다.*') $y.Bad.Text

    $next = [ordered]@{}; foreach ($key in $hqGroups.Keys) { $next[$key] = @($hqGroups[$key]) }
    $next.SG_Sales_W = 'yhpark', 'sgson', 'yhlee'; $next.SG_HR_W = @(); $next.SG_Purchase_W = 'yhlee', 'cskim'; $next.SG_Purchase_R = @('srpark'); $next.SG_Archive_R = @('srpark')
    $spy.File = Save-ShareResult (New-ShareResult $next -Dept @{ cskim = '기획팀' })
    Invoke-ShareClick $y.Pick; Wait-ShareRead $y; Sync-ShareView $mounted.Body 800 $tall
    $kinds = @($y.List.Items | Where-Object Kind -NE gap | ForEach-Object { "$($_.Kind)$($_.Op)" }) -join ','
    Assert-WtTest '바뀌는 것: 그룹, 사람, 사람 정보, 새 공유폴더를 한 목록에 펼친다. 보던 공유폴더가 맨 위' ($kinds -ceq 'group,line+,line-,group,warn,line-,group,line~,note,note,head,new,new' -and @($y.List.Items | Where-Object Kind -EQ note)[1].Title -ceq 'SG_Extra_R: 결과에 없어 그대로 둡니다.' -and $y.List.Items[0].Group -ceq 'SG_Sales_W' -and $y.List.Items[0].Count -ceq '3 → 3명') $kinds
    Assert-WtTest '바뀌는 것: 합계, 파일 이름과 시각, 그대로인 그룹' ((@($y.Sums.Children.Text) -join ' ') -ceq '+1 −2 ~1' -and $y.From.Text -like 'ad-shares-*.txt, 오늘 *' -and (@($y.List.Items | Where-Object Kind -EQ note)[0].Title) -like '그룹 *개는 그대로입니다.*')
    Assert-WtTest '바뀌는 것: 줄만 화면에 만드는 목록' ([Windows.Controls.VirtualizingPanel]::GetVirtualizationMode($y.List) -eq 'Recycling' -and [Windows.Controls.VirtualizingPanel]::GetScrollUnit($y.List) -eq 'Pixel' -and [Windows.Controls.ScrollViewer]::GetCanContentScroll($y.List))
    $boxOf = { param($row) $y.List.ScrollIntoView($row); Sync-ShareView $mounted.Body 800 $tall; $y.List.ItemContainerGenerator.ContainerFromItem($row) }
    $plus = @($y.List.Items | Where-Object Op -CEQ '+')[0]; $minus = @($y.List.Items | Where-Object Op -CEQ '-')[0]; $change = @($y.List.Items | Where-Object Op -CEQ '~')[0]
    $fillOf = { param($row) @(Get-ShareChildren (& $boxOf $row) ([Windows.Controls.Border]))[0].Background }
    Assert-WtTest '바뀌는 것: 더한 줄은 초록, 뺀 줄은 빨강 바탕' ((& $fillOf $plus) -eq $view.FindResource('B.Status.Success.Bg') -and (& $fillOf $minus) -eq $view.FindResource('B.Status.Error.Bg'))
    $textOf = { param($row) @(foreach ($text in (Get-ShareChildren (& $boxOf $row) ([Windows.Controls.TextBlock]))) { $text.Text ? $text.Text : ($text.Inlines.Text -join '') }) -join '|' }; $said = (& $textOf $plus), (& $textOf $minus), (& $textOf $change)
    Assert-WtTest '바뀌는 것: 줄의 글. 뺀 줄은 −, 사람 정보는 앞뒤 값' ($said[0] -clike '+|*' -and $said[1] -clike '−|*' -and $said[2] -clike '~|*|cskim|* → 기획팀') ($said -join ' / ')
    $wiped = @($y.List.Items | Where-Object { $_.Kind -eq 'group' -and $_.Group -ceq 'SG_HR_W' })[0]
    Assert-WtTest '모두 빠지는 그룹은 꺼 두고, 새 공유폴더도 처음에는 모두 꺼 둔다' (-not $wiped.State.Tag -and -not $wiped.Item.Selected -and -not @($y.NewRows | Where-Object { $_.Item.Selected }).Count -and $y.HeadRow.State.Tag -ceq '모두 선택')
    $check = Get-WtVisualChild (& $boxOf $y.List.Items[0]) ([Windows.Controls.CheckBox]); Assert-ShareHit $mounted.Body $check '그룹 줄 전체'
    Invoke-ShareClick $check; $faded = & $fillOf $plus
    Assert-WtTest '체크를 끄면 그 묶음의 색이 빠지고 반영하지 않는다' (-not $y.Plan.Groups[0].Selected -and $faded.Color.A -eq 0)
    Invoke-ShareClick $check
    Assert-WtTest '다시 켜면 색이 돌아온다' ($y.Plan.Groups[0].Selected -and (& $fillOf $plus) -eq $view.FindResource('B.Status.Success.Bg') -and $y.Told.Text -ceq '대장만 바뀌고 AD는 그대로입니다.')
    $path = Get-WtVisualChild (& $boxOf $y.NewRows[1]) ([Windows.Controls.TextBox]); $path.Text = '틀린 경로'
    Assert-WtTest '새 공유폴더: 경로를 적으면 저절로 체크된다' ($y.NewRows[1].State.Tag -and $y.NewRows[1].Item.Selected -and $y.NewRows[1].Item.Path -ceq '틀린 경로' -and $y.Told.Text -like '공유폴더 1개를 새로 넣습니다.*')
    Invoke-ShareClick $y.Apply; $bad = & $boxOf $y.NewRows[1]
    Assert-WtTest '새 공유폴더: 틀린 경로면 그 줄에 이유를 보이고 아무것도 반영하지 않는다' (-not $spy.Applied -and -not $y.NewRows[1].State.IsEnabled -and $bad.ActualHeight -eq 56 -and (Get-WtTestTexts (Get-WtVisualChild $bad ([Windows.Controls.StackPanel]))) -contains '경로는 \\NAS-01\Sales_Share처럼 입력하세요.')
    $path = Get-WtVisualChild $bad ([Windows.Controls.TextBox]); $path.Text = '\\NAS-01\Purchase_Share'; $row = & $boxOf $y.NewRows[1]
    Assert-WtTest '새 공유폴더: 고치면 오류가 사라진다' ($y.NewRows[1].State.IsEnabled -and $row.ActualHeight -eq 36)
    $all = @(Get-ShareChildren (& $boxOf $y.HeadRow) ([Windows.Controls.Button]))[0]; Invoke-ShareClick $all; $every = @($y.NewRows | Where-Object { $_.Item.Selected }).Count; Sync-ShareView $mounted.Body 800 $tall
    Assert-WtTest '새 공유폴더: 모두 선택과 모두 해제' ($every -eq 2 -and $all.Content -ceq '모두 해제')
    Invoke-ShareClick (Get-WtVisualChild (& $boxOf $y.NewRows[0]) ([Windows.Controls.CheckBox]))
    $wasSales = $data.Groups[$data.GroupByName["$($hq.id)/SG_Sales_W"].Id].members -join ','
    Invoke-ShareClick $y.Apply
    $made = Get-ShareFolder 'Purchase_Share'; $nowSales = $data.Groups[$data.GroupByName["$($hq.id)/SG_Sales_W"].Id].members -join ','
    Assert-WtTest '반영: 고른 것만 대장에 들어간다' ($spy.Applied.Value.Folders -eq 1 -and $made.path -ceq '\\NAS-01\Purchase_Share' -and $made.created -ceq '' -and $nowSales -like '*yhlee*' -and $data.Users["$($hq.id)/cskim"].dept -ceq '기획팀' -and -not (Get-ShareFolder 'SG_Archive') -and
        $data.Groups[$data.GroupByName["$($hq.id)/SG_HR_W"].Id].members.Length -eq 1)
    & $module { param($undo) Update-WtShareScreen; Show-WtShareNotice '반영했습니다.' $undo } $spy.Applied.Undo; Invoke-ShareClick $ui.NoticeUndo
    Assert-WtTest '반영: 실행 취소 한 번으로 등록, 구성원, 사람 정보가 함께 돌아간다' (-not (Get-ShareFolder 'Purchase_Share') -and ($data.Groups[$data.GroupByName["$($hq.id)/SG_Sales_W"].Id].members -join ',') -ceq $wasSales -and $data.Users["$($hq.id)/cskim"].dept -ceq '영업1팀')

    # 다른 도메인, 새 도메인, 바뀐 것 없음, 많은 줄
    $y = New-WtShareSyncWindow $data $hq.id '' -OnApplied { param($r) $spy.Applied = $r }; $mounted = Mount-ShareDialog $y 800
    Read-WtShareSyncFile $y (Save-ShareResult (New-ShareResult ([ordered]@{ SG_Plant_W = @('cskim') }) 'sub.example')); Wait-ShareRead $y
    Assert-WtTest '대장에 있는 다른 도메인의 결과는 넣지 않고 알린다' ($y.Bad.Text -like '지사 sub.example의 결과입니다.*')
    $spy.Name = ''; $third = Save-ShareResult (New-ShareResult ([ordered]@{ SG_Lab_R = @('cskim') }) 'center.example')
    Read-WtShareSyncFile $y $third; Wait-ShareRead $y
    Assert-WtTest '대장에 없는 도메인은 이름을 묻고, 정하지 않으면 넣지 않는다' ($spy.Note -like 'center.example은 대장에 없는 도메인입니다.*' -and $y.Bad.Text -like 'center.example의 이름을*' -and $data.Domains.Count -eq 2)
    $spy.Name = '센터'; Read-WtShareSyncFile $y $third; Wait-ShareRead $y
    Assert-WtTest '이름을 정하면 도메인을 더하고 창 머리를 바꿔 이어서 보인다' ($data.Domains.Count -eq 3 -and ($y.Sub.Inlines.Text -join '') -ceq '센터 center.example' -and $y.NewRows.Count -eq 1 -and $y.File.Content -ceq 'C:\temp\ad-shares-center.example.txt')
    $y = New-WtShareSyncWindow $data $hq.id '' -OnApplied { param($r) $spy.Applied = $r }; $mounted = Mount-ShareDialog $y 800
    Read-WtShareSyncFile $y (Save-ShareResult (New-ShareResult $hqGroups)); Wait-ShareRead $y
    Assert-WtTest '바뀐 것이 없으면 확인한 시각만 기록한다' ($y.Apply.Content -ceq '확인한 시각만 기록' -and $y.Apply.IsEnabled -and (@($y.Sums.Children.Text) -join '') -ceq '없음')
    $many = [ordered]@{ SG_Sales_W = @(1..4000 | ForEach-Object { "user$_" }); SG_New2_R = @('cskim') }; foreach ($key in 'SG_Sales_R', 'SG_HR_W', 'SG_HR_R') { $many[$key] = $hqGroups[$key] }
    $file = Save-ShareResult (New-ShareResult $many); Read-WtShareSyncFile $y $file; $busy = $y.Job -and $y.Busy.Visibility -eq 'Visible' -and -not $y.Apply.IsEnabled; $quick = -not $y.Job
    Wait-ShareRead $y; Sync-ShareView $mounted.Body 800 $mounted.Height; $panel = Get-WtVisualChild $y.List ([Windows.Controls.VirtualizingStackPanel])
    Assert-WtTest '많은 줄: 80ms를 넘기면 읽는 중을 보이고 반영을 끈다' ($busy -or $quick)
    Assert-WtTest '많은 줄: 4,000줄이 바뀌어도 보이는 줄만 만들고, 새 공유폴더의 제목이 아래 끝에 붙는다' ($y.List.Items.Count -gt 4000 -and $panel.Children.Count -lt 80 -and $y.Sticky.Visibility -eq 'Visible' -and $y.Sticky.Content.Title -ceq '대장에 없는 공유폴더') "$($y.List.Items.Count)줄 $($panel.Children.Count)개"
    (Get-WtVisualChild $y.List ([Windows.Controls.ScrollViewer])).ScrollToEnd(); Sync-ShareView $mounted.Body 800 $mounted.Height
    Assert-WtTest '많은 줄: 끝까지 내리면 붙어 있던 제목이 사라진다' ($y.Sticky.Visibility -eq 'Collapsed')
    Read-WtShareSyncFile $y $file; $job = $y.Job; & $dialogs { param($s) Stop-WtShareSyncRead $s } $y
    Assert-WtTest '창을 닫거나 다른 파일을 고르면 읽던 것을 버린다' (-not $y.Job -and (-not $job -or $job.State -ceq 'stopped' -or $job.Finished))
    $low = New-WtShareSyncWindow $data $hq.id '' -OnApplied { }; $small = Mount-ShareDialog $low 800 560
    Assert-WtTest '낮은 화면: 결과 자리가 먼저 줄고 단추는 잘리지 않는다' ($small.Height -le 560 -and (Test-WtTestInputPath $small.Body $low.Cancel $low.Cancel).Ok -and $low.Area.ActualHeight -lt 480)

    # ---- 끝내기 전 확인, 읽지 못한 대장
    $spy.Act = { param($ed) $ed.Fields.name.Text = '고치는 중'; $spy.Dirty = & $part.ConfirmExit.Pending; $spy.Choice = 'cancel'; $spy.Stay = & $part.ConfirmExit.Confirm; $spy.Choice = 'discard'; $spy.Leave = & $part.ConfirmExit.Confirm }
    [void](& $part.PageKey 'E' 'None'); $spy.Act = $null
    Assert-WtTest '끝내기 전: 고치던 창이 있으면 묻고, 취소하면 남는다' ($spy.Dirty -and -not $spy.Stay -and $spy.Leave -and -not (& $part.ConfirmExit.Pending))
    Wait-WtTestWrites
    [IO.File]::WriteAllText((Get-WtStorePath 'shares/folders'), '{'); & $addon.Refresh $view; Sync-ShareView $view
    $retry = Get-WtVisualChild $ui.State ([Windows.Controls.Button])
    Assert-WtTest '읽지 못한 대장: 이유와 다시 시도만 보이고 키를 듣지 않는다' ($ui.Page.Visibility -eq 'Collapsed' -and $retry.Content.Children[1].Text -ceq '다시 시도' -and $list.Items.Count -eq 0 -and -not (& $part.PageKey 'E' 'None'))
    Write-Host '공유폴더 화면 검사 통과'
} finally {
    if ($part.OnExit) { & $part.OnExit }
    foreach ($source in $hosts) { $source.RootVisual = $null; $source.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
