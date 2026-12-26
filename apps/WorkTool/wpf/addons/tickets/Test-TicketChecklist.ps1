<#
.SYNOPSIS
    티켓 반복 재활용 체크리스트(데이터 Add/Reset · 새 티켓/상세/템플릿 메모에서 사본 가져오기 · 탭 격리)를 임시 데이터로 검사한다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    1부: TicketData Add-WtTicketChecks · Reset-WtTicketChecks · New-WtTicket -ExtraChecks(사본 독립 · 길이 200자 · 총 50줄 한도 · 빈 줄 무시).
    2부: Windows STA 숨김 화면에서 코어 Get-WtRelatedSource 경유(가짜 출처 + 실제 Memo 연동)로
         티켓 상세(메모에서 가져오기 · 모두 해제 · 실행 취소 · 0줄 티켓 · 티켓 간 독립 체크),
         고치는 창(새 티켓 · 템플릿)에서 가져오기와 원본 메모 불변을 검사한다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/tickets/Test-TicketChecklist.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$wpfRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
. (Join-Path $wpfRoot 'tests/TestKit.ps1')
Import-WtTestCore
foreach ($file in Get-ChildItem $PSScriptRoot -Filter '*.psm1' | Sort-Object FullName) { Import-Module $file.FullName -Force -DisableNameChecking }

$tests = [System.Collections.Generic.List[object]]::new()
$sources = [Collections.Generic.List[object]]::new()
$memoLoaded = @()

function Mount-ChecklistTicketView($View, [int]$Width = 1224, [int]$Height = 736) {
    $params = [Windows.Interop.HwndSourceParameters]::new('티켓 체크리스트 검사')
    $params.WindowStyle = 0; $params.Width = $Width; $params.Height = $Height
    $src = [Windows.Interop.HwndSource]::new($params)
    $sources.Add($src)
    $src.RootVisual = $View
    $View.Measure([Windows.Size]::new($Width, $Height))
    $View.Arrange([Windows.Rect]::new(0, 0, $Width, $Height))
    $View.UpdateLayout()
    [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, 'ApplicationIdle')
    $View.UpdateLayout()
}

function Invoke-ChecklistClick($Control) {
    if ($Control -is [Windows.Controls.CheckBox]) { $Control.IsChecked = !$Control.IsChecked }
    $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent, $Control))
}


try {
    # ---- 0. 탭 격리 · 색/글꼴 정적 검사 ----
    foreach ($file in Get-ChildItem $PSScriptRoot -Filter '*.psm1') {
        $raw = [IO.File]::ReadAllText($file.FullName)
        Assert-WtTest "티켓 탭 격리 · $($file.Name): 메모 직접 호출 및 색·글꼴 상수 없음" (
            $raw -notmatch 'Get-WtMemo|Find-WtMemo|Show-WtMemo|New-WtMemo' -and
            $raw -notmatch '#[0-9A-Fa-f]{6}|Malgun|Segoe|Consolas')
    }

    # ---- 1부. TicketData Add-WtTicketChecks / Reset-WtTicketChecks / New-WtTicket -ExtraChecks ----
    $test = New-WtTestData 'ticket-checklist-data'; $tests.Add($test)
    $data = Open-WtTicketData
    $t0 = '2026-12-21T09:00:00+09:00'
    $t1 = '2026-12-21T09:10:00+09:00'
    $t2 = '2026-12-21T09:20:00+09:00'

    $created = New-WtTicket $data @{ title = '정기점검 1호' } '' $t0
    Assert-WtTest '빈 체크 티켓 생성' ($created.Success -and (Open-WtTicketDetail $data $created.Value.id).Checks.Count -eq 0)

    $added = Add-WtTicketChecks $data $created.Value.id @('  LED 상태 확인  ', '', '   ', '디스크 85% 미만 확인') $t1
    $detail1 = Open-WtTicketDetail $data $created.Value.id
    Assert-WtTest 'Add-WtTicketChecks: 빈 줄 무시 · 공백 정리 · 사본 추가 · edited 갱신' (
        $added.Success -and $detail1.Checks.Count -eq 2 -and
        $detail1.Checks[0].text -ceq 'LED 상태 확인' -and $null -eq $detail1.Checks[0].at -and
        $detail1.Checks[1].text -ceq '디스크 85% 미만 확인' -and $data.Rows[$created.Value.id].edited -ceq $t1)

    # 200자 초과 거부(잘라내지 않음), 개행 거부, 빈 목록 거부, 50줄 초과 거부
    $overLen = Add-WtTicketChecks $data $created.Value.id @('가' * 201) $t2
    $withNewline = Add-WtTicketChecks $data $created.Value.id @("첫줄`n둘째줄") $t2
    $blankOnly = Add-WtTicketChecks $data $created.Value.id @('', '   ') $t2
    $over50 = Add-WtTicketChecks $data $created.Value.id @(1..49 | ForEach-Object { "줄 $_" }) $t2
    Assert-WtTest 'Add-WtTicketChecks: 200자 초과 · 개행 · 빈 목록 · 총 50줄 초과 거부(기존 유지)' (
        -not $overLen.Success -and -not $withNewline.Success -and -not $blankOnly.Success -and -not $over50.Success -and
        $over50.Reason -like '*50개*' -and (Open-WtTicketDetail $data $created.Value.id).Checks.Count -eq 2)

    # 체크 후 Reset-WtTicketChecks → 모두 at = $null
    [void](Set-WtTicketCheck $data $created.Value.id 0 $true $t1)
    [void](Set-WtTicketCheck $data $created.Value.id 1 $true $t1)
    Assert-WtTest '두 항목 체크 후 미체크 0개' ((Get-WtTicketUnchecked (Open-WtTicketDetail $data $created.Value.id)) -eq 0)
    $resetRes = Reset-WtTicketChecks $data $created.Value.id $t2
    $detailAfterReset = Open-WtTicketDetail $data $created.Value.id
    Assert-WtTest 'Reset-WtTicketChecks: 모든 항목 at = $null 초기화 · 항목 글 보존' (
        $resetRes.Success -and (Get-WtTicketUnchecked $detailAfterReset) -eq 2 -and
        $detailAfterReset.Checks[0].text -ceq 'LED 상태 확인' -and $null -eq $detailAfterReset.Checks[0].at -and
        $data.Rows[$created.Value.id].edited -ceq $t2)

    # New-WtTicket -ExtraChecks: 단독 및 템플릿 결합
    $tpl = Set-WtTicketTemplate $data '정기점검 템플릿' @('사전 공지', '스냅샷 확보') '' '' '' $t0
    $combo = New-WtTicket $data @{ title = '템플릿+메모 체크 티켓' } $tpl.Value.id $t1 @('LED 확인', '백업 확인')
    $comboDetail = Open-WtTicketDetail $data $combo.Value.id
    $solo = New-WtTicket $data @{ title = '메모 체크 단독 티켓' } '' $t1 @('단독 항목 1', '단독 항목 2')
    $soloDetail = Open-WtTicketDetail $data $solo.Value.id
    $tooManyNew = New-WtTicket $data @{ title = '51줄 거부' } $tpl.Value.id $t1 @(1..49 | ForEach-Object { "추가 $_" })
    Assert-WtTest 'New-WtTicket -ExtraChecks: 템플릿 병합 · 단독 · 50줄 초과 원자 거부' (
        $combo.Success -and (($comboDetail.Checks.text) -join ',') -ceq '사전 공지,스냅샷 확보,LED 확인,백업 확인' -and
        $solo.Success -and (($soloDetail.Checks.text) -join ',') -ceq '단독 항목 1,단독 항목 2' -and
        -not $tooManyNew.Success)

    # ---- 2부. WPF 숨김 화면 검사 (Get-WtRelatedSource 경유 · 실제 Memo 연동 포함) ----
    if (Test-WtTestWpf) {
        $uiTest = New-WtTestData 'ticket-checklist-ui'; $tests.Add($uiTest)

        # 실제 Memo 애드온을 올려 Get-WtRelatedSource가 메모 탭을 제공하도록 구성하되, Pick만 모달 없이 즉시 키를 반환하게 스파이
        $memoDir = Join-Path $wpfRoot 'addons/memo'
        foreach ($f in @('MemoData.psm1', 'MemoText.psm1', 'MemoEditor.psm1', 'Memo.psm1')) {
            $memoLoaded += Import-Module (Join-Path $memoDir $f) -Force -DisableNameChecking -PassThru
        }
        $memoModule = Get-Module Memo
        $hF = Add-WtMemoFolder -Name '체크리스트'
        $checkMemoBody = @(
            '# SRV-01 점검'
            '- [ ] 하드웨어 상태 LED 확인'
            '- [ ] OS 디스크 사용률 85% 미만'
            '- [ ] 백업 완료 메일 확인'
        ) -join "`r`n"
        $srcMemo = New-WtMemo; $srcMemo.title = 'SRV-01 정기점검'; $srcMemo.body = $checkMemoBody
        $srcMemo | Add-Member -NotePropertyName folder -NotePropertyValue $hF.Folder.id -Force
        Save-WtMemoItems @($srcMemo)
        Wait-WtTestWrites
        & $memoModule { $script:relatedMap = $null }

        $script:pickedMemoKey = $srcMemo.id
        $script:seenPickOptions = $null
        $memoAddon = Get-WtAddon -Id 'memo'
        $origPick = $memoAddon.Related.Pick
        $memoAddon.Related.Pick = {
            param([string[]]$Exclude, [hashtable]$Options = $null)
            $script:seenPickOptions = $Options
            $script:pickedMemoKey
        }

        try {
            $ticketsMod = Get-Module Tickets
            $addon = Get-WtAddon -Id 'tickets'
            $view = New-WtTestView 'tickets'
            Mount-ChecklistTicketView $view
            & $addon.Refresh $view
            $uiData = & $ticketsMod { $script:data }

            # 1) 새 티켓 창: 메모에서 가져오기(Ticket-EditorCheckImport) · 단독 저장
            $editor = New-WtTicketEditor $uiData new
            & (Get-Module TicketEdit) { param($e) $script:editor = $e } $editor
            Assert-WtTest '새 티켓 창: 체크 머리에 「메모에서 가져오기」' (
                $null -ne $editor.CheckImport -and
                [Windows.Automation.AutomationProperties]::GetAutomationId($editor.CheckImport) -ceq 'Ticket-EditorCheckImport' -and
                $editor.CheckImport.Content -ceq '메모에서 가져오기' -and !(& $addon.ConfirmExit.Pending))
            Invoke-ChecklistClick $editor.CheckImport
            Assert-WtTest '새 티켓 창: 체크리스트 사본이 줄로 들어온다 · ChecklistOnly 옵션 전달 · 고친 것으로 표시' (
                $script:seenPickOptions.ChecklistOnly -eq $true -and
                ($editor.Lines.Text -join '|') -ceq '하드웨어 상태 LED 확인|OS 디스크 사용률 85% 미만|백업 완료 메일 확인' -and
                (& $addon.ConfirmExit.Pending))
            $template = Get-WtTicketTemplates $uiData | Select-Object -First 1
            $editor.Fields.Template.SelectedValue = $template.id
            Assert-WtTest '새 티켓 창: 템플릿을 골라도 가져온 줄은 템플릿 줄 뒤에 남는다' (
                $editor.Lines.Count -eq $template.checks.Count + 3 -and $editor.Lines[-1].Text -ceq '백업 완료 메일 확인')
            $editor.Fields.Template.SelectedValue = ''
            $editor.Fields.Title.Text = '12월 SRV-01 점검 티켓'
            [void](Save-WtTicketEditor $editor)
            & (Get-Module TicketEdit) { $script:editor = $null }
            Wait-WtTestWrites
            $t1Row = @((Find-WtTicket $uiData).Items | Where-Object title -CEQ '12월 SRV-01 점검 티켓')[0]
            Assert-WtTest '새 티켓 저장: 가져온 체크 사본 3줄 저장됨' (
                $null -ne $t1Row -and (Open-WtTicketDetail $uiData $t1Row.id).Checks.Count -eq 3)

            # 2) 티켓: 체크 토글 · 모두 해제(Ticket-CheckReset) · 메모에서 가져오기(Ticket-CheckImport)
            Open-WtTicketPage $t1Row.id
            $page = & $ticketsMod { $script:detail }
            Assert-WtTest '티켓: 체크한 줄이 없으면 「모두 해제」를 숨기고 「메모에서 가져오기」는 둔다' (
                [Windows.Automation.AutomationProperties]::GetAutomationId($page.CheckReset) -ceq 'Ticket-CheckReset' -and
                $page.CheckReset.Visibility -eq 'Collapsed' -and
                [Windows.Automation.AutomationProperties]::GetAutomationId($page.CheckImport) -ceq 'Ticket-CheckImport' -and
                $page.CheckImport.Content -ceq '메모에서 가져오기')
            Invoke-ChecklistClick $page.CheckRows[0].Box
            Invoke-ChecklistClick $page.CheckRows[1].Box
            Assert-WtTest '티켓: 2개 체크 시 2/3 · 「모두 해제」 보임' (
                $page.CheckCount.Text -ceq '2/3' -and $page.CheckReset.Visibility -eq 'Visible')
            Invoke-ChecklistClick $page.CheckReset
            Assert-WtTest '티켓: 모두 해제(0/3) · 다시 숨김 · 알림 줄' (
                $page.CheckCount.Text -ceq '0/3' -and $page.CheckReset.Visibility -eq 'Collapsed' -and
                @($page.CheckRows | Where-Object { $_.Box.IsChecked }).Count -eq 0 -and $page.NoticeText.Text -ceq '체크를 모두 해제했습니다.')
            Invoke-ChecklistClick $page.Undo
            Assert-WtTest '티켓: 모두 해제 실행 취소' ($page.CheckCount.Text -ceq '2/3' -and (Get-WtTicketUnchecked (Open-WtTicketDetail $uiData $t1Row.id)) -eq 1)
            Invoke-ChecklistClick $page.CheckRows[1].Box

            # 체크가 없는 두 번째 티켓에 가져오기 → 독립 사본
            $t2Res = New-WtTicket $uiData @{ title = '1월 SRV-01 점검 티켓' } ''
            Open-WtTicketPage $t2Res.Value.id
            $page2 = & $ticketsMod { $script:detail }
            Assert-WtTest '체크 0줄 티켓: 개수 없이 머리와 가져오기만' (
                !$page2.CheckRows.Count -and !$page2.CheckCount.Text -and $page2.CheckImport.Visibility -eq 'Visible')
            Invoke-ChecklistClick $page2.CheckImport
            Assert-WtTest '티켓에서 가져오기: 바로 0/3 · 독립 사본(1호 체크 영향 없음)' (
                $page2.CheckRows.Count -eq 3 -and $page2.CheckCount.Text -ceq '0/3' -and $page2.NoticeText.Text -ceq '체크 3줄을 가져왔습니다.' -and
                (Get-WtTicketUnchecked (Open-WtTicketDetail $uiData $t1Row.id)) -eq 2)
            Invoke-ChecklistClick $page2.Undo
            Assert-WtTest '티켓에서 가져오기 실행 취소' (!$page2.CheckRows.Count -and !(Open-WtTicketDetail $uiData $t2Res.Value.id).Checks.Count)

            # 3) 템플릿 창: 가져온 체크 줄을 저장
            $tplEditor = New-WtTicketEditor $uiData template
            $tplEditor.Fields.Title.Text = '메모 가져온 템플릿'
            Invoke-ChecklistClick $tplEditor.CheckImport
            Assert-WtTest '템플릿 창: 가져온 체크 줄 3개' ($tplEditor.Lines.Count -eq 3 -and $tplEditor.LineEditor.Rows.Children.Count -eq 3)
            $savedTpl = Save-WtTicketEditor $tplEditor
            Wait-WtTestWrites
            $storedTpl = Get-WtTicketTemplates $uiData | Where-Object name -CEQ '메모 가져온 템플릿' | Select-Object -First 1
            Assert-WtTest '템플릿 저장: 가져온 체크 줄 3개 영구 저장' (
                $savedTpl -and $null -ne $storedTpl -and
                ($storedTpl.checks -join '|') -ceq '하드웨어 상태 LED 확인|OS 디스크 사용률 85% 미만|백업 완료 메일 확인')

            # 원본 메모 불변 검증!
            $memoAfter = (@(Get-WtMemoItems) | Where-Object id -CEQ $srcMemo.id)[0]
            Assert-WtTest '원본 메모(- [ ])는 티켓·템플릿 가져오기 및 체크/초기화 후에도 변경되지 않는다' (
                $memoAfter.body -ceq $checkMemoBody)
        } finally {
            $memoAddon.Related.Pick = $origPick
            if ($addon.OnExit) { & $addon.OnExit }
        }
    } else {
        Write-Host 'SKIP 티켓 체크리스트 화면 검사 (Windows STA에서만)'
    }

    Write-Host 'ALL PASS 티켓 반복 재활용 체크리스트'
} finally {
    foreach ($s in $sources) { $s.RootVisual = $null; $s.Dispose() }
    Wait-WtTestWrites
    foreach ($m in @($memoLoaded)) { if ($m) { Remove-Module $m -Force -ErrorAction Ignore } }
    & (Get-Module Addons) {
        for ($i = $script:addons.Count - 1; $i -ge 0; $i--) {
            if ($script:addons[$i].Id -ceq 'memo') { $script:addons.RemoveAt($i) }
        }
    }
    foreach ($t in @($tests)) { Remove-WtTestData $t }
}
