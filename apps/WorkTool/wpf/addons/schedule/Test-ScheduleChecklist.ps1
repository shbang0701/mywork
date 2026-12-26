<#
.SYNOPSIS
    일정 · 루틴 반복 재활용 체크리스트(데이터 · 메모 추출 · 회차별 독립 저장 · 사이드바/목록 UI)를 임시 데이터로 검사한다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    1부: ScheduleData 체크리스트 기록(schedule-checklist-log.json schema 1) · 키 정규화/중복 처리 · 회차별 독립 · 초기화 · 모르는 칸 보존 · schedule.json 미변경.
    2부: Memo 체크리스트 추출(Get-WtMemoChecklistItems 펜스 코드 건너뛰기 · 50줄 상한) · Find-WtMemoRelated(Checklist/FolderPath) · 체크리스트 전용 고르기(폴더 우선 정렬 · 빈 안내).
    3부: Windows STA 숨김 화면에서 일정(하루 종일 반복) · 루틴(시각 없음) 편집 사이드바 체크리스트 블록 · 진행 배지 · 초기화 · 자동 완료 안 함 · 목록 줄 콤팩트 배지 · 표 보기 실시간 갱신 · 원본 메모 미변경 · 탭 격리.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/schedule/Test-ScheduleChecklist.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$wpfRoot = Split-Path (Split-Path $PSScriptRoot -Parent) -Parent
. (Join-Path $wpfRoot 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'ScheduleData.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'Schedule.psm1') -Force -DisableNameChecking

$tests = [System.Collections.Generic.List[object]]::new()
$memoLoaded = @()

function Get-WtTestLogicalTree($Root) {
    if ($null -eq $Root) { return }
    $Root
    if ($Root -is [Windows.DependencyObject]) {
        foreach ($child in [Windows.LogicalTreeHelper]::GetChildren($Root)) { Get-WtTestLogicalTree $child }
    }
}

try {
    # ---- 0. 탭 격리 · 색/글꼴 정적 검사 ----
    $schRaw = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'Schedule.psm1')) + [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ScheduleData.psm1'))
    Assert-WtTest '일정 탭 격리: 메모 함수 직접 호출 및 색·글꼴 상수 없음' (
        $schRaw -notmatch 'Get-WtMemo|Find-WtMemo|Show-WtMemo|New-WtMemo' -and
        $schRaw -notmatch '#[0-9A-Fa-f]{6}|Malgun|Segoe|Consolas')

    # ---- 1부. ScheduleData 회차별 체크리스트 기록 ----
    $test = New-WtTestData 'schedule-checklist-data'; $tests.Add($test)

    $keys1 = @(Get-WtChecklistItemKeys @('  하드웨어   상태 확인  ', '백업 확인', '백업 확인', '백업 확인'))
    Assert-WtTest '항목 키 정규화 및 중복 접미사(#2, #3)' (
        ($keys1 -join '|') -ceq '하드웨어 상태 확인|백업 확인|백업 확인#2|백업 확인#3') ($keys1 -join '|')

    $keysInserted = @(Get-WtChecklistItemKeys @('하드웨어 상태 확인', '신규 중간 항목', '백업 확인', '백업 확인'))
    Assert-WtTest '중간 항목 삽입 시 기존 항목 키 유지' (
        $keysInserted[0] -ceq $keys1[0] -and $keysInserted[2] -ceq $keys1[1] -and $keysInserted[3] -ceq $keys1[2]) ($keysInserted -join '|')

    $ev = Save-WtScheduleItem (Open-WtScheduleStore) @{
        title = 'SRV-01 월간 정기점검'
        start = @{ date = '2026-12-21'; time = $null }
        repeat = @{ freq = 'monthly'; interval = 1; nth = 3; days = @('mon') }
    } -At '2026-12-21T08:00:00+09:00'
    Wait-WtTestWrites
    $scheduleBytesBefore = [Convert]::ToHexString([IO.File]::ReadAllBytes((Get-WtStorePath 'schedule')))

    $emptyState = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    Assert-WtTest '기록 없는 회차는 빈 HashSet(0/N)으로 시작' (
        $emptyState -is [Collections.Generic.HashSet[string]] -and $emptyState.Count -eq 0)

    $r1 = Set-WtScheduleChecklistItem -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey $keys1[0] -Checked $true -At '2026-12-21T09:00:00+09:00'
    $r2 = Set-WtScheduleChecklistItem -Store $r1.Store -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey $keys1[1] -Checked $true -At '2026-12-21T09:05:00+09:00'
    Wait-WtTestWrites
    $scheduleBytesAfter = [Convert]::ToHexString([IO.File]::ReadAllBytes((Get-WtStorePath 'schedule')))

    $sDec = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    $sJan = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2027-01-18' -SourcePage 'memo' -SourceKey 'm1'
    $logDoc = [IO.File]::ReadAllText((Get-WtStorePath 'schedule-checklist-log')) | ConvertFrom-Json -Depth 10 -DateKind String
    Assert-WtTest '회차별 독립 저장 · 다음 회차 자동 0/N · schedule.json 미변경' (
        $r1.Success -and $r2.Success -and $logDoc.schema -eq 1 -and
        $sDec.Count -eq 2 -and $sDec.Contains($keys1[0]) -and $sDec.Contains($keys1[1]) -and
        $sJan.Count -eq 0 -and $scheduleBytesBefore -ceq $scheduleBytesAfter) "dec=$($sDec.Count) jan=$($sJan.Count)"

    # 방어적 복사 확인 (반환 HashSet 수정이 캐시에 영향 안 줌)
    [void]$sDec.Add('tampered')
    $sDec2 = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    Assert-WtTest 'Get-WtScheduleChecklistState 캐시 오염 없음' ($sDec2.Count -eq 2 -and -not $sDec2.Contains('tampered'))

    # 1개 해제 → 1개 남음, 마지막 1개 해제 → 0개(지운 표시), 다시 체크 → 같은 id 되살리기
    $u1 = Set-WtScheduleChecklistItem -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey $keys1[0] -Checked $false -At '2026-12-21T09:10:00+09:00'
    $u2 = Set-WtScheduleChecklistItem -Store $u1.Store -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey $keys1[1] -Checked $false -At '2026-12-21T09:11:00+09:00'
    $sEmptyAfterUncheck = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    $revive = Set-WtScheduleChecklistItem -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey $keys1[2] -Checked $true -At '2026-12-21T09:12:00+09:00'
    $sRevived = Get-WtScheduleChecklistState -TargetKind 'event' -TargetId $ev.Id -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    Assert-WtTest '항목 해제 · 전부 해제 시 지운 표시 · 재체크 시 같은 id 되살리기' (
        $u1.Success -and $u2.Success -and $sEmptyAfterUncheck.Count -eq 0 -and
        $revive.Success -and $revive.Id -ceq $r1.Id -and $sRevived.Count -eq 1 -and $sRevived.Contains($keys1[2]))

    # 루틴 날짜별 독립 + Reset-WtScheduleChecklist
    $rt1 = Set-WtScheduleChecklistItem -TargetKind 'routine' -TargetId 'rt-1' -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey '점검 A' -Checked $true -At '2026-12-21T10:00:00+09:00'
    $rt2 = Set-WtScheduleChecklistItem -TargetKind 'routine' -TargetId 'rt-1' -Date '2026-12-22' -SourcePage 'memo' -SourceKey 'm1' -ItemKey '점검 A' -Checked $true -At '2026-12-22T10:00:00+09:00'
    $rst = Reset-WtScheduleChecklist -TargetKind 'routine' -TargetId 'rt-1' -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -At '2026-12-21T11:00:00+09:00'
    $rt21 = Get-WtScheduleChecklistState -TargetKind 'routine' -TargetId 'rt-1' -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1'
    $rt22 = Get-WtScheduleChecklistState -TargetKind 'routine' -TargetId 'rt-1' -Date '2026-12-22' -SourcePage 'memo' -SourceKey 'm1'
    Assert-WtTest '루틴 날짜별 독립 및 Reset-WtScheduleChecklist 해당 날짜만 초기화' (
        $rt1.Success -and $rt2.Success -and $rst.Success -and $rt21.Count -eq 0 -and $rt22.Count -eq 1)

    # 잘못된 입력 거부
    $badKind = Set-WtScheduleChecklistItem -TargetKind 'invalid' -TargetId 'x' -Date '2026-12-21' -SourcePage 'memo' -SourceKey 'm1' -ItemKey 'a' -Checked $true
    $badDate = Set-WtScheduleChecklistItem -TargetKind 'event' -TargetId 'x' -Date 'bad-date' -SourcePage 'memo' -SourceKey 'm1' -ItemKey 'a' -Checked $true
    Assert-WtTest '잘못된 targetKind · 날짜 거부' (-not $badKind.Success -and -not $badDate.Success)

    # ---- 2부. 메모 체크리스트 추출 · Related 확장 · 체크리스트 고르기 ----
    $memoDir = Join-Path $wpfRoot 'addons/memo'
    foreach ($f in @('MemoData.psm1', 'MemoText.psm1', 'MemoEditor.psm1', 'Memo.psm1')) {
        $memoLoaded += Import-Module (Join-Path $memoDir $f) -Force -DisableNameChecking -PassThru
    }

    $sampleBody = @(
        '# 점검 문서'
        '- [ ] 하드웨어 LED 확인'
        '```markdown'
        '- [ ] 코드 블록 안 항목은 제외'
        '```'
        '~~~text'
        '* [x] 틸드 펜스 안 항목도 제외'
        '~~~'
        '  * [x] OS 디스크 사용률 점검  '
        '+ [X] 백업 완료 메일 확인'
        '- [ ]   '
        '- 일반 목록은 제외'
        '- [ ] 주요 서비스 로그 확인'
    ) -join "`r`n"
    $extracted = @(Get-WtMemoChecklistItems $sampleBody)
    Assert-WtTest 'Get-WtMemoChecklistItems: 펜스 코드 블록 건너뛰기 · [-*+] [ xX] 추출 · 공백/빈 줄 정리' (
        ($extracted -join '|') -ceq '하드웨어 LED 확인|OS 디스크 사용률 점검|백업 완료 메일 확인|주요 서비스 로그 확인') ($extracted -join '|')

    $manyLines = @(1..65 | ForEach-Object { "- [ ] 항목 $_" }) -join "`n"
    $capped = @(Get-WtMemoChecklistItems $manyLines)
    Assert-WtTest 'Get-WtMemoChecklistItems: 최대 50줄 상한' ($capped.Count -eq 50 -and $capped[0] -ceq '항목 1' -and $capped[49] -ceq '항목 50')

    $memoTest = New-WtTestData 'schedule-checklist-memo'; $tests.Add($memoTest)
    $hFolder = Add-WtMemoFolder -Name '체크리스트'
    $fRoot = $hFolder.Folder
    $hFolder = Add-WtMemoFolder -Name '서버 점검' -ParentId $fRoot.id -Store $hFolder
    $fSub = $hFolder.Folder
    Wait-WtTestWrites

    $mCheckPriority = New-WtMemo; $mCheckPriority.title = 'SRV-01 정기점검 체크리스트'; $mCheckPriority.body = $sampleBody
    $mCheckPriority | Add-Member -NotePropertyName folder -NotePropertyValue $fSub.id -Force
    $mCheckNormal = New-WtMemo; $mCheckNormal.title = '일반 폴더 체크 메모'; $mCheckNormal.body = "- [ ] 항목 하나`r`n- [ ] 항목 둘"
    $mCheckNormal | Add-Member -NotePropertyName folder -NotePropertyValue 'work' -Force
    $mPlain = New-WtMemo; $mPlain.title = '체크 없는 메모'; $mPlain.body = '그냥 본문만 있는 메모'
    $mPlain | Add-Member -NotePropertyName folder -NotePropertyValue $fSub.id -Force
    Save-WtMemoItems @($mCheckNormal, $mPlain, $mCheckPriority)
    Wait-WtTestWrites

    $memoModule = Get-Module Memo
    & $memoModule { $script:relatedMap = $null }
    $relFound = @(Find-WtMemoRelated @($mCheckPriority.id, $mPlain.id, 'no-such'))
    Assert-WtTest 'Find-WtMemoRelated: Checklist · FolderPath 확장 및 기존 필드 호환' (
        $relFound.Count -eq 3 -and -not $relFound[0].Missing -and
        $relFound[0].FolderPath -ceq '체크리스트 › 서버 점검' -and $relFound[0].Checklist.Count -eq 4 -and
        $relFound[1].Checklist.Count -eq 0 -and $relFound[2].Missing -and $relFound[2].Checklist.Count -eq 0) "$($relFound[0].FolderPath) / $($relFound[0].Checklist.Count)"

    # ---- 3부. WPF 숨김 화면 검사 ----
    if (Test-WtTestWpf) {
        $pickerParts = & $memoModule { param($opt) New-WtMemoPickerModal @() $opt } @{ ChecklistOnly = $true; AcceptLabel = '가져오기' }
        $pickItems = @($pickerParts.Ctx.List.ItemsSource)
        Assert-WtTest '체크리스트 전용 메모 고르기: 체크 있는 메모만 필터 · 체크리스트 폴더 우선 정렬 · Sub/제목/버튼' (
            $pickerParts.Modal.Body.Parent.Children[0].Text -ceq '체크리스트 메모 고르기' -and
            $pickerParts.Ctx.Attach.Content -ceq '가져오기' -and
            $pickItems.Count -eq 2 -and
            $pickItems[0].Id -ceq $mCheckPriority.id -and
            $pickItems[0].Sub -ceq '체크 4항목 · 체크리스트 › 서버 점검' -and
            $pickItems[1].Id -ceq $mCheckNormal.id -and
            $pickItems[1].Sub -ceq '체크 2항목 · 업무') (($pickItems | ForEach-Object { "$($_.Title)|$($_.Sub)" }) -join ' / ')

        # 0건 안내 확인
        $pickerParts.Ctx.Box.Text = '없는검색어xyz'
        & $memoModule { param($c) Update-WtMemoPickList $c } $pickerParts.Ctx
        Assert-WtTest '체크리스트 전용 고르기 0건 안내 문구' (
            $pickerParts.Ctx.Empty.Visibility -eq 'Visible' -and
            $pickerParts.Ctx.Empty.Text -ceq '체크리스트(- [ ])가 있는 메모가 없습니다.')

        $pickerAgain = & $memoModule { param($key) New-WtMemoPickerModal @($key) } $mPlain.id
        Assert-WtTest '선택창 재사용 · 체크 전용에서 일반으로 바꿀 때 검색 · 제외 · 선택 · 타이머 격리' (
            [object]::ReferenceEquals($pickerAgain.Window,$pickerParts.Window) -and !$pickerAgain.Ctx.Box.Text -and
            !$pickerAgain.Ctx.Timer.IsEnabled -and !$pickerAgain.Ctx.Result -and !$pickerAgain.Ctx.ChecklistOnly -and
            $pickerAgain.Ctx.List.Items.Count -eq 3 -and $pickerAgain.Ctx.List.SelectedItem.Id -cne $mPlain.id -and
            $pickerAgain.Ctx.Attach.Content -ceq '붙이기' -and $pickerAgain.Modal.Heading.Text -ceq '메모 고르기')

        # 일정 · 루틴 화면 테스트 (실제 Memo의 -Related 등록을 코어 Get-WtRelatedSource 경유로 사용!)
        $schModule = Get-Module Schedule
        $view = New-WtTestView 'schedule'

        # 할 일이 하나도 없을 때: 줄 목록이 비었거나 $null이어도 할 일 보기가 오류 없이 안내 한 줄을 보인다
        $emptyDue = & $schModule {
            $realDue = Get-Item function:Get-WtScheduleDueRows
            $look = [System.Collections.Generic.List[string]]::new()
            try {
                Set-WtScheduleViewMode 'due'; Update-WtScheduleTable
                $look.Add("$($script:tableItems.Count)|$($script:view.TableEmpty.Visibility)|$($script:view.TableEmpty.Text)")
                foreach ($none in $null, @($null)) {
                    $script:testNoRows = $none
                    function script:Get-WtScheduleDueRows { [pscustomobject]@{ Success = $true; Rows = $script:testNoRows; Problems = @(); Truncated = $false; Count = 0 } }
                    Update-WtScheduleTable
                    $look.Add("$($script:tableItems.Count)|$($script:view.TableEmpty.Visibility)|$($script:view.TableEmpty.Text)")
                }
            } finally { Set-Item function:script:Get-WtScheduleDueRows $realDue.ScriptBlock; Set-WtScheduleViewMode 'calendar' }
            $look.Add("$(@(ConvertTo-WtScheduleTableItems $null -Due).Count)$(@(ConvertTo-WtScheduleTableItems @($null) -Due).Count)$(@(ConvertTo-WtScheduleTableItems $null).Count)$(Get-WtScheduleLeftCount $null)$(Get-WtScheduleLeftCount @($null))")
            $look -join ' / '
        }
        Assert-WtTest '할 일 0건: 할 일 보기가 오류 없이 「할 일이 없습니다.」를 보이고, 줄이 없거나 $null이어도 줄 · 남은 일 수가 0' (
            $emptyDue -ceq '0|Visible|할 일이 없습니다. / 0|Visible|할 일이 없습니다. / 0|Visible|할 일이 없습니다. / 00000') $emptyDue

        $ev2 = Save-WtScheduleItem (Open-WtScheduleStore) @{
            title = 'SRV-01 월간 정기점검'
            start = @{ date = '2026-12-21'; time = $null }
            repeat = @{ freq = 'monthly'; interval = 1; nth = 3; days = @('mon') }
        } -At '2026-12-21T08:00:00+09:00'
        [void](Add-WtScheduleLink -Id $ev2.Id -Page 'memo' -Key $mCheckPriority.id)

        $rt = Save-WtRoutine (Open-WtScheduleStore) @{
            title = '아침 서버 확인'
            start = @{ date = '2026-12-01' }
            routine = @{ freq = 'daily' }
        } -At '2026-12-01T08:00:00+09:00'
        [void](Add-WtScheduleLink -Id $rt.Id -Page 'memo' -Key $mCheckNormal.id)
        Wait-WtTestWrites

        $origMemoBodyBefore = (@(Get-WtMemoItems) | Where-Object id -CEQ $mCheckPriority.id)[0].body

        # 1) 하루 종일 반복 일정 1회차(2026-12-21) 열기
        & $schModule {
            param($id)
            $script:form = $null
            Set-WtScheduleDate ([datetime]::new(2026, 12, 21))
            $occ = @(Get-WtScheduleOccurrences (Get-WtScheduleData).Entries ([datetime]'2026-12-21') ([datetime]'2026-12-21') | Where-Object { $_.Entry.Id -ceq $id })[0]
            Show-WtScheduleForm -Kind event -Occurrence $occ
        } $ev2.Id

        $form = & $schModule { $script:form }
        $allControls = @(Get-WtTestLogicalTree $form.ChecklistBox)
        $progressText = @($allControls | Where-Object { $_ -is [Windows.Controls.TextBlock] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistProgress' })[0]
        $resetBtn = @($allControls | Where-Object { $_ -is [Windows.Controls.Button] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistReset' })[0]
        $cbs = @(0..3 | ForEach-Object {
                $aid = "Schedule-ChecklistItem-$_"
                @($allControls | Where-Object { $_ -is [Windows.Controls.CheckBox] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq $aid })[0]
            })
        $blockTexts = @($allControls | Where-Object { $_ -is [Windows.Controls.TextBlock] } | ForEach-Object Text)
        Assert-WtTest '일정 편집 사이드바: 체크리스트 블록 · 출처 경로 · 원본 유지 · 0/4 · 초기화 비활성' (
            $form.ChecklistBox.Visibility -eq 'Visible' -and
            $progressText.Text -ceq '0 / 4 완료' -and
            -not $resetBtn.IsEnabled -and [bool]$resetBtn.ToolTip -and
            $blockTexts -contains '체크리스트 › 서버 점검 › SRV-01 정기점검 체크리스트' -and
            $blockTexts -contains '원본 유지' -and
            @($cbs | Where-Object { $null -ne $_ }).Count -eq 4) "$($progressText.Text) / $($blockTexts -join ' | ')"

        # 2개 체크 → 2 / 4 완료 · 초기화 활성 · 폼 dirty 아님
        $cbs[0].IsChecked = $true
        $cbs[1].IsChecked = $true
        $dirtyAfterCheck = & $schModule { Test-WtScheduleFormDirty }
        Assert-WtTest '일정 체크박스 토글: 즉시 2 / 4 완료 · 초기화 활성 · 폼 dirty 미오염' (
            $progressText.Text -ceq '2 / 4 완료' -and $resetBtn.IsEnabled -and -not $dirtyAfterCheck)

        # 모두 체크 → 4 / 4 완료, 일정 자체는 자동 완료되지 않음!
        $cbs[2].IsChecked = $true
        $cbs[3].IsChecked = $true
        $doneEvents = Get-WtEventDone
        Assert-WtTest '전부 체크해도 일정 자체는 자동 완료되지 않음' (
            $progressText.Text -ceq '4 / 4 완료' -and -not $doneEvents.Contains("$($ev2.Id)@2026-12-21"))

        # 초기화 버튼 클릭 → 0 / 4 완료 · 모두 해제 · 초기화 비활성
        $resetBtn.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent))
        Assert-WtTest '초기화 버튼: 해당 회차 체크 모두 해제 · 0 / 4 완료 · 비활성 복귀' (
            $progressText.Text -ceq '0 / 4 완료' -and -not $resetBtn.IsEnabled -and
            @($cbs | Where-Object { $_.IsChecked }).Count -eq 0)

        # 다시 2개 체크 후 다음 회차(2027-01-18) 열기 → 0 / 4 완료로 자동 시작!
        $cbs[0].IsChecked = $true
        $cbs[1].IsChecked = $true
        & $schModule {
            param($id)
            $script:form = $null
            Set-WtScheduleDate ([datetime]::new(2027, 1, 18))
            $occ = @(Get-WtScheduleOccurrences (Get-WtScheduleData).Entries ([datetime]'2027-01-18') ([datetime]'2027-01-18') | Where-Object { $_.Entry.Id -ceq $id })[0]
            Show-WtScheduleForm -Kind event -Occurrence $occ
        } $ev2.Id
        $nextForm = & $schModule { $script:form }
        $nextProgress = @(Get-WtTestLogicalTree $nextForm.ChecklistBox | Where-Object { $_ -is [Windows.Controls.TextBlock] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistProgress' })[0]
        Assert-WtTest '다음 반복 회차(2027-01-18)는 자동으로 0 / 4 새 체크리스트로 시작' ($nextProgress.Text -ceq '0 / 4 완료') $nextProgress.Text

        # 목록 줄 끝 콤팩트 진행 배지 확인(12/21: ✓ 2/4, 1/18: ✓ 0/4)
        & $schModule { $script:form = $null; Set-WtScheduleDate ([datetime]::new(2026, 12, 21)); Show-WtScheduleDay }
        $decBadge = @(Get-WtTestLogicalTree (& $schModule { $script:detail }) | Where-Object {
                $_ -is [Windows.Controls.Border] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq "Schedule-RowChecklist-$($ev2.Id)@2026-12-21"
            })[0]
        & $schModule { $script:form = $null; Set-WtScheduleDate ([datetime]::new(2027, 1, 18)); Show-WtScheduleDay }
        $janBadge = @(Get-WtTestLogicalTree (& $schModule { $script:detail }) | Where-Object {
                $_ -is [Windows.Controls.Border] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq "Schedule-RowChecklist-$($ev2.Id)@2027-01-18"
            })[0]
        Assert-WtTest '일정 목록 줄 끝 콤팩트 진행 배지(✓ 2/4 · ✓ 0/4 · 툴팁)' (
            $null -ne $decBadge -and $decBadge.Child.Text -ceq '✓ 2/4' -and $decBadge.ToolTip -clike '*SRV-01 정기점검 체크리스트*2 / 4 완료*' -and
            $null -ne $janBadge -and $janBadge.Child.Text -ceq '✓ 0/4') "$($decBadge.Child.Text) | $($janBadge.Child.Text)"

        # 시각 없는 루틴 날짜별 체크 및 줄 끝 배지 확인
        & $schModule {
            param($rid)
            $script:form = $null
            Set-WtScheduleDate ([datetime]::new(2026, 12, 21))
            Show-WtScheduleForm -Kind routine -Id $rid
        } $rt.Id
        $rtControls = @(Get-WtTestLogicalTree (& $schModule { $script:form.ChecklistBox }))
        $rtProgress = @($rtControls | Where-Object { $_ -is [Windows.Controls.TextBlock] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistProgress' })[0]
        $rtCb0 = @($rtControls | Where-Object { $_ -is [Windows.Controls.CheckBox] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistItem-0' })[0]
        $rtCb0.IsChecked = $true
        $rt21Progress = $rtProgress.Text
        & $schModule {
            param($rid)
            $script:form = $null
            Set-WtScheduleDate ([datetime]::new(2026, 12, 22))
            Show-WtScheduleForm -Kind routine -Id $rid
        } $rt.Id
        $rt22Progress = (@(Get-WtTestLogicalTree (& $schModule { $script:form.ChecklistBox }) | Where-Object { $_ -is [Windows.Controls.TextBlock] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistProgress' })[0]).Text
        & $schModule { $script:form = $null; Set-WtScheduleDate ([datetime]::new(2026, 12, 21)); Show-WtScheduleDay }
        $rtRowBadge = @(Get-WtTestLogicalTree (& $schModule { $script:detail }) | Where-Object {
                $_ -is [Windows.Controls.Border] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -like "Schedule-RowChecklist-$($rt.Id)@*"
            })[0]
        Assert-WtTest '시각 없는 루틴 체크리스트: 12/21(1/2) · 12/22(0/2) 독립 및 루틴 줄 배지(✓ 1/2)' (
            $rt21Progress -ceq '1 / 2 완료' -and $rt22Progress -ceq '0 / 2 완료' -and
            $null -ne $rtRowBadge -and $rtRowBadge.Child.Text -ceq '✓ 1/2') "$rt21Progress / $rt22Progress / $($rtRowBadge.Child.Text)"

        # 표 보기에서 체크 토글 시 표 줄 콤팩트 배지 즉시 갱신 확인
        $hostRoot = [Windows.Controls.Border]::new()
        $hostRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $hostRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $hostRoot.Child = $view
        $hp = [Windows.Interop.HwndSourceParameters]::new('Schedule checklist test')
        $hp.WindowStyle = 0; $hp.Width = 1280; $hp.Height = 760
        $hwnd = [Windows.Interop.HwndSource]::new($hp)
        try {
            $hwnd.RootVisual = $hostRoot
            $hostRoot.Measure([Windows.Size]::new(1280, 760)); $hostRoot.Arrange([Windows.Rect]::new(0, 0, 1280, 760)); $hostRoot.UpdateLayout()
            & $schModule {
                param($id)
                $script:form = $null
                $script:month = [datetime]::new(2026, 12, 1)
                Set-WtScheduleViewMode 'table'
                $occ = @(Get-WtScheduleOccurrences (Get-WtScheduleData).Entries ([datetime]'2026-12-21') ([datetime]'2026-12-21') | Where-Object { $_.Entry.Id -ceq $id })[0]
                Show-WtScheduleForm -Kind event -Occurrence $occ
            } $ev2.Id
            $beforeTable = @(& $schModule { $script:tableItems } | Where-Object { $_.Key -ceq "$($ev2.Id)@2026-12-21" })[0].ChecklistText
            $tCb2 = @(Get-WtTestLogicalTree (& $schModule { $script:form.ChecklistBox }) | Where-Object { $_ -is [Windows.Controls.CheckBox] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq 'Schedule-ChecklistItem-2' })[0]
            $tCb2.IsChecked = $true
            $afterTable = @(& $schModule { $script:tableItems } | Where-Object { $_.Key -ceq "$($ev2.Id)@2026-12-21" })[0].ChecklistText
            Assert-WtTest '표 보기에서 체크 토글 시 표 목록 줄 배지 즉시 갱신(✓ 2/4 → ✓ 3/4)' (
                $beforeTable -ceq '✓ 2/4' -and $afterTable -ceq '✓ 3/4') "$beforeTable -> $afterTable"

            # 폭 288 사이드바: 머리줄(체크리스트 · 진행 배지 · 초기화)과 출처 상자(원본 유지 · 원본 열기)가 잘리거나 겹치지 않는다(글자 크게 · 가장 긴 숫자 포함)
            $fit = foreach ($scale in 'm', 'l') {
                Set-WtSetting 'ui.fontScale' $scale
                foreach ($count in '0 / 4 완료', '50 / 50 완료') {
                    $block = & $schModule { $script:form.ChecklistBox.Children[0] }
                    $all = @(Get-WtTestLogicalTree $block)
                    $by = { param($id) @($all | Where-Object { $_ -is [Windows.FrameworkElement] -and [Windows.Automation.AutomationProperties]::GetAutomationId($_) -ceq $id })[0] }
                    $progress = & $by 'Schedule-ChecklistProgress'; $progress.Text = $count
                    $reset = & $by 'Schedule-ChecklistReset'; $open = & $by 'Schedule-ChecklistOpen'
                    $title = @($all | Where-Object { $_ -is [Windows.Controls.TextBlock] -and $_.Text -ceq '체크리스트' })[0]; $keep = @($all | Where-Object { $_ -is [Windows.Controls.TextBlock] -and $_.Text -ceq '원본 유지' })[0]
                    $hostRoot.Measure([Windows.Size]::new(1280, 760)); $hostRoot.Arrange([Windows.Rect]::new(0, 0, 1280, 760)); $hostRoot.UpdateLayout()
                    $edge = { param($e) $e.TransformToAncestor($block).TransformBounds([Windows.Rect]::new(0, 0, $e.ActualWidth, $e.ActualHeight)) }
                    $t = & $edge $title; $b = & $edge $progress.Parent; $r = & $edge $reset; $k = & $edge $keep; $o = & $edge $open
                    # DesiredSize에는 바깥 여백이 들어 있어 글자(여백 없음)로 견준다
                    $whole = @($title, $progress, $keep | Where-Object { $_.ActualWidth -lt $_.DesiredSize.Width - 0.01 }).Count -eq 0
                    [pscustomobject]@{ Ok = $whole -and $block.ActualWidth -le 256 -and $t.Right -le $b.Left -and $b.Right -le $r.Left -and $r.Right -le $block.ActualWidth - 8 -and
                            $k.Right -le $o.Left -and $o.Right -le $block.ActualWidth - 8; Text = "$scale $count 블록 $($block.ActualWidth): 제목~$([Math]::Round($t.Right,1)) 배지 $([Math]::Round($b.Left,1))~$([Math]::Round($b.Right,1)) 초기화 $([Math]::Round($r.Left,1))~$([Math]::Round($r.Right,1)) 원본 $([Math]::Round($k.Right,1))/$([Math]::Round($o.Left,1))~$([Math]::Round($o.Right,1))" }
                }
            }
            Set-WtSetting 'ui.fontScale' 'm'
            Assert-WtTest '체크리스트 블록 288 사이드바: 진행 배지 · 초기화 · 원본 열기가 보통 · 크게에서 잘리거나 겹치지 않음' (-not @($fit | Where-Object { -not $_.Ok }).Count) (($fit | ForEach-Object Text) -join ' / ')
        } finally {
            $hwnd.RootVisual = $null; $hwnd.Dispose()
        }

        # 원본 메모 불변 검증!
        Wait-WtTestWrites
        $origMemoBodyAfter = (@(Get-WtMemoItems) | Where-Object id -CEQ $mCheckPriority.id)[0].body
        Assert-WtTest '원본 메모(- [ ])는 일정·루틴 체크/초기화 전후 한 글자도 바뀌지 않는다' ($origMemoBodyBefore -ceq $origMemoBodyAfter)
    } else {
        Write-Host 'SKIP 일정 체크리스트 화면 검사 (Windows STA에서만)'
    }

    Write-Host 'ALL PASS 일정·루틴 반복 재활용 체크리스트'
} finally {
    Wait-WtTestWrites
    foreach ($m in @($memoLoaded)) { if ($m) { Remove-Module $m -Force -ErrorAction Ignore } }
    & (Get-Module Addons) {
        for ($i = $script:addons.Count - 1; $i -ge 0; $i--) {
            if ($script:addons[$i].Id -ceq 'memo') { $script:addons.RemoveAt($i) }
        }
    }
    foreach ($t in @($tests)) { Remove-WtTestData $t }
}
