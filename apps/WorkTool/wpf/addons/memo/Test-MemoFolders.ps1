<#
.SYNOPSIS
    메모 계층 폴더 트리(A안: 옵시디언식 통합 폴더 트리)의 데이터 모델과 화면 동작을 임시 데이터로 검사한다.

.DESCRIPTION
    1부(데이터, OS 무관): parentId schema 1 하위 호환, Add/Rename/Move/Remove(안전 삭제 승격),
    Save-WtMemoFolders 순환·자기부모·없는 부모 차단, Get-WtMemoFolderPath / Descendants 순환 방어,
    Find-WtMemo의 folder: 하위 포함 및 슬래시 경로(업무/정기점검) 검색을 검사한다.
    2부(화면, Windows STA 숨김 HwndSource): 가상화 단일 ListBox 트리 렌더링, 머리 새 폴더 단추,
    모드 전환(폴더/전체/고정/보관) + 검색 시 평면 전환·해제 복귀, 펼치기/접기 및 키보드(→/←/Enter/F2),
    선택 폴더 기준 새 메모 생성, 우클릭 메뉴 · 확인창 안전 삭제, 드래그 앤 드롭 이동,
    편집기 폴더 경로 배지(Memo-FolderCrumb) 1클릭 이동, 3,000건 트리 빌드 성능을 검사한다.
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoFolders.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'MemoData.psm1') -Force -DisableNameChecking

$test = New-WtTestData 'memo-folders'
$hostSource = $null

try {
    # ============================================================================================
    # 1부. 데이터 모델 (MemoData.psm1)
    # ============================================================================================

    $defaults = @(Get-WtMemoFolders)
    Assert-WtTest '기본 폴더 4개(work·procedure·incident·personal) schema 1 하위 호환 유지' (
        $defaults.Count -eq 4 -and (($defaults.id) -join ',') -ceq 'work,procedure,incident,personal')
    Assert-WtTest 'Get-WtMemoFolderPath: 기본 루트 폴더 경로' (
        (@(Get-WtMemoFolderPath -Folders $defaults -FolderId 'work') -join '/') -ceq '업무' -and
        @(Get-WtMemoFolderPath -Folders $defaults -FolderId '').Count -eq 0 -and
        @(Get-WtMemoFolderPath -Folders $defaults -FolderId 'missing-id').Count -eq 0)
    $defaultDesc = Get-WtMemoFolderDescendants -Folders $defaults -FolderId 'work'
    Assert-WtTest 'Get-WtMemoFolderDescendants: 말단 폴더는 자기 자신만 HashSet으로 돌려준다' (
        $defaultDesc -is [System.Collections.Generic.HashSet[string]] -and $defaultDesc.Count -eq 1 -and $defaultDesc.Contains('work'))

    # 빈 이름 / 없는 부모 거부
    $badNameErr = ''
    try { [void](Add-WtMemoFolder -Name '   ') } catch { $badNameErr = $_.Exception.Message }
    Assert-WtTest 'Add-WtMemoFolder: 공백 이름 거부' ($badNameErr -ne '')
    $badParentErr = ''
    try { [void](Add-WtMemoFolder -Name '고아' -ParentId 'no-such-parent') } catch { $badParentErr = $_.Exception.Message }
    Assert-WtTest 'Add-WtMemoFolder: 없는 parentId 거부' ($badParentErr -ne '')

    # 계층 폴더 생성: 업무 -> 정기점검 -> 월간, 업무 -> 공통, 개인 -> 공통
    $hAdd = Add-WtMemoFolder -Name '정기점검' -ParentId 'work'
    $fCheck = $hAdd.Folder
    $hAdd = Add-WtMemoFolder -Name '월간' -ParentId $fCheck.id -Store $hAdd
    $fMonthly = $hAdd.Folder
    $hAdd = Add-WtMemoFolder -Name '공통' -ParentId 'work' -Store $hAdd
    $fWorkCommon = $hAdd.Folder
    $hAdd = Add-WtMemoFolder -Name '공통' -ParentId 'personal' -Store $hAdd
    $fPersonalCommon = $hAdd.Folder
    $hAdd = Add-WtMemoFolder -Name '임시루트' -Store $hAdd
    $fTempRoot = $hAdd.Folder
    Wait-WtTestWrites

    $rawJson = Get-Content (Join-Path $test.Data 'memo.json') -Raw -Encoding utf8 | ConvertFrom-Json -Depth 20
    $folders = @(Get-WtMemoFolders)
    Assert-WtTest 'Add-WtMemoFolder: schema 1 유지 · parentId 저장 · 형제 끝 order 자동 부여' (
        $rawJson.schema -eq 1 -and $fCheck.parentId -ceq 'work' -and $fMonthly.parentId -ceq $fCheck.id -and
        [int]$fWorkCommon.order -gt [int]$fCheck.order -and [int]$fTempRoot.order -gt 40 -and
        $null -eq $fTempRoot.PSObject.Properties['parentId'])

    Assert-WtTest 'Get-WtMemoFolderPath: 3단계 계층 경로 반환' (
        (@(Get-WtMemoFolderPath -Folders $folders -FolderId $fMonthly.id) -join '/') -ceq '업무/정기점검/월간' -and
        (@(Get-WtMemoFolderPath -Folders $folders -FolderId $fPersonalCommon.id) -join '/') -ceq '개인/공통')
    $workDesc = Get-WtMemoFolderDescendants -Folders $folders -FolderId 'work'
    Assert-WtTest 'Get-WtMemoFolderDescendants: 자기 자신 + 모든 하위 폴더 id 포함' (
        $workDesc.Count -eq 4 -and $workDesc.Contains('work') -and $workDesc.Contains($fCheck.id) -and
        $workDesc.Contains($fMonthly.id) -and $workDesc.Contains($fWorkCommon.id) -and -not $workDesc.Contains($fPersonalCommon.id))

    # 순환 방어 (손상된 데이터 입력에도 무한 루프 없음)
    $cyclicFolders = @(
        [pscustomobject]@{ id = 'c1'; name = 'C1'; parentId = 'c2'; order = 10 },
        [pscustomobject]@{ id = 'c2'; name = 'C2'; parentId = 'c1'; order = 20 }
    )
    $cycPath = @(Get-WtMemoFolderPath -Folders $cyclicFolders -FolderId 'c1')
    $cycDesc = Get-WtMemoFolderDescendants -Folders $cyclicFolders -FolderId 'c1'
    Assert-WtTest 'Path · Descendants: 손상된 순환 참조에서도 무한 루프 없이 방어' (
        $cycPath.Count -le 2 -and $cycDesc.Count -eq 2 -and $cycDesc.Contains('c1') -and $cycDesc.Contains('c2'))

    # Rename-WtMemoFolder
    $hRen = Rename-WtMemoFolder -Id $fTempRoot.id -Name '임시루트2'
    $renFolder = @(Get-WtMemoFolders -Store $hRen | Where-Object { [string]$_.id -ceq $fTempRoot.id })[0]
    $badRen = ''
    try { [void](Rename-WtMemoFolder -Id $fTempRoot.id -Name '  ' -Store $hRen) } catch { $badRen = $_.Exception.Message }
    $missRen = ''
    try { [void](Rename-WtMemoFolder -Id 'none' -Name 'X' -Store $hRen) } catch { $missRen = $_.Exception.Message }
    Assert-WtTest 'Rename-WtMemoFolder: id 유지 · 이름 변경 · 빈 이름/없는 id 거부' (
        $renFolder.name -ceq '임시루트2' -and $badRen -ne '' -and $missRen -ne '')

    # Move-WtMemoFolder: 순환/자기부모/없는 부모 차단 + 정상 이동/순서 변경
    $selfMoveErr = ''
    try { [void](Move-WtMemoFolder -Id $fCheck.id -ParentId $fCheck.id -Store $hRen) } catch { $selfMoveErr = $_.Exception.Message }
    $cycMoveErr = ''
    try { [void](Move-WtMemoFolder -Id 'work' -ParentId $fMonthly.id -Store $hRen) } catch { $cycMoveErr = $_.Exception.Message }
    $missMoveErr = ''
    try { [void](Move-WtMemoFolder -Id $fCheck.id -ParentId 'missing' -Store $hRen) } catch { $missMoveErr = $_.Exception.Message }
    Assert-WtTest 'Move-WtMemoFolder: 자기 자신 · 하위 순환 · 없는 부모 차단' (
        $selfMoveErr -ne '' -and $cycMoveErr -ne '' -and $missMoveErr -ne '')

    $hMoved = Move-WtMemoFolder -Id $fWorkCommon.id -ParentId 'work' -Order 0 -Store $hRen
    $workKids = @(Get-WtMemoFolders -Store $hMoved | Where-Object { [string]$_.parentId -ceq 'work' } | Sort-Object { [int]$_.order })
    Assert-WtTest 'Move-WtMemoFolder: 형제 순서 재정렬' (
        $workKids.Count -eq 2 -and [string]$workKids[0].id -ceq $fWorkCommon.id -and [string]$workKids[1].id -ceq $fCheck.id)

    $hMoved = Move-WtMemoFolder -Id $fTempRoot.id -ParentId $fCheck.id -Store $hMoved
    $movedTemp = @(Get-WtMemoFolders -Store $hMoved | Where-Object { [string]$_.id -ceq $fTempRoot.id })[0]
    $hMoved = Move-WtMemoFolder -Id $fTempRoot.id -ParentId '' -Store $hMoved
    $backTemp = @(Get-WtMemoFolders -Store $hMoved | Where-Object { [string]$_.id -ceq $fTempRoot.id })[0]
    Assert-WtTest 'Move-WtMemoFolder: 하위 폴더로 이동 후 루트로 복귀' (
        [string]$movedTemp.parentId -ceq $fCheck.id -and -not [string]$backTemp.parentId)

    # Save-WtMemoFolders 검증 (자기부모 · 순환 · 없는 부모 차단)
    $saveSelfErr = ''
    try { [void](Save-WtMemoFolders -Folders @([pscustomobject]@{ id = 'a'; name = 'A'; parentId = 'a'; order = 10 }) -Store $hMoved) } catch { $saveSelfErr = $_.Exception.Message }
    $saveCycErr = ''
    try {
        [void](Save-WtMemoFolders -Folders @(
            [pscustomobject]@{ id = 'a'; name = 'A'; parentId = 'b'; order = 10 },
            [pscustomobject]@{ id = 'b'; name = 'B'; parentId = 'a'; order = 20 }
        ) -Store $hMoved)
    } catch { $saveCycErr = $_.Exception.Message }
    $saveMissErr = ''
    try { [void](Save-WtMemoFolders -Folders @([pscustomobject]@{ id = 'a'; name = 'A'; parentId = 'ghost'; order = 10 }) -Store $hMoved) } catch { $saveMissErr = $_.Exception.Message }
    Assert-WtTest 'Save-WtMemoFolders: 자기부모 · 순환 참조 · 없는 parentId 거부' (
        $saveSelfErr -ne '' -and $saveCycErr -ne '' -and $saveMissErr -ne '')

    # Find-WtMemo folder: 하위 포함 + 슬래시 경로 검색
    $mRootWork = [pscustomobject]@{ id = 'm-root-work'; title = '업무 루트'; body = 'root work'; folder = 'work'; updated = '2026-12-20T10:00:00+09:00' }
    $mCheck = [pscustomobject]@{ id = 'm-check'; title = '정기점검 본문'; body = 'check memo'; folder = $fCheck.id; updated = '2026-12-20T11:00:00+09:00' }
    $mMonthly = [pscustomobject]@{ id = 'm-monthly'; title = '월간 점검표'; body = 'monthly memo'; folder = $fMonthly.id; updated = '2026-12-20T12:00:00+09:00' }
    $mWorkCom = [pscustomobject]@{ id = 'm-work-com'; title = '업무 공통'; body = 'wc'; folder = $fWorkCommon.id; updated = '2026-12-20T13:00:00+09:00' }
    $mPerCom = [pscustomobject]@{ id = 'm-per-com'; title = '개인 공통'; body = 'pc'; folder = $fPersonalCommon.id; updated = '2026-12-20T14:00:00+09:00' }
    $mUnfiled = [pscustomobject]@{ id = 'm-unfiled'; title = '미분류 메모'; body = 'none'; updated = '2026-12-20T15:00:00+09:00' }
    $hSeed = Save-WtMemoDataItems -Items @($mRootWork, $mCheck, $mMonthly, $mWorkCom, $mPerCom, $mUnfiled) -Store $hMoved
    Wait-WtTestWrites

    $curFolders = @(Get-WtMemoFolders -Store $hSeed)
    $seedMemos = Get-WtMemoLiveItems $hSeed.Items
    $idx = New-WtMemoIndex -Memos $seedMemos -Folders $curFolders
    $qWorkId = Find-WtMemo -Index $idx -Query 'folder:work' -SkipBacklinks
    $qWorkName = Find-WtMemo -Index $idx -Query 'folder:업무' -SkipBacklinks
    $qSlashMid = Find-WtMemo -Index $idx -Query 'folder:업무/정기점검' -SkipBacklinks
    $qSlashLeaf = Find-WtMemo -Index $idx -Query 'folder:업무/정기점검/월간' -SkipBacklinks
    $qSameWork = Find-WtMemo -Index $idx -Query 'folder:업무/공통' -SkipBacklinks
    $qSamePer = Find-WtMemo -Index $idx -Query 'folder:개인/공통' -SkipBacklinks
    $qNegSlash = Find-WtMemo -Index $idx -Query 'folder:업무 -folder:업무/정기점검' -SkipBacklinks

    $idsOf = { param($res) (@($res.Items.Id | Sort-Object) -join ',') }
    Assert-WtTest 'Find-WtMemo folder: id·이름은 하위 폴더 메모까지 모두 포함' (
        (& $idsOf $qWorkId) -ceq 'm-check,m-monthly,m-root-work,m-work-com' -and
        (& $idsOf $qWorkName) -ceq 'm-check,m-monthly,m-root-work,m-work-com') "id=$(& $idsOf $qWorkId) name=$(& $idsOf $qWorkName) folders=$($curFolders.Count) items=$(@(Get-WtMemoLiveItems $hSeed.Items).Count)"
    Assert-WtTest 'Find-WtMemo folder: 슬래시 경로(업무/정기점검)는 해당+하위만 일치' (
        (& $idsOf $qSlashMid) -ceq 'm-check,m-monthly' -and
        (& $idsOf $qSlashLeaf) -ceq 'm-monthly')
    Assert-WtTest 'Find-WtMemo folder: 같은 이름 하위 폴더를 슬래시 경로로 정확히 구분' (
        (& $idsOf $qSameWork) -ceq 'm-work-com' -and (& $idsOf $qSamePer) -ceq 'm-per-com' -and
        (& $idsOf $qNegSlash) -ceq 'm-root-work,m-work-com')

    # Remove-WtMemoFolder 안전 삭제: 중간 폴더 삭제 → 직계 하위 폴더·메모 모두 상위(work)로 승격, 메모 0건 삭제
    $beforeCount = (Get-WtMemoLiveItems $hSeed.Items).Count
    $hDelMid = Remove-WtMemoFolder -Id $fCheck.id -Store $hSeed
    $afterMidFolders = @(Get-WtMemoFolders -Store $hDelMid)
    $afterMidMemos = Get-WtMemoLiveItems $hDelMid.Items
    $monthlyAfterMid = @($afterMidFolders | Where-Object { [string]$_.id -ceq $fMonthly.id })[0]
    $mCheckAfterMid = @($afterMidMemos | Where-Object { [string]$_.id -ceq 'm-check' })[0]
    $mMonthlyAfterMid = @($afterMidMemos | Where-Object { [string]$_.id -ceq 'm-monthly' })[0]
    Assert-WtTest 'Remove-WtMemoFolder 안전 삭제(중간 폴더): 직계 하위 폴더·메모가 상위(work)로 승격되고 메모는 삭제되지 않음' (
        $afterMidMemos.Count -eq $beforeCount -and
        -not @($afterMidFolders | Where-Object { [string]$_.id -ceq $fCheck.id }).Count -and
        [string]$monthlyAfterMid.parentId -ceq 'work' -and
        [string]$mCheckAfterMid.folder -ceq 'work' -and
        [string]$mMonthlyAfterMid.folder -ceq $fMonthly.id)

    # Remove-WtMemoFolder 안전 삭제: 루트 폴더(work) 삭제 → 직계 하위 폴더는 루트($null), 직계 메모는 미분류($null)
    $hDelRoot = Remove-WtMemoFolder -Id 'work' -Store $hDelMid
    $afterRootFolders = @(Get-WtMemoFolders -Store $hDelRoot)
    $afterRootMemos = Get-WtMemoLiveItems $hDelRoot.Items
    $monthlyAfterRoot = @($afterRootFolders | Where-Object { [string]$_.id -ceq $fMonthly.id })[0]
    $mRootWorkAfter = @($afterRootMemos | Where-Object { [string]$_.id -ceq 'm-root-work' })[0]
    $mCheckAfterRoot = @($afterRootMemos | Where-Object { [string]$_.id -ceq 'm-check' })[0]
    Assert-WtTest 'Remove-WtMemoFolder 안전 삭제(루트 폴더): 하위 폴더는 루트로, 직계 메모는 미분류($null)로 승격' (
        $afterRootMemos.Count -eq $beforeCount -and
        -not [string]$monthlyAfterRoot.parentId -and
        -not [string]$mRootWorkAfter.folder -and
        -not [string]$mCheckAfterRoot.folder)

    # Save-WtMemoFolders 직접 호출 하위 호환 (삭제된 폴더의 메모 → $null)
    $keepOnlyPersonal = @($afterRootFolders | Where-Object { [string]$_.id -ne $fPersonalCommon.id })
    $hLegacySave = Save-WtMemoFolders -Folders $keepOnlyPersonal -Store $hDelRoot
    $mPerAfterLegacy = @((Get-WtMemoLiveItems $hLegacySave.Items) | Where-Object { [string]$_.id -ceq 'm-per-com' })[0]
    Assert-WtTest 'Save-WtMemoFolders 직접 호출: 빠진 폴더의 메모는 null로 정리(하위 호환)' (-not [string]$mPerAfterLegacy.folder)

    # ============================================================================================
    # 2부. 화면 UI (Memo.psm1, Windows STA 숨김 HwndSource)
    # ============================================================================================
    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 메모 폴더 트리 화면 검사 (Windows STA에서만)'; return }

    Import-Module (Join-Path $PSScriptRoot 'MemoEditor.psm1') -Force -DisableNameChecking
    Import-Module (Join-Path $PSScriptRoot 'Memo.psm1') -Force -DisableNameChecking
    $memoModule = Get-Module Memo

    $global:wtFolderUiProbe = @{
        NameAnswers = [System.Collections.Generic.Queue[object]]::new()
        ConfirmAnswers = [System.Collections.Generic.Queue[bool]]::new()
        ConfirmPrompts = [System.Collections.Generic.List[string]]::new()
        Errors = [System.Collections.Generic.List[string]]::new()
    }
    & $memoModule {
        function script:Show-WtError { param($ErrorRecord, [string]$Where) $global:wtFolderUiProbe.Errors.Add("$Where|$ErrorRecord") }
        function script:Show-WtMessage { param([string]$Text) $global:wtFolderUiProbe.Errors.Add("msg|$Text") }
        function script:Read-WtName {
            param([string]$Title, [string]$Prompt, [string]$Default, [string]$Accept)
            if ($global:wtFolderUiProbe.NameAnswers.Count) { return $global:wtFolderUiProbe.NameAnswers.Dequeue() }
            $null
        }
        function script:Show-WtConfirm {
            param([string]$Title, [string]$Prompt, [string]$Accept, [string]$Cancel, [switch]$Danger)
            $global:wtFolderUiProbe.ConfirmPrompts.Add("$Title|$Prompt")
            if ($global:wtFolderUiProbe.ConfirmAnswers.Count) { return $global:wtFolderUiProbe.ConfirmAnswers.Dequeue() }
            $false
        }
    }

    # UI 검사용 깨끗한 데이터 재구성
    $uiTest = New-WtTestData 'memo-folders-ui'
    try {
        Set-WtAppRoot $uiTest.App; Initialize-WtSettings
        $hUi = Add-WtMemoFolder -Name '정기점검' -ParentId 'work'
        $uiCheck = $hUi.Folder
        $hUi = Add-WtMemoFolder -Name '월간' -ParentId $uiCheck.id -Store $hUi
        $uiMonthly = $hUi.Folder
        $hUi = Add-WtMemoFolder -Name '빈폴더' -ParentId 'personal' -Store $hUi
        $uiEmpty = $hUi.Folder

        $u1 = [pscustomobject]@{ id = 'u1'; title = '업무 개요'; body = 'alpha overview'; folder = 'work'; pinned = $true; pinOrder = 1; updated = '2026-12-20T09:00:00+09:00' }
        $u2 = [pscustomobject]@{ id = 'u2'; title = '정기점검 체크'; body = 'beta check'; folder = $uiCheck.id; updated = '2026-12-20T10:00:00+09:00' }
        $u3 = [pscustomobject]@{ id = 'u3'; title = '12월 월간 점검'; body = 'gamma monthly'; folder = $uiMonthly.id; updated = '2026-12-20T11:00:00+09:00' }
        $u4 = [pscustomobject]@{ id = 'u4'; title = '미분류 메모'; body = 'delta unfiled'; updated = '2026-12-20T12:00:00+09:00' }
        $u5 = [pscustomobject]@{ id = 'u5'; title = '모르는 폴더 메모'; body = 'epsilon unknown'; folder = 'ghost-folder'; updated = '2026-12-20T12:30:00+09:00' }
        $u6 = [pscustomobject]@{ id = 'u6'; title = '보관된 메모'; body = 'archived body'; folder = 'work'; archived = $true; updated = '2026-12-20T08:00:00+09:00' }
        [void](Save-WtMemoDataItems -Items @($u1, $u2, $u3, $u4, $u5, $u6) -Store $hUi)
        Wait-WtTestWrites

        $view = & $memoModule {
            $script:memoStore = $null; $script:preparedMemo = $null; $script:ui = $null; $script:panes = @()
            $script:restored = $false; $script:viewStamp = ''
            $script:expandedFolders = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $script:selectedFolderId = ''; $script:listMode = 'folder'
            New-WtMemoView
        }
        $hostRoot = [System.Windows.Controls.Border]::new()
        $hostRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
        $hostRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        $hostRoot.Child = $view
        $hp = [System.Windows.Interop.HwndSourceParameters]::new('Memo folders UI test')
        $hp.WindowStyle = 0; $hp.Width = 1280; $hp.Height = 760
        $hostSource = [System.Windows.Interop.HwndSource]::new($hp)
        $hostSource.RootVisual = $hostRoot
        $flush = {
            $hostRoot.Measure([System.Windows.Size]::new(1280, 760))
            $hostRoot.Arrange([System.Windows.Rect]::new(0, 0, 1280, 760))
            $hostRoot.UpdateLayout()
            [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
        }
        & $memoModule { Update-WtMemoView }
        & $flush

        # 기본 모드 · 헤더 버튼 · 모드 탭 · ViewPick · 가상화 확인
        $uiSnap = & $memoModule {
            [pscustomobject]@{
                ListMode = $script:listMode
                IsTree = Test-WtMemoTreeMode
                NewFolderId = [System.Windows.Automation.AutomationProperties]::GetAutomationId($script:ui.NewFolder)
                NewFolderTip = [string]$script:ui.NewFolder.ToolTip
                NewFolderGlyph = [int][char]([string]$script:ui.NewFolder.Content.Text)[0]
                ModeIds = (@('folder', 'all', 'pinned', 'archived') | ForEach-Object { [System.Windows.Automation.AutomationProperties]::GetAutomationId($script:ui.ListModes[$_]) }) -join ','
                HasViewPick = $null -ne $script:ui.ViewPick
                IsVirtualizing = [System.Windows.Controls.VirtualizingPanel]::GetIsVirtualizing($script:ui.List)
                Rows = @($script:listRows)
            }
        }
        Assert-WtTest '기본 모드 folder · 새 폴더 버튼(0xE8F4) · 4개 분할 모드 탭 · ViewPick · 가상화 유지' (
            $uiSnap.ListMode -ceq 'folder' -and $uiSnap.IsTree -and
            $uiSnap.NewFolderId -ceq 'Memo-NewFolder' -and $uiSnap.NewFolderTip -ceq '새 폴더' -and $uiSnap.NewFolderGlyph -eq 0xE8F4 -and
            $uiSnap.ModeIds -ceq 'Memo-ModeFolder,Memo-ModeAll,Memo-ModePinned,Memo-ModeArchived' -and
            $uiSnap.HasViewPick -and $uiSnap.IsVirtualizing) "mode=$($uiSnap.ListMode) tree=$($uiSnap.IsTree) glyph=$( '{0:X4}' -f $uiSnap.NewFolderGlyph ) ids=$($uiSnap.ModeIds)"

        # 트리 행 구조: 초기 열린 메모(u5, 모르는 폴더)로 미분류 자동 펼침 · work 하위 포함 3건(보관 u6 제외) · 펼치면 depth 1 (14px)
        $workRow = @($uiSnap.Rows | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq 'work' })[0]
        $unfiledRow = @($uiSnap.Rows | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq '__unfiled__' })[0]
        $u5Row = @($uiSnap.Rows | Where-Object { $_.RowKind -ceq 'memo' -and $_.Id -ceq 'u5' })[0]
        $afterExpandWork = & $memoModule {
            Toggle-WtMemoFolderExpanded 'work'
            @($script:listRows)
        }
        $checkRow = @($afterExpandWork | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq $uiCheck.id })[0]
        $u1Row = @($afterExpandWork | Where-Object { $_.RowKind -ceq 'memo' -and $_.Id -ceq 'u1' })[0]
        Assert-WtTest '트리 행: 하위 포함 개수 · 미분류(없음+모르는 폴더) · 깊이별 14px 들여쓰기 · 펼치기/자동 펼침' (
            $null -ne $workRow -and $workRow.Count -eq 3 -and -not $workRow.IsExpanded -and
            $null -ne $unfiledRow -and $unfiledRow.IsUnfiled -and $unfiledRow.Count -eq 2 -and $unfiledRow.IsExpanded -and
            $null -ne $u5Row -and $u5Row.Depth -eq 1 -and $u5Row.Indent.Left -eq 14 -and $u5Row.DocIconShown -ceq 'Visible' -and
            $null -ne $checkRow -and $checkRow.Depth -eq 1 -and $checkRow.Indent.Left -eq 14 -and $checkRow.Count -eq 2 -and
            $null -ne $u1Row -and $u1Row.Depth -eq 1 -and $u1Row.Indent.Left -eq 14 -and $u1Row.DocIconShown -ceq 'Visible') "work=$($workRow.Count)/$($workRow.IsExpanded) unfiled=$($unfiledRow.Count)/$($unfiledRow.IsExpanded) u5=$($null -ne $u5Row) check=$($null -ne $checkRow) u1=$($null -ne $u1Row)"

        # 중첩 메모(u3, 월간) 열면 상위 폴더(work, 정기점검, 월간) 자동 펼침 + 편집기 경로 배지 갱신
        & $memoModule { param($id) [void](Open-WtMemo $id) } 'u3'
        & $flush
        $nestedSnap = & $memoModule {
            param($checkId, $monthId)
            $crumb = $script:panes[0].FolderCrumb
            [pscustomobject]@{
                CrumbId = [System.Windows.Automation.AutomationProperties]::GetAutomationId($crumb)
                CrumbText = [string]$script:panes[0].FolderCrumbText.Text
                ExpandedHasAll = $script:expandedFolders.Contains('work') -and $script:expandedFolders.Contains($checkId) -and $script:expandedFolders.Contains($monthId)
                U3Row = @($script:listRows | Where-Object { $_.RowKind -ceq 'memo' -and $_.Id -ceq 'u3' })[0]
                SavedExpanded = @(Get-WtSetting 'memo.expandedFolders')
            }
        } $uiCheck.id $uiMonthly.id
        Assert-WtTest '중첩 메모 열기: 상위 폴더 자동 펼침 · depth 3(42px) · 편집기 경로 배지(업무 › 정기점검 › 월간) · 펼침 설정 기억' (
            $nestedSnap.CrumbId -ceq 'Memo-FolderCrumb' -and
            $nestedSnap.CrumbText -ceq "업무 $([char]0x203A) 정기점검 $([char]0x203A) 월간" -and
            $nestedSnap.ExpandedHasAll -and
            $null -ne $nestedSnap.U3Row -and $nestedSnap.U3Row.Depth -eq 3 -and $nestedSnap.U3Row.Indent.Left -eq 42 -and
            $nestedSnap.SavedExpanded -contains 'work') "crumb=$($nestedSnap.CrumbText) exp=$($nestedSnap.ExpandedHasAll) u3=$($nestedSnap.U3Row.Depth)/$($nestedSnap.U3Row.Indent.Left) saved=$($nestedSnap.SavedExpanded -join ',')"

        # 키보드 조작: ← 접기, → 펼치기, Enter 토글, F2 이름 바꾸기
        $global:wtFolderUiProbe.NameAnswers.Enqueue('월간점검')
        $keySnap = & $memoModule {
            param($monthId)
            $sendListKey = {
                param([System.Windows.Input.Key]$k)
                $ev = [pscustomobject]@{ Key = $k; Handled = $false }
                Invoke-WtMemoListKey $script:ui.List $ev
                $ev.Handled
            }
            $row = @($script:listRows | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq $monthId })[0]
            $script:listUpdating = $true; $script:ui.List.SelectedItem = $row; $script:listUpdating = $false
            [void](& $sendListKey ([System.Windows.Input.Key]::Left))
            $afterLeft = $script:expandedFolders.Contains($monthId)
            [void](& $sendListKey ([System.Windows.Input.Key]::Right))
            $afterRight = $script:expandedFolders.Contains($monthId)
            [void](& $sendListKey ([System.Windows.Input.Key]::Return))
            $afterEnter = $script:expandedFolders.Contains($monthId)
            [void](& $sendListKey ([System.Windows.Input.Key]::F2))
            [pscustomobject]@{
                AfterLeft = $afterLeft; AfterRight = $afterRight; AfterEnter = $afterEnter
                CrumbAfterF2 = [string]$script:panes[0].FolderCrumbText.Text
            }
        } $uiMonthly.id
        Assert-WtTest '폴더 키보드 조작: ← 접기 · → 펼치기 · Enter 토글 · F2 이름 바꾸기 및 배지 즉시 갱신' (
            -not $keySnap.AfterLeft -and $keySnap.AfterRight -and -not $keySnap.AfterEnter -and
            $keySnap.CrumbAfterF2 -ceq "업무 $([char]0x203A) 정기점검 $([char]0x203A) 월간점검") "L=$($keySnap.AfterLeft) R=$($keySnap.AfterRight) E=$($keySnap.AfterEnter) crumb=$($keySnap.CrumbAfterF2)"

        # 선택 폴더 기준 새 메모 생성 (폴더 선택 시 해당 폴더, 미분류 선택 시 $null, 선택 폴더 없을 때 열린 메모의 폴더)
        $createdInCheck = & $memoModule {
            param($checkId)
            $script:selectedFolderId = $checkId
            [void](Add-WtMemo)
            $cur = Get-WtMemoById $script:panes[0].Current.Id
            [pscustomobject]@{ Id = [string]$script:panes[0].Current.Id; Folder = [string]$cur.folder; Crumb = [string]$script:panes[0].FolderCrumbText.Text }
        } $uiCheck.id
        $createdUnfiled = & $memoModule {
            $script:selectedFolderId = '__unfiled__'
            [void](Add-WtMemo)
            $cur = Get-WtMemoById $script:panes[0].Current.Id
            [pscustomobject]@{ Id = [string]$script:panes[0].Current.Id; Folder = [string]$cur.folder; Crumb = [string]$script:panes[0].FolderCrumbText.Text }
        }
        $createdFromOpen = & $memoModule {
            [void](Open-WtMemo 'u3')
            $script:selectedFolderId = ''
            [void](Add-WtMemo)
            $cur = Get-WtMemoById $script:panes[0].Current.Id
            [pscustomobject]@{ Id = [string]$script:panes[0].Current.Id; Folder = [string]$cur.folder; Crumb = [string]$script:panes[0].FolderCrumbText.Text }
        }
        Assert-WtTest 'Add-WtMemo: 선택 폴더 · 미분류 · 열린 메모의 폴더 기준 새 메모 생성' (
            $createdInCheck.Folder -ceq $uiCheck.id -and $createdInCheck.Crumb -ceq "업무 $([char]0x203A) 정기점검" -and
            $createdUnfiled.Folder -ceq '' -and $createdUnfiled.Crumb -ceq '미분류' -and
            $createdFromOpen.Folder -ceq $uiMonthly.id -and $createdFromOpen.Crumb -ceq "업무 $([char]0x203A) 정기점검 $([char]0x203A) 월간점검") "inCheck=$($createdInCheck.Folder)/$($createdInCheck.Crumb) unfiled=$($createdUnfiled.Folder)/$($createdUnfiled.Crumb) fromOpen=$($createdFromOpen.Folder)/$($createdFromOpen.Crumb)"

        # 빈 새 메모 정리 후 u3 다시 열기 (빈 메모는 다른 메모를 열 때 자동 삭제되므로 남은 것만 정리)
        & $memoModule {
            param($id1, $id2, $id3)
            [void](Open-WtMemo 'u3')
            foreach ($blankId in $id1, $id2, $id3) {
                if (Get-WtMemoById $blankId) { Remove-WtMemoItem $blankId }
            }
        } $createdInCheck.Id $createdUnfiled.Id $createdFromOpen.Id
        & $flush

        # 편집기 경로 배지 클릭 메뉴: 계층 목록 + 1클릭 이동
        $crumbMoveSnap = & $memoModule {
            $pane = $script:panes[0]
            $menu = [System.Windows.Controls.ContextMenu]::new()
            Set-WtMemoFolderMoveMenu $menu $pane.Current.Id '새 폴더로 옮기기…'
            $labels = @($menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [string]$_.Header })
            $target = @($menu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and [string]$_.Header -ceq '개인' })[0]
            $target.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
            $cur = Get-WtMemoById $pane.Current.Id
            [pscustomobject]@{
                Labels = $labels -join '|'
                AfterFolder = [string]$cur.folder
                AfterCrumb = [string]$pane.FolderCrumbText.Text
            }
        }
        Assert-WtTest '편집기 폴더 경로 배지 메뉴: 계층 들여쓰기 + 폴더 없음 + 새 폴더로 옮기기 + 1클릭 이동' (
            $crumbMoveSnap.Labels -like '*업무*정기점검*월간점검*폴더 없음*새 폴더로 옮기기…*' -and
            $crumbMoveSnap.AfterFolder -ceq 'personal' -and $crumbMoveSnap.AfterCrumb -ceq '개인') "labels=$($crumbMoveSnap.Labels) after=$($crumbMoveSnap.AfterFolder)/$($crumbMoveSnap.AfterCrumb)"

        # 드래그 앤 드롭 검사 (메모→폴더/미분류, 폴더→폴더, 자기·하위 순환·잘못된 대상 차단)
        $dndSnap = & $memoModule {
            param($checkId, $monthId)
            $mPayload = @{ Kind = 'memo'; Id = 'u3' }
            $fMonthPayload = @{ Kind = 'folder'; Id = $monthId }
            $fWorkPayload = @{ Kind = 'folder'; Id = 'work' }
            $fCheckPayload = @{ Kind = 'folder'; Id = $checkId }

            $tMonth = [pscustomobject]@{ RowKind = 'folder'; FolderId = $monthId; IsUnfiled = $false }
            $tWork = [pscustomobject]@{ RowKind = 'folder'; FolderId = 'work'; IsUnfiled = $false }
            $tCheck = [pscustomobject]@{ RowKind = 'folder'; FolderId = $checkId; IsUnfiled = $false }
            $tUnfiled = [pscustomobject]@{ RowKind = 'folder'; FolderId = '__unfiled__'; IsUnfiled = $true }
            $tMemo = [pscustomobject]@{ RowKind = 'memo'; Id = 'u1'; FolderId = 'work' }

            $canMemoToFolder = Test-WtMemoCanDrop $mPayload $tMonth
            $canMemoToUnfiled = Test-WtMemoCanDrop $mPayload $tUnfiled
            $canMemoToMemo = Test-WtMemoCanDrop $mPayload $tMemo
            $canFolderSelf = Test-WtMemoCanDrop $fWorkPayload $tWork
            $canFolderCycle = Test-WtMemoCanDrop $fWorkPayload $tMonth
            $canFolderToUnfiled = Test-WtMemoCanDrop $fCheckPayload $tUnfiled
            $canFolderToValid = Test-WtMemoCanDrop $fMonthPayload $tWork

            $movedToMonth = Invoke-WtMemoDrop $mPayload $tMonth
            $folderAfter1 = [string]((Get-WtMemoById 'u3').folder)
            $movedToUnfiled = Invoke-WtMemoDrop $mPayload $tUnfiled
            $folderAfter2 = [string]((Get-WtMemoById 'u3').folder)
            [void](Invoke-WtMemoDrop $mPayload $tMonth)
            $movedFolder = Invoke-WtMemoDrop $fMonthPayload $tWork
            $monthParentAfter = [string](@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $monthId })[0].parentId)
            # 다시 정기점검 아래로 원복
            [void](Invoke-WtMemoDrop $fMonthPayload $tCheck)
            [pscustomobject]@{
                CanMemoToFolder = $canMemoToFolder; CanMemoToUnfiled = $canMemoToUnfiled; CanMemoToMemo = $canMemoToMemo
                CanFolderSelf = $canFolderSelf; CanFolderCycle = $canFolderCycle; CanFolderToUnfiled = $canFolderToUnfiled; CanFolderToValid = $canFolderToValid
                MovedToMonth = $movedToMonth; FolderAfter1 = $folderAfter1
                MovedToUnfiled = $movedToUnfiled; FolderAfter2 = $folderAfter2
                MovedFolder = $movedFolder; MonthParentAfter = $monthParentAfter
            }
        } $uiCheck.id $uiMonthly.id
        Assert-WtTest '드래그 앤 드롭: 메모→폴더/미분류, 폴더→폴더 이동 및 자기·하위 순환·잘못된 대상 차단' (
            $dndSnap.CanMemoToFolder -and $dndSnap.CanMemoToUnfiled -and -not $dndSnap.CanMemoToMemo -and
            -not $dndSnap.CanFolderSelf -and -not $dndSnap.CanFolderCycle -and -not $dndSnap.CanFolderToUnfiled -and $dndSnap.CanFolderToValid -and
            $dndSnap.MovedToMonth -and $dndSnap.FolderAfter1 -ceq $uiMonthly.id -and
            $dndSnap.MovedToUnfiled -and $dndSnap.FolderAfter2 -ceq '' -and
            $dndSnap.MovedFolder -and $dndSnap.MonthParentAfter -ceq 'work')

        # 머리 새 폴더 버튼 + 폴더 위로/아래로 이동 + 상위 폴더로 빼기
        $global:wtFolderUiProbe.NameAnswers.Enqueue('신규루트')
        $stepOutSnap = & $memoModule {
            param($monthId, $checkId)
            $script:ui.NewFolder.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent))
            $added = @(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.name -ceq '신규루트' })[0]
            $stepUpOk = Invoke-WtMemoFolderStep $added.id -1
            $rootsAfterUp = @(Get-WtMemoFolders $script:memoStore | Where-Object { -not [string]$_.parentId } | Sort-Object { [int]$_.order } | ForEach-Object { [string]$_.id })
            $outOk = Invoke-WtMemoFolderOut $monthId
            $monthParentAfterOut = [string](@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $monthId })[0].parentId)
            # 원복 + 임시 폴더 정리
            [void](Invoke-WtMemoFolderMove -FolderId $monthId -ParentId $checkId)
            [void](Invoke-WtMemoFolderRemove $added.id -Force)
            [pscustomobject]@{
                Added = $null -ne $added
                StepUpOk = $stepUpOk
                AddedIndexAfterUp = [array]::IndexOf($rootsAfterUp, [string]$added.id)
                RootCount = $rootsAfterUp.Count
                OutOk = $outOk
                MonthParentAfterOut = $monthParentAfterOut
            }
        } $uiMonthly.id $uiCheck.id
        Assert-WtTest '머리 새 폴더 버튼 · 위로 이동 · 상위 폴더로 빼기 동작' (
            $stepOutSnap.Added -and $stepOutSnap.StepUpOk -and $stepOutSnap.AddedIndexAfterUp -eq ($stepOutSnap.RootCount - 2) -and
            $stepOutSnap.OutOk -and $stepOutSnap.MonthParentAfterOut -ceq 'work') "added=$($stepOutSnap.Added) up=$($stepOutSnap.StepUpOk)/$($stepOutSnap.AddedIndexAfterUp) out=$($stepOutSnap.OutOk)/$($stepOutSnap.MonthParentAfterOut)"

        # 폴더 우클릭 메뉴 구성 + 안전 삭제 확인창 (취소 vs 확인, 빈 폴더 즉시 삭제)
        $menuSnap = & $memoModule {
            param($checkId)
            $mNested = [System.Windows.Controls.ContextMenu]::new()
            Set-WtMemoFolderMenu $mNested $checkId
            $mRoot = [System.Windows.Controls.ContextMenu]::new()
            Set-WtMemoFolderMenu $mRoot 'work'
            $mUnfiled = [System.Windows.Controls.ContextMenu]::new()
            Set-WtMemoFolderMenu $mUnfiled '__unfiled__'
            $namesOf = { param($m) (@($m.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] } | ForEach-Object { [string]$_.Header }) -join ',') }
            [pscustomobject]@{
                Nested = & $namesOf $mNested
                Root = & $namesOf $mRoot
                Unfiled = & $namesOf $mUnfiled
            }
        } $uiCheck.id
        Assert-WtTest '폴더 우클릭 메뉴: 중첩(상위 폴더로 빼기 포함) · 루트(빼기 제외) · 미분류(새 메모만)' (
            $menuSnap.Nested -ceq '이 폴더에 새 메모,새 하위 폴더…,이름 바꾸기,위로 이동,아래로 이동,상위 폴더로 빼기,폴더 삭제' -and
            $menuSnap.Root -ceq '이 폴더에 새 메모,새 하위 폴더…,이름 바꾸기,위로 이동,아래로 이동,폴더 삭제' -and
            $menuSnap.Unfiled -ceq '이 폴더에 새 메모')

        $global:wtFolderUiProbe.ConfirmPrompts.Clear()
        $global:wtFolderUiProbe.ConfirmAnswers.Enqueue($false)
        $global:wtFolderUiProbe.ConfirmAnswers.Enqueue($true)
        $removeUiSnap = & $memoModule {
            param($checkId, $monthId, $emptyId)
            [void](Invoke-WtMemoFolderRemove $checkId)   # 취소
            $existsAfterCancel = [bool]@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $checkId }).Count
            [void](Invoke-WtMemoFolderRemove $checkId)   # 확인 → 안전 삭제
            $existsAfterOk = [bool]@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $checkId }).Count
            $monthParent = [string](@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $monthId })[0].parentId)
            $u2Folder = [string]((Get-WtMemoById 'u2').folder)
            $promptCountBeforeEmpty = $global:wtFolderUiProbe.ConfirmPrompts.Count
            [void](Invoke-WtMemoFolderRemove $emptyId)   # 빈 폴더는 묻지 않고 삭제
            $emptyExists = [bool]@(Get-WtMemoFolders $script:memoStore | Where-Object { [string]$_.id -ceq $emptyId }).Count
            $promptCountAfterEmpty = $global:wtFolderUiProbe.ConfirmPrompts.Count
            [pscustomobject]@{
                ExistsAfterCancel = $existsAfterCancel; ExistsAfterOk = $existsAfterOk
                MonthParent = $monthParent; U2Folder = $u2Folder
                PromptCountBeforeEmpty = $promptCountBeforeEmpty; PromptCountAfterEmpty = $promptCountAfterEmpty
                EmptyExists = $emptyExists
            }
        } $uiCheck.id $uiMonthly.id $uiEmpty.id
        Assert-WtTest 'UI 폴더 삭제: 내용 있는 폴더는 확인창(취소 유지·확인 시 승격), 빈 폴더는 묻지 않고 삭제' (
            $removeUiSnap.ExistsAfterCancel -and -not $removeUiSnap.ExistsAfterOk -and
            $removeUiSnap.MonthParent -ceq 'work' -and $removeUiSnap.U2Folder -ceq 'work' -and
            $removeUiSnap.PromptCountBeforeEmpty -eq 2 -and $removeUiSnap.PromptCountAfterEmpty -eq 2 -and
            -not $removeUiSnap.EmptyExists)

        # 모드 전환 (폴더 / 전체 / 고정 / 보관) 및 검색 · 칩 시 평면 전환 · 해제 복귀
        $modeSnap = & $memoModule {
            $script:ui.ListModes['all'].IsChecked = $true
            $allMode = $script:listMode; $allFlat = -not (Test-WtMemoTreeMode) -and @($script:listRows | Where-Object { $_.RowKind -ceq 'folder' }).Count -eq 0
            $script:ui.ListModes['pinned'].IsChecked = $true
            $pinIds = (@($script:listRows.Id) -join ',')
            $script:ui.ListModes['archived'].IsChecked = $true
            $arcIds = (@($script:listRows.Id) -join ',')
            $script:ui.ListModes['folder'].IsChecked = $true
            $backTree = Test-WtMemoTreeMode -and @($script:listRows | Where-Object { $_.RowKind -ceq 'folder' }).Count -gt 0

            # 폴더 모드에서 검색 입력 → 평면 전환, 검색 비우면 폴더 트리 복귀
            $script:ui.Search.Text = 'monthly'
            Update-WtMemoList -Immediate
            $searchFlat = -not (Test-WtMemoTreeMode) -and (@($script:listRows.Id) -join ',') -ceq 'u3'
            $script:ui.Search.Text = ''
            Update-WtMemoList -Immediate
            $clearedTree = Test-WtMemoTreeMode -and @($script:listRows | Where-Object { $_.RowKind -ceq 'folder' }).Count -gt 0

            # 폴더 모드에서 조건 칩 추가 → 평면 전환, 칩 제거 시 폴더 트리 복귀
            Add-WtMemoChip 'is:pinned' '고정됨'
            Update-WtMemoList -Immediate
            $chipFlat = -not (Test-WtMemoTreeMode) -and (@($script:listRows.Id) -join ',') -ceq 'u1'
            $script:listChips.Clear()
            Update-WtMemoList -Immediate
            $chipClearedTree = Test-WtMemoTreeMode -and @($script:listRows | Where-Object { $_.RowKind -ceq 'folder' }).Count -gt 0

            [pscustomobject]@{
                AllMode = $allMode; AllFlat = $allFlat; PinIds = $pinIds; ArcIds = $arcIds
                BackTree = $backTree; SearchFlat = $searchFlat; ClearedTree = $clearedTree
                ChipFlat = $chipFlat; ChipClearedTree = $chipClearedTree
            }
        }
        Assert-WtTest '모드 전환(폴더·전체·고정·보관) + 검색 · 칩 시 평면 전환 및 해제 복귀' (
            $modeSnap.AllMode -ceq 'all' -and $modeSnap.AllFlat -and
            $modeSnap.PinIds -ceq 'u1' -and $modeSnap.ArcIds -ceq 'u6' -and
            $modeSnap.BackTree -and $modeSnap.SearchFlat -and $modeSnap.ClearedTree -and
            $modeSnap.ChipFlat -and $modeSnap.ChipClearedTree) "all=$($modeSnap.AllMode)/$($modeSnap.AllFlat) pin=$($modeSnap.PinIds) arc=$($modeSnap.ArcIds) back=$($modeSnap.BackTree) search=$($modeSnap.SearchFlat) clear=$($modeSnap.ClearedTree) chip=$($modeSnap.ChipFlat)/$($modeSnap.ChipClearedTree)"

        # 3,000건 트리 빌드 성능 확인 (가상화 단일 ListBox)
        $perfSnap = & $memoModule {
            $perfFolders = @(
                [pscustomobject]@{ id = 'p1'; name = '인프라'; order = 10 },
                [pscustomobject]@{ id = 'p1a'; name = '서버'; parentId = 'p1'; order = 10 },
                [pscustomobject]@{ id = 'p1b'; name = '네트워크'; parentId = 'p1'; order = 20 },
                [pscustomobject]@{ id = 'p2'; name = '운영'; order = 20 }
            )
            $folderPool = @('p1', 'p1a', 'p1b', 'p2', '')
            $perfItems = [object[]]::new(3000)
            for ($i = 0; $i -lt 3000; $i++) {
                $perfItems[$i] = [pscustomobject]@{
                    id = "pm$i"; title = "메모 $i"; body = "body $i"
                    folder = $folderPool[$i % 5]
                    updated = '2026-12-20T10:00:00+09:00'
                }
            }
            $savedStore = $script:memoStore; $savedItems = $script:items; $savedExpanded = $script:expandedFolders
            try {
                $fakeStore = [pscustomobject]@{ State = 'ok'; Doc = [pscustomobject]@{ folders = $perfFolders }; Items = $perfItems }
                $script:memoStore = $fakeStore; $script:items = $perfItems
                $script:expandedFolders = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
                [void]$script:expandedFolders.Add('p1'); [void]$script:expandedFolders.Add('p1a')
                $sw = [System.Diagnostics.Stopwatch]::StartNew()
                $treeResult = Get-WtMemoTreeRows
                $sw.Stop()
                $rows = @($treeResult.Rows)
                $p1Row = @($rows | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq 'p1' })[0]
                $unfiled = @($rows | Where-Object { $_.RowKind -ceq 'folder' -and $_.Id -ceq '__unfiled__' })[0]
                [pscustomobject]@{
                    ElapsedMs = $sw.ElapsedMilliseconds
                    RowCount = $rows.Count
                    P1Count = $p1Row.Count
                    UnfiledCount = $unfiled.Count
                    Virtualizing = [System.Windows.Controls.VirtualizingPanel]::GetIsVirtualizing($script:ui.List)
                }
            } finally {
                $script:memoStore = $savedStore; $script:items = $savedItems; $script:expandedFolders = $savedExpanded
            }
        }
        Assert-WtTest "3,000건 트리 빌드 성능 ($($perfSnap.ElapsedMs)ms, 행 $($perfSnap.RowCount)개, 가상화 유지)" (
            $perfSnap.P1Count -eq 1800 -and $perfSnap.UnfiledCount -eq 600 -and
            $perfSnap.RowCount -eq 1205 -and $perfSnap.Virtualizing -and $perfSnap.ElapsedMs -lt 5000)
        Assert-WtTest '화면 검사 중 오류 창 호출 없음' ($global:wtFolderUiProbe.Errors.Count -eq 0) ($global:wtFolderUiProbe.Errors -join '; ')
    } finally {
        if ($hostSource) { try { $hostSource.Dispose() } catch {} }
        Remove-WtTestData $uiTest
    }
} finally {
    Remove-WtTestData $test
}
Write-Host 'ALL PASS 메모 폴더 트리'
