<#
.SYNOPSIS
    문서 탭을 임시 폴더로 검사한다: 목록 · 경로 · 즐겨찾기 · 화면 · 조회 취소 · 목록 가상화 · 다시 읽기(목록 · 트리를 지킴).

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다.
    조회 순서 · 취소 검사는 가짜 조회 작업을 넣어서 하고, 실제 공유 폴더에는 접속하지 않는다. 화면 검사는 Windows STA에서만 한다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/docs/Test-Docs.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'Docs.psm1') -Force -DisableNameChecking
$docsModule = Get-Module Docs
$test = New-WtTestData 'docs'

# 조회 작업이 모두 끝나고 결과가 화면에 반영될 때까지 돌린다
function Wait-WtDocJobs {
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while (& $docsModule { $script:jobs.Count -or $script:pending.Count -or $script:treeBatches.Count }) {
        & $docsModule { Complete-WtDocJobs; Complete-WtDocTreeBatch }
        if ($watch.Elapsed.TotalSeconds -gt 15) { throw '문서 검사 조회 시간 초과' }
        Start-Sleep -Milliseconds 10
    }
}

try {
    # ---- 목록 · 경로 ----
    $docRoot = (New-Item -ItemType Directory -Path (Join-Path $test.Root '문서 루트')).FullName
    New-Item -ItemType Directory -Path (Join-Path $docRoot '운영\점검') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $docRoot '가나다') | Out-Null
    Set-Content -LiteralPath (Join-Path $docRoot '계정 목록.xlsx') -Value 'x'
    Set-Content -LiteralPath (Join-Path $docRoot 'readme.md') -Value ('a' * 3000)
    $hid = New-Item -ItemType File -Path (Join-Path $docRoot 'secret.tmp')
    $hid.Attributes = 'Hidden'
    $de = Get-WtDocEntries $docRoot
    Assert-WtTest '문서: 폴더 먼저 · 이름 순 · 숨김 빼기' ((($de | ForEach-Object Name) -join ',') -eq '가나다,운영,계정 목록.xlsx,readme.md') (($de | ForEach-Object Name) -join ',')
    Assert-WtTest '문서: 종류 · 크기' (($de | Where-Object Name -eq '계정 목록.xlsx').Kind -eq 'Excel' -and (Format-WtDocSize 3002) -eq '3 KB' -and (Format-WtDocSize 5MB) -eq '5.0 MB' -and (Get-WtDocKind 'a.abc' $false) -eq 'ABC')
    Assert-WtTest '문서: 하위 폴더' ((@(Get-WtDocSubfolders $docRoot) | ForEach-Object { Split-Path $_ -Leaf }) -join ',' -eq '가나다,운영')
    $chain = Get-WtDocChain @('D:\x', $docRoot) (Join-Path $docRoot '운영\점검')
    Assert-WtTest '문서: 맨 위 폴더부터 경로 차례' ($chain.Count -eq 3 -and $chain[0] -eq $docRoot -and $chain[2] -like '*\운영\점검') ($chain -join ' > ')
    Assert-WtTest '문서: 맨 위 폴더 밖은 빈 차례' ((Get-WtDocChain @($docRoot) 'Z:\other').Count -eq 0)
    Assert-WtTest '문서: 경로 표시' ((Format-WtDocPathLabel @($docRoot) (Join-Path $docRoot '운영\점검')) -eq '문서 루트 › 운영 › 점검' -and (Format-WtDocPathLabel @($docRoot) 'Z:\a') -eq 'Z:\a')
    Assert-WtTest '문서: 이름 거르기' (@(Find-WtDocEntry $de '계정 목록').Count -eq 1 -and @(Find-WtDocEntry $de '').Count -eq 4)
    $names = @(foreach ($n in '보고-B2.TXT', '보고-a1.txt', '보고-c3.txt') { [pscustomobject]@{ Name = $n } })
    $hits = @(Find-WtDocEntry $names "  [ab]?`t.TxT  ")
    Assert-WtTest '문서 필터: 와일드카드 · 대소문자 · 공백을 적용하고 원래 행과 순서를 보존' (
        $hits.Count -eq 2 -and [object]::ReferenceEquals($hits[0], $names[0]) -and
        [object]::ReferenceEquals($hits[1], $names[1]) -and @(Find-WtDocEntry $names '없는 글').Count -eq 0)
    $oneWord = @(Find-WtDocEntry $names 'A?.txt')
    $manyWords = @(Find-WtDocEntry $names 'c3 보고 txt')
    Assert-WtTest '문서 필터: 한 낱말과 여러 낱말 모두 원래 행을 반환' (
        $oneWord.Count -eq 1 -and [object]::ReferenceEquals($oneWord[0], $names[1]) -and
        $manyWords.Count -eq 1 -and [object]::ReferenceEquals($manyWords[0], $names[2]))
    $invalid = $false
    try { [void](Find-WtDocEntry $names '없는글 [') } catch [Management.Automation.WildcardPatternException] { $invalid = $true }
    Assert-WtTest '문서 필터: 앞 낱말이 일치하지 않아도 뒤의 잘못된 와일드카드는 오류' $invalid
    $xl = Join-Path $docRoot '계정 목록.xlsx'
    Assert-WtTest '문서: 즐겨찾기 넣기 · 빼기' ((Switch-WtDocPin $xl) -and (Test-WtDocPinned $xl) -and -not (Switch-WtDocPin $xl) -and -not (Test-WtDocPinned $xl))
    [void](Switch-WtDocPin 'Z:\없는\파일.xlsx')
    Assert-WtTest '문서: 없어진 즐겨찾기도 보여 준다' (@(Get-WtDocPinEntries | Where-Object Missing).Count -eq 1)
    Set-WtSetting 'docs.pins' @()

    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 문서 화면 · 조회 (Windows STA에서만)'; return }
    $addon = Get-WtAddon -Id 'docs'

    # ---- 화면: 맨 위 폴더 → 하위 폴더로 들어가기 → 즐겨찾기 ----
    Set-WtSetting 'docs.roots' @($docRoot)
    Set-WtSetting 'docs.last' ''
    $view = New-WtTestView 'docs'
    [void](& $addon.Refresh $view)
    Wait-WtDocJobs
    Assert-WtTest 'WPF 문서: 맨 위 폴더를 연다' ((& $docsModule { $script:current }) -eq $docRoot -and (& $docsModule { $script:ui.List.Items.Count }) -eq 4) "(cur=$(& $docsModule { $script:current }) err=$(& $docsModule { $script:ui.Error }))"
    # 우클릭한 적이 있어도 키보드(Shift+F10)로 열면 고른 줄의 메뉴다(11-30 노트북: 앞서 우클릭한 줄을 홈에 고정했다)
    $menuFor = & $docsModule {
        $list = $script:ui.List; $list.ContextMenu.Tag = $list.Items[0]; $list.SelectedIndex = 1
        foreach ($at in -1.0, 5.0) {
            $e = [Activator]::CreateInstance([System.Windows.Controls.ContextMenuEventArgs], [System.Reflection.BindingFlags]'NonPublic,Instance', $null, [object[]]@($list, $true, $at, $at), $null)
            $e.RoutedEvent = [System.Windows.Controls.ContextMenuService]::ContextMenuOpeningEvent; $list.RaiseEvent($e)
            "$($e.Handled)|$($list.Items.IndexOf(($list.Items | Where-Object Path -CEQ $list.ContextMenu.Items[0].Tag.Shortcut.Key)))"
        }
        $list.ContextMenu.Tag = $null; $list.SelectedIndex = -1
    }
    Assert-WtTest 'WPF 문서: 키보드로 연 메뉴는 고른 줄, 마우스로 연 메뉴는 누른 줄의 것이다' (($menuFor -join ',') -ceq 'False|1,False|0') ($menuFor -join ',')
    & $docsModule { Open-WtDocEntry ($script:entries | Where-Object Name -eq '운영') }
    Wait-WtDocJobs
    Assert-WtTest 'WPF 문서: 폴더로 들어가면 트리도 따라간다' ((& $docsModule { $script:current }) -like '*\운영' -and (& $docsModule { $script:ui.Tree.SelectedItem.Tag.Path }) -like '*\운영' -and (& $docsModule { $script:ui.PathText.Text }) -eq '문서 루트 › 운영')
    $docShortcut = @(Get-WtShortcuts | Where-Object Page -ceq docs)
    Assert-WtTest '문서: 연 기록 · 존재 확인 · 옛 홈 카드 제거' ($docShortcut.Count -eq 1 -and $docShortcut[0].Title -ceq '운영' -and (& $addon.ShortcutExists $docShortcut[0].Key) -and -not $addon.HomeCard)
    & $docsModule { $script:ui.List.SelectedIndex = 0; $script:ui.Pin.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
    Assert-WtTest 'WPF 문서: 즐겨찾기 버튼' (@(Get-WtSetting 'docs.pins').Count -eq 1 -and @(Get-WtSetting 'docs.pins')[0] -like '*\운영\점검')
    # 원래 프로그램 실행만 가짜로 바꾼다. 실제 경로 조회·부모 목록 선택·인자 전달은 그대로 검사한다.
    & $docsModule {
        $script:originalShortcutOpen = (Get-Command Open-WtDocEntry).ScriptBlock
        $script:testShortcutOpened = $null
        Set-Item Function:script:Open-WtDocEntry -Value { param($Entry) $script:testShortcutOpened = $Entry.Path }
    }
    try {
        & $addon.OnOpen @{ Key = $docShortcut[0].Key }
        $deadline = [datetime]::UtcNow.AddSeconds(5)
        while (-not (& $docsModule { $script:testShortcutOpened }) -and [datetime]::UtcNow -lt $deadline) { Update-WtWork; Start-Sleep -Milliseconds 10 }
        Assert-WtTest '문서 바로 가기: 실제 항목 조회 뒤 목록에서 고르고 연다' ((& $docsModule { $script:testShortcutOpened }) -ceq $docShortcut[0].Key -and
            (& $docsModule { $script:ui.List.SelectedItem.Path }) -ceq $docShortcut[0].Key)
    } finally { & $docsModule { Set-Item Function:script:Open-WtDocEntry -Value $script:originalShortcutOpen } }
    Set-WtSetting 'docs.pins' @(); Set-WtSetting 'docs.roots' @()

    # ---- 키 (11-24 실사용): 탭을 옮긴 직후(포커스가 왼쪽 메뉴 · 창 자체)에도 Ctrl+F는 찾기 칸으로, 찾기 칸 ↓는 걸러진 목록 첫 항목으로 ----
    # 창 없는 숨김 호스트에 가짜 메뉴 단추와 문서 화면을 두고 셸의 창 키 처리를 붙여, 포커스 자리에서 키를 올린다. 보조 키는 흉내 낸다
    $keyView = New-WtTestView 'docs'
    $keyRows = @(foreach ($n in '01-월간-점검.xlsx', '08-표준-운영절차-안내서.pdf', '09-변경-절차.docx') {
            [pscustomobject]@{ Name = $n; Path = "X:\keys\$n"; IsDir = $false; Kind = '문서'; SizeText = '1 KB'; ModifiedText = '2026-11-24'; IconText = [string][char]0xE8A5; Missing = $false } })
    & $docsModule { param($items) $script:current = 'X:\keys'; $script:entries = $items; Update-WtDocList } $keyRows
    $shellModule = Get-Module Shell
    $keyNav = [Windows.Controls.RadioButton]::new(); $keyNav.Content = '가짜 메뉴'
    $keyHost = [Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($keyNav, 'Left')
    [void]$keyHost.Children.Add($keyNav); [void]$keyHost.Children.Add($keyView)
    & $shellModule { param($root) $root.Add_PreviewKeyDown({ param($s, $e) Invoke-WtShellKey $e }) } $keyHost
    $keyParams = [Windows.Interop.HwndSourceParameters]::new('Docs key test'); $keyParams.WindowStyle = 0; $keyParams.Width = 1000; $keyParams.Height = 600
    $keySource = [Windows.Interop.HwndSource]::new($keyParams); $keySource.RootVisual = $keyHost
    $keyHost.Measure([Windows.Size]::new(1000, 600)); $keyHost.Arrange([Windows.Rect]::new(0, 0, 1000, 600)); $keyHost.UpdateLayout()
    $savedShell = & $shellModule { @{ Current = $script:current; Ui = $script:ui } }
    & $docsModule { $script:testMods = [Windows.Input.ModifierKeys]::None; $script:originalMods = ${function:Get-WtDocModifiers}; function script:Get-WtDocModifiers { $script:testMods } }
    function Send-DocKey($Target, [string]$Key, [string]$Mods = 'None') {
        & $docsModule { param($m) $script:testMods = $m } ([Enum]::Parse([Windows.Input.ModifierKeys], $Mods))
        $a = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $keySource, 0, [Windows.Input.Key]$Key)
        $a.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
        try { $Target.RaiseEvent($a) } finally { & $docsModule { $script:testMods = [Windows.Input.ModifierKeys]::None } }
        $a.Handled
    }
    try {
        & $shellModule { param($v) $script:current = 'docs'; $script:ui = @{ PageHost = [pscustomobject]@{ Content = $v } } } $keyView
        $filterBox = & $docsModule { $script:ui.Filter }
        $keyList = & $docsModule { $script:ui.List }
        $navFocused = $keyNav.Focus()
        $fromNav = Send-DocKey $keyNav F Control
        $navOk = $navFocused -and $fromNav -and $filterBox.IsKeyboardFocused
        [Windows.Input.Keyboard]::ClearFocus()   # 단축키로 옮겨 앞 화면의 포커스 칸이 사라진 직후(포커스가 창 자체)
        $fromWindow = Send-DocKey $keyHost F Control
        Assert-WtTest '문서 키: 왼쪽 메뉴 · 창에 포커스가 있어도 Ctrl+F는 찾기 칸으로 (11-24 실사용)' ($navOk -and $fromWindow -and $filterBox.IsKeyboardFocused) "메뉴포커스=$navFocused 메뉴=$fromNav/$navOk 창=$fromWindow 찾기칸=$($filterBox.IsKeyboardFocused)"
        # 방금 친 글이 걸러지기 전에 ↓를 눌러도 먼저 거른 뒤 첫 항목으로 간다
        $filterBox.Text = '절차'
        $down = Send-DocKey $filterBox Down
        $firstRow = $keyList.ItemContainerGenerator.ContainerFromIndex(0)
        $downOk = $down -and $keyList.Items.Count -eq 2 -and $keyList.SelectedIndex -eq 0 -and $firstRow -and $firstRow.IsKeyboardFocused -and
            $keyList.SelectedItem.Name -ceq '08-표준-운영절차-안내서.pdf'
        # 맞는 항목이 없으면 칸에 남는다. Shift+↓는 칸의 글 고르기라 넘기지 않는다
        [void]$filterBox.Focus(); $filterBox.Text = '없는 이름'
        $emptyDown = Send-DocKey $filterBox Down
        $filterBox.Text = '절차'
        $shiftDown = Send-DocKey $filterBox Down Shift
        $stayOk = -not $emptyDown -and -not $shiftDown -and $filterBox.IsKeyboardFocused
        Assert-WtTest '문서 찾기 칸: ↓는 걸러진 목록 첫 항목을 골라 그 줄로, 맞는 항목이 없거나 Shift+↓면 칸에 남음 (11-24 실사용)' ($downOk -and $stayOk) (
            "↓=$down 수=$($keyList.Items.Count) 고름=$($keyList.SelectedIndex) 첫줄포커스=$($firstRow.IsKeyboardFocused) 빈↓=$emptyDown Shift↓=$shiftDown")
    } finally {
        & $shellModule { param($s) $script:current = $s.Current; $script:ui = $s.Ui } $savedShell
        & $docsModule { $script:filterTimer.Stop(); Set-Item Function:script:Get-WtDocModifiers -Value $script:originalMods }
        $keySource.RootVisual = $null; $keySource.Dispose()
    }

    # ---- 목록 가상화: 데이터 5천 개여도 보이는 행만 만든다 ----
    $view = New-WtTestView 'docs'
    $docList = & $docsModule { $script:ui.List }
    $rows = @(for ($i=0; $i -lt 5000; $i++) { [pscustomobject]@{ Name="sample-$i.txt"; Path="X:\synthetic\sample-$i.txt"; IsDir=$false; Kind='텍스트'; SizeText='1 KB'; ModifiedText='2026-01-01'; IconText=[string][char]0xE8A5; Missing=$false } })
    & $docsModule { param($items) $script:entries = $items; Update-WtDocList } $rows
    $docList.Measure([Windows.Size]::new(900,500)); $docList.Arrange([Windows.Rect]::new(0,0,900,500)); $docList.UpdateLayout()
    $realized = 0
    for ($i=0; $i -lt 5000; $i++) { if ($docList.ItemContainerGenerator.ContainerFromIndex($i)) { $realized++ } }
    Assert-WtTest '문서 안정성: 5천 항목을 모두 보관하고 화면 행은 100개 미만으로 만든다' ($docList.Items.Count -eq 5000 -and $realized -gt 0 -and $realized -lt 100)

    # ---- 조회 순서 · 취소: 예측 가능한 느린 작업을 넣어서 본다 ----
    $originalWorker = & $docsModule { $script:worker }
    & $docsModule {
        $script:worker = { param($request, $kinds, $icons) if ($request.Path -eq 'slow') { Start-Sleep -Milliseconds 300 }; @{ Items = @([pscustomobject]@{ Name=$request.Path; Path=$request.Path; IsDir=$false; Missing=$false }); Error=$null } }
        Show-WtDocFolder 'slow'
        Show-WtDocFolder 'latest'
    }
    Wait-WtDocJobs
    Assert-WtTest '문서 안정성: 늦은 이전 조회가 새 폴더 결과를 덮지 않는다' ((& $docsModule { $script:entries[0].Name }) -eq 'latest')
    & $docsModule { for ($i=0; $i -lt 20; $i++) { Show-WtDocFolder 'slow' }; Cancel-WtDocFolder }
    Assert-WtTest '문서 안정성: 빠른 연속 탐색도 실행 중 조회는 8개 이하이고 취소 뒤 살아 있는 조회가 없다' ((& $docsModule { $script:jobs.Count }) -le 8 -and -not (& $docsModule { @($script:jobs | Where-Object { -not $_.Request.Cancel.Value }).Count }))
    Wait-WtDocJobs
    Assert-WtTest '문서 안정성: 취소된 조회가 나중에 목록을 채우지 않는다' ((& $docsModule { $script:entries.Count }) -eq 0 -and -not (& $docsModule { $script:ui.Loading }))
    # 많은 하위 폴더도 한 차례에 모두 만들지 않는다
    $batchState = & $docsModule {
        $node = New-WtDocTreeItem 'synthetic' 'X:\synthetic' 0xE8B7
        $paths = @(for ($i=0; $i -lt 200; $i++) { "X:\synthetic\folder-$i" })
        $script:treeTarget = $null; $script:treeWaitNode = $null
        Set-WtDocResult @{ Key='tree:test'; Generation=$script:treeGeneration; Context=$node } @{ Items=$paths; Error=$null }
        Complete-WtDocTreeBatch
        @{ Node=$node; FirstCount=@($node.Items | Where-Object { $_ -is [Windows.Controls.TreeViewItem] }).Count; Remaining=$script:treeBatches.Count }
    }
    Assert-WtTest '문서 안정성: 하위 폴더 트리를 작은 묶음으로 나눠 반영한다' ($batchState.FirstCount -gt 0 -and $batchState.FirstCount -le 32 -and $batchState.Remaining -eq 1)
    Wait-WtDocJobs
    Assert-WtTest '문서 안정성: 나눠 반영한 하위 폴더를 빠짐없이 보여 준다' ($batchState.Node.Items.Count -eq 200 -and $batchState.Node.Tag.Loaded)
    Set-WtSetting 'docs.roots' @('X:\tree-a', 'X:\tree-b')
    & $docsModule {
        Update-WtDocTree
        Show-WtDocFolder 'X:\tree-a' -SelectTree
        $script:ui.Tree.Items[2].IsSelected = $true
        Set-WtDocResult @{Key='tree:old'; Generation=$script:treeGeneration; Context=$script:ui.Tree.Items[1]} @{Items=@(); Error=$null}
        Complete-WtDocTreeBatch
    }
    Assert-WtTest '문서 안정성: 늦은 트리 결과가 새로 고른 폴더 선택을 되돌리지 않는다' ((& $docsModule { $script:current }) -eq 'X:\tree-b' -and (& $docsModule { $script:ui.Tree.SelectedItem.Tag.Path }) -eq 'X:\tree-b')
    Wait-WtDocJobs
    # 트리 대기열이 많아도 현재 폴더 요청의 자리를 남긴다
    & $docsModule {
        $script:worker = { param($request, $kinds, $icons) Start-Sleep -Milliseconds 200; @{ Items=@(); Error=$null } }
        [void](Start-WtDocRequest 'home' 'pins')
        [void](Start-WtDocRequest 'folder' 'folder' 'busy')
        for ($i=0; $i -lt 32; $i++) { $script:pending["tree:queued-$i"] = @{ Key="tree:queued-$i"; Request=@{ Action='tree'; Path="X:\queued-$i"; Cancel=[hashtable]::Synchronized(@{ Value = $false }) }; Generation=-1 } }
        $script:current = 'new'
        [void](Start-WtDocRequest 'folder' 'folder' 'new')
    }
    Assert-WtTest '문서 안정성: 트리 대기열이 꽉 차도 새 폴더 조회는 바로 시작한다' (& $docsModule { @($script:jobs | Where-Object { $_.Key -eq 'folder' -and $_.Request.Path -eq 'new' -and -not $_.Request.Cancel.Value }).Count -eq 1 })
    & $docsModule { Stop-WtDocs }
    Wait-WtDocJobs
    # 응답 없는 폴더 조회를 취소하면 그 조회가 끝나기를 기다리지 않고 새 폴더를 연다
    & $docsModule {
        $script:worker = { param($request, $kinds, $icons) if ($request.Path -like 'stuck*') { Start-Sleep -Milliseconds 1500 }; @{ Items = @([pscustomobject]@{ Name=$request.Path; Path=$request.Path; IsDir=$false; Missing=$false }); Error=$null } }
        Show-WtDocFolder 'stuck-1'; Show-WtDocFolder 'stuck-2'; Cancel-WtDocFolder
        Show-WtDocFolder 'fresh'
    }
    # 바로 끝나는 조회는 폴더를 여는 짧은 기다림 안에 결과까지 들어온다
    Assert-WtTest '문서 안정성: 응답 없는 조회 두 개를 취소해도 새 폴더 조회가 바로 시작한다' (& $docsModule {
            @($script:jobs | Where-Object { $_.Key -eq 'folder' -and $_.Request.Path -eq 'fresh' }).Count -eq 1 -or ($script:entries.Count -and $script:entries[0].Name -eq 'fresh') })
    Wait-WtDocJobs
    Assert-WtTest '문서 안정성: 늦게 끝난 취소 조회는 새 폴더 목록을 덮지 않는다' ((& $docsModule { $script:entries[0].Name }) -eq 'fresh')
    # 다른 폴더를 펼쳐도 지금 폴더 쪽으로 펼침 · 스크롤을 되돌리지 않는다
    & $docsModule {
        $script:worker = {
            param($request, $kinds, $icons)
            $tree = @{ 'X:\jump' = @('X:\jump\a', 'X:\jump\b'); 'X:\jump\a' = @('X:\jump\a\deep'); 'X:\jump\b' = @('X:\jump\b\x') }
            if ($request.Action -eq 'tree') { return @{ Items = @($tree[$request.Path] | Where-Object { $_ }); Error = $null } }
            @{ Items = @(); Error = $null }
        }
    }
    Set-WtSetting 'docs.roots' @('X:\jump')
    & $docsModule { Update-WtDocTree; Show-WtDocFolder 'X:\jump\a\deep' -SelectTree }
    Wait-WtDocJobs
    $jump = & $docsModule { $rootNode = $script:ui.Tree.Items[1]; @{ A = $rootNode.Items[0]; B = $rootNode.Items[1]; Selected = $script:ui.Tree.SelectedItem } }
    Assert-WtTest '문서 안정성: 깊은 폴더를 열면 트리를 차례로 펼쳐 찾아간다' ($jump.Selected.Tag.Path -eq 'X:\jump\a\deep' -and $jump.A.IsExpanded)
    # 다시 찾아가기(선택 · 스크롤 이동)가 불리는지 센다. 화면 없이 스크롤 위치를 볼 수 없어서다
    & $docsModule {
        $script:testSelectCalls = 0
        $script:originalSelect = (Get-Command Select-WtDocTreePath).ScriptBlock
        Set-Item Function:script:Select-WtDocTreePath -Value { param($Path) $script:testSelectCalls++; & $script:originalSelect $Path }
    }
    $jump.A.IsExpanded = $false
    $jump.B.IsExpanded = $true
    Wait-WtDocJobs
    $jumpCalls = & $docsModule { $script:testSelectCalls; Set-Item Function:script:Select-WtDocTreePath -Value $script:originalSelect }
    Assert-WtTest '문서 안정성: 다른 폴더를 펼쳐도 지금 폴더로 되돌아가거나 접어 둔 폴더를 펼치지 않는다' (-not $jump.A.IsExpanded -and $jump.B.Tag.Loaded -and $jumpCalls -eq 0)
    # 마지막으로 본 폴더가 없어졌으면 첫 폴더를 연다
    & $docsModule {
        $script:worker = {
            param($request, $kinds, $icons)
            if ($request.Action -eq 'tree') { return @{ Items = @(); Error = $null } }
            if ($request.Path -eq 'X:\fb\gone') { return @{ Items = @(); Error = '경로를 찾을 수 없습니다.' } }
            @{ Items = @([pscustomobject]@{ Name='ok.txt'; Path="$($request.Path)\ok.txt"; IsDir=$false; Missing=$false }); Error = $null }
        }
    }
    Set-WtSetting 'docs.roots' @('X:\fb'); Set-WtSetting 'docs.last' 'X:\fb\gone'
    & $docsModule { Update-WtDocsView }
    Wait-WtDocJobs
    Assert-WtTest '문서 안정성: 마지막 폴더를 못 열면 오류 대신 첫 폴더를 연다' ((& $docsModule { $script:current }) -eq 'X:\fb' -and -not (& $docsModule { $script:ui.Error }) -and (& $docsModule { $script:entries.Count }) -eq 1)
    # 응답 없는 공유 폴더: 조회가 OS 요청에서 돌아오지 않아도 폴더 열기는 짧게만 기다리고, 끝낼 때는 기다리지 않고 버린다
    $gate = New-WtTestGate
    try {
        & $docsModule { param($hang) $script:worker = $hang } $wtTestHang
        $watch = [Diagnostics.Stopwatch]::StartNew()
        & $docsModule { Show-WtDocFolder '\\srv\hang\폴더' }
        $openMs = $watch.ElapsedMilliseconds
        $entered = $gate.Entered.WaitOne(5000)
        $loading = & $docsModule { $script:ui.Loading }
        $watch.Restart(); & $docsModule { Stop-WtDocs }; $stopMs = $watch.ElapsedMilliseconds
        Assert-WtTest '문서 안정성: 응답 없는 폴더도 화면은 잠깐만 기다리고(불러오는 중), 끝낼 때는 바로 버린다' (
            $entered -and $loading -and $openMs -lt 1000 -and $stopMs -lt 200 -and (Get-WtWorkInfo).Running -eq 0 -and (Get-WtWorkInfo).Abandoned -ge 1) "(열기 ${openMs}ms · 끝내기 ${stopMs}ms)"
    } finally { Remove-WtTestGate $gate }
    Set-WtSetting 'docs.roots' @(); Set-WtSetting 'docs.last' ''
    & $docsModule { param($worker) $script:worker = $worker; Stop-WtDocs } $originalWorker
    Assert-WtTest '문서 안정성: 끝낸 뒤 남은 조회 · 화면 밖 작업이 없다' ((& $docsModule { $script:jobs.Count }) -eq 0 -and (Get-WtWorkInfo).Running -eq 0 -and (Get-WtWorkInfo).Abandoned -eq 0)
    # 빈 화면 안내(공통 New-WtEmptyState): 볼 폴더가 없으면 가운데 한 줄 + [폴더 추가], 불러오는 중에는 [취소]만
    $emptyLook = & $docsModule {
        $saved = @{ Current = $script:current; Entries = $script:entries }
        $script:current = ''; $script:entries = @(); $script:ui.Error = $null; $script:ui.Loading = $false; Update-WtDocList
        $look = "$($script:ui.Empty.GetType().Name)|$($script:ui.Empty.Visibility)|$($script:ui.EmptyText.Text)|$($script:ui.EmptyAdd.Visibility)|$($script:ui.Cancel.Visibility)"
        $script:ui.Loading = $true; Update-WtDocList
        $look += "|$($script:ui.EmptyText.Text)|$($script:ui.EmptyAdd.Visibility)|$($script:ui.Cancel.Visibility)"
        $script:ui.Loading = $false; $script:current = $saved.Current; $script:entries = $saved.Entries; Update-WtDocList
        $look
    }
    Assert-WtTest '문서 빈 화면(공통 빈 화면 안내): 볼 폴더가 없으면 한 줄 + [폴더 추가], 불러오는 중에는 [취소]만' ($emptyLook -ceq 'StackPanel|Visible|볼 폴더를 추가하세요.|Visible|Collapsed|불러오는 중…|Collapsed|Visible') $emptyLook

    # ---- 탭에 다시 들어오기 · 새로 고침: 같은 폴더를 다시 읽는 동안 있던 목록과 트리를 지킨다 ----
    # 느린 공유 폴더는 가짜 조회가 문(Gate)을 기다리는 것으로 흉내 낸다. 화면은 숨김 호스트(WindowStyle=0)에 놓는다
    $originalWorker = & $docsModule { $script:worker }
    $fake = [hashtable]::Synchronized(@{ Gate = [Threading.ManualResetEvent]::new($true); Items = [hashtable]::Synchronized(@{}); Trees = [hashtable]::Synchronized(@{})
            Errors = [hashtable]::Synchronized(@{}); Reads = [Collections.Concurrent.ConcurrentQueue[string]]::new(); Running = [int[]]@(0, 0) })
    [AppDomain]::CurrentDomain.SetData('WtDocFake', $fake)
    & $docsModule {
        $script:worker = {
            param($request, $kinds, $icons)
            $f = [AppDomain]::CurrentDomain.GetData('WtDocFake')
            $f.Reads.Enqueue("$($request.Action) $($request.Path)")
            [void]$f.Gate.WaitOne(15000)
            if ($f.Errors[$request.Path]) { return @{ Items = @(); Error = $f.Errors[$request.Path] } }
            if ($request.Action -eq 'tree') { return @{ Items = @($f.Trees[$request.Path] | Where-Object { $_ }); Error = $null } }
            $rows = if ($request.Action -eq 'pins') { @($f.Items['*'] | Where-Object { $_.Path -in $request.Pins }) } else { @($f.Items[$request.Path] | Where-Object { $_ }) }
            @{ Items = @($rows | ForEach-Object { $_.PSObject.Copy() }); Error = $null }   # 읽을 때마다 새 객체다
        }
    }
    function New-DocRow([string]$Folder, [string]$Name, [long]$Size = 1024, [string]$Stamp = '2026-11-01 09:00') {
        [pscustomobject]@{ Name = $Name; Path = "$Folder\$Name"; IsDir = $false; Kind = '텍스트'; Size = $Size; Modified = [datetime]$Stamp; Missing = $false; SizeText = (Format-WtDocSize $Size); ModifiedText = $Stamp; IconText = [string][char]0xE8A5 }
    }
    $share = 'X:\share'
    $fake.Items[$share] = @(1..200 | ForEach-Object { New-DocRow $share ('file-{0:d3}.txt' -f $_) })
    $fake.Items['X:\share\d01'] = @(1..120 | ForEach-Object { New-DocRow 'X:\share\d01' ('sub-{0:d3}.txt' -f $_) })
    $fake.Items['X:\other'] = @(New-DocRow 'X:\other' 'only.txt')
    $fake.Trees[$share] = @(1..40 | ForEach-Object { 'X:\share\d{0:d2}' -f $_ })
    $fake.Trees['X:\share\d01'] = @('X:\share\d01\a', 'X:\share\d01\b')
    $fake.Trees['X:\share\d02'] = @('X:\share\d02\a')
    Set-WtSetting 'docs.roots' @($share, 'X:\other'); Set-WtSetting 'docs.last' ''
    $view = New-WtTestView 'docs'
    $slot = [Windows.Controls.ContentControl]::new(); $slot.Focusable = $false
    $docParams = [Windows.Interop.HwndSourceParameters]::new('Docs stay test'); $docParams.WindowStyle = 0; $docParams.Width = 1000; $docParams.Height = 480
    $docSource = [Windows.Interop.HwndSource]::new($docParams); $docSource.RootVisual = $slot
    function Sync-DocView {
        for ($pass = 0; $pass -lt 2; $pass++) { $slot.UpdateLayout(); [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle) }
        $slot.UpdateLayout()
    }
    # 탭을 떠났다 다시 들어온다: 셸처럼 뗀 화면을 갱신(Refresh)한 뒤 다시 붙인다
    function Invoke-DocReturn { $slot.Content = [Windows.Controls.TextBlock]::new(); Sync-DocView; [void](& $addon.Refresh $view); $slot.Content = $view; Sync-DocView }
    function Wait-DocView { Wait-WtDocJobs; Sync-DocView }
    function Get-DocLook { & $docsModule { "$($script:ui.Status.Text)|$($script:ui.Empty.Visibility)|$($script:ui.EmptyText.Text)|$(if ($script:ui.CancelRead) { $script:ui.CancelRead.Visibility })" } }
    function Get-DocBar($Control) { Get-WtVisualChild $Control ([Windows.Controls.ScrollViewer]) }
    function Get-DocTop { $bar = Get-DocBar $docList; [string]$docList.Items[[int][Math]::Floor($bar.VerticalOffset)].Name }
    function Get-DocReads { $text = [Collections.Generic.List[string]]::new(); $one = ''; while ($fake.Reads.TryDequeue([ref]$one)) { $text.Add($one) }; $text -join ',' }
    function Update-DocTree { & $docsModule { Update-WtDocTree; Read-WtDocNodes $script:ui.Tree.Items }; Wait-DocView }
    function Set-DocGate([bool]$Open) { if ($Open) { [void]$fake.Gate.Set() } else { [void]$fake.Gate.Reset() } }
    try {
        $slot.Content = $view; [void](& $addon.Refresh $view); Wait-DocView
        $docList = & $docsModule { $script:ui.List }; $docTree = & $docsModule { $script:ui.Tree }
        $bar = Get-DocBar $docList
        # 느린 공유 폴더: 다시 읽는 동안에도 목록 · 스크롤 · 선택이 그대로이고 읽는 중인 것이 보인다
        $bar.ScrollToVerticalOffset(50); $docList.SelectedIndex = 55; Sync-DocView
        $row = $docList.ItemContainerGenerator.ContainerFromIndex(55); $held = $docList.Items[55]
        $before = "$($docList.Items.Count)|$($bar.VerticalOffset)|$($docList.SelectedItem.Name)"
        Set-DocGate $false; Invoke-DocReturn
        $during = "$($docList.Items.Count)|$($bar.VerticalOffset)|$($docList.SelectedItem.Name)"; $duringLook = Get-DocLook
        Set-DocGate $true; Wait-DocView
        $after = "$($docList.Items.Count)|$($bar.VerticalOffset)|$($docList.SelectedItem.Name)"; $afterLook = Get-DocLook
        $sameRow = [object]::ReferenceEquals($row, $docList.ItemContainerGenerator.ContainerFromIndex(55)) -and [object]::ReferenceEquals($held, $docList.Items[55])
        Assert-WtTest 'WPF 문서 다시 읽기: 느린 공유 폴더에 다시 들어와도 읽는 동안 · 읽은 뒤 목록 · 스크롤 · 선택이 그대로이고, 아래에 불러오는 중과 취소가 보인다' (
            $before -ceq '200|50|file-056.txt' -and $during -ceq $before -and $after -ceq $before -and $sameRow -and
            $duringLook -ceq '불러오는 중…|Collapsed||Visible' -and $afterLook -ceq '폴더 0 · 파일 200|Collapsed||Collapsed') "$before / $during / $after / $sameRow / $duringLook / $afterLook"
        # 바뀐 줄만 바꾼다: 위에서 하나 빠지고 둘 더해지고, 고른 줄의 크기가 바뀌고, 아래에서 하나 빠진다. 보던 맨 위 줄이 맨 위에 남는다
        $keep = $docList.Items[70]
        $rowsNow = [Collections.Generic.List[object]]::new(); foreach ($x in $fake.Items[$share]) { $rowsNow.Add($x) }
        $rowsNow.RemoveAt(149); $rowsNow[55] = New-DocRow $share 'file-056.txt' 999999 '2026-11-30 10:00'; $rowsNow.RemoveAt(9)
        $rowsNow.Insert(0, (New-DocRow $share 'aaa.txt')); $rowsNow.Insert(21, (New-DocRow $share 'file-020b.txt'))
        $fake.Items[$share] = $rowsNow.ToArray()
        $rowBox = $docList.ItemContainerGenerator.ContainerFromItem($docList.SelectedItem); [void]$rowBox.Focus(); Sync-DocView   # 화면이 낮으면 포커스를 준 줄이 보이게 스크롤된다. 보던 맨 위 줄은 그 뒤에 잰다
        $focused = [bool]$docList.IsKeyboardFocusWithin; $topBefore = Get-DocTop
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView
        $names = @($docList.Items | ForEach-Object Name)
        Assert-WtTest 'WPF 문서 다시 읽기: 바뀐 줄만 바꾼다(그대로인 줄은 같은 객체), 고른 줄과 보던 맨 위 줄 · 목록의 포커스가 그대로다' (
            $names.Count -eq 200 -and ($names -join ',') -ceq ((@($rowsNow) | ForEach-Object Name) -join ',') -and [object]::ReferenceEquals($keep, $docList.Items[$names.IndexOf($keep.Name)]) -and
            $docList.SelectedItem.Name -ceq 'file-056.txt' -and $docList.SelectedItem.Size -eq 999999 -and (Get-DocTop) -ceq $topBefore -and $focused -and $docList.IsKeyboardFocusWithin) "$($names.Count) / $($docList.SelectedItem.Name) $($docList.SelectedItem.Size) / $topBefore → $(Get-DocTop) / $focused $($docList.IsKeyboardFocusWithin)"
        # 다녀오는 사이 바뀌었고 바로 읽힌 때(로컬 폴더: 화면을 떼어 둔 채 결과가 들어온다)
        $rowsNow.Insert(3, (New-DocRow $share 'file-001b.txt')); $fake.Items[$share] = $rowsNow.ToArray(); $topAway = Get-DocTop
        Invoke-DocReturn; Wait-DocView
        Assert-WtTest 'WPF 문서 다시 읽기: 다녀오는 사이 폴더가 바뀌었어도 보던 맨 위 줄과 고른 줄이 그대로다' ($docList.Items.Count -eq 201 -and (Get-DocTop) -ceq $topAway -and $docList.SelectedItem.Name -ceq 'file-056.txt') "$($docList.Items.Count) / $topAway → $(Get-DocTop)"
        # 맨 위를 보고 있으면 맨 위에 새로 생긴 줄이 보인다. 보던 맨 위 줄이 없어지면 그다음 줄이 맨 위다. 아주 많이 바뀌어도 보던 줄을 지킨다
        $bar.ScrollToVerticalOffset(0); Sync-DocView
        $rowsNow.Insert(0, (New-DocRow $share '000.txt')); $fake.Items[$share] = $rowsNow.ToArray()
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView; $atTop = "$($bar.VerticalOffset)|$(Get-DocTop)"
        $bar.ScrollToVerticalOffset(80); Sync-DocView; $next = $docList.Items[81].Name
        $rowsNow.RemoveAt(80); $fake.Items[$share] = $rowsNow.ToArray()
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView; $topGone = (Get-DocTop) -ceq $next
        $topName = Get-DocTop
        foreach ($n in 1..300) { $rowsNow.Insert(0, (New-DocRow $share ('00-{0:d3}.txt' -f (301 - $n)))) }; $fake.Items[$share] = $rowsNow.ToArray()
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView; $manyTop = "$($docList.Items.Count)|$((Get-DocTop) -ceq $topName)|$($docList.SelectedItem.Name)"
        Assert-WtTest 'WPF 문서 다시 읽기: 맨 위면 새 줄이 보이고, 보던 줄이 없어지면 그다음 줄부터, 많이 바뀌어도 보던 줄과 고른 줄이 남는다' ($atTop -ceq '0|000.txt' -and $topGone -and $manyTop -ceq '501|True|file-056.txt') "$atTop / $topGone / $manyTop"
        # 다시 읽기를 못 하면 옛 목록을 두지 않는다(권한 · 끊김 · 취소). 다음에 읽으면 다시 보인다
        $fake.Errors[$share] = '네트워크 경로를 찾지 못했습니다.'
        Set-DocGate $false; & $docsModule { Show-WtDocFolder $script:current }; Sync-DocView; $waiting = $docList.Items.Count
        Set-DocGate $true; Wait-DocView; $failed = "$($docList.Items.Count)|$(Get-DocLook)"
        $fake.Errors.Clear(); & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView; $again = "$($docList.Items.Count)|$(Get-DocLook)"
        Set-DocGate $false; & $docsModule { Show-WtDocFolder $script:current }; Sync-DocView
        & $docsModule { if ($script:ui.CancelRead) { $script:ui.CancelRead.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) } else { Cancel-WtDocFolder } }
        $canceled = "$($docList.Items.Count)|$(Get-DocLook)"
        Set-DocGate $true; Wait-DocView; $late = $docList.Items.Count
        Assert-WtTest 'WPF 문서 다시 읽기: 못 읽거나 취소하면 옛 목록을 비우고 지금처럼 알리며, 취소한 조회가 나중에 채우지 않는다' ($waiting -eq 501 -and
            $failed -ceq '0|폴더 0 · 파일 0|Visible|폴더를 열지 못했습니다. 네트워크 경로를 찾지 못했습니다.|Collapsed' -and $again -ceq '501|폴더 0 · 파일 501|Collapsed||Collapsed' -and
            $canceled -ceq '0|폴더 0 · 파일 0|Visible|조회를 취소했습니다. 새로 고침으로 다시 시도하세요.|Collapsed' -and $late -eq 0) "$waiting / $failed / $again / $canceled / $late"
        # 다른 폴더로 옮기면 지금처럼 비우고, 늦게 온 옛 폴더의 다시 읽기가 새 폴더를 덮지 않는다
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView
        Set-DocGate $false; & $docsModule { Show-WtDocFolder $script:current }; & $docsModule { Show-WtDocFolder 'X:\other' }; Sync-DocView
        $moved = "$($docList.Items.Count)|$(Get-DocLook)"
        Set-DocGate $true; Wait-DocView; $movedAfter = @($docList.Items | ForEach-Object Name) -join ','
        Assert-WtTest 'WPF 문서 다시 읽기: 다른 폴더로 옮기면 비우고, 늦은 옛 결과가 덮지 않는다' ($moved -ceq '0|폴더 0 · 파일 0|Visible|불러오는 중…|Collapsed' -and $movedAfter -ceq 'only.txt') "$moved / $movedAfter"
        # 찾기: 다시 읽어도 찾던 글과 걸러진 목록이 남는다. 읽는 동안 찾기를 바꾸면 그 글로 다시 거른다. 바로 가기로 열면 찾기를 비운다
        & $docsModule { Show-WtDocFolder 'X:\share\d01' }; Wait-DocView
        & $docsModule { $script:ui.Filter.Text = 'sub-0'; $script:filterTimer.Stop(); Update-WtDocList }; Sync-DocView
        $bar.ScrollToVerticalOffset(30); Sync-DocView
        Set-DocGate $false; & $docsModule { Show-WtDocFolder $script:current }; Sync-DocView
        $filtered = "$(& $docsModule { $script:ui.Filter.Text })|$($docList.Items.Count)|$($bar.VerticalOffset)"
        & $docsModule { $script:ui.Filter.Text = 'sub-11'; $script:filterTimer.Stop(); Update-WtDocList }; Sync-DocView; $refiltered = $docList.Items.Count
        Set-DocGate $true; Wait-DocView; $filtered += " $refiltered $($docList.Items.Count)"
        & $docsModule { $script:ui.Filter.Text = 'sub-11'; $script:originalOpen = ${function:Open-WtDocEntry}; $script:opened = ''; function script:Open-WtDocEntry($Entry) { $script:opened = "$($Entry.Name)|$($script:ui.List.SelectedItem.Name)" }
            $script:originalStart = ${function:Start-WtWork}; function script:Start-WtWork { param($Script, $Session, $ArgumentList, $Key, $TimeoutMs, $OnDone, $Context, $Functions) if ($Key) { & $OnDone ([pscustomobject]@{ State = 'done'; Result = [IO.FileInfo]::new([string]$ArgumentList) }) } else { & $script:originalStart @PSBoundParameters } } }
        try { & $addon.OnOpen @{ Key = 'X:\share\d01\sub-100.txt' }; Wait-DocView } finally { & $docsModule { Set-Item function:script:Open-WtDocEntry $script:originalOpen; Remove-Item function:script:Start-WtWork } }
        $openedText = & $docsModule { "$($script:opened)|$($script:ui.Filter.Text)" }
        Assert-WtTest 'WPF 문서 다시 읽기: 찾던 글과 걸러진 목록 · 스크롤이 남고, 바로 가기로 열면 찾기를 비우고 그 줄을 고른다' ($filtered -ceq 'sub-0|99|30 10 10' -and $openedText -ceq 'sub-100.txt|sub-100.txt|') "$filtered / $openedText"
        # 옛 줄을 눌러 없는 파일을 열 때: 읽는 동안에도 누를 수 있고 지금과 같은 길(Open-WtPath -NotFound)로 간다
        & $docsModule { $script:testOpen = ''; function script:Open-WtPath { param($Path, $NotFound, [switch]$Reveal) $script:testOpen = "$Path|$NotFound" } }
        Set-DocGate $false; & $docsModule { Show-WtDocFolder $script:current }; Sync-DocView
        try { & $docsModule { Open-WtDocEntry ($script:ui.List.Items[0]) } } finally { & $docsModule { Remove-Item function:script:Open-WtPath } }
        Set-DocGate $true; Wait-DocView
        Assert-WtTest 'WPF 문서 다시 읽기: 읽는 동안 옛 줄을 열면 지금처럼 열기를 시도하고, 없으면 새로 고치라고 알린다' ((& $docsModule { $script:testOpen }) -ceq "X:\share\d01\sub-001.txt|찾을 수 없습니다. 옮기거나 지웠으면 새로 고침하세요.`nX:\share\d01\sub-001.txt") (& $docsModule { $script:testOpen })
        # 즐겨찾기: 해제한 줄은 다시 읽기를 기다리지 않고 바로 빠지고, 나머지 줄과 스크롤은 그대로다
        $fake.Items['*'] = @(1..60 | ForEach-Object { New-DocRow 'X:\pin' ('pin-{0:d2}.txt' -f $_) }); Set-WtSetting 'docs.pins' @($fake.Items['*'] | ForEach-Object Path)
        & $docsModule { Show-WtDocFolder '*' }; Wait-DocView
        $bar.ScrollToVerticalOffset(20); $docList.SelectedIndex = 24; Sync-DocView; $topPin = Get-DocTop
        Set-DocGate $false; & $docsModule { $script:ui.Pin.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }; Sync-DocView
        $pinned = "$($docList.Items.Count)|$((Get-DocTop) -ceq $topPin)|$(@($docList.Items | Where-Object Name -eq 'pin-25.txt').Count)"
        Set-DocGate $true; Wait-DocView; $pinned += " $($docList.Items.Count)|$((Get-DocTop) -ceq $topPin)"
        Assert-WtTest 'WPF 문서 즐겨찾기: 해제한 줄만 바로 빠지고 나머지 줄과 스크롤이 그대로다' ($pinned -ceq '59|True|0 59|True') $pinned
        # 순서가 바뀐 것도 그 줄만 옮긴다
        $pinRows = [Collections.Generic.List[object]]::new(); foreach ($x in @($fake.Items['*'] | Where-Object Name -ne 'pin-25.txt')) { $pinRows.Add($x) }
        $moving = $pinRows[40]; $pinRows.RemoveAt(40); $pinRows.Insert(2, $moving); $fake.Items['*'] = $pinRows.ToArray()
        $heldPin = @($docList.Items | Where-Object Name -ceq $moving.Name)[0]
        & $docsModule { Show-WtDocFolder '*' }; Wait-DocView
        Assert-WtTest 'WPF 문서 다시 읽기: 순서가 바뀌면 그 줄만 옮기고 보던 맨 위 줄은 그대로다' ([object]::ReferenceEquals($docList.Items[2], $heldPin) -and (@($docList.Items | ForEach-Object Name) -join ',') -ceq (@($pinRows | ForEach-Object Name) -join ',') -and (Get-DocTop) -ceq $topPin) (Get-DocTop)
        Set-WtSetting 'docs.pins' @()
        # 많은 줄: 그대로면 목록을 건드리지 않고(바뀜 알림 0), 보이는 줄만 만든 채다
        $fake.Items['X:\big'] = @(1..5000 | ForEach-Object { New-DocRow 'X:\big' ('big-{0:d4}.txt' -f $_) })
        & $docsModule { Show-WtDocFolder 'X:\big' }; Wait-DocView
        $bar.ScrollToVerticalOffset(2500); Sync-DocView
        $changes = @{ Count = 0 }
        $watchRows = [Collections.Specialized.NotifyCollectionChangedEventHandler]{ param($s, $e) $changes.Count++ }.GetNewClosure()
        ([Collections.Specialized.INotifyCollectionChanged]$docList.Items).add_CollectionChanged($watchRows)
        & $docsModule { Show-WtDocFolder $script:current }; Wait-DocView
        ([Collections.Specialized.INotifyCollectionChanged]$docList.Items).remove_CollectionChanged($watchRows)
        $realized = 0; for ($i = 0; $i -lt 5000; $i++) { if ($docList.ItemContainerGenerator.ContainerFromIndex($i)) { $realized++ } }
        Assert-WtTest 'WPF 문서 다시 읽기: 5천 줄이 그대로면 목록을 건드리지 않고 스크롤이 그대로이며, 보이는 줄만 만든 채다' ($changes.Count -eq 0 -and $bar.VerticalOffset -eq 2500 -and $realized -gt 0 -and $realized -lt 100) "$($changes.Count) / $($bar.VerticalOffset) / $realized"

        # ---- 폴더 트리 ----
        Set-WtSetting 'docs.last' ''
        & $docsModule { Show-WtDocFolder 'X:\share' -SelectTree }; Wait-DocView
        $rootNode = $docTree.Items[1]; $rootNode.IsExpanded = $true; Wait-DocView
        $d01 = $rootNode.Items[0]; $d01.IsExpanded = $true; Wait-DocView
        $d01.Items[0].IsSelected = $true; Wait-DocView   # X:\share\d01\a 를 연다
        $treeBar = Get-DocBar $docTree; $treeBar.ScrollToVerticalOffset(300); Sync-DocView
        $treeBefore = $treeBar.VerticalOffset
        function Get-DocTreeLook { "$([object]::ReferenceEquals($rootNode, $docTree.Items[1]))|$([object]::ReferenceEquals($d01, $rootNode.Items[0]))|$($rootNode.IsExpanded)$($d01.IsExpanded)|$($docTree.SelectedItem.Tag.Path)|$($treeBar.VerticalOffset -eq $treeBefore)" }
        [void](Get-DocReads)
        Set-DocGate $false; Invoke-DocReturn; $treeDuring = Get-DocTreeLook
        Set-DocGate $true; Wait-DocView; $treeAfter = Get-DocTreeLook; $reads = Get-DocReads
        Assert-WtTest 'WPF 문서 트리: 폴더 목록이 그대로면 다시 들어와도 다시 만들지 않는다(펼침 · 선택 · 스크롤). 펼쳐 둔 폴더만 뒤에서 다시 읽는다' (
            $treeBefore -gt 100 -and $treeDuring -ceq 'True|True|TrueTrue|X:\share\d01\a|True' -and $treeAfter -ceq $treeDuring -and
            $reads -ceq 'folder X:\share\d01\a,tree X:\share,tree X:\share\d01') "$treeBefore / $treeDuring / $treeAfter / $reads"
        # 하위 폴더가 생기고 없어지면 그 줄만 바뀐다. 이름 순 자리에 끼운다
        $d03 = $rootNode.Items[2]; $d05 = $rootNode.Items[4]
        $fake.Trees[$share] = @(@($fake.Trees[$share] | Where-Object { $_ -cne 'X:\share\d04' }) + 'X:\share\d02b' | Sort-Object)
        Invoke-DocReturn; Wait-DocView
        $children = @($rootNode.Items | ForEach-Object { Split-Path $_.Tag.Path -Leaf }) -join ','
        Assert-WtTest 'WPF 문서 트리: 하위 폴더가 생기거나 없어지면 그 줄만 바뀌고 나머지 줄 · 펼침 · 선택은 그대로다' (
            $children.StartsWith('d01,d02,d02b,d03,d05,') -and $rootNode.Items.Count -eq 40 -and [object]::ReferenceEquals($d03, $rootNode.Items[3]) -and [object]::ReferenceEquals($d05, $rootNode.Items[4]) -and
            $d01.IsExpanded -and $docTree.SelectedItem.Tag.Path -ceq 'X:\share\d01\a') "$children / $($docTree.SelectedItem.Tag.Path)"
        # 고른 폴더가 없어지면 그 줄이 빠지고, WPF가 대신 고르는 위 폴더를 열지 않는다(고른 것이 없어 위 폴더를 눌러 열 수 있다)
        $fake.Trees['X:\share\d01'] = @('X:\share\d01\b'); $fake.Errors['X:\share\d01\a'] = '경로를 찾을 수 없습니다.'
        [void](Get-DocReads)
        Set-WtSetting 'docs.last' ''; Update-DocTree   # 목록은 그대로 두고 트리만
        $goneLook = "$($d01.Items.Count)|$(& $docsModule { $script:current })|$($null -eq $docTree.SelectedItem)|$(Get-DocReads)"
        $d01.IsSelected = $true; Wait-DocView; $goneLook += "|$(& $docsModule { $script:current })"
        $fake.Errors.Clear()
        Assert-WtTest 'WPF 문서 트리: 고른 폴더가 없어지면 그 줄만 빠지고 다른 폴더를 멋대로 열지 않으며, 위 폴더를 눌러 열 수 있다' ($goneLook -ceq '1|X:\share\d01\a|True|tree X:\share,tree X:\share\d01|X:\share\d01') $goneLook
        # 맨 위 폴더를 더하고 빼면 그 줄만 바뀐다
        Set-WtSetting 'docs.roots' @($share, 'X:\new', 'X:\other'); Update-DocTree
        $addedRoots = "$(@($docTree.Items | ForEach-Object { $_.Tag.Path }) -join ',')|$([object]::ReferenceEquals($rootNode, $docTree.Items[1]))|$($d01.IsExpanded)|$($docTree.SelectedItem.Tag.Path)"
        $docTree.Items[2].IsSelected = $true; Wait-DocView
        $canRemove = & $docsModule { $script:ui.RemoveRoot.IsEnabled; Remove-WtDocRoot }; Wait-DocView
        $removedRoots = "$canRemove|$(@($docTree.Items | ForEach-Object { $_.Tag.Path }) -join ',')|$([object]::ReferenceEquals($rootNode, $docTree.Items[1]))|$($d01.IsExpanded)|$(& $docsModule { $script:current })|$($docTree.SelectedItem.Tag.Path)|$(& $docsModule { $script:ui.RemoveRoot.IsEnabled })"
        Set-WtSetting 'docs.roots' @('X:\other', $share); Update-DocTree
        $orderRoots = "$(@($docTree.Items | ForEach-Object { $_.Tag.Path }) -join ',')"
        Set-WtSetting 'docs.roots' @($share, 'X:\other'); Update-DocTree
        Assert-WtTest 'WPF 문서 트리: 맨 위 폴더를 더하고 빼고 순서를 바꾸면 그 줄만 바뀌고 나머지 펼침은 그대로다' (
            $addedRoots -ceq '*,X:\share,X:\new,X:\other|True|True|X:\share\d01' -and $removedRoots -ceq 'True|*,X:\share,X:\other|True|True|*|*|False' -and $orderRoots -ceq '*,X:\other,X:\share') "$addedRoots / $removedRoots / $orderRoots"
        # 접어 둔 폴더는 다시 읽지 않다가 펼칠 때 다시 읽는다. 하위 폴더가 없어 펼칠 것이 없던 폴더는 다시 펼칠 수 있다
        $rootNode = $docTree.Items[1]; $rootNode.IsExpanded = $true; Wait-DocView
        $d01 = $rootNode.Items[0]; $d02 = $rootNode.Items[1]; $d03 = $rootNode.Items[3]
        $d02.IsExpanded = $true; $d03.IsExpanded = $true; Wait-DocView
        $d02.IsExpanded = $false; $d03.IsExpanded = $false; Sync-DocView; [void](Get-DocReads)
        $fake.Trees['X:\share\d02'] = @('X:\share\d02\a', 'X:\share\d02\c'); $fake.Trees['X:\share\d03'] = @('X:\share\d03\new')
        Update-DocTree
        $closed = "$((Get-DocReads) -notmatch 'd02|d03')|$($d02.Items.Count)|$($d03.HasItems)"
        $d02.IsExpanded = $true; $d03.IsExpanded = $true; Wait-DocView
        $closed += "|$($d02.Items.Count)|$($d03.Items[0].Tag.Path)"
        Assert-WtTest 'WPF 문서 트리: 접어 둔 폴더는 펼칠 때 다시 읽고, 비어 있던 폴더도 다시 펼칠 수 있다' ($closed -ceq 'True|1|True|2|X:\share\d03\new') $closed
        # 다시 읽지 못하면 옛 하위 폴더를 두지 않고 지금처럼 알리며, 다음에 들어올 때 다시 읽는다
        $fake.Errors['X:\share\d02'] = '액세스가 거부되었습니다.'
        Update-DocTree
        $treeFail = "$($d02.Items.Count)|$($d02.Items[0])|$($d02.ToolTip)"
        $fake.Errors.Clear(); Update-DocTree
        $treeFail += "|$(@($d02.Items | ForEach-Object { $_.Tag.Path }) -join ',')|$($d02.ToolTip)"
        Assert-WtTest 'WPF 문서 트리: 다시 읽지 못한 폴더는 지금처럼 알리고 옛 줄을 두지 않으며, 다음에 다시 읽는다' ($treeFail -ceq '1|읽지 못했습니다. 접었다 다시 펼치세요.|액세스가 거부되었습니다.|X:\share\d02\a,X:\share\d02\c|X:\share\d02') $treeFail
        # 다시 읽기는 한 번에 하나만 돈다(응답 없는 공유 폴더에서 조회 자리를 잡아먹지 않게). 새로 펼친 폴더는 기다리지 않는다
        Set-DocGate $false
        & $docsModule { Update-WtDocTree; Read-WtDocNodes $script:ui.Tree.Items }; $active1 = & $docsModule { @($script:jobs | Where-Object { $_.Request.Action -eq 'tree' -and -not $_.Request.Cancel.Value }).Count }
        $rootNode.Items[5].IsExpanded = $true
        $active2 = & $docsModule { @($script:jobs | Where-Object { $_.Request.Action -eq 'tree' -and -not $_.Request.Cancel.Value } | ForEach-Object { $_.Request.Path }) -join ',' }
        & $docsModule { for ($n = 0; $n -lt 12; $n++) { Update-WtDocTree; Read-WtDocNodes $script:ui.Tree.Items } }
        $piled = & $docsModule { $script:jobs.Count }
        & $docsModule { Show-WtDocFolder 'X:\other' }
        $openWhile = & $docsModule { @($script:jobs | Where-Object { $_.Key -eq 'folder' -and -not $_.Request.Cancel.Value }).Count }
        Set-DocGate $true; Wait-DocView
        Assert-WtTest 'WPF 문서 트리: 응답 없는 공유 폴더에서 여러 번 다시 들어와도 조회가 8개를 넘지 않고, 다시 읽기는 한 번에 하나, 새로 펼친 폴더는 기다리지 않는다' (
            $active1 -eq 1 -and $active2 -ceq "X:\share,$($rootNode.Items[5].Tag.Path)" -and $piled -le 8 -and $openWhile -le 1 -and ((@($docList.Items | ForEach-Object Name) -join ',') -ceq 'only.txt')) "$active1 / $active2 / $piled / $openWhile"
        # 새 폴더가 많이 생겨도 한 차례에 모두 만들지 않는다
        $fake.Trees[$share] = @(@($fake.Trees[$share]) + @(1..200 | ForEach-Object { 'X:\share\n{0:d3}' -f $_ }) | Sort-Object)
        $state = & $docsModule {
            param($node, $paths)
            $count = $node.Items.Count
            Set-WtDocResult @{ Key = 'tree:X:\share'; Generation = $script:treeGeneration; Context = $node } @{ Items = $paths; Error = $null }
            Complete-WtDocTreeBatch
            "$($node.Items.Count - $count)|$($script:treeBatches.Count)"
        } $rootNode $fake.Trees[$share]
        Wait-DocView
        Assert-WtTest 'WPF 문서 트리: 하위 폴더가 많이 생겨도 작은 묶음으로 나눠 끼운다' ([int]($state -split '\|')[0] -gt 0 -and [int]($state -split '\|')[0] -le 32 -and ($state -split '\|')[1] -eq '1' -and $rootNode.Items.Count -eq 240 -and
            (@($rootNode.Items | ForEach-Object { $_.Tag.Path }) -join ',') -ceq (@($fake.Trees[$share]) -join ',')) "$state / $($rootNode.Items.Count)"
        # 새로 생긴 폴더로 들어가면 다시 읽은 뒤 트리가 찾아간다
        $fake.Trees['X:\share\d05'] = @('X:\share\d05\x'); $d05 = @($rootNode.Items | Where-Object { $_.Tag.Path -ceq 'X:\share\d05' })[0]
        $d05.IsExpanded = $true; Wait-DocView
        $fake.Trees['X:\share\d05'] = @('X:\share\d05\x', 'X:\share\d05\y'); $fake.Items['X:\share\d05\y'] = @(New-DocRow 'X:\share\d05\y' 'y.txt')
        Set-WtSetting 'docs.last' 'X:\share\d05\y'
        Set-DocGate $false; & $docsModule { Update-WtDocsView }; Set-DocGate $true; Wait-DocView
        Assert-WtTest 'WPF 문서 트리: 새로 생긴 폴더를 열면 다시 읽은 뒤 트리가 찾아간다' ((& $docsModule { $script:current }) -ceq 'X:\share\d05\y' -and $docTree.SelectedItem.Tag.Path -ceq 'X:\share\d05\y') "$($docTree.SelectedItem.Tag.Path)"
    } finally {
        Set-DocGate $true; Wait-WtDocJobs
        $slot.Content = $null; $docSource.RootVisual = $null; $docSource.Dispose()
        Set-WtSetting 'docs.roots' @(); Set-WtSetting 'docs.last' ''; Set-WtSetting 'docs.pins' @()
        & $docsModule { param($worker) $script:worker = $worker } $originalWorker
        [AppDomain]::CurrentDomain.SetData('WtDocFake', $null)
    }

    # 실제 문서 조회 → 셸 정리 → 전용 프로세스 종료를 한 번에 본다. 창·실제 공유 폴더는 사용하지 않는다.
    # 대조 프로세스는 마지막 종료 호출을 빼서 같은 막힌 조회가 정말 프로세스를 붙잡는지도 확인한다.
    $exitScript = Join-Path $test.Root 'docs-exit-child.ps1'
    @'
param($Source, $App, $Marker, $Mode)
$ErrorActionPreference = 'Stop'
. (Join-Path $Source 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $Source 'addons/docs/Docs.psm1') -Force -DisableNameChecking
if (-not (Test-WtTestWpf)) { exit 30 }
Set-WtAppRoot $App; Initialize-WtSettings
$view = New-WtTestView docs
$gate = New-WtTestGate
& (Get-Module Docs) { param($hang) $script:worker = $hang } $wtTestHang
& (Get-Module Docs) { Show-WtDocFolder '\\wt-test\hang\folder' }
if (-not $gate.Entered.WaitOne(10000)) { [Environment]::Exit(31) }
$watch = [Diagnostics.Stopwatch]::StartNew()
$closed = & (Get-Module Shell) { Stop-WtApp }
$closeMs = $watch.ElapsedMilliseconds
$work = Get-WtWorkInfo
[IO.File]::WriteAllText($Marker, (ConvertTo-Json -Compress -InputObject @{ Pid=$PID; Closed=$closed; CloseMs=$closeMs; Running=$work.Running; Abandoned=$work.Abandoned }))
if ($Mode -eq 'own') { Exit-WtOwnProcess -ScriptPath $PSCommandPath }
'@ | Set-Content -LiteralPath $exitScript -Encoding utf8
    foreach ($mode in 'own', 'control') {
        $childRoot = Join-Path $test.Root "exit-$mode"
        $childApp = Join-Path $childRoot 'app'; $childData = Join-Path $childRoot 'data'; $marker = Join-Path $childRoot 'closed.json'
        [void][IO.Directory]::CreateDirectory($childApp); [void][IO.Directory]::CreateDirectory($childData)
        [IO.File]::WriteAllText((Join-Path $childApp 'datapath.txt'), $childData)
        $info = [Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
        foreach ($arg in '-NoProfile', '-NonInteractive', '-STA', '-File', $exitScript, $wtTestWpfRoot, $childApp, $marker, $mode) { $info.ArgumentList.Add($arg) }
        $info.UseShellExecute = $false; $info.CreateNoWindow = $true
        $child = [Diagnostics.Process]::Start($info)
        try {
            $ready = [Diagnostics.Stopwatch]::StartNew()
            while (-not [IO.File]::Exists($marker) -and -not $child.HasExited -and $ready.ElapsedMilliseconds -lt 15000) { Start-Sleep -Milliseconds 25 }
            if (-not [IO.File]::Exists($marker)) { throw '문서 종료 검사 자식이 정리 결과를 남기지 않았습니다.' }
            $closedState = Get-Content -LiteralPath $marker -Raw | ConvertFrom-Json
            $exited = $child.WaitForExit($(if ($mode -eq 'own') { 5000 } else { 1000 }))
            Assert-WtTest "문서 프로세스 종료($mode): 응답 없는 조회를 버린 뒤 전용 종료 여부" (
                $closedState.Pid -eq $child.Id -and $closedState.Closed -eq $true -and $closedState.CloseMs -lt 1000 -and
                $closedState.Running -eq 0 -and $closedState.Abandoned -ge 1 -and
                $(if ($mode -eq 'own') { $exited -and $child.ExitCode -eq 0 } else { -not $exited })) "(정리 $($closedState.CloseMs)ms · 종료 $exited)"
        } finally {
            if (-not $child.HasExited) { $child.Kill(); [void]$child.WaitForExit(5000) }
            $child.Dispose()
        }
    }
} finally {
    & $docsModule { Stop-WtDocs }
    Remove-WtTestData $test
}
