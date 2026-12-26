<#
.SYNOPSIS
    임시 폴더에서 두 번 빌드해 모듈형 배포 파일과 zip, 탭 탈착, 기존 데이터 읽기를 검사한다.
.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/tests/Test-Bundle.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param(
    [Parameter(DontShow)][string]$ProbeDir,
    [Parameter(DontShow)][string]$ExpectedTabs
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'TestKit.ps1')
$root = Split-Path $PSScriptRoot -Parent

if ($ProbeDir) {
    [Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
    # 자식 프로세스에서 실제 진입 파일의 로더만 실행한다. 앱 창과 트레이는 만들지 않는다.
    $data = Join-Path (Split-Path $ProbeDir -Parent) 'data'
    if ([IO.File]::ReadAllText((Join-Path $ProbeDir 'datapath.txt')).Trim() -cne $data) { throw '임시 데이터 경로가 다릅니다.' }
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Windows.Forms, System.Drawing
    . (Join-Path $ProbeDir 'probe-loader.ps1')
    Set-WtAppRoot $ProbeDir
    Assert-WtTest '배포본이 임시 datapath.txt를 사용한다' ((Get-WtDataRoot) -ceq $data)
    $ids = @(Get-WtAddon | ForEach-Object Id | Sort-Object)
    Assert-WtTest "등록된 탭 $ExpectedTabs" (($ids -join ',') -ceq $ExpectedTabs) ($ids -join ',')
    if ('probe-quick' -in $ids) {
        $proxy=Get-WtQuickCapture
        Assert-WtTest '빠른 적기 메타 정보만 조회할 때는 아직 불러오지 않는다' (
            $proxy.Id -ceq 'probe-quick' -and $proxy.Lazy -and $proxy.QuickCapture.Name -ceq '시험 적기' -and !$global:wtLazyProbe)
        & $proxy.QuickCapture.Open
        & (Get-WtQuickCapture).QuickCapture.Open
        Assert-WtTest '빠른 적기 프록시 · 첫 요청만 로드하고 다음 요청에도 같은 등록 사용' (
            !$proxy.Lazy -and $global:wtLazyProbe.Loaded -eq 1 -and $global:wtLazyProbe.Opened -eq 2)
    }
    $memo=Get-WtAddon -Id 'memo'
    Assert-WtTest '기본 코어와 등록 정보만 불러오면 마크다운 모듈이 없다' (
        !(Get-Module WorkTool.Highlight,WorkTool.Markdown,WorkTool.Mermaid) -and !(Get-Command ConvertTo-WtMarkdownModel -ErrorAction Ignore))
    $source=Get-WtRelatedSource -Page 'memo'
    Assert-WtTest '관련 버튼과 틀은 메타 정보만으로 준비한다' (
        $memo.Lazy -and $source.Name -ceq '메모' -and ($source.Templates.Id -join ',') -ceq 'blank,call' -and $source.Edit -is [scriptblock])
    if ('schedule' -in $ids) {
        $module=Get-Module 'WorkTool.addon.schedule.Schedule'
        [void](& $module { Get-WtScheduleLinkRows @() })
        Assert-WtTest '연결이 없는 일정은 관련 출처를 연쇄 로드하지 않는다' (
            $memo.Lazy -and !(Get-Module 'WorkTool.addon.memo.*') -and ('workflows' -notin $ids -or (Get-WtAddon -Id 'workflows').Lazy))
    }
    $hits=@(& $source.Find ([string[]]@('old1','gone')))
    $markdown = Get-Module WorkTool.Markdown
    Import-WtMarkdownCore
    Assert-WtTest '메모 자료 준비 전에 마크다운을 한 번만 불러온다' (
        $markdown -and [object]::ReferenceEquals($markdown,(Get-Module WorkTool.Markdown)) -and
        (Get-Module WorkTool.Highlight) -and (Get-Module WorkTool.Mermaid))
    Assert-WtTest '관련 조회에서 필요한 탭만 로드해 기존 항목과 없는 키를 구분한다' (
        !$memo.Lazy -and $hits.Count -eq 2 -and $hits[0].Title -ceq '기존 메모' -and $hits[1].Missing)
    $values = @(Get-WtValueSource | Where-Object Parent -CEQ 'workflows')
    $frame = Get-WtAddon -Id workflows
    $parts = @(Get-WtPart -Parent workflows -All | Sort-Object Id)
    if ($frame) {
        $expectedParts = @(Get-ChildItem (Join-Path $ProbeDir 'addons/workflows/*.psm1') -File | ForEach-Object BaseName | Sort-Object)
        Assert-WtTest '모듈을 열거할 때 틀과 각 모듈은 선언만 읽는다' (
            ($parts.Id -join ',') -ceq ($expectedParts -join ',') -and $frame.Lazy -and $frame.Lazy.Files.Count -eq 1 -and
            !@($parts | Where-Object { !$_.Lazy }).Count -and !(Get-Module 'WorkTool.addon.workflows*'))
        if ('shares' -in $expectedParts) {
            $version = Get-WtRegistrationVersion
            $owner = Get-WtPart workflows shares
            Assert-WtTest '값을 요청하면 해당 모듈만 불러오고 화면과 스타일은 만들지 않는다' (
                $values.Count -ge 1 -and $values[0].PartId -ceq 'shares' -and !@(& $values[0].Find '').Count -and
                $frame.Lazy -and !$owner.Lazy -and !@($parts | Where-Object { !$_.Lazy -and $_.Id -ne $owner.Id }).Count -and
                (Get-WtRegistrationVersion) -eq $version -and !(& (Get-Module WorkTool.Ui) { $script:styles }))
        } else { Assert-WtTest '제거한 모듈의 값 공급자는 없다' (!$values.Count) }
    } else {
        Assert-WtTest '부모 파일이 없는 모듈은 등록하거나 불러오지 않는다' (
            !$parts.Count -and !$values.Count -and !(Get-Module 'WorkTool.addon.workflows*'))
    }
    foreach ($id in $ids) {
        $addon=Get-WtAddon -Id $id
        $beforeMeta="$($addon.Title)|$($addon.Icon)|$($addon.Group)|$($addon.Order)"
        $resolved=Import-WtAddon $id
        Assert-WtTest "등록 정보와 첫 호출 결과 일치 · $id" (
            !$resolved.Lazy -and [object]::ReferenceEquals($addon,$resolved) -and
            $beforeMeta -ceq "$($resolved.Title)|$($resolved.Icon)|$($resolved.Group)|$($resolved.Order)")
    }
    foreach ($part in @(Get-WtPart -All)) {
        $beforeMeta="$($part.Title)|$($part.Icon)|$($part.Order)|$($part.KeyPrefix -join ',')"
        $resolved=Import-WtPart $part.Parent $part.Id
        Assert-WtTest "모듈 선언과 등록 일치 $($part.Id)" (
            !$resolved.Lazy -and [object]::ReferenceEquals($resolved,$part) -and
            $beforeMeta -ceq "$($resolved.Title)|$($resolved.Icon)|$($resolved.Order)|$($resolved.KeyPrefix -join ',')")
    }
    $owners = @{}
    foreach ($module in Get-Module 'WorkTool.*') {
        foreach ($fn in $module.ExportedFunctions.Keys) {
            if ($owners.ContainsKey($fn)) { throw "$fn 함수 중복: $($owners[$fn]), $($module.Name)" }
            $owners[$fn] = $module.Name
        }
    }
    $entry = Join-Path $ProbeDir 'Start-WorkTool.ps1'
    & (Get-Module WorkTool.Shell) { param($path) $script:entryPath = $path } $entry
    $target = Get-WtLaunchTarget
    Assert-WtTest '실행 보조 없이도 경량 진입 파일을 부른다' ($target.Fast -and $target.File -ceq $entry)
    Assert-WtTest '기존 settings.json을 읽는다' ((Get-WtSetting 'work.start') -ceq '07:45')
    $memos = @(Get-WtMemoItems)
    Assert-WtTest '기존 memo.json의 ID · 제목 · 본문을 읽는다' (
        $memos.Count -eq 1 -and $memos[0].id -ceq 'old1' -and $memos[0].title -ceq '기존 메모' -and $memos[0].body -ceq '원래 본문 #백업')
    if ('workflows' -notin $ids) {
        $null = Get-WtHomeCards
        $calendar = Get-WtCalendarItems -From '2026-01-01' -To '2026-01-01'
        Assert-WtTest '홈 카드와 달력 조회에 빠진 탭이 필요하지 않다' ($calendar.Success -and $calendar.Errors.Count -eq 0)
    }
    return
}

function Test-BundleSyntax([string]$Path) {
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$errors)
    if ($errors.Count) { throw "$Path 문법 오류: $($errors[0].Message)" }
    $dynamic = $ast.Find({
        param($node)
        ($node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -in 'Invoke-Expression', 'iex') -or
        ($node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $node.Static -and
            $node.Expression.TypeName.Name -match '^(System\.Management\.Automation\.)?scriptblock$' -and $node.Member.Value -eq 'Create')
    }, $true)
    if ($dynamic) { throw "$Path 동적 실행: $($dynamic.Extent.Text)" }
}

function Invoke-BundleProbe([string]$Dir, [string[]]$Ids) {
    [IO.File]::WriteAllText((Join-Path $Dir 'datapath.txt'), $data)
    $entry = [IO.File]::ReadAllText((Join-Path $Dir 'Start-WorkTool.ps1'))
    $region = [regex]::Match($entry, '(?ms)^#region 모듈 불러오기.*?^#endregion\b')
    if (-not $region.Success) { throw '진입 파일에 로더가 없습니다.' }
    [IO.File]::WriteAllText((Join-Path $Dir 'probe-loader.ps1'), "`$progress = { }`n$($region.Value)")
    $info = [Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
    $info.WorkingDirectory = $Dir
    $info.UseShellExecute = $false
    $info.CreateNoWindow = $true
    $info.RedirectStandardError = $true
    $info.StandardErrorEncoding = [Text.Encoding]::UTF8
    foreach ($arg in @('-NoProfile', '-STA', '-File', $PSCommandPath, '-ProbeDir', $Dir, '-ExpectedTabs', (($Ids | Sort-Object) -join ','))) {
        $info.ArgumentList.Add($arg)
    }
    $process = [Diagnostics.Process]::Start($info)
    try {
        $err = $process.StandardError.ReadToEndAsync()
        if (-not $process.WaitForExit(60000)) {
            $process.Kill(); $process.WaitForExit()
            throw '배포본 모듈 로드 시간 초과'
        }
        if ($process.ExitCode) { throw "배포본 모듈 검사 실패: $($err.GetAwaiter().GetResult())" }
    } finally { $process.Dispose() }
}

$tmp = Join-Path ([IO.Path]::GetTempPath()) ('wt-bundle-' + [guid]::NewGuid().ToString('N'))
$dist = Join-Path $tmp 'dist'
$zipPath = Join-Path $tmp 'worktool.zip'
$build = Join-Path $root 'build/Build-Bundle.ps1'
$tabs = @(Get-ChildItem (Join-Path $root 'addons') -Directory | ForEach-Object Name | Sort-Object)
$entries = @('Start-WorkTool.ps1', 'WorkTool-Core.psm1', 'WorkTool-Markdown.psm1') + @($tabs | ForEach-Object { "addons/$_.psm1" })
$entries += @(foreach ($tab in $tabs) {
    foreach ($dir in Get-ChildItem (Join-Path $root "addons/$tab") -Directory) {
        $main = Join-Path $dir.FullName "$($dir.Name).psm1"
        if ([IO.File]::Exists($main) -and (Get-Content -LiteralPath $main -TotalCount 1) -clike '# @wt-part *') { "addons/$tab/$($dir.Name).psm1" }
    }
})
try {
    & $build -OutDir $dist -ZipPath $zipPath
    $paths = @($entries | ForEach-Object { Join-Path $dist $_ }) + $zipPath
    $first = @(Get-FileHash -Algorithm SHA256 -LiteralPath $paths | ForEach-Object Hash)
    [IO.File]::WriteAllText((Join-Path $dist 'addons/removed.psm1'), '# 이전 탭')
    [IO.File]::WriteAllText((Join-Path $dist 'addons/workflows/removed.psm1'), '# 이전 모듈')
    & $build -OutDir $dist -ZipPath $zipPath
    $second = @(Get-FileHash -Algorithm SHA256 -LiteralPath $paths | ForEach-Object Hash)
    Assert-WtTest '두 빌드의 각 배포 파일과 zip SHA-256이 같다' (($first -join ',') -ceq ($second -join ','))

    $actual = @(Get-ChildItem $dist -Recurse -File | ForEach-Object { [IO.Path]::GetRelativePath($dist, $_.FullName).Replace('\', '/') })
    Assert-WtTest '진입 파일, 코어, 탭과 모듈별 파일만 남는다' (-not (Compare-Object $entries $actual -CaseSensitive))
    $entry = Get-Item (Join-Path $dist 'Start-WorkTool.ps1')
    Assert-WtTest '진입 파일이 30 KB 미만이고 원본과 같다' ($entry.Length -lt 30KB -and
        [IO.File]::ReadAllText($entry.FullName) -ceq [IO.File]::ReadAllText((Join-Path $root $entry.Name)).Replace("`r`n", "`n"))

    $scripts = [IO.Path]::GetFullPath((Join-Path $root '../../../scripts'))
    $examples = @(Get-ChildItem $scripts -Filter '*.ps1' -File -Recurse | ForEach-Object {
        'scripts/' + [IO.Path]::GetRelativePath($scripts, $_.FullName).Replace('\', '/')
    })
    $zipEntries = $entries + @('Start-WorkTool.cmd', 'Start-WorkTool-Launcher.ps1') + $examples
    $zip = [IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        Assert-WtTest 'zip에 실행 보조 · 배포 파일 · 모든 예제 스크립트가 있다' (-not (Compare-Object $zipEntries $zip.Entries.FullName -CaseSensitive))
        foreach ($item in $zip.Entries) {
            if ($item.LastWriteTime.DateTime -ne [datetime]'2026-01-01') { throw "$($item.FullName) zip 시각 오류" }
        }
    } finally { $zip.Dispose() }
    $unpacked = Join-Path $tmp 'unpacked'
    [IO.Compression.ZipFile]::ExtractToDirectory($zipPath, $unpacked)
    foreach ($name in $zipEntries) {
        $path = Join-Path $unpacked $name
        if ($name -in $entries -and (Get-FileHash -LiteralPath $path).Hash -cne (Get-FileHash -LiteralPath (Join-Path $dist $name)).Hash) {
            throw "zip 내용이 배포 폴더와 다릅니다: $name"
        }
        $bytes = [IO.File]::ReadAllBytes($path)
        $body = [Text.UTF8Encoding]::new($false, $true).GetString($bytes)
        if ($body.StartsWith([string][char]0xfeff, [StringComparison]::Ordinal)) { throw "UTF-8 BOM: $name" }
        if ($name -like 'scripts/*' -or $name -like '*.cmd') { $body = $body.Replace("`r`n", '') }
        else { $body = $body.Replace("`n", '') }
        if ($body -match '[\r\n]') { throw "줄바꿈 오류: $name" }
        if ($name -notlike '*.cmd') { Test-BundleSyntax $path }
    }
    Write-Host 'PASS 배포 파일과 zip의 구문 · 동적 실행 금지 · 인코딩 · 줄바꿈'

    if ($IsWindows) {
        $data = Join-Path $tmp 'data'
        [void][IO.Directory]::CreateDirectory($data)
        Copy-Item (Join-Path $root 'addons/memo/fixtures/memo-main.json') (Join-Path $data 'memo.json')
        [IO.File]::WriteAllText((Join-Path $data 'settings.json'), '{"schema":1,"values":{"work.start":"07:45"}}')
        $before = @(Get-FileHash -LiteralPath (Join-Path $data 'memo.json'), (Join-Path $data 'settings.json') | ForEach-Object Hash)
        Invoke-BundleProbe $dist $tabs
        $partial = Join-Path $tmp 'partial'
        [void][IO.Directory]::CreateDirectory((Join-Path $partial 'addons'))
        foreach ($name in 'Start-WorkTool.ps1', 'WorkTool-Core.psm1', 'WorkTool-Markdown.psm1', 'addons/home.psm1', 'addons/memo.psm1') {
            Copy-Item -LiteralPath (Join-Path $dist $name) -Destination (Join-Path $partial $name)
        }
        $partDir = Join-Path $partial 'addons/workflows'
        [void][IO.Directory]::CreateDirectory($partDir)
        Copy-Item (Join-Path $dist 'addons/workflows/shares.psm1') $partDir
        Invoke-BundleProbe $partial @('home', 'memo')
        Remove-Item -LiteralPath (Join-Path $partDir 'shares.psm1')
        Copy-Item (Join-Path $dist 'addons/workflows.psm1') (Join-Path $partial 'addons')
        Invoke-BundleProbe $partial @('home', 'memo', 'workflows')
        Copy-Item (Join-Path $dist 'addons/workflows/shares.psm1') $partDir
        [IO.File]::WriteAllText((Join-Path $partial 'addons/sample-extra.psm1'), "Register-WtAddon -Id 'sample-extra' -Title '추가 탭' -NewView { [Windows.Controls.Border]::new() }")
        Invoke-BundleProbe $partial @('home', 'memo', 'workflows', 'sample-extra')
        Remove-Item -LiteralPath (Join-Path $partial 'addons/workflows.psm1')
        $captureSource=@(
            '# @wt-addon {"id":"probe-quick","title":"시험","icon":57612,"order":1,"group":"임시","quickCapture":true,"captureName":"시험 적기","captureKey":"Ctrl + Shift + M"}'
            '$global:wtLazyProbe=@{Loaded=1; Opened=0}'
            'Register-WtAddon -Id "probe-quick" -Title "시험" -Icon 57612 -Order 1 -Group "임시" -NewView { [Windows.Controls.Border]::new() } -QuickCapture @{Name="시험 적기"; Key="Ctrl + Shift + M"; Open={ $global:wtLazyProbe.Opened++ }}'
        ) -join "`n"
        [IO.File]::WriteAllText((Join-Path $partial 'addons/probe-quick.psm1'),$captureSource)
        Invoke-BundleProbe $partial @('home','memo','sample-extra','probe-quick')
        $after = @(Get-FileHash -LiteralPath (Join-Path $data 'memo.json'), (Join-Path $data 'settings.json') | ForEach-Object Hash)
        Assert-WtTest '탭을 빼고 더해도 기존 메모와 설정 파일이 그대로다' (($before -join ',') -ceq ($after -join ','))
    } else { Write-Host 'SKIP 배포본의 WPF 모듈 로드 (Windows에서만)' }
} finally {
    $safe = [IO.Path]::GetFullPath($tmp)
    if ((Split-Path $safe -Parent) -ne [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath([IO.Path]::GetTempPath())) -or
        (Split-Path $safe -Leaf) -notmatch '^wt-bundle-[a-f0-9]{32}$') { throw '임시 경로 검증 실패' }
    if ([IO.Directory]::Exists($safe)) { Remove-Item -LiteralPath $safe -Recurse -Force }
}
