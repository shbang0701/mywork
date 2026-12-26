<#
.SYNOPSIS
    WorkTool 새 버전(WPF)의 진입 파일, 코어 묶음과 탭별 묶음을 만들고 개인 PC용 zip에 담는다.
.PARAMETER OutDir
    배포 전용 폴더. 기본은 apps/WorkTool/dist/wpf이며 addons 안의 이전 모듈 파일을 교체한다.
.PARAMETER ZipPath
    개인 PC에서 풀어 쓸 zip 경로. 기본은 저장소 맨 위 worktool.zip이다.
.PARAMETER Version
    도움말 → 정보에 보일 버전(yyyy-MM-dd). 기본은 묶음을 만드는 날이다. 원본에는 쓰지 않아 원본으로 켜면 「개발 원본」이다.
.EXAMPLE
    pwsh ./apps/WorkTool/wpf/build/Build-Bundle.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param([string]$OutDir, [string]$ZipPath,
    [ValidatePattern('^\d{4}-\d{2}-\d{2}$')][string]$Version = [datetime]::Today.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture))

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$src = Split-Path $PSScriptRoot -Parent
$dist = Join-Path (Split-Path $src -Parent) 'dist'
$repoRoot = [IO.Path]::GetFullPath((Join-Path $src '../../..'))
$defaultDir = Join-Path $dist 'wpf'
if (-not $OutDir) { $OutDir = $defaultDir }
if (-not $ZipPath) { $ZipPath = Join-Path $repoRoot 'worktool.zip' }
$OutDir = [IO.Path]::TrimEndingDirectorySeparator([IO.Path]::GetFullPath($OutDir, $PWD.Path))
$ZipPath = [IO.Path]::GetFullPath($ZipPath, $PWD.Path)
if ($OutDir -eq $src -or $OutDir.StartsWith("$src$([IO.Path]::DirectorySeparatorChar)", [StringComparison]::OrdinalIgnoreCase)) {
    throw '배포 폴더는 wpf 원본 폴더 밖에 지정하세요.'
}
$addons = Join-Path $src 'addons'
$outAddons = Join-Path $OutDir 'addons'
$culture = [Globalization.CultureInfo]::InvariantCulture

function Get-SourceText([string]$Path) {
    [IO.File]::ReadAllText($Path).Replace("`r`n", "`n")
}

# 배포용 복사본에서만 독립 설명 줄을 덜어 낸다. 도움말·지시문·인라인 주석과 문자열 안의 #은 보존한다.
function Get-BundleModuleText([string]$Path) {
    $code=(Get-SourceText $Path).TrimEnd("`n")
    $tokens=$errors=$null
    [void][Management.Automation.Language.Parser]::ParseInput($code,[ref]$tokens,[ref]$errors)
    if ($errors.Count) { throw "$Path 문법 오류 · $($errors[0].Message)" }
    $lines=[Collections.Generic.List[string]]::new([string[]]$code.Split([char]10))
    $drops=[Collections.Generic.List[int]]::new()
    $started=$false
    foreach ($token in $tokens) {
        if ($token.Kind -eq 'NewLine') { continue }
        if ($token.Kind -ne 'Comment') { $started=$true; continue }
        $text=$token.Text
        $n=$token.Extent.StartLineNumber-1
        if (!$started -and $n -eq $drops.Count -and $text -clike '# @wt-*') { $drops.Add($n); continue } # 맨 위에 이어진 선언은 묶음 맨 위로 옮긴다.
        if (!$started -or !$text.StartsWith('#') -or $text -match '^#\s*(?:[.#@]|requires\b|(?:end)?region\b|--)') { continue }
        if ($lines[$n].TrimStart() -ceq $text -and !$lines[$n-1].EndsWith([char]96)) { $drops.Add($n) }
    }
    for ($i=$drops.Count-1;$i -ge 0;$i--) { $lines.RemoveAt($drops[$i]) }
    [string]::Join("`n",$lines)
}

function Get-ModuleBlock([string]$Name, [string]$Path) {
    $label = [IO.Path]::GetRelativePath($src, $Path).Replace('/', '\')
    $code = Get-BundleModuleText $Path
    "# ---- $label ----`nNew-Module -Name '$Name' -ScriptBlock {`n$code`n} | Import-Module -Force -DisableNameChecking -Global`n# ---- $label 끝 ----"
}

function Write-ModuleBundle([string]$Path, [string]$Title, [string[]]$Blocks, [string]$Metadata = '') {
    $header = "# WorkTool 새 버전(WPF) — $Title (자동 생성)`n# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다."
    if ($Metadata) { $header = $Metadata + "`n" + $header }
    [IO.File]::WriteAllText($Path, "$header`n`n$($Blocks -join "`n`n")`n`nExport-ModuleMember -Function @()`n")
}

$entry = Get-SourceText (Join-Path $src 'Start-WorkTool.ps1')
$regions = [regex]::Matches($entry, '(?ms)^#region 모듈 불러오기[^\n]*\n(.*?)^#endregion\b')
if ($regions.Count -ne 1) { throw 'Start-WorkTool.ps1에서 모듈 불러오기 구역을 정확히 한 번 찾지 못했습니다.' }
$coreLine = [regex]::Match($regions[0].Groups[1].Value, '(?m)^\s*\$coreModules = (.+)$')
if (-not $coreLine.Success) { throw '모듈 불러오기 구역에서 $coreModules 줄을 찾지 못했습니다.' }
$core = @($coreLine.Groups[1].Value -split ',' | ForEach-Object { $_.Trim().Trim("'") })
$coreBlocks = @(foreach ($name in $core) {
    Get-ModuleBlock "WorkTool.$name" (Join-Path $src 'core' "$name.psm1")
})
# 묶음에만 만든 날짜를 써넣는다(core\Pages.psm1의 빈 값 한 줄).
$versionLine = "`$script:appVersion = ''"
if (@($coreBlocks | Where-Object { $_.Contains($versionLine) }).Count -ne 1) { throw '코어에서 버전 줄을 정확히 한 번 찾지 못했습니다.' }
$coreBlocks = @($coreBlocks | ForEach-Object { $_.Replace($versionLine, "`$script:appVersion = '$Version'") })

[void][IO.Directory]::CreateDirectory($outAddons)
[IO.File]::WriteAllText((Join-Path $OutDir 'Start-WorkTool.ps1'), $entry)
Write-ModuleBundle (Join-Path $OutDir 'WorkTool-Core.psm1') '코어 묶음' $coreBlocks
$markdownBlocks = @(foreach ($name in 'Highlight','Markdown','Mermaid') {
    Get-ModuleBlock "WorkTool.$name" (Join-Path $src 'core' "$name.psm1")
})
Write-ModuleBundle (Join-Path $OutDir 'WorkTool-Markdown.psm1') '마크다운 묶음' $markdownBlocks
$tabs = @(if ([IO.Directory]::Exists($addons)) {
    Get-ChildItem -LiteralPath $addons -Directory | Sort-Object Name -Culture $culture
})
function Write-AddonBundle([string]$Relative, $Files) {
    # 탭 또는 모듈의 선언 아래에 이 묶음이 제공하는 값 선언만 모은다.
    $metadata=@(); $values=@()
    foreach ($file in $Files) {
        foreach ($line in [IO.File]::ReadLines($file.FullName)) {
            if ($line -cnotlike '# @wt-*') { break }
            if ($line -clike '# @wt-value *') { $values+=$line }
            elseif ($line -cmatch '^# @wt-(addon|part) ') { $metadata+=$line }
        }
    }
    if ($metadata.Count -gt 1) { throw "애드온 메타 헤더가 둘 이상입니다. $Relative" }
    $byFolder = $Files | Group-Object DirectoryName -AsHashTable -AsString
    $blocks = foreach ($file in $Files) {
        $place = [IO.Path]::GetRelativePath($addons, $file.DirectoryName) -replace '[\\/]', '.'
        $name = "WorkTool.addon.$place"
        if ($byFolder[$file.DirectoryName].Count -gt 1) { $name += ".$($file.BaseName)" }
        Get-ModuleBlock $name $file.FullName
    }
    $path = Join-Path $outAddons "$Relative.psm1"
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path))
    Write-ModuleBundle $path "$Relative 애드온" $blocks -Metadata (($metadata+$values) -join "`n")
    "$Relative.psm1"
}
$addonNames = @(foreach ($tab in $tabs) {
    $files = @(Get-ChildItem -LiteralPath $tab.FullName -Filter '*.psm1' -File -Recurse |
        Sort-Object { [IO.Path]::GetRelativePath($tab.FullName, $_.FullName).Replace('\', '/') } -Culture $culture)
    $partDirs = @{}
    foreach ($file in $files) {
        if ($file.Directory.Parent.FullName -eq $tab.FullName -and $file.BaseName -eq $file.Directory.Name -and
            [Linq.Enumerable]::FirstOrDefault([IO.File]::ReadLines($file.FullName)) -clike '# @wt-part *') {
            $partDirs[$file.Directory.Name] = "$($tab.Name)/$($file.Directory.Name)"
        }
    }
    foreach ($bundle in ($files | Group-Object {
        $folder = [IO.Path]::GetRelativePath($tab.FullName, $_.FullName).Split([IO.Path]::DirectorySeparatorChar)[0]
        $partDirs[$folder] ?? $tab.Name
    })) {
        Write-AddonBundle $bundle.Name $bundle.Group
    }
})
# 정리와 zip에 같은 상대 경로 목록을 쓴다.
Get-ChildItem -LiteralPath $outAddons -File -Recurse -Filter '*.psm1' |
    Where-Object { [IO.Path]::GetRelativePath($outAddons, $_.FullName).Replace('\', '/') -notin $addonNames } |
    ForEach-Object { Remove-Item -LiteralPath $_.FullName }

function Add-ZipFile([string]$Name, [byte[]]$Bytes) {
    $item = $zip.CreateEntry($Name, [IO.Compression.CompressionLevel]::Optimal)
    $item.LastWriteTime = $stamp
    $stream = $item.Open()
    try { $stream.Write($Bytes, 0, $Bytes.Length) } finally { $stream.Dispose() }
}

$stamp = [DateTimeOffset]::new(2026, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($ZipPath))
$fs = [IO.File]::Create($ZipPath)
try {
    $zip = [IO.Compression.ZipArchive]::new($fs, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $cmd = (Get-SourceText (Join-Path $PSScriptRoot 'start-worktool.cmd')).Replace("`n", "`r`n")
        Add-ZipFile 'Start-WorkTool.cmd' ([Text.Encoding]::UTF8.GetBytes($cmd))
        $launcher = Get-SourceText (Join-Path $PSScriptRoot 'start-launcher.ps1')
        Add-ZipFile 'Start-WorkTool-Launcher.ps1' ([Text.Encoding]::UTF8.GetBytes($launcher))
        foreach ($name in @('Start-WorkTool.ps1', 'WorkTool-Core.psm1', 'WorkTool-Markdown.psm1') + @($addonNames | ForEach-Object { "addons/$_" })) {
            Add-ZipFile $name ([IO.File]::ReadAllBytes((Join-Path $OutDir $name)))
        }
        $scripts = Join-Path $repoRoot 'scripts'
        if ([IO.Directory]::Exists($scripts)) {
            foreach ($file in Get-ChildItem -LiteralPath $scripts -File -Filter '*.ps1' -Recurse |
                Sort-Object { [IO.Path]::GetRelativePath($scripts, $_.FullName).Replace('\', '/') } -Culture $culture) {
                $rel = [IO.Path]::GetRelativePath($scripts, $file.FullName).Replace('\', '/')
                $body = (Get-SourceText $file.FullName).Replace("`n", "`r`n")
                Add-ZipFile "scripts/$rel" ([Text.Encoding]::UTF8.GetBytes($body))
            }
        }
    } finally { $zip.Dispose() }
} finally { $fs.Dispose() }

if ($OutDir -eq $defaultDir) { [IO.File]::Delete((Join-Path $dist 'WorkTool-WPF.ps1')) }
Write-Host "만듦: $OutDir (코어 모듈 $($core.Count)개, 애드온 파일 $($addonNames.Count)개)"
Write-Host "만듦: $ZipPath"
