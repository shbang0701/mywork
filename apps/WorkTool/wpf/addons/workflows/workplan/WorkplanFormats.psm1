<#
.SYNOPSIS
    작업계획서 출력 양식을 찾고 선택한 양식의 확인과 문서 생성을 호출한다.
.DESCRIPTION
    모듈 범위는 이름 충돌을 막는다. 같은 프로세스에서 실행하므로 신뢰하는 모듈만 둔다.
    문서 저장과 실제 번호 부여는 호출자가 Start-WtOutputFile로 처리한다.
.EXAMPLE
    Get-WtWorkplanFormats -Refresh
    $bytes = ConvertTo-WtWorkplanFormatDocx -Plan $plan -FormatId detail
#>
#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$script:formatCache = $null
$script:invalidFileChar = [regex]::new('[<>:"/\\|?*\x00-\x1F\s]')
$script:fileVersion = [regex]::new('\A([0-9]+)\.docx\z', [Text.RegularExpressions.RegexOptions]'IgnoreCase, CultureInvariant')

function Get-WtWorkplanFormatFolder([switch]$Create) {
    Get-WtDataFolder 'workplan-formats' -Create:$Create
}

function Import-WtWorkplanFormat($File) {
    # 실행 정책을 그대로 적용하고, 인터넷에서 받은 파일은 실행 전에 거른다.
    $zone = Get-Item -LiteralPath $File.FullName -Stream Zone.Identifier -ErrorAction SilentlyContinue
    if ($zone) { throw 'Zone.Identifier가 있는 양식은 불러오지 않습니다.' }
    $module = New-Module -ArgumentList $File.FullName -ScriptBlock {
        param($Path)
        $ErrorActionPreference = 'Stop'
        $loaded = Import-Module -Name $Path -PassThru -Scope Local -Force -DisableNameChecking -ErrorAction Stop
        $factory = $loaded.ExportedCommands['Get-WtWorkplanFormat']
        if (!$factory) { throw 'Get-WtWorkplanFormat을 내보내야 합니다.' }
        $script:definition = & $factory
        Export-ModuleMember -Function @()
    }
    $format = & $module { $script:definition }
    if (!(Test-WtRecordObject $format)) { throw '양식 정의 하나를 반환해야 합니다.' }
    foreach ($key in 'Id','Name','FileSuffix') {
        if ($format.$key -isnot [string] -or [string]::IsNullOrWhiteSpace($format.$key)) { throw "양식의 $key 값이 없습니다." }
    }
    if ($format.Id -ieq 'detail') { throw 'detail은 내장 양식 전용입니다.' }
    if ($format.Id -cnotmatch '\A[a-zA-Z0-9][a-zA-Z0-9_-]*\z') { throw '양식 Id에는 영문, 숫자, 붙임표와 밑줄을 쓰세요.' }
    if ($format.FileSuffix -match '[<>:"/\\|?*\x00-\x1F]') { throw 'FileSuffix에 파일 이름으로 쓸 수 없는 글자가 있습니다.' }
    if ($format.Terms -isnot [Collections.IDictionary] -and $format.Terms -isnot [pscustomobject]) { throw '양식에 Terms 사전이 필요합니다.' }
    if ($format.Render -isnot [scriptblock]) { throw '양식에 Render 함수가 필요합니다.' }
    if ($null -ne $format.Validate -and $format.Validate -isnot [scriptblock]) { throw 'Validate는 스크립트 블록이어야 합니다.' }
    $format
}

function New-WtWorkplanTemplateFormat($File, $Known) {
    $path = $File.FullName
    $check = Test-WtWorkplanDocxTemplate -Path $path
    if (!$check.Ok) { throw $check.Error }
    $name = [IO.Path]::GetFileNameWithoutExtension($path)
    $suffix = $name -replace '[<>:"/\\|?*\x00-\x1F]', ''
    if ([string]::IsNullOrWhiteSpace($suffix)) { throw '확장자 앞에 양식 이름을 입력하세요.' }
    # 경로가 바뀌어도 같은 이름이면 같은 Id다. 앞 8자리가 겹치면 더 길게 쓴다.
    $hash = [Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($name))
    $hex = [Convert]::ToHexString($hash).ToLowerInvariant()
    for ($length = 8; $length -le $hex.Length; $length += 4) {
        $id = 'tpl-' + $hex.Substring(0, $length)
        if (!$Known.ContainsKey($id)) { break }
    }
    $convert = Get-Command ConvertTo-WtWorkplanTemplateDocx -CommandType Function
    @{
        Id=$id; Name=$name; FileSuffix=$suffix; Terms=@{}
        Render={
            param($PlanCopy, $Helper, $MergedTerms)
            & $convert -TemplatePath $path -Plan $PlanCopy -Terms $MergedTerms
        }.GetNewClosure()
    }
}

function New-WtWorkplanFormatEntry($Definition, [string]$Source, $Overrides) {
    $terms = @{}
    $byName = if ([IO.Path]::GetExtension($Source) -ieq '.docx') { $Overrides[$Definition.Name] }
    foreach ($map in $Definition.Terms, $Overrides['*'], $Overrides[$Definition.Id], $byName) {
        if (!$map) { continue }
        $keys = if ($map -is [Collections.IDictionary]) { $map.psbase.Keys } else { $map.PSObject.Properties.Name }
        foreach ($key in $keys) {
            if ($map.$key -is [string]) { $terms[$key] = $map.$key }
        }
    }
    [pscustomobject]@{
        Id=$Definition.Id; Name=$Definition.Name; FileSuffix=$Definition.FileSuffix
        Source=$Source; State='ok'; Error=''; Terms=$terms
        Validate=$Definition.Validate; Render=$Definition.Render
    }
}

function New-WtWorkplanFormatError([string]$Source, [string]$Reason) {
    [pscustomobject]@{
        Id=''; Name=[IO.Path]::GetFileName($Source); FileSuffix=''; Terms=@{}
        Source=$Source; State='error'; Error=$Reason; Render=$null; Validate=$null
    }
}

function Get-WtWorkplanFormats([switch]$Refresh) {
    $builtin = @{ Id='detail'; Name='상세 작업계획서'; FileSuffix=''; Terms=@{} }
    $overrides = @{}
    $files = @()
    $problem = $null
    try {
        $folder = Get-WtWorkplanFormatFolder
        $dir = [IO.DirectoryInfo]::new($folder)
        $files = @(if ($dir.Exists) {
            $dir.GetFiles('*.psm1') | Sort-Object Name
            $dir.GetFiles('*.docx') | Where-Object { !$_.Name.StartsWith('~$') } | Sort-Object Name
        })
        $termsFile = [IO.FileInfo]::new((Join-Path $folder 'terms.json'))
        $stamp = @(
            $folder
            $dir.LastWriteTimeUtc.Ticks
            foreach ($file in $files) { $file.Name; $file.LastWriteTimeUtc.Ticks; $file.Length }
            if ($termsFile.Exists) { $termsFile.LastWriteTimeUtc.Ticks; $termsFile.Length }
        ) -join '|'
        if (!$Refresh -and $script:formatCache.Stamp -ceq $stamp) {
            $script:formatCache.Entries
            return
        }
        if ($termsFile.Exists) {
            try {
                $maps = [IO.File]::ReadAllText($termsFile.FullName) | ConvertFrom-Json -AsHashtable -DateKind String -Depth 10
                if ($maps -is [Collections.IDictionary]) {
                    foreach ($id in $maps.psbase.Keys) {
                        if ($maps[$id] -is [Collections.IDictionary]) { $overrides[$id] = $maps[$id] }
                    }
                }
            } catch { $overrides = @{} }
        }
    } catch {
        $problem = New-WtWorkplanFormatError 'workplan-formats' $_.Exception.Message
    }
    $known = @{ detail=$true }
    $entries = @(
        New-WtWorkplanFormatEntry $builtin builtin $overrides
        if ($problem) { $problem }
        foreach ($file in $files) {
            try {
                $definition = if ($file.Extension -ieq '.docx') {
                    New-WtWorkplanTemplateFormat $file $known
                } else { Import-WtWorkplanFormat $file }
                if ($known.ContainsKey($definition.Id)) { throw "이미 등록된 양식 Id입니다. ($($definition.Id))" }
                New-WtWorkplanFormatEntry $definition $file.FullName $overrides
                $known[$definition.Id] = $true
            } catch {
                New-WtWorkplanFormatError $file.FullName $_.Exception.Message
            }
        }
    )
    if (!$problem) { $script:formatCache = @{ Stamp=$stamp; Entries=$entries } }
    $entries
}

function Get-WtWorkplanSelectedFormat([string]$FormatId) {
    foreach ($item in Get-WtWorkplanFormats) {
        if ($item.State -ceq 'ok' -and $item.Id -ceq $FormatId) { return $item }
    }
    throw "사용할 수 없는 출력 양식입니다. ($FormatId)"
}

function Invoke-WtWorkplanFormatValidate($Plan, [string]$FormatId='detail') {
    $format = Get-WtWorkplanSelectedFormat $FormatId
    if ($format.Validate) {
        $snapshot = Copy-WtItem $Plan
        & $format.Validate $snapshot (New-WtWorkplanDocxHelper) $format.Terms.Clone()
    }
}

function ConvertTo-WtWorkplanFormatDocx($Plan, [string]$FormatId='detail') {
    $format = Get-WtWorkplanSelectedFormat $FormatId
    $snapshot = Copy-WtItem $Plan
    $bytes = if ($FormatId -ceq 'detail') {
        ConvertTo-WtWorkplanDocx $snapshot -Terms $format.Terms
    } else {
        & $format.Render $snapshot (New-WtWorkplanDocxHelper) $format.Terms.Clone()
    }
    # PowerShell 함수가 배열을 파이프라인에 풀어 보낸 경우도 받는다.
    if ($bytes -is [object[]] -and $bytes.Count -and !($bytes.Where({ $_ -isnot [byte] },'First').Count)) { $bytes = [byte[]]$bytes }
    if ($bytes -isnot [byte[]] -or $bytes.Length -lt 4 -or $bytes[0] -ne 80 -or $bytes[1] -ne 75 -or $bytes[2] -ne 3 -or $bytes[3] -ne 4) {
        throw "양식이 올바른 docx 바이트를 반환하지 않았습니다. ($FormatId)"
    }
    , $bytes
}

function Get-WtWorkplanFileName($Plan, [string]$FormatId='detail', [string[]]$Existing) {
    $date = ConvertFrom-WtDateText $Plan.schedule.startDate
    if ($null -eq $date) { throw '파일 이름을 만들려면 작업 일자가 필요합니다.' }
    $title = if ([string]::IsNullOrWhiteSpace($Plan.title)) { '제목없음' } else { $script:invalidFileChar.Replace($Plan.title, '_') }
    # 60자까지. 글자 쌍(이모지 등)이 걸리면 그 글자를 뺀다
    if ($title.Length -gt 60) { $title = $title.Substring(0, $(if ([char]::IsHighSurrogate($title[59])) { 59 } else { 60 })) }
    $suffix = if ($FormatId -ceq 'detail') { '' } else { '_' + (Get-WtWorkplanSelectedFormat $FormatId).FileSuffix }
    $prefix = "작업계획서_${title}_$($date.ToString('yyyyMMdd', [Globalization.CultureInfo]::InvariantCulture))${suffix}_v"
    $max = 0L
    foreach ($build in $Plan.builds) {
        if ($build.formatId -cne $FormatId) { continue }
        $n = ConvertFrom-WtWhole $build.n 1 ([long]::MaxValue)
        if ($null -ne $n -and $n -gt $max) { $max = $n }
    }
    foreach ($name in $Existing) {
        $name = [IO.Path]::GetFileName($name)
        if (-not $name -or -not $name.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)) { continue }
        $match = $script:fileVersion.Match($name.Substring($prefix.Length))
        $n = 0L
        if ($match.Success -and [long]::TryParse($match.Groups[1].Value, [ref]$n) -and $n -gt $max) { $max = $n }
    }
    if ($max -eq [long]::MaxValue) { throw '다음 파일 판 번호를 만들 수 없습니다.' }
    $n = $max + 1L
    [pscustomobject]@{ Name = "$prefix$($n.ToString([Globalization.CultureInfo]::InvariantCulture)).docx"; N = $n; Stem = $prefix; After = $max }
}

Export-ModuleMember -Function Get-WtWorkplanFormatFolder, Get-WtWorkplanFormats, Invoke-WtWorkplanFormatValidate,
    ConvertTo-WtWorkplanFormatDocx, Get-WtWorkplanFileName
