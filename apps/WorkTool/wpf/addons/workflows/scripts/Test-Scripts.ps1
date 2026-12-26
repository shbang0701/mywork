<#
.SYNOPSIS
    업무 탭의 스크립트 모듈을 임시 데이터와 가짜 스크립트로 검사한다: 스크립트 읽기 · 폼 칸 · 값 검사 · 인수 · 실행 · 취소 · 기록 · 화면.
    화면은 업무 탭의 틀에 얹어서 본다(틀 자체의 검사는 위 폴더의 Test-Workflows.ps1).
    저장소 scripts/의 스크립트가 업무 탭 약속(docs/plans/workflows-design.md)을 지키는지도 본다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않고,
    실행은 이 검사가 임시 폴더에 만든 가짜 스크립트만 한다. 콘솔 창은 띄우지 않는다(실행 정보만 검사).

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/scripts/Test-Scripts.ps1
#>
#Requires -Version 7.0
# 전체 검사 -NoDesktop 제외: 가짜 스크립트 프로세스를 띄우고 끝낸다
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
# 앱과 같은 순서(전체 경로 순): 모듈이 틀보다 먼저 불린다
Import-Module (Join-Path $PSScriptRoot 'Scripts.psm1') -Force -DisableNameChecking
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Workflows.psm1') -Force -DisableNameChecking
$mod = Get-Module Scripts
$test = New-WtTestData 'workflows'
$running = [System.Collections.Generic.List[object]]::new()

# 가짜 스크립트를 임시 스크립트 폴더에 쓴다
$scriptsRoot = Join-Path $test.Root '스크립트 폴더'
function Write-WtTestScript([string]$Relative, [string]$Text) {
    $path = Join-Path $scriptsRoot $Relative
    [void][System.IO.Directory]::CreateDirectory((Split-Path $path -Parent))
    [System.IO.File]::WriteAllText($path, $Text, [System.Text.UTF8Encoding]::new($false))
    $path
}

# 앱 안 실행을 끝날 때까지 돌린다 (UI 타이머 대신)
function Wait-WtTestRun($Run, [int]$Seconds = 30) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        [void](Read-WtFlowOutput $Run)
        if (Test-WtFlowRunDone $Run) { break }
        if ($watch.Elapsed.TotalSeconds -gt $Seconds) { throw '가짜 스크립트가 제때 끝나지 않았습니다.' }
        Start-Sleep -Milliseconds 50
    }
    [void](Read-WtFlowOutput $Run)
    Complete-WtFlowRun $Run
}

# 금지 동작을 구문으로 찾는다. 줄인 매개변수 이름 · 별칭 · 여러 줄 문자열도 본다
$script:bannedCommands = @{
    'Invoke-Expression' = '문자열을 코드로 실행'; 'iex' = '문자열을 코드로 실행'; 'Set-ExecutionPolicy' = '실행 정책 변경'
    'Invoke-WebRequest' = '외부 통신'; 'iwr' = '외부 통신'; 'curl' = '외부 통신'; 'wget' = '외부 통신'
    'Invoke-RestMethod' = '외부 통신'; 'irm' = '외부 통신'; 'Start-BitsTransfer' = '외부 통신'; 'Send-MailMessage' = '메일 발송'
    'Register-ScheduledTask' = '자동 실행 등록'; 'New-ScheduledTask' = '자동 실행 등록'; 'schtasks' = '자동 실행 등록'; 'schtasks.exe' = '자동 실행 등록'
}
# 규칙 하나 = @(정규식, 이유). 앞의 쉼표가 없으면 규칙들이 한 줄로 펴진다
$script:bannedText = @(
    , @('(?i)(^|\s)-(ep|ex|exe|exec\w*|executionpolicy)\s+["'']?(bypass|unrestricted)', '실행 정책 우회')
    , @('(?i)(^|\s|["''])-(e|ec|en|enc\w*|encodedcommand)["'']?[\s,]+["'']?[A-Za-z0-9+/=]{16,}', '감춘(인코딩한) 명령')
    , @('(?i)DllImport|\bextern\s+static\b', '네이티브 호출(P/Invoke)')
    , @('(?i)Net\.WebClient|Net\.Http\.HttpClient|Net\.Mail\.SmtpClient|Net\.Sockets\.UdpClient', '외부 통신')
    , @('(?i)CurrentVersion\\Run(Once)?\b', '자동 실행 등록(Run 키)')
)
function Get-WtBannedUse([string]$Path) {
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$null)
    foreach ($cmd in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $name = $cmd.GetCommandName()
        $at = "$($cmd.Extent.StartLineNumber)번째 줄"
        if ($name -and $script:bannedCommands.ContainsKey($name)) { "$name`: $($script:bannedCommands[$name]) ($at)" }
        # Add-Type은 -AssemblyName(기본 어셈블리 불러오기)만 쓴다. 위치 인수 · -TypeDef 등은 인라인 코드다
        if ($name -eq 'Add-Type' -and -not @($cmd.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and 'AssemblyName' -like "$($_.ParameterName)*" }).Count) {
            "Add-Type: -AssemblyName 말고는 쓰지 않습니다 ($at)"
        }
        foreach ($rule in $script:bannedText) { if ($cmd.Extent.Text -match $rule[0]) { "$($rule[1]) ($at)" } }
    }
    foreach ($node in $ast.FindAll({
                $args[0] -is [System.Management.Automation.Language.StringConstantExpressionAst] -or $args[0] -is [System.Management.Automation.Language.ExpandableStringExpressionAst] -or
                $args[0] -is [System.Management.Automation.Language.TypeExpressionAst] -or $args[0] -is [System.Management.Automation.Language.TypeConstraintAst] }, $true)) {
        if ($node.Parent -is [System.Management.Automation.Language.CommandAst]) { continue }   # 명령 줄 전체는 위에서 봤다
        $text = if ($node.PSObject.Properties['TypeName']) { $node.TypeName.FullName } else { $node.Value }
        foreach ($rule in $script:bannedText) { if ($text -match $rule[0]) { "$($rule[1]) ($($node.Extent.StartLineNumber)번째 줄)" } }
    }
    foreach ($m in $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)) {
        if ($m.Expression -is [System.Management.Automation.Language.TypeExpressionAst] -and $m.Expression.TypeName.Name -match '(?i)^(System\.Management\.Automation\.)?scriptblock$' -and $m.Member.Value -eq 'Create') {
            "[scriptblock]::Create: 문자열을 코드로 실행 ($($m.Extent.StartLineNumber)번째 줄)"
        }
    }
}

try {
    # ---- 가짜 스크립트 ----
    $sample = Write-WtTestScript 'net\Check-Sample.ps1' @'
<#
.SYNOPSIS
    가짜 점검: 받은 값을 그대로 보여 준다.
.DESCRIPTION
    업무 탭 검사용 스크립트.
.PARAMETER Target
    대상 이름 (도움말에 적은 설명)
.EXAMPLE
    .\Check-Sample.ps1 -Target SRV-01
.NOTES
    WorkTool: 콘솔
#>
#Requires -Version 7.0
[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]$Target,
    [ValidateSet('빠르게', '꼼꼼히')][string]$Mode = '빠르게',   # 확인 방식
    [ValidateRange(1, 10)][int]$Count = 3,                        # 몇 번 확인할지
    [string]$ListFile,                                            # 목록 파일
    [string]$OutFolder,                                           # 결과 폴더
    [string]$LogPath,                                             # 기록 경로
    [switch]$Loud,                                                # 크게 말하기
    [string[]]$Names,                                             # 이름 여러 개
    [double]$Ratio = 0.5,                                         # 비율
    $Untyped,                                                     # 형식 없는 값
    [ValidateRange(0, 255)][int]$ExitWith = 0                     # 끝낼 때 종료 코드
)
$ErrorActionPreference = 'Stop'
"Target=[$Target] Mode=[$Mode] Count=[$Count] Loud=[$Loud] Ratio=[$Ratio]"
"한글 출력 확인: 가나다"
if ($PSCmdlet.ShouldProcess($Target, '확인')) { '실제로 실행함' } else { '미리보기만 함' }
Write-Error '오류 줄 하나' -ErrorAction Continue
1..60 | ForEach-Object { "줄 $_" }
exit $ExitWith
'@
    [void](Write-WtTestScript 'Bad-Syntax.ps1' "<#`n.SYNOPSIS`n    망가진 스크립트`n#>`nfunction {")
    [void](Write-WtTestScript '_hidden.ps1' "'숨김'")
    [void](Write-WtTestScript 'deep\a\b\In-Depth.ps1' "<#`n.SYNOPSIS`n    세 단계 아래`n#>`n'ok'")
    [void](Write-WtTestScript 'deep\a\b\c\Too-Deep.ps1' "'너무 깊음'")
    [void](Write-WtTestScript 'NoHelp-Script.ps1' "'도움말 없음'")
    [void](Write-WtTestScript 'Needs-Array.ps1' "<#`n.SYNOPSIS`n    배열이 필수`n#>`nparam([Parameter(Mandatory)][string[]]`$Names)`n`$Names")
    $readInput = Write-WtTestScript 'Read-Input.ps1' "<#`n.SYNOPSIS`n    키 입력을 기다림`n#>`n`$ErrorActionPreference = 'Stop'`n`$x = Read-Host '입력'`n`"받음: `$x`""
    $sleeper = Write-WtTestScript 'Long-Sleep.ps1' "<#`n.SYNOPSIS`n    오래 걸림`n#>`n'시작'`nStart-Sleep -Seconds 30`n'끝'"

    # ---- 등록: 나누기 전과 같은 것이 같은 자리에 보인다 ----
    $part = Get-WtPart -Parent 'workflows' -Id 'scripts'
    $tab = Get-WtAddon -Id 'workflows'
    Assert-WtTest '스크립트 모듈: 이름 · 아이콘 E756 · 맡는 키(flow: · script:)로 업무 탭에 등록한다' (
        $part.Title -ceq '스크립트' -and $part.Icon -eq 0xE756 -and ($part.KeyPrefix -join ',') -ceq 'flow:,script:' -and $part.OnOpen -and $part.ShortcutExists -and $part.PageKey -and $part.OnExit)
    Assert-WtTest '업무 탭: 도움말 두 줄 · F5 · 메뉴 자리 · 미리 만들기는 나누기 전과 같다 (모듈이 하나면 F5에 주제를 붙이지 않음)' (
        (@(Get-WtAddonHelp $tab) -join '|') -ceq 'PowerShell 스크립트를 입력 폼으로 실행합니다.|입력값을 업무로 저장해 다시 씁니다.' -and
        (@(Get-WtAddonShortcuts $tab | ForEach-Object { $_ -join '=' }) -join '|') -ceq 'F5=스크립트 목록 새로 고침' -and
        $tab.Title -ceq '업무' -and $tab.Group -ceq '작업' -and $tab.Order -eq 60 -and $tab.WarmUp -ceq 'View')
    # 예전에 저장한 홈 바로 가기(page = workflows)는 그대로 보인다: 있는 업무는 남고 지운 업무는 빠진다
    Save-WtFlows @([pscustomobject](New-WtFlow '바로 가기 업무' $sample @{} 'app'))
    $shortcutId = [string]@(Get-WtFlows)[0].id
    $used = Get-WtStamp ([DateTimeOffset]::Now.AddMinutes(-5))
    $oldShortcuts = @(foreach ($k in "flow:$shortcutId", 'flow:지운-업무', "script:$sample") {
            [pscustomobject]@{ id = $k; page = 'workflows'; key = $k; title = "예전 $k"; sub = '업무'; icon = 0xE756; uses = @($used); pinned = $false; pinOrder = $null; created = $used; updated = $used }
        })
    [void](Save-WtStore (Open-WtStore 'shortcuts' 1) $oldShortcuts)
    $seen = @(Get-WtShortcuts | Sort-Object Key)
    Assert-WtTest '업무: 예전에 저장한 홈 바로 가기가 그대로 보이고, 지운 업무만 빠진다' (
        ($seen.Key -join '|') -ceq "flow:$shortcutId|script:$sample" -and -not @($seen | Where-Object { $_.Page -cne 'workflows' -or $_.Sub -cne '업무' -or $_.Icon -ne 0xE756 }).Count) ($seen.Key -join '|')
    Save-WtFlows @()

    # ---- 스크립트 찾기 ----
    $groups = @(Find-WtFlowScripts @($scriptsRoot, (Join-Path $test.Root '없는 폴더')))
    $names = @($groups[0].Scripts | ForEach-Object Name)
    Assert-WtTest '업무: 스크립트 폴더의 .ps1을 찾는다 (_로 시작 · 4단계 아래는 뺀다)' ((($names | Sort-Object) -join ',') -eq 'Bad-Syntax,Check-Sample,In-Depth,Long-Sleep,Needs-Array,NoHelp-Script,Read-Input') ($names -join ',')
    Assert-WtTest '업무: 하위 폴더 이름 · 없는 폴더 표시' (($groups[0].Scripts | Where-Object Name -eq 'Check-Sample').Folder -eq 'net' -and $groups[1].Missing)

    # ---- 스크립트 읽기 ----
    $inline = & $mod { ConvertTo-WtFlowInfo 'Test-Inline.ps1' 'param(<# 앞 #> [string]$First, [string]$Last) # 같은 줄 설명' }
    Assert-WtTest '업무: 매개변수보다 앞선 주석은 빼고 닫는 괄호 뒤 같은 줄 설명 유지' (
        $inline.Fields.Count -eq 2 -and $inline.Fields[0].Help -ceq '같은 줄 설명' -and $inline.Fields[1].Help -ceq '같은 줄 설명')
    $info = Read-WtFlowScript $sample
    Assert-WtTest '업무: 도움말을 읽는다 (#Requires 줄은 빼고)' ($info.Synopsis -eq '가짜 점검: 받은 값을 그대로 보여 준다.' -and $info.Description -eq '업무 탭 검사용 스크립트.' -and $info.Examples.Count -eq 1 -and $info.Notes -notmatch 'Requires')
    Assert-WtTest '업무: .NOTES의 WorkTool: 콘솔 · SupportsShouldProcess를 알아본다' ($info.Console -and $info.WhatIf -and -not $info.Error)
    $kinds = ($info.Fields | ForEach-Object { "$($_.Name):$($_.Kind)" }) -join ' '
    Assert-WtTest '업무: param 종류별 폼 칸' ($kinds -eq 'Target:text Mode:choice Count:number ListFile:file OutFolder:folder LogPath:text Loud:switch Ratio:number Untyped:text ExitWith:number') $kinds
    $byName = @{}; foreach ($f in $info.Fields) { $byName[$f.Name] = $f }
    Assert-WtTest '업무: 필수 · 선택지 · 범위 · 기본값' ($byName.Target.Mandatory -and -not $byName.Mode.Mandatory -and ($byName.Mode.Choices -join ',') -eq '빠르게,꼼꼼히' -and $byName.Count.Integer -and $byName.Count.Min -eq 1 -and $byName.Count.Max -eq 10 -and $byName.Count.Default -eq 3 -and -not $byName.Ratio.Integer -and $byName.Ratio.Default -eq 0.5 -and $null -eq $byName.ListFile.Default)
    Assert-WtTest '업무: 칸 설명은 .PARAMETER, 없으면 param 줄 끝 주석' ($byName.Target.Help -eq '대상 이름 (도움말에 적은 설명)' -and $byName.Mode.Help -eq '확인 방식' -and $byName.Loud.Help -eq '크게 말하기')
    Assert-WtTest '업무: 폼에 넣을 수 없는 종류는 따로 알린다' (@($info.Skipped).Count -eq 1 -and $info.Skipped[0].Name -eq 'Names' -and $info.Skipped[0].TypeName -eq 'string[]')
    Assert-WtTest '업무: 구문 오류는 실행할 수 없다고 알린다' ((Read-WtFlowScript (Join-Path $scriptsRoot 'Bad-Syntax.ps1')).Error -like '구문 오류*')
    $needs = Read-WtFlowScript (Join-Path $scriptsRoot 'Needs-Array.ps1')
    Assert-WtTest '업무: 폼에 넣을 수 없는 필수 값이 있으면 콘솔 창에서만 실행한다 (PowerShell이 직접 물음)' (-not $needs.Error -and ($needs.NeedsConsole -join ',') -eq 'Names')
    $noHelp = Read-WtFlowScript (Join-Path $scriptsRoot 'NoHelp-Script.ps1')
    Assert-WtTest '업무: 도움말 · param이 없어도 실행할 수 있다 (도움말 없음만 알림)' (-not $noHelp.Error -and $noHelp.Warning -and $noHelp.Fields.Count -eq 0)
    Assert-WtTest '업무: 없는 파일' ((Read-WtFlowScript (Join-Path $scriptsRoot '없음.ps1')).Error -eq '스크립트 파일이 없습니다.')

    # ---- 값 검사 · 인수 ----
    $problems = Test-WtFlowValues $info @{ Target = ' '; Count = 'abc'; Ratio = '1.5'; Mode = '아무거나' }
    Assert-WtTest '업무: 값 검사 (필수 · 정수 · 선택지)' ($problems.Target -eq '값을 넣으세요.' -and $problems.Count -like '정수를*' -and -not $problems.Contains('Ratio') -and $problems.Mode -like '고를 수 있는 값*')
    Assert-WtTest '업무: 값 검사 (범위 · 소수는 정수 칸에 안 됨)' ((Test-WtFlowValues $info @{ Target = 'a'; Count = '11' }).Count -like '1 ~ 10*' -and (Test-WtFlowValues $info @{ Target = 'a'; Count = '2.5' }).Count -like '정수를*' -and (Test-WtFlowValues $info @{ Target = 'a'; Count = '7' }).Count -eq 0)
    $argList = @(Get-WtFlowArgs $info @{ Target = ' SRV 01 '; Mode = ''; Count = '5'; Loud = $true; Ratio = ''; ListFile = 'C:\목록 폴더\a.txt' } -WhatIf)
    Assert-WtTest '업무: 인수는 -이름:값 하나씩, 비운 칸 · 끈 스위치는 넘기지 않는다' (($argList -join '|') -eq '-Target:SRV 01|-Count:5|-ListFile:C:\목록 폴더\a.txt|-Loud|-WhatIf') ($argList -join '|')
    Assert-WtTest '업무: -로 시작하는 값도 값으로 넘긴다' ((@(Get-WtFlowArgs $info @{ Target = '-x' }) -join '|') -eq '-Target:-x')
    # 비밀 값 · 이름 끝의 대소문자 · 기본값이 켜진 스위치 · 출력 문자 코드
    $sec = Read-WtFlowScript (Write-WtTestScript 'more\Secret-Param.ps1' "<#`n.SYNOPSIS`n    비밀 값 시험`n#>`nparam([string]`$ApiToken, [string]`$Profile, [switch]`$Keep = `$true, [Parameter(Mandatory)][string]`$AdminPassword)`n'ok'")
    Assert-WtTest '업무: 비밀 값은 폼에 넣지 않고, 필수이면 콘솔 창에서만 실행한다' (@($sec.Skipped | Where-Object Secret).Count -eq 2 -and -not @($sec.Fields | Where-Object { $_.Name -match 'Token|Password' }).Count -and ($sec.NeedsConsole -join ',') -eq 'AdminPassword')
    Assert-WtTest '업무: 이름 끝은 대소문자까지 본다 (Profile은 파일 칸이 아님)' (($sec.Fields | Where-Object Name -eq 'Profile').Kind -eq 'text')
    Assert-WtTest '업무: 기본값이 켜진 스위치는 끌 때만 -이름:$false로 넘긴다' ((@(Get-WtFlowArgs $sec @{ Keep = $false }) -join '|') -eq '-Keep:$false' -and -not @(Get-WtFlowArgs $sec @{ Keep = $true }).Count)
    $oem = [int](Get-ItemPropertyValue -LiteralPath 'HKLM:\SYSTEM\CurrentControlSet\Control\Nls\CodePage' -Name 'OEMCP')
    Assert-WtTest '업무: 출력은 시스템 OEM 코드 페이지로 읽는다 (사용자 형식이 아니라)' ((Get-WtFlowEncoding).CodePage -eq $oem) "($((Get-WtFlowEncoding).CodePage) · $oem)"
    $start = New-WtFlowStartInfo $info @{ Target = 'SRV 01' } 'app'
    $startArgs = @($start.ArgumentList)
    Assert-WtTest '업무: 앱 안 실행은 창 없이 · 입력을 닫고 · 색 코드 없이' ($start.CreateNoWindow -and -not $start.UseShellExecute -and $start.RedirectStandardInput -and $start.RedirectStandardOutput -and $start.Environment['NO_COLOR'] -eq '1' -and $startArgs -contains '-NonInteractive' -and $startArgs[-1] -eq '-Target:SRV 01' -and $start.WorkingDirectory -eq (Split-Path $sample -Parent))
    Assert-WtTest '업무: 실행 정책 우회 · 명령 문자열 조립을 쓰지 않는다' (-not ($startArgs -match '(?i)ExecutionPolicy|EncodedCommand|^-Command$|^-c$'))
    $console = New-WtFlowStartInfo $info @{ Target = 'SRV 01' } 'console'
    Assert-WtTest '업무: 콘솔 창 실행은 보이는 창 · -NoExit' ($console.UseShellExecute -and $console.Arguments -like '*-NoExit*' -and $console.Arguments -notlike '*-NonInteractive*' -and $console.Arguments -like '*"-Target:SRV 01"*')
    # 콘솔 창 인수 감싸기: 같은 규칙으로 읽는 pwsh에 넘겨 그대로 돌아오는지 본다
    $echo = Write-WtTestScript 'echo\Echo-Args.ps1' '$args | ForEach-Object { "[" + $_ + "]" }'
    $tricky = @('a b', 'c"d', 'e\', 'f\"g', '가 나', 'C:\폴더 이름\')
    $probe = [System.Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
    $probe.Arguments = (@('-NoLogo', '-NoProfile', '-NonInteractive', '-File', $echo) + $tricky | ForEach-Object { ConvertTo-WtFlowCommandArg $_ }) -join ' '
    $probe.UseShellExecute = $false; $probe.CreateNoWindow = $true; $probe.RedirectStandardOutput = $true
    $probe.StandardOutputEncoding = [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.OEMCodePage)
    $p = [System.Diagnostics.Process]::Start($probe)
    $echoed = $p.StandardOutput.ReadToEnd().Trim() -split "`r?`n"
    $p.WaitForExit(); $p.Dispose()
    Assert-WtTest '업무: 콘솔 창 인수는 띄어쓰기 · 따옴표 · \ · 한글을 그대로 넘긴다' (($echoed -join '|') -eq (($tricky | ForEach-Object { "[$_]" }) -join '|')) ($echoed -join '|')

    # ---- 실행 (앱 안) ----
    $record = New-WtFlowRecord $info @{ Target = 'SRV 01'; Loud = $true; Count = '' } 'app' $false '가짜 업무'
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $info @{ Target = 'SRV 01'; Loud = $true } 'app') $record
    $running.Add($run)
    $status = Wait-WtTestRun $run
    $lines = @($run.Lines)
    Assert-WtTest '업무: 앱 안 실행 · 한글 출력 · 오류 출력을 받는다' ($status -eq 'success' -and $lines -contains 'Target=[SRV 01] Mode=[빠르게] Count=[3] Loud=[True] Ratio=[0.5]' -and $lines -contains '한글 출력 확인: 가나다' -and $lines -contains '실제로 실행함' -and @($lines | Where-Object { $_ -like '*오류 줄 하나*' }).Count -eq 1) ($lines -join ' / ')
    Assert-WtTest '업무: 출력에 색 코드가 섞이지 않는다' (-not @($lines | Where-Object { $_ -match "`e" }).Count)
    $saved = @(Get-WtFlowRuns)[0]
    Assert-WtTest '업무: 실행 기록 (결과 · 넘긴 값 · 출력 마지막 40줄)' ($saved.status -eq 'success' -and $saved.exitCode -eq 0 -and $saved.flow -eq '가짜 업무' -and $saved.values.Target -eq 'SRV 01' -and $saved.values.Loud -eq $true -and -not ($saved.values.PSObject.Properties.Name -contains 'Count') -and @($saved.tail).Count -eq 40 -and @($saved.tail)[-1] -eq '줄 60')
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $info @{ Target = 'A' } 'app' -WhatIf) (New-WtFlowRecord $info @{ Target = 'A' } 'app' $true '')
    $running.Add($run)
    $status = Wait-WtTestRun $run
    Assert-WtTest '업무: 미리보기는 -WhatIf로 할 일만 보인다' ($status -eq 'success' -and @($run.Lines) -contains '미리보기만 함' -and @(Get-WtFlowRuns)[0].whatIf)
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $info @{ Target = 'A'; ExitWith = '3' } 'app') (New-WtFlowRecord $info @{ Target = 'A' } 'app' $false '')
    $running.Add($run)
    Assert-WtTest '업무: 종료 코드가 0이 아니면 실패' ((Wait-WtTestRun $run) -eq 'failed' -and @(Get-WtFlowRuns)[0].exitCode -eq 3)
    $inputInfo = Read-WtFlowScript $readInput
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $inputInfo @{} 'app') (New-WtFlowRecord $inputInfo @{} 'app' $false '')
    $running.Add($run)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $status = Wait-WtTestRun $run 20
    Assert-WtTest '업무: 키 입력을 기다리는 스크립트는 멈추지 않고 실패로 끝난다' ($status -eq 'failed' -and $watch.Elapsed.TotalSeconds -lt 15 -and @($run.Lines | Where-Object { $_ -like '*NonInteractive*' }).Count -ge 1 -and @($run.Lines) -notcontains '받음: ') ("$status · $($run.Lines -join ' / ')")
    $sleepInfo = Read-WtFlowScript $sleeper
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $sleepInfo @{} 'app') (New-WtFlowRecord $sleepInfo @{} 'app' $false '')
    $running.Add($run)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not @($run.Lines).Count -and $watch.Elapsed.TotalSeconds -lt 15) { [void](Read-WtFlowOutput $run); Start-Sleep -Milliseconds 50 }
    $run.Cancelled = $true
    Stop-WtFlowProcess $run
    $status = Wait-WtTestRun $run 10
    Assert-WtTest '업무: [취소]는 프로세스를 끝내고 취소로 기록한다' ($status -eq 'cancelled' -and $run.Process -and @($run.Lines) -contains '시작' -and @($run.Lines) -notcontains '끝')
    # 출력이 많아도 읽기가 스크립트를 붙잡지 않는다 (20,000줄 · 약 1.8MB)
    $manyInfo = Read-WtFlowScript (Write-WtTestScript 'more\Many-Lines.ps1' "<#`n.SYNOPSIS`n    출력을 많이 낸다`n#>`n1..20000 | ForEach-Object { ('line {0:d5} ' -f `$_) + ('x' * 80) }")
    # 다른 프로그램이 CPU를 다 쓰면 자식이 CPU를 못 받아 벽시계만 늦어진다 (자식 CPU 4.8초 · 벽시계 51.6초를 쟀다).
    # 읽기가 정말 늦으면 다시 재도 늦으므로, 기준을 넘기면 한 번 더 재서 빠른 쪽으로 판단한다. 메시지의 자식 CPU가 벽시계보다 훨씬 작으면 PC 부하다
    $tries = [System.Collections.Generic.List[string]]::new()
    for ($try = 1; $try -le 2; $try++) {
        $run = Start-WtFlowProcess (New-WtFlowStartInfo $manyInfo @{} 'app') (New-WtFlowRecord $manyInfo @{} 'app' $false '')
        $running.Add($run)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not (Test-WtFlowRunDone $run)) {
            [void](Read-WtFlowOutput $run)
            if ($watch.Elapsed.TotalSeconds -gt 90) { throw '가짜 스크립트가 제때 끝나지 않았습니다.' }
            Start-Sleep -Milliseconds 50
        }
        [void](Read-WtFlowOutput $run)
        $childCpu = $run.Process.TotalProcessorTime.TotalSeconds   # Complete-WtFlowRun이 프로세스를 닫기 전에 읽는다
        $status = Complete-WtFlowRun $run
        $tries.Add(('벽시계 {0:N1}초 · 자식 CPU {1:N1}초' -f $watch.Elapsed.TotalSeconds, $childCpu))
        if ($status -ne 'success' -or $watch.Elapsed.TotalSeconds -lt 20) { break }
    }
    Assert-WtTest '업무: 출력이 많아도 늦지 않게 끝까지 읽고, 메모리에는 최근 줄만 둔다' ($status -eq 'success' -and $watch.Elapsed.TotalSeconds -lt 20 -and @($run.Lines)[-1] -like 'line 20000 *' -and @($run.Lines).Count -le 2500) "($($tries -join ' / ') · 마지막 $(@($run.Lines)[-1].Substring(0, 10)))"
    # 화면이 밀린 경우: 프로세스가 끝나고 2초가 넘도록 꺼내지 않은 출력이 있어도, 다 꺼낸 뒤에 끝낸다
    $backlogInfo = Read-WtFlowScript (Write-WtTestScript 'more\Backlog.ps1' "<#`n.SYNOPSIS`n    출력을 한꺼번에 낸다`n#>`n1..8000 | ForEach-Object { 'line {0:d4}' -f `$_ }")
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $backlogInfo @{} 'app') (New-WtFlowRecord $backlogInfo @{} 'app' $false '')
    $running.Add($run)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not ($run.Process.HasExited -and $run.Async.IsCompleted) -and $watch.Elapsed.TotalSeconds -lt 30) { Start-Sleep -Milliseconds 100 }
    [void](Test-WtFlowRunDone $run)   # 끝난 시각을 적는다
    Start-Sleep -Milliseconds 2300
    $early = Test-WtFlowRunDone $run
    $status = Wait-WtTestRun $run 30
    Assert-WtTest '업무: 화면이 밀려도 이미 읽어 둔 출력은 다 꺼낸 뒤에 끝낸다' (-not $early -and $status -eq 'success' -and @($run.Lines)[-1] -eq 'line 8000') "(일찍 끝냄 $early · 마지막 $(@($run.Lines)[-1]))"
    # 끝난 스크립트가 남긴 자식(Start-Process -NoNewWindow)은 출력 통로를 붙잡는다
    $leaveChild = Write-WtTestScript 'more\Leave-Child.ps1' "<#`n.SYNOPSIS`n    자식을 남기고 끝난다`n#>`nStart-Process -FilePath (Join-Path `$PSHOME 'pwsh.exe') -ArgumentList '-NoProfile', '-Command', 'Start-Sleep -Seconds 25' -NoNewWindow`n'부모 끝'"
    $leaveInfo = Read-WtFlowScript $leaveChild
    # 스크립트는 끝났지만 통로가 열려 있을 때 [취소]를 누르면, 남은 자식을 찾아 끝내서 통로가 닫힌다
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $leaveInfo @{} 'app') (New-WtFlowRecord $leaveInfo @{} 'app' $false '')
    $running.Add($run)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not $run.Process.HasExited -and $watch.Elapsed.TotalSeconds -lt 30) { [void](Read-WtFlowOutput $run); Start-Sleep -Milliseconds 50 }
    $run.Cancelled = $true
    Stop-WtFlowProcess $run
    $status = Wait-WtTestRun $run 15
    $left = @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $($run.Id)" | Where-Object { $_.CreationDate -ge $run.Started.AddSeconds(-1) })
    Assert-WtTest '업무: 스크립트가 끝난 뒤 [취소]하면 남은 자식을 찾아 끝낸다' ($status -eq 'cancelled' -and $run.Open -notcontains $true -and -not $left.Count -and @($run.Lines) -contains '부모 끝') "($status · 통로 열림 $($run.Open -contains $true) · 남은 프로세스 $($left.Count)개)"
    # 통로가 붙잡힌 채로 실행을 끝내도 앱 프로세스는 끝나야 한다 (실행 공간 스레드가 남으면 창을 닫아도 프로세스가 남는다).
    # 이 검사가 멈추지 않게 따로 띄운 pwsh에서 돌리고, 그 pwsh가 제때 끝나는지 본다. 출력은 받지 않는다 (남은 자식이 그 통로도 붙잡는다)
    $probe = Join-Path $test.Root 'Probe-LeaveChild.ps1'
    $probeOut = Join-Path $test.Root 'probe-result.txt'
    [System.IO.File]::WriteAllText($probe, @'
param([string]$Kit, [string]$Module, [string]$Script, [string]$Out)
$ErrorActionPreference = 'Stop'
. $Kit
Import-WtTestCore
Import-Module $Module -Force -DisableNameChecking
$t = New-WtTestData 'workflows-probe'
$run = $null
try {
    $info = Read-WtFlowScript $Script
    $run = Start-WtFlowProcess (New-WtFlowStartInfo $info @{} 'app') (New-WtFlowRecord $info @{} 'app' $false '')
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not (Test-WtFlowRunDone $run)) {
        [void](Read-WtFlowOutput $run)
        if ($watch.Elapsed.TotalSeconds -gt 30) { throw '제때 끝나지 않았습니다.' }
        Start-Sleep -Milliseconds 50
    }
    $held = $run.Open -contains $true
    $secs = [Math]::Round($watch.Elapsed.TotalSeconds, 1)
    [void](Read-WtFlowOutput $run)
    $status = Complete-WtFlowRun $run
    "$status|$held|$secs|$(@($run.Lines) -contains '부모 끝')" | Set-Content -LiteralPath $Out -Encoding utf8
} finally {
    # 남은 자식은 검사가 치운다 (앱은 끄지 않는다)
    if ($run) {
        foreach ($c in @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $($run.Id)")) {
            if ($c.CreationDate -ge $run.Started.AddSeconds(-1)) { Stop-Process -Id $c.ProcessId -Force -ErrorAction SilentlyContinue }
        }
    }
    Remove-WtTestData $t
}
'@, [System.Text.UTF8Encoding]::new($false))
    $start = [System.Diagnostics.ProcessStartInfo]::new((Join-Path $PSHOME 'pwsh.exe'))
    $kit = Join-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent) 'tests/TestKit.ps1'
    foreach ($a in '-NoLogo', '-NoProfile', '-NonInteractive', '-File', $probe, '-Kit', $kit, '-Module', (Join-Path $PSScriptRoot 'Scripts.psm1'), '-Script', $leaveChild, '-Out', $probeOut) { $start.ArgumentList.Add($a) }
    $start.UseShellExecute = $false
    $start.CreateNoWindow = $true
    $probeProcess = [System.Diagnostics.Process]::Start($start)
    $running.Add(@{ Process = $probeProcess })
    $probeExited = $probeProcess.WaitForExit(60000)
    $probeResult = if (Test-Path -LiteralPath $probeOut) { (Get-Content -LiteralPath $probeOut -Raw).Trim() } else { '(결과 없음)' }
    $parts = $probeResult.Split('|')
    Assert-WtTest '업무: 끝난 스크립트가 남긴 자식이 출력 통로를 붙잡아도 2초쯤 뒤에 끝낸다' ($parts.Count -eq 4 -and $parts[0] -eq 'success' -and $parts[1] -eq 'True' -and [double]$parts[2] -lt 20 -and $parts[3] -eq 'True') "(결과 · 붙잡음 · 초 · 마지막 줄: $probeResult)"
    Assert-WtTest '업무: 그렇게 끝낸 뒤에도 앱 프로세스가 끝난다 (실행 공간 스레드가 남지 않는다)' $probeExited

    # ---- 기록 · 업무 저장 ----
    $many = foreach ($i in 1..105) {
        [ordered]@{ id = "r$i"; script = 'x'; name = 'x'; flow = ''; mode = 'app'; whatIf = $false; values = @{}; started = (Get-Date '2026-01-01').AddMinutes($i).ToString('yyyy-MM-dd HH:mm:ss'); ended = ''; status = 'success'; exitCode = 0; tail = @() }
    }
    Write-WtStore -Name 'workflow-runs' -Schema 1 -Items @($many)
    Save-WtFlowRun ([ordered]@{ id = 'r200'; script = 'x'; name = 'x'; flow = ''; mode = 'app'; whatIf = $false; values = @{}; started = '2026-02-01 00:00:00'; ended = ''; status = 'success'; exitCode = 0; tail = @() })
    $kept = @(Get-WtFlowRuns)
    Assert-WtTest '업무: 실행 기록은 최근 100건만 둔다' ($kept.Count -eq 100 -and $kept[0].id -eq 'r200' -and $kept[-1].id -eq 'r7') "($($kept.Count) · $($kept[0].id) … $($kept[-1].id))"
    $flow = New-WtFlow 'PM 점검' $sample @{ Target = 'SRV-01'; Loud = $true; Gone = 'x' } 'console'
    Save-WtFlows @($flow)
    $back = @(Get-WtFlows)[0]
    $values = ConvertTo-WtFlowValues $back.values
    Assert-WtTest '업무: 저장한 업무를 다시 읽는다' ($back.title -eq 'PM 점검' -and $back.mode -eq 'console' -and $values.Target -eq 'SRV-01' -and $values.Loud -eq $true)
    Assert-WtTest '업무: 스크립트에 없는 값을 알아본다' ((@(Get-WtFlowStaleNames $info $values) -join ',') -eq 'Gone')
    Assert-WtTest '업무: 결과 표시는 글자 · 아이콘 · 색을 함께' ((Get-WtFlowStatusLook 'failed' $false).Text -eq '실패' -and (Get-WtFlowStatusLook 'failed' $false).Icon -and (Get-WtFlowStatusLook 'success' $true).Text -eq '미리보기 · 성공' -and (Format-WtFlowSpan ([timespan]::FromSeconds(65))) -eq '1분 5초')
    $spans = & $mod { @((Get-WtFlowRunSpan @{ started = ''; ended = '2026-10-24 14:10:42' }), (Get-WtFlowRunSpan @{ started = '어제'; ended = '' }), (Get-WtFlowRunSpan @{ started = '2026-10-24 14:10:40'; ended = '2026-10-24 14:10:42' })) }
    Assert-WtTest '업무: 기록의 시각이 비었거나 읽을 수 없으면 걸린 시간을 비워 둔다 (오류로 멈추지 않는다)' ($spans[0] -eq '' -and $spans[1] -eq '' -and $spans[2] -eq '2초') ($spans -join ' / ')

    # ---- 금지 동작 검사가 제대로 잡는지 (가짜 파일) ----
    $bannedDir = Join-Path $test.Root '금지 검사'
    [void][System.IO.Directory]::CreateDirectory($bannedDir)
    $badSamples = [ordered]@{
        'Iex.ps1' = "Invoke-Expression 'Get-Date'"
        'AddTypeInline.ps1' = "Add-Type @'`npublic class A {}`n'@"
        'AddTypeShort.ps1' = "Add-Type -TypeDef 'public class B {}'"
        'PolicyShort.ps1' = 'pwsh -ep bypass -File x.ps1'
        'Encoded.ps1' = "Start-Process pwsh -ArgumentList '-enc', 'SQBFAFgAIAAoAEcAZQB0AC0ARABhAHQAZQApAA=='"
        'WebClient.ps1' = '$c = New-Object Net.WebClient'
        'HttpClient.ps1' = '[System.Net.Http.HttpClient]::new()'
        'RestAlias.ps1' = 'irm https://example.com'
        'Task.ps1' = 'Register-ScheduledTask -TaskName x'
        'RunKey.ps1' = 'Set-ItemProperty "HKCU:\Software\Microsoft\Windows\CurrentVersion\Run" -Name x -Value y'
        'ScriptBlock.ps1' = "[scriptblock]::Create('Get-Date')"
    }
    $missed = foreach ($k in $badSamples.Keys) {
        $path = Join-Path $bannedDir $k
        [System.IO.File]::WriteAllText($path, $badSamples[$k], [System.Text.UTF8Encoding]::new($false))
        if (-not @(Get-WtBannedUse $path).Count) { $k }
    }
    $okPath = Join-Path $bannedDir 'Allowed.ps1'
    [System.IO.File]::WriteAllText($okPath, "Add-Type -AssemblyName System.Windows.Forms`n`$p = [System.Net.NetworkInformation.Ping]::new()`n`$t = [System.Net.Sockets.TcpClient]::new()`n`"-e 쓰는 글`"", [System.Text.UTF8Encoding]::new($false))
    $wrong = @(Get-WtBannedUse $okPath)
    Assert-WtTest '업무: 금지 동작 검사는 줄인 이름 · 별칭 · 위치 인수까지 잡고, 허용한 것(ping · TCP · -AssemblyName)은 넘긴다' (-not @($missed).Count -and -not $wrong.Count) "(놓침: $(@($missed) -join ', ') · 잘못 잡음: $($wrong -join ', '))"

    # ---- 저장소 scripts/가 약속을 지키는지 ----
    $repoScripts = Join-Path (Split-Path (Split-Path (Split-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent) -Parent) -Parent) -Parent) 'scripts'
    if (Test-Path -LiteralPath $repoScripts -PathType Container) {
        $files = @(Get-ChildItem -LiteralPath $repoScripts -Filter '*.ps1' -File -Recurse | Where-Object Extension -eq '.ps1')
        $bad = @(foreach ($f in $files) {
                $x = Read-WtFlowScript $f.FullName
                if ($x.Error) { "$($f.Name): $($x.Error)" }
                if (-not $x.Synopsis) { "$($f.Name): 도움말(.SYNOPSIS)이 없습니다" }
                foreach ($use in @(Get-WtBannedUse $f.FullName)) { "$($f.Name): 금지 명령 $use" }
            })
        Assert-WtTest "업무: 저장소 scripts/의 스크립트 $($files.Count)개가 업무 탭 약속을 지킨다" (-not $bad.Count) ($bad -join '; ')
        $ping = Join-Path $repoScripts 'network/Watch-MultiPing.ps1'
        if (Test-Path -LiteralPath $ping) {
            $pingInfo = Read-WtFlowScript $ping
            Assert-WtTest '업무: Watch-MultiPing은 콘솔 창으로 띄우고, 목록 파일 칸에 [찾아보기]가 붙는다' ($pingInfo.Console -and ($pingInfo.Fields | Where-Object Name -eq 'HostFile').Kind -eq 'file')
        }
    } else { Write-Host 'SKIP 저장소 scripts/ 검사 (scripts 폴더 없음)' }

    # ---- 기본 스크립트 폴더 ----
    $dataScripts = Join-Path $test.Data 'scripts'
    $reset = { & $mod { $script:defaultRoots = $null } }
    & $reset
    $first = @(& $mod { Get-WtFlowRoots })
    Assert-WtTest '업무: 처음에는 데이터 폴더의 scripts(내 스크립트)가 목록에 있고, 없으면 만든다' (
        $first.Count -eq 1 -and $first[0] -eq $dataScripts -and (Test-Path -LiteralPath $dataScripts -PathType Container) -and (& $mod { param($p) Get-WtFlowRootLabel $p } $dataScripts) -eq '내 스크립트') ($first -join ' / ')
    $appScripts = Join-Path $test.App 'scripts'
    [void][System.IO.Directory]::CreateDirectory((Join-Path $appScripts 'files'))
    [System.IO.File]::WriteAllText((Join-Path $appScripts 'files\Get-Example.ps1'), "<#`n.SYNOPSIS`n    예제`n#>`n'ok'", [System.Text.UTF8Encoding]::new($false))
    & $reset
    $withApp = @(& $mod { Get-WtFlowRoots })
    $appGroup = @(Find-WtFlowScripts @($appScripts))[0]
    Assert-WtTest '업무: 앱 파일 옆 scripts(예제 스크립트)도 저절로 목록에 넣는다' (
        $withApp.Count -eq 2 -and $withApp[1] -eq $appScripts -and (& $mod { param($p) Get-WtFlowRootLabel $p } $appScripts) -eq '예제 스크립트' -and $appGroup.Scripts[0].Name -eq 'Get-Example') ($withApp -join ' / ')
    Set-WtSetting 'workflows.roots' @("$dataScripts\", $scriptsRoot)
    $dedup = @(& $mod { Get-WtFlowRoots })
    Assert-WtTest '업무: [폴더 추가]한 폴더가 기본 폴더와 같으면 한 번만 보인다' ($dedup.Count -eq 3 -and $dedup[2] -eq $scriptsRoot) ($dedup -join ' / ')
    Set-WtSetting 'workflows.roots' @()
    # 빼면 기억해서, 다시 켜도(설정을 다시 읽어도) 생기지 않는다. [폴더 추가]로 고르면 다시 보인다
    & $mod { param($p) Remove-WtFlowRootPath $p } $dataScripts
    & $mod { param($p) Remove-WtFlowRootPath $p } $appScripts
    Initialize-WtSettings; & $reset
    $afterRemove = @(& $mod { Get-WtFlowRoots })
    Assert-WtTest '업무: 기본 폴더를 목록에서 빼면 다시 켜도 생기지 않는다 (폴더는 그대로)' (
        $afterRemove.Count -eq 0 -and @(Get-WtSetting 'workflows.hiddenRoots').Count -eq 2 -and (Test-Path -LiteralPath $dataScripts) -and (Test-Path -LiteralPath $appScripts)) ($afterRemove -join ' / ')
    $readd = & $mod { param($p) Add-WtFlowRootPath $p } $appScripts
    $again = & $mod { param($p) Add-WtFlowRootPath $p } $appScripts
    $afterAdd = @(& $mod { Get-WtFlowRoots })
    Assert-WtTest '업무: 뺀 기본 폴더를 [폴더 추가]로 고르면 다시 보이고, 같은 폴더를 또 더하지 않는다' (
        $readd -and -not $again -and $afterAdd.Count -eq 1 -and $afterAdd[0] -eq $appScripts -and @(Get-WtSetting 'workflows.roots').Count -eq 0) ($afterAdd -join ' / ')
    Set-WtSetting 'workflows.hiddenRoots' @()
    # 저장소 원본으로 띄울 때(앱 폴더 = apps\WorkTool\wpf): 저장소 맨 위 scripts/ 중 _template.ps1이 있는 것만 잡는다
    $repo = Join-Path $test.Root 'repo'
    $repoApp = Join-Path $repo 'apps\WorkTool\wpf'
    [void][System.IO.Directory]::CreateDirectory($repoApp)
    [void][System.IO.Directory]::CreateDirectory((Join-Path $repo 'scripts'))
    Set-Content -LiteralPath (Join-Path $repoApp 'datapath.txt') -Value $test.Data -Encoding utf8
    try {
        Set-WtAppRoot $repoApp; & $reset
        $noMark = @(& $mod { Get-WtFlowRoots })
        [System.IO.File]::WriteAllText((Join-Path $repo 'scripts\_template.ps1'), "'템플릿'", [System.Text.UTF8Encoding]::new($false))
        & $reset
        $marked = @(& $mod { Get-WtFlowRoots })
    } finally { Set-WtAppRoot $test.App; & $reset }
    Assert-WtTest '업무: 저장소 원본으로 띄우면 저장소 맨 위 scripts/(_template.ps1 있음)를 예제 스크립트로 넣는다' (
        $noMark.Count -eq 1 -and $marked.Count -eq 2 -and $marked[1] -eq (Join-Path $repo 'scripts')) "($($noMark -join ' / ') | $($marked -join ' / '))"

    if (-not (Test-WtTestWpf)) { Write-Host 'SKIP 업무 화면 (Windows STA에서만)'; return }

    # ---- 화면 ----
    Save-WtFlows @()
    Write-WtStore -Name 'workflow-runs' -Schema 1 -Items @()
    # 아래 화면 검사는 더한 폴더만 본다. 기본 폴더는 맨 끝에서 따로 본다
    Set-WtSetting 'workflows.hiddenRoots' @($dataScripts, $appScripts)
    Set-WtSetting 'workflows.roots' @($scriptsRoot, (Join-Path $test.Root '없는 폴더'))
    $addon = Get-WtAddon -Id 'workflows'
    # 안 골랐을 때 설명 자리: 숨김 호스트(WindowStyle=0, 창을 띄우지 않음)에 놓고 실제 배치로 본다.
    # 「설명」 머리 바로 아래 한 줄이 보이고(없으면 「최근 실행」 제목이 머리에 붙음), 고르면 빠지고, 다시 비우면 돌아온다.
    # 이 검사만의 화면을 쓴다: 호스트에서 떼어 낸 화면은 배치가 멈춰서(Measure가 아무것도 안 함) 아래 검사에 쓸 수 없다
    $hintText = '스크립트를 고르면 설명이 여기에 보입니다.'
    $helpView = New-WtTestView 'workflows'
    [void](& $addon.Refresh $helpView)
    $ui = & $mod { $script:ui }
    $helpSource = $null
    try {
        $helpParams = [Windows.Interop.HwndSourceParameters]::new('Workflows help test')
        $helpParams.WindowStyle = 0; $helpParams.Width = 1224; $helpParams.Height = 736
        $helpSource = [Windows.Interop.HwndSource]::new($helpParams); $helpSource.RootVisual = $helpView
        $placeHelp = {
            for ($pass = 0; $pass -lt 2; $pass++) {
                $helpView.Measure([Windows.Size]::new(1224, 736)); $helpView.Arrange([Windows.Rect]::new(0, 0, 1224, 736)); $helpView.UpdateLayout()
                [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [Windows.Threading.DispatcherPriority]::ApplicationIdle)
            }
            # 설명은 공용 보조 칸이다: 카드 = 펼친 면(Expanded), 머리 = Header
            $card = $ui.HelpSide.FindName('Expanded'); $first = $ui.HelpPanel.Children[0]
            $box = { param($e) $e.TransformToAncestor($card).TransformBounds([Windows.Rect]::new(0, 0, $e.ActualWidth, $e.ActualHeight)) }
            $recent = @($ui.HelpPanel.Children | Where-Object { $_ -is [Windows.Controls.TextBlock] -and $_.Text -ceq '최근 실행' })[0]
            # 스타일은 DynamicResource라 패널에서 빠진 뒤에는 풀리지 않는다: 놓여 있을 때 읽어 둔다
            @{ First = $first; Visible = $first.IsVisible; At = (& $box $first); Head = (& $box $ui.HelpSide.FindName('Header')); Width = $card.ActualWidth
                Recent = $(if ($recent) { & $box $recent }); Texts = @(Get-WtTestTexts $ui.HelpPanel)
                Sub = $first.Style -eq (Get-WtStyleDictionary)['T.Sub']; LineHeight = $first.LineHeight; Wrap = "$($first.TextWrapping)"; Trim = "$($first.TextTrimming)"; Tip = $first.ToolTip }
        }
        $empty = & $placeHelp; $hint = $empty.First
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } $sample
        $picked = & $placeHelp; $picked.HintVisible = $hint.IsVisible
        & $mod { Clear-WtFlowSelection }
        $cleared = & $placeHelp
    } finally { if ($helpSource) { $helpSource.RootVisual = $null; $helpSource.Dispose() } }
    $line = $empty.At
    Assert-WtTest '업무 사이드바 숨김 배치: 안 골랐을 때 「설명」 머리 바로 아래 T.Sub 한 줄(카드 안 · 말줄임 · 툴팁) 뒤 「최근 실행」, 고르면 빠지고 그 자리에 경로, 비우면 돌아옴' (
        $hint.Text -ceq $hintText -and $empty.Visible -and $empty.Sub -and $empty.Wrap -eq 'NoWrap' -and $empty.Trim -eq 'CharacterEllipsis' -and $empty.Tip -ceq $hintText -and
        $line.Width -gt 0 -and $line.Height -gt 0 -and $line.Height -lt 1.5 * $empty.LineHeight -and [Math]::Abs($line.Top - $empty.Head.Bottom) -le 1 -and
        $line.Left -ge 15 -and $line.Right -le $empty.Width - 15 -and $null -ne $empty.Recent -and $empty.Recent.Top -ge $line.Bottom + 11 -and
        -not $picked.HintVisible -and -not @($picked.Texts | Where-Object { $_ -ceq $hintText }).Count -and $picked.First.Text -ceq $sample -and $picked.Visible -and
        [Math]::Abs($picked.At.Top - $picked.Head.Bottom) -le 1 -and $cleared.First.Text -ceq $hintText -and $cleared.Visible -and [Math]::Abs($cleared.At.Top - $cleared.Head.Bottom) -le 1) (
        "한 줄 $($line) 보임 $($empty.Visible) T.Sub $($empty.Sub) 줄 높이 $($empty.LineHeight) $($empty.Wrap)/$($empty.Trim) · 머리 아래 $($empty.Head.Bottom) · 최근 실행 위 $($empty.Recent.Top) · 카드 폭 $($empty.Width) / 고른 뒤 첫 줄 '$($picked.First.Text)' 남은 줄 보임 $($picked.HintVisible) / 다시 '$($cleared.First.Text)' 보임 $($cleared.Visible)")
    # 아래 검사는 새 화면(호스트에 놓인 적 없음)으로 한다
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)
    $helpLook = & $mod {
        $side = $script:ui.HelpSide
        $card = $side.FindName('Expanded'); $head = $side.FindName('Header'); $button = $head.Children[0]
        $panels = @(& (Get-Module Shell) { param($r) Get-WtSidePanels $r } $script:ui.PageGrid)
        @{ Button = $button; Head = $head; Card = $card; Texts = @(Get-WtTestTexts $script:ui.HelpPanel); Panels = $panels }
    }
    # 일정 · 근태 · 메모와 같은 공용 보조 칸 하나(코어가 창 폭 · Ctrl+Shift+B로 접고 편다)이고, 키는 workflows.sidebar.collapsed
    Assert-WtTest '업무 사이드바: 공용 보조 칸(폭 280 · 제목 「설명」 · 접힘 키 workflows.sidebar.collapsed)' (
        $helpLook.Panels.Count -eq 1 -and $helpLook.Panels[0].Width -eq 280 -and $helpLook.Panels[0].Key -ceq 'workflows.sidebar.collapsed' -and
        $helpLook.Panels[0].Title.Text -ceq '설명' -and -not $helpLook.Panels[0].Independent) "$($helpLook.Panels.Count) $($helpLook.Panels[0].Width) $($helpLook.Panels[0].Key)"
    Assert-WtTest '업무 사이드바: 왼쪽 28×28 공통 접기 단추 · E76C · 글자 없음 · 툴팁 · 사용법 줄 없음' (
        $helpLook.Button.Style -eq (Get-WtStyleDictionary)['Sidebar.Collapse'] -and
        $helpLook.Button.Width -eq 28 -and $helpLook.Button.Height -eq 28 -and
        [Windows.Controls.DockPanel]::GetDock($helpLook.Button) -eq 'Left' -and
        (@(Get-WtTestTexts $helpLook.Button) -join '') -ceq [string][char]0xE76C -and $helpLook.Button.ToolTip -ceq '설명 접기' -and
        [Windows.Automation.AutomationProperties]::GetName($helpLook.Button) -ceq '설명 접기' -and
        -not @($helpLook.Texts | Where-Object { $_ -like '*도움말과 최근 실행 기록이*' }).Count -and $helpLook.Card.CornerRadius.TopLeft -eq 8)
    # 왼쪽 카드: 모듈이 하나면 모듈 줄 · 구분선이 없고, 목록 머리(스크립트 + 폴더 추가) · 트리 · 목록에서 빼기가 이 모듈의 목록 안에 있다
    $listLook = & (Get-Module Workflows) { @{ Rows = "$($script:ui.RowBox.Visibility)/$($script:ui.Divider.Visibility)"; List = $script:ui.ListHost.Content; View = $script:ui.ViewHost.Content; Left = $script:ui.Left.FindName('Title').Text } }
    $head = $listLook.List.Children[0]
    Assert-WtTest 'WPF 업무: 왼쪽 카드는 「업무」 · 목록 머리 「스크립트」 + [폴더 추가] · 트리 · [목록에서 빼기], 모듈이 하나면 모듈 줄 · 구분선은 없다' (
        $listLook.Rows -ceq 'Collapsed/Collapsed' -and $listLook.Left -ceq '업무' -and $head.Children[1].Text -ceq '스크립트' -and $head.Children[0].Children.Count -eq 1 -and $head.Children[0].Children[0].ToolTip -ceq '폴더 추가' -and
        [Windows.Automation.AutomationProperties]::GetName($head.Children[0].Children[0]) -ceq '폴더 추가' -and [object]::ReferenceEquals($listLook.List.Children[1], (& $mod { $script:ui.RemoveRoot })) -and
        [object]::ReferenceEquals($listLook.List.Children[2], (& $mod { $script:ui.Tree })) -and [object]::ReferenceEquals($listLook.View, (& $mod { $script:ui.PageGrid }))) $listLook.Rows
    # F5: 틀의 키 나누기 → 이 모듈 (실제 키 길은 아래 「셸 · 틀 · 이 모듈」에서 본다)
    $f5 = & (Get-Module Workflows) { @{ F5 = (Invoke-WtFrameKey ([System.Windows.Input.Key]::F5) ([System.Windows.Input.ModifierKeys]::None)); F6 = (Invoke-WtFrameKey ([System.Windows.Input.Key]::F6) ([System.Windows.Input.ModifierKeys]::None)) } }
    Assert-WtTest 'WPF 업무: F5는 스크립트 목록을 새로 읽고 알리며, 다른 키는 처리하지 않는다' ($f5.F5 -eq $true -and $f5.F6 -eq $false -and (& $mod { $script:ui.Note.Text }) -ceq '스크립트 목록을 새로 읽었습니다.')
    & $mod { Set-WtFlowNote '' }
    $top = & $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }
    Assert-WtTest 'WPF 업무: 목록은 저장한 업무 · 스크립트 폴더 · 없는 폴더 표시' ($top.Count -eq 3 -and $top[0] -eq '저장한 업무' -and $top[1] -eq '스크립트 폴더' -and $top[2] -eq '없는 폴더 · 폴더 없음') ($top -join ' / ')
    # 우클릭한 적이 있어도 키보드(Shift+F10)로 열면 고른 줄의 메뉴다
    $menuFor = & $mod {
        $tree = $script:ui.Tree; $was = $script:filling; $script:filling = $true
        $queue = [System.Collections.Generic.Queue[object]]::new(); foreach ($n in $tree.Items) { $queue.Enqueue($n) }; $leaf = $null
        while ($queue.Count -and -not $leaf) { $n = $queue.Dequeue(); if ($n.Tag.Kind -eq 'script') { $leaf = $n } else { foreach ($c in $n.Items) { $queue.Enqueue($c) } } }
        $leaf.IsSelected = $true; $tree.ContextMenu.Tag = $tree.Items[0].Tag   # 앞서 우클릭한 것: 메뉴가 없는 머리 줄
        foreach ($at in -1.0, 5.0) {
            $e = [Activator]::CreateInstance([System.Windows.Controls.ContextMenuEventArgs], [System.Reflection.BindingFlags]'NonPublic,Instance', $null, [object[]]@($tree, $true, $at, $at), $null)
            $e.RoutedEvent = [System.Windows.Controls.ContextMenuService]::ContextMenuOpeningEvent; $tree.RaiseEvent($e)
            "$($e.Handled)|$($tree.ContextMenu.Items[0].Tag.Shortcut.Key -ceq "script:$($leaf.Tag.Path)")"
        }
        $tree.ContextMenu.Tag = $null; $leaf.IsSelected = $false; $script:filling = $was
    }
    Assert-WtTest 'WPF 업무: 키보드로 연 메뉴는 고른 줄, 마우스로 연 메뉴는 누른 줄의 것이다(머리 줄은 없음)' (($menuFor -join ',') -ceq 'False|True,True|True') ($menuFor -join ',')
    & $mod { $script:testHelp = $script:ui.HelpPanel.Children[0]; Update-WtFlowsView }
    Assert-WtTest 'WPF 업무: 같은 도움말·실행 기록은 요소를 재사용한다' (& $mod { [object]::ReferenceEquals($script:testHelp,$script:ui.HelpPanel.Children[0]) })
    & $mod { $script:testNode = $script:ui.Tree.Items[1]; $script:testNode.IsExpanded = $false; $script:testNode.IsSelected = $true; Update-WtFlowsView }
    Assert-WtTest 'WPF 업무: 같은 트리는 재사용하고 진입 시 펼침·선택 초기화 유지' (& $mod {
        [object]::ReferenceEquals($script:testNode,$script:ui.Tree.Items[1]) -and $script:testNode.IsExpanded -and
            -not $script:testNode.IsSelected -and -not $script:ui.RemoveRoot.IsEnabled
    })
    & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } $sample
    $state = & $mod { @{ Fields = $script:fields.Count; Mode = (Get-WtFlowMode); Run = $script:ui.RunButton.IsEnabled; Preview = $script:ui.Preview.IsEnabled; Cancel = $script:ui.Cancel.IsEnabled; Title = $script:ui.Title.Text } }
    Assert-WtTest 'WPF 업무: 스크립트를 고르면 칸 · 실행 방식(콘솔) · 명령이 맞춰진다' ($state.Fields -eq 10 -and $state.Mode -eq 'console' -and $state.Run -and $state.Preview -and -not $state.Cancel -and $state.Title -eq 'Check-Sample')
    # 위험 단추 · 실행 명령 모양(11-22 실사용 보고 19 · 22): [업무 삭제]는 다른 탭의 삭제 · 닫기와 같은 Btn.Danger(본문 14 · 빨간 글자 · 선 없음).
    # [실행] · [미리보기] · [취소] · 실행 방식 묶음은 실제 배치 높이가 32(F.Height.Control)로 같고, 줄이 더 높아져도(묶음을 40으로 늘려 본다) 단추는 늘어나지 않는다. [취소] 아이콘은 Stop E71A
    $commandLook = & $mod {
        param($v)
        $v.Measure([System.Windows.Size]::new(1224, 736)); $v.Arrange([System.Windows.Rect]::new(0, 0, 1224, 736)); $v.UpdateLayout()
        $u = $script:ui; $styles = Get-WtStyleDictionary
        $modeBox = $u.Commands.Children[3]; $modeHeight = $modeBox.ActualHeight
        $modeBox.MinHeight = 40; $v.UpdateLayout(); $modeTall = $modeBox.ActualHeight
        @{ Danger = $u.DeleteFlow.Style -eq $styles['Btn.Danger']; Fg = [string]$u.DeleteFlow.Foreground.Color; Red = [string]$v.FindResource('B.Status.Error.Text').Color
            Size = $u.DeleteFlow.FontSize; Body = $v.FindResource('F.Body'); Line = [string]$u.DeleteFlow.BorderBrush.Color
            Heights = @(foreach ($b in $u.RunButton, $u.Preview, $u.Cancel) { $b.ActualHeight }); Mode = $modeHeight; Tall = $modeTall
            Icon = @(Get-WtTestTexts $u.Cancel)[0]; Control = $v.FindResource('F.Height.Control') }
        $modeBox.ClearValue([System.Windows.FrameworkElement]::MinHeightProperty); $v.UpdateLayout()
    } $view
    Assert-WtTest 'WPF 업무 숨김 배치: [업무 삭제]는 Btn.Danger(14 · 빨간 글자 · 선 없음), [실행] · [미리보기] · [취소] 높이 32 · [취소] 아이콘 E71A' (
        $commandLook.Danger -and $commandLook.Fg -ceq $commandLook.Red -and $commandLook.Size -eq $commandLook.Body -and $commandLook.Line -ceq '#00FFFFFF' -and
        $commandLook.Mode -eq $commandLook.Control -and $commandLook.Tall -eq 40 -and -not @($commandLook.Heights | Where-Object { [Math]::Abs($_ - $commandLook.Control) -gt 0.5 }).Count -and
        $commandLook.Icon -ceq [string][char]0xE71A) "삭제 $($commandLook.Danger) $($commandLook.Fg)/$($commandLook.Red) $($commandLook.Size) · 높이 $($commandLook.Heights -join ',') (묶음 $($commandLook.Mode) → $($commandLook.Tall)) · 아이콘 $(if ($commandLook.Icon) { '{0:X4}' -f [int]$commandLook.Icon[0] })"
    & $mod { Invoke-WtFlowRun }
    $err = & $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Error }
    Assert-WtTest 'WPF 업무: 필수 칸을 비우고 실행하면 칸 아래에 알리고 실행하지 않는다' ($err.Visibility -eq 'Visible' -and $err.Text -eq '값을 넣으세요.' -and -not (& $mod { $script:run }))
    & $mod { $script:testField = $script:fields[0]; Update-WtFlowsView }
    Assert-WtTest 'WPF 업무: 폼 재사용 때도 재진입 오류·화면 읽기 도움말 초기화' (& $mod {
        [object]::ReferenceEquals($script:testField,$script:fields[0]) -and $script:testField.Error.Visibility -eq 'Collapsed' -and
            -not [Windows.Automation.AutomationProperties]::GetHelpText($script:testField.Input)
    })
    $countState = & $mod {
        $x = $script:fields | Where-Object { $_.Field.Name -eq 'Count' }
        $x.Input.Text = '99'; Set-WtFlowFieldError $x
        $bad = @{ Text = $x.Error.Text; Help = [System.Windows.Automation.AutomationProperties]::GetHelpText($x.Input) }
        $x.Input.Text = '4'; Set-WtFlowFieldError $x
        $bad.After = $x.Error.Visibility
        $bad
    }
    Assert-WtTest 'WPF 업무: 숫자 칸은 칸을 떠날 때 범위를 알리고, 고치면 지운다 (화면 읽기용 도움말도)' ($countState.Text -eq '1 ~ 10 사이로 넣으세요.' -and $countState.Help -eq $countState.Text -and $countState.After -eq 'Collapsed')
    & $mod {
        ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text = 'SRV 02'
        foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') }
        Invoke-WtFlowRun
    }
    Assert-WtTest 'WPF 업무: 실행 중에는 [실행]을 막고 [취소]를 연다' ((& $mod { [bool]$script:run }) -and -not (& $mod { $script:ui.RunButton.IsEnabled }) -and (& $mod { $script:ui.Cancel.IsEnabled }))
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ((& $mod { [bool]$script:run }) -and $watch.Elapsed.TotalSeconds -lt 30) { & $mod { Update-WtFlowRunState }; Start-Sleep -Milliseconds 50 }
    $after = & $mod { @{ Out = $script:ui.Output.Text; Tag = ($script:ui.RunStatus.Child.Child.Children | ForEach-Object { if ($_ -is [System.Windows.Controls.TextBlock]) { $_.Text } }) -join ''; Runs = @($script:ui.HelpPanel.Children | Where-Object { $_ -is [System.Windows.Controls.ListBox] }) } }
    Assert-WtTest 'WPF 업무: 출력을 보여 주고 결과 · 최근 실행을 갱신한다' ($after.Out -like '*Target=`[SRV 02`]*' -and $after.Out -like '*■*끝 · 성공*' -and $after.Tag -like '*성공*' -and $after.Runs.Count -eq 1 -and $after.Runs[0].Items.Count -eq 1)
    # 업무로 저장: 이름 묻는 창만 바꾼다
    & $mod { function script:Read-WtFlowTitle { param($Suggest) '가짜 업무' } }
    & $mod { Save-WtFlowFromForm }
    $flowState = & $mod { @{ Flow = $script:flow; Title = $script:ui.Title.Text; Saved = @($script:ui.Tree.Items[0].Items | ForEach-Object { $_.Header.Children[1].Text }) } }
    Assert-WtTest 'WPF 업무: 업무로 저장하면 저장한 업무에 생기고 그 업무를 고른다' ($flowState.Flow.title -eq '가짜 업무' -and $flowState.Title -eq '가짜 업무' -and $flowState.Saved -contains '가짜 업무' -and $flowState.Flow.mode -eq 'app' -and $flowState.Flow.values.Target -eq 'SRV 02')
    Assert-WtTest 'WPF 업무: 저장한 뒤에도 방금 실행한 출력이 남는다' ((& $mod { $script:ui.Output.Text }) -like '*끝 · 성공*')
    # 스크립트에 지금 없는 칸의 값은 [업무 저장]해도 지우지 않는다 (param 이름이 잠깐 바뀌어도 잃지 않게)
    $stored = @(Get-WtFlows)
    $stored[0].values | Add-Member -NotePropertyName Gone -NotePropertyValue '옛 값' -Force
    Save-WtFlows $stored
    & $mod { param($id) $script:pendingFlow = $id; Update-WtFlowsView; ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text = 'SRV 03'; Save-WtFlowFromForm } $stored[0].id
    $merged = @(Get-WtFlows)[0].values
    Assert-WtTest 'WPF 업무: [업무 저장]은 지금 칸 값만 덮어쓰고 없는 칸의 값은 남긴다' ($merged.Target -eq 'SRV 03' -and $merged.Gone -eq '옛 값')
    & $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text = '고치는 중' }
    [void](& $addon.Refresh $view)
    Assert-WtTest 'WPF 업무: 다른 탭에 다녀와도 고치던 칸 값을 지킨다' ((& $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text }) -eq '고치는 중' -and (& $mod { $script:flow.title }) -eq '가짜 업무')
    & $mod { Remove-WtFlowCurrent }
    Assert-WtTest 'WPF 업무: 업무 삭제 뒤 실행 취소가 보인다' (@(Get-WtFlows).Count -eq 0 -and (& $mod { $script:ui.Undo.Visibility }) -eq 'Visible')
    & $mod { Restore-WtFlowDeleted }
    Assert-WtTest 'WPF 업무: 실행 취소로 업무를 되살린다' (@(Get-WtFlows).Count -eq 1 -and (& $mod { $script:flow.title }) -eq '가짜 업무')
    & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } (Join-Path $scriptsRoot 'NoHelp-Script.ps1')
    Assert-WtTest 'WPF 업무: 다른 스크립트를 고르면 앞 실행의 출력 · 결과를 비운다' (-not (& $mod { $script:ui.Output.Text }) -and (& $mod { $script:ui.OutputHint.Visibility }) -eq 'Visible' -and (& $mod { $script:ui.Status.Visibility }) -eq 'Collapsed')
    # 폼에 넣을 수 없는 필수 값(콘솔 창에서만 실행하는 이유)은 칸 위에, 비워 두면 기본값을 쓰는 값만 칸 아래에 알린다
    $notes = & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p }; @($script:ui.Form.Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] } | ForEach-Object Text) } (Join-Path $scriptsRoot 'more\Secret-Param.ps1')
    Assert-WtTest 'WPF 업무: 콘솔 창에서만 실행하는 이유는 칸 위에, 기본값을 쓰는 값만 칸 아래에 알린다' ($notes.Count -eq 2 -and $notes[0] -like '필수 값 AdminPassword*콘솔 창에서만*' -and $notes[1] -like '비밀 값 1개*: ApiToken') ($notes -join ' / ')
    $treeLook = & $mod {
        $folder = @($script:ui.Tree.Items[1].Items | Where-Object { $_.Tag.Kind -eq 'folder' })[0]
        @{ Styled = $null -ne $folder.Style -and $folder.Style -eq $script:ui.Tree.ItemContainerStyle; Trim = $folder.Header.Children[1].TextTrimming; Wrap = $folder.Header.Children[1].TextWrapping }
    }
    Assert-WtTest 'WPF 업무: 목록의 안쪽 항목도 맨 위 항목과 같은 모양이고, 긴 이름은 …로 줄인다' ($treeLook.Styled -and "$($treeLook.Trim)" -eq 'CharacterEllipsis' -and "$($treeLook.Wrap)" -eq 'NoWrap')
    # 칸이 많으면 폼만 스크롤하고 출력 칸에 높이를 남긴다. 칸이 적으면 폼은 칸 높이만큼만 써서 실행 명령이 폼 바로 아래에 붙는다
    $heights = & $mod {
        param($v, $many, $few)
        $size = { $v.Measure([System.Windows.Size]::new(1100, 640)); $v.Arrange([System.Windows.Rect]::new(0, 0, 1100, 640)); $v.UpdateLayout() }
        Select-WtFlowNode @{ Kind = 'script'; Path = $many }; & $size
        $r = @{ Max = $script:ui.FormScroll.MaxHeight; Form = $script:ui.FormScroll.ActualHeight; Extent = $script:ui.FormScroll.ExtentHeight; Out = $script:ui.OutArea.ActualHeight }
        Select-WtFlowNode @{ Kind = 'script'; Path = $few }; & $size
        $r.FewForm = $script:ui.FormScroll.ActualHeight; $r.FewMax = $script:ui.FormScroll.MaxHeight
        $r
    } $view $sample (Join-Path $scriptsRoot 'NoHelp-Script.ps1')
    Assert-WtTest 'WPF 업무: 칸이 많으면 폼만 스크롤하고 출력 칸에 높이를 남기며, 칸이 적으면 폼은 칸 높이만큼만 쓴다' ($heights.Max -lt 10000 -and $heights.Form -le $heights.Max + 1 -and $heights.Extent -gt $heights.Form -and $heights.Out -ge 120 -and $heights.FewForm -lt $heights.FewMax) ($heights | ConvertTo-Json -Compress)
    # 글자 「크게」(배율 1.12)에서도 세 칸 폼(대상 · 포트 · 대기 시간)의 마지막 칸이 잘리지 않는다(11-22 실사용 보고 14): 폼 전체가 출력 칸 120을 남기고
    # 들어가면 스크롤 없이 다 보인다. 1280 × 708 창의 내용(1224 × 644)에 실행 결과 줄이 보이는 상태로 실제 배치를 잰다
    # (실사용 화면은 1280 × 764였다. 화면 제목 줄 56이 없어져 가운데 카드 높이가 같은 크기로 맞췄다).
    # 이 높이에서 폼은 「남는 높이의 60% · 출력 240」 한도보다 크고 「출력 120」 한도 안이다(조건이 깨지면 검사 자료부터 본다)
    $threeRoot = Join-Path $test.Root '세 칸 폼'
    [void][System.IO.Directory]::CreateDirectory($threeRoot)
    $three = Join-Path $threeRoot 'Test-ThreeFields.ps1'
    [System.IO.File]::WriteAllText($three, @'
<#
.SYNOPSIS
    세 칸 폼 검사용 가짜 스크립트.
.PARAMETER Targets
    점검 대상 호스트 목록
.PARAMETER Ports
    확인할 TCP 포트 목록
.PARAMETER TimeoutMs
    대기 시간(ms)
#>
param(
    [Parameter(Mandatory)][string]$Targets,
    [string]$Ports = '443',
    [ValidateRange(100, 60000)][int]$TimeoutMs = 1500
)
"$Targets $Ports $TimeoutMs"
'@, [System.Text.UTF8Encoding]::new($false))
    $fontBefore = Get-WtSetting 'ui.fontScale'
    try {
        Set-WtSetting 'ui.fontScale' 'l'
        $fit = & $mod {
            param($v, $p)
            Select-WtFlowNode @{ Kind = 'script'; Path = $p }
            $watch = [System.Diagnostics.Stopwatch]::StartNew()
            while ((-not $script:info -or $script:info.Loading) -and $watch.ElapsedMilliseconds -lt 5000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
            $script:ui.Status.Visibility = 'Visible'
            Show-WtFlowResult ([pscustomobject]@{ started = '2026-11-22 19:16:35'; ended = '2026-11-22 19:16:36'; whatIf = $false; exitCode = 0 }) 'success'
            for ($pass = 0; $pass -lt 3; $pass++) { $v.Measure([System.Windows.Size]::new(1224, 644)); $v.Arrange([System.Windows.Rect]::new(0, 0, 1224, 644)); $v.UpdateLayout() }
            $u = $script:ui; $g = $u.CenterGrid
            $fixed = 0; foreach ($i in 0, 2, 3, 4) { $fixed += $g.RowDefinitions[$i].ActualHeight }
            $last = $script:fields[-1].Input
            @{ Fields = $script:fields.Count; Avail = $g.ActualHeight - $fixed; Need = $u.Form.DesiredSize.Height
                Viewport = $u.FormScroll.ViewportHeight; Extent = $u.FormScroll.ExtentHeight; View = $u.FormScroll.ActualHeight; Out = $u.OutArea.ActualHeight
                LastBottom = $last.TransformToAncestor($u.FormScroll).Transform([System.Windows.Point]::new(0, $last.ActualHeight)).Y }
        } $view $three
    } finally { Set-WtSetting 'ui.fontScale' $fontBefore }
    $band = $fit.Need -gt [Math]::Max($fit.Avail * 0.6, $fit.Avail - 240) -and $fit.Need -le $fit.Avail - 120
    Assert-WtTest 'WPF 업무 숨김 배치: 글자 크게 · 세 칸 폼이 출력 칸 120을 남기고 들어가면 스크롤 없이 다 보인다 (마지막 칸 아래 테두리가 폼 영역 안)' (
        $fit.Fields -eq 3 -and $band -and $fit.Extent -le $fit.Viewport + 0.5 -and $fit.LastBottom -le $fit.View + 0.5 -and $fit.Out -ge 112) ($fit | ConvertTo-Json -Compress)
    # 손으로 고쳤거나 망가진 기록(시작 시각이 빔)이 있어도 설명 · 최근 실행을 그린다
    Save-WtFlowRun ([ordered]@{ id = 'bad'; script = ''; name = '망가진 기록'; started = ''; ended = '2026-10-24 14:10:42'; status = 'success'; tail = @() })
    $badHelp = & $mod { Clear-WtFlowSelection; @($script:ui.HelpPanel.Children | Where-Object { $_ -is [System.Windows.Controls.ListBox] }) }
    Assert-WtTest 'WPF 업무: 시작 시각이 빈 기록이 있어도 최근 실행을 그린다' ($badHelp.Count -eq 1 -and @($badHelp[0].Items | Where-Object { $_.Tag.id -eq 'bad' }).Count -eq 1)
    # 「최근 실행」 줄(11-22 실사용 보고 22): 배지와 시각 줄은 「최근 실행」 제목과 같은 x에서 시작하고(±1), 두 줄 행 48 안 위아래 가운데라
    # 배지가 앞 행 구분선에 붙지 않는다(위 · 아래 여백이 같음). 실제 배치로 잰다
    $runLook = & $mod {
        param($v)
        for ($pass = 0; $pass -lt 2; $pass++) { $v.Measure([System.Windows.Size]::new(1224, 736)); $v.Arrange([System.Windows.Rect]::new(0, 0, 1224, 736)); $v.UpdateLayout() }
        $panel = $script:ui.HelpPanel
        $at = { param($e) $e.TransformToAncestor($panel).TransformBounds([System.Windows.Rect]::new(0, 0, $e.ActualWidth, $e.ActualHeight)) }
        $head = @($panel.Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] -and $_.Text -ceq '최근 실행' })[0]
        $list = @($panel.Children | Where-Object { $_ -is [System.Windows.Controls.ListBox] })[0]
        $rows = @(foreach ($i in 0, 1) { $list.ItemContainerGenerator.ContainerFromIndex($i) })
        @{ Head = (& $at $head); Rows = @(foreach ($r in $rows) { & $at $r }); Badges = @(foreach ($r in $rows) { & $at $r.Content.Children[0] }); Lines = @(foreach ($r in $rows) { & $at $r.Content.Children[1] }) }
    } $view
    $gapTop = $runLook.Badges[1].Top - $runLook.Rows[0].Bottom          # 앞 행 아래 구분선 ~ 둘째 행 배지 위
    $gapBottom = $runLook.Rows[1].Bottom - 1 - $runLook.Lines[1].Bottom  # 둘째 행 시각 줄 아래 ~ 그 행 구분선(1) 위
    Assert-WtTest '업무 최근 실행 숨김 배치: 배지 · 시각 줄 왼쪽 = 「최근 실행」 제목 왼쪽(±1), 배지는 앞 행 구분선에서 띄우고 위아래 여백이 같다' (
        $runLook.Rows.Count -eq 2 -and [Math]::Abs($runLook.Badges[0].Left - $runLook.Head.Left) -le 1 -and [Math]::Abs($runLook.Lines[0].Left - $runLook.Head.Left) -le 1 -and
        $gapTop -ge 3 -and [Math]::Abs($gapTop - $gapBottom) -le 1) "제목 $($runLook.Head.Left) · 배지 $($runLook.Badges[0].Left) · 시각 줄 $($runLook.Lines[0].Left) · 위 $gapTop · 아래 $gapBottom"
    # 좁은 창(11-22 실사용 보고 11): 일정 · 근태 · 메모와 같은 공용 보조 칸 규칙(디자인 6절)이다. 창 폭 1024(1200 미만)면 설명은 폭 28 레일로 시작해
    # 가운데 카드가 그만큼 넓어지고, 펼치면 가운데 위에 겹친다(폭 280 · 선 1). 1200 이상으로 늘리면 저장된 상태(펼침)로 돌아온다.
    # 창 폭은 코어가 보는 앱 창(Shell의 $script:window)을 가짜로 바꿔 흉내 내고(창은 띄우지 않음), 화면은 그 창의 내용 폭(창 − 메뉴 48 − 오른쪽 8)으로 놓는다
    $shellMod = Get-Module Shell
    $savedWindow = & $shellMod { $script:window }
    try {
        $narrow = & $mod {
            param($v, $shellMod)
            # 가운데 카드 · 오른쪽 칸은 모듈 화면 격자의 열(0 · 1)로 찾는다. 아래 두 번째 블록도 쓰게 모듈 범위에 둔다
            $script:testView = $v; $script:testShell = $shellMod
            $script:testColumn = { param($i) @($script:ui.PageGrid.Children | Where-Object { [System.Windows.Controls.Grid]::GetColumn($_) -eq $i })[0].ActualWidth }
            $script:testPanel = & $shellMod { param($r) @(Get-WtSidePanels $r)[0] } $script:ui.PageGrid
            $script:testLay = { param($w) for ($pass = 0; $pass -lt 2; $pass++) { $script:testView.Measure([System.Windows.Size]::new($w, 700)); $script:testView.Arrange([System.Windows.Rect]::new(0, 0, $w, 700)); $script:testView.UpdateLayout() } }
            $script:testResize = { param($winWidth) & $script:testShell { param($x) $script:window = [pscustomobject]@{ ActualWidth = $x; Width = $x } } $winWidth; if ($script:testPanel) { & $script:testShell { param($p) Update-WtSidePanel $p } $script:testPanel } }
            & $script:testResize 1024; & $script:testLay 968
            @{ Setting = [bool](Get-WtSetting 'workflows.sidebar.collapsed'); Side = (& $script:testColumn 1); Center = (& $script:testColumn 0); Rail = "$($script:testPanel.Rail.Visibility)" }
        } $view $shellMod
        Assert-WtTest 'WPF 업무 숨김 배치: 창 폭 1024면 설명은 레일 28로 시작하고 가운데 카드가 그만큼 넓다 (일정 · 근태와 같은 1200 기준, 설정은 그대로)' (
            -not $narrow.Setting -and $narrow.Side -eq 28 -and $narrow.Rail -eq 'Visible' -and $narrow.Center -ge 968 - 248 - 36 - 1) ($narrow | ConvertTo-Json -Compress)
        $overlay = & $mod {
            $panel = $script:testPanel
            $panel.Open.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Button]::ClickEvent)); & $script:testLay 968
            $r = @{ Over = "$($panel.Expanded.Visibility)"; OverWidth = $panel.Expanded.ActualWidth; OverBorder = $panel.Expanded.BorderThickness.Left; OverCenter = (& $script:testColumn 0)
                OverLeft = $panel.Expanded.TranslatePoint([System.Windows.Point]::new(0, 0), $script:ui.PageGrid).X
                CenterRight = $script:ui.Center.TranslatePoint([System.Windows.Point]::new($script:ui.Center.ActualWidth, 0), $script:ui.PageGrid).X }
            & $script:testResize 1280; & $script:testLay 1224
            $r.Wide = (& $script:testColumn 1); $r.WideBorder = $panel.Expanded.BorderThickness.Left; $r.WideCenter = (& $script:testColumn 0)
            $r
        }
    } finally { & $shellMod { param($w) $script:window = $w } $savedWindow }
    Assert-WtTest 'WPF 업무: 좁은 창에서 펼치면 가운데 위에 겹쳐 열고(폭 280 · 선 1 · 가운데 폭 그대로), 넓히면 펼친 칸 280으로 돌아온다' (
        $overlay.Over -eq 'Visible' -and $overlay.OverWidth -eq 280 -and $overlay.OverBorder -eq 1 -and $overlay.OverLeft -lt $overlay.CenterRight -and $overlay.OverCenter -eq $narrow.Center -and
        $overlay.Wide -eq 280 -and $overlay.WideBorder -eq 0 -and $overlay.WideCenter -ge 1224 - 248 - 288 - 1) ($overlay | ConvertTo-Json -Compress)
    $broken = New-WtFlow '망가진 업무' (Join-Path $scriptsRoot 'Bad-Syntax.ps1') @{ X = '1' } 'app'
    Save-WtFlows (@(Get-WtFlows) + [pscustomobject]$broken)
    & $mod { param($id) $script:pendingFlow = $id; Update-WtFlowsView } $broken.id
    $brokenState = & $mod { @{ Save = $script:ui.SaveFlow.IsEnabled; Tip = [string]$script:ui.SaveFlow.ToolTip; Run = $script:ui.RunButton.IsEnabled } }
    Assert-WtTest 'WPF 업무: 스크립트를 읽지 못하면 [업무 저장]을 막아 저장한 값을 지킨다' (-not $brokenState.Save -and $brokenState.Tip -like '*읽지 못해서*' -and -not $brokenState.Run)
    $lost = New-WtFlow '옮겨진 업무' (Join-Path $scriptsRoot '옮겨짐.ps1') @{} 'app'
    Save-WtFlows (@(Get-WtFlows) + [pscustomobject]$lost)
    & $mod { param($id) $script:pendingFlow = $id; Update-WtFlowsView } $lost.id
    $lostState = & $mod { @{ Sub = $script:ui.Sub.Text; Repick = $script:ui.Repick.Visibility; Run = $script:ui.RunButton.IsEnabled; Save = $script:ui.SaveFlow.IsEnabled } }
    Assert-WtTest 'WPF 업무: 스크립트가 없어진 업무는 [스크립트 다시 고르기]를 보이고 실행을 막는다' ($lostState.Sub -eq '스크립트 파일이 없습니다.' -and $lostState.Repick -eq 'Visible' -and -not $lostState.Run -and -not $lostState.Save)
    & $addon.OnOpen @{ Key = "flow:$($broken.id)" }
    Assert-WtTest 'WPF 업무: 바로 가기는 저장한 업무만 고르고 실행하지 않음 · 옛 홈 카드 제거' ((& $mod { $script:flow.id }) -ceq $broken.id -and -not (& $mod { Test-WtFlowBusy }) -and -not $addon.HomeCard)
    Assert-WtTest 'WPF 업무: 남아 있는 업무/없는 업무 구분' ((& $addon.ShortcutExists "flow:$($broken.id)") -and -not (& $addon.ShortcutExists 'flow:없는-id'))
    & $addon.OnOpen @{ Key = "script:$sleeper" }
    Assert-WtTest 'WPF 업무: 스크립트 바로 가기도 선택만 한다' ((& $mod { $script:info.Path }) -ceq $sleeper -and -not (& $mod { Test-WtFlowBusy }))
    # 실행 중: 고른 것이 없어져도 [취소] · 출력은 보이고, 콘솔 창 실행은 따로 띄울 수 있다
    & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p }; foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') }; Invoke-WtFlowRun } $sleeper
    $proc = & $mod { $script:run.Process }
    $running.Add(@{ Process = $proc })
    & $mod { Clear-WtFlowSelection }
    $busyState = & $mod { @{ Commands = $script:ui.Commands.Visibility; Out = $script:ui.OutArea.Visibility; Cancel = $script:ui.Cancel.IsEnabled } }
    Assert-WtTest 'WPF 업무: 실행 중에 고른 것이 없어져도 [취소]와 출력은 계속 보인다' ($busyState.Commands -eq 'Visible' -and $busyState.Out -eq 'Visible' -and $busyState.Cancel)
    $modeState = & $mod {
        param($p)
        Select-WtFlowNode @{ Kind = 'script'; Path = $p }
        foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'console') }
        $console = $script:ui.RunButton.IsEnabled
        foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') }
        @{ Console = $console; App = $script:ui.RunButton.IsEnabled; Why = [string]$script:ui.RunButton.ToolTip }
    } $sample
    Assert-WtTest 'WPF 업무: 앱 안 실행 중에도 콘솔 창 실행은 할 수 있고, 앱 안 실행은 이유와 함께 막는다' ($modeState.Console -and -not $modeState.App -and $modeState.Why -like '*실행 중*')
    # 앱을 끄면 앱 안 실행은 멈추고 기록한다
    & $addon.OnExit
    Assert-WtTest 'WPF 업무: 앱을 끄면 앱 안 실행을 멈추고 멈춤으로 기록한다' (-not (& $mod { $script:run }) -and @(Get-WtFlowRuns)[0].status -eq 'stopped')
    Set-WtSetting 'workflows.roots' @()
    Save-WtFlows @()
    & $mod { Clear-WtFlowSelection; Update-WtFlowsView }
    $emptySub = & $mod { $script:ui.Sub.Text }
    Save-WtFlows @([pscustomobject](New-WtFlow '외부에서 추가한 가짜 업무' $sample @{} 'app'))
    & $mod { Update-WtFlowsView }
    $addedSub = & $mod { $script:ui.Sub.Text }
    Save-WtFlows @()
    & $mod { Update-WtFlowsView }
    Assert-WtTest 'WPF 업무: 선택·폴더가 없어도 외부 업무 추가·비우기에 안내 갱신' (
        $emptySub -eq '스크립트 폴더를 더하면 그 안의 스크립트를 폼으로 실행합니다.' -and
        $addedSub -eq '왼쪽에서 스크립트나 저장한 업무를 고르세요.' -and (& $mod { $script:ui.Sub.Text }) -eq $emptySub)
    # 기본 폴더: 처음부터 목록에 정해 둔 이름으로 보이고, [목록에서 빼기]로 빼면 다시 들어와도 생기지 않는다
    Set-WtSetting 'workflows.hiddenRoots' @()
    & $mod { Update-WtFlowsView }
    $defaultTop = & $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }
    $emptyTip = & $mod { [string]$script:ui.Tree.Items[1].Items[0].ToolTip }
    & $mod { $n = $script:ui.Tree.Items[1]; $n.IsSelected = $true; Select-WtFlowNode $n.Tag; Remove-WtFlowRoot }
    [void](& $addon.Refresh $view)
    $removedTop = & $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }
    Assert-WtTest 'WPF 업무: 기본 폴더(내 스크립트 · 예제 스크립트)가 처음부터 보이고, 빼면 다시 생기지 않는다' (
        ($defaultTop -join '/') -eq '저장한 업무/내 스크립트/예제 스크립트' -and $emptyTip -like '*.ps1 파일을 넣고 F5*' -and ($removedTop -join '/') -eq '저장한 업무/예제 스크립트' -and
        (& $mod { $script:ui.Sub.Text }) -eq '왼쪽에서 스크립트나 저장한 업무를 고르세요.') "($($defaultTop -join '/') → $($removedTop -join '/'))"
    # 공용 보조 칸 전의 설정(workflows.help = $false, 설명을 접어 둔 사람)은 화면을 만들 때 한 번만 새 접힘 키로 옮긴다
    Set-WtSetting 'workflows.sidebar.collapsed' $false; Set-WtSetting 'workflows.help' $false
    $view = New-WtTestView 'workflows'
    $moved = @{ Collapsed = [bool](Get-WtSetting 'workflows.sidebar.collapsed'); Old = [bool](Get-WtSetting 'workflows.help'); Rail = "$((& $mod { $script:ui.HelpSide }).FindName('Rail').Visibility)" }
    Set-WtSetting 'workflows.sidebar.collapsed' $false
    Assert-WtTest 'WPF 업무: 예전에 설명을 접어 둔 설정은 공용 보조 칸의 접힘(레일)으로 한 번만 옮긴다' ($moved.Collapsed -and $moved.Old -and $moved.Rail -eq 'Visible') ($moved | ConvertTo-Json -Compress)
    [void](& $addon.Refresh $view)

    # ---- 셸 · 틀 · 이 모듈을 함께 꽂아 한 번: 바로 가기 열기(만들기 · 갱신 포함) · F5 · 끝내기 ----
    # 창 없는 숨김 호스트에 셸의 창 키 처리를 붙이고, 키는 입력 통로(InputManager)로 흘린다 (PreviewKeyDown → 처리 안 하면 KeyDown)
    $shellMod = Get-Module Shell
    $savedPage = & $shellMod { @{ Ui = $script:ui; Current = $script:current; Views = $script:views; Buttons = $script:navButtons } }
    $liveSource = $null
    try {
        Set-WtSetting 'workflows.roots' @($scriptsRoot)
        $live = [pscustomobject](New-WtFlow '함께 꽂은 업무' $sample @{ Target = 'SRV-09' } 'app')
        Save-WtFlows @($live)
        $liveNav = [Windows.Controls.RadioButton]::new(); $liveNav.Content = '가짜 메뉴'
        $livePage = [Windows.Controls.ContentControl]::new(); $livePage.Focusable = $false
        $liveHost = [Windows.Controls.DockPanel]::new()
        $liveHost.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $liveHost.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
        [Windows.Controls.DockPanel]::SetDock($liveNav, 'Left')
        foreach ($x in $liveNav, $livePage) { [void]$liveHost.Children.Add($x) }
        $liveParams = [Windows.Interop.HwndSourceParameters]::new('Workflows live test')
        $liveParams.WindowStyle = 0; $liveParams.Width = 1280; $liveParams.Height = 640
        $liveSource = [Windows.Interop.HwndSource]::new($liveParams); $liveSource.RootVisual = $liveHost
        & $shellMod {
            param($HostElement, $Page)
            $HostElement.Add_PreviewKeyDown({ param($s, $e) Invoke-WtShellKey $e })
            $script:ui = @{ PageHost = $Page }; $script:navButtons = @{}; $script:views = @{}; $script:current = $null
        } $liveHost $livePage
        Open-WtPage -Id 'workflows' -Args @{ Key = "flow:$($live.id)" }
        $liveHost.Measure([Windows.Size]::new(1280, 640)); $liveHost.Arrange([Windows.Rect]::new(0, 0, 1280, 640)); $liveHost.UpdateLayout()
        $opened = & $mod { @{ Flow = [string]$script:flow.id; Title = $script:ui.Title.Text; Target = ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text; Tree = @($script:ui.Tree.Items).Count; Busy = (Test-WtFlowBusy) } }
        Assert-WtTest '업무 함께 꽂기: 셸로 홈 바로 가기를 열면 틀이 이 모듈을 만들고 갱신한 뒤 그 업무를 고른다 (실행하지 않음)' (
            (& $shellMod { $script:current }) -ceq 'workflows' -and $opened.Flow -ceq $live.id -and $opened.Title -ceq '함께 꽂은 업무' -and $opened.Target -ceq 'SRV-09' -and $opened.Tree -ge 2 -and -not $opened.Busy) ($opened | ConvertTo-Json -Compress)
        # 이 모듈의 F5 처리가 몇 번 불리는지 센다
        & $mod { $script:testF5 = 0; $script:testFlowKey = ${function:Invoke-WtFlowKey}; function script:Invoke-WtFlowKey { param($Key, $Modifiers) if ($Key -eq 'F5') { $script:testF5++ }; & $script:testFlowKey $Key $Modifiers } }
        $pressF5 = {
            param($Target)
            & $mod { $script:testF5 = 0; Set-WtFlowNote '' }
            $focused = $Target.Focus()
            $e = [Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice, $liveSource, 0, [Windows.Input.Key]::F5)
            $e.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent
            [void][Windows.Input.InputManager]::Current.ProcessInput($e)
            & $mod { param($f) "$f/$($script:testF5)/$($script:ui.Note.Text)" } $focused
        }
        $want = 'True/1/스크립트 목록을 새로 읽었습니다.'
        $targetBox = & $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input }
        $targetBox.Text = 'SRV-10'
        $treeRow = & $mod { $script:ui.Tree.Items[0].Items[0] }
        $results = [ordered]@{ 메뉴 = (& $pressF5 $liveNav); 트리 = (& $pressF5 $treeRow) }
        $results['글 칸'] = & $pressF5 (& $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input })
        $results['단추'] = & $pressF5 (& $mod { $script:ui.RunButton })
        $results['출력'] = & $pressF5 (& $mod { $script:ui.Output })
        $bad = @($results.Keys | Where-Object { $results[$_] -cne $want })
        Assert-WtTest '업무 함께 꽂기: F5는 포커스가 왼쪽 메뉴 · 트리 · 글 칸 · 단추 · 출력 어디에 있어도 한 번만 목록을 새로 읽고, 고치던 칸 값은 그대로다' (
            -not $bad.Count -and (& $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text }) -ceq 'SRV-10') (@($results.Keys | ForEach-Object { "$_=$($results[$_])" }) -join ' · ')
        & $mod { Set-Item function:script:Invoke-WtFlowKey $script:testFlowKey }
        # 끝내기: 셸이 부르는 순서(묻기 → 저장 마무리 → 정리). 앱 안 실행을 멈추고 기록한다
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p }; foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') }; Invoke-WtFlowRun } $sleeper
        $liveProcess = & $mod { $script:run.Process }
        $liveId = $liveProcess.Id
        $running.Add(@{ Process = $liveProcess })
        $liveTab = Get-WtAddon -Id 'workflows'
        $asks = & $liveTab.ConfirmExit.Pending
        $savedAll = & $shellMod { Save-WtPendingChanges -Purpose exit -Only 'workflows' }
        & $liveTab.OnExit
        Assert-WtTest '업무 함께 꽂기: 끝낼 때 묻지 않고 저장을 마치며, 앱 안 실행을 멈추고 멈춤으로 기록한다' (
            $asks -eq $false -and $savedAll -eq $true -and -not (& $mod { $script:run }) -and -not (Get-Process -Id $liveId -ErrorAction Ignore) -and @(Get-WtFlowRuns)[0].status -eq 'stopped') "묻기 $asks 저장 $savedAll 기록 $(@(Get-WtFlowRuns)[0].status)"
    } finally {
        & $shellMod { param($s) $script:ui = $s.Ui; $script:current = $s.Current; $script:views = $s.Views; $script:navButtons = $s.Buttons } $savedPage
        if ($liveSource) { $liveSource.RootVisual = $null; $liveSource.Dispose() }
    }
    Save-WtFlows @()
    $view = New-WtTestView 'workflows'
    [void](& $addon.Refresh $view)

    # ---- 응답 없는 공유 폴더: 스크립트 폴더 찾기 · 스크립트 읽기 · 프로세스 시작이 돌아오지 않아도 화면은 짧게만 기다린다 ----
    # 가짜 서버 이름(\\wt-hang-*)의 경로만 문 앞에서 멈추고, 문이 열린 뒤에도 디스크 · 네트워크에는 가지 않는다
    $hangRoot = '\\wt-hang-scan\share\scripts'
    $gate = New-WtTestGate
    try {
        & $mod {
            $script:savedWork = @{ Scan = $script:scanWork; Read = $script:readCall; Start = $script:startWork; ScanTimeout = $script:scanTimeoutMs; ReadTimeout = $script:readTimeoutMs; StartWait = $script:startWaitMs; StartTimeout = $script:startTimeoutMs }
            $script:scanWork = {
                param($root, $max)
                if ($root -like '\\wt-hang-*') {
                    $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Entered.Set(); [void]$g.Gate.WaitOne()
                    return [pscustomobject]@{ Root = $root; Missing = $true; Scripts = @() }
                }
                @(Find-WtFlowScripts @($root) $max)[0]
            }
            # 읽기는 .NET 호출 하나라서 문을 기다리는 호출로 바꾼다 (문이 열리면 끝나고, 디스크에는 가지 않는다)
            $script:readCall = {
                param($path)
                if ($path -like '\\wt-hang-*') { return (New-WtCall ([AppDomain]::CurrentDomain.GetData('WtTestGate').Gate) WaitOne) }
                New-WtCall ([System.IO.File]) ReadAllText $path
            }
            # 프로세스 시작: 문 앞에서 기다린 뒤 실제 만들기(Start-WtFlowChild · 소유권 처리)를 그대로 돌린다
            $script:startWork = { param($start, $owner) $g = [AppDomain]::CurrentDomain.GetData('WtTestGate'); [void]$g.Gate.WaitOne(); Start-WtFlowChild $start $owner }
            $script:scanTimeoutMs = 400; $script:readTimeoutMs = 400
        }
        Set-WtSetting 'workflows.roots' @($scriptsRoot, $hangRoot)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        [void](& $addon.Refresh $view)
        $refreshMs = $watch.ElapsedMilliseconds
        $entered = $gate.Entered.WaitOne(5000)
        $hangLabels = & $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }
        Assert-WtTest "WPF 업무 안정성: 응답 없는 스크립트 폴더가 있어도 목록은 잠깐만 기다리고 다른 폴더는 바로 보인다 (${refreshMs}ms)" (
            $entered -and $refreshMs -lt 2000 -and $hangLabels -contains 'share\scripts · 읽는 중…' -and $hangLabels -contains '스크립트 폴더') ($hangLabels -join ' / ')
        Start-Sleep -Milliseconds 500
        Update-WtWork
        & $mod { Show-WtFlowTree }
        $slowLabels = & $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }
        $stuckBefore = (Get-WtWorkInfo).Abandoned
        $watch.Restart(); [void](& $addon.Refresh $view); $againMs = $watch.ElapsedMilliseconds
        Assert-WtTest "WPF 업무 안정성: 시간이 지나면 「응답 없음」으로 보이고, F5를 눌러도 답 없는 폴더에는 새로 묻지 않는다 (${againMs}ms)" (
            $slowLabels -contains 'share\scripts · 응답 없음' -and $stuckBefore -eq 1 -and (Get-WtWorkInfo).Abandoned -eq 1 -and $againMs -lt 2000 -and
            (& $mod { @($script:ui.Tree.Items | ForEach-Object { $_.Header.Children[1].Text }) }) -contains 'share\scripts · 응답 없음') ($slowLabels -join ' / ')
        # 같은 공유에 답 없는 작업이 남아 있으면 그 폴더의 스크립트는 읽으러 가지 않고 바로 알린다
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } "$hangRoot\Any.ps1"
        Assert-WtTest 'WPF 업무 안정성: 답 없는 공유의 스크립트를 고르면 기다리지 않고 응답 없음을 알린다' ((& $mod { $script:ui.Sub.Text }) -like '스크립트 폴더가 응답하지 않습니다*' -and -not (& $mod { $script:ui.RunButton.IsEnabled }))
        # 스크립트 읽기가 돌아오지 않음: 「읽는 중」을 보였다가 시간이 지나면 응답 없음으로 바꾼다
        $watch.Restart()
        & $mod { Select-WtFlowNode @{ Kind = 'script'; Path = '\\wt-hang-read\share\Slow.ps1' } }
        $readMs = $watch.ElapsedMilliseconds
        $reading = & $mod { @{ Sub = $script:ui.Sub.Text; Run = $script:ui.RunButton.IsEnabled; Loading = $script:info.Loading } }
        Start-Sleep -Milliseconds 500
        Update-WtWork
        $readSlow = & $mod { @{ Sub = $script:ui.Sub.Text; Run = $script:ui.RunButton.IsEnabled } }
        Assert-WtTest "WPF 업무 안정성: 스크립트 읽기가 돌아오지 않아도 잠깐만 기다리고 「읽는 중」 → 응답 없음 (${readMs}ms)" (
            $readMs -lt 1500 -and $reading.Loading -and $reading.Sub -eq '스크립트를 읽는 중입니다…' -and -not $reading.Run -and $readSlow.Sub -like '스크립트 폴더가 응답하지 않습니다*' -and -not $readSlow.Run) "($($reading.Sub) → $($readSlow.Sub))"
        # 프로세스 시작이 돌아오지 않음(작업 폴더가 응답 없는 공유): [실행]은 잠깐만 기다리고, [취소] · 끄기는 기다리지 않는다
        # 오래 도는 스크립트로 시작한다: 늦게 만들어진 프로세스가 남는지 보려고
        Set-WtSetting 'workflows.roots' @($scriptsRoot)
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p }; foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') } } $sleeper
        $watch.Restart(); $cancelledWork = & $mod { Invoke-WtFlowRun; $script:starting.Work }; $startMs = $watch.ElapsedMilliseconds
        $startState = & $mod { @{ Starting = [bool]$script:starting; Run = [bool]$script:run; RunButton = $script:ui.RunButton.IsEnabled; Cancel = $script:ui.Cancel.IsEnabled; Note = $script:ui.Note.Text } }
        & $mod { Stop-WtFlowRun }
        $cancelState = & $mod { @{ Starting = [bool]$script:starting; Note = $script:ui.Note.Text; RunButton = $script:ui.RunButton.IsEnabled } }
        Assert-WtTest "WPF 업무 안정성: 시작이 돌아오지 않아도 [실행]은 잠깐만 기다리고, [취소]하면 바로 풀린다 (${startMs}ms)" (
            $startMs -lt 2500 -and $startState.Starting -and -not $startState.Run -and -not $startState.RunButton -and $startState.Cancel -and $startState.Note -like '스크립트를 시작하는 중*' -and
            -not $cancelState.Starting -and $cancelState.Note -eq '실행을 취소했습니다.' -and $cancelState.RunButton) ($startState | ConvertTo-Json -Compress)
        $startWork = & $mod { Invoke-WtFlowRun; $script:starting.Work }
        $watch.Restart(); & $addon.OnExit; $exitMs = $watch.ElapsedMilliseconds
        Assert-WtTest "WPF 업무 안정성: 시작 중인 실행이 남아도 앱을 끌 때 기다리지 않고 버린다 (${exitMs}ms)" ($exitMs -lt 300 -and -not (& $mod { $script:starting }) -and $startWork.State -eq 'stopped' -and $startWork.Cancel.Value)
        # 답이 오면 두 시작 작업이 실제로 프로세스를 만든다. 취소 · 종료 뒤라서 만든 쪽이 바로 끝낸다 (넘겨받을 화면이 없어도 남지 않는다)
        [void]$gate.Gate.Set()
        $watch.Restart()
        while (-not ($cancelledWork.Handle.IsCompleted -and $startWork.Handle.IsCompleted) -and $watch.ElapsedMilliseconds -lt 15000) { Start-Sleep -Milliseconds 50 }
        Update-WtWork
        $left = @(); $watch.Restart()
        do { Start-Sleep -Milliseconds 100; $left = @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $PID" | Where-Object { $_.CommandLine -like '*Long-Sleep*' }) } while ($left.Count -and $watch.ElapsedMilliseconds -lt 3000)
        Assert-WtTest '업무 안정성: 시작을 취소하거나 앱을 끈 뒤 늦게 만들어진 프로세스는 만든 쪽이 끝낸다' (
            $cancelledWork.Handle.IsCompleted -and $startWork.Handle.IsCompleted -and -not $left.Count -and (& $mod { $script:ui.Note.Text }) -eq '실행을 취소했습니다.') "(남은 자식 $($left.Count)개)"
        foreach ($c in $left) { try { Stop-Process -Id $c.ProcessId -Force } catch { } }
        # 만들기는 끝났지만 화면이 아직 넘겨받지 않았을 때(화면 타이머가 돌기 전) 앱을 끄면, 그 자식도 끝난다
        & $mod { $script:startWork = $script:savedWork.Start; $script:startWaitMs = 0 }
        $handoff = & $mod { Invoke-WtFlowRun; $script:starting }
        $watch.Restart()
        while (-not $handoff.Work.Handle.IsCompleted -and $watch.ElapsedMilliseconds -lt 15000) { Start-Sleep -Milliseconds 50 }   # Update-WtWork는 부르지 않는다 (넘겨받지 않게)
        $made = [bool]$handoff.Owner.Process -and -not $handoff.Owner.Taken
        & $addon.OnExit
        $left = @(); $watch.Restart()
        do { Start-Sleep -Milliseconds 100; $left = @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $PID" | Where-Object { $_.CommandLine -like '*Long-Sleep*' }) } while ($left.Count -and $watch.ElapsedMilliseconds -lt 3000)
        Assert-WtTest '업무 안정성: 프로세스를 만든 뒤 화면이 넘겨받기 전에 앱을 끄면 그 자식도 끝난다' ($made -and -not $left.Count -and -not (& $mod { $script:starting })) "(만듦 $made · 남은 자식 $($left.Count)개)"
        foreach ($c in $left) { try { Stop-Process -Id $c.ProcessId -Force } catch { } }
        # 시작이 시간 초과된 뒤에 프로세스가 늦게 만들어지면, 취소와 같이 만든 쪽이 그 자식을 끝낸다
        [void]$gate.Gate.Reset()
        & $mod { $script:startWork = { param($start, $owner) [void][AppDomain]::CurrentDomain.GetData('WtTestGate').Gate.WaitOne(); Start-WtFlowChild $start $owner }; $script:startTimeoutMs = 300 }
        $lateWork = & $mod { Invoke-WtFlowRun; $script:starting.Work }
        Start-Sleep -Milliseconds 500; Update-WtWork
        $lateNote = & $mod { $script:ui.Note.Text }
        [void]$gate.Gate.Set()
        $watch.Restart()
        while (-not $lateWork.Handle.IsCompleted -and $watch.ElapsedMilliseconds -lt 15000) { Start-Sleep -Milliseconds 50 }
        $left = @(); $watch.Restart()
        do { Start-Sleep -Milliseconds 100; $left = @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $PID" | Where-Object { $_.CommandLine -like '*Long-Sleep*' }) } while ($left.Count -and $watch.ElapsedMilliseconds -lt 3000)
        Assert-WtTest '업무 안정성: 시작이 시간 초과된 뒤 늦게 만들어진 프로세스는 만든 쪽이 끝낸다' (
            $lateWork.TimedOut -and $lateWork.Handle.IsCompleted -and -not $left.Count -and $lateNote -like '실행하지 못했습니다*' -and -not (& $mod { $script:starting })) "(남은 자식 $($left.Count)개 · $lateNote)"
        foreach ($c in $left) { try { Stop-Process -Id $c.ProcessId -Force } catch { } }
    } finally {
        Remove-WtTestGate $gate
        & $mod {
            if ($script:savedWork) {
                $script:scanWork = $script:savedWork.Scan; $script:readCall = $script:savedWork.Read; $script:startWork = $script:savedWork.Start
                $script:scanTimeoutMs = $script:savedWork.ScanTimeout; $script:readTimeoutMs = $script:savedWork.ReadTimeout; $script:startWaitMs = $script:savedWork.StartWait; $script:startTimeoutMs = $script:savedWork.StartTimeout
            }
        }
    }
    Assert-WtTest 'WPF 업무 안정성: 문을 열면 남은 화면 밖 작업이 모두 끝나 치워진다' ((Get-WtWorkInfo).Running -eq 0 -and (Get-WtWorkInfo).Abandoned -eq 0 -and -not (Test-WtWorkStuck (Get-WtPathKey $hangRoot)))

    # 끝낼 때 정리(남은 자식 찾기)는 작업 수 한도와 따로 둔다: 응답 없는 조회가 한도를 채운 채 앱을 꺼도, 끝난 스크립트가 남긴 자식을 끝낸다
    $gate = New-WtTestGate
    $hung = @()
    try {
        $run = Start-WtFlowProcess (New-WtFlowStartInfo $leaveInfo @{} 'app') (New-WtFlowRecord $leaveInfo @{} 'app' $false '')
        $running.Add($run)
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while (-not $run.Process.HasExited -and $watch.Elapsed.TotalSeconds -lt 30) { [void](Read-WtFlowOutput $run); Start-Sleep -Milliseconds 50 }
        $runId = $run.Id; $runStarted = $run.Started
        $workModule = Get-Module Work
        $max = & $workModule { $script:maxJobs }
        $hung = @(for ($i = (& $workModule { $script:jobs.Count }); $i -lt $max; $i++) { Start-WtWork $wtTestHang -Key 'path:\\wt-test\cap' -OnDone { } })
        $full = $null; try { [void](Start-WtWork { 1 } -OnDone { }) } catch { $full = $_.Exception }
        & $mod { param($r) $script:run = $r } $run
        & $addon.OnExit
        $left = @(); $watch.Restart()
        do { Start-Sleep -Milliseconds 200; $left = @(Get-CimInstance -ClassName Win32_Process -Filter "ParentProcessId = $runId" | Where-Object { $_.CreationDate -ge $runStarted.AddSeconds(-1) }) } while ($left.Count -and $watch.ElapsedMilliseconds -lt 4000)
        Assert-WtTest '업무 안정성: 작업 수 한도가 찬 채 앱을 꺼도 끝난 스크립트가 남긴 자식을 찾아 끝낸다' ($full -is [System.InvalidOperationException] -and -not $left.Count) "(남은 자식 $($left.Count)개)"
        foreach ($c in $left) { try { Stop-Process -Id $c.ProcessId -Force } catch { } }
    } finally {
        Stop-WtWork $hung
        Remove-WtTestGate $gate
    }

    # ---- 고른 것의 수명: 스크립트 읽기가 늦게 와도 고치던 값을 지키고, 그 사이 고른 것이 사라졌으면 결과를 넣지 않는다 ----
    # 읽기 호출만 끝을 검사가 정하는 호출로 바꾼다 (Seq · 수명 확인 · 칸 값 다시 넣기는 그대로 돈다)
    $editScript = Write-WtTestScript 'Edit-Target.ps1' "<#`n.SYNOPSIS`n    고치던 값 시험`n#>`nparam([Parameter(Mandatory)][string]`$Target)`n`$Target"
    Set-WtSetting 'workflows.roots' @($scriptsRoot)
    $savedRead = & $mod { @{ Read = $script:readCall; Wait = $script:readWaitMs } }
    try {
        & $mod { $script:readWaitMs = 50; $script:readCall = { param($path) $r = [AppDomain]::CurrentDomain.GetData('WtTestRead'); if ($r -and $path -eq $r.Path) { New-WtCall $r.Task get_Result } else { New-WtCall ([System.IO.File]) ReadAllText $path } } }
        [void](& $addon.Refresh $view)
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } $editScript
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        & $mod { ($script:fields | Where-Object { $_.Field.Name -eq 'Target' }).Input.Text = '편집값' }
        $tcs = [System.Threading.Tasks.TaskCompletionSource[string]]::new()
        [AppDomain]::CurrentDomain.SetData('WtTestRead', @{ Path = $editScript; Task = $tcs.Task })
        & $mod { Show-WtFlowTree; Show-WtFlowTree }   # 늦게 끝난 폴더 찾기 두 번이 목록을 다시 그리고, 고른 스크립트를 다시 읽는다
        $tcs.SetResult([System.IO.File]::ReadAllText($editScript))
        $watch = [System.Diagnostics.Stopwatch]::StartNew()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        $kept = & $mod { $f = $script:fields | Where-Object { $_.Field.Name -eq 'Target' }; if ($f) { $f.Input.Text } }
        Assert-WtTest '업무 안정성: 목록을 두 번 다시 그리는 동안 읽기가 늦어도 고치던 칸 값이 남는다' ($kept -eq '편집값') "(칸 값 '$kept')"
        # 칸 없는 스크립트: 고른 실행 방식(콘솔)도 칸 수와 상관없이 고른 것의 수명에 남는다 (다시 읽기가 늦어도)
        $noField = Write-WtTestScript 'No-Field.ps1' "<#`n.SYNOPSIS`n    칸 없음`n#>`n'ok'"
        [void](& $addon.Refresh $view)
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } $noField
        $watch.Restart()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        & $mod { foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'console') } }
        $tcs = [System.Threading.Tasks.TaskCompletionSource[string]]::new()
        [AppDomain]::CurrentDomain.SetData('WtTestRead', @{ Path = $noField; Task = $tcs.Task })
        & $mod { Show-WtFlowTree }
        $during = & $mod { [bool]$script:info.Loading }
        $tcs.SetResult([System.IO.File]::ReadAllText($noField))
        $watch.Restart()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        $modeAfter = & $mod { Get-WtFlowMode }
        Assert-WtTest '업무 안정성: 칸 없는 스크립트도 다시 읽기가 늦어도 고른 실행 방식이 남는다' ($during -and $modeAfter -eq 'console') "(다시 읽음 $during · 방식 $modeAfter)"
        # 「읽는 중」 화면에서 바꾼 실행 방식도 바꾸는 순간 수명에 남는다 (읽기가 끝나도, 앞서 남긴 방식이 덮지 않는다)
        $tcs = [System.Threading.Tasks.TaskCompletionSource[string]]::new()
        [AppDomain]::CurrentDomain.SetData('WtTestRead', @{ Path = $noField; Task = $tcs.Task })
        & $mod { Show-WtFlowTree }
        $loadingNow = & $mod { [bool]$script:info.Loading }
        & $mod { foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'app') } }
        $tcs.SetResult([System.IO.File]::ReadAllText($noField))
        $watch.Restart()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        $modeAfter = & $mod { Get-WtFlowMode }
        & $mod { foreach ($rb in $script:ui.ModeButtons) { $rb.IsChecked = ($rb.Tag.Value -eq 'console') } }
        & $mod { param($p) Select-WtFlowNode @{ Kind = 'script'; Path = $p } } $editScript
        $watch.Restart()
        while ((& $mod { $script:info -and $script:info.Loading }) -and $watch.ElapsedMilliseconds -lt 3000) { Update-WtWork; Start-Sleep -Milliseconds 20 }
        $otherMode = & $mod { Get-WtFlowMode }
        Assert-WtTest '업무 안정성: 「읽는 중」에 바꾼 실행 방식도 읽은 뒤에 남고, 다른 스크립트를 고르면 그 스크립트의 방식으로 시작한다' (
            $loadingNow -and $modeAfter -eq 'app' -and $otherMode -eq 'app') "(읽는 중 $loadingNow · 읽은 뒤 $modeAfter · 다른 스크립트 $otherMode)"
        # 읽는 동안 업무를 지우면, 늦게 온 결과가 가운데를 다시 채우지 않는다
        Save-WtFlows @([pscustomobject](New-WtFlow '지울 업무' $editScript @{ Target = 'x' } 'app'))
        [void](& $addon.Refresh $view)
        $id = [string]@(Get-WtFlows)[0].id
        $tcs = [System.Threading.Tasks.TaskCompletionSource[string]]::new()
        [AppDomain]::CurrentDomain.SetData('WtTestRead', @{ Path = $editScript; Task = $tcs.Task })
        & $mod { param($id) Select-WtFlowNode @{ Kind = 'flow'; Id = $id }; Remove-WtFlowCurrent } $id
        $tcs.SetResult([System.IO.File]::ReadAllText($editScript))
        Start-Sleep -Milliseconds 200; Update-WtWork
        $center = & $mod { @{ Info = [bool]$script:info; Title = $script:ui.Title.Text; Fields = @($script:fields).Count } }
        Assert-WtTest '업무 안정성: 읽는 동안 업무를 지우면 늦게 온 결과가 가운데를 다시 채우지 않는다' (-not $center.Info -and $center.Title -eq '스크립트' -and $center.Fields -eq 0) ($center | ConvertTo-Json -Compress)
    } finally {
        [AppDomain]::CurrentDomain.SetData('WtTestRead', $null)
        & $mod { param($s) $script:readCall = $s.Read; $script:readWaitMs = $s.Wait } $savedRead
    }

    # 끝낼 때 실행 기록(workflow-runs.json)을 바로 쓰지 못해도 버리지 않는다: 앱이 기록을 가지고 있고(다시 읽어도 나옴),
    # 셸이 끝내기 전에 묻고, [다시 시도]로 써진다. 셸의 묻는 창만 바꾼다 (잡고 있던 파일을 놓고 [다시 시도])
    $runsPath = Get-WtStorePath 'workflow-runs'
    $shellModule = Get-Module Shell
    & (Get-Module Storage) { function script:Show-WtMessage { param($Text, $Title, $Icon) } }
    & $shellModule {
        $script:testAsked = @()
        function script:Show-WtPendingChoice { param($Purpose, $Title) $script:testAsked += $Purpose; $h = [AppDomain]::CurrentDomain.GetData('WtTestHeld'); if ($h) { $h.Dispose() }; 'retry' }
    }
    $held = $null
    try {
        $sleepInfo = Read-WtFlowScript $sleeper
        $run = Start-WtFlowProcess (New-WtFlowStartInfo $sleepInfo @{} 'app') (New-WtFlowRecord $sleepInfo @{} 'app' $false '끝낼 때 기록')
        $running.Add($run)
        & $mod { param($r) $script:run = $r } $run
        $held = [System.IO.File]::Open($runsPath, 'Open', 'Read', 'Read')
        [AppDomain]::CurrentDomain.SetData('WtTestHeld', $held)
        & $addon.OnExit
        $keptRun = @(Get-WtFlowRuns | Where-Object { $_.flow -eq '끝낼 때 기록' }).Count
        $unsavedNames = @(Get-WtDataUnsaved).Name
        $asked = & $shellModule { $script:writingDropped = $false; [void](Confirm-WtDataWrites -NoCancel); $script:testAsked -join ',' }
        $onDisk = [System.IO.File]::ReadAllText($runsPath) -match '끝낼 때 기록'
        Assert-WtTest '업무 안정성: 끝낼 때 실행 기록을 바로 쓰지 못해도 앱이 가지고 있다가(다시 읽어도 나옴), 끝내기 전에 묻고 다시 쓴다' (
            $keptRun -eq 1 -and $unsavedNames -contains 'workflow-runs.json' -and $asked -eq 'exit' -and $onDisk -and -not @(Get-WtDataUnsaved).Count) "(기록 $keptRun · 쓰지 못함 $($unsavedNames -join ',') · 물음 '$asked' · 파일 $onDisk)"
    } finally {
        if ($held) { $held.Dispose() }
        [AppDomain]::CurrentDomain.SetData('WtTestHeld', $null)
    }
    # 실제 콘솔 창은 열지 않는다. 종료한 프로세스의 속성과 Dispose만 가짜로 제공한다.
    $consoleFailure = & $mod {
        $save = ${function:Save-WtFlowRun}
        $process = [pscustomobject]@{ HasExited=$true; Disposed=0 }
        $process | Add-Member ScriptMethod Dispose { $this.Disposed++ }
        $console = @{ Process=$process; Record=@{id='console-failure';ended=''} }
        function script:Save-WtFlowRun { param($Record) throw '가짜 기록 읽기 실패' }
        try {
            [void]$script:consoles.Add($console)
            Update-WtFlowRunState
            $console.SaveError -ceq '가짜 기록 읽기 실패' -and
                $script:ui.Note.Text -ceq '실행 기록을 저장하지 못했습니다: 가짜 기록 읽기 실패' -and
                $console.Record.ended -and $process.Disposed -eq 1 -and $script:consoles.Count -eq 0
        } finally { Set-Item Function:script:Save-WtFlowRun $save }
    }
    Assert-WtTest '콘솔 기록 실패: SaveError와 앱 안 실행의 안내를 남기고 종료한 프로세스만 정리' $consoleFailure
    $held = $null
    try {
        $consoleRecord = New-WtFlowRecord $sleepInfo @{} 'console' $false '콘솔 끝 기록'
        $consoleProcess = [pscustomobject]@{HasExited=$true;Disposed=0}
        $consoleProcess | Add-Member ScriptMethod Dispose { $this.Disposed++ }
        $console = @{Process=$consoleProcess;Record=$consoleRecord}
        $held = [IO.File]::Open($runsPath,'Open','Read','Read')
        [AppDomain]::CurrentDomain.SetData('WtTestHeld',$held)
        & $mod { param($c) [void]$script:consoles.Add($c); Update-WtFlowRunState } $console
        $kept = @(Get-WtFlowRuns | Where-Object { $_.id -ceq $consoleRecord.id -and $_.ended }).Count
        $unsaved = @(Get-WtDataUnsaved).Name -contains 'workflow-runs.json'
        $asked = & $shellModule { $script:testAsked=@(); $script:writingDropped=$false; [void](Confirm-WtDataWrites -NoCancel); $script:testAsked -join ',' }
        $saved = [IO.File]::ReadAllText($runsPath) -match '콘솔 끝 기록'
        Assert-WtTest '콘솔 기록 재시도: 종료 뒤 쓰기 실패도 기록을 보유하고 기존 재시도로 디스크 저장' (
            $kept -eq 1 -and $unsaved -and $asked -ceq 'exit' -and $saved -and $consoleProcess.Disposed -eq 1 -and -not @(Get-WtDataUnsaved).Count)
    } finally {
        if ($held) { $held.Dispose() }
        [AppDomain]::CurrentDomain.SetData('WtTestHeld',$null)
    }
} finally {
    foreach ($r in $running) { try { if ($r.Process -and -not $r.Process.HasExited) { $r.Process.Kill($true) } } catch { } }
    & $mod { if ($script:timer) { $script:timer.Stop() } }
    Remove-WtTestData $test
}
