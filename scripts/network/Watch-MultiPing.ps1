<#
.SYNOPSIS
    여러 서버에 ping을 계속 보내 응답 · 끊김을 한 화면에 보여 주고, 바뀐 시각 · 요약 · 구간 통계를 CSV로 남긴다.

.DESCRIPTION
    - 대상 목록: 스크립트 옆 ping-hosts.txt (없으면 설정 블록의 Hosts). .txt · .csv 모두 읽는다.
      첫 줄에 IP(또는 주소 · Address · Host)라고 적힌 칸이 있으면 머리글로 본다. 꼭 있어야 하는 열은 IP 하나이고,
      나머지 열은 몇 개든 그대로 화면의 열이 된다. Excel에서 머리글까지 복사해 메모장에 붙여 넣고 저장하면 된다 (탭 · 쉼표로 나뉜 것을 읽는다).
      머리글이 없으면 한 줄에 하나씩 "이름 주소" 또는 "주소"로 읽는다. # 뒤는 메모로 본다.
      주소가 IP면 이름과 순서가 바뀌어도 되고, 호스트 이름으로 적은 주소는 줄 끝에 둔다.
      한 줄에 IP만 여러 개 적으면(쉼표 · 공백으로 나눔) 하나씩 따로 본다.
      ping이 막힌 서버는 주소를 "주소:포트"로 적으면 그 TCP 포트에 연결되는지로 확인한다 (예: 10.0.0.10:22).
      목록 파일이 없으면 실행했을 때 창에 바로 붙여 넣을 수 있다. 붙여 넣은 목록은 S를 고를 때만 파일로 저장한다.
    - 인자 없이 실행(또는 더블클릭 실행)하면 목록 파일 · 한 바퀴 간격 · 확인 횟수를 차례로 묻는다.
      바꿀 값만 적고, 그냥 Enter를 누르면 기본값으로 바로 시작한다 (-NoPrompt로 건너뛸 수 있다).
    - 실행 중에 목록 파일을 고쳐 저장하면 다시 읽는다. 그대로 있는 대상의 기록은 이어진다.
      목록에서 뺀 대상은 화면에서 없어지지만 그동안의 기록은 요약에 '제외'로 남고, 다시 넣으면 이어진다.
    - 글자는 UTF-8 · 메모장 ANSI · Excel CSV(CP949) · 유니코드(UTF-16)를 알아서 읽는다.
      DRM으로 암호화된 파일이나 Excel 파일(.xlsx)은 깨진 글자를 보여 주지 않고, 읽을 수 없다고 알린다.
    - 한꺼번에 쏘지 않는다. 대상을 GapMs(기본 0.25초) 간격으로 하나씩 차례로 확인한다.
      1초에 최대 4번이라 cmd 창 네 개에서 ping -t를 돌리는 정도다. 대상이 늘어도 초당 횟수는 늘지 않고 한 바퀴가 길어진다
      (300대면 한 바퀴 75초. 더 자주 보려면 GapMs를 줄인다).
      한 바퀴를 다 돌면 IntervalSeconds(기본 5초)가 될 때까지 쉬었다가 되풀이한다. 연속 DownAfter번 응답이 없으면 끊김으로 본다.
      PC가 절전에 들어갔다 깨면 그 사이는 확인하지 못했다고 화면과 변화 기록에 남기고, 끊김으로 적지 않는다.
    - 목록에 적은 대상만 확인한다. IP 대역을 훑는 기능은 없다.
    - 화면: 창보다 대상이 많으면 방향키 · PgUp · PgDn · Home · End로 넘긴다. 열이 많으면 왼쪽 · 오른쪽 방향키로 넘긴다.
      s 정렬할 열 바꾸기, r 정렬 뒤집기, f 보기(전체 · 끊김 · 이상), / 찾기, e 최근 변화, ? 키 목록, q 끝내기 (Ctrl+C도 된다).
    - 기록: ping-logs 폴더에 CSV 세 가지를 남긴다. 파일 이름에 시작 시각이 붙어 이전 기록을 덮어쓰지 않는다.
        ping_<시각>.csv        상태가 바뀔 때마다 한 줄
        ping_<시각>_요약.csv   대상별 요약. 1분마다 새로 쓴다 (창을 그냥 닫아도 마지막에 쓴 것이 남는다)
        ping_<시각>_통계.csv   5분마다 대상별 한 줄 (보냄 · 받음 · 손실률 · 응답 시간 · 끊김)
      쓸 때만 파일을 열었다 닫는다. Excel로 열어 둔 동안에는 밀린 줄을 갖고 있다가, 닫으면 이어 쓴다.
      Excel 2016에서 한글이 깨지지 않게 UTF-8(BOM)로 저장한다.
    - Windows 기본 .NET(Ping · TcpClient)만 쓴다. 설치할 것이 없고 관리자 권한이 필요 없다.

.EXAMPLE
    .\Watch-MultiPing.ps1
    목록의 대상을 5초마다 한 바퀴씩 확인한다.

.EXAMPLE
    .\Watch-MultiPing.ps1 -HostFile .\pm-list.csv -IntervalSeconds 10
    다른 목록 파일을 10초마다 한 바퀴씩 확인한다.

.EXAMPLE
    .\Watch-MultiPing.ps1 -Rounds 3
    세 번만 확인하고 끝낸다 (목록이 맞는지 먼저 볼 때).

.EXAMPLE
    .\Watch-MultiPing.ps1 -NoPrompt
    인자 입력을 묻지 않고 설정 블록의 기본값으로 바로 시작한다.

.NOTES
    WorkTool: 콘솔
    WorkTool 업무 탭에서는 콘솔 창으로 띄운다. 그 창에서 q로 끝내면 마지막 요약 · 통계까지 남는다.
#>
#Requires -Version 7.2
[CmdletBinding()]
param(
    [string]$HostFile,                              # 대상 목록 파일 .txt · .csv (설정 블록의 HostFile 대신)
    [ValidateRange(1, 3600)][int]$IntervalSeconds,  # 한 바퀴 간격(초) (설정 블록의 IntervalSeconds 대신)
    [ValidateRange(0, 1000000)][int]$Rounds = 0,    # 이만큼 확인하고 끝낸다. 0이면 끝낼 때까지
    [switch]$NoPrompt                               # 시작할 때 인자 입력을 묻지 않고 바로 실행
)

# ===== 설정 (여기만 고친다) =====
$Config = @{
    # 대상
    HostFile        = Join-Path $PSScriptRoot 'ping-hosts.txt'   # 대상 목록 파일(.txt · .csv). 없으면 아래 Hosts를 쓴다
    Hosts           = @(                                          # 예시는 가짜 값이다. 목록 파일을 만들거나 실제 값으로 바꾼다
        'SRV-01      10.0.0.10'
        'SRV-02      10.0.0.11'
        'SRV-01-iLO  10.0.1.10'
    )
    IpColumn        = ''                                          # 머리글에서 주소가 든 열 이름. 비우면 IP · 주소 · Address · Host 같은 이름을 알아서 찾는다

    # 보내기
    IntervalSeconds = 5                                           # 한 바퀴 간격(초). 한 바퀴가 이보다 오래 걸리면 다 돌고 바로 다음 바퀴를 돈다
    GapMs           = 250                                         # 대상 하나를 확인하고 다음 대상까지 띄우는 시간(ms). 250이면 1초에 최대 4번. 0이면 한꺼번에 보낸다
    TimeoutMs       = 1000                                        # 응답을 기다리는 시간(ms)
    TcpTimeoutMs    = 2500                                        # TCP 포트 확인을 기다리는 시간(ms). Windows는 닫힌 포트를 2초쯤 다시 두드려 본 뒤에야 닫혔다고 알려 준다
    DownAfter       = 2                                           # 연속 이만큼 응답이 없으면 끊김으로 본다 (패킷 하나 놓친 것에 흔들리지 않게)

    # 화면
    Columns         = @('상태', 'IP', '*', '응답', '손실', '끊김', '바뀜', '메모')   # 화면에 놓을 열과 순서. '*'는 목록 파일의 나머지 열 전부
                                                                  #   목록 파일의 열 이름을 직접 적어도 된다. 그 밖에 놓을 수 있는 열: 평균 · 최대 · 지속
    Sort            = '상태'                                      # 처음 정렬할 열. '목록 순서'면 목록 파일에 적힌 순서
    EventLines      = 3                                           # 화면 아래에 보여 줄 최근 변화 줄 수. 0이면 보여 주지 않는다
    Beep            = $false                                      # $true면 상태가 바뀔 때 소리를 낸다

    # 기록 (CSV)
    LogFolder       = Join-Path $PSScriptRoot 'ping-logs'         # 기록을 저장할 폴더
    LogColumns      = @()                                         # 기록에 IP와 함께 적을 목록 파일 열 이름. 비우면 첫 열 하나
    SummarySeconds  = 60                                          # 대상별 요약을 이 초마다 새로 쓴다. 0이면 끝낼 때만
    StatsMinutes    = 5                                           # 이 분마다 대상별 통계를 한 줄씩 남긴다. 0이면 남기지 않는다
}
# =================================

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

# ---- 글자 · 칸 --------------------------------------------------------------------------------

# 콘솔에서 한글 · 전각 문자는 두 칸을 차지한다. 표가 어긋나지 않게 칸 수로 맞춘다.
# 가운뎃점 · 화살표 · 원 숫자 같은 기호(\u00A7 ~ \u27BF 부분)는 한글 글꼴 콘솔에서 두 칸으로 그려져서 두 칸으로 센다.
# 한 칸으로 그리는 터미널에서는 그 줄이 조금 당겨질 뿐이고, 반대로 세면 줄이 창을 넘쳐 화면이 밀린다
$script:wideChars = [regex]'[\u1100-\u115F\u2E80-\uA4CF\uAC00-\uD7A3\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFF60\uFFE0-\uFFE6\u00A7\u00B0\u00B1\u00B7\u00D7\u00F7\u2010-\u2027\u2030-\u205E\u2100-\u27BF]'
function Get-CellWidth([string]$Text) { $Text.Length + $script:wideChars.Matches($Text).Count }

# 글자를 정해진 칸 수에 맞춘다. 넘치면 자르고 끝에 ~를 붙인다
function Format-Cell([string]$Text, [int]$Width, [bool]$Right) {
    if ($Width -le 0) { return '' }
    $used = $Text.Length + $script:wideChars.Matches($Text).Count
    if ($used -gt $Width) {
        $sb = [System.Text.StringBuilder]::new(); $used = 0
        foreach ($ch in $Text.ToCharArray()) {
            $w = if ($script:wideChars.IsMatch([string]$ch)) { 2 } else { 1 }
            if ($used + $w -gt $Width - 1) { break }
            [void]$sb.Append($ch); $used += $w
        }
        $Text = $sb.Append('~').ToString(); $used++
    }
    $pad = ' ' * ($Width - $used)
    if ($Right) { "$pad$Text" } else { "$Text$pad" }
}

# 조각 (글자, 꾸밈)들을 이어 한 줄을 만든다. 창 너비를 넘는 부분은 잘라서 줄이 다음 줄로 넘어가지 않게 한다
function Join-Segment([object[]]$Segments, [int]$Width, [bool]$Color) {
    $sb = [System.Text.StringBuilder]::new()
    $used = 0
    foreach ($x in $Segments) {
        $text = [string]$x[0]
        $room = $Width - $used
        if ($room -le 0) { break }
        $w = Get-CellWidth $text
        if ($w -gt $room) { $text = Format-Cell $text $room $false; $w = $room }
        $used += $w
        if ($Color -and $x[1]) { [void]$sb.Append("`e[$($x[1])m").Append($text).Append("`e[0m") } else { [void]$sb.Append($text) }
    }
    $sb.ToString().TrimEnd()
}

# 왼쪽 조각들과 오른쪽 끝에 붙일 글자로 한 줄을 만든다. 자리가 모자라면 오른쪽 글자는 뺀다
function Join-Line([System.Collections.Generic.List[object[]]]$Left, [string]$Right, [int]$Width, [bool]$Color) {
    $used = 0
    foreach ($x in $Left) { $used += Get-CellWidth ([string]$x[0]) }
    $space = $Width - $used - (Get-CellWidth $Right)
    if ($Right -and $space -ge 2) { $Left.Add(@(((' ' * $space) + $Right), '')) }
    Join-Segment $Left.ToArray() $Width $Color
}

function Format-Span([TimeSpan]$Span) {
    if ($Span -lt [TimeSpan]::Zero) { $Span = [TimeSpan]::Zero }
    '{0:00}:{1:00}:{2:00}' -f [int][Math]::Floor($Span.TotalHours), $Span.Minutes, $Span.Seconds
}

# 짧게 적은 시간: 45s · 12m05s · 3h12m · 2d04h
function Format-Age([TimeSpan]$Span) {
    if ($Span -lt [TimeSpan]::Zero) { $Span = [TimeSpan]::Zero }
    if ($Span.TotalSeconds -lt 60) { '{0}s' -f [int][Math]::Floor($Span.TotalSeconds) }
    elseif ($Span.TotalHours -lt 1) { '{0}m{1:00}s' -f $Span.Minutes, $Span.Seconds }
    elseif ($Span.TotalDays -lt 1) { '{0}h{1:00}m' -f $Span.Hours, $Span.Minutes }
    else { '{0}d{1:00}h' -f [int][Math]::Floor($Span.TotalDays), $Span.Hours }
}

function Format-Rtt($Value) { if ($null -eq $Value) { '-' } elseif ($Value -lt 1) { '<1 ms' } else { '{0:0} ms' -f $Value } }

function Format-Stamp($Time) { if ($null -eq $Time) { '' } else { $Time.ToString('yyyy-MM-dd HH:mm:ss') } }

function Get-StatusText([string]$Status) { switch ($Status) { 'UP' { '응답' } 'DOWN' { '끊김' } 'GONE' { '제외' } default { '대기' } } }

function ConvertTo-CsvLine([object[]]$Values) {
    @($Values | ForEach-Object {
            $s = [string]$_
            if ($s -match '[",\r\n]') { '"' + $s.Replace('"', '""') + '"' } else { $s }
        }) -join ','
}

# 숫자가 섞인 글자를 사람이 세는 순서로 정렬하게 해 주는 값 (SRV-2가 SRV-10보다 앞, 10.0.0.9가 10.0.0.10보다 앞)
function Get-NaturalKey([string]$Text) { [regex]::Replace($Text.ToLowerInvariant(), '\d+', { param($m) $m.Value.PadLeft(8, '0') }) }

# ---- 화면의 열 · 보기 · 기록 값 -----------------------------------------------------------------
# 열 · 보기 · 집계 값 · 기록 종류는 아래 표들이 정한다. 더하거나 빼려면 표에서 한 항목만 고친다.

# 꾸밈(SGR 번호). 밝은 배경 · 어두운 배경 어디서나 읽히게 기본 색(초록 · 빨강 · 노랑)과 굵게 · 밑줄 · 뒤집기만 쓴다.
# 흐리게(2) · 밝은 검정(90)은 배경에 따라 거꾸로 진해지거나 안 보여서 쓰지 않는다
$script:style = @{ Title = '1'; Head = '4'; Sorted = '4;7'; Up = '32'; Shaky = '33'; Down = '1;97;41'; Strong = '1'; Good = '1;32'; Bad = '1;31'; Warn = '33' }

# 화면에 놓을 수 있는 열. 설정 블록의 Columns에 이름을 적으면 놓인다. 목록 파일의 열은 여기에 없어도 이름 그대로 쓸 수 있다.
#   Width    칸 수 (0이면 가장 긴 값에 맞춘다)   Right  오른쪽 맞춤   Title  머리글 (없으면 이름)
#   Text     보여 줄 글자                        Key    정렬 값       Desc   처음 정렬이 큰 것부터
#   Style    글자 꾸밈                           Flex   창이 좁으면 가려도 되는 열 (왼쪽 · 오른쪽 방향키로 넘겨 본다)
#   Live     시간이 흐르면 저절로 바뀌는 열: 'all' 모든 줄 · 'down' 끊긴 줄만
#   Changes  값이 바뀌는 때: 'list' 목록을 읽을 때 · 'state' 상태가 바뀔 때 · 'sample' 확인할 때마다 (정렬을 언제 다시 할지 정한다)
#   $t = 대상(New-Target), $now = 지금 시각
$script:columnDefs = [ordered]@{
    '상태' = @{ Width = 6; Title = ' 상태'; Changes = 'state'
        Text  = { param($t, $now) " $(Get-StatusText $t.Status) " }
        Key   = { param($t) switch ($t.Status) { 'DOWN' { 0 } 'WAIT' { 1 } default { if ($t.Misses) { 2 } else { 3 } } } }
        Style = { param($t) switch ($t.Status) { 'DOWN' { $script:style.Down } 'UP' { if ($t.Misses) { $script:style.Shaky } else { $script:style.Up } } default { '' } } }
    }
    'IP'   = @{ Changes = 'list'
        Text  = { param($t, $now) $t.Address }
        Key   = { param($t) $t.AddressKey }
        Style = { param($t) if ($t.Status -eq 'DOWN') { $script:style.Strong } else { '' } }
    }
    '응답' = @{ Width = 7; Right = $true; Desc = $true
        Text = { param($t, $now) Format-Rtt $t.LastRtt }
        Key  = { param($t) if ($null -eq $t.LastRtt) { -1.0 } else { [double]$t.LastRtt } }
    }
    '평균' = @{ Width = 7; Right = $true; Desc = $true
        Text = { param($t, $now) if ($t.Total.Received) { Format-Rtt ($t.Total.RttSum / $t.Total.Received) } else { '-' } }
        Key  = { param($t) if ($t.Total.Received) { $t.Total.RttSum / $t.Total.Received } else { -1.0 } }
    }
    '최대' = @{ Width = 7; Right = $true; Desc = $true
        Text = { param($t, $now) Format-Rtt $t.Total.RttMax }
        Key  = { param($t) if ($null -eq $t.Total.RttMax) { -1.0 } else { [double]$t.Total.RttMax } }
    }
    '손실' = @{ Width = 6; Right = $true; Desc = $true
        Text = { param($t, $now) $lost = $t.Total.Sent - $t.Total.Received; if ($lost -gt 0) { '{0:0.0}%' -f (100.0 * $lost / $t.Total.Sent) } else { '' } }
        Key  = { param($t) if ($t.Total.Sent) { 1.0 - $t.Total.Received / $t.Total.Sent } else { 0.0 } }
    }
    '끊김' = @{ Width = 4; Right = $true; Desc = $true; Changes = 'state'
        Text = { param($t, $now) if ($t.Total.Outages) { [string]$t.Total.Outages } else { '' } }
        Key  = { param($t) $t.Total.Outages }
    }
    '바뀜' = @{ Width = 8; Desc = $true; Changes = 'state'
        Text = { param($t, $now) if ($t.Since) { $t.Since.ToString('HH:mm:ss') } else { '' } }
        Key  = { param($t) if ($t.Since) { $t.Since.Ticks } else { 0 } }
    }
    '지속' = @{ Width = 7; Right = $true; Changes = 'state'; Live = 'all'
        Text = { param($t, $now) if ($t.Since) { Format-Age ($now - $t.Since) } else { '' } }
        Key  = { param($t) if ($t.Since) { - $t.Since.Ticks } else { 0 } }
    }
    '메모' = @{ Width = 32; Flex = $true; Changes = 'state'; Live = 'down'
        Text = { param($t, $now) if ($t.Status -eq 'DOWN') { "$(Format-Span ($now - $t.DownSince)) $($t.Note)" } else { $t.Note } }
        Key  = { param($t) $t.Note }
    }
}

# 열 하나. 표에 적지 않은 값은 기본값으로 채운다
function New-Column([string]$Name, [hashtable]$Def) {
    $c = [ordered]@{ Name = $Name; Title = $Name; Field = ''; Width = 0; Right = $false; Flex = $false; Desc = $false; Live = ''; Changes = 'sample'; Text = $null; Key = $null; Style = $null }
    foreach ($k in $Def.Keys) { $c[$k] = $Def[$k] }
    [pscustomobject]$c
}
foreach ($name in @($script:columnDefs.Keys)) { $script:columnDefs[$name] = New-Column $name $script:columnDefs[$name] }

# 목록 파일의 열 이름이 이 이름들과 겹치면 뒤에 (목록)을 붙여 구분한다
$script:fileOrder = '목록 순서'
$script:reserved = @($script:columnDefs.Keys) + @('*', $script:fileOrder)

# 보기 (f 키로 차례로 바꾼다). Test가 참인 대상만 보인다
$script:filters = @(
    [pscustomobject]@{ Name = '전체'; Changes = 'list'; Test = $null }
    [pscustomobject]@{ Name = '끊김'; Changes = 'state'; Test = { param($t) $t.Status -eq 'DOWN' } }
    [pscustomobject]@{ Name = '이상'; Changes = 'sample'; Test = { param($t) $t.Status -ne 'UP' -or $t.Misses -or $t.Total.Outages -or $t.Total.Sent -gt $t.Total.Received } }
)

# 대상별 집계 값. 요약(시작부터)과 통계(구간마다)에 같은 열로 적힌다.
# 새 값을 더하려면 여기에 한 줄을 더한다. 새로 세어야 하는 것이 있으면 New-Counter · Add-Sample에도 더한다.
#   $c = 집계(New-Counter), $t = 대상, $now = 적는 시각
$script:aggregates = [ordered]@{
    '보냄'          = { param($c, $t, $now) $c.Sent }
    '받음'          = { param($c, $t, $now) $c.Received }
    '손실률(%)'     = { param($c, $t, $now) if ($c.Sent) { [Math]::Round(100.0 * ($c.Sent - $c.Received) / $c.Sent, 1) } }
    '평균 응답(ms)' = { param($c, $t, $now) if ($c.Received) { [Math]::Round($c.RttSum / $c.Received, 1) } }
    '최소 응답(ms)' = { param($c, $t, $now) $c.RttMin }
    '최대 응답(ms)' = { param($c, $t, $now) $c.RttMax }
    '끊김 횟수'     = { param($c, $t, $now) $c.Outages }
    '끊김 시간(초)' = { param($c, $t, $now) [int][Math]::Round((Get-DownSecond $c $t $now)) }
}

# 기록 종류. 새 기록을 더하려면 여기에 한 항목을 더한다.
#   Suffix   파일 이름 끝에 붙는 말
#   Every    몇 초마다 적는지. 0이면 끝낼 때만 (Rows가 없는 기록은 줄이 생기는 대로 적는다)
#   Replace  적을 때마다 파일을 새로 쓴다 (아니면 뒤에 이어 쓴다)
#   Head     머리글
#   Rows     적을 줄(값 배열)들을 돌려준다. $now = 적는 시각
function Get-RecordDef {
    $id = @('IP') + $script:logColumns
    $values = @($script:aggregates.Keys)
    @{ Name = '변화'; Suffix = ''; Every = 0; Replace = $false; Rows = $null
        Head = @('시각') + $id + @('상태', '응답(ms)', '끊김 시간', '메모')
    }
    @{ Name = '요약'; Suffix = '_요약'; Every = $Config.SummarySeconds; Replace = $true
        Head = $id + @('상태', '바뀐 시각') + $values + @('마지막 응답')
        Rows = { param($now) foreach ($t in @(Get-RecordTarget)) { , (@(Get-IdValue $t) + @((Get-StatusText $t.Status), (Format-Stamp $t.Since)) + @(Get-AggregateValue $t.Total $t $now) + @(Format-Stamp $t.LastReply)) } }
    }
    if ($Config.StatsMinutes -gt 0) {
        @{ Name = '통계'; Suffix = '_통계'; Every = $Config.StatsMinutes * 60; Replace = $false
            Head = @('구간 시작', '구간(초)') + $id + $values
            Rows = { param($now) Get-StatsRow $now }
        }
    }
}

# ---- 목록 읽기 --------------------------------------------------------------------------------

# 목록 파일을 글자로 읽는다. 메모장 · Excel이 열어 둔 파일도 읽는다.
# 인코딩은 BOM(UTF-8 · UTF-16) → UTF-8 → CP949(메모장 ANSI · Excel 2016 CSV) 순으로 맞춘다.
function Read-ListText([string]$Path) {
    $stream = [System.IO.FileStream]::new($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]'ReadWrite, Delete')
    try {
        if ($stream.Length -gt 10MB) { throw "목록 파일이 너무 큽니다 (10MB 넘음): $Path" }
        $bytes = [byte[]]::new($stream.Length)
        $got = 0
        while ($got -lt $bytes.Length) {
            $n = $stream.Read($bytes, $got, $bytes.Length - $got)
            if ($n -le 0) { break }
            $got += $n
        }
    } finally { $stream.Dispose() }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { $text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2) }
    elseif ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) { $text = [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2) }
    else {
        try { $text = [System.Text.UTF8Encoding]::new($false, $true).GetString($bytes) }
        catch { $text = [System.Text.Encoding]::GetEncoding(949).GetString($bytes) }
    }
    # 글자가 아닌 것(DRM으로 암호화된 파일 · .xlsx)은 깨진 글자를 화면에 뿌리지 않고 여기서 멈춘다
    if ($text -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') {
        throw "목록 파일을 글자로 읽을 수 없습니다: $Path`nDRM이 걸린 파일이나 Excel 파일(.xlsx)은 읽지 못합니다. Excel에서 범위를 복사해 메모장에 붙여 넣고 .txt로 저장해 주세요."
    }
    $text.TrimStart([char]0xFEFF)
}

# 목록 파일이 바뀌었는지 볼 때 쓰는 값 (고친 시각 + 크기)
function Get-FileStamp([string]$Path) {
    $info = [System.IO.FileInfo]::new($Path)
    if ($info.Exists) { "$($info.LastWriteTimeUtc.Ticks)/$($info.Length)" } else { '' }
}

# 목록 파일이 없을 때: 대상을 창에 붙여 넣어 받는다 (Excel에서 복사한 열을 그대로 붙여도 된다). 빈 줄에서 Enter로 끝낸다.
# 붙여 넣은 내용 중간에 빈 줄이 있어도 거기서 끝나지 않게, 빈 줄 뒤에 입력이 더 밀려 있으면 계속 읽는다
function Read-PastedLine {
    Write-Host "목록 파일이 없습니다: $($Config.HostFile)"
    Write-Host '대상을 붙여 넣고 빈 줄에서 Enter (그냥 Enter면 설정 블록의 Hosts)'
    $lines = [System.Collections.Generic.List[string]]::new()
    while ($true) {
        $line = Read-Host
        if ($line -and $line.Trim()) { $lines.Add($line); continue }
        Start-Sleep -Milliseconds 200
        $more = $false
        try { $more = [Console]::KeyAvailable } catch { }
        if (-not $more) { break }
    }
    $lines
}

# "주소:포트" · "[IPv6]:포트"를 나눈다. 포트를 안 적었으면 Port 0 (ping으로 확인)
function Split-Endpoint([string]$Text) {
    if ($Text -match '^\[(.+)\]:(\d{1,5})$') { return @{ Host = $Matches[1]; Port = [int]$Matches[2]; HasPort = $true } }
    if ($Text -match '^([^:]+):(\d{1,5})$') { return @{ Host = $Matches[1]; Port = [int]$Matches[2]; HasPort = $true } }
    @{ Host = $Text.Trim('[', ']'); Port = 0; HasPort = $false }
}

function Test-IpText([string]$Text) {
    $h = (Split-Endpoint $Text).Host
    $h -match '^\d{1,3}(\.\d{1,3}){3}$' -or ($h -match ':' -and [System.Net.IPAddress]::TryParse($h, [ref]$null))
}

# 머리글에서 주소 열을 찾는다. 없으면 -1 (머리글이 아니다). $Sample = 바로 아래 줄의 칸들
function Find-IpColumn([string[]]$Names, [string[]]$Sample) {
    # IP라고 적힌 열 → 이름에 IP가 든 열 → 주소 → 호스트 순으로 고른다
    for ($i = 0; $i -lt $Names.Count; $i++) { if ($Names[$i] -match '^ip(\s*(주소|address|addr))?$') { return $i } }
    # 이름에 IP가 들어간 열(관리 IP · 서비스IP): 바로 아래 줄의 그 칸이 IP일 때만 머리글로 본다.
    # 호스트 이름만 적은 목록의 첫 줄(ip_cam01 같은 이름)을 머리글로 잘못 보지 않으려는 것이다
    for ($i = 0; $i -lt $Names.Count; $i++) {
        if ($Names[$i] -match '(?<![a-z0-9.\-])ip(?![a-z0-9.\-])' -and $i -lt $Sample.Count -and (Test-IpText $Sample[$i])) { return $i }
    }
    foreach ($pattern in '^(주소|address|addr)$', '^(host|hostname|호스트|대상|target)$') {
        for ($i = 0; $i -lt $Names.Count; $i++) { if ($Names[$i] -match $pattern) { return $i } }
    }
    -1
}

# 한 줄을 칸으로 나눈다. 구분 글자가 없으면 공백으로 나눈다. 따옴표로 감싼 칸("DB, 운영")은 한 칸으로 본다
function Split-ListRow([string]$Line, [string]$Delimiter) {
    if (-not $Delimiter) { return @($Line.Trim() -split '\s+') }
    $cells = [System.Collections.Generic.List[string]]::new()
    if (-not $Line.Contains('"')) {
        foreach ($cell in $Line.Split($Delimiter)) { $cells.Add($cell.Trim()) }
        return $cells
    }
    $sb = [System.Text.StringBuilder]::new()
    $quoted = $false
    for ($i = 0; $i -lt $Line.Length; $i++) {
        $ch = [string]$Line[$i]
        if ($quoted) {
            if ($ch -ne '"') { [void]$sb.Append($ch) }
            elseif ($i + 1 -lt $Line.Length -and $Line[$i + 1] -eq '"') { [void]$sb.Append('"'); $i++ }
            else { $quoted = $false }
        }
        elseif ($ch -eq '"') { $quoted = $true }
        elseif ($ch -eq $Delimiter) { $cells.Add($sb.ToString().Trim()); [void]$sb.Clear() }
        else { [void]$sb.Append($ch) }
    }
    $cells.Add($sb.ToString().Trim())
    $cells
}

# 목록 줄들 → 열 이름(Columns)과 대상 줄(Rows: Address · Host · Port · Fields).
# 첫 줄에 주소 열 이름이 있으면 머리글이 있는 표로, 없으면 "이름 주소" 줄들로 읽는다
function ConvertTo-TargetList([string[]]$Lines) {
    $rows = [System.Collections.Generic.List[object]]::new()
    $errors = [System.Collections.Generic.List[string]]::new()
    $seen = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    $result = [pscustomobject]@{ Columns = @(); Rows = $rows; Errors = $errors; Duplicates = 0; NoAddress = 0 }
    # 화면을 망가뜨릴 수 있는 제어 문자는 빈칸으로 바꾼다 (탭은 칸을 나누는 글자라 남긴다)
    $text = @($Lines | Where-Object { $_ -and $_.Trim() -and $_ -notmatch '^\s*#' } | ForEach-Object { $_ -replace '[\x00-\x08\x0A-\x1F\x7F]', ' ' })
    if (-not $text.Count) { return $result }

    # 같은 주소가 또 나오면 처음 것만 쓴다 (주소가 대상을 가리는 기준이다)
    $add = {
        param([string]$Address, [hashtable]$Fields, [string]$Line)
        $endpoint = Split-Endpoint $Address
        if ($endpoint.HasPort -and ($endpoint.Port -lt 1 -or $endpoint.Port -gt 65535)) { $errors.Add("포트는 1~65535입니다: $Line"); return }
        if (-not $seen.Add($Address)) { $result.Duplicates++; return }
        $rows.Add([pscustomobject]@{ Address = $Address; Host = $endpoint.Host; Port = $endpoint.Port; Fields = $Fields })
    }

    $delimiter = if ($text[0].Contains("`t")) { "`t" } elseif ($text[0].Contains(',')) { ',' } elseif ($text[0].Contains(';')) { ';' } else { '' }
    $first = [System.Collections.Generic.List[string]]::new()
    foreach ($cell in @(Split-ListRow $text[0] $delimiter)) { $first.Add($cell) }
    while ($first.Count -gt 1 -and -not $first[$first.Count - 1]) { $first.RemoveAt($first.Count - 1) }
    $ipAt = -1
    if ($Config.IpColumn) {
        $ipAt = $first.IndexOf($Config.IpColumn)
        if ($ipAt -lt 0) { $errors.Add("목록 첫 줄에 '$($Config.IpColumn)' 열이 없습니다 (설정 블록의 IpColumn)"); return $result }
    } elseif (-not @($first | Where-Object { Test-IpText $_ }).Count) {
        $sample = if ($text.Count -gt 1) { @(Split-ListRow $text[1] $delimiter) } else { @() }
        $ipAt = Find-IpColumn $first.ToArray() $sample
    }

    if ($ipAt -ge 0) {
        # 머리글이 있는 표. 이름이 비었거나 겹치는 열은 구분되게 고쳐서 쓴다
        $names = [System.Collections.Generic.List[string]]::new()
        for ($i = 0; $i -lt $first.Count; $i++) {
            $name = $first[$i]
            if ($i -eq $ipAt) { $names.Add('IP'); continue }
            if (-not $name) { $name = "열$($i + 1)" }
            if ($script:reserved -contains $name) { $name = "$name (목록)" }
            $base = $name; $n = 2
            while ($names.Contains($name)) { $name = "$base ($n)"; $n++ }
            $names.Add($name)
        }
        $result.Columns = @(for ($i = 0; $i -lt $names.Count; $i++) { if ($i -ne $ipAt) { $names[$i] } })
        foreach ($line in ($text | Select-Object -Skip 1)) {
            $cells = @(Split-ListRow $line $delimiter)
            # 공백으로 나눈 표에서 값에 빈칸이 있으면 칸이 밀려 엉뚱한 칸을 주소로 읽게 된다. 읽지 않고 알린다
            if (-not $delimiter -and $cells.Count -gt $names.Count) { $errors.Add("칸 수가 머리글보다 많습니다. 값에 빈칸이 있으면 칸을 탭이나 쉼표로 나눠 주세요: $line"); continue }
            # 주소 칸은 첫 낱말만 쓴다 ("10.0.0.10 # 교체 예정"처럼 뒤에 메모를 적어도 되게)
            $address = if ($ipAt -lt $cells.Count) { ($cells[$ipAt] -split '\s+')[0] } else { '' }
            if (-not $address) { $result.NoAddress++; continue }
            $fields = @{}
            for ($i = 0; $i -lt $names.Count; $i++) { if ($i -ne $ipAt) { $fields[$names[$i]] = if ($i -lt $cells.Count) { $cells[$i] } else { '' } } }
            & $add $address $fields $line
        }
        return $result
    }

    # 머리글이 없는 목록: 주소는 IP로 읽히는 칸이다 (이름 · IP 순서가 바뀌어도 된다). IP가 없으면 마지막 칸을 주소(호스트 이름)로 본다
    $named = $false
    foreach ($line in $text) {
        $parts = @((($line -replace '#.*$', '') -replace '"', '').Trim() -split '[\t,; ]+' | Where-Object { $_ })
        if (-not $parts.Count) { continue }
        # 한 줄에 IP만 여러 개면 (10.0.0.10, 10.0.0.11, ...) 하나씩 따로 대상으로 본다
        if ($parts.Count -gt 1 -and -not @($parts | Where-Object { -not (Test-IpText $_) }).Count) {
            foreach ($p in $parts) { & $add $p @{ '이름' = '' } $line }
            continue
        }
        $at = $parts.Count - 1
        for ($i = 0; $i -lt $parts.Count; $i++) { if (Test-IpText $parts[$i]) { $at = $i; break } }
        $name = @(for ($i = 0; $i -lt $parts.Count; $i++) { if ($i -ne $at) { $parts[$i] } }) -join ' '
        if ($name) { $named = $true }
        & $add $parts[$at] @{ '이름' = $name } $line
    }
    if ($named) { $result.Columns = @('이름') }
    $result
}

# ---- 대상 · 화면 상태 --------------------------------------------------------------------------

# 집계 한 벌. 대상마다 시작부터 세는 것(Total)과 통계 구간마다 새로 세는 것(Window)을 하나씩 갖는다
function New-Counter([datetime]$Start) {
    [pscustomobject]@{ Start = $Start; Sent = 0; Received = 0; RttSum = 0.0; RttMin = $null; RttMax = $null; Outages = 0; DownSeconds = 0.0 }
}

function Add-Sample($Counter, $Result) {
    $Counter.Sent++
    if (-not $Result.Ok) { return }
    $Counter.Received++; $Counter.RttSum += $Result.Rtt
    if ($null -eq $Counter.RttMin -or $Result.Rtt -lt $Counter.RttMin) { $Counter.RttMin = $Result.Rtt }
    if ($null -eq $Counter.RttMax -or $Result.Rtt -gt $Counter.RttMax) { $Counter.RttMax = $Result.Rtt }
}

# 집계 기간 안에서 끊겨 있던 시간(초). 지금도 끊겨 있으면 지금까지를 더한다
function Get-DownSecond($Counter, $Target, [datetime]$Now) {
    $seconds = $Counter.DownSeconds
    if ($Target.Status -eq 'DOWN') {
        $from = if ($Target.DownSince -gt $Counter.Start) { $Target.DownSince } else { $Counter.Start }
        $seconds += [Math]::Max(0.0, ($Now - $from).TotalSeconds)
    }
    $seconds
}

function New-Target($Row, [datetime]$Now) {
    [pscustomobject]@{
        Address = $Row.Address; Host = $Row.Host; Port = $Row.Port; Fields = $Row.Fields
        AddressKey = (Get-NaturalKey $Row.Address); Search = ''; Order = 0; SortKey = $null
        Status = 'WAIT'; Since = $null; Misses = 0; FirstMiss = $null; DownSince = $null; Note = ''; LastRtt = $null; LastReply = $null
        Total = (New-Counter $Now); Window = (New-Counter $Now)
        Task = $null; Pinger = $null; Client = $null; Watch = $null; At = $null; Busy = $false; Removed = $false
        Version = 0; RowStamp = ''; RowText = ''; Seen = -1
    }
}

# 화면 · 실행 상태를 처음 값으로 돌린다
function Reset-State {
    $script:targets = @()          # 대상들 (목록 파일에 적힌 순서)
    $script:gone = @{}             # 실행 중에 목록에서 빠진 대상 (주소 → 대상)
    $script:fileColumns = @()      # 목록 파일의 열 이름
    $script:columns = @()          # 화면에 놓는 열 (Def · Width)
    $script:sortNames = @($script:fileOrder)
    $script:view = [pscustomobject]@{ Top = 0; Page = 10; Sort = $script:fileOrder; Desc = $false; Filter = 0; Find = ''; Typing = $false; ColStart = 0; Events = $true; Help = $false }
    $script:version = [pscustomobject]@{ List = 0; State = 0; Sample = 0 }   # 목록 · 상태 · 확인이 바뀔 때마다 올라가는 번호
    $script:viewStamp = ''; $script:viewRows = @(); $script:viewLevel = 0
    $script:frameSerial = 0        # 화면을 그릴 때마다 올라간다. 대상의 Seen이 이 값이면 지금 화면에 보이는 줄이다
    $script:layout = $null; $script:layoutSerial = 0
    $script:headKey = ''; $script:headText = ''
    $script:shown = $null; $script:shownSize = ''; $script:cursorOn = $false; $script:repaint = $false
    $script:recent = [System.Collections.Generic.List[object]]::new()       # 화면 아래에 보여 줄 최근 변화
    $script:notice = [pscustomobject]@{ Text = ''; Until = [datetime]::MinValue }
    $script:records = @(); $script:eventRecord = $null; $script:logColumns = @(); $script:statsFrom = Get-Date
    $script:listFile = ''; $script:listStamp = ''; $script:listSeen = ''
    $script:run = [pscustomobject]@{ Start = Get-Date; Round = 0; Source = '' }
}

function Set-Notice([string]$Text, [int]$Seconds) { $script:notice.Text = $Text; $script:notice.Until = (Get-Date).AddSeconds($Seconds) }

# 읽은 목록을 대상으로 만든다. 주소가 그대로인 대상은 그동안의 기록을 이어 간다
function Set-TargetList($List, [datetime]$Now) {
    $old = @{}
    foreach ($t in $script:targets) { $old[$t.Address] = $t }
    $new = [System.Collections.Generic.List[object]]::new()
    $added = 0
    foreach ($row in $List.Rows) {
        $t = $old[$row.Address]
        if ($t) { $old.Remove($row.Address) }
        elseif ($script:gone.ContainsKey($row.Address)) {
            # 빠졌다가 다시 들어온 대상은 그동안의 기록을 이어 간다 (목록을 고치다 중간에 저장했을 때 등)
            $t = $script:gone[$row.Address]; $script:gone.Remove($row.Address)
            $t.Removed = $false; $t.Status = 'WAIT'; $t.Since = $null; $added++
        }
        else { $t = New-Target $row $Now; $added++ }
        $t.Fields = $row.Fields; $t.Order = $new.Count; $t.Version++
        # 열 이름이 Values · Count여도 되게 메서드로 읽는다 (점으로 읽으면 그 이름의 칸 값이 나온다)
        $t.Search = ((@($t.Address) + @($row.Fields.get_Values())) -join "`n").ToLowerInvariant()
        $new.Add($t)
    }
    # 목록에서 빠진 대상: 더 확인하지 않지만 그동안의 기록은 갖고 있는다
    foreach ($t in @($old.get_Values())) {
        if ($t.Status -eq 'DOWN') { Add-DownTime $t $Now }
        $t.Status = 'GONE'; $t.Since = $Now; $t.Misses = 0; $t.LastRtt = $null; $t.Note = ''; $t.Removed = $true
        $script:gone[$t.Address] = $t
        Add-Event $t 'GONE' $Now $null '' '목록에서 빠짐'
    }
    $script:targets = $new.ToArray()
    $script:fileColumns = @($List.Columns)
    Set-ColumnList
    $script:version.List++
    [pscustomobject]@{ Added = $added; Removed = $old.Count }
}

# 설정 블록의 Columns와 목록 파일의 열로 화면에 놓을 열을 정한다
function Set-ColumnList {
    $wanted = @($Config.Columns)
    $names = [System.Collections.Generic.List[string]]::new()
    foreach ($n in $wanted) {
        if ($n -eq '*') { foreach ($f in $script:fileColumns) { if ($f -notin $wanted -and -not $names.Contains($f)) { $names.Add($f) } } }
        elseif (($script:columnDefs.Contains($n) -or $n -in $script:fileColumns) -and -not $names.Contains($n)) { $names.Add($n) }
    }
    $now = Get-Date
    $script:columns = @(foreach ($n in $names) {
            $def = if ($script:columnDefs.Contains($n)) { $script:columnDefs[$n] } else { New-Column $n @{ Field = $n; Flex = $true; Changes = 'list' } }
            $width = $def.Width
            if (-not $width) {
                # 내용에 맞추는 열: 가장 긴 값에 맞추되 머리글보다 좁지 않게, 너무 넓지 않게
                $width = Get-CellWidth $def.Title
                foreach ($t in $script:targets) {
                    $w = Get-CellWidth $(if ($def.Field) { [string]$t.Fields[$def.Field] } else { [string](& $def.Text $t $now) })
                    if ($w -gt $width) { $width = $w }
                }
                $width = [Math]::Min($(if ($def.Field) { 24 } else { 30 }), $width)
            }
            [pscustomobject]@{ Def = $def; Width = $width }
        })
    $script:sortNames = @($script:fileOrder) + @($script:columns | Where-Object { $_.Def.Key -or $_.Def.Field } | ForEach-Object { $_.Def.Name })
    if ($script:view.Sort -notin $script:sortNames) { $script:view.Sort = $script:fileOrder; $script:view.Desc = $false }
    $script:layout = $null
}

function Set-Sort([string]$Name) {
    $script:view.Sort = $Name; $script:view.Desc = $false; $script:view.Top = 0
    foreach ($c in $script:columns) { if ($c.Def.Name -eq $Name) { $script:view.Desc = $c.Def.Desc } }
}

function Step-Sort([int]$Step) {
    $names = $script:sortNames
    $at = [Math]::Max(0, [Array]::IndexOf($names, $script:view.Sort))
    Set-Sort $names[($at + $Step + $names.Count) % $names.Count]
}

# 목록 파일이 바뀌었으면 다시 읽는다. 저장하는 중간에 읽지 않게, 바뀐 것을 본 다음 번에도 그대로일 때 읽는다.
# 읽지 못하거나 대상이 하나도 없으면 지금 목록을 그대로 둔다
function Update-FromFile([datetime]$Now) {
    if (-not $script:listFile) { return $false }
    $stamp = Get-FileStamp $script:listFile
    if (-not $stamp -or $stamp -eq $script:listStamp) { $script:listSeen = ''; return $false }
    if ($stamp -ne $script:listSeen) { $script:listSeen = $stamp; return $false }
    $script:listStamp = $stamp; $script:listSeen = ''
    try {
        $list = ConvertTo-TargetList ((Read-ListText $script:listFile) -split '\r?\n')
        if ($list.Errors.Count) { throw $list.Errors[0] }
        if (-not $list.Rows.Count) { throw '대상이 하나도 없음' }
    } catch {
        Set-Notice "목록을 다시 읽지 못해 그대로 둠: $(($_.Exception.Message -split '\r?\n')[0])" 20
        return $true
    }
    $change = Set-TargetList $list $Now
    $extra = if ($list.Duplicates) { ", 겹친 주소 $($list.Duplicates)개 뺌" } else { '' }
    Set-Notice "목록 다시 읽음: 대상 $($script:targets.Count)개 (+$($change.Added) -$($change.Removed))$extra" 8
    $true
}

# ---- 확인 -------------------------------------------------------------------------------------

$script:pingText = @{
    TimedOut = '시간 초과'; DestinationHostUnreachable = '호스트에 닿지 않음'; DestinationNetworkUnreachable = '네트워크에 닿지 않음'
    DestinationUnreachable = '대상에 닿지 않음'; DestinationPortUnreachable = '포트에 닿지 않음'; TtlExpired = 'TTL 만료'; BadDestination = '잘못된 주소'
}

# 대상 하나의 확인을 시작한다. 결과는 Read-ProbeResult에서 읽는다.
function Start-Probe($Target) {
    $Target.Busy = $true; $Target.At = Get-Date
    $Target.Watch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        if ($Target.Port) {
            $Target.Client = [System.Net.Sockets.TcpClient]::new()
            $Target.Task = $Target.Client.ConnectAsync($Target.Host, $Target.Port)
        } else {
            $Target.Pinger = [System.Net.NetworkInformation.Ping]::new()
            $Target.Task = $Target.Pinger.SendPingAsync($Target.Host, $Config.TimeoutMs)
        }
        # 답이 온 순간 시계를 멈춘다. 결과를 거두는 것이 조금 늦어도(화면을 그리는 동안 등) TCP 응답 시간이 늘어나지 않는다.
        # 스크립트 블록이 아니라 .NET 메서드(Stopwatch.Stop)를 바로 걸어서, 다른 스레드에서 불려도 된다
        $Target.Task.GetAwaiter().OnCompleted([Action][Delegate]::CreateDelegate([Action], $Target.Watch, 'Stop'))
    } catch {
        $Target.Task = [System.Threading.Tasks.Task]::FromException($_.Exception)
    }
}

# 예외에서 사용자가 알아볼 이유를 고른다
function Get-ProbeError([System.Exception]$Exception) {
    $e = $Exception
    while ($e) {
        if ($e -is [System.Net.Sockets.SocketException]) {
            switch ($e.SocketErrorCode) {
                'HostNotFound' { return '이름을 찾지 못함' }
                'NoData' { return '이름을 찾지 못함' }
                'TryAgain' { return '이름을 찾지 못함' }
                'ConnectionRefused' { return '포트 닫힘 (호스트 응답)' }
                'TimedOut' { return '시간 초과' }
                'HostUnreachable' { return '호스트에 닿지 않음' }
                'NetworkUnreachable' { return '네트워크에 닿지 않음' }
            }
        }
        if (-not $e.InnerException) { break }
        $e = $e.InnerException
    }
    $e.Message
}

# 확인 결과를 읽는다. $Done이 아니면 기다리는 시간 안에 답이 오지 않은 것이다
function Read-ProbeResult($Target, [bool]$Done) {
    $ok = $false; $rtt = $null; $note = ''
    $task = $Target.Task
    if (-not $Done) { $note = '시간 초과' }
    elseif ($task.IsFaulted) { $note = Get-ProbeError $task.Exception }
    elseif ($Target.Port) {
        $ok = $Target.Client.Connected; $rtt = [Math]::Round($Target.Watch.Elapsed.TotalMilliseconds)
        if (-not $ok) { $note = '연결 안 됨' }
    } else {
        $reply = $task.Result
        if ($reply.Status -eq 'Success') { $ok = $true; $rtt = $reply.RoundtripTime }
        else { $note = if ($script:pingText.ContainsKey([string]$reply.Status)) { $script:pingText[[string]$reply.Status] } else { [string]$reply.Status } }
    }
    # 끝난 Ping만 정리한다 (진행 중인 Ping을 정리하면 예외가 난다). TCP는 닫으면 연결 시도도 멈춘다
    if ($Target.Pinger -and $Done) { $Target.Pinger.Dispose() }
    if ($Target.Client) { $Target.Client.Dispose() }
    $Target.Pinger = $null; $Target.Client = $null; $Target.Task = $null; $Target.Busy = $false
    @{ Ok = $ok; Rtt = $rtt; Note = $note }
}

# ---- 상태 · 기록 ------------------------------------------------------------------------------

# 기록에 적을 대상: 지금 목록의 대상과, 실행 중에 목록에서 빠진 대상 (빠진 대상도 그동안의 기록은 요약 · 통계에 남긴다)
function Get-RecordTarget {
    $script:targets
    $script:gone.get_Values()
}

# 끊겨 있던 시간을 집계에 더한다 (되살아났을 때 · 목록에서 빠질 때)
function Add-DownTime($Target, [datetime]$Until) {
    foreach ($c in $Target.Total, $Target.Window) {
        $from = if ($Target.DownSince -gt $c.Start) { $Target.DownSince } else { $c.Start }
        $c.DownSeconds += [Math]::Max(0.0, ($Until - $from).TotalSeconds)
    }
}

# 기록에 IP와 함께 적는 값들 (설정 블록의 LogColumns)
function Get-IdValue($Target) {
    $Target.Address
    foreach ($n in $script:logColumns) { [string]$Target.Fields[$n] }
}

function Get-AggregateValue($Counter, $Target, [datetime]$Now) {
    foreach ($name in $script:aggregates.Keys) {
        $value = & $script:aggregates[$name] $Counter $Target $Now
        if ($null -eq $value) { '' } else { $value }
    }
}

# 통계 구간 하나를 마감한다: 대상마다 한 줄을 돌려주고 구간 집계를 새로 시작한다
function Get-StatsRow([datetime]$Now) {
    $from = Format-Stamp $script:statsFrom
    $length = [int][Math]::Round(($Now - $script:statsFrom).TotalSeconds)
    foreach ($t in @(Get-RecordTarget)) {
        if ($t.Window.Sent) { , (@($from, $length) + @(Get-IdValue $t) + @(Get-AggregateValue $t.Window $t $Now)) }
        $t.Window = New-Counter $Now
    }
    $script:statsFrom = $Now
}

function Get-NextDue([datetime]$Now, [int]$Every) {
    if ($Every -le 0) { return [datetime]::MaxValue }
    # 시계에 맞춘다 (5분마다면 00분 · 05분 · 10분 ...)
    $Now.Date.AddSeconds(([Math]::Floor(($Now - $Now.Date).TotalSeconds / $Every) + 1) * $Every)
}

# 기록 파일들을 준비한다. 변화 기록은 머리글만 있는 파일을 바로 만든다 (폴더에 쓸 수 있는지도 여기서 알 수 있다)
function Initialize-Record([datetime]$Start) {
    $base = Join-Path $Config.LogFolder ('ping_{0:yyyyMMdd_HHmmss}' -f $Start)
    $script:records = @(foreach ($d in Get-RecordDef) {
            [pscustomobject]@{
                Name = $d.Name; Path = "$base$($d.Suffix).csv"; Every = $d.Every; Replace = $d.Replace; Head = $d.Head; Rows = $d.Rows
                Due = (Get-NextDue $Start $d.Every); Lines = [System.Collections.Generic.List[string]]::new()
                RetryAt = [long]0; Waiting = $false; Dropped = 0; Written = $false
            }
        })
    $script:eventRecord = $script:records[0]
    $script:statsFrom = $Start
    try {
        if (-not (Test-Path -LiteralPath $Config.LogFolder)) { [void](New-Item -ItemType Directory -Path $Config.LogFolder) }
        Save-Record $script:eventRecord
    } catch { throw "기록 파일을 만들지 못했습니다: $($script:eventRecord.Path). 설정 블록의 LogFolder를 쓸 수 있는 폴더로 바꾸세요." }
}

# 밀린 줄을 파일에 쓴다. 쓸 때만 열었다 닫아서, 그 사이에는 다른 프로그램이 마음대로 열 수 있고 탐색기에도 크기 · 시각이 바로 보인다
function Save-Record($Record, [string]$Path = $Record.Path) {
    $mode = if ($Record.Replace) { [System.IO.FileMode]::Create } else { [System.IO.FileMode]::Append }
    $stream = [System.IO.FileStream]::new($Path, $mode, [System.IO.FileAccess]::Write, [System.IO.FileShare]::Read)
    try {
        # 새 파일이면 맨 앞에 BOM이 붙는다 (Excel 2016에서 한글이 깨지지 않게). 이어 쓸 때는 붙지 않는다
        $writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($true))
        $text = [System.Text.StringBuilder]::new()
        if ($stream.Length -eq 0) { [void]$text.AppendLine((ConvertTo-CsvLine $Record.Head)) }
        foreach ($line in $Record.Lines) { [void]$text.AppendLine($line) }
        # 한 번에 쓰고 바로 비운다 (쓰는 도중에 Ctrl+C로 끝나서 같은 줄이 두 번 적히는 틈을 줄인다)
        $writer.Write($text.ToString()); $writer.Flush(); $Record.Lines.Clear()
    } finally { $stream.Dispose() }
    $Record.Written = $true; $Record.Waiting = $false
}

# 때가 된 기록의 줄을 만든다 (파일에 쓰는 것은 Write-Record)
function Invoke-Record([datetime]$Now, [bool]$Final) {
    foreach ($r in $script:records) {
        if (-not $r.Rows -or (-not $Final -and $Now -lt $r.Due)) { continue }
        # 조금 늦게 돌았어도 줄에는 정해진 시각(14:05:00)을 적는다
        $at = if (-not $Final -and ($Now - $r.Due).TotalSeconds -lt 5) { $r.Due } else { $Now }
        if ($r.Replace) { $r.Lines.Clear() }
        foreach ($row in @(& $r.Rows $at)) { $r.Lines.Add((ConvertTo-CsvLine $row)) }
        $r.Due = Get-NextDue $Now $r.Every
    }
}

# 밀린 줄이 있는 기록을 파일에 쓴다. 다른 프로그램(Excel)이 잡고 있어 못 쓰면 줄을 갖고 있다가 3초 뒤에 다시 해 본다
function Write-Record([long]$Ms, [bool]$Final) {
    foreach ($r in $script:records) {
        if (-not $r.Lines.Count -or (-not $Final -and $Ms -lt $r.RetryAt)) { continue }
        try { Save-Record $r }
        catch {
            $r.Waiting = $true; $r.RetryAt = $Ms + 3000
            if ($r.Lines.Count -gt 100000) { $over = $r.Lines.Count - 100000; $r.Lines.RemoveRange(0, $over); $r.Dropped += $over }
            if ($Final) {
                # 끝낼 때까지 잡혀 있으면 밀린 줄을 옆에 새 파일로 남긴다
                $r.Path = $r.Path -replace '\.csv$', '_이어서.csv'
                try { Save-Record $r } catch { }
            }
        }
    }
}

# 상태가 바뀐 것을 변화 기록에 넣는다
function Add-Event($Target, [string]$Status, [datetime]$At, $Rtt, [string]$DownFor, [string]$Note) {
    if (-not $script:eventRecord) { return }
    $script:eventRecord.Lines.Add((ConvertTo-CsvLine (@(Format-Stamp $At) + @(Get-IdValue $Target) + @((Get-StatusText $Status), $Rtt, $DownFor, $Note))))
}

# 대상과 상관없는 일(감시가 멈춰 있었음)을 변화 기록에 한 줄 남긴다. 기록에 빈 시간이 왜 있는지 나중에 알 수 있다
function Add-NoteRow([datetime]$At, [string]$Status, [string]$Span, [string]$Note) {
    if (-not $script:eventRecord) { return }
    $blank = @('') * (1 + $script:logColumns.Count)
    $script:eventRecord.Lines.Add((ConvertTo-CsvLine (@(Format-Stamp $At) + $blank + @($Status, '', $Span, $Note))))
}

function Set-TargetStatus($Target, [string]$Status, [datetime]$At, $Rtt, [string]$DownFor, [string]$Note) {
    $first = $Target.Status -eq 'WAIT'
    $Target.Status = $Status; $Target.Since = $At; $script:version.State++
    Add-Event $Target $Status $At $Rtt $DownFor $Note
    # 시작할 때 처음 정해지는 상태는 화면 아래 '최근 변화'에 넣지 않는다 (대상 수만큼 쏟아진다). 기록 파일에는 남는다
    if ($first) { return }
    $text = if ($Status -eq 'UP' -and $DownFor) { "$DownFor 만에" } else { $Note }
    $script:recent.Insert(0, [pscustomobject]@{ At = $At; Status = $Status; Label = ((Get-IdValue $Target) -join '  '); Text = $text })
    if ($script:recent.Count -gt 50) { $script:recent.RemoveAt(50) }
    if ($Config.Beep) { try { if ($Status -eq 'UP') { [Console]::Beep(1200, 120) } else { [Console]::Beep(500, 250) } } catch { } }
}

# 한 번 확인한 결과로 상태를 고친다. 바뀌었으면 기록에 남긴다
function Update-TargetState($Target, $Result, [datetime]$Now) {
    $Target.Version++; $script:version.Sample++
    Add-Sample $Target.Total $Result
    Add-Sample $Target.Window $Result
    if ($Result.Ok) {
        $Target.LastRtt = $Result.Rtt; $Target.LastReply = $Now; $Target.Note = ''
        if ($Target.Misses) { $Target.Misses = 0; $script:version.State++ }
        if ($Target.Status -ne 'UP') {
            $downFor = ''
            if ($Target.Status -eq 'DOWN') {
                $downFor = Format-Span ($Now - $Target.DownSince)
                Add-DownTime $Target $Now
            }
            Set-TargetStatus $Target 'UP' $Now $Result.Rtt $downFor $(if ($Target.Status -eq 'WAIT') { '시작' } else { '' })
        }
        return
    }
    $Target.LastRtt = $null; $Target.Note = $Result.Note
    $Target.Misses++; $script:version.State++
    if ($Target.Misses -eq 1) { $Target.FirstMiss = $Now }
    if ($Target.Status -ne 'DOWN' -and $Target.Misses -ge $Config.DownAfter) {
        $note = if ($Target.Status -eq 'WAIT') { "시작, $($Result.Note)" } else { $Result.Note }
        $Target.Total.Outages++; $Target.Window.Outages++
        # 끊긴 시각은 처음 응답이 없던 때다
        $Target.DownSince = $Target.FirstMiss
        # 처음 놓친 때가 앞 통계 구간이면, 그 구간에 넣지 못한 시간을 이번 구간에 넣는다 (구간들을 더하면 전체와 맞게)
        if ($Target.DownSince -lt $Target.Window.Start) { $Target.Window.DownSeconds += ($Target.Window.Start - $Target.DownSince).TotalSeconds }
        Set-TargetStatus $Target 'DOWN' $Target.FirstMiss $null '' $note
    }
}

# ---- 화면 -------------------------------------------------------------------------------------

function Get-ConsoleSize {
    $w = 120; $h = 40
    try { if ([Console]::WindowWidth -gt 0) { $w = [Console]::WindowWidth }; if ([Console]::WindowHeight -gt 0) { $h = [Console]::WindowHeight } } catch { }
    @{ Width = $w; Height = $h }
}

# 창 너비에 맞춰 열을 놓는다. 가려도 되는 열(Flex: 목록 파일의 열 · 메모)은 남는 자리에 들어가는 만큼만 놓고,
# 나머지는 왼쪽 · 오른쪽 방향키로 넘겨 본다 (ColStart = 건너뛴 열 수)
function Get-Layout([int]$Width) {
    $key = "$Width|$($script:view.ColStart)"
    if ($null -ne $script:layout -and $script:layout.Key -ceq $key) { return $script:layout }
    $gap = 2
    $flex = @($script:columns | Where-Object { $_.Def.Flex })
    $fixedWidth = 1
    foreach ($c in $script:columns) { if (-not $c.Def.Flex) { $fixedWidth += $c.Width + $gap } }
    $start = [Math]::Max(0, [Math]::Min($script:view.ColStart, $flex.Count - 1))
    $script:view.ColStart = $start
    $room = $Width - $fixedWidth + $gap
    $widths = @{}
    $last = $start - 1
    for ($i = $start; $i -lt $flex.Count; $i++) {
        $need = $flex[$i].Width + $gap
        if ($room -ge $need) { $widths[$flex[$i].Def.Name] = $flex[$i].Width; $room -= $need; $last = $i }
        elseif ($room -ge 8 + $gap) { $widths[$flex[$i].Def.Name] = $room - $gap; $room = 0; $last = $i; break }
        else { break }
    }
    $cols = [System.Collections.Generic.List[object]]::new()
    $total = 1 - $gap
    foreach ($c in $script:columns) {
        $w = if (-not $c.Def.Flex) { $c.Width } elseif ($widths.ContainsKey($c.Def.Name)) { $widths[$c.Def.Name] } else { 0 }
        if (-not $w) { continue }
        # 창이 아주 좁으면: 앞의 두 열은 줄여서라도 놓고, 나머지는 들어가지 않으면 뺀다 (줄이 창을 넘으면 화면이 밀린다)
        $left = $Width - $total - $gap
        if ($w -gt $left) {
            if ($cols.Count -ge 2 -or $left -lt 1) { continue }
            $w = $left
        }
        $cols.Add([pscustomobject]@{ Def = $c.Def; Width = $w }); $total += $w + $gap
    }
    $live = ''
    foreach ($c in $cols) { if ($c.Def.Live -eq 'all') { $live = 'all' } elseif ($c.Def.Live -and -not $live) { $live = $c.Def.Live } }
    $script:layoutSerial++
    $script:layout = [pscustomobject]@{
        Key = $key; Columns = $cols.ToArray(); Stamp = $script:layoutSerial; Live = $live
        FlexFrom = $start + 1; FlexTo = $last + 1; FlexCount = $flex.Count; More = ($last -lt $flex.Count - 1)
    }
    $script:layout
}

# 보기 · 찾기 · 정렬을 거친 대상들. 설정이나 관계있는 값이 바뀌었을 때만 다시 계산한다
function Get-View {
    $v = $script:view
    $column = $null
    foreach ($c in $script:columns) { if ($c.Def.Name -eq $v.Sort) { $column = $c.Def } }
    $filter = $script:filters[$v.Filter]
    $rank = @{ list = 0; state = 1; sample = 2 }
    $level = [Math]::Max($rank[$filter.Changes], $(if ($column) { $rank[$column.Changes] } else { 0 }))
    $script:viewLevel = $level
    $stamp = "$($v.Sort)|$($v.Desc)|$($v.Filter)|$($v.Find)|$($script:version.List)|$(if ($level -ge 1) { $script:version.State })|$(if ($level -ge 2) { $script:version.Sample })"
    if ($stamp -ceq $script:viewStamp) { return $script:viewRows }
    $rows = $script:targets
    if ($filter.Test) { $rows = @(foreach ($t in $rows) { if (& $filter.Test $t) { $t } }) }
    if ($v.Find) {
        $find = $v.Find.ToLowerInvariant()
        $rows = @(foreach ($t in $rows) { if ($t.Search.Contains($find)) { $t } })
    }
    if ($column) {
        foreach ($t in $rows) { $t.SortKey = if ($column.Field) { Get-NaturalKey ([string]$t.Fields[$column.Field]) } else { & $column.Key $t } }
        # 값이 같은 대상은 목록 순서를 지킨다
        $rows = @($rows | Sort-Object -Stable -Property SortKey -Descending:$v.Desc)
    } elseif ($v.Desc) { $rows = $rows.Clone(); [Array]::Reverse($rows) }
    $script:viewStamp = $stamp; $script:viewRows = $rows
    $rows
}

# 대상 한 줄. 끊긴 대상만 빨간 딱지와 굵은 주소로 눈에 띄게 하고, 나머지는 조용하게 둔다.
# 만든 줄은 대상에 넣어 두고, 값이나 열 배치가 바뀌었을 때만 다시 만든다
function Get-RowText($Target, $Layout, [datetime]$Now, [bool]$Color) {
    $stamp = "$($Layout.Stamp)|$($Target.Version)|$Color"
    if ($Layout.Live -eq 'all' -or ($Layout.Live -eq 'down' -and $Target.Status -eq 'DOWN')) { $stamp += "|$([Math]::Floor($Now.Ticks / 10000000))" }
    if ($stamp -ceq $Target.RowStamp) { return $Target.RowText }
    $sb = [System.Text.StringBuilder]::new(' ')
    $gap = ''
    foreach ($c in $Layout.Columns) {
        $def = $c.Def
        $text = if ($def.Field) { [string]$Target.Fields[$def.Field] } else { [string](& $def.Text $Target $Now) }
        # 칸에 들어가는 글자는 여기서 바로 채운다 (줄마다 열 수만큼 도는 곳이라 함수 호출을 줄인다)
        $used = $text.Length + $script:wideChars.Matches($text).Count
        $cell = if ($used -gt $c.Width) { Format-Cell $text $c.Width $def.Right } elseif ($def.Right) { (' ' * ($c.Width - $used)) + $text } else { $text + (' ' * ($c.Width - $used)) }
        $style = if ($Color -and $def.Style) { [string](& $def.Style $Target) } else { '' }
        [void]$sb.Append($gap); $gap = '  '
        if ($style) { [void]$sb.Append("`e[${style}m").Append($cell).Append("`e[0m") } else { [void]$sb.Append($cell) }
    }
    $Target.RowStamp = $stamp; $Target.RowText = $sb.ToString().TrimEnd()
    $Target.RowText
}

# 표 머리. 밑줄로 표와 나누고(선 문자는 글꼴에 따라 두 칸이 되어 줄이 어긋날 수 있어 쓰지 않는다), 정렬한 열은 뒤집어 보여 준다
function Get-HeadLine($Layout, [bool]$Color) {
    $key = "$($Layout.Stamp)|$($script:view.Sort)|$Color"
    if ($key -ceq $script:headKey) { return $script:headText }
    $seg = [System.Collections.Generic.List[object[]]]::new()
    $seg.Add(@(' ', ''))
    $gap = ''
    foreach ($c in $Layout.Columns) {
        if ($gap) { $seg.Add(@($gap, $script:style.Head)) }
        $gap = '  '
        $seg.Add(@((Format-Cell $c.Def.Title $c.Width $c.Def.Right), $(if ($c.Def.Name -eq $script:view.Sort) { $script:style.Sorted } else { $script:style.Head })))
    }
    $script:headKey = $key; $script:headText = Join-Segment $seg.ToArray() 10000 $Color
    $script:headText
}

function Get-EventLine($Item, [int]$Width) {
    $s = $script:style
    $seg = [System.Collections.Generic.List[object[]]]::new()
    $seg.Add(@(" $($Item.At.ToString('HH:mm:ss'))  ", ''))
    $seg.Add(@((Get-StatusText $Item.Status), $(switch ($Item.Status) { 'DOWN' { $s.Bad } 'UP' { $s.Good } default { '' } })))
    $seg.Add(@("  $($Item.Label)$(if ($Item.Text) { "  $($Item.Text)" })", ''))
    Join-Segment $seg.ToArray() $Width $true
}

# 맨 아랫줄에 보여 줄 알림: 기록 파일을 다른 프로그램이 잡고 있어 줄이 밀려 있을 때, 목록을 다시 읽었을 때
function Get-Notice([datetime]$Now) {
    foreach ($r in $script:records) {
        if ($r.Waiting) {
            $dropped = if ($r.Dropped) { ", 앞 $($r.Dropped)줄 버림" } else { '' }
            return "기록 대기 $($r.Lines.Count)줄$dropped`: $(Split-Path -Leaf $r.Path) 를 다른 프로그램이 열어 둠 (닫으면 이어 씀)"
        }
    }
    if ($script:notice.Text -and $Now -lt $script:notice.Until) { return $script:notice.Text }
    ''
}

# ? 를 눌렀을 때 보여 주는 키 목록과 실행 정보
function Get-HelpLine {
    $pace = if ($Config.GapMs -gt 0) { '{0:0.##}초에 하나씩' -f ($Config.GapMs / 1000.0) } else { '한꺼번에' }
    $log = if ($script:eventRecord) { $script:eventRecord.Path -replace '\.csv$', '*.csv' } else { $Config.LogFolder }
    ''
    '  위/아래, PgUp/PgDn, Home/End   목록 넘기기'
    '  왼쪽/오른쪽                    가려진 열 보기'
    '  s, S   정렬할 열 바꾸기 (다음, 이전)'
    '  r      정렬 뒤집기'
    "  f      보기 바꾸기: $($script:filters.Name -join ', ')  (이상 = 지금 끊겼거나, 끊김이나 손실이 있던 대상)"
    '  /      찾기 (Enter 확정, Esc 지움)'
    '  e      최근 변화 보이기, 숨기기'
    '  q      끝내기'
    '  키가 한 박자 늦게 먹으면 한/영 키로 영문 입력으로 바꾼다'
    ''
    "  목록   $($script:run.Source)"
    "  기록   $log"
    "  보냄   $pace, 한 바퀴 $($Config.IntervalSeconds)초 이상, 응답 대기 $($Config.TimeoutMs)ms, 연속 $($Config.DownAfter)번 없으면 끊김"
    "  시작   $(Format-Stamp $script:run.Start), $($script:run.Round)바퀴째"
    ''
    '  아무 키나 누르면 돌아간다'
}

# 화면 한 장을 줄 목록으로 만든다.
#   1줄 제목 · 개수 · 시각   2줄 정렬 · 보기 · 찾기 · 지금 보이는 범위   3줄부터 표   맨 아래 최근 변화 · 알림
# 화면이 아니면($Live 아님, 파일로 돌린 출력) 꾸밈 없이 제목 · 표 전체만 만든다
function Get-Frame([datetime]$Now, [int]$Width, [int]$Height, [bool]$Live) {
    $s = $script:style; $v = $script:view
    $width = [Math]::Max(1, $Width - 1)   # 마지막 칸까지 채우면 줄이 넘어가는 콘솔이 있어 한 칸 남긴다
    $lines = [System.Collections.Generic.List[string]]::new()

    $up = 0; $down = 0
    foreach ($t in $script:targets) { if ($t.Status -eq 'UP') { $up++ } elseif ($t.Status -eq 'DOWN') { $down++ } }
    $wait = $script:targets.Count - $up - $down
    $seg = [System.Collections.Generic.List[object[]]]::new()
    $seg.Add(@(' Multi Ping', $s.Title))
    $seg.Add(@("   대상 $($script:targets.Count)   응답 ", ''))
    $seg.Add(@("$up", $s.Good))
    $seg.Add(@('   끊김 ', ''))
    $seg.Add(@("$down", $(if ($down) { $s.Bad } else { '' })))
    if ($wait) { $seg.Add(@("   대기 $wait", '')) }
    $used = 0
    foreach ($x in $seg) { $used += Get-CellWidth ([string]$x[0]) }
    # 오른쪽 끝: 한 바퀴에 걸리는 시간(간격과 '대상 수 x 띄우는 시간' 중 긴 쪽)과 지금 시각. 시각은 1초마다 바뀌어 화면이 살아 있는지 알 수 있다
    $cycle = [Math]::Max($Config.IntervalSeconds, [int][Math]::Ceiling($script:targets.Count * $Config.GapMs / 1000.0))
    $clock = $Now.ToString('HH:mm:ss')
    $right = "한 바퀴 ${cycle}s   $clock"
    if ($width - $used - (Get-CellWidth $right) -lt 2) { $right = $clock }
    $lines.Add((Join-Line $seg $right $width $Live))

    $layout = Get-Layout $width
    $rows = @(Get-View)
    if (-not $Live) {
        $lines.Add((Get-HeadLine $layout $false))
        foreach ($t in $rows) { $lines.Add((Get-RowText $t $layout $Now $false)) }
        return $lines
    }

    # 아래에 붙일 줄: 최근 변화 · 알림. 창이 낮으면 최근 변화는 뺀다
    $bottom = [System.Collections.Generic.List[string]]::new()
    $eventCount = if ($v.Events -and -not $v.Help) { [Math]::Min($Config.EventLines, $script:recent.Count) } else { 0 }
    if ($eventCount -gt 0 -and $Height - 3 - $eventCount - 1 -ge 4) {
        $bottom.Add((Join-Segment @(, @(' 최근 변화', $s.Head)) $width $true))
        for ($i = 0; $i -lt $eventCount; $i++) { $bottom.Add((Get-EventLine $script:recent[$i] $width)) }
    }
    $notice = Get-Notice $Now
    if ($notice) { $bottom.Add((Join-Segment @(, @(" $notice", $s.Warn)) $width $true)) }
    $room = [Math]::Max(1, $Height - 3 - $bottom.Count)
    $v.Page = $room
    $v.Top = [Math]::Max(0, [Math]::Min($v.Top, $rows.Count - $room))

    $seg = [System.Collections.Generic.List[object[]]]::new()
    if ($v.Typing) { $seg.Add(@(" 찾기: $($v.Find)", $s.Strong)) }
    else {
        $default = $false
        foreach ($c in $script:columns) { if ($c.Def.Name -eq $v.Sort) { $default = $c.Def.Desc } }
        $seg.Add(@(" 정렬 $($v.Sort)$(if ($v.Desc -ne $default) { ' 거꾸로' })   보기 $($script:filters[$v.Filter].Name)", ''))
        if ($v.Find) { $seg.Add(@("   찾기 $($v.Find)", $s.Strong)) }
    }
    $position = if ($rows.Count) { "$($v.Top + 1)-$([Math]::Min($rows.Count, $v.Top + $room))/$($rows.Count)" } else { '0' }
    if ($rows.Count -ne $script:targets.Count) { $position += " (전체 $($script:targets.Count))" }
    if ($layout.FlexFrom -gt 1 -or $layout.More) {
        $range = if ($layout.FlexTo -ge $layout.FlexFrom) { "$($layout.FlexFrom)-$($layout.FlexTo)" } else { '0' }
        $position += "   열 $range/$($layout.FlexCount)"
    }
    $lines.Add((Join-Line $seg "$position   ? 도움말" $width $true))

    if ($v.Help) { foreach ($h in Get-HelpLine) { $lines.Add((Join-Segment @(, @($h, '')) $width $false)) } }
    else {
        $lines.Add((Get-HeadLine $layout $true))
        if (-not $rows.Count) { $lines.Add((Join-Segment @(, @(' 맞는 대상 없음', '')) $width $false)) }
        $script:frameSerial++
        for ($i = $v.Top; $i -lt [Math]::Min($rows.Count, $v.Top + $room); $i++) { $rows[$i].Seen = $script:frameSerial; $lines.Add((Get-RowText $rows[$i] $layout $Now $true)) }
    }
    # 아래 줄들은 창 바닥에 붙인다. 창 높이를 넘겨 그리면 화면이 밀려 올라가므로 넘는 줄은 버린다
    while ($lines.Count -lt $Height - $bottom.Count) { $lines.Add('') }
    if ($lines.Count -gt $Height - $bottom.Count) { $lines.RemoveRange($Height - $bottom.Count, $lines.Count - ($Height - $bottom.Count)) }
    $lines.AddRange($bottom)
    $lines
}

# 화면에 쓰는 일은 다른 스레드에 맡긴다. 콘솔 창을 마우스로 끌어 선택하고 있으면 콘솔에 쓰는 호출이 선택을 풀 때까지 멈추는데,
# 그동안에도 확인 · 기록은 계속하려는 것이다. 스크립트 블록이 아니라 .NET 메서드(Console.Out.Write)를 바로 건다
$script:screenWrite = [Action[object]][Delegate]::CreateDelegate([Action[object]], [Console]::Out, 'Write')
$script:screenTask = $null
function Write-Screen([string]$Text) { $script:screenTask = [System.Threading.Tasks.Task]::Factory.StartNew($script:screenWrite, [object]$Text) }

# 앞서 맡긴 쓰기가 아직 안 끝났는지 (끝나기 전에는 다음 장을 그리지 않는다)
function Test-ScreenBusy { $null -ne $script:screenTask -and -not $script:screenTask.IsCompleted }

# 화면을 그린다. 지난번과 달라진 줄만 다시 써서 깜박임과 CPU를 줄인다.
# 창 크기가 바뀌면 지우고 전체를 다시 쓰고, $script:repaint면 지우지 않고 모든 줄을 다시 쓴다 (어긋난 화면을 바로잡는다)
function Show-Frame([datetime]$Now) {
    $size = Get-ConsoleSize
    $sizeKey = "$($size.Width)x$($size.Height)"
    if ($sizeKey -ne $script:shownSize) { $script:shown = $null; $script:shownSize = $sizeKey }
    $lines = @(Get-Frame $Now $size.Width $size.Height $true)
    $sb = [System.Text.StringBuilder]::new()
    if ($null -eq $script:shown) { [void]$sb.Append("`e[2J") }
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if (-not $script:repaint -and $null -ne $script:shown -and $i -lt $script:shown.Count -and $script:shown[$i] -ceq $lines[$i]) { continue }
        [void]$sb.Append("`e[$($i + 1);1H").Append($lines[$i]).Append("`e[K")
    }
    $script:repaint = $false
    # 찾을 글자를 치는 동안에는 치는 자리에 커서를 보여 준다 (한글을 조합하는 글자도 그 자리에 보인다)
    if ($script:view.Typing) { [void]$sb.Append("`e[2;$((Get-CellWidth " 찾기: $($script:view.Find)") + 1)H`e[?25h") }
    elseif ($script:cursorOn) { [void]$sb.Append("`e[?25l") }
    $script:cursorOn = $script:view.Typing
    if ($sb.Length) { Write-Screen $sb.ToString() }
    $script:shown = $lines
}

# ---- 키 ---------------------------------------------------------------------------------------

# 한글 입력 상태에서 누른 글쇠 (Q는 'ㅂ', Shift+Q는 'ㅃ'으로 들어온다).
# 한글 상태에서는 다음 글쇠를 눌러야 앞 글자가 넘어와서 한 박자 늦다. 도움말에 영문으로 바꾸라고 적어 둔다
$script:jamo = @{ 'ㅂ' = 'q'; 'ㅃ' = 'q'; 'ㄴ' = 's'; 'ㄱ' = 'r'; 'ㄲ' = 'r'; 'ㄹ' = 'f'; 'ㄷ' = 'e'; 'ㄸ' = 'e'; 'ㅗ' = 'h' }

# 키 하나를 처리한다. 끝내는 키면 $true를 돌려준다
function Invoke-Key([ConsoleKeyInfo]$Key) {
    $v = $script:view
    if ($v.Typing) {
        # 찾을 글자를 치는 중: 치는 대로 걸러 보여 준다
        switch ($Key.Key) {
            'Enter' { $v.Typing = $false }
            'Escape' { $v.Typing = $false; $v.Find = '' }
            'Backspace' { if ($v.Find.Length) { $v.Find = $v.Find.Substring(0, $v.Find.Length - 1) } else { $v.Typing = $false } }
            default { if (-not [char]::IsControl($Key.KeyChar)) { $v.Find += $Key.KeyChar } }
        }
        $v.Top = 0
        return $false
    }
    if ($v.Help) { $v.Help = $false; return $false }
    switch ($Key.Key) {
        'UpArrow' { $v.Top -= 1 }
        'DownArrow' { $v.Top += 1 }
        'PageUp' { $v.Top -= $v.Page }
        'PageDown' { $v.Top += $v.Page }
        'Spacebar' { $v.Top += $v.Page }
        'Home' { $v.Top = 0 }
        'End' { $v.Top = 1000000000 }
        'LeftArrow' { if ($v.ColStart -gt 0) { $v.ColStart-- } }
        'RightArrow' { if ($null -ne $script:layout -and $script:layout.More) { $v.ColStart++ } }
        'Escape' { $v.Find = ''; $v.Top = 0 }
        default {
            $ch = [string]$Key.KeyChar
            if ($script:jamo.ContainsKey($ch)) { $ch = $script:jamo[$ch] }
            switch -CaseSensitive ($ch) {
                'q' { return $true }
                'Q' { return $true }
                's' { Step-Sort 1 }
                'S' { Step-Sort -1 }
                { $_ -in 'r', 'R' } { $v.Desc = -not $v.Desc; $v.Top = 0 }
                { $_ -in 'f', 'F' } { $v.Filter = ($v.Filter + 1) % $script:filters.Count; $v.Top = 0 }
                '/' { $v.Typing = $true }
                { $_ -in 'e', 'E' } { $v.Events = -not $v.Events }
                { $_ -in '?', 'h', 'H' } { $v.Help = $true }
            }
        }
    }
    if ($v.Top -lt 0) { $v.Top = 0 }
    $false
}

# ---- 실행 -------------------------------------------------------------------------------------

# 오래 멈춰 있다가 다시 돌 때: 멈추기 전에 보낸 확인($Flying)의 결과를 버리고, 놓친 횟수를 처음부터 센다.
# 멈춰 있었다는 것은 화면 알림과 변화 기록에 남긴다
function Clear-AfterStall($Flying, [TimeSpan]$Gap) {
    foreach ($t in $Flying) { [void](Read-ProbeResult $t ($null -ne $t.Task -and $t.Task.IsCompleted)) }
    $Flying.Clear()
    foreach ($t in $script:targets) { if ($t.Status -ne 'DOWN') { $t.Misses = 0 } }
    $span = Format-Span $Gap
    Add-NoteRow (Get-Date) '멈춤' $span '감시가 멈춰 있었음 (절전 등). 그동안은 확인하지 못함'
    Set-Notice "감시가 $span 멈춰 있었음 (절전 등). 그동안은 확인하지 못함" 60
    $script:version.State++; $script:repaint = $true
}

# 끝낼 때 화면에 남기는 요약: 끊김 · 손실이 있던 대상만 보여 준다 (전체는 요약 파일에 있다)
function Write-Summary([datetime]$Start, [datetime]$End, [int]$Round) {
    Write-Host ('Multi Ping 끝: {0:yyyy-MM-dd HH:mm:ss} ~ {1:HH:mm:ss} ({2}), {3}바퀴, 대상 {4}개' -f $Start, $End, (Format-Span ($End - $Start)), $Round, $script:targets.Count)
    $bad = @(Get-RecordTarget | Where-Object { $_.Total.Outages -or $_.Total.Sent -gt $_.Total.Received })
    if ($bad.Count) {
        Write-Host "끊김 · 손실이 있던 대상 $($bad.Count)개"
        $bad | Select-Object -First 30 | ForEach-Object {
            $row = [ordered]@{ IP = $_.Address }
            foreach ($n in $script:logColumns) { $row[$n] = [string]$_.Fields[$n] }
            $row['상태'] = Get-StatusText $_.Status
            $row['손실률(%)'] = '{0:0.0}' -f (100.0 * ($_.Total.Sent - $_.Total.Received) / $_.Total.Sent)
            $row['끊김 횟수'] = $_.Total.Outages
            $row['끊김 시간'] = Format-Span ([TimeSpan]::FromSeconds((Get-DownSecond $_.Total $_ $End)))
            [pscustomobject]$row
        } | Format-Table -AutoSize | Out-Host
        if ($bad.Count -gt 30) { Write-Host "그 밖에 $($bad.Count - 30)개는 요약 파일에 있습니다." }
    } else { Write-Host '끊김 · 손실 없음' }
    foreach ($r in $script:records) {
        if ($r.Lines.Count) { Write-Host "$($r.Name): 쓰지 못했습니다 ($($r.Path))" }
        elseif ($r.Written) { Write-Host "$($r.Name): $($r.Path)" }
    }
}

# 인자 없이 대화형 창에서 시작했을 때: 명령어 인자만 간단히 묻고 Enter면 기본값을 쓴다
function Read-LaunchOption([hashtable]$Cfg, [int]$DefaultRounds, [scriptblock]$Ask = { param($p) Read-Host $p }) {
    $leaf = if ($Cfg.HostFile) { Split-Path -Leaf $Cfg.HostFile } else { 'ping-hosts.txt' }
    Write-Host 'Multi Ping 실행 설정 (그냥 Enter = 기본값)'
    $pickedHost = $null
    $rawHost = & $Ask "  대상 목록 파일 [$leaf] (끌어 놓기 가능)"
    if ($null -ne $rawHost) {
        $trimmed = ([string]$rawHost).Trim().Trim('"', "'")
        if ($trimmed) { $pickedHost = $trimmed }
    }
    $pickedInterval = [Math]::Max(1, [int]$Cfg.IntervalSeconds)
    while ($true) {
        $rawInt = & $Ask "  한 바퀴 간격 초 [$pickedInterval] (1~3600)"
        if ($null -eq $rawInt -or -not ([string]$rawInt).Trim()) { break }
        $v = 0
        if ([int]::TryParse(([string]$rawInt).Trim(), [ref]$v) -and $v -ge 1 -and $v -le 3600) {
            $pickedInterval = $v; break
        }
        Write-Host '  1~3600 사이의 숫자를 입력하세요.'
    }
    $pickedRounds = [Math]::Max(0, $DefaultRounds)
    while ($true) {
        $rHint = if ($pickedRounds -eq 0) { '0 = 끝낼 때까지' } else { "$pickedRounds" }
        $rawRounds = & $Ask "  확인 횟수 [$rHint]"
        if ($null -eq $rawRounds -or -not ([string]$rawRounds).Trim()) { break }
        $v = 0
        if ([int]::TryParse(([string]$rawRounds).Trim(), [ref]$v) -and $v -ge 0 -and $v -le 1000000) {
            $pickedRounds = $v; break
        }
        Write-Host '  0~1000000 사이의 숫자를 입력하세요.'
    }
    @{ HostFile = $pickedHost; IntervalSeconds = $pickedInterval; Rounds = $pickedRounds }
}

function Invoke-MultiPing {
    param([switch]$AskOptions)
    $live = -not [Console]::IsOutputRedirected
    $canKey = -not [Console]::IsInputRedirected
    $runRounds = $Rounds
    if ($AskOptions -and $live -and $canKey) {
        $picked = Read-LaunchOption $Config $runRounds
        if ($picked.HostFile) {
            $resolvedPick = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($picked.HostFile)
            if (-not (Test-Path -LiteralPath $resolvedPick -PathType Leaf) -and -not [System.IO.Path]::IsPathRooted($picked.HostFile)) {
                $nearScript = Join-Path $PSScriptRoot $picked.HostFile
                if (Test-Path -LiteralPath $nearScript -PathType Leaf) { $resolvedPick = $nearScript }
            }
            $Config.HostFile = $resolvedPick
        }
        $Config.IntervalSeconds = $picked.IntervalSeconds
        $runRounds = $picked.Rounds
    }
    if ($HostFile) { $Config.HostFile = $HostFile }
    if ($IntervalSeconds) { $Config.IntervalSeconds = $IntervalSeconds }
    # 경로는 지금 폴더 기준의 전체 경로로 바꿔 둔다 (.NET은 PowerShell의 지금 폴더를 모른다). 말이 안 되는 숫자는 쓸 수 있는 값으로 맞춘다
    $Config.HostFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config.HostFile)
    $Config.LogFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Config.LogFolder)
    $Config.IntervalSeconds = [Math]::Max(1, [int]$Config.IntervalSeconds); $Config.GapMs = [Math]::Max(0, [int]$Config.GapMs)
    $Config.TimeoutMs = [Math]::Max(100, [int]$Config.TimeoutMs); $Config.TcpTimeoutMs = [Math]::Max($Config.TimeoutMs, [int]$Config.TcpTimeoutMs)
    $Config.DownAfter = [Math]::Max(1, [int]$Config.DownAfter)
    Reset-State

    # 목록: 파일이 있으면 파일. 없으면 창에 붙여 넣게 하고(사람이 보고 있는 창일 때만), 아무것도 안 넣으면 설정 블록의 Hosts
    $pasted = @()
    if (Test-Path -LiteralPath $Config.HostFile -PathType Leaf) {
        $script:listFile = (Resolve-Path -LiteralPath $Config.HostFile).ProviderPath
        $script:listStamp = Get-FileStamp $script:listFile
        $lines = (Read-ListText $script:listFile) -split '\r?\n'
        $script:run.Source = "$($script:listFile) (저장하면 다시 읽음)"
    } else {
        if ($live -and $canKey) { $pasted = @(Read-PastedLine) }
        $lines = if ($pasted.Count) { $pasted } else { $Config.Hosts }
        $script:run.Source = if ($pasted.Count) { '붙여 넣은 목록' } else { '설정 블록의 Hosts' }
    }
    $list = ConvertTo-TargetList $lines
    if ($list.Errors.Count) { throw ($list.Errors -join "`n") }
    if (-not $list.Rows.Count) { throw "확인할 대상이 없습니다. 목록 파일($($Config.HostFile))에 대상을 적거나 설정 블록의 Hosts를 채우세요." }
    # 붙여 넣은 목록은 사용자가 S를 고를 때만 파일로 남긴다 (다음 실행부터는 그 파일을 읽는다)
    if ($pasted.Count) {
        $leaf = Split-Path -Leaf $Config.HostFile
        $answer = Read-Host "$($list.Rows.Count)개 읽음. ${leaf}로 저장하고 시작하려면 S, 그냥 시작하려면 Enter"
        if ($answer -match '^\s*[sSㄴ]') {
            try {
                [System.IO.File]::WriteAllLines($Config.HostFile, [string[]]$pasted, [System.Text.UTF8Encoding]::new($false))
                $script:listFile = (Resolve-Path -LiteralPath $Config.HostFile).ProviderPath
                $script:listStamp = Get-FileStamp $script:listFile
                $script:run.Source = "$($script:listFile) (저장하면 다시 읽음)"
            } catch { Write-Host "저장하지 못했습니다: $($_.Exception.Message)"; Start-Sleep -Seconds 2 }
        }
    }

    $start = Get-Date
    $script:run.Start = $start
    [void](Set-TargetList $list $start)
    if ($Config.Sort -in $script:sortNames) { Set-Sort $Config.Sort }
    $script:logColumns = if (@($Config.LogColumns).Count) { @($Config.LogColumns) } elseif ($script:fileColumns.Count) { @($script:fileColumns[0]) } else { @() }
    Initialize-Record $start

    $clock = [System.Diagnostics.Stopwatch]::StartNew()            # 도는 동안의 시간은 이 시계 하나로 잰다 (ms)
    $flying = [System.Collections.Generic.List[object]]::new()     # 보내고 결과를 기다리는 대상
    $round = 1; $next = 0; $roundAt = [long]0; $printed = 0
    $sentAt = [long]-1000000; $drawAt = [long]-1000000; $choreAt = [long]0; $paintAt = [long]0
    $quit = $false; $dirty = $true
    $wallAt = [datetime]::UtcNow
    try {
        if ($live) { Write-Screen "`e[?1049h`e[?25l" }   # 따로 쓰는 화면으로 바꾸고 커서를 숨긴다
        while ($true) {
            $ms = $clock.ElapsedMilliseconds
            $script:run.Round = $round

            # 0) PC가 절전에 들어갔다 깨는 것처럼 오래 멈춰 있었으면, 멈추기 전에 보낸 확인의 결과는 믿을 수 없다.
            #    버리고 놓친 횟수를 처음부터 센다 (잠든 시간이 통째로 끊김으로 적히지 않게). 멈춰 있었다는 것은 화면과 기록에 남긴다
            $wall = [datetime]::UtcNow
            if (($wall - $wallAt).TotalSeconds -gt 10) { Clear-AfterStall $flying ($wall - $wallAt); $dirty = $true }
            $wallAt = $wall

            # 1) 차례가 된 대상에 보낸다. 한꺼번에 쏘지 않고 GapMs 간격으로 하나씩 보낸다
            while (-not $quit -and $next -lt $script:targets.Count -and ($ms - $sentAt) -ge $Config.GapMs) {
                $t = $script:targets[$next]; $next++
                if ($t.Busy) { continue }
                Start-Probe $t; $flying.Add($t); $sentAt = $ms
            }

            # 2) 답이 왔거나 기다리는 시간이 지난 것을 거둔다
            for ($i = $flying.Count - 1; $i -ge 0; $i--) {
                $t = $flying[$i]
                $done = $t.Task.IsCompleted
                $limit = if ($t.Port) { $Config.TcpTimeoutMs } else { $Config.TimeoutMs + 200 }
                if (-not $done -and $t.Watch.ElapsedMilliseconds -lt $limit) { continue }
                $flying.RemoveAt($i)
                $result = Read-ProbeResult $t $done
                if ($t.Removed) { continue }
                $state = $script:version.State
                Update-TargetState $t $result $t.At
                # 화면에 보이는 줄이거나, 상태가 바뀌었거나, 확인할 때마다 순서가 바뀌는 정렬 · 보기일 때만 다시 그린다
                if ($t.Seen -eq $script:frameSerial -or $state -ne $script:version.State -or $script:viewLevel -ge 2) { $dirty = $true }
            }

            # 3) 한 바퀴를 다 돌았으면 간격이 될 때까지 쉬었다가 다음 바퀴를 돈다
            if ($next -ge $script:targets.Count) {
                $last = $quit -or ($runRounds -and $round -ge $runRounds)
                if (-not $flying.Count) {
                    if (-not $live -and $printed -lt $round) {
                        # 화면이 아니면(파일로 돌린 출력) 한 바퀴마다 표를 한 장씩 이어서 적는다
                        $printed = $round
                        $size = Get-ConsoleSize
                        [Console]::Out.Write((@(Get-Frame (Get-Date) $size.Width 0 $false) -join [Environment]::NewLine) + [Environment]::NewLine + [Environment]::NewLine)
                    }
                    if ($last) { break }
                }
                # 앞 바퀴에서 보낸 것의 결과를 다 거둔 뒤에 다음 바퀴를 돈다 (간격이 짧아도 응답 없는 대상을 건너뛰지 않게)
                if (-not $last -and -not $flying.Count -and ($ms - $roundAt) -ge $Config.IntervalSeconds * 1000) { $round++; $next = 0; $roundAt = $ms }
            } elseif ($quit -and -not $flying.Count) { break }

            # 4) 키
            while ($canKey) {
                try { if (-not [Console]::KeyAvailable) { break }; $key = [Console]::ReadKey($true) } catch { $canKey = $false; break }
                if (Invoke-Key $key) { $quit = $true }
                $dirty = $true; $drawAt = -1000000
            }

            # 5) 1초마다: 목록 파일이 바뀌었으면 다시 읽고, 때가 된 기록(요약 · 통계)을 만든다. 밀린 기록은 바로바로 쓴다
            if ($ms - $choreAt -ge 1000) {
                $choreAt = $ms
                $now = Get-Date
                if (Update-FromFile $now) { $dirty = $true; $next = [Math]::Min($next, $script:targets.Count) }
                Invoke-Record $now $false
            }
            foreach ($r in $script:records) { if ($r.Lines.Count) { Write-Record $ms $false; break } }

            # 6) 화면: 바뀐 것이 있으면 0.4초에 한 번, 없어도 시계가 가게 1초에 한 번. 30초마다는 모든 줄을 다시 써서 어긋난 화면을 바로잡는다.
            #    앞서 맡긴 쓰기가 안 끝났으면(창을 마우스로 선택하는 중) 그리지 않고 확인 · 기록만 계속한다
            if ($ms - $paintAt -ge 30000) { $paintAt = $ms; $script:repaint = $true }
            if ($live -and (($dirty -and $ms - $drawAt -ge 400) -or $ms - $drawAt -ge 1000) -and -not (Test-ScreenBusy)) { Show-Frame (Get-Date); $dirty = $false; $drawAt = $ms }
            # 1초에 50번쯤 도는 곳이라 가볍게 쉰다 (Start-Sleep보다 부르는 값이 싸다)
            [System.Threading.Thread]::Sleep(20)
        }
    } finally {
        if ($live) {
            # 맡겨 둔 쓰기가 끝나기를 잠깐 기다렸다가, 원래 화면으로 돌아가고 커서를 다시 보인다 (이것은 순서가 바뀌지 않게 바로 쓴다)
            if ($null -ne $script:screenTask) { try { [void]$script:screenTask.Wait(3000) } catch { } }
            [Console]::Write("`e[?25h`e[?1049l")
        }
        # 마지막 요약 · 통계 구간까지 적고 끝낸다
        $end = Get-Date
        Invoke-Record $end $true
        Write-Record 0 $true
        Write-Summary $start $end $round
    }
}

Reset-State

# 점검 스크립트에서 함수만 불러올 때(. .\Watch-MultiPing.ps1)는 실행하지 않는다.
if ($MyInvocation.InvocationName -ne '.') {
    Invoke-MultiPing -AskOptions:($PSBoundParameters.Count -eq 0 -and -not $NoPrompt)
}
