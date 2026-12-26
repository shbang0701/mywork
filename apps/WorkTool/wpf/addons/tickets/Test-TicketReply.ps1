<#
.SYNOPSIS
    응답 폼의 새 규격(작업, 메일 머리, 비워도 되는 값, 사람 값, 서식)과 값 공급자 불러오기를 임시 데이터로 검사한다. 화면은 없다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 앞 판의 폼은 앞 판의 변환을 그대로 옮긴 함수(ConvertTo-OldReply)와 글자까지 견준다.
    값 공급자는 가짜 탭으로 등록한다. 이름, 경로, 계정은 모두 가짜다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/tickets/Test-TicketReply.ps1
#>
#Requires -Version 7.6
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot TicketContacts.psm1), (Join-Path $PSScriptRoot TicketData.psm1) -DisableNameChecking -Force

$at = '2026-12-20T09:00:00+09:00'
$style = Get-WtMailStyle
function Confirm-Change($Result) { if (!$Result.Success) { throw "$($Result.Reason) $($Result.Detail)" }; $Result.Value }
function Invoke-ReplyCase([string]$CaseName, [scriptblock]$Check) {
    $test = New-WtTestData 'reply'
    try {
        $data = Open-WtTicketData
        . $Check
        Wait-WtTestWrites
        if (@(Get-WtDataUnsaved).Count) { throw '보류된 쓰기가 있습니다.' }
    } catch { throw "$CaseName (줄 $($_.InvocationInfo.ScriptLineNumber)) $($_.Exception.Message)" }
    finally { Wait-WtTestWrites; Remove-WtTestData $test }
}
function Get-ReplyRow($Reply, [string]$Key) { $Reply.Rows | Where-Object { $_.Key -ceq $Key } }
# 본문 한 줄의 안쪽 HTML
function Get-InlineHtml([string]$Line, [hashtable]$Values = @{}) { (ConvertTo-WtTicketReply $Line $Values).Html -replace '\A<p style="[^"]*">|</p>\z' }

# 앞 판(2026-12-24)의 변환을 그대로 옮긴 것. 고치지 않는다
$oldPattern = [regex]::new('\{\{|\}\}|\{([^{}\r\n]{1,30})\}')
function Get-OldVariables([string]$Body) {
    $seen = @{}
    foreach ($match in $oldPattern.Matches($Body)) { $name = $match.Groups[1].Value.Trim(); if ($name -and !$seen.ContainsKey($name)) { $seen[$name] = $true; $name } }
}
function Expand-OldLine([string]$Line, $Values) {
    $oldPattern.Replace($Line, [Text.RegularExpressions.MatchEvaluator] {
            param($m)
            if ($m.Value -eq '{{') { return '{' }
            if ($m.Value -eq '}}') { return '}' }
            $key = $m.Groups[1].Value.Trim()
            if (!$key) { return $m.Value }
            [string]$Values[$key]
        })
}
function ConvertTo-OldReply([string]$Body, [hashtable]$Values = @{}, [string[]]$Blank = @()) {
    $missing = @(foreach ($key in (Get-OldVariables $Body)) { if ($key -notin $Blank -and !([string]$Values[$key]).Trim()) { $key } })
    $html = [Text.StringBuilder]::new(); $text = [Collections.Generic.List[string]]::new()
    $subject = ''; $block = ''; $index = 0
    $lines = $Body -split '\r?\n'
    if ($lines[0] -match '^제목:\s*(.*)$') { $subject = Expand-OldLine $Matches[1] $Values; $index = 1; if ($lines[1] -eq '') { $index++ } }
    for (; $index -lt $lines.Count; $index++) {
        $line = $lines[$index]
        $kind = if ($line -match '^\|.*\|$') { 'table' } elseif ($line -match '^\d+\. ') { 'ol' } else { '' }
        if ($kind -ne $block) {
            if ($block) { [void]$html.Append("</$block>") }
            if ($kind -eq 'table') { [void]$html.Append(('<table style="{0}" cellspacing="0" cellpadding="0">' -f $style.Table)) }
            if ($kind -eq 'ol') { [void]$html.Append(('<ol style="{0}">' -f $style.List)) }
            $block = $kind
        }
        if ($kind -eq 'table') {
            [void]$html.Append('<tr>'); $css = $style.Cell + $style.First
            $cells = foreach ($cell in $line.Substring(1, $line.Length - 2).Split('|')) {
                $value = Expand-OldLine $cell.Trim() $Values
                [void]$html.Append(('<td style="{0}">{1}</td>' -f $css, ([Net.WebUtility]::HtmlEncode($value) -replace '\r?\n', '<br>')))
                $css = $style.Cell; $value -replace '\r?\n', ' / '
            }
            [void]$html.Append('</tr>'); $text.Add(($cells -join ': '))
        } else {
            $value = Expand-OldLine $line $Values
            $text.Add(($value -replace '\r?\n', "`r`n")); $tag = $kind ? 'li' : 'p'
            if ($kind) { $value = $value -replace '^\d+\. ', '' }
            $escaped = [Net.WebUtility]::HtmlEncode($value) -replace '\r?\n', '<br>'
            [void]$html.Append(('<{0} style="{1}">{2}</{0}>' -f $tag, $style.Paragraph, ($escaped ? $escaped : '&nbsp;')))
        }
    }
    if ($block) { [void]$html.Append("</$block>") }
    @{ Missing = $missing; Subject = $subject; Text = ($text -join "`r`n"); Html = $html.ToString() }
}

# 설계의 예시 폼
$form = @'
작업: ADUC 읽기/쓰기
{읽기/쓰기 대상?}
작업: ADUC 읽기
{읽기 대상?}
작업: PowerShell
Add-ADGroupMember '{읽기/쓰기 그룹}' -Members {읽기/쓰기 대상.계정?}
Add-ADGroupMember '{읽기 그룹}' -Members {읽기 대상.계정?}
---
수신: {요청자}; {읽기/쓰기 대상?}; {읽기 대상?}
참조: {결재선}; {관리자}
제목: [처리 완료] {공유폴더} 접근 권한 안내
첨부: \\NAS-01\IT_Manual\공유폴더 접속 매뉴얼.pdf

안녕하세요, {요청자}님.

| 경로 | **{경로}** |
| 읽기/쓰기 | {읽기/쓰기 대상?} |
| 읽기 | {읽기 대상?} |

1. **PC에서 로그오프한 뒤 다시 로그인해야 적용됩니다.**
2. !!열리지 않으면 첨부한 매뉴얼을 먼저 확인해 주세요.!!
'@ -replace "`r`n", "`n"
$filled = @{ '요청자' = '홍길동 gdhong@corp.example'; '읽기/쓰기 대상' = "이영희 <yhlee@corp.example>; 홍길동 GDHong@corp.example"; '결재선' = '박영희 yhpark@corp.example'; '관리자' = '이영희 yhlee@corp.example'
    '공유폴더' = 'Sales_Share'; '경로' = '\\NAS-01\Sales Share'; '읽기/쓰기 그룹' = 'SG_Sales_W' }

# ---- 앞 판의 폼 ---------------------------------------------------------------------------------
Invoke-ReplyCase '앞 판의 폼' {
    $bodies = @(Get-WtTicketReplies $data | ForEach-Object body) + @(
        '', "`n", '제목:', '제목: {번호}', "제목: {번호}`n본문", "제목: {번호}`n`n`n두 줄 뒤", "본문만`n제목: 가운데 제목은 글이다`n", "제목: 하나`n제목: 둘째는 본문", " 제목: 앞에 빈칸", "`n제목: 첫 줄이 빔",
        "{{원문}} {요청자}님 { 요청자 } {대상}", "| 대상 | {대상} |`n|한칸|`n||`n| a | b | c |`n1. {내용}`n2. {선택}`n글`n3. 다시`n`n| 표 | 끝 |", "---`n구분선은 글이다`n---", "1.번호 아님`n12. 번호`n| 표 아님", "{} {  } }{ {열림 {요청자} 닫힘}",
        "별 하나* 느낌표! 역슬래시 \ C:\Temp <b>굵게</b> & `"따옴표`" ⓐ é", ('{' + ('가' * 31) + '} {' + ('나' * 30) + '}'), "끝에 줄바꿈`r`n윈도 줄바꿈`r`n| 표 | {내용} |`r`n")
    $values = @{ '요청자' = '홍길동'; '대상' = 'SRV-01|<나>&"a"'; '내용' = "첫 줄`n둘째 줄"; '번호' = '000001'; '제목' = "제목 `$1 \\ {대상}"; ('나' * 30) = '서른 자' }
    $different = @(foreach ($body in $bodies) {
            foreach ($given in @{}, $values) {
                $old = ConvertTo-OldReply $body $given '선택'; $new = ConvertTo-WtTicketReply $body $given '선택'
                foreach ($key in 'Subject', 'Text', 'Html') { if ($old[$key] -cne $new[$key]) { "[$($body -replace '\r?\n', '⏎')] $key`n  앞 $($old[$key])`n  뒤 $($new[$key])" } }
                if (($old.Missing -join ',') -cne ($new.Missing -join ',') -or $new.Ready -ne !$old.Missing.Count) { "[$body] 빈 값 $($old.Missing -join ',') / $($new.Missing -join ',')" }
                if ((@(Get-OldVariables $body) -join ',') -cne (@(Get-WtTicketReplyVariables $body) -join ',')) { "[$body] 이름" }
            }
        })
    Assert-WtTest "제목부터이거나 바로 본문인 폼 $($bodies.Count)개는 메일 제목, 본문 글, HTML, 빈 값이 앞 판과 글자까지 같다" (!$different.Count) ($different -join "`n")
    $old = ConvertTo-WtTicketReply "제목: {번호}`n`n본문" $values
    Assert-WtTest '앞 판의 폼에는 작업, 수신, 참조, 첨부 줄이 없다' (!$old.Extended -and $old.Rows.Count -eq 1 -and $old.Rows[0].Kind -ceq 'subject' -and !$old.Errors.Count)
}

# ---- 새 규격 -----------------------------------------------------------------------------------
Invoke-ReplyCase '폼 나누기' {
    $doc = Split-WtTicketReplyDocument $form
    Assert-WtTest '작업, 메일 머리, 첨부, 본문을 나눈다' (($doc.Tasks.Name -join '|') -ceq 'ADUC 읽기/쓰기|ADUC 읽기|PowerShell' -and $doc.Tasks[2].Lines.Count -eq 2 -and ($doc.Head.Keys -join ',') -ceq '수신,참조,제목' -and
        $doc.Head['참조'] -ceq '{결재선}; {관리자}' -and $doc.Files.Count -eq 1 -and $doc.Lines[0] -ceq '안녕하세요, {요청자}님.' -and $doc.Extended -and !$doc.Errors.Count)
    Assert-WtTest '값 이름은 폼에 처음 나온 순서이고 ?와 .계정은 이름에 넣지 않는다. 빗금과 공백은 쓸 수 있다' (
        ((Get-WtTicketReplyVariables $form) -join ',') -ceq '읽기/쓰기 대상,읽기 대상,읽기/쓰기 그룹,읽기 그룹,요청자,결재선,관리자,공유폴더,경로' -and (($doc.Optional | Sort-Object) -join ',') -ceq '읽기 대상,읽기/쓰기 대상')
    $many = Split-WtTicketReplyDocument "`n수신: {가}`n수신: {나}`n첨부: \\A\1.pdf`n첨부:`n첨부: \\A\2 b.pdf`n제목: 하나`n본문"
    Assert-WtTest '앞의 빈 줄은 건너뛰고, 수신은 이어 붙이고, 첨부는 여러 줄이고, 빈 줄 없이도 본문이 시작된다' ($many.Head['수신'] -ceq '{가}; {나}' -and ($many.Files -join '|') -ceq '\\A\1.pdf|\\A\2 b.pdf' -and ($many.Lines -join '|') -ceq '본문')
    $forty = '가' * 40
    Assert-WtTest '새 규격의 폼에서는 이름이 40자까지다' ((@(Get-WtTicketReplyVariables "수신: {$forty}`n`n{가$forty}") -join ',') -ceq $forty)
    $wrong = [ordered]@{ "수신: {가`n`n본문" = 1; "참조: a`n`n본문 {가}`n끝 가}" = 4; "참조: a`n`n{가 {나} }" = 0; "작업: a`nGet-ADUser {이름`n---`n본문" = 2; "작업: a`nif (`$x) {`n  1`n}`n---`n본문" = 0; "작업: a`nif (`$x) {`n작업: b`n}`n---`n본문" = '2,4'
        "작업: a`n{{ Name }} `$x | % { `$_ }`n---`n{{본문}}" = 0; "작업: a`n본문" = 1; "제목: a`n`n본문 {가" = 3 }
    $found = @(foreach ($body in $wrong.Keys) { $lines = @((Split-WtTicketReplyDocument $body).Errors.Line) -join ','; if (($lines ? $lines : '0') -cne "$($wrong[$body])") { "[$body] $lines" } })
    Assert-WtTest '짝이 맞지 않는 괄호는 몇 번째 줄인지 알린다. 작업의 PowerShell 괄호는 줄을 넘어 짝을 센다' (!$found.Count -and (Split-WtTicketReplyDocument "수신: {가`n`n본문").Errors[0].Message -ceq '1번째 줄의 { } 짝이 맞지 않습니다.' -and
        (Split-WtTicketReplyDocument "작업: a`n본문").Errors[0].Message -like '작업 아래에 --- 줄이 없습니다.*') ($found -join ' / ')
}

Invoke-ReplyCase '나오는 것' {
    $reply = ConvertTo-WtTicketReply $form $filled
    Assert-WtTest '줄은 위에서부터 작업, 수신, 참조, 제목, 첨부. 줄이 모두 빠진 작업은 없다' (($reply.Rows.Key -join ',') -ceq 'work0,work2,수신,참조,제목,첨부' -and ($reply.Rows.Kind -join ',') -ceq 'work,work,to,cc,subject,files' -and $reply.Rows[1].Label -ceq 'PowerShell')
    Assert-WtTest '작업: 사람은 메일로, .계정은 계정으로. 비워도 되는 값이 빈 줄은 빠진다' ((Get-ReplyRow $reply 'work0').Text -ceq 'yhlee@corp.example; GDHong@corp.example' -and
        (Get-ReplyRow $reply 'work2').Text -ceq "Add-ADGroupMember 'SG_Sales_W' -Members yhlee, GDHong") (Get-ReplyRow $reply 'work2').Text
    $to = Get-ReplyRow $reply '수신'; $cc = Get-ReplyRow $reply '참조'
    Assert-WtTest '수신과 참조: 메일로 겹침을 보고(대소문자 없이), 수신에 있는 사람은 참조에서도 뺀다. 뺀 사람의 이름을 준다' ($to.Text -ceq 'gdhong@corp.example; yhlee@corp.example' -and $to.Count -eq 2 -and ($to.Excluded -join ',') -ceq '홍길동' -and
        $cc.Text -ceq 'yhpark@corp.example' -and $cc.Count -eq 1 -and ($cc.Excluded -join ',') -ceq '이영희') "$($to.Text) / $($cc.Text)"
    Assert-WtTest '제목, 첨부, 본문: 본문에는 이름만 들어가고 빈 값의 표 줄은 빠진다' ($reply.Subject -ceq '[처리 완료] Sales_Share 접근 권한 안내' -and ((Get-ReplyRow $reply '첨부').Files -join '|') -ceq '\\NAS-01\IT_Manual\공유폴더 접속 매뉴얼.pdf' -and
        $reply.Text -ceq "안녕하세요, 홍길동님.`r`n`r`n경로: \\NAS-01\Sales Share`r`n읽기/쓰기: 이영희, 홍길동`r`n`r`n1. PC에서 로그오프한 뒤 다시 로그인해야 적용됩니다.`r`n2. 열리지 않으면 첨부한 매뉴얼을 먼저 확인해 주세요." -and $reply.Ready) $reply.Text
    Assert-WtTest '본문 HTML: 굵은 경로 링크, 굵은 번호, 빨간 번호' ($reply.Html.Contains('<b><a href="file:///\\NAS-01\Sales%20Share" style="color:#0563C1;text-decoration:underline;">\\NAS-01\Sales Share</a></b>') -and
        $reply.Html.Contains("<li style=`"$($style.Paragraph)`"><b>PC에서 로그오프한 뒤 다시 로그인해야 적용됩니다.</b></li>") -and $reply.Html.Contains('<b><span style="color:#C00000;">열리지 않으면 첨부한 매뉴얼을 먼저 확인해 주세요.</span></b>') -and
        ([regex]::Matches($reply.Html, '<tr>')).Count -eq 2 -and $reply.Html -notmatch '<style|class=|\*\*|!!') $reply.Html
    $part = $filled.Clone(); $part.Remove('결재선'); $part.Remove('읽기/쓰기 그룹')
    $reply = ConvertTo-WtTicketReply $form $part
    Assert-WtTest '빈 값은 그 값을 쓰는 줄만 막는다. 빠진 줄에만 쓰는 값은 묻지 않는다' (!$reply.Ready -and ($reply.Missing -join ',') -ceq '읽기/쓰기 그룹,결재선' -and !$reply.Gaps.Count -and ((Get-ReplyRow $reply '참조').Gaps -join ',') -ceq '결재선' -and
        ((Get-ReplyRow $reply 'work2').Gaps -join ',') -ceq '읽기/쓰기 그룹' -and !(Get-ReplyRow $reply 'work0').Gaps.Count -and !(Get-ReplyRow $reply '수신').Gaps.Count) ($reply.Missing -join ',')
    $blank = ConvertTo-WtTicketReply $form $part @('결재선', '읽기/쓰기 그룹')
    Assert-WtTest '비워 두기로 한 값은 빈 글로 들어가고 줄은 남는다' ($blank.Ready -and (Get-ReplyRow $blank '참조').Text -ceq '' -and (Get-ReplyRow $blank '참조').Count -eq 0 -and (Get-ReplyRow $blank 'work2').Text -clike "Add-ADGroupMember '' *")
    $empty = ConvertTo-WtTicketReply $form @{}
    Assert-WtTest '아무 값도 없으면 비워도 되는 값만 쓰는 작업은 모두 빠지고 표에는 경로만 남는다' (!@($empty.Rows | Where-Object Kind -CEQ 'work').Count -and ($empty.Missing -join ',') -ceq '요청자,결재선,관리자,공유폴더,경로' -and ([regex]::Matches($empty.Html, '<tr>')).Count -eq 1)
}

Invoke-ReplyCase '비워도 되는 값' {
    $body = "처음 {가?}`n| 이름 | {가} |`n| 늘 | 있음 |`n1. 하나 {나?}`n2. 둘`n3. 셋 {가}`n4. 넷`n끝"
    $reply = ConvertTo-WtTicketReply $body @{ '나' = '값' }
    Assert-WtTest '한 곳에만 ?를 붙여도 폼 전체에서 비워도 된다. 글, 표, 번호에서 그 값이 든 줄이 빠지고 번호는 이어진다' ($reply.Ready -and $reply.Text -ceq "늘: 있음`r`n1. 하나 값`r`n2. 둘`r`n3. 넷`r`n끝" -and
        ([regex]::Matches($reply.Html, '<ol ')).Count -eq 1 -and ([regex]::Matches($reply.Html, '<li ')).Count -eq 3) $reply.Text
    Assert-WtTest '첫 번호가 빠져도 1부터 센다. 빠진 줄이 없으면 쓴 번호 그대로다' ((ConvertTo-WtTicketReply "1. {가?}`n2. 둘`n3. 셋").Text -ceq "1. 둘`r`n2. 셋" -and (ConvertTo-WtTicketReply "1. 하나`n1. 또 하나`n5. 다섯").Text -ceq "1. 하나`r`n1. 또 하나`r`n5. 다섯")
    Assert-WtTest '표의 줄이 모두 빠지면 표도 없고, 한 줄에 둘이면 하나만 비어도 빠진다' ((ConvertTo-WtTicketReply "| a | {가?} |`n글").Html -notmatch '<table' -and (ConvertTo-WtTicketReply "{가?} {나?}`n글" @{ '가' = '있음' }).Text -ceq '글')
    $cc = Get-ReplyRow (ConvertTo-WtTicketReply "참조: {가?}; {나}`n`n본문" @{ '나' = '이영희 yhlee@corp.example' }) '참조'
    $none = Get-ReplyRow (ConvertTo-WtTicketReply "참조: {가?}`n`n본문") '참조'
    Assert-WtTest '수신과 참조는 그 사람만 빠진다. 아무도 남지 않으면 0명이고 막지 않는다' ($cc.Text -ceq 'yhlee@corp.example' -and $none.Count -eq 0 -and !$none.Gaps.Count)
    $comma = foreach ($given in @{ '가' = '이영희 yhlee@corp.example' }, @{ '나' = '홍길동 gdhong@corp.example' }, @{}, @{ '가' = '이영희 yhlee@corp.example'; '나' = '홍길동 gdhong@corp.example' }) { $row = Get-ReplyRow (ConvertTo-WtTicketReply "수신: {가?}, {나?}`n`n본문" $given) '수신'; "$($row.Text)/$($row.Gaps.Count)" }
    $need = Get-ReplyRow (ConvertTo-WtTicketReply "수신: {가}, {나?}, `"Kim, CS`" <cskim@corp.example>; {다}`n`n본문" @{ '다' = '박영희 yhpark@corp.example' }) '수신'
    Assert-WtTest '수신을 쉼표로 적어도 빈 쪽만 빠진다. 따옴표 안의 쉼표는 나누지 않는다' (($comma -join '|') -ceq 'yhlee@corp.example/0|gdhong@corp.example/0|/0|yhlee@corp.example; gdhong@corp.example/0' -and
        $need.Text -ceq 'cskim@corp.example; yhpark@corp.example' -and $need.People[0].Name -ceq 'Kim, CS' -and ($need.Gaps -join ',') -ceq '가') "$($comma -join '|') / $($need.Text)"
    $title = '제목: [{구분?}] {공유폴더} 안내{꼬리?}'
    $reply = ConvertTo-WtTicketReply "$title`n`n본문" @{ '꼬리' = ' ' }
    Assert-WtTest '제목은 비워도 되는 값이 비어도 줄이 남고, 같은 줄의 빈 필수 값을 알린다' ($reply.Subject -ceq '[]  안내' -and ($reply.Missing -join ',') -ceq '공유폴더' -and !$reply.Ready -and ((Get-ReplyRow $reply '제목').Gaps -join ',') -ceq '공유폴더') "[$($reply.Subject)] $($reply.Missing -join ',')"
    $reply = ConvertTo-WtTicketReply "$title`n`n본문" @{ '공유폴더' = 'Sales_Share' }
    Assert-WtTest '제목에 필수 값이 다 있으면 막지 않는다' ($reply.Subject -ceq '[] Sales_Share 안내' -and $reply.Ready) $reply.Subject
}

Invoke-ReplyCase '사람 값' {
    $form1 = "작업: a`n{누구}`n---`n수신: {누구}`n제목: {누구}`n`n{누구} / {누구.이름} / {누구.메일} / {누구.계정}"
    $wrong = @(foreach ($text in '이영희 yhlee@corp.example; 홍길동 gdhong@corp.example', "이영희 <yhlee@corp.example>`n홍길동 <gdhong@corp.example>", "`"이영희`" <yhlee@corp.example>;`r`n홍길동(gdhong@corp.example);", '이영희 yhlee@corp.example, 홍길동 gdhong@corp.example') {
            $reply = ConvertTo-WtTicketReply $form1 @{ '누구' = $text }
            if ((Get-ReplyRow $reply 'work0').Text -cne 'yhlee@corp.example; gdhong@corp.example' -or (Get-ReplyRow $reply '수신').Text -cne 'yhlee@corp.example; gdhong@corp.example' -or $reply.Subject -cne '이영희, 홍길동' -or
                $reply.Text -cne '이영희, 홍길동 / 이영희, 홍길동 / yhlee@corp.example; gdhong@corp.example / yhlee, gdhong') { "[$text] $($reply.Text)" }
        })
    Assert-WtTest '이름과 메일을 여러 꼴로 읽고, 자리에 따라 이름, 메일, 계정으로 바꾼다' (!$wrong.Count) ($wrong -join ' / ')
    $names = ConvertTo-WtTicketReply $form1 @{ '누구' = '이영희; 홍길동 gdhong@corp.example' }
    Assert-WtTest '메일이 없으면 이름을 쓰고, 계정이 필요한 줄만 누구의 계정을 모르는지 알린다' ((Get-ReplyRow $names '수신').Text -ceq '이영희; gdhong@corp.example' -and !(Get-ReplyRow $names '수신').NoAccount.Count -and
        $names.NoAccount.Count -eq 1 -and $names.NoAccount[0].Name -ceq '누구' -and ($names.NoAccount[0].People -join ',') -ceq '이영희' -and !$names.Ready -and !$names.Missing.Count)
    $plain = ConvertTo-WtTicketReply "수신: {누구}`n`n{누구}님" @{ '누구' = '이영희, 홍길동' }
    Assert-WtTest '이름만 쉼표로 이은 값은 본문에 그대로, 수신에서는 두 사람이다' ($plain.Text -ceq '이영희, 홍길동님' -and (Get-ReplyRow $plain '수신').Text -ceq '이영희; 홍길동')
    $free = @(foreach ($text in '문의: help@corp.example', "1차: 전산실`n담당 홍길동 gdhong@corp.example", 'help@corp.example 또는 내선 1234', '홍길동(영업1팀)') { if ((ConvertTo-WtTicketReply '{글}' @{ '글' = $text }).Text -cne ($text -replace "`n", "`r`n")) { $text } })
    Assert-WtTest '메일 주소가 섞인 안내 글은 사람으로 보지 않고 그대로 넣는다' (!$free.Count) ($free -join ' / ')
    $pair = @(foreach ($text in "'이영희' <yhlee@corp.example>; '홍길동' <gdhong@corp.example>", '이영희 yhlee@corp.example, 홍길동 gdhong@corp.example', "'이영희' yhlee@corp.example, `"홍길동`" <gdhong@corp.example>") {
            $reply = ConvertTo-WtTicketReply $form1 @{ '누구' = $text }; "$($reply.Subject)/$((Get-ReplyRow $reply '수신').Text)/$($reply.Ready)" })
    Assert-WtTest 'Outlook에서 복사한 작은따옴표 이름에서 따옴표를 뗀다' (!@($pair | Where-Object { $_ -cne '이영희, 홍길동/yhlee@corp.example; gdhong@corp.example/True' }).Count) ($pair -join ' | ')
    $one = @(foreach ($text in '홍길동 gdhong@corp.example, 이영희', '홍길동 <gdhong@corp.example>, 이영희', '홍길동(gdhong@corp.example) ,이영희', '"Hong, GD" <gdhong@corp.example>, 이영희', 'Hong, GD <gdhong@corp.example>', "O'Brien ob@corp.example, D'Angelo da@corp.example") {
            $row = Get-ReplyRow (ConvertTo-WtTicketReply $form1 @{ '누구' = $text }) '수신'; "$($row.Count) $($row.Text) $($row.People.Name -join '+')" })
    Assert-WtTest '메일 뒤에 쉼표로 이름만 이어도 두 사람이다. 메일 앞의 쉼표와 따옴표 안의 쉼표는 이름의 일부다' (($one -join '|') -ceq ('2 gdhong@corp.example; 이영희 홍길동+이영희|' * 3 + '2 gdhong@corp.example; 이영희 Hong, GD+이영희|1 gdhong@corp.example Hong, GD|2 ob@corp.example; da@corp.example O''Brien+D''Angelo')) ($one -join '|')
    $look = [ordered]@{ '홍길동 gdhong@corp.example; 이영희(영업1팀)' = '홍길동, 이영희(영업1팀)'; '홍길동 gdhong@corp.example, 이영희 yhlee@corp.example' = '홍길동, 이영희'; '이영희(영업1팀) yhlee@corp.example, 홍길동 <gdhong@corp.example>' = '이영희(영업1팀), 홍길동' }
    $wrong = @(foreach ($text in $look.Keys) { $given = (ConvertTo-WtTicketReply '{글}' @{ '글' = $text }).Text; if ($given -cne $look[$text]) { "[$text] $given" } })
    Assert-WtTest '본문에만 쓰는 값도 부서에 숫자가 있거나 쉼표로 이은 사람 목록이면 이름만 넣는다' (!$wrong.Count) ($wrong -join ' / ')
    $free = @(foreach ($text in '문의는 help@corp.example, 전산실', 'help@corp.example; 담당(내선 1234)', '문의: help@corp.example, 장애: ops@corp.example', 'help@corp.example, 02-123-4567', '홍길동 gdhong@corp.example; 10.0.0.10') { if ((ConvertTo-WtTicketReply '{글}' @{ '글' = $text }).Text -cne $text) { $text } })
    Assert-WtTest '쉼표나 괄호가 있는 안내 글도 메일 주소를 빼지 않고 그대로 넣는다' (!$free.Count) ($free -join ' / ')
    $gap = ConvertTo-WtTicketReply "첨부: {매뉴얼}`n첨부: {누구.계정}`n`n본문" @{ '누구' = '이영희' }
    $row = Get-ReplyRow $gap '첨부'
    Assert-WtTest '첨부에 빈 필수 값이나 모르는 계정만 있어도 첨부 줄이 남고 폼이 다 찼다고 하지 않는다' ($row -and !$row.Files.Count -and ($row.Gaps -join ',') -ceq '매뉴얼' -and $row.NoAccount[0].Name -ceq '누구' -and ($gap.Missing -join ',') -ceq '매뉴얼' -and !$gap.Ready -and
        !(ConvertTo-WtTicketReply "첨부: {누구.계정}`n`n본문" @{ '누구' = '이영희' }).Ready -and !(Get-ReplyRow (ConvertTo-WtTicketReply "첨부: {매뉴얼?}`n`n본문") '첨부'))
    $file = Get-ReplyRow (ConvertTo-WtTicketReply "첨부: <\\NAS-01\{폴더}\매뉴얼 1.pdf>`n첨부: \\NAS-01\{없음?}\b.pdf`n`n본문" @{ '폴더' = 'IT Manual' }) '첨부'
    Assert-WtTest '첨부에도 값을 쓸 수 있고 비워도 되는 값이 빈 첨부는 빠진다' (($file.Files -join '|') -ceq '\\NAS-01\IT Manual\매뉴얼 1.pdf')
}

Invoke-ReplyCase '작업의 PowerShell' {
    $task = { param($text, $values = @{}) (ConvertTo-WtTicketReply "작업: PowerShell`n$text`n---`n본문" $values).Rows[0].Text }
    $script = 'Get-ADGroupMember {그룹} | Where-Object { $_.Enabled } | ForEach-Object {$_.Name}'
    Assert-WtTest '{ $_ }와 {$_}는 값이 아니고 그대로 남는다' ((& $task $script @{ '그룹' = 'SG' }) -ceq $script.Replace('{그룹}', 'SG') -and ((Get-WtTicketReplyVariables "작업: a`n$script`n---`n") -join ',') -ceq '그룹')
    $nested = '$x | % { $_.Members | % { $_ }}'
    Assert-WtTest '겹쳐 닫는 }}는 그대로 두고, {{이름}}은 괄호 글자다' ((& $task $nested) -ceq $nested -and (& $task '% {{Get-Date}}') -ceq '% {Get-Date}' -and (& $task '{{ $a | % { $_ }}}') -ceq '{ $a | % { $_ }}')
    $lines = "foreach (`$u in {대상.계정}) {`n  Set-ADUser `$u -Office '{자리}'`n}"
    Assert-WtTest '여러 줄의 묶음과 빈 줄' ((& $task ($lines + "`n`n") @{ '대상' = 'a a@b.example'; '자리' = "2층`n3층" }) -ceq "foreach (`$u in a) {`r`n  Set-ADUser `$u -Office '2층`r`n3층'`r`n}" -and !(Split-WtTicketReplyDocument "작업: a`n$lines`n---`n").Errors.Count)
}

Invoke-ReplyCase '본문 서식' {
    $red = '<b><span style="color:#C00000;">'
    $link = { param($href, $text) "<a href=`"file:///$href`" style=`"color:#0563C1;text-decoration:underline;`">$text</a>" }
    $cases = [ordered]@{
        '앞 **굵게** 뒤' = '앞 <b>굵게</b> 뒤'; '!!빨강!!' = "${red}빨강</span></b>"; '**가 !!나!! 다**' = "<b>가 </b>${red}나</span></b><b> 다</b>"; '**가 {값} 나**' = '<b>가 {} 나</b>'
        '짝 없는 ** 별' = '짝 없는 ** 별'; '감사합니다!!' = '감사합니다!!'; '**하나** 둘** 셋' = '<b>하나</b> 둘** 셋'; '비밀 **** !!!!' = '비밀 **** !!!!'; '**<b>&** ' = '<b>&lt;b&gt;&amp;</b> '
        '\\NAS-01\Sales_Share 를' = (& $link '\\NAS-01\Sales_Share' '\\NAS-01\Sales_Share') + ' 를'; '여기(\\NAS-01\A).' = '여기(' + (& $link '\\NAS-01\A' '\\NAS-01\A') + ').'
        '<\\NAS-01\공유 폴더>' = (& $link '\\NAS-01\공유%20폴더' '\\NAS-01\공유 폴더'); '**\\NAS-01\{값}\b**' = '<b>' + (& $link '\\NAS-01\{}\b' '\\NAS-01\{}\b') + '</b>'; '<\\NAS-01\50% #1&2>' = (& $link '\\NAS-01\50%25%20%231&amp;2' '\\NAS-01\50% #1&amp;2') }
    $wrong = @(foreach ($line in $cases.Keys) { $html = Get-InlineHtml $line @{ '값' = 'V' }; $want = $cases[$line].Replace('{}', 'V'); if ($html -cne $want) { "[$line]`n  나옴 $html`n  맞음 $want" } })
    Assert-WtTest '굵게, 빨강, 링크와 짝이 없는 표시' (!$wrong.Count) ($wrong -join "`n")
    Assert-WtTest '보통 글에는 표시를 빼고 넣는다. 링크는 경로 글자다' ((ConvertTo-WtTicketReply '**가** !!나!! <\\NAS-01\공유 폴더> {{다}} **').Text -ceq '가 나 \\NAS-01\공유 폴더 {다} **')
    $sneaky = '**굵게** !!빨강!! | <script>alert(1)</script> {요청자} \\A\b <\\A\b c> &'
    $html = Get-InlineHtml '값: {값}' @{ '값' = $sneaky; '요청자' = '안 됨' }
    Assert-WtTest '값 안의 기호, 태그, 괄호는 서식도 값도 되지 않는다' ($html -ceq "값: $([Net.WebUtility]::HtmlEncode($sneaky))" -and (ConvertTo-WtTicketReply '| 값 | {값} |' @{ '값' = $sneaky }).Text -ceq "값: $sneaky" -and
        ([regex]::Matches((ConvertTo-WtTicketReply '| 값 | {값} |' @{ '값' = $sneaky }).Html, '<td ')).Count -eq 2) $html
    Assert-WtTest '값의 별표가 앞뒤 글의 표시와 짝이 되지 않는다' ((Get-InlineHtml '**{값}** 끝' @{ '값' = 'a**b' }) -ceq '<b>a**b</b> 끝')
    Assert-WtTest '값 전체가 경로이면 공백이 있어도 통째로 링크, 다른 글이 섞이면 글자 그대로다' ((Get-InlineHtml '{값}' @{ '값' = '\\NAS-01\Sales Team\하위 폴더' }) -ceq (& $link '\\NAS-01\Sales%20Team\하위%20폴더' '\\NAS-01\Sales Team\하위 폴더') -and
        (Get-InlineHtml '{값}' @{ '값' = '\\NAS-01\Sales Team 참고"' }) -ceq '\\NAS-01\Sales Team 참고&quot;' -and (Get-InlineHtml '{값}' @{ '값' = "\\NAS-01\A`n\\NAS-01\B" }) -ceq '\\NAS-01\A<br>\\NAS-01\B' -and
        (Get-InlineHtml '{값}' @{ '값' = '\\NAS-01\a" onclick="x' }) -notmatch '<a ')
    if (Test-WtTestWpf) {
        $reply = ConvertTo-WtTicketReply $form $filled
        $bytes = (New-WtHtmlClipboardData $reply.Html $reply.Text).GetData('HTML Format').ToArray(); $utf8 = [Text.Encoding]::UTF8; $offset = @{}
        foreach ($match in [regex]::Matches($utf8.GetString($bytes), '(StartHTML|EndHTML|StartFragment|EndFragment):(\d{10})\r\n')) { $offset[$match.Groups[1].Value] = [int]$match.Groups[2].Value }
        Assert-WtTest 'CF_HTML: 서식과 링크가 든 한글 본문의 UTF-8 바이트 위치 넷이 맞는다' ($offset.Count -eq 4 -and $offset.EndHTML -eq $bytes.Length -and $utf8.GetString($bytes, $offset.StartHTML, 6) -ceq '<html>' -and
            $utf8.GetString($bytes, $offset.StartFragment, $offset.EndFragment - $offset.StartFragment) -ceq $reply.Html -and $utf8.GetString($bytes, $offset.EndFragment, 18) -ceq '<!--EndFragment-->' -and
            $offset.EndFragment - $offset.StartFragment -gt $reply.Html.Length)
    }
}

# ---- 티켓의 값과 값 공급자 -----------------------------------------------------------------------
$ledger = @{ s1 = @{ '공유폴더' = 'Sales_Share'; '경로' = '\\NAS-01\Sales_Share'; '관리자' = '고은별 ebko@corp.example'; '도메인' = '' }; s2 = @{ '공유폴더' = 'HR_Share'; '경로' = '\\NAS-01\HR_Share'; '관리자' = ''; '도메인' = '지사' } }
function Register-FakeLedger($ledger) {
    # 공급자의 함수가 이 표를 들고 있게 넘겨받는다. 전체 검사 안에서는 이 파일의 변수가 밖에서 보이지 않는다
    Register-WtAddon -Id 'fake-tab' -Title '가짜 탭' -NewView { }
    Register-WtValueSource -Parent 'fake-tab' -Id 'fake' -Name '가짜 대장' -Item '공유폴더' -Names '공유폴더', '경로', '관리자', '도메인' `
        -Find { param($Text) foreach ($key in 's1', 's2') { if ($ledger[$key]) { @{ Key = $key; Title = $ledger[$key]['공유폴더']; Sub = ''; Group = '' } } } }.GetNewClosure() `
        -Values { param($Key) if ($Key -ceq 'broken') { throw '대장을 읽지 못했습니다.' }; if ($ledger[$Key]) { $ledger[$Key].Clone() } }.GetNewClosure()
}
Invoke-ReplyCase '값이 정해지는 순서' {
    Register-FakeLedger $ledger
    $first = Confirm-Change (Set-WtTicketReply $data add -Name '폼 1' -Body "수신: {요청자}`n`n{공유폴더} {경로} {관리자} {도메인} {제목}")
    $second = Confirm-Change (Set-WtTicketReply $data add -Name '폼 2' -Body '{공유폴더.이름} {경로?} {메모}')
    $other = Confirm-Change (Set-WtTicketReply $data add -Name '폼 3' -Body '{메모} {제목}')
    $ticket = Confirm-Change (New-WtTicket $data @{ title = '권한 요청'; requester = '홍길동' } -At $at)
    $reply = Get-WtTicketReply $data $first.id 1
    Assert-WtTest '고르기 전: 폼에 이름이 있는 공급자만 나오고 값은 비어 있다' ($reply.Sources.Count -eq 1 -and $reply.Sources[0].Name -ceq '가짜 대장' -and $reply.Sources[0].Key -ceq '' -and ($reply.Sources[0].Names -join ',') -ceq '공유폴더,경로,관리자,도메인' -and
        ($reply.Missing -join ',') -ceq '공유폴더,경로,관리자,도메인' -and !(Get-WtTicketReply $data $other.id 1).Sources.Count -and $reply.Origins['제목'] -ceq 'ticket')
    [void](Confirm-Change (Set-WtTicketReplyValues $data $first.id @{ '경로' = '\\직접\쓴 값'; '관리자' = '직접'; '도메인' = '직접 도메인'; '제목' = '직접 제목' } @('공유폴더') 1))
    [void](Confirm-Change (Set-WtTicketReplyValues $data $second.id @{ '공유폴더.이름' = '옛 이름 값'; '메모' = '메모' } @() 1))
    $old = Get-WtTicketReply $data $second.id 1
    Assert-WtTest '앞 판에서 {이름.이름}으로 저장한 값은 지금 이름의 직접 쓴 값으로 읽는다' ($old.Values['공유폴더'] -ceq '옛 이름 값' -and $old.Manual['공유폴더'] -ceq '옛 이름 값' -and $old.Origins['공유폴더'] -ceq 'manual')
    $picked = Confirm-Change (Set-WtTicketReplySource $data fake s1 1)
    $reply = Get-WtTicketReply $data $first.id 1
    Assert-WtTest '고르면 이 티켓의 폼 모두에서 같은 이름의 직접 쓴 값과 비워 둔 표시를 지운다. 대장에서 빈 값과 다른 이름은 그대로다' ($picked.Cleared -eq 3 -and $reply.Values['공유폴더'] -ceq 'Sales_Share' -and $reply.Values['경로'] -ceq '\\NAS-01\Sales_Share' -and
        $reply.Values['도메인'] -ceq '직접 도메인' -and $reply.Values['제목'] -ceq '직접 제목' -and ($reply.Origins['공유폴더'], $reply.Origins['도메인'], $reply.Origins['요청자'] -join ',') -ceq 'source,manual,ticket' -and
        $reply.Sources[0].Title -ceq 'Sales_Share' -and !$reply.Blank.Count -and (Get-WtTicketReply $data $second.id 1).Values['공유폴더'] -ceq 'Sales_Share') "$($picked.Cleared) $($reply.Values | ConvertTo-Json -Compress)"
    Wait-WtTestWrites
    $saved = Read-WtJsonFile (Get-WtStorePath 'tickets/000001')
    Assert-WtTest '티켓에는 고른 항목의 키만 남고 대장의 값은 저장하지 않는다' ($saved.sources.fake -ceq 's1' -and ($saved | ConvertTo-Json -Depth 9) -notmatch 'Sales_Share|ebko' -and $saved.replies.($first.id).values.'도메인' -ceq '직접 도메인' -and $null -eq $saved.replies.($second.id).values.PSObject.Properties['공유폴더.이름'])
    [void](Confirm-Change (Set-WtTicketReplyValues $data $first.id @{ '경로' = '\\이 응답만' } @() 1))
    Assert-WtTest '고른 뒤에 직접 쓴 값은 그 응답에서만 이긴다' ((Get-WtTicketReply $data $first.id 1).Values['경로'] -ceq '\\이 응답만' -and (Get-WtTicketReply $data $second.id 1).Values['경로'] -ceq '\\NAS-01\Sales_Share')
    [void](Confirm-Change (Restore-WtTicketReplySource $data $picked.Undo))
    $reply = Get-WtTicketReply $data $first.id 1
    Assert-WtTest '실행 취소: 고르지 않은 상태와 지운 값이 돌아오고, 그사이 새로 쓴 값은 지우지 않는다' ($reply.Sources[0].Key -ceq '' -and $reply.Values['관리자'] -ceq '직접' -and $reply.Values['경로'] -ceq '\\이 응답만' -and ($reply.Blank -join ',') -ceq '공유폴더' -and
        (Get-WtTicketReply $data $second.id 1).Values['공유폴더'] -ceq '옛 이름 값' -and !(Restore-WtTicketReplySource $data $picked.Undo).Success)
    [void](Confirm-Change (Set-WtTicketReplySource $data fake s1 1)); [void](Confirm-Change (Set-WtTicketStatus $data 1 hold $at)); Wait-WtTestWrites
    $data = Open-WtTicketData
    $ledger.s1['경로'] = '\\NAS-02\Moved'
    Assert-WtTest '다시 열어도 고른 항목이 남고, 대장이 바뀌면 열어 둔 응답도 새 값이 된다' ((Get-WtTicketReply $data $second.id 1).Values['경로'] -ceq '\\NAS-02\Moved')
    $gone = $ledger.s1; $ledger.Remove('s1')
    $reply = Get-WtTicketReply $data $second.id 1
    Assert-WtTest '고른 항목이 대장에서 없어지면 고르지 않은 상태가 되고 폼은 열린다' ($reply.Sources[0].Key -ceq '' -and $reply.Sources[0].Title -ceq '' -and $reply.Values['공유폴더'] -ceq '')
    $ledger.s1 = $gone
    Assert-WtTest '없는 항목과 없는 공급자는 고를 수 없다' (!(Set-WtTicketReplySource $data fake none 1).Success -and !(Set-WtTicketReplySource $data other s1 1).Success -and (Get-WtTicketReply $data $second.id 1).Sources[0].Key -ceq 's1')
    $detail = Get-WtField $data 'Detail'; $detail.Sources = @{ fake = 'broken' }
    $reply = Get-WtTicketReply $data $second.id 1
    Assert-WtTest '대장을 읽지 못해도 폼은 열리고 이유를 준다' ($reply.Sources[0].Error -ceq '대장을 읽지 못했습니다.' -and $reply.Form.id -ceq $second.id)
    [void](Confirm-Change (Set-WtTicketReplySource $data fake '' 1))
    Assert-WtTest '선택 안 함으로 되돌린다' ((Get-WtTicketReply $data $second.id 1).Sources[0].Key -ceq '')
    [void](Confirm-Change (Set-WtTicketReplyValues $data $first.id @{ '경로' = '\\이 응답만' } @() 1))
    Set-WtSetting 'addons.disabled' @('fake-tab')
    $reply = Get-WtTicketReply $data $first.id 1
    Assert-WtTest '그 탭을 끄면 공급자가 사라지고 직접 쓰는 폼이 된다' (!$reply.Sources.Count -and $reply.Values['경로'] -ceq '\\이 응답만')
    Set-WtSetting 'addons.disabled' @()
    # 티켓 없이
    [void](Confirm-Change (Set-WtTicketReplyValues $data $first.id @{ '경로' = '메모리' }))
    $picked = Confirm-Change (Set-WtTicketReplySource $data fake s2)
    $free = Get-WtTicketReply $data $first.id
    [void](Confirm-Change (Set-WtTicketReplyValues $data $other.id @{ '메모' = '뒤에 쓴 값' }))
    [void](Confirm-Change (Restore-WtTicketReplySource $data $picked.Undo))
    Assert-WtTest '티켓 없이 고른 것은 메모리에만 두고 되돌릴 수 있다' ($picked.Cleared -eq 1 -and $free.Values['경로'] -ceq '\\NAS-01\HR_Share' -and (Get-WtTicketReply $data $first.id).Values['경로'] -ceq '메모리' -and
        (Get-WtTicketReply $data $other.id).Values['메모'] -ceq '뒤에 쓴 값' -and (Get-WtTicketReply $data $first.id 1).Values['경로'] -ceq '\\이 응답만')
}

Invoke-ReplyCase '사람 칸과 기록' {
    $boss = Confirm-Change (Set-WtTicketColumn $data add -Kind person -Name '결재선')
    $a = Confirm-Change (Set-WtTicketContact $data add -Fields @{ name = '홍길동'; mail = ' gdhong@corp.example ' })
    $b = Confirm-Change (Set-WtTicketContact $data add -Fields @{ name = '이영희(영업)'; mail = '미정' })
    $c = Confirm-Change (Set-WtTicketContact $data add -Fields @{ name = '박영희'; mail = 'yhpark@corp.example' })
    [void](Confirm-Change (New-WtTicket $data @{ title = '권한 요청' } -People @(@{ contact = $a.id; role = 'requester' }, @{ contact = $b.id; role = 'requester' }, @{ contact = $b.id; role = $boss.key }, @{ contact = $c.id; role = $boss.key })))
    $form2 = Confirm-Change (Set-WtTicketReply $data add -Name '사람' -Body "수신: {요청자}`n참조: {결재선}; {관리자}`n`n안녕하세요, {요청자}님.")
    $reply = Get-WtTicketReply $data $form2.id 1
    Assert-WtTest '티켓의 사람 칸: 연락처에 메일 주소가 있으면 이름과 메일로 준다. 본문에는 이름만 들어간다' ($reply.Values['요청자'] -ceq '홍길동 gdhong@corp.example; 이영희(영업)' -and $reply.Text -ceq '안녕하세요, 홍길동, 이영희(영업)님.' -and
        (Get-ReplyRow $reply '수신').Text -ceq 'gdhong@corp.example; 이영희(영업)' -and (Get-ReplyRow $reply '참조').Text -ceq 'yhpark@corp.example' -and ((Get-ReplyRow $reply '참조').Gaps -join ',') -ceq '관리자') "$($reply.Values['요청자']) / $($reply.Text)"
    $record = Confirm-Change (Add-WtTicketReplyRecord $data 1 $form2.id)
    Assert-WtTest '새 규격의 폼은 참조가 비어도 본문이 다 찼으면 기록으로 남긴다' (!$reply.Ready -and [IO.File]::ReadAllText((Get-WtTicketPath 1 $record.files[0].name)) -ceq $reply.Text)
    [void](Confirm-Change (Set-WtTicketReply $data save $form2.id -Body "수신: {요청자}`n`n{빈칸}"))
    Assert-WtTest '본문에 빈 값이 있으면 기록으로 남기지 않는다' (!(Add-WtTicketReplyRecord $data 1 $form2.id).Success)
    Wait-WtTestWrites
    $names = (Read-WtJsonFile (Get-WtStorePath 'ticket-replies')).items[0].PSObject.Properties.Name
    Assert-WtTest '폼 파일의 꼴은 그대로다' ('id' -in $names -and 'name' -in $names -and 'body' -in $names -and !@($names | Where-Object { $_ -notin 'id', 'name', 'body', 'created', 'deleted', 'edited', 'rev', 'updated' }).Count) ($names -join ',')
}
Write-Host '응답 폼 검사 통과'
