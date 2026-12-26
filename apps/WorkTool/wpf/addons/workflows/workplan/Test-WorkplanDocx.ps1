<#
.SYNOPSIS
    작업계획서 docx를 바이트로 만들어 검사한다: zip, 관계, 콘텐츠 형식, XML, 글, 표, 번호, 날짜, 참조, 글꼴, 같은 바이트.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 화면과 Word 없이 임시 폴더에서 검사한다. 값은 모두 가짜다.
    Word와 LibreOffice로 실제로 열어 보는 것은 여기서 하지 않는다.

.EXAMPLE
    pwsh -NoProfile -File apps/WorkTool/wpf/addons/workflows/workplan/Test-WorkplanDocx.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
foreach ($file in 'WorkplanData', 'WorkplanDocx', 'WorkplanFormats') { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }

$w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
function New-WtTestDocxStep([string]$Id, [string]$Phase, [string]$Title, [object[]]$Lines = @(), [string]$Time = '', [string]$Who = '작업 담당') {
    [pscustomobject]@{ id = $Id; phase = $Phase; time = $Time; title = $Title; lines = @($Lines | ForEach-Object { if ($_ -is [string]) { [pscustomobject]@{ text = $_ } } else { $_ } }); who = $Who }
}
# docx를 풀어 부분 이름 → 글. XML로도 읽는다
function Open-WtTestDocx([byte[]]$Bytes) {
    $zip = [System.IO.Compression.ZipArchive]::new([System.IO.MemoryStream]::new($Bytes), [System.IO.Compression.ZipArchiveMode]::Read)
    $parts = [ordered]@{}; $xml = @{}; $times = @{}
    foreach ($entry in $zip.Entries) {
        $reader = [System.IO.StreamReader]::new($entry.Open(), [System.Text.UTF8Encoding]::new($false, $true))
        $parts[$entry.FullName] = $reader.ReadToEnd(); $reader.Dispose()
        $doc = [System.Xml.XmlDocument]::new(); $doc.PreserveWhitespace = $true; $doc.LoadXml($parts[$entry.FullName]); $xml[$entry.FullName] = $doc
        $times[$entry.FullName] = $entry.LastWriteTime
    }
    $zip.Dispose()
    $ns = [System.Xml.XmlNamespaceManager]::new($xml['word/document.xml'].NameTable); $ns.AddNamespace('w', $w)
    @{ Parts = $parts; Xml = $xml; Times = $times; Doc = $xml['word/document.xml']; Ns = $ns }
}
# 문단, 칸의 글. 탭은 [tab]
function Get-WtTestDocxText($Node) {
    $out = [System.Text.StringBuilder]::new()
    foreach ($x in $Node.SelectNodes('.//w:t | .//w:tab', $script:ns)) { [void]$out.Append($(if ($x.LocalName -ceq 'tab') { '[tab]' } else { $x.InnerText })) }
    $out.ToString()
}
function Get-WtTestDocxCell($Cell) { (@($Cell.SelectNodes('w:p', $script:ns) | ForEach-Object { Get-WtTestDocxText $_ }) -join "`n") }
function Get-WtTestDocxTable($Docx, [int]$Index) {
    , @($Docx.Doc.SelectNodes('/w:document/w:body/w:tbl', $Docx.Ns)[$Index].SelectNodes('w:tr', $Docx.Ns) | ForEach-Object { , @($_.SelectNodes('w:tc', $script:ns) | ForEach-Object { Get-WtTestDocxCell $_ }) })
}
function Get-WtTestDocxRuns($Node) {
    foreach ($run in $Node.SelectNodes('.//w:r', $script:ns)) {
        [pscustomobject]@{ Text = (Get-WtTestDocxText $run); Bold = $null -ne $run.SelectSingleNode('w:rPr/w:b', $script:ns); Font = [string]$run.SelectSingleNode('w:rPr/w:rFonts/@w:ascii', $script:ns).Value
            Size = [string]$run.SelectSingleNode('w:rPr/w:sz/@w:val', $script:ns).Value; Color = [string]$run.SelectSingleNode('w:rPr/w:color/@w:val', $script:ns).Value }
    }
}

$plan = New-WtWorkplan -Author '작성 A' -Owner '담당 B' -At '2026-11-28T09:00:00+09:00'
$plan.title = 'SRV-01 <OS> & "패치"'; $plan.schedule.startDate = '2026-12-04'
$plan.schedule.startTime = '18:00'; $plan.schedule.endTime = '20:00'; $plan.fields.target = "SRV-01 / 장비`nSRV-02"; $plan.fields.kind = '기타'; $plan.fields.kindText = '점검 {요일}'
$plan.fields.summary = '분기 패치'; $plan.impacts = @(@{system="";detail="첫 줄`n둘째 줄"}); $plan.fields.prepare = '백업 [   ]'
$plan.fields.criteria = '20:00까지'; $plan.fields.deadline = '{작업일} ({요일})'; $plan.fields.risk = '{단계:b2c3}로 복구'; $plan.fields.notify = '전화'
$plan.steps = @(
    (New-WtTestDocxStep 'a1b2' '사전' '설정 백업' @('여유 확인', 'df -h /tmp', 'tar czpf /tmp/cfg_{작업일8}.tar.gz /etc', "awk '{print `$1}' a < b && c > `"d`"", "탭`t뒤", '', '   ') '18:00 전'),
    (New-WtTestDocxStep 'b2c3' '작업' '서비스 정지' @('systemctl status app', '비정상 시 {단계:a1b2} 복구 [   ]', '시각 {현장}', '{단계:zzzz} 확인', [pscustomobject]@{ text = '한글 명령'; command = $true }, [pscustomobject]@{ text = 'echo text'; command = $false }) '' "작업 담당`n서비스 담당"),
    (New-WtTestDocxStep 'c3d4' '사후' '' @()))
$json = ConvertTo-Json -InputObject $plan -Depth 20 -Compress
$bytes = ConvertTo-WtWorkplanDocx $plan
$docx = Open-WtTestDocx $bytes
$script:ns = $docx.Ns

# ---- 꾸러미 ----
$types = $docx.Xml['[Content_Types].xml'].DocumentElement
$overrides = @{}; foreach ($x in $types.ChildNodes) { if ($x.LocalName -ceq 'Override') { $overrides[$x.PartName.TrimStart('/')] = $x.ContentType } }
$typed = @($docx.Parts.Keys | Where-Object { $_ -cne '[Content_Types].xml' -and $_ -notlike '*.rels' })
$broken = [System.Collections.Generic.List[string]]::new()
foreach ($part in @('_rels/.rels', ''), @('word/_rels/document.xml.rels', 'word/')) {
    foreach ($rel in $docx.Xml[$part[0]].DocumentElement.ChildNodes) { if (-not $docx.Parts.Contains($part[1] + $rel.Target)) { $broken.Add("$($rel.Target)") } }
}
$ids = @($docx.Xml['word/_rels/document.xml.rels'].DocumentElement.ChildNodes | ForEach-Object Id)
$used = @([regex]::Matches($docx.Parts['word/document.xml'], 'r:id="([^"]+)"') | ForEach-Object { $_.Groups[1].Value })
Assert-WtTest 'docx 꾸러미: zip과 모든 XML이 열리고, 부분마다 콘텐츠 형식이 있으며, 관계가 있는 부분만 가리킨다' (
    $docx.Parts.Keys[0] -ceq '[Content_Types].xml' -and -not @($typed | Where-Object { -not $overrides[$_] }).Count -and -not @($overrides.Keys | Where-Object { -not $docx.Parts.Contains($_) }).Count -and
    -not $broken.Count -and $used.Count -eq 2 -and -not @($used | Where-Object { $_ -cnotin $ids }).Count -and
    $overrides['word/document.xml'] -ceq 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml') "$($docx.Parts.Keys -join ',') / $($broken -join ',') / $($used -join ',')"
$again = ConvertTo-WtWorkplanDocx $plan
$plan.title += '!'; $other = ConvertTo-WtWorkplanDocx $plan; $plan.title = $plan.title.TrimEnd('!')
Assert-WtTest 'docx 꾸러미: 같은 계획서면 같은 바이트이고(시각 고정) 다른 글이면 다르며, 계획서를 고치지 않는다' (
    $bytes -is [byte[]] -and [System.Linq.Enumerable]::SequenceEqual([byte[]]$bytes, [byte[]]$again) -and -not [System.Linq.Enumerable]::SequenceEqual([byte[]]$bytes, [byte[]]$other) -and
    -not @($docx.Times.Values | Where-Object { $_.Year -ne 1980 }).Count -and (ConvertTo-Json -InputObject $plan -Depth 20 -Compress) -ceq $json)
$whole = $docx.Parts.Values -join "`n"
$private = @([regex]::Matches($whole, '(?i)[a-z]:\\|file:/{2}|UserName|MachineName'))
Assert-WtTest 'docx 꾸러미: 만든 이는 WorkTool이고 컴퓨터, 계정 이름, 경로, 시각이 없다' (
    $docx.Xml['docProps/core.xml'].DocumentElement.creator -ceq 'WorkTool' -and $docx.Xml['docProps/core.xml'].DocumentElement.lastModifiedBy -ceq 'WorkTool' -and -not @($private).Count -and $whole -notmatch 'dcterms|2026-11-28T') "$($private -join ',')"

# ---- 쪽, 머리글, 글꼴 ----
$size = $docx.Doc.SelectSingleNode('//w:sectPr/w:pgSz', $ns); $margin = $docx.Doc.SelectSingleNode('//w:sectPr/w:pgMar', $ns)
$page = "$($size.GetAttribute('w', $w))x$($size.GetAttribute('h', $w)) $(@('top', 'bottom', 'left', 'right', 'header', 'footer' | ForEach-Object { $margin.GetAttribute($_, $w) }) -join ',')"
$head = $docx.Xml['word/header1.xml']; $foot = $docx.Xml['word/footer1.xml']
$fields = @($foot.SelectNodes('//w:instrText', $ns) | ForEach-Object { $_.InnerText.Trim() }) -join ','
$fonts = $docx.Xml['word/styles.xml'].SelectSingleNode('//w:docDefaults//w:rFonts', $ns)
$heading = $docx.Xml['word/styles.xml'].SelectSingleNode("//w:style[@w:styleId='Heading1']", $ns)
Assert-WtTest 'docx 쪽: A4와 여백, 머리글 왼쪽 작업계획서 8pt, 바닥글 오른쪽 쪽 / 전체 쪽 필드 8pt' (
    $page -ceq '11906x16838 850,850,907,907,397,397' -and (Get-WtTestDocxText $head) -ceq '작업계획서' -and $head.SelectSingleNode('//w:jc/@w:val', $ns).Value -ceq 'left' -and
    $fields -ceq 'PAGE,NUMPAGES' -and (Get-WtTestDocxText $foot) -ceq '1 / 1' -and $foot.SelectSingleNode('//w:jc/@w:val', $ns).Value -ceq 'right' -and
    -not @($head.SelectNodes('//w:sz', $ns) | Where-Object { $_.GetAttribute('val', $w) -cne '16' }).Count -and -not @($foot.SelectNodes('//w:r', $ns) | Where-Object { $_.SelectSingleNode('w:rPr/w:sz/@w:val', $ns).Value -cne '16' }).Count) "$page / $fields"
Assert-WtTest 'docx 글꼴: 맑은 고딕(ascii, hAnsi, eastAsia, cs) 9.5pt 검정, 제목 1은 굵게 11pt 뒤 40 다음과 붙임' (
    (@('ascii', 'hAnsi', 'eastAsia', 'cs' | ForEach-Object { $fonts.GetAttribute($_, $w) } | Sort-Object -Unique) -join ',') -ceq '맑은 고딕' -and $docx.Xml['word/styles.xml'].SelectSingleNode('//w:docDefaults//w:sz/@w:val', $ns).Value -ceq '19' -and
    $docx.Xml['word/styles.xml'].SelectSingleNode('//w:docDefaults//w:color/@w:val', $ns).Value -ceq '000000' -and $heading.SelectSingleNode('w:rPr/w:b', $ns) -and $heading.SelectSingleNode('w:rPr/w:sz/@w:val', $ns).Value -ceq '22' -and
    $heading.SelectSingleNode('w:pPr/w:spacing/@w:after', $ns).Value -ceq '40' -and $heading.SelectSingleNode('w:pPr/w:keepNext', $ns))

# ---- 표 ----
$tables = @($docx.Doc.SelectNodes('/w:document/w:body/w:tbl', $ns))
$grids = (@($tables | ForEach-Object { @($_.SelectNodes('w:tblGrid/w:gridCol/@w:w', $ns) | ForEach-Object Value) -join '+' }) -join ' ')
$looks = @($tables | ForEach-Object {
        $t = $_
        "$($t.SelectSingleNode('w:tblPr/w:tblLayout/@w:type', $ns).Value)|$($t.SelectSingleNode('w:tblPr/w:jc/@w:val', $ns).Value)|$(@('top', 'left', 'bottom', 'right', 'insideH', 'insideV' | ForEach-Object { $b = $t.SelectSingleNode("w:tblPr/w:tblBorders/w:$_", $ns); "$($b.GetAttribute('sz', $w))$($b.GetAttribute('color', $w))" }) -join ',')|$(@('top', 'left', 'bottom', 'right' | ForEach-Object { $t.SelectSingleNode("w:tblPr/w:tblCellMar/w:$_/@w:w", $ns).Value }) -join ',')"
    } | Sort-Object -Unique)
$top = @($tables | ForEach-Object { $_.SelectNodes('w:tr/w:tc/w:tcPr', $ns) } | Where-Object { $_.SelectSingleNode('w:vAlign/@w:val', $ns).Value -cne 'center' }).Count
Assert-WtTest 'docx 표: 여섯 표의 열 폭, 폭 고정, 가운데, 선, 칸 여백, 칸 세로 가운데' ($tables.Count -eq 6 -and
    $grids -ceq '6009+2041+2041 1304+4762+1304+2721 1304+8787 1304+8787 907+1531+6293+1361 1304+8787' -and $looks.Count -eq 1 -and
    $looks[0] -ceq 'fixed|center|6666666,6666666,6666666,6666666,4A6A6A6,4A6A6A6|60,80,60,80' -and $top -eq 0) "$($tables.Count) / $grids / $($looks -join ' ; ') / $top"
$wrong = @(foreach ($t in $tables) { $grid = @($t.SelectNodes('w:tblGrid/w:gridCol/@w:w', $ns) | ForEach-Object Value) -join '+'; foreach ($r in $t.SelectNodes('w:tr', $ns)) { if ((@($r.SelectNodes('w:tc/w:tcPr/w:tcW/@w:w', $ns) | ForEach-Object Value) -join '+') -cne $grid) { $grid } } })
$noPara = @($docx.Doc.SelectNodes('//w:tc[not(w:p)]', $ns)).Count
$body = $docx.Doc.SelectSingleNode('/w:document/w:body', $ns)
$kinds = @($body.ChildNodes | ForEach-Object LocalName) -join ','
Assert-WtTest 'docx 표: 줄마다 칸 폭이 표와 같고, 칸마다 문단이 있으며, 표 사이에 문단이 있다' (-not $wrong.Count -and $noPara -eq 0 -and $kinds -ceq 'tbl,p,tbl,p,tbl,p,tbl,p,p,tbl,p,p,tbl,p,sectPr') "$($wrong -join ' ') / $noPara / $kinds"
$title = $tables[0]
Assert-WtTest 'docx 제목 표: 작업계획서 19pt 굵게 두 줄 합침, 담당자, PM 바탕 EEEEEE 9pt 굵게 가운데, 둘째 줄 높이 454' (
    ((Get-WtTestDocxTable $docx 0) | ForEach-Object { $_ -join '|' } | Join-String -Separator ' / ') -ceq '작업계획서|담당자|PM / ||' -and $title.SelectSingleNode('w:tr[1]/w:tc[1]//w:vMerge/@w:val', $ns).Value -ceq 'restart' -and $title.SelectSingleNode('w:tr[2]/w:tc[1]//w:vMerge', $ns) -and
    $title.SelectSingleNode('w:tr[2]/w:trPr/w:trHeight/@w:val', $ns).Value -ceq '454' -and $title.SelectSingleNode('w:tr[1]/w:tc[1]//w:sz/@w:val', $ns).Value -ceq '38' -and $title.SelectSingleNode('w:tr[1]/w:tc[1]//w:b', $ns) -and
    $title.SelectSingleNode('w:tr[1]/w:tc[2]//w:shd/@w:fill', $ns).Value -ceq 'EEEEEE' -and $title.SelectSingleNode('w:tr[1]/w:tc[3]//w:jc/@w:val', $ns).Value -ceq 'center' -and (@(Get-WtTestDocxRuns $title.SelectSingleNode('w:tr[1]/w:tc[2]', $ns))[0].Size -ceq '18'))
$info = ((Get-WtTestDocxTable $docx 1) | ForEach-Object { $_ -join '|' }) -join ' / '
Assert-WtTest 'docx 기본 정보: 여덟 칸, 작업 일자와 요일, 여러 줄, 기호가 그대로' ($info -ceq "작업 제목|SRV-01 <OS> & `"패치`"|작성자|작성 A / 작업 일자|2026-12-04 (금)|작업 담당|담당 B / 작업 시간|18:00 ~ 20:00|협력업체| / 대상 장비|SRV-01 / 장비`nSRV-02|요청 부서|[   ]") $info
$kindRows = Get-WtTestDocxTable $docx 2
Assert-WtTest 'docx 구분: 고른 것은 ■, 기타 내용과 작업 번호, 계획 판, 이름은 바탕 없이' ($kindRows[0][1] -ceq '□ 정기  □ 긴급  ■ 기타: 점검 금   /   작업 번호: [   ]   /   계획 v1.0' -and
    $kindRows[1] -join '|' -ceq '작업 이유|분기 패치' -and $kindRows[2][1] -ceq "첫 줄`n둘째 줄" -and -not $tables[2].SelectSingleNode('.//w:shd', $ns) -and -not $tables[2].SelectSingleNode('w:tr/w:tc[1]//w:b', $ns)) $kindRows[0][1]
$plan.fields.kind = '정기'
$kindLine = (Get-WtTestDocxTable (Open-WtTestDocx (ConvertTo-WtWorkplanDocx $plan)) 2)[0][1]
$plan.fields.kind = '기타'
Assert-WtTest 'docx 구분: 기타가 아니면 기타 내용을 넣지 않는다' ($kindLine -ceq '■ 정기  □ 긴급  □ 기타   /   작업 번호: [   ]   /   계획 v1.0') $kindLine
$backRows = ((Get-WtTestDocxTable $docx 5) | ForEach-Object { $_ -join '|' }) -join ' / '
Assert-WtTest 'docx 중단 및 원복: 판단 기준, 결정 시한, 복구 절차, 협조 및 통보 순서, 날짜와 참조가 값으로, 이름 바탕 EEEEEE' ($backRows -ceq '판단 기준|20:00까지 / 결정 시한|2026-12-04 (금) / 복구 절차|2단계로 복구 / 협조 및 통보|전화' -and
    @($tables[5].SelectNodes('w:tr/w:tc[1]/w:tcPr/w:shd/@w:fill', $ns) | ForEach-Object Value | Sort-Object -Unique) -ceq 'EEEEEE' -and @($tables[3].SelectNodes('w:tr/w:tc[1]/w:tcPr/w:shd/@w:fill', $ns) | ForEach-Object Value) -ceq 'EEEEEE') $backRows
Assert-WtTest 'docx 소제목: 작업 계획, 중단 및 원복 계획이 제목 1이다' ((@($docx.Doc.SelectNodes("//w:p[w:pPr/w:pStyle/@w:val='Heading1']", $ns) | ForEach-Object { Get-WtTestDocxText $_ }) -join ',') -ceq '작업 계획,중단 및 원복 계획')

# ---- 단계 ----
$steps = $tables[4]
$rows = Get-WtTestDocxTable $docx 4
$headRow = $steps.SelectSingleNode('w:tr[1]', $ns)
Assert-WtTest 'docx 단계 머리: 쪽마다 되풀이, 바탕 E8E8E8 9pt 굵게 가운데' ($rows[0] -join '|' -ceq "단계|예정 구간`n소요|상세 작업 내용 및 정상 확인|담당" -and $headRow.SelectSingleNode('w:trPr/w:tblHeader', $ns) -and
    @($headRow.SelectNodes('w:tc/w:tcPr/w:shd/@w:fill', $ns) | ForEach-Object Value | Sort-Object -Unique) -ceq 'E8E8E8' -and -not @(Get-WtTestDocxRuns $headRow | Where-Object { -not $_.Bold -or $_.Size -cne '18' }).Count -and @($steps.SelectNodes('w:tr/w:trPr/w:tblHeader', $ns)).Count -eq 1)
$expect = @("1`n사전|18:00 전|설정 백업`n여유 확인`ndf -h /tmp`ntar czpf /tmp/cfg_20261204.tar.gz /etc`nawk '{print `$1}' a < b && c > `"d`"`n탭[tab]뒤`n`n   |작업 담당",
    "2`n작업||서비스 정지`nsystemctl status app`n비정상 시 1단계 복구 [   ]`n시각 [      ]`n[없는 단계] 확인`n한글 명령`necho text|작업 담당`n서비스 담당", "3`n사후|||작업 담당")
$got = @($rows[1..3] | ForEach-Object { $_ -join '|' })
Assert-WtTest 'docx 단계: 번호와 구간, 예정, 이름, 줄, 담당, 자리표는 값으로, 셸 중괄호와 기호, 빈 줄, 탭은 그대로, 빈 단계도 된다' (($got -join '##') -ceq ($expect -join '##')) ($got -join '##')
$one = @(Get-WtTestDocxRuns $steps.SelectSingleNode('w:tr[2]/w:tc[3]', $ns)); $two = @(Get-WtTestDocxRuns $steps.SelectSingleNode('w:tr[3]/w:tc[3]', $ns))
$names = "$($one[0].Text)|$($one[0].Bold)|$($one[0].Size)|$($one[0].Color)"
$mono = @($one + $two | Where-Object Font -CEQ 'Consolas' | ForEach-Object { "$($_.Text):$($_.Size)" }) -join ' ; '
$bold = @($two | Where-Object { $_.Bold -and -not $_.Color } | ForEach-Object Text) -join ','
$details = @($steps.SelectNodes('w:tr/w:tc[3]/w:p[w:pPr/w:spacing]', $ns) | ForEach-Object { $s = $_.SelectSingleNode('w:pPr/w:spacing', $ns); "$($s.GetAttribute('before', $w)),$($s.GetAttribute('after', $w)),$($s.GetAttribute('line', $w)),$($s.GetAttribute('lineRule', $w))" } | Sort-Object -Unique) -join ' '
Assert-WtTest 'docx 단계 글자: 이름은 10pt 굵게 6EADFF, 명령은 Consolas 8.5pt(뒤집은 것 포함), 빈칸, 현장 빈칸은 굵게, 상세 문단 0, 20, 252' (
    $names -ceq '설정 백업|True|20|6EADFF' -and $mono -ceq "df -h /tmp:17 ; tar czpf /tmp/cfg_:17 ; 20261204:17 ; .tar.gz /etc:17 ; awk '{print `$1}' a < b && c > `"d`":17 ; systemctl status app:17 ; 한글 명령:17" -and $bold -ceq '[   ],[      ]' -and $details -ceq '0,20,252,auto') "$names / $mono / $bold / $details"
Assert-WtTest 'docx 단계: 단계 열 바탕 F2F2F2, 번호, 예정, 담당은 가운데, 줄은 쪽을 넘겨 나뉘어도 된다' (
    @($steps.SelectNodes('w:tr[position()>1]/w:tc[1]/w:tcPr/w:shd/@w:fill', $ns) | ForEach-Object Value | Sort-Object -Unique) -ceq 'F2F2F2' -and -not @($steps.SelectNodes('w:tr[position()>1]/w:tc[not(position()=3)]/w:p', $ns) | Where-Object { $_.SelectSingleNode('w:pPr/w:jc/@w:val', $ns).Value -cne 'center' }).Count -and
    @($steps.SelectNodes('w:tr[position()>1]/w:trPr/w:cantSplit', $ns)).Count -eq 0)

# ---- XML에 못 쓰는 글자, 긴 줄, 빈 계획서, 60단계 ----
$odd = New-WtWorkplan -At '2026-11-28T09:00:00+09:00'; $odd.schedule.startDate = '2026-12-04'
$odd.title = "제어$([char]1)$([char]11)문자$([char]0)"
$odd.fields.summary = "짝$([char]0xD83D)없음 $([char]0xDE00) 있음 $([char]::ConvertFromUtf32(0x1F600)) $([char]0xFFFF)끝"
$odd.impacts = @(@{system="";detail="줄`r`n바꿈`r섞임`n끝"})
$odd.steps = @((New-WtTestDocxStep 'a1b2' '작업' "이름$([char]7)" @("cat a$([char]27)[0m", ('가' * 20000), ('x' * 20000), ']]> <w:p> &amp; &#0;', "echo b$([char]1)c$([char]0xD800)d")))
$oddDocx = Open-WtTestDocx (ConvertTo-WtWorkplanDocx $odd)
$oddInfo = (Get-WtTestDocxTable $oddDocx 1)[0][1]; $oddKind = Get-WtTestDocxTable $oddDocx 2; $oddStep = ((Get-WtTestDocxTable $oddDocx 4)[1][2]) -split "`n"
Assert-WtTest 'docx 글자: 제어 문자는 빼고 짝 없는 서로게이트는 U+FFFD, 그림 문자와 줄바꿈, XML 글은 그대로' (
    $oddInfo -ceq '제어문자' -and $oddKind[1][1] -ceq "짝$([char]0xFFFD)없음 $([char]0xFFFD) 있음 $([char]::ConvertFromUtf32(0x1F600)) 끝" -and $oddKind[2][1] -ceq "줄`n바꿈`n섞임`n끝" -and
    $oddStep[0] -ceq '이름' -and $oddStep[1] -ceq 'cat a[0m' -and $oddStep[2].Length -eq 20000 -and $oddStep[3].Length -eq 20000 -and $oddStep[4] -ceq ']]> <w:p> &amp; &#0;' -and $oddStep[5] -ceq "echo bc$([char]0xFFFD)d") "$oddInfo / $($oddKind[1][1]) / $($oddStep[4])"
$empty = New-WtWorkplan -At '2026-11-28T09:00:00+09:00'
foreach ($name in @($empty.fields.PSObject.Properties.Name)) { $empty.fields.$name = $null }
$emptyDocx = Open-WtTestDocx (ConvertTo-WtWorkplanDocx $empty)
$own = @([regex]::Matches((Get-WtTestDocxText $emptyDocx.Doc) + (Get-WtTestDocxText $head), '[\u00B7→…–—]')).Count
Assert-WtTest 'docx 빈 계획서: 값이 없어도(작업 일자, 단계 없음) 만들고, 앱이 넣는 글에 쓰지 않는 기호가 없다' (@($emptyDocx.Doc.SelectNodes('/w:document/w:body/w:tbl', $ns)).Count -eq 6 -and (Get-WtTestDocxTable $emptyDocx 4).Count -eq 1 -and
    (Get-WtTestDocxTable $emptyDocx 1)[1][1] -ceq '' -and (Get-WtTestDocxTable $emptyDocx 2)[0][1] -ceq '□ 정기  □ 긴급  □ 기타   /   작업 번호:    /   계획 ' -and $own -eq 0) "$own"
$big = New-WtWorkplan -At '2026-11-28T09:00:00+09:00'; $big.schedule.startDate = '2026-12-04'
$big.steps = @(1..60 | ForEach-Object { New-WtTestDocxStep ('s{0:d3}' -f $_) '작업' "단계 $_" @(1..10 | ForEach-Object { if ($_ % 3) { "systemctl status app$_" } else { '참고 {단계:s060} {작업일}' } }) })
$build = New-WtWorkplanDocxBuild $big
$pauses = 0; while (Step-WtWorkplanDocxBuild $build 5) { $pauses++ }
$sliced = Complete-WtWorkplanDocxBuild $build
$bigRows = Get-WtTestDocxTable (Open-WtTestDocx $sliced) 4
Assert-WtTest 'docx 60단계: 나눠 만들어도 한 번에 만든 것과 같은 바이트이고, 번호와 참조가 맞는다' ($pauses -gt 3 -and [System.Linq.Enumerable]::SequenceEqual([byte[]]$sliced, [byte[]](ConvertTo-WtWorkplanDocx $big)) -and
    $bigRows.Count -eq 61 -and $bigRows[60][0] -ceq "60`n작업" -and ($bigRows[1][2] -split "`n")[3] -ceq '참고 60단계 2026-12-04') "$pauses / $($bigRows.Count)"

$span = Copy-WtItem $plan
$span.schedule.endDate = '2026-12-05'
$span.schedule.endTime = '02:00'
$span.people[1].name = '지원 A'
$span = Add-WtWorkplanRow $span people @{role='DB';name='지원 B'}
$span.fields.purpose = '안정화'
$span = Add-WtWorkplanRow $span impacts @{system='대상';detail='잠시 중단'}
$span = Add-WtWorkplanRow $span impacts @{system='기타'}
$span = Add-WtWorkplanRow $span impacts
$spanDoc = Open-WtTestDocx (ConvertTo-WtWorkplanDocx $span)
$meta = Get-WtTestDocxTable $spanDoc 1
$why = Get-WtTestDocxTable $spanDoc 2
Assert-WtTest '기간과 담당 구분, 이유 및 영향 여러 줄' (
    $meta[1][1] -ceq '2026-12-04 (금) ~ 2026-12-05 (토)' -and $meta[2][1] -ceq '18:00 ~ 02:00' -and
    $meta[1][3] -ceq "담당 B`n(DB) 지원 B" -and $meta[2][3] -ceq '지원 A' -and
    $why[1][1] -ceq "분기 패치`n안정화" -and $why[2][1] -ceq "첫 줄`n둘째 줄`n대상: 잠시 중단`n기타")
$span.schedule.endTime = ''
Assert-WtTest '시작만 있는 작업 시간' ((Get-WtTestDocxTable (Open-WtTestDocx (ConvertTo-WtWorkplanDocx $span)) 1)[2][1] -ceq '18:00 시작')
$helper = New-WtWorkplanDocxHelper
$first = $helper.Label(2000,'두 칸','EEEEEE',2,'restart')
$second = $helper.Cell(2000,'','',2,'continue','center')
$grid = $helper.Table(@(1000,1000),@($helper.Row($first,0,$true,$true),$helper.Row($second,0,$false,$false)),'555555','888888')
$badGrid = ''
try { $null = $helper.Table(@(1000),$helper.Row($first,0,$false,$false),'','') } catch { $badGrid = $_.Exception.Message }
Assert-WtTest '표의 열 합과 세로 병합을 확인한다' ($grid.Contains('gridSpan w:val="2"') -and $grid.Contains('vMerge w:val="continue"') -and $badGrid -like '*gridSpan*')

# 모듈을 임시 데이터 경로에만 둔다. 일반 모듈 하나가 다른 모듈의 오류에 영향을 받지 않는다.
$test = New-WtTestData 'workplan-formats'
try {
    $folder = Get-WtWorkplanFormatFolder -Create
    Assert-WtTest '내장 양식만 있는 폴더' ((Get-WtWorkplanFormats).Id -ceq 'detail')
    $definition = @'
$script:label = '로컬'
function Get-WtWorkplanFormat {
    @{
        Id='sample'; Name='예제'; FileSuffix='예제'; Terms=@{ title='기본값' }
        Validate={ param($Plan,$Helper,$Terms) $Plan.fields.risk = '변경'; $Terms.title }
        Render={
            param($Plan,$Helper,$Terms)
            $Plan.steps[0].lines[0].text = '변경'
            $body = $Helper.Lines($Plan,($script:label + $Terms.title + $Terms.shared + $Plan.title),'',20,$true,$false,'Title')
            , $Helper.BuildDocx($body,'예제',11000,16000,@{left=700})
        }
    }
}
Export-ModuleMember -Function Get-WtWorkplanFormat
'@
    $samplePath = Join-Path $folder '01-example.psm1'
    Set-Content -LiteralPath $samplePath -Value $definition
    Set-Content -LiteralPath "$folder/02-duplicate.psm1" -Value $definition
    Set-Content -LiteralPath "$folder/03-reserved.psm1" -Value ($definition.Replace("Id='sample'","Id='detail'"))
    Set-Content -LiteralPath "$folder/04-syntax.psm1" -Value 'function bad {'
    Set-Content -LiteralPath "$folder/05-absent.psm1" -Value 'function Get-Other { }'
    Set-Content -LiteralPath "$folder/06-wrong.psm1" -Value ($definition.Replace('Render={','Other={'))
    Set-Content -LiteralPath "$folder/07-bad.psm1" -Value ($definition.Replace("Id='sample'","Id='bad'").Replace('Render={',"Render={ 'wrong' }; Other={"))
    Set-Content -LiteralPath "$folder/08-untrusted.psm1" -Value $definition
    Set-Content -LiteralPath "$folder/08-untrusted.psm1" -Stream Zone.Identifier -Value "[ZoneTransfer]`nZoneId=3"
    $termsPath = Join-Path $folder 'terms.json'
    Set-Content -LiteralPath $termsPath -Value '{"*":{"title":"공통","shared":"공유"},"sample":{"title":"전용"},"detail":{"대상 장비":"장비 이름"}}'
    $formats = @(Get-WtWorkplanFormats)
    $errors = @($formats | Where-Object State -eq error)
    Assert-WtTest '예약, 중복, 문법, 계약 누락, 차단 파일을 개별 오류로 표시' (
        $formats.Count -eq 9 -and $errors.Count -eq 6 -and $formats[1].Id -ceq 'sample' -and $formats[7].Id -ceq 'bad' -and
        $formats[8].Error -like '*Zone.Identifier*' -and !@($errors | Where-Object { !$_.Error }).Count -and
        !(Get-Command Get-WtWorkplanFormat -ErrorAction Ignore)) ($formats.Error -join ' / ')
    Assert-WtTest '캐시 재사용과 강제 다시 읽기' (
        [object]::ReferenceEquals($formats[1].Render,@(Get-WtWorkplanFormats)[1].Render) -and
        ![object]::ReferenceEquals($formats[1].Render,@(Get-WtWorkplanFormats -Refresh)[1].Render))
    $before = ConvertTo-Json $plan -Depth 20 -Compress
    $check = Invoke-WtWorkplanFormatValidate $plan sample
    $render = ConvertTo-WtWorkplanFormatDocx $plan sample
    $rendered = Open-WtTestDocx $render
    $detail = Open-WtTestDocx (ConvertTo-WtWorkplanFormatDocx $plan detail)
    Assert-WtTest '모듈 범위, 용어 우선순위, 원본 보존, 페이지 설정과 내장 라벨' (
        $check -ceq '전용' -and $render -is [byte[]] -and $rendered.Doc.DocumentElement.InnerText -ceq "로컬전용공유$($plan.title)" -and
        $rendered.Doc.SelectSingleNode('//w:pgMar/@w:left',$ns).Value -eq '700' -and $detail.Doc.DocumentElement.InnerText.Contains('장비 이름') -and
        (ConvertTo-Json $plan -Depth 20 -Compress) -ceq $before)
    $reason = ''
    try { $null = ConvertTo-WtWorkplanFormatDocx $plan bad } catch { $reason = $_.Exception.Message }
    Assert-WtTest '잘못된 출력 차단' ($reason -like '*docx*') $reason
    $plan.builds = @(@{formatId='detail';n=7},@{formatId='sample';n=2})
    $next = Get-WtWorkplanFileName $plan -FormatId sample
    $later = Get-WtWorkplanFileName $plan -FormatId sample -Existing @("$($next.Stem)4.docx","$($next.Stem)9.docx.bak")
    Assert-WtTest '양식별 파일 번호와 기존 파일 접두사' (
        $next.N -eq 3 -and $next.Name.EndsWith('_예제_v3.docx') -and $later.After -eq 4 -and (Get-WtWorkplanFileName $plan).N -eq 8)
    Set-Content -LiteralPath $termsPath -Value '{'
    Assert-WtTest '용어 파일 손상 시 기본 용어로 복귀' ((Invoke-WtWorkplanFormatValidate $plan sample) -ceq '기본값')
    Set-Content -LiteralPath $samplePath -Value ($definition.Replace("Name='예제'","Name='수정된 예제'"))
    Assert-WtTest '파일 변경 자동 감지' (@(Get-WtWorkplanFormats)[1].Name -ceq '수정된 예제')
} finally { Remove-WtTestData $test }
