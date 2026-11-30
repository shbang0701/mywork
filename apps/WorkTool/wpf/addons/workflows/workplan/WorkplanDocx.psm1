<#
.SYNOPSIS
    작업계획서를 docx(Word 문서)의 바이트로 만든다. 화면 · 파일 · 설정 · 시계를 보지 않는다.

.DESCRIPTION
    Word를 켜지 않고 .NET의 zip과 XML 글만 쓴다(업무 PC에서는 Word 자동화가 안 된다). 파일로 쓰는 것은 코어 Storage의 Start-WtOutputFile이다.
    - 같은 계획서면 같은 바이트다: zip의 시각을 고정하고 문서 속성에 시각을 넣지 않는다.
    - 문서 속성의 만든 이는 WorkTool이다. 컴퓨터 이름 · 계정 이름 · 경로는 넣지 않는다.
    - 글은 WorkplanData의 Split-WtWorkplanText가 나눈 조각 그대로다(화면과 같은 번호 · 날짜). 빈칸 · 현장 빈칸은 굵게, 명령 줄은 Consolas.
    - XML에 못 쓰는 글자는 뺀다(제어 문자). 짝 없는 서로게이트는 U+FFFD로 바꾼다.
    크기의 단위: 폭 · 여백 · 간격은 1/20pt, 글자 크기(sz)는 1/2pt, 선(sz)은 1/8pt. 값은 설계 「docx 서식」에 있다.

.EXAMPLE
    $bytes = ConvertTo-WtWorkplanDocx $plan
    한 번에 만든다. 화면은 나눠 만든다(New-WtWorkplanDocxBuild).
#>
#Requires -Version 7.0

$ErrorActionPreference = 'Stop'

$script:docxFont = '맑은 고딕'
$script:docxMono = 'Consolas'
$script:docxTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)   # zip이 적을 수 있는 가장 이른 시각
$script:docxNs = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
$script:docxBad = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]')   # 고칠 것이 있을지 모르는 글
$script:docxBadControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:docxBadPair = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:docxLines = [regex]::new('\r\n|\r|\n')
$script:docxDetail = '<w:p><w:pPr><w:spacing w:before="0" w:after="20" w:line="252" w:lineRule="auto"/></w:pPr>'   # 상세 칸의 문단 앞부분
$script:docxBreaks = [char[]]"`r`n"

# ---- 글 ----------------------------------------------------------------------------------------

function ConvertTo-WtDocxText([string]$Text) {
    if ($script:docxBad.IsMatch($Text)) { $Text = $script:docxBadPair.Replace($script:docxBadControl.Replace($Text, ''), [string][char]0xFFFD) }
    [System.Security.SecurityElement]::Escape($Text)
}

# 글자 모양(w:rPr). 같은 모양은 한 번만 만든다. -Size: 글자 크기(0이면 본문 9.5pt) -Mono: 명령 글꼴
$script:docxLooks = @{}
function Get-WtDocxLook([bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono) {
    $key = "$Bold|$Size|$Color|$Mono"
    $look = $script:docxLooks[$key]
    if ($null -ne $look) { return $look }
    $props = ''
    # 명령 속 한글은 Consolas에 없어 본문 글꼴로 둔다
    if ($Mono) { $props += "<w:rFonts w:ascii=`"$($script:docxMono)`" w:hAnsi=`"$($script:docxMono)`" w:cs=`"$($script:docxMono)`"/>" }
    if ($Bold) { $props += '<w:b/><w:bCs/>' }
    if ($Mono) { $props += '<w:noProof/>' }
    if ($Color) { $props += "<w:color w:val=`"$Color`"/>" }
    if ($Size) { $props += "<w:sz w:val=`"$Size`"/><w:szCs w:val=`"$Size`"/>" }
    $look = '<w:r>' + $(if ($props) { "<w:rPr>$props</w:rPr>" }) + '<w:t xml:space="preserve">'
    $script:docxLooks[$key] = $look
    $look
}

# 글 조각 하나(w:r)
function New-WtDocxRun([string]$Text, [bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono) {
    if (-not $Text.Length) { return '' }
    $body = ConvertTo-WtDocxText $Text
    if ($body.Contains("`t")) { $body = $body.Replace("`t", '</w:t><w:tab/><w:t xml:space="preserve">') }
    (Get-WtDocxLook $Bold $Size $Color $Mono) + $body + '</w:t></w:r>'
}

# 자리표를 값으로 바꾼 글(한 줄)의 조각들. 빈칸 · 현장 빈칸은 굵게. -Plain: 자리표를 쓰지 않는 글
function New-WtDocxRuns($Context, [string]$Text, [bool]$Bold, [int]$Size, [string]$Color, [bool]$Mono, [bool]$Plain) {
    if (-not $Text.Length) { return '' }
    if ($Plain -or ($Text.IndexOf('{') -lt 0 -and $Text.IndexOf('[') -lt 0)) { return New-WtDocxRun $Text $Bold $Size $Color $Mono }   # 자리표 · 빈칸이 없는 줄이 대부분이다
    $out = ''
    foreach ($piece in (Split-WtWorkplanText $Text $Context.Plan $Context.Numbers)) {
        $out += New-WtDocxRun $piece.Text ($Bold -or $piece.Kind -ceq 'blank' -or $piece.Kind -ceq 'site') $Size $Color $Mono
    }
    $out
}

# 문단 하나. -Align: 가운데(center) · 오른쪽(right) · 빈 글(왼쪽). -Detail: 상세 칸의 간격
function New-WtDocxParagraph([string]$Runs, [string]$Align, [bool]$Detail) {
    if ($Detail) { return $script:docxDetail + $Runs + '</w:p>' }
    if ($Align) { return "<w:p><w:pPr><w:jc w:val=`"$Align`"/></w:pPr>$Runs</w:p>" }
    "<w:p>$Runs</w:p>"
}

# 줄로 나눈다(한 줄이면 그대로)
function Split-WtDocxLines([string]$Text) { if ($Text.IndexOfAny($script:docxBreaks) -lt 0) { $Text } else { $script:docxLines.Split($Text) } }

# 여러 줄 글 → 문단들
function New-WtDocxLines($Context, [string]$Text, [string]$Align, [int]$Size, [bool]$Bold, [bool]$Plain) {
    $out = [System.Text.StringBuilder]::new()
    foreach ($line in (Split-WtDocxLines $Text)) { [void]$out.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $line $Bold $Size '' $false $Plain) $Align $false)) }
    $out.ToString()
}

# 표와 표 · 제목 사이의 낮은 빈 문단 (문단이 없으면 Word가 이웃한 표를 하나로 잇는다)
function New-WtDocxGap([int]$Height) {
    "<w:p><w:pPr><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"$Height`" w:lineRule=`"exact`"/><w:rPr><w:sz w:val=`"2`"/><w:szCs w:val=`"2`"/></w:rPr></w:pPr></w:p>"
}

function New-WtDocxHeading([string]$Text) {
    "<w:p><w:pPr><w:pStyle w:val=`"Heading1`"/></w:pPr>$(New-WtDocxRun $Text $false 0 '' $false)</w:p>"
}

# ---- 표 ----------------------------------------------------------------------------------------

# 칸 하나. -Fill: 바탕색. -Merge: 세로로 합친 칸(restart · continue)
function New-WtDocxCell([int]$Width, [string]$Content, [string]$Fill, [string]$Merge) {
    $props = "<w:tcW w:w=`"$Width`" w:type=`"dxa`"/>"
    if ($Merge -ceq 'restart') { $props += '<w:vMerge w:val="restart"/>' } elseif ($Merge) { $props += '<w:vMerge/>' }
    if ($Fill) { $props += "<w:shd w:val=`"clear`" w:color=`"auto`" w:fill=`"$Fill`"/>" }
    "<w:tc><w:tcPr>$props<w:vAlign w:val=`"center`"/></w:tcPr>$Content</w:tc>"
}

# 이름 칸: 9pt 굵게 가운데. 여러 줄이면 줄마다 문단
function New-WtDocxLabel([int]$Width, [string]$Text, [string]$Fill) {
    New-WtDocxCell $Width (New-WtDocxLines $null $Text 'center' 18 $true $true) $Fill ''
}

# -Height: 줄의 최소 높이(0이면 글에 맞춤). -Head: 쪽마다 되풀이하는 머리
function New-WtDocxRow([string]$Cells, [int]$Height, [bool]$Head) {
    $props = $(if ($Head) { '<w:cantSplit/>' }) + $(if ($Height) { "<w:trHeight w:val=`"$Height`" w:hRule=`"atLeast`"/>" }) + $(if ($Head) { '<w:tblHeader/>' })
    "<w:tr>$(if ($props) { "<w:trPr>$props</w:trPr>" })$Cells</w:tr>"
}

function New-WtDocxTable([int[]]$Widths, [string]$Rows) {
    $total = 0; foreach ($width in $Widths) { $total += $width }
    $borders = (@('top', 'left', 'bottom', 'right') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"6`" w:space=`"0`" w:color=`"666666`"/>" }) -join ''
    $borders += (@('insideH', 'insideV') | ForEach-Object { "<w:$_ w:val=`"single`" w:sz=`"4`" w:space=`"0`" w:color=`"A6A6A6`"/>" }) -join ''
    $grid = (@($Widths | ForEach-Object { "<w:gridCol w:w=`"$_`"/>" })) -join ''
    "<w:tbl><w:tblPr><w:tblW w:w=`"$total`" w:type=`"dxa`"/><w:jc w:val=`"center`"/><w:tblBorders>$borders</w:tblBorders><w:tblLayout w:type=`"fixed`"/>" +
    '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
    "<w:tblGrid>$grid</w:tblGrid>$Rows</w:tbl>"
}

# 이름과 값 한 줄짜리 표(구분 · 사전 준비 · 중단 및 원복). Rows: @(이름, 값 문단들). -Fill이 없으면 이름도 본문 글자
function New-WtDocxPairs([object[]]$Rows, [string]$Fill) {
    $out = [System.Text.StringBuilder]::new()
    foreach ($row in $Rows) {
        $label = if ($Fill) { New-WtDocxLabel 1304 $row[0] $Fill } else { New-WtDocxCell 1304 (New-WtDocxLines $null $row[0] 'center' 0 $false $true) '' '' }
        [void]$out.Append((New-WtDocxRow ($label + (New-WtDocxCell 8787 $row[1] '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 8787) $out.ToString()
}

# ---- 문서 --------------------------------------------------------------------------------------

function New-WtDocxTitle {
    $head = (New-WtDocxCell 6009 (New-WtDocxParagraph (New-WtDocxRun '작업계획서' $true 38 '' $false) '' $false) '' 'restart') + (New-WtDocxLabel 2041 '담당자' 'EEEEEE') + (New-WtDocxLabel 2041 'PM' 'EEEEEE')
    $sign = (New-WtDocxCell 6009 '<w:p/>' '' 'continue') + (New-WtDocxCell 2041 '<w:p/>' '' '') + (New-WtDocxCell 2041 '<w:p/>' '' '')
    New-WtDocxTable @(6009, 2041, 2041) ((New-WtDocxRow $head 0 $false) + (New-WtDocxRow $sign 454 $false))
}

function New-WtDocxInfo($Context) {
    $f = $Context.Plan.fields
    $date = ConvertFrom-WtDateText $Context.Plan.date
    $day = if ($null -ne $date) { "$($date.ToString('yyyy-MM-dd', [Globalization.CultureInfo]::InvariantCulture)) ($('일월화수목금토'[[int]$date.DayOfWeek]))" } else { '' }
    $out = [System.Text.StringBuilder]::new()
    foreach ($row in @('작업 제목', [string]$Context.Plan.title, $true, '작성자', [string]$f.author), @('작업 일자', $day, $true, '작업 담당', [string]$f.owner),
        @('작업 시간', [string]$f.time, $false, '협력업체', [string]$f.vendor), @('대상 장비', [string]$f.target, $false, '요청 부서', [string]$f.dept)) {
        [void]$out.Append((New-WtDocxRow ((New-WtDocxLabel 1304 $row[0] 'EEEEEE') + (New-WtDocxCell 4762 (New-WtDocxLines $Context $row[1] '' 0 $false $row[2]) '' '') +
                    (New-WtDocxLabel 1304 $row[3] 'EEEEEE') + (New-WtDocxCell 2721 (New-WtDocxLines $Context $row[4] '' 0 $false $false) '' '')) 0 $false))
    }
    New-WtDocxTable @(1304, 4762, 1304, 2721) $out.ToString()
}

# 작업 구분 한 줄: □ 정기  □ 긴급  □ 기타: 내용   /   작업 번호: …   /   계획 v1.0
function New-WtDocxKind($Context) {
    $f = $Context.Plan.fields
    $out = [System.Text.StringBuilder]::new()
    foreach ($kind in '정기', '긴급', '기타') {
        $on = [string]$f.kind -ceq $kind
        [void]$out.Append((New-WtDocxRun "$(if ($on) { '■' } else { '□' }) $kind" $false 0 '' $false))
        if ($kind -cne '기타') { [void]$out.Append((New-WtDocxRun '  ' $false 0 '' $false)) }
        elseif ($on -and [string]$f.kindText) { [void]$out.Append((New-WtDocxRun ': ' $false 0 '' $false)).Append((New-WtDocxRuns $Context ([string]$f.kindText) $false 0 '' $false $false)) }
    }
    foreach ($pair in @('작업 번호: ', [string]$f.number), @('계획 ', [string]$f.version)) {
        [void]$out.Append((New-WtDocxRun "   /   $($pair[0])" $false 0 '' $false)).Append((New-WtDocxRuns $Context $pair[1] $false 0 '' $false $false))
    }
    New-WtDocxParagraph $out.ToString() '' $false
}

$script:docxStepWidths = 907, 1531, 6293, 1361
$script:docxPlainMarks = [char[]]"{[`r`n`t"

# 단계 한 줄
function New-WtDocxStep($Context, $Step, [int]$Number) {
    $detail = [System.Text.StringBuilder]::new()
    if ([string]$Step.title) {
        foreach ($line in (Split-WtDocxLines ([string]$Step.title))) { [void]$detail.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $line $true 20 '6EADFF' $false $false) '' $true)) }
    }
    $looks = @{ $true = (Get-WtDocxLook $false 17 '' $true); $false = (Get-WtDocxLook $false 0 '' $false) }
    foreach ($line in $Step.lines) {
        $mono = Test-WtWorkplanCommand $line
        $text = [string]$line.text
        # 자리표 · 빈칸 · 탭이 없는 한 줄이 대부분이라 함수를 거치지 않는다
        if ($text.Length -and $text.IndexOfAny($script:docxPlainMarks) -lt 0 -and -not $script:docxBad.IsMatch($text)) {
            [void]$detail.Append($script:docxDetail).Append($looks[$mono]).Append([System.Security.SecurityElement]::Escape($text)).Append('</w:t></w:r></w:p>')
            continue
        }
        foreach ($part in (Split-WtDocxLines $text)) { [void]$detail.Append((New-WtDocxParagraph (New-WtDocxRuns $Context $part $false $(if ($mono) { 17 } else { 0 }) '' $mono $false) '' $true)) }
    }
    if (-not $detail.Length) { [void]$detail.Append((New-WtDocxParagraph '' '' $true)) }
    $widths = $script:docxStepWidths
    New-WtDocxRow ((New-WtDocxCell $widths[0] (New-WtDocxLines $Context "$Number`n$($Step.phase)" 'center' 0 $false $true) 'F2F2F2' '') +
        (New-WtDocxCell $widths[1] (New-WtDocxLines $Context ([string]$Step.time) 'center' 0 $false $false) '' '') +
        (New-WtDocxCell $widths[2] $detail.ToString() '' '') +
        (New-WtDocxCell $widths[3] (New-WtDocxLines $Context ([string]$Step.who) 'center' 0 $false $true) '' '')) 0 $false
}

# 단계 표 앞의 것
function New-WtDocxFront($Context) {
    $f = $Context.Plan.fields
    (New-WtDocxTitle) + (New-WtDocxGap 80) + (New-WtDocxInfo $Context) + (New-WtDocxGap 80) +
    (New-WtDocxPairs @(@('작업 구분', (New-WtDocxKind $Context)), @('작업 이유', (New-WtDocxLines $Context ([string]$f.reason) '' 0 $false $false)), @('서비스 영향', (New-WtDocxLines $Context ([string]$f.impact) '' 0 $false $false))) '') + (New-WtDocxGap 80) +
    (New-WtDocxPairs @(, @('사전 준비', (New-WtDocxLines $Context ([string]$f.prepare) '' 0 $false $false))) 'EEEEEE') + (New-WtDocxGap 120) + (New-WtDocxHeading '작업 계획')
}

# 단계 표 뒤의 것. 맨 끝의 빈 문단은 표로 끝나는 문서에 Word가 요구하는 것이다(빈 쪽이 생기지 않게 낮게)
function New-WtDocxBack($Context) {
    $f = $Context.Plan.fields
    $rows = foreach ($pair in @('판단 기준', 'criteria'), @('결정 시한', 'deadline'), @('복구 절차', 'procedure'), @('협조 및 통보', 'notify')) { , @($pair[0], (New-WtDocxLines $Context ([string]$f.($pair[1])) '' 0 $false $false)) }
    (New-WtDocxGap 120) + (New-WtDocxHeading '중단 및 원복 계획') + (New-WtDocxPairs $rows 'EEEEEE') + (New-WtDocxGap 20)
}

# zip에 넣을 것(이름 → XML). 앞의 것이 먼저 들어간다
function New-WtDocxParts([string]$Body) {
    $font = $script:docxFont
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $word = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
    $small = { param($text) New-WtDocxRun $text $false 16 '' $false }
    $field = { param($name) "<w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"begin`"/></w:r><w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:instrText xml:space=`"preserve`"> $name </w:instrText></w:r><w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"separate`"/></w:r>$(& $small '1')<w:r><w:rPr><w:sz w:val=`"16`"/><w:szCs w:val=`"16`"/></w:rPr><w:fldChar w:fldCharType=`"end`"/></w:r>" }
    [ordered]@{
        '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
        "<Override PartName=`"/word/document.xml`" ContentType=`"$word.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$word.styles+xml`"/><Override PartName=`"/word/settings.xml`" ContentType=`"$word.settings+xml`"/>" +
        "<Override PartName=`"/word/header1.xml`" ContentType=`"$word.header+xml`"/><Override PartName=`"/word/footer1.xml`" ContentType=`"$word.footer+xml`"/>" +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>'
        '_rels/.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/><Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties`" Target=`"docProps/core.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/extended-properties`" Target=`"docProps/app.xml`"/></Relationships>"
        'word/document.xml' = "<w:document $($script:docxNs) xmlns:r=`"$rel`"><w:body>$Body<w:sectPr><w:headerReference w:type=`"default`" r:id=`"rId3`"/><w:footerReference w:type=`"default`" r:id=`"rId4`"/><w:pgSz w:w=`"11906`" w:h=`"16838`"/><w:pgMar w:top=`"850`" w:right=`"907`" w:bottom=`"850`" w:left=`"907`" w:header=`"397`" w:footer=`"397`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>"
        'word/_rels/document.xml.rels' = "<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"$rel/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/header`" Target=`"header1.xml`"/><Relationship Id=`"rId4`" Type=`"$rel/footer`" Target=`"footer1.xml`"/></Relationships>"
        'word/styles.xml' = "<w:styles $($script:docxNs)><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"$font`" w:hAnsi=`"$font`" w:eastAsia=`"$font`" w:cs=`"$font`"/><w:color w:val=`"000000`"/><w:sz w:val=`"19`"/><w:szCs w:val=`"19`"/><w:lang w:val=`"en-US`" w:eastAsia=`"ko-KR`" w:bidi=`"ar-SA`"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:autoSpaceDE w:val=`"0`"/><w:autoSpaceDN w:val=`"0`"/><w:spacing w:before=`"0`" w:after=`"0`" w:line=`"240`" w:lineRule=`"auto`"/></w:pPr></w:pPrDefault></w:docDefaults>" +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
        '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/></w:style>' +
        '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="0" w:after="40"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style></w:styles>'
        'word/settings.xml' = "<w:settings $($script:docxNs)><w:defaultTabStop w:val=`"800`"/><w:characterSpacingControl w:val=`"doNotCompress`"/><w:compat><w:compatSetting w:name=`"compatibilityMode`" w:uri=`"http://schemas.microsoft.com/office/word`" w:val=`"15`"/></w:compat><w:themeFontLang w:val=`"en-US`" w:eastAsia=`"ko-KR`"/></w:settings>"
        'word/header1.xml' = "<w:hdr $($script:docxNs)>$(New-WtDocxParagraph (& $small '작업계획서') 'left' $false)</w:hdr>"
        'word/footer1.xml' = "<w:ftr $($script:docxNs)>$(New-WtDocxParagraph ((& $field 'PAGE') + (& $small ' / ') + (& $field 'NUMPAGES')) 'right' $false)</w:ftr>"
        'docProps/core.xml' = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>WorkTool</dc:creator><cp:lastModifiedBy>WorkTool</cp:lastModifiedBy></cp:coreProperties>'
        'docProps/app.xml' = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>WorkTool</Application></Properties>'
    }
}

<#
나눠 만들기. 60단계면 1초쯤 걸려서, 화면은 한 번에 정한 시간만큼씩 만든다(그사이 글을 쳐도 된다. 계획서 객체는 바뀌지 않는다).
  $build = New-WtWorkplanDocxBuild $plan; while (Step-WtWorkplanDocxBuild $build 15) { … }; $bytes = Complete-WtWorkplanDocxBuild $build
#>
function New-WtWorkplanDocxBuild([Parameter(Mandatory)]$Plan) {
    @{ Context = @{ Plan = $Plan; Numbers = (Get-WtWorkplanNumbers $Plan) }; Out = [System.Text.StringBuilder]::new(); Front = $false; Next = 0 }
}
# 정한 시간(ms)만큼 만든다. 남았으면 $true
function Step-WtWorkplanDocxBuild($Build, [int]$Milliseconds) {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $steps = $Build.Context.Plan.steps
    if (-not $Build.Front) { $Build.Front = $true; [void]$Build.Out.Append((New-WtDocxFront $Build.Context)) }
    $rows = if ($Build.Rows) { $Build.Rows } else { $Build.Rows = [System.Text.StringBuilder]::new(); $Build.Rows }
    while ($Build.Next -lt $steps.Count) {
        if ($watch.ElapsedMilliseconds -ge $Milliseconds) { return $true }
        [void]$rows.Append((New-WtDocxStep $Build.Context $steps[$Build.Next] ($Build.Next + 1)))
        $Build.Next++
    }
    $false
}
function Complete-WtWorkplanDocxBuild($Build) {
    while (Step-WtWorkplanDocxBuild $Build 1000) { }
    $widths = $script:docxStepWidths
    $head = New-WtDocxRow ((New-WtDocxLabel $widths[0] '단계' 'E8E8E8') + (New-WtDocxLabel $widths[1] "예정 구간`n소요" 'E8E8E8') + (New-WtDocxLabel $widths[2] '상세 작업 내용 및 정상 확인' 'E8E8E8') + (New-WtDocxLabel $widths[3] '담당' 'E8E8E8')) 0 $true
    [void]$Build.Out.Append((New-WtDocxTable $widths ($head + $Build.Rows.ToString()))).Append((New-WtDocxBack $Build.Context))
    $memory = [System.IO.MemoryStream]::new()
    try {
        $archive = [System.IO.Compression.ZipArchive]::new($memory, [System.IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            foreach ($part in (New-WtDocxParts $Build.Out.ToString()).GetEnumerator()) {
                $entry = $archive.CreateEntry($part.Key, [System.IO.Compression.CompressionLevel]::Optimal)
                $entry.LastWriteTime = $script:docxTime
                $bytes = [System.Text.UTF8Encoding]::new($false).GetBytes("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n$($part.Value)")
                $stream = $entry.Open()
                try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
            }
        } finally { $archive.Dispose() }
        , $memory.ToArray()
    } finally { $memory.Dispose() }
}

# 계획서 → docx 바이트. 계획서를 고치지 않는다
function ConvertTo-WtWorkplanDocx([Parameter(Mandatory)]$Plan) { Complete-WtWorkplanDocxBuild (New-WtWorkplanDocxBuild $Plan) }

Export-ModuleMember -Function ConvertTo-WtWorkplanDocx, New-WtWorkplanDocxBuild, Step-WtWorkplanDocxBuild, Complete-WtWorkplanDocxBuild
