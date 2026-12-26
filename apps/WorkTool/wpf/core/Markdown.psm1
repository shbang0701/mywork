# 마크다운 보기. 메모 · 문서 등 여러 화면이 같이 쓴다. 이 파일에는 특정 화면(메모 등)을 위한 코드를 넣지 않는다.
#
# 1) ConvertTo-WtMarkdownModel: 글 → 블록 · 인라인 목록(해시테이블). WPF 없이 동작한다 (tests/Test-Core.ps1이 검사).
#    PowerShell 7에 들어 있는 Markdig로 읽고, Markdig가 모르는 Obsidian 문법(콜아웃, [[위키 링크]], #태그, %%주석%%)은 여기서 더 읽는다.
# 2) New-WtMarkdownView + Set-WtMarkdownText: 모델 → WPF 문서(읽기 전용 RichTextBox).
#    모양은 Ui.psm1의 Md.* 스타일과 Theme.psm1의 색 · 크기 리소스만 쓴다.
#
# 화면마다 다른 것은 매개변수 · 등록으로 받는다
# - 링크 · [[위키 링크]] · #태그를 눌렀을 때: New-WtMarkdownView -OnLink { param($link) ...; $true }
#   $link = @{ Kind = 'url' | 'file' | 'wiki' | 'tag'; Target; Text }. $true를 돌려주면 처리한 것, 아니면 기본 동작(Invoke-WtMarkdownLink).
# - 할 일 체크 표시를 눌렀을 때: New-WtMarkdownView -OnTask { param($line) ... } ($line = 그 항목의 원문 줄 번호, 1부터)
# - 상대 경로(그림 · 파일 링크)의 기준 폴더: -BaseDir (메모처럼 파일이 아닌 글은 비워 둔다)
# - 코드 블록을 언어별로 따로 그리기: Register-WtMarkdownCodeRenderer (예: Mermaid.psm1이 mermaid를 등록)
# - 콜아웃 종류 더하기: Register-WtMarkdownCallout
#
# 이벤트 처리기는 나중에 불리므로 보낸 요소($s)의 Tag와 $script: 변수만 쓴다.

$ErrorActionPreference = 'Stop'

$script:pipeline = $null
$script:codeRenderers = @{}   # 언어 이름(소문자) → @{ Label; Render; Remeasure }
$script:callouts = @{}        # 종류(소문자) → @{ Kind; Color; Icon }
$script:views = [Collections.Generic.List[WeakReference]]::new()

# 링크로 바로 여는 파일 종류. 실행 파일 · 스크립트는 열지 않고 폴더에서 보여 준다.
$script:openable = @('.md', '.txt', '.log', '.csv', '.tsv', '.json', '.xml', '.yaml', '.yml', '.ini', '.conf', '.cfg',
    '.pdf', '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg',
    '.xlsx', '.xls', '.xlsm', '.docx', '.doc', '.pptx', '.ppt', '.vsdx', '.vsd', '.htm', '.html', '.zip')
$script:imageExt = @('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.ico', '.webp')

# 그림은 화면 밖(core\Work.psm1)에서 읽고, 읽은 바이트로 화면에서 그린다. 응답 없는 공유 폴더의 그림도 그리기를 멈추지 않는다
$script:imageWaitMs = 150        # 그리기를 끝내기 전에 그림을 기다리는 시간. 로컬 그림은 이 안에 읽혀 자리가 바뀌지 않는다
$script:imageTimeoutMs = 10000   # 이 시간 안에 못 읽으면 「응답하지 않음」으로 둔다
$script:imageMaxBytes = 64MB     # 이보다 큰 그림 파일은 그리지 않는다
$script:imageParallel = 6        # 한 번에 읽는 그림 수. 나머지는 차례를 기다린다 (그림이 많은 글도 스레드가 한꺼번에 늘지 않게)
$script:imageQueue = [Collections.Generic.List[object]]::new()   # 읽을 차례를 기다리는 그림 자리
$script:imageActive = [Collections.Generic.List[object]]::new()  # 읽고 있는 그림 작업
$script:imageSlowKeys = [Collections.Generic.HashSet[string]]::new()   # 기다리는 시간 안에 못 읽은 곳(드라이브 · 공유). 다음 그리기에서는 기다리지 않는다
# 그림 하나 읽기: .NET 호출 하나라서 스레드 풀에서 바로 부른다 (없으면 FileNotFound). 검사가 느린 경로를 흉내 내려고 바꿔 끼운다 (경로 → New-WtCall)
$script:imageCall = { param($path) New-WtCall ([IO.File]) ReadAllBytes $path }

# ---- 등록
<#
코드 블록 그리기 등록
  Language   ```뒤에 쓰는 이름 (여러 개 가능)
  Label      코드 블록 머리에 보일 이름
  Render     { param($code) ... } → 화면 요소 하나. 못 그리면 throw → 원문을 코드 블록으로 보여 준다
  Remeasure  글자 크기를 바꾸면 다시 그린다 (글자 크기를 재서 배치하는 그림)
#>
function Register-WtMarkdownCodeRenderer {
    param(
        [Parameter(Mandatory)][string[]]$Language,
        [Parameter(Mandatory)][scriptblock]$Render,
        [string]$Label = '',
        [switch]$Remeasure
    )
    foreach ($l in $Language) {
        $script:codeRenderers[$l.ToLowerInvariant()] = @{ Label = $(if ($Label) { $Label } else { $l }); Render = $Render; Remeasure = [bool]$Remeasure }
    }
}

<#
콜아웃 종류 등록. > [!종류] 제목
  Color  Theme.psm1의 Callout.<Color> · Callout.<Color>Bg (Blue · Teal · Green · Orange · Red · Purple · Gray)
  Icon   Segoe 아이콘 글꼴 글자 코드
#>
function Register-WtMarkdownCallout {
    param(
        [Parameter(Mandatory)][string]$Kind,
        [Parameter(Mandatory)][string]$Color,
        [Parameter(Mandatory)][int]$Icon,
        [string[]]$Aliases = @()
    )
    $c = @{ Kind = $Kind; Color = $Color; Icon = $Icon }
    foreach ($k in @($Kind) + $Aliases) { $script:callouts[$k.ToLowerInvariant()] = $c }
}

# Obsidian 기본 콜아웃 (GitHub의 > [!NOTE] · [!TIP] · [!IMPORTANT] · [!WARNING] · [!CAUTION]도 여기에 들어 있다)
Register-WtMarkdownCallout -Kind 'note' -Color 'Blue' -Icon 0xE70F
Register-WtMarkdownCallout -Kind 'abstract' -Color 'Teal' -Icon 0xE8A5 -Aliases 'summary', 'tldr'
Register-WtMarkdownCallout -Kind 'info' -Color 'Blue' -Icon 0xE946
Register-WtMarkdownCallout -Kind 'todo' -Color 'Blue' -Icon 0xE73A
Register-WtMarkdownCallout -Kind 'tip' -Color 'Teal' -Icon 0xEA80 -Aliases 'hint', 'important'
Register-WtMarkdownCallout -Kind 'success' -Color 'Green' -Icon 0xE73E -Aliases 'check', 'done'
Register-WtMarkdownCallout -Kind 'question' -Color 'Orange' -Icon 0xE9CE -Aliases 'help', 'faq'
Register-WtMarkdownCallout -Kind 'warning' -Color 'Orange' -Icon 0xE7BA -Aliases 'caution', 'attention'
Register-WtMarkdownCallout -Kind 'failure' -Color 'Red' -Icon 0xE711 -Aliases 'fail', 'missing'
Register-WtMarkdownCallout -Kind 'danger' -Color 'Red' -Icon 0xEA39 -Aliases 'error'
Register-WtMarkdownCallout -Kind 'bug' -Color 'Red' -Icon 0xEBE8
Register-WtMarkdownCallout -Kind 'example' -Color 'Purple' -Icon 0xE8FD
Register-WtMarkdownCallout -Kind 'quote' -Color 'Gray' -Icon 0xE8BD -Aliases 'cite'

# ---- 글 → 모델 (WPF 없이)
<#
모델
  블록: @{ T = 'heading' (Level, Inl, Text) | 'para' (Inl) | 'list' (Ordered, Start, Loose, Items[@{ Task; Blocks; Line }])
             | 'quote' (Blocks) | 'callout' (Kind, Color, Icon, Title[인라인], Fold '' · '+' · '-', Blocks)
             | 'code' (Lang, Text) | 'math' (Text) | 'hr' | 'html' (Text) | 'table' (Align[], Rows[@{ Header; Cells[블록[]] }])
             | 'props' (Items[@{ Key; Value }]) | 'footnotes' (Items[@{ Order; Blocks }]); Line = 원문 줄 번호(1부터) }
  인라인: @{ T = 'text' (Text) | 'soft'(줄바꿈 한 번) | 'br' | 'em' · 'strong' · 'del' · 'mark' · 'sup' · 'sub' · 'ins' · 'span' (Inl)
             | 'code' (Text) | 'math' (Text) | 'link' (Kind, Target, Url, Title, Inl) | 'image' (Url, Alt, Width)
             | 'tag' (Text) | 'fn' · 'fnback' (Order) | 'task' (Checked) }
  링크 Kind: url · file · wiki · anchor(같은 문서 안 제목 · 각주)
#>
function ConvertTo-WtMarkdownModel([AllowEmptyString()][string]$Text) {
    $src = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    $doc = [Markdig.Markdown]::Parse($src, (Get-WtMarkdownPipeline))
    $ctx = @{ Src = $src; Headings = [Collections.Generic.List[object]]::new() }
    $blocks = ConvertFrom-WtMdBlocks $doc $ctx
    @{ Blocks = $blocks; Headings = $ctx.Headings.ToArray() }
}

<#
블록 단위 (글을 고치면서 블록 하나씩 바꿔 그리는 화면용. 메모 편집기가 쓴다)
  Get-WtMarkdownUnits $text [-LineOffset n] → 단위 배열. 단위 = @{ Start; End; Kind; Depth; Last; Text; ListId }
    Start · End  원문 줄 번호(0부터, End는 들지 않음). 블록 사이의 빈 줄은 어느 단위에도 들지 않는다.
                 -LineOffset을 주면 그만큼 더한다(글 일부만 다시 나눌 때)
    Kind         heading · para · list-item · quote · callout · code · math · hr · html · table · props · raw
                 raw = 그리면 보이지 않는 줄(링크 정의 · 주석 · 각주 정의 등). 원문을 흐리게 보여 준다
    Depth        목록 항목의 깊이. 목록 항목은 항목 하나씩 단위가 되고, 안쪽 목록도 따로 단위가 된다
    Last         목록 항목: 목록의 마지막 줄인지 (아래 여백)
    Text         단위의 원문 (줄바꿈은 \n). 그린 것을 다시 쓸지 비교할 때 쓴다
  그릴 모델은 나눌 때 만들지 않고 New-WtMarkdownUnitSection이 그릴 때 만든다 (긴 글을 빨리 나누려고).
#>
function Get-WtMarkdownUnits([AllowEmptyString()][string]$Text, [int]$LineOffset = 0) {
    $src = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    # 글 일부(가운데)를 나눌 때는 앞에 빈 줄을 하나 붙인다. 맨 앞 ---를 머리말(속성)로 읽지 않게
    $pad = 0
    if ($LineOffset -gt 0) { $src = "`n" + $src; $pad = 1 }
    $lines = $src -split "`n"
    $starts = [int[]]::new($lines.Count)
    $pos = 0
    for ($i = 0; $i -lt $lines.Count; $i++) { $starts[$i] = $pos; $pos += $lines[$i].Length + 1 }
    $doc = [Markdig.Markdown]::Parse($src, (Get-WtMarkdownPipeline))
    $LineOffset -= $pad
    $ctx = @{ Src = $src; Headings = [Collections.Generic.List[object]]::new(); Starts = $starts; Lines = $lines; Offset = $LineOffset }
    $units = [Collections.Generic.List[object]]::new()
    foreach ($b in $doc) { Add-WtMdUnitsOf $units $b $ctx 0 }

    # 어느 단위에도 들지 않은 글 줄(링크 정의 · HTML 주석 등)은 raw 단위로 채운다. 그래야 모든 줄을 고칠 수 있다
    $covered = [bool[]]::new($lines.Count)
    foreach ($u in $units) { for ($l = $u.Start; $l -lt $u.End; $l++) { $covered[$l] = $true } }
    $l = 0
    while ($l -lt $lines.Count) {
        if ($covered[$l] -or -not $lines[$l].Trim()) { $l++; continue }
        $s = $l
        while ($l -lt $lines.Count -and -not $covered[$l] -and $lines[$l].Trim()) { $l++ }
        $units.Add((New-WtMdUnit 'raw' $s $l $null $ctx))
    }
    $sorted = @($units | Sort-Object { $_.Start })
    # 겹치는 단위는 앞 단위를 뒤 단위 시작에서 자른다 (예: 바로 아래 표가 붙은 문단 — Markdig이 문단 범위를 표까지 잡는다)
    for ($i = 0; $i + 1 -lt $sorted.Count; $i++) {
        $u = $sorted[$i]; $n = $sorted[$i + 1]
        if ($u.End -gt $n.Start -and $n.Start -gt $u.Start) {
            $u.End = $n.Start
            $u.Text = ($lines[$u.Start..($u.End - 1)]) -join "`n"
        }
    }
    # 목록 항목의 아래 여백: 다음 단위가 이어지는 목록 항목이 아니면 목록 끝
    for ($i = 0; $i -lt $sorted.Count; $i++) {
        $u = $sorted[$i]
        if ($u.Kind -ne 'list-item') { continue }
        $next = if ($i + 1 -lt $sorted.Count) { $sorted[$i + 1] } else { $null }
        $u.Last = -not ($next -and $next.Kind -eq 'list-item' -and $next.ListId -eq $u.ListId)
    }
    if ($LineOffset) { foreach ($u in $sorted) { $u.Start += $LineOffset; $u.End += $LineOffset } }
    # Base = 나눌 때의 첫 줄. 모델의 줄 번호(Line)는 이 기준이라, 단위가 나중에 아래로 밀려도 Start - Base로 옮겨 쓴다
    foreach ($u in $sorted) { $u.Base = $u.Start }
    , $sorted
}

# 단위. Md = Markdig 블록(그릴 때 모델로 바꿈), Own = 목록 항목에서 안쪽 목록을 뺀 자식들
function New-WtMdUnit([string]$Kind, [int]$Start, [int]$End, $Md, $Ctx, [int]$Depth = 0) {
    $text = ($Ctx.Lines[$Start..($End - 1)]) -join "`n"
    @{ Kind = $Kind; Start = $Start; End = $End; Md = $Md; Ctx = $Ctx; Depth = $Depth; Last = $true; Text = $text; ListId = 0; Block = $null }
}

# 단위의 그릴 모델 (처음 부를 때 만든다). 줄 번호(모델의 Line)는 나눈 글 기준에 LineOffset을 더한 것
function Get-WtMdUnitModel($Unit) {
    if ($Unit.Block -or $Unit.Kind -eq 'raw' -or -not $Unit.Md) { return $Unit.Block }
    $ctx = $Unit.Ctx
    if ($Unit.Kind -eq 'list-item') {
        $li = $Unit.Md
        $blocks = ConvertFrom-WtMdBlocks $Unit.Own $ctx
        $task = $null
        if ($blocks.Count -and $blocks[0].T -eq 'para' -and $blocks[0].Inl.Count -and $blocks[0].Inl[0].T -eq 'task') {
            $task = [bool]$blocks[0].Inl[0].Checked
            $rest = @($blocks[0].Inl | Select-Object -Skip 1)
            if ($rest.Count -and $rest[0].T -eq 'text') { $rest[0].Text = $rest[0].Text.TrimStart() }
            $blocks[0].Inl = $rest
        }
        $list = $Unit.List
        $start = 1
        if ($list.IsOrdered) {
            if ($li.Order) { $start = [int]$li.Order } else { [void][int]::TryParse([string]$list.OrderedStart, [ref]$start) }
        }
        $line = $li.Line + 1 + [int]$ctx.Offset
        $Unit.Block = @{ T = 'list'; Ordered = [bool]$list.IsOrdered; Start = $start; Loose = [bool]$list.IsLoose; Items = @(@{ Task = $task; Blocks = $blocks; Line = $line }); Line = $line }
    } else {
        $Unit.Block = ConvertFrom-WtMdBlock $Unit.Md $ctx
    }
    # 모델을 만들었으면 글 전체 · 구문 트리를 놓아준다 (그린 Section이 단위를 오래 붙잡는다)
    $Unit.Md = $null; $Unit.Ctx = $null; $Unit.Own = $null; $Unit.List = $null
    $Unit.Block
}

# Markdig 블록이 차지하는 줄 범위 (끝 줄 포함 안 함)
function Get-WtMdBlockLines($B, $Ctx) {
    $start = [Math]::Max(0, [int]$B.Line)
    $endChar = [Math]::Max($B.Span.Start, $B.Span.End)
    $i = [array]::BinarySearch($Ctx.Starts, [int]$endChar)
    if ($i -lt 0) { $i = (-bnot $i) - 1 }
    $end = [Math]::Max($start + 1, $i + 1)
    # 닫히지 않은 코드 블록은 Span이 여는 줄에서 끝난다. 내용 줄의 마지막 줄까지 넓힌다
    if ($B -is [Markdig.Syntax.LeafBlock] -and $B.Lines.Count -gt 0) {
        $end = [Math]::Max($end, [int]$B.Lines.Lines[$B.Lines.Count - 1].Line + 1)
    }
    @($start, [Math]::Min($end, $Ctx.Lines.Count))
}

function Add-WtMdUnitsOf($Units, $B, $Ctx, [int]$Depth, [int]$ListId = 0) {
    $type = $B.GetType().Name
    if ($type -in 'LinkReferenceDefinitionGroup', 'FootnoteGroup', 'BlankLineBlock') { return }   # 원문 위치가 흩어져 있어 raw로 채운다
    if ($B.Span.End -lt $B.Span.Start) { return }
    $range = Get-WtMdBlockLines $B $Ctx
    if ($type -eq 'ListBlock') {
        $id = [int]$B.Span.Start + 1
        if ($Depth -gt 0) { $id = $ListId }
        foreach ($li in $B) { Add-WtMdListItemUnits $Units $B $li $Ctx $Depth $id }
        return
    }
    # 종류는 Markdig 블록 종류와 원문만 보고 정한다 (모델은 그릴 때)
    $text = ($Ctx.Lines[$range[0]..($range[1] - 1)]) -join "`n"
    $kind = switch ($type) {
        'HeadingBlock' { 'heading' }
        'ParagraphBlock' {
            # 보이는 글이 없는 문단(%%주석%%만 있는 줄 등)은 raw로 보여 준다
            if (-not ($text -replace '%%[\s\S]*?%%', '').Trim()) { 'raw' } else { 'para' }
        }
        'QuoteBlock' { if ($text -match '^\s*>\s*\[![A-Za-z][\w-]*\]') { 'callout' } else { 'quote' } }
        'FencedCodeBlock' { 'code' }
        'CodeBlock' { 'code' }
        'MathBlock' { 'math' }
        'ThematicBreakBlock' { 'hr' }
        'HtmlBlock' {
            $plain = ($text -replace '<br\s*/?>', ' ' -replace '<[^>]+>', '').Trim()
            if ($text.TrimStart().StartsWith('<!--') -or -not $plain) { 'raw' } else { 'html' }
        }
        'Table' { 'table' }
        'YamlFrontMatterBlock' { 'props' }
        default { 'raw' }
    }
    # $(if …) · $x = if …로 넘기면 Markdig 블록(자식 목록)이 펼쳐진다. 변수에 바로 넣는다
    $md = $null
    if ($kind -ne 'raw') { $md = $B }
    $Units.Add((New-WtMdUnit $kind $range[0] $range[1] $md $Ctx $Depth))
}

# 목록 항목 하나 = 단위 하나. 안쪽 목록이 항목 끝에만 있으면 따로 나눠 Depth+1로, 아니면 항목 통째로
function Add-WtMdListItemUnits($Units, $List, $Li, $Ctx, [int]$Depth, [int]$ListId) {
    $children = @($Li)
    $firstNested = -1
    for ($i = 0; $i -lt $children.Count; $i++) { if ($children[$i].GetType().Name -eq 'ListBlock') { $firstNested = $i; break } }
    $split = $firstNested -ge 1
    if ($split) { for ($i = $firstNested; $i -lt $children.Count; $i++) { if ($children[$i].GetType().Name -ne 'ListBlock') { $split = $false } } }
    # if 식으로 받으면 자식이 하나일 때 배열이 풀린다. 그 자식이 목록 · 인용이면 그 안의 항목을 자식으로 읽어 글이 빠진다(- - 글)
    $own = $children
    if ($split) { $own = @($children[0..($firstNested - 1)]) }
    $range = Get-WtMdBlockLines $Li $Ctx
    $end = if ($split) { (Get-WtMdBlockLines $children[$firstNested] $Ctx)[0] } else { $range[1] }
    # 항목 안 빈 줄은 단위에 넣지 않는다 (뒤쪽 빈 줄 떼기)
    while ($end - 1 -gt $range[0] -and -not $Ctx.Lines[$end - 1].Trim()) { $end-- }
    $u = New-WtMdUnit 'list-item' $range[0] $end $Li $Ctx $Depth
    $u.ListId = $ListId
    $u.List = $List
    $u.Own = $own
    # 편집 보기는 항목을 따로 그리므로 구문 트리를 놓기 전에 부모 번호를 기록한다.
    if ($Depth -gt 0 -and $List.IsOrdered) {
        $ancestor = $List.Parent
        $prefix = ''
        while ($ancestor -is [Markdig.Syntax.ListItemBlock] -and $ancestor.Parent.IsOrdered) {
            $prefix = "$([Math]::Max(1, [int]$ancestor.Order)).$prefix"
            $ancestor = $ancestor.Parent.Parent
        }
        $u.ParentNumber = $prefix
    }
    $Units.Add($u)
    if ($split) {
        for ($i = $firstNested; $i -lt $children.Count; $i++) { Add-WtMdUnitsOf $Units $children[$i] $Ctx ($Depth + 1) $ListId }
    }
}

# Markdig는 PowerShell 7에 들어 있다 (ConvertFrom-Markdown이 쓰는 것). 처음 한 번 불러와서 쓸 확장만 켠다.
function Get-WtMarkdownPipeline {
    if (-not $script:pipeline) {
        if (-not ('Markdig.Markdown' -as [type])) { [void](ConvertFrom-Markdown -InputObject ' ') }
        $ext = [Markdig.MarkdownExtensions]
        $b = [Markdig.MarkdownPipelineBuilder]::new()
        $b = $ext::UseYamlFrontMatter($b)
        $b = $ext::UsePipeTables($b)
        $b = $ext::UseTaskLists($b)
        $b = $ext::UseEmphasisExtras($b, [Markdig.Extensions.EmphasisExtras.EmphasisExtraOptions]'Strikethrough, Marked')
        $b = $ext::UseAutoLinks($b)
        $b = $ext::UseFootnotes($b)
        $b = $ext::UseMathematics($b)
        $script:pipeline = $b.Build()
    }
    $script:pipeline
}

function ConvertFrom-WtMdBlocks($Container, $Ctx) {
    $out = [Collections.Generic.List[object]]::new()
    foreach ($b in $Container) {
        $m = ConvertFrom-WtMdBlock $b $Ctx
        if ($m) { $out.Add($m) }
    }
    , $out.ToArray()
}

function Get-WtMdLines($Block) { ([string]$Block.Lines.ToString()).Replace("`r", '').TrimEnd("`n") }

function ConvertFrom-WtMdBlock($B, $Ctx) {
    $line = $B.Line + 1
    switch ($B.GetType().Name) {
        'HeadingBlock' {
            $inl = ConvertFrom-WtMdInlines $B.Inline $Ctx
            $text = Get-WtMdInlineText $inl
            $Ctx.Headings.Add(@{ Level = $B.Level; Text = $text; Line = $line })
            return @{ T = 'heading'; Level = $B.Level; Inl = $inl; Text = $text; Line = $line }
        }
        'ParagraphBlock' { return @{ T = 'para'; Inl = (ConvertFrom-WtMdInlines $B.Inline $Ctx); Line = $line } }
        'ListBlock' { return ConvertFrom-WtMdList $B $Ctx }
        'QuoteBlock' { return ConvertFrom-WtMdQuote $B $Ctx }
        'MathBlock' { return @{ T = 'math'; Text = (Get-WtMdLines $B); Line = $line } }
        'FencedCodeBlock' { return @{ T = 'code'; Lang = ([string]$B.Info).Trim(); Text = (Get-WtMdLines $B); Line = $line } }
        'CodeBlock' { return @{ T = 'code'; Lang = ''; Text = (Get-WtMdLines $B); Line = $line } }
        'ThematicBreakBlock' { return @{ T = 'hr'; Line = $line } }
        'HtmlBlock' {
            $raw = Get-WtMdLines $B
            if ($raw.TrimStart().StartsWith('<!--')) { return $null }
            # HTML은 그리지 않는다. <br>은 줄바꿈으로, 나머지 태그는 빼고 글자만 보인다
            $text = [Net.WebUtility]::HtmlDecode(($raw -replace '<br\s*/?>', "`n" -replace '<[^>]+>', '')).Trim()
            if (-not $text) { return $null }
            return @{ T = 'html'; Text = $text; Line = $line }
        }
        'Table' { return ConvertFrom-WtMdTable $B $Ctx }
        'YamlFrontMatterBlock' { return ConvertFrom-WtMdFrontMatter (Get-WtMdLines $B) }
        'FootnoteGroup' {
            $items = foreach ($fn in $B) { @{ Order = $fn.Order; Blocks = (ConvertFrom-WtMdBlocks $fn $Ctx) } }
            return @{ T = 'footnotes'; Items = @($items); Line = $line }
        }
    }
    $null   # 링크 정의 등 보이지 않는 블록
}

function ConvertFrom-WtMdList($B, $Ctx) {
    $items = [Collections.Generic.List[object]]::new()
    $start = 1
    if ($B.IsOrdered) { [void][int]::TryParse([string]$B.OrderedStart, [ref]$start) }
    $gaps = $false
    foreach ($li in $B) {
        $blocks = ConvertFrom-WtMdBlocks $li $Ctx
        $task = $null
        if ($blocks.Count -and $blocks[0].T -eq 'para' -and $blocks[0].Inl.Count -and $blocks[0].Inl[0].T -eq 'task') {
            $task = [bool]$blocks[0].Inl[0].Checked
            $rest = @($blocks[0].Inl | Select-Object -Skip 1)
            if ($rest.Count -and $rest[0].T -eq 'text') { $rest[0].Text = $rest[0].Text.TrimStart() }
            $blocks[0].Inl = $rest
        }
        if ($B.IsOrdered -and $li.Order -ne $start + $items.Count) { $gaps = $true }
        $items.Add(@{ Task = $task; Blocks = $blocks; Line = $li.Line + 1; Order = $li.Order })
    }
    @{ T = 'list'; Ordered = [bool]$B.IsOrdered; Start = $start; Gaps = $gaps; Loose = [bool]$B.IsLoose; Items = $items.ToArray(); Line = $B.Line + 1 }
}

# 인용 블록. 첫 줄이 [!종류]이면 콜아웃 (Obsidian · GitHub)
function ConvertFrom-WtMdQuote($B, $Ctx) {
    $blocks = ConvertFrom-WtMdBlocks $B $Ctx
    $first = $null
    foreach ($c in $B) { $first = $c; break }
    if (-not $first -or $first.GetType().Name -ne 'ParagraphBlock' -or -not $blocks.Count) {
        return @{ T = 'quote'; Blocks = $blocks; Line = $B.Line + 1 }
    }
    $start = $first.Span.Start
    $end = $Ctx.Src.IndexOf("`n", $start)
    $head = if ($end -lt 0) { $Ctx.Src.Substring($start) } else { $Ctx.Src.Substring($start, $end - $start) }
    $m = [regex]::Match($head, '^\[!([A-Za-z][\w-]*)\]([+-]?)')
    if (-not $m.Success) { return @{ T = 'quote'; Blocks = $blocks; Line = $B.Line + 1 } }

    # 첫 문단을 첫 줄(제목)과 나머지(본문)로 나눈다
    $title = [Collections.Generic.List[object]]::new()
    $body = [Collections.Generic.List[object]]::new()
    $inBody = $false
    foreach ($x in $blocks[0].Inl) {
        if (-not $inBody -and $x.T -in 'soft', 'br') { $inBody = $true; continue }
        if ($inBody) { $body.Add($x) } else { $title.Add($x) }
    }
    if ($title.Count -and $title[0].T -eq 'text') { $title[0].Text = $title[0].Text -replace '^\s*\[![^\]]*\][+-]?\s*', '' }
    if ($title.Count -and $title[$title.Count - 1].T -eq 'text') { $title[$title.Count - 1].Text = $title[$title.Count - 1].Text.TrimEnd() }
    $title = @($title | Where-Object { -not ($_.T -eq 'text' -and -not $_.Text) })

    $raw = $m.Groups[1].Value.ToLowerInvariant()
    $info = $script:callouts[$raw]
    if (-not $info) { $info = $script:callouts['note'] }
    if (-not $title.Count) {
        $name = [Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($raw)
        $title = @(@{ T = 'text'; Text = $name })
    }
    $rest = [Collections.Generic.List[object]]::new()
    if ($body.Count) { $rest.Add(@{ T = 'para'; Inl = $body.ToArray(); Line = $blocks[0].Line + 1 }) }
    for ($i = 1; $i -lt $blocks.Count; $i++) { $rest.Add($blocks[$i]) }
    @{
        T = 'callout'; Kind = $info.Kind; Raw = $raw; Color = $info.Color; Icon = $info.Icon
        Title = $title; Fold = $m.Groups[2].Value; Blocks = $rest.ToArray(); Line = $B.Line + 1
    }
}

function ConvertFrom-WtMdTable($B, $Ctx) {
    $align = @(foreach ($cd in $B.ColumnDefinitions) {
            switch ([string]$cd.Alignment) { 'Left' { 'left' } 'Center' { 'center' } 'Right' { 'right' } default { '' } }
        })
    $rows = [Collections.Generic.List[object]]::new()
    $n = 0
    foreach ($row in $B) {
        $cells = [Collections.Generic.List[object]]::new()
        foreach ($cell in $row) { $cells.Add((ConvertFrom-WtMdBlocks $cell $Ctx)) }
        $rows.Add(@{ Header = [bool]$row.IsHeader; Cells = $cells.ToArray() })
        $n = [Math]::Max($n, $cells.Count)
    }
    # Markdig는 끝의 | 뒤에 빈 열 정의를 하나 더 둔다
    if ($align.Count -gt $n) { $align = @($align | Select-Object -First $n) }
    @{ T = 'table'; Align = $align; Rows = $rows.ToArray(); Line = $B.Line + 1 }
}

# 맨 앞 --- 사이의 속성(YAML). 'key: 값', 'key: [a, b]', 그리고 아래에 '- 값'을 늘어놓은 목록만 읽는다.
function ConvertFrom-WtMdFrontMatter([string]$Raw) {
    $items = [Collections.Generic.List[object]]::new()
    $cur = $null
    foreach ($l in ($Raw -split "`n")) {
        if ($l -match '^\s*(---|\.\.\.)\s*$' -or -not $l.Trim() -or $l.TrimStart().StartsWith('#')) { continue }
        if ($l -match '^([^\s:#-][^:]*):\s*(.*)$') {
            $key = $Matches[1].Trim()
            $v = $Matches[2].Trim()
            if ($v -match '^\[(.*)\]$') { $v = (($Matches[1] -split ',') | ForEach-Object { $_.Trim().Trim('"', "'") }) -join ', ' }
            $cur = @{ Key = $key; Value = $v.Trim('"', "'") }
            $items.Add($cur)
        } elseif ($cur -and $l -match '^\s+-\s*(.*)$') {
            $v = $Matches[1].Trim().Trim('"', "'")
            $cur.Value = if ($cur.Value) { "$($cur.Value), $v" } else { $v }
        }
    }
    if (-not $items.Count) { return $null }
    @{ T = 'props'; Items = $items.ToArray(); Line = 1 }
}

# 이어진 글자 조각을 모았다가 Obsidian 문법을 읽는다. 줄바꿈 한 번(soft)도 글자 안에 넣어서 %%여러 줄 주석%%도 읽는다.
$script:obsidianRe = [regex]::new(
    '%%[\s\S]*?%%|(?<embed>!)?\[\[(?<target>[^\[\]|\n]+?)(?:\|(?<alias>[^\[\]\n]*))?\]\]|(?<=^|[\s(\[])#(?<tag>[\p{L}\p{N}_/-]*[\p{L}_/-][\p{L}\p{N}_/-]*)',
    [Text.RegularExpressions.RegexOptions]'Multiline, Compiled')

function ConvertFrom-WtMdInlines($Container, $Ctx) {
    $out = [Collections.Generic.List[object]]::new()
    if ($null -eq $Container) { return , $out.ToArray() }
    $buf = [Text.StringBuilder]::new()
    foreach ($i in $Container) {
        $name = $i.GetType().Name
        if ($name -eq 'LiteralInline') { [void]$buf.Append($i.Content.ToString()); continue }
        if ($name -eq 'HtmlEntityInline') { [void]$buf.Append($i.Transcoded.ToString()); continue }
        if ($name -eq 'LineBreakInline' -and -not $i.IsHard) { [void]$buf.Append("`n"); continue }
        if ($name -eq 'HtmlInline') {
            # <br>만 줄바꿈으로 쓰고, 다른 태그는 빼고 안의 글자만 보인다
            if ([string]$i.Tag -match '^<br\s*/?>$') {
                Add-WtMdText $out $buf
                $out.Add(@{ T = 'br' })
            }
            continue
        }
        Add-WtMdText $out $buf
        $m = ConvertFrom-WtMdInline $i $Ctx
        if ($m) { $out.Add($m) }
    }
    Add-WtMdText $out $buf
    , $out.ToArray()
}

function ConvertFrom-WtMdInline($I, $Ctx) {
    switch ($I.GetType().Name) {
        'EmphasisInline' {
            $kind = switch ("$($I.DelimiterChar)$($I.DelimiterCount)") {
                { $_ -in '*1', '_1' } { 'em' }
                { $_ -in '*2', '_2' } { 'strong' }
                '~2' { 'del' }
                '~1' { 'sub' }
                '=2' { 'mark' }
                '^1' { 'sup' }
                '+2' { 'ins' }
                default { 'span' }
            }
            return @{ T = $kind; Inl = (ConvertFrom-WtMdInlines $I $Ctx) }
        }
        'CodeInline' { return @{ T = 'code'; Text = [string]$I.Content } }
        'LinkInline' {
            $inl = ConvertFrom-WtMdInlines $I $Ctx
            if ($I.IsImage) { return New-WtMdImageModel ([string]$I.Url) (Get-WtMdInlineText $inl) }
            return New-WtMdLinkModel ([string]$I.Url) $inl ([string]$I.Title)
        }
        'AutolinkInline' {
            $url = if ($I.IsEmail) { "mailto:$($I.Url)" } else { [string]$I.Url }
            return New-WtMdLinkModel $url @(@{ T = 'text'; Text = [string]$I.Url })
        }
        'LineBreakInline' { return @{ T = 'br' } }
        'FootnoteLink' { return @{ T = $(if ($I.IsBackLink) { 'fnback' } else { 'fn' }); Order = $I.Footnote.Order } }
        'MathInline' { return @{ T = 'math'; Text = $I.Content.ToString() } }
        'TaskList' { return @{ T = 'task'; Checked = [bool]$I.Checked } }
    }
    if ($I -is [Markdig.Syntax.Inlines.ContainerInline]) { return @{ T = 'span'; Inl = (ConvertFrom-WtMdInlines $I $Ctx) } }
    @{ T = 'text'; Text = $I.ToString() }
}

# 모은 글자를 Obsidian 문법(위키 링크 · 태그 · 주석)과 줄바꿈으로 나눠 넣는다
function Add-WtMdText($Out, [Text.StringBuilder]$Buf) {
    if (-not $Buf.Length) { return }
    $text = $Buf.ToString()
    [void]$Buf.Clear()
    $pos = 0
    foreach ($m in $script:obsidianRe.Matches($text)) {
        if ($m.Index -gt $pos) { Add-WtMdPlain $Out $text.Substring($pos, $m.Index - $pos) }
        $pos = $m.Index + $m.Length
        if ($m.Groups['tag'].Success) {
            $Out.Add(@{ T = 'tag'; Text = $m.Groups['tag'].Value })
        } elseif ($m.Groups['target'].Success) {
            $target = $m.Groups['target'].Value.Trim()
            $alias = if ($m.Groups['alias'].Success) { $m.Groups['alias'].Value.Trim() } else { '' }
            $isImage = $script:imageExt -contains [IO.Path]::GetExtension($target).ToLowerInvariant()
            if ($m.Groups['embed'].Success -and $isImage) {
                $Out.Add((New-WtMdImageModel $target $(if ($alias) { "$target|$alias" } else { $target })))
                continue
            }
            $show = if ($alias) { $alias } elseif ($target.StartsWith('#')) { $target.Substring(1) } else { $target -replace '#', ' › ' }
            $kind = if ($target.StartsWith('#')) { 'anchor' } else { 'wiki' }
            $Out.Add(@{ T = 'link'; Kind = $kind; Target = $target.TrimStart('#'); Url = $target; Title = ''; Inl = @(@{ T = 'text'; Text = $show }) })
        }
        # %%주석%%은 보이지 않는다
    }
    if ($pos -lt $text.Length) { Add-WtMdPlain $Out $text.Substring($pos) }
}

function Add-WtMdPlain($Out, [string]$Text) {
    $parts = $Text -split "`n"
    for ($i = 0; $i -lt $parts.Count; $i++) {
        if ($i -gt 0) { $Out.Add(@{ T = 'soft' }) }
        if ($parts[$i]) { $Out.Add(@{ T = 'text'; Text = $parts[$i] }) }
    }
}

function Get-WtMdLinkKind([string]$Url) {
    if ($Url.StartsWith('#')) { return 'anchor' }
    if ($Url -match '^[A-Za-z]:[\\/]|^\\\\|^//|^file:') { return 'file' }   # //서버/공유: 메모 편집기가 UNC를 슬래시로 쓴다
    if ($Url -match '^[A-Za-z][A-Za-z0-9+.-]+:') { return 'url' }
    if ($Url -match '^www\.') { return 'url' }
    'file'
}

function New-WtMdLinkModel([string]$Url, $Inl, [string]$Title = '') {
    $kind = Get-WtMdLinkKind $Url
    $target = switch ($kind) {
        'anchor' { [uri]::UnescapeDataString($Url.Substring(1)) }
        'file' { [uri]::UnescapeDataString($Url) }
        default { if ($Url -match '^www\.') { "https://$Url" } else { $Url } }
    }
    if (-not @($Inl).Count) { $Inl = @(@{ T = 'text'; Text = $Url }) }
    @{ T = 'link'; Kind = $kind; Target = $target; Url = $Url; Title = $Title; Inl = @($Inl) }
}

# 그림. Obsidian처럼 대체 글 끝의 |300 또는 |300x200은 너비로 쓴다
function New-WtMdImageModel([string]$Url, [string]$Alt) {
    $width = 0
    if ($Alt -match '^(.*?)\|(\d+)(?:x\d+)?$') { $Alt = $Matches[1]; $width = [int]$Matches[2] }
    @{ T = 'image'; Url = $Url; Alt = $Alt; Width = $width }
}

# 인라인 목록의 글자만 (제목 이름표 · 대체 글 · 표 열 너비 계산용)
function Get-WtMdInlineText($Inl) {
    $sb = [Text.StringBuilder]::new()
    foreach ($x in @($Inl)) {
        if ($null -eq $x) { continue }
        switch ($x.T) {
            { $_ -in 'text', 'code', 'math' } { [void]$sb.Append($x.Text) }
            'tag' { [void]$sb.Append('#' + $x.Text) }
            { $_ -in 'soft', 'br' } { [void]$sb.Append(' ') }
            'image' { [void]$sb.Append($x.Alt) }
            default { if ($x.Inl) { [void]$sb.Append((Get-WtMdInlineText $x.Inl)) } }
        }
    }
    $sb.ToString()
}

function Get-WtMdBlocksText($Blocks) {
    (@($Blocks) | ForEach-Object { if ($_.Inl) { Get-WtMdInlineText $_.Inl } elseif ($_.Text) { $_.Text } }) -join ' '
}

# 제목 · 각주를 찾는 열쇠. 대소문자 · 띄어쓰기 · 기호를 무시한다 ([[#제목 이름]], (#제목-이름) 모두 같은 곳)
function Get-WtMdAnchorKey([string]$Text) { ($Text.ToLowerInvariant() -replace '[^\p{L}\p{N}]', '') }

$script:snippetReOptions = [Text.RegularExpressions.RegexOptions]'IgnoreCase, Compiled'
$script:snippetRe = @{
    Frontmatter = [regex]::new('\A---\n[\s\S]*?\n---(\n|\z)', $script:snippetReOptions)
    Comment     = [regex]::new('%%[\s\S]*?%%', $script:snippetReOptions)
    Fence       = [regex]::new('^(```|~~~)', $script:snippetReOptions)
    TableRule   = [regex]::new('^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$', $script:snippetReOptions)
    Hr          = [regex]::new('^([*_]\s*){3,}$', $script:snippetReOptions)
    Quote       = [regex]::new('^(>\s*)+', $script:snippetReOptions)
    Callout     = [regex]::new('^\[![\w-]+\][+-]?\s*', $script:snippetReOptions)
    Heading     = [regex]::new('^#{1,6}\s+', $script:snippetReOptions)
    FootnoteDef = [regex]::new('^\[\^[^\]]+\]:\s*', $script:snippetReOptions)
    ListMarker  = [regex]::new('^([-*+]|\d+[.)])\s+(\[[ xX]\]\s+)?', $script:snippetReOptions)
    WikiEmbed   = [regex]::new('!\[\[[^\]]*\]\]', $script:snippetReOptions)
    WikiAlias   = [regex]::new('\[\[([^\]|]+)\|([^\]]+)\]\]', $script:snippetReOptions)
    WikiLink    = [regex]::new('\[\[#?([^\]]+)\]\]', $script:snippetReOptions)
    MdImage     = [regex]::new('!\[([^\]]*)\]\([^)]*\)', $script:snippetReOptions)
    MdLink      = [regex]::new('\[([^\]]*)\]\([^)]*\)', $script:snippetReOptions)
    FootnoteRef = [regex]::new('\[\^[^\]]+\]', $script:snippetReOptions)
    EmphStrong  = [regex]::new('(\*\*|__|~~|==)(.+?)\1', $script:snippetReOptions)
    EmphItalic  = [regex]::new('(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])', $script:snippetReOptions)
    InlineCode  = [regex]::new('`([^`]*)`', $script:snippetReOptions)
    HtmlTag     = [regex]::new('<[^>]+>', $script:snippetReOptions)
    TablePipe   = [regex]::new('\s*\|\s*', $script:snippetReOptions)
    MultiSpace  = [regex]::new('\s{3,}', $script:snippetReOptions)
}

<#
목록 한 줄 요약용: 마크다운 기호를 떼고 줄을 ' · '로 잇는다. 전체를 읽지 않고 줄 단위로 빠르게 처리한다.
#>
function Get-WtMarkdownSnippet([AllowEmptyString()][string]$Text, [int]$MaxLength = 300) {
    if (-not $Text) { return '' }
    $re = $script:snippetRe
    $t = $Text.Replace("`r", '')
    $t = $re.Frontmatter.Replace($t, '')
    $t = $re.Comment.Replace($t, '')
    $length = 0
    $lines = foreach ($line in $t.Split([char]"`n")) {
        $l = $line.Trim()
        if (-not $l) { continue }
        if ($re.Fence.IsMatch($l)) { continue }
        if ($l.Contains('-') -and $re.TableRule.IsMatch($l)) { continue }   # 표 구분 줄 · 가로줄
        if ($re.Hr.IsMatch($l)) { continue }
        $l = $re.Quote.Replace($l, '')
        $l = $re.Callout.Replace($l, '')
        $l = $re.Heading.Replace($l, '')
        $l = $re.FootnoteDef.Replace($l, '')
        $l = $re.ListMarker.Replace($l, '')
        $l = $re.WikiLink.Replace($re.WikiAlias.Replace($re.WikiEmbed.Replace($l, ''), '$2'), '$1')
        $l = $re.FootnoteRef.Replace($re.MdLink.Replace($re.MdImage.Replace($l, ''), '$1'), '')
        $l = $re.InlineCode.Replace($re.EmphItalic.Replace($re.EmphStrong.Replace($l, '$2'), '$1'), '$1')
        $l = [Net.WebUtility]::HtmlDecode($re.HtmlTag.Replace($l, ' '))
        if ($l.StartsWith('|')) { $l = $re.TablePipe.Replace($l.Trim('|'), '  ') }
        $l = $re.MultiSpace.Replace($l, '  ').Trim()
        if ($l) {
            $l
            $length += $l.Length + 3   # 줄 사이의 ' · '까지 센다
            if ($MaxLength -ge 0 -and $length - 3 -ge $MaxLength) { break }
        }
    }
    $s = @($lines) -join ' · '
    if ($s.Length -gt $MaxLength) { $s = $s.Substring(0, $MaxLength) }
    $s
}

# ---- 모델 → WPF
<#
마크다운 보기 요소(읽기 전용 RichTextBox)를 만든다. 글은 Set-WtMarkdownText로 넣는다.
  -Scroll            스스로 스크롤한다 (남는 높이를 채우는 자리). 없으면 글 높이만큼 커진다 (바깥이 스크롤하는 자리)
  -OnLink            { param($link) ... $true } 링크 · 위키 링크 · 태그를 눌렀을 때. 이게 있으면 #태그도 누를 수 있게 그린다
  -OnTask            { param($line) ... } 할 일 체크 표시를 눌렀을 때 (그 항목의 원문 줄 번호). 없으면 체크 표시는 누를 수 없다
  -BaseDir           상대 경로의 기준 폴더
  -StrictLineBreaks  줄바꿈 한 번은 이어 붙인다 (표준 마크다운). 없으면 Obsidian 기본값처럼 줄을 바꾼다
#>
function New-WtMarkdownView {
    param([switch]$Scroll, [scriptblock]$OnLink, [scriptblock]$OnTask, [string]$BaseDir = '', [switch]$StrictLineBreaks)
    $v = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $v 'Md.View'
    $v.IsReadOnly = $true
    $v.IsDocumentEnabled = $true
    $v.VerticalScrollBarVisibility = if ($Scroll) { 'Auto' } else { 'Disabled' }
    $v.Tag = @{
        Text = ''; BaseDir = $BaseDir; OnLink = $OnLink; OnTask = $OnTask; Strict = [bool]$StrictLineBreaks
        Anchors = @{}; HeadingBlocks = @{}; Remeasure = $false; Error = $null; ListDepth = 0
        Images = [Collections.Generic.List[object]]::new()   # 이번에 그리면서 읽기 시작한 그림 (끝내기 전에 잠깐 기다린다)
        TableFocus = $true     # 표 칸 안쪽 상자가 포커스를 받는가 (New-WtMdTableBox). 그린 뒤 바꾸면 다음에 그리는 표부터
        SelectionBox = $null   # Select-WtMarkdownRange가 마지막으로 고른 상자 (보기 또는 표 칸)
        Tables = [Collections.Generic.List[object]]::new()   # 고를 수 있는 표 칸 블록 (TableFocus일 때만 모음, 선택 색 맞추기)
        Drag = $null           # 끌어 고르기: @{ Anchor = 누른 자리; Cross = 표 경계를 넘었나 }
        TableKey = $null       # { param($holder) 키 } 표마다 가로 위치를 기억할 때 (메모 편집 보기). 없으면 기억하지 않음
        TableScroll = @{}      # 키 → 가로 위치
    }
    for ($i = $script:views.Count - 1; $i -ge 0; $i--) { if (-not $script:views[$i].IsAlive) { $script:views.RemoveAt($i) } }
    $script:views.Add([WeakReference]::new($v))
    $v.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Set-WtDocumentTablesLayout $s } })
    $v.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
        param($s, $e)
        if ($e.ViewportWidthChange -ne 0 -and [object]::ReferenceEquals($e.OriginalSource, (Get-WtVisualChild $s ([Windows.Controls.ScrollViewer])))) { Set-WtDocumentTablesLayout $s }
    })
    [Windows.Input.CommandManager]::AddPreviewExecutedHandler($v, [Windows.Input.ExecutedRoutedEventHandler]{ param($s, $e) Invoke-WtMdCopy $s $e })
    # 끌어 고르기가 표 칸을 지나거나 표 칸에서 시작 · 끝나면 칸 글도 고른다(선택 색). 표 칸과 바깥 상자가 처리한 이벤트도 받는다
    # 표 칸 상자의 선택 변경도 이 보기로 올라오므로(같은 라우팅 이벤트) 바깥 상자 자신의 것만 받는다
    $v.Add_SelectionChanged({ param($s, $e) if ([object]::ReferenceEquals($e.OriginalSource, $s)) { Sync-WtMdTableSelection $s } })
    $v.Add_PreviewMouseLeftButtonDown({ param($s, $e) Start-WtMdDrag $s $e })
    $v.AddHandler([Windows.UIElement]::MouseMoveEvent, [Windows.Input.MouseEventHandler]{ param($s, $e) Update-WtMdDrag $s $e }, $true)
    $v.AddHandler([Windows.UIElement]::MouseLeftButtonUpEvent, [Windows.Input.MouseButtonEventHandler]{ param($s, $e) Stop-WtMdDrag $s }, $true)
    $v
}

function Set-WtMarkdownText {
    param([Parameter(Mandatory)]$View, [AllowEmptyString()][string]$Text, [string]$BaseDir)
    $st = $View.Tag
    $st.Text = [string]$Text
    if ($PSBoundParameters.ContainsKey('BaseDir')) { $st.BaseDir = $BaseDir }
    $st.Anchors = @{}
    $st.HeadingBlocks = @{}
    $st.Remeasure = $false
    $st.Error = $null
    $st.ListDepth = 0
    $st.SelectionBox = $null
    $st.Tables.Clear(); $st.Drag = $null
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    try {
        $model = ConvertTo-WtMarkdownModel $st.Text
        foreach ($b in $model.Blocks) { Add-WtMdBlock $doc.Blocks $b $st }
        Set-WtMdEdgeMargins $doc.Blocks
    } catch {
        # 그리지 못하면 원문을 그대로 보여 준다. 오류 문구는 복사해서 알려 줄 수 있게 글로 둔다
        $st.Error = $_
        $doc.Blocks.Clear()
        $p = New-WtMdPara 'Md.P'
        $warn = New-WtMdRun "마크다운을 그리지 못해 원문을 보여 줍니다. $($_.Exception.Message)"
        Set-WtResource $warn 'Foreground' 'B.Danger'
        $p.Inlines.Add($warn)
        $doc.Blocks.Add($p)
        $raw = New-WtMdPara 'Md.CodeText'
        $raw.Inlines.Add((New-WtMdRun $st.Text))
        $doc.Blocks.Add($raw)
    }
    Wait-WtMdImages $st
    $View.Document = $doc
}

# 이번에 그리면서 읽기 시작한 그림을 모두 합쳐 $script:imageWaitMs까지만 기다린다. 그 안에 읽힌 그림은 처음 배치 전에 들어가서
# 자리가 바뀌지 않는다. 못 읽은 그림은 그 자리에 이름을 두고, 다 읽히면 그때 그린다. 이미 느린 곳(공유)의 그림은 기다리지 않는다
function Wait-WtMdImages($St) {
    if ($null -eq $St.Images -or -not $St.Images.Count) { return }
    $boxes = @($St.Images)
    $St.Images.Clear()
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        # 앞 그림이 끝나면 차례를 기다리던 그림이 이어서 시작하므로 매번 다시 모은다
        $done = [Collections.Generic.List[object]]::new()
        $waitFor = $null
        foreach ($b in $boxes) {
            $w = $b.Tag.Work
            if (-not $w -or $w.Finished) { continue }
            if ($w.Handle.IsCompleted) { $done.Add($w) }
            elseif (-not $waitFor -and -not $script:imageSlowKeys.Contains($w.Key)) { $waitFor = $w }
        }
        if ($done.Count) { [void](Wait-WtWork $done.ToArray() -Milliseconds 1); continue }
        $left = $script:imageWaitMs - $watch.ElapsedMilliseconds
        if ($left -le 0 -or -not $waitFor) { break }
        [void](Wait-WtWork $waitFor -Milliseconds $left)
    }
    foreach ($b in $boxes) {
        $w = $b.Tag.Work
        if ($w -and -not $w.Finished) { [void]$script:imageSlowKeys.Add($w.Key) }
        if (-not $b.Child) { Set-WtMdImageNote $b 'loading' }   # 아직 못 읽은 그림 (읽기 전 자리는 비워 두었다)
    }
}

# 차례를 기다리는 그림을 읽기 시작한다 (한 번에 $script:imageParallel개까지)
function Start-WtMdImageReads {
    # 끝났거나 시간이 지나 버린 작업은 자리를 차지하지 않는다 (같은 곳의 다음 그림은 아래에서 바로 「응답 없음」)
    for ($i = $script:imageActive.Count - 1; $i -ge 0; $i--) {
        if ($script:imageActive[$i].Finished -or $script:imageActive[$i].State -ne 'running') { $script:imageActive.RemoveAt($i) }
    }
    while ($script:imageActive.Count -lt $script:imageParallel -and $script:imageQueue.Count) {
        $box = $script:imageQueue[0]
        $script:imageQueue.RemoveAt(0)
        $key = Get-WtPathKey $box.Tag.Path
        if (Test-WtWorkStuck $key) { Set-WtMdImageNote $box 'slow'; continue }
        try {
            $box.Tag.Work = Start-WtWork -Call (& $script:imageCall $box.Tag.Path) -Key $key -TimeoutMs $script:imageTimeoutMs -Context $box `
                -OnDone { param($w) Complete-WtMdImageRead $w }
            $script:imageActive.Add($box.Tag.Work)
        } catch { Set-WtMdImageNote $box 'error' $_.Exception.Message }
    }
}

function Complete-WtMdImageRead($Work) {
    if ($Work.State -eq 'done') { [void]$script:imageSlowKeys.Remove($Work.Key) }
    try { Set-WtMdImageResult $Work }
    catch { Set-WtMdImageNote $Work.Context 'error' $_.Exception.Message }
    finally { Start-WtMdImageReads }
}

# 단위 하나를 Section 하나로 그린다 (Section.Tag = 단위). 보기의 상태(링크 처리 등)를 같이 쓴다.
# 보기의 문서를 직접 꾸리는 화면(메모 편집기)이 Get-WtMarkdownUnits와 함께 쓴다.
function New-WtMarkdownUnitSection {
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)]$Unit)
    $st = $View.Tag
    $sec = [Windows.Documents.Section]::new()
    $sec.Tag = $Unit
    try {
        $model = Get-WtMdUnitModel $Unit
        if ($Unit.Kind -eq 'raw' -or -not $model) {
            $p = New-WtMdPara 'Md.Raw'
            $parts = $Unit.Text -split "`n"
            for ($i = 0; $i -lt $parts.Count; $i++) {
                if ($i) { $p.Inlines.Add([Windows.Documents.LineBreak]::new()) }
                if ($parts[$i]) { $p.Inlines.Add((New-WtMdRun $parts[$i])) }
            }
            $sec.Blocks.Add($p)
            return $sec
        }
        $st.ListDepth = [int]$Unit.Depth
        $st.ParentNumber = $Unit.ParentNumber
        try { Add-WtMdBlock $sec.Blocks $model $st } finally { $st.ListDepth = 0; $st.ParentNumber = ''; Wait-WtMdImages $st }
        if ($Unit.Kind -eq 'list-item') {
            # 항목마다 따로 그린 목록을 이어 붙여 하나처럼 보이게: 들여쓰기 = 목록 안쪽 여백 × 깊이, 항목 사이 = 항목 아래 여백
            $list = $sec.Blocks.FirstBlock
            if ($list -is [Windows.Documents.List]) {
                $li = $list.ListItems.FirstListItem
                $gap = if ($li) { $li.Margin.Bottom } else { 0 }
                $bottom = if ($Unit.Last) { $list.Margin.Bottom } else { $gap }
                $list.Margin = [Windows.Thickness]::new($list.Padding.Left * $Unit.Depth, 0, 0, $bottom)
                if ($li) { $li.Margin = [Windows.Thickness]::new(0) }
            }
        }
    } catch {
        $sec.Blocks.Clear()
        $p = New-WtMdPara 'Md.Raw'
        $p.Inlines.Add((New-WtMdRun $Unit.Text))
        $sec.Blocks.Add($p)
    }
    $sec
}

# 목록 항목의 표지만 그리는 작은 보기. 메모 편집기가 고치는 항목의 입력칸 앞(같은 칸)에 겹쳐 둔다.
# 표지 · 번호 · 들여쓰기 · 체크 상자를 그린 항목과 같은 목록 부품으로 그리므로 자리와 모양이 그대로다. 포커스 · 누름은 받지 않는다
function New-WtMarkdownItemMarker {
    $v = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $v 'Md.View'
    $v.IsReadOnly = $true; $v.Focusable = $false; $v.IsTabStop = $false; $v.IsHitTestVisible = $false
    $v.VerticalScrollBarVisibility = 'Disabled'; $v.VerticalAlignment = 'Top'
    $v.IsUndoEnabled = $false
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    $list = [Windows.Documents.List]::new()
    Set-WtMdStyle $list 'Md.List'
    $item = [Windows.Documents.ListItem]::new()
    $para = New-WtMdPara 'Md.PTight'
    $item.Blocks.Add($para); $list.ListItems.Add($item); $doc.Blocks.Add($list)
    $v.Document = $doc
    $v.Tag = @{ List = $list; Para = $para; Key = '' }
    $v
}

# 표지 보기를 그린 항목 Section($From, New-WtMarkdownUnitSection이 만든 것)에 맞춘다: 표지 종류 · 번호 · 들여쓰기 · 표지 글자 크기.
# $Task = $null(할 일 아님) · $true(끝냄) · $false. 돌려주는 것: @{ Left = 글이 시작하는 가로 자리(보기 왼쪽 끝부터); Bottom = 항목 아래 여백;
#   Lead = 체크 상자와 그 뒤 공백의 폭(할 일이 아니면 0. 체크 상자는 Left - Lead에서 시작한다) }.
# 그린 Section이 목록이 아니면 $null (부르는 쪽은 표지 없이 원문을 보인다)
function Set-WtMarkdownItemMarker {
    param([Parameter(Mandatory)]$Marker, [Parameter(Mandatory)]$From, $Task = $null)
    $src = $From.Blocks.FirstBlock
    if ($src -isnot [Windows.Documents.List]) { return $null }
    $st = $Marker.Tag
    $list = $st.List
    $taskKey = if ($null -eq $Task) { '' } else { [string][bool]$Task }
    $number = [string]$src.Tag
    $key = '{0}|{1}|{2}|{3}|{4}' -f $src.MarkerStyle, $src.StartIndex, $src.Margin.Left, $taskKey, $number
    if ($st.Key -cne $key) {
        $st.Key = $key
        $list.MarkerStyle = $src.MarkerStyle
        $list.StartIndex = $src.StartIndex
        $list.Margin = [Windows.Thickness]::new($src.Margin.Left, 0, 0, 0)
        Set-WtMdMarkerSize $list
        $st.Para.Inlines.Clear()
        if ($number) { $st.Para.Inlines.Add((New-WtMdRun $number)) }
        if ($null -ne $Task) {
            $st.Para.Inlines.Add((New-WtMdTaskBox ([bool]$Task)))
            $st.Para.Inlines.Add((New-WtMdRun '  '))
        }
    }
    $left = $src.Margin.Left + $src.Padding.Left
    $lead = 0.0
    if ($number) { $left += Get-WtMdTaskLeadWidth $Marker $number }
    if ($null -ne $Task) { $lead = Get-WtMdTaskLeadWidth $Marker }
    @{ Left = $left + $lead; Bottom = $src.Margin.Bottom; Lead = $lead }
}

# 체크 상자 + 공백 둘(New-WtMdList가 할 일 글 앞에 두는 것)의 폭. 글꼴 · 크기가 같으면 다시 재지 않는다
$script:taskLead = @{ Key = ''; Width = 0.0 }
function Get-WtMdTaskLeadWidth($Element, [string]$Number = '') {
    $ui = $Element.TryFindResource('Font.UI'); $icon = $Element.TryFindResource('Font.Icon'); $size = $Element.TryFindResource('F.Memo.Body')
    if (-not $ui -or -not $icon -or -not $size) { return 0.0 }
    $mode = [Windows.Media.TextOptions]::GetTextFormattingMode($Element)
    $dip = [Windows.Media.VisualTreeHelper]::GetDpi($Element).PixelsPerDip
    $box = New-WtMdTaskBox $false
    $key = '{0}|{1}|{2}|{3}|{4}|{5}' -f $ui, $icon, $size, $box.FontSize, $mode, $dip
    if (-not $Number -and $script:taskLead.Key -ceq $key) { return $script:taskLead.Width }
    $culture = [Globalization.CultureInfo]::CurrentUICulture
    $brush = [Windows.Media.Brushes]::Black
    $measure = {
        param([string]$Text, $Family, [double]$Size)
        $face = [Windows.Media.Typeface]::new($Family, [Windows.FontStyles]::Normal, [Windows.FontWeights]::Normal, [Windows.FontStretches]::Normal)
        [Windows.Media.FormattedText]::new($Text, $culture, [Windows.FlowDirection]::LeftToRight, $face, $Size, $brush, $null, $mode, $dip).WidthIncludingTrailingWhitespace
    }
    if ($Number) { return (& $measure $Number $ui ([double]$size)) }
    $width = (& $measure $box.Text $icon ([double]$box.FontSize)) + (& $measure '  ' $ui ([double]$size))
    $script:taskLead = @{ Key = $key; Width = $width }
    $width
}

# 모델의 제목 목록 (목차 등). @{ Level; Text; Line }
function Get-WtMarkdownHeadings([AllowEmptyString()][string]$Text) { (ConvertTo-WtMarkdownModel $Text).Headings }

# 문서 요소에는 스타일을 바로 넣는다. 리소스 참조로 걸면 문서에 붙기 전에는 스타일이 풀리지 않아서
# 여백을 읽고 고치는 Set-WtMdEdgeMargins가 자동 여백(한 줄 높이)을 읽어 버린다.
function Set-WtMdStyle($Element, [string]$Key) {
    $style = (Get-WtStyleDictionary Editor)[$Key]
    if (-not $style) { throw "Ui.psm1에 스타일 '$Key'가 없습니다." }
    $Element.Style = $style
}

function New-WtMdRun([string]$Text) { [Windows.Documents.Run]::new($Text) }

function New-WtMdPara([string]$Style) {
    $p = [Windows.Documents.Paragraph]::new()
    Set-WtMdStyle $p $Style
    $p
}

function New-WtMdIconRun([int]$Code) {
    $r = New-WtMdRun ([string][char]$Code)
    Set-WtResource $r 'FontFamily' 'Font.Icon'
    $r
}

# 상자(인용 · 콜아웃 · 목록 항목) 안 맨 위 · 맨 아래 블록의 바깥 여백을 없앤다
function Set-WtMdEdgeMargins($Blocks) {
    $first = $Blocks.FirstBlock
    $last = $Blocks.LastBlock
    if ($first) { $m = $first.Margin; $first.Margin = [Windows.Thickness]::new($m.Left, 0, $m.Right, $m.Bottom) }
    if ($last) { $m = $last.Margin; $last.Margin = [Windows.Thickness]::new($m.Left, $m.Top, $m.Right, 0) }
}

function Add-WtMdBlock($Blocks, $B, $St, [bool]$Tight = $false) {
    switch ($B.T) {
        'heading' {
            $p = New-WtMdPara "Md.H$([Math]::Min([int]$B.Level, 6))"
            Add-WtMdInlines $p.Inlines $B.Inl $St
            $key = Get-WtMdAnchorKey $B.Text
            if ($key -and -not $St.Anchors.ContainsKey($key)) { $St.Anchors[$key] = $p }
            if ($St.HeadingBlocks -is [hashtable]) { $St.HeadingBlocks[[int]$B.Line] = $p }
            $Blocks.Add($p)
        }
        'para' {
            $style = if ($Tight) { 'Md.PTight' } else { 'Md.P' }
            # 그림 하나만 있는 문단은 폭에 맞춘 블록 그림으로
            if (@($B.Inl).Count -eq 1 -and $B.Inl[0].T -eq 'image') {
                $img = New-WtMdImage $B.Inl[0] $St
                if ($img) {
                    $c = [Windows.Documents.BlockUIContainer]::new($img)
                    Set-WtMdStyle $c $(if ($Tight) { 'Md.FigureTight' } else { 'Md.Figure' })
                    $Blocks.Add($c)
                    return
                }
            }
            $p = New-WtMdPara $style
            if (-not $Tight -and $St.ParagraphMargin) { $p.Margin = $St.ParagraphMargin }
            Add-WtMdInlines $p.Inlines $B.Inl $St
            $Blocks.Add($p)
        }
        'html' {
            $p = New-WtMdPara $(if ($Tight) { 'Md.PTight' } else { 'Md.P' })
            Add-WtMdInlines $p.Inlines @(Get-WtMdPlainInlines $B.Text) $St
            $Blocks.Add($p)
        }
        'list' { $Blocks.Add((New-WtMdList $B $St $Tight)) }
        'quote' {
            $s = [Windows.Documents.Section]::new()
            Set-WtMdStyle $s 'Md.Quote'
            foreach ($c in $B.Blocks) { Add-WtMdBlock $s.Blocks $c $St }
            Set-WtMdEdgeMargins $s.Blocks
            $Blocks.Add($s)
        }
        'callout' { $Blocks.Add((New-WtMdCallout $B $St)) }
        'code' { $Blocks.Add((New-WtMdCode $B $St)) }
        'math' {
            $p = New-WtMdPara 'Md.Math'
            $p.Inlines.Add((New-WtMdRun $B.Text))
            $Blocks.Add($p)
        }
        'hr' {
            $line = [Windows.Controls.Border]::new()
            Set-WtMdStyle $line 'Divider'
            $c = [Windows.Documents.BlockUIContainer]::new($line)
            Set-WtMdStyle $c 'Md.Hr'
            $Blocks.Add($c)
        }
        'table' { $Blocks.Add((New-WtMdTable $B $St)) }
        'props' { $Blocks.Add((New-WtMdProps $B $St)) }
        'footnotes' {
            $s = [Windows.Documents.Section]::new()
            Set-WtMdStyle $s 'Md.Footnotes'
            foreach ($it in $B.Items) {
                $before = $s.Blocks.Count
                foreach ($c in $it.Blocks) { Add-WtMdBlock $s.Blocks $c $St $true }
                $p = $s.Blocks | Select-Object -Skip $before -First 1
                if ($p -is [Windows.Documents.Paragraph]) {
                    $n = New-WtMdRun "$($it.Order). "
                    if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $n) } else { $p.Inlines.Add($n) }
                    $St.Anchors[(Get-WtMdAnchorKey "fn:$($it.Order)")] = $p
                }
            }
            $Blocks.Add($s)
        }
    }
}

function Get-WtMdPlainInlines([string]$Text) {
    $out = [Collections.Generic.List[object]]::new()
    Add-WtMdPlain $out $Text
    $out.ToArray()
}

function Add-WtMdInlines($Inlines, $Items, $St) {
    foreach ($x in @($Items)) {
        if ($null -eq $x) { continue }
        $el = New-WtMdInline $x $St
        foreach ($e in @($el)) { if ($e) { $Inlines.Add($e) } }
    }
}

function New-WtMdSpan($Items, $St) {
    $s = [Windows.Documents.Span]::new()
    Add-WtMdInlines $s.Inlines $Items $St
    $s
}

function New-WtMdInline($X, $St) {
    switch ($X.T) {
        'text' { return New-WtMdRun $X.Text }
        'soft' { if ($St.Strict) { return New-WtMdRun ' ' } else { return [Windows.Documents.LineBreak]::new() } }
        'br' { return [Windows.Documents.LineBreak]::new() }
        'em' { $s = New-WtMdSpan $X.Inl $St; $s.FontStyle = 'Italic'; return $s }
        'strong' { $s = New-WtMdSpan $X.Inl $St; $s.FontWeight = 'Bold'; return $s }
        'del' { $s = New-WtMdSpan $X.Inl $St; $s.TextDecorations = [Windows.TextDecorations]::Strikethrough; return $s }
        'ins' { $s = New-WtMdSpan $X.Inl $St; $s.TextDecorations = [Windows.TextDecorations]::Underline; return $s }
        'mark' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Mark'; return $s }
        'sup' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Sup'; return $s }
        'sub' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Sub'; return $s }
        'span' { return New-WtMdSpan $X.Inl $St }
        'code' { $r = New-WtMdRun $X.Text; Set-WtMdStyle $r 'Md.InlineCode'; return $r }
        'math' { $r = New-WtMdRun $X.Text; Set-WtMdStyle $r 'Md.InlineCode'; return $r }
        'task' { return New-WtMdTaskBox $X.Checked }
        'link' {
            if ($X.Kind -eq 'anchor' -and $X.Target -match '^\^') { return New-WtMdSpan $X.Inl $St }   # 블록 참조는 아직 없음
            $h = New-WtMdHyperlink @{ Kind = $X.Kind; Target = $X.Target; Text = (Get-WtMdInlineText $X.Inl) } $St
            $where = $X.Target
            if ($X.Kind -eq 'file') {
                # 로컬 파일 · 폴더: 앞에 아이콘, 툴팁은 Windows 모양 전체 경로. 폴더인지는 디스크를 보지 않고 이름으로 추측한다
                $where = Resolve-WtMdPath $X.Target $St.BaseDir
                if (-not $where) { $where = $X.Target.Replace('/', '\') }
                $h.Inlines.Add((New-WtMdIconRun $(if (Test-WtMdFolderLike $where) { 0xE8B7 } else { 0xE8A5 })))
                $h.Inlines.Add((New-WtMdRun ' '))
            }
            Add-WtMdInlines $h.Inlines $X.Inl $St
            $tip = if ($X.Title) { "$($X.Title)`n$where" } else { $where }
            if ($X.Kind -eq 'wiki') { $tip = "문서: $($X.Target)" }
            $h.ToolTip = $tip
            return $h
        }
        'tag' {
            if ($St.OnLink) {
                $h = New-WtMdHyperlink @{ Kind = 'tag'; Target = $X.Text; Text = "#$($X.Text)" } $St
                Set-WtMdStyle $h 'Md.TagLink'
                $h.Inlines.Add((New-WtMdRun "#$($X.Text)"))
                $h.ToolTip = "#$($X.Text) 찾기"
                return $h
            }
            $s = [Windows.Documents.Span]::new()
            Set-WtMdStyle $s 'Md.Tag'
            $s.Inlines.Add((New-WtMdRun "#$($X.Text)"))
            return $s
        }
        'image' {
            $img = New-WtMdImage $X $St -Inline
            if ($img) { return [Windows.Documents.InlineUIContainer]::new($img) }
            # 불러올 수 없는 그림(웹 주소 · 없는 파일 · SVG)은 이름과 링크로 보여 준다
            $label = if ($X.Alt) { $X.Alt } else { $X.Url }
            $kind = Get-WtMdLinkKind $X.Url
            $h = New-WtMdHyperlink @{ Kind = $(if ($kind -eq 'anchor') { 'wiki' } else { $kind }); Target = $X.Url; Text = $label } $St
            $icon = New-WtMdIconRun 0xE91B
            $h.Inlines.Add($icon)
            $h.Inlines.Add((New-WtMdRun " $label"))
            $h.ToolTip = "그림: $($X.Url)"
            return $h
        }
        'fn' {
            $h = New-WtMdHyperlink @{ Kind = 'anchor'; Target = "fn:$($X.Order)"; Text = "$($X.Order)" } $St
            Set-WtMdStyle $h 'Md.FnRef'
            $h.Inlines.Add((New-WtMdRun "[$($X.Order)]"))
            $key = Get-WtMdAnchorKey "fnref:$($X.Order)"
            if (-not $St.Anchors.ContainsKey($key)) { $St.Anchors[$key] = $h }
            return $h
        }
        'fnback' {
            $h = New-WtMdHyperlink @{ Kind = 'anchor'; Target = "fnref:$($X.Order)"; Text = '↩' } $St
            $h.Inlines.Add((New-WtMdRun ' ↩'))
            $h.ToolTip = '본문으로'
            return $h
        }
    }
    $null
}

function New-WtMdTaskBox([bool]$Checked) {
    # 컨트롤 대신 아이콘 글자: 줄마다 CheckBox를 만들면 긴 체크 목록 그리기가 느려지고(300줄 +27%) 감싼 링크가 실제 클릭을 못 받는다(11-17 실제 화면)
    $r = New-WtMdIconRun $(if ($Checked) { 0xE73D } else { 0xE739 })
    Set-WtMdStyle $r $(if ($Checked) { 'Md.TaskBox.Done' } else { 'Md.TaskBox' })
    $r
}

# 할 일 체크 표시를 누를 수 있게 감싼다 (-OnTask가 있을 때만). Run보다 밑줄 없는 Hyperlink가 RichTextBox 안에서 확실히 눌린다
function New-WtMdTaskLink($Box, [int]$Line, $St) {
    $h = [Windows.Documents.Hyperlink]::new($Box)
    Set-WtMdStyle $h 'Md.TaskLink'
    $h.ToolTip = '완료 표시 / 해제'
    $h.Tag = @{ Line = $Line; State = $St }
    $h.Add_Click({
            param($s, $e)
            # 둘째 값은 누른 요소. 문서를 블록 단위로 다시 쓰는 화면(메모 편집기)이 지금 줄 번호를 찾을 때 쓴다
            try { [void](& $s.Tag.State.OnTask $s.Tag.Line $s) } catch { Show-WtError $_ '할 일 표시' }
        })
    $h
}

function New-WtMdHyperlink($Link, $St) {
    $h = [Windows.Documents.Hyperlink]::new()
    Set-WtMdStyle $h 'Md.Link'
    $h.Tag = @{ Link = $Link; State = $St }
    $h.Add_Click({
            param($s, $e)
            try { Invoke-WtMarkdownLink $s.Tag.State $s.Tag.Link } catch { Show-WtError $_ '링크 열기' }
        })
    $h
}

<#
링크를 눌렀을 때. 같은 문서 안(제목 · 각주)은 그 자리로 스크롤한다.
그 밖에는 -OnLink를 먼저 부르고, 처리하지 않았으면 기본 동작:
  url  http · https · mailto만 기본 브라우저 · 메일 프로그램으로 연다
  file 폴더는 탐색기로, 문서 · 그림은 기본 프로그램으로 연다. 실행 파일 · 스크립트는 열지 않고 탐색기에서 그 파일을 보여 준다
       있는지 · 폴더인지 확인과 열기는 화면 밖에서 한다 (core\Work.psm1 Open-WtPath). 응답 없는 공유 폴더에서도 화면이 멈추지 않는다
  wiki 연결할 곳을 모른다고 알린다 (메모 · 문서 화면이 -OnLink로 처리한다)
#>
function Invoke-WtMarkdownLink($St, $Link) {
    if ($Link.Kind -eq 'anchor') {
        $el = $St.Anchors[(Get-WtMdAnchorKey $Link.Target)]
        if ($el) { $el.BringIntoView() }
        return
    }
    if ($St.OnLink) {
        # 둘째 값은 보기의 상태(Tag). 보기를 여럿 둔 화면이 어느 보기에서 눌렸는지 알 때 쓴다
        $handled = & $St.OnLink $Link $St | Select-Object -Last 1
        if ($handled -eq $true) { return }
    }
    switch ($Link.Kind) {
        'url' {
            if ($Link.Target -match '^(?i)(https?|mailto):') { Start-Process $Link.Target }
            else { Show-WtMessage "이 주소는 열지 않습니다.`n$($Link.Target)" }
        }
        'file' {
            $path = Resolve-WtMdPath $Link.Target $St.BaseDir
            if (-not $path) { Show-WtMessage "파일을 찾지 못했습니다.`n$($Link.Target)"; return }
            Open-WtPath $path -OpenTypes $script:openable -NotFound "파일을 찾지 못했습니다.`n$($Link.Target)"
        }
        'wiki' { Show-WtMessage "연결된 문서를 찾지 못했습니다: $($Link.Target)" }
    }
}

# 링크 · 그림 경로 → 전체 경로. 상대 경로인데 기준 폴더가 없으면 $null
function Resolve-WtMdPath([string]$Target, [string]$BaseDir) {
    $t = $Target
    if ($t -match '^file:') {
        try { $t = ([uri]$t).LocalPath } catch { return $null }
    }
    # 상대 경로의 #제목은 문서 안 자리라서 뗀다. 드라이브 · UNC 경로의 #은 이름의 일부다(예: C:\C# 공부)
    if ($t -notmatch '^([A-Za-z]:[\\/]|[\\/]{2})') { $t = $t -replace '#.*$', '' }
    if (-not $t) { return $null }
    try {
        if ([IO.Path]::IsPathRooted($t)) { return [IO.Path]::GetFullPath($t) }
        if ($BaseDir) { return [IO.Path]::GetFullPath((Join-Path $BaseDir $t)) }
    } catch { }
    $null
}

# 이름만 보고 폴더인지 추측한다 (그리는 중에 디스크 · 네트워크를 건드리지 않는다).
# 끝이 \ · /, 드라이브 루트(C:), UNC 서버 · 공유 루트(\\서버\공유), 마지막 이름에 확장자가 없으면 폴더
function Test-WtMdFolderLike([string]$Path) {
    $p = $Path.Replace('/', '\')
    if (-not $p) { return $false }
    if ($p.EndsWith('\') -or $p -match '^[A-Za-z]:$' -or $p -match '^\\\\[^\\]+(\\[^\\]+)?$') { return $true }
    -not [IO.Path]::GetExtension($p)
}

<#
로컬 그림 파일이면 그림 자리(Border)를, 아니면 $null (웹 주소의 그림은 내려받지 않는다).
그리는 중에 디스크 · 네트워크를 건드리지 않는다: 파일은 화면 밖에서 읽고(Start-WtMdImageReads), 읽히면 자리에 그림을 넣는다.
읽는 동안 · 없을 때 · 응답이 없을 때는 자리에 그림 아이콘과 이름을 두고, 마우스를 올리면 이유가 보인다.
같은 곳(드라이브 · 공유)에 답 없는 그림이 남아 있으면 다시 묻지 않고 「응답하지 않음」으로 둔다.
#>
function New-WtMdImage($X, $St, [switch]$Inline) {
    if ((Get-WtMdLinkKind $X.Url) -ne 'file') { return $null }
    $path = Resolve-WtMdPath ([uri]::UnescapeDataString($X.Url)) $St.BaseDir
    if (-not $path) { return $null }
    if ($script:imageExt -notcontains [IO.Path]::GetExtension($path).ToLowerInvariant()) { return $null }
    $box = [Windows.Controls.Border]::new()
    $box.HorizontalAlignment = 'Left'
    $box.Tag = @{ X = $X; Inline = [bool]$Inline; Path = $path; Work = $null }
    $script:imageQueue.Add($box)
    Start-WtMdImageReads
    # 그리기 끝에 잠깐 기다릴 그림으로 둔다. 그 안에 읽히면 「읽는 중」 자리를 만들지 않는다 (Wait-WtMdImages)
    if ($null -ne $St.Images) { $St.Images.Add($box) } elseif (-not $box.Child) { Set-WtMdImageNote $box 'loading' }
    $box
}

# 그림을 다 읽었을 때 (화면 스레드): 읽은 바이트로 그림을 만들어 자리에 넣는다
function Set-WtMdImageResult($Work) {
    $box = $Work.Context
    if ($Work.State -ne 'done') {
        $state = if ($Work.TimedOut) { 'slow' }
        elseif ($Work.Exception -is [IO.FileNotFoundException] -or $Work.Exception -is [IO.DirectoryNotFoundException]) { 'missing' }
        else { 'error' }
        Set-WtMdImageNote $box $state $(if ($state -eq 'error') { $Work.Error })
        return
    }
    if (([byte[]]$Work.Result).Length -gt $script:imageMaxBytes) { Set-WtMdImageNote $box 'large'; return }
    try {
        $bmp = [Windows.Media.Imaging.BitmapImage]::new()
        $bmp.BeginInit()
        $bmp.CacheOption = 'OnLoad'
        $bmp.StreamSource = [IO.MemoryStream]::new([byte[]]$Work.Result, $false)
        $bmp.EndInit()
        $bmp.Freeze()
    } catch { Set-WtMdImageNote $box 'error' $_.Exception.Message; return }
    $x = $box.Tag.X
    $img = [Windows.Controls.Image]::new()
    $img.Source = $bmp
    $img.Stretch = 'Uniform'
    $img.StretchDirection = 'DownOnly'
    $img.HorizontalAlignment = 'Left'
    $img.MaxWidth = if ($x.Width) { $x.Width } else { $bmp.PixelWidth }
    if ($box.Tag.Inline -and -not $x.Width) { $img.MaxHeight = 240 }
    if ($x.Alt) { $img.ToolTip = $x.Alt }
    $box.ToolTip = $null
    $box.Child = $img
}

# 그림 대신 보일 이름: 그림 아이콘 + 대체 글(없으면 경로). 마우스를 올리면 상태가 보인다
function Set-WtMdImageNote($Box, [string]$State, [string]$Detail = '') {
    $x = $Box.Tag.X
    $path = $Box.Tag.Path
    $t = [Windows.Controls.TextBlock]::new()
    $t.TextWrapping = 'Wrap'
    Set-WtResource $t 'Foreground' 'B.SubText'
    $icon = [Windows.Documents.Run]::new([string][char]0xE91B)
    Set-WtResource $icon 'FontFamily' 'Font.Icon'
    $t.Inlines.Add($icon)
    $t.Inlines.Add([Windows.Documents.Run]::new(" $(if ($x.Alt) { $x.Alt } else { $x.Url })"))
    $why = switch ($State) {
        'loading' { '그림을 읽는 중입니다' }
        'missing' { '그림 파일을 찾지 못했습니다' }
        'slow' { '그림 경로가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인하세요' }
        'large' { "그림 파일이 너무 커서($([int]($script:imageMaxBytes / 1MB))MB 넘음) 보여 주지 않습니다" }
        default { '그림을 읽지 못했습니다' }
    }
    $Box.ToolTip = (@($why, $Detail, $path) | Where-Object { $_ }) -join "`n"
    $Box.Child = $t
}

function New-WtMdList($B, $St, [bool]$Nested) {
    $list = [Windows.Documents.List]::new()
    Set-WtMdStyle $list $(if ($Nested) { 'Md.ListNested' } else { 'Md.List' })
    $hasTask = @($B.Items | Where-Object { $null -ne $_.Task }).Count -gt 0
    $parent = [string]$St.ParentNumber
    # 순번을 건너뛴 목록은 WPF의 자동 번호 대신 원문 번호를 써서 편집 보기와 맞춘다.
    $outline = $St.Outline -and $B.Ordered -and ($parent -or $B.Gaps)
    if ($B.Ordered) {
        $list.MarkerStyle = if ($outline) { 'None' } else { 'Decimal' }
        $list.StartIndex = [Math]::Max(1, $B.Start)
    } elseif ($hasTask) {
        $list.MarkerStyle = 'None'
    } else {
        $list.MarkerStyle = @('Disc', 'Circle', 'Square')[$St.ListDepth % 3]
    }
    $St.ListDepth++
    $number = $list.StartIndex
    try {
        foreach ($it in $B.Items) {
            if ($St.Outline) {
                if ($it.Order) { $number = [int]$it.Order }
                $St.ParentNumber = if ($B.Ordered) { "$parent$number." } else { '' }
            }
            $li = [Windows.Documents.ListItem]::new()
            Set-WtMdStyle $li 'Md.ListItem'
            foreach ($c in $it.Blocks) { Add-WtMdBlock $li.Blocks $c $St (-not $B.Loose) }
            if (-not $li.Blocks.Count) { $li.Blocks.Add((New-WtMdPara 'Md.PTight')) }
            $p = $li.Blocks.FirstBlock
            if ($null -ne $it.Task -and $p -is [Windows.Documents.Paragraph]) {
                # 체크 상자는 공통 부품, 끝낸 일은 글만 흐리게 표시한다.
                $text = [Windows.Documents.Span]::new()
                foreach ($x in @($p.Inlines)) { [void]$p.Inlines.Remove($x); $text.Inlines.Add($x) }
                if ($it.Task) {
                    Set-WtMdStyle $text 'Md.TaskDone'
                }
                $box = New-WtMdTaskBox $it.Task
                if ($St.OnTask) { $box = New-WtMdTaskLink $box $it.Line $St }
                $p.Inlines.Add($box)
                $p.Inlines.Add((New-WtMdRun '  '))
                $p.Inlines.Add($text)
            } elseif ($hasTask -and -not $B.Ordered -and $p -is [Windows.Documents.Paragraph]) {
                $dot = New-WtMdRun '•   '
                if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $dot) } else { $p.Inlines.Add($dot) }
            }
            if ($outline) {
                # WPF의 Decimal은 한 단계만 지원한다. 원문과 구분되는 표시용 글자를 맨 앞에 둔다.
                $list.Tag = if ($parent) { "$parent$number " } else { "$number. " }
                $label = New-WtMdRun $list.Tag
                $label.Tag = 'OutlineNumber'
                if ($p -isnot [Windows.Documents.Paragraph]) {
                    $p = New-WtMdPara 'Md.PTight'
                    $li.Blocks.InsertBefore($li.Blocks.FirstBlock, $p)
                }
                if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $label) }
                else { $p.Inlines.Add($label) }
            }
            $number++
            Set-WtMdEdgeMargins $li.Blocks
            $list.ListItems.Add($li)
        }
    } finally { $St.ListDepth--; $St.ParentNumber = $parent }
    Set-WtMdMarkerSize $list
    $list
}

# 하위 단계 표지(동그라미 · 네모)는 본문 크기로 그리면 첫 단계의 점보다 훨씬 크고 굵다. 표지는 목록의 글자 크기로 그려지므로
# 목록에는 표지용 크기(F.Memo.Marker)를, 항목에는 본문 크기를 건다(항목 안 글은 그대로). 점 · 번호 · 표지 없는 목록은 건드리지 않는다
function Set-WtMdMarkerSize($List) {
    $size = [Windows.Documents.TextElement]::FontSizeProperty
    if ([string]$List.MarkerStyle -in 'Circle', 'Square') {
        $List.SetResourceReference($size, 'F.Memo.Marker')
        foreach ($li in $List.ListItems) { $li.SetResourceReference($size, 'F.Memo.Body') }
    } else {
        $List.ClearValue($size)
        foreach ($li in $List.ListItems) { $li.ClearValue($size) }
    }
}

function New-WtMdCallout($B, $St) {
    $sec = [Windows.Documents.Section]::new()
    Set-WtMdStyle $sec 'Md.Callout'
    Set-WtResource $sec 'Background' "B.Callout.$($B.Color)Bg"
    Set-WtResource $sec 'BorderBrush' "B.Callout.$($B.Color)"

    $title = New-WtMdPara 'Md.CalloutTitle'
    Set-WtResource $title 'Foreground' "B.Callout.$($B.Color)"
    $body = [Windows.Documents.Section]::new()
    foreach ($c in $B.Blocks) { Add-WtMdBlock $body.Blocks $c $St }
    Set-WtMdEdgeMargins $body.Blocks
    $hasBody = $body.Blocks.Count -gt 0

    if ($B.Fold -and $hasBody) {
        # 접는 콜아웃: 제목을 누르면 본문을 넣었다 뺐다 한다
        $open = $B.Fold -eq '+'
        $link = [Windows.Documents.Hyperlink]::new()
        Set-WtMdStyle $link 'Md.FoldLink'
        Set-WtResource $link 'Foreground' "B.Callout.$($B.Color)"
        $chev = New-WtMdIconRun $(if ($open) { 0xE70D } else { 0xE76C })
        $link.Inlines.Add((New-WtMdIconRun $B.Icon))
        $link.Inlines.Add((New-WtMdRun "  $(Get-WtMdInlineText $B.Title)  "))
        $link.Inlines.Add($chev)
        $link.ToolTip = '접기 / 펼치기'
        $link.Tag = @{ Section = $sec; Title = $title; Body = $body; Chevron = $chev; Open = $open }
        $link.Add_Click({ param($s, $e) Switch-WtMdFold $s.Tag })
        $title.Inlines.Add($link)
        $sec.Blocks.Add($title)
        if ($open) { $sec.Blocks.Add($body) } else { $title.Margin = [Windows.Thickness]::new(0) }
    } else {
        $title.Inlines.Add((New-WtMdIconRun $B.Icon))
        $title.Inlines.Add((New-WtMdRun '  '))
        Add-WtMdInlines $title.Inlines $B.Title $St
        $sec.Blocks.Add($title)
        if ($hasBody) { $sec.Blocks.Add($body) } else { $title.Margin = [Windows.Thickness]::new(0) }
    }
    $sec
}

function Switch-WtMdFold($F) {
    $F.Open = -not $F.Open
    $F.Chevron.Text = [string][char]$(if ($F.Open) { 0xE70D } else { 0xE76C })
    if ($F.Open) {
        $F.Section.Blocks.Add($F.Body)
        $F.Title.ClearValue([Windows.Documents.Block]::MarginProperty)
    } else {
        [void]$F.Section.Blocks.Remove($F.Body)
        $F.Title.Margin = [Windows.Thickness]::new(0)
    }
}

# 코드 블록 머리: 언어 이름(왼쪽) + 복사 버튼(오른쪽)
function New-WtMdCodeHeader([string]$Label, [string]$Code) {
    $d = [Windows.Controls.DockPanel]::new()
    $copy = New-WtButton '복사' -Kind Link -Icon 0xE8C8 -ToolTip '코드 복사'
    $copy.Tag = $Code
    $copy.Add_Click({ param($s, $e) Copy-WtMdCode $s })
    [Windows.Controls.DockPanel]::SetDock($copy, 'Right')
    [void]$d.Children.Add($copy)
    $name = New-WtText $Label 'T.Sub'
    $name.VerticalAlignment = 'Center'
    [void]$d.Children.Add($name)
    $d
}

function Copy-WtMdCode($Button) {
    $text = [string]$Button.Tag
    $ok = $false
    for ($i = 0; $i -lt 3 -and -not $ok; $i++) {
        try { [Windows.Clipboard]::SetText($text); $ok = $true } catch { Start-Sleep -Milliseconds 50 }
    }
    if (-not $ok) { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
    $Button.Content = New-WtButtonContent '복사됨' 0xE73E
    $t = [Windows.Threading.DispatcherTimer]::new()
    $t.Interval = [TimeSpan]::FromMilliseconds(1500)
    $t.Tag = $Button
    $t.Add_Tick({
            param($s, $e)
            $s.Stop()
            $s.Tag.Content = New-WtButtonContent '복사' 0xE8C8
        })
    $t.Start()
}

function New-WtMdCode($B, $St) {
    $lang = (([string]$B.Lang) -split '\s+')[0].ToLowerInvariant()
    $note = $null
    $r = $script:codeRenderers[$lang]
    if ($r) {
        try {
            $el = @(& $r.Render $B.Text | Where-Object { $_ -is [Windows.UIElement] }) | Select-Object -Last 1
            if (-not $el) { throw '그림을 만들지 못했습니다.' }
            if ($r.Remeasure) { $St.Remeasure = $true }
            $box = [Windows.Controls.Border]::new()
            Set-WtMdStyle $box 'Md.FigureBox'
            $dock = [Windows.Controls.DockPanel]::new()
            $head = New-WtMdCodeHeader $r.Label $B.Text
            [Windows.Controls.DockPanel]::SetDock($head, 'Top')
            [void]$dock.Children.Add($head)
            [void]$dock.Children.Add($el)
            $box.Child = $dock
            $c = [Windows.Documents.BlockUIContainer]::new($box)
            Set-WtMdStyle $c 'Md.Figure'
            return $c
        } catch {
            $note = "그리지 못해 원문을 보여 줍니다. $($_.Exception.Message)"
        }
    }

    $sec = [Windows.Documents.Section]::new()
    Set-WtMdStyle $sec 'Md.CodeBlock'
    $label = if ($lang) { $lang } else { '코드' }
    $headC = [Windows.Documents.BlockUIContainer]::new((New-WtMdCodeHeader $label $B.Text))
    Set-WtMdStyle $headC 'Md.CodeHead'
    $sec.Blocks.Add($headC)
    if ($note) {
        $np = New-WtMdPara 'Md.CodeNote'
        $np.Inlines.Add((New-WtMdIconRun 0xE7BA))
        $np.Inlines.Add((New-WtMdRun "  $note"))
        $sec.Blocks.Add($np)
    }
    $p = New-WtMdPara 'Md.CodeText'
    foreach ($tok in (Get-WtCodeTokens $B.Text $lang)) {
        $parts = $tok.Text -split "`n"
        for ($i = 0; $i -lt $parts.Count; $i++) {
            if ($i -gt 0) { $p.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            if (-not $parts[$i]) { continue }
            $run = New-WtMdRun $parts[$i]
            if ($tok.Kind) { Set-WtResource $run 'Foreground' "B.Code.$($tok.Kind)" }
            $p.Inlines.Add($run)
        }
    }
    $sec.Blocks.Add($p)
    $sec
}

function New-WtMdTable($B, $St) {
    $t = [Windows.Documents.Table]::new()
    Set-WtMdStyle $t 'Md.Table'
    $n = @($B.Align).Count
    foreach ($row in $B.Rows) { $n = [Math]::Max($n, @($row.Cells).Count) }
    # 열 너비: FlowDocument 표에는 자동 너비가 없어서 글자 수에 맞춰 비율을 준다
    for ($i = 0; $i -lt $n; $i++) {
        $w = 3
        foreach ($row in $B.Rows) {
            if ($i -lt @($row.Cells).Count) { $w = [Math]::Max($w, (Get-WtMdBlocksText $row.Cells[$i]).Length) }
        }
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new([Math]::Min($w, 40), 'Star')
        $t.Columns.Add($col)
    }
    $g = [Windows.Documents.TableRowGroup]::new()
    foreach ($row in $B.Rows) {
        $tr = [Windows.Documents.TableRow]::new()
        for ($i = 0; $i -lt $n; $i++) {
            $cell = [Windows.Documents.TableCell]::new()
            Set-WtMdStyle $cell $(if ($row.Header) { 'Md.Th' } else { 'Md.Td' })
            $a = if ($i -lt @($B.Align).Count) { $B.Align[$i] } else { '' }
            if ($a) { $cell.TextAlignment = switch ($a) { 'center' { 'Center' } 'right' { 'Right' } default { 'Left' } } }
            if ($i -lt @($row.Cells).Count) { foreach ($c in $row.Cells[$i]) { Add-WtMdBlock $cell.Blocks $c $St $true } }
            if (-not $cell.Blocks.Count) { $cell.Blocks.Add((New-WtMdPara 'Md.PTight')) }
            $tr.Cells.Add($cell)
        }
        $g.Rows.Add($tr)
    }
    $t.RowGroups.Add($g)
    $t.Tag = @{ Weights = @($t.Columns | ForEach-Object { $_.Width.Value }) }
    New-WtMdTableBox $t $St
}

<#
표는 가로 스크롤 칸 안의 문서에 둔다(값 문서 8절 메모 「표」, apps/design.md 4.3).
  블록(BlockUIContainer, 아래 여백) > 스크롤(ScrollViewer) > 읽기 전용 상자(RichTextBox) > 문서 > 표
열 폭 · 가로 스크롤 켜기는 Set-WtDocumentTableWidths가 정한다(칸이 넉넉하면 지금처럼 글 폭을 채움).
링크 · 그림은 안쪽 문서에서 그대로 눌린다. 세로 휠은 바깥 보기로 넘기고, Shift+휠은 표를 가로로 옮긴다.
글자색은 둘레(인용 등)를 따르게 바깥 블록에 묶는다. 보기 상태의 TableFocus가 $false면(메모 편집 보기처럼 누름을 보기가 받는 곳)
안쪽 상자는 포커스를 받지 않는다.
#>
function New-WtMdTableBox($Table, $St) {
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    $doc.Blocks.Add($Table)
    $box = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $box 'Md.TableView'
    if ($St -is [hashtable] -and $St.TableFocus -eq $false) { $box.Focusable = $false }
    $box.Document = $doc
    $scroll = [Windows.Controls.ScrollViewer]::new()
    Set-WtMdStyle $scroll 'Md.TableScroll'
    $scroll.Content = $box
    $scroll.Tag = @{ State = $St; Ready = $false }   # Ready: 붙어서 폭을 정한 뒤에만 가로 위치를 기억한다(붙는 중 0으로 돌아가는 것은 빼고)
    $scroll.Add_PreviewMouseWheel({
            param($s, $e)
            Invoke-WtMdTableWheel $s $e ((([Windows.Input.Keyboard]::Modifiers) -band [Windows.Input.ModifierKeys]::Shift) -ne 0)
        })
    $scroll.Add_Loaded({ param($s, $e) Restore-WtMdTableScroll $s })
    $scroll.Add_Unloaded({ param($s, $e) $s.Tag.Ready = $false })
    # 가로로 옮기면 기억한다. 칸에 다 들어가 가로 스크롤이 꺼지면(Set-WtDocumentTableWidths) 0을 기억한다
    $scroll.Add_ScrollChanged({
            param($s, $e)
            if (-not $s.Tag.Ready) { if ($s.IsLoaded) { Restore-WtMdTableScroll $s }; return }
            if ($e.HorizontalChange -ne 0 -or $s.HorizontalScrollBarVisibility -eq 'Disabled') { Save-WtMdTableScroll $s }
        })
    $holder = [Windows.Documents.BlockUIContainer]::new($scroll)
    Set-WtMdStyle $holder 'Md.TableBox'
    if ($St -is [hashtable] -and $St.TableFocus -ne $false -and $null -ne $St.Tables) { $St.Tables.Add($holder) }
    $bind = [Windows.Data.Binding]::new('Foreground')
    $bind.Source = $holder
    [void]$doc.SetBinding([Windows.Documents.FlowDocument]::ForegroundProperty, $bind)
    $holder
}

# 표 칸 위의 휠. Shift+휠은 표를 가로로 옮긴다(넘칠 때만). 그 밖은 안쪽 상자가 휠을 먹지 않게 바깥 보기로 다시 올려 본문이 세로로 스크롤한다
function Invoke-WtMdTableWheel($Scroll, $E, [bool]$Shift) {
    if ($Shift -and $Scroll.ScrollableWidth -gt 0) {
        $Scroll.ScrollToHorizontalOffset($Scroll.HorizontalOffset - $E.Delta / 120 * 48)
        $E.Handled = $true
        return
    }
    $up = [Windows.Media.VisualTreeHelper]::GetParent($Scroll)
    while ($up -and $up -isnot [Windows.UIElement]) { $up = [Windows.Media.VisualTreeHelper]::GetParent($up) }
    if (-not $up) { return }
    $E.Handled = $true
    $a = [Windows.Input.MouseWheelEventArgs]::new($E.MouseDevice, $E.Timestamp, $E.Delta)
    $a.RoutedEvent = [Windows.UIElement]::MouseWheelEvent
    $a.Source = $Scroll
    $up.RaiseEvent($a)
}

# 표 칸이 붙을 때: 열 폭을 정하고, 보기가 키를 주면(TableKey, 메모 편집 보기) 그 표의 가로 위치를 되살린다.
# 칸에 다 들어가는 표는 가로 스크롤이 꺼져 0이 된다(그 0도 기억)
function Restore-WtMdTableScroll($Scroll) {
    $t = $Scroll.Content.Document.Blocks.FirstBlock
    if ($t -is [Windows.Documents.Table]) { Set-WtDocumentTableWidths $t }
    if (-not ($t.Tag -is [hashtable] -and $t.Tag.Laid)) { return }   # 아직 바깥 배치 전: 폭을 정한 뒤 첫 스크롤 변경에서 다시 부른다
    $key = Get-WtMdTableScrollKey $Scroll
    $saved = $Scroll.Tag.State.TableScroll
    if ($null -ne $key -and $saved -is [hashtable] -and $saved.ContainsKey($key)) { $Scroll.ScrollToHorizontalOffset([double]$saved[$key]) }
    $Scroll.Tag.Ready = $true
}
function Save-WtMdTableScroll($Scroll) {
    if (-not $Scroll.Tag.Ready) { return }
    $key = Get-WtMdTableScrollKey $Scroll
    $saved = $Scroll.Tag.State.TableScroll
    if ($null -ne $key -and $saved -is [hashtable]) { $saved[$key] = if ($Scroll.HorizontalScrollBarVisibility -eq 'Disabled') { 0 } else { $Scroll.HorizontalOffset } }
}
function Get-WtMdTableScrollKey($Scroll) {
    $st = $Scroll.Tag.State
    if ($st -isnot [hashtable] -or -not $st.TableKey -or -not $Scroll.Parent) { return $null }
    try { & $st.TableKey $Scroll.Parent | Select-Object -Last 1 } catch { $null }
}

# 바깥 선택이 바뀌면 표 칸의 칠과 선택을 지운다. 바깥 선택이 표 블록을 덮으면 WPF가 블록을 선택 색으로 덮고(Ctrl+A와 같음),
# 표 안에서 시작 · 끝나는 끌기는 Set-WtMdCrossSelection이 다시 칠한다. 포커스를 가진 표 칸(그 안에서 고르는 중)은 둔다. -Clear는 모두 지운다
function Sync-WtMdTableSelection($View, [switch]$Clear) {
    foreach ($holder in @(Get-WtMdViewTables $View)) {
        $box = Get-WtMarkdownTableView $holder
        if (-not $Clear -and $box.IsKeyboardFocused) { continue }
        Set-WtMdTableMark $box $null $null
        if (-not $box.Selection.IsEmpty) { $box.Selection.Select($box.Document.ContentStart, $box.Document.ContentStart) }
    }
}
# 지금 보기 문서에 든 표 칸 블록(지난 문서의 것은 뺀다)
function Get-WtMdViewTables($View) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or $null -eq $st.Tables) { return }
    foreach ($holder in @($st.Tables)) {
        $box = Get-WtMarkdownTableView $holder
        if (-not $box -or -not $box.Document) { continue }
        try { if ([object]::ReferenceEquals($holder.ContentStart.DocumentStart.Parent, $View.Document)) { $holder } } catch { }
    }
}

# 표 칸 안 [From, To) 글자 자리를 선택 색으로 덮는다(템플릿의 Mark). From이 $null이면 지운다. 상자 크기가 바뀌면 다시 잰다
function Set-WtMdTableMark($Box, $From, $To) {
    $mark = if ($Box.Template) { $Box.Template.FindName('Mark', $Box) }
    if ($null -eq $From) {
        if ($Box.Tag -is [hashtable]) { $Box.Tag.Mark = $null }
        if ($mark -and $mark.Data) { $mark.Data = $null }
        return
    }
    if ($Box.Tag -isnot [hashtable]) {
        $Box.Tag = @{ Mark = $null }
        $Box.Add_SizeChanged({ param($s, $e) $m = $s.Tag.Mark; if ($m) { Set-WtMdTableMark $s $m.From $m.To } })
    }
    $Box.Tag.Mark = @{ From = $From; To = $To }
    if (-not $mark) { return }
    $geometry = [Windows.Media.GeometryGroup]::new()
    foreach ($r in (Get-WtMdRangeRects $From $To)) { $geometry.Children.Add([Windows.Media.RectangleGeometry]::new($r)) }
    $mark.Data = $geometry
}

# 글 범위의 줄마다 글자 사각형(상자 좌표). 칸 · 줄 경계에서 나눈다
function Get-WtMdRangeRects($From, $To) {
    $rects = [Collections.Generic.List[Windows.Rect]]::new()
    $tp = $From
    while ($tp -and $tp.CompareTo($To) -lt 0) {
        if ($tp.GetPointerContext('Forward') -eq 'Text') {
            $n = [Math]::Min($tp.GetTextInRun('Forward').Length, $tp.GetOffsetToPosition($To))
            $a = $tp.GetCharacterRect('Forward'); $z = $tp.GetPositionAtOffset($n).GetCharacterRect('Backward')
            if ([Math]::Abs($a.Top - $z.Top) -lt 0.5) {
                if ($z.X -gt $a.X) { $rects.Add([Windows.Rect]::new($a.X, $a.Top, $z.X - $a.X, [Math]::Max($a.Height, $z.Height))) }
            } else {
                # 줄이 바뀌는 조각: 글자마다 재서 같은 줄끼리 잇는다
                $line = $null
                for ($i = 0; $i -lt $n; $i++) {
                    $c = $tp.GetPositionAtOffset($i).GetCharacterRect('Forward'); $d = $tp.GetPositionAtOffset($i + 1).GetCharacterRect('Backward')
                    if ([Math]::Abs($c.Top - $d.Top) -ge 0.5 -or $d.X -le $c.X) { continue }
                    if ($line -and [Math]::Abs($line.Top - $c.Top) -lt 0.5) { $line = [Windows.Rect]::new($line.X, $line.Top, $d.X - $line.X, $line.Height) }
                    else { if ($line) { $rects.Add($line) }; $line = [Windows.Rect]::new($c.X, $c.Top, $d.X - $c.X, $c.Height) }
                }
                if ($line) { $rects.Add($line) }
            }
            $tp = $tp.GetPositionAtOffset($n)
            continue
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    , $rects
}

# 표 칸 안 [From, To) 글: 칸은 탭, 행은 줄바꿈(TextRange는 칸을 넘으면 칸 · 행 전체로 넓혀서 직접 모은다)
function Get-WtMdTableRangeText($From, $To) {
    $sb = [Text.StringBuilder]::new()
    $tp = $From
    while ($tp -and $tp.CompareTo($To) -lt 0) {
        $context = $tp.GetPointerContext('Forward')
        if ($context -eq 'Text') {
            $n = [Math]::Min($tp.GetTextInRun('Forward').Length, $tp.GetOffsetToPosition($To))
            [void]$sb.Append($tp.GetTextInRun('Forward').Substring(0, $n))
            $tp = $tp.GetPositionAtOffset($n)
            continue
        }
        if ($context -eq 'ElementEnd') {
            $element = $tp.GetAdjacentElement('Forward')
            if ($element -is [Windows.Documents.TableCell] -and $element.Parent.Cells.IndexOf($element) -lt $element.Parent.Cells.Count - 1) { [void]$sb.Append("`t") }
            elseif ($element -is [Windows.Documents.TableRow]) { [void]$sb.Append("`r`n") }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    $sb.ToString().TrimEnd("`r", "`n")
}

# 누름이 링크 · 단추 · 스크롤 막대에 닿았나(그것들은 고르기를 시작하지 않는다)
function Test-WtMdPassThrough($El, $Stop) {
    $pending = [Collections.Generic.Queue[object]]::new()
    $seen = [Collections.Generic.HashSet[Windows.DependencyObject]]::new()
    if ($El -is [Windows.DependencyObject]) { $pending.Enqueue($El) }
    while ($pending.Count) {
        $node = $pending.Dequeue()
        if ([object]::ReferenceEquals($node, $Stop) -or -not $seen.Add($node)) { continue }
        if ($node -is [Windows.Controls.Primitives.ButtonBase] -or $node -is [Windows.Documents.Hyperlink] -or $node -is [Windows.Controls.Primitives.ScrollBar]) { return $true }
        $logical = [Windows.LogicalTreeHelper]::GetParent($node)
        if ($logical) { $pending.Enqueue($logical) }
        if ($node -is [Windows.Media.Visual]) { $visual = [Windows.Media.VisualTreeHelper]::GetParent($node); if ($visual) { $pending.Enqueue($visual) } }
    }
    $false
}

<#
끌어 고르기(읽기 보기). 같은 문서(본문 또는 한 표 칸) 안은 WPF 기본 고르기 그대로다.
표 경계를 넘으면 바깥 보기가 이어받아(표 칸에서 시작했으면 그 마우스 잡기를 가져옴) 본문 선택은 표 블록 앞 · 뒤까지,
시작 · 끝 표 칸은 고른 쪽 칸 글만, 사이 표 칸은 전체를 고른다(Sync-WtMdTableSelection). 표를 가로로 옮겨도 좌표는 Get-WtMarkdownPositionFromPoint가 따라간다
#>
function Start-WtMdDrag($View, $E) {
    $st = $View.Tag
    if ($st -isnot [hashtable]) { return }
    $st.Drag = $null
    if ($st.TableFocus -eq $false -or $null -eq $st.Tables -or -not $st.Tables.Count) { return }
    if (Test-WtMdPassThrough $E.OriginalSource $View) { return }
    if (([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Shift) -ne 0) { return }   # Shift+누름 넓히기는 기본 동작
    $pos = Get-WtMarkdownPositionFromPoint $View ($E.GetPosition($View))
    if (-not $pos) { return }
    $st.Drag = @{ Anchor = $pos; Cross = $false }
    # 새로 고른다: 앞서 칠한 표 칸 선택을 지우고, 표 안에서 시작하면 본문 선택은 접는다(복사 · 찾기 칸 채우기는 그 표 칸 선택)
    if ((Get-WtMarkdownTableBlock $pos) -and -not $View.Selection.IsEmpty) { $View.Selection.Select($View.Selection.Start, $View.Selection.Start) }
    Sync-WtMdTableSelection $View -Clear
}
function Update-WtMdDrag($View, $E) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or -not $st.Drag -or $st.Drag.Busy) { return }   # 마우스를 잡을 때 WPF가 바로 보내는 이동은 건너뛴다
    if ($E.LeftButton -ne [Windows.Input.MouseButtonState]::Pressed) { $st.Drag = $null; return }
    $drag = $st.Drag
    $cur = Get-WtMarkdownPositionFromPoint $View ($E.GetPosition($View))
    if (-not $cur) { return }
    $drag.Busy = $true
    try {
        if (-not $drag.Cross) {
            if ([object]::ReferenceEquals($drag.Anchor.DocumentStart.Parent, $cur.DocumentStart.Parent)) { return }
            $drag.Cross = $true
            if (-not $View.IsMouseCaptured) { [void]$View.Focus(); [void]$View.CaptureMouse() }
        }
        Set-WtMdCrossSelection $View $drag.Anchor $cur
    } finally { $drag.Busy = $false }
}
function Stop-WtMdDrag($View) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or -not $st.Drag) { return }
    if ($st.Drag.Cross -and $View.IsMouseCaptured) { $View.ReleaseMouseCapture() }
    $st.Drag = $null
}
function Set-WtMdCrossSelection($View, $Anchor, $Cur) {
    $aHolder = Get-WtMarkdownTableBlock $Anchor
    $cHolder = Get-WtMarkdownTableBlock $Cur
    if ([object]::ReferenceEquals($Anchor.DocumentStart.Parent, $Cur.DocumentStart.Parent)) {
        if ($aHolder) {
            # 시작한 표 칸 안으로 돌아왔다
            $View.Selection.Select($aHolder.ElementStart, $aHolder.ElementStart)
            Sync-WtMdTableSelection $View -Clear
            $first, $last = if ($Anchor.CompareTo($Cur) -le 0) { $Anchor, $Cur } else { $Cur, $Anchor }
            Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $first $last
        } else { $View.Selection.Select($Anchor, $Cur); Sync-WtMdTableSelection $View -Clear }
        return
    }
    $aKey = if ($aHolder) { $aHolder.ElementStart } else { $Anchor }
    $cKey = if ($cHolder) { $cHolder.ElementStart } else { $Cur }
    $forward = $aKey.CompareTo($cKey) -le 0
    # 본문 선택은 시작 · 끝 표 블록을 빼고 그 사이만: 본문 선택이 표 블록을 덮으면 WPF가 블록 전체를 선택 색으로 덮어 칸 일부만 칠할 수 없다.
    # 사이에 낀 표는 본문 선택이 블록째 칠한다(Ctrl+A와 같음). 시작 · 끝 표는 고른 쪽 칸 글자만 Mark로 칠한다(WPF 선택은 칸을 넘으면 칸 · 행 단위로 넓어짐)
    $from = if (-not $aHolder) { $Anchor } elseif ($forward) { $aHolder.ElementEnd } else { $aHolder.ElementStart }
    $to = if (-not $cHolder) { $Cur } elseif ($forward) { $cHolder.ElementStart } else { $cHolder.ElementEnd }
    $View.Selection.Select($from, $to)
    Sync-WtMdTableSelection $View -Clear   # 본문 선택이 그대로여서 선택 변경이 오지 않은 경우에도 앞 칠을 지운다
    if ($aHolder) {
        $doc = (Get-WtMarkdownTableView $aHolder).Document
        if ($forward) { Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $Anchor $doc.ContentEnd } else { Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $doc.ContentStart $Anchor }
    }
    if ($cHolder) {
        $doc = (Get-WtMarkdownTableView $cHolder).Document
        if ($forward) { Set-WtMdTableMark (Get-WtMarkdownTableView $cHolder) $doc.ContentStart $Cur } else { Set-WtMdTableMark (Get-WtMarkdownTableView $cHolder) $Cur $doc.ContentEnd }
    }
}

# 표 블록(가로 스크롤 칸)이면 안쪽 읽기 전용 상자, 아니면 $null
function Get-WtMarkdownTableView($Block) {
    if ($Block -isnot [Windows.Documents.BlockUIContainer]) { return $null }
    $scroll = $Block.Child
    if ($scroll -is [Windows.Controls.ScrollViewer] -and $scroll.Content -is [Windows.Controls.RichTextBox]) { return $scroll.Content }
    $null
}

# 표 안 문서의 글 자리면 그 표를 담은 바깥 문서의 블록(BlockUIContainer), 아니면 $null
function Get-WtMarkdownTableBlock($Pointer) {
    if (-not $Pointer) { return $null }
    $doc = $Pointer.DocumentStart.Parent
    $box = if ($doc -is [Windows.Documents.FlowDocument]) { $doc.Parent }
    $scroll = if ($box -is [Windows.Controls.RichTextBox]) { $box.Parent }
    $holder = if ($scroll -is [Windows.Controls.ScrollViewer]) { $scroll.Parent }
    if ($holder -is [Windows.Documents.BlockUIContainer] -and [object]::ReferenceEquals((Get-WtMarkdownTableView $holder), $box)) { return $holder }
    $null
}

# 보기 좌표($View 기준)의 글 자리(TextPointer). 표 칸 위면 그 안 문서의 자리를 찾는다(가로로 옮긴 만큼 따라감)
function Get-WtMarkdownPositionFromPoint($View, [Windows.Point]$Point) {
    $node = $View.InputHitTest($Point)
    while ($node -and -not [object]::ReferenceEquals($node, $View)) {
        if ($node -is [Windows.Controls.RichTextBox]) {
            $tp = $node.GetPositionFromPoint($View.TranslatePoint($Point, $node), $true)
            if ($tp) { return $tp }
            break
        }
        $node = if ($node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($node) } else { [Windows.LogicalTreeHelper]::GetParent($node) }
    }
    $View.GetPositionFromPoint($Point, $true)
}

<#
보기 안 글 범위를 고른다(찾기). 표 안이면 그 표 상자에서 고르고 바깥 선택은 지운다. 앞서 고른 다른 표 상자의 선택도 지운다.
표는 고른 곳이 보이게 가로로 옮기고, 바깥 보기는 그 줄이 보이게 세로로 옮긴다. 두 문서에 걸친 범위는 시작 문서 안까지만 고른다
#>
function Select-WtMarkdownRange($View, $Start, $End) {
    if (-not [object]::ReferenceEquals($Start.DocumentStart.Parent, $End.DocumentStart.Parent)) {
        $block = Get-WtMarkdownTableBlock $End
        $End = if ($block -and [object]::ReferenceEquals($block.ElementStart.DocumentStart.Parent, $Start.DocumentStart.Parent)) { $block.ElementStart } else { $Start.DocumentEnd }
    }
    $holder = Get-WtMarkdownTableBlock $Start
    $box = if ($holder) { Get-WtMarkdownTableView $holder } else { $View }
    $st = $View.Tag
    $last = if ($st -is [hashtable]) { $st.SelectionBox }
    if ($last -and -not [object]::ReferenceEquals($last, $box) -and $last.Document) { $last.Selection.Select($last.Document.ContentStart, $last.Document.ContentStart) }
    if ($holder) { $View.Selection.Select($View.Document.ContentStart, $View.Document.ContentStart) }
    $box.Selection.Select($Start, $End)
    if ($st -is [hashtable]) { $st.SelectionBox = $box }
    if (-not $holder) {
        $p = $Start.Parent
        if ($p -is [Windows.FrameworkContentElement]) { $p.BringIntoView() }
        return
    }
    $scroll = $holder.Child
    $box.UpdateLayout()
    $a = $Start.GetCharacterRect('Forward'); $z = $End.GetCharacterRect('Backward')
    if ($a.IsEmpty) { return }
    $left = $a.X; $right = if ($z.IsEmpty) { $a.X } else { [Math]::Max($a.X, $z.X) }
    $from = $scroll.HorizontalOffset; $port = $scroll.ViewportWidth
    if ($right - $left -gt $port - 16 -or $left -lt $from) { $scroll.ScrollToHorizontalOffset($left - 8) }
    elseif ($right -gt $from + $port) { $scroll.ScrollToHorizontalOffset($right - $port + 8) }
    $top = $box.TranslatePoint([Windows.Point]::new(0, $a.Y), $scroll).Y
    $scroll.BringIntoView([Windows.Rect]::new(0, $top, 1, [Math]::Max(1, $a.Height)))
}

# 보기에서 고른 글. 바깥 선택이 표를 지나면 표 글(칸은 탭, 행은 줄바꿈)도 넣고, 표에서 시작 · 끝난 끌기면 앞뒤 표 칸의 고른 글을 붙인다.
# 바깥 선택이 없으면 포커스가 있는 표 상자의 선택
function Get-WtMarkdownSelectedText($View) {
    $text = Get-WtMdSelectionText $View
    if ($text) { return $text }
    $focused = [Windows.Input.Keyboard]::FocusedElement
    if ($focused -is [Windows.Controls.RichTextBox] -and -not [object]::ReferenceEquals($focused, $View) -and $View.IsAncestorOf($focused)) { return $focused.Selection.Text }
    ''
}

# 바깥 선택 글 + 그 앞 · 뒤에 걸친 표 칸의 고른 글($Tables에 넣은 표 수)
function Get-WtMdSelectionText($View, [ref]$Tables) {
    $sel = $View.Selection
    $before = [Collections.Generic.List[string]]::new(); $after = [Collections.Generic.List[string]]::new()
    foreach ($holder in @(Get-WtMdViewTables $View)) {
        $box = Get-WtMarkdownTableView $holder
        # 끌기로 칠한 칸 글(Mark) 또는 찾기 · 표 안 고르기의 선택
        $mark = if ($box.Tag -is [hashtable]) { $box.Tag.Mark }
        $part = if ($mark) { Get-WtMdTableRangeText $mark.From $mark.To } elseif (-not $box.Selection.IsEmpty) { $box.Selection.Text.TrimEnd("`r", "`n") }
        if (-not $part) { continue }
        $at = $holder.ContentStart
        if ($at.CompareTo($sel.Start) -lt 0) { $before.Add($part) }
        elseif ($sel.IsEmpty -or $at.CompareTo($sel.End) -ge 0) { $after.Add($part) }
    }
    $count = 0
    $middle = if ($sel.IsEmpty) { '' } else { (Get-WtMdRangeText $sel.Start $sel.End ([ref]$count)).TrimEnd("`r", "`n") }
    if ($Tables) { $Tables.Value = $count + $before.Count + $after.Count }
    $parts = @(@($before) + @($middle) + @($after) | Where-Object { $_ })
    $text = $parts -join "`r`n"
    if (-not $sel.IsEmpty -and $View.Selection.Text.EndsWith("`n") -and -not $after.Count) { $text += "`r`n" }
    $text
}

# 바깥 문서의 [Start, End) 글. 표 칸(블록 안 스크롤 요소)은 그 안 문서 글(칸은 탭, 행은 줄바꿈)로 바꿔 넣는다($Tables에 넣은 표 수).
# 선택은 표 블록 안(요소 바로 앞)에서 시작할 수 있어서 블록 시작이 아니라 요소 자리에서 알아본다
function Get-WtMdRangeText($Start, $End, [ref]$Tables) {
    $sb = [Text.StringBuilder]::new()
    $count = 0
    $from = $Start; $tp = $Start
    while ($tp -and $tp.CompareTo($End) -lt 0) {
        if ($tp.GetPointerContext('Forward') -eq 'EmbeddedElement') {
            $child = $tp.GetAdjacentElement('Forward')
            $inner = if ($child -is [Windows.FrameworkElement]) { Get-WtMarkdownTableView $child.Parent }
            if ($inner -and $inner.Document) {
                [void]$sb.Append([Windows.Documents.TextRange]::new($from, $tp).Text)
                if ($sb.Length -and $sb.ToString($sb.Length - 1, 1) -ne "`n") { [void]$sb.Append("`r`n") }
                [void]$sb.Append([Windows.Documents.TextRange]::new($inner.Document.ContentStart, $inner.Document.ContentEnd).Text.TrimEnd("`r", "`n"))
                $count++
                $tp = $tp.GetNextContextPosition('Forward'); $from = $tp
                continue
            }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    if ($from -and $from.CompareTo($End) -lt 0) { [void]$sb.Append([Windows.Documents.TextRange]::new($from, $End).Text) }
    if ($Tables) { $Tables.Value = $count }
    $sb.ToString()
}

# 바깥 보기에서 복사: 고른 범위가 표 칸을 지나면 표 글까지 글로 넣는다(표 칸은 따로 든 문서라 기본 복사에서 빠진다)
function Invoke-WtMdCopy($View, $E) {
    if ($E.Command -ne [Windows.Input.ApplicationCommands]::Copy -or -not [object]::ReferenceEquals($E.OriginalSource, $View)) { return }
    $tables = 0
    $text = Get-WtMdSelectionText $View ([ref]$tables)
    if (-not $tables) { return }
    try { [Windows.Clipboard]::SetText($text); $E.Handled = $true } catch { }
}

# 맨 앞 속성(--- 사이): 이름 · 값 두 열 표
function New-WtMdProps($B, $St) {
    $t = [Windows.Documents.Table]::new()
    Set-WtMdStyle $t 'Md.Props'
    foreach ($w in 1, 3) {
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new($w, 'Star')
        $t.Columns.Add($col)
    }
    $g = [Windows.Documents.TableRowGroup]::new()
    foreach ($it in $B.Items) {
        $tr = [Windows.Documents.TableRow]::new()
        foreach ($pair in @(@('Md.PropKey', $it.Key), @('Md.PropValue', $it.Value))) {
            $cell = [Windows.Documents.TableCell]::new()
            Set-WtMdStyle $cell $pair[0]
            $p = New-WtMdPara 'Md.PTight'
            $p.Inlines.Add((New-WtMdRun $pair[1]))
            $cell.Blocks.Add($p)
            $tr.Cells.Add($cell)
        }
        $g.Rows.Add($tr)
    }
    $t.RowGroups.Add($g)
    $t
}

# ---- 인쇄용 마크다운 FlowDocument 생성 (화면과 독립된 고정 용지 색 · 표 페이지 흐름 · 접힌 콜아웃 펼침)
$script:printBrushCache = @{}

function Get-WtMdPrintBrush([string]$Hex) {
    if (-not $Hex) { return $null }
    if (-not $script:printBrushCache.ContainsKey($Hex)) {
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($Hex))
        $brush.Freeze()
        $script:printBrushCache[$Hex] = $brush
    }
    $script:printBrushCache[$Hex]
}

function New-WtMdPrintPalette([bool]$Shading) {
    $ink = Get-WtMdPrintBrush '#1D2B3A'
    $sub = Get-WtMdPrintBrush '#465668'
    $muted = Get-WtMdPrintBrush '#526172'
    $paper = Get-WtMdPrintBrush '#FFFFFF'
    if ($Shading) {
        return @{
            Paper         = $paper
            Ink           = $ink
            SubInk        = $sub
            MutedInk      = $muted
            Border        = Get-WtMdPrintBrush '#DAE0E6'
            Divider       = Get-WtMdPrintBrush '#E6EDF4'
            ControlBorder = Get-WtMdPrintBrush '#74808F'
            QuoteBar      = Get-WtMdPrintBrush '#C2C8D0'
            Accent        = Get-WtMdPrintBrush '#226EBE'
            AccentSoft    = Get-WtMdPrintBrush '#E8F2FC'
            SubtleBg      = Get-WtMdPrintBrush '#F5F9FE'
            InlineCodeBg  = Get-WtMdPrintBrush '#DCEBFA'
            MarkBg        = Get-WtMdPrintBrush '#E8F2FC'
            Code          = @{
                Command  = Get-WtMdPrintBrush '#6639BA'
                String   = Get-WtMdPrintBrush '#0A3069'
                Keyword  = Get-WtMdPrintBrush '#C4243B'
                Variable = Get-WtMdPrintBrush '#953800'
                Comment  = $muted
                Inserted = Get-WtMdPrintBrush '#1A6E3E'
                Deleted  = Get-WtMdPrintBrush '#B42820'
                Number   = $ink
                Type     = $ink
                Attr     = $ink
            }
            Callout       = @{
                Blue   = @{ Bar = (Get-WtMdPrintBrush '#226EBE'); Title = (Get-WtMdPrintBrush '#226EBE'); Bg = (Get-WtMdPrintBrush '#E8F2FC') }
                Teal   = @{ Bar = (Get-WtMdPrintBrush '#0B6B69'); Title = (Get-WtMdPrintBrush '#0B6B69'); Bg = (Get-WtMdPrintBrush '#E2F1F0') }
                Green  = @{ Bar = (Get-WtMdPrintBrush '#1A6E3E'); Title = (Get-WtMdPrintBrush '#1A6E3E'); Bg = (Get-WtMdPrintBrush '#E6F4EC') }
                Orange = @{ Bar = (Get-WtMdPrintBrush '#8A5300'); Title = (Get-WtMdPrintBrush '#8A5300'); Bg = (Get-WtMdPrintBrush '#FCF2DE') }
                Red    = @{ Bar = (Get-WtMdPrintBrush '#B42820'); Title = (Get-WtMdPrintBrush '#B42820'); Bg = (Get-WtMdPrintBrush '#FBE9E7') }
                Purple = @{ Bar = (Get-WtMdPrintBrush '#6A44B5'); Title = (Get-WtMdPrintBrush '#6A44B5'); Bg = (Get-WtMdPrintBrush '#F0ECFA') }
                Gray   = @{ Bar = $sub; Title = $sub; Bg = (Get-WtMdPrintBrush '#EEF0F3') }
            }
        }
    }
    $plainCallout = @{ Bar = $sub; Title = $ink; Bg = $null }
    @{
        Paper         = $paper
        Ink           = $ink
        SubInk        = $sub
        MutedInk      = $muted
        Border        = Get-WtMdPrintBrush '#8C96A2'
        Divider       = Get-WtMdPrintBrush '#B8C0CA'
        ControlBorder = $muted
        QuoteBar      = $muted
        Accent        = $ink
        AccentSoft    = $null
        SubtleBg      = $null
        InlineCodeBg  = $null
        MarkBg        = $null
        Code          = @{
            Command  = $ink
            String   = $ink
            Keyword  = $ink
            Variable = $ink
            Comment  = $muted
            Inserted = $ink
            Deleted  = $ink
            Number   = $ink
            Type     = $ink
            Attr     = $ink
        }
        Callout       = @{
            Blue = $plainCallout; Teal = $plainCallout; Green = $plainCallout; Orange = $plainCallout
            Red = $plainCallout; Purple = $plainCallout; Gray = $plainCallout
        }
    }
}

function New-WtMdPrintTagChip([string]$TagText, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $clean = if ($TagText.StartsWith('#')) { $TagText } else { "#$TagText" }
    $chip = [Windows.Controls.Border]::new()
    $chip.CornerRadius = [Windows.CornerRadius]::new(3)
    $chip.Padding = [Windows.Thickness]::new([Math]::Round(6 * $sc, 1), [Math]::Round(1 * $sc, 1), [Math]::Round(6 * $sc, 1), [Math]::Round(1 * $sc, 1))
    $chip.Margin = [Windows.Thickness]::new(0, 0, [Math]::Round(5 * $sc, 1), 0)
    $chip.VerticalAlignment = 'Center'
    if ($Pctx.Shading) {
        $chip.Background = $pal.AccentSoft
        $chip.BorderThickness = [Windows.Thickness]::new(0)
    } else {
        $chip.Background = $pal.Paper
        $chip.BorderBrush = $pal.ControlBorder
        $chip.BorderThickness = [Windows.Thickness]::new(0.75)
    }
    $tb = [Windows.Controls.TextBlock]::new()
    $tb.Text = $clean
    $tb.FontFamily = $Pctx.UiFont
    $tb.FontSize = [Math]::Round(10.5 * $sc, 2)
    $tb.Foreground = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
    $chip.Child = $tb
    $ic = [Windows.Documents.InlineUIContainer]::new($chip)
    $ic.BaselineAlignment = 'Center'
    $ic
}

function New-WtMdPrintTaskBox([bool]$Checked, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $side = [Math]::Round(12 * $sc, 1)
    $box = [Windows.Controls.Border]::new()
    $box.Width = $side
    $box.Height = $side
    $box.CornerRadius = [Windows.CornerRadius]::new(2)
    $box.VerticalAlignment = 'Center'
    if ($Checked) {
        $box.Background = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
        $box.BorderThickness = [Windows.Thickness]::new(0)
        $path = [Windows.Shapes.Path]::new()
        $path.Data = [Windows.Media.Geometry]::Parse('M 2.5,6 L 5,8.5 L 9.5,3.5')
        $path.Stroke = $pal.Paper
        $path.StrokeThickness = 1.5
        $path.StrokeStartLineCap = 'Round'
        $path.StrokeEndLineCap = 'Round'
        $path.StrokeLineJoin = 'Round'
        $path.Stretch = 'Uniform'
        $path.Margin = [Windows.Thickness]::new([Math]::Round(2 * $sc, 1))
        $box.Child = $path
    } else {
        $box.Background = $pal.Paper
        $box.BorderBrush = $pal.ControlBorder
        $box.BorderThickness = [Windows.Thickness]::new(1)
    }
    $ic = [Windows.Documents.InlineUIContainer]::new($box)
    $ic.BaselineAlignment = 'Center'
    $ic
}

function New-WtMdPrintImage($ImgModel, $Pctx, [switch]$Inline) {
    if ((Get-WtMdLinkKind $ImgModel.Url) -ne 'file') { return $null }
    $resolved = Resolve-WtMdPath ([uri]::UnescapeDataString($ImgModel.Url)) $Pctx.BaseDir
    if (-not $resolved) { return $null }
    if ($script:imageExt -notcontains [IO.Path]::GetExtension($resolved).ToLowerInvariant()) { return $null }
    if (-not [IO.File]::Exists($resolved)) { return $null }
    try {
        $fi = [IO.FileInfo]::new($resolved)
        if ($fi.Length -le 0 -or $fi.Length -gt $script:imageMaxBytes) { return $null }
        $bytes = [IO.File]::ReadAllBytes($resolved)
        $ms = [IO.MemoryStream]::new($bytes, $false)
        try {
            $bmp = [Windows.Media.Imaging.BitmapImage]::new()
            $bmp.BeginInit()
            $bmp.CacheOption = 'OnLoad'
            $bmp.StreamSource = $ms
            $bmp.EndInit()
            $bmp.Freeze()
        } finally { $ms.Dispose() }
        $img = [Windows.Controls.Image]::new()
        $img.Source = $bmp
        $img.Stretch = 'Uniform'
        $img.StretchDirection = 'DownOnly'
        $img.HorizontalAlignment = 'Left'
        $wantW = if ($ImgModel.Width -gt 0) { [double]$ImgModel.Width } else { [double]$bmp.PixelWidth }
        $img.MaxWidth = [Math]::Max(32.0, [Math]::Min($wantW, $Pctx.ContentWidth))
        $img.MaxHeight = if ($Inline -and -not $ImgModel.Width) { [Math]::Min(220.0, $Pctx.MaxFigureHeight) } else { $Pctx.MaxFigureHeight }
        return $img
    } catch { return $null }
}

function Add-WtMdPrintInlines($Inlines, $Items, $Pctx) {
    foreach ($item in @($Items)) {
        if ($null -eq $item) { continue }
        $el = New-WtMdPrintInline $item $Pctx
        foreach ($node in @($el)) { if ($node) { $Inlines.Add($node) } }
    }
}

function New-WtMdPrintSpan($Items, $Pctx) {
    $sp = [Windows.Documents.Span]::new()
    Add-WtMdPrintInlines $sp.Inlines $Items $Pctx
    $sp
}

function New-WtMdPrintInline($Item, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    switch ($Item.T) {
        'text' { return [Windows.Documents.Run]::new($Item.Text) }
        'soft' { return [Windows.Documents.LineBreak]::new() }
        'br' { return [Windows.Documents.LineBreak]::new() }
        'em' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.FontStyle = 'Italic'; return $sp }
        'strong' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.FontWeight = 'SemiBold'; return $sp }
        'del' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.TextDecorations = [Windows.TextDecorations]::Strikethrough; return $sp }
        'ins' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.TextDecorations = [Windows.TextDecorations]::Underline; return $sp }
        'mark' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            if ($pal.MarkBg) { $sp.Background = $pal.MarkBg } else { $sp.FontWeight = 'SemiBold' }
            return $sp
        }
        'sup' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            $sp.BaselineAlignment = 'Superscript'
            $sp.FontSize = [Math]::Round(10 * $sc, 2)
            return $sp
        }
        'sub' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            $sp.BaselineAlignment = 'Subscript'
            $sp.FontSize = [Math]::Round(10 * $sc, 2)
            return $sp
        }
        'span' { return New-WtMdPrintSpan $Item.Inl $Pctx }
        { $_ -in 'code', 'math' } {
            $run = [Windows.Documents.Run]::new($Item.Text)
            $run.FontFamily = $Pctx.MonoFont
            $run.FontSize = [Math]::Round(12 * $sc, 2)
            if ($pal.InlineCodeBg) { $run.Background = $pal.InlineCodeBg }
            return $run
        }
        'task' { return New-WtMdPrintTaskBox ([bool]$Item.Checked) $Pctx }
        'link' {
            if ($Item.Kind -eq 'anchor' -and $Item.Target -match '^\^') { return New-WtMdPrintSpan $Item.Inl $Pctx }
            $sp = [Windows.Documents.Span]::new()
            $sp.Foreground = $pal.Accent
            $sp.TextDecorations = [Windows.TextDecorations]::Underline
            Add-WtMdPrintInlines $sp.Inlines $Item.Inl $Pctx
            return $sp
        }
        'tag' {
            $run = [Windows.Documents.Run]::new("#$($Item.Text)")
            $run.Foreground = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
            if ($pal.AccentSoft) { $run.Background = $pal.AccentSoft }
            return $run
        }
        'image' {
            $img = New-WtMdPrintImage $Item $Pctx -Inline
            if ($img) { return [Windows.Documents.InlineUIContainer]::new($img) }
            $label = if ($Item.Alt) { $Item.Alt } else { $Item.Url }
            $run = [Windows.Documents.Run]::new("[그림: $label]")
            $run.Foreground = $pal.MutedInk
            return $run
        }
        'fn' {
            $run = [Windows.Documents.Run]::new("[$($Item.Order)]")
            $run.BaselineAlignment = 'Superscript'
            $run.FontSize = [Math]::Round(10 * $sc, 2)
            $run.Foreground = $pal.Accent
            return $run
        }
        'fnback' { return $null }
    }
    $null
}

function New-WtMdPrintPara([double]$Bottom = 0.0, [double]$Top = 0.0) {
    $para = [Windows.Documents.Paragraph]::new()
    $para.Margin = [Windows.Thickness]::new(0, $Top, 0, $Bottom)
    $para
}

function New-WtMdPrintCode($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $lang = (([string]$Block.Lang) -split '\s+')[0].ToLowerInvariant()
    $renderer = $script:codeRenderers[$lang]
    if ($renderer) {
        try {
            $el = @(& $renderer.Render $Block.Text | Where-Object { $_ -is [Windows.UIElement] }) | Select-Object -Last 1
            if (-not $el) { throw '다이어그램을 만들지 못했습니다.' }
            $vb = [Windows.Controls.Viewbox]::new()
            $vb.Stretch = 'Uniform'
            $vb.StretchDirection = 'DownOnly'
            $vb.MaxWidth = [Math]::Max(80.0, $Pctx.ContentWidth - 20.0)
            $vb.MaxHeight = $Pctx.MaxFigureHeight
            $vb.HorizontalAlignment = 'Left'
            $vb.Child = $el
            $frame = [Windows.Controls.Border]::new()
            $frame.Resources.MergedDictionaries.Add($Pctx.DiagramTheme)
            $frame.Background = $pal.Paper
            $frame.BorderBrush = $pal.Border
            $frame.BorderThickness = [Windows.Thickness]::new(1)
            $frame.CornerRadius = [Windows.CornerRadius]::new(4)
            $frame.Padding = [Windows.Thickness]::new(8)
            $frame.HorizontalAlignment = 'Left'
            $frame.Child = $vb
            $holder = [Windows.Documents.BlockUIContainer]::new($frame)
            $holder.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
            return $holder
        } catch { }
    }
    $sec = [Windows.Documents.Section]::new()
    if ($pal.SubtleBg) { $sec.Background = $pal.SubtleBg }
    $sec.BorderBrush = $pal.Border
    $sec.BorderThickness = [Windows.Thickness]::new(1)
    $padX = [Math]::Round(10 * $sc, 1)
    $padY = [Math]::Round(8 * $sc, 1)
    $sec.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
    $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
    $para = New-WtMdPrintPara 0
    $para.FontFamily = $Pctx.MonoFont
    $para.FontSize = [Math]::Round(12 * $sc, 2)
    $para.LineHeight = [Math]::Round(18.5 * $sc, 2)
    $para.Foreground = $pal.Ink
    foreach ($tok in (Get-WtCodeTokens $Block.Text $lang)) {
        $parts = $tok.Text -split "`n"
        for ($idx = 0; $idx -lt $parts.Count; $idx++) {
            if ($idx -gt 0) { $para.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            if (-not $parts[$idx]) { continue }
            $run = [Windows.Documents.Run]::new($parts[$idx])
            if ($tok.Kind -and $pal.Code.ContainsKey($tok.Kind)) { $run.Foreground = $pal.Code[$tok.Kind] }
            $para.Inlines.Add($run)
        }
    }
    $sec.Blocks.Add($para)
    $sec
}

function New-WtMdPrintTable($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $tbl = [Windows.Documents.Table]::new()
    $tbl.CellSpacing = 0
    $tbl.BorderBrush = $pal.Border
    $tbl.BorderThickness = [Windows.Thickness]::new(1)
    $tbl.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
    $colCount = @($Block.Align).Count
    foreach ($row in $Block.Rows) { $colCount = [Math]::Max($colCount, @($row.Cells).Count) }
    if ($colCount -lt 1) { $colCount = 1 }
    $weights = [double[]]::new($colCount)
    $wSum = 0.0
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $cw = 4.0
        foreach ($row in $Block.Rows) {
            if ($ci -lt @($row.Cells).Count) {
                $len = (Get-WtMdBlocksText $row.Cells[$ci]).Length
                if ($len -gt $cw) { $cw = [double]$len }
            }
        }
        $weights[$ci] = [Math]::Min($cw, 36.0)
        $wSum += $weights[$ci]
    }
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new((10.0 * $weights[$ci] / $wSum), 'Star')
        $tbl.Columns.Add($col)
    }
    $group = [Windows.Documents.TableRowGroup]::new()
    $padX = [Math]::Round(8 * $sc, 1)
    $padY = [Math]::Round(5 * $sc, 1)
    $rowCount = @($Block.Rows).Count
    for ($ri = 0; $ri -lt $rowCount; $ri++) {
        $row = $Block.Rows[$ri]
        $tr = [Windows.Documents.TableRow]::new()
        $isLastRow = ($ri -eq $rowCount - 1)
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            $cell = [Windows.Documents.TableCell]::new()
            $cell.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
            $rightW = if ($ci -lt $colCount - 1) { 0.75 } else { 0.0 }
            $bottomW = if ($row.Header) { 1.0 } elseif ($isLastRow) { 0.0 } else { 0.75 }
            $cell.BorderBrush = if ($row.Header) { $pal.Border } else { $pal.Divider }
            $cell.BorderThickness = [Windows.Thickness]::new(0, 0, $rightW, $bottomW)
            if ($row.Header) {
                $cell.FontWeight = 'SemiBold'
                if ($pal.SubtleBg) { $cell.Background = $pal.SubtleBg }
            }
            $align = if ($ci -lt @($Block.Align).Count) { $Block.Align[$ci] } else { '' }
            if ($align) {
                $cell.TextAlignment = switch ($align) { 'center' { 'Center' } 'right' { 'Right' } default { 'Left' } }
            }
            if ($ci -lt @($row.Cells).Count) {
                foreach ($cb in $row.Cells[$ci]) { Add-WtMdPrintBlock $cell.Blocks $cb $Pctx $true }
            }
            if (-not $cell.Blocks.Count) { $cell.Blocks.Add((New-WtMdPrintPara 0)) }
            Set-WtMdEdgeMargins $cell.Blocks
            $tr.Cells.Add($cell)
        }
        $group.Rows.Add($tr)
    }
    $tbl.RowGroups.Add($group)
    $tbl
}

function New-WtMdPrintCallout($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $cInfo = $pal.Callout[$Block.Color]
    if (-not $cInfo) { $cInfo = $pal.Callout['Blue'] }
    $sec = [Windows.Documents.Section]::new()
    if ($cInfo.Bg) { $sec.Background = $cInfo.Bg }
    $sec.BorderBrush = $cInfo.Bar
    $sec.BorderThickness = if ($Pctx.Shading) { [Windows.Thickness]::new(3, 0, 0, 0) } else { [Windows.Thickness]::new(3, 0.75, 0.75, 0.75) }
    $padX = [Math]::Round(12 * $sc, 1)
    $padY = [Math]::Round(8 * $sc, 1)
    $sec.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
    $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))

    $headPara = New-WtMdPrintPara ([Math]::Round(5 * $sc, 1))
    $headPara.FontWeight = 'SemiBold'
    $headPara.Foreground = $cInfo.Title
    $headPara.KeepWithNext = $true
    $iconRun = [Windows.Documents.Run]::new([string][char]$Block.Icon)
    $iconRun.FontFamily = $Pctx.IconFont
    $headPara.Inlines.Add($iconRun)
    $headPara.Inlines.Add([Windows.Documents.Run]::new('  '))
    Add-WtMdPrintInlines $headPara.Inlines $Block.Title $Pctx
    $sec.Blocks.Add($headPara)

    # 접힌 콜아웃([-])도 인쇄에서는 항상 펼쳐서 본문을 모두 출력한다
    $bodySec = [Windows.Documents.Section]::new()
    foreach ($child in $Block.Blocks) { Add-WtMdPrintBlock $bodySec.Blocks $child $Pctx $false }
    if ($bodySec.Blocks.Count) {
        Set-WtMdEdgeMargins $bodySec.Blocks
        $sec.Blocks.Add($bodySec)
    } else {
        $headPara.Margin = [Windows.Thickness]::new(0)
    }
    $sec
}

function New-WtMdPrintList($Block, $Pctx, [bool]$Nested) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $list = [Windows.Documents.List]::new()
    $list.Margin = if ($Nested) { [Windows.Thickness]::new(0, [Math]::Round(3 * $sc, 1), 0, 0) } else { [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1)) }
    $list.Padding = [Windows.Thickness]::new([Math]::Round(22 * $sc, 1), 0, 0, 0)
    $hasTask = @($Block.Items | Where-Object { $null -ne $_.Task }).Count -gt 0
    $parentNum = [string]$Pctx.ParentNumber
    $outline = $Pctx.Outline -and $Block.Ordered -and ($parentNum -or $Block.Gaps)
    if ($Block.Ordered) {
        $list.MarkerStyle = if ($outline) { 'None' } else { 'Decimal' }
        $list.StartIndex = [Math]::Max(1, $Block.Start)
    } elseif ($hasTask) {
        $list.MarkerStyle = 'None'
    } else {
        $list.MarkerStyle = @('Disc', 'Circle', 'Square')[$Pctx.ListDepth % 3]
    }
    $smallMarker = [string]$list.MarkerStyle -in 'Circle', 'Square'
    if ($smallMarker) { $list.FontSize = [Math]::Round(8.5 * $sc, 2) }
    $Pctx.ListDepth++
    $num = $list.StartIndex
    try {
        foreach ($it in $Block.Items) {
            if ($Pctx.Outline) {
                if ($it.Order) { $num = [int]$it.Order }
                $Pctx.ParentNumber = if ($Block.Ordered) { "$parentNum$num." } else { '' }
            }
            $li = [Windows.Documents.ListItem]::new()
            $li.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(3 * $sc, 1))
            if ($smallMarker) { $li.FontSize = [Math]::Round(13.5 * $sc, 2) }
            foreach ($cb in $it.Blocks) { Add-WtMdPrintBlock $li.Blocks $cb $Pctx (-not $Block.Loose) }
            if (-not $li.Blocks.Count) { $li.Blocks.Add((New-WtMdPrintPara 0)) }
            $firstBlock = $li.Blocks.FirstBlock
            if ($null -ne $it.Task -and $firstBlock -is [Windows.Documents.Paragraph]) {
                $textSpan = [Windows.Documents.Span]::new()
                foreach ($inl in @($firstBlock.Inlines)) { [void]$firstBlock.Inlines.Remove($inl); $textSpan.Inlines.Add($inl) }
                if ($it.Task) { $textSpan.Foreground = $pal.MutedInk }
                $firstBlock.Inlines.Add((New-WtMdPrintTaskBox ([bool]$it.Task) $Pctx))
                $firstBlock.Inlines.Add([Windows.Documents.Run]::new('  '))
                $firstBlock.Inlines.Add($textSpan)
            } elseif ($hasTask -and -not $Block.Ordered -and $firstBlock -is [Windows.Documents.Paragraph]) {
                $dot = [Windows.Documents.Run]::new('•   ')
                if ($firstBlock.Inlines.FirstInline) { $firstBlock.Inlines.InsertBefore($firstBlock.Inlines.FirstInline, $dot) } else { $firstBlock.Inlines.Add($dot) }
            }
            if ($outline) {
                $labelTxt = if ($parentNum) { "$parentNum$num " } else { "$num. " }
                $labelRun = [Windows.Documents.Run]::new($labelTxt)
                if ($firstBlock -isnot [Windows.Documents.Paragraph]) {
                    $firstBlock = New-WtMdPrintPara 0
                    $li.Blocks.InsertBefore($li.Blocks.FirstBlock, $firstBlock)
                }
                if ($firstBlock.Inlines.FirstInline) { $firstBlock.Inlines.InsertBefore($firstBlock.Inlines.FirstInline, $labelRun) } else { $firstBlock.Inlines.Add($labelRun) }
            }
            $num++
            Set-WtMdEdgeMargins $li.Blocks
            $list.ListItems.Add($li)
        }
    } finally { $Pctx.ListDepth--; $Pctx.ParentNumber = $parentNum }
    $list
}

function Add-WtMdPrintBlock($Blocks, $Block, $Pctx, [bool]$Tight = $false) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    switch ($Block.T) {
        'heading' {
            $lvl = [Math]::Clamp([int]$Block.Level, 1, 6)
            $hSizes = @(20.0, 16.5, 15.0, 14.0, 13.5, 13.5)
            $hLines = @(28.0, 24.0, 22.0, 21.0, 20.0, 20.0)
            $hTops  = @(18.0, 16.0, 12.0, 10.0, 8.0, 8.0)
            $hBots  = @(8.0, 6.0, 6.0, 4.0, 4.0, 4.0)
            $para = New-WtMdPrintPara ([Math]::Round($hBots[$lvl - 1] * $sc, 1)) ([Math]::Round($hTops[$lvl - 1] * $sc, 1))
            $para.FontSize = [Math]::Round($hSizes[$lvl - 1] * $sc, 2)
            $para.LineHeight = [Math]::Round($hLines[$lvl - 1] * $sc, 2)
            $para.FontWeight = 'SemiBold'
            $para.KeepWithNext = $true
            if ($lvl -eq 6) { $para.Foreground = $pal.SubInk }
            Add-WtMdPrintInlines $para.Inlines $Block.Inl $Pctx
            $Blocks.Add($para)
        }
        'para' {
            if (@($Block.Inl).Count -eq 1 -and $Block.Inl[0].T -eq 'image') {
                $img = New-WtMdPrintImage $Block.Inl[0] $Pctx
                if ($img) {
                    $holder = [Windows.Documents.BlockUIContainer]::new($img)
                    $holder.Margin = if ($Tight) { [Windows.Thickness]::new(0) } else { [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1)) }
                    $Blocks.Add($holder)
                    return
                }
            }
            $bottom = if ($Tight) { 0.0 } else { [Math]::Round(8 * $sc, 1) }
            $para = New-WtMdPrintPara $bottom
            Add-WtMdPrintInlines $para.Inlines $Block.Inl $Pctx
            $Blocks.Add($para)
        }
        'html' {
            $bottom = if ($Tight) { 0.0 } else { [Math]::Round(8 * $sc, 1) }
            $para = New-WtMdPrintPara $bottom
            Add-WtMdPrintInlines $para.Inlines @(Get-WtMdPlainInlines $Block.Text) $Pctx
            $Blocks.Add($para)
        }
        'list' { $Blocks.Add((New-WtMdPrintList $Block $Pctx $Tight)) }
        'quote' {
            $sec = [Windows.Documents.Section]::new()
            $sec.BorderBrush = $pal.QuoteBar
            $sec.BorderThickness = [Windows.Thickness]::new(3, 0, 0, 0)
            $sec.Padding = [Windows.Thickness]::new([Math]::Round(12 * $sc, 1), 3, 0, 3)
            $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1))
            $sec.Foreground = $pal.SubInk
            foreach ($child in $Block.Blocks) { Add-WtMdPrintBlock $sec.Blocks $child $Pctx $false }
            Set-WtMdEdgeMargins $sec.Blocks
            $Blocks.Add($sec)
        }
        'callout' { $Blocks.Add((New-WtMdPrintCallout $Block $Pctx)) }
        'code' { $Blocks.Add((New-WtMdPrintCode $Block $Pctx)) }
        'math' {
            $para = New-WtMdPrintPara ([Math]::Round(10 * $sc, 1))
            $para.FontFamily = $Pctx.MonoFont
            $para.FontSize = [Math]::Round(12.5 * $sc, 2)
            $para.TextAlignment = 'Center'
            $para.Padding = [Windows.Thickness]::new(10, 6, 10, 6)
            if ($pal.SubtleBg) { $para.Background = $pal.SubtleBg } else { $para.BorderBrush = $pal.Border; $para.BorderThickness = [Windows.Thickness]::new(1) }
            $para.Inlines.Add([Windows.Documents.Run]::new($Block.Text))
            $Blocks.Add($para)
        }
        'hr' {
            $line = [Windows.Controls.Border]::new()
            $line.Height = 1
            $line.Background = $pal.Divider
            $holder = [Windows.Documents.BlockUIContainer]::new($line)
            $holder.Margin = [Windows.Thickness]::new(0, [Math]::Round(8 * $sc, 1), 0, [Math]::Round(12 * $sc, 1))
            $Blocks.Add($holder)
        }
        'table' { $Blocks.Add((New-WtMdPrintTable $Block $Pctx)) }
        'props' {
            $tbl = [Windows.Documents.Table]::new()
            $tbl.CellSpacing = 0
            $tbl.BorderBrush = $pal.Border
            $tbl.BorderThickness = [Windows.Thickness]::new(1)
            $tbl.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
            if ($pal.SubtleBg) { $tbl.Background = $pal.SubtleBg }
            foreach ($wt in 2.5, 7.5) {
                $col = [Windows.Documents.TableColumn]::new()
                $col.Width = [Windows.GridLength]::new($wt, 'Star')
                $tbl.Columns.Add($col)
            }
            $grp = [Windows.Documents.TableRowGroup]::new()
            foreach ($it in $Block.Items) {
                $tr = [Windows.Documents.TableRow]::new()
                foreach ($pair in @(@($it.Key, $pal.SubInk), @($it.Value, $pal.Ink))) {
                    $cell = [Windows.Documents.TableCell]::new()
                    $cell.Padding = [Windows.Thickness]::new(8, 4, 8, 4)
                    $pCell = New-WtMdPrintPara 0
                    $pCell.Foreground = $pair[1]
                    $pCell.Inlines.Add([Windows.Documents.Run]::new([string]$pair[0]))
                    $cell.Blocks.Add($pCell)
                    $tr.Cells.Add($cell)
                }
                $grp.Rows.Add($tr)
            }
            $tbl.RowGroups.Add($grp)
            $Blocks.Add($tbl)
        }
        'footnotes' {
            $sec = [Windows.Documents.Section]::new()
            $sec.BorderBrush = $pal.Border
            $sec.BorderThickness = [Windows.Thickness]::new(0, 1, 0, 0)
            $sec.Padding = [Windows.Thickness]::new(0, [Math]::Round(10 * $sc, 1), 0, 0)
            $sec.Margin = [Windows.Thickness]::new(0, [Math]::Round(12 * $sc, 1), 0, 0)
            $sec.FontSize = [Math]::Round(11.5 * $sc, 2)
            $sec.Foreground = $pal.SubInk
            foreach ($it in $Block.Items) {
                $before = $sec.Blocks.Count
                foreach ($child in $it.Blocks) { Add-WtMdPrintBlock $sec.Blocks $child $Pctx $true }
                $firstP = $sec.Blocks | Select-Object -Skip $before -First 1
                if ($firstP -is [Windows.Documents.Paragraph]) {
                    $numRun = [Windows.Documents.Run]::new("$($it.Order). ")
                    if ($firstP.Inlines.FirstInline) { $firstP.Inlines.InsertBefore($firstP.Inlines.FirstInline, $numRun) } else { $firstP.Inlines.Add($numRun) }
                }
            }
            $Blocks.Add($sec)
        }
    }
}

<#
인쇄 · PDF 출력용 FlowDocument를 만든다.
  Text          마크다운 본문
  Title         문서 제목 (IncludeMeta일 때 맨 위에 표시)
  Tags          태그 목록 (IncludeMeta일 때 제목 아래 칩으로 표시)
  Meta          보조 정보(예: '수정일 2026-12-21 10:15')
  IncludeMeta   제목 · 태그 · 수정일 포함 여부
  Shading       배경색 · 코드 음영 인쇄 여부 ($false면 색 바탕을 빼고 흑백 친화 테두리 · 잉크로)
  RawMarkdown   원문 마크다운(고정폭 줄바꿈)으로 인쇄 여부
  FontScale     글자 배율 (0.8 · 0.9 · 1.0 · 1.1 · 1.25)
  PageWidth     용지 폭 (DIP)
  PageHeight    용지 높이 (DIP)
  PagePadding   용지 여백 (DIP, 머리글 · 바닥글 자리 포함)
  BaseDir       상대 경로 그림의 기준 폴더
  Outline       하위 번호 목록을 1.1 1.2 형식으로 그릴지 여부
#>
function New-WtMarkdownPrintDocument {
    param(
        [AllowEmptyString()][string]$Text = '',
        [string]$Title = '',
        [string[]]$Tags = @(),
        [string]$Meta = '',
        [bool]$IncludeMeta = $true,
        [bool]$Shading = $true,
        [bool]$RawMarkdown = $false,
        [double]$FontScale = 1.0,
        [double]$PageWidth = 793.7,
        [double]$PageHeight = 1122.5,
        [Windows.Thickness]$PagePadding = ([Windows.Thickness]::new(75.6)),
        [string]$BaseDir = '',
        [bool]$Outline = $false
    )
    $sc = [Math]::Clamp($FontScale, 0.5, 2.5)
    $pal = New-WtMdPrintPalette $Shading
    $uiFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'UI'))
    $monoFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'Mono'))
    $iconFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'Icon'))
    $contentW = [Math]::Max(120.0, $PageWidth - $PagePadding.Left - $PagePadding.Right)
    $contentH = [Math]::Max(160.0, $PageHeight - $PagePadding.Top - $PagePadding.Bottom)

    $diaTheme = New-WtThemeDictionary
    $diaTheme['B.Card'] = $pal.Paper
    $diaTheme['B.Text'] = $pal.Ink
    $diaTheme['B.SubText'] = $pal.SubInk
    if (-not $Shading) {
        $diaTheme['B.Dia.NodeBg'] = $pal.Paper
        $diaTheme['B.Dia.GroupBg'] = $pal.Paper
        $diaTheme['B.Dia.NoteBg'] = $pal.Paper
        $diaTheme['B.Dia.NodeLine'] = $pal.ControlBorder
        $diaTheme['B.Dia.GroupLine'] = $pal.Border
        $diaTheme['B.Dia.NoteLine'] = $pal.ControlBorder
        $diaTheme['B.Dia.Line'] = $pal.SubInk
    }

    $pctx = @{
        Pal             = $pal
        Shading         = $Shading
        Scale           = $sc
        UiFont          = $uiFont
        MonoFont        = $monoFont
        IconFont        = $iconFont
        ContentWidth    = $contentW
        MaxFigureHeight = [Math]::Max(140.0, $contentH * 0.72)
        BaseDir         = $BaseDir
        ListDepth       = 0
        Outline         = $Outline
        ParentNumber    = ''
        DiagramTheme    = $diaTheme
    }

    $doc = [Windows.Documents.FlowDocument]::new()
    $doc.PageWidth = $PageWidth
    $doc.PageHeight = $PageHeight
    $doc.ColumnWidth = [double]::PositiveInfinity
    $doc.PagePadding = $PagePadding
    $doc.Background = $pal.Paper
    $doc.Foreground = $pal.Ink
    $doc.FontFamily = $uiFont
    $doc.FontSize = [Math]::Round(13.5 * $sc, 2)
    $doc.LineHeight = [Math]::Round(21.5 * $sc, 2)
    $doc.TextAlignment = 'Left'
    $doc.IsOptimalParagraphEnabled = $false
    $doc.IsHyphenationEnabled = $false

    $cleanTags = @($Tags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim() })
    if ($IncludeMeta -and ($Title -or $cleanTags.Count -or $Meta)) {
        if ($Title) {
            $titlePara = New-WtMdPrintPara ([Math]::Round($(if ($cleanTags.Count -or $Meta) { 6 } else { 14 }) * $sc, 1))
            $titlePara.FontSize = [Math]::Round(22 * $sc, 2)
            $titlePara.FontWeight = 'SemiBold'
            $titlePara.LineHeight = [Math]::Round(30 * $sc, 2)
            $titlePara.Foreground = $pal.Ink
            $titlePara.KeepWithNext = $true
            $titlePara.Inlines.Add([Windows.Documents.Run]::new($Title))
            $doc.Blocks.Add($titlePara)
        }
        if ($cleanTags.Count -or $Meta) {
            $metaPara = New-WtMdPrintPara ([Math]::Round(14 * $sc, 1))
            $metaPara.KeepWithNext = $true
            foreach ($tg in $cleanTags) {
                $metaPara.Inlines.Add((New-WtMdPrintTagChip $tg $pctx))
            }
            if ($Meta) {
                if ($cleanTags.Count) { $metaPara.Inlines.Add([Windows.Documents.Run]::new(' ')) }
                $metaRun = [Windows.Documents.Run]::new($Meta)
                $metaRun.FontSize = [Math]::Round(11.5 * $sc, 2)
                $metaRun.Foreground = $pal.MutedInk
                $metaPara.Inlines.Add($metaRun)
            }
            $doc.Blocks.Add($metaPara)
        }
    }

    if ($RawMarkdown) {
        $rawSrc = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
        $rawLines = $rawSrc.Split([char]"`n")
        $rawSize = [Math]::Round(12.5 * $sc, 2)
        $rawLineH = [Math]::Round(19 * $sc, 2)
        foreach ($ln in $rawLines) {
            $rp = New-WtMdPrintPara 0
            $rp.FontFamily = $monoFont
            $rp.FontSize = $rawSize
            $rp.LineHeight = $rawLineH
            $rp.Foreground = $pal.Ink
            $rp.Inlines.Add([Windows.Documents.Run]::new($(if ($ln.Length) { $ln } else { ' ' })))
            $doc.Blocks.Add($rp)
        }
    } else {
        $model = ConvertTo-WtMarkdownModel $Text
        $bodyStart = $doc.Blocks.Count
        foreach ($blk in $model.Blocks) { Add-WtMdPrintBlock $doc.Blocks $blk $pctx $false }
        if ($bodyStart -eq 0) {
            Set-WtMdEdgeMargins $doc.Blocks
        } elseif ($doc.Blocks.LastBlock) {
            $lastM = $doc.Blocks.LastBlock.Margin
            $doc.Blocks.LastBlock.Margin = [Windows.Thickness]::new($lastM.Left, $lastM.Top, $lastM.Right, 0)
        }
    }

    if (-not $doc.Blocks.Count) {
        $emptyPara = New-WtMdPrintPara 0
        $emptyPara.Inlines.Add([Windows.Documents.Run]::new(' '))
        $doc.Blocks.Add($emptyPara)
    }
    $doc
}

# 글자 크기를 바꾸면, 크기를 재서 배치한 그림(다이어그램)이 있는 보기를 다시 그린다.
# 크기는 설정에서 바로 읽으므로(Get-WtFontSize) 셸의 테마 갱신 순서와 상관없다.
Register-WtSettingHandler {
    param($key, $value)
    if ($key -ne 'ui.fontScale') { return }
    foreach ($w in @($script:views)) {
        $v = $w.Target
        if ($v -and $v.Tag.Remeasure) { Set-WtMarkdownText $v $v.Tag.Text }
    }
}

Export-ModuleMember -Function Register-WtMarkdownCodeRenderer, Register-WtMarkdownCallout, ConvertTo-WtMarkdownModel,
    Get-WtMarkdownSnippet, Get-WtMarkdownHeadings, New-WtMarkdownView, Set-WtMarkdownText, Invoke-WtMarkdownLink,
    Get-WtMarkdownUnits, New-WtMarkdownUnitSection, New-WtMarkdownItemMarker, Set-WtMarkdownItemMarker,
    Get-WtMarkdownTableView, Get-WtMarkdownTableBlock, Get-WtMarkdownPositionFromPoint, Select-WtMarkdownRange, Get-WtMarkdownSelectedText,
    New-WtMarkdownPrintDocument
