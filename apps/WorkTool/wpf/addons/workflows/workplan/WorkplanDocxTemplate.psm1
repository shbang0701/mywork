<#
.SYNOPSIS
    Word 양식의 자리표를 채운 새 docx 바이트를 만든다. 원본은 읽기만 한다.
.DESCRIPTION
    WorkplanData의 계획서 자리표를 먼저 해석한다. 양식에서는 {{title}} 같은 값,
    {{purposeLines}} 문단, {{people.name}} 표 행과 셀 안의 {{#pre}} 구간을 쓴다.
    XML로 구조를 판별하고 원문 구간을 복제해 서식과 나머지 부분의 바이트를 보존한다.
.EXAMPLE
    $bytes = ConvertTo-WtWorkplanTemplateDocx -TemplatePath $path -Plan $plan
#>
#Requires -Version 7.0
$ErrorActionPreference = 'Stop'
$script:tplTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
$script:tplWord = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'
$script:tplParts = [regex]::new('\A(?:word/(?:document|header[^/]*|footer[^/]*)|docProps/core)\.xml\z')
$script:tplToken = [regex]::new('\{\{([^{}\r\n]+)\}\}')
$script:tplControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:tplSurrogate = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')
$script:tplReader = [Xml.XmlReaderSettings]::new()
$script:tplReader.DtdProcessing = 'Prohibit'
$script:tplReader.XmlResolver = $null

function Test-WtWorkplanDocxTemplate([string]$Path) {
    $reason = '일반 docx 파일을 선택하세요.'
    try {
        if ([IO.Path]::GetExtension($Path) -ine '.docx') { throw $reason }
        $reason = '양식 파일을 읽을 수 없습니다. 파일과 읽기 권한을 확인하세요.'
        $stream = [IO.File]::OpenRead($Path)
        try {
            $reason = '일반 ZIP 문서가 아닙니다. DRM, 암호 설정 또는 파일 손상을 확인하세요.'
            $zip = [IO.Compression.ZipArchive]::new($stream, 'Read', $true)
            try {
                if (!$zip.GetEntry('word/document.xml')) { $reason = 'word/document.xml이 없는 docx 파일입니다.'; throw $reason }
                # 이미지 등은 풀지 않고 치환할 XML만 스트리밍으로 확인한다.
                foreach ($entry in $zip.Entries) {
                    if ($entry.IsEncrypted) { $reason = '암호화된 docx 양식은 사용할 수 없습니다.'; throw $reason }
                    if (!$script:tplParts.IsMatch($entry.FullName)) { continue }
                    $reason = 'docx 내부 XML이 손상되었거나 지원하지 않는 형식입니다.'
                    $part = $entry.Open()
                    try {
                        $reader = [Xml.XmlReader]::Create($part, $script:tplReader)
                        try {
                            [void]$reader.MoveToContent()
                            if ($entry.FullName -ceq 'word/document.xml' -and
                                ($reader.LocalName -cne 'document' -or $reader.NamespaceURI -cnotin $script:tplWord)) { throw $reason }
                            while ($reader.Read()) { }
                        } finally { $reader.Dispose() }
                    } finally { $part.Dispose() }
                }
            } finally { $zip.Dispose() }
        } finally { $stream.Dispose() }
        [pscustomobject]@{ Ok=$true; Error='' }
    } catch {
        [pscustomobject]@{ Ok=$false; Error=$reason }
    }
}

function Get-WtTemplateValue($Context, [string]$Text) {
    if ($Text.Contains('{')) {
        $parts = Split-WtWorkplanText $Text $Context.Plan $Context.Numbers -StepStyle Title
        $Text = $parts.Text -join ''
    }
    $script:tplSurrogate.Replace($script:tplControl.Replace($Text, ''), [string][char]0xFFFD)
}

function Get-WtTemplateTerm($Context, [string]$Key, [string]$Default) {
    $value = Get-WtField $Context.Terms $Key
    if ($value -isnot [string]) { $value = $Default }
    Get-WtTemplateValue $Context $value
}

function Set-WtTemplateDates($Plan, $Values) {
    $info = Get-WtWorkplanScheduleInfo $Plan
    $culture = [Globalization.CultureInfo]::InvariantCulture
    $created = ConvertFrom-WtStamp $Plan.created
    if (!$created) { $created = ConvertFrom-WtDateText $Plan.created }
    if (!$created) { $created = [datetime]::Today }
    $Values.today = $Values.createdDate = $created.ToString('yyyy-MM-dd', $culture)
    $Values.todayDot = $created.ToString('yyyy.MM.dd', $culture)
    $dates = @{ startDate=$info.StartDate; endDate=$info.EffectiveEndDate; preDate=$info.PreDate }
    $range = foreach ($key in 'startDate','endDate','preDate') {
        $date = $dates[$key]
        $Values[$key] = $Values[$key + 'Dot'] = ''
        if (!$date) { continue }
        $Values[$key] = $date.ToString('yyyy-MM-dd', $culture)
        $Values[$key + 'Dot'] = $date.ToString('yyyy.MM.dd', $culture)
        $day = "$($Values[$key + 'Dot'])($('일월화수목금토'[[int]$date.DayOfWeek]))"
        if ($key -eq 'preDate') { $Values.preDateWeekday = $day }
        elseif ($key -eq 'startDate' -or $date -ne $info.StartDate) { $day }
    }
    $Values.workDateRangeWeekday = $range -join ' ~ '
    $times = @(
        if ($info.StartDateTime) { $info.StartDateTime.ToString('yyyy-MM-dd HH:mm', $culture) }
        elseif ($info.StartDate) { $Values.startDate }
        if ($info.EndDateTime) { $info.EndDateTime.ToString('yyyy-MM-dd HH:mm', $culture) }
    )
    $Values.scheduleDash = $times -join ' ~ '
    $Values.schedule = $Values.scheduleDash.Replace('-', '.')
}

function New-WtTemplateData($Plan, $Terms) {
    $ctx = @{ Plan=$Plan; Terms=$Terms; Numbers=(Get-WtWorkplanNumbers $Plan) }
    $values = @{ title=(Get-WtTemplateValue $ctx $Plan.title); preDateWeekday=''; '#pre'=''; '/pre'='' }
    Set-WtTemplateDates $Plan $values
    $fields = $Plan.fields
    foreach ($key in 'number','version','author','reviewer','env','target','summary','dept','prepare','criteria','deadline','notify') {
        $values[$key] = Get-WtTemplateValue $ctx $fields.$key
    }
    $values.versionNumber = $values.version -replace '^[vV]', ''
    $suffix = Get-WtTemplateTerm $ctx 'reviewerSuffix' ''
    if ($values.reviewer.Trim() -and $suffix) { $values.reviewer += " $suffix" }
    $values.status = Get-WtTemplateTerm $ctx $fields.status $fields.status
    foreach ($key in 'backup','requestNo','contacts','downtime','location') {
        $values[$key] = Get-WtTemplateValue $ctx $Plan.extra.$key
        if ($key -in 'downtime','location') {
            $more = Get-WtTemplateValue $ctx $Plan.extra.($key + 'Text')
            if ($more.Trim()) { $values[$key] = ($values[$key] + ' ' + $more).Trim() }
        }
    }

    # 각 행은 공개할 칸만 담는다. 단계의 본문과 명령은 양식에 전달하지 않는다.
    $rows = @{}
    $rows.people = @(foreach ($person in $Plan.people) {
        $name = (Get-WtTemplateValue $ctx $person.name).Trim()
        if (!$name) { continue }
        $role = ([string]$person.role).Trim()
        if ($role) { $role = Get-WtTemplateTerm $ctx $role $role }
        $line = if ($role) { "($role) $name" } else { $name }
        @{ role=$role; name=$name; line=$line }
    })
    $pairs = @{ impacts='system','detail'; tests='item','expected'; custom='key','value' }
    foreach ($group in $pairs.Keys) {
        $source = if ($group -eq 'custom') { $Plan.extra.custom } else { $Plan.$group }
        $left, $right = $pairs[$group]
        $rows[$group] = @(foreach ($item in $source) {
            $a = Get-WtTemplateValue $ctx $item.$left
            $b = Get-WtTemplateValue $ctx $item.$right
            if (!$a.Trim() -and !$b.Trim()) { continue }
            if ($group -eq 'custom') {
                $lookup = 'custom:' + ($a -replace '\s','')
                if (!$values.ContainsKey($lookup)) { $values[$lookup] = $b }
            }
            @{ $left=$a; $right=$b }
        })
    }
    $index = 0
    $rows.steps = @(foreach ($step in $Plan.steps) {
        $index++
        @{ no=[string]$index; phase=(Get-WtTemplateValue $ctx $step.phase); title=(Get-WtTemplateValue $ctx $step.title)
            time=(Get-WtTemplateValue $ctx $step.time); who=(Get-WtTemplateValue $ctx $step.who) }
    })

    $lines = @{ peopleLines=@(foreach ($person in $rows.people) { $person.line }) }
    foreach ($key in 'purpose','target','risk','externalImpact','notes') {
        $text = Get-WtTemplateValue $ctx $fields.$key
        $items = @(foreach ($piece in ($text -split '\r\n?|\n')) { if ($piece.Trim()) { $piece.Trim() } })
        if (!$items.Count -and $key -in 'externalImpact','notes') { $items = @(Get-WtTemplateTerm $ctx 'none' '없음') }
        if ($key -eq 'target') { $lines.preTargetLines = $lines.workTargetLines = $items }
        else { $lines[$key + 'Lines'] = $items }
    }
    $phases = @{ pre='사전'; work='작업'; post='사후' }
    $hasPre = [bool]$values.preDate
    foreach ($kind in $phases.Keys) {
        $steps = @($rows.steps.Where({ $_.phase -ceq $phases[$kind] }))
        if ($kind -eq 'pre' -and $steps.Count) { $hasPre = $true }
        $lines[$kind + 'TaskLines'] = @(foreach ($step in $steps) { if ($step.title.Trim()) { $step.title.Trim() } })
        if ($kind -eq 'post') { continue }
        $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $workers = @(foreach ($step in $steps) {
            foreach ($who in ($step.who -split '[\r\n,]+')) {
                if ($who.Trim() -and $seen.Add($who.Trim())) { $who.Trim() }
            }
        })
        if (!$workers.Count) { $workers = $lines.peopleLines }
        $lines[$kind + 'WorkerLines'] = $workers
    }
    $pairs.people = 'role','name','line'
    $pairs.steps = 'no','phase','time','title','who'
    @{ Values=$values; Lines=$lines; Rows=$rows; Columns=$pairs; HasPre=$hasPre }
}

# XmlDocument로 찾은 요소를 원문 위치에 연결한다. XML을 통째로 다시 직렬화하면
# 빈 태그, 따옴표, 줄 끝, 문자 참조까지 달라지므로 복제에도 이 구간을 쓴다.
function Get-WtTemplateSpans($Document, [string]$Source) {
    $offsets = [Collections.Generic.List[int]]::new()
    $offsets.Add(0)
    foreach ($newline in [regex]::Matches($Source, '\r\n?|\n')) { $offsets.Add($newline.Index + $newline.Length) }
    $nodes = $Document.GetElementsByTagName('*').GetEnumerator()
    $spans = @{}
    $open = @{}
    $tag = [regex]::new('(?:[^>"'']|"[^"]*"|''[^'']*'')*>')
    $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($Source), $script:tplReader)
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -eq 'Element') {
                if (!$nodes.MoveNext() -or $nodes.Current.psbase.Name -cne $reader.Name) { throw 'XML 요소 위치가 일치하지 않습니다.' }
                if ($reader.LocalName -cnotin 'p','t','tr','tc','tcPr','vMerge','creator','lastModifiedBy') { continue }
                $start = $offsets[$reader.LineNumber - 1] + $reader.LinePosition - 2
                $span = @{ Start=$start; End=0 }
                $spans[$nodes.Current] = $span
                if ($reader.IsEmptyElement) { $span.End = $start + $tag.Match($Source, $start).Length }
                else {
                    if ($reader.LocalName -cin 't','creator','lastModifiedBy') { $span.OpenTag = $tag.Match($Source, $start).Value }
                    $open[$reader.Depth] = $span
                }
            } elseif ($reader.NodeType -eq 'EndElement' -and $open.ContainsKey($reader.Depth)) {
                $pos = $offsets[$reader.LineNumber - 1] + $reader.LinePosition - 1
                $span = $open[$reader.Depth]
                $span.End = $Source.IndexOf('>', $pos) + 1
                if ($span.OpenTag) { $span.CloseTag = $Source.Substring($pos - 2, $span.End - $pos + 2) }
                $open.Remove($reader.Depth)
            }
        }
    } finally { $reader.Dispose() }
    $spans
}

# 글 이외의 요소가 하나라도 있는 런은 통째로 경계로 삼는다.
function Get-WtTemplateRuns($Paragraph, $Ns) {
    $group = $null
    foreach ($run in $Paragraph.SelectNodes('.//w:r[not(ancestor::w:r)]', $Ns)) {
        if ($run.SelectSingleNode('*[not(self::w:rPr or self::w:t)]', $Ns)) {
            $group = $null
            continue
        }
        foreach ($node in $run.SelectNodes('w:t', $Ns)) {
            $text = $node.InnerText
            if (!$text.Length) { continue }
            if (!$group) {
                $group = @{ Text=[Text.StringBuilder]::new(); Nodes=[Collections.Generic.List[object]]::new() }
                $group
            }
            $group.Nodes.Add(@{ Node=$node; Start=$group.Text.Length; Text=$text })
            [void]$group.Text.Append($text)
        }
    }
}

# 닫는 표식까지 찾은 구간만 지운다. 다른 셀이나 중첩 표로 넘어가지 않는다.
function Get-WtTemplateOmissions($Document, $Ns, $Groups, [bool]$HasPre) {
    $omit = @{}
    foreach ($cell in $Document.SelectNodes('//w:tc[not(ancestor::w:r)]', $Ns)) {
        $paras = $cell.SelectNodes('w:p', $Ns)
        $from = -1
        for ($i = 0; $i -lt $paras.Count; $i++) {
            $para = $paras[$i]
            foreach ($group in $Groups[$para]) {
                $text = $group.Text.ToString()
                if (!$text.Contains('{{#pre}}') -and !$text.Contains('{{/pre}}')) { continue }
                if ($HasPre) {
                    if ($para.InnerText.Trim() -cin '{{#pre}}','{{/pre}}' -and
                        !$para.SelectSingleNode('.//w:r/*[not(self::w:rPr or self::w:t)]', $Ns)) { $omit[$para] = $true }
                    continue
                }
                if ($text.Contains('{{#pre}}')) { $from = $i }
                if ($from -ge 0 -and $text.Contains('{{/pre}}')) {
                    for ($j = $from; $j -le $i; $j++) { $omit[$paras[$j]] = $true }
                    $from = -1
                }
            }
        }
    }
    $omit
}

# 치환은 원문 위치로 한 번만 계획한다. 입력값에 들어 있는 {{...}}는 다시 해석하지 않는다.
function Add-WtTemplateSlots($Block, $Groups, $Data, $Spans, $Row) {
    foreach ($group in $Groups) {
        $text = $group.Text.ToString()
        $slots = [Collections.Generic.List[object]]::new()
        $number = [regex]::Match($text, '^\s*(1)[.)]\s*\{\{postTaskLines\}\}')
        if ($number.Success) { $slots.Add(@{ Match=$number.Groups[1]; Kind='number' }) }
        foreach ($token in $script:tplToken.Matches($text)) {
            $key = $token.Groups[1].Value
            if ($key.StartsWith('custom:', [StringComparison]::Ordinal)) { $key = $key -replace '\s','' }
            if ($Data.Values.ContainsKey($key) -or $key.StartsWith('custom:', [StringComparison]::Ordinal)) {
                $slots.Add(@{ Match=$token; Kind='value'; Text=[string]$Data.Values[$key] })
            } elseif ($Data.Lines.ContainsKey($key)) {
                $items = $Data.Lines[$key]
                $Block.Copies = [Math]::Max($Block.Copies, $items.Count)
                $slots.Add(@{ Match=$token; Kind='line'; Items=$items })
            } elseif ($Row -and $key.Contains('.')) {
                $table, $field = $key.Split('.', 2)
                if ($field -notin $Data.Columns[$table]) { continue }
                $items = $Data.Rows[$table]
                $Row.Copies = [Math]::Max($Row.Copies, $items.Count)
                $slots.Add(@{ Match=$token; Kind='row'; Items=$items; Field=$field })
            }
        }

        # 한 자리표가 걸친 각 w:t의 해당 글자만 바꾼다. 첫 조각에만 값을 넣는다.
        $at = 0
        foreach ($segment in $group.Nodes) {
            if ($at -ge $slots.Count) { break }
            $end = $segment.Start + $segment.Text.Length
            $edits = [Collections.Generic.List[object]]::new()
            while ($at -lt $slots.Count -and $slots[$at].Match.Index -lt $end) {
                $slot = $slots[$at]
                $start = $slot.Match.Index - $segment.Start
                $stop = $start + $slot.Match.Length
                $edits.Add(@{ Start=[Math]::Max(0, $start); End=[Math]::Min($segment.Text.Length, $stop)
                    Slot=if ($start -ge 0) { $slot } })
                if ($stop -gt $segment.Text.Length) { break }
                $at++
            }
            if ($edits.Count) {
                $part = $Spans[$segment.Node]
                $part.Node = $segment.Node
                $part.Edits = $edits
                $Block.Children.Add($part)
            }
        }
    }
}

function New-WtTemplateEmptyTag($Parent, [string]$Tag) {
    if ($Parent.Prefix) { "<$($Parent.Prefix):$Tag/>" } else { "<$Tag/>" }
}

function ConvertTo-WtTemplateTextXml($Part, [int]$RowIndex, [int]$LineIndex) {
    $original = $Part.Node.InnerText
    $out = [Text.StringBuilder]::new()
    $pos = 0
    foreach ($edit in $Part.Edits) {
        [void]$out.Append($original, $pos, ($edit.Start - $pos))
        $slot = $edit.Slot
        switch ($slot.Kind) {
            'value'  { [void]$out.Append($slot.Text) }
            'number' { [void]$out.Append($LineIndex + 1) }
            'line'   { [void]$out.Append([string]$slot.Items[$LineIndex]) }
            'row'    { [void]$out.Append([string]$slot.Items[$RowIndex].($slot.Field)) }
        }
        $pos = $edit.End
    }
    [void]$out.Append($original.Substring($pos))
    # 원래 태그와 네임스페이스를 유지하고, 값의 줄바꿈과 탭만 같은 런의 새 요소로 쓴다.
    $node = $Part.Node
    $result = [Text.StringBuilder]::new()
    foreach ($piece in ($out.ToString() -split '(\r\n?|\n|\t)')) {
        if ($piece -match '^[\r\n\t]') {
            $tag = if ($piece -eq [string][char]9) { 'tab' } else { 'br' }
            [void]$result.Append((New-WtTemplateEmptyTag $node.ParentNode $tag))
        } else {
            $open = $Part.OpenTag
            if ($piece -match '^\s|\s$' -and $node.GetAttribute('xml:space') -cne 'preserve') {
                if ($node.HasAttribute('xml:space')) {
                    $open = $open -creplace '\sxml:space\s*=\s*("default"|''default'')', ' xml:space="preserve"'
                } else { $open = $open.Insert($open.Length - 1, ' xml:space="preserve"') }
            }
            $escaped = $node.OwnerDocument.CreateTextNode($piece).OuterXml
            [void]$result.Append($open).Append($escaped).Append($Part.CloseTag)
        }
    }
    $result.ToString()
}

function New-WtTemplateLayout($Document, [string]$Source, $Data) {
    $spans = Get-WtTemplateSpans $Document $Source
    $root = @{ Start=0; End=$Source.Length; Children=[Collections.Generic.List[object]]::new(); Copies=1 }
    if ($Document.DocumentElement.NamespaceURI -cnotin $script:tplWord) { return $root }
    $ns = [Xml.XmlNamespaceManager]::new($Document.NameTable)
    $ns.AddNamespace('w', $Document.DocumentElement.NamespaceURI)
    $groups = @{}
    foreach ($para in $Document.SelectNodes('//w:p[not(ancestor::w:r)]', $ns)) {
        if ($para.InnerText.Contains('{{')) { $groups[$para] = @(Get-WtTemplateRuns $para $ns) }
    }
    $omit = Get-WtTemplateOmissions $Document $ns $groups $Data.HasPre

    # 각 문단은 가장 가까운 행에만 속한다. 중첩 표의 항목 수는 바깥 행에 영향을 주지 않는다.
    $nodes = $Document.SelectNodes('//*[self::w:tr or self::w:tc or self::w:p][not(ancestor::w:r)]', $ns)
    foreach ($node in $nodes) {
        $kind = $node.LocalName
        if ($kind -ceq 'p' -and !$groups.ContainsKey($node) -and !$omit.ContainsKey($node)) { continue }
        $ancestor = $node.SelectSingleNode('ancestor::*[self::w:tr or self::w:tc][1]', $ns)
        $parent = if ($ancestor) { $spans[$ancestor] } else { $root }
        $block = $spans[$node]
        $block.Kind = $kind
        $block.Children = [Collections.Generic.List[object]]::new()
        $block.Copies = 1
        $parent.Children.Add($block)
        if ($kind -ceq 'p') {
            if ($omit.ContainsKey($node)) { $block.Copies = 0; continue }
            $row = $node.SelectSingleNode('ancestor::w:tr[1]', $ns)
            $rowBlock = if ($row) { $spans[$row] }
            Add-WtTemplateSlots $block $groups[$node] $Data $spans $rowBlock
        } elseif ($kind -ceq 'tc') {
            $merge = $node.SelectSingleNode('w:tcPr/w:vMerge[@w:val="restart"]', $ns)
            $missing = !$node.SelectNodes('w:p', $ns).Where({ !$omit.ContainsKey($_) }, 'First').Count
            if (!$merge -and !$missing) { continue }
            if ($node.IsEmpty) {
                $copy = $node.CloneNode($false)
                [void]$copy.AppendChild($Document.CreateElement($node.Prefix, 'p', $node.NamespaceURI))
                $block.Fixed = $copy.OuterXml
                continue
            }
            $empty = New-WtTemplateEmptyTag $node 'p'
            $close = $Source.LastIndexOf('</', $block.End - 1, [StringComparison]::Ordinal)
            if ($missing) { $block.Insert = $close; $block.Empty = $empty }
            if ($merge) {
                # 두 번째 행부터 tcPr의 다른 속성을 그대로 두고 내용은 문단 하나로 비운다.
                $mark = $spans[$merge]
                $properties = $spans[$merge.ParentNode]
                $next = New-WtTemplateEmptyTag $merge.ParentNode 'vMerge'
                $block.Continuation = $Source.Substring($block.Start, $mark.Start - $block.Start) +
                    $next + $Source.Substring($mark.End, $properties.End - $mark.End) +
                    $empty + $Source.Substring($close, $block.End - $close)
            }
        }
    }
    $root
}

# 원문에서 행과 문단을 필요한 횟수만큼 복사한다. 바뀌는 자식 사이의 XML은 그대로 쓴다.
function Write-WtTemplateBlock($Block, [string]$Source, $Output, [int]$RowIndex) {
    if ($Block.Fixed) { [void]$Output.Append($Block.Fixed); return }
    if ($RowIndex -gt 0 -and $Block.Continuation) { [void]$Output.Append($Block.Continuation); return }
    for ($i = 0; $i -lt $Block.Copies; $i++) {
        if ($Block.Kind -ceq 'tr') { $RowIndex = $i }
        $pos = $Block.Start
        foreach ($child in $Block.Children) {
            [void]$Output.Append($Source, $pos, ($child.Start - $pos))
            if ($child.Edits) {
                [void]$Output.Append((ConvertTo-WtTemplateTextXml $child $RowIndex $i))
            } else {
                Write-WtTemplateBlock $child $Source $Output $RowIndex
            }
            $pos = $child.End
        }
        if ($Block.Empty) {
            [void]$Output.Append($Source, $pos, ($Block.Insert - $pos)).Append($Block.Empty)
            $pos = $Block.Insert
        }
        [void]$Output.Append($Source, $pos, ($Block.End - $pos))
    }
}

function ConvertTo-WtTemplatePart([byte[]]$Bytes, $Data, [bool]$Metadata) {
    # BOM은 원문에 남긴다. XmlReader의 줄 위치는 BOM을 제외한 글자 기준이다.
    $encoding = [Text.UTF8Encoding]::new($false, $true)
    if ($Bytes[0] -eq 255 -or ($Bytes[0] -eq 60 -and $Bytes[1] -eq 0)) { $encoding = [Text.Encoding]::Unicode }
    elseif ($Bytes[0] -eq 254 -or $Bytes[0] -eq 0) { $encoding = [Text.Encoding]::BigEndianUnicode }
    $raw = $encoding.GetString($Bytes)
    $source = $raw.TrimStart([char]0xFEFF)
    $doc = [Xml.XmlDocument]::new()
    $doc.PreserveWhitespace = $true
    $doc.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create([IO.StringReader]::new($source), $script:tplReader)
    try { $doc.Load($reader) } finally { $reader.Dispose() }
    $output = [Text.StringBuilder]::new()
    [void]$output.Append($raw, 0, ($raw.Length - $source.Length))
    if ($Metadata) {
        $spans = Get-WtTemplateSpans $doc $source
        $pos = 0
        foreach ($node in $doc.SelectNodes('/*/*[local-name()="creator" or local-name()="lastModifiedBy"]')) {
            $span = $spans[$node]
            [void]$output.Append($source, $pos, ($span.Start - $pos))
            if ($node.IsEmpty) {
                $node.InnerText = 'WorkTool'
                [void]$output.Append($node.OuterXml)
            } else { [void]$output.Append($span.OpenTag).Append('WorkTool').Append($span.CloseTag) }
            $pos = $span.End
        }
        [void]$output.Append($source.Substring($pos))
    } else {
        $layout = New-WtTemplateLayout $doc $source $Data
        Write-WtTemplateBlock $layout $source $output 0
    }
    , $encoding.GetBytes($output.ToString())
}

function ConvertTo-WtWorkplanTemplateDocx([Parameter(Mandatory)][string]$TemplatePath, [Parameter(Mandatory)]$Plan, $Terms=@{}) {
    $data = New-WtTemplateData $Plan $Terms
    $memory = [IO.MemoryStream]::new()
    try {
        $file = [IO.File]::OpenRead($TemplatePath)
        try {
            $zip = [IO.Compression.ZipArchive]::new($file, 'Read', $true)
            try {
                if (!$zip.GetEntry('word/document.xml')) { throw 'word/document.xml이 없습니다.' }
                $target = [IO.Compression.ZipArchive]::new($memory, 'Create', $true)
                try {
                    foreach ($entry in $zip.Entries) {
                        $copy = $target.CreateEntry($entry.FullName)
                        $copy.LastWriteTime = $script:tplTime
                        $copy.ExternalAttributes = $entry.ExternalAttributes
                        $from = $entry.Open()
                        try {
                            $to = $copy.Open()
                            try {
                                if ($script:tplParts.IsMatch($entry.FullName)) {
                                    $part = [IO.MemoryStream]::new()
                                    try {
                                        $from.CopyTo($part)
                                        $bytes = ConvertTo-WtTemplatePart $part.ToArray() $data ($entry.FullName -ceq 'docProps/core.xml')
                                        $to.Write($bytes, 0, $bytes.Length)
                                    } finally { $part.Dispose() }
                                } else { $from.CopyTo($to) }
                            } finally { $to.Dispose() }
                        } finally { $from.Dispose() }
                    }
                } finally { $target.Dispose() }
            } finally { $zip.Dispose() }
        } finally { $file.Dispose() }
        , $memory.ToArray()
    } finally { $memory.Dispose() }
}

Export-ModuleMember -Function Test-WtWorkplanDocxTemplate, ConvertTo-WtWorkplanTemplateDocx
