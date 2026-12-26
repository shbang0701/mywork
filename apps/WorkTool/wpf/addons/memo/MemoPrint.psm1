# 메모 인쇄 · PDF 저장 엔진 및 미리보기 모달 창.
# Windows 기본 WPF 인쇄(ReachFramework · System.Printing)만 사용한다. 외부 패키지 · 인라인 C# · P/Invoke 없음.
# 설정 키: memo.print (프린터 · 방향 · 용지 · 여백 · 배율 · 옵션 기억. 페이지 범위와 매수는 열 때마다 초기화)
# 이벤트 처리기는 $script:printModal 과 $s.Tag 만 쓴다(지역 변수 캡처 금지).

$ErrorActionPreference = 'Stop'

Register-WtSettingDefault 'memo.print' $null

$script:printModal = $null
$script:printShow = { param($Window) [void]$Window.ShowDialog() }
$script:printClose = { param($Window) $Window.Close() }
$script:printQueueProvider = $null    # 검사가 가짜 프린터 목록을 넣는 자리
$script:printWriter = $null           # 검사가 가짜 인쇄 출력기를 넣는 자리
$script:printSystemDialog = $null     # 검사가 가짜 시스템 인쇄 대화상자를 넣는 자리
$script:printNow = { Get-Date }
$script:printPdfQueueName = 'Microsoft Print to PDF'
$script:printPdfId = '__pdf__'
$script:printZoomSteps = @(50, 67, 75, 85, 100, 115, 125, 150, 175, 200)
$script:printInv = [Globalization.CultureInfo]::InvariantCulture

function Initialize-WtPrintAssemblies {
    if (-not ('System.Windows.Xps.Packaging.XpsDocument' -as [type])) {
        Add-Type -AssemblyName ReachFramework
    }
    if (-not ('System.Printing.LocalPrintServer' -as [type])) {
        Add-Type -AssemblyName System.Printing
    }
}

# ---- 순수 계산 도우미 (프린터 · 화면 없이 단위 검사 가능)
<#
페이지 범위 문자열('1-3, 5', '2, 1-2', '3')을 1부터 시작하는 정렬 · 중복 제거 정수 배열로 바꾼다.
결과: @{ Valid = [bool]; Pages = [int[]]; Error = [string] }
#>
function ConvertFrom-WtPrintPageSpec {
    param(
        [AllowEmptyString()][string]$Spec,
        [int]$TotalPages
    )
    if ($TotalPages -lt 1) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = '인쇄할 페이지가 없습니다.' }
    }
    $trimmed = ([string]$Spec).Trim()
    $sampleEnd = [Math]::Min($TotalPages, 2)
    $rangeHint = if ($TotalPages -eq 1) { '페이지 범위는 1만 입력할 수 있습니다.' } else { "페이지 범위는 1~$TotalPages 사이로 입력하세요. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
    if (-not $trimmed) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
    }
    $set = [Collections.Generic.SortedSet[int]]::new()
    $parts = $trimmed.Split(',')
    foreach ($part in $parts) {
        $seg = $part.Trim()
        if (-not $seg) {
            return @{ Valid = $false; Pages = [int[]]@(); Error = "페이지 범위 형식이 올바르지 않습니다. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
        }
        if ($seg -cmatch '^\d+$') {
            $num = 0
            if (-not [int]::TryParse($seg, [ref]$num) -or $num -lt 1 -or $num -gt $TotalPages) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            [void]$set.Add($num)
        } elseif ($seg -cmatch '^(\d+)\s*-\s*(\d+)$') {
            $first = 0; $last = 0
            if (-not [int]::TryParse($Matches[1], [ref]$first) -or -not [int]::TryParse($Matches[2], [ref]$last)) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            if ($first -lt 1 -or $last -lt 1 -or $first -gt $TotalPages -or $last -gt $TotalPages) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
            }
            if ($first -gt $last) {
                return @{ Valid = $false; Pages = [int[]]@(); Error = "시작 페이지가 끝 페이지보다 큽니다. 예: 1-$TotalPages" }
            }
            for ($pg = $first; $pg -le $last; $pg++) { [void]$set.Add($pg) }
        } else {
            return @{ Valid = $false; Pages = [int[]]@(); Error = "페이지 범위 형식이 올바르지 않습니다. 예: 1-$sampleEnd$(if ($TotalPages -ge 4) { ', 4' })" }
        }
    }
    if (-not $set.Count) {
        return @{ Valid = $false; Pages = [int[]]@(); Error = $rangeHint }
    }
    $arr = [int[]]::new($set.Count)
    $set.CopyTo($arr)
    @{ Valid = $true; Pages = $arr; Error = '' }
}

function Get-WtPrintPaperSize {
    param(
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait'
    )
    $table = @{
        A4     = @{ Key = 'A4'; WidthMm = 210.0; HeightMm = 297.0; MediaName = 'ISOA4' }
        Letter = @{ Key = 'Letter'; WidthMm = 215.9; HeightMm = 279.4; MediaName = 'NorthAmericaLetter' }
        B5     = @{ Key = 'B5'; WidthMm = 182.0; HeightMm = 257.0; MediaName = 'JISB5' }
    }
    $info = $table[$Paper]
    if (-not $info) { $info = $table['A4'] }
    $orient = if ($Orientation -ieq 'landscape') { 'landscape' } else { 'portrait' }
    $wMm = [double]$info.WidthMm
    $hMm = [double]$info.HeightMm
    if ($orient -ceq 'landscape') {
        $tmp = $wMm; $wMm = $hMm; $hMm = $tmp
    }
    @{
        Paper       = $info.Key
        Orientation = $orient
        WidthMm     = $wMm
        HeightMm    = $hMm
        WidthDip    = [Math]::Round($wMm * 96.0 / 25.4, 2)
        HeightDip   = [Math]::Round($hMm * 96.0 / 25.4, 2)
        MediaName   = $info.MediaName
    }
}

function Get-WtPrintMarginDip {
    param([string]$Margin = 'normal')
    $mm = switch ($Margin) {
        'narrow' { 12.0 }
        'wide'   { 28.0 }
        default  { 20.0 }
    }
    [Math]::Round($mm * 96.0 / 25.4, 2)
}

function Get-WtPrintSafeJobName {
    param(
        [string]$Title = '',
        [datetime]$At = (& $script:printNow)
    )
    $base = ([string]$Title).Trim()
    if (-not $base) { $base = '제목 없음' }
    $clean = ([regex]::Replace($base, '[\\/:*?"<>|\x00-\x1F]+', '_')).Trim(' ', '.')
    if (-not $clean) { $clean = '메모' }
    if ($clean.Length -gt 80) { $clean = $clean.Substring(0, 80).TrimEnd(' ', '.') }
    "${clean}_$($At.ToString('yyyyMMdd', $script:printInv))"
}

function Get-WtPrintField($Obj, [string]$Key, $Default) {
    if ($null -eq $Obj) { return $Default }
    if ($Obj -is [Collections.IDictionary]) {
        if ($Obj.Contains($Key)) { return $Obj[$Key] }
        return $Default
    }
    $prop = $Obj.PSObject.Properties[$Key]
    if ($prop) { return $prop.Value }
    $Default
}

function Get-WtMemoPrintPreferences {
    $raw = Get-WtSetting 'memo.print'
    $orient = [string](Get-WtPrintField $raw 'orientation' 'portrait')
    if ($orient -cnotin 'portrait', 'landscape') { $orient = 'portrait' }
    $paper = [string](Get-WtPrintField $raw 'paper' 'A4')
    if ($paper -cnotin 'A4', 'Letter', 'B5') { $paper = 'A4' }
    $margin = [string](Get-WtPrintField $raw 'margin' 'normal')
    if ($margin -cnotin 'narrow', 'normal', 'wide') { $margin = 'normal' }
    $scaleVal = 1.0
    [void][double]::TryParse([string](Get-WtPrintField $raw 'scale' 1.0), [Globalization.NumberStyles]::Float, $script:printInv, [ref]$scaleVal)
    if ($scaleVal -notin @(0.8, 0.9, 1.0, 1.1, 1.25)) { $scaleVal = 1.0 }
    @{
        printer      = [string](Get-WtPrintField $raw 'printer' '')
        orientation  = $orient
        paper        = $paper
        margin       = $margin
        scale        = $scaleVal
        includeMeta  = [bool](Get-WtPrintField $raw 'includeMeta' $true)
        headerFooter = [bool](Get-WtPrintField $raw 'headerFooter' $true)
        shading      = [bool](Get-WtPrintField $raw 'shading' $true)
        rawMarkdown  = [bool](Get-WtPrintField $raw 'rawMarkdown' $false)
    }
}

function Save-WtMemoPrintPreferences([hashtable]$Prefs) {
    # 페이지 범위와 매수는 열 때마다 초기화하므로 저장하지 않는다
    $data = [ordered]@{
        printer      = [string]$Prefs.printer
        orientation  = [string]$Prefs.orientation
        paper        = [string]$Prefs.paper
        margin       = [string]$Prefs.margin
        scale        = [double]$Prefs.scale
        includeMeta  = [bool]$Prefs.includeMeta
        headerFooter = [bool]$Prefs.headerFooter
        shading      = [bool]$Prefs.shading
        rawMarkdown  = [bool]$Prefs.rawMarkdown
    }
    Set-WtSetting 'memo.print' $data
}

# ---- 프린터 목록 조회
function Get-WtSystemPrintQueues {
    $result = @{ Default = ''; Queues = @(); Error = '' }
    try {
        Initialize-WtPrintAssemblies
        $server = [Printing.LocalPrintServer]::new()
        try {
            $defQ = $null
            try {
                $defQ = $server.DefaultPrintQueue
                if ($defQ -and $defQ.Name) { $result.Default = [string]$defQ.Name }
            } catch { }
            finally {
                if ($defQ) { try { $defQ.Dispose() } catch { } }
            }
            $list = [Collections.Generic.List[object]]::new()
            $qColl = $server.GetPrintQueues()
            try {
                foreach ($pq in $qColl) {
                    try {
                        $qName = [string]$pq.Name
                        $offline = $false
                        try { $offline = [bool]$pq.IsOffline } catch { }
                        if ($qName) {
                            $list.Add(@{ Name = $qName; IsOffline = $offline; Queue = $null })
                        }
                    } finally {
                        if ($pq) { try { $pq.Dispose() } catch { } }
                    }
                }
            } finally {
                if ($qColl -is [IDisposable]) { try { $qColl.Dispose() } catch { } }
            }
            $result.Queues = $list.ToArray()
        } finally { $server.Dispose() }
    } catch {
        $result.Error = $_.Exception.Message
    }
    $result
}

function Get-WtPrintDestinations {
    $raw = if ($script:printQueueProvider) { & $script:printQueueProvider } else { Get-WtSystemPrintQueues }
    $defaultName = [string](Get-WtPrintField $raw 'Default' '')
    $spoolError = [string](Get-WtPrintField $raw 'Error' '')
    $queues = @(Get-WtPrintField $raw 'Queues' @())

    $pdfQueue = $null
    $others = [Collections.Generic.List[object]]::new()
    foreach ($item in $queues) {
        $qName = [string](Get-WtPrintField $item 'Name' '')
        if (-not $qName) { continue }
        if ($qName -ieq $script:printPdfQueueName) {
            if (-not $pdfQueue) { $pdfQueue = $item }
            continue
        }
        $others.Add($item)
    }

    $dests = [Collections.Generic.List[object]]::new()
    $pdfAvailable = $null -ne $pdfQueue
    $pdfReason = if ($pdfAvailable) { '' }
        elseif ($spoolError) { "인쇄 서비스(Print Spooler)에 연결할 수 없습니다. ($spoolError)" }
        else { 'Windows에 Microsoft Print to PDF 프린터가 설치되어 있지 않습니다.' }
    $dests.Add([pscustomobject]@{
        Id                = $script:printPdfId
        Name              = 'PDF로 저장'
        Label             = if ($pdfAvailable) { 'PDF로 저장' } else { 'PDF로 저장 (사용 불가)' }
        QueueName         = $script:printPdfQueueName
        IsPdf             = $true
        IsDefault         = ($pdfAvailable -and $defaultName -ieq $script:printPdfQueueName)
        Available         = $pdfAvailable
        UnavailableReason = $pdfReason
        IconText          = [string][char]0xE8A5
        Queue             = if ($pdfQueue) { Get-WtPrintField $pdfQueue 'Queue' $null } else { $null }
    })

    foreach ($qItem in $others) {
        $qName = [string](Get-WtPrintField $qItem 'Name' '')
        $dests.Add([pscustomobject]@{
            Id                = $qName
            Name              = $qName
            Label             = $qName
            QueueName         = $qName
            IsPdf             = $false
            IsDefault         = ($defaultName -and $qName -ieq $defaultName)
            Available         = $true
            UnavailableReason = ''
            IconText          = [string][char]0xE749
            Queue             = Get-WtPrintField $qItem 'Queue' $null
        })
    }
    $dests.ToArray()
}

# ---- XPS 페이지 나누기 · 머리글/바닥글 합성
function Add-WtPrintHeaderFooter {
    param(
        [Parameter(Mandatory)][Windows.Documents.FixedPage]$Page,
        [hashtable]$PaperSize,
        [double]$MarginDip,
        [string]$Title,
        [int]$PageNum,
        [int]$TotalPages,
        [datetime]$PrintDate,
        [bool]$Shading
    )
    $uiFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'UI'))
    $inkBrush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString('#526172'))
    $inkBrush.Freeze()
    $lineHex = if ($Shading) { '#E6EDF4' } else { '#C6CCD4' }
    $lineBrush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($lineHex))
    $lineBrush.Freeze()

    $contentW = [Math]::Max(80.0, $PaperSize.WidthDip - 2.0 * $MarginDip)
    $hdrTop = [Math]::Max(18.0, [Math]::Round($MarginDip * 0.42, 1))
    $hdrLineY = $hdrTop + 18.0

    # 머리글: 왼쪽 제목 · 오른쪽 출력일 · 아래 구분선
    $dateStr = $PrintDate.ToString('yyyy-MM-dd', $script:printInv)
    $dateTb = [Windows.Controls.TextBlock]::new()
    $dateTb.Text = $dateStr
    $dateTb.FontFamily = $uiFont
    $dateTb.FontSize = 10
    $dateTb.Foreground = $inkBrush
    $dateTb.Width = 84
    $dateTb.TextAlignment = 'Right'
    [Windows.Documents.FixedPage]::SetLeft($dateTb, $PaperSize.WidthDip - $MarginDip - 84)
    [Windows.Documents.FixedPage]::SetTop($dateTb, $hdrTop)
    [void]$Page.Children.Add($dateTb)

    $hdrTitle = if ($Title) { $Title } else { '제목 없음' }
    $titleTb = [Windows.Controls.TextBlock]::new()
    $titleTb.Text = $hdrTitle
    $titleTb.FontFamily = $uiFont
    $titleTb.FontSize = 10
    $titleTb.Foreground = $inkBrush
    $titleTb.TextWrapping = 'NoWrap'
    $titleTb.TextTrimming = 'CharacterEllipsis'
    $titleTb.Width = [Math]::Max(40.0, $contentW - 96)
    [Windows.Documents.FixedPage]::SetLeft($titleTb, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($titleTb, $hdrTop)
    [void]$Page.Children.Add($titleTb)

    $topRule = [Windows.Shapes.Rectangle]::new()
    $topRule.Width = $contentW
    $topRule.Height = 1
    $topRule.Fill = $lineBrush
    [Windows.Documents.FixedPage]::SetLeft($topRule, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($topRule, $hdrLineY)
    [void]$Page.Children.Add($topRule)

    # 바닥글: 위 구분선 · 가운데 쪽 번호
    $ftrLineY = $PaperSize.HeightDip - [Math]::Max(34.0, [Math]::Round($MarginDip * 0.55, 1))
    $botRule = [Windows.Shapes.Rectangle]::new()
    $botRule.Width = $contentW
    $botRule.Height = 1
    $botRule.Fill = $lineBrush
    [Windows.Documents.FixedPage]::SetLeft($botRule, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($botRule, $ftrLineY)
    [void]$Page.Children.Add($botRule)

    $numTb = [Windows.Controls.TextBlock]::new()
    $numTb.Text = "$PageNum / $TotalPages"
    $numTb.FontFamily = $uiFont
    $numTb.FontSize = 10.5
    $numTb.Foreground = $inkBrush
    $numTb.Width = $contentW
    $numTb.TextAlignment = 'Center'
    [Windows.Documents.FixedPage]::SetLeft($numTb, $MarginDip)
    [Windows.Documents.FixedPage]::SetTop($numTb, $ftrLineY + 7)
    [void]$Page.Children.Add($numTb)
}

function Close-WtMemoPrintDocument {
    param($Handle)
    if ($null -eq $Handle -or $Handle.Disposed) { return }
    $Handle.Disposed = $true
    try { if ($Handle.Xps) { $Handle.Xps.Close() } } catch { }
    try { if ($Handle.Uri) { [IO.Packaging.PackageStore]::RemovePackage($Handle.Uri) } } catch { }
    try { if ($Handle.Package) { $Handle.Package.Close() } } catch { }
    try { if ($Handle.Stream) { $Handle.Stream.Dispose() } } catch { }
    $Handle.Xps = $null
    $Handle.Package = $null
    $Handle.Stream = $null
}

<#
FlowDocument를 메모리 XPS로 페이지 분할한 뒤 FixedDocument와 각 FixedPage를 돌려준다.
사용이 끝나면 반드시 & $handle.Cleanup 또는 Close-WtMemoPrintDocument $handle 을 호출해 PackageStore를 정리한다.
#>
function New-WtMemoPrintFixedDocument {
    param(
        [AllowEmptyString()][string]$Text = '',
        [string]$Title = '',
        [string[]]$Tags = @(),
        [string]$Meta = '',
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait',
        [string]$Margin = 'normal',
        [double]$FontScale = 1.0,
        [bool]$IncludeMeta = $true,
        [bool]$HeaderFooter = $true,
        [bool]$Shading = $true,
        [bool]$RawMarkdown = $false,
        [string]$BaseDir = '',
        [bool]$Outline = $false,
        [int[]]$PageNumbers = @(),
        [datetime]$PrintDate = (& $script:printNow)
    )
    Initialize-WtPrintAssemblies
    $paperSize = Get-WtPrintPaperSize -Paper $Paper -Orientation $Orientation
    $marginDip = Get-WtPrintMarginDip -Margin $Margin
    if ($HeaderFooter) {
        $hdrTop = [Math]::Max(18.0, [Math]::Round($marginDip * 0.42, 1))
        $hdrLineY = $hdrTop + 18.0
        $padTop = [Math]::Max($marginDip, $hdrLineY + 14.0)
        $ftrLineY = $paperSize.HeightDip - [Math]::Max(34.0, [Math]::Round($marginDip * 0.55, 1))
        $padBottom = [Math]::Max($marginDip, ($paperSize.HeightDip - $ftrLineY) + 14.0)
        $pagePad = [Windows.Thickness]::new($marginDip, $padTop, $marginDip, $padBottom)
    } else {
        $pagePad = [Windows.Thickness]::new($marginDip)
    }

    $flowDoc = New-WtMarkdownPrintDocument `
        -Text $Text -Title $Title -Tags $Tags -Meta $Meta `
        -IncludeMeta $IncludeMeta -Shading $Shading -RawMarkdown $RawMarkdown `
        -FontScale $FontScale -PageWidth $paperSize.WidthDip -PageHeight $paperSize.HeightDip `
        -PagePadding $pagePad -BaseDir $BaseDir -Outline $Outline

    $ms = [IO.MemoryStream]::new()
    $pkg = $null; $xps = $null; $uri = $null
    try {
        $pkg = [IO.Packaging.Package]::Open($ms, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite)
        $uri = [uri]::new("memorystream://wt-memo-print-$([guid]::NewGuid().ToString('N')).xps")
        [IO.Packaging.PackageStore]::AddPackage($uri, $pkg)
        $xps = [Windows.Xps.Packaging.XpsDocument]::new($pkg, [IO.Packaging.CompressionOption]::NotCompressed, $uri.AbsoluteUri)
        $xpsWriter = [Windows.Xps.Packaging.XpsDocument]::CreateXpsDocumentWriter($xps)
        $xpsWriter.Write(([Windows.Documents.IDocumentPaginatorSource]$flowDoc).DocumentPaginator)

        $seq = $xps.GetFixedDocumentSequence()
        $pag = $seq.DocumentPaginator
        $pag.ComputePageCount()
        $total = [Math]::Max(1, [int]$pag.PageCount)

        $wanted = if ($PageNumbers -and $PageNumbers.Count) {
            @($PageNumbers | Where-Object { $_ -ge 1 -and $_ -le $total })
        } else {
            @(1..$total)
        }
        if (-not $wanted.Count) { throw '선택한 페이지 범위에 출력할 쪽이 없습니다.' }

        $fixedDoc = [Windows.Documents.FixedDocument]::new()
        $pageSize = [Windows.Size]::new($paperSize.WidthDip, $paperSize.HeightDip)
        $fixedDoc.DocumentPaginator.PageSize = $pageSize
        $whiteBrush = [Windows.Media.Brushes]::White
        $builtPages = [Collections.Generic.List[Windows.Documents.FixedPage]]::new()

        foreach ($pNum in $wanted) {
            $srcPage = $pag.GetPage($pNum - 1)
            $srcVis = $srcPage.Visual
            $fp = [Windows.Documents.FixedPage]::new()
            $fp.Width = $paperSize.WidthDip
            $fp.Height = $paperSize.HeightDip
            $fp.Background = $whiteBrush
            if ($srcVis -is [Windows.Documents.FixedPage]) {
                foreach ($child in @($srcVis.Children)) {
                    $srcVis.Children.Remove($child)
                    [void]$fp.Children.Add($child)
                }
            }
            if ($HeaderFooter) {
                Add-WtPrintHeaderFooter -Page $fp -PaperSize $paperSize -MarginDip $marginDip `
                    -Title $Title -PageNum $pNum -TotalPages $total -PrintDate $PrintDate -Shading $Shading
            }
            $fp.Measure($pageSize)
            $fp.Arrange([Windows.Rect]::new(0, 0, $paperSize.WidthDip, $paperSize.HeightDip))
            $fp.UpdateLayout()

            $pc = [Windows.Documents.PageContent]::new()
            ([Windows.Markup.IAddChild]$pc).AddChild($fp)
            [void]$fixedDoc.Pages.Add($pc)
            $builtPages.Add($fp)
        }

        $handle = @{
            FixedDoc    = $fixedDoc
            Pages       = $builtPages.ToArray()
            TotalPages  = $total
            PageNumbers = [int[]]$wanted
            PaperSize   = $paperSize
            Uri         = $uri
            Xps         = $xps
            Package     = $pkg
            Stream      = $ms
            Disposed    = $false
            Cleanup     = $null
        }
        $handle.Cleanup = { Close-WtMemoPrintDocument $handle }.GetNewClosure()
        return $handle
    } catch {
        try { if ($xps) { $xps.Close() } } catch { }
        try { if ($uri) { [IO.Packaging.PackageStore]::RemovePackage($uri) } } catch { }
        try { if ($pkg) { $pkg.Close() } } catch { }
        try { if ($ms) { $ms.Dispose() } } catch { }
        throw
    }
}

# ---- 실제 인쇄 / PDF 저장 실행
function Test-WtPrintCanceledException([Exception]$Ex) {
    $cur = $Ex
    while ($cur) {
        if ($cur.GetType().FullName -ceq 'System.Printing.PrintingCanceledException') { return $true }
        if ($cur -is [ComponentModel.Win32Exception] -and $cur.NativeErrorCode -eq 1223) { return $true }
        if ($cur.HResult -eq -2147023673) { return $true }   # 0x800704C7 ERROR_CANCELLED
        $cur = $cur.InnerException
    }
    $false
}

function New-WtPrintTicketForJob {
    param(
        $Destination,
        $Queue = $null,
        [string]$Paper = 'A4',
        [string]$Orientation = 'portrait',
        [int]$Copies = 1
    )
    Initialize-WtPrintAssemblies
    $ticket = $null
    $srcQueue = if ($Queue) { $Queue } elseif ($Destination -and $Destination.Queue) { $Destination.Queue } else { $null }
    if ($srcQueue) {
        try {
            $def = $srcQueue.DefaultPrintTicket
            if ($def) { $ticket = $def.Clone() }
        } catch { }
    } elseif ($Destination -and $Destination.QueueName -and -not $script:printQueueProvider) {
        $ownedServer = $null
        $ownedQueue = $null
        try {
            $ownedServer = [Printing.LocalPrintServer]::new()
            $ownedQueue = $ownedServer.GetPrintQueue($Destination.QueueName)
            $def = $ownedQueue.DefaultPrintTicket
            if ($def) { $ticket = $def.Clone() }
        } catch { }
        finally {
            if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
            if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
        }
    }
    if (-not $ticket) { $ticket = [Printing.PrintTicket]::new() }
    $basePaper = Get-WtPrintPaperSize -Paper $Paper -Orientation 'portrait'
    $ticket.PageMediaSize = [Printing.PageMediaSize]::new([Printing.PageMediaSizeName]$basePaper.MediaName, $basePaper.WidthDip, $basePaper.HeightDip)
    $ticket.PageOrientation = if ($Orientation -ieq 'landscape') { [Printing.PageOrientation]::Landscape } else { [Printing.PageOrientation]::Portrait }
    $ticket.CopyCount = if ($Destination -and $Destination.IsPdf) { 1 } else { [Math]::Clamp($Copies, 1, 99) }
    $ticket
}

function Invoke-WtMemoPrintJob {
    param(
        [Parameter(Mandatory)]$Destination,
        [Parameter(Mandatory)][hashtable]$Payload,
        [hashtable]$Options = @{}
    )
    if (-not $Destination.Available) {
        $why = if ($Destination.UnavailableReason) { $Destination.UnavailableReason } else { '선택한 대상을 사용할 수 없습니다.' }
        return @{ Success = $false; Canceled = $false; Error = $why; Job = $null }
    }
    $paper = [string](Get-WtPrintField $Options 'Paper' 'A4')
    $orient = [string](Get-WtPrintField $Options 'Orientation' 'portrait')
    $margin = [string](Get-WtPrintField $Options 'Margin' 'normal')
    $scale = [double](Get-WtPrintField $Options 'Scale' 1.0)
    $incMeta = [bool](Get-WtPrintField $Options 'IncludeMeta' $true)
    $hdrFtr = [bool](Get-WtPrintField $Options 'HeaderFooter' $true)
    $shade = [bool](Get-WtPrintField $Options 'Shading' $true)
    $rawMd = [bool](Get-WtPrintField $Options 'RawMarkdown' $false)
    $copies = [int](Get-WtPrintField $Options 'Copies' 1)
    $pageNums = [int[]]@(Get-WtPrintField $Options 'PageNumbers' @())

    $jobHandle = $null
    try {
        $jobHandle = New-WtMemoPrintFixedDocument `
            -Text ([string]$Payload.Body) -Title ([string]$Payload.Title) -Tags @($Payload.Tags) -Meta ([string]$Payload.Meta) `
            -Paper $paper -Orientation $orient -Margin $margin -FontScale $scale `
            -IncludeMeta $incMeta -HeaderFooter $hdrFtr -Shading $shade -RawMarkdown $rawMd `
            -BaseDir ([string]$Payload.BaseDir) -Outline ([bool]$Payload.Outline) -PageNumbers $pageNums

        $jobName = Get-WtPrintSafeJobName -Title ([string]$Payload.Title)
        $jobInfo=@{
            Destination=$Destination; JobName=$jobName; PageCount=$jobHandle.Pages.Count
            TotalPages=$jobHandle.TotalPages; PageNumbers=$jobHandle.PageNumbers
            Paper=$paper; Orientation=$orient; Margin=$margin; Scale=$scale
        }

        if ($script:printWriter) {
            $ticket = New-WtPrintTicketForJob -Destination $Destination -Paper $paper -Orientation $orient -Copies $copies
            $jobInfo.Copies=[int]$ticket.CopyCount
            & $script:printWriter $Destination $jobHandle.FixedDoc $ticket $jobName $jobInfo
            return @{ Success = $true; Canceled = $false; Error = ''; Job = $jobInfo }
        }

        Initialize-WtPrintAssemblies
        $queue = $Destination.Queue
        $ownedServer = $null
        $ownedQueue = $null
        try {
            if (-not $queue) {
                $ownedServer = [Printing.LocalPrintServer]::new()
                $ownedQueue = $ownedServer.GetPrintQueue($Destination.QueueName)
                $queue = $ownedQueue
            }
            $ticket = New-WtPrintTicketForJob -Destination $Destination -Queue $queue -Paper $paper -Orientation $orient -Copies $copies
            $jobInfo.Copies=[int]$ticket.CopyCount
            try {
                if ($jobName -and $queue.CurrentJobSettings) {
                    $queue.CurrentJobSettings.Description = $jobName
                }
            } catch { }
            $writer = [Printing.PrintQueue]::CreateXpsDocumentWriter($queue)
            $writer.Write($jobHandle.FixedDoc, $ticket)
            return @{ Success = $true; Canceled = $false; Error = ''; Job = $jobInfo }
        } finally {
            if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
            if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
        }
    } catch {
        if (Test-WtPrintCanceledException $_.Exception) {
            return @{ Success = $false; Canceled = $true; Error = '인쇄를 취소했습니다.'; Job = $null }
        }
        return @{ Success = $false; Canceled = $false; Error = "인쇄하지 못했습니다. $($_.Exception.Message)"; Job = $null }
    } finally {
        if ($jobHandle) { & $jobHandle.Cleanup }
    }
}

# ---- 인쇄 미리보기 · 설정 모달 창
function Set-WtPrintAutomation([Windows.DependencyObject]$El, [string]$Id, [string]$Name = '') {
    if ($Id) { [Windows.Automation.AutomationProperties]::SetAutomationId($El, $Id) }
    if ($Name) { [Windows.Automation.AutomationProperties]::SetName($El, $Name) }
}

function Add-WtPrintChoice($Panel,[string]$Id,[string]$Title,$Options,[string]$Selected) {
    [void](Add-WtChild $Panel (New-WtText $Title 'Print.Label'))
    $combo=[Windows.Controls.ComboBox]::new()
    Set-WtStyle $combo 'Print.Combo'
    foreach ($key in $Options.Keys) { [void]$combo.Items.Add((New-WtPrintComboItem $key $Options[$key])) }
    [void](Select-WtPrintComboByTag $combo $Selected)
    Set-WtPrintAutomation $combo "MemoPrint-$Id" $Title
    Add-WtChild $Panel $combo
}

function Add-WtPrintOption($Panel,[string]$Id,[string]$Title,[bool]$Checked) {
    $box=[Windows.Controls.CheckBox]::new()
    Set-WtStyle $box 'Print.Check'
    $box.Content=$Title; $box.IsChecked=$Checked
    Set-WtPrintAutomation $box "MemoPrint-Opt$Id" $Title
    Add-WtChild $Panel $box
}

function New-WtPrintComboItem([string]$Key, [string]$Label) {
    $ci = [Windows.Controls.ComboBoxItem]::new()
    $ci.Content = $Label
    $ci.Tag = $Key
    $ci
}

function Select-WtPrintComboByTag($Combo, [string]$Key) {
    for ($idx = 0; $idx -lt $Combo.Items.Count; $idx++) {
        $it = $Combo.Items[$idx]
        $k = if ($it -is [Windows.Controls.ComboBoxItem]) { [string]$it.Tag } else { [string]$it.Id }
        if ($k -ceq $Key) { $Combo.SelectedIndex = $idx; return $true }
    }
    $false
}

function Get-WtPrintSelectedDestination($M) {
    $sel = $M.Destination.SelectedItem
    if ($sel) { return $sel }
    if ($M.Destinations.Count) { return $M.Destinations[0] }
    $null
}

function Get-WtPrintFitScale($M) {
    if (-not $M.Handle) { return 0.6 }
    $ps = $M.Handle.PaperSize
    $vw = [double]$M.PreviewScroll.ViewportWidth
    $vh = [double]$M.PreviewScroll.ViewportHeight
    if ($vw -lt 80 -or $vh -lt 80) {
        $vw = [Math]::Max(320.0, [double]$M.PreviewCanvas.ActualWidth - 36.0)
        $vh = [Math]::Max(320.0, [double]$M.PreviewCanvas.ActualHeight - 36.0)
    } else {
        $vw = [Math]::Max(120.0, $vw - 36.0)
        $vh = [Math]::Max(120.0, $vh - 36.0)
    }
    if ($vw -lt 80 -or $vh -lt 80) { $vw = 500.0; $vh = 600.0 }
    $fit = [Math]::Min($vw / $ps.WidthDip, $vh / $ps.HeightDip)
    [Math]::Clamp($fit, 0.25, 2.0)
}

function Update-WtMemoPrintPreviewVisual {
    $m = $script:printModal
    if (-not $m -or -not $m.Handle) { return }
    $total = $m.Handle.TotalPages
    $m.CurrentPage = [Math]::Clamp($m.CurrentPage, 1, $total)
    $pageVis = $m.Handle.Pages[$m.CurrentPage - 1]
    $ps = $m.Handle.PaperSize

    $factor = if ($m.FitMode) { Get-WtPrintFitScale $m } else { [double]$m.ZoomPercent / 100.0 }
    $pct = [int][Math]::Round($factor * 100.0)

    $rect = [Windows.Shapes.Rectangle]::new()
    $rect.Width = [Math]::Round($ps.WidthDip * $factor, 1)
    $rect.Height = [Math]::Round($ps.HeightDip * $factor, 1)
    $vb = [Windows.Media.VisualBrush]::new($pageVis)
    $vb.Stretch = 'Uniform'
    $vb.TileMode = 'None'
    $rect.Fill = $vb
    [Windows.Media.RenderOptions]::SetBitmapScalingMode($rect, 'HighQuality')
    $m.PaperHost.Child = $rect

    $m.PageInfo.Text = "$($m.CurrentPage) / $total 쪽"
    $m.PrevPage.IsEnabled = ($m.CurrentPage -gt 1)
    $m.PrevPage.ToolTip = if ($m.PrevPage.IsEnabled) { '이전 쪽' } else { '첫 쪽입니다.' }
    $m.NextPage.IsEnabled = ($m.CurrentPage -lt $total)
    $m.NextPage.ToolTip = if ($m.NextPage.IsEnabled) { '다음 쪽' } else { '마지막 쪽입니다.' }

    $m.ZoomText.Text = "$pct%"
    $minZ = $script:printZoomSteps[0]
    $maxZ = $script:printZoomSteps[$script:printZoomSteps.Count - 1]
    $m.ZoomOut.IsEnabled = if ($m.FitMode) { $pct -gt $minZ } else { $m.ZoomPercent -gt $minZ }
    $m.ZoomOut.ToolTip = if ($m.ZoomOut.IsEnabled) { '축소' } else { '가장 작은 배율입니다.' }
    $m.ZoomIn.IsEnabled = if ($m.FitMode) { $pct -lt $maxZ } else { $m.ZoomPercent -lt $maxZ }
    $m.ZoomIn.ToolTip = if ($m.ZoomIn.IsEnabled) { '확대' } else { '가장 큰 배율입니다.' }

    # 페이지 모드 드롭다운 문구 동기화 (SelectionChanged 없이)
    $m.PageModeAll.Content = "전체 (${total}쪽)"
    $m.PageModeCurrent.Content = "현재 페이지 ($($m.CurrentPage)쪽)"
}

function Step-WtMemoPrintZoom([int]$Delta) {
    $m = $script:printModal
    if (-not $m) { return }
    $wasFit = $m.FitMode
    $cur = if ($wasFit) { [int][Math]::Round((Get-WtPrintFitScale $m) * 100.0) } else { [int]$m.ZoomPercent }
    $gap = if ($wasFit) { 5 } else { 1 }
    $m.FitMode = $false
    if ($Delta -gt 0) {
        $next = @($script:printZoomSteps | Where-Object { $_ -ge ($cur + $gap) } | Select-Object -First 1)
        $m.ZoomPercent = if ($next.Count) { [int]$next[0] } else { [int]$script:printZoomSteps[-1] }
    } else {
        $prev = @($script:printZoomSteps | Where-Object { $_ -le ($cur - $gap) } | Select-Object -Last 1)
        $m.ZoomPercent = if ($prev.Count) { [int]$prev[0] } else { [int]$script:printZoomSteps[0] }
    }
    Update-WtMemoPrintPreviewVisual
}

function Get-WtMemoPrintOptionsFromUi($M) {
    $dest = Get-WtPrintSelectedDestination $M
    $paperKey = if ($M.Paper.SelectedItem) { [string]$M.Paper.SelectedItem.Tag } else { 'A4' }
    $marginKey = if ($M.Margin.SelectedItem) { [string]$M.Margin.SelectedItem.Tag } else { 'normal' }
    $scaleNum = 1.0
    if ($M.Scale.SelectedItem) {
        [void][double]::TryParse([string]$M.Scale.SelectedItem.Tag, [Globalization.NumberStyles]::Float, $script:printInv, [ref]$scaleNum)
    }
    @{
        printer      = if ($dest) { [string]$dest.Id } else { '' }
        orientation  = [string]$M.OrientationValue
        paper        = $paperKey
        margin       = $marginKey
        scale        = $scaleNum
        includeMeta  = [bool]$M.OptMeta.IsChecked
        headerFooter = [bool]$M.OptHeaderFooter.IsChecked
        shading      = [bool]$M.OptShading.IsChecked
        rawMarkdown  = [bool]$M.OptRaw.IsChecked
    }
}

function Update-WtMemoPrintValidation([string]$StatusError = '') {
    $m = $script:printModal
    if (-not $m) { return @{ Valid = $false } }
    $dest = Get-WtPrintSelectedDestination $m
    $isPdf = ($null -ne $dest -and $dest.IsPdf)
    $total = if ($m.Handle) { [int]$m.Handle.TotalPages } else { 1 }

    # PDF 대상 선택 시 매수 비활성화 + 사유 툴팁, 주 버튼 글자 변경
    $m.Copies.IsEnabled = (-not $isPdf)
    $m.Copies.ToolTip = if ($isPdf) { 'PDF로 저장할 때는 매수를 지정하지 않습니다.' } else { '인쇄할 매수 (1~99)' }
    $m.Confirm.Content = if ($isPdf) { 'PDF로 저장' } else { '인쇄' }
    [Windows.Automation.AutomationProperties]::SetName($m.Confirm, [string]$m.Confirm.Content)

    # 페이지 모드 처리
    $modeKey = if ($m.PageMode.SelectedItem) { [string]$m.PageMode.SelectedItem.Tag } else { 'all' }
    $m.PageRangeWrap.Visibility = if ($modeKey -ceq 'custom') { 'Visible' } else { 'Collapsed' }
    $m.PageRangeHint.Visibility = if (-not $m.PageRange.Text) { 'Visible' } else { 'Collapsed' }

    $rangeErr = ''
    $selectedPages = @(1..$total)
    if ($modeKey -ceq 'current') {
        $selectedPages = @($m.CurrentPage)
    } elseif ($modeKey -ceq 'custom') {
        $parsed = ConvertFrom-WtPrintPageSpec -Spec $m.PageRange.Text -TotalPages $total
        if ($parsed.Valid) {
            $selectedPages = $parsed.Pages
        } else {
            $rangeErr = $parsed.Error
            $selectedPages = @()
        }
    }
    Set-WtInputError $m.PageRange $rangeErr
    $m.PageRangeError.Text = $rangeErr
    $m.PageRangeError.Visibility = if ($rangeErr) { 'Visible' } else { 'Collapsed' }

    # 매수 검사 (일반 프린터일 때만)
    $copiesErr = ''
    $copiesVal = 1
    if (-not $isPdf) {
        $rawCopies = ([string]$m.Copies.Text).Trim()
        if ($rawCopies -cnotmatch '^\d+$' -or -not [int]::TryParse($rawCopies, [ref]$copiesVal) -or $copiesVal -lt 1 -or $copiesVal -gt 99) {
            $copiesErr = '매수는 1~99 사이의 정수로 입력하세요.'
        }
    }
    Set-WtInputError $m.Copies $copiesErr
    $m.CopiesError.Text = $copiesErr
    $m.CopiesError.Visibility = if ($copiesErr) { 'Visible' } else { 'Collapsed' }

    $destErr = if (-not $dest) { '사용할 수 있는 인쇄 대상이 없습니다.' }
        elseif (-not $dest.Available) { $dest.UnavailableReason }
        else { '' }

    $blockReason = if ($destErr) { $destErr } elseif ($rangeErr) { $rangeErr } elseif ($copiesErr) { $copiesErr } else { '' }
    $m.Confirm.IsEnabled = (-not $blockReason -and $null -ne $m.Handle)
    $m.Confirm.ToolTip = if ($blockReason) { $blockReason } else { $null }

    if ($StatusError) {
        Set-WtStyle $m.Status 'EditModal.Status.Error'
        $m.Status.Text = $StatusError
        $m.Status.ToolTip = $StatusError
    } elseif ($destErr) {
        Set-WtStyle $m.Status 'EditModal.Status.Error'
        $m.Status.Text = $destErr
        $m.Status.ToolTip = $destErr
    } else {
        Set-WtStyle $m.Status 'EditModal.Status'
        $opts = Get-WtMemoPrintOptionsFromUi $m
        $orientTxt = if ($opts.orientation -ceq 'landscape') { '가로' } else { '세로' }
        $summary = "$($opts.paper) $orientTxt · ${total}쪽 · 마지막 인쇄 설정을 기억합니다."
        $m.Status.Text = $summary
        $m.Status.ToolTip = $summary
    }

    @{
        Valid         = (-not $blockReason -and $null -ne $m.Handle)
        Destination   = $dest
        PageNumbers   = [int[]]$selectedPages
        Copies        = $copiesVal
        Error         = $blockReason
    }
}

function Update-WtMemoPrintPreview([switch]$Repaginate, [switch]$SavePrefs) {
    $m = $script:printModal
    if (-not $m -or $m.Syncing) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    if ($Repaginate) {
        $oldHandle = $m.Handle
        try {
            $newHandle = New-WtMemoPrintFixedDocument `
                -Text ([string]$m.Payload.Body) -Title ([string]$m.Payload.Title) -Tags @($m.Payload.Tags) -Meta ([string]$m.Payload.Meta) `
                -Paper $opts.paper -Orientation $opts.orientation -Margin $opts.margin -FontScale $opts.scale `
                -IncludeMeta $opts.includeMeta -HeaderFooter $opts.headerFooter -Shading $opts.shading -RawMarkdown $opts.rawMarkdown `
                -BaseDir ([string]$m.Payload.BaseDir) -Outline ([bool]$m.Payload.Outline)
            $m.Handle = $newHandle
            if ($oldHandle) { & $oldHandle.Cleanup }
        } catch {
            [void](Update-WtMemoPrintValidation "미리보기를 만들지 못했습니다. $($_.Exception.Message)")
            return
        }
    }
    Update-WtMemoPrintPreviewVisual
    [void](Update-WtMemoPrintValidation)
    if ($SavePrefs) {
        try { Save-WtMemoPrintPreferences $opts } catch { }
    }
}

function Invoke-WtMemoPrintConfirm {
    $m = $script:printModal
    if (-not $m) { return }
    $check = Update-WtMemoPrintValidation
    if (-not $check.Valid) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    $jobOpts = @{
        Paper        = $opts.paper
        Orientation  = $opts.orientation
        Margin       = $opts.margin
        Scale        = $opts.scale
        IncludeMeta  = $opts.includeMeta
        HeaderFooter = $opts.headerFooter
        Shading      = $opts.shading
        RawMarkdown  = $opts.rawMarkdown
        PageNumbers  = $check.PageNumbers
        Copies       = $check.Copies
    }
    $res = Invoke-WtMemoPrintJob -Destination $check.Destination -Payload $m.Payload -Options $jobOpts
    $m.LastResult = $res
    if ($res.Success) {
        try { Save-WtMemoPrintPreferences $opts } catch { }
        $m.Confirmed = $true
        try { & $script:printClose $m.Window } catch { }
    } elseif ($res.Canceled) {
        [void](Update-WtMemoPrintValidation)
        $m.Status.Text = $res.Error
    } else {
        [void](Update-WtMemoPrintValidation $res.Error)
    }
}

function Invoke-WtMemoSystemPrintDialog {
    $m = $script:printModal
    if (-not $m) { return }
    $opts = Get-WtMemoPrintOptionsFromUi $m
    $total = if ($m.Handle) { [int]$m.Handle.TotalPages } else { 1 }
    if ($script:printSystemDialog) {
        $res = & $script:printSystemDialog $m.Payload $opts $total
        $m.LastResult = $res
        if ($res -and $res.Success) {
            try { Save-WtMemoPrintPreferences $opts } catch { }
            $m.Confirmed = $true
            try { & $script:printClose $m.Window } catch { }
        }
        return
    }
    $ownedServer = $null
    $ownedQueue = $null
    try {
        Initialize-WtPrintAssemblies
        $dlg = [Windows.Controls.PrintDialog]::new()
        $dlg.UserPageRangeEnabled = $true
        $dlg.MinPage = 1
        $dlg.MaxPage = [uint32]$total
        $dest = Get-WtPrintSelectedDestination $m
        $queue = $null
        if ($dest -and $dest.Available) {
            if ($dest.Queue) {
                $queue = $dest.Queue
            } elseif ($dest.QueueName) {
                try {
                    $ownedServer = [Printing.LocalPrintServer]::new()
                    $ownedQueue = $ownedServer.GetPrintQueue($dest.QueueName)
                    $queue = $ownedQueue
                } catch { }
            }
        }
        if ($queue) {
            try { $dlg.PrintQueue = $queue } catch { }
        }
        try {
            $dlg.PrintTicket = New-WtPrintTicketForJob -Destination $dest -Queue $queue -Paper $opts.paper -Orientation $opts.orientation -Copies 1
        } catch { }
        $ok = $dlg.ShowDialog()
        if ($ok -ne $true) { return }

        $selPages = @(1..$total)
        if ($dlg.PageRangeSelection -eq [Windows.Controls.PageRangeSelection]::UserPages) {
            $from = [Math]::Max(1, [int]$dlg.PageRange.PageFrom)
            $to = [Math]::Min($total, [int]$dlg.PageRange.PageTo)
            if ($from -le $to) { $selPages = @($from..$to) }
        }
        $dlgOrient = if ($dlg.PrintTicket -and $dlg.PrintTicket.PageOrientation -eq [Printing.PageOrientation]::Landscape) { 'landscape' } else { $opts.orientation }
        $jobHandle = New-WtMemoPrintFixedDocument `
            -Text ([string]$m.Payload.Body) -Title ([string]$m.Payload.Title) -Tags @($m.Payload.Tags) -Meta ([string]$m.Payload.Meta) `
            -Paper $opts.paper -Orientation $dlgOrient -Margin $opts.margin -FontScale $opts.scale `
            -IncludeMeta $opts.includeMeta -HeaderFooter $opts.headerFooter -Shading $opts.shading -RawMarkdown $opts.rawMarkdown `
            -BaseDir ([string]$m.Payload.BaseDir) -Outline ([bool]$m.Payload.Outline) -PageNumbers $selPages
        try {
            $jobName = Get-WtPrintSafeJobName -Title ([string]$m.Payload.Title)
            $dlg.PrintDocument($jobHandle.FixedDoc.DocumentPaginator, $jobName)
        } finally {
            & $jobHandle.Cleanup
        }
        try { Save-WtMemoPrintPreferences $opts } catch { }
        $m.Confirmed = $true
        $m.LastResult = @{ Success = $true; Canceled = $false; Error = ''; SystemDialog = $true }
        try { & $script:printClose $m.Window } catch { }
    } catch {
        if (Test-WtPrintCanceledException $_.Exception) {
            $m.Status.Text = '인쇄를 취소했습니다.'
        } else {
            [void](Update-WtMemoPrintValidation "인쇄하지 못했습니다. $($_.Exception.Message)")
        }
    } finally {
        if ($ownedQueue) { try { $ownedQueue.Dispose() } catch { } }
        if ($ownedServer) { try { $ownedServer.Dispose() } catch { } }
    }
}

function Complete-WtMemoPrintModal {
    $m = $script:printModal
    if (-not $m) { return }
    if ($m.Handle) { & $m.Handle.Cleanup; $m.Handle = $null }
    if ($m.PaperHost) { $m.PaperHost.Child = $null }
    $script:printModal = $null
}

function Invoke-WtMemoPrintKey($KeyArgs) {
    $m = $script:printModal
    if (-not $m -or $KeyArgs.Handled) { return }
    $key = $KeyArgs.Key
    if ($key -eq [Windows.Input.Key]::Escape) {
        $KeyArgs.Handled = $true
        if (Close-WtOpenTransient $m.Frame) { return }
        try { & $script:printClose $m.Window } catch { }
        return
    }
    $src = $KeyArgs.OriginalSource
    if ($src -is [Windows.Controls.TextBox] -or $src -is [Windows.Controls.ComboBox] -or $src -is [Windows.Controls.ComboBoxItem]) { return }
    if ($key -eq [Windows.Input.Key]::PageUp -and $m.Handle -and $m.CurrentPage -gt 1) {
        $KeyArgs.Handled = $true
        $m.CurrentPage--
        Update-WtMemoPrintPreviewVisual
        [void](Update-WtMemoPrintValidation)
    } elseif ($key -eq [Windows.Input.Key]::PageDown -and $m.Handle -and $m.CurrentPage -lt $m.Handle.TotalPages) {
        $KeyArgs.Handled = $true
        $m.CurrentPage++
        Update-WtMemoPrintPreviewVisual
        [void](Update-WtMemoPrintValidation)
    }
}

<#
인쇄 미리보기 모달 창을 만들고 상태 해시테이블을 돌려준다(ShowDialog는 부르지 않음 — 숨김 호스트 검사용).
#>
function Open-WtMemoPrintModal {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    Complete-WtMemoPrintModal

    $titleDisplay = ([string]$Payload.Title).Trim()
    if (-not $titleDisplay) { $titleDisplay = '제목 없음' }
    $parts = New-WtPrintModal -Title "WorkTool · 인쇄 — $titleDisplay" -Width 920 -Height 760 -Owner $Owner
    $dests = @(Get-WtPrintDestinations)
    $prefs = Get-WtMemoPrintPreferences

    # 미리보기 도구 AutomationId 등록 (동적 텍스트는 정적 Name으로 덮어쓰지 않아 실시간 Text가 UIA에 노출되게 함)
    Set-WtPrintAutomation $parts.PrevPage 'MemoPrint-PrevPage' '이전 쪽'
    Set-WtPrintAutomation $parts.PageInfo 'MemoPrint-PageInfo'
    Set-WtPrintAutomation $parts.NextPage 'MemoPrint-NextPage' '다음 쪽'
    Set-WtPrintAutomation $parts.ZoomOut 'MemoPrint-ZoomOut' '축소'
    Set-WtPrintAutomation $parts.ZoomText 'MemoPrint-ZoomText'
    Set-WtPrintAutomation $parts.ZoomIn 'MemoPrint-ZoomIn' '확대'
    Set-WtPrintAutomation $parts.ZoomFit 'MemoPrint-ZoomFit' '쪽 맞춤'
    Set-WtPrintAutomation $parts.Status 'MemoPrint-Status'

    $panel = $parts.SettingsBody
    $heading = New-WtText '인쇄 설정' 'T.Dialog'
    [void](Add-WtChild $panel $heading)

    # 대상
    [void](Add-WtChild $panel (New-WtText '대상' 'Print.Label'))
    $destCombo = [Windows.Controls.ComboBox]::new()
    Set-WtStyle $destCombo 'Print.Combo'
    $destCombo.ItemTemplate = (Get-WtStyleDictionary Editor)['Print.DestItem']
    $destCombo.ItemsSource = $dests
    Set-WtPrintAutomation $destCombo 'MemoPrint-Destination' '대상'
    [void](Add-WtChild $panel $destCombo)

    # 초기 대상 선택: 저장된 프린터(있고 사용 가능) → 기본 프린터 → 첫 사용 가능 항목 → 첫 항목
    $pickDest = $null
    if ($prefs.printer) {
        $pickDest = @($dests | Where-Object { $_.Id -ceq $prefs.printer -and $_.Available })[0]
    }
    if (-not $pickDest) { $pickDest = @($dests | Where-Object { $_.IsDefault -and $_.Available })[0] }
    if (-not $pickDest) { $pickDest = @($dests | Where-Object { $_.Available })[0] }
    if (-not $pickDest -and $dests.Count) { $pickDest = $dests[0] }
    if ($pickDest) { $destCombo.SelectedItem = $pickDest }

    # 페이지
    [void](Add-WtChild $panel (New-WtText '페이지' 'Print.Label'))
    $pageCombo = [Windows.Controls.ComboBox]::new()
    Set-WtStyle $pageCombo 'Print.Combo'
    $pmAll = New-WtPrintComboItem 'all' '전체 (1쪽)'
    $pmCur = New-WtPrintComboItem 'current' '현재 페이지 (1쪽)'
    $pmCus = New-WtPrintComboItem 'custom' '직접 지정'
    [void]$pageCombo.Items.Add($pmAll)
    [void]$pageCombo.Items.Add($pmCur)
    [void]$pageCombo.Items.Add($pmCus)
    $pageCombo.SelectedIndex = 0
    Set-WtPrintAutomation $pageCombo 'MemoPrint-PageMode' '페이지'
    [void](Add-WtChild $panel $pageCombo)

    $rangeWrap = New-WtStack Vertical 4
    $rangeWrap.Margin = [Windows.Thickness]::new(0, 6, 0, 0)
    $rangeWrap.Visibility = 'Collapsed'
    $rangeGrid = [Windows.Controls.Grid]::new()
    $rangeBox = [Windows.Controls.TextBox]::new()
    Set-WtStyle $rangeBox 'Input'
    $rangeBox.ToolTip = '예: 1-2, 4'
    Set-WtPrintAutomation $rangeBox 'MemoPrint-PageRange' '페이지 범위 직접 지정'
    $rangeHint = New-WtText '예: 1-2, 4' 'Input.Hint'
    [void]$rangeGrid.Children.Add($rangeBox)
    [void]$rangeGrid.Children.Add($rangeHint)
    $rangeErr = New-WtText '' 'T.Error'
    $rangeErr.Visibility = 'Collapsed'
    Set-WtPrintAutomation $rangeErr 'MemoPrint-PageRangeError' '페이지 범위 오류'
    [void](Add-WtChild $rangeWrap $rangeGrid)
    [void](Add-WtChild $rangeWrap $rangeErr)
    [void](Add-WtChild $panel $rangeWrap)

    # 매수(84) + 방향(세로 | 가로)을 한 줄 2열(사이 10)로 배치하고 오류 문구는 그 아래 전체 폭으로 둔다
    $copiesOrientGrid = [Windows.Controls.Grid]::new()
    $c0 = [Windows.Controls.ColumnDefinition]::new(); $c0.Width = [Windows.GridLength]::new(84)
    $cGap = [Windows.Controls.ColumnDefinition]::new(); $cGap.Width = [Windows.GridLength]::new(10)
    $c1 = [Windows.Controls.ColumnDefinition]::new(); $c1.Width = [Windows.GridLength]::new(1, [Windows.GridUnitType]::Star)
    $copiesOrientGrid.ColumnDefinitions.Add($c0)
    $copiesOrientGrid.ColumnDefinitions.Add($cGap)
    $copiesOrientGrid.ColumnDefinitions.Add($c1)
    $rLab = [Windows.Controls.RowDefinition]::new(); $rLab.Height = [Windows.GridLength]::Auto
    $rCtl = [Windows.Controls.RowDefinition]::new(); $rCtl.Height = [Windows.GridLength]::Auto
    $copiesOrientGrid.RowDefinitions.Add($rLab)
    $copiesOrientGrid.RowDefinitions.Add($rCtl)

    $copiesLabel = New-WtText '매수' 'Print.Label'
    [Windows.Controls.Grid]::SetRow($copiesLabel, 0); [Windows.Controls.Grid]::SetColumn($copiesLabel, 0)
    [void]$copiesOrientGrid.Children.Add($copiesLabel)

    $copiesBox = [Windows.Controls.TextBox]::new()
    Set-WtStyle $copiesBox 'Input'
    $copiesBox.HorizontalAlignment = 'Stretch'
    $copiesBox.Text = '1'
    Set-WtPrintAutomation $copiesBox 'MemoPrint-Copies' '매수'
    [Windows.Controls.Grid]::SetRow($copiesBox, 1); [Windows.Controls.Grid]::SetColumn($copiesBox, 0)
    [void]$copiesOrientGrid.Children.Add($copiesBox)

    $orientLabel = New-WtText '방향' 'Print.Label'
    [Windows.Controls.Grid]::SetRow($orientLabel, 0); [Windows.Controls.Grid]::SetColumn($orientLabel, 2)
    [void]$copiesOrientGrid.Children.Add($orientLabel)

    $orientBox = [Windows.Controls.Border]::new()
    Set-WtStyle $orientBox 'Print.SegBox'
    Set-WtPrintAutomation $orientBox 'MemoPrint-Orientation' '방향'
    $orientGrid = [Windows.Controls.Primitives.UniformGrid]::new()
    $orientGrid.Columns = 2
    $orientGroup = "WtPrintOrient_$([guid]::NewGuid().ToString('N'))"
    $rbPortrait = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $rbPortrait 'Print.Seg'
    $rbPortrait.GroupName = $orientGroup; $rbPortrait.Content = '세로'; $rbPortrait.Tag = 'portrait'
    $rbPortrait.IsChecked = ($prefs.orientation -ceq 'portrait')
    Set-WtPrintAutomation $rbPortrait 'MemoPrint-OrientPortrait' '세로'
    $rbLandscape = [Windows.Controls.RadioButton]::new()
    Set-WtStyle $rbLandscape 'Print.Seg'
    $rbLandscape.GroupName = $orientGroup; $rbLandscape.Content = '가로'; $rbLandscape.Tag = 'landscape'
    $rbLandscape.IsChecked = ($prefs.orientation -ceq 'landscape')
    Set-WtPrintAutomation $rbLandscape 'MemoPrint-OrientLandscape' '가로'
    [void]$orientGrid.Children.Add($rbPortrait)
    [void]$orientGrid.Children.Add($rbLandscape)
    $orientBox.Child = $orientGrid
    [Windows.Controls.Grid]::SetRow($orientBox, 1); [Windows.Controls.Grid]::SetColumn($orientBox, 2)
    [void]$copiesOrientGrid.Children.Add($orientBox)

    [void](Add-WtChild $panel $copiesOrientGrid)

    $copiesErr = New-WtText '' 'T.Error'
    $copiesErr.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    $copiesErr.Visibility = 'Collapsed'
    Set-WtPrintAutomation $copiesErr 'MemoPrint-CopiesError' '매수 오류'
    [void](Add-WtChild $panel $copiesErr)

    $paperCombo=Add-WtPrintChoice $panel Paper '용지 크기' ([ordered]@{
        A4='A4 (210 × 297 mm)'; Letter='Letter (216 × 279 mm)'; B5='B5 (182 × 257 mm)'
    }) $prefs.paper
    $marginCombo=Add-WtPrintChoice $panel Margin '여백' ([ordered]@{
        normal='보통 (20 mm)'; narrow='좁게 (12 mm)'; wide='넓게 (28 mm)'
    }) $prefs.margin
    $scaleCombo=Add-WtPrintChoice $panel Scale '글자 배율' ([ordered]@{
        '0.8'='80%'; '0.9'='90%'; '1'='100% (기본)'; '1.1'='110%'; '1.25'='125%'
    }) $prefs.scale.ToString('G',$script:printInv)
    if ($scaleCombo.SelectedIndex -lt 0) { $scaleCombo.SelectedIndex=2 }

    # 구분선 + 옵션 체크박스
    $div1 = [Windows.Controls.Border]::new(); Set-WtStyle $div1 'Print.Div'
    [void](Add-WtChild $panel $div1)
    $optLabel = New-WtText '옵션' 'Print.Label'
    $optLabel.Margin = [Windows.Thickness]::new(0, 0, 0, 4)
    [void](Add-WtChild $panel $optLabel)

    $optMeta=Add-WtPrintOption $panel Meta '제목 · 태그 · 수정일 포함' $prefs.includeMeta
    $optHf=Add-WtPrintOption $panel HeaderFooter '머리글 · 바닥글 (쪽 번호)' $prefs.headerFooter
    $optShading=Add-WtPrintOption $panel Shading '배경색 · 코드 음영 인쇄' $prefs.shading
    $optRaw=Add-WtPrintOption $panel Raw '원문 마크다운으로 인쇄' $prefs.rawMarkdown

    # 구분선 + 시스템 인쇄 대화상자 링크
    $div2 = [Windows.Controls.Border]::new(); Set-WtStyle $div2 'Print.Div'
    $div2.Margin = [Windows.Thickness]::new(0, 8, 0, 6)
    [void](Add-WtChild $panel $div2)
    $sysBtn = New-WtButton '시스템 인쇄 대화상자에서 인쇄…' -Kind Link
    Set-WtStyle $sysBtn 'Print.Link'
    Set-WtPrintAutomation $sysBtn 'MemoPrint-SystemDialog' '시스템 인쇄 대화상자에서 인쇄'
    [void](Add-WtChild $panel $sysBtn)
    $sysCap = New-WtText '양면 인쇄 · 흑백 등 프린터 고유 설정' 'T.CaptionMuted'
    [void](Add-WtChild $panel $sysCap)

    # 하단 단추 줄 (주 버튼 왼쪽, 취소 오른쪽)
    $confirmBtn = New-WtButton '인쇄' -Kind Primary
    $confirmBtn.MinWidth = 76
    Set-WtPrintAutomation $confirmBtn 'MemoPrint-Confirm' '인쇄'
    $cancelBtn = New-WtButton '취소'
    $cancelBtn.MinWidth = 60
    $cancelBtn.Margin = [Windows.Thickness]::new(8, 0, 0, 0)
    Set-WtPrintAutomation $cancelBtn 'MemoPrint-Cancel' '취소'
    [void](Add-WtChild $parts.Buttons $confirmBtn)
    [void](Add-WtChild $parts.Buttons $cancelBtn)

    $script:printModal = @{
        Window           = $parts.Window
        Frame            = $parts.Frame
        Title            = $parts.Title
        Close            = $parts.Close
        PreviewCanvas    = $parts.PreviewCanvas
        PreviewScroll    = $parts.PreviewScroll
        PaperHost        = $parts.PaperHost
        PrevPage         = $parts.PrevPage
        PageInfo         = $parts.PageInfo
        NextPage         = $parts.NextPage
        ZoomOut          = $parts.ZoomOut
        ZoomText         = $parts.ZoomText
        ZoomIn           = $parts.ZoomIn
        ZoomFit          = $parts.ZoomFit
        SettingsBody     = $parts.SettingsBody
        Status           = $parts.Status
        Destination      = $destCombo
        Destinations     = $dests
        PageMode         = $pageCombo
        PageModeAll      = $pmAll
        PageModeCurrent  = $pmCur
        PageModeCustom   = $pmCus
        PageRangeWrap    = $rangeWrap
        PageRange        = $rangeBox
        PageRangeHint    = $rangeHint
        PageRangeError   = $rangeErr
        Copies           = $copiesBox
        CopiesError      = $copiesErr
        Orientation      = $orientBox
        OrientationPortrait  = $rbPortrait
        OrientationLandscape = $rbLandscape
        OrientationValue = $prefs.orientation
        Paper            = $paperCombo
        Margin           = $marginCombo
        Scale            = $scaleCombo
        OptMeta          = $optMeta
        OptHeaderFooter  = $optHf
        OptShading       = $optShading
        OptRaw           = $optRaw
        SystemDialog     = $sysBtn
        Confirm          = $confirmBtn
        Cancel           = $cancelBtn
        Payload          = $Payload
        Handle           = $null
        CurrentPage      = 1
        FitMode          = $true
        ZoomPercent      = 100
        Syncing          = $false
        Confirmed        = $false
        LastResult       = $null
    }

    # 이벤트 연결 (오직 $script:printModal 과 $s.Tag 만 사용)
    $parts.PrevPage.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.CurrentPage -le 1) { return }
            $mm.CurrentPage--
            Update-WtMemoPrintPreviewVisual
            [void](Update-WtMemoPrintValidation)
        })
    $parts.NextPage.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or -not $mm.Handle -or $mm.CurrentPage -ge $mm.Handle.TotalPages) { return }
            $mm.CurrentPage++
            Update-WtMemoPrintPreviewVisual
            [void](Update-WtMemoPrintValidation)
        })
    $parts.ZoomOut.Add_Click({ param($s, $e) Step-WtMemoPrintZoom -1 })
    $parts.ZoomIn.Add_Click({ param($s, $e) Step-WtMemoPrintZoom 1 })
    $parts.ZoomFit.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm) { return }
            $mm.FitMode = $true
            Update-WtMemoPrintPreviewVisual
        })
    $parts.PreviewScroll.Add_SizeChanged({
            param($s, $e)
            $mm = $script:printModal
            if ($mm -and $mm.FitMode -and $mm.Handle) { Update-WtMemoPrintPreviewVisual }
        })

    $destCombo.Add_SelectionChanged({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.Syncing) { return }
            [void](Update-WtMemoPrintValidation)
            try { Save-WtMemoPrintPreferences (Get-WtMemoPrintOptionsFromUi $mm) } catch { }
        })
    $pageCombo.Add_SelectionChanged({
            param($s, $e)
            $mm = $script:printModal
            if (-not $mm -or $mm.Syncing) { return }
            [void](Update-WtMemoPrintValidation)
            if ($mm.PageRangeWrap.Visibility -eq 'Visible') { [void]$mm.PageRange.Focus() }
        })
    $rangeBox.Add_TextChanged({ param($s, $e) [void](Update-WtMemoPrintValidation) })
    $copiesBox.Add_TextChanged({ param($s, $e) [void](Update-WtMemoPrintValidation) })

    $onOrient = {
        param($s, $e)
        $mm = $script:printModal
        if (-not $mm -or $mm.Syncing) { return }
        $val = [string]$s.Tag
        if ($mm.OrientationValue -cne $val) {
            $mm.OrientationValue = $val
            Update-WtMemoPrintPreview -Repaginate -SavePrefs
        }
    }
    $rbPortrait.Add_Checked($onOrient)
    $rbLandscape.Add_Checked($onOrient)

    $onLayoutChanged={ Update-WtMemoPrintPreview -Repaginate -SavePrefs }
    foreach ($choice in $paperCombo,$marginCombo,$scaleCombo) { $choice.Add_SelectionChanged($onLayoutChanged) }
    foreach ($chk in $optMeta,$optHf,$optShading,$optRaw) {
        $chk.Add_Checked($onLayoutChanged)
        $chk.Add_Unchecked($onLayoutChanged)
    }

    $sysBtn.Add_Click({ param($s, $e) Invoke-WtMemoSystemPrintDialog })
    $confirmBtn.Add_Click({ param($s, $e) Invoke-WtMemoPrintConfirm })
    $cancelBtn.Add_Click({
            param($s, $e)
            $mm = $script:printModal
            if ($mm) { try { & $script:printClose $mm.Window } catch { } }
        })
    $parts.Frame.Add_PreviewKeyDown({ param($s, $e) Invoke-WtMemoPrintKey $e })
    $parts.Window.Add_Closed({ param($s, $e) Complete-WtMemoPrintModal })

    Update-WtMemoPrintPreview -Repaginate
    $script:printModal
}

function Show-WtMemoPrintModal {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    $modal = Open-WtMemoPrintModal -Payload $Payload -Owner $Owner
    try {
        & $script:printShow $modal.Window
    } finally {
        Complete-WtMemoPrintModal
    }
}

function Open-WtMemoPrint {
    param(
        [Parameter(Mandatory)][hashtable]$Payload,
        $Owner = $null
    )
    Show-WtMemoPrintModal -Payload $Payload -Owner $Owner
}

Export-ModuleMember -Function ConvertFrom-WtPrintPageSpec, Get-WtPrintPaperSize, Get-WtPrintMarginDip,
    Get-WtPrintSafeJobName, Get-WtPrintDestinations, Get-WtMemoPrintPreferences, Save-WtMemoPrintPreferences,
    New-WtMemoPrintFixedDocument, Close-WtMemoPrintDocument, Invoke-WtMemoPrintJob,
    Open-WtMemoPrintModal, Show-WtMemoPrintModal, Open-WtMemoPrint, Complete-WtMemoPrintModal
