<#
.SYNOPSIS
    Word로 시험 문서를 만들어 저장하고, 다시 열어서 글 · 표가 그대로인지 확인한다.

.DESCRIPTION
    - Word(COM)를 띄워 새 문서에 가짜 작업 단계 표를 넣고 docx로 저장한 뒤, 닫고 다시 열어 확인한다.
    - 기존 문서는 열지 않는다. 결과는 날짜가 붙은 새 파일 하나다.
    - 저장한 파일의 앞 4바이트만 읽어 보통 docx(ZIP)인지, DRM 등으로 바뀐 파일인지 보여 준다. 암호를 풀지 않는다.
    - 저장할 때 보안 프로그램 창이 뜰 수 있어서 Word 창을 보이게 띄운다. 창이 뜨면 평소처럼 고른다.
    - 어느 단계에서 안 됐는지와 걸린 시간을 보여 준다.

.PARAMETER OutFolder
    저장할 폴더. 이미 있는 폴더여야 한다. 비우면 내 문서.

.PARAMETER Hidden
    Word 창을 숨기고 돌린다. 창을 보이게 해서 성공한 다음에 한 번 더 돌려 본다.

.EXAMPLE
    .\Test-WordSave.ps1
    Word 창을 보이게 해서 확인한다.

.EXAMPLE
    .\Test-WordSave.ps1 -Hidden
    Word 창을 숨기고 확인한다. 1분 넘게 멈추면 보이지 않는 창이 답을 기다리는 것이다.

.NOTES
    WorkTool: 콘솔
#>
#Requires -Version 7.0
[CmdletBinding()]
param(
    [string]$OutFolder,   # 저장할 폴더 (비우면 내 문서)
    [switch]$Hidden       # Word 창을 숨기고 돌리기
)

# ===== 설정 (여기만 고친다) =====
$Config = @{
    OutputFolder = [Environment]::GetFolderPath('MyDocuments')   # 결과를 저장할 폴더
    OutputName   = 'Word저장시험'                                 # 결과 파일 이름 (뒤에 날짜가 붙는다)
    StepTitle    = '설정 및 상태 백업'
    StepText     = '/tmp 여유 1G 이상 확인'
    StepCommand  = 'df -h /tmp'
}
# =================================
if ($OutFolder) { $Config.OutputFolder = $OutFolder }

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function ConvertTo-XmlText([string]$Text) { [System.Security.SecurityElement]::Escape($Text) }

# 글 한 줄. 글꼴 · 색 · 굵기를 준다
function New-WordLine([string]$Text, [string]$Font = '맑은 고딕', [string]$Color = '000000', [switch]$Bold) {
    $weight = if ($Bold) { '<w:b/>' } else { '' }
    '<w:p><w:r><w:rPr><w:rFonts w:ascii="{0}" w:hAnsi="{0}" w:eastAsia="맑은 고딕"/>{1}<w:color w:val="{2}"/><w:sz w:val="19"/></w:rPr><w:t xml:space="preserve">{3}</w:t></w:r></w:p>' -f $Font, $weight, $Color, (ConvertTo-XmlText $Text)
}

function New-WordCell([int]$Width, [string]$Body) {
    '<w:tc><w:tcPr><w:tcW w:w="{0}" w:type="dxa"/></w:tcPr>{1}</w:tc>' -f $Width, $Body
}

# Word의 InsertXML이 받는 한 덩어리 XML(Flat OPC). 표 하나(머리 줄 + 단계 줄)
function New-WordXml {
    $head = (New-WordCell 1400 (New-WordLine '단계' -Bold)) + (New-WordCell 8000 (New-WordLine '상세 작업 내용 및 정상 확인' -Bold))
    $body = (New-WordLine $Config.StepTitle -Color '6EADFF' -Bold) + (New-WordLine $Config.StepText) + (New-WordLine $Config.StepCommand -Font 'Consolas')
    $step = (New-WordCell 1400 (New-WordLine '1')) + (New-WordCell 8000 $body)
    $borders = -join ('top', 'left', 'bottom', 'right', 'insideH', 'insideV' | ForEach-Object { "<w:$_ w:val=""single"" w:sz=""4"" w:color=""A6A6A6""/>" })
    $table = "<w:tbl><w:tblPr><w:tblW w:w=""9400"" w:type=""dxa""/><w:tblBorders>$borders</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w=""1400""/><w:gridCol w:w=""8000""/></w:tblGrid><w:tr><w:trPr><w:tblHeader/></w:trPr>$head</w:tr><w:tr>$step</w:tr></w:tbl><w:p/>"
    @"
<?xml version="1.0" standalone="yes"?>
<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part>
<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>$table</w:body></w:document></pkg:xmlData></pkg:part>
</pkg:package>
"@
}

# 앞 4바이트로 파일 모양을 본다 (내용은 읽지 않는다)
function Get-FileKind([string]$Path) {
    $buffer = [byte[]]::new(4)
    $stream = [System.IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite')
    try { $read = $stream.Read($buffer, 0, 4) } finally { $stream.Dispose() }
    $hex = [Convert]::ToHexString($buffer, 0, $read)
    $kind = switch ($hex) {
        '504B0304' { '보통 docx (암호화 안 됨)' }
        'D0CF11E0' { 'OLE 묶음 (암호로 감싼 문서일 수 있음)' }
        default { '알 수 없는 모양 (DRM 등으로 바뀐 것일 수 있음)' }
    }
    "$kind, 앞 4바이트 $hex"
}

$watch = [System.Diagnostics.Stopwatch]::new()
function Invoke-Step([string]$Name, [scriptblock]$Work) {
    $watch.Restart()
    try {
        $result = & $Work
        Write-Host ('[됨]    {0} ({1:n1}초) {2}' -f $Name, $watch.Elapsed.TotalSeconds, $result)
    } catch {
        Write-Host ('[안 됨] {0} ({1:n1}초) {2}' -f $Name, $watch.Elapsed.TotalSeconds, $_.Exception.Message) -ForegroundColor Red
        throw
    }
}

# ===== 본문 =====
if (-not (Test-Path -LiteralPath $Config.OutputFolder -PathType Container)) { throw "폴더가 없습니다: $($Config.OutputFolder)" }
$path = Join-Path $Config.OutputFolder ('{0}_{1:yyyyMMdd_HHmmss}.docx' -f $Config.OutputName, (Get-Date))

$script:word = $null
$script:doc = $null
try {
    Invoke-Step 'Word 띄우기' {
        $script:word = New-Object -ComObject Word.Application
        $script:word.Visible = -not $Hidden
        "Word $($script:word.Version), 빌드 $($script:word.Build)"
    }
    Invoke-Step '새 문서에 표 넣기' {
        $script:doc = $script:word.Documents.Add()
        $script:doc.Content.InsertXML((New-WordXml))
        "표 $($script:doc.Tables.Count)개"
    }
    Invoke-Step 'docx로 저장' {
        $script:doc.SaveAs2($path, 16)   # 16 = .docx
        $path
    }
    Invoke-Step '문서 닫기' {
        $script:doc.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:doc)
        $script:doc = $null
    }
    Invoke-Step '저장한 파일 모양' { '{0}, {1:n0}바이트' -f (Get-FileKind $path), (Get-Item -LiteralPath $path).Length }
    Invoke-Step '다시 열어 확인' {
        $script:doc = $script:word.Documents.Open($path, $false, $true)   # 읽기 전용
        $cell = $script:doc.Tables.Item(1).Cell(2, 2).Range
        foreach ($want in $Config.StepTitle, $Config.StepText, $Config.StepCommand) {
            if (-not $cell.Text.Contains($want)) { throw "다시 연 문서에 이 글이 없습니다: $want" }
        }
        '글 그대로, 글꼴 {0} / {1}' -f $cell.Paragraphs.Item(2).Range.Font.Name, $cell.Paragraphs.Item(3).Range.Font.Name
    }
    Write-Host ''
    Write-Host '끝: 모두 됐습니다. 위 줄을 그대로 알려 주세요.'
} finally {
    if ($script:doc) {
        try { $script:doc.Close($false) } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:doc)
    }
    if ($script:word) {
        try { $script:word.Quit($false) } catch { }
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:word)
    }
    $script:doc = $script:word = $null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
