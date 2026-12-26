<#
.SYNOPSIS
    메모 인쇄 · PDF 저장 엔진(Markdown 인쇄 문서, XPS 페이지 나누기, 미리보기 모달, 메모 탭/창/빠른 메모 단축키 · 메뉴)을 임시 데이터와 가짜 프린터로 검사한다.

.DESCRIPTION
    실제 프린터나 사용자 문서\WorkTool 폴더에 닿지 않는다.
    창을 띄우지 않고 숨김 호스트(WindowStyle 0인 HwndSource)와 가짜 프린터/출력 훅으로 모든 경로를 검증한다.
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/memo/Test-MemoPrint.ps1
#>
#Requires -Version 7.0
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) 'tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot 'MemoEditor.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'Memo.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'MemoData.psm1') -Force -DisableNameChecking
Import-Module (Join-Path $PSScriptRoot 'MemoPrint.psm1') -Force -DisableNameChecking

$printModule = Get-Module MemoPrint
$memoModule = Get-Module Memo
$test = New-WtTestData 'memo-print'
$wpf = Test-WtTestWpf
$hostSource = $null
$viewSource = $null
$modalSource = $null
$quickSource = $null

function Wait-PrintIdle {
    [System.Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{}, [System.Windows.Threading.DispatcherPriority]::ApplicationIdle)
}
function Send-PrintClick($Button) {
    $Button.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent))
}
function Get-PrintFlowText($Doc) {
    [System.Windows.Documents.TextRange]::new($Doc.ContentStart, $Doc.ContentEnd).Text
}

try {
    # ---- 1. 순수 계산 함수: 페이지 범위 · 용지 크기 · 여백 · 작업 이름 ----
    $r1 = ConvertFrom-WtPrintPageSpec '1-3, 5' 6
    $r2 = ConvertFrom-WtPrintPageSpec '2, 1-2, 4, 2' 5
    $r3 = ConvertFrom-WtPrintPageSpec ' 3 ' 5
    $r4 = ConvertFrom-WtPrintPageSpec '1' 1
    Assert-WtTest '인쇄 페이지 범위: 정상 식(단일 · 구간 · 겹침 · 정렬 · 공백)' (
        $r1.Valid -and (($r1.Pages -join ',') -ceq '1,2,3,5') -and
        $r2.Valid -and (($r2.Pages -join ',') -ceq '1,2,4') -and
        $r3.Valid -and (($r3.Pages -join ',') -ceq '3') -and
        $r4.Valid -and (($r4.Pages -join ',') -ceq '1')) "$($r1.Pages -join ',') / $($r2.Pages -join ',') / $($r3.Pages -join ',')"

    $badSpecs = @('', '   ', '0', '6', '1-6', '4-2', '1,,2', '1,', 'abc', '-2')
    $badFailed = @(foreach ($sp in $badSpecs) {
            $res = ConvertFrom-WtPrintPageSpec $sp 5
            if ($res.Valid -or -not $res.Error) { $sp }
        })
    $zeroRes = ConvertFrom-WtPrintPageSpec '1' 0
    Assert-WtTest '인쇄 페이지 범위: 빈 값 · 범위 초과 · 역순 · 구문 오류 · 0쪽은 거부하고 안내 문구를 준다' (
        -not $badFailed.Count -and -not $zeroRes.Valid -and [bool]$zeroRes.Error) ($badFailed -join ', ')

    $a4p = Get-WtPrintPaperSize 'A4' 'portrait'
    $a4l = Get-WtPrintPaperSize 'A4' 'landscape'
    $letp = Get-WtPrintPaperSize 'Letter' 'portrait'
    $letl = Get-WtPrintPaperSize 'Letter' 'landscape'
    $b5p = Get-WtPrintPaperSize 'B5' 'portrait'
    $b5l = Get-WtPrintPaperSize 'B5' 'landscape'
    Assert-WtTest '인쇄 용지 크기: A4 · Letter · B5 세로/가로 치수(mm · DIP · MediaName)' (
        [Math]::Abs($a4p.WidthDip - 793.7) -lt 0.1 -and [Math]::Abs($a4p.HeightDip - 1122.52) -lt 0.1 -and $a4p.MediaName -ceq 'ISOA4' -and
        $a4l.WidthDip -eq $a4p.HeightDip -and $a4l.HeightDip -eq $a4p.WidthDip -and
        [Math]::Abs($letp.WidthDip - 816.0) -lt 0.1 -and [Math]::Abs($letp.HeightDip - 1056.0) -lt 0.1 -and $letp.MediaName -ceq 'NorthAmericaLetter' -and
        $letl.WidthDip -eq $letp.HeightDip -and $letl.HeightDip -eq $letp.WidthDip -and
        [Math]::Abs($b5p.WidthDip - 687.87) -lt 0.1 -and [Math]::Abs($b5p.HeightDip - 971.34) -lt 0.1 -and $b5p.MediaName -ceq 'JISB5' -and
        $b5l.WidthDip -eq $b5p.HeightDip -and $b5l.HeightDip -eq $b5p.WidthDip)

    $mNarrow = Get-WtPrintMarginDip 'narrow'
    $mNormal = Get-WtPrintMarginDip 'normal'
    $mWide = Get-WtPrintMarginDip 'wide'
    Assert-WtTest '인쇄 여백: 좁게(12mm) · 보통(20mm) · 넓게(28mm) DIP 환산' (
        [Math]::Abs($mNarrow - 45.35) -lt 0.1 -and [Math]::Abs($mNormal - 75.59) -lt 0.1 -and [Math]::Abs($mWide - 105.83) -lt 0.1) "$mNarrow/$mNormal/$mWide"

    $jobName = Get-WtPrintSafeJobName 'SRV-01: 정기/점검*체크?' ([datetime]'2026-12-21')
    $blankJob = Get-WtPrintSafeJobName '   ' ([datetime]'2026-12-21')
    Assert-WtTest '인쇄 작업 이름: 파일명 금지 문자 치환 및 날짜 접미사' (
        $jobName -ceq 'SRV-01_ 정기_점검_체크__20261221' -and $blankJob -ceq '제목 없음_20261221') "$jobName / $blankJob"

    # ---- 2. 프린터 대상 조회 (가짜 제공자) ----
    & $printModule {
        $script:printQueueProvider = {
            @{
                Default = 'HP LaserJet (3층 공용)'
                Queues  = @(
                    @{ Name = 'HP LaserJet (3층 공용)'; IsOffline = $false; Queue = $null },
                    @{ Name = 'Microsoft Print to PDF'; IsOffline = $false; Queue = $null },
                    @{ Name = 'Canon Backup'; IsOffline = $false; Queue = $null }
                )
                Error   = ''
            }
        }
    }
    $dests = @(Get-WtPrintDestinations)
    Assert-WtTest '인쇄 대상 조회: PDF로 저장(Microsoft Print to PDF) + 설치 프린터 목록 · 기본 프린터 표시' (
        $dests.Count -eq 3 -and $dests[0].IsPdf -and $dests[0].Available -and $dests[0].Name -ceq 'PDF로 저장' -and
        $dests[1].Name -ceq 'HP LaserJet (3층 공용)' -and $dests[1].IsDefault -and -not $dests[2].IsDefault) (($dests | ForEach-Object { "$($_.Name):$($_.IsDefault):$($_.Available)" }) -join ' | ')

    & $printModule {
        $script:printQueueProvider = { @{ Default = ''; Queues = @(); Error = '스풀러 중지됨' } }
    }
    $spoolDests = @(Get-WtPrintDestinations)
    Assert-WtTest '인쇄 대상 조회: 스풀러 오류 · PDF 프린터 미설치 시 예외 없이 사유를 담아 반환한다' (
        $spoolDests.Count -eq 1 -and $spoolDests[0].IsPdf -and -not $spoolDests[0].Available -and $spoolDests[0].UnavailableReason -like '*스풀러 중지됨*') $spoolDests[0].UnavailableReason

    if (-not $wpf) {
        Write-Host 'SKIP WPF 인쇄 문서 · 미리보기 모달 검사 (Windows STA에서만)'
        return
    }

    # ---- 3. New-WtMarkdownPrintDocument ----
    # 테스트용 임시 PNG 그림 파일 생성 (2x2)
    $imgDir = Join-Path $test.Data 'memo-images'
    New-Item -ItemType Directory -Path $imgDir -Force | Out-Null
    $imgPath = Join-Path $imgDir 'sample.png'
    $bmpSrc = [System.Windows.Media.Imaging.BitmapSource]::Create(4, 4, 96, 96, [System.Windows.Media.PixelFormats]::Bgra32, $null, [byte[]]::new(64), 16)
    $enc = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmpSrc))
    $fs = [System.IO.File]::Create($imgPath)
    try { $enc.Save($fs) } finally { $fs.Dispose() }

    $richMd = @'
## 1. 대상 서버 정보

| 호스트명 | IP 주소 | 역할 |
|---|---|---|
| `SRV-01` | `10.0.0.10` | 파일 서버 |
| `SRV-01-iLO` | `10.0.1.10` | OOB 관리 |

## 2. 점검 절차

- [x] 하드웨어 상태 LED 확인
- [ ] 최근 백업 성공 여부 확인
- 일반 항목
    1. 하위 첫째
    2. 하위 둘째

> [!note]- 접혀 있던 참고
> 인쇄에서는 접힌 콜아웃 본문도 펼쳐서 출력됩니다.

```bash
df -hT | grep -E 'xfs|ext4' # 디스크 확인
```

```mermaid
flowchart LR
    A[요청] --> B[점검]
```

![샘플](memo-images/sample.png)

![없는그림](memo-images/missing.png)
'@

    $docShaded = New-WtMarkdownPrintDocument -Text $richMd -Title 'SRV-01 정기점검 체크리스트' -Tags @('점검', '인프라') -Meta '수정일 2026-12-21 10:15' `
        -IncludeMeta $true -Shading $true -RawMarkdown $false -FontScale 1.0 -BaseDir $test.Data -Outline $true
    $docNoMeta = New-WtMarkdownPrintDocument -Text $richMd -Title 'SRV-01 정기점검 체크리스트' -Tags @('점검') -Meta '수정일 2026-12-21 10:15' `
        -IncludeMeta $false -Shading $true -RawMarkdown $false -FontScale 1.0 -BaseDir $test.Data
    $docNoShade = New-WtMarkdownPrintDocument -Text $richMd -Title 'SRV-01 정기점검 체크리스트' -Tags @('점검') -Meta '수정일 2026-12-21 10:15' `
        -IncludeMeta $true -Shading $false -RawMarkdown $false -FontScale 1.0 -BaseDir $test.Data
    $docRaw = New-WtMarkdownPrintDocument -Text $richMd -Title 'SRV-01 정기점검 체크리스트' -IncludeMeta $false -RawMarkdown $true -FontScale 1.0

    $shadedBlocks = @($docShaded.Blocks)
    $nativeTables = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.Table] })
    $scrollTables = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] -and $_.Child -is [System.Windows.Controls.ScrollViewer] })
    $headings = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.Paragraph] -and $_.KeepWithNext })
    $sectionsShaded = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.Section] })
    $sectionsPlain = @($docNoShade.Blocks | Where-Object { $_ -is [System.Windows.Documents.Section] })
    $shadedThBg = $nativeTables[0].RowGroups[0].Rows[0].Cells[0].Background
    $plainThBg = (@($docNoShade.Blocks | Where-Object { $_ -is [System.Windows.Documents.Table] })[0]).RowGroups[0].Rows[0].Cells[0].Background
    $shadedText = Get-PrintFlowText $docShaded
    $noMetaText = Get-PrintFlowText $docNoMeta
    $rawText = Get-PrintFlowText $docRaw
    $diagramBoxes = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] -and $_.Child -is [System.Windows.Controls.Border] -and $_.Child.Child -is [System.Windows.Controls.Viewbox] })
    $imageBlocks = @($shadedBlocks | Where-Object { $_ -is [System.Windows.Documents.BlockUIContainer] -and $_.Child -is [System.Windows.Controls.Image] })

    Assert-WtTest '인쇄 FlowDocument: 제목/태그/수정일 포함 및 제외 · 원문 마크다운 모드' (
        $shadedText.Contains('SRV-01 정기점검 체크리스트') -and $shadedText.Contains('수정일 2026-12-21 10:15') -and
        -not $noMetaText.Contains('수정일 2026-12-21 10:15') -and
        $rawText.Contains('## 1. 대상 서버 정보') -and $rawText.Contains('```bash') -and
        $docRaw.Blocks.FirstBlock.FontFamily.Source -like '*Consolas*')
    Assert-WtTest '인쇄 FlowDocument: 표는 ScrollViewer 없는 네이티브 Table · 제목 KeepWithNext · 접힌 콜아웃 펼침 · 코드 블록 복사 단추 없음' (
        $nativeTables.Count -eq 1 -and $scrollTables.Count -eq 0 -and $headings.Count -ge 4 -and
        $shadedText.Contains('접힌 콜아웃 본문도 펼쳐서 출력됩니다') -and -not $shadedText.Contains('복사')) "표=$($nativeTables.Count)/스크롤=$($scrollTables.Count)"
    Assert-WtTest '인쇄 FlowDocument: 배경색/음영 끄기(-Shading:$false)는 표 머리 · 콜아웃 · 코드 블록 배경을 제거한다' (
        $null -ne $shadedThBg -and $null -eq $plainThBg -and
        @($sectionsShaded | Where-Object { $null -ne $_.Background }).Count -ge 2 -and
        @($sectionsPlain | Where-Object { $null -ne $_.Background }).Count -eq 0)
    Assert-WtTest '인쇄 FlowDocument: Mermaid 다이어그램은 Viewbox로, 로컬 그림은 Image로, 없는 그림은 대체 글로 그린다' (
        $diagramBoxes.Count -eq 1 -and $imageBlocks.Count -eq 1 -and $shadedText.Contains('[그림: 없는그림]')) "다이어그램=$($diagramBoxes.Count) 그림=$($imageBlocks.Count)"

    # ---- 4. New-WtMemoPrintFixedDocument: 다중 페이지 XPS · 머리글/바닥글 · 부분 페이지 · 누수 0 ----
    $longLines = for ($i = 1; $i -le 75; $i++) { "$i. 서버 SRV-$(('{0:D2}' -f ($i % 20 + 1))) 정기점검 항목 및 로그 확인 내용입니다." }
    $longBody = "# 긴 점검 문서`n`n" + ($longLines -join "`n`n")
    $fxAll = New-WtMemoPrintFixedDocument -Text $longBody -Title '긴 점검 문서' -Tags @('점검') -Meta '수정일 2026-12-21 10:15' `
        -Paper 'A4' -Orientation 'portrait' -Margin 'normal' -FontScale 1.0 -IncludeMeta $true -HeaderFooter $true -Shading $true -PrintDate ([datetime]'2026-12-21')
    $uriAll = $fxAll.Uri
    $inStoreBefore = $null -ne [System.IO.Packaging.PackageStore]::GetPackage($uriAll)
    $p1Texts = @($fxAll.Pages[0].Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] } | ForEach-Object Text)
    $totalAll = $fxAll.TotalPages
    & $fxAll.Cleanup
    & $fxAll.Cleanup   # 중복 정리도 안전
    $inStoreAfter = $null -ne [System.IO.Packaging.PackageStore]::GetPackage($uriAll)
    Assert-WtTest 'XPS 페이지 분할: 여러 쪽 생성 · 머리글/바닥글(제목 · 날짜 · 쪽 번호) · Cleanup 뒤 PackageStore 누수 없음' (
        $totalAll -ge 2 -and $fxAll.Pages.Count -eq $totalAll -and $inStoreBefore -and -not $inStoreAfter -and
        ($p1Texts -contains '긴 점검 문서') -and ($p1Texts -contains '2026-12-21') -and ($p1Texts -contains "1 / $totalAll")) "쪽=$totalAll · 텍스트=$($p1Texts -join '|')"

    $fxSub = New-WtMemoPrintFixedDocument -Text $longBody -Title '긴 점검 문서' -HeaderFooter $true -PageNumbers @(2) -PrintDate ([datetime]'2026-12-21')
    $subTexts = @($fxSub.Pages[0].Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] } | ForEach-Object Text)
    $subUri = $fxSub.Uri
    & $fxSub.Cleanup
    $fxNoHf = New-WtMemoPrintFixedDocument -Text $longBody -Title '긴 점검 문서' -HeaderFooter $false -PageNumbers @(1)
    $noHfTexts = @($fxNoHf.Pages[0].Children | Where-Object { $_ -is [System.Windows.Controls.TextBlock] } | ForEach-Object Text)
    & $fxNoHf.Cleanup
    Assert-WtTest 'XPS 부분 쪽 · 머리글/바닥글 끄기: 지정한 쪽만 담되 원래 쪽 번호(2 / N) 유지 · 끄면 머리글/바닥글 없음' (
        $fxSub.Pages.Count -eq 1 -and $fxSub.FixedDoc.Pages.Count -eq 1 -and ($subTexts -contains "2 / $($fxSub.TotalPages)") -and
        $null -eq [System.IO.Packaging.PackageStore]::GetPackage($subUri) -and $noHfTexts.Count -eq 0) "부분=$($subTexts -join '|') / 끔=$($noHfTexts.Count)"

    # ---- 5. 숨김 호스트 WPF 모달 테스트 (가짜 프린터 + 가짜 출력기) ----
    $global:wtPrintCalls = [System.Collections.Generic.List[object]]::new()
    $global:wtPrintClosed = 0
    & $printModule {
        $script:printQueueProvider = {
            @{
                Default = 'HP LaserJet (3층 공용)'
                Queues  = @(
                    @{ Name = 'HP LaserJet (3층 공용)'; IsOffline = $false; Queue = $null },
                    @{ Name = 'Microsoft Print to PDF'; IsOffline = $false; Queue = $null }
                )
                Error   = ''
            }
        }
        $script:printWriter = {
            param($dest, $fixedDoc, $ticket, $jobName, $jobInfo)
            $global:wtPrintCalls.Add(@{
                Dest = $dest; FixedDoc = $fixedDoc; Ticket = $ticket; JobName = $jobName; JobInfo = $jobInfo
                FixedPageCount = $fixedDoc.Pages.Count
            })
        }
        $script:printClose = { param($win) $global:wtPrintClosed++ }
        $script:printNow = { [datetime]'2026-12-21 10:15:00' }
    }

    $hostRoot = [System.Windows.Controls.Border]::new()
    $hostRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary))
    $hostRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $hostParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo print modal test')
    $hostParams.WindowStyle = 0; $hostParams.Width = 920; $hostParams.Height = 760
    $hostSource = [System.Windows.Interop.HwndSource]::new($hostParams)
    $hostSource.RootVisual = $hostRoot

    $payload = @{ Title = 'SRV-01 정기점검 체크리스트'; Body = $longBody; Tags = @('점검', '인프라'); Meta = '수정일 2026-12-21 10:15'; BaseDir = $test.Data; Outline = $false }
    $m = Open-WtMemoPrintModal -Payload $payload
    $m.Window.Content = $null
    $hostRoot.Child = $m.Frame
    $hostRoot.Measure([System.Windows.Size]::new(920, 760)); $hostRoot.Arrange([System.Windows.Rect]::new(0, 0, 920, 760)); $hostRoot.UpdateLayout()
    Wait-PrintIdle

    $initPages = $m.Handle.TotalPages
    $initUri = $m.Handle.Uri
    $settingsScroll = $m.SettingsBody.Parent
    $orientPortraitId = [System.Windows.Automation.AutomationProperties]::GetAutomationId($m.OrientationPortrait)
    $orientLandscapeId = [System.Windows.Automation.AutomationProperties]::GetAutomationId($m.OrientationLandscape)
    Assert-WtTest '인쇄 모달 초기 상태: 제목 · 기본 프린터 · 전체 쪽 문구 · 매수 1 · 주 버튼 [인쇄] · 1쪽 이전 비활성 · 920×760 세로 맞춤' (
        $m.Title.Text -ceq 'WorkTool · 인쇄 — SRV-01 정기점검 체크리스트' -and
        $m.Destination.SelectedItem.Name -ceq 'HP LaserJet (3층 공용)' -and
        ([string]$m.PageModeAll.Content) -ceq "전체 ($($m.Handle.TotalPages)쪽)" -and
        ([string]$m.PageModeCurrent.Content) -ceq '현재 페이지 (1쪽)' -and
        $m.Copies.Text -ceq '1' -and $m.Copies.IsEnabled -and [string]$m.Confirm.Content -ceq '인쇄' -and $m.Confirm.IsEnabled -and
        $m.CurrentPage -eq 1 -and $initPages -ge 2 -and -not $m.PrevPage.IsEnabled -and [string]$m.PrevPage.ToolTip -ceq '첫 쪽입니다.' -and
        $m.NextPage.IsEnabled -and $m.PageInfo.Text -ceq "1 / $initPages 쪽" -and $m.PaperHost.Child -is [System.Windows.Shapes.Rectangle] -and
        $orientPortraitId -ceq 'MemoPrint-OrientPortrait' -and $orientLandscapeId -ceq 'MemoPrint-OrientLandscape' -and
        $settingsScroll.ExtentHeight -le $settingsScroll.ViewportHeight) "all=$($m.PageModeAll.Content)|ext=$($settingsScroll.ExtentHeight)|vp=$($settingsScroll.ViewportHeight)|ids=$orientPortraitId/$orientLandscapeId"

    # 쪽 이동 (< / >)
    Send-PrintClick $m.NextPage
    $afterNext = "$($m.CurrentPage)|$($m.PageInfo.Text)|$($m.PrevPage.IsEnabled)|$($m.PageModeCurrent.Content)"
    while ($m.CurrentPage -lt $m.Handle.TotalPages) { Send-PrintClick $m.NextPage }
    $atLast = "$($m.NextPage.IsEnabled)|$($m.NextPage.ToolTip)"
    Send-PrintClick $m.PrevPage
    Assert-WtTest '인쇄 모달 쪽 이동: > 다음 쪽 · 마지막 쪽에서 > 비활성 + 툴팁 · < 이전 쪽' (
        $afterNext -ceq "2|2 / $initPages 쪽|True|현재 페이지 (2쪽)" -and $atLast -ceq 'False|마지막 쪽입니다.' -and $m.CurrentPage -eq ($initPages - 1)) "$afterNext / $atLast"

    # 확대/축소 (+ / - / 쪽 맞춤)
    $fitText = $m.ZoomText.Text
    Send-PrintClick $m.ZoomIn
    $afterIn = $m.ZoomPercent
    $inW = $m.PaperHost.Child.Width
    Send-PrintClick $m.ZoomOut
    $afterOut = $m.ZoomPercent
    Send-PrintClick $m.ZoomFit
    Assert-WtTest '인쇄 모달 확대/축소: + 확대 · - 축소 · 쪽 맞춤 복귀' (
        $fitText -match '^\d+%$' -and $afterIn -gt $afterOut -and $inW -gt $m.PaperHost.Child.Width -and $m.FitMode) "$fitText / $afterIn / $afterOut"

    # 옵션 변경 시 즉시 재페이지 분할 & 이전 PackageStore 정리
    $m.OrientationLandscape.IsChecked = $true
    $uriAfterOrient = $m.Handle.Uri
    $orientOldCleaned = $null -eq [System.IO.Packaging.PackageStore]::GetPackage($initUri)
    $m.Paper.SelectedIndex = 1   # Letter
    $m.Margin.SelectedIndex = 1  # 좁게 (12 mm)
    $m.Scale.SelectedIndex = 4   # 125%
    $m.OptMeta.IsChecked = $false
    $m.OptHeaderFooter.IsChecked = $false
    $m.OptShading.IsChecked = $false
    $m.OptRaw.IsChecked = $true
    $uriLatest = $m.Handle.Uri
    $prevCleaned = $null -eq [System.IO.Packaging.PackageStore]::GetPackage($uriAfterOrient)
    Assert-WtTest '인쇄 모달 옵션 토글: 방향 · 용지 · 여백 · 배율 · 옵션 변경 시 즉시 재페이지 분할하고 이전 XPS 패키지 누수 없음' (
        $orientOldCleaned -and $prevCleaned -and $m.Handle.PaperSize.Paper -ceq 'Letter' -and $m.Handle.PaperSize.Orientation -ceq 'landscape' -and
        $null -ne [System.IO.Packaging.PackageStore]::GetPackage($uriLatest) -and $m.Status.Text -like 'Letter 가로*') "$($m.Status.Text)"

    # PDF로 저장 선택 시 매수 비활성 + 툴팁 + ShowOnDisabled + 주 버튼 [PDF로 저장]
    $m.Destination.SelectedIndex = 0   # PDF로 저장
    $pdfState = "$($m.Copies.IsEnabled)|$([System.Windows.Controls.ToolTipService]::GetShowOnDisabled($m.Copies))|$($m.Copies.ToolTip)|$($m.Confirm.Content)|$($m.Confirm.IsEnabled)"
    Assert-WtTest '인쇄 모달 PDF로 저장 선택: 매수 비활성 + 사유 툴팁(ShowOnDisabled) · 주 버튼 [PDF로 저장]' (
        $pdfState -ceq 'False|True|PDF로 저장할 때는 매수를 지정하지 않습니다.|PDF로 저장|True') $pdfState

    # 직접 지정 페이지 범위 오류 & 매수 오류 차단
    $m.Destination.SelectedIndex = 1   # 일반 프린터
    $m.PageMode.SelectedIndex = 2      # 직접 지정
    $m.PageRange.Text = '999'
    $badRangeBlocked = (-not $m.Confirm.IsEnabled) -and ($m.PageRangeError.Visibility -eq 'Visible') -and ($m.PageRangeWrap.Visibility -eq 'Visible')
    $m.PageRange.Text = '1-2'
    $m.Copies.Text = '0'
    $badCopiesBlocked = (-not $m.Confirm.IsEnabled) -and ($m.CopiesError.Visibility -eq 'Visible')
    $m.Copies.Text = '3'
    $validAgain = $m.Confirm.IsEnabled -and $m.PageRangeError.Visibility -eq 'Collapsed' -and $m.CopiesError.Visibility -eq 'Collapsed'
    Assert-WtTest '인쇄 모달 입력 검사: 틀린 페이지 범위 · 매수는 인라인 오류 표시 및 주 버튼 비활성, 고치면 활성' (
        $badRangeBlocked -and $badCopiesBlocked -and $validAgain)

    # 인쇄 실행: 가짜 writer 호출 확인 + 설정 기억(pageRange · copies는 미저장)
    $global:wtPrintCalls.Clear()
    $closedBefore = $global:wtPrintClosed
    Send-PrintClick $m.Confirm
    $call = $global:wtPrintCalls[0]
    $savedPref = Get-WtSetting 'memo.print'
    Complete-WtMemoPrintModal
    $closedUriCleaned = $null -eq [System.IO.Packaging.PackageStore]::GetPackage($uriLatest)
    Assert-WtTest '인쇄 실행: 가짜 출력기에 정확한 쪽 수 · 매수 · 방향 · 용지 · 작업 이름 전달 및 설정 기억(범위/매수 제외)' (
        $global:wtPrintCalls.Count -eq 1 -and $call.FixedPageCount -eq 2 -and ($call.JobInfo.PageNumbers -join ',') -ceq '1,2' -and
        $call.Ticket.CopyCount -eq 3 -and $call.JobInfo.Paper -ceq 'Letter' -and $call.JobInfo.Orientation -ceq 'landscape' -and
        $call.JobName -ceq 'SRV-01 정기점검 체크리스트_20261221' -and $global:wtPrintClosed -eq $closedBefore + 1 -and
        $savedPref.paper -ceq 'Letter' -and $savedPref.orientation -ceq 'landscape' -and $savedPref.margin -ceq 'narrow' -and
        [double]$savedPref.scale -eq 1.25 -and $savedPref.rawMarkdown -eq $true -and
        $null -eq $savedPref.PSObject.Properties['copies'] -and $null -eq $savedPref.PSObject.Properties['pageRange'] -and $closedUriCleaned)

    # 다시 열기: 기억한 설정 복원, 페이지 범위와 매수는 초기화(전체 · 1)
    $m2 = Open-WtMemoPrintModal -Payload $payload
    $reopenOk = $m2.OrientationValue -ceq 'landscape' -and [string]$m2.Paper.SelectedItem.Tag -ceq 'Letter' -and
        [string]$m2.Margin.SelectedItem.Tag -ceq 'narrow' -and $m2.OptRaw.IsChecked -eq $true -and
        $m2.PageMode.SelectedIndex -eq 0 -and $m2.Copies.Text -ceq '1'
    Complete-WtMemoPrintModal
    Assert-WtTest '인쇄 모달 다시 열기: 마지막 설정(방향 · 용지 · 여백 · 배율 · 옵션)을 복원하고 페이지 범위 · 매수는 초기화' $reopenOk

    # PDF로 저장 실행 시 CopyCount = 1 강제 확인 + 현재 페이지 모드
    $global:wtPrintCalls.Clear()
    $mPdf = Open-WtMemoPrintModal -Payload $payload
    $mPdf.Destination.SelectedIndex = 0   # PDF로 저장
    Send-PrintClick $mPdf.NextPage        # 2쪽으로 이동
    $mPdf.PageMode.SelectedIndex = 1      # 현재 페이지 (2쪽)
    Send-PrintClick $mPdf.Confirm
    $pdfCall = $global:wtPrintCalls[0]
    Complete-WtMemoPrintModal
    Assert-WtTest 'PDF로 저장 · 현재 페이지 모드: CopyCount=1 · Microsoft Print to PDF · 현재 쪽(2쪽)만 출력' (
        $global:wtPrintCalls.Count -eq 1 -and $pdfCall.Dest.IsPdf -and $pdfCall.Dest.QueueName -ceq 'Microsoft Print to PDF' -and
        $pdfCall.Ticket.CopyCount -eq 1 -and $pdfCall.FixedPageCount -eq 1 -and ($pdfCall.JobInfo.PageNumbers -join ',') -ceq '2')

    # PDF 저장 대화상자 취소(PrintingCanceledException) 시 창을 유지하고 안내 문구 표시
    & $printModule {
        $script:printWriter = {
            param($dest, $fixedDoc, $ticket, $jobName, $jobInfo)
            throw [System.Printing.PrintingCanceledException]::new()
        }
    }
    $closedBeforeCancel = $global:wtPrintClosed
    $mCancel = Open-WtMemoPrintModal -Payload $payload
    Send-PrintClick $mCancel.Confirm
    $cancelOk = (-not $mCancel.Confirmed) -and $mCancel.LastResult.Canceled -and ($mCancel.Status.Text -ceq '인쇄를 취소했습니다.') -and ($global:wtPrintClosed -eq $closedBeforeCancel)
    $cancelDetail = "Conf=$($mCancel.Confirmed)|Canc=$($mCancel.LastResult.Canceled)|Err=$($mCancel.LastResult.Error)|Stat=$($mCancel.Status.Text)|Closed=$($global:wtPrintClosed - $closedBeforeCancel)"
    Complete-WtMemoPrintModal
    Assert-WtTest '인쇄 취소 예외(PrintingCanceledException): 모달 유지 · 상태 문구 안내' $cancelOk $cancelDetail

    # 시스템 인쇄 대화상자 링크 · 키보드(PageDown/PageUp · Esc)
    $global:wtSysDlgCalls = 0
    & $printModule {
        $script:printSystemDialog = {
            param($pl, $opts, $total)
            $global:wtSysDlgCalls++
            @{ Success = $true; Canceled = $false; Error = ''; SystemDialog = $true }
        }
    }
    $mSys = Open-WtMemoPrintModal -Payload $payload
    $mSys.Window.Content = $null; $hostRoot.Child = $mSys.Frame
    $hostRoot.Measure([System.Windows.Size]::new(920, 760)); $hostRoot.Arrange([System.Windows.Rect]::new(0, 0, 920, 760)); $hostRoot.UpdateLayout()
    $pgDn = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [System.Windows.Input.Key]::PageDown)
    $pgDn.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $mSys.Frame.RaiseEvent($pgDn)
    $afterPgDn = $mSys.CurrentPage
    $pgUp = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [System.Windows.Input.Key]::PageUp)
    $pgUp.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $mSys.Frame.RaiseEvent($pgUp)
    $afterPgUp = $mSys.CurrentPage
    $closedBeforeEsc = $global:wtPrintClosed
    $escKey = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $hostSource, 0, [System.Windows.Input.Key]::Escape)
    $escKey.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $mSys.Frame.RaiseEvent($escKey)
    $escClosedWin = $escKey.Handled -and ($global:wtPrintClosed -eq $closedBeforeEsc + 1)
    Send-PrintClick $mSys.SystemDialog
    $sysOk = $global:wtSysDlgCalls -eq 1 -and $mSys.Confirmed -and ($global:wtPrintClosed -eq $closedBeforeEsc + 2)
    Complete-WtMemoPrintModal
    & $printModule { $script:printSystemDialog = $null }
    Assert-WtTest '인쇄 모달 키보드(PageDown/PageUp · Esc) 및 시스템 인쇄 대화상자 링크 실행' (
        $afterPgDn -eq 2 -and $afterPgUp -eq 1 -and $escClosedWin -and $sysOk) "dn=$afterPgDn|up=$afterPgUp|esc=$escClosedWin|sys=$sysOk"

    # 사용 불가 대상(PDF 미설치) 시 주 버튼 비활성 + 사유 툴팁
    & $printModule { $script:printQueueProvider = { @{ Default = ''; Queues = @(); Error = '' } } }
    $mUnavail = Open-WtMemoPrintModal -Payload $payload
    $unavailOk = (-not $mUnavail.Confirm.IsEnabled) -and ([string]$mUnavail.Confirm.ToolTip -like '*Microsoft Print to PDF*')
    Complete-WtMemoPrintModal
    Assert-WtTest '인쇄 모달 사용 불가 대상: Microsoft Print to PDF 미설치 시 주 버튼 비활성 + 사유 툴팁' $unavailOk

    # ---- 6. 메모 통합: ⋯ 메뉴 · 목록 우클릭 · Ctrl+P (메모 탭 · 메모 모달 · 빠른 메모 창) ----
    $global:wtOpenedPrintPayloads = [System.Collections.Generic.List[object]]::new()
    & $printModule {
        $script:printShow = {
            param($win)
            if ($script:printModal) {
                $global:wtOpenedPrintPayloads.Add(@{ Title = $script:printModal.Payload.Title; Body = $script:printModal.Payload.Body })
            }
        }
        $script:printQueueProvider = {
            @{ Default = 'HP LaserJet (3층 공용)'; Queues = @(@{ Name = 'HP LaserJet (3층 공용)'; IsOffline = $false; Queue = $null }, @{ Name = 'Microsoft Print to PDF'; IsOffline = $false; Queue = $null }); Error = '' }
        }
    }

    $memo1 = New-WtMemo
    [void](Set-WtMemoContent $memo1 '인쇄 통합 테스트 메모' "본문 #인쇄테스트`r`n- [ ] 확인 항목")
    Save-WtMemoItems @($memo1)
    Wait-WtTestWrites

    # 메모 탭 화면
    $viewRoot = [System.Windows.Controls.Border]::new(); $viewRoot.Width = 1280; $viewRoot.Height = 720
    $viewParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo print view test'); $viewParams.WindowStyle = 0; $viewParams.Width = 1280; $viewParams.Height = 720
    $viewSource = [System.Windows.Interop.HwndSource]::new($viewParams); $viewSource.RootVisual = $viewRoot
    $addon = Get-WtAddon -Id 'memo'
    $view = New-WtTestView 'memo'
    $viewRoot.Child = $view
    $viewRoot.Measure([System.Windows.Size]::new(1280, 720)); $viewRoot.Arrange([System.Windows.Rect]::new(0, 0, 1280, 720))
    [void](& $addon.Refresh $view)
    $viewRoot.UpdateLayout()

    & $memoModule { param($id) [void](Open-WtMemo $id) } $memo1.id
    $moreMenu = & $memoModule {
        $p = Get-WtMemoActivePane
        Set-WtMemoActionItems $p.More.ContextMenu $p.Current.Id $p
        $p.More.ContextMenu
    }
    $printMenuItem = @($moreMenu.Items | Where-Object { $_ -is [System.Windows.Controls.MenuItem] -and $_.Header -ceq '인쇄…' })[0]
    $global:wtOpenedPrintPayloads.Clear()
    $printMenuItem.RaiseEvent([System.Windows.RoutedEventArgs]::new([System.Windows.Controls.MenuItem]::ClickEvent))
    $menuOpened = $global:wtOpenedPrintPayloads.Count -eq 1 -and $global:wtOpenedPrintPayloads[0].Title -ceq '인쇄 통합 테스트 메모'
    Assert-WtTest '메모 ⋯ 메뉴: 인쇄…(E749 · Ctrl+P) 항목이 있고 누르면 인쇄 모달이 열린다' (
        $null -ne $printMenuItem -and $printMenuItem.InputGestureText -ceq 'Ctrl+P' -and
        ('{0:X4}' -f [int][char]$printMenuItem.Icon.Text) -ceq 'E749' -and $menuOpened)

    # 메모 탭 Ctrl+P (열린 메모 있을 때 열리고, 열린 메모 없으면 무시)
    $global:wtOpenedPrintPayloads.Clear()
    $tabHandled = & $memoModule { Invoke-WtMemoKey ([System.Windows.Input.Key]::P) ([System.Windows.Input.ModifierKeys]::Control) }
    $tabOpened = $global:wtOpenedPrintPayloads.Count -eq 1 -and $global:wtOpenedPrintPayloads[0].Title -ceq '인쇄 통합 테스트 메모'
    $global:wtOpenedPrintPayloads.Clear()
    $emptyHandled = & $memoModule {
        $p = Get-WtMemoActivePane
        $savedCur = $p.Current
        $p.Current = $null
        try { Invoke-WtMemoKey ([System.Windows.Input.Key]::P) ([System.Windows.Input.ModifierKeys]::Control) }
        finally { $p.Current = $savedCur }
    }
    Assert-WtTest '메모 탭 Ctrl+P: 현재 열린 메모의 인쇄 모달을 열고, 열린 메모가 없으면 무시' (
        $tabHandled -eq $true -and $tabOpened -and $emptyHandled -eq $false -and $global:wtOpenedPrintPayloads.Count -eq 0)

    # 메모 모달 Ctrl+P
    & $memoModule {
        $script:testMods = [System.Windows.Input.ModifierKeys]::Control
        function script:Get-WtMemoModifiers { $script:testMods }
        $script:memoModalShow = { param($w) }
        $script:memoModalClose = { param($w) }
    }
    $modalRoot = [System.Windows.Controls.Border]::new()
    $modalRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $modalRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $modalParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo modal print key test'); $modalParams.WindowStyle = 0; $modalParams.Width = 760; $modalParams.Height = 600
    $modalSource = [System.Windows.Interop.HwndSource]::new($modalParams); $modalSource.RootVisual = $modalRoot
    $mmState = & $memoModule { param($id) Open-WtMemoModal $id $false } $memo1.id
    $mmState.Window.Content = $null; $modalRoot.Child = $mmState.Frame
    $global:wtOpenedPrintPayloads.Clear()
    $mKeyArgs = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $modalSource, 0, [System.Windows.Input.Key]::P)
    $mKeyArgs.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $mmState.Frame.RaiseEvent($mKeyArgs)
    & $memoModule { [void](Close-WtMemoModal); [void](Complete-WtMemoModal) }
    Assert-WtTest '메모 모달 Ctrl+P: 일정에서 연 메모 창에서도 인쇄 모달을 연다' (
        $mKeyArgs.Handled -and $global:wtOpenedPrintPayloads.Count -eq 1 -and $global:wtOpenedPrintPayloads[0].Title -ceq '인쇄 통합 테스트 메모')

    # 빠른 메모 창 Ctrl+P (저장 전 새 글도 인쇄 가능)
    & $memoModule {
        $script:captureShow = { param($w) }
        $script:captureClose = { param($w) }
        $script:captureArea = { [System.Windows.Rect]::new(0, 0, 1920, 1040) }
    }
    $quickRoot = [System.Windows.Controls.Border]::new()
    $quickRoot.Resources.MergedDictionaries.Add((New-WtThemeDictionary)); $quickRoot.Resources.MergedDictionaries.Add((Get-WtStyleDictionary))
    $quickParams = [System.Windows.Interop.HwndSourceParameters]::new('Memo quick print key test'); $quickParams.WindowStyle = 0; $quickParams.Width = 560; $quickParams.Height = 320
    $quickSource = [System.Windows.Interop.HwndSource]::new($quickParams); $quickSource.RootVisual = $quickRoot
    $cap = Get-WtQuickCapture
    [void](& $cap.QuickCapture.Open); Wait-PrintIdle
    $qState = & $memoModule { $script:capture }
    $qState.Window.Content = $null; $quickRoot.Child = $qState.Frame
    $qState.Current.Box.Text = "빠른 인쇄 첫 줄`r`n둘째 줄 내용"
    $global:wtOpenedPrintPayloads.Clear()
    $qKeyArgs = [System.Windows.Input.KeyEventArgs]::new([System.Windows.Input.Keyboard]::PrimaryDevice, $quickSource, 0, [System.Windows.Input.Key]::P)
    $qKeyArgs.RoutedEvent = [System.Windows.Input.Keyboard]::PreviewKeyDownEvent
    $qState.Current.Box.RaiseEvent($qKeyArgs)
    & $memoModule { [void](Close-WtMemoCapture -Force) }
    Assert-WtTest '빠른 메모 창 Ctrl+P: 현재 탭 글로 인쇄 모달을 연다' (
        $qKeyArgs.Handled -and $global:wtOpenedPrintPayloads.Count -eq 1 -and $global:wtOpenedPrintPayloads[0].Title -ceq '빠른 인쇄 첫 줄' -and $global:wtOpenedPrintPayloads[0].Body -like '*둘째 줄 내용*')

    # 도움말 단축키 등록 확인
    $printShortcuts = @($addon.Shortcuts | Where-Object { $_[0] -ceq 'Ctrl + P' } | ForEach-Object { $_[2] })
    Assert-WtTest '메모 인쇄 단축키 도움말: 탭 · 창 / 빠른 메모 / 메모 창 세 곳에 Ctrl + P 등록' (
        ($printShortcuts -contains '탭 · 창') -and ($printShortcuts -contains '빠른 메모') -and ($printShortcuts -contains '메모 창 (일정에서 연 메모)')) ($printShortcuts -join ', ')
} finally {
    Complete-WtMemoPrintModal
    & $memoModule {
        if ($script:memoModal) { $script:memoModal.Timer.Stop(); $script:memoModal = $null }
        if ($script:capture) { $script:capture.Timer.Stop(); $script:capture.NoteTimer.Stop(); $script:capture.UndoTimer.Stop(); $script:capture = $null }
        foreach ($timer in $script:saveTimer, $script:undoTimer, $script:indexTimer, $script:linkTimer, $script:searchTimer) { if ($timer) { $timer.Stop() } }
    }
    if ($quickSource) { $quickSource.RootVisual = $null; $quickSource.Dispose() }
    if ($modalSource) { $modalSource.RootVisual = $null; $modalSource.Dispose() }
    if ($viewSource) { $viewSource.RootVisual = $null; $viewSource.Dispose() }
    if ($hostSource) { $hostSource.RootVisual = $null; $hostSource.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
