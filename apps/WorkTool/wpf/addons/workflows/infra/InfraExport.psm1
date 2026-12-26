# 순수 .NET OpenXML(.xlsx) 통합 문서 내보내기.
# Office COM과 Python을 전혀 쓰지 않는다(System.IO.Compression.ZipArchive + XML 문자열).
# 파일 쓰기는 호출 측에서 core/Storage.psm1의 Start-WtOutputFile로 처리한다.

$ErrorActionPreference = 'Stop'

$script:exportZipTime = [DateTimeOffset]::new(1980, 1, 1, 0, 0, 0, [TimeSpan]::Zero)
$script:xmlBad = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uD800-\uDFFF\uFFFE\uFFFF]')
$script:xmlBadControl = [regex]::new('[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFE\uFFFF]')
$script:xmlBadPair = [regex]::new('[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]')

function ConvertTo-WtInfraXmlText([string]$Text) {
    if ($null -eq $Text) { return '' }
    if ($script:xmlBad.IsMatch($Text)) {
        $Text = $script:xmlBadPair.Replace($script:xmlBadControl.Replace($Text, ''), [string][char]0xFFFD)
    }
    [Security.SecurityElement]::Escape($Text)
}

function Get-WtInfraColLetter([int]$ColIndex) {
    $n = $ColIndex
    $letters = ''
    while ($n -gt 0) {
        $rem = ($n - 1) % 26
        $letters = [char](65 + $rem) + $letters
        $n = [int][Math]::Floor(($n - 1) / 26)
    }
    $letters
}

function Get-WtInfraSafeSheetName([string]$RawName, [Collections.Generic.HashSet[string]]$UsedNames) {
    $clean = ([regex]::Replace(([string]$RawName).Trim(), '[\\/?*\[\]:]', '_')).Trim("'")
    if (-not $clean) { $clean = 'Sheet' }
    if ($clean.Length -gt 31) { $clean = $clean.Substring(0, 31) }
    $cand = $clean
    $idx = 2
    while (-not $UsedNames.Add($cand)) {
        $suf = " ($idx)"
        $maxBase = 31 - $suf.Length
        $base = if ($clean.Length -gt $maxBase) { $clean.Substring(0, $maxBase) } else { $clean }
        $cand = "$base$suf"
        $idx++
    }
    $cand
}

# ---- 기본 운영현황 엑셀 컬럼 매핑 프로필 (사용자 정의 헤더/순서 지원)
function Get-WtInfraExportDefaultProfile {
    $mk = {
        param([string]$k, [string]$h, [double]$w, [bool]$num = $false, [bool]$mono = $false)
        [pscustomobject][ordered]@{ Key = $k; Header = $h; Width = $w; Num = $num; Mono = $mono; Enabled = $true }
    }
    [pscustomobject][ordered]@{
        HwColumns = @(
            (& $mk 'name' '장비명' 18 $false $false)
            (& $mk 'status' '상태' 10 $false $false)
            (& $mk 'category' '분류' 14 $false $false)
            (& $mk 'model' '모델' 28 $false $false)
            (& $mk 'location' '위치' 14 $false $false)
            (& $mk 'rack' '랙' 12 $false $false)
            (& $mk 'uStart' 'U 시작' 8 $true $false)
            (& $mk 'sizeU' '크기(U)' 8 $true $false)
            (& $mk 'mountSide' '실장 위치' 11 $false $false)
            (& $mk 'owner' '관리 주체' 12 $false $false)
            (& $mk 'company' '계열사' 12 $false $false)
            (& $mk 'business' '업무' 14 $false $false)
            (& $mk 'mgmtIp' '관리 IP' 15 $false $true)
            (& $mk 'serial' '시리얼' 18 $false $true)
            (& $mk 'assetNo' '자산번호' 14 $false $true)
            (& $mk 'cpu' 'CPU' 24 $false $false)
            (& $mk 'ramGB' 'RAM(GB)' 10 $true $false)
            (& $mk 'gpu' 'GPU' 20 $false $false)
            (& $mk 'disks' '디스크' 16 $false $false)
            (& $mk 'raids' 'RAID' 22 $false $false)
            (& $mk 'psu' 'PSU' 18 $false $false)
            (& $mk 'effectiveW' '적용 전력(W)' 12 $true $false)
            (& $mk 'introducedDate' '도입일' 12 $false $false)
            (& $mk 'warrantyEnd' '워런티 만료' 12 $false $false)
            (& $mk 'maintainer' '유지보수 업체' 14 $false $false)
            (& $mk 'maEnd' 'MA 만료' 12 $false $false)
            (& $mk 'eosl' 'EoSL' 12 $false $false)
            (& $mk 'note' '비고' 24 $false $false)
        )
        OsColumns = @(
            (& $mk 'hostname' '호스트명' 18 $false $true)
            (& $mk 'hostType' '유형' 12 $false $false)
            (& $mk 'status' '상태' 10 $false $false)
            (& $mk 'hwName' '물리 HW' 16 $false $false)
            (& $mk 'osName' 'OS' 24 $false $false)
            (& $mk 'arch' '아키텍처' 10 $false $false)
            (& $mk 'kernel' '커널 / 빌드' 24 $false $true)
            (& $mk 'platform' '플랫폼' 16 $false $false)
            (& $mk 'cluster' '클러스터' 16 $false $false)
            (& $mk 'hostOs' '하이퍼바이저' 16 $false $false)
            (& $mk 'vcpu' 'vCPU' 8 $true $false)
            (& $mk 'vramGB' 'vRAM(GB)' 10 $true $false)
            (& $mk 'vdiskGB' 'vDisk(GB)' 10 $true $false)
            (& $mk 'datastore' '데이터스토어' 16 $false $false)
            (& $mk 'primaryIp' '대표 IP' 15 $false $true)
            (& $mk 'allIps' '전체 IP' 24 $false $true)
            (& $mk 'mounts' '마운트 요약' 26 $false $false)
            (& $mk 'swList' '설치 SW' 28 $false $false)
            (& $mk 'owner' '관리 주체' 12 $false $false)
            (& $mk 'company' '계열사' 12 $false $false)
            (& $mk 'business' '업무' 14 $false $false)
            (& $mk 'role' '역할' 16 $false $false)
            (& $mk 'eosl' 'EoSL' 12 $false $false)
            (& $mk 'note' '비고' 24 $false $false)
        )
    }
}

# ---- OpenXML 스타일 팔레트 (infra-kit xlkit.py P 기준)
# Style index map (cellXfs):
#  0: 기본 본문 (맑은 고딕 9pt, #1E2A36)
#  1: 표 머리글 (맑은 고딕 9pt Bold 흰색, 남색 #1F3A5F 바탕, 가운데)
#  2: 본문 테두리 좌측 (맑은 고딕 9pt, 얇은 테두리)
#  3: 본문 테두리 우측 숫자 (맑은 고딕 9pt, 우측, 얇은 테두리)
#  4: 본문 테두리 고정폭 (Consolas 9pt, 좌측, 얇은 테두리)
#  5: 케이블 라벨 노란 칸 (Consolas 9pt Bold #1E2A36, #FFF1BF 바탕, 테두리)
#  6: 제목 배너 (맑은 고딕 13pt Bold #1F3A5F)
#  7: 구역 소제목 (맑은 고딕 10pt Bold #1F3A5F, #EEF2F6 바탕)
#  8: 경고 셀 (맑은 고딕 9pt Bold #9B1C17, #F8D3D0 바탕, 테두리)
#  9: 모듈 칸 (맑은 고딕 8.5pt Bold #1E2A36, #E4E9EF 바탕, 테두리)
# 10: 디스크 장착 (맑은 고딕 8.5pt #1E2A36, #C3CCD6 바탕, 가운데, 테두리)
# 11: 디스크 빈칸 (맑은 고딕 8pt #677789, #FFFFFF 바탕, 가운데, 점선 테두리)
# 12: 디스크 스페어 (맑은 고딕 8.5pt Bold #8A5300, #FCF2DE 바탕, 가운데, 테두리)
# 13: RAID 라벨 (맑은 고딕 8.5pt Bold #1E2A36, 상단 굵은 선)
# 14: 용도 서비스 (#2F6DB5 흰 Bold 가운데)
# 15: 용도 관리   (#0B7C7C 흰 Bold 가운데)
# 16: 용도 백업   (#377F3F 흰 Bold 가운데)
# 17: 용도 스토리지 (#BF5B14 흰 Bold 가운데)
# 18: 용도 인터커넥트 (#7A55B3 흰 Bold 가운데)
# 19: 용도 콘솔/기타 (#5E6B78 흰 Bold 가운데)
# 20: 용도 전원   (#C73E3A 흰 Bold 가운데)
# 21: 랙 U 번호   (Consolas 8.5pt #4E5D6C, #F6F8FA 바탕, 가운데, 얇은 테두리)
# 22: 랙 서버     (맑은 고딕 8.5pt Bold #1E2A36, #E8F2FC 바탕, 테두리)
# 23: 랙 GPU      (맑은 고딕 8.5pt Bold #1E2A36, #EDE7F6 바탕, 테두리)
# 24: 랙 스토리지 (맑은 고딕 8.5pt Bold #1E2A36, #FDF1E6 바탕, 테두리)
# 25: 랙 스위치   (맑은 고딕 8.5pt Bold #1E2A36, #E6F4EC 바탕, 테두리)
# 26: 랙 타팀/기타 (맑은 고딕 8.5pt #4E5D6C, #EEF0F3 바탕, 점선 테두리)
# 27: 포트명 소글자 (Consolas 7.5pt #4E5D6C, 가운데)
# 28: 잠금 슬롯   (맑은 고딕 8.5pt #8A5300, #FCF2DE 바탕, 점선 테두리)

function Get-WtInfraUseStyleIndex([string]$Use) {
    switch ($Use) {
        '서비스'     { 14 }
        '관리'       { 15 }
        '백업'       { 16 }
        '스토리지'   { 17 }
        '인터커넥트' { 18 }
        '콘솔'       { 19 }
        '전원'       { 20 }
        default      { 19 }
    }
}

function Get-WtInfraRackCatStyleIndex([string]$Category, [bool]$IsOtherTeam, [bool]$HasWarn) {
    if ($HasWarn) { return 8 }
    if ($IsOtherTeam) { return 26 }
    switch ($Category) {
        'GPU 서버'          { 23 }
        '서버'              { 22 }
        '스토리지'          { 24 }
        '디스크 선반 (DAE)' { 24 }
        '네트워크 스위치'   { 25 }
        'SAN 스위치'        { 24 }
        default             { 26 }
    }
}

function New-WtInfraXlsxStylesXml {
    # fills[0]=none, fills[1]=gray125 필수 (Excel 2016 규칙)
    $fills = @(
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        # 2~9 기본, 10~16 연결 용도, 17~22 랙과 장비 종류
        foreach ($rgb in '1F3A5F','FFF1BF','EEF2F6','F8D3D0','E4E9EF','C3CCD6','FFFFFF','FCF2DE',
                         '2F6DB5','0B7C7C','377F3F','BF5B14','7A55B3','5E6B78','C73E3A',
                         'F6F8FA','E8F2FC','EDE7F6','FDF1E6','E6F4EC','EEF0F3') {
            '<fill><patternFill patternType="solid"><fgColor rgb="FF{0}"/><bgColor indexed="64"/></patternFill></fill>' -f $rgb
        }
    )
    $fonts = @(
        '<font><sz val="9"/><color rgb="FF1E2A36"/><name val="맑은 고딕"/></font>'                       # 0 body
        '<font><b/><sz val="9"/><color rgb="FFFFFFFF"/><name val="맑은 고딕"/></font>'                   # 1 head white
        '<font><sz val="9"/><color rgb="FF1E2A36"/><name val="Consolas"/></font>'                        # 2 mono
        '<font><b/><sz val="9"/><color rgb="FF1E2A36"/><name val="Consolas"/></font>'                    # 3 mono bold
        '<font><b/><sz val="13"/><color rgb="FF1F3A5F"/><name val="맑은 고딕"/></font>'                  # 4 title
        '<font><b/><sz val="10"/><color rgb="FF1F3A5F"/><name val="맑은 고딕"/></font>'                  # 5 section
        '<font><b/><sz val="9"/><color rgb="FF9B1C17"/><name val="맑은 고딕"/></font>'                   # 6 warn
        '<font><b/><sz val="8.5"/><color rgb="FF1E2A36"/><name val="맑은 고딕"/></font>'                 # 7 bold small
        '<font><sz val="8"/><color rgb="FF677789"/><name val="맑은 고딕"/></font>'                       # 8 muted
        '<font><b/><sz val="8.5"/><color rgb="FF8A5300"/><name val="맑은 고딕"/></font>'                 # 9 spare/lock
        '<font><sz val="8.5"/><color rgb="FF4E5D6C"/><name val="Consolas"/></font>'                      # 10 u number
        '<font><sz val="8.5"/><color rgb="FF4E5D6C"/><name val="맑은 고딕"/></font>'                     # 11 other team
        '<font><sz val="7.5"/><color rgb="FF4E5D6C"/><name val="Consolas"/></font>'                      # 12 port sub
    )
    $borders = @(
        '<border><left/><right/><top/><bottom/><diagonal/></border>'  # 0 none
        '<border><left style="thin"><color rgb="FFD5DCE4"/></left><right style="thin"><color rgb="FFD5DCE4"/></right><top style="thin"><color rgb="FFD5DCE4"/></top><bottom style="thin"><color rgb="FFD5DCE4"/></bottom><diagonal/></border>'  # 1 thin grid
        '<border><left style="thin"><color rgb="FF8C99A8"/></left><right style="thin"><color rgb="FF8C99A8"/></right><top style="thin"><color rgb="FF8C99A8"/></top><bottom style="thin"><color rgb="FF8C99A8"/></bottom><diagonal/></border>'  # 2 solid box
        '<border><left style="dashed"><color rgb="FF8C99A8"/></left><right style="dashed"><color rgb="FF8C99A8"/></right><top style="dashed"><color rgb="FF8C99A8"/></top><bottom style="dashed"><color rgb="FF8C99A8"/></bottom><diagonal/></border>'  # 3 dashed
        '<border><left/><right/><top style="medium"><color rgb="FF1E2A36"/></top><bottom/><diagonal/></border>'  # 4 raid top bar
    )
    # 서식 번호는 시트 셀에서 참조한다. 첫 줄은 기본, 다음은 글꼴·채우기·테두리·정렬·줄 바꿈 순서다.
    $formats=@(
        @(1,2,1,'center',1), @(0,0,1,'left',1), @(0,0,1,'right'), @(2,0,1,'left') # 1~4 표
        @(3,3,2,'center'), @(4,0,0,'left'), @(5,4,1,'left'), @(6,5,2,'center',1)  # 5~8 라벨·제목·경고
        @(7,6,2,'left',1), @(7,7,2,'center',1), @(8,8,3,'center')                  # 9~11 모듈·디스크·빈 베이
        @(9,9,2,'center',1), @(7,0,4,'center')                                      # 12~13 예비·RAID
        foreach ($fillId in 10..16) { ,@(1,$fillId,2,'center') }                    # 14~20 연결
        ,@(10,17,1,'center')                                                        # 21 랙 번호
        foreach ($fillId in 18..21) { ,@(7,$fillId,2,'left',1) }                    # 22~25 장비
        @(11,22,3,'left',1), @(12,0,0,'center'), @(9,9,3,'left',1)                   # 26~28 기타·포트·잠금
    )
    $xfs = @(
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>'
        foreach ($format in $formats) {
            $font,$fill,$border,$align,$wrap=$format
            $apply = ' applyFont="1"'
            if ($fill) { $apply += ' applyFill="1"' }
            if ($border) { $apply += ' applyBorder="1"' }
            $line = if ($wrap) { ' wrapText="1"' } else { '' }
            '<xf numFmtId="0" fontId="{0}" fillId="{1}" borderId="{2}" xfId="0"{3} applyAlignment="1"><alignment horizontal="{4}" vertical="center"{5}/></xf>' -f $font,$fill,$border,$apply,$align,$line
        }
    )
    "<styleSheet xmlns=`"http://schemas.openxmlformats.org/spreadsheetml/2006/main`">" +
    "<fonts count=`"$($fonts.Count)`">$($fonts -join '')</fonts>" +
    "<fills count=`"$($fills.Count)`">$($fills -join '')</fills>" +
    "<borders count=`"$($borders.Count)`">$($borders -join '')</borders>" +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    "<cellXfs count=`"$($xfs.Count)`">$($xfs -join '')</cellXfs>" +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
}

# ---- 시트 빌더 (겹침 없는 병합 · 행 정렬 보장)
function New-WtInfraSheetBuilder([string]$Name) {
    [pscustomobject][ordered]@{
        Name = $Name
        Rows = @{}               # rowNum(1-based) -> @{ Height = 0; Cells = @{ colNum -> @{ Value; Style; IsNum } } }
        ColWidths = @{}          # colNum(1-based) -> double
        Merges = [Collections.Generic.List[string]]::new()
        MergedCells = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        FreezeRow = 0
        AutoFilterRef = ''
    }
}

function Set-WtInfraSheetCell($Sheet, [int]$Row, [int]$Col, $Value, [int]$Style = 0, [switch]$Num) {
    if ($Row -lt 1 -or $Col -lt 1) { return }
    if (-not $Sheet.Rows.ContainsKey($Row)) {
        $Sheet.Rows[$Row] = @{ Height = 0.0; Cells = @{} }
    }
    $Sheet.Rows[$Row].Cells[$Col] = @{ Value = $Value; Style = $Style; IsNum = [bool]$Num }
}

function Set-WtInfraSheetRowHeight($Sheet, [int]$Row, [double]$HeightPt) {
    if (-not $Sheet.Rows.ContainsKey($Row)) { $Sheet.Rows[$Row] = @{ Height = $HeightPt; Cells = @{} } }
    else { $Sheet.Rows[$Row].Height = $HeightPt }
}

function Add-WtInfraSheetMerge($Sheet, [int]$R1, [int]$C1, [int]$R2, [int]$C2) {
    if ($R2 -lt $R1 -or $C2 -lt $C1) { return $false }
    if ($R1 -eq $R2 -and $C1 -eq $C2) { return $true }
    for ($rr = $R1; $rr -le $R2; $rr++) {
        for ($cc = $C1; $cc -le $C2; $cc++) {
            if ($Sheet.MergedCells.Contains("${rr}:${cc}")) { return $false }
        }
    }
    for ($rr = $R1; $rr -le $R2; $rr++) {
        for ($cc = $C1; $cc -le $C2; $cc++) {
            [void]$Sheet.MergedCells.Add("${rr}:${cc}")
        }
    }
    $ref = "$(Get-WtInfraColLetter $C1)$R1`:$(Get-WtInfraColLetter $C2)$R2"
    $Sheet.Merges.Add($ref)
    $true
}

function ConvertTo-WtInfraSheetXml($Sheet) {
    $sb = [Text.StringBuilder]::new(4096)
    [void]$sb.Append('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">')
    [void]$sb.Append('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>')
    [void]$sb.Append('<sheetViews><sheetView workbookViewId="0">')
    if ($Sheet.FreezeRow -gt 0) {
        $topCell = "A$($Sheet.FreezeRow + 1)"
        [void]$sb.Append("<pane ySplit=`"$($Sheet.FreezeRow)`" topLeftCell=`"$topCell`" activePane=`"bottomLeft`" state=`"frozen`"/>")
    }
    [void]$sb.Append('</sheetView></sheetViews>')
    [void]$sb.Append('<sheetFormatPr defaultRowHeight="18"/>')

    if ($Sheet.ColWidths.Count -gt 0) {
        [void]$sb.Append('<cols>')
        foreach ($ck in ($Sheet.ColWidths.Keys | Sort-Object)) {
            $wVal = [Math]::Round([double]$Sheet.ColWidths[$ck], 2).ToString([Globalization.CultureInfo]::InvariantCulture)
            [void]$sb.Append("<col min=`"$ck`" max=`"$ck`" width=`"$wVal`" customWidth=`"1`"/>")
        }
        [void]$sb.Append('</cols>')
    }

    [void]$sb.Append('<sheetData>')
    foreach ($rk in ($Sheet.Rows.Keys | Sort-Object)) {
        $rowInfo = $Sheet.Rows[$rk]
        $htAttr = if ($rowInfo.Height -gt 0) { " ht=`"$($rowInfo.Height.ToString([Globalization.CultureInfo]::InvariantCulture))`" customHeight=`"1`"" } else { '' }
        [void]$sb.Append("<row r=`"$rk`"$htAttr>")
        foreach ($ck in ($rowInfo.Cells.Keys | Sort-Object)) {
            $cell = $rowInfo.Cells[$ck]
            $addr = "$(Get-WtInfraColLetter $ck)$rk"
            $stAttr = if ($cell.Style -gt 0) { " s=`"$($cell.Style)`"" } else { '' }
            $val = $cell.Value
            if ($cell.IsNum -and $null -ne $val -and [string]$val -ne '') {
                $numVal = 0.0
                if ([double]::TryParse(([string]$val), [Globalization.NumberStyles]::Any, [Globalization.CultureInfo]::InvariantCulture, [ref]$numVal)) {
                    [void]$sb.Append("<c r=`"$addr`"$stAttr><v>$($numVal.ToString([Globalization.CultureInfo]::InvariantCulture))</v></c>")
                    continue
                }
            }
            $txt = ConvertTo-WtInfraXmlText ([string]$val)
            if ($txt.Length -eq 0) {
                [void]$sb.Append("<c r=`"$addr`"$stAttr/>")
            } else {
                [void]$sb.Append("<c r=`"$addr`"$stAttr t=`"inlineStr`"><is><t xml:space=`"preserve`">$txt</t></is></c>")
            }
        }
        [void]$sb.Append('</row>')
    }
    [void]$sb.Append('</sheetData>')

    if ($Sheet.AutoFilterRef) {
        [void]$sb.Append("<autoFilter ref=`"$($Sheet.AutoFilterRef)`"/>")
    }
    if ($Sheet.Merges.Count -gt 0) {
        [void]$sb.Append("<mergeCells count=`"$($Sheet.Merges.Count)`">")
        foreach ($m in $Sheet.Merges) { [void]$sb.Append("<mergeCell ref=`"$m`"/>") }
        [void]$sb.Append('</mergeCells>')
    }
    [void]$sb.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/>')
    [void]$sb.Append('<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>')
    [void]$sb.Append('</worksheet>')
    $sb.ToString()
}

# ---- 각 시트 생성 함수
function Get-WtInfraHwFieldValue($Context, $Hw, [string]$Key) {
    $mid = [string](Get-WtField $Hw 'modelId')
    $model = if ($mid -and $Context.Catalog.ModelsById.ContainsKey($mid)) { $Context.Catalog.ModelsById[$mid] } else { $null }
    $comp = Get-WtField $Hw 'compute'
    $maint = Get-WtField $Hw 'maintenance'
    $pwrRaw = Get-WtField $Hw 'power'
    switch ($Key) {
        'name'           { [string]$Hw.name }
        'status'         { (Get-WtInfraStatusInfo $Context ([string]$Hw.statusId)).Name }
        'category'       { [string]$Hw.category }
        'model'          { if ($model) { Get-WtInfraModelLabel $model } else { $mid } }
        'location'       { Get-WtInfraLookupName $Context 'locations' ([string]$Hw.locationId) }
        'rack'           { Get-WtInfraLookupName $Context 'racks' ([string]$Hw.rackId) }
        'uStart'         { [int](Get-WtField $Hw 'uStart') }
        'sizeU'          { Get-WtInfraHwSizeU $Context $Hw }
        'mountSide'      { [string]$Hw.mountSide }
        'owner'          { Get-WtInfraLookupName $Context 'owners' ([string]$Hw.ownerId) }
        'company'        { Get-WtInfraLookupName $Context 'companies' ([string]$Hw.companyId) }
        'business'       { Get-WtInfraLookupName $Context 'businesses' ([string]$Hw.businessId) }
        'mgmtIp'         { Format-WtInfraMgmtIps $Hw }
        'serial'         { [string]$Hw.serial }
        'assetNo'        { [string]$Hw.assetNo }
        'cpu'            {
            if ($comp -and $comp.cpuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.cpuPartId)) {
                "$(Get-WtInfraPartLabel $Context.Catalog.PartsById[[string]$comp.cpuPartId]) x $($comp.cpuQty)"
            } else { '' }
        }
        'ramGB'          {
            if ($comp -and $comp.ramPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.ramPartId)) {
                [int](Get-WtField $Context.Catalog.PartsById[[string]$comp.ramPartId] 'capacityGB') * [int]$comp.ramQty
            } else { '' }
        }
        'gpu'            {
            if ($comp -and $comp.gpuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$comp.gpuPartId)) {
                "$(Get-WtInfraPartLabel $Context.Catalog.PartsById[[string]$comp.gpuPartId]) x $($comp.gpuQty)"
            } else { '' }
        }
        'disks'          {
            $bays = @((Get-WtField $Hw 'bays'))
            if (-not $bays.Count) { '' } else { "$(@($bays | Where-Object { [string]$_.partId }).Count) / $($bays.Count)" }
        }
        'raids'          {
            (@((Get-WtField $Hw 'raids') | ForEach-Object { "$($_.name) $($_.level) ($($_.bays))" })) -join '; '
        }
        'psu'            {
            if ($pwrRaw -and [int]$pwrRaw.psuQty -gt 0) {
                $pl = if ($pwrRaw.psuPartId -and $Context.Catalog.PartsById.ContainsKey([string]$pwrRaw.psuPartId)) { [string]$Context.Catalog.PartsById[[string]$pwrRaw.psuPartId].name } else { '' }
                "$pl x$($pwrRaw.psuQty) ($($pwrRaw.redundancy))".Trim()
            } else { '' }
        }
        'effectiveW'     { (Get-WtInfraHwPower $Context $Hw).EffectiveW }
        'introducedDate' { if ($maint) { [string](Get-WtField $maint 'introducedDate') } else { '' } }
        'warrantyEnd'    { if ($maint) { [string](Get-WtField $maint 'warrantyEnd') } else { '' } }
        'maintainer'     { if ($maint) { Get-WtInfraLookupName $Context 'maintainers' ([string](Get-WtField $maint 'maintainerId')) } else { '' } }
        'maEnd'          { if ($maint) { [string](Get-WtField $maint 'maEnd') } else { '' } }
        'eosl'           {
            if ($maint -and [string](Get-WtField $maint 'eoslConfirmed')) { [string]$maint.eoslConfirmed }
            elseif ($model) { [string](Get-WtField $model 'refEoSL') } else { '' }
        }
        'note'           { [string]$Hw.note }
        default          { [string](Get-WtField $Hw $Key) }
    }
}

function Get-WtInfraOsFieldValue($Context, $Os, [string]$Key) {
    $osCatId = [string](Get-WtField $Os 'osCatalogId')
    $osCat = if ($osCatId -and $Context.Catalog.OsById.ContainsKey($osCatId)) { $Context.Catalog.OsById[$osCatId] } else { $null }
    $vs = Get-WtField $Os 'vmSpec'
    $lic = Get-WtField $Os 'license'
    $nets = @((Get-WtField $Os 'networks'))
    switch ($Key) {
        'hostname'  { [string]$Os.hostname }
        'hostType'  { [string]$Os.hostType }
        'status'    { (Get-WtInfraStatusInfo $Context ([string]$Os.statusId)).Name }
        'hwName'    { if ($Os.hwId -and $Context.HwById.ContainsKey([string]$Os.hwId)) { [string]$Context.HwById[[string]$Os.hwId].name } else { '' } }
        'osName'    { if ($osCat) { [string]$osCat.name } else { $osCatId } }
        'arch'      { [string]$Os.arch }
        'kernel'    { [string]$Os.kernel }
        'platform'  { if ($vs) { Get-WtInfraLookupName $Context 'platforms' ([string]$vs.platformId) } else { '' } }
        'cluster'   { if ($vs) { Get-WtInfraLookupName $Context 'clusters' ([string]$vs.clusterId) } else { '' } }
        'hostOs'    { if ($vs -and $vs.hostOsId -and $Context.OsById.ContainsKey([string]$vs.hostOsId)) { [string]$Context.OsById[[string]$vs.hostOsId].hostname } else { '' } }
        'vcpu'      { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vcpu } else { '' } }
        'vramGB'    { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vramGB } else { '' } }
        'vdiskGB'   { if ($vs -and [string]$Os.hostType -ceq 'VM') { [int]$vs.vdiskGB } else { '' } }
        'datastore' { if ($vs) { Get-WtInfraLookupName $Context 'datastores' ([string]$vs.datastoreId) } else { '' } }
        'primaryIp' { if ($nets.Count) { [string]$nets[0].ip } else { '' } }
        'allIps'    { (@($nets | ForEach-Object { "$([string]$_.ip)$(if ($_.prefix) { "/$($_.prefix)" })" })) -join ', ' }
        'mounts'    { (@((Get-WtField $Os 'mounts') | ForEach-Object { "$([string]$_.path)($([string]$_.sizeGB)G)" })) -join ', ' }
        'swList'    {
            (@((Get-WtField $Os 'swList') | ForEach-Object {
                $sid = [string]$_.swId
                if ($sid -and $Context.Catalog.SwById.ContainsKey($sid)) { [string]$Context.Catalog.SwById[$sid].name } else { $sid }
            })) -join ', '
        }
        'owner'     { Get-WtInfraLookupName $Context 'owners' ([string]$Os.ownerId) }
        'company'   { Get-WtInfraLookupName $Context 'companies' ([string]$Os.companyId) }
        'business'  { Get-WtInfraLookupName $Context 'businesses' ([string]$Os.businessId) }
        'role'      { [string]$Os.role }
        'eosl'      {
            if ($lic -and [string](Get-WtField $lic 'eoslConfirmed')) { [string]$lic.eoslConfirmed }
            elseif ($osCat) { [string](Get-WtField $osCat 'refEoSL') } else { '' }
        }
        'note'      { [string]$Os.note }
        default     { [string](Get-WtField $Os $Key) }
    }
}

function Build-WtInfraInventorySheet($Context, [object[]]$Columns, [string]$SheetName, [switch]$Os) {
    $activeCols = @($Columns | Where-Object { $en = Get-WtField $_ 'Enabled'; $null -eq $en -or [bool]$en })
    if (-not $activeCols.Count) { $activeCols = @($Columns) }
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 1
    Set-WtInfraSheetRowHeight $sh 1 24
    for ($ci = 0; $ci -lt $activeCols.Count; $ci++) {
        $colDef = $activeCols[$ci]
        $wVal = Get-WtField $colDef 'Width'
        $sh.ColWidths[$ci + 1] = if ($wVal) { [double]$wVal } else { 15.0 }
        Set-WtInfraSheetCell $sh 1 ($ci + 1) ([string](Get-WtField $colDef 'Header')) 1
    }
    $r = 2
    $items = $Os ? $Context.OsItems : $Context.HwItems
    foreach ($item in $items) {
        Set-WtInfraSheetRowHeight $sh $r 20
        for ($ci = 0; $ci -lt $activeCols.Count; $ci++) {
            $colDef = $activeCols[$ci]
            $colKey = [string](Get-WtField $colDef 'Key')
            $val = if ($Os) { Get-WtInfraOsFieldValue $Context $item $colKey } else { Get-WtInfraHwFieldValue $Context $item $colKey }
            $isNum = [bool](Get-WtField $colDef 'Num')
            $isMono = [bool](Get-WtField $colDef 'Mono')
            $st = if ($isNum) { 3 } elseif ($isMono) { 4 } else { 2 }
            if ($Os -and $colKey -ceq 'eosl' -and (Test-WtInfraDateExpired ([string]$val))) { $st = 8 }
            Set-WtInfraSheetCell $sh $r ($ci + 1) $val $st -Num:$isNum
        }
        $r++
    }
    if ($activeCols.Count -gt 0) {
        $sh.AutoFilterRef = "A1:$(Get-WtInfraColLetter $activeCols.Count)$([Math]::Max(1, $r - 1))"
    }
    $sh
}

function Build-WtInfraCableSheet($Context, [string]$SheetName) {
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 1
    Set-WtInfraSheetRowHeight $sh 1 24
    $headers = @(
        @('번호', 7), @('케이블 라벨', 18), @('용도', 12), @('출발 장비', 18), @('출발 랙/U', 14), @('출발 포트', 14),
        @('도착 장비', 18), @('도착 랙/U', 14), @('도착 포트', 14), @('규격', 18), @('비고', 24)
    )
    for ($ci = 0; $ci -lt $headers.Count; $ci++) {
        $sh.ColWidths[$ci + 1] = [double]$headers[$ci][1]
        Set-WtInfraSheetCell $sh 1 ($ci + 1) $headers[$ci][0] 1
    }
    $r = 2; $seq = 1
    foreach ($cb in $Context.CablesItems) {
        Set-WtInfraSheetRowHeight $sh $r 20
        $aHw = if ($cb.aDevId -and $Context.HwById.ContainsKey([string]$cb.aDevId)) { $Context.HwById[[string]$cb.aDevId] } else { $null }
        $bHw = if ($cb.bDevId -and $Context.HwById.ContainsKey([string]$cb.bDevId)) { $Context.HwById[[string]$cb.bDevId] } else { $null }
        $aName = if ($aHw) { [string]$aHw.name } else { [string]$cb.aDevId }
        $bName = if ($bHw) { [string]$bHw.name } else { [string]$cb.bDevId }
        $aLoc = if ($aHw) { "$(Get-WtInfraLookupName $Context 'racks' ([string]$aHw.rackId)) U$($aHw.uStart)" } else { '' }
        $bLoc = if ($bHw) { "$(Get-WtInfraLookupName $Context 'racks' ([string]$bHw.rackId)) U$($bHw.uStart)" } else { '' }
        Set-WtInfraSheetCell $sh $r 1 $seq 3 -Num
        Set-WtInfraSheetCell $sh $r 2 ([string]$cb.label) 5
        Set-WtInfraSheetCell $sh $r 3 ([string]$cb.use) (Get-WtInfraUseStyleIndex ([string]$cb.use))
        Set-WtInfraSheetCell $sh $r 4 $aName 2
        Set-WtInfraSheetCell $sh $r 5 $aLoc 2
        Set-WtInfraSheetCell $sh $r 6 ([string]$cb.aPort) 4
        Set-WtInfraSheetCell $sh $r 7 $bName 2
        Set-WtInfraSheetCell $sh $r 8 $bLoc 2
        Set-WtInfraSheetCell $sh $r 9 ([string]$cb.bPort) 4
        Set-WtInfraSheetCell $sh $r 10 ([string]$cb.media) 2
        Set-WtInfraSheetCell $sh $r 11 ([string]$cb.note) 2
        $r++; $seq++
    }
    $sh.AutoFilterRef = "A1:K$([Math]::Max(1, $r - 1))"
    $sh
}

function Build-WtInfraRackSheet($Context, [string]$RackId, [string]$SheetName) {
    $rl = Get-WtInfraRackLayout $Context $RackId
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.ColWidths[1] = 10; $sh.ColWidths[2] = 6; $sh.ColWidths[3] = 30; $sh.ColWidths[4] = 24; $sh.ColWidths[5] = 10
    $sh.ColWidths[6] = 3; $sh.ColWidths[7] = 8; $sh.ColWidths[8] = 20; $sh.ColWidths[9] = 24; $sh.ColWidths[10] = 10
    $sh.ColWidths[11] = 12; $sh.ColWidths[12] = 12

    Set-WtInfraSheetRowHeight $sh 1 26
    Set-WtInfraSheetCell $sh 1 1 "$($rl.RackName) 실장도 ($($rl.TotalU)U / $($rl.LocationName))" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 5)

    Set-WtInfraSheetRowHeight $sh 2 22
    Set-WtInfraSheetCell $sh 2 1 '0U 좌' 1
    Set-WtInfraSheetCell $sh 2 2 'U' 1
    Set-WtInfraSheetCell $sh 2 3 '전면 실장' 1
    Set-WtInfraSheetCell $sh 2 4 '후면 실장' 1
    Set-WtInfraSheetCell $sh 2 5 '0U 우' 1

    # U 눈금 및 빈 칸 초기화 (행 3 = Top U, 행 3 + totalU - 1 = U1)
    for ($u = $rl.TotalU; $u -ge 1; $u--) {
        $rowIdx = 3 + ($rl.TotalU - $u)
        Set-WtInfraSheetRowHeight $sh $rowIdx 16
        Set-WtInfraSheetCell $sh $rowIdx 2 $u 21 -Num
        Set-WtInfraSheetCell $sh $rowIdx 3 '' 2
        Set-WtInfraSheetCell $sh $rowIdx 4 '' 2
    }

    # 0U 좌/우 PDU 표시
    if ($rl.LeftPdus.Count) {
        $lpText = (@($rl.LeftPdus | ForEach-Object { "$($_.Name) ($($_.Feed))" })) -join "`n"
        Set-WtInfraSheetCell $sh 3 1 $lpText 20
        [void](Add-WtInfraSheetMerge $sh 3 1 (2 + $rl.TotalU) 1)
    }
    if ($rl.RightPdus.Count) {
        $rpText = (@($rl.RightPdus | ForEach-Object { "$($_.Name) ($($_.Feed))" })) -join "`n"
        Set-WtInfraSheetCell $sh 3 5 $rpText 14
        [void](Add-WtInfraSheetMerge $sh 3 5 (2 + $rl.TotalU) 5)
    }

    # 전면 / 후면 장비 배치
    foreach ($sidePair in @(@($rl.FrontDevices, 3), @($rl.RearDevices, 4))) {
        $devArr = $sidePair[0]; $colNo = [int]$sidePair[1]
        foreach ($d in $devArr) {
            if ($d.UStart -lt 1 -or $d.UEnd -gt $rl.TotalU) { continue }
            $topRow = 3 + ($rl.TotalU - $d.UEnd)
            $botRow = 3 + ($rl.TotalU - $d.UStart)
            $stIdx = Get-WtInfraRackCatStyleIndex $d.Category $d.IsOtherTeam ($d.HasOverlap -or $d.OutOfRange)
            $lbl = "$($d.Name) ($($d.SizeU)U)"
            if ($d.IsOtherTeam) { $lbl += " [$($d.OwnerName)]" }
            if ($d.HasOverlap) { $lbl = "[겹침] $lbl" }
            if (Add-WtInfraSheetMerge $sh $topRow $colNo $botRow $colNo) {
                for ($rr = $topRow; $rr -le $botRow; $rr++) { Set-WtInfraSheetCell $sh $rr $colNo $(if ($rr -eq $topRow) { $lbl } else { '' }) $stIdx }
            } else {
                Set-WtInfraSheetCell $sh $topRow $colNo $lbl 8
            }
        }
    }

    # 오른쪽 요약 및 실장 목록 표
    Set-WtInfraSheetCell $sh 2 7 '랙 요약' 7
    [void](Add-WtInfraSheetMerge $sh 2 7 2 12)
    $sumRows = @(
        @('랙 이름', $rl.RackName, '위치', $rl.LocationName)
        @('사용 U', "$($rl.UsedU) / $($rl.TotalU)U ($($rl.UsedPct)%)", '장비 수', "인프라 $($rl.InfraCount) / 타팀 $($rl.OtherCount)")
        @('적용 전력', "$($rl.TotalEffectiveW) W ($($rl.TotalKw) kW)", '0U PDU', "좌 $($rl.LeftPdus.Count) / 우 $($rl.RightPdus.Count)")
    )
    $sr = 3
    foreach ($srow in $sumRows) {
        Set-WtInfraSheetCell $sh $sr 7 $srow[0] 9
        Set-WtInfraSheetCell $sh $sr 8 $srow[1] 2
        [void](Add-WtInfraSheetMerge $sh $sr 8 $sr 9)
        Set-WtInfraSheetCell $sh $sr 10 $srow[2] 9
        Set-WtInfraSheetCell $sh $sr 11 $srow[3] 2
        [void](Add-WtInfraSheetMerge $sh $sr 11 $sr 12)
        $sr++
    }
    if ($rl.Warnings.Count) {
        foreach ($w in $rl.Warnings) {
            Set-WtInfraSheetCell $sh $sr 7 $w 8
            [void](Add-WtInfraSheetMerge $sh $sr 7 $sr 12)
            $sr++
        }
    }
    $sr++
    $devHeaders = @('U', '장비명', '모델', '크기', '관리 주체', '전력(W)')
    for ($hi = 0; $hi -lt $devHeaders.Count; $hi++) { Set-WtInfraSheetCell $sh $sr (7 + $hi) $devHeaders[$hi] 1 }
    $sr++
    foreach ($d in $rl.AllUDevices) {
        Set-WtInfraSheetCell $sh $sr 7 "U$($d.UStart)" 21
        Set-WtInfraSheetCell $sh $sr 8 $d.Name 2
        Set-WtInfraSheetCell $sh $sr 9 $d.ModelLabel 2
        Set-WtInfraSheetCell $sh $sr 10 "$($d.SizeU)U" 3
        Set-WtInfraSheetCell $sh $sr 11 $d.OwnerName 2
        Set-WtInfraSheetCell $sh $sr 12 $d.Power.EffectiveW 3 -Num
        $sr++
    }
    $sh
}

function Build-WtInfraFaceSheet($Context, $Hw, [string]$SheetName) {
    $spec = Get-WtInfraHwLayoutSpec $Context $Hw
    $sh = New-WtInfraSheetBuilder $SheetName
    for ($c = 1; $c -le 12; $c++) { $sh.ColWidths[$c] = 12.0 }
    $sh.ColWidths[1] = 8; $sh.ColWidths[2] = 12; $sh.ColWidths[3] = 14; $sh.ColWidths[4] = 12
    $sh.ColWidths[5] = 18; $sh.ColWidths[6] = 18; $sh.ColWidths[7] = 14; $sh.ColWidths[8] = 18

    $r = 1
    Set-WtInfraSheetRowHeight $sh $r 26
    Set-WtInfraSheetCell $sh $r 1 "$($spec.Name) - $($spec.ModelLabel)" 6
    [void](Add-WtInfraSheetMerge $sh $r 1 $r 10)
    $r++

    $uInfo = if ($spec.SizeU -gt 0) { "$($spec.RackName) U$($spec.UStart) ($($spec.SizeU)U)" } else { "$($spec.RackName) 0U" }
    Set-WtInfraSheetCell $sh $r 1 '위치' 9; Set-WtInfraSheetCell $sh $r 2 "$($spec.LocationName) / $uInfo" 2; [void](Add-WtInfraSheetMerge $sh $r 2 $r 4)
    Set-WtInfraSheetCell $sh $r 5 '관리 IP' 9; Set-WtInfraSheetCell $sh $r 6 (Format-WtInfraMgmtIps $Hw) 4; [void](Add-WtInfraSheetMerge $sh $r 6 $r 7)
    Set-WtInfraSheetCell $sh $r 8 '시리얼' 9; Set-WtInfraSheetCell $sh $r 9 ([string]$Hw.serial) 4; [void](Add-WtInfraSheetMerge $sh $r 9 $r 10)
    $r += 2

    # 전면도 블록
    Set-WtInfraSheetCell $sh $r 1 '전면도 (Front)' 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 10); $r++
    if ($spec.FrontKind -eq 'bays' -and $spec.FrontBays.Count) {
        for ($rowIdx = 0; $rowIdx -lt $spec.FrontBayRows; $rowIdx++) {
            $rowBays = @($spec.FrontBays | Where-Object { $_.Row -eq $rowIdx } | Sort-Object Col)
            Set-WtInfraSheetRowHeight $sh $r 26
            foreach ($b in $rowBays) {
                $cc = $b.Col + 1
                if ($cc -gt 12) { continue }
                $txt = if ($b.Filled) { "B$($b.No)`n$($b.ShortCap)$(if ($b.IsSpare) { ' 스페어' })" } else { "B$($b.No)`n빈" }
                $st = if (-not $b.Filled) { 11 } elseif ($b.IsSpare) { 12 } else { 10 }
                Set-WtInfraSheetCell $sh $r $cc $txt $st
            }
            $r++
            $rowRaids = @($spec.FrontRaidGroups | Where-Object { $_.Row -eq $rowIdx })
            if ($rowRaids.Count) {
                Set-WtInfraSheetRowHeight $sh $r 18
                foreach ($rg in $rowRaids) {
                    $c1 = $rg.StartCol + 1; $c2 = [Math]::Min(12, $rg.EndCol + 1)
                    Set-WtInfraSheetCell $sh $r $c1 $rg.Label 13
                    [void](Add-WtInfraSheetMerge $sh $r $c1 $r $c2)
                }
                $r++
            }
        }
    } elseif ($spec.FrontKind -eq 'switch' -and $spec.FrontSwitch) {
        $ports = @($spec.FrontSwitch.Ports)
        $perRow = 12
        for ($i = 0; $i -lt $ports.Count; $i += $perRow) {
            Set-WtInfraSheetRowHeight $sh $r 20
            Set-WtInfraSheetRowHeight $sh ($r + 1) 14
            for ($k = 0; $k -lt $perRow -and ($i + $k) -lt $ports.Count; $k++) {
                $p = $ports[$i + $k]
                $st = if ($p.Connected) { Get-WtInfraUseStyleIndex $p.Use } else { 11 }
                Set-WtInfraSheetCell $sh $r ($k + 1) $p.DrawNo $st -Num
                Set-WtInfraSheetCell $sh ($r + 1) ($k + 1) $p.Name 27
            }
            $r += 2
        }
    } elseif ($spec.FrontKind -eq 'pdu' -and $spec.FrontOutlets.Count) {
        $perRow = 12
        for ($i = 0; $i -lt $spec.FrontOutlets.Count; $i += $perRow) {
            Set-WtInfraSheetRowHeight $sh $r 20
            for ($k = 0; $k -lt $perRow -and ($i + $k) -lt $spec.FrontOutlets.Count; $k++) {
                $op = $spec.FrontOutlets[$i + $k]
                $st = if ($op.Connected) { Get-WtInfraUseStyleIndex $op.Use } else { 11 }
                Set-WtInfraSheetCell $sh $r ($k + 1) $op.Name $st
            }
            $r++
        }
    } else {
        Set-WtInfraSheetCell $sh $r 1 '전면 구성 정보 없음' 2; [void](Add-WtInfraSheetMerge $sh $r 1 $r 6); $r++
    }
    $r++

    # 후면도 블록
    Set-WtInfraSheetCell $sh $r 1 '후면도 (Rear)' 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 10); $r++
    foreach ($mod in $spec.RearModules) {
        $mStyle = if ($mod.Kind -eq 'locked') { 28 } elseif ($mod.Kind -eq 'empty') { 11 } else { 9 }
        Set-WtInfraSheetRowHeight $sh $r 18
        Set-WtInfraSheetCell $sh $r 1 $mod.Title $mStyle
        [void](Add-WtInfraSheetMerge $sh $r 1 $r 3)
        if ($mod.Ports.Count) {
            $colCursor = 4
            $subRow = $r + 1
            Set-WtInfraSheetRowHeight $sh $subRow 14
            foreach ($p in $mod.Ports) {
                if ($colCursor -gt 12) {
                    $r += 2; $subRow = $r + 1; $colCursor = 4
                    Set-WtInfraSheetRowHeight $sh $r 18; Set-WtInfraSheetRowHeight $sh $subRow 14
                }
                $pStyle = if ($p.Connected) { Get-WtInfraUseStyleIndex $p.Use } else { 11 }
                $pDisp = if ($p.DrawNo -gt 0) { [string]$p.DrawNo } else { '' }
                Set-WtInfraSheetCell $sh $r $colCursor $pDisp $pStyle
                Set-WtInfraSheetCell $sh $subRow $colCursor $p.Name 27
                $colCursor++
            }
            $r += 2
        } else {
            $r++
        }
    }
    $r++

    # 포트 연결 표 (3종 번호 규칙)
    Set-WtInfraSheetCell $sh $r 1 "포트 연결 표 ($($spec.PortRows.Count)건)" 7; [void](Add-WtInfraSheetMerge $sh $r 1 $r 9); $r++
    $pHeads = @('번호', '면', '포트명', '용도', '케이블 라벨', '상대 장비', '상대 포트', '규격', '비고')
    Set-WtInfraSheetRowHeight $sh $r 22
    for ($hi = 0; $hi -lt $pHeads.Count; $hi++) { Set-WtInfraSheetCell $sh $r ($hi + 1) $pHeads[$hi] 1 }
    $r++
    foreach ($pr in $spec.PortRows) {
        Set-WtInfraSheetRowHeight $sh $r 20
        Set-WtInfraSheetCell $sh $r 1 $pr.DrawNo (Get-WtInfraUseStyleIndex $pr.Use) -Num
        Set-WtInfraSheetCell $sh $r 2 $pr.Face 2
        Set-WtInfraSheetCell $sh $r 3 $pr.PortName 4
        Set-WtInfraSheetCell $sh $r 4 $pr.Use 2
        Set-WtInfraSheetCell $sh $r 5 ([string]$pr.Cable.Label) 5
        Set-WtInfraSheetCell $sh $r 6 ([string]$pr.Cable.PeerDevName) 2
        Set-WtInfraSheetCell $sh $r 7 ([string]$pr.Cable.PeerPort) 4
        Set-WtInfraSheetCell $sh $r 8 ([string]$pr.Cable.Media) 2
        Set-WtInfraSheetCell $sh $r 9 ([string]$pr.Cable.Note) 2
        $r++
    }
    $sh
}

function Build-WtInfraFloorSheet($Context, [string]$LocationId, [string]$SheetName) {
    $fm = Get-WtInfraFloorMetrics $Context $LocationId
    $plan = $fm.Plan
    $cols = [Math]::Max(4, [int]$plan.cols)
    $rows = [Math]::Max(4, [int]$plan.rows)
    $sh = New-WtInfraSheetBuilder $SheetName

    $sh.ColWidths[1] = 5.0
    for ($c = 1; $c -le $cols; $c++) { $sh.ColWidths[$c + 1] = 8.5 }
    Set-WtInfraSheetRowHeight $sh 1 26
    $wM = [Math]::Round($cols * 0.6, 1); $hM = [Math]::Round($rows * 0.6, 1)
    Set-WtInfraSheetCell $sh 1 1 "$($fm.LocationName) 상면도 (${cols}x${rows} 타일, ${wM}m x ${hM}m, 60x60cm)" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 ([Math]::Min($cols + 1, 14)))

    # 열 번호 머리글 (Row 2)
    Set-WtInfraSheetRowHeight $sh 2 18
    Set-WtInfraSheetCell $sh 2 1 '' 9
    for ($c = 1; $c -le $cols; $c++) { Set-WtInfraSheetCell $sh 2 ($c + 1) $c 9 -Num }

    # 격자 바탕 + 행 번호 (Row 3..rows+2)
    for ($r = 1; $r -le $rows; $r++) {
        $er = $r + 2
        Set-WtInfraSheetRowHeight $sh $er 26
        Set-WtInfraSheetCell $sh $er 1 $r 9 -Num
        for ($c = 1; $c -le $cols; $c++) { Set-WtInfraSheetCell $sh $er ($c + 1) '' 11 }
    }

    # 랙 / 설비 배치 (통로보다 우선 병합해 겹침 시에도 랙이 유지되게 한다)
    foreach ($it in @((Get-WtField $plan 'items'))) {
        $r1 = 3 + [int]$it.y; $c1 = 2 + [int]$it.x
        $r2 = [Math]::Min($rows + 2, $r1 + [Math]::Max(1, [int]$it.h) - 1)
        $c2 = [Math]::Min($cols + 1, $c1 + [Math]::Max(1, [int]$it.w) - 1)
        $isRack = ([string]$it.kind -ceq 'rack')
        $rm = if ($isRack -and $it.rackId -and $fm.RackMetricsById.ContainsKey([string]$it.rackId)) { $fm.RackMetricsById[[string]$it.rackId] } else { $null }
        $st = if (-not $isRack) { 9 } elseif ($rm -and $rm.Warnings.Count -gt 0) { 8 } else { 22 }
        $txt = if ($rm) { "$($rm.RackName)`n$($rm.UsedU)/$($rm.TotalU)U`n$([Math]::Round($rm.TotalKw, 1))kW" } else { [string]$it.label }
        if (Add-WtInfraSheetMerge $sh $r1 $c1 $r2 $c2) {
            for ($rr = $r1; $rr -le $r2; $rr++) {
                for ($cc = $c1; $cc -le $c2; $cc++) {
                    Set-WtInfraSheetCell $sh $rr $cc $(if ($rr -eq $r1 -and $cc -eq $c1) { $txt } else { '' }) $st
                }
            }
        }
    }

    # 통로 영역
    foreach ($ai in @((Get-WtField $plan 'aisles'))) {
        $r1 = 3 + [int]$ai.y; $c1 = 2 + [int]$ai.x
        $r2 = [Math]::Min($rows + 2, $r1 + [Math]::Max(1, [int]$ai.h) - 1)
        $c2 = [Math]::Min($cols + 1, $c1 + [Math]::Max(1, [int]$ai.w) - 1)
        $st = if ([string]$ai.kind -ceq 'cold') { 22 } else { 28 }
        if (Add-WtInfraSheetMerge $sh $r1 $c1 $r2 $c2) {
            for ($rr = $r1; $rr -le $r2; $rr++) {
                for ($cc = $c1; $cc -le $c2; $cc++) {
                    Set-WtInfraSheetCell $sh $rr $cc $(if ($rr -eq $r1 -and $cc -eq $c1) { [string]$ai.label } else { '' }) $st
                }
            }
        }
    }

    # 아래쪽 랙 집계 요약표
    $sr = $rows + 4
    Set-WtInfraSheetCell $sh $sr 1 '배치 랙 요약' 7
    [void](Add-WtInfraSheetMerge $sh $sr 1 $sr 8)
    $sr++
    $hdrs = @('랙 이름', '좌표(열,행)', '크기(cm)', '방향', '장비(인프라/타팀)', '사용 U', '적용 전력(W)', '전력(kW)')
    for ($hi = 0; $hi -lt $hdrs.Count; $hi++) { Set-WtInfraSheetCell $sh $sr ($hi + 1) $hdrs[$hi] 1 }
    $sr++
    foreach ($it in @((Get-WtField $plan 'items') | Where-Object { [string]$_.kind -ceq 'rack' })) {
        $rm = if ($it.rackId -and $fm.RackMetricsById.ContainsKey([string]$it.rackId)) { $fm.RackMetricsById[[string]$it.rackId] } else { $null }
        Set-WtInfraSheetCell $sh $sr 1 $(if ($rm) { $rm.RackName } else { [string]$it.label }) 2
        Set-WtInfraSheetCell $sh $sr 2 "$($it.x + 1), $($it.y + 1)" 4
        Set-WtInfraSheetCell $sh $sr 3 "$([int]$it.w * 60)x$([int]$it.h * 60)" 4
        Set-WtInfraSheetCell $sh $sr 4 ([string]$it.facing) 3
        Set-WtInfraSheetCell $sh $sr 5 $(if ($rm) { "$($rm.InfraCount) / $($rm.OtherCount)" } else { '-' }) 3
        Set-WtInfraSheetCell $sh $sr 6 $(if ($rm) { "$($rm.UsedU)/$($rm.TotalU)U" } else { '-' }) 3
        Set-WtInfraSheetCell $sh $sr 7 $(if ($rm) { $rm.TotalEffectiveW } else { 0 }) 3 -Num
        Set-WtInfraSheetCell $sh $sr 8 $(if ($rm) { $rm.TotalKw } else { 0 }) 3 -Num
        $sr++
    }
    $sh
}

function Build-WtInfraVmSheet($Context, [string]$SheetName) {
    $topo = Get-WtInfraVmTopology $Context
    $sh = New-WtInfraSheetBuilder $SheetName
    $sh.FreezeRow = 2
    $widths = @(16, 16, 16, 15, 16, 18, 15, 22, 8, 10, 10, 16, 12, 12)
    for ($i = 0; $i -lt $widths.Count; $i++) { $sh.ColWidths[$i + 1] = $widths[$i] }

    Set-WtInfraSheetRowHeight $sh 1 26
    Set-WtInfraSheetCell $sh 1 1 "VM 구성도 (클러스터 $($topo.ClusterCount) / 호스트 $($topo.HostCount) / VM $($topo.VmCount))" 6
    [void](Add-WtInfraSheetMerge $sh 1 1 1 $widths.Count)

    Set-WtInfraSheetRowHeight $sh 2 22
    $hdrs = @('플랫폼', '클러스터', '호스트', '호스트 IP', '물리 HW', 'VM 호스트명', 'VM IP', 'OS', 'vCPU', 'vRAM(GB)', 'vDisk(GB)', '데이터스토어', '상태', 'EoSL')
    for ($hi = 0; $hi -lt $hdrs.Count; $hi++) { Set-WtInfraSheetCell $sh 2 ($hi + 1) $hdrs[$hi] 1 }

    $r = 3
    foreach ($cl in $topo.Clusters) {
        foreach ($h in $cl.Hosts) {
            if ($h.Vms.Count -eq 0) {
                Set-WtInfraSheetRowHeight $sh $r 20
                Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
                Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
                Set-WtInfraSheetCell $sh $r 3 $h.Hostname 4
                Set-WtInfraSheetCell $sh $r 4 $h.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 5 "$($h.HwName)$(if ($h.RackName) { " ($($h.RackName))" })" 2
                Set-WtInfraSheetCell $sh $r 6 '(소속 VM 없음)' 2
                $r++; continue
            }
            foreach ($vm in $h.Vms) {
                Set-WtInfraSheetRowHeight $sh $r 20
                Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
                Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
                Set-WtInfraSheetCell $sh $r 3 $h.Hostname 4
                Set-WtInfraSheetCell $sh $r 4 $h.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 5 "$($h.HwName)$(if ($h.RackName) { " ($($h.RackName))" })" 2
                Set-WtInfraSheetCell $sh $r 6 $vm.Hostname 4
                Set-WtInfraSheetCell $sh $r 7 $vm.PrimaryIp 4
                Set-WtInfraSheetCell $sh $r 8 $vm.OsName 2
                Set-WtInfraSheetCell $sh $r 9 $vm.Vcpu 3 -Num
                Set-WtInfraSheetCell $sh $r 10 $vm.VramGB 3 -Num
                Set-WtInfraSheetCell $sh $r 11 $vm.VdiskGB 3 -Num
                Set-WtInfraSheetCell $sh $r 12 $vm.DatastoreName 2
                Set-WtInfraSheetCell $sh $r 13 $vm.Status.Name 2
                Set-WtInfraSheetCell $sh $r 14 $vm.EoslDate $(if ($vm.IsEoslExpired) { 8 } else { 2 })
                $r++
            }
        }
        foreach ($uvm in $cl.UnassignedVms) {
            Set-WtInfraSheetRowHeight $sh $r 20
            Set-WtInfraSheetCell $sh $r 1 $cl.PlatformName 2
            Set-WtInfraSheetCell $sh $r 2 $cl.ClusterName 2
            Set-WtInfraSheetCell $sh $r 3 '(호스트 미지정)' 2
            Set-WtInfraSheetCell $sh $r 4 '' 4
            Set-WtInfraSheetCell $sh $r 5 '' 2
            Set-WtInfraSheetCell $sh $r 6 $uvm.Hostname 4
            Set-WtInfraSheetCell $sh $r 7 $uvm.PrimaryIp 4
            Set-WtInfraSheetCell $sh $r 8 $uvm.OsName 2
            Set-WtInfraSheetCell $sh $r 9 $uvm.Vcpu 3 -Num
            Set-WtInfraSheetCell $sh $r 10 $uvm.VramGB 3 -Num
            Set-WtInfraSheetCell $sh $r 11 $uvm.VdiskGB 3 -Num
            Set-WtInfraSheetCell $sh $r 12 $uvm.DatastoreName 2
            Set-WtInfraSheetCell $sh $r 13 $uvm.Status.Name 2
            Set-WtInfraSheetCell $sh $r 14 $uvm.EoslDate $(if ($uvm.IsEoslExpired) { 8 } else { 2 })
            $r++
        }
    }
    $sh.AutoFilterRef = "A2:$(Get-WtInfraColLetter $widths.Count)$([Math]::Max(2, $r - 1))"
    $sh
}

function ConvertTo-WtInfraXlsx {
    param(
        [Parameter(Mandatory)]$Context,
        [hashtable]$Include = $null,
        [switch]$IncludeHw,
        [switch]$IncludeOs,
        [switch]$IncludeCables,
        [switch]$IncludeRack,
        [switch]$IncludeFace,
        [switch]$IncludeFloor,
        [switch]$IncludeVm,
        [string]$RackId = '',
        [string]$HwId = '',
        [string[]]$RackIds = @(),
        [string[]]$HwIds = @(),
        $Profile = $null,
        [object[]]$HwColumns = $null,
        [object[]]$OsColumns = $null
    )
    Initialize-WtInfraHw $Context
    Initialize-WtInfraOs $Context
    Initialize-WtInfraCables $Context
    Initialize-WtInfraFloor $Context

    $defProf = Get-WtInfraExportDefaultProfile
    $profHw = if ($Profile) { @((Get-WtField $Profile 'HwColumns')) } else { @() }
    $profOs = if ($Profile) { @((Get-WtField $Profile 'OsColumns')) } else { @() }
    $hwCols = if ($HwColumns -and $HwColumns.Count) { $HwColumns } elseif ($profHw.Count) { $profHw } else { $defProf.HwColumns }
    $osCols = if ($OsColumns -and $OsColumns.Count) { $OsColumns } elseif ($profOs.Count) { $profOs } else { $defProf.OsColumns }

    $anySwitch = $IncludeHw -or $IncludeOs -or $IncludeCables -or $IncludeRack -or $IncludeFace -or $IncludeFloor -or $IncludeVm
    if ($null -ne $Include) {
        $doHw = [bool]$Include['Hw']
        $doOs = [bool]$Include['Os']
        $doCables = [bool]$Include['Cables']
        $doRack = [bool]$Include['Racks'] -or [bool]$Include['Rack']
        $doFace = [bool]$Include['Faces'] -or [bool]$Include['Face']
        $doFloor = [bool]$Include['Floor']
        $doVm = [bool]$Include['Vm']
    } elseif ($anySwitch) {
        $doHw = [bool]$IncludeHw; $doOs = [bool]$IncludeOs; $doCables = [bool]$IncludeCables
        $doRack = [bool]$IncludeRack; $doFace = [bool]$IncludeFace
        $doFloor = [bool]$IncludeFloor; $doVm = [bool]$IncludeVm
    } else {
        $doHw = $true; $doOs = $true; $doCables = $true; $doRack = $true; $doFace = $true; $doFloor = $true; $doVm = $true
    }

    $rkSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($r in @($RackIds)) { if ($r) { [void]$rkSet.Add($r) } }
    if ($RackId) { [void]$rkSet.Add($RackId) }
    $hwSet = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    foreach ($h in @($HwIds)) { if ($h) { [void]$hwSet.Add($h) } }
    if ($HwId) { [void]$hwSet.Add($HwId) }

    $sheets = [Collections.Generic.List[object]]::new()
    $usedNames = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)

    if ($doHw) {
        $sheets.Add((Build-WtInfraInventorySheet $Context $hwCols (Get-WtInfraSafeSheetName '운영현황_HW' $usedNames)))
    }
    if ($doOs) {
        $sheets.Add((Build-WtInfraInventorySheet -Os $Context $osCols (Get-WtInfraSafeSheetName '운영현황_OS_VM' $usedNames)))
    }
    if ($doCables) {
        $sheets.Add((Build-WtInfraCableSheet $Context (Get-WtInfraSafeSheetName '선번장' $usedNames)))
    }
    if ($doVm) {
        $sheets.Add((Build-WtInfraVmSheet $Context (Get-WtInfraSafeSheetName 'VM구성도' $usedNames)))
    }
    if ($doFloor) {
        foreach ($loc in @($Context.Lookups.locations)) {
            $sn = Get-WtInfraSafeSheetName "상면도_$($loc.name)" $usedNames
            $sheets.Add((Build-WtInfraFloorSheet $Context ([string]$loc.id) $sn))
        }
    }
    if ($doRack) {
        $targetRacks = if ($rkSet.Count -gt 0) {
            @($Context.Lookups.racks | Where-Object { $rkSet.Contains([string]$_.id) })
        } else {
            @($Context.Lookups.racks)
        }
        foreach ($rk in $targetRacks) {
            $sn = Get-WtInfraSafeSheetName "랙_$($rk.name)" $usedNames
            $sheets.Add((Build-WtInfraRackSheet $Context ([string]$rk.id) $sn))
        }
    }
    if ($doFace) {
        $targetHws = if ($hwSet.Count -gt 0) {
            @($Context.HwItems | Where-Object { $hwSet.Contains([string]$_.id) } | Sort-Object uStart -Descending)
        } elseif ($rkSet.Count -gt 0) {
            @($Context.HwItems | Where-Object { $rkSet.Contains([string]$_.rackId) } | Sort-Object uStart -Descending)
        } else {
            @($Context.HwItems | Select-Object -First 20)
        }
        foreach ($hw in $targetHws) {
            $uSt = [int](Get-WtField $hw 'uStart')
            $msVal = [string](Get-WtField $hw 'mountSide')
            $uPrefix = if ($uSt -ge 1 -and $msVal -notin '0U 좌', '0U 우', '선반', '바닥 (타워)') { "U$uSt " } else { '0U ' }
            $sn = Get-WtInfraSafeSheetName "$uPrefix$($hw.name)" $usedNames
            $sheets.Add((Build-WtInfraFaceSheet $Context $hw $sn))
        }
    }

    if (-not $sheets.Count) {
        $sheets.Add((Build-WtInfraInventorySheet $Context $hwCols (Get-WtInfraSafeSheetName '운영현황_HW' $usedNames)))
    }

    # OpenXML 패키지 조립
    $ctOverrides = [Text.StringBuilder]::new()
    $wbSheets = [Text.StringBuilder]::new()
    $wbRels = [Text.StringBuilder]::new()
    $parts = [ordered]@{}

    for ($i = 0; $i -lt $sheets.Count; $i++) {
        $num = $i + 1
        $rid = "rId$($num + 1)"
        $sObj = $sheets[$i]
        $escapedName = ConvertTo-WtInfraXmlText $sObj.Name
        [void]$ctOverrides.Append("<Override PartName=`"/xl/worksheets/sheet$num.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml`"/>")
        [void]$wbSheets.Append("<sheet name=`"$escapedName`" sheetId=`"$num`" r:id=`"$rid`"/>")
        [void]$wbRels.Append("<Relationship Id=`"$rid`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet`" Target=`"worksheets/sheet$num.xml`"/>")
        $parts["xl/worksheets/sheet$num.xml"] = ConvertTo-WtInfraSheetXml $sObj
    }

    $parts['[Content_Types].xml'] = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
        $ctOverrides.ToString() +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
        '</Types>'

    $parts['_rels/.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'

    $parts['xl/workbook.xml'] = '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
        "<sheets>$($wbSheets.ToString())</sheets></workbook>"

    $parts['xl/_rels/workbook.xml.rels'] = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        $wbRels.ToString() + '</Relationships>'

    $parts['xl/styles.xml'] = New-WtInfraXlsxStylesXml
    $parts['docProps/core.xml'] = '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>WorkTool</dc:creator><cp:lastModifiedBy>WorkTool</cp:lastModifiedBy></cp:coreProperties>'
    $parts['docProps/app.xml'] = '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>WorkTool</Application></Properties>'

    $mem = [IO.MemoryStream]::new()
    try {
        $zip = [IO.Compression.ZipArchive]::new($mem, [IO.Compression.ZipArchiveMode]::Create, $true)
        try {
            $utf8 = [Text.UTF8Encoding]::new($false)
            foreach ($entryName in $parts.Keys) {
                $ent = $zip.CreateEntry($entryName, [IO.Compression.CompressionLevel]::Optimal)
                $ent.LastWriteTime = $script:exportZipTime
                $xmlBytes = $utf8.GetBytes("<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n$($parts[$entryName])")
                $st = $ent.Open()
                try { $st.Write($xmlBytes, 0, $xmlBytes.Length) } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
        , $mem.ToArray()
    } finally { $mem.Dispose() }
}

Export-ModuleMember -Function Get-WtInfraExportDefaultProfile, ConvertTo-WtInfraXlsx
