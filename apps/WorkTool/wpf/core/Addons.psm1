# 애드온(탭) 목록. 탭 하나 = addons\<이름>\ 폴더 하나이고, 그 모듈이 불러와질 때 Register-WtAddon으로 자기를 등록한다.
# 셸 · 홈 · 도움말은 이 목록만 보고 메뉴 · 카드 · 설명을 만든다. 탭을 더하거나 빼도 코어 코드는 고치지 않는다.
# 탭의 검사는 같은 폴더의 Test-<이름>.ps1에 두면 tests\Test-Core.ps1이 찾아서 돌린다.
# 탭 안 모듈은 addons\<탭>\<모듈>\ 폴더에 둔다. 첫 줄의 # @wt-part로 목록을 만들고, 불러올 때 Register-WtPart로 등록한다.
# 모듈이 가진 자료의 값을 다른 탭이 이름으로 읽게 하려면 Register-WtValueSource로 등록하고, 그 파일 첫 줄에 같은 내용을 # @wt-value로 적는다.
# 읽는 탭은 Get-WtValueSource만 본다. 값을 쓸 때 해당 모듈이나 탭만 불러온다.

$ErrorActionPreference = 'Stop'

$script:addons = [Collections.Generic.List[hashtable]]::new()
$script:registrationVersion=0L
function Get-WtRegistrationVersion { $script:registrationVersion }
$script:parts = [Collections.Generic.List[hashtable]]::new()
$script:valueSources = [Collections.Generic.List[hashtable]]::new()

# 원본은 이 모듈 옆의 세 파일, 배포본은 코어 옆의 한 묶음을 처음 쓸 때만 불러온다.
function Import-WtMarkdownCore {
    if ($script:markdownLoaded) { return }
    $bundle = Join-Path $PSScriptRoot 'WorkTool-Markdown.psm1'
    if ([IO.File]::Exists($bundle)) {
        Import-Module $bundle -Global -Force -DisableNameChecking
    } else {
        if ([IO.File]::Exists((Join-Path $PSScriptRoot 'WorkTool-Core.psm1'))) {
            throw '마크다운을 사용하려면 WorkTool-Markdown.psm1을 WorkTool-Core.psm1 옆에 두세요.'
        }
        foreach ($name in 'Highlight','Markdown','Mermaid') {
            Import-Module (Join-Path $PSScriptRoot "$name.psm1") -Global -Force -DisableNameChecking
        }
    }
    $script:markdownLoaded = $true
}

# 개발 폴더 하나 또는 배포 파일 하나에서 맨 위에 이어진 선언만 읽는다.
function Read-WtAddonUnit([object[]]$Files) {
    $unit = @{ Files = $Files; Values = @() }
    foreach ($file in $Files) {
        $reader = [IO.File]::OpenText($file.FullName)
        try {
            while (($line = $reader.ReadLine()) -clike '# @wt-*') {
                if ($line -cnotmatch '^# @wt-(addon|part|value) (.+)$') { continue }
                $kind = $Matches[1]
                $meta = ConvertFrom-Json -InputObject $Matches[2] -DateKind String
                if ($kind -ceq 'value') { $unit.Values += $meta }
                else { $unit[$kind] = $meta }
            }
        } finally { $reader.Dispose() }
    }
    $unit
}

# 개발 폴더와 배포 파일은 맨 위의 같은 선언을 읽는다. 경로나 코드가 아닌 등록 값만 받는다.
function Import-WtAddonDirectory([string]$Directory,[scriptblock]$Progress={}) {
    if (![IO.Directory]::Exists($Directory)) { return }
    $units=@(Get-ChildItem -LiteralPath $Directory | Where-Object {
        if ($_.PSIsContainer) { ![IO.File]::Exists("$($_.FullName).psm1") } else { $_.Extension -eq '.psm1' }
    } | Sort-Object Name)
    $n=0
    foreach ($unit in $units) {
        $children = @()
        if ($unit.PSIsContainer) {
            $tab = Read-WtAddonUnit @(Get-ChildItem -LiteralPath $unit.FullName -File -Filter '*.psm1' | Sort-Object Name)
            if ($tab.Part) { continue } # 틀 파일 없이 배포 모듈만 남은 폴더
            $children = @(Get-ChildItem -LiteralPath $unit.FullName -Directory | Sort-Object Name)
        } else {
            $tab = Read-WtAddonUnit $unit
            $folder = Join-Path $Directory $unit.BaseName
            if ([IO.Directory]::Exists($folder)) { $children = @(Get-ChildItem -LiteralPath $folder -File -Filter '*.psm1' | Sort-Object Name) }
        }
        $meta = $tab.Addon
        $parts = foreach ($child in $children) {
            $part = if ($child.PSIsContainer) {
                Read-WtAddonUnit @(Get-ChildItem -LiteralPath $child.FullName -File -Filter '*.psm1' -Recurse | Sort-Object FullName)
            } else { Read-WtAddonUnit $child }
            if ($part.Part) { $part }
            elseif ($unit.PSIsContainer) { $tab.Files += $part.Files; $tab.Values += $part.Values }
        }
        if (!$meta -or $meta.eager) {
            if ('markdown' -in $meta.needs) { Import-WtMarkdownCore }
            foreach ($file in ($tab.Files | Sort-Object FullName)) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        } else {
            Register-WtLazyAddon $meta $tab.Files $tab.Values
        }
        if ($meta) {
            $entry=$script:addons.Find([Predicate[hashtable]]{ param($a) $a.Id -ceq $meta.id })
            if (!$entry) { throw "등록되지 않은 애드온입니다. $($meta.id)" }
            $entry.ViewStyles=($meta.parts -and !$parts) ? @('All') : @($meta.styles)
            if ($parts -and $entry.Lazy) { $entry.Lazy.Parts = $false }
            foreach ($part in $parts) { Register-WtLazyPart $entry.Id $part.Part $part.Files $part.Values }
        }
        $n++; & $Progress (0.1 + 0.3 * $n / $units.Count)
    }
}

function New-WtAddonCallback([string]$Id,[string]$Field,[string]$Member) {
    {
        $addon=Import-WtAddon $Id
        $action=$addon[$Field]
        if ($Member) { $action=$action.$Member }
        if ($action) { & $action @args }
    }.GetNewClosure()
}

# 선언만 읽은 값 공급자의 Find, Values. 처음 부를 때 소유 모듈을 불러와 같은 자리에 등록한 공급자에 넘긴다.
function New-WtValueCallback([string]$Parent,[string]$Id,[string]$Member,[string]$PartId) {
    $sources=$script:valueSources
    {
        if (!(Get-WtAddon -Id $Parent)) { return }
        if ($PartId) { [void](Import-WtPart $Parent $PartId) }
        else { [void](Import-WtAddon $Parent) }
        foreach ($source in $sources) {
            if ($source.Parent -ceq $Parent -and $source.Id -ceq $Id -and !$source.Lazy) { return & $source[$Member] @args }
        }
        throw "값 공급자를 등록하지 못했습니다. $Parent/$Id"
    }.GetNewClosure()
}

function Register-WtLazyAddon($Meta,$Files,$Values) {
    $id=[string]$Meta.id
    $params=@{ Id=$id; Title=$Meta.title; Icon=[int]$Meta.icon; Group=$Meta.group; Order=[int]$Meta.order
        NewView=(New-WtAddonCallback $id NewView) }
    foreach ($name in $Meta.hooks) {
        if ($name -notin 'CalendarItems','DateMenu','SettingRows','ImportLegacy','ShortcutExists','ShortcutTitle') { throw "알 수 없는 등록 항목입니다. $name" }
        $params[$name]=New-WtAddonCallback $id $name
    }
    if ($Meta.quickCapture) {
        $params.QuickCapture=@{Name=$Meta.captureName; Key=$Meta.captureKey; Open=(New-WtAddonCallback $id QuickCapture Open)}
    }
    if ($Meta.related) {
        $params.Related=@{Name=$Meta.related.name; Templates=@($Meta.related.templates)}
        foreach ($name in 'Find','Pick','New','Edit') { $params.Related[$name]=New-WtAddonCallback $id Related $name }
    }
    Register-WtAddon @params
    $script:addons[-1].Lazy=@{Files=$Files; Parts=[bool]$Meta.parts; Stores=$Meta.calendarStores; Needs=$Meta.needs}
    if ($Meta.calendarStores) { Register-WtCalendarStores -Id "addon:$id" -Names $Meta.calendarStores }
    Register-WtLazyValues $id $Values
}

function Register-WtLazyValues($Parent,$Values,[string]$PartId) {
    foreach ($value in $Values) {
        Register-WtValueSource -Parent $Parent -Id $value.id -Name $value.name -Item $value.item -Names $value.names -Lazy -PartId $PartId `
            -Find (New-WtValueCallback $Parent $value.id Find $PartId) -Values (New-WtValueCallback $Parent $value.id Values $PartId)
    }
}

# 등록 객체의 참조는 메뉴와 호출자가 들고 있다. 성공한 경우에만 같은 객체에 실제 처리기를 넣는다.
function Import-WtAddon([string]$Id) {
    $proxy=Get-WtAddon -Id $Id -All
    $lazy=$proxy.Lazy
    if (!$lazy) { return $proxy }
    if ($lazy.Loading) { throw "애드온을 불러오는 중입니다. $Id" }
    $lazy.Loading=$true
    $before=$script:parts.ToArray()
    $beforeValues=$script:valueSources.ToArray()
    try {
        if ('markdown' -in $lazy.Needs) { Import-WtMarkdownCore }
        foreach ($file in $lazy.Files) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        $real=Get-WtAddon -Id $Id -All
        if (!$real -or $real.Lazy -or $real.Id -cne $Id) { throw "애드온을 등록하지 못했습니다. $Id" }
        $real.ViewStyles=$proxy.ViewStyles
        $proxy.Clear()
        foreach ($key in $real.Keys) { $proxy[$key]=$real[$key] }
        $script:addons[$script:addons.IndexOf($real)]=$proxy
        $proxy
    } catch {
        $script:parts.Clear(); $script:parts.AddRange($before)
        $script:valueSources.Clear(); $script:valueSources.AddRange($beforeValues)
        for ($i=$script:addons.Count-1; $i -ge 0; $i--) { if ($script:addons[$i].Id -ceq $Id) { $script:addons.RemoveAt($i) } }
        $script:addons.Add($proxy)
        Register-WtCalendarSource -Id "addon:$Id" -Page $Id -CalendarItems $proxy.CalendarItems
        if ($lazy.Stores) { Register-WtCalendarStores -Id "addon:$Id" -Names $lazy.Stores }
        throw
    } finally { $lazy.Loading=$false }
}
Export-ModuleMember -Function Import-WtAddonDirectory, Import-WtAddon, Import-WtMarkdownCore

# 등록 값 다듬기 (탭 · 모듈이 같이 쓴다). Owner는 오류 글에 보일 이름
# 쉼표 없이 한 쌍만 주면 배열이 펴져서 들어온다 → 한 쌍으로 되돌린다
function ConvertTo-WtShortcutRows([string]$Owner, [object[]]$Rows) {
    if ($Rows.Count -and $Rows[0] -is [string]) { $Rows = @(, $Rows) }
    foreach ($row in $Rows) {
        if (@($row).Count -notin 2, 3) { throw "${Owner}의 단축키는 @('키', '설명') 또는 @('키', '설명', '주제') 모양이어야 합니다." }
    }
    , @($Rows)
}
function ConvertTo-WtExitEntry([string]$Owner, $ConfirmExit) {
    if (-not $ConfirmExit) { return }
    foreach ($key in 'Pending', 'Confirm') {
        if ($ConfirmExit[$key] -isnot [scriptblock]) { throw "${Owner}의 ConfirmExit에는 $key(함수)가 필요합니다." }
    }
    [pscustomobject]@{ Pending = $ConfirmExit.Pending; Confirm = $ConfirmExit.Confirm }
}

<#
등록 항목
  Id           영문 소문자 ID (저장소 이름에도 씀)
  Title        메뉴에 보이는 이름
  Icon         Segoe 아이콘 글꼴 글자 코드 (예: 0xE70B)
  Order        메뉴 순서 (작을수록 위)
  Group        메뉴 묶음 이름. 순서대로 처음 만난 묶음부터 그린다 (선택)
  Badge        { } → 숫자(개수), 'dot'(점), $null(없음). 실패하면 배지만 숨긴다 (선택)
  BadgeToolTip 상태 글. 숫자는 {0} 자리에 넣는다. 0·없음이면 이름만 보인다 (선택)
  BadgeKind    count(기본: 툴팁만) · dot(주의 점) · active(1 이상이면 강조 점)
  StatusItems  { } → @{ Key; Text; ToolTip; Icon = Segoe 글자 코드(선택); Side = 'left'|'right'; Open = @{ Id; Args = @{} }; HideOnHome = $true(선택) } 목록.
               켜진 탭만 탭 순서·등록 순서로 그린다. 실패한 탭·잘못된 항목은 뺀다 (선택)
               HideOnHome이 $true인 항목은 IsHome 탭이 떠 있는 동안만 숨는다(홈 카드가 같은 내용을 이미 보일 때)
  IsHome       이 탭이 다른 탭의 홈 카드를 모아 보이는 홈임을 알린다 (선택). 셸은 탭 이름 대신 이 표시만 본다
  Required     $true면 설정에서 끌 수 없음 (홈)
  NewView      { param($OpenArgs) } → 화면 요소를 돌려준다. 처음 열 때 한 번 부른다. 바로 가기라면 대상 키로 첫 화면을 고를 수 있다.
  Refresh      { param($view) } → 화면을 열 때마다 부른다 (선택)
  OnOpen       { param($OpenArgs) } → Open-WtPage로 옮긴 뒤 인자를 받는다 (선택)
  ShortcutExists { param($Key) } → 바로 가기 대상이 남아 있으면 $true (선택)
  ShortcutTitle  { param($Key) } → 바로 가기 대상의 지금 이름. 비거나 실패하면 연 때 남긴 이름을 쓴다 (선택)
  PageKey      { param($Key, $Modifiers) } → 이 화면이 떠 있는데 키보드 포커스가 화면 밖(왼쪽 메뉴 · 제목 줄 · 창 자체)에 있을 때
               셸이 처리하지 않은 키를 넘긴다. 처리했으면 $true (선택). 화면 안 키는 화면이 직접 받는다.
               주지 않으면 셸이 같은 키를 화면 맨 위 요소(NewView가 돌려준 것)의 PreviewKeyDown으로 다시 올린다
  HomeCard     { } → 홈에 놓을 카드 요소(여러 개 가능)를 돌려준다 (선택)
  HomeSlot     main(기본) · side · head(제목 아래 줄). HomeOrder가 작을수록 먼저 놓는다
  HomeCards    @(@{ Slot = 'head'|'main'|'side'; Order = 숫자; Card = { } }, ...). 한 탭의 여러 자리 카드 (선택)
  CalendarHost 작은 달력 날짜를 열 탭 표시 (선택)
  ImportLegacy { param($folder) } → 예전 WorkTool data 폴더에서 이 탭 데이터를 가져와 저장한다. 가져온 개수를 돌려준다 (선택)
  OnExit       { } → 끝내기 직전(SavePending 확인 뒤) 타이머·조회 등 실행 자원을 정리한다 (선택)
  SavePending  { } → 이 화면을 떠날 때 · 끝낼 때 저장. 실패하면 $false를 돌려준다.
                     그러면 셸이 다시 시도 · 저장하지 않고 이동(끝내기) · 취소를 묻는다 (선택)
                     화면 일부(모듈)만 실패했으면 @{ Saved = $false; Title = '이름' }을 돌려준다. 물음에 그 이름도 보이고, 끝내기를 취소하면 그 탭을 보인다
  ConfirmExit  끝내면 사라질 내용(저장하지 않은 편집 폼 등)이 있을 때 끝내기 전에 사용자에게 묻는 자리 (선택)
               @{ Pending = { } → 물을 것이 있으면 $true. 묻지 않고 빨리 판단만 한다
                  Confirm = { } → 묻고, 끝내도 되면 $true · 취소(또는 저장 실패)면 $false. Pending이 $true일 때만 부른다 }
               셸은 끝낼 때(트레이 종료 · 닫기 = 끝내기 · Alt+F4) 맨 먼저, 저장 통로 마무리(SavePending) · 쓰지 못한 내용 확인보다 앞에
               탭 순서대로 부른다. Confirm 앞에 창을 띄우고 그 탭 화면을 보인다. 하나라도 $false면 끝내지 않고 뒤 단계도 묻지 않는다
  Help         도움말 「이 버전」에 넣을 설명 문단들 (선택)
  Shortcuts    도움말 「단축키」에 넣을 @('키', '설명') 또는 @('키', '설명', '주제') 목록. 키 처리는 탭 화면이 직접 한다 (선택)
               도움말은 탭마다 제목 아래에 모으고, 주제가 있으면 그 탭 안에서 주제(소제목)별로 나눈다(처음 나온 순서)
               하나만 줄 때는 앞에 쉼표를 붙인다: -Shortcuts (, @('F5', '새로 고침'))
  HelpCard     { } → 도움말에 따로 놓을 카드 요소를 돌려준다 (선택)
  WarmUp       켠 뒤 한가할 때 화면을 미리 만들어 둘지 (선택). 처음 누를 때도 빨리 뜨게 하려는 것이다
               'Full' → NewView · Refresh를 미리 부른다. 이 탭의 데이터 파일만 읽고 밖에 영향이 없을 때만 쓴다
               'View' → NewView만 미리 부른다. Refresh가 폴더 조회 · 다른 창 수집처럼 느리거나 밖에 닿을 때 쓴다
  Related      다른 탭(일정 등)이 이 탭의 항목을 연결할 수 있게 하는 등록 (선택). 설계 13.4
               @{ Name = '메모'; Templates = @(@{ Id; Name }, ...)
                  Find = { param([string[]]$Keys) } → 키마다 @{ Key; Title; Sub; Missing; Detail(고르기 창 아랫줄, 선택) }
                  Pick = { param([string[]]$Exclude) } → 고른 key 또는 $null
                  New = { param($Seed) } → 새 key. Seed = @{ Template; Title; Subject }
                  Edit = { param($Key, $New) } → 그 항목을 모달 창으로 열어 보고 고친다. 닫힐 때까지 돌아오지 않는다.
                         $New = $true면 방금 만든 항목(바로 쓰게 연다). 지운 항목이면 던진다 }
               연결하는 탭은 Get-WtRelatedSource로 받는다. 탭끼리 서로 부르지 않는다
  DateMenu     { param([datetime]$Date) } → 다른 탭(일정 등)의 날짜 칸 우클릭에 붙일 항목들 (선택). 설계 15.6
               항목 = @{ Header = '글'; Action = { param($Arg) }; Arg = 넘길 값; ToolTip; IsEnabled = $false(끔); Items = @(항목 | '-') }
               Items가 있으면 하위 메뉴다. 메뉴를 그리는 탭은 Get-WtDateMenuItems로 받는다. 탭끼리 서로 부르지 않는다
  Tick         { param([datetime]$Now) } → 앱이 떠 있는 동안 TickSeconds(기본 60, 5~3600)마다 부른다 (선택). 설계 16
               화면에 묶지 않아서 트레이로 숨거나 최소화하거나 다른 탭을 볼 때도 돈다. 꺼진 탭은 부르지 않는다.
               실패는 그 탭 기록(Get-WtAddonTickError)에만 남기고 다음 틱을 막지 않는다(대화상자를 띄우지 않는다)
  SettingRows  { } → 설정 → 기능 → 그 탭에 넣을 행 @(@{ Group = '묶음 이름'; Label = '라벨'; Control = 화면 요소; Note = '툴팁' }) (선택)
               그 탭을 고를 때만 부르고, 묶음은 처음 나온 순서대로 카드 하나씩 놓는다. 폭 전체를 쓰는 요소는 Label · Control 대신 Wide,
               묶음 이름 줄 오른쪽 동작은 Action = @{ Text = '컬럼 추가'; Click = { } }
  FocusBack    { } → 앱 창에서 빠른 적기 창을 열었다 닫았는데 고치던 요소가 없어졌을 때(떠나면 닫히는 편집 칸) 고치던 자리에 포커스를 되돌린다 (선택)
  QuickCapture 빠른 적기: 바탕 화면 바로 가기 키(진입 스크립트 -QuickMemo)로 어디서든 바로 적는 작은 창 (선택)
               @{ Name = '도움말 · 오류에 보일 이름'; Key = '권하는 바로 가기 키 글(선택)'; Open = { } → 창을 띄우거나 이미 떠 있으면 앞으로 }
               셸은 신호를 받으면 켜진 탭 중 메뉴 순서로 처음 등록한 하나의 Open을 부른다. 없거나 꺼졌거나 실패하면 앱 창을 보인다.
               Open은 화면 스레드에서 부르고, 끝나면 셸이 실행 보조에 다 했다고 알려 그 창을 앞으로 가져오게 한다
#>
function Register-WtAddon {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$')][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [int]$Icon = 0xE10C,
        [int]$Order = 100,
        [string]$Group = '',
        [scriptblock]$Badge,
        [string]$BadgeToolTip = '',
        [ValidateSet('count', 'dot', 'active')][string]$BadgeKind = 'count',
        [scriptblock]$StatusItems,
        [switch]$IsHome,
        [switch]$Required,
        [Parameter(Mandatory)][scriptblock]$NewView,
        [scriptblock]$Refresh,
        [scriptblock]$OnOpen,
        [scriptblock]$ShortcutExists,
        [scriptblock]$ShortcutTitle,
        [scriptblock]$PageKey,
        [scriptblock]$HomeCard,
        [ValidateSet('head', 'main', 'side')][string]$HomeSlot = 'main',
        [int]$HomeOrder = 100,
        [switch]$CalendarHost,
        [scriptblock]$CalendarItems,
        [scriptblock]$ImportLegacy,
        [scriptblock]$OnExit,
        [scriptblock]$SavePending,
        [hashtable]$ConfirmExit,
        [ValidateSet('', 'View', 'Full')][string]$WarmUp = '',
        [string]$Description = '',
        [string[]]$Help = @(),
        [object[]]$Shortcuts = @(),
        [scriptblock]$HelpCard,
        [object[]]$HomeCards = @(),
        [hashtable]$Related,
        [scriptblock]$DateMenu,
        [scriptblock]$Tick,
        [ValidateRange(5, 3600)][int]$TickSeconds = 60,
        [scriptblock]$SettingRows,
        [scriptblock]$FocusBack,
        [hashtable]$QuickCapture
    )
    $keyRows = ConvertTo-WtShortcutRows "애드온 '$Id'" $Shortcuts
    $relatedEntry = $null
    if ($Related) {
        if (-not ($Related.Name -is [string] -and $Related.Name.Trim())) { throw "애드온 '$Id'의 Related에는 Name(글)이 필요합니다." }
        foreach ($key in 'Find', 'Pick', 'New', 'Edit') {
            if ($Related[$key] -isnot [scriptblock]) { throw "애드온 '$Id'의 Related에는 $key(함수)가 필요합니다." }
        }
        $templates = @(foreach ($t in @($Related.Templates)) {
                if ($null -eq $t) { continue }
                if (-not ($t.Id -is [string] -and $t.Id -and $t.Name -is [string] -and $t.Name)) { throw "애드온 '$Id'의 Related 틀은 @{ Id; Name } 모양이어야 합니다." }
                [pscustomobject]@{ Id = $t.Id; Name = $t.Name }
            })
        if (-not $templates.Count) { $templates = @([pscustomobject]@{ Id = 'blank'; Name = "새 $($Related.Name)" }) }
        $relatedEntry = [pscustomobject]@{ Name = $Related.Name.Trim(); Templates = $templates
            Find = $Related.Find; Pick = $Related.Pick; New = $Related.New; Edit = $Related.Edit }
    }
    $exitEntry = ConvertTo-WtExitEntry "애드온 '$Id'" $ConfirmExit
    $captureEntry = $null
    if ($QuickCapture) {
        if (-not ($QuickCapture.Name -is [string] -and $QuickCapture.Name.Trim())) { throw "애드온 '$Id'의 QuickCapture에는 Name(글)이 필요합니다." }
        if ($QuickCapture.Open -isnot [scriptblock]) { throw "애드온 '$Id'의 QuickCapture에는 Open(함수)이 필요합니다." }
        $captureEntry = [pscustomobject]@{ Name = $QuickCapture.Name.Trim(); Key = [string]$QuickCapture.Key; Open = $QuickCapture.Open }
    }
    $cards = @($HomeCards)
    if (-not $PSBoundParameters.ContainsKey('HomeCards') -and $HomeCard) {
        $cards = @(@{ Slot = $HomeSlot; Order = $HomeOrder; Card = $HomeCard })
    }
    foreach ($card in $cards) {
        if ($card.Slot -cnotin @('head', 'main', 'side') -or $card.Card -isnot [scriptblock] -or $card.Order -isnot [int]) {
            throw "애드온 '$Id'의 홈 카드는 Slot(head/main/side) · Order(정수) · Card(함수)가 필요합니다."
        }
    }
    $loading=$false
    for ($i = $script:addons.Count - 1; $i -ge 0; $i--) {
        if ($script:addons[$i].Id -eq $Id) {
            $loading=$script:addons[$i].Lazy.Loading
            $script:addons.RemoveAt($i)
        }
    }
    if (!$loading) { $script:registrationVersion++ }
    $script:addons.Add(@{
            Id = $Id; Title = $Title; Icon = $Icon; Order = $Order; Group = $Group; Badge = $Badge; BadgeToolTip = $BadgeToolTip; BadgeKind = $BadgeKind; StatusItems = $StatusItems; IsHome = [bool]$IsHome; Required = [bool]$Required
            NewView = $NewView; Refresh = $Refresh; OnOpen = $OnOpen; ShortcutExists = $ShortcutExists; ShortcutTitle = $ShortcutTitle; PageKey = $PageKey; FocusBack = $FocusBack
            HomeCard = $HomeCard; HomeSlot = $HomeSlot; HomeOrder = $HomeOrder; CalendarHost = [bool]$CalendarHost
            HomeCards = $cards
            CalendarItems = $CalendarItems; ImportLegacy = $ImportLegacy; OnExit = $OnExit
            Description = $Description
            SavePending = $SavePending; ConfirmExit = $exitEntry; WarmUp = $WarmUp
            Help = @($Help); Shortcuts = $keyRows; HelpCard = $HelpCard
            Related = $relatedEntry; DateMenu = $DateMenu
            Tick = $Tick; TickSeconds = $TickSeconds; SettingRows = $SettingRows; QuickCapture = $captureEntry
        })
    # 같은 탭을 다시 등록하면서 표시 함수를 뺐으면 옛 등록도 없앤다.
    Register-WtCalendarSource -Id "addon:$Id" -Page $Id -CalendarItems $CalendarItems
}

# ---- 탭 안 모듈
<#
탭 하나를 화면 여럿(모듈)으로 나눌 때 쓴다. 모듈은 자기를 등록하고, 탭의 틀은 Get-WtPart로 받은 것만 그린다.
틀은 모듈 이름을 모르고 모듈끼리 서로 부르지 않으므로, 모듈을 더하거나 빼는 일은 그 폴더 하나로 끝난다.
앱은 addons 아래를 전체 경로 순서로 불러서 모듈이 탭보다 먼저 불릴 수도, 나중에 불릴 수도 있다. 그래서 등록할 때 탭이 없어도 된다
(끝내 없는 탭의 모듈은 어디에도 보이지 않는다). 같은 탭의 같은 Id를 다시 등록하면 바꾼다.
등록 항목
  Parent       탭 Id
  Id           탭 안에서 겹치지 않는 영문 소문자 ID. 마지막으로 고른 모듈을 기억하는 데도 쓴다
  Title        모듈 줄에 보이는 이름
  Icon         Segoe 아이콘 글꼴 글자 코드
  Order        모듈 줄 순서 (작을수록 위). 고른 적이 없으면 맨 위 모듈을 연다
  NewList      { } → 왼쪽 카드에 놓을 목록 요소 (맨 위 줄은 New-WtPartListHead)
  NewView      { } → 오른쪽에 놓을 화면 요소. 카드와 보조 칸을 스스로 둔다.
               처음 고를 때 NewList 다음 NewView를 한 번씩 부르고, 그 뒤로는 만든 것을 다시 쓴다.
               화면 요소만 만든다: 조회 · 타이머 시작은 Refresh로 미룬다 (탭의 WarmUp 'View'가 미리 만들 수 있다)
  Refresh      { } → 탭에 들어올 때와 모듈을 고를 때마다 부른다 (선택)
  KeyPrefix    이 모듈이 맡는 항목 키의 앞 글 목록, 예: @('flow:', 'script:') (선택). 홈 바로 가기는 탭 Id와 키만 남기므로
               틀이 이것으로 모듈을 찾는다. 디스크를 보지 않고 정해야 해서 글로 둔다. 같은 탭의 다른 모듈과 겹치면 안 된다
  OnOpen       { param($OpenArgs) } → KeyPrefix에 맞는 항목 열기. 이 모듈을 고르고 Refresh한 뒤 부른다 (선택)
  ShortcutExists { param($Key) } → 그 항목이 남아 있으면 $true (선택). 없으면 남아 있는 것으로 본다
  ShortcutTitle  { param($Key) } → 그 항목의 지금 이름. 비거나 실패하면 연 때 남긴 이름을 쓴다 (선택)
  PageKey      { param($Key, $Modifiers) } → 이 모듈이 골라져 있을 때 누른 키. 포커스가 모듈 줄 · 왼쪽 메뉴에 있어도 온다.
               포커스가 있는 글 칸 · 트리 · 고르기 칸이 먼저 받고 처리하지 않은 키만 온다. 글 칸에 치는 글자와 한글 조합 중인 키는 오지 않는다.
               처리했으면 $true. 방향키 · Enter · Space · Tab은 왼쪽 메뉴 · 모듈 줄도 쓰므로 여기서 받지 않는다 (선택)
  SavePending  { } → 다른 모듈로 옮길 때 · 탭을 떠날 때 · 끝낼 때 저장. 실패하면 $false.
                     그러면 다시 시도 · 저장하지 않고 이동(끝내기) · 취소를 묻고, 취소하면 이 모듈이 보인 채로 남는다 (선택)
  ConfirmExit  @{ Pending = { }; Confirm = { } } 끝내기 전에 묻기. 뜻은 Register-WtAddon과 같고, Confirm 앞에 그 모듈을 고른다(저장은 부르지 않음) (선택)
  OnExit       { } → 끝내기 직전 타이머 · 조회 등 실행 자원 정리 (선택)
  Help         도움말 「탭」의 탭 설명에 이어 붙일 줄 (선택)
  Shortcuts    도움말 「단축키」의 탭 묶음에 넣을 줄. 모양은 Register-WtAddon과 같다 (선택).
               켜진 탭의 모듈이 둘 이상이면 주제를 주지 않은 줄은 모듈 이름을 주제로 쓴다
#>
function Register-WtPart {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Parent,
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Id,
        [Parameter(Mandatory)][string]$Title,
        [int]$Icon = 0xE10C,
        [int]$Order = 100,
        [Parameter(Mandatory)][scriptblock]$NewList,
        [Parameter(Mandatory)][scriptblock]$NewView,
        [scriptblock]$Refresh,
        [ValidatePattern('^[a-z0-9-]+:$', Options = 'None')][string[]]$KeyPrefix = @(),
        [scriptblock]$OnOpen,
        [scriptblock]$ShortcutExists,
        [scriptblock]$ShortcutTitle,
        [scriptblock]$PageKey,
        [scriptblock]$SavePending,
        [hashtable]$ConfirmExit,
        [scriptblock]$OnExit,
        [string[]]$Help = @(),
        [object[]]$Shortcuts = @(),
        [scriptblock]$SettingRows
    )
    $keyRows = ConvertTo-WtShortcutRows "모듈 '$Parent/$Id'" $Shortcuts
    $exitEntry = ConvertTo-WtExitEntry "모듈 '$Parent/$Id'" $ConfirmExit
    foreach ($other in $script:parts) {
        if ($other.Parent -cne $Parent -or $other.Id -ceq $Id) { continue }
        foreach ($prefix in $KeyPrefix) {
            if ($other.KeyPrefix -ccontains $prefix) { throw "모듈 '$Parent/$Id'의 키 앞 글 '$prefix'은(는) 모듈 '$($other.Id)'이(가) 이미 씁니다." }
        }
    }
    $registration = @{
        Parent = $Parent; Id = $Id; Title = $Title; Icon = $Icon; Order = $Order
        NewList = $NewList; NewView = $NewView; Refresh = $Refresh
        KeyPrefix = @($KeyPrefix); OnOpen = $OnOpen; ShortcutExists = $ShortcutExists; ShortcutTitle = $ShortcutTitle; PageKey = $PageKey
        SavePending = $SavePending; ConfirmExit = $exitEntry; OnExit = $OnExit
        Help = @($Help); Shortcuts = $keyRows; SettingRows = $SettingRows
    }
    for ($i = 0; $i -lt $script:parts.Count; $i++) {
        $old = $script:parts[$i]
        if ($old.Parent -cne $Parent -or $old.Id -cne $Id) { continue }
        # 같은 파일의 뒤쪽에서 오류가 나면 선언을 그대로 두고 다음 요청에 다시 시도한다.
        if ($old.Lazy.Loading) { $old.Lazy.Registration = $registration; return }
        $script:parts.RemoveAt($i)
        break
    }
    if (!$script:addons.Exists([Predicate[hashtable]]{ param($a) $a.Id -ceq $Parent -and $a.Lazy.Loading })) { $script:registrationVersion++ }
    $script:parts.Add($registration)
}

function Register-WtLazyPart([string]$Parent, $Meta, $Files, $Values) {
    $params = @{ Parent=$Parent; Id=$Meta.id; Title=$Meta.title; Icon=$Meta.icon; Order=$Meta.order; NewList={}; NewView={} }
    if ($Meta.keyPrefix) { $params.KeyPrefix = $Meta.keyPrefix }
    Register-WtPart @params
    $part = $script:parts[-1]
    $part.Lazy = @{ Files=$Files; Settings=[bool]$Meta.settings }
    $part.ViewStyles = $Meta.styles
    Register-WtLazyValues $Parent $Values $part.Id
}

function Import-WtPart([string]$Parent, [string]$Id, [switch]$All) {
    $part = Get-WtPart -Parent $Parent -Id $Id -All:$All
    $lazy = $part.Lazy
    if (!$lazy) { return $part }
    if ($lazy.Loading) { throw "모듈을 불러오는 중입니다. $Parent/$Id" }
    $lazy.Loading = $true
    $before = $script:valueSources.ToArray()
    try {
        foreach ($file in $lazy.Files) { Import-Module $file.FullName -Global -Force -DisableNameChecking }
        if (!$lazy.Registration) { throw "모듈을 등록하지 못했습니다. $Parent/$Id" }
        foreach ($key in $lazy.Registration.Keys) { $part[$key] = $lazy.Registration[$key] }
        $part.Remove('Lazy')
        $part
    } catch {
        $script:valueSources.Clear(); $script:valueSources.AddRange($before)
        $lazy.Registration = $null
        throw
    } finally { $lazy.Loading = $false }
}

# 모듈을 순서대로 돌려준다. -All이 없으면 없는 탭 · 꺼진 탭의 모듈은 뺀다 (끝내기 정리처럼 꺼진 탭도 봐야 할 때 -All).
# -Parent · -Id를 빈 글로 주면 모두가 아니라 없음이다
function Get-WtPart {
    param([string]$Parent, [string]$Id, [switch]$All)
    $byParent = $PSBoundParameters.ContainsKey('Parent'); $byId = $PSBoundParameters.ContainsKey('Id')
    if ($byParent) {
        if (!$Parent) { return }
        $addon = Get-WtAddon -Id $Parent -All:$All
        if (!$All -and !$addon) { return }
        if ($addon.Lazy.Parts) { [void](Import-WtAddon $Parent) } # parts:true인 구형 한 파일 묶음
    }
    $list = foreach ($part in $script:parts) {
        if (($byParent -and $part.Parent -cne $Parent) -or ($byId -and $part.Id -cne $Id)) { continue }
        if (!$All -and !$byParent -and !(Get-WtAddon -Id $part.Parent)) { continue }
        if ($byParent -and $byId) { return $part }
        $part
    }
    $list | Sort-Object { $_.Parent }, { $_.Order }, { $_.Id }
}

# ---- 값 공급자
<#
한 탭(모듈)이 가진 자료의 값을 다른 탭이 이름으로 읽게 하는 등록이다. 코어는 이름 목록과 함수만 알고 뜻은 모른다.
주는 쪽은 누가 읽는지 모르고, 읽는 쪽은 Get-WtValueSource로 받은 것만 본다. 고치는 함수는 넘기지 않는다.
등록 항목
  Parent   탭 Id. 그 탭이 꺼져 있으면 목록에서 빠진다. 모듈처럼 탭보다 먼저 등록해도 된다
  Id       공급자 ID(영문 소문자). 읽는 쪽이 고른 항목을 기억할 때 키로 쓴다
  Name     값 표의 제목
  Item     고르는 항목의 이름(고르는 칸과 알림의 글)
  Names    주는 값의 이름 목록. 다른 공급자와 겹치면 어느 값인지 정할 수 없으므로 등록할 때 거부한다(대소문자 구분 없음)
  Find     { param($Text) } → @{ Key; Title; Sub; Group } 목록. 글이 비면 모두
  Values   { param($Key) } → 이름과 글의 사전(부를 때마다 새것). 없는 항목이면 $null
  Lazy     파일 맨 위의 # @wt-value {"id","name","item","names"}만 읽고 넣은 자리. 코어만 쓴다. 탭을 불러오면 실제 등록이 이 자리를 바꾼다
같은 Parent와 Id로 다시 등록하면 바꾼다(Register-WtPart와 같음).
#>
function Register-WtValueSource {
    param(
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Parent,
        [Parameter(Mandatory)][ValidatePattern('^[a-z0-9-]+$', Options = 'None')][string]$Id,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string]$Name,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string]$Item,
        [Parameter(Mandatory)][ValidateNotNullOrWhiteSpace()][string[]]$Names,
        [Parameter(Mandatory)][scriptblock]$Find,
        [Parameter(Mandatory)][scriptblock]$Values,
        [switch]$Lazy,
        [string]$PartId
    )
    $own = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    foreach ($key in $Names) { if (-not $own.Add($key)) { throw "값 공급자 '$Parent/$Id'에 같은 이름 '$key'이(가) 두 번 있습니다." } }
    $slot = -1
    for ($i = 0; $i -lt $script:valueSources.Count; $i++) {
        $other = $script:valueSources[$i]
        if ($other.Parent -ceq $Parent -and $other.Id -ceq $Id) { $slot = $i; continue }
        foreach ($key in $other.Names) {
            if ($own.Contains($key)) { throw "값 공급자 '$Parent/$Id'의 이름 '$key'은(는) '$($other.Parent)/$($other.Id)'이(가) 이미 씁니다." }
        }
    }
    $entry = @{ Parent = $Parent; Id = $Id; Name = $Name; Item = $Item; Names = [string[]]$Names.Clone(); Find = $Find; Values = $Values; Lazy = [bool]$Lazy }
    if ($slot -ge 0) {
        $prior = $script:valueSources[$slot]
        if (!$Lazy) { $PartId = $prior.PartId }
        $script:valueSources[$slot] = $entry
    } else { $script:valueSources.Add($entry) }
    $entry.PartId = $PartId
    if ($PartId -and !$Lazy -and $prior.Lazy) { return }
    if (!$script:addons.Exists([Predicate[hashtable]]{ param($a) $a.Id -ceq $Parent -and $a.Lazy.Loading })) { $script:registrationVersion++ }
}

# 켜진 탭의 값 공급자를 탭 순서, 등록 순서로 준다. 아직 불러오지 않은 탭은 선언한 이름만 주고, Find나 Values를 부를 때 불러온다.
# 그때 불러오지 못하면 부른 쪽에 예외가 가고 탭은 등록 앞으로 돌아가므로, 다음에 부를 때 다시 불러 본다
function Get-WtValueSource {
    foreach ($addon in @(Get-WtAddon)) {
        foreach ($source in $script:valueSources) {
            if ($source.Parent -cne $addon.Id) { continue }
            [pscustomobject]@{ Parent = $source.Parent; PartId = $source.PartId; Id = $source.Id; Name = $source.Name; Item = $source.Item
                Names = [string[]]$source.Names.Clone(); Find = $source.Find; Values = $source.Values }
        }
    }
}

# 도움말에 실을 탭의 설명 줄 · 단축키 줄: 탭이 등록한 것 + 그 탭의 모듈이 등록한 것(모듈 순서)
function Get-WtAddonHelp($Addon) {
    if ($Addon.Lazy) { $Addon=Import-WtAddon $Addon.Id }
    foreach ($line in @($Addon.Help)) { if ($line) { $line } }
    foreach ($part in @(Get-WtPart -Parent $Addon.Id -All)) {
        if ($part.Lazy) { [void](Import-WtPart $Addon.Id $part.Id -All) }
        foreach ($line in $part.Help) { if ($line) { $line } }
    }
}
function Get-WtAddonShortcuts($Addon) {
    if ($Addon.Lazy) { $Addon=Import-WtAddon $Addon.Id }
    foreach ($row in @($Addon.Shortcuts)) { , @($row) }
    $list = @(Get-WtPart -Parent $Addon.Id -All)
    foreach ($part in $list) {
        if ($part.Lazy) { [void](Import-WtPart $Addon.Id $part.Id -All) }
        foreach ($row in $part.Shortcuts) {
            if ($list.Count -gt 1 -and @($row).Count -eq 2) { , @($row[0], $row[1], $part.Title) } else { , @($row) }
        }
    }
}

function Get-WtHomeCards {
    @(foreach ($addon in @(Get-WtAddon)) {
        foreach ($card in @($addon.HomeCards)) {
            $entry = $addon.Clone()
            $entry.HomeCard = $card.Card; $entry.HomeSlot = $card.Slot; $entry.HomeOrder = $card.Order
            $entry
        }
    }) | Sort-Object HomeSlot, HomeOrder, Id
}

function Get-WtCalendarHost { Get-WtAddon | Where-Object CalendarHost | Select-Object -First 1 }

# 연결할 수 있는 항목을 등록한 켜진 탭들(설계 13.4). -Page를 주면 그 탭 하나(꺼졌거나 등록이 없으면 없음)
function Get-WtRelatedSource([string]$Page) {
    foreach ($addon in @(Get-WtAddon)) {
        if (-not $addon.Related) { continue }
        if ($Page -and $addon.Id -cne $Page) { continue }
        $r = $addon.Related
        [pscustomobject]@{ Page = $addon.Id; Name = $r.Name; Icon = $addon.Icon; Templates = @($r.Templates); Find = $r.Find; Pick = $r.Pick; New = $r.New; Edit = $r.Edit }
    }
}

# 날짜 칸 우클릭에 붙일 다른 탭의 항목(설계 15.6). Exclude = 메뉴를 그리는 탭 자신.
# @{ Page; Title; Item = 탭이 준 항목; Error = 만들지 못한 이유 } 목록. 한 탭이 실패해도 다른 탭 항목은 그대로 준다
function Get-WtDateMenuItems([datetime]$Date, [string]$Exclude = '') {
    foreach ($addon in @(Get-WtAddon)) {
        if (-not $addon.DateMenu -or $addon.Id -ceq $Exclude) { continue }
        try {
            foreach ($item in @(& $addon.DateMenu $Date.Date)) {
                if ($null -ne $item) { [pscustomobject]@{ Page = $addon.Id; Title = $addon.Title; Item = $item; Error = '' } }
            }
        } catch { [pscustomobject]@{ Page = $addon.Id; Title = $addon.Title; Item = $null; Error = $_.Exception.Message } }
    }
}

# ---- 앱이 떠 있는 동안 도는 작업(Tick, 설계 16)
$script:tickTimers = [Collections.Generic.List[object]]::new()
$script:tickErrors = @{}

# 한 탭의 Tick을 부른다. 꺼졌거나 Tick이 없으면 $false. 실패는 그 탭 기록에만 남긴다
function Invoke-WtAddonTick([string]$Id, [datetime]$Now = (Get-Date)) {
    $addon = Get-WtAddon -Id $Id
    if (-not $addon -or -not $addon.Tick) { return $false }
    try { [void](& $addon.Tick $Now); [void]$script:tickErrors.Remove($Id); $true }
    catch { $script:tickErrors[$Id] = $_.Exception.Message; $false }
}
function Get-WtAddonTickError([string]$Id) { $script:tickErrors[$Id] }

# 셸이 앱을 띄울 때 부른다. Tick을 등록한 탭마다 타이머 하나(꺼진 탭은 틱마다 건너뜀). 만든 타이머 수를 돌려준다
function Start-WtAddonTicks {
    Stop-WtAddonTicks
    foreach ($addon in @(Get-WtAddon -All)) {
        if (-not $addon.Tick) { continue }
        $timer = [Windows.Threading.DispatcherTimer]::new()
        $timer.Interval = [TimeSpan]::FromSeconds($addon.TickSeconds)
        $timer.Tag = $addon.Id
        $timer.Add_Tick({ param($s, $e) [void](Invoke-WtAddonTick ([string]$s.Tag)) })
        $timer.Start()
        $script:tickTimers.Add($timer)
    }
    $script:tickTimers.Count
}
function Stop-WtAddonTicks {
    foreach ($timer in $script:tickTimers) { $timer.Stop() }
    $script:tickTimers.Clear()
}

# 빠른 적기를 등록한 켜진 탭 하나(메뉴 순서로 처음). 없으면 $null
function Get-WtQuickCapture { @(Get-WtAddon | Where-Object { $_.QuickCapture }) | Select-Object -First 1 }

# 설정 화면 탭(Tab) · 묶음(Group)에 넣을 탭의 행. 켜진 탭만 탭 순서대로. 한 탭이 실패하면 그 탭의 오류 줄 하나(Error)로 바꾼다
function Get-WtAddonSettingRows([string]$Group, [string]$Tab, [string]$AddonId) {
    foreach ($addon in @(Get-WtAddon -Id $AddonId)) {
        if (!$addon.SettingRows -and !$AddonId) { continue }
        $defaultTab = if (!$AddonId -and $Tab -ceq '일반') { '일반' } else { $addon.Id }
        try {
            $given = @(
                if ($addon.SettingRows) { & $addon.SettingRows }
                if ($AddonId) {
                    foreach ($part in (Get-WtPart -Parent $addon.Id)) {
                        if ($part.Lazy.Settings) { [void](Import-WtPart $addon.Id $part.Id) }
                        if ($part.SettingRows) { & $part.SettingRows }
                    }
                }
            )
            $rows = @(foreach ($row in $given) {
                if ($null -eq $row) { continue }
                $rowTab = $row.Tab ? [string]$row.Tab : $defaultTab
                if ($Tab -and $rowTab -cne $Tab) { continue }
                if ($Group -and [string]$row.Group -cne $Group) { continue }
                if ($row.Wide -isnot [Windows.UIElement] -and
                    (!$row.Label -or $row.Label -isnot [string] -or $row.Control -isnot [Windows.UIElement])) {
                    throw '설정 행은 Label과 Control 또는 Wide가 필요합니다.'
                }
                [pscustomobject]@{ Page=$addon.Id; Tab=$rowTab; Group=[string]$row.Group; Label=$row.Label
                    Control=$row.Control; Note=[string]$row.Note; Wide=$row.Wide; Action=$row.Action; Error='' }
            })
            $rows
        } catch {
            [pscustomobject]@{ Page=$addon.Id; Tab=($Tab ? $Tab : $defaultTab); Group=$Group; Label=$addon.Title
                Control=$null; Note=''; Wide=$null; Action=$null; Error=$_.Exception.Message }
        }
    }
}

# 반차처럼 하루의 일부만인 달력 항목(AllDay = $false). 칸이 없으면 하루 종일로 본다
function Test-WtCalendarPartDay($Item) {
    $value = if ($Item -is [Collections.IDictionary]) { $Item['AllDay'] } else { $p = $Item.PSObject.Properties['AllDay']; if ($p) { $p.Value } else { $null } }
    $value -is [bool] -and -not $value
}

# 달력 출처의 의미(탭 이름 아님)와 업무시간으로 표시만 계산한다. 근무 기록은 쉬는 날보다 우선한다.
# 달력 표시. 평소 근무일 · 주말은 Kind가 비고, 업무외 → 휴가 → 휴무일 순서로 하나만 고른다.
# 쉬는 날 = 그날 업무시간 규칙(설계 15.1)의 근무 요일이 아님 · 휴무일 · 하루 종일 휴가. 반차(AllDay = $false인 휴가)는 숫자 바탕만 휴가 색이다
function Get-WtCalendarMark([datetime]$Date, [object[]]$Items) {
    $holiday = $hasLeave = $leave = $work = $over = $false
    $tips = @(foreach ($item in $Items) {
        if ($item.Date.Date -ne $Date.Date) { continue }
        if ($item.Text) { $item.Text }
        if ($item.Kind -cin 'public', 'company', 'personal') { $holiday = $true }
        elseif ($item.Kind -ceq 'leave') {
            $hasLeave = $true
            if (-not (Test-WtCalendarPartDay $item)) { $leave = $true }
        } elseif ($item.Kind -cin 'work', 'trip') { $work = $true }
        elseif ($item.Kind -ceq 'overtime') { $over = $true }
    })
    $weekday = (([int]$Date.DayOfWeek + 6) % 7) + 1
    $off = $weekday -notin @((Get-WtWorkHours -Date $Date)['work.days']) -or $holiday -or $leave
    $kind = if ($over -or ($work -and $off)) { 'over' } elseif ($hasLeave) { 'leave' } elseif ($holiday) { 'off' } else { '' }
    $look = switch ($kind) {
        'over' { @('B.Cal.Overtime.Bg', 'B.Cal.Overtime.Text') }
        'leave' { @('B.Cal.Leave.Bg', 'B.Cal.Leave.Text') }
        'off' { @('B.Status.Error.Bg', 'B.Status.Error.Text') }
        default { @('', '') }
    }
    [pscustomobject]@{ DayOff = $off; Kind = $kind; Back = $look[0]; Fore = $look[1]
        ToolTip = $tips -join "`n" }
}

# 순서대로 돌려준다. -All이 없으면 설정에서 끈 탭은 뺀다.
function Get-WtAddon {
    param([switch]$All, [string]$Id)
    $disabled = @(Get-WtSetting 'addons.disabled')
    # ID 하나를 찾을 때는 전체 정렬을 하지 않는다. 목록과 같은 활성 규칙을 적용한다.
    if ($Id) {
        foreach ($addon in $script:addons) {
            if ($addon.Id -ne $Id) { continue }
            if ($All -or $addon.Required -or $disabled -notcontains $addon.Id) { return $addon }
            return
        }
        return
    }
    $list = $script:addons | Sort-Object { $_.Order }, { $_.Id }
    if ($All) { return $list }
    $list | Where-Object { $_.Required -or $disabled -notcontains $_.Id }
}

# 표시 자료와 변경 확인은 같은 활성 출처 목록을 쓴다.
function Get-WtActiveCalendarSources([string[]]$Exclude = @()) {
    foreach ($source in @(Get-WtCalendarSource)) {
        if ($source.Id -cin $Exclude -or ($source.Page -and $source.Page -cin $Exclude)) { continue }
        if ($source.Page) {
            $addon = Get-WtAddon -Id $source.Page
            if (-not $addon -or $addon.Id -cne $source.Page) { continue }
        }
        $source
    }
}
function Get-WtCalendarStores([string[]]$Exclude = @()) {
    $names = [Collections.Generic.List[string]]::new()
    $keys = [Collections.Generic.List[string]]::new()
    foreach ($source in @(Get-WtActiveCalendarSources $Exclude)) {
        $declared = Get-WtCalendarStoreRegistration $source.Id
        if ($null -eq $declared) { return @{ Complete = $false } }
        foreach ($name in $declared.Names) { $names.Add($name) }
        $keys.Add($declared.Version.ToString([Globalization.CultureInfo]::InvariantCulture))
    }
    @{ Complete = $true; Names = $names.ToArray(); Key = ($keys -join '|') }
}
# From ~ To(그날 포함). 한 출처의 실패는 Errors에 남기고 나머지는 계속 모은다.
function Get-WtCalendarItems([datetime]$From, [datetime]$To, [string[]]$Exclude = @()) {
    $items = [Collections.Generic.List[object]]::new()
    $errors = [Collections.Generic.List[object]]::new()
    $days = [Collections.Generic.List[object]]::new()
    if ($From.Date -gt $To.Date -or -not (ConvertFrom-WtDateText (ConvertTo-WtDateText $From)) -or -not (ConvertFrom-WtDateText (ConvertTo-WtDateText $To))) {
        return [pscustomobject]@{ Success = $false; Reason = '날짜 범위를 확인하세요'; Items = @(); Days = @(); Errors = @() }
    }
    foreach ($source in @(Get-WtActiveCalendarSources $Exclude)) {
        try {
            $batch = @(& $source.CalendarItems $From.Date $To.Date)
            $accepted = [Collections.Generic.List[object]]::new()
            foreach ($entry in $batch) {
                if (-not (Test-WtRecordObject $entry) -or $entry.Date -isnot [datetime] -or -not $entry.Kind -or -not $entry.Style -or -not $entry.Id -or
                    $entry.AllDay -isnot [bool] -or (-not $entry.AllDay -and $null -eq (ConvertFrom-WtTimeText ([string]$entry.Time)))) {
                    throw '달력 표시 항목의 모양이 틀렸습니다.'
                }
                if ($entry.Date.Date -lt $From.Date -or $entry.Date.Date -gt $To.Date) { continue }
                $accepted.Add([pscustomobject]@{ Date = $entry.Date.Date; Kind = [string]$entry.Kind; Text = [string]$entry.Text; Style = [string]$entry.Style
                    AllDay = $entry.AllDay; Time = $entry.Time; Id = [string]$entry.Id; Page = $source.Page; Source = $source.Id })
            }
            $items.AddRange($accepted)
        } catch { $errors.Add([pscustomobject]@{ Source = $source.Id; Page = $source.Page; Reason = $_.Exception.Message }) }
    }
    $sorted = @($items | Sort-Object Date, @{ Expression = { -not $_.AllDay } }, Time, Source, Id -Culture 'ko-KR')
    $byDate = @{}
    foreach ($entry in $sorted) {
        $key = ConvertTo-WtDateText $entry.Date
        if (-not $byDate.ContainsKey($key)) { $byDate[$key] = [Collections.Generic.List[object]]::new() }
        $byDate[$key].Add($entry)
    }
    for ($day = $From.Date; $day -le $To.Date; $day = $day.AddDays(1)) {
        $key = ConvertTo-WtDateText $day
        $dayItems = @()
        if ($byDate.ContainsKey($key)) { $dayItems = $byDate[$key].ToArray() }
        $days.Add([pscustomobject]@{ Date = $day; Items = $dayItems })
    }
    [pscustomobject]@{ Success = $errors.Count -eq 0; Reason = $(if ($errors.Count) { '일부 출처를 읽지 못했습니다' } else { '' })
        Items = $sorted; Days = $days.ToArray(); Errors = $errors.ToArray() }
}

Export-ModuleMember -Function Get-WtRegistrationVersion, Get-WtCalendarStores, Register-WtAddon, Get-WtAddon, Get-WtCalendarItems, Get-WtHomeCards, Get-WtCalendarHost, Get-WtCalendarMark, Get-WtRelatedSource,
    Get-WtDateMenuItems, Test-WtCalendarPartDay, Invoke-WtAddonTick, Get-WtAddonTickError, Start-WtAddonTicks, Stop-WtAddonTicks, Get-WtAddonSettingRows, Get-WtQuickCapture,
    Register-WtPart, Register-WtLazyPart, Import-WtPart, Get-WtPart, Register-WtValueSource, Get-WtValueSource, Get-WtAddonHelp, Get-WtAddonShortcuts
