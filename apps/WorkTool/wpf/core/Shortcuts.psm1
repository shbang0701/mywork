# 연 기록 · 홈 고정. shortcuts.json schema 1. 탭 연결은 Addons의 등록 목록만 거친다.
# items: id, page, key, title, sub, icon, uses(앱 시각 배열), pinned, pinOrder, created, updated.
# 모르는 칸 · 깨진 항목도 그대로 남긴다. 디스크 실패 보유 · 재시도는 저장 모듈이 맡는다.
$ErrorActionPreference = 'Stop'

function Test-WtShortcutItem($Item) {
    (Test-WtRecordObject $Item) -and $Item.page -is [string] -and $Item.page -and
        $Item.key -is [string] -and $Item.key -and $Item.title -is [string] -and
        $Item.pinned -is [bool] -and (Get-WtField $Item 'uses') -is [array] -and
        (-not $Item.pinned -or $null -ne (ConvertFrom-WtWhole $Item.pinOrder 1 ([long]::MaxValue)))
}

function Get-WtShortcutUses($Item, [DateTimeOffset]$Now) {
    $cutoff = $Now.AddDays(-30)
    $uses = [Collections.Generic.List[string]]::new()
    $last = -1L
    $ordered = $true
    foreach ($stamp in @($Item.uses)) {
        $time = ConvertFrom-WtStamp ([string]$stamp)
        if ($null -eq $time -or $time -lt $cutoff -or $time -gt $Now) { continue }
        if ($time.UtcTicks -le $last) { $ordered = $false }
        $last = $time.UtcTicks
        $uses.Add([string]$stamp)
    }
    # 앱이 시간순으로 덧붙인 기록은 다시 해석하거나 정렬할 필요가 없다.
    if (-not $ordered) { $uses | Sort-Object { (ConvertFrom-WtStamp $_).UtcTicks } | Select-Object -Last 200; return }
    if ($uses.Count -gt 200) { $uses.RemoveRange(0, $uses.Count - 200) }
    $uses
}

function Edit-WtShortcut {
    param([string]$Page, [string]$Key, [string]$Title, [string]$Sub, [int]$Icon, [switch]$Use, [bool]$Pinned)
    if (-not $Page -or -not $Key) { return $false }
    $store = Open-WtStore -Name 'shortcuts' -Schema 1
    if ($store.State -notin 'ok', 'missing') { return $false }
    $items = $store.Items.Clone()
    $item = $null
    $matched = $false
    for ($i = 0; $i -lt $items.Count; $i++) {
        $entry = $items[$i]
        if ($entry.page -cne $Page -or $entry.key -cne $Key) { continue }
        $matched = $true
        if (Test-WtShortcutItem $entry) {
            $item = $items[$i] = Copy-WtItem $entry
            break
        }
    }
    $now = [DateTimeOffset]::Now
    $at = Get-WtStamp $now
    if (-not $item) {
        # 같은 키의 읽을 수 없는 항목은 덮어쓰지 않는다.
        if ($matched) { return $false }
        $item = [pscustomobject]@{ id = New-WtId; page = $Page; key = $Key; title = $Title; sub = $Sub; icon = $Icon
            uses = @(); pinned = $false; pinOrder = $null; created = $at; updated = $at }
        $items += ,$item
    }
    Set-WtField $item 'title' $Title
    Set-WtField $item 'sub' $Sub
    Set-WtField $item 'icon' $Icon
    Set-WtField $item 'updated' $at
    $uses = @(Get-WtShortcutUses $item $now)
    if ($Use) { $uses = $uses.Count -eq 200 ? ($uses[1..199] + $at) : ($uses + $at) }
    else {
        if ($Pinned -and -not $item.pinned) {
            $last = [long]0
            foreach ($entry in $items) {
                $order = ConvertFrom-WtWhole (Get-WtField $entry 'pinOrder') 1 ([long]::MaxValue)
                if ($null -ne $order -and $order -gt $last) { $last = $order }
            }
            Set-WtField $item 'pinOrder' ($last + 1)
        }
        Set-WtField $item 'pinned' $Pinned
    }
    Set-WtField $item 'uses' $uses
    try { [void](Save-WtStore -Store $store -Items $items -Deferred:$Use); return $true }
    catch { Write-Warning "바로 가기 저장: $($_.Exception.Message)"; return $false }
}

function Add-WtUse {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$Title,
        [string]$Sub = '', [int]$Icon = 0xE8A5)
    [void](Edit-WtShortcut -Page $Page -Key $Key -Title $Title -Sub $Sub -Icon $Icon -Use)
}

function Set-WtHomePin {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key, [Parameter(Mandatory)][string]$Title,
        [string]$Sub = '', [int]$Icon = 0xE8A5, [Parameter(Mandatory)][bool]$Pinned)
    [void](Edit-WtShortcut -Page $Page -Key $Key -Title $Title -Sub $Sub -Icon $Icon -Pinned $Pinned)
}

function Test-WtHomePin {
    param([Parameter(Mandatory)][string]$Page, [Parameter(Mandatory)][string]$Key)
    $store = Open-WtStore -Name 'shortcuts' -Schema 1
    @($store.Items | Where-Object { (Test-WtShortcutItem $_) -and $_.page -ceq $Page -and $_.key -ceq $Key -and $_.pinned }).Count -gt 0
}

function Get-WtShortcuts {
    param([ValidateRange(1, 200)][int]$Max = 8)
    Invoke-WtReadAction {
        $store = Open-WtStore -Name 'shortcuts' -Schema 1
        $now = [DateTimeOffset]::Now
        $cutoff = $now.AddDays(-30)
        $enabled = [System.Collections.Generic.Dictionary[string, hashtable]]::new([StringComparer]::Ordinal)
        foreach ($addon in @(Get-WtAddon)) { $enabled[$addon.Id] = $addon }
        $candidates = foreach ($item in $store.Items) {
            if (-not (Test-WtShortcutItem $item) -or -not $enabled.ContainsKey($item.page)) { continue }
            $useCount = 0
            $lastTicks = [long]0
            foreach ($stamp in @($item.uses)) {
                $time = ConvertFrom-WtStamp ([string]$stamp)
                if ($null -ne $time -and $time -ge $cutoff -and $time -le $now) {
                    $ticks = $time.UtcTicks
                    if ($useCount -eq 0 -or $ticks -gt $lastTicks) { $lastTicks = $ticks }
                    $useCount++
                }
            }
            if (-not $item.pinned -and -not $useCount) { continue }
            [pscustomobject]@{ Page = $item.page; Key = $item.key; Title = $item.title; Sub = [string]$item.sub; Icon = $item.icon
                Pinned = $item.pinned; Count = $useCount; PinOrder = ($item.pinned ? $item.pinOrder : 0); Last = $lastTicks }
        }
        $rank = @(@{ Expression = 'Pinned'; Descending = $true }, 'PinOrder',
            @{ Expression = 'Count'; Descending = $true }, @{ Expression = 'Last'; Descending = $true })
        $valid = [Collections.Generic.List[object]]::new()
        foreach ($row in ($candidates | Sort-Object -Property $rank -Culture 'ko-KR')) {
            # 마지막 자리와 동점인 후보까지 현재 이름을 확인해야 이름순이 바뀌지 않는다.
            if ($valid.Count -ge $Max) {
                $last = $valid[-1]
                if ($row.Pinned -ne $last.Pinned -or $row.PinOrder -ne $last.PinOrder -or
                    $row.Count -ne $last.Count -or $row.Last -ne $last.Last) { break }
            }
            $addon = $enabled[$row.Page]
            try { if ($addon.ShortcutExists -and -not (& $addon.ShortcutExists $row.Key)) { continue } } catch { continue }
            if ($addon.ShortcutTitle) {
                try { $named = @(& $addon.ShortcutTitle $row.Key)[-1]; if ($named -is [string] -and $named) { $row.Title = $named } } catch { }
            }
            $valid.Add($row)
        }
        $valid | Sort-Object -Property ($rank + 'Title', 'Page', 'Key') -Culture 'ko-KR' |
            Select-Object -First $Max -Property Page, Key, Title, Sub, Icon, Pinned, Count
    }
}

Export-ModuleMember -Function Add-WtUse, Set-WtHomePin, Test-WtHomePin, Get-WtShortcuts
