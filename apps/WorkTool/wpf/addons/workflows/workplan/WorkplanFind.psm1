# 작업계획서의 찾아 바꾸기 막대: 지금 계획서의 모든 칸(3개 탭, 표, 접힌 확장 항목)에서 찾고 하나씩, 모두 바꾼다.
# 찾기와 바꾸기 계산은 WorkplanData.psm1(저장한 글 기준, 자리표 안은 건드리지 않는다), 찾은 자리를 칠하고 그 자리로 가는 것은 WorkplanForm.psm1(Show-WtPlanTarget),
# 계획서를 바꾸는 것은 Workplan.psm1이 한다(On). 막대의 모양은 메모와 같은 것(Ui.psm1의 New-WtFindBar)을 쓴다.
#   New-WtPlanFind -On @{ Plan { 지금 계획서 }, Blocked { 바꿀 수 없는 이유 }, Close { 열린 칸을 닫고 저장 }, Apply { param($Result, $Text) }, Toggle { param($Open) } }
#   Open-WtPlanFind [-Replace] [-Text] [-Key], Close-WtPlanFind, Move-WtPlanFind [-Back], Request-WtPlanFind, Invoke-WtPlanFindKey
# 찾는 동안 칸은 열지 않고 보기만 한다. 열린 칸이 있으면 먼저 닫아 저장한다(찾은 자리는 저장한 글의 자리다).
# 계획서가 바뀌면 찾은 자리는 옛것이다: 다시 찾고, 바꾸기 직전에도 지금 계획서로 찾은 것인지 본다.

$ErrorActionPreference = 'Stop'

Register-WtSettingDefault 'workplan.find.case' $false
Register-WtSettingDefault 'workplan.find.regex' $false

$script:find = $null
$script:waitMs = 120      # 이만큼 멈춘 뒤 마지막 글로 찾는다
$script:settingHandler = $false

function New-WtPlanFind([hashtable]$On) {
    if ($script:find) { $script:find.Timer.Stop() }
    $find = New-WtFindBar 'workplan.find' 'Plan-Find'
    Set-WtStyle $find.Rows 'Plan.FindRows'
    foreach ($pair in @($find.Query, '찾을 글'), @($find.Replace, '바꿀 글')) { [System.Windows.Automation.AutomationProperties]::SetName($pair[0], $pair[1]) }
    [System.Windows.Automation.AutomationProperties]::SetLiveSetting($find.Count, 'Polite')
    $find.On = $On
    $find.Hits = @(); $find.At = -1        # 찾은 자리와 지금 자리(-1이면 없음)
    $find.Anchor = $null                   # 여기부터 찾는다: @{ Key; Line; Start }
    $find.Seen = $null                     # 마지막으로 찾은 계획서(바뀌었는지 가려낸다)
    $find.Asked = $false
    $script:find = $find
    $find.Timer = [System.Windows.Threading.DispatcherTimer]::new()
    $find.Timer.Interval = [TimeSpan]::FromMilliseconds($script:waitMs)
    $find.Timer.Add_Tick({ Complete-WtPlanFindTyping })
    $find.Close.Add_Click({ [void](Close-WtPlanFind) })
    $find.Next.Add_Click({ Move-WtPlanFind })
    $find.Prev.Add_Click({ Move-WtPlanFind -Back })
    $find.One.Add_Click({ Invoke-WtPlanReplace })
    $find.All.Add_Click({ Invoke-WtPlanReplace -All })
    $find.Query.Add_TextChanged({ $script:find.Timer.Stop(); $script:find.Timer.Start() })
    $find.Query.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Move-WtPlanFind -Back:([bool]((Get-WtKeyModifiers) -band [System.Windows.Input.ModifierKeys]::Shift)) } })
    $find.Replace.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { $e.Handled = $true; Invoke-WtPlanReplace } })
    $find.Bar.Add_PreviewKeyDown({
            param($s, $e)
            $key = if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key }
            if (Invoke-WtFindOptionKey $script:find $key (Get-WtKeyModifiers)) { $e.Handled = $true }
        })
    if (-not $script:settingHandler) {
        $script:settingHandler = $true
        Register-WtSettingHandler {
            param($key, $value)
            if ($key -notin 'workplan.find.case', 'workplan.find.regex' -or -not $script:find) { return }
            $button = if ($key -ceq 'workplan.find.case') { $script:find.Case } else { $script:find.Regex }
            if ($button.IsChecked -ne [bool]$value) {
                $button.Tag.Syncing = $true
                try { $button.IsChecked = [bool]$value } finally { $button.Tag.Syncing = $false }
            }
            if (Test-WtPlanFindOpen) { Update-WtPlanFind -Here }
        }
    }
    $find.Bar
}

function Test-WtPlanFindOpen { [bool]($script:find -and $script:find.Bar.Visibility -eq 'Visible') }
function Invoke-WtPlanFindOn([string]$Name, [object[]]$Arguments) { & $script:find.On[$Name] @Arguments }

# -Text: 고른 글이 있으면 찾을 글로. -Key: 이 칸부터 찾는다
function Open-WtPlanFind([switch]$Replace, [string]$Text = '', [string]$Key = '') {
    $find = $script:find
    if (-not $find -or -not (Invoke-WtPlanFindOn 'Plan')) { return $false }
    Invoke-WtPlanFindOn 'Close'
    $opened = -not (Test-WtPlanFindOpen)
    $find.Bar.Visibility = 'Visible'
    if ($opened) { Invoke-WtPlanFindOn 'Toggle' $true }
    $find.ReplaceRow.Visibility = if ($Replace) { 'Visible' } elseif ($opened) { 'Collapsed' } else { $find.ReplaceRow.Visibility }
    if ($Key) { $find.Anchor = @{ Key = $Key; Line = 0; Start = 0 } }
    if ($Text -and (-not $Replace -or -not $find.Query.Text)) { $find.Query.Text = $Text }
    $find.Timer.Stop()
    if ($find.Query.Text) { Update-WtPlanFind -Here } else { Update-WtPlanFind }
    [void]$find.Query.Focus()
    $find.Query.SelectAll()
    $true
}

# 닫고 지금 자리의 칸(없으면 찾기 시작한 칸)으로 포커스를 돌려준다. 열려 있지 않았으면 $false
function Close-WtPlanFind {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen)) { return $false }
    $find.Timer.Stop()
    $had = $find.Bar.IsKeyboardFocusWithin
    $key = if ($find.At -ge 0) { $find.Hits[$find.At].Key } elseif ($find.Anchor) { $find.Anchor.Key } else { '' }
    $find.Bar.Visibility = 'Collapsed'
    $find.Hits = @(); $find.At = -1; $find.Seen = $null
    Set-WtPlanFormFound @() -1
    Invoke-WtPlanFindOn 'Toggle' $false
    if ($had) { Set-WtPlanCellFocus $key }
    $true
}

# 계획서를 바꿔 열었다: 처음부터 다시 찾는다
function Reset-WtPlanFind {
    if (-not $script:find) { return }
    $script:find.Anchor = $null; $script:find.At = -1; $script:find.Hits = @()
    if (-not (Test-WtPlanFindOpen)) { return }
    if (Invoke-WtPlanFindOn 'Plan') { Update-WtPlanFind } else { [void](Close-WtPlanFind) }
}

# 계획서가 바뀌었다(고침, 실행 취소, 다른 곳에서 바뀐 것): 한가할 때 다시 찾는다. 보던 자리가 그대로면 그 자리에 있는다
function Request-WtPlanFind {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen) -or $find.Asked) { return }
    $find.Asked = $true
    [void]$find.Bar.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{
            $script:find.Asked = $false
            if (-not (Test-WtPlanFindOpen) -or [object]::ReferenceEquals((Invoke-WtPlanFindOn 'Plan'), $script:find.Seen)) { return }
            try { Update-WtPlanFind } catch { Show-WtError $_ '찾기' }
        })
}

# 치던 글로 찾기를 마친다(아직 기다리는 중이면)
function Complete-WtPlanFindTyping {
    if (-not $script:find.Timer.IsEnabled) { return }
    $script:find.Timer.Stop()
    try { Update-WtPlanFind -Here } catch { Show-WtError $_ '찾기' }
}

# 다시 찾는다. -Here: 시작 자리(찾던 자리, 보던 칸)부터 첫 곳을 지금 자리로 하고 보인다. 아니면 지금 자리가 남아 있을 때만 지킨다
function Update-WtPlanFind([switch]$Here) {
    $find = $script:find
    $plan = Invoke-WtPlanFindOn 'Plan'
    $now = if ($find.At -ge 0 -and $find.At -lt $find.Hits.Count) { $find.Hits[$find.At] }
    if ($now) { $find.Anchor = @{ Key = $now.Key; Line = $now.Line; Start = $now.Start } }
    $find.Seen = $plan
    $find.At = -1
    $problem = ''
    try { $find.Hits = if ($plan) { Find-WtWorkplanText $plan $find.Query.Text -CaseSensitive:($find.Case.IsChecked -eq $true) -RegexMode:($find.Regex.IsChecked -eq $true) } else { @() } }
    catch {
        $problem = Get-WtFindProblem $_.Exception
        if (-not $problem) { throw }
        $find.Hits = @()
    }
    if ($find.Hits.Count -and $find.Anchor) {
        if ($Here) { $find.At = Get-WtPlanFindFrom $plan $find.Anchor }
        elseif ($now) { for ($i = 0; $i -lt $find.Hits.Count; $i++) { $hit = $find.Hits[$i]; if ($hit.Key -ceq $now.Key -and $hit.Line -eq $now.Line -and $hit.Start -eq $now.Start) { $find.At = $i; break } } }
    } elseif ($find.Hits.Count -and $Here) { $find.At = 0 }
    Show-WtPlanFind $problem -Scroll:$Here
}

# 그 자리와 같거나 뒤인 첫 곳. 없으면 처음으로 돌아간다
function Get-WtPlanFindFrom($Plan, $Anchor) {
    $rank = @{}
    foreach ($key in (Get-WtWorkplanFindKeys $Plan)) { $rank[$key] = $rank.Count }
    $mine = if ($rank.ContainsKey($Anchor.Key)) { $rank[$Anchor.Key] } else { 0 }
    for ($i = 0; $i -lt $script:find.Hits.Count; $i++) {
        $hit = $script:find.Hits[$i]
        $other = $rank[$hit.Key]
        if ($other -gt $mine -or ($other -eq $mine -and ($hit.Line -gt $Anchor.Line -or ($hit.Line -eq $Anchor.Line -and $hit.Start -ge $Anchor.Start)))) { return $i }
    }
    0
}

# 개수, 단추, 본문의 표시를 지금 상태로. -Text: 개수 자리에 둘 글(「n개 바꿈」)
function Show-WtPlanFind([string]$Problem = '', [string]$Text = '', [switch]$Scroll) {
    $find = $script:find
    $find.Total = $find.Hits.Count
    Set-WtFindBarError $find $Problem
    Update-WtFindBarButtons $find (Invoke-WtPlanFindOn 'Blocked')
    if (-not $Problem) {
        $find.Count.Text = if (-not $find.Query.Text) { '' } elseif ($Text) { $Text } elseif (-not $find.Total) { '0개' } elseif ($find.At -ge 0) { "$($find.At + 1) / $($find.Total)" } else { "$($find.Total)개" }
    }
    Set-WtPlanFormFound $find.Hits $find.At
    if ($Scroll -and $find.At -ge 0) { $hit = $find.Hits[$find.At]; [void](Show-WtPlanTarget $hit.Key -At @{ Line = $hit.Line; Offset = $hit.Start } -Look) }
}

# 다음(-Back이면 이전) 곳으로. 끝이면 처음으로 돌아간다
function Move-WtPlanFind([switch]$Back) {
    $find = $script:find
    if (-not (Test-WtPlanFindOpen)) { return }
    Invoke-WtPlanFindOn 'Close'
    $typing = $find.Timer.IsEnabled
    Complete-WtPlanFindTyping
    if (-not [object]::ReferenceEquals((Invoke-WtPlanFindOn 'Plan'), $find.Seen)) { Update-WtPlanFind }
    $n = $find.Hits.Count
    if (-not $n) { return }
    # 치던 글로 막 찾았으면 그 첫 곳이 이번 것이다
    if ($find.At -lt 0) { $find.At = if ($find.Anchor) { Get-WtPlanFindFrom $find.Seen $find.Anchor } elseif ($Back) { $n - 1 } else { 0 } }
    elseif (-not $typing) { $find.At = ($find.At + $(if ($Back) { $n - 1 } else { 1 })) % $n }
    Show-WtPlanFind -Scroll
}

# 지금 자리를 바꾸고 다음으로(-All이면 모두)
function Invoke-WtPlanReplace([switch]$All) {
    $find = $script:find
    try {
        if (-not (Test-WtPlanFindOpen)) { return }
        Invoke-WtPlanFindOn 'Close'
        Complete-WtPlanFindTyping
        $plan = Invoke-WtPlanFindOn 'Plan'
        if (-not [object]::ReferenceEquals($plan, $find.Seen)) { Update-WtPlanFind }
        if (-not $plan -or $find.Error -or (Invoke-WtPlanFindOn 'Blocked')) { return }
        if ($find.ReplaceRow.Visibility -ne 'Visible' -or -not $find.Hits.Count) { return }
        $regexMode = $find.Regex.IsChecked -eq $true
        $text = if ($regexMode) { ConvertTo-WtRegexReplacement $find.Replace.Text } else { $find.Replace.Text }
        if ($All) {
            $result = Set-WtWorkplanText $plan @($find.Hits) $text -RegexMode:$regexMode
            $notice = "$($result.Changed)곳을 바꿨습니다."
            if ($result.Skipped) { $notice += " 자리표가 되거나 깨지는 $($result.Skipped)곳은 그대로 두었습니다." }
            # 곧 다시 그릴 칸이라 표시는 먼저 거둔다
            Set-WtPlanFormFound @() -1
            if ($result.Changed -or $result.Skipped) { Invoke-WtPlanFindOn 'Apply' $result, $notice }
            $find.At = -1; $find.Anchor = $null
            Update-WtPlanFind
            Show-WtPlanFind -Text "$($result.Changed)개 바꿈"
            return
        }
        # 아직 지금 자리가 없으면 먼저 찾아 보인다
        if ($find.At -lt 0) { Move-WtPlanFind; return }
        $hit = $find.Hits[$find.At]
        $result = Set-WtWorkplanText $plan @($hit) $text -RegexMode:$regexMode
        $length = $hit.Length
        if ($result.Skipped) { Invoke-WtPlanFindOn 'Apply' $result, '바꾸면 자리표가 되거나 깨져서 그대로 두었습니다.' }
        else {
            $length = (Get-WtPlanFindInsert $hit $text $regexMode).Length
            if ($result.Changed) { Invoke-WtPlanFindOn 'Apply' $result, '' }
        }
        $find.At = -1
        $find.Anchor = @{ Key = $hit.Key; Line = $hit.Line; Start = $hit.Start + $length }
        Update-WtPlanFind -Here
    } catch { Show-WtError $_ '바꾸기' }
}
function Get-WtPlanFindInsert($Hit, [string]$Text, [bool]$RegexMode) { ($(if ($RegexMode) { $Hit.Match.Result($Text) } else { $Text })).Replace("`r`n", ' ') }

# 막대의 키: Ctrl+F, Ctrl+H, F3, Shift+F3, Esc. 처리했으면 $true. -Text, -Key: 열 때 쓸 고른 글과 칸
function Invoke-WtPlanFindKey($Key, $Modifiers, [string]$Text = '', [string]$CellKey = '') {
    $none = $Modifiers -eq [System.Windows.Input.ModifierKeys]::None
    $shift = $Modifiers -eq [System.Windows.Input.ModifierKeys]::Shift
    if ($Modifiers -eq [System.Windows.Input.ModifierKeys]::Control -and $Key -in 'F', 'H') { return Open-WtPlanFind -Replace:($Key -eq 'H') -Text $Text -Key $CellKey }
    if ($Key -eq 'F3' -and ($none -or $shift)) {
        if ((Test-WtPlanFindOpen) -and $script:find.Query.Text) { Move-WtPlanFind -Back:$shift; return $true }
        return Open-WtPlanFind -Text $Text -Key $CellKey
    }
    if ($Key -eq 'Escape' -and $none) { return Close-WtPlanFind }
    $false
}

Export-ModuleMember -Function New-WtPlanFind, Test-WtPlanFindOpen, Open-WtPlanFind, Close-WtPlanFind, Reset-WtPlanFind, Request-WtPlanFind, Move-WtPlanFind, Invoke-WtPlanFindKey
