# @wt-addon {"id":"home","title":"홈","icon":59407,"group":"일과","order":0,"eager":true,"styles":["Base"]}
# 홈은 등록 목록만 모은다. 다른 탭 함수나 저장소를 직접 부르지 않는다.
$ErrorActionPreference = 'Stop'
$script:layout = $null
$script:month = [datetime]::new([datetime]::Today.Year, [datetime]::Today.Month, 1)

function New-WtHomeView {
    $script:layout = New-WtHomeLayout
    $script:layout.Links = @{ Root=$script:layout.Root; Card=(New-WtCard) }
    $script:layout.Root
}

function New-WtHomeCalendar {
    $first = [datetime]::new($script:month.Year, $script:month.Month, 1)
    $start = $first.AddDays(-[int]$first.DayOfWeek)
    $calendar = Get-WtCalendarItems -From $start -To $start.AddDays(41)
    $script:layout.Mini=New-WtMiniCalendar -Month $first -Calendar $calendar -Reuse $script:layout.Mini -OnMonth {
        param($Month)
        $script:month = $Month
        Update-WtHomeView
    }
    $script:layout.Mini
}

function Update-WtHomeView {
    # 파일 대상의 삭제와 복귀, 사용 기록 만료는 저장소 쓰기 없이도 바뀐다.
    Invoke-WtCachedView $script:layout.Links ([datetime]::Now.ToString('HHmm')) -Refresh {
        try { [void](New-WtShortcutCard @(Get-WtShortcuts) -Reuse $script:layout.Links.Card -OnChange { Update-WtHomeView }) }
        catch { Write-Warning "바로 가기 갱신 실패 $($_.Exception.Message)" }
    }
    $sources=Get-WtCalendarStores
    $key="$($script:month.Ticks)|$($sources.Key)"
    Invoke-WtCachedView $script:layout $key -Force:(!$sources.Complete) -Refresh {
        $script:layout.Title.Text = Format-WtDate ([datetime]::Today) -Kind text
        $script:layout.Head.Children.Clear(); $script:layout.Main.Children.Clear(); $script:layout.Side.Children.Clear()
        $script:layout.Links.Card.ClearValue([Windows.FrameworkElement]::MarginProperty)
        $cards = @(
            [pscustomobject]@{ Id = 'home-shortcuts'; HomeSlot = 'main'; HomeOrder = 20; HomeCard = { $script:layout.Links.Card } }
            [pscustomobject]@{ Id = 'home-calendar'; HomeSlot = 'side'; HomeOrder = 10; HomeCard = { New-WtHomeCalendar } }
        ) + @(Get-WtHomeCards)
        foreach ($card in @($cards | Sort-Object HomeSlot, HomeOrder, Id)) {
            $column = switch ($card.HomeSlot) { 'head' { $script:layout.Head } 'side' { $script:layout.Side } default { $script:layout.Main } }
            try {
                foreach ($element in @(& $card.HomeCard)) {
                    if ($element -is [System.Windows.UIElement]) {
                        [System.Windows.Controls.DockPanel]::SetDock($element, 'Top')
                        [void](Add-WtChild $column $element)
                    }
                }
            } catch { Write-Warning "홈 카드: $($_.Exception.Message)" }
        }
    }
}

Register-WtAddon -Id 'home' -Title '홈' -Icon 0xE80F -Group '일과' -Order 0 -Required -IsHome `
    -NewView { New-WtHomeView } `
    -Refresh { param($view) Update-WtHomeView } -Help '오늘 일정과 바로 가기, 작은 달력을 보여 줍니다.'

Export-ModuleMember -Function @()
