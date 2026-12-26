# 창 없이 고정 분포의 임시 자료를 만들고 다섯 번의 가운데 값을 찍는다.
#Requires -Version 7.6
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore
$test = New-WtTestData 'ticket-measure'

function New-MeasureData($TestFolder) {
    $dir = Join-Path $TestFolder tickets
    [void][IO.Directory]::CreateDirectory($dir)
    $rows = [Collections.Generic.List[string]]::new(10000)
    $classes = @(foreach ($axis in 1..8) {
        @{key="class$axis"; name="분류 $axis"; items=@(foreach ($k in 1..10) {
            @{id="c$axis-$k"; name="항목 $k"; removed=$false}
        })}
    })
    $checks = @('확인','접수','처리','결과')
    $templates = @(foreach ($k in 1..20) { @{id="t$k"; name="템플릿 $k"; class1=$null; class2=$null; checks=$checks; deleted=$null} })
    $roles=@(@{key='requester';name='요청자';removed=$false}; foreach ($k in 1..5) { @{key="person$k";name="역할 $k";removed=$false} })
    $contacts=@(foreach ($k in 1..2000) {
        @{id=$k.ToString('x12');name="연락처 $($k.ToString('D4'))";company="회사 $($k%80)";dept="지원팀 $($k%10)"
            role=$roles[$k%6].key;phone="내선 $k";mail="contact$k@example.invalid";note="비고 $k";deleted=$null;rev=1}
    })
    Write-WtStore ticket-contacts -Items $contacts
    $setup = @{schema=1; items=$templates; classes=$classes[0,1]; columns=$classes[2..7];people=$roles}
    [IO.File]::WriteAllText((Join-Path $TestFolder 'ticket-setup.json'),(ConvertTo-Json $setup -Depth 8 -Compress))
    $info = [ordered]@{id=''; title=''; class1=''; class2=''; requester=''; status='open'; created='2026-12-20T09:00:00+09:00'
        edited='2026-12-20T09:14:00+09:00'; due='2026-12-23'; done=$null; template=@{id='';name=''}; related=@(); files=0; rev=0; deleted=$null}
    $body = @{checks=@(foreach ($s in $checks) { @{text=$s; at=$null} }); items=@(foreach ($k in 1..5) {
        @{id="r$k"; at=$info.created; text="확인 $k"; files=@(); deleted=$null}
    })}
    $detail = (ConvertTo-Json $body -Depth 5 -Compress).Substring(1)
    for ($i=1; $i -le 10000; $i++) {
        $key = $i.ToString('D6'); $slot=($i-1)%100
        $info.id=$key; $info.title="SRV-01 확인 $key"
        $info.people=@(for ($j=0; $j -le $i%3; $j++) {
            $contact=$contacts[($i-1+137*$j)%2000]
            @{role=$roles[($j ? 1+($i+$j)%5 : 0)].key;contact=$contact.id;name=$contact.name}
        })
        $info.requester=$info.people[0].name
        $info.status=if ($slot -lt 3) {'open'} elseif ($slot -lt 5) {'hold'} else {'done'}
        $info.done=($info.status -eq 'done' ? $info.edited : $null)
        $info.class1="c1-$(1+$i%10)"; $info.class2="c2-$(1+([int][Math]::Floor($i/10))%10)"
        foreach ($axis in 3..8) { $info["class$axis"]="c$axis-$(1+$i%10)" }
        $info.due=if ($i%3) { '2026-12-' + (10+$i%20) } else { $null }
        $info.template.id="t$(1+$i%20)"; $info.template.name="템플릿 $(1+$i%20)"
        $json=ConvertTo-Json $info -Depth 4 -Compress
        $rows.Add($json)
        [IO.File]::WriteAllText((Join-Path $dir "$key.json"),('{"schema":1,"ticket":' + $json + ',' + $detail))
    }
    [IO.File]::WriteAllText((Join-Path $TestFolder 'tickets.json'),('{"schema":1,"next":10001,"items":[' + ($rows -join ',') + ']}'))
}
function Add-MeasureResult($Name, $Values, $Limit, $Unit) {
    $median = @($Values | Sort-Object)[2]
    $results.Add([pscustomobject]@{ 동작=$Name; 기준="$Limit $Unit"; 측정=('{0:0.##} {1}' -f $median,$Unit); 판정=($median -le $Limit ? 'PASS' : 'FAIL') })
}
function Get-Elapsed([scriptblock]$Action) {
    $sw=[Diagnostics.Stopwatch]::StartNew()
    & $Action
    $sw.Elapsed.TotalMilliseconds
}
function Assert-Measured($Result) {
    if (!$Result.Success) { throw $Result.Reason }
}
try {
    $results = [Collections.Generic.List[object]]::new()
    New-MeasureData $test.Data
    $reads = foreach ($round in 1..5) {
        $before = & (Get-Module Storage) { $script:storeGeneration }
        Import-Module (Join-Path $PSScriptRoot TicketContacts.psm1),(Join-Path $PSScriptRoot TicketData.psm1) -DisableNameChecking -Force
        (& (Get-Module Storage) { $script:storeGeneration }) - $before
    }
    Add-MeasureResult '모듈을 불러올 때 읽은 저장소' $reads 0 '개'
    $memory=@(); $loadTimes=@(); $views=@(); $details=@()
    $allSorted=@(); $allSearched=@(); $auto=@(); $again=@()
    $filtered=@(); $peopleSort=@(); $lookup=@(); $contactFind=@(); $contactTickets=@(); $contactCounts=@(); $usages=@(); $contactSave=@(); $personAdd=@()
    for ($round=0; $round -lt 5; $round++) {
        $data=$null
        $before=[GC]::GetTotalMemory($true)
        $sw=[Diagnostics.Stopwatch]::StartNew()
        $data=Open-WtTicketData
        $loadTimes += $sw.Elapsed.TotalMilliseconds
        $memory += ([GC]::GetTotalMemory($true)-$before)/1MB
        if ($data.Rows.Count -ne 10000 -or $data.Broken -or $data.Contacts.Count -ne 2000 -or $data.People.Count -ne 6) { throw '시험 목록을 전부 읽지 못했습니다.' }
        $views += Get-Elapsed {
            $view=Find-WtTicket $data 'SRV-01' @{status=@('open','hold')} title asc
            if ($view.Items.Count -ne 500) { throw '찾기 결과 수가 다릅니다.' }
        }
        $allSorted += Get-Elapsed {
            $view=Find-WtTicket $data '' @{} edited desc
            if ($view.Items.Count -ne 10000) { throw '전체 정렬 결과가 1만 건이 아닙니다.' }
        }
        $allSearched += Get-Elapsed {
            $view=Find-WtTicket $data 'SRV-01' @{} title asc
            if ($view.Items.Count -ne 10000) { throw '전체 검색 결과가 1만 건이 아닙니다.' }
        }
        $auto += Get-Elapsed {
            $view=Find-WtTicket $data -Auto
            if ($view.Items.Count -ne 10000 -or !$view.Items[0].due -or $view.Items[499].due -or !$view.Items[500].done) {
                throw '자동 정렬 묶음이 다릅니다.'
            }
        }
        $details += Get-Elapsed {
            $one=Open-WtTicketDetail $data '000001'
            if ($one.Checks.Count -ne 4 -or $one.Items.Count -ne 5) { throw '상세 자료가 다릅니다.' }
        }
        $filtered += Get-Elapsed {
            $view=Find-WtTicket $data '연락처' @{person='000000000001'} person1 asc
            if ($view.Items.Count -lt 5 -or $view.Items.Count -gt 15) { throw '사람 조건 결과가 다릅니다.' }
        }
        $peopleSort += Get-Elapsed {
            $view=Find-WtTicket $data '연락처' @{} requester asc
            if ($view.Items.Count -ne 10000 -or $view.Items[0].requester -ne '연락처 0001') { throw '사람 정렬 결과가 다릅니다.' }
        }
        $lookup += Get-Elapsed {
            $matches=@(Find-WtTicketContact $data '팀')
            if ($matches.Count -ne 2000) { throw '연락처를 전부 찾지 못했습니다.' }
        }
        # 연락처 목록: 모두 걸리는 글과 같은 값이 많은 열이 가장 오래 걸린다
        $contactFind += Get-Elapsed {
            $view=@(Get-WtTicketContacts $data 'contact' @{} company asc)
            if ($view.Count -ne 2000 -or $view[0].Tickets) { throw '연락처 목록을 전부 찾지 못했습니다.' }
        }
        $contactCounts += Get-Elapsed { $counts=Get-WtTicketContactCounts $data; if ($counts.Count -ne 2000) { throw '연락처별 티켓 수가 다릅니다.' } }
        $usages += Get-Elapsed { $usage=Get-WtTicketRoleUsage $data requester; if ($usage.Tickets -ne 10000 -or !$usage.Contacts) { throw '컬럼을 쓰는 곳의 수가 다릅니다.' } }
        $counts=Get-WtTicketContactCounts $data
        $contactTickets += Get-Elapsed {
            $view=@(Get-WtTicketContacts $data '비고' @{company=@('회사 1','회사 2');dept=@("회사 1`n지원팀 1","회사 2`n지원팀 2")} tickets desc $counts)
            if ($view.Count -ne 50 -or !$view[0].Tickets) { throw '연락처 조건과 티켓 수 정렬 결과가 다릅니다.' }
        }
    }
    Add-MeasureResult '목록 읽기' $loadTimes 400 'ms'
    Add-MeasureResult '목록 읽기 뒤 메모리 증가' $memory 40 'MB'
    Add-MeasureResult '찾기 · 필터 · 정렬' $views 60 'ms'
    Add-MeasureResult '필터 없음 1만 건 정렬 (edited desc)' $allSorted 60 'ms'
    Add-MeasureResult '필터 없음 1만 건 검색 · 정렬' $allSearched 60 'ms'
    Add-MeasureResult '8컬럼 자동 정렬' $auto 60 'ms'
    Add-MeasureResult '상세 읽기' $details 50 'ms'
    Add-MeasureResult '사람 이름 찾기 · 사람 조건 · 사람 컬럼 정렬' $filtered 60 'ms'
    Add-MeasureResult '사람 이름 찾기 · 1만 건 사람 컬럼 정렬' $peopleSort 60 'ms'
    Add-MeasureResult '연락처 이름 찾기' $lookup 15 'ms'
    Add-MeasureResult '연락처 목록 찾기 · 2,000명 정렬' $contactFind 15 'ms'
    Add-MeasureResult '연락처 목록 찾기 · 조건 · 티켓 수 정렬' $contactTickets 15 'ms'
    Add-MeasureResult '연락처별 티켓 수 세기 (티켓 컬럼을 켰을 때 한 번)' $contactCounts 60 'ms'
    Add-MeasureResult '사람 컬럼을 쓰는 곳 세기 (컬럼 편집 창)' $usages 60 'ms'
    $check=@(); $record=@(); $create=@()
    foreach ($round in 1..5) {
        [void](Open-WtTicketDetail $data 1)
        $check += Get-Elapsed { Assert-Measured (Set-WtTicketCheck $data 1 0 ($round%2 -eq 1)) }
        Wait-WtTestWrites
        $record += Get-Elapsed { Assert-Measured (Set-WtTicketRecord $data 1 add '확인') }
        Wait-WtTestWrites
        $cache=$data.ListSource.Text
        Assert-Measured (Set-WtTicketFields $data 1 @{title="수정-$round";class8='c8-9'})
        $again += Get-Elapsed {
            $view=Find-WtTicket $data "수정-$round" @{class8=@('c8-9')} -Auto
            if ($view.Items.Count -ne 1 -or ![object]::ReferenceEquals($cache,$data.ListSource.Text)) { throw '한 행 검색 갱신 실패' }
        }
        Wait-WtTestWrites
        $cache=$null
        $create += Get-Elapsed { Assert-Measured (New-WtTicket $data @{title="추가 $round"}) }
        Wait-WtTestWrites
        if (@(Get-WtDataUnsaved).Count) { throw '측정 중 저장에 실패했습니다.' }
    }
    Add-MeasureResult '체크 후 반환' $check 30 'ms'
    Add-MeasureResult '기록 추가 후 반환' $record 30 'ms'
    Add-MeasureResult '수정 직후 재검색 · 8번째 분류 · 자동 정렬' $again 60 'ms'
    Add-MeasureResult '새 티켓 후 반환' $create 50 'ms'
    foreach ($round in 1..5) {
        $contactSave += Get-Elapsed { Assert-Measured (Set-WtTicketContact $data edit '000000000001' @{name="연락처 수정 $round"}) }
        Wait-WtTestWrites
        [void](Open-WtTicketDetail $data $round)
        $personAdd += Get-Elapsed { Assert-Measured (Set-WtTicketPerson $data $round add -Role person1 -Contact '000000000001') }
        Wait-WtTestWrites
        if (@(Get-WtDataUnsaved).Count) { throw '측정 중 저장에 실패했습니다.' }
    }
    Add-MeasureResult '연락처 저장 후 반환' $contactSave 30 'ms'
    Add-MeasureResult '사람 한 줄 추가 후 반환' $personAdd 30 'ms'
    $results | Format-Table -AutoSize | Out-Host
    if ($results.판정 -contains 'FAIL') { exit 1 }
} finally { Wait-WtTestWrites; Remove-WtTestData $test }
