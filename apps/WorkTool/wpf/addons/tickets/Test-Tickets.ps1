# 화면 없이 고정 시험 자료로 자료 계약과 다시 읽은 결과를 확인한다.
#Requires -Version 7.6
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot TicketContacts.psm1),(Join-Path $PSScriptRoot TicketData.psm1) -DisableNameChecking -Force
$at='2026-12-20T09:00:00+09:00'
$later='2026-12-21T09:14:00+09:00'
$fixture=Join-Path $PSScriptRoot 'fixtures/index-v1.json'
$failures=[Collections.Generic.List[string]]::new()
function Confirm-Change($Result) {
    if (!$Result.Success) { throw "$($Result.Reason) $($Result.Detail)" }
    $Result.Value
}
function Test-Refused($Result) { !$Result.Success -and $Result.Reason -match '습니다' }
function Invoke-TicketCase([string]$Name,[scriptblock]$Check,[switch]$Legacy) {
    $test=New-WtTestData 'tickets'
    try {
        if ($Legacy) {
            $oldClasses=@(@{key='class1';name='구분';items=@()},@{key='class2';name='종류';items=@(
                foreach ($label in '요청','장애','작업','문의') { @{id=(New-WtId);name=$label;removed=$false} }
            )})
            Write-WtStore ticket-setup -Items @() -Extra @{classes=$oldClasses}
        }
        $data=Open-WtTicketData; & $Check; Wait-WtTestWrites
        if (@(Get-WtDataUnsaved).Count) { throw '보류된 쓰기가 있습니다.' }
    } catch { $failures.Add("$Name — $($_.Exception.Message) ($($_.InvocationInfo.ScriptLineNumber))"); Write-Host "FAIL $($failures[-1])" }
    finally { Wait-WtTestWrites; Remove-WtTestData $test }
}
Invoke-TicketCase '번호와 상태' {
    Assert-WtTest '신규 목록은 missing, 기본 설정은 자동 초기화' ($data.Store.State -eq 'missing' -and $data.Setup.State -eq 'ok')
    $a=Confirm-Change (New-WtTicket $data @{title='  SRV-01  '} -At $at)
    Assert-WtTest '처음 번호와 생성 기본값, 제목 앞뒤 빈칸' ($a.id -ceq '000001' -and $a.title -ceq 'SRV-01' -and $a.created -ceq $at -and $a.status -ceq 'open')
    foreach ($status in 'hold','open','done','hold','done','open','hold','done') {
        $row=Confirm-Change (Set-WtTicketStatus $data 1 $status $later)
        Assert-WtTest "상태 이동 $status · 수정일과 완료일" ($row.status -ceq $status -and $row.edited -ceq $later -and
            (($status -eq 'done' -and $row.done -ceq $later) -or ($status -ne 'done' -and $null -eq $row.done)))
    }
    Assert-WtTest '같은 상태 · 모르는 상태로 갈 수 없다' (
        (Test-Refused (Set-WtTicketStatus $data 1 done)) -and (Test-Refused (Set-WtTicketStatus $data 1 other)))
    [void](Confirm-Change (Set-WtTicketDeleted $data 1))
    $b=Confirm-Change (New-WtTicket $data @{title='확인'})
    Assert-WtTest '지운 번호는 쓰지 않고 목록에서 숨긴다' ($b.id -ceq '000002' -and (Find-WtTicket $data).Items.Count -eq 1)
    [void](Confirm-Change (Set-WtTicketDeleted $data 1 $false))
    Assert-WtTest '되살리면 같은 번호가 다시 보인다' ((Find-WtTicket $data).Items.id -ccontains '000001')
    foreach ($bad in @(@{},@{title=' '},@{title='가'*201},@{title='확인';requester='가'*101},@{title='확인';due='2026-02-30'})) {
        Assert-WtTest '잘못된 입력을 이유와 함께 거부한다' (Test-Refused (New-WtTicket $data $bad))
    }
    Assert-WtTest '잘못된 편집도 원래 제목과 생성일을 보존한다' ((Test-Refused (Set-WtTicketFields $data 1 @{title=''})) -and $data.Rows['000001'].created -ceq $at)
    $trimmed=Confirm-Change (Set-WtTicketFields $data ' 1 ' @{requester=' 담당자 ';due=' 2026-12-21 '})
    Assert-WtTest '번호 · 요청자 · 마감일의 앞뒤 공백을 뗀다' ($trimmed.requester -ceq '담당자' -and $trimmed.due -ceq '2026-12-21')
    [void](Confirm-Change (Set-WtTicketFields $data 1 @{requester=' ';due=' '}))
    Wait-WtTestWrites
    $saved=(Read-WtJsonFile (Get-WtStorePath 'tickets/000001')).ticket
    Assert-WtTest '공백뿐인 요청자와 마감일을 null로 저장한다' ($null -eq $saved.requester -and $null -eq $saved.due)
    $tooLong=Set-WtTicketFields $data 1 @{requester='가'*101}
    Assert-WtTest '101자 요청자 오류의 조사' (!$tooLong.Success -and $tooLong.Reason -clike '요청자는 *')
}
Invoke-TicketCase '분류와 템플릿' -Legacy {
    $defaults=@(Get-WtTicketClasses $data class2)
    Assert-WtTest '처음 분류 이름 · 항목 · 빈 템플릿' (($data.Classes.name -join ',') -ceq '구분,종류' -and
        ($defaults.name -join ',') -ceq '요청,장애,작업,문의' -and !(Get-WtTicketClasses $data class1) -and !(Get-WtTicketTemplates $data))
    $c=Confirm-Change (Set-WtTicketClass $data class1 add 'A사')
    [void](Confirm-Change (Set-WtTicketClass $data class1 axis '구분명'))
    Assert-WtTest '분류 이름 · 항목의 빈 값과 길이 · 이름 겹침을 거부한다' (
        (Test-Refused (Set-WtTicketClass $data class1 axis '')) -and (Test-Refused (Set-WtTicketClass $data class1 axis ('가'*21))) -and
        (Test-Refused (Set-WtTicketClass $data class1 add '')) -and (Test-Refused (Set-WtTicketClass $data class1 add ('가'*51))) -and
        (Test-Refused (Set-WtTicketClass $data class1 add ' a사 ')))
    $t=Confirm-Change (Set-WtTicketTemplate $data ' SRV-01 ' @('먼저',' ','나중') $c.id $defaults[0].id)
    [void](Confirm-Change (Set-WtTicketTemplate $data 'A사' @()))
    Assert-WtTest '템플릿 이름순 · 빈 체크 줄 제거' (((Get-WtTicketTemplates $data).name -join ',') -ceq 'A사,SRV-01' -and $t.checks.Count -eq 2)
    Assert-WtTest '템플릿 이름의 빈 값 · 길이 · 겹침과 체크 길이 · 수를 거부한다' (
        (Test-Refused (Set-WtTicketTemplate $data '')) -and (Test-Refused (Set-WtTicketTemplate $data ('가'*101))) -and
        (Test-Refused (Set-WtTicketTemplate $data ' srv-01 ')) -and (Test-Refused (Set-WtTicketTemplate $data '확인' @(('가'*201)))) -and
        (Test-Refused (Set-WtTicketTemplate $data '확인' (@('가')*51))))
    $row=Confirm-Change (New-WtTicket $data @{title='확인';class2=$defaults[1].id} $t.id)
    Assert-WtTest '템플릿의 분류 기본값을 적용하고 사용자가 정한 값은 보존한다' ($row.class1 -ceq $c.id -and $row.class2 -ceq $defaults[1].id)
    $changed=Confirm-Change (Set-WtTicketTemplate $data '확인' @('나중','먼저') -Id $t.id)
    [void](Confirm-Change (Set-WtTicketTemplate $data -Id $t.id -Delete))
    $detail=Open-WtTicketDetail $data 1
    Assert-WtTest '템플릿 편집과 삭제 뒤에도 티켓의 이름과 체크 순서가 남는다' (($changed.checks -join ',') -ceq '나중,먼저' -and
        ($detail.Checks.text -join ',') -ceq '먼저,나중' -and $row.template.name -ceq 'SRV-01' -and @(Get-WtTicketTemplates $data).Count -eq 1)
    [void](Confirm-Change (Set-WtTicketClass $data class1 rename 'SRV-01' $c.id))
    Assert-WtTest '이름을 바꾸면 기존 티켓에서 새 이름을 찾는다' ((Get-WtTicketClassName $data class1 $row.class1) -ceq 'SRV-01')
    [void](Confirm-Change (Set-WtTicketClass $data class1 remove -Id $c.id))
    Assert-WtTest '뺀 항목은 고를 목록에서 빠지고 원래 티켓의 이름은 남는다' (!(Get-WtTicketClasses $data class1) -and (Get-WtTicketClassName $data class1 $row.class1) -ceq 'SRV-01')
    $revived=Confirm-Change (Set-WtTicketClass $data class1 add ' srv-01 ')
    Assert-WtTest '뺀 항목과 이름이 같으면 같은 id를 되살린다' ($revived.id -ceq $c.id)
    # 한도 경계는 조합을 만들지 않고 꽉 찬 축 하나만 확인한다.
    $full=@(foreach ($k in 1..100) { @{id="c$k";name="항목$k";removed=$false} })
    $data.Classes=@(Copy-WtItem $data.Classes)
    $data.Classes[0].items=$full
    Assert-WtTest '한 축에 101번째 항목을 더할 수 없다' (Test-Refused (Set-WtTicketClass $data class1 add '초과'))
}
Invoke-TicketCase '분류 폼 일괄 저장' -Legacy {
    $old=@(Get-WtTicketClasses $data class2)
    $ticket=Confirm-Change (New-WtTicket $data @{title='기존 티켓';class2=$old[0].id})
    [void](Confirm-Change (Set-WtTicketPreferences $data @{class2=@($old[0].id,$old[1].id)} @{column='id';direction='desc'}))
    $axes=@(@{key='class1';name=' 축 하나 ';items=@(@{name=' A '},@{name='  '})},
        @{key='class2';name='축 둘';items=@($old[2],@{id=$old[1].id;name=' 수정 '},@{name='추가'})})
    [void](Confirm-Change (Save-WtTicketClasses $data $axes))
    Assert-WtTest '폴더를 다시 읽기 전부터 필터에서 뺀 항목이 빠진다' (($data.Preferences.Filter.class2 -join ',') -ceq $old[1].id)
    Wait-WtTestWrites
    $data=Open-WtTicketData
    $choices=@(Get-WtTicketClasses $data class2)
    Assert-WtTest '두 축 이름 · 빈 줄 제외 · 이름 변경 · 활성 순서와 id 저장' (
        ($data.Classes.name -join ',') -ceq '축 하나,축 둘' -and (Get-WtTicketClasses $data class1).name -ceq 'A' -and
        ($choices.name -join ',') -ceq '작업,수정,추가' -and $choices[0].id -ceq $old[2].id -and $choices[1].id -ceq $old[1].id)
    Assert-WtTest '뺀 항목은 뒤에 보존 · 티켓의 이름 유지 · 필터 자동 정리' (
        ($data.Classes[1].items[3..4].id -join ',') -ceq ($old[0,3].id -join ',') -and
        (Get-WtTicketClassName $data class2 $ticket.class2) -ceq '요청' -and
        ($data.Preferences.Filter.class2 -join ',') -ceq $old[1].id -and (Get-WtSetting tickets.filter).class2.Count -eq 1)
    $axes[0].items=@(Get-WtTicketClasses $data class1)
    $axes[1].items=@($choices)+@{name=' 요청 '}
    [void](Confirm-Change (Save-WtTicketClasses $data $axes))
    Assert-WtTest '뺀 이름 재입력 · 같은 id 되살리기' (@(Get-WtTicketClasses $data class2)[3].id -ceq $ticket.class2)
    Wait-WtTestWrites
    $path=Get-WtStorePath ticket-setup
    $saved=[IO.File]::ReadAllText($path)
    $handle=$data.Setup
    $axes[0].name='저장되면 안 됨'
    $invalid=@(@{name=' ';items=@()},@{name='가'*21;items=@()},@{name="축`n둘";items=@()},
        @{name='둘';items=@(@{name='가'*51})},@{name='둘';items=@(@{name="항`n목"})},
        @{name='둘';items=@(@{name='A'},@{name=' a '})},
        @{name='둘';items=@(1..101 | ForEach-Object { @{name="항목 $_"} })})
    foreach ($bad in $invalid) {
        $bad.key='class2'
        Assert-WtTest '둘째 축 검증 실패 · 두 축 모두 미저장' ((Test-Refused (Save-WtTicketClasses $data @($axes[0],$bad))) -and
            [object]::ReferenceEquals($data.Setup,$handle) -and $data.Classes[0].name -ceq '축 하나')
    }
    Wait-WtTestWrites
    Assert-WtTest '검증 실패 뒤 디스크 원문 유지' ([IO.File]::ReadAllText($path) -ceq $saved)
}
Invoke-TicketCase '보기 계산' {
    $today=[datetime]'2026-12-21'
    Assert-WtTest '올해 요일 · 다른 해 · 오늘과 다른 날의 체크 시각' ((Format-WtTicketDate '2026-12-21' $today) -ceq '12-21 (월)' -and
        (Format-WtTicketDate '2025-12-21' $today) -ceq '2025-12-21' -and (Format-WtTicketDate $later $today -Check) -ceq '09:14' -and
        (Format-WtTicketDate $at $today -Check) -ceq '12-20 09:00')
    Assert-WtTest '마감일 당일 · 어제 · 완료' (!(Test-WtTicketOverdue @{due='2026-12-21';status='open'} $today) -and
        (Test-WtTicketOverdue @{due='2026-12-20';status='hold'} $today) -and !(Test-WtTicketOverdue @{due='2026-12-20';status='done'} $today))
    $data.Classes=@(@{key='class1';name='구분';items=@(@{id='z';name='A사'},@{id='a';name='SRV-01'})},
        @{key='class2';name='종류';items=@(@{id='z';name='문의'},@{id='a';name='장애'})})
    $data.Rows=@{}
    foreach ($n in 1..4) {
        $key=$n.ToString('D6')
        $data.Rows[$key]=@{ id=$key; title=@('A','B','B','C')[$n-1]; status=@('open','hold','hold','done')[$n-1]
            requester=@('홍길동','요청자','요청자',$null)[$n-1]; class1=@('z','a','a',$null)[$n-1]; class2=@('z','a','a',$null)[$n-1]
            template=($n -eq 1 ? @{id='t1';name='틀 이름'} : $null); created=($n -eq 1 ? $at : $later); edited=($n -eq 1 ? $at : $later)
            due=@('2026-12-20','2026-12-21','2026-12-21',$null)[$n-1]; done=@($at,$later,$later,$null)[$n-1]}
    }
    $data.Rows['000005']=@{id='000005';deleted=$at}
    $prior=Find-WtTicket $data
    Assert-WtTest '기본 번호 내림차순 · 전체 개수 글' (($prior.Items.id -join ',') -ceq '000004,000003,000002,000001' -and $prior.CountText -ceq '4개')
    $expected=@{ id=@('1234','4321');title=@('1324','4321');class1=@('1324','3214');class2=@('1324','3214');
        status=@('1324','4321');created=@('1432','4321');edited=@('1432','4321');due=@('1324','3214');done=@('1324','3214') }
    foreach ($col in $expected.Keys) {
        foreach ($dir in 'asc','desc') {
            $view=Find-WtTicket $data -Sort $col -Direction $dir
            $actual=($view.Items | ForEach-Object { [int]$_.id }) -join ''
            Assert-WtTest "정렬 $col $dir · 빈 값과 동률 순서" ($actual -ceq $expected[$col][[int]($dir -eq 'desc')]) $actual
        }
    }
    $v=Find-WtTicket $data '' @{status=@('open','hold');class1=@('a');class2=@()}
    Assert-WtTest '묶음 안 또는 · 사이 그리고 · 빈 묶음 · 칩과 개수 글' ($v.Items.Count -eq 2 -and $v.CountText -ceq '4개 중 2개' -and $v.Chips -contains '상태: 진행중, 보류')
    Assert-WtTest '과거 템플릿 필터 무시' ((Find-WtTicket $data -Filter @{template='t1'}).Items.Count -eq 4)
    $data.Setup.Items=@(@{id='t1';name='틀 이름';checks=@()})
    $withChips=Find-WtTicket $data -Filter @{status=@('open','hold');class1='z';class2='a';template='t1'}
    $labels='상태: 진행중, 보류|구분: A사|종류: 장애'
    Assert-WtTest '조건 칩마다 묶음 키와 표시 문구를 돌려준다' (($withChips.ChipItems.Key -join ',') -ceq 'status,class1,class2' -and
        ($withChips.ChipItems.Text -join '|') -ceq $labels -and ($withChips.Chips -join '|') -ceq $labels)
    foreach ($q in '1','홍길동','a사','"틀 이름"','홍길동 -장애','(홍길동 OR 없는말)') {
        Assert-WtTest "찾기 $q" ((Find-WtTicket $data $q).Items.id -ccontains '000001')
    }
    Assert-WtTest '제목 부분 일치와 찾기 · 필터 교집합' ((Find-WtTicket $data 'b' @{status=@('hold')}).Items.Count -eq 2)
    $bad=Find-WtTicket $data 'is:open' -Previous $prior
    Assert-WtTest '틀린 식은 이유와 이전 결과를 돌려준다' ($bad.Reason -and [object]::ReferenceEquals($bad.Items,$prior.Items))
    $bad=Find-WtTicket $data 'is:open' -Previous $withChips
    Assert-WtTest '틀린 식에서는 이전 조건 칩도 유지한다' (($bad.ChipItems.Text -join '|') -ceq $labels)
    $data.Rows=@{
        '999999'=@{id='999999';title='Alpha';status='done';done='2026-12-21T09:00:00+09:00'}
        '1000000'=@{id='1000000';title='ALPHA';status='done';done='2026-12-21T00:00:00+00:00'}
        '000003'=@{id='000003';title='C';status='open'}
        '000004'=@{id='000004';title='D';status='open'}
    }
    foreach ($dir in 'asc','desc') {
        $dates=Find-WtTicket $data -Sort done -Direction $dir
        Assert-WtTest "같은 UTC 시각과 빈 날짜 각각 번호 내림차순 ($dir)" (($dates.Items.id -join ',') -ceq '1000000,999999,000004,000003')
    }
    $titles=Find-WtTicket $data -Sort title -Direction asc
    Assert-WtTest '대소문자만 다른 제목은 큰 번호부터 정렬한다' (($titles.Items.id[0..1] -join ',') -ceq '1000000,999999')
}
Invoke-TicketCase '체크 기록 첨부' {
    $t=Confirm-Change (Set-WtTicketTemplate $data '틀' @('확인'))
    [void](Confirm-Change (New-WtTicket $data @{title='확인'} $t.id -At $at))
    $d=Open-WtTicketDetail $data 1
    Assert-WtTest '체크 전 남은 줄' ((Get-WtTicketUnchecked $d) -eq 1)
    $line=Confirm-Change (Set-WtTicketCheck $data 1 0 $true $later)
    Assert-WtTest '체크하면 시각 · 수정일만 바뀐다' ($line.at -ceq $later -and $data.Rows['000001'].edited -ceq $later -and
        (Get-WtTicketUnchecked $d) -eq 0 -and !$d.Items.Count)
    $line=Confirm-Change (Set-WtTicketCheck $data 1 0 $false $later)
    Assert-WtTest '체크를 풀면 시각이 비워진다' ($null -eq $line.at -and (Get-WtTicketUnchecked $d) -eq 1)
    $now=[datetime]'2026-12-21T10:15:02'
    $short=Confirm-Change (Add-WtTicketAttachment $data 1 -Text '  확인  ')
    Assert-WtTest '짧은 한 줄은 입력할 글로 돌려준다' ($short.Text -ceq '확인' -and !$short.name)
    $note=Confirm-Change (Add-WtTicketAttachment $data 1 -Text "홍길동`n확인" -Now $now)
    $image=Confirm-Change (Add-WtTicketAttachment $data 1 -Bytes ([byte[]](137,80,78,71)) -Now $now)
    Assert-WtTest '붙인 순간 글과 그림이 지정한 이름으로 생긴다' ($note.name -ceq '글 12-21 101502.txt' -and $image.name -ceq '그림 12-21 101502.png' -and
        [IO.File]::Exists((Get-WtTicketPath 1 $note.name)) -and [IO.File]::Exists((Get-WtTicketPath 1 $image.name)))
    $removed=Confirm-Change (Remove-WtTicketAttachment $data 1 $image.name)
    $folder=Get-WtTicketPath 1
    Assert-WtTest '칩을 빼면 removed에 남는다' ([IO.File]::Exists((Join-Path $folder removed $removed)) -and ![IO.File]::Exists((Join-Path $folder $image.name)))
    $src=Join-Path $test.App 'SRV-01.msg'; [IO.File]::WriteAllText($src,'원본')
    $writer=[IO.File]::Open($src,'Open','ReadWrite','ReadWrite')
    try { $files=@(Confirm-Change (Add-WtTicketAttachment $data 1 -Paths @($src,$src))) }
    finally { $writer.Dispose() }
    Assert-WtTest '쓰기 공유 중인 파일도 원문대로 첨부한다' ([IO.File]::ReadAllText((Get-WtTicketPath 1 $files[0].name)) -ceq '원본')
    $small=Confirm-Change (Add-WtTicketAttachment $data 1 -Paths $src -Limit 1)
    $dir=Confirm-Change (Add-WtTicketAttachment $data 1 -Paths $test.App)
    Assert-WtTest '파일 크기 한도와 폴더 거부 이유를 구별한다' ($small.Reason -ceq '파일 크기가 한도를 넘었습니다.' -and $dir.Reason -ceq '폴더는 복사할 수 없습니다.')
    Assert-WtTest '복사 이름 겹침 · 바이트 한도 · 폴더 거부 · 원본 유지' ($files[1].name -ceq 'SRV-01 (2).msg' -and $small.Reason -and $dir.Reason -and [IO.File]::ReadAllText($src) -ceq '원본')
    Assert-WtTest '한 번에 파일 21개를 거부한다' (Test-Refused (Add-WtTicketAttachment $data 1 -Paths (@($src)*21)))
    Assert-WtTest '확장자와 크기 표시' ((Format-WtTicketAttachment @{name='a.msg';size=86KB}) -ceq 'MSG 파일 · 86 KB' -and
        (Format-WtTicketAttachment @{name='a.png';size=1258291}) -ceq 'PNG 파일 · 1.2 MB')
    Assert-WtTest '빈 기록과 2001자를 거부한다' ((Test-Refused (Set-WtTicketRecord $data 1 add ' ')) -and (Test-Refused (Set-WtTicketRecord $data 1 add ('가'*2001))))
    $textLine=Confirm-Change (Set-WtTicketRecord $data 1 add '글' -At $at)
    $textLine=Confirm-Change (Set-WtTicketRecord $data 1 edit '고침' -RecordId $textLine.id -At $later)
    Assert-WtTest '글만 추가 · 편집 · 원래 시각과 수정일' ($textLine.text -ceq '고침' -and $textLine.at -ceq $at -and $data.Rows['000001'].edited -ceq $later)
    $rec=Confirm-Change (Set-WtTicketRecord $data 1 add '' @($note,$files[0]))
    Assert-WtTest '첨부만 있는 기록과 합계' ($data.Rows['000001'].files -eq 2 -and $rec.files.Count -eq 2)
    [void](Write-WtDataText 'tickets/000001/removed' $note.name '먼저')
    $gone=Confirm-Change (Set-WtTicketRecord $data 1 delete -RecordId $rec.id)
    [void](Write-WtDataText 'tickets/000001' $note.name '새 파일')
    Assert-WtTest '기록 삭제 시 두 파일을 각각 빈 이름으로 옮긴다' ($gone.deleted -and $data.Rows['000001'].files -eq 0 -and
        $gone.files[0].removedName -ceq '글 12-21 101502 (2).txt' -and [IO.File]::Exists((Join-Path $folder removed $gone.files[1].removedName)))
    $back=Confirm-Change (Set-WtTicketRecord $data 1 restore -RecordId $rec.id)
    Assert-WtTest '되살리면 원래 파일 내용이 돌아오고 겹친 이름은 기록에도 반영한다' (!$back.deleted -and $data.Rows['000001'].files -eq 2 -and
        $back.files[0].name -ceq '글 12-21 101502 (2).txt' -and [IO.File]::ReadAllText((Get-WtTicketPath 1 $back.files[0].name)) -ceq "홍길동`n확인")
    Wait-WtTestWrites
    $again=Open-WtTicketData; $detail=Open-WtTicketDetail $again 1
    $restored=@($detail.Items | Where-Object id -CEQ $rec.id)[0]
    Assert-WtTest '다시 읽은 기록의 모든 파일에서 removedName 속성이 사라진다' ($restored.files.Count -eq 2 -and
        @($restored.files | Where-Object { $_.PSObject.Properties['removedName'] }).Count -eq 0)
    Assert-WtTest '다시 읽은 상세와 목록, 미사용 사본이 보존된다' ($again.Rows['000001'].files -eq 2 -and $detail.Items.Count -eq 2 -and $detail.Store.Doc.ticket.files -eq 2 -and
        [IO.File]::Exists((Get-WtTicketPath 1 $files[1].name)))
}
Invoke-TicketCase '관련과 설정' {
    $c=@(Get-WtTicketClasses $data class2)[0]
    foreach ($k in 1,2) { [void](Confirm-Change (New-WtTicket $data @{title="확인 $k"} -At $at)) }
    [void](Confirm-Change (Set-WtTicketRelation $data 1 2 -At $later))
    Assert-WtTest '양쪽에 관련과 수정일이 남는다' ((Get-WtTicketRelations $data 1).id -ceq '000002' -and (Get-WtTicketRelations $data 2).id -ceq '000001' -and
        $data.Rows['000002'].edited -ceq $later -and $data.Rows['000001'].edited -ceq $later)
    foreach ($bad in 1,2,3) { Assert-WtTest "자기 · 중복 · 없는 번호 거부 $bad" (Test-Refused (Set-WtTicketRelation $data 1 $bad)) }
    [void](Confirm-Change (Set-WtTicketDeleted $data 2))
    Assert-WtTest '지운 티켓은 관련에서 숨기고 연결 자료는 남긴다' (!(Get-WtTicketRelations $data 1) -and $data.Rows['000001'].related.Count -eq 1)
    [void](Confirm-Change (Set-WtTicketDeleted $data 2 $false))
    [void](Confirm-Change (Set-WtTicketRelation $data 1 2 -Remove))
    Assert-WtTest '관련을 양쪽에서 푼다' (!(Get-WtTicketRelations $data 1) -and !(Get-WtTicketRelations $data 2))
    [void](Confirm-Change (Set-WtTicketPreferences $data @{class2=@($c.id,'없음');status=@('open')} @{column='edited';direction='asc'}))
    Wait-WtTestWrites; Initialize-WtSettings
    $again=Open-WtTicketData; $prefs=$again.Preferences
    Assert-WtTest '필터 · 정렬을 다시 읽고 없는 id만 뺀 값을 저장한다' ($prefs.Sort.column -ceq 'edited' -and $prefs.Sort.direction -ceq 'asc' -and
        $prefs.Filter.status[0] -ceq 'open' -and $prefs.Filter.class2.Count -eq 1 -and $prefs.Filter.class2[0] -ceq $c.id -and (Get-WtSetting tickets.filter).class2.Count -eq 1)
}
Invoke-TicketCase '보존과 되살리기' {
    [IO.File]::Copy($fixture,(Get-WtStorePath tickets))
    $data=Open-WtTicketData
    Assert-WtTest '깨진 항목 수와 작은 next 보정' ($data.Broken -eq 4 -and (Find-WtTicket $data).Items.Count -eq 1 -and $data.Next -eq 1000000)
    Assert-WtTest '기존 티켓의 상세가 없으면 목록과 상세 모두 덮어쓰지 않는다' (
        (Open-WtTicketDetail $data 2).State -eq 'error' -and (Test-Refused (Set-WtTicketFields $data 2 @{title='미저장'})) -and
        !(Test-WtStore 'tickets/000002') -and $data.Rows['000002'].title -eq 'SRV-01')
    Write-WtStore 'tickets/000002' -Items @() -Extra @{checks=@()}
    $new=Confirm-Change (New-WtTicket $data @{title='큰 번호'})
    [void](Confirm-Change (Set-WtTicketFields $data 2 @{title='고친 제목'}))
    Wait-WtTestWrites
    $doc=Read-WtJsonFile (Get-WtStorePath tickets)
    Assert-WtTest '999999 다음 번호와 모르는 칸 · null · 깨진 항목을 보존한다' ($new.id -ceq '1000000' -and $doc.next -eq 1000001 -and $doc.items[0].extra.n -eq 42 -and
        $doc.items.Count -eq 6 -and $null -eq $doc.items[1] -and $doc.items[2][0] -ceq '알 수 없는 항목' -and $doc.items[3].extra -eq 1 -and $doc.futureTop[0] -ceq '남김')
    $doc.PSObject.Properties.Remove('next'); [IO.File]::WriteAllText((Get-WtStorePath tickets),(ConvertTo-Json $doc -Depth 12))
    $data=Open-WtTicketData
    Assert-WtTest 'next가 없어도 큰 번호 다음부터 시작한다' ($data.Next -eq 1000001)
    Assert-WtTest '목록이 있으면 되살리기를 거부한다' (Test-Refused (Restore-WtTicketIndex $data))
    [IO.File]::Move((Get-WtStorePath tickets),(Join-Path $test.Data '목록 보관.json'))
    [IO.File]::WriteAllText((Get-WtStorePath 'tickets/000005'),'{')
    $zero=Read-WtJsonFile (Get-WtStorePath 'tickets/000002')
    $zero.ticket.id='000000'
    [IO.File]::WriteAllText((Get-WtStorePath 'tickets/000000'),(ConvertTo-Json $zero -Depth 12))
    $data=Open-WtTicketData
    $result=Confirm-Change (Restore-WtTicketIndex $data)
    Assert-WtTest '0번 상세는 실패에 넣고 목록에 복구하지 않는다' ($result.Failed -ccontains '000000.json' -and $data.Store.Items.id -cnotcontains '000000')
    Assert-WtTest '상세 사본으로 복구하고 읽지 못한 파일을 알린다' ($result.Count -eq 2 -and $result.Failed -contains '000005.json' -and
        $data.Rows['000002'].title -ceq '고친 제목' -and $data.Next -eq 1000001)
}
Invoke-TicketCase '상세 자료 보존' {
    [void](Confirm-Change (New-WtTicket $data @{title='원래 제목'} -At $at))
    Wait-WtTestWrites
    $path=Get-WtStorePath 'tickets/000001'
    $doc=Read-WtJsonFile $path
    $doc.checks=@(@{text='확인';at=$null;extra='유지'},$null)
    $doc.items=@($null,@{future=3})
    $doc | Add-Member -NotePropertyName future -NotePropertyValue 7
    [IO.File]::WriteAllText($path,(ConvertTo-Json $doc -Depth 10))
    [void](Open-WtTicketDetail $data 1)
    [void](Confirm-Change (Set-WtTicketCheck $data 1 0 $true $later))
    [void](Confirm-Change (Set-WtTicketRecord $data 1 add '확인'))
    Wait-WtTestWrites
    $doc=Read-WtJsonFile $path
    $records=Get-WtTicketRecords (Open-WtTicketDetail $data 1)
    Assert-WtTest '상세의 모르는 칸과 깨진 체크 · 기록을 저장하고 보기에서 깨진 기록을 센다' ($doc.future -eq 7 -and
        $doc.checks[0].extra -ceq '유지' -and $null -eq $doc.checks[1] -and $null -eq $doc.items[0] -and
        $doc.items[1].future -eq 3 -and $records.Broken -eq 2 -and $records.Items.Count -eq 1)
    $future='{"schema":2,"items":[],"checks":[]}'
    [IO.File]::WriteAllText($path,$future)
    $detail=Open-WtTicketDetail $data 1
    $refused=Set-WtTicketFields $data 1 @{title='다른 제목'}
    Assert-WtTest '상세가 새 schema면 목록만 먼저 고치지도 않는다' ($detail.State -ceq 'error' -and !$refused.Success -and
        [IO.File]::ReadAllText($path) -ceq $future -and $data.Rows['000001'].title -ceq '원래 제목')
}
Invoke-TicketCase '읽기 실패 보호' {
    Wait-WtTestWrites
    $future='{"schema":2,"items":[{"extra":1}]}'
    [IO.File]::WriteAllText((Get-WtStorePath tickets),$future)
    [IO.File]::WriteAllText((Get-WtStorePath ticket-setup),'{')
    $data=Open-WtTicketData
    Assert-WtTest '더 새 목록과 깨진 설정은 상태와 이유만 돌려준다' ($data.Store.State -eq 'error' -and $data.Store.Error -and $data.Setup.State -eq 'error' -and $data.Setup.Error -and !$data.Rows.Count)
    Assert-WtTest '읽기 오류 뒤 목록 · 설정을 덮어쓰지 않는다' (!(New-WtTicket $data @{title='확인'}).Success -and !(Set-WtTicketClass $data class1 axis '구분').Success -and
        [IO.File]::ReadAllText((Get-WtStorePath tickets)) -ceq $future -and [IO.File]::ReadAllText((Get-WtStorePath ticket-setup)) -ceq '{')
}
Invoke-TicketCase '신규 기본 자료와 호환 저장' {
    $columns=@(Get-WtTicketColumns $data)
    $templates=@(Get-WtTicketTemplates $data)
    $replies=@(Get-WtTicketReplies $data)
    Assert-WtTest '첫 실행 기본 컬럼과 업무별 항목, 기본 템플릿 12개와 응답 폼 5개' (
        ($columns.name -join ',') -eq '구분,업무,상세 분류' -and !$columns[0].items.Count -and
        $columns[1].items.Count -eq 5 -and $columns[2].items.Count -eq 19 -and $templates.Count -eq 12 -and $replies.Count -eq 5)
    $tpl=$templates | Where-Object name -EQ '공유폴더 접근 권한 부여'
    $row=Confirm-Change (New-WtTicket $data @{title='신규'} $tpl.id)
    $detail=Open-WtTicketDetail $data 1
    Assert-WtTest '템플릿의 기본 폼, 하위 항목과 마크다운 설명 사본' (
        (Get-WtTicketReply $data -Id 1).Form.name -eq '권한 부여 완료 안내' -and $row.class3 -eq $tpl.class3 -and
        $detail.Checks[3].note -match '\n`whoami /groups`')
    Wait-WtTestWrites
    $setup=Read-WtJsonFile (Get-WtStorePath ticket-setup)
    Assert-WtTest '기존 축은 정확히 둘, 모든 템플릿 체크는 문자열, 목록에는 설명과 폼 본문 없음' (
        $setup.classes.Count -eq 2 -and $setup.columns[0].parent -eq 'class2' -and
        !@($setup.items.checks | Where-Object { $_ -isnot [string] }).Count -and
        [IO.File]::ReadAllText((Get-WtStorePath tickets)) -notmatch '"(note|notes|checks|replies|body)"')
    # 옛 저장 방식대로 아는 두 축과 문자열 체크만 고쳐 저장한다.
    $legacy=Open-WtStore ticket-setup
    $old=$legacy.Items | Where-Object id -EQ $tpl.id
    $old.checks=@($old.checks[3],$old.checks[0])
    [void](Save-WtStore $legacy $legacy.Items @{classes=$legacy.Doc.classes})
    $again=Open-WtTicketData
    $t=Get-WtTicketTemplates $again | Where-Object id -EQ $tpl.id
    Assert-WtTest '옛 버전 왕복 뒤 순서가 바뀐 설명과 짝 잃은 설명 보존' (
        $again.Columns.Count -eq 1 -and $t.notes.Count -eq 2 -and @(Get-WtTicketTemplateChecks $t)[0].note -match 'whoami' -and $t.reply -eq $tpl.reply)
    $t=Confirm-Change (Set-WtTicketTemplate $again '바꿈' @(@{text='새 줄';note='새 설명'}) -Id $t.id)
    Assert-WtTest '새 편집은 설명 짝을 바꾸고 고아 설명은 보존' ($t.notes.Count -eq 2 -and $t.notes[0].check -eq '새 줄')
    Assert-WtTest '기존 티켓 설명은 바뀌지 않는다' ((Open-WtTicketDetail $again 1).Checks[3].note -match 'whoami')
}
Invoke-TicketCase '기존 사용자 선택 가져오기' -Legacy {
    Assert-WtTest '기존 설정에는 자동 추가하지 않는다' (!$data.Starter -and !(Get-WtTicketReplies $data) -and !(Test-WtStore ticket-replies))
    $work=Confirm-Change (Set-WtTicketColumn $data add -Name '업무')
    $user=Confirm-Change (Set-WtTicketColumn $data addItem $work.key '서버')
    $form=Confirm-Change (Set-WtTicketReply $data add -Name '작업 일정 안내' -Body '직접 적음')
    $tpl=Confirm-Change (Set-WtTicketTemplate $data '계정 회수' @('기존'))
    $added=Confirm-Change (Import-WtTicketStarterPack $data)
    Assert-WtTest '겹치는 컬럼, 항목, 폼, 템플릿 보존과 중복 가져오기 차단' (
        $added.Replies -eq 4 -and $added.Templates -eq 11 -and $data.Starter -and
        (Get-WtTicketClasses $data class3 | Where-Object name -EQ '서버').id -eq $user.id -and
        (Get-WtTicketReplies $data | Where-Object id -EQ $form.id).body -eq '직접 적음' -and
        (Get-WtTicketTemplates $data | Where-Object id -EQ $tpl.id).checks[0] -eq '기존' -and
        (Test-Refused (Import-WtTicketStarterPack $data)))
    [void](Confirm-Change (Import-WtTicketStarterPack $data -Undo))
    Wait-WtTestWrites
    $again=Open-WtTicketData
    Assert-WtTest '실행 취소 후 재시작해도 기존 설정 그대로' (
        !$again.Starter -and @(Get-WtTicketColumns $again).Count -eq 3 -and @(Get-WtTicketTemplates $again).Count -eq 1 -and
        @(Get-WtTicketReplies $again).Count -eq 1 -and @(Get-WtTicketClasses $again class3).Count -eq 1)
    [void](Confirm-Change (Import-WtTicketStarterPack $again -Dismiss))
    Assert-WtTest '닫기 저장' ((Open-WtTicketData).Starter)
}
Invoke-TicketCase '자유 컬럼과 종속' {
    $top=@(Get-WtTicketClasses $data class2)
    $child=@(Get-WtTicketClasses $data class3 -Parent $top[0].id)[0]
    $row=Confirm-Change (New-WtTicket $data @{title='종속';class2=$top[0].id;class3=$child.id})
    [void](Confirm-Change (Set-WtTicketColumn $data removeItem class2 -Id $top[0].id))
    Assert-WtTest '상위 삭제 시 하위는 숨기고 티켓 값은 표시' (
        !(Get-WtTicketClasses $data class3 -Parent $top[0].id) -and (Get-WtTicketClassName $data class3 $row.class3) -eq $child.name)
    [void](Confirm-Change (Set-WtTicketColumn $data restoreItem class2 -Id $top[0].id))
    [void](Confirm-Change (Set-WtTicketColumn $data moveItem class3 -Id $child.id -Parent $top[1].id -Index 0))
    Assert-WtTest '다른 상위로 이동하고 짝이 달라진 티켓의 기존 값은 검색 가능' (
        @(Get-WtTicketClasses $data class3 -Parent $top[1].id)[0].id -eq $child.id -and
        (Find-WtTicket $data $child.name).Items.Count -eq 1 -and $data.Rows[$row.id].class2 -eq $top[0].id)
    $prefs=Confirm-Change (Set-WtTicketPreferences $data @{class2=@($top[0].id);class3=@($child.id);template='옛값'} @{column='class3';direction='asc'})
    Assert-WtTest '어긋난 하위 필터 · 과거 템플릿 필터 제거' (!$prefs.Filter.class3 -and !$prefs.Filter.template)
    $dup=Confirm-Change (Set-WtTicketColumn $data addItem class3 $child.name -Parent $top[0].id)
    Assert-WtTest '다른 상위에는 동명 허용, 같은 상위는 거부' ($dup.id -ne $child.id -and
        (Test-Refused (Set-WtTicketColumn $data addItem class3 $child.name -Parent $top[0].id)))
    $col=Confirm-Change (Set-WtTicketColumn $data add -Name '위치')
    $entry=Confirm-Change (Set-WtTicketColumn $data addItem $col.key '서쪽')
    $col=Confirm-Change (Set-WtTicketColumn $data setParent $col.key -Parent class2)
    Assert-WtTest '상위 최초 지정은 첫 항목 아래로, 과도한 깊이·순환·예약명·길이 거부' (
        $col.items[0].parent -eq $top[0].id -and (Test-Refused (Set-WtTicketColumn $data setParent class2 -Parent class1)) -and
        (Test-Refused (Set-WtTicketColumn $data setParent class1 -Parent class3)) -and
        (Test-Refused (Set-WtTicketColumn $data add -Name '제목')) -and (Test-Refused (Set-WtTicketColumn $data rename class4 ('김'*21))))
    [void](Confirm-Change (Set-WtTicketColumn $data remove class4))
    $back=Confirm-Change (Set-WtTicketColumn $data add -Name '위치')
    Assert-WtTest '같은 컬럼 이름 되살리기' ($back.key -eq 'class4' -and $back.items[0].id -eq $entry.id)
    foreach ($k in 5..8) { [void](Confirm-Change (Set-WtTicketColumn $data add -Name "컬럼$k")) }
    [void](Confirm-Change (Set-WtTicketColumn $data move class8 -Index 0))
    Assert-WtTest '8개 한도와 컬럼 순서' ((Test-Refused (Set-WtTicketColumn $data add -Name '초과')) -and
        @(Get-WtTicketColumns $data)[0].key -eq 'class8')
    $item=Confirm-Change (Set-WtTicketColumn $data addItem class8 '테스트')
    [void](Confirm-Change (Set-WtTicketFields $data 1 @{class8=$item.id}))
    [void](Confirm-Change (Set-WtTicketColumn $data renameItem class8 '새이름' -Id $item.id))
    Assert-WtTest '여덟째 항목 이름 즉시 검색' ((Find-WtTicket $data '새이름' @{class8=@($item.id)} class8 asc).Items.Count -eq 1)
    foreach ($k in 8,5) { [void](Confirm-Change (Set-WtTicketColumn $data remove "class$k")) }
    $new=Confirm-Change (Set-WtTicketColumn $data add -Name '새 컬럼')
    Assert-WtTest '가장 먼저 지운 키만 재사용하고 이전 값은 표시하지 않는다' ($new.key -eq 'class8' -and !(Get-WtTicketClassName $data class8 $item.id))
}
Invoke-TicketCase '컬럼 창 한 번에 저장' {
    $top=@(Get-WtTicketClasses $data class2); $first,$second=@(Get-WtTicketClasses $data class3 -Parent $top[0].id)[0,1]
    $row=Confirm-Change (New-WtTicket $data @{title='값'; class2=$top[0].id; class3=$first.id})
    # 이름 · 순서 · 상위 옮기기 · 더하기 · 빼기를 한 번에. 뺀 항목과 티켓 값은 남는다
    $saved=Confirm-Change (Save-WtTicketColumn $data class3 ' 세부 ' class2 @(@{name='새 항목';parent=$top[0].id},@{id=$second.id;name='고친 이름';parent=$top[0].id},@{id=$first.id;name=$first.name;parent=$top[1].id}))
    Assert-WtTest '컬럼 저장: 이름 · 순서 · 상위 · 더하기 · 빼기' ($saved.name -ceq '세부' -and ((Get-WtTicketClasses $data class3 -Parent $top[0].id).name -join ',') -ceq '새 항목,고친 이름' -and
        (Get-WtTicketClasses $data class3 -Parent $top[1].id).id -ceq $first.id -and @(Get-WtTicketClasses $data class3).Count -eq 3 -and (Get-WtTicketClassName $data class3 $row.class3) -ceq $first.name)
    $gone=@(Get-WtTicketClasses $data class3 -All | Where-Object removed)[0]
    $back=Confirm-Change (Save-WtTicketColumn $data class3 '세부' class2 (@(Get-WtTicketClasses $data class3 | ForEach-Object { @{id=$_.id;name=$_.name;parent=$_.parent} })+@{name=$gone.name;parent=$gone.parent}))
    Assert-WtTest '뺀 항목을 같은 이름으로 다시 쓰면 같은 번호로 되살린다' (($back.items | Where-Object id -CEQ $gone.id).removed -eq $false)
    $before=($data.Classes+$data.Columns) | ConvertTo-Json -Depth 8 -Compress
    Assert-WtTest '거부: 겹치는 이름 · 예약 이름 · 겹치는 항목 · 없는 상위 · 두 단계 · 상위로 쓰는 컬럼의 상위' (
        (Test-Refused (Save-WtTicketColumn $data class3 '업무' class2 @())) -and (Test-Refused (Save-WtTicketColumn $data '' '제목' '' @())) -and
        (Test-Refused (Save-WtTicketColumn $data '' '새것' '' @(@{name='A'},@{name=' a '}))) -and (Test-Refused (Save-WtTicketColumn $data class3 '세부' class2 @(@{name='A';parent='없음'}))) -and
        (Test-Refused (Save-WtTicketColumn $data '' '새것' class3 @())) -and (Test-Refused (Save-WtTicketColumn $data class2 '업무' class1 @())))
    Assert-WtTest '거부한 저장은 아무것도 바꾸지 않는다' ($before -ceq (($data.Classes+$data.Columns) | ConvertTo-Json -Depth 8 -Compress))
    [void](Confirm-Change (Set-WtTicketPreferences $data -View @('status')))
    $new=Confirm-Change (Save-WtTicketColumn $data '' '장비' '' @(@{name='SRV'}))
    Assert-WtTest '새 컬럼은 표시를 바꿔 둔 목록에도 보인다' ($new.key -ceq 'class4' -and ($data.Preferences.View -join ',') -ceq 'class4,status' -and $data.Preferences.Columns.order -ccontains 'class4')
    # 상위 컬럼을 지우면 하위는 상위 없는 컬럼처럼 고른다
    [void](Confirm-Change (Set-WtTicketColumn $data remove class2))
    Assert-WtTest '상위 컬럼을 지우면 하위 항목은 모두 고를 수 있다' (@(Get-WtTicketClasses $data class3).Count -eq 4)
}
Invoke-TicketCase '템플릿 되돌리기' {
    $template=Confirm-Change (Set-WtTicketTemplate $data '되돌릴 것' @(@{text='확인';note='참고'}))
    [void](Confirm-Change (Set-WtTicketTemplate $data -Id $template.id -Delete))
    Assert-WtTest '지운 템플릿은 목록에 없다' ($template.id -notin (Get-WtTicketTemplates $data).id)
    $back=Confirm-Change (Restore-WtTicketTemplate $data $template.id)
    Assert-WtTest '되돌리면 참고까지 그대로' ($back.id -in (Get-WtTicketTemplates $data).id -and @(Get-WtTicketTemplateChecks $back)[0].note -ceq '참고' -and (Test-Refused (Restore-WtTicketTemplate $data $template.id)))
    [void](Confirm-Change (Set-WtTicketTemplate $data -Id $template.id -Delete))
    [void](Confirm-Change (Set-WtTicketTemplate $data '되돌릴 것' @()))
    Assert-WtTest '그사이 같은 이름을 만들었으면 되돌리지 않는다' (Test-Refused (Restore-WtTicketTemplate $data $template.id))
}
Invoke-TicketCase '마감일과 자동 정렬' {
    $today=[datetime]'2026-12-21'
    $p=$data.Preferences
    Assert-WtTest '기본 표시, 기본 자동 정렬, 기본 색' ($p.Sort.auto -and $null -eq $p.View -and
        ($p.Columns.shown -join ',') -eq 'class1,class2,class3,status,created,done' -and $p.Due.late -eq '#FBE1D8' -and $p.Due.days -eq 3)
    Assert-WtTest '직접 입력 색의 밝기와 글자 대비, 색 없음' ((Resolve-WtTicketDueColor '#FF8800') -eq '#FFE1BF' -and
        (Get-WtContrast (Resolve-WtTicketDueColor '#000000') (Get-WtThemeColors sky)['Text.Secondary']) -ge 5.5 -and !(Resolve-WtTicketDueColor ''))
    Set-WtSetting tickets.sort @{column='옛정렬';direction='asc'}
    $p=Confirm-Change (Set-WtTicketPreferences $data -Due @{late='';days=31} -View @())
    Assert-WtTest '범위 밖은 3일, 색 없음, 표시 0개와 기본값 구별' (
        $p.Due.days -eq 3 -and $p.Due.late -ceq '' -and $null -ne $p.View -and $p.View.Count -eq 0)
    $p=Confirm-Change (Set-WtTicketPreferences $data -Due @{days=7} -View @('due') -Sort @{auto=$true;column='id';direction='desc'})
    Wait-WtTestWrites; Initialize-WtSettings
    $p=Get-WtTicketPreferences $data
    Assert-WtTest '기존 정렬 설정 무시와 원문 유지, 표시 한 개 저장' ($p.Sort.auto -and $p.Sort.column -eq 'id' -and
        (Get-WtSetting tickets.sort).column -eq '옛정렬' -and $p.View.Count -eq 1 -and $p.View[0] -eq 'due')
    $p=Confirm-Change (Set-WtTicketPreferences $data -View $null)
    Assert-WtTest '기본 표시 복귀' ($null -eq $p.View)
    foreach ($due in '2026-12-28','2026-12-19','2026-12-21',$null,'2026-12-19','2026-12-29',$null,'2026-12-01',$null) {
        [void](Confirm-Change (New-WtTicket $data @{title='마감';due=$due} -At ($data.Next -eq 4 ? $later : $at)))
    }
    [void](Confirm-Change (Set-WtTicketStatus $data 8 done $later))
    [void](Confirm-Change (Set-WtTicketStatus $data 9 done $at))
    $sorted=Find-WtTicket $data -Auto
    Assert-WtTest '자동 정렬 세 묶음 · 동점 번호 내림차순 · 완료 우선 분리' (
        ($sorted.Items.id -join ',') -ceq '000005,000002,000003,000001,000006,000004,000007,000008,000009') ($sorted.Items.id -join ',')
    foreach ($stage in 'late','today','soon','later','none') {
        $expected=@($sorted.Items | Where-Object { (Get-WtTicketDueStage $_ $today 7) -eq $stage })
        $filtered=Find-WtTicket $data -Filter @{due=@($stage)} -Auto -Today $today
        Assert-WtTest "마감 단계와 필터 $stage" ($expected.Count -and ($expected.id -join ',') -eq ($filtered.Items.id -join ','))
    }
    $prior=Find-WtTicket $data '마감'
    $cache=$data.ListSource.Text
    [void](Confirm-Change (Set-WtTicketFields $data 4 @{title='새 제목';due='2026-12-01'}))
    Assert-WtTest '저장 뒤 한 행만 검색 캐시 갱신 · 자동 정렬 및 배지' (
        (Find-WtTicket $data '새 제목').Items.Count -eq 1 -and (Find-WtTicket $data '마감').Items.Count -eq 8 -and
        [object]::ReferenceEquals($cache,$data.ListSource.Text) -and (Find-WtTicket $data -Auto).Items[0].id -eq '000004' -and $data.OpenCount -eq 7)
    [void](Confirm-Change (Set-WtTicketDeleted $data 4))
    Assert-WtTest '삭제 시 배지 감소' ($data.OpenCount -eq 6)
    [void](Confirm-Change (Set-WtTicketDeleted $data 4 $false))
    Assert-WtTest '복원 시 배지 복구' ($data.OpenCount -eq 7)
}
Invoke-TicketCase '체크 줄 편집과 고아 번호' {
    Write-WtStore 'tickets/000001' -Items @() -Extra @{checks=@(); keep='보존'}
    $checks=@(@{text='확인';at=$at;note='가'*4000})
    $template=Confirm-Change (Set-WtTicketTemplate $data '설명' @(@{text='중복';note='1'},@{text='중복';note='2'}))
    Assert-WtTest '동일 체크 글의 설명 순서' (((Get-WtTicketTemplateChecks $template).note -join ',') -eq '1,2')
    $row=Confirm-Change (New-WtTicket $data @{title='체크'} $template.id -Checks $checks)
    Assert-WtTest '기존 상세 번호 건너뛰기와 체크 전체 교체' (
        $row.id -eq '000002' -and (Open-WtStore 'tickets/000001').Doc.keep -eq '보존' -and
        $data.Detail.Checks.Count -eq 1 -and $data.Detail.Checks[0].note.Length -eq 4000)
    $checks[0].note='가'*4001
    Assert-WtTest '참고 4001자 거부' ((Test-Refused (Set-WtTicketFields $data 2 @{} -Checks $checks)) -and
        (Test-Refused (Set-WtTicketTemplate $data '긴 참고' $checks)))
    $checks[0].text='고친 줄'; $checks[0].note="표`n| 값 |"
    [void](Confirm-Change (Set-WtTicketFields $data 2 @{} -Checks $checks))
    Wait-WtTestWrites
    $d=Open-WtTicketDetail $data 2
    Assert-WtTest '글과 참고를 고쳐도 체크 시각 보존' ($d.Checks[0].at -eq $at -and $d.Checks[0].note -ceq $checks[0].note)
    [void](Confirm-Change (Set-WtTicketFields $data 2 @{} -Checks @()))
    Assert-WtTest '모두 지우기' (!$data.Detail.Checks.Count)
    Wait-WtTestWrites
    $path=Get-WtStorePath 'tickets/000002'
    [IO.File]::Move($path,(Join-Path $test.Data '상세 보관.json'))
    Assert-WtTest '상세를 연 뒤 파일이 없어져도 빈 파일을 만들지 않는다' (
        (Test-Refused (Set-WtTicketRecord $data 2 add '확인')) -and !(Test-WtStore 'tickets/000002'))
}
Invoke-TicketCase '기록 순서와 첨부 낱개 복원' {
    [void](Confirm-Change (New-WtTicket $data @{title='기록'}))
    $a=Confirm-Change (Set-WtTicketRecord $data 1 add '먼저' -At $at)
    $b=Confirm-Change (Set-WtTicketRecord $data 1 add '나중' -At $later)
    $early='2026-01-01T00:00:00+09:00'
    $r=Confirm-Change (Set-WtTicketRecord $data 1 retime -RecordId $b.id -RecordAt $early)
    Assert-WtTest '생성 전으로 이동 · 최초 입력 시각' ($r.entered -eq $later -and $data.Detail.Items[0].id -eq $b.id)
    $r=Confirm-Change (Set-WtTicketRecord $data 1 retime -RecordId $b.id -RecordAt $at)
    Assert-WtTest '같은 시각은 처음 적은 순 · 재수정 시 entered 불변' ($data.Detail.Items[0].id -eq $a.id -and $r.entered -eq $later)
    $r=Confirm-Change (Set-WtTicketRecord $data 1 retime -RecordId $b.id -RecordAt $later)
    Assert-WtTest '원래 시각 복귀 시 entered 제거 · 미래 거부' (!$r.PSObject.Properties['entered'] -and
        (Test-Refused (Set-WtTicketRecord $data 1 retime -RecordId $b.id -RecordAt '2099-01-01T00:00:00+09:00')))
    $files=@(Write-WtDataText 'tickets/000001' 'A.txt' '하나'; Write-WtDataText 'tickets/000001' 'B.txt' '둘')
    $r=Confirm-Change (Set-WtTicketRecord $data 1 add '' $files)
    [void](Write-WtDataText 'tickets/000001/removed' 'A.txt' '이전')
    $r=Confirm-Change (Set-WtTicketRecord $data 1 removeFile -RecordId $r.id -FileName 'A.txt')
    Assert-WtTest '같은 이름은 새 이름으로 보관 · 한 개 유지' ($r.removed[0].removedName -eq 'A (2).txt' -and
        $r.files.Count -eq 1 -and !$r.deleted -and $data.Rows['000001'].files -eq 1)
    $r=Confirm-Change (Set-WtTicketRecord $data 1 removeFile -RecordId $r.id -FileName 'B.txt')
    Assert-WtTest '글 없는 마지막 첨부는 기록도 삭제' ($r.deleted -and !$data.Rows['000001'].files)
    Wait-WtTestWrites
    $data=Open-WtTicketData
    [void](Write-WtDataText 'tickets/000001' 'A.txt' '새 파일')
    $r=Confirm-Change (Set-WtTicketRecord $data 1 restoreFile -RecordId $r.id -FileName 'A (2).txt')
    Assert-WtTest '재시작 후 첨부 한 개와 기록 동시 복원, 나머지는 영구 보관' (!$r.deleted -and $r.files[0].name -eq 'A (2).txt' -and
        $r.removed.Count -eq 1 -and $data.Rows['000001'].files -eq 1 -and [IO.File]::Exists((Join-Path (Get-WtTicketPath 1) 'removed/B.txt')))
}
Invoke-TicketCase '응답 폼, 값의 격리와 기록' {
    $body="제목: {번호} {제목}`n`n{{원문}} {요청자}님 {요청자}`n| 대상 | {대상} |`n| 업무 | {업무} |`n`n1. {내용}`n2. {선택}"
    $form=Confirm-Change (Set-WtTicketReply $data add -Name '안내' -Body $body)
    $copy=Confirm-Change (Set-WtTicketReply $data copy $form.id '사본')
    Assert-WtTest '복사한 폼의 다른 ID, 중복 거부' ($copy.id -ne $form.id -and $copy.body -ceq $body -and
        (Test-Refused (Set-WtTicketReply $data rename $copy.id ' 안내 ')))
    [void](Confirm-Change (Set-WtTicketReply $data rename $copy.id '새 이름'))
    [void](Confirm-Change (Set-WtTicketReply $data save $copy.id -Body '{제목}'))
    [void](Confirm-Change (Set-WtTicketReply $data delete $copy.id))
    Assert-WtTest '삭제한 폼은 숨긴다' ($copy.id -notin (Get-WtTicketReplies $data).id)
    $back=Confirm-Change (Set-WtTicketReply $data restore $copy.id)
    Assert-WtTest '이름과 본문 복원' ($back.name -eq '새 이름' -and $back.body -eq '{제목}')
    Assert-WtTest '변수 순서, 중복과 이스케이프, 30자 제한' (
        ((Get-WtTicketReplyVariables $body) -join ',') -ceq '번호,제목,요청자,대상,업무,내용,선택' -and
        @(Get-WtTicketReplyVariables ('{'+('가'*31)+'}{'+('나'*30)+'}')).Count -eq 1)
    $job=@(Get-WtTicketClasses $data class2)[0]
    foreach ($n in 1,2) {
        [void](Confirm-Change (New-WtTicket $data @{title="제목$n";requester="담당$n";class2=$job.id;due='2026-12-28'} -At $at))
    }
    $r=Get-WtTicketReply $data $form.id 1
    Assert-WtTest '미입력 순서, 미완성 기록 차단, 티켓 자동 채우기' (
        !$r.Ready -and ($r.Missing -join ',') -eq '대상,내용,선택' -and $r.Subject -eq '000001 제목1' -and
        (Test-Refused (Add-WtTicketReplyRecord $data 1 $form.id)))
    Wait-WtTestWrites
    $store=$data.Store
    $path=Get-WtStorePath tickets
    $before=[IO.File]::GetLastWriteTimeUtc($path)
    $manual=@{'대상'='\\SRV-01\a|<나>&';'내용'="내용`n다음";'요청자'='직접'}
    [void](Confirm-Change (Set-WtTicketReplyValues $data $form.id $manual @('선택','내용') 1))
    Wait-WtTestWrites
    $r=Get-WtTicketReply $data $form.id 1
    Assert-WtTest '비워 두기, 입력 우선, 표·목록·일반 글과 HTML 특수문자' ($r.Ready -and $r.Blank.Count -eq 1 -and
        $r.Text.Contains('대상: \\SRV-01\a|<나>&') -and $r.Text.Contains('{원문} 직접님 직접') -and $r.Text.Contains('업무: 공유폴더') -and
        $r.Html.Contains('|&lt;나&gt;&amp;') -and $r.Html.Contains('내용<br>다음') -and $r.Html.Contains('<ol style=') -and
        $r.Html.Contains('cellspacing="0"') -and $r.Html -notmatch '<style|class=')
    Assert-WtTest '응답 입력은 상세에만 저장하고 목록 핸들·디스크 모두 불변' (
        [object]::ReferenceEquals($store,$data.Store) -and $before -eq [IO.File]::GetLastWriteTimeUtc($path) -and
        (Read-WtJsonFile (Get-WtStorePath 'tickets/000001')).replies.($form.id).blank[0] -eq '선택')
    [void](Confirm-Change (Set-WtTicketReplyValues $data $copy.id @{'제목'='세션'}))
    Assert-WtTest '티켓·폼 간 격리, 티켓 없는 값은 세션에만' (
        !(Get-WtTicketReply $data $form.id 2).Ready -and (Get-WtTicketReply $data $copy.id 1).Text -eq '제목1' -and
        (Get-WtTicketReply $data $copy.id).Text -eq '세션')
    [void](Confirm-Change (Set-WtTicketFields $data 1 @{title='수정';requester='다른 이름'}))
    Wait-WtTestWrites
    $data=Open-WtTicketData
    $r=Get-WtTicketReply $data $form.id 1
    Assert-WtTest '다시 열 때 직접 쓴 값은 유지하고 나머지는 티켓 변경 반영' (
        $r.Subject -eq '000001 수정' -and $r.Values.요청자 -eq '직접' -and $r.Ready -and !(Get-WtTicketReply $data $copy.id).Ready)
    $record=Confirm-Change (Add-WtTicketReplyRecord $data 1 $form.id)
    Assert-WtTest '응답 기록에 완성된 일반 글 첨부' ($record.text -eq '응답: 안내' -and
        [IO.File]::ReadAllText((Get-WtTicketPath 1 $record.files[0].name)) -ceq $r.Text)
}
if (Test-WtTestWpf) {
    Invoke-TicketCase '기능별 설정 지연 조회' -Legacy {
        # 가짜 등록 두 개만 있는 폴더에서 선택하지 않은 모듈은 계속 지연 상태여야 한다.
        $folder=Join-Path $test.App 'addons'
        [void][IO.Directory]::CreateDirectory($folder)
        $source=@'
# @wt-addon {"id":"sample-id","title":"가짜","icon":59425,"order":10,"hooks":["SettingRows"],"parts":true}
Register-WtAddon -Id 'sample-id' -Title '가짜' -NewView {} -SettingRows {
    @{Group='표';Wide=[Windows.Controls.Border]::new();Action=@{Text='동작';Click={'확인'}}}
    @{Tab='업무시간';Label='값';Control=[Windows.Controls.TextBox]::new()}
}
Register-WtPart -Parent 'sample-id' -Id 'part' -Title '하위' -NewList {} -NewView {} -SettingRows {
    @{Label='하위';Control=[Windows.Controls.Border]::new()}
}
'@
        foreach ($key in 'sample-first','sample-next') {
            Set-Content (Join-Path $folder "$key.psm1") ($source.Replace('sample-id',$key)) -Encoding utf8
        }
        Import-WtAddonDirectory $folder
        Assert-WtTest '설정 조회 전 두 기능 모두 지연' ((Get-WtAddon -Id sample-first).Lazy -and (Get-WtAddon -Id sample-next).Lazy)
        $rows=@(Get-WtAddonSettingRows -AddonId sample-first)
        Assert-WtTest '단일 기능과 하위 모듈만 조회, Wide와 Action 유지' (
            $rows.Count -eq 3 -and $rows[0].Tab -ceq 'sample-first' -and $rows[0].Wide -is [Windows.UIElement] -and
            (& $rows[0].Action.Click) -eq '확인' -and $rows[1].Tab -eq '업무시간' -and $rows[2].Label -eq '하위' -and (Get-WtAddon -Id sample-next).Lazy)
        Set-WtSetting addons.disabled @('sample-next')
        Assert-WtTest '꺼진 기능은 누르더라도 불러오지 않는다' (!(Get-WtAddonSettingRows -AddonId sample-next) -and (Get-WtAddon -All -Id sample-next).Lazy)
    }
    Invoke-TicketCase '클립보드 형식' {
        $html='<p>한글과 영문 ABC 😊</p>'
        $clip=New-WtHtmlClipboardData $html '일반 글'
        $bytes=$clip.GetData('HTML Format').ToArray()
        $utf8=[Text.Encoding]::UTF8
        $offset=@{}
        foreach ($match in [regex]::Matches($utf8.GetString($bytes),'(StartHTML|EndHTML|StartFragment|EndFragment):(\d{10})\r\n')) {
            $offset[$match.Groups[1].Value]=[int]$match.Groups[2].Value
        }
        Assert-WtTest 'CF_HTML 한글 UTF-8 바이트 4개 오프셋과 UnicodeText' (
            $offset.Count -eq 4 -and $offset.EndHTML -eq $bytes.Length -and
            $utf8.GetString($bytes,$offset.StartHTML,6) -ceq '<html>' -and
            $utf8.GetString($bytes,$offset.StartFragment,($offset.EndFragment-$offset.StartFragment)) -ceq $html -and
            $utf8.GetString($bytes,($offset.StartFragment-20),20) -ceq '<!--StartFragment-->' -and
            $utf8.GetString($bytes,$offset.EndFragment,18) -ceq '<!--EndFragment-->' -and $clip.GetData('UnicodeText') -ceq '일반 글')
        $desc=[byte[]]::new(596); $desc[0]=1
        [Text.Encoding]::Unicode.GetBytes('확인.msg').CopyTo($desc,76)
        $clip.SetData('FileGroupDescriptorW',[IO.MemoryStream]::new($desc))
        $clip.SetData('FileContents',[IO.MemoryStream]::new([byte[]](1,2,3)))
        $payload=Get-WtClipboardPayload $clip
        Assert-WtTest '가상 파일이 일반 글에 우선' ($payload.Kind -eq 'file' -and $payload.Name -ceq '확인.msg' -and
            $payload.Text -eq '확인' -and ($payload.Bytes -join ',') -eq '1,2,3')
        $clip.SetData('FileContents',[object]::new())
        $payload=Get-WtClipboardPayload $clip
        Assert-WtTest '읽지 못하는 메일은 글로 오인하지 않는다' ($payload.Kind -eq 'other' -and
            $payload.Reason -ceq '메일을 바로 붙이지 못했습니다. 바탕 화면으로 끌어 저장한 뒤 그 파일을 붙이세요.')
    }
}
if ($failures.Count) { throw ($failures -join [Environment]::NewLine) }
