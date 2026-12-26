# 화면 없이 옛 자료와 새 자료를 같은 저장소로 읽고 쓴다.
#Requires -Version 7.6
$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path $PSScriptRoot TicketContacts.psm1),(Join-Path $PSScriptRoot TicketData.psm1) -DisableNameChecking -Force
$test=New-WtTestData 'ticket-people'

function Confirm-Change($Result) {
    if (!$Result.Success) { throw "$($Result.Reason) $($Result.Detail)" }
    $Result.Value
}
function Get-SavedText($Store) { [IO.File]::ReadAllText((Get-WtStorePath $Store)) }

try {
    $at='2026-12-20T09:00:00+09:00'
    $old=@{id='000001';title='이전 판';requester='이전 글';created=$at;edited=$at;status='open';rev=1;future=@{n=7}}
    Write-WtStore tickets -Items @($old) -Extra @{next=2;futureTop=@('남김',$null)}
    Write-WtStore tickets/000001 -Items @() -Extra @{ticket=$old;checks=@();futureDetail='유지'}
    $before=Get-SavedText tickets
    $data=Open-WtTicketData
    $row=$data.Rows['000001']
    Assert-WtTest '옛 요청자는 읽기만 하고 잇지 않는다' (
        $row.people.Count -eq 1 -and $row.people[0].name -ceq '이전 글' -and !$row.people[0].contact -and
        (Find-WtTicket $data '이전 글').Items.Count -eq 1 -and (Get-SavedText tickets) -ceq $before -and
        $data.Contacts.Count -eq 0 -and (Get-WtTicketRoles $data).key -ceq 'requester')
    $linked=Confirm-Change (Set-WtTicketPerson $data 1 link 0)
    $first=$linked.people[0].contact
    Assert-WtTest '이어지지 않은 줄 하나로 연락처를 만들어 잇는다' ($data.Contacts[$first].name -eq '이전 글')
    $role=Confirm-Change (Set-WtTicketColumn $data add -Name ' 담당 ' -Kind person)
    $key=$role.key
    $choice=Confirm-Change (Save-WtTicketColumn $data '' '서비스' '' @(@{name='항목'}))
    Assert-WtTest '고정 칸 · 역할 · 고르기 사이의 이름 겹침과 요청자 삭제 거부' (
        !(Set-WtTicketColumn $data add -Name '제목' -Kind person).Success -and
        !(Set-WtTicketColumn $data rename $key ' 서비스 ').Success -and
        !(Set-WtTicketColumn $data add -Name ' 담당 ').Success -and
        !(Save-WtTicketColumn $data $choice.key '요청자').Success -and !(Set-WtTicketColumn $data remove requester).Success)

    $a=Confirm-Change (Set-WtTicketContact $data add -Fields @{name='가';company='가게';dept='지원팀';role=$key;phone='내선';mail='미정';note='참고'})
    $b=Confirm-Change (Set-WtTicketContact $data add -Fields @{name='나';company='회사';dept='개발'})
    $c=Confirm-Change (Set-WtTicketContact $data add -Fields @{name='가';company='가게';dept='다른 팀'})
    Assert-WtTest '이름과 회사명과 부서명이 모두 같을 때만 겹친다' (
        !(Set-WtTicketContact $data edit $c.id @{dept=' 지원팀 '}).Success -and
        !(Set-WtTicketContact $data add -Fields @{name='가';company='가게';dept='지원팀'}).Success)
    foreach ($field in @{name=100;company=100;dept=100;phone=50;mail=200;note=1000}.GetEnumerator()) {
        Assert-WtTest "$($field.Key) 글자 수 한도" (!(Set-WtTicketContact $data edit $b.id @{$field.Key=('글'*($field.Value+1))}).Success)
    }
    Assert-WtTest '이름 찾기의 범위와 비고 찾기 · 회사와 역할 조건' (
        @(Find-WtTicketContact $data '가게').Count -eq 2 -and (Find-WtTicketContact $data '지원팀').id -eq $a.id -and
        !(Find-WtTicketContact $data '참고') -and (Get-WtTicketContacts $data '참고' @{company=@('가게');role=@($key)}).id -eq $a.id -and
        @(Get-WtTicketContacts $data '' @{company='가게'} dept desc)[0].id -eq $a.id)
    $dept={ param($direction) @(Get-WtTicketContacts $data '' @{} dept $direction).dept -join ',' }
    Assert-WtTest '빈 칸은 오름차순과 내림차순 모두 끝에 놓는다' ((& $dept asc) -ceq '개발,다른 팀,지원팀,' -and (& $dept desc) -ceq '지원팀,다른 팀,개발,')
    Assert-WtTest '부서명 조건은 회사명과 짝으로 견주고, 값이 없는 연락처는 빈 글로 고른다' (
        (Get-WtTicketContacts $data '' @{dept=@("가게`n지원팀")}).id -eq $a.id -and !(Get-WtTicketContacts $data '' @{dept=@("회사`n지원팀")}) -and
        (Get-WtTicketContacts $data '' @{company=@('')}).id -eq $first -and @(Get-WtTicketContacts $data '' @{role=@('',$key)}).Count -eq 4)
    [void](Confirm-Change (Set-WtTicketContactPreferences @{column='dept';direction='desc'} @('name','dept') @{company=@('가게')}))

    $fields=@{title='두 번째';$choice.key=$choice.items[0].id}
    $bad=@(@{name='저장 전';role=$key},@{name='저장 전';role=$key})
    Assert-WtTest '새 티켓의 중복 줄을 거부할 때 연락처도 남기지 않는다' (
        !(New-WtTicket $data $fields -People $bad).Success -and !(Find-WtTicketContact $data '저장 전'))
    $ticket=Confirm-Change (New-WtTicket $data $fields -People @(@{contact=$a.id},@{contact=$a.id;role='requester'},@{contact=$b.id;role='requester'}))
    [void](Confirm-Change (New-WtTicket $data @{title='세 번째'} -People @(@{role=$key;contact=$b.id})))
    $id=$ticket.id
    Assert-WtTest '한 사람이 두 역할이어도 한 건, 같은 역할에 또 넣거나 바꿀 수 없다' (
        (Get-WtTicketContactCounts $data)[$a.id] -eq 1 -and !(Set-WtTicketPerson $data $id add -Contact $a.id).Success -and
        !(Set-WtTicketPerson $data $id role 0 requester).Success -and $ticket.requester -ceq '가' -and
        (Get-WtTicketPeopleText $data $ticket requester) -ceq '가 외 1' -and ((Get-WtTicketPeople $data $ticket).Index -join ',') -eq '1,2,0')
    $counts=Get-WtTicketContactCounts $data
    $most=@(Get-WtTicketContacts $data '' @{} tickets desc $counts)
    Assert-WtTest '티켓 수는 넘겨받은 것을 쓰고, 고르기 컬럼도 쓰는 티켓을 센다' (
        $counts[$b.id] -eq 2 -and $most[0].id -eq $b.id -and $most[0].Tickets -eq 2 -and !$most[-1].Tickets -and !@(Get-WtTicketContacts $data)[0].Tickets -and
        (Get-WtTicketRoleUsage $data $choice.key).Tickets -eq 1 -and (Get-WtTicketRoleUsage $data requester).Tickets -eq 2)
    $form=Confirm-Change (Set-WtTicketReply $data add -Name '변수 시험' -Body '{담당} {책임} {요청자} {접수} {서비스} {분류명}')
    Wait-WtTestWrites
    $before=Get-SavedText tickets
    $detail=Get-SavedText "tickets/$id"
    $forms=Get-SavedText ticket-replies
    $sorted=Find-WtTicket $data '가' @{} $key asc
    Assert-WtTest '이름을 바꾸기 전 검색과 정렬' ($sorted.Items.Count -eq 1 -and $sorted.Items[0].id -eq $id)
    [void](Confirm-Change (Set-WtTicketContact $data edit $a.id @{name='하'}))
    Wait-WtTestWrites
    $sorted=Find-WtTicket $data '' @{} $key asc
    $view=Find-WtTicket $data '하' @{person=$a.id} $key desc
    Assert-WtTest '티켓 두 파일은 그대로 두고 표시 · 검색 · 조건 · 정렬에 새 이름을 쓴다' (
        (Get-SavedText tickets) -ceq $before -and (Get-SavedText "tickets/$id") -ceq $detail -and
        ($sorted.Items.id -join ',') -eq '000003,000002,000001' -and $view.Items.Count -eq 1 -and $view.Chips[0] -ceq '사람: 하 (가게)' -and
        (Get-WtTicketPeopleText $data $ticket requester) -ceq '하 외 1' -and !(Find-WtTicket $data '가').Items.Count)
    [void](Confirm-Change (Set-WtTicketColumn $data rename $key '책임'))
    [void](Confirm-Change (Set-WtTicketColumn $data rename requester '접수'))
    [void](Confirm-Change (Save-WtTicketColumn $data $choice.key '분류명' '' $choice.items))
    Wait-WtTestWrites
    $values=(Get-WtTicketReply $data $form.id $id).Values
    $counts=Get-WtTicketRoleUsage $data $key
    Assert-WtTest '폼 원문은 그대로, 사람과 고르기의 지금 이름과 옛 이름으로 채운다' (
        (Get-SavedText ticket-replies) -ceq $forms -and $values.담당 -ceq '하' -and $values.책임 -ceq '하' -and
        $values.요청자 -ceq '하, 나' -and $values.접수 -ceq '하, 나' -and $values.서비스 -ceq '항목' -and $values.분류명 -ceq '항목' -and
        $counts.Tickets -eq 2 -and $counts.Contacts -eq 1 -and $counts.Replies -eq 1)
    [void](Confirm-Change (Set-WtTicketColumn $data rename $choice.key '담당'))
    Assert-WtTest '지금 이름이 다른 컬럼의 옛 이름을 이긴다' ((Get-WtTicketReply $data $form.id $id).Values.담당 -ceq '항목')
    [void](Confirm-Change (Set-WtTicketColumn $data remove $key))
    $next=Confirm-Change (Set-WtTicketColumn $data add -Kind person -Name 'QA')
    Assert-WtTest '지운 역할은 목록과 연락처에서 숨기고 티켓에 남긴다. 지운 번호를 다시 쓰지 않는다' (
        $key -eq 'person1' -and $next.key -eq 'person2' -and $key -notin $data.Preferences.Columns.order -and
        !(Get-WtTicketContacts $data '참고').role -and $data.Contacts[$a.id].role -eq $key -and
        (Get-WtTicketPeople $data $ticket).RoleName -contains '책임' -and !(Set-WtTicketColumn $data rename person2 '책임').Success -and
        !(Set-WtTicketColumn $data add -Name ' qa ').Success)
    $again=Confirm-Change (Set-WtTicketColumn $data add -Kind person -Name ' 책임 ')
    Assert-WtTest '같은 이름을 더하면 옛 키와 역할이 돌아온다' (
        $again.key -eq $key -and $again.was -contains '담당' -and (Get-WtTicketContacts $data '참고').role -eq $key)
    [void](Confirm-Change (Set-WtTicketColumn $data remove $next.key))
    [void](Confirm-Change (Set-WtTicketColumn $data restore $next.key))
    [void](Confirm-Change (Set-WtTicketColumn $data remove $choice.key))
    Assert-WtTest '지운 고르기 이름은 다른 고르기로 바꿔 쓸 수 없다' (
        !(Save-WtTicketColumn $data class1 '담당').Success -and !(Set-WtTicketColumn $data rename class1 '담당').Success)
    [void](Confirm-Change (Set-WtTicketColumn $data restore $choice.key))

    [void](Confirm-Change (Set-WtTicketPreferences $data -Filter @{person=$a.id} -Sort @{column=$key;direction='asc'} -View @($key,'requester')))
    Wait-WtTestWrites
    Initialize-WtSettings
    $data=Open-WtTicketData
    $prefs=$data.Preferences
    $cp=Get-WtTicketContactPreferences
    Assert-WtTest '옛 목록 정렬과 사람 정렬은 따로, 조건과 보기 · 연락처 설정도 다시 읽는다' (
        $prefs.Filter.person -eq $a.id -and $prefs.Sort.column -eq $key -and $prefs.View -contains $key -and
        (Get-WtSetting tickets.peopleSort).column -eq $key -and (Get-WtSetting tickets.listSort).column -eq 'id' -and
        $cp.sort.direction -eq 'desc' -and $cp.columns.Count -eq 2 -and $cp.filter.company -contains '가게')
    [void](Confirm-Change (Set-WtTicketPreferences $data -Sort @{column='requester';direction='asc'}))
    Assert-WtTest '요청자도 사람 정렬에만 쓴다' ((Get-WtSetting tickets.listSort).column -eq 'id' -and (Get-WtSetting tickets.peopleSort).column -eq 'requester')
    [void](Confirm-Change (Set-WtTicketPreferences $data -Sort @{column='title';direction='desc'}))
    Assert-WtTest '다른 열 정렬은 사람 정렬을 비운다' (!(Get-WtSetting tickets.peopleSort) -and (Get-WtSetting tickets.listSort).column -eq 'title')

    $row=Confirm-Change (Set-WtTicketFields $data $id @{requester='가';title='새 제목'})
    Assert-WtTest '지금 이름과 저장 이름이 달라도 옛 화면이 요청자를 그대로 보내면 연결을 남긴다' (
        $row.requester -ceq '가' -and $row.people.Count -eq 3 -and $row.people[1].contact -eq $a.id -and
        (Get-WtTicketPeopleText $data $row requester) -ceq '하 외 1')
    # 치는 중인 글: 끝 글자를 마저 치면 맞는 사람까지, 글이 든 사람을 앞에 둔다
    foreach ($spec in @('이영희','',''),@('김민진','',''),@('닭갈비','',''),@('가나','','이영팀')) { [void](Confirm-Change (Set-WtTicketContact $data add -Fields @{name=$spec[0];company=$spec[1];dept=$spec[2]})) }
    $typed=foreach ($text in '잉','이여','이영','이영ㅎ','이영흐','김민지','닥','닭ㄱ','이영이','(이','ab') { "$text=$(@(Find-WtTicketContact $data $text).name -join '+')" }
    Assert-WtTest '한글 조합 중에도 이어질 사람을 찾는다' (($typed -join ',') -ceq '잉=이영희+가나,이여=이영희+가나,이영=이영희+가나,이영ㅎ=이영희,이영흐=이영희,김민지=김민진,닥=,닭ㄱ=닭갈비,이영이=,(이=,ab=') ($typed -join ',')
    [void](Confirm-Change (Set-WtTicketContact $data delete $a.id))
    Assert-WtTest '연락처를 지우면 저장 이름으로 보이고 이름 찾기와 사람 조건에서 빠진다' (
        (Get-WtTicketPeopleText $data $row requester) -eq '가 외 1' -and !(Find-WtTicketContact $data '하') -and
        !(Find-WtTicket $data '하').Items.Count -and !(Find-WtTicket $data -Filter @{person=$a.id}).Items.Count)
    [void](Confirm-Change (Set-WtTicketContact $data restore $a.id))
    Assert-WtTest '되살린 연락처의 지금 이름으로 다시 잇는다' ((Find-WtTicket $data '하').Items.Count -eq 1)
    $row=Confirm-Change (Set-WtTicketPerson $data 3 add -Role requester -Name '새 연락처')
    $row=Confirm-Change (Set-WtTicketPerson $data 3 role 1 person2)
    Assert-WtTest '새 이름으로 연락처를 만들고 역할을 옮기면 요청자를 비운다' (
        $null -eq $row.requester -and $row.people[1].role -eq 'person2' -and (Find-WtTicketContact $data '새 연락처').id -eq $row.people[1].contact)
    $row=Confirm-Change (Set-WtTicketPerson $data 3 remove 1)
    Assert-WtTest '한 줄만 빼고 연락처는 남긴다' ($row.people.Count -eq 1 -and (Find-WtTicketContact $data '새 연락처').id)

    # 옛 판처럼 아는 칸만 바꾼다. 사람과 나중 판의 칸은 저장소에 그대로 둔다.
    Wait-WtTestWrites
    $store=Open-WtStore tickets
    $items=$store.Items
    $items[1].requester='옛 판 수정'
    Set-WtField $items[1].people[0] futureLine '유지'
    $items[0].requester=$null
    [void](Save-WtStore $store $items)
    $setup=Open-WtStore ticket-setup
    [void](Save-WtStore $setup $setup.Items @{classes=$setup.Doc.classes;columns=$setup.Doc.columns})
    $store=Open-WtStore ticket-contacts
    Set-WtField $store.Items[0] futureContact '유지'
    [void](Save-WtStore $store $store.Items)
    $data=Open-WtTicketData
    $row=$data.Rows[$id]
    Assert-WtTest '옛 판이 바꾸거나 비운 요청자가 이기고 다른 역할은 남는다' (
        !$data.Rows['000001'].people.Count -and $row.people.Count -eq 2 -and !$row.people[0].contact -and
        $row.people[0].name -ceq '옛 판 수정' -and $row.people[1].contact -ceq $a.id -and
        (Get-WtTicketPeopleText $data $row $key) -eq '하' -and (Find-WtTicket $data '옛 판 수정').Items.Count -eq 1)
    $line=Get-WtTicketPersonLine $data $id 0
    $kept=Get-WtTicketPersonLine $data $id 1
    $count=$data.Contacts.Count
    foreach ($index in 1,0) { [void](Confirm-Change (Set-WtTicketPerson $data $id remove $index)) }
    $row=Confirm-Change (Restore-WtTicketPerson $data $id 0 $line)
    $row=Confirm-Change (Restore-WtTicketPerson $data $id 1 $kept)
    Assert-WtTest '뺀 줄은 같은 자리에 모르는 칸까지 돌아오고 연락처를 새로 만들지 않는다' (
        $row.people.Count -eq 2 -and !$row.people[0].contact -and $row.requester -ceq '옛 판 수정' -and
        $row.people[1].contact -ceq $a.id -and $row.people[1].futureLine -eq '유지' -and $data.Contacts.Count -eq $count)
    [void](Confirm-Change (Set-WtTicketFields $data 1 @{title='고침'}))
    [void](Confirm-Change (Set-WtTicketPerson $data $id link 0))
    [void](Confirm-Change (Set-WtTicketContact $data edit $first @{mail='변경'}))
    Wait-WtTestWrites
    $list=Read-WtJsonFile (Get-WtStorePath tickets)
    $detail=Read-WtJsonFile (Get-WtStorePath "tickets/$id")
    Assert-WtTest '목록과 상세 사본의 사람 · 요청자가 같고 모르는 칸도 남긴다' (
        $list.futureTop[0] -eq '남김' -and $list.items[0].future.n -eq 7 -and $list.items[1].people[1].futureLine -eq '유지' -and
        $detail.ticket.people[1].futureLine -eq '유지' -and $detail.ticket.people[0].contact -ceq $list.items[1].people[0].contact -and
        $detail.ticket.requester -ceq '옛 판 수정' -and (Read-WtJsonFile (Get-WtStorePath tickets/000001)).futureDetail -eq '유지' -and
        (Read-WtJsonFile (Get-WtStorePath ticket-contacts)).items[0].futureContact -eq '유지' -and !(Get-WtDataUnsaved))
} finally { Wait-WtTestWrites; Remove-WtTestData $test }
