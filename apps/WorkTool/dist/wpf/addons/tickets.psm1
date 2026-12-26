# @wt-addon {"id":"tickets","title":"티켓","icon":59861,"group":"일과","order":25,"hooks":["SettingRows"],"styles":["Table"]}
# WorkTool 새 버전(WPF) — tickets 애드온 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- addons\tickets\TicketContacts.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketContacts' -ScriptBlock {
<#
Initialize-WtTicketContacts (Data, Store) → 연락처 원문과 id 표를 연다. 지운 연락처도 표에는 남긴다
Set-WtTicketContact (Data, Action, Id, Fields, At) → add · edit · delete · restore 결과의 Value는 연락처
New-WtTicketContactRow (Data, Fields, At) · Save-WtTicketContactRows (Data, Rows) → 티켓에서 더하는 연락처들을 모아 한 번에 저장
Get-WtTicketContacts (Data, Query, Filter, Sort, Direction, Counts) → 연락처 목록. role은 보이는 키, RoleName은 이름, Tickets는 Counts를 줬을 때의 티켓 수
Find-WtTicketContact (Data, Query) → 치는 중인 글로 이름 · 회사명 · 부서명에서 찾은 연락처. 이름이 그 글로 시작하는 사람 → 글이 든 사람 → 끝 글자를 마저 치면 맞는 사람 차례다
Get-WtTicketContactCounts (Data) → 연락처 id별 티켓 수. 티켓이 없는 연락처는 빠진다
Get-WtTicketContactPreferences () → Sort · Columns · Filter
Set-WtTicketContactPreferences (Sort, Columns, Filter) → 기억한 조건
#>
$ErrorActionPreference='Stop'
$script:limits=@{name=100;company=100;dept=100;phone=50;mail=200;note=1000}
Register-WtSettingDefault 'tickets.contacts' @{sort=@{column='name';direction='asc'};columns=@('name','company','dept','phone','mail','role');filter=@{}}

class WtTicketContact {
    [string]$id
    [string]$name
    [string]$company
    [string]$dept
    [string]$phone
    [string]$mail
    [string]$role
    [string]$note
    [string]$deleted
    [long]$rev
    hidden [int]$slot
}
class WtTicketContactRow {
    [string]$id
    [string]$name
    [string]$company
    [string]$dept
    [string]$phone
    [string]$mail
    [string]$role
    [string]$RoleName
    [string]$note
    [int]$Tickets
}
function Initialize-WtTicketContacts($Data,$Store) {
    $Data.ContactStore=$Store
    $Data.Contacts=[Collections.Generic.Dictionary[string,WtTicketContact]]::new($Store.Items.Length,[StringComparer]::Ordinal)
    $items=$Store.Items
    if (!$items.Length) { return }
    $reader=New-WtTicketReader ([WtTicketContact])
    $contacts=[Linq.Enumerable]::ToArray([Linq.Enumerable]::Select[object,WtTicketContact]($items,$reader))
    for ($i=0; $i -lt $items.Length; $i++) {
        $item=$contacts[$i]
        if (!$item -and $items[$i] -isnot [Text.Json.JsonElement]) { $item=ConvertTo-WtTicketContact $items[$i] }
        if ($item.id) { $item.slot=$i; $Data.Contacts[$item.id]=$item }
    }
}
function ConvertTo-WtTicketContact($Raw) {
    $item=[WtTicketContact]::new()
    foreach ($field in 'id','name','company','dept','phone','mail','role','note','deleted','rev') { $item.$field=$Raw.$field }
    $item
}
function Set-WtContactFields($Data,$Row,$Fields) {
    foreach ($key in $script:limits.Keys) {
        if (!$Fields.ContainsKey($key)) { continue }
        $value=([string]$Fields.$key).Trim()
        if ($value.Length -gt $script:limits[$key]) { throw "이 칸에는 $($script:limits[$key]) 글자까지 쓸 수 있습니다." }
        Set-WtField $Row $key ($value ? $value : $null)
    }
    if (!$Row.name) { throw '연락처 이름을 비울 수 없습니다.' }
    if ($Fields.ContainsKey('role')) {
        if ($Fields.role -and $Fields.role -cne $Row.role -and $Fields.role -cnotin @(Get-WtTicketRoles $Data).key) { throw '역할을 찾을 수 없습니다.' }
        Set-WtField $Row role ($Fields.role ? $Fields.role : $null)
    }
}
function Assert-WtContactName($Data,$Row) {
    foreach ($other in $Data.Contacts.Values) {
        if (!$other.deleted -and $other.id -cne $Row.id -and $other.name -ieq $Row.name -and
            [string]$other.company -ieq [string]$Row.company -and [string]$other.dept -ieq [string]$Row.dept) {
            throw '이름과 회사명, 부서명이 같은 연락처가 있습니다.'
        }
    }
}
function New-WtTicketContactRow($Data,$Fields,$At) {
    $row=@{id=(New-WtId);created=$At;deleted=$null;role=$null;company=$null;dept=$null;phone=$null;mail=$null;note=$null}
    Set-WtContactFields $Data $row $Fields
    Assert-WtContactName $Data $row
    Set-WtItemEdited $row $At
    $row
}
function Save-WtTicketContactRows($Data,[object[]]$Rows) {
    if (!$Rows.Count) { return }
    $slot=$Data.ContactStore.Items.Length
    $Data.ContactStore=Save-WtStore $Data.ContactStore ($Data.ContactStore.Items+$Rows) -Deferred
    foreach ($row in $Rows) {
        $item=ConvertTo-WtTicketContact $row
        $item.slot=$slot++
        $Data.Contacts[$item.id]=$item
    }
}
function Set-WtTicketContact($Data,[ValidateSet('add','edit','delete','restore')]$Action,[string]$Id,[hashtable]$Fields=@{},[string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $store=$Data.ContactStore
        Assert-WtStoreCurrent $store
        if ($Action -eq 'add') {
            $row=New-WtTicketContactRow $Data $Fields $At
            Save-WtTicketContactRows $Data @($row)
            return $Data.Contacts[$row.id]
        }
        $old=$Data.Contacts[$Id]
        if (!$old -or [bool]$old.deleted -ne ($Action -eq 'restore')) { throw '연락처를 찾을 수 없습니다.' }
        $items=$store.Items.Clone()
        $slot=$old.slot
        $row=Copy-WtTicketFields $items[$slot]
        $items[$slot]=$row
        if ($Action -eq 'edit') { Set-WtContactFields $Data $row $Fields }
        if ($Action -ne 'delete') { Assert-WtContactName $Data $row }
        Set-WtField $row deleted ($Action -eq 'delete' ? $At : $null)
        Set-WtItemEdited $row $At
        $item=ConvertTo-WtTicketContact $row
        $item.slot=$slot
        $Data.ContactStore=Save-WtStore $store $items -Deferred
        $Data.Contacts[$item.id]=$item
        $item
    }
}
function Get-WtTypingPattern([string]$Text) {
    $first='ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ'; $last=' ㄱㄲㄳㄴㄵㄶㄷㄹㄺㄻㄼㄽㄾㄿㅀㅁㅂㅄㅅㅆㅇㅈㅊㅋㅌㅍㅎ'
    $any={ param($sound) $at=0xAC00+588*$first.IndexOf($sound); "[$sound$([char]$at)-$([char]($at+587))]" }
    $end=$Text[-1]; $head=[regex]::Escape($Text.Substring(0,$Text.Length-1))
    if ($first.Contains($end)) { return $head+(& $any $end) }
    $code=[int]$end-0xAC00
    if ($code -lt 0 -or $code -gt 11171) { return }
    $tail=$code%28; $open=0xAC00+$code-$tail
    if (!$tail) {
        $more=@{8=3;13=3;18=1}[[int][Math]::Floor($code%588/28)]
        return "$head[$end-$([char]($open+28*$more+27))]"
    }
    $grown=[char]($open+(@{1=3;4=6;8=15;17=18}[$tail] ?? $tail))
    $split=@{ㄳ='ㄱㅅ';ㄵ='ㄴㅈ';ㄶ='ㄴㅎ';ㄺ='ㄹㄱ';ㄻ='ㄹㅁ';ㄼ='ㄹㅂ';ㄽ='ㄹㅅ';ㄾ='ㄹㅌ';ㄿ='ㄹㅍ';ㅀ='ㄹㅎ';ㅄ='ㅂㅅ'}[[string]$last[$tail]]
    $stay=$split ? [char]($open+$last.IndexOf($split[0])) : [char]$open
    "$head(?:[$end-$grown]|$stay$(& $any ($split ? $split[1] : $last[$tail])))"
}
function Find-WtTicketContact($Data,[string]$Query) {
    $Query=$Query.Trim()
    $e=[Linq.Expressions.Expression]
    $item=$e::Parameter([WtTicketContact],'item')
    $q=$e::Constant($Query)
    $match=$e::Constant([StringComparison]::OrdinalIgnoreCase)
    $contains=[string].GetMethod('Contains',[type[]]@([string],[StringComparison]))
    $starts=[string].GetMethod('StartsWith',[type[]]@([string],[StringComparison]))
    $isMatch=[regex].GetMethod('IsMatch',[type[]]@([string]))
    $texts=@(foreach ($key in 'name','company','dept') { $e::Coalesce($e::Property($item,$key),$e::Constant('')) })
    $exact=$e::Constant($false)
    foreach ($text in $texts) { $exact=$e::OrElse($exact,$e::Call($text,$contains,$q,$match)) }
    $found=$exact; $late=$e::Constant(2)
    $pattern=$Query ? (Get-WtTypingPattern $Query) : $null
    if ($pattern) {
        $typing=$e::Constant([regex]::new($pattern,'IgnoreCase,CultureInvariant'))
        foreach ($text in $texts) { $found=$e::OrElse($found,$e::Call($typing,$isMatch,$text)) }
        $late=$e::Condition($e::Call($e::Constant([regex]::new("^$pattern",'IgnoreCase,CultureInvariant')),$isMatch,$texts[0]),$e::Constant(2),$e::Constant(3))
    }
    $order=$e::Condition($e::Call($texts[0],$starts,$q,$match),$e::Constant(0),$e::Condition($exact,$e::Constant(1),$late))
    $active=$e::Call([string].GetMethod('IsNullOrEmpty'),$e::Property($item,'deleted'))
    $parameters=[Linq.Expressions.ParameterExpression[]]@($item)
    $test=$e::Lambda([Func[WtTicketContact,bool]],$e::AndAlso($active,$found),$parameters).Compile()
    $rank=$e::Lambda([Func[WtTicketContact,int]],$order,$parameters).Compile()
    [Linq.Enumerable]::ToArray([Linq.Enumerable]::OrderBy([Linq.Enumerable]::Where($Data.Contacts.Values,$test),$rank))
}
function New-WtContactLambda($Row,$Body) {
    [Linq.Expressions.Expression]::Lambda([Func`2].MakeGenericType($Row.Type,$Body.Type),$Body,[Linq.Expressions.ParameterExpression[]]@($Row))
}
function New-WtContactFunction($Row,$Body) { (New-WtContactLambda $Row $Body).Compile() }
function Get-WtTicketContactCounts($Data) {
    $e=[Linq.Expressions.Expression]; $q=[Linq.Enumerable]; $isEmpty=[string].GetMethod('IsNullOrEmpty')
    $tickets=$Data.ListSource.Summaries
    $row=$e::Parameter($tickets.GetType().GetElementType(),'row'); $people=$e::Property($row,'people')
    $line=$e::Parameter($people.Type.GetElementType(),'line'); $id=$e::Property($line,'contact')
    $linked=$e::Call($q,'Where',[type[]]@($line.Type),[Linq.Expressions.Expression[]]@($people,(New-WtContactLambda $line $e::Not($e::Call($isEmpty,$id)))))
    $ids=$e::Call($q,'Select',[type[]]@($line.Type,[string]),[Linq.Expressions.Expression[]]@($linked,(New-WtContactLambda $line $id)))
    $ids=$e::Call($q,'Distinct',[type[]]@([string]),[Linq.Expressions.Expression[]]@($ids))
    $live=$q::Where($tickets,(New-WtContactFunction $row $e::Call($isEmpty,$e::Property($row,'deleted'))))
    $key=$e::Parameter([string],'id')
    $pairs=$q::CountBy($q::SelectMany($live,(New-WtContactFunction $row $ids)),(New-WtContactFunction $key $key),[StringComparer]::Ordinal)
    [Collections.Generic.Dictionary[string,int]]::new($pairs,[StringComparer]::Ordinal)
}
$script:contactKeys=@{}
function Get-WtContactKeys([string]$Column) {
    if (!$script:contactKeys[$Column]) {
        $e=[Linq.Expressions.Expression]
        $row=$e::Parameter([WtTicketContactRow],'row')
        $value=$e::Property($row,$Column)
        $missing=$Column -eq 'Tickets' ? $e::Equal($value,$e::Constant(0)) : $e::Call([string].GetMethod('IsNullOrEmpty'),$value)
        $script:contactKeys[$Column]=@{Missing=(New-WtContactFunction $row $missing); Value=(New-WtContactFunction $row $value)}
    }
    $script:contactKeys[$Column]
}
function Get-WtTicketContacts($Data,[string]$Query,$Filter=@{},[string]$Sort='name',[string]$Direction='asc',$Counts) {
    if (!$Counts -and $Sort -eq 'tickets') { $Counts=Get-WtTicketContactCounts $Data }
    $roles=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    foreach ($role in (Get-WtTicketRoles $Data)) { $roles[$role.key]=$role.name }
    $e=[Linq.Expressions.Expression]; $empty=$e::Constant(''); $extensions=[Collections.Generic.CollectionExtensions]
    $item=$e::Parameter([WtTicketContact],'item'); $row=$e::Variable([WtTicketContactRow],'row')
    $steps=[Collections.Generic.List[Linq.Expressions.Expression]]::new()
    $steps.Add($e::Assign($row,$e::Convert($e::Call([Runtime.CompilerServices.RuntimeHelpers].GetMethod('GetUninitializedObject'),$e::Constant([WtTicketContactRow],[type])),[WtTicketContactRow])))
    foreach ($field in 'id','name','company','dept','phone','mail','note') { $steps.Add($e::Assign($e::Property($row,$field),$e::Property($item,$field))) }
    $roleName=$e::Property($row,'RoleName')
    $steps.Add($e::Assign($roleName,$e::Call($extensions,'GetValueOrDefault',[type[]]@([string],[string]),[Linq.Expressions.Expression[]]@($e::Constant($roles),$e::Coalesce($e::Property($item,'role'),$empty)))))
    $steps.Add($e::IfThen($e::NotEqual($roleName,$e::Constant($null,[string])),$e::Assign($e::Property($row,'role'),$e::Property($item,'role'))))
    if ($Counts) { $steps.Add($e::Assign($e::Property($row,'Tickets'),$e::Call($extensions,'GetValueOrDefault',[type[]]@([string],[int]),[Linq.Expressions.Expression[]]@($e::Constant($Counts),$e::Property($item,'id'))))) }
    $steps.Add($row)
    $active=$e::Call([string].GetMethod('IsNullOrEmpty'),$e::Property($item,'deleted'))
    $rows=[Linq.Enumerable]::Where($Data.Contacts.Values,(New-WtContactFunction $item $active))
    $rows=[Linq.Enumerable]::Select($rows,(New-WtContactFunction $item ($e::Block([Linq.Expressions.ParameterExpression[]]@($row),$steps))))

    $row=$e::Parameter([WtTicketContactRow],'row'); $test=$null
    $text=@{}; foreach ($field in 'name','company','dept','phone','mail','role','RoleName','note') { $text[$field]=$e::Coalesce($e::Property($row,$field),$empty) }
    $pair=$e::Call([string].GetMethod('Concat',[type[]]@([string],[string],[string])),$text.company,$e::Constant("`n"),$text.dept)
    $checks=@(foreach ($key in 'company','dept','role') {
        $wanted=[Collections.Generic.HashSet[string]]::new([string[]]@($Filter.$key | Where-Object { $null -ne $_ }),[StringComparer]::OrdinalIgnoreCase)
        if ($wanted.Count) { $e::Call($e::Constant($wanted),$wanted.GetType().GetMethod('Contains',[type[]]@([string])),($key -eq 'dept' ? $pair : $text[$key])) }
    })
    if ($Query.Trim()) {
        $contains=[string].GetMethod('Contains',[type[]]@([string],[StringComparison])); $any=$null
        foreach ($field in 'name','company','dept','phone','mail','RoleName','note') {
            $hit=$e::Call($text[$field],$contains,$e::Constant($Query.Trim()),$e::Constant([StringComparison]::OrdinalIgnoreCase))
            $any=$any ? $e::OrElse($any,$hit) : $hit
        }
        $checks+=$any
    }
    foreach ($check in $checks) { $test=$test ? $e::AndAlso($test,$check) : $check }
    if ($test) { $rows=[Linq.Enumerable]::Where($rows,(New-WtContactFunction $row $test)) }

    $keys=Get-WtContactKeys ($Sort -eq 'role' ? 'RoleName' : $Sort)
    $thenBy=$Direction -eq 'desc' ? 'ThenByDescending' : 'ThenBy'; $order=[StringComparer]::CurrentCultureIgnoreCase
    $sorted=[Linq.Enumerable]::OrderBy($rows,$keys.Missing)
    if ($Sort -eq 'tickets') { $sorted=[Linq.Enumerable]::$thenBy($sorted,$keys.Value) } else { $sorted=[Linq.Enumerable]::$thenBy($sorted,$keys.Value,$order) }
    if ($Sort -ne 'name') { $sorted=[Linq.Enumerable]::ThenBy($sorted,(Get-WtContactKeys name).Value,$order) }
    [Linq.Enumerable]::ToArray($sorted)
}
function Get-WtTicketContactPreferences { Get-WtSetting 'tickets.contacts' }
function Set-WtTicketContactPreferences($Sort,$Columns,$Filter) {
    $given=$PSBoundParameters
    Invoke-WtTicketChange {
        $prefs=Copy-WtItem (Get-WtTicketContactPreferences)
        foreach ($key in $given.Keys) { Set-WtField $prefs $key $given[$key] }
        Invoke-WtQueuedStoreWrite { Set-WtSetting 'tickets.contacts' $prefs }
        $prefs
    }
}
Export-ModuleMember -Function Initialize-WtTicketContacts, New-WtTicketContactRow, Save-WtTicketContactRows,
    Set-WtTicketContact, Get-WtTicketContacts, Find-WtTicketContact,
    Get-WtTicketContactCounts, Get-WtTicketContactPreferences, Set-WtTicketContactPreferences
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketContacts.psm1 끝 ----

# ---- addons\tickets\TicketData.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketData' -ScriptBlock {
<#
티켓 목록과 설정은 열 때 읽고 상세는 번호를 열 때 읽는다. 바꾸는 함수는 Success · Reason · Value를 돌려준다.
열어 받은 자료는 읽기 전용이다. 바꾸는 함수에 같은 Data를 넘기면 다음 저장에 쓸 핸들도 갱신한다.
Open-WtTicketData () → Store · Setup · ContactStore(각각 State · Error) · Classes · People · Contacts(id 표) · Next · Broken · Preferences
Open-WtTicketDetail (Data, Id) → State · Error · Checks · Items(기록 원자료)
Get-WtTicketRecords (Detail) → Items(살아 있는 기록) · Broken(깨진 줄 수)
Find-WtTicket (Data, Query, Filter, Sort, Direction, Previous, -Auto, Today) → Items · Total · Broken · Reason · CountText · Chips · ChipItems
Format-WtTicketDate (Value, Today, -Check) → 목록 날짜 또는 체크 시각 글
Get-WtTicketStatus (Status) → 상태 이름
Test-WtTicketOverdue (Item, Today) → 마감일이 지났는지
Get-WtTicketColumns (Data, -All) → 순서대로 자유 컬럼. Data.Classes는 옛 화면용 첫 두 축, Data.OpenCount는 진행중 수
Set-WtTicketColumn (Data, Action, Key, Name, Parent, Id, Index, Kind) → 컬럼 또는 항목. 사람은 add 때 Kind=person, 그 뒤에는 키로 찾는다
Get-WtTicketRoles (Data) → 표시 순서의 사람 컬럼. Data.People에는 지운 컬럼도 남는다
Get-WtTicketRoleUsage (Data, Key) → 컬럼 하나를 쓰는 Tickets · Contacts · Replies 수. 고르기 컬럼도 된다
Save-WtTicketColumn (Data, Key, Name, Parent, Items) → 편집 창의 이름 · 상위 · 항목(@{id;name;parent})을 한 번에. Key를 빼면 새 컬럼
Get-WtTicketClasses (Data, Axis, -All, Parent) → 분류 항목 목록. 상위 컬럼을 지웠으면 상위가 없는 컬럼처럼 준다
Get-WtTicketClassName (Data, Axis, Id) → 뺀 항목을 포함한 이름
Get-WtTicketTemplates (Data) → 이름순 템플릿
Set-WtTicketTemplate (Data, Name, Checks, Class1, Class2, Id, -Delete, At, Fields, Reply, Notes) → 만든 · 고친 템플릿
Restore-WtTicketTemplate (Data, Id, At) → 지운 템플릿 되돌리기
Set-WtTicketClass (Data, Axis, Action, Name, Id) → 바뀐 축 또는 항목 (Action은 axis/add/rename/remove)
New-WtTicket (Data, Fields, TemplateId, At, ExtraChecks, Checks, People) → 새 티켓. People은 role과 contact 또는 name을 담은 줄들
Get-WtTicketPeople (Data, Row) → 역할 순서로 Index · Role · RoleName · Contact · Name
Get-WtTicketPersonName (Data, Person) → 지금 보이는 이름
Get-WtTicketPeopleText (Data, Row, Key) → 목록 한 칸
Set-WtTicketPerson (Data, Id, Action, Index, Role, Contact, Name, At) → add · remove · role · link 뒤의 티켓
Set-WtTicketFields (Data, Id, Fields, At, Checks) → 고친 티켓
Set-WtTicketStatus (Data, Id, Status, At) → 고친 티켓
Set-WtTicketDeleted (Data, Id, Deleted, At) → 지우거나 되살린 티켓
Set-WtTicketRelation (Data, Id, Other, -Remove, At) → 고친 두 티켓
Get-WtTicketRelations (Data, Id) → 지운 티켓을 뺀 관련 목록
Get-WtTicketUnchecked (Detail) → 체크하지 않은 줄 수
Set-WtTicketCheck (Data, Id, Index, Checked, At) → 바뀐 체크 줄
Add-WtTicketChecks (Data, Id, Lines, At) → 사본을 더한 체크 목록
Reset-WtTicketChecks (Data, Id, At) → 모두 해제한 체크 목록
Set-WtTicketRecord (Data, Id, Action, Text, Files, RecordId, At, RecordAt, FileName) → 기록 줄. restoreFile은 removedName으로 찾는다.
Add-WtTicketAttachment (Data, Id, Paths 또는 Bytes 또는 Text, Limit, Now) → 파일별 이름 · 크기 또는 Reason, 짧은 한 줄은 Text
Remove-WtTicketAttachment (Data, Id, Name) → removed 안의 이름
Get-WtTicketPath (Id, Name) → 첨부 또는 첨부 폴더의 전체 경로
Format-WtTicketAttachment (File) → 종류 · 크기 글
Get-WtTicketPreferences (Data) → Filter · Sort · Columns · View · Due · LastReply
Set-WtTicketPreferences (Data, Filter, Sort, Columns, View, Due, LastReply) → 기억한 조건
Split-WtTicketReplyDocument (Body) → 폼 원문을 작업 · 메일 머리 · 본문으로 나눈 것과 값 이름 · 짝이 맞지 않는 괄호의 줄 번호
Get-WtTicketReply (Data, ReplyId, Id) → Form · Variables · Manual · Values · Blank · Missing · Ready · Subject · Text · Html · Rows · Origins · Sources
Set-WtTicketReplyValues (Data, ReplyId, Values, Blank, Id) → 직접 입력한 값만 전달. Id를 빼면 메모리에만 둔다.
Set-WtTicketReplySource (Data, SourceId, Key, Id) → 값 공급자의 항목 고르기. Key를 비우면 고르지 않음. Cleared(비운 직접 쓴 값 수) · Undo
Restore-WtTicketReplySource (Data, Undo) → 고르기 앞의 항목과 비운 값을 되돌린다
Get-WtTicketReplyNames (Data, Id) → 티켓이 폼에 주는 이름과 지금 값
Restore-WtTicketIndex (Data) → Count · Failed(못 읽은 파일 이름)
#>
$ErrorActionPreference = 'Stop'
$script:statusNames = [ordered]@{ open='진행중'; hold='보류'; done='완료' }
$script:axes = 'class1','class2','class3','class4','class5','class6','class7','class8'
$script:fixed = 'requester','status','created','edited','due','done'
$script:columns = @('id','title') + $script:axes + $script:fixed
$script:colors = Get-WtThemeColors sky
$script:dueDefault = @{ late=$script:colors['Tint.Due']; today=(Get-WtPalette).yellow.Tint; soon=(Get-WtPalette).green.Tint; days=3 }
$script:stages = 'late','today','soon','later','none'
$script:number = [regex]::new('\A(?:[0-9]{6}|[1-9][0-9]{6,})\z')
$script:querySpec = @{ Default=''; Fields=@('') }
Register-WtSettingDefault 'tickets.filter' @{}
Register-WtSettingDefault 'tickets.columns' @{ order=$script:axes+$script:fixed; shown=$script:axes+@('status','created','done') }
Register-WtSettingDefault 'tickets.view' $null
Register-WtSettingDefault 'tickets.listSort' @{ auto=$true; column='id'; direction='desc' }
Register-WtSettingDefault 'tickets.peopleSort' $null
Register-WtSettingDefault 'tickets.due' $script:dueDefault
Register-WtSettingDefault 'tickets.lastReply' $null

class WtTicketSourceTemplate { [string]$id; [string]$name }
class WtTicketPerson { [string]$role; [string]$contact; [string]$name }
class WtTicketSummary {
    [string]$id
    [string]$title
    [string]$class1
    [string]$class2
    [string]$class3
    [string]$class4
    [string]$class5
    [string]$class6
    [string]$class7
    [string]$class8
    [Text.Json.Serialization.JsonIgnore()][int]$DueDayKey
    [string]$status
    [string]$requester
    [WtTicketPerson[]]$people
    [string]$due
    [string]$created
    [string]$edited
    [string]$done
    [WtTicketSourceTemplate]$template
    [string[]]$related
    [long]$files
    [string]$deleted
    [long]$rev
    [Text.Json.Serialization.JsonIgnore()][bool]$Usable
    [Text.Json.Serialization.JsonIgnore()][long]$Number
    [Text.Json.Serialization.JsonIgnore()][long]$CreatedTicks
    [Text.Json.Serialization.JsonIgnore()][long]$EditedTicks
    [Text.Json.Serialization.JsonIgnore()][long]$DoneTicks
}

function Invoke-WtTicketChange([scriptblock]$Operation) {
    try { $value = & $Operation; @{ Success=$true; Reason=''; Value=$value } }
    catch { New-WtTicketFailure $_.Exception.Message }
}
function New-WtTicketFailure([string]$Detail) {
    $why = $Detail -match '습니다\.?$' ? $Detail : '자료를 읽거나 저장할 수 없습니다.'
    @{ Success=$false; Reason=$why; Detail=$Detail; Value=$null }
}

function New-WtTicketClasses {
    @{ key='class1'; name='구분'; items=@() }
    @{ key='class2'; name='업무'; items=@() }
}

function New-WtTicketDateValidator([type]$Type,[string]$Format) {
    $expr=[Linq.Expressions.Expression]
    $text=$expr::Parameter([string],'text')
    $value=$expr::Variable($Type,'value')
    $parse=$Type.GetMethod('TryParseExact',[type[]]@([string],[string],[IFormatProvider],[Globalization.DateTimeStyles],$Type.MakeByRefType()))
    $call=$expr::Call($parse,[Linq.Expressions.Expression[]]@($text,$expr::Constant($Format),
        $expr::Constant([cultureinfo]::InvariantCulture),$expr::Constant([Globalization.DateTimeStyles]::None),$value))
    $field = $Type -eq [DateTimeOffset] ? 'UtcTicks' : 'DayNumber'
    $key = $expr::Property($value,$field)
    $result = $expr::Condition($call,$key,$expr::Convert($expr::Constant(-1),$key.Type))
    $body=$expr::Block([Linq.Expressions.ParameterExpression[]]@($value),[Linq.Expressions.Expression[]]@($result))
    $expr::Lambda([Func`2].MakeGenericType([string],$key.Type),$body,[Linq.Expressions.ParameterExpression[]]@($text)).Compile()

}


function New-WtRequesterExpression($Row) {
    $e=[Linq.Expressions.Expression]
    $people=$e::Property($Row,'people'); $who=$e::Property($Row,'requester')
    $person=$e::Parameter([WtTicketPerson],'person')
    $first=$e::Variable([WtTicketPerson],'first')
    $role=$e::Constant('requester')
    $match=$e::Equal($e::Property($person,'role'),$role)
    $test=$e::Lambda([Func[WtTicketPerson,bool]],$match,[Linq.Expressions.ParameterExpression[]]@($person))
    $other=$e::Lambda([Func[WtTicketPerson,bool]],$e::Not($match),[Linq.Expressions.ParameterExpression[]]@($person))
    $types=[type[]]@([WtTicketPerson])
    $empty=$e::Constant([WtTicketPerson[]]@())
    $rest=$e::Call([Linq.Enumerable],'Where',$types,[Linq.Expressions.Expression[]]@($people,$other))
    $new=$e.GetMethod('New',[type[]]@([type])).Invoke($null,@([WtTicketPerson]))
    $line=$e::MemberInit($new,[Linq.Expressions.MemberBinding[]]@(
        $e::Bind([WtTicketPerson].GetProperty('role'),$role),$e::Bind([WtTicketPerson].GetProperty('name'),$who)))
    $with=$e::Call([Linq.Enumerable],'Prepend',$types,[Linq.Expressions.Expression[]]@($rest,$line))
    $none=$e::Call([string].GetMethod('IsNullOrEmpty'),$who)
    $updated=$e::Call([Linq.Enumerable],'ToArray',$types,[Linq.Expressions.Expression[]]@($e::Condition($none,$rest,$with)))
    $same=$e::Condition($e::Equal($first,$e::Constant($null,[WtTicketPerson])),$none,$e::Equal($who,$e::Property($first,'name')))
    $e::Block([Linq.Expressions.ParameterExpression[]]@($first),[Linq.Expressions.Expression[]]@(
        $e::Assign($people,$e::Coalesce($people,$empty)),
        $e::Assign($first,$e::Call([Linq.Enumerable],'FirstOrDefault',$types,[Linq.Expressions.Expression[]]@($people,$test))),
        $e::IfThen($e::Not($same),$e::Assign($people,$updated))))
}
function New-WtTicketReader([type]$SummaryType=[WtTicketSummary]) {
    $e=[Linq.Expressions.Expression]
    $inputItem=$e::Parameter([object],'item')
    $options=[Text.Json.JsonSerializerOptions]::new()
    $options.TypeInfoResolver=[Text.Json.Serialization.Metadata.DefaultJsonTypeInfoResolver]::new()
    $options.TypeInfoResolver.Modifiers.Add([Action[Text.Json.Serialization.Metadata.JsonTypeInfo]]{
        param($Info)
        if ($Info.Type -in $SummaryType,[WtTicketSourceTemplate],[WtTicketPerson]) {
            $factory=[Runtime.CompilerServices.RuntimeHelpers].GetMethod('GetUninitializedObject').CreateDelegate([Func[object]],$Info.Type)
            [Text.Json.Serialization.Metadata.JsonTypeInfo].GetProperty('CreateObject').SetValue($Info,$factory)
        }
    })
    $options.MakeReadOnly()
    $info=$options.GetTypeInfo($SummaryType)
    $method=[Text.Json.JsonSerializer].GetMethod('Deserialize',[type[]]@([Text.Json.JsonElement],[Text.Json.Serialization.Metadata.JsonTypeInfo]))
    $read=$e::Call($method,$e::Unbox($inputItem,[Text.Json.JsonElement]),$e::Constant($info))
    $empty=$e::Constant($null,$SummaryType)
    $project=$e::Convert($read,$SummaryType)
    if ($SummaryType -eq [WtTicketSummary]) { $project=New-WtTicketProjection $project $empty }
    $body=$e::Condition($e::TypeIs($inputItem,[Text.Json.JsonElement]),
        $e::TryCatch($project,$e::Catch([Text.Json.JsonException],$empty)),$empty)
    $e::Lambda([Func`2].MakeGenericType([object],$SummaryType),$body,[Linq.Expressions.ParameterExpression[]]@($inputItem)).Compile()
}
function New-WtTicketProjection($Read,$Empty) {
    $e=[Linq.Expressions.Expression]
    $rowVar=$e::Variable([WtTicketSummary],'row')
    $status=$e::Property($rowVar,'status')
    $valid=$e::OrElse($e::Equal($status,$e::Constant('open')),
        $e::OrElse($e::Equal($status,$e::Constant('hold')),$e::Equal($status,$e::Constant('done'))))
    $checks=[Collections.Generic.List[Linq.Expressions.Expression]]::new()
    $title=$e::Property($rowVar,'title')
    $checks.Add($e::Not($e::Call([string].GetMethod('IsNullOrWhiteSpace'),$title)))
    $checks.Add($e::LessThanOrEqual($e::Property($title,'Length'),$e::Constant(200)))
    $requester=$e::Property($rowVar,'requester')
    $checks.Add($e::OrElse($e::Equal($requester,$e::Constant($null,[string])),
        $e::LessThanOrEqual($e::Property($requester,'Length'),$e::Constant(100))))
    $checks.Add($e::GreaterThanOrEqual($e::Property($rowVar,'files'),$e::Constant(0L)))
    foreach ($field in 'created','edited','due','done') {
        $prop=$e::Property($rowVar,$field)
        if ($field -eq 'due') {
            $day=$e::Assign($e::Property($rowVar,'DueDayKey'),$e::Invoke($e::Constant($script:readDay),$prop))
            $check=$e::OrElse($e::GreaterThanOrEqual($day,$e::Constant(0)),$e::Equal($prop,$e::Constant($null,[string])))
        } else {
            $ticks=$e::Assign($e::Property($rowVar,"${field}Ticks"),$e::Invoke($e::Constant($script:readTicks),$prop))
            $check=$e::GreaterThanOrEqual($ticks,$e::Constant(0L))
            if ($field -eq 'done') { $check=$e::OrElse($check,$e::Equal($prop,$e::Constant($null,[string]))) }
        }
        $checks.Add($check)
    }
    foreach ($check in $checks) { $valid=$e::AndAlso($valid,$check) }
    $e::Block([Linq.Expressions.ParameterExpression[]]@($rowVar),[Linq.Expressions.Expression[]]@(
        $e::Assign($rowVar,$Read),
        $e::IfThen($e::NotEqual($rowVar,$Empty),$e::Assign($e::Property($rowVar,'Usable'),$valid)),
        $e::IfThen($e::NotEqual($rowVar,$Empty),(New-WtRequesterExpression $rowVar)),
        $rowVar))
}
function New-WtTicketMapBuilder {
    $e=[Linq.Expressions.Expression]
    $items=$e::Parameter([WtTicketSummary[]],'items')
    $rows=$e::Parameter([hashtable],'rows'); $slots=$e::Parameter([hashtable],'slots')
    $i=$e::Variable([int],'i'); $max=$e::Variable([long],'max'); $n=$e::Variable([long],'n')
    $row=$e::ArrayIndex($items,$i); $id=$e::Property($row,'id')
    $end=$e::Label([long])
    $valid=$e::NotEqual($row,$e::Constant($null,[WtTicketSummary]))
    foreach ($check in @(
        $e::Property($row,'Usable'),
        $e::NotEqual($id,$e::Constant($null,[string])),
        $e::Call($e::Constant($script:number),[regex].GetMethod('IsMatch',[type[]]@([string])),$id),
        $e::Call([long].GetMethod('TryParse',[type[]]@([string],[long].MakeByRefType())),$id,$n),
        $e::GreaterThan($n,$e::Constant(0L)),
        $e::Not($e::Call($slots,[hashtable].GetMethod('ContainsKey'),$id))
    )) { $valid=$e::AndAlso($valid,$check) }
    $add=[hashtable].GetMethod('Add')
    $step=$e::Block([Linq.Expressions.Expression[]]@(
        $e::IfThen($e::Equal($i,$e::ArrayLength($items)),$e::Break($end,$max)),
        $e::IfThen($e::Not($valid),$e::Break($end,$e::Constant(-1L))),
        $e::Assign($e::Property($row,'Number'),$n),
        $e::IfThen($e::GreaterThan($n,$max),$e::Assign($max,$n)),
        $e::Call($slots,$add,$id,$e::Convert($i,[object])),
        $e::Call($rows,$add,$id,$row),
        $e::PostIncrementAssign($i)))
    $body=$e::Block([Linq.Expressions.ParameterExpression[]]@($i,$n,$max),[Linq.Expressions.Expression[]]@($e::Loop($step,$end)))
    $e::Lambda([Func[WtTicketSummary[],hashtable,hashtable,long]],$body,[Linq.Expressions.ParameterExpression[]]@($items,$rows,$slots)).Compile()
}
function Initialize-WtTicketIndex($Data) {
    if (!$script:readTicket) {
        $script:readTicks=New-WtTicketDateValidator ([DateTimeOffset]) "yyyy-MM-dd'T'HH:mm:sszzz"
        $script:readDay=New-WtTicketDateValidator ([DateOnly]) 'yyyy-MM-dd'
        $script:readTicket=New-WtTicketReader
        $script:mapBuilder=New-WtTicketMapBuilder
    }
    $Data.Positions = [hashtable]::new($Data.Store.Items.Length,[StringComparer]::Ordinal)
    $Data.Rows = [hashtable]::new($Data.Store.Items.Length,[StringComparer]::Ordinal)
    $Data.Broken = 0
    $Data.Next = 1L
    $positions = $Data.Positions; $rows = $Data.Rows
    $source = $Data.Store.Items
    if ($source.Length -lt 32) {
        $projected = [Linq.Enumerable]::ToArray([Linq.Enumerable]::Select[object,WtTicketSummary]($source,$script:readTicket))
    } else {
        $parallel=[Linq.ParallelEnumerable]
        $ordered=$parallel::AsOrdered($parallel::AsParallel[object]($source))
        $projected=$parallel::ToArray($parallel::Select[object,WtTicketSummary]($ordered,$script:readTicket))
    }
    $max=$script:mapBuilder.Invoke($projected,$rows,$positions)
    if ($max -ge 0) {
        $Data.Next=$max+1L
        $originals=[object[]]::new($projected.Length)
        $projected.CopyTo($originals,0)
        $Data.ListSource=@{Rows=$rows; Items=$originals; Summaries=$projected; Slots=$positions; Contacts=$Data.Contacts}
    } else {
        $rows.Clear(); $positions.Clear()
        Restore-WtTicketRows $Data $source $projected
    }
    $list=Get-WtTicketListSource $Data
    $active=[Linq.Enumerable]::Where([Linq.Enumerable]::Range(0,$rows.Count),(Get-WtTicketSelector missing deleted $list))
    $open=[Collections.Generic.HashSet[string]]::new([string[]]@('open'))
    $Data.OpenCount=[Linq.Enumerable]::Count($active,(Get-WtTicketSelector filter status $list $null $open))
    $nextNumber = 0L
    if ([long]::TryParse([string]$Data.Store.Doc.next,[ref]$nextNumber)) { $Data.Next = [Math]::Max($Data.Next,$nextNumber) }
}

function Restore-WtTicketRows($Data,$source,$projected) {
    $positions=$Data.Positions; $rows=$Data.Rows
    for ($position=0; $position -lt $source.Length; $position++) {
        $row = $projected[$position]
        if ($row) { $id = $row.id; $usable = $row.Usable }
        else {
            $raw=$source[$position]; $id=$null; $usable=$false
            if ($raw -is [Text.Json.JsonElement]) {
                $field=[Text.Json.JsonElement]::new()
                if ($raw.ValueKind -eq 'Object' -and $raw.TryGetProperty('id',[ref]$field)) { $id=$field.ToString() }
            } else {
                $row=$raw; $id=$row.id
                $usable=$row.title -is [string] -and $row.title.Trim() -and $row.title.Length -le 200 -and
                    $row.status -cin 'open','hold','done' -and $script:readTicks.Invoke($row.created) -ge 0 -and $script:readTicks.Invoke($row.edited) -ge 0 -and
                    (!$row.due -or $script:readDay.Invoke($row.due) -ge 0) -and (!$row.done -or $script:readTicks.Invoke($row.done) -ge 0)
            }
        }
        if ($id -isnot [string] -or !$script:number.IsMatch($id) -or $id -ceq '000000') { $Data.Broken++; continue }
        try { $n = [long]$id } catch { $Data.Broken++; continue }
        if ($n -ge $Data.Next) { $Data.Next = $n + 1L }
        if ($positions.ContainsKey($id)) {
            if ($rows.ContainsKey($id)) { $rows.Remove($id); $Data.Broken++ }
            $Data.Broken++; continue
        }
        $positions[$id] = $position
        if (!$usable) { $Data.Broken++; continue }
        if ($row -is [WtTicketSummary]) { $row.Number = $n }
        if ($row -isnot [WtTicketSummary]) { Sync-WtTicketRequester $row }
        $rows[$id] = $row
    }
}

function Open-WtTicketStore([string]$Name, [switch]$Compact) {
    try { Open-WtStore $Name -Compact:$Compact }
    catch { @{ Name=$Name; State='error'; Error=$_.Exception.Message; Items=@(); Doc=$null } }
}
function Open-WtTicketData {
    $data = @{ Store=(Open-WtTicketStore tickets -Compact); Setup=(Open-WtTicketStore ticket-setup); Detail=$null }
    Initialize-WtTicketContacts $data (Open-WtTicketStore ticket-contacts -Compact)
    $data.People=$data.Setup.Doc.people ?? @()
    if ('requester' -cnotin $data.People.key) { $data.People+=@{key='requester';name='요청자';removed=$false} }
    $data.Classes = $data.Setup.Doc.classes
    $data.Columns = $data.Setup.Doc.columns ?? @()
    $data.Starter = [bool]$data.Setup.Doc.starter
    $data.ReplyStore = $null
    if ($data.Setup.State -eq 'missing') { $data.Classes = @(New-WtTicketClasses) }
    elseif ($data.Setup.State -eq 'ok' -and ($data.Classes -isnot [array] -or
        @($data.Classes | Where-Object { $_.key -ceq 'class1' -and $_.items -is [array] }).Count -ne 1 -or
        @($data.Classes | Where-Object { $_.key -ceq 'class2' -and $_.items -is [array] }).Count -ne 1)) {
        $data.Setup.State = 'error'; $data.Setup.Error = '분류 자료를 읽을 수 없습니다.'
    }
    Initialize-WtTicketIndex $data
    if ($data.Setup.State -eq 'missing' -and $data.Store.State -ne 'error') {
        $pack = Import-WtTicketStarterPack $data
        if (!$pack.Success) { $data.Setup.State='error'; $data.Setup.Error=$pack.Reason }
    }
    try { $data.Preferences = Get-WtTicketPreferences $data }
    catch { $data.Preferences = @{ State='error'; Error=$_.Exception.Message; Filter=@{}; Sort=@{column='id';direction='desc'} } }
    $data
}

function Get-WtTicketAxis($Data, $Axis) {
    if ($Axis -cnotin $script:axes) { throw '분류 축을 찾을 수 없습니다.' }
    foreach ($group in ($Data.Classes + $Data.Columns)) { if ($group.key -ceq $Axis) { return $group } }
}
function Get-WtTicketColumns($Data, [switch]$All) {
    $groups = $Data.Classes + $Data.Columns
    $order = $Data.Preferences.Columns.order ?? $script:axes
    foreach ($key in $order) {
        foreach ($group in $groups) {
            if ($group.key -ceq $key -and ($All -or !$group.removed)) { $group }
        }
    }
    if ($All) { foreach ($group in $groups) { if ($group.key -notin $order) { $group } } }
}
function Get-WtTicketRoles($Data) {
    foreach ($key in $Data.Preferences.Columns.order) {
        foreach ($role in $Data.People) { if ($role.key -ceq $key -and !$role.removed) { $role } }
    }
}
function Get-WtTicketClasses($Data, [string]$Axis, [switch]$All, [string]$Parent) {
    $group = Get-WtTicketAxis $Data $Axis
    if (!$All -and $group.removed) { return }
    if (!$All -and $group.parent) {
        $parents = @{}
        $top = Get-WtTicketAxis $Data $group.parent
        foreach ($p in $top.items) { if (!$p.removed -and $p.id) { $parents[$p.id]=$true } }
    }
    $free = $top.removed
    foreach ($item in $group.items) {
        if (!$item.id -or !$item.name -or ($Parent -and $item.parent -cne $Parent)) { continue }
        if ($All -or (!$item.removed -and (!$group.parent -or $free -or $parents[[string]$item.parent]))) { $item }
    }
}
function Get-WtTicketClassName($Data, [string]$Axis, [string]$Id) {
    if ($Id) { foreach ($item in (Get-WtTicketClasses $Data $Axis -All)) { if ($item.id -ceq $Id) { return $item.name } } }
    ''
}
function Get-WtTicketTemplates($Data) {
    $Data.Setup.Items | Where-Object { $_.id -is [string] -and $_.name -is [string] -and $_.name.Trim() -and
        $_.name.Length -le 100 -and !$_.deleted -and $_.checks -is [array] -and $_.checks.Count -le 50 -and
        !@($_.checks | Where-Object { $_ -isnot [string] -or $_.Length -gt 200 }).Count } | Sort-Object name
}
function Save-WtTicketSetup($Data, [object[]]$Items, [object[]]$Classes, [object[]]$Columns=$Data.Columns, [bool]$Starter=$Data.Starter, [object[]]$People=$Data.People) {
    $Data.Setup = Save-WtStore $Data.Setup $Items @{classes=$Classes;columns=$Columns;starter=$Starter;people=$People} -Background
    $Data.People=$People
    $Data.Classes = $Classes; $Data.Columns = $Columns; $Data.Starter = $Starter
}
function Assert-WtTicketChoice($Data, $Axis, $Id, $Old) {
    if (!$Id -or $Id -ceq $Old) { return }
    foreach ($choice in (Get-WtTicketClasses $Data $Axis)) { if ($choice.id -ceq $Id) { return } }
    throw '이 분류 항목은 고를 수 없습니다.'
}
function Assert-WtTicketText([string]$Value, [int]$Max, [string]$Label) {
    $hasFinal = ([int]$Label[-1] - 0xAC00) % 28 -ne 0
    if ([string]::IsNullOrWhiteSpace($Value)) { throw "$Label$($hasFinal ? '을' : '를') 비울 수 없습니다." }
    if ($Value.Length -gt $Max -or $Value -match '[\r\n]') { throw "$Label$($hasFinal ? '은' : '는') 한 줄 $Max 글자까지 쓸 수 있습니다." }
}

function Set-WtTicketClass($Data, [string]$Axis, [ValidateSet('axis','add','rename','remove')]$Action,
    [string]$Name, [string]$Id) {
    $verb = $Action -eq 'axis' ? 'rename' : "${Action}Item"
    Set-WtTicketColumn $Data $verb $Axis $Name -Id $Id
}

function Set-WtColumnName($Data,$Groups,$Group,$Name,$Person) {
    Assert-WtTicketText $Name 20 '컬럼 이름'
    $others=$Person ? ($Data.Classes+$Data.Columns) : $Data.People
    if ($Name -in '번호','제목','상태','생성일','수정일','마감일','완료일' -or
        ($others | Where-Object { !$_.removed -and $_.name.Trim() -ieq $Name })) { throw '같은 이름의 컬럼이 있습니다.' }
    if ($Group) {
        if ($Groups | Where-Object { $_.key -cne $Group.key -and $_.name.Trim() -ieq $Name }) { throw '같은 이름의 컬럼이 있습니다.' }
        if ($Group.name -cne $Name) {
            if ($Group.name -notin $Group.was) { Set-WtField $Group was (@($Group.was ?? @())+$Group.name) }
            $Group.name=$Name
        }
        return $Group
    }
    $Group = $Groups | Where-Object { $_.name.Trim() -ieq $Name } | Select-Object -First 1
    if ($Group) {
        if (!$Group.removed) { throw '같은 이름의 컬럼이 있습니다.' }
        $Group.removed=$false
        return $Group
    }
    if ($Person) {
        $max=0L
        foreach ($role in $Groups) { if ($role.key -match '^person(\d+)$') { $max=[Math]::Max($max,[long]$Matches[1]) } }
        $Group=@{key="person$($max+1)";name=$Name;removed=$false}
        $Groups.Add($Group)
        return $Group
    }
    $key = $script:axes | Where-Object { $_ -notin $Groups.key } | Select-Object -First 1
    if (!$key) {
        $old = $Groups | Where-Object removed | Sort-Object removedAt | Select-Object -First 1
        if (!$old) { throw '자유 컬럼은 8개까지 쓸 수 있습니다.' }
        $key=$old.key
        $Groups.Remove($old)
    }
    $Group=@{key=$key; name=$Name; parent=$null; removed=$false; items=@()}
    $Groups.Add($Group)
    $Group
}

function Set-WtColumnParent($Groups,$Group,[string]$Parent) {
    if ($Parent -eq $Group.parent) { return }
    if ($Parent) {
        $top = $Groups | Where-Object key -CEQ $Parent
        if (!$top -or $top.removed -or $top.parent -or $Parent -eq $Group.key -or $Group.key -in $Groups.parent) {
            throw '상위 컬럼은 한 단계만 연결할 수 있습니다.'
        }
        $first = $top.items | Where-Object { !$_.removed } | Select-Object -First 1
        if (!$first -and $Group.items.Count) { throw '상위 항목을 먼저 만들어야 합니다.' }
    }
    $seen=@{}
    foreach ($entry in $Group.items) {
        if (!$entry.removed) {
            if ($seen[$entry.name] -or $seen.Count -ge 100) { throw '합친 항목에 같은 이름이 있거나 100개를 넘습니다.' }
            $seen[$entry.name]=$true
        }
        Set-WtField $entry parent ($Parent ? $first.id : $null)
    }
    Set-WtField $Group parent ($Parent ? $Parent : $null)
}

function Set-WtColumnItem($Groups,$Group,$Action,$Name,$Id,$Parent,$Index) {
    if ($Action -eq 'addItem') { $Id='' }
    else {
        $item = $Group.items | Where-Object id -CEQ $Id | Select-Object -First 1
        if (!$item -or [bool]$item.removed -ne ($Action -eq 'restoreItem')) { throw '분류 항목을 찾을 수 없습니다.' }
        if ($Action -eq 'removeItem') { Set-WtField $item removed $true; return $item }
        if ($Action -ne 'renameItem') { $Name=$item.name }
        if (!$Parent) { $Parent=$item.parent }
    }
    Assert-WtTicketText $Name 50 '항목 이름'
    if ($Group.parent) {
        $top=$Groups | Where-Object key -CEQ $Group.parent
        if (!$Parent -or $top.removed -or $Parent -cnotin @($top.items | Where-Object { !$_.removed } | ForEach-Object id)) {
            throw '상위 항목을 고를 수 없습니다.'
        }
    } elseif ($Parent) { throw '상위 컬럼이 없습니다.' }
    $siblings=@($Group.items | Where-Object { [string]$_.parent -ceq [string]$Parent -and $_.id -cne $Id })
    $same=$siblings | Where-Object { $_.name.Trim() -ieq $Name }
    if (@($same | Where-Object { !$_.removed }).Count) { throw '같은 이름의 항목이 있습니다.' }
    $active=@($siblings | Where-Object { !$_.removed })
    if ($active.Count -ge 100) { throw '분류 항목은 100개까지 쓸 수 있습니다.' }
    if ($Action -eq 'addItem') {
        $item = $same | Select-Object -First 1
        if (!$item) { $item=@{id=(New-WtId)}; $Group.items += $item }
    }
    $moved = [string]$item.parent -cne [string]$Parent
    Set-WtField $item name $Name
    Set-WtField $item parent ($Parent ? $Parent : $null)
    Set-WtField $item removed $false
    if ($Index -ge 0 -or $moved) {
        $list=[Collections.Generic.List[object]]::new([object[]]$Group.items)
        [void]$list.Remove($item)
        if ($Index -ge 0 -and $Index -lt $active.Count) { $list.Insert($list.IndexOf($active[$Index]),$item) }
        else { $list.Add($item) }
        $Group.items=$list.ToArray()
    }
    $item
}

function Set-WtTicketColumn($Data, [ValidateSet('add','rename','remove','restore','move','setParent',
    'addItem','renameItem','removeItem','restoreItem','moveItem')]$Action, [string]$Key, [string]$Name,
    [string]$Parent, [string]$Id, [int]$Index=-1, [ValidateSet('choice','person')]$Kind='choice') {
    $changeParent=$PSBoundParameters.ContainsKey('Parent')
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        $person=$Action -eq 'add' ? ($Kind -eq 'person') : ($Key -cin $Data.People.key)
        if ($person -and ($Action -like '*Item' -or $Action -eq 'setParent' -or $changeParent)) { throw '사람 컬럼에는 항목과 상위를 둘 수 없습니다.' }
        $definitions=$person ? $Data.People : ($Data.Classes+$Data.Columns)
        $groups=[Collections.Generic.List[object]]::new([object[]]@(Copy-WtItem $definitions))
        $group=$groups | Where-Object key -CEQ $Key
        if ($Action -ne 'add' -and (!$group -or [bool]$group.removed -ne ($Action -eq 'restore'))) { throw '컬럼을 찾을 수 없습니다.' }
        $trimmed=$Name.Trim()
        if ($Action -like '*Item') {
            $changed=Set-WtColumnItem $groups $group $Action $trimmed $Id $Parent $Index
        } else {
            switch ($Action) {
                add { $group=Set-WtColumnName $Data $groups $null $trimmed $person }
                rename { $group=Set-WtColumnName $Data $groups $group $trimmed $person }
                remove {
                    if ($Key -ceq 'requester') { throw '요청자 컬럼은 지울 수 없습니다.' }
                    Set-WtField $group removed $true
                    if (!$person) { Set-WtField $group removedAt ([datetime]::UtcNow.Ticks) }
                }
                restore {
                    [void](Set-WtColumnName $Data $groups $group $group.name $person)
                    $group.removed=$false
                }
                move {
                    $cols=Copy-WtItem $Data.Preferences.Columns
                    $order=[Collections.Generic.List[string]]::new([string[]]$cols.order)
                    if ($Index -lt 0 -or $Index -ge $order.Count) { throw '컬럼 위치가 잘못되었습니다.' }
                    [void]$order.Remove($Key); $order.Insert($Index,$Key)
                    $cols.order=$order.ToArray()
                    $saved=Set-WtTicketPreferences $Data -Columns $cols
                    if (!$saved.Success) { throw $saved.Reason }
                    return $group
                }
            }
            if ($changeParent -or $Action -eq 'setParent') { Set-WtColumnParent $groups $group $Parent }
            $changed=$group
        }
        if ($person) { Save-WtTicketSetup $Data $Data.Setup.Items $Data.Classes -People $groups.ToArray() }
        else { Save-WtTicketGroups $Data $groups $Data.Setup.Items }
        $Data.Preferences=Get-WtTicketPreferences $Data
        $changed
    }
}
function Save-WtTicketColumn($Data,[string]$Key,[string]$Name,[string]$Parent,[object[]]$Items=@()) {
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        $groups=[Collections.Generic.List[object]]::new([object[]]@(Copy-WtItem ($Data.Classes+$Data.Columns)))
        $trimmed=$Name.Trim()
        $group=$groups | Where-Object key -CEQ $Key
        if ($Key -and (!$group -or $group.removed)) { throw '컬럼을 찾을 수 없습니다.' }
        $group=Set-WtColumnName $Data $groups $group $trimmed $false
        $top=$null
        if ($Parent) {
            $top=$groups | Where-Object key -CEQ $Parent
            if (!$top -or $top.removed -or $top.parent -or $Parent -ceq $group.key -or $group.key -cin @($groups | Where-Object { !$_.removed } | ForEach-Object parent)) {
                throw '상위 컬럼은 한 단계만 연결할 수 있습니다.'
            }
        }
        $parents=@(if ($top) { $top.items | Where-Object { !$_.removed } | ForEach-Object id })
        $sameParent=[string]$group.parent -ceq $Parent
        $kept=[Collections.Generic.List[object]]::new()
        $used=[Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
        $names=[Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $counts=@{}
        foreach ($row in $Items) {
            $label=([string]$row.name).Trim()
            if (!$label) { continue }
            Assert-WtTicketText $label 50 '항목 이름'
            $under=$top ? [string]$row.parent : ''
            if ($top -and $under -cnotin $parents) { throw '상위 항목을 고를 수 없습니다.' }
            if (!$names.Add("$under`n$label")) { throw '같은 이름의 항목이 있습니다.' }
            $counts[$under]++
            if ($counts[$under] -gt 100) { throw '분류 항목은 100개까지 쓸 수 있습니다.' }
            $item=if ($row.id) { $group.items | Where-Object id -CEQ $row.id | Select-Object -First 1 }
                else { $group.items | Where-Object { $_.id -and !$used.Contains($_.id) -and $_.name.Trim() -ieq $label -and (!$sameParent -or [string]$_.parent -ceq $under) } | Select-Object -First 1 }
            if ($row.id -and !$item) { throw '분류 항목을 찾을 수 없습니다.' }
            if (!$item) { $item=@{id=(New-WtId)} }
            if (!$used.Add($item.id)) { throw '같은 분류 항목이 두 번 들어 있습니다.' }
            Set-WtField $item name $label
            Set-WtField $item parent ($under ? $under : $null)
            Set-WtField $item removed $false
            $kept.Add($item)
        }
        foreach ($old in $group.items) {
            if ($old.id -and $used.Contains($old.id)) { continue }
            if (!($sameParent -and $top -and $old.parent -cnotin $parents)) { Set-WtField $old removed $true }
            $kept.Add($old)
        }
        $group.items=$kept.ToArray()
        Set-WtField $group parent ($Parent ? $Parent : $null)
        Save-WtTicketGroups $Data $groups $Data.Setup.Items
        $view=$Data.Preferences.View
        $Data.Preferences=Get-WtTicketPreferences $Data
        if (!$Key -and $null -ne $view) { [void](Set-WtTicketPreferences $Data -View @(@($view)+$group.key)) }
        $group
    }
}
function Save-WtTicketGroups($Data,$Groups,$Items,[bool]$Starter=$Data.Starter) {
    $classes=@($Groups | Where-Object key -in 'class1','class2' | Sort-Object key)
    $extra=@($Groups | Where-Object key -notin 'class1','class2' | Sort-Object key)
    Save-WtTicketSetup $Data $Items $classes $extra $Starter
}
function Save-WtTicketClasses($Data, [object[]]$Axes) {
    $field = @{ Axis=''; Index=-1 }
    $result = Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        $classes = @(Copy-WtItem $Data.Classes)
        if ($Axes.Count -ne 2) { throw '두 분류 축을 찾을 수 없습니다.' }
        foreach ($key in 'class1','class2') {
            $matching = @($Axes | Where-Object key -CEQ $key)
            if ($matching.Count -ne 1) { throw '분류 축을 찾을 수 없습니다.' }
            $axis = $matching[0]
            if ($axis.items -isnot [array]) { throw '분류 항목 목록을 읽을 수 없습니다.' }
            $group = Get-WtTicketAxis @{Classes=$classes} $key
            $field.Axis = $key
            $field.Index = -1
            [void](Set-WtColumnName $Data ($classes+$Data.Columns) $group ([string]$axis.name).Trim() $false)
            $used = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
            $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            $active = [Collections.Generic.List[object]]::new()
            foreach ($row in $axis.items) {
                $field.Index++
                $name = ([string]$row.name).Trim()
                if (!$name) { continue }
                Assert-WtTicketText $name 50 '항목 이름'
                if (!$names.Add($name)) { throw '같은 이름의 항목이 있습니다.' }
                if ($active.Count -ge 100) { throw '분류 항목은 100개까지 쓸 수 있습니다.' }
                if ($row.id) {
                    $found = @($group.items | Where-Object id -CEQ $row.id)
                    if ($found.Count -ne 1) { throw '분류 항목을 찾을 수 없습니다.' }
                    $item = $found[0]
                } else {
                    $item = $group.items | Where-Object { $_.removed -and $_.id -and $name.Equals(([string]$_.name).Trim(), [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
                    if (!$item) { $item = @{id=(New-WtId)} }
                }
                if (!$used.Add($item.id)) { throw '같은 분류 항목이 두 번 들어 있습니다.' }
                Set-WtField $item name $name
                Set-WtField $item removed $false
                $active.Add($item)
            }
            foreach ($old in $group.items) {
                if ($old.id -and $used.Contains($old.id)) { continue }
                if ($old.id) { Set-WtField $old removed $true }
                $active.Add($old)
            }
            $group.items = $active.ToArray()
        }
        $field.Axis = ''
        Save-WtTicketSetup $Data $Data.Setup.Items $classes
        $Data.Preferences = Get-WtTicketPreferences $Data
        $classes
    }
    if (!$result.Success) { $result.Field = $field }
    $result
}
Export-ModuleMember -Function Save-WtTicketClasses

function ConvertTo-WtTicketChecks([object[]]$Lines) {
    $count=0
    foreach ($line in $Lines) {
        $text=($line -is [string] ? $line : [string]$line.text).Trim()
        if (!$text) { continue }
        Assert-WtTicketText $text 200 '체크 줄'
        if (++$count -gt 50) { throw '체크 줄은 50개까지 쓸 수 있습니다.' }
        if ($line.note.Length -gt 4000) { throw '참고는 4000자까지 쓸 수 있습니다.' }
        if ($line.at -and !(ConvertFrom-WtStamp $line.at)) { throw '체크 시각을 읽을 수 없습니다.' }
        @{text=$text; at=$line.at; note=[string]$line.note}
    }
}

function Get-WtTicketTemplateChecks($Template) {
    $notes=[Collections.Generic.List[object]]::new([object[]]($Template.notes ?? @()))
    foreach ($text in $Template.checks) {
        $pair=$notes | Where-Object check -CEQ $text | Select-Object -First 1
        if ($pair) { [void]$notes.Remove($pair) }
        @{text=$text; at=$null; note=[string]$pair.note}
    }
}

function Set-WtTicketTemplate($Data, [string]$Name, [object[]]$Checks, [string]$Class1, [string]$Class2,
    [string]$Id, [switch]$Delete, [string]$At=(Get-WtStamp), [hashtable]$Fields=@{}, [string]$Reply,
    [object[]]$Notes) {
    $given=$PSBoundParameters
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        $items = [object[]]$Data.Setup.Items.Clone()
        $template = $null; $slot = -1
        for ($i=0; $i -lt $items.Count; $i++) {
            if ($Id -and $items[$i].id -ceq $Id -and !$items[$i].deleted) {
                if ($template) { throw '템플릿 번호가 겹쳤습니다.' }
                $slot = $i; $template = Copy-WtItem $items[$i]
            }
        }
        if (($Id -or $Delete) -and (!$template -or $Id -cnotin @(Get-WtTicketTemplates $Data | ForEach-Object id))) {
            throw '고칠 템플릿을 찾을 수 없습니다.'
        }
        if ($Delete) { Set-WtField $template deleted $At }
        else {
            $trimmed = $Name.Trim(); Assert-WtTicketText $trimmed 100 '템플릿 이름'
            foreach ($other in (Get-WtTicketTemplates $Data)) {
                if ($other.id -cne $Id -and $other.name.Trim() -ieq $trimmed) { throw '같은 이름의 템플릿이 있습니다.' }
            }
            if (!$template) { $template = @{id=(New-WtId); created=$At; rev=0; deleted=$null} }
            foreach ($axis in $script:axes) {
                if ($Fields.ContainsKey($axis)) { $v=$Fields[$axis] }
                elseif ($axis -eq 'class1') { $v=$Class1 }
                elseif ($axis -eq 'class2') { $v=$Class2 }
                else { continue }
                Assert-WtTicketChoice $Data $axis $v $template.$axis
                Set-WtField $template $axis ($v ? $v : $null)
            }
            if ($given.ContainsKey('Reply') -or !$Id) { Set-WtField $template reply ($Reply ? $Reply : $null) }
            $lines=@(ConvertTo-WtTicketChecks $Checks)
            if ($given.ContainsKey('Notes')) {
                foreach ($pair in $Notes) {
                    if (!$pair.check -or $pair.note.Length -gt 4000) { throw '참고는 4000자까지 쓸 수 있습니다.' }
                }
                Set-WtField $template notes $Notes
            } elseif (!$Id -or !$Checks.Count -or $Checks[0] -isnot [string]) {
                $pairs=@(foreach ($line in $lines) { if ($line.note) { @{check=$line.text; note=$line.note} } })
                $pairs+=@(foreach ($old in $template.notes) { if ($old.check -cnotin $template.checks) { $old } })
                Set-WtField $template notes $pairs
            }
            Set-WtField $template name $trimmed
            Set-WtField $template checks @($lines | ForEach-Object text)
        }
        Set-WtItemEdited $template $At
        if ($slot -lt 0) { $items += $template } else { $items[$slot] = $template }
        Save-WtTicketSetup $Data $items $Data.Classes
        $template
    }
}

function Restore-WtTicketTemplate($Data,[string]$Id,[string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        $items=[object[]]$Data.Setup.Items.Clone()
        $slot=[array]::FindIndex($items,[Predicate[object]]{ param($t) $t.id -ceq $Id })
        if ($slot -lt 0 -or !$items[$slot].deleted) { throw '되돌릴 템플릿을 찾을 수 없습니다.' }
        $template=Copy-WtItem $items[$slot]
        foreach ($other in (Get-WtTicketTemplates $Data)) { if ($other.name.Trim() -ieq $template.name.Trim()) { throw '같은 이름의 템플릿이 있습니다.' } }
        Set-WtField $template deleted $null
        Set-WtItemEdited $template $At
        $items[$slot]=$template
        Save-WtTicketSetup $Data $items $Data.Classes
        $template
    }
}

function Resolve-WtTicketDueColor([string]$Color) {
    if (!$Color) { return '' }
    if ($Color -notmatch '^#[0-9a-f]{6}$') { throw '색은 #RRGGBB 형식으로 입력해야 합니다.' }
    for ($step=0; $step -le 20; $step++) {
        $mixed=Get-WtMixedColor $Color $script:colors['Bg.Surface'] ($step/20)
        $rgb=ConvertFrom-WtHex $mixed
        $light=([Linq.Enumerable]::Max([int[]]$rgb)+[Linq.Enumerable]::Min([int[]]$rgb))/510
        if ($light -ge 0.86 -and (Get-WtContrast $mixed $script:colors['Text.Secondary']) -ge 5.5) { return $mixed }
    }
}
function Get-WtTicketDueStage($Item, [datetime]$Today=[datetime]::Today, [int]$Days=3) {
    if (!$Item.due) { return 'none' }
    if ($Item.done -or $Item.status -eq 'done') { return 'later' }
    if ($Days -lt 1 -or $Days -gt 30) { $Days=3 }
    $n=((ConvertFrom-WtDateText $Item.due)-$Today.Date).Days
    if ($n -lt 0) { return 'late' }
    if (!$n) { return 'today' }
    if ($n -le $Days) { return 'soon' }
    'later'
}

function Get-WtTicketFilter($Data,$Filter) {
    $clean=@{}
    if ($Filter.person) { $clean.person=$Filter.person }
    if ($Filter.status) { $clean.status=@($Filter.status | Where-Object { $_ -cin $script:statusNames.Keys }) }
    if ($Filter.due) { $clean.due=@($Filter.due | Where-Object { $_ -cin $script:stages }) }
    foreach ($axis in $script:axes) {
        if (!$Filter.$axis) { continue }
        $parent=(Get-WtTicketAxis $Data $axis).parent
        $clean[$axis]=@(foreach ($item in (Get-WtTicketClasses $Data $axis)) {
            if ($item.id -cin $Filter.$axis -and (!$parent -or !$Filter.$parent -or $item.parent -cin $Filter.$parent)) { $item.id }
        })
    }
    $clean
}

function Get-WtTicketPreferences($Data) {
    $filter=Get-WtSetting 'tickets.filter'
    if ($Data.Setup.State -ne 'error' -and $filter) {
        $clean=Get-WtTicketFilter $Data $filter
        $changed=[bool]$filter.template
        foreach ($k in $clean.Keys) { if ($clean[$k].Count -ne $filter.$k.Count) { $changed=$true } }
        $filter=$clean
        if ($changed) { Invoke-WtQueuedStoreWrite { Set-WtSetting 'tickets.filter' $filter } }
    }
    $sort=Get-WtSetting 'tickets.listSort'
    $peopleSort=Get-WtSetting 'tickets.peopleSort'
    $roles=@(foreach ($role in $Data.People) { if (!$role.removed) { $role.key } })
    if ($peopleSort.column -cin $roles) { $sort=@{auto=$false;column=$peopleSort.column;direction=$peopleSort.direction} }
    $due=Get-WtSetting 'tickets.due'
    $resolved=@{days=[int]((ConvertFrom-WtWhole $due.days 1 30) ?? 3)}
    foreach ($key in 'late','today','soon') {
        $value=$due.$key
        $resolved[$key]=if ($null -eq $value -or $value -eq $script:dueDefault[$key]) { $script:dueDefault[$key] }
            elseif ($value -eq '' -or $value -match '^#[0-9a-f]{6}$') { Resolve-WtTicketDueColor $value }
            else { $script:dueDefault[$key] }
    }
    $cols=Get-WtSetting 'tickets.columns'
    $keys=@(foreach ($group in ($Data.Classes+$Data.Columns)) { if (!$group.removed) { $group.key } })
    $valid=$keys+$script:fixed+$roles
    $order=[Collections.Generic.List[string]]::new()
    $shown=@($cols.shown)
    foreach ($key in $cols.order) { if ($key -in $valid -and !$order.Contains($key)) { $order.Add($key) } }
    foreach ($key in $keys) {
        if ($order.Contains($key)) { continue }
        $i=$order.Count
        while ($i -gt 0 -and $order[$i-1] -notin $keys) { $i-- }
        $order.Insert($i,$key); $shown+=$key
    }
    foreach ($key in $script:fixed) { if (!$order.Contains($key)) { $order.Add($key) } }
    foreach ($key in $roles) {
        if ($order.Contains($key)) { continue }
        $i=$order.Count
        while ($i -gt 0 -and $order[$i-1] -notin $roles) { $i-- }
        $order.Insert($i,$key); $shown+=$key
    }
    $view=Get-WtSetting 'tickets.view' -AsValue
    if ($null -ne $view) { $view=@($order | Where-Object { $_ -in $view }) }
    @{ Filter=$filter; Sort=$sort; Due=$resolved; View=$view; LastReply=(Get-WtSetting 'tickets.lastReply')
       Columns=@{order=$order.ToArray(); shown=@($order | Where-Object { $_ -in $shown })} }
}
function Set-WtTicketPreferences($Data, $Filter, $Sort, $Columns, $View, $Due, $LastReply) {
    $given=$PSBoundParameters
    Invoke-WtTicketChange {
        $settings=@{}
        if ($given.ContainsKey('Sort')) {
            if ($Sort.direction -notin 'asc','desc') { throw '정렬 조건을 사용할 수 없습니다.' }
            if ($Sort.column -cin @(Get-WtTicketRoles $Data).key) {
                $settings.peopleSort=@{column=$Sort.column; direction=$Sort.direction}
            } else {
                if ($Sort.column -notin $script:columns) { throw '정렬 조건을 사용할 수 없습니다.' }
                $settings.listSort=@{auto=[bool]$Sort.auto; column=$Sort.column; direction=$Sort.direction}
                $settings.peopleSort=$null
            }
        }
        if ($given.ContainsKey('Filter')) { $settings.filter=Get-WtTicketFilter $Data $Filter }
        foreach ($key in 'columns','view','due','lastReply') {
            if ($given.ContainsKey($key)) { $settings[$key]=$given[$key] }
        }
        Invoke-WtQueuedStoreWrite {
            foreach ($key in $settings.Keys) { Set-WtSetting "tickets.$key" $settings[$key] }
        }
        $Data.Preferences = Get-WtTicketPreferences $Data
        $Data.Preferences
    }
}
function Format-WtTicketDate([string]$Value, [datetime]$Today=[datetime]::Today, [switch]$Check) {
    if (!$Value) { return '' }
    $time = if ($Value.Length -eq 10) { ConvertFrom-WtDateText $Value } else { (ConvertFrom-WtStamp $Value).DateTime }
    if (!$time) { return '' }
    if ($Check -and $time.Date -eq $Today.Date) { return $time.ToString('HH:mm') }
    Format-WtDate $time -Kind table -Time:$Check -Today $Today
}
function Get-WtTicketStatus([string]$Status) { $script:statusNames[$Status] }
function Test-WtTicketOverdue($Item, [datetime]$Today=[datetime]::Today) {
    [bool]($Item.due -and $Item.status -cne 'done' -and [string]::CompareOrdinal($Item.due,$Today.ToString('yyyy-MM-dd')) -lt 0)
}

function ConvertTo-WtTicketSummary($Raw) {
    if ($Raw -is [WtTicketSummary]) { return $Raw }
    $row=[WtTicketSummary]::new()
    foreach ($field in $script:columns) { $row.$field=$Raw.$field }
    $row.deleted=$Raw.deleted
    $row.people=[WtTicketPerson[]]@(foreach ($line in $Raw.people) {
        [WtTicketPerson]@{role=$line.role;contact=$line.contact;name=$line.name}
    })
    if (!$Raw.people -and $Raw.requester) { $row.people=@([WtTicketPerson]@{role='requester';name=$Raw.requester}) }
    if ($Raw.template) { $row.template=@{id=$Raw.template.id; name=$Raw.template.name} }
    $row.Number=[long]$row.id
    $row.DueDayKey=$script:readDay.Invoke($row.due)
    foreach ($field in 'created','edited','done') { $row."${field}Ticks"=$script:readTicks.Invoke($row.$field) }
    $row
}

function Get-WtTicketListSource($Data) {
    if ($Data.ListSource -and [object]::ReferenceEquals($Data.ListSource.Rows,$Data.Rows)) { return $Data.ListSource }
    $items=[object[]]::new($Data.Rows.Count)
    $Data.Rows.Values.CopyTo($items,0)
    $summaries=[WtTicketSummary[]]::new($items.Length)
    $slots=@{}
    for ($i=0; $i -lt $items.Length; $i++) {
        $slots[$items[$i].id]=$i
        $summaries[$i]=ConvertTo-WtTicketSummary $items[$i]
    }
    $Data.ListSource=@{Rows=$Data.Rows; Items=$items; Summaries=$summaries; Slots=$slots; Contacts=$Data.Contacts}
    $Data.ListSource
}

function Update-WtTicketRow($Data,$Row,[switch]$New) {
    $source=$Data.ListSource
    $old=$Data.Rows[$Row.id]
    if ($New -or $old.status -ne $Row.status -or $old.deleted -ne $Row.deleted) {
        if ($old.status -eq 'open' -and !$old.deleted) { $Data.OpenCount-- }
        if ($Row.status -eq 'open' -and !$Row.deleted) { $Data.OpenCount++ }
    }
    $Data.Rows[$Row.id]=$Row
    $summary=ConvertTo-WtTicketSummary $Row
    if ($New) {
        $source.Slots[$Row.id]=$source.Items.Length
        $source.Items+=$Row
        $source.Summaries=[WtTicketSummary[]]($source.Summaries+$summary)
        if ($null -ne $source.Text) { $source.Text=[string[]]($source.Text+'') }
    }
    $i=$source.Slots[$Row.id]
    $source.Items[$i]=$Row
    $source.Summaries[$i]=$summary
    if ($null -ne $source.Text) {
        $source.Text[$i]=(Get-WtTicketSelector text '' $source $source.Names).Invoke($i)
    }
}

function Get-WtTicketLabels($Data,$Source) {
    if (![object]::ReferenceEquals($Source.Classes,$Data.Classes) -or ![object]::ReferenceEquals($Source.Columns,$Data.Columns)) {
        $Source.Classes=$Data.Classes; $Source.Columns=$Data.Columns
        $Source.Text=$null
        $Source.Names=@{}
        foreach ($axis in $script:axes) { $Source.Names[$axis]=@{} }
        foreach ($group in ($Data.Classes+$Data.Columns)) {
            if ($group.removed) { continue }
            foreach ($entry in $group.items) { if ($entry.id) { $Source.Names[$group.key][$entry.id]=$entry.name } }
        }
    }
    $Source.Names
}

function New-WtPeopleExpression($Kind,$Row,$Table,$Argument) {
    $e=[Linq.Expressions.Expression]
    $type=$Table.Type.GetGenericArguments()[1]
    $lines=$e::Property($Row,'people')
    $i=$e::Variable([int],'i'); $item=$e::Variable($type,'contact')
    $line=$e::ArrayIndex($lines,$i)
    $id=$e::Property($line,'contact'); $empty=$e::Constant('')
    $arg=$e::Convert($Argument,[string])
    $lookup=$e::Call($Table,$Table.Type.GetMethod('TryGetValue'),$e::Coalesce($id,$empty),$item)
    $live=$e::AndAlso($lookup,$e::Call([string].GetMethod('IsNullOrEmpty'),$e::Property($item,'deleted')))
    $name=$e::Condition($live,$e::Property($item,'name'),$e::Property($line,'name'))
    $test=$e::Equal($e::Property($line,'role'),$arg)
    $found=$name; $absent=$empty
    if ($Kind -in 'term','person') {
        $found=$e::Constant($true); $absent=$e::Constant($false)
        $test=if ($Kind -eq 'person') { $e::AndAlso($e::Equal($id,$arg),$live) }
            else { $e::Call($name,[string].GetMethod('Contains',[type[]]@([string],[StringComparison])),$arg,$e::Constant([StringComparison]::OrdinalIgnoreCase)) }
    }
    $end=$e::Label($found.Type)
    $step=$e::Block([Linq.Expressions.Expression[]]@(
        $e::IfThen($e::Equal($i,$e::ArrayLength($lines)),$e::Break($end,$absent)),
        $e::IfThen($test,$e::Break($end,$found)),$e::PostIncrementAssign($i)))
    $e::Block([Linq.Expressions.ParameterExpression[]]@($i,$item),[Linq.Expressions.Expression[]]@($e::Loop($step,$end)))
}

$script:selectors = @{}
function Get-WtTicketSelector([string]$Kind,[string]$Column,$Source,$Names,$Argument) {
    if ($Column -eq 'requester' -or $Column.StartsWith('person')) { $Argument=$Column; $Column='people' }
    $people=$Column -eq 'people' -or $Kind -in 'term','person'
    if ($people) { $Names=$Source.Contacts }
    $key="$Kind.$Column"
    if (!$script:selectors.ContainsKey($key)) {
        $e=[Linq.Expressions.Expression]
        $pos=$e::Parameter([int],'position')
        $rows=$e::Parameter([WtTicketSummary[]],'rows')
        $labels=$e::Parameter(($people ? $Names.GetType() : [hashtable]),'names')
        $texts=$e::Parameter([string[]],'texts')
        $arg=$e::Parameter([object],'argument')
        $row=$e::ArrayIndex($rows,$pos)
        $empty=$e::Constant('')
        $template=$e::Property($row,'template')
        $noTemplate=$e::Equal($template,$e::Constant($null,[WtTicketSourceTemplate]))
        $values=@{}
        foreach ($axis in $script:axes) {
            if ($Kind -ne 'text' -and $Column -ne $axis) { continue }
            $dict=$e::Convert($e::Call($labels,[hashtable].GetMethod('get_Item'),$e::Constant($axis)),[hashtable])
            $id=$e::Coalesce($e::Property($row,$axis),$empty)
            $values[$axis]=$e::Convert($e::Call($dict,[hashtable].GetMethod('get_Item'),$id),[string])
        }
        $value=if ($people) { New-WtPeopleExpression $Kind $row $labels $arg }
            elseif ($Column -and $values.ContainsKey($Column)) { $values[$Column] } elseif ($Column) { $e::Property($row,$Column) }
        if ($Kind -in 'group','priority','deadline') {
            $done=$e::OrElse($e::Equal($e::Property($row,'status'),$e::Constant('done')),
                $e::GreaterThanOrEqual($e::Property($row,'DoneTicks'),$e::Constant(0L)))
            $day=$e::Property($row,'DueDayKey')
            $hasDue=$e::GreaterThanOrEqual($day,$e::Constant(0))
        }
        $body=switch ($Kind) {
            group { $e::Condition($done,$e::Constant(3),$e::Condition($hasDue,$e::Constant(1),$e::Constant(2))) }
            priority {
                $e::Condition($done,$e::Negate($e::Property($row,'DoneTicks')),
                    $e::Condition($hasDue,$e::Convert($day,[long]),$e::Negate($e::Property($row,'CreatedTicks'))))
            }
            deadline {
                $bounds=$e::Convert($arg,[object[]])
                $today=$e::Convert($e::ArrayIndex($bounds,$e::Constant(0)),[int])
                $soon=$e::Convert($e::ArrayIndex($bounds,$e::Constant(1)),[int])
                $stage=$e::Condition($e::LessThan($day,$today),$e::Constant('late'),
                    $e::Condition($e::Equal($day,$today),$e::Constant('today'),$e::Constant('soon')))
                $stage=$e::Condition($e::OrElse($done,$e::GreaterThan($day,$soon)),$e::Constant('later'),$stage)
                $stage=$e::Condition($hasDue,$stage,$e::Constant('none'))
                $setType=[Collections.Generic.HashSet[string]]
                $e::Call($e::Convert($e::ArrayIndex($bounds,$e::Constant(2)),$setType),$setType.GetMethod('Contains'),$stage)
            }
            missing { $e::Call([string].GetMethod('IsNullOrEmpty'),$value) }
            person { $value }
            filter {
                $field=$e::Property($row,$Column)
                $setType=[Collections.Generic.HashSet[string]]
                $e::Call($e::Convert($arg,$setType),$setType.GetMethod('Contains'),$field)
            }
            text {
                $fields=[Linq.Expressions.Expression[]]@($e::Property($row,'id'),$e::Property($row,'title'),
                    $e::Condition($noTemplate,$empty,$e::Property($template,'name')))
                $fields += [Linq.Expressions.Expression[]]$values.Values
                $e::Call([string].GetMethod('Join',[type[]]@([string],[string[]])),$e::Constant([string][char]0),$e::NewArrayInit([string],$fields))
            }
            term {
                $text=$e::ArrayIndex($texts,$pos)
                $hit=$e::Call($text,[string].GetMethod('Contains',[type[]]@([string],[StringComparison])),
                    $e::Convert($arg,[string]),$e::Constant([StringComparison]::OrdinalIgnoreCase))
                $e::OrElse($hit,$value)
            }
            sort {
                if ($Column -eq 'id') { $e::Property($row,'Number') }
                elseif ($Column -eq 'due') { $e::Property($row,'DueDayKey') }
                elseif ($Column -in 'created','edited','done') { $e::Property($row,"${Column}Ticks") }
                elseif ($Column -eq 'status') {
                    $e::Condition($e::Equal($value,$e::Constant('open')),$e::Constant(0),
                        $e::Condition($e::Equal($value,$e::Constant('hold')),$e::Constant(1),$e::Constant(2)))
                } else { $e::Coalesce($value,$empty) }
            }
        }
        $type=[Func`2].MakeGenericType([int],$body.Type)
        $getter=$e::Lambda($type,$body,[Linq.Expressions.ParameterExpression[]]@($pos))
        $factory=[Func`5].MakeGenericType([WtTicketSummary[]],$labels.Type,[object],[string[]],$type)
        $script:selectors[$key]=$e::Lambda($factory,$getter,[Linq.Expressions.ParameterExpression[]]@($rows,$labels,$arg,$texts)).Compile()
    }
    $script:selectors[$key].Invoke($Source.Summaries,$Names,$Argument,$Source.Text)
}

function Select-WtTicketTerms($Node,$Positions,$Source) {
    switch ($Node.Kind) {
        term { return , [Linq.Enumerable]::Where($Positions,(Get-WtTicketSelector term '' $Source $null ([string]$Node.Value))) }
        not {
            $base=[Linq.Enumerable]::ToArray($Positions)
            return , [Linq.Enumerable]::Except($base,(Select-WtTicketTerms $Node.Child $base $Source))
        }
        and {
            foreach ($child in $Node.Children) { $Positions=Select-WtTicketTerms $child $Positions $Source }
            return , $Positions
        }
        or {
            $Positions=[Linq.Enumerable]::ToArray($Positions)
            $union=[Linq.Enumerable]::Empty[int]()
            foreach ($child in $Node.Children) { $union=[Linq.Enumerable]::Union($union,(Select-WtTicketTerms $child $Positions $Source)) }
            return , $union
        }
    }
}
function Find-WtTicket($Data, [string]$Query='', $Filter=@{}, [string]$Sort='id', [string]$Direction='desc', $Previous,
    [switch]$Auto, [datetime]$Today=[datetime]::Today) {
    $parsed = ConvertFrom-WtQuery $Query -Spec $script:querySpec
    if (!$parsed.Success) {
        return @{ Items=$Previous.Items; Total=$Previous.Total; Broken=$Data.Broken; CountText=$Previous.CountText; Chips=$Previous.Chips
            ChipItems=($Previous.ChipItems ?? @())
            Reason="‘$($parsed.Error.Reason.TrimEnd('.'))’ 조건으로 찾을 수 없습니다." }
    }
    $source=Get-WtTicketListSource $Data
    $names=Get-WtTicketLabels $Data $source
    $days=$Data.Preferences.Due.days ?? 3
    $stages=@{late='지남';today='오늘';soon="${days}일 안";later='그 뒤';none='없음'}
    $chipItems = @(foreach ($axis in (@('status')+$script:axes+'due')) {
        if (!$Filter.$axis) { continue }
        $label = switch ($axis) { status {'상태'} due {'마감일'} default {(Get-WtTicketAxis $Data $axis).name} }
        $labels = foreach ($choice in $Filter.$axis) {
            switch ($axis) { status { $script:statusNames[$choice] } due { $stages[$choice] }
                default { $names[$axis][$choice] } }
        }
        @{ Key=$axis; Text="${label}: $($labels -join ', ')" }
    })
    if ($Filter.person) {
        $contact=$Data.Contacts[$Filter.person]
        $label=$contact.company ? "$($contact.name) ($($contact.company))" : $contact.name
        $chipItems+=@{Key='person';Text="사람: $label"}
    }
    $chips = [string[]]@(foreach ($chip in $chipItems) { $chip.Text })
    $all=[Linq.Enumerable]::Range(0,$source.Items.Length)
    $positions=[Linq.Enumerable]::Where($all,(Get-WtTicketSelector missing deleted $source $names))
    $total=[Linq.Enumerable]::Count($positions)
    foreach ($chip in $chipItems) {
        $axis=$chip.Key
        $choices=[Collections.Generic.HashSet[string]]::new([string[]]@($Filter.$axis),[StringComparer]::Ordinal)
        if ($axis -eq 'person') { $predicate=Get-WtTicketSelector person '' $source $null $Filter.person }
        elseif ($axis -eq 'due') {
            $day=[DateOnly]::FromDateTime($Today).DayNumber
            $predicate=Get-WtTicketSelector deadline '' $source $names @($day,($day+$days),$choices)
        } else { $predicate=Get-WtTicketSelector filter $axis $source $names $choices }
        $positions=[Linq.Enumerable]::Where($positions,$predicate)
    }
    if ($parsed.Root.Kind -ne 'all') {
        if ($null -eq $source.Text) {
            $source.Text=[Linq.Enumerable]::ToArray([Linq.Enumerable]::Select($all,(Get-WtTicketSelector text '' $source $names)))
        }
        $positions=Select-WtTicketTerms $parsed.Root $positions $source
    }
    if ($Auto -or $Sort -eq 'auto') {
        $ordered=[Linq.Enumerable]::OrderBy($positions,(Get-WtTicketSelector group '' $source))
        $ordered=[Linq.Enumerable]::ThenBy($ordered,(Get-WtTicketSelector priority '' $source))
        $Sort='auto'
    } else {
        $ordered=[Linq.Enumerable]::OrderBy($positions,(Get-WtTicketSelector missing $Sort $source $names))
        $thenBy=$Direction -eq 'desc' ? 'ThenByDescending' : 'ThenBy'
        $key=Get-WtTicketSelector sort $Sort $source $names
        if ($key -is [Func[int,string]]) { $ordered=[Linq.Enumerable]::$thenBy($ordered,$key,[StringComparer]::CurrentCultureIgnoreCase) }
        else { $ordered=[Linq.Enumerable]::$thenBy($ordered,$key) }
    }
    if ($Sort -ne 'id') { $ordered=[Linq.Enumerable]::ThenByDescending($ordered,(Get-WtTicketSelector sort id $source $names)) }
    $original=[object[]].GetMethod('Get').CreateDelegate([Func[int,object]],$source.Items)
    $rows=[Linq.Enumerable]::ToArray([Linq.Enumerable]::Select($ordered,$original))
    $countText = if ($Query.Trim() -or $chips.Count) { "${total}개 중 $($rows.Count)개" } else { "${total}개" }
    @{ Items=$rows; Total=$total; Broken=$Data.Broken; CountText=$countText; Chips=$chips; ChipItems=$chipItems; Reason='' }
}

function Get-WtTicketNumber([string]$Id) {
    $Id = $Id.Trim()
    $n = 0L
    if ($Id -cnotmatch '\A[0-9]+\z' -or ![long]::TryParse($Id,[ref]$n) -or $n -lt 1) { throw '티켓 번호를 읽을 수 없습니다.' }
    $n.ToString('D6')
}
function Get-WtTicketRow($Data, [string]$Id, [switch]$IncludeDeleted) {
    $row = $Data.Rows[(Get-WtTicketNumber $Id)]
    if (!$row -or ($row.deleted -and !$IncludeDeleted)) { throw '해당 티켓을 찾을 수 없습니다.' }
    $row
}
function Open-WtTicketDetail($Data, [string]$Id) {
    try {
        $key = Get-WtTicketNumber $Id
        $store = Open-WtStore "tickets/$key"
        $checks = $store.Doc.checks
        if ($store.State -eq 'missing') {
            $checks=@()
            if ($Data.Positions.ContainsKey($key)) { $store.State='error'; $store.Error='기존 티켓의 상세 파일이 없습니다.' }
        }
        if ($store.State -eq 'ok' -and $checks -isnot [array]) { $store.State='error'; $store.Error='체크 목록을 읽을 수 없습니다.' }
        $Data.Detail = @{ Id=$key; Store=$store; Checks=$checks; Replies=($store.Doc.replies ?? @{}); Sources=($store.Doc.sources ?? @{}); Items=$store.Items; State=$store.State; Error=$store.Error }
        $Data.Detail
    } catch { @{ Id=$Id; State='error'; Error=$_.Exception.Message; Checks=@(); Items=@() } }
}
function Get-WtTicketDetail($Data, $Id) {
    $detail = $Data.Detail
    if (!$detail -or $detail.Id -cne $Id) { $detail = Open-WtTicketDetail $Data $Id }
    if ($detail.State -eq 'error') { throw $detail.Error }
    Assert-WtStoreCurrent $detail.Store
    if ($detail.State -eq 'ok' -and !(Test-WtStore $detail.Store.Name)) { throw '기존 티켓의 상세 파일이 없습니다.' }
    $detail
}
function Copy-WtTicketFields($Item) {
    if ($Item -is [Text.Json.JsonElement]) { return ConvertFrom-Json -InputObject $Item.GetRawText() -DateKind String -Depth 20 }
    if ($Item -is [hashtable]) { return $Item.Clone() }
    if ($Item -is [pscustomobject] -and $Item -isnot [Collections.IDictionary]) { return $Item.PSObject.Copy() }
    Copy-WtItem $Item
}
function Sync-WtTicketRequester($Row) {
    $first=$null
    foreach ($line in $Row.people) { if ($line.role -ceq 'requester') { $first=$line.name; break } }
    if ([string]$first -ceq [string]$Row.requester) { return }
    $lines=@(
        if ($Row.requester) { @{role='requester';contact=$null;name=$Row.requester} }
        foreach ($line in $Row.people) { if ($line.role -cne 'requester') { $line } }
    )
    Set-WtField $Row people $lines
}
function New-WtTicketChange($Data, $Id, [switch]$IncludeDeleted) {
    Assert-WtStoreCurrent $Data.Store
    $row = Get-WtTicketRow $Data $Id -IncludeDeleted:$IncludeDeleted
    $raw = $Data.Store.Items[$Data.Positions[$row.id]]
    $copy = Copy-WtTicketFields $raw
    Sync-WtTicketRequester $copy
    $detail = Get-WtTicketDetail $Data $row.id
    @{ Row=$copy; Detail=$detail; Checks=$detail.Checks; Items=$detail.Items }
}
function Save-WtTicketChanges($Data, [object[]]$Changes, $At, [switch]$New) {
    Assert-WtStoreCurrent $Data.Store
    foreach ($change in $Changes) { Assert-WtStoreCurrent $change.Detail.Store }
    $items = $Data.Store.Items.Clone()
    $next = $Data.Next
    foreach ($change in $Changes) {
        $row = $change.Row; $detail = $change.Detail
        if (!$New) { Set-WtItemEdited $row $At }
        $row.edited = $At
        $detail.Store = Save-WtStore $detail.Store $change.Items @{ ticket=$row; checks=$change.Checks } -Deferred
        $detail.State='ok'; $detail.Items=$change.Items; $detail.Checks=$change.Checks
        if ($New) { $items += $row; $next = [long]$row.id + 1L } else { $items[$Data.Positions[$row.id]] = $row }
    }
    $Data.Store = Save-WtStore $Data.Store $items @{next=$next} -Deferred
    if ($New) { $Data.Positions[$row.id] = $items.Length-1; $Data.Next = $next }
    foreach ($change in $Changes) { Update-WtTicketRow $Data $change.Row -New:$New }
}
function Set-WtTicketInput($Data, $Row, $Fields) {
    foreach ($key in $Fields.Keys) {
        $v = $Fields[$key]
        if ($null -ne $v -and $v -isnot [string]) { throw '글이나 날짜로 입력한 값만 저장할 수 있습니다.' }
        switch -CaseSensitive ($key) {
            title { $v = ([string]$v).Trim(); Assert-WtTicketText $v 200 '제목' }
            requester { $v = ([string]$v).Trim(); if ($v) { Assert-WtTicketText $v 100 '요청자' } }
            due { $v = ([string]$v).Trim(); if ($v -and !(ConvertFrom-WtDateText $v)) { throw '마감일을 읽을 수 없습니다.' } }
            { $_ -cin $script:axes } { Assert-WtTicketChoice $Data $key $v $Row.$key }
            default { throw '바꿀 수 없는 칸이 있습니다.' }
        }
        Set-WtField $Row $key ($v ? $v : $null)
    }
    Assert-WtTicketText $Row.title 200 '제목'
    if ($Fields.ContainsKey('requester')) { Sync-WtTicketRequester $Row }
}

function Get-WtTicketPersonName($Data,$Person) {
    $contact=$Data.Contacts[[string]$Person.contact]
    if ($contact -and !$contact.deleted) { return $contact.name }
    $Person.name
}
function Get-WtTicketPeople($Data,$Row) {
    $roles=@(Get-WtTicketRoles $Data)+@($Data.People | Where-Object removed)
    foreach ($role in $roles) {
        for ($i=0;$i -lt $Row.people.Count;$i++) {
            $line=$Row.people[$i]
            if ($line.role -cne $role.key) { continue }
            $item=$Data.Contacts[[string]$line.contact]
            @{Index=$i;Role=$role.key;RoleName=$role.name;Contact=($item.deleted ? $null : $item.id);Name=(Get-WtTicketPersonName $Data $line)}
        }
    }
}
function Get-WtTicketPeopleText($Data,$Row,[string]$Key) {
    $count=0
    foreach ($line in $Row.people) {
        if ($line.role -cne $Key) { continue }
        if (!$count) { $name=Get-WtTicketPersonName $Data $line }
        $count++
    }
    if (!$count) { return '' }
    $count -eq 1 ? $name : "$name 외 $($count-1)"
}

function New-WtTicketPerson($Data,$Role,$Contact,[string]$Name,$At,$Pending) {
    $item=$Data.Contacts[[string]$Contact]
    if ($Contact -and (!$item -or $item.deleted)) { throw '연락처를 찾을 수 없습니다.' }
    $roles=@(Get-WtTicketRoles $Data)
    if (!$Role) { $Role=$item.role -cin $roles.key ? $item.role : $roles[0].key }
    if ($Role -cnotin $roles.key) { throw '역할을 찾을 수 없습니다.' }
    if (!$Contact) {
        $Name=$Name.Trim()
        if (!$Pending.Contains($Name)) { $Pending[$Name]=New-WtTicketContactRow $Data @{name=$Name} $At }
        $item=$Pending[$Name]
    }
    @{role=$Role;contact=$item.id;name=$item.name}
}
function Set-WtTicketPeople($Row,[object[]]$Lines) {
    $seen=@{}; $who=$null
    foreach ($line in $Lines) {
        if ($line.role -ceq 'requester' -and !$who) { $who=$line.name }
        if (!$line.contact) { continue }
        $key="$($line.role)/$($line.contact)"
        if ($seen[$key]) { throw '같은 역할에 같은 연락처가 있습니다.' }
        $seen[$key]=$true
    }
    Set-WtField $Row people $Lines
    Set-WtField $Row requester $who
}
function Set-WtTicketPerson($Data,[string]$Id,[ValidateSet('add','remove','role','link')]$Action,
    [int]$Index=-1,[string]$Role,[string]$Contact,[string]$Name,[string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change=New-WtTicketChange $Data $Id
        $lines=[Collections.Generic.List[object]]::new([object[]]($change.Row.people ?? @()))
        $pending=[ordered]@{}
        if ($Action -eq 'add') { $lines.Add((New-WtTicketPerson $Data $Role $Contact $Name $At $pending)) }
        else {
            if ($Index -lt 0 -or $Index -ge $lines.Count) { throw '사람을 찾을 수 없습니다.' }
            $line=Copy-WtTicketFields $lines[$Index]
            if ($Action -eq 'link') {
                $item=$Data.Contacts[[string]$line.contact]
                if ($item -and !$item.deleted) { throw '이미 이어진 연락처가 있습니다.' }
                $created=New-WtTicketContactRow $Data @{name=$line.name} $At
                $pending[$created.name]=$created
                Set-WtField $line contact $created.id
                $lines[$Index]=$line
            } else {
                $lines.RemoveAt($Index)
                if ($Action -eq 'role') {
                    if ($Role -cnotin @(Get-WtTicketRoles $Data).key) { throw '역할을 찾을 수 없습니다.' }
                    $line.role=$Role
                    $lines.Add($line)
                }
            }
        }
        Set-WtTicketPeople $change.Row $lines.ToArray()
        if ($pending.psbase.Count) { Save-WtTicketContactRows $Data @($pending.psbase.Values) }
        Save-WtTicketChanges $Data $change $At
        $change.Row
    }
}
function New-WtTicket($Data, [hashtable]$Fields, [string]$TemplateId, [string]$At=(Get-WtStamp), [string[]]$ExtraChecks=@(), [object[]]$Checks, [object[]]$People) {
    $explicit=$PSBoundParameters.ContainsKey('Checks')
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Store
        $numberValue=$Data.Next
        while (Test-WtStore "tickets/$($numberValue.ToString('D6'))") { $numberValue++ }
        $id=$numberValue.ToString('D6')
        $row = @{id=$id; title=''; class1=$null; class2=$null; requester=$null; due=$null; template=$null; status='open'
            created=$At; edited=$At; done=$null; deleted=$null; rev=0; files=0; related=@()}
        Set-WtTicketInput $Data $row $Fields
        $lines=@()
        if ($TemplateId) {
            $templates = @(Get-WtTicketTemplates $Data | Where-Object id -CEQ $TemplateId)
            if ($templates.Count -ne 1) { throw '템플릿을 찾을 수 없습니다.' }
            $t = $templates[0]
            $row.template = @{id=$t.id; name=$t.name}
            foreach ($axis in $script:axes) {
                if ($t.$axis -and !$row.$axis -and !($explicit -and $Fields.ContainsKey($axis)) -and $t.$axis -cin @(Get-WtTicketClasses $Data $axis | ForEach-Object id)) { $row.$axis = $t.$axis }
            }
            if (!$explicit) { $lines=@(Get-WtTicketTemplateChecks $t) }
        }
        if ($explicit) { $lines=$Checks }
        $lines=@(ConvertTo-WtTicketChecks (@($lines)+$ExtraChecks))
        $detail = Open-WtTicketDetail $Data $id
        if ($detail.State -ne 'missing') { throw '같은 번호의 상세 자료가 이미 있습니다.' }
        if ($null -ne $People) {
            $pending=[ordered]@{}
            Set-WtTicketPeople $row @(foreach ($line in $People) { New-WtTicketPerson $Data $line.role $line.contact $line.name $At $pending })
            if ($pending.psbase.Count) { Save-WtTicketContactRows $Data @($pending.psbase.Values) }
        }
        Save-WtTicketChanges $Data @(@{Row=$row; Detail=$detail; Items=@(); Checks=$lines}) $At -New
        $row
    }
}
function Set-WtTicketFields($Data, [string]$Id, [hashtable]$Fields, [string]$At=(Get-WtStamp), [object[]]$Checks) {
    $explicit=$PSBoundParameters.ContainsKey('Checks')
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id
        Set-WtTicketInput $Data $change.Row $Fields
        if ($explicit) { $change.Checks=@(ConvertTo-WtTicketChecks $Checks) }
        Save-WtTicketChanges $Data $change $At
        $change.Row
    }
}
function Set-WtTicketStatus($Data, [string]$Id, [string]$Status, [string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id
        $row = $change.Row
        if ($Status -cnotin $script:statusNames.Keys -or $row.status -ceq $Status) {
            throw '이 상태로 바꿀 수 없습니다.'
        }
        $row.status=$Status; $row.done=($Status -ceq 'done' ? $At : $null)
        Save-WtTicketChanges $Data $change $At
        $row
    }
}
function Set-WtTicketDeleted($Data, [string]$Id, [bool]$Deleted=$true, [string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id -IncludeDeleted
        if ([bool]$change.Row.deleted -eq $Deleted) { throw '지운 표시가 이미 같습니다.' }
        Set-WtField $change.Row deleted ($Deleted ? $At : $null)
        Save-WtTicketChanges $Data $change $At
        $change.Row
    }
}
function Get-WtTicketRelations($Data, [string]$Id) {
    foreach ($key in (Get-WtTicketRow $Data $Id).related) {
        if ($key -isnot [string]) { continue }
        $other = $Data.Rows[$key]; if ($other -and !$other.deleted) { $other }
    }
}
function Set-WtTicketRelation($Data, [string]$Id, [string]$Other, [switch]$Remove, [string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $left = New-WtTicketChange $Data $Id
        $key = Get-WtTicketNumber $Other
        if ($key -ceq $left.Row.id) { throw '자기 번호는 관련 티켓으로 걸 수 없습니다.' }
        $right = New-WtTicketChange $Data $key
        if (!$Remove -and ($key -cin $left.Row.related -or $left.Row.id -cin $right.Row.related)) { throw '이미 관련 티켓으로 걸려 있습니다.' }
        if ($Remove -and $key -cnotin $left.Row.related -and $left.Row.id -cnotin $right.Row.related) { throw '관련이 걸려 있지 않습니다.' }
        foreach ($side in $left,$right) {
            $target = if ($side -eq $left) { $right.Row.id } else { $left.Row.id }
            if ($Remove) { $side.Row.related = [array]::FindAll([object[]]$side.Row.related,[Predicate[object]]{ param($v) $v -cne $target }) }
            else { $side.Row.related += $target }
        }
        Save-WtTicketChanges $Data @($left,$right) $At
        $left.Row; $right.Row
    }
}
function Get-WtTicketRecords($Detail,[switch]$ForView) {
    $broken = 0
    $items = @(foreach ($line in $Detail.Items) {
        if (!$line.id -or $line.text -isnot [string] -or $line.files -isnot [array] -or !(ConvertFrom-WtStamp $line.at)) { $broken++; continue }
        if (!$line.deleted) { if ($ForView) { @{Record=$line} } else { $line } }
    })
    @{Items=$items; Broken=$broken}
}
function Get-WtTicketUnchecked($Detail) {
    @($Detail.Checks | Where-Object { $_.text -is [string] -and !$_.at }).Count
}
function Set-WtTicketCheck($Data, [string]$Id, [int]$Index, [bool]$Checked, [string]$At=(Get-WtStamp)) {
    try {
        $change = New-WtTicketChange $Data $Id
        if ($Index -lt 0 -or $Index -ge $change.Checks.Count -or $change.Checks[$Index].text -isnot [string]) { throw '체크 줄을 찾을 수 없습니다.' }
        $change.Checks = $change.Checks.Clone()
        $line = Copy-WtTicketFields $change.Checks[$Index]
        Set-WtField $line at ($Checked ? $At : $null)
        $change.Checks[$Index] = $line
        Save-WtTicketChanges $Data $change $At
        @{ Success=$true; Reason=''; Value=$line }
    } catch { New-WtTicketFailure $_.Exception.Message }
}
function Add-WtTicketChecks($Data, [string]$Id, [string[]]$Lines, [string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id
        $added=@(ConvertTo-WtTicketChecks $Lines)
        if (!$added.Count) { throw '추가할 체크 줄이 없습니다.' }
        if (($change.Checks.Count+$added.Count) -gt 50) { throw '체크 줄은 50개까지 쓸 수 있습니다.' }
        $change.Checks=$change.Checks+$added
        Save-WtTicketChanges $Data $change $At
        $change.Checks
    }
}
function Reset-WtTicketChecks($Data, [string]$Id, [string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id
        $resetList = [Collections.Generic.List[object]]::new()
        $changed = $false
        foreach ($item in @($change.Checks)) {
            if ($item -and $item.text -is [string]) {
                $copy = Copy-WtTicketFields $item
                if ($copy.at) { Set-WtField $copy at $null; $changed = $true }
                $resetList.Add($copy)
            } else {
                $resetList.Add($item)
            }
        }
        if ($changed) {
            $change.Checks = $resetList.ToArray()
            Save-WtTicketChanges $Data $change $At
        }
        $change.Checks
    }
}

function Get-WtTicketPath([string]$Id, [string]$Name) {
    $folder = "tickets/$(Get-WtTicketNumber $Id)"
    if ($Name) { Get-WtDataFilePath $folder $Name } else { Get-WtDataFolder $folder }
}
function Format-WtTicketAttachment($File) {
    $kind = [IO.Path]::GetExtension($File.name).TrimStart('.').ToUpperInvariant()
    $size = [long]$File.size
    $unit = if ($size -ge 1MB) { '{0:0.#} MB' -f ($size/1MB) } elseif ($size -ge 1KB) { '{0:0} KB' -f ($size/1KB) } else { "$size B" }
    "$kind 파일 · $unit".TrimStart()
}
function Add-WtTicketAttachment {
    [CmdletBinding(DefaultParameterSetName='File')]
    param([Parameter(Mandatory,Position=0)]$Data, [Parameter(Mandatory,Position=1)][string]$Id,
        [Parameter(Mandatory,ParameterSetName='File')][string[]]$Paths,
        [Parameter(Mandatory,ParameterSetName='Image')][byte[]]$Bytes, [Parameter(Mandatory,ParameterSetName='Text')][string]$Text,
        [long]$Limit=100MB, [datetime]$Now=[datetime]::Now)
    $mode = $PSCmdlet.ParameterSetName
    Invoke-WtTicketChange {
        $row = Get-WtTicketRow $Data $Id
        $folder = "tickets/$($row.id)"; $stamp = $Now.ToString('MM-dd HHmmss')
        if ($mode -eq 'Text') {
            $trimmed = $Text.Trim()
            if ($trimmed.Length -le 200 -and $trimmed -notmatch '[\r\n]') { return @{Text=$trimmed} }
            Write-WtDataText $folder "글 $stamp.txt" $trimmed
            return
        }
        if ($mode -eq 'Image') {
            $path = Write-WtDataPng $folder $Bytes "그림 $stamp.png"
            @{name=[IO.Path]::GetFileName($path); size=$Bytes.Length}; return
        }
        if (!$Paths.Count -or $Paths.Count -gt 20) { throw '한 번에 파일을 1개에서 20개까지 붙일 수 있습니다.' }
        foreach ($path in $Paths) {
            try { Copy-WtDataFile $folder $path ([Math]::Min($Limit,100MB)) }
            catch {
                $message = $_.Exception.Message
                @{ path=$path; Reason=($message -match '습니다\.?$' ? $message : '파일을 복사할 수 없습니다.'); Detail=$message }
            }
        }
    }
}
function Start-WtTicketAttachment {
    [CmdletBinding(DefaultParameterSetName='File')]
    param([Parameter(Mandatory,Position=0)]$Data, [Parameter(Mandatory,Position=1)][string]$Id,
        [Parameter(Mandatory,ParameterSetName='File')][string[]]$Paths,
        [Parameter(Mandatory,ParameterSetName='Text')][string]$Text,
        [Parameter(Mandatory,ParameterSetName='Image')][byte[]]$Bytes,
        [Parameter(Mandatory)][scriptblock]$OnDone, [long]$Limit=100MB, [datetime]$Now=[datetime]::Now, [string]$FileName)
    try {
        $row=Get-WtTicketRow $Data $Id
        $folder="tickets/$($row.id)"
        $stamp=$Now.ToString('MM-dd HHmmss')
        switch ($PSCmdlet.ParameterSetName) {
            File {
                if ($Paths.Count -notin (1..20)) { throw '한 번에 파일을 1개에서 20개까지 붙일 수 있습니다.' }
                $onFileDone={
                    param($r)
                    if (!$r.Success -and $r.Error -notmatch '습니다\.?$') { $r.Error='파일을 복사할 수 없습니다.' }
                    & $OnDone $r
                }.GetNewClosure()
                foreach ($path in $Paths) {
                    $leaf=[IO.Path]::GetFileName($path.TrimEnd('\','/'))
                    if (!$leaf) { $leaf='폴더' }
                    Start-WtDataFile -Folder $folder -Name $leaf -Source $path -Limit ([Math]::Min($Limit,100MB)) -OnDone $onFileDone
                }
            }
            Text {
                $encoding=[Text.UTF8Encoding]::new($true)
                [byte[]]$content=$encoding.GetPreamble()+$encoding.GetBytes($Text.Trim())
                Start-WtDataFile -Folder $folder -Name "글 $stamp.txt" -Bytes $content -OnDone $OnDone
            }
            Image {
                if (!$Bytes.Length -or $Bytes.Length -gt 100MB) { throw '그림은 100MB까지 저장할 수 있습니다.' }
                Start-WtDataFile -Folder $folder -Name ($FileName ? $FileName : "그림 $stamp.png") -Bytes $Bytes -OnDone $OnDone
            }
        }
    } catch { & $OnDone @{Success=$false; Name=''; Size=0; Error=$_.Exception.Message} }
}
Export-ModuleMember -Function Start-WtTicketAttachment

function Remove-WtTicketAttachment($Data, [string]$Id, [string]$Name) {
    Invoke-WtTicketChange {
        $row = Get-WtTicketRow $Data $Id
        $detail = Get-WtTicketDetail $Data $row.id
        foreach ($line in $detail.Items) {
            if (!$line.deleted -and $Name -in $line.files.name) { throw '기록에 달린 파일은 칩으로 뺄 수 없습니다.' }
        }
        Move-WtDataFile "tickets/$($row.id)" $Name "tickets/$($row.id)/removed"
    }
}

function Set-WtTicketRecord($Data, [string]$Id, [ValidateSet('add','edit','delete','restore','retime','removeFile','restoreFile')]$Action,
    [string]$Text, [object[]]$Files=@(), [string]$RecordId, [string]$At=(Get-WtStamp), [string]$RecordAt, [string]$FileName) {
    Invoke-WtTicketChange {
        $change = New-WtTicketChange $Data $Id
        $folder = "tickets/$($change.Row.id)"
        $index = -1
        if ($Action -ne 'add') {
            for ($i=0; $i -lt $change.Items.Count; $i++) {
                if ($RecordId -and $change.Items[$i].id -ceq $RecordId) {
                    if ($index -ge 0) { throw '기록 번호가 겹쳤습니다.' }
                    $index=$i
                }
            }
            if ($index -lt 0) { throw '기록 줄을 찾을 수 없습니다.' }
            $line = Copy-WtItem $change.Items[$index]
            $restoreEmpty=($Action -eq 'restoreFile' -and !$line.files.Count -and !$line.text.Trim())
            if ((!$restoreEmpty -and [bool]$line.deleted -ne ($Action -eq 'restore')) -or $line.files -isnot [array] -or
                $line.text -isnot [string] -or !(ConvertFrom-WtStamp $line.at)) { throw '이 기록을 바꿀 수 없습니다.' }
        } else {
            $line = @{id=(New-WtId); at=$At; files=@(); rev=0; deleted=$null}
            $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($old in $change.Items) {
                if (!$old.deleted) { foreach ($f in $old.files) { if ($f.name) { [void]$seen.Add($f.name) } } }
            }
            foreach ($f in $Files) {
                [void](Get-WtDataFilePath $folder $f.name)
                if ($null -eq $f.size -or $f.size -lt 0 -or !$seen.Add($f.name)) { throw '기록에 달 수 없는 첨부가 있습니다.' }
                $line.files += @{name=$f.name; size=[long]$f.size}
            }
        }
        if ($Action -in 'add','edit') {
            if ($Text.Length -gt 2000 -or $Text -match '[\r\n]') { throw '기록은 한 줄 2000자까지 쓸 수 있습니다.' }
            if (!$Text.Trim() -and !$line.files.Count) { throw '기록에 글이나 첨부가 있어야 합니다.' }
            Set-WtField $line text $Text
        } elseif ($Action -eq 'retime') {
            $when=ConvertFrom-WtStamp $RecordAt
            if (!$when -or $when -gt (ConvertFrom-WtStamp $At)) { throw '기록 시각은 지금까지의 시각만 쓸 수 있습니다.' }
            $original=$line.entered ?? $line.at
            if ($when -eq (ConvertFrom-WtStamp $original)) {
                $line.PSObject.Properties.Remove('entered')
                $line.at=$original
            } else {
                Set-WtField $line entered $original
                $line.at=$RecordAt
            }
        } elseif ($Action -in 'removeFile','restoreFile') {
            $removed=@($line.removed ?? @())
            if ($Action -eq 'removeFile') {
                $file=$line.files | Where-Object name -EQ $FileName
                if (!$file) { throw '기록 첨부를 찾을 수 없습니다.' }
                $dest=Move-WtDataFile $folder $file.name "$folder/removed"
                Set-WtField $file removedName $dest
                $line.files=@($line.files | Where-Object name -NE $FileName)
                Set-WtField $line removed ($removed+$file)
                if (!$line.files.Count -and !$line.text.Trim()) { Set-WtField $line deleted $At }
            } else {
                $file=$removed | Where-Object removedName -EQ $FileName
                if (!$file) { throw '뺀 첨부를 찾을 수 없습니다.' }
                $file.name=Move-WtDataFile "$folder/removed" $file.removedName $folder $file.name
                $line.removed=@($removed | Where-Object removedName -NE $FileName)
                $file.PSObject.Properties.Remove('removedName')
                $line.files+=$file
                Set-WtField $line deleted $null
            }
        } else {
            if ($Action -eq 'restore' -and !$line.files.Count -and !$line.text.Trim()) { throw '마지막 첨부를 먼저 복원해야 합니다.' }
            $restore = $Action -eq 'restore'
            $from = $restore ? "$folder/removed" : $folder
            $to = $restore ? $folder : "$folder/removed"
            $moved = [Collections.Generic.Stack[object]]::new()
            try {
                foreach ($file in $line.files) {
                    $source = if ($restore -and $file.removedName) { $file.removedName } else { $file.name }
                    $dest = Move-WtDataFile $from $source $to $file.name
                    $moved.Push(@{source=$source; dest=$dest})
                    if ($restore) {
                        $file.name = $dest
                        if ($file -is [Collections.IDictionary]) { $file.Remove('removedName') }
                        else { $file.PSObject.Properties.Remove('removedName') }
                    }
                    else { Set-WtField $file removedName $dest }
                }
            } catch {
                foreach ($move in $moved) { [void](Move-WtDataFile $to $move.dest $from $move.source) }
                throw
            }
            Set-WtField $line deleted ($restore ? $null : $At)
        }
        if ($Action -eq 'add') { $change.Items += $line }
        else { Set-WtItemEdited $line $At; $change.Items=$change.Items.Clone(); $change.Items[$index]=$line }
        if ($Action -eq 'retime' -or ($Action -eq 'add' -and $change.Items.Count -gt 1 -and
            (ConvertFrom-WtStamp $change.Items[-2].at) -gt (ConvertFrom-WtStamp $At))) {
            $change.Items=@($change.Items | Sort-Object -Stable { $script:readTicks.Invoke($_.at) }, { $script:readTicks.Invoke(($_.entered ?? $_.at)) })
        }
        $delta = switch ($Action) { removeFile {-1} restoreFile {1} add {$line.files.Count} delete {-$line.files.Count} restore {$line.files.Count} default {0} }
        $change.Row.files += $delta
        Save-WtTicketChanges $Data $change $At
        $line
    }
}
function Get-WtTicketReplies($Data,[switch]$All) {
    $store=Get-WtReplyStore $Data
    if ($store.State -eq 'error') { throw $store.Error }
    $store.Items | Where-Object { $_.id -and $_.name -and ($All -or !$_.deleted) } | Sort-Object name
}

function Set-WtTicketReply($Data,[ValidateSet('add','copy','rename','save','delete','restore')]$Action,
    [string]$Id,[string]$Name,[string]$Body,[string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $store=Get-WtReplyStore $Data
        Assert-WtStoreCurrent $store
        $items=$store.Items.Clone()
        $slot=-1
        if ($Action -ne 'add') {
            $source=$items | Where-Object id -CEQ $Id
            if (!$source -or [bool]$source.deleted -ne ($Action -eq 'restore')) { throw '응답 폼을 찾을 수 없습니다.' }
            $slot=[array]::IndexOf($items,$source)
        }
        if ($Action -in 'add','copy') {
            $form=@{id=(New-WtId);created=$At;deleted=$null;body=($Action -eq 'copy' ? $source.body : $Body)}
            $items+=$form
        } else {
            $form=Copy-WtItem $source
            $items[$slot]=$form
        }
        if ($Action -in 'add','copy','rename','restore') {
            $label=$Action -eq 'restore' ? $form.name : $Name.Trim()
            Assert-WtTicketText $label 100 '응답 폼 이름'
            foreach ($other in (Get-WtTicketReplies $Data)) {
                if ($form.id -ne $other.id -and $label -ieq $other.name.Trim()) { throw '같은 이름의 응답 폼이 있습니다.' }
            }
            $form.name=$label
        }
        if ($Action -eq 'save') { $form.body=$Body }
        Set-WtField $form deleted ($Action -eq 'delete' ? $At : $null)
        Set-WtItemEdited $form $At
        $Data.ReplyStore=Save-WtStore $store $items -Background
        $form
    }
}

<#
응답 폼 규격. 폼은 글 하나다: 작업(없어도 됨) → --- → 수신, 참조, 제목, 첨부(없어도 됨) → 빈 줄 → 본문. 설계는 docs/plans/shares-design.md 「폼 규격」
  {이름}                          채울 값. {이름?}는 비워도 되는 값이고, 비면 그 값이 든 줄이 빠진다. 한 곳에만 ?를 붙여도 폼 전체에서 그렇다
  {이름.이름} {이름.메일} {이름.계정}  사람 값에서 한 가지만
  **굵게**  !!빨강!!  \\서버\공유  <\\서버\공유 폴더>   본문의 서식. {{와 }}는 괄호 글자
제목부터 시작하거나 바로 본문인 앞 판의 폼도 그대로 읽는다. 작업, 수신, 참조, 첨부가 없는 폼의 값 이름은 앞 판과 같이 30자까지다.
#>
$script:replyMail='[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+'
$script:replyPath='\A\\\\[^\\/:*?"<>|\r\n]+(?:\\[^\\/:*?"<>|\r\n]+)+\\?\z'
$script:replyPatterns=@{}

function ConvertFrom-WtReplyToken([string]$Raw) {
    $Raw=$Raw.Trim()
    [void]($Raw -match '\A(.*?)(?:\.(이름|메일|계정))?(\?)?\z')
    $name=$Matches[1].Trim()
    if (!$name) { return @{Name=$Raw;Part='';Optional=$false} }
    @{Name=$name;Part=[string]$Matches[2];Optional=[bool]$Matches[3]}
}

<#
한 줄을 조각으로 나눈다: text(글) · value(Token) · mark(** 또는 !!) · link(Parts). 자리는 work(작업) · plain(머리) · body(본문)
$Braces를 주면 짝이 맞지 않는 괄호를 Bad에 적는다. 작업의 괄호는 PowerShell의 것일 수 있어 줄을 넘어 짝을 센다: 여는 괄호 뒤가 공백이나 $이면 값이 아니다
#>
function Split-WtReplyLine([string]$Line,[string]$Place,[int]$Limit,$Braces) {
    $key="$Place$Limit"
    if (!$script:replyPatterns[$key]) {
        $value="\{([^{}\r\n]{1,$Limit})\}"
        $script:replyPatterns[$key]=[regex]::new($(switch ($Place) {
            work { "\{\{|\}\}|\{([^\s{}`$][^{}\r\n]{0,$($Limit-1)})\}|[{}]" }
            plain { "\{\{|\}\}|$value" }
            body { "\{\{|\}\}|$value|\*\*|!!|<(\\\\[^<>\r\n]+)>|(\\\\(?:(?!!!)[^\s<>|`"{}*]|\{[^{}\r\n]{1,$Limit}\})+)" }
        }))
    }
    $at=0
    foreach ($m in $script:replyPatterns[$key].Matches($Line)) {
        if ($m.Index -gt $at) { @{Kind='text';Text=$Line.Substring($at,$m.Index-$at)} }
        $at=$m.Index+$m.Length
        $mark=$m.Value
        if ($mark -ceq '**' -or $mark -ceq '!!') { @{Kind='mark';Text=$mark} }
        elseif ($m.Groups[1].Success) {
            $token=ConvertFrom-WtReplyToken $m.Groups[1].Value
            if ($token.Name) { @{Kind='value';Text='';Token=$token} } else { @{Kind='text';Text=$mark;Brace=$true} }
        }
        elseif ($m.Groups.Count -gt 2 -and ($m.Groups[2].Success -or $m.Groups[3].Success)) {
            $path=$m.Groups[2].Value+$m.Groups[3].Value; $tail=''
            if ($m.Groups[3].Success -and $path -match '\A(.*?)([.,;:)]+)\z') { $path=$Matches[1]; $tail=$Matches[2] }
            @{Kind='link';Text='';Parts=@(Split-WtReplyLine $path plain $Limit)}
            if ($tail) { @{Kind='text';Text=$tail} }
        }
        elseif ($Place -ne 'work') { @{Kind='text';Text=$mark.Substring(1);Brace=$true} }
        else {
            if (!$Braces) { $Braces=@{Open=[Collections.Generic.List[int]]::new();Escaped=0} }
            switch ($mark) {
                '{{' { $Braces.Escaped++; $mark='{' }
                '{' { $Braces.Open.Add([int]$Braces.Line) }
                '}' { if ($Braces.Open.Count) { $Braces.Open.RemoveAt($Braces.Open.Count-1) } else { $Braces.Bad=$true } }
                '}}' {
                    if ($Braces.Escaped) { $Braces.Escaped--; $mark='}' }
                    elseif ($Braces.Open.Count -ge 2) { $Braces.Open.RemoveRange($Braces.Open.Count-2,2) }
                    elseif ($Braces.Open.Count) { $Braces.Open.Clear(); $Braces.Bad=$true }
                    else { $mark='}' }
                }
            }
            @{Kind='text';Text=$mark}
        }
    }
    if ($at -lt $Line.Length) { @{Kind='text';Text=$Line.Substring($at)} }
}

<#
폼을 규격대로 나눈다.
  Tasks     @{Name;Lines} 작업마다
  Head      수신 · 참조 · 제목의 원문(적은 것만). 수신과 참조를 여러 줄에 적으면 이어 붙인다
  Files     첨부 원문, Lines 본문 줄
  Names     값 이름, 폼에 처음 나온 순서. Optional은 비워도 되는 이름, People은 받는 사람이나 .계정처럼 사람으로 쓰는 이름
  Errors    @{Line;Message} 짝이 맞지 않는 괄호와 --- 빠짐. Line은 1부터 센 줄 번호
  Extended  작업, 수신, 참조, 첨부 가운데 하나라도 있는 새 규격의 폼
#>
function Split-WtTicketReplyDocument([string]$Body) {
    $lines=$Body -split '\r?\n'
    $doc=@{Tasks=@();Head=[ordered]@{};Files=@();Lines=@();Names=@();Optional=@();People=@();Errors=@();Extended=$false;Limit=30}
    $places=[string[]]::new($lines.Count)   # 줄마다 값을 읽는 방법. 빈 글이면 값을 읽지 않는다
    $first=0
    while ($first -lt $lines.Count-1 -and !$lines[$first].Trim()) { $first++ }
    $at=$lines[$first] -match '^(작업|수신|참조|첨부):' ? $first : 0
    if ($lines[$at] -match '^작업:') {
        $doc.Extended=$true
        $end=$at
        while ($end -lt $lines.Count -and $lines[$end] -notmatch '^---+\s*$') { $end++ }
        if ($end -eq $lines.Count) { $doc.Errors+=@{Line=$at+1;Message='작업 아래에 --- 줄이 없습니다. 그 아래부터 메일입니다.'} }
        for (; $at -lt $end; $at++) {
            if ($lines[$at] -match '^작업:\s*(.*)$') { $name=$Matches[1].Trim(); $doc.Tasks+=@{Name=($name ? $name : '작업');Lines=@()} }
            else { $doc.Tasks[-1].Lines+=$lines[$at]; $places[$at]='work' }
        }
        $at++
        while ($at -lt $lines.Count -and !$lines[$at].Trim()) { $at++ }
    }
    $headed=$false
    for (; $at -lt $lines.Count -and $lines[$at] -match '^(수신|참조|제목|첨부):\s*(.*)$'; $at++) {
        $key=$Matches[1]; $text=$Matches[2]
        if ($key -eq '제목') {
            if ($null -ne $doc.Head['제목']) { break }   # 두 번째 제목부터는 본문이다
            $doc.Head['제목']=$text
        } else {
            $doc.Extended=$true
            if ($key -ne '첨부') { $doc.Head[$key]=($doc.Head[$key] ? "$($doc.Head[$key]); $text" : $text) }
            elseif ($text.Trim()) { $doc.Files+=$text.Trim() }
        }
        $places[$at]='plain'; $headed=$true
    }
    if ($headed -and $at -lt $lines.Count -and $lines[$at] -eq '') { $at++ }
    if ($at -lt $lines.Count) { $doc.Lines=@($lines[$at..($lines.Count-1)]) }
    for ($i=$at;$i -lt $lines.Count;$i++) { $places[$i]='plain' }
    if ($doc.Extended) { $doc.Limit=40 }

    $names=[ordered]@{}; $optional=@{}; $people=@{}
    $braces=@{Open=[Collections.Generic.List[int]]::new();Escaped=0;Line=0;Bad=$false}
    $bad=[Collections.Generic.SortedSet[int]]::new()
    for ($i=0;$i -lt $lines.Count;$i++) {
        if ($places[$i] -ne 'work' -and $braces.Open.Count) { foreach ($n in $braces.Open) { [void]$bad.Add($n) }; $braces.Open.Clear() }
        if (!$places[$i]) { $braces.Escaped=0; continue }
        $braces.Line=$i+1; $braces.Bad=$false
        $sends=$lines[$i] -match '^(수신|참조):' -and $places[$i] -eq 'plain' -and $i -lt $at
        $rest=''
        foreach ($piece in (Split-WtReplyLine $lines[$i] $places[$i] $doc.Limit $braces)) {
            if ($piece.Kind -eq 'text') { if (!$piece.Brace) { $rest+=$piece.Text }; continue }
            $token=$piece.Token
            if (!$names.Contains($token.Name)) { $names[$token.Name]=$true }
            if ($token.Optional) { $optional[$token.Name]=$true }
            if ($token.Part -or $sends) { $people[$token.Name]=$true }
        }
        if ($braces.Bad -or ($places[$i] -eq 'plain' -and ($rest -replace '\{[^{}]*\}') -match '[{}]')) { [void]$bad.Add($i+1) }
    }
    foreach ($n in $braces.Open) { [void]$bad.Add($n) }
    foreach ($n in $bad) { $doc.Errors+=@{Line=$n;Message="${n}번째 줄의 { } 짝이 맞지 않습니다."} }
    $doc.Names=@($names.Keys); $doc.Optional=@($optional.Keys); $doc.People=@($people.Keys)
    $doc
}

function Get-WtTicketReplyVariables([string]$Body) { (Split-WtTicketReplyDocument $Body).Names }

function Set-WtTicketReplyValues($Data,[string]$ReplyId,[hashtable]$Values=@{},[string[]]$Blank=@(),[string]$Id) {
    Invoke-WtTicketChange {
        if ($ReplyId -cnotin @(Get-WtTicketReplies $Data | ForEach-Object id)) { throw '응답 폼을 찾을 수 없습니다.' }
        $saved=@{values=$Values.Clone(); blank=@($Blank | Where-Object { !([string]$Values[$_]).Trim() })}
        if ($Id) {
            $row=Get-WtTicketRow $Data $Id
            $detail=Get-WtTicketDetail $Data $row.id
            $replies=Copy-WtTicketFields $detail.Replies
            Set-WtField $replies $ReplyId $saved
            $detail.Store=Save-WtStore $detail.Store $detail.Items @{replies=$replies} -Deferred
            $detail.Replies=$replies
        } else {
            if (!$Data.Drafts) { $Data.Drafts=@{} }
            $Data.Drafts[$ReplyId]=$saved
        }
        $saved
    }
}

# ---- 사람 값: 「이름 메일」이나 「이름 <메일>」을 줄이나 ;로 잇는다. 넣는 자리에 따라 이름, 메일, 계정으로 바뀐다

function Split-WtReplyPeople([string]$Text) {
    foreach ($part in ($Text -split '[;\r\n]+')) {
        $one=[regex]::Matches($part,$script:replyMail).Count -eq 1 -and $part -notmatch "$($script:replyMail)[\s>)`"']*,\s*[^\s,]"
        foreach ($line in $(if ($one) { $part } else { foreach ($m in [regex]::Matches($part,'(?:"[^"@]*"|''[^''@]*''|[^,])+')) { $m.Value } })) { if ($line.Trim()) { $line } }
    }
}

function ConvertFrom-WtReplyPeople([string]$Text) {
    foreach ($line in (Split-WtReplyPeople $Text)) {
        $mail=''; $name=$line
        if ($line -match $script:replyMail) {
            $mail=$Matches[0]; $at=$line.IndexOf($mail)
            $name=$line.Substring(0,$at).TrimEnd(" `t<(`"'")+' '+$line.Substring($at+$mail.Length).TrimStart(" `t>)`"'")
        }
        @{Name=$name.Trim().Trim('"',"'").Trim();Mail=$mail;Account=($mail -split '@')[0]}
    }
}

function Test-WtReplyPeople([string]$Value,[bool]$Known) {
    if ($Value -notmatch $script:replyMail) { return $false }
    if ($Known) { return $true }
    foreach ($part in ($Value -split '[;\r\n]+')) {
        if (!@(Split-WtReplyPeople $part | Where-Object { $_ -notmatch "\A[^:@]{0,40}$($script:replyMail)[>)\s]*\z" }).Count) { continue }
        $name=$part -replace '\((?![^()]*[0-9]{3})[^()@:]*\)'
        if ($Value -match '[\r\n]' -or $name -match '[0-9:.,/\\|@]' -or $part.Trim().Length -gt 20) { return $false }
    }
    $true
}

function Format-WtReplyPeople([object[]]$People,[string]$Part) {
    $key=@{'이름'='Name';'메일'='Mail';'계정'='Account'}[$Part]
    @(foreach ($person in $People) { if ($person.$key) { $person.$key } elseif ($person.Name) { $person.Name } else { $person.Mail } }) -join ($Part -eq '메일' ? '; ' : ', ')
}

function Set-WtReplyPieces($State,[object[]]$Pieces,[string]$Place,$Out) {
    $gaps=@(); $lost=@()
    foreach ($piece in $Pieces) {
        foreach ($part in $(if ($piece.Kind -eq 'link') { $piece.Parts } else { $piece })) {
            if ($part.Kind -ne 'value') { continue }
            $name=$part.Token.Name; $value=[string]$State.Values[$name]
            $part.Text=$value
            if (!$value.Trim()) {
                if ($name -in $State.Doc.Optional) {
                    if ($Place -ne 'subject') { return $false }
                    $part.Text=''; continue
                }
                if ($name -notin $State.Blank) { $gaps+=$name; $part.Gap=$name }
                continue
            }
            $want=$part.Token.Part
            if (!$want -and (Test-WtReplyPeople $value ($name -in $State.Doc.People))) { $want=$Place -eq 'work' ? '메일' : '이름' }
            if (!$want) { continue }
            $people=@(ConvertFrom-WtReplyPeople $value)
            if ($want -eq '계정') {
                $unknown=@(foreach ($person in $people) { if (!$person.Account) { $person.Name } })
                if ($unknown.Count) { $lost+=@{Name=$name;People=$unknown}; $part.Text=''; $part.Gap="$($unknown[0]) 계정"; continue }
            }
            $part.Text=Format-WtReplyPeople $people $want
        }
    }
    foreach ($name in $gaps) { if ($name -notin $Out.Gaps) { $Out.Gaps+=$name } }
    foreach ($item in $lost) { if ($item.Name -notin @($Out.NoAccount | ForEach-Object Name)) { $Out.NoAccount+=$item } }
    $true
}

function Get-WtReplyParts([object[]]$Pieces) {
    foreach ($piece in $Pieces) { foreach ($part in $(if ($piece.Kind -eq 'link') { $piece.Parts } else { $piece })) { @{Text=[string]$part.Text;Name=[string]$part.Token.Name;Gap=[string]$part.Gap} } }
}

function Expand-WtReplyLine($State,[string]$Line,[string]$Place,$Out,$Braces) {
    $pieces=@(Split-WtReplyLine $Line ($Place -eq 'subject' ? 'plain' : $Place) $State.Doc.Limit $Braces)
    if (!(Set-WtReplyPieces $State $pieces $Place $Out)) { return $null }
    $Out.Lines+=,@(Get-WtReplyParts $pieces)
    -join @(foreach ($piece in $pieces) { $piece.Text })
}

function Get-WtReplyRecipients($State,[string]$Line,[hashtable]$Seen) {
    $out=@{Gaps=@();NoAccount=@();Text='';Count=0;People=@();Excluded=@();Lines=@()}
    $parts=[Collections.Generic.List[object]]::new()
    foreach ($part in [regex]::Split($Line,';(?![^{}]*\})|,(?![^{}]*\})(?=(?:[^"]*"[^"]*")*[^"]*\z)')) {
        $pieces=@(Split-WtReplyLine $part plain $State.Doc.Limit)
        foreach ($piece in $pieces) { if ($piece.Kind -eq 'value' -and !$piece.Token.Part) { $piece.Token.Part='메일'; $piece.Whole=$true } }
        $gaps=$out.Gaps.Count
        if (!(Set-WtReplyPieces $State $pieces plain $out) -or $out.Gaps.Count -gt $gaps) { continue }
        $from=[string]@(foreach ($piece in $pieces) { if ($piece.Whole) { $piece.Token.Name } })[0]
        foreach ($person in (ConvertFrom-WtReplyPeople (-join @(foreach ($piece in $pieces) { if ($piece.Whole) { $State.Values[$piece.Token.Name] } else { $piece.Text } })))) {
            $key=$person.Mail ? $person.Mail : $person.Name
            if (!$key) { continue }
            if ($Seen[$key]) { $out.Excluded+=($person.Name ? $person.Name : $person.Mail); continue }
            $Seen[$key]=$true
            $out.People+=$person
            if ($parts.Count) { $parts.Add(@{Text='; '}) }
            $parts.Add(@{Text=$key;Name=$from})
        }
    }
    foreach ($name in $out.Gaps) { if ($parts.Count) { $parts.Add(@{Text='; '}) }; $parts.Add(@{Text='';Name=$name;Gap=$name}) }
    $out.Lines=@(,$parts.ToArray())
    $out.Count=$out.People.Count
    $out.Text=@(foreach ($person in $out.People) { $person.Mail ? $person.Mail : $person.Name }) -join '; '
    $out
}

function ConvertTo-WtReplyInline([object[]]$Pieces,$Style) {
    foreach ($mark in '**','!!') {
        $open=-1
        for ($i=0;$i -lt $Pieces.Count;$i++) {
            if ($Pieces[$i].Kind -ne 'mark' -or $Pieces[$i].Text -cne $mark) { continue }
            if ($open -lt 0) { $open=$i; continue }
            if ($open -eq $i-1) { $Pieces[$open].Kind=$Pieces[$i].Kind='text' }
            $open=-1
        }
        if ($open -ge 0) { $Pieces[$open].Kind='text' }
    }
    $bold=$red=$false; $html=''; $run=''; $text=''; $kind=''; $runs=[Collections.Generic.List[object]]::new()
    $wrap={ param($body,$look) if (!$body) { '' } elseif ($look -eq 'red') { "<b><span style=`"$($Style.Red)`">$body</span></b>" } elseif ($look -eq 'bold') { "<b>$body</b>" } else { $body } }
    foreach ($piece in $Pieces) {
        if ($piece.Kind -eq 'mark') { if ($piece.Text -ceq '**') { $bold=!$bold } else { $red=!$red }; continue }
        $value=$piece.Kind -eq 'link' ? (-join @(foreach ($part in $piece.Parts) { $part.Text -replace '\s*[\r\n]+\s*',' ' })) : $piece.Text
        $look=if ($red) { 'red' } elseif ($bold) { 'bold' } else { '' }
        $link=$piece.Kind -eq 'link' -or ($piece.Kind -eq 'value' -and $value.Trim() -match $script:replyPath)
        foreach ($part in (Get-WtReplyParts $piece)) { if ($part.Text -or $part.Gap) { $part.Look=$look; $part.Link=$link; $runs.Add($part) } }
        if (!$value) { continue }
        $body=[Net.WebUtility]::HtmlEncode($value) -replace '\r?\n','<br>'
        if ($link) {
            $address=$value.Trim() -replace '%','%25' -replace ' ','%20' -replace '#','%23'
            $body="<a href=`"file:///$([Net.WebUtility]::HtmlEncode($address))`" style=`"$($Style.Link)`">$body</a>"
        }
        if ($look -cne $kind) { $html+=& $wrap $run $kind; $run=''; $kind=$look }
        $run+=$body; $text+=$value
    }
    @{Html=$html+(& $wrap $run $kind);Text=$text;Runs=$runs.ToArray()}
}

<#
폼에 값을 넣어 나오는 것을 모두 만든다. 앞 판의 결과(Subject · Text · Html · Missing · Ready …)에 새 규격의 것을 더했다.
  Rows      메일 본문 위에서 따로 복사할 줄, 위에서부터. @{Key;Label;Kind;Text;Gaps;NoAccount}
            Kind는 work(작업) · to(수신) · cc(참조) · subject(제목) · files(첨부). 줄이 모두 빠진 작업은 없다
            to와 cc에는 Count(사람 수) · People · Excluded(겹쳐서 뺀 사람의 이름), files에는 Files(경로 목록)가 더 있다
            Lines는 화면에 보일 조각(Get-WtReplyParts)을 줄마다 묶은 것이다
  Blocks    화면에 그릴 본문. 줄마다 @{Kind(table, ol, 빈 글);Cells(칸마다 조각 Runs)}. 복사할 HTML과 한 번에 만들어 늘 같다
  Gaps, NoAccount  본문의 빈 값과, 메일이 없어 계정을 알 수 없는 사람 @{Name;People}. 빈 값은 그 값을 쓰는 줄만 막는다
  Missing   어디든 쓰이는 빈 값 전부, Ready는 빈 값도 모르는 계정도 없음
  Names · Optional · Errors · Extended  Split-WtTicketReplyDocument와 같다
#>
function ConvertTo-WtTicketReply([string]$Body,[hashtable]$Values=@{},[string[]]$Blank=@()) {
    $doc=Split-WtTicketReplyDocument $Body
    $state=@{Doc=$doc;Values=$Values;Blank=$Blank}
    $rows=[Collections.Generic.List[object]]::new()
    for ($n=0;$n -lt $doc.Tasks.Count;$n++) {
        $out=@{Key="work$n";Label=$doc.Tasks[$n].Name;Kind='work';Gaps=@();NoAccount=@();Lines=@()}
        $braces=@{Open=[Collections.Generic.List[int]]::new();Escaped=0}
        $kept=@(foreach ($line in $doc.Tasks[$n].Lines) {
            if (!$line.Trim()) { continue }
            $given=Expand-WtReplyLine $state $line work $out $braces
            if ($null -ne $given) { $given -replace '\r?\n',"`r`n" }
        })
        if (!$kept.Count) { continue }
        $out.Text=$kept -join "`r`n"
        $rows.Add($out)
    }
    $seen=@{}
    foreach ($label in '수신','참조') {
        if ($null -eq $doc.Head[$label]) { continue }
        $out=Get-WtReplyRecipients $state $doc.Head[$label] $seen
        $out.Key=$out.Label=$label; $out.Kind=$label -eq '수신' ? 'to' : 'cc'
        $rows.Add($out)
    }
    $subject=''
    if ($doc.Head['제목']) {
        $out=@{Key='제목';Label='제목';Kind='subject';Gaps=@();NoAccount=@();Lines=@()}
        $subject=$out.Text=[string](Expand-WtReplyLine $state $doc.Head['제목'] subject $out)
        $rows.Add($out)
    }
    if ($doc.Files.Count) {
        $out=@{Key='첨부';Label='첨부';Kind='files';Gaps=@();NoAccount=@();Lines=@()}
        $out.Files=@(foreach ($line in $doc.Files) { $given=Expand-WtReplyLine $state $line plain $out; if ($given) { $given.Trim(' <>"') } })
        $out.Text=$out.Files -join "`r`n"
        if ($out.Files.Count -or $out.Gaps.Count -or $out.NoAccount.Count) { $rows.Add($out) }
    }

    $style=Get-WtMailStyle
    $html=[Text.StringBuilder]::new()
    $text=[Collections.Generic.List[string]]::new()
    $mail=@{Gaps=@();NoAccount=@()}; $block=''; $list=$null
    $blocks=[Collections.Generic.List[object]]::new()
    foreach ($line in $doc.Lines) {
        $kind=if ($line -match '^\|.*\|$') { 'table' } elseif ($line -match '^(\d+)\. ') { 'ol' } else { '' }
        $number=$kind -eq 'ol' ? $Matches[0] : ''
        if ($number -and !$list) { $list=@{Next=[decimal]$Matches[1];Skipped=$false} }
        $source=if ($kind -eq 'table') { $line.Substring(1,$line.Length-2).Split('|').Trim() } else { $line.Substring($number.Length) }
        $cells=@(foreach ($cell in $source) { @{Pieces=@(Split-WtReplyLine $cell body $doc.Limit)} })
        if (!(Set-WtReplyPieces $state @($cells.Pieces) body $mail)) { if ($number) { $list.Skipped=$true }; continue }
        if ($kind -ne $block) {
            if ($block) { [void]$html.Append("</$block>") }
            if ($kind -eq 'table') { [void]$html.Append(('<table style="{0}" cellspacing="0" cellpadding="0">' -f $style.Table)) }
            if ($kind -eq 'ol') { [void]$html.Append(('<ol style="{0}">' -f $style.List)) }
            $block=$kind
        }
        if ($kind -eq 'table') {
            [void]$html.Append('<tr>')
            $css=$style.Cell+$style.First; $shown=[Collections.Generic.List[object]]::new()
            $given=foreach ($cell in $cells) {
                $inline=ConvertTo-WtReplyInline $cell.Pieces $style
                $shown.Add($inline.Runs)
                [void]$html.Append(('<td style="{0}">{1}</td>' -f $css,$inline.Html))
                $css=$style.Cell
                $inline.Text -replace '\r?\n',' / '
            }
            [void]$html.Append('</tr>')
            $text.Add(($given -join ': '))
            $blocks.Add(@{Kind=$kind;Cells=$shown.ToArray()})
        } else {
            $inline=ConvertTo-WtReplyInline $cells[0].Pieces $style
            $blocks.Add(@{Kind=$kind;Cells=@(,$inline.Runs)})
            if ($number) { if ($list.Skipped) { $number="$($list.Next). " }; $list.Next++ } else { $list=$null }
            $text.Add($number+($inline.Text -replace '\r?\n',"`r`n"))
            [void]$html.Append(('<{0} style="{1}">{2}</{0}>' -f ($kind ? 'li' : 'p'),$style.Paragraph,($inline.Html ? $inline.Html : '&nbsp;')))
        }
        if ($kind -eq 'table') { $list=$null }
    }
    if ($block) { [void]$html.Append("</$block>") }
    $empty=@(foreach ($out in @($rows)+$mail) { $out.Gaps }); $lost=@(foreach ($out in @($rows)+$mail) { $out.NoAccount })
    $missing=@(foreach ($name in $doc.Names) { if ($name -in $empty) { $name } })
    @{Variables=$doc.Names; Values=$Values; Blank=$Blank; Missing=$missing; Ready=(!$missing.Count -and !$lost.Count)
      Subject=$subject; Text=($text -join "`r`n"); Html=$html.ToString()
      Rows=$rows.ToArray(); Blocks=$blocks.ToArray(); Gaps=$mail.Gaps; NoAccount=$mail.NoAccount; Names=$doc.Names; Optional=$doc.Optional; Errors=$doc.Errors; Extended=$doc.Extended}
}

function Get-WtReplyColumns($Data) {
    $columns=@{}
    $groups=@(Get-WtTicketColumns $Data)+@(Get-WtTicketRoles $Data)
    foreach ($group in $groups) { $columns[$group.name]=$group.key }
    foreach ($group in $groups) {
        foreach ($name in $group.was) { if (!$columns.ContainsKey($name)) { $columns[$name]=$group.key } }
    }
    $columns
}
function Get-WtTicketRoleUsage($Data,[string]$Key) {
    $counts=@{Tickets=0;Contacts=0;Replies=0}
    $e=[Linq.Expressions.Expression]
    $row=$e::Parameter([WtTicketSummary],'row'); $line=$e::Parameter([WtTicketPerson],'line')
    $isEmpty=[string].GetMethod('IsNullOrEmpty')
    $used=if ($Key -cin $script:axes) { $e::Not($e::Call($isEmpty,$e::Property($row,$Key))) } else {
        $same=$e::Lambda([Func[WtTicketPerson,bool]],$e::Equal($e::Property($line,'role'),$e::Constant($Key)),[Linq.Expressions.ParameterExpression[]]@($line))
        $e::Call([Linq.Enumerable],'Any',[type[]]@([WtTicketPerson]),[Linq.Expressions.Expression[]]@($e::Property($row,'people'),$same))
    }
    $test=$e::AndAlso($e::Call($isEmpty,$e::Property($row,'deleted')),$used)
    $counts.Tickets=[Linq.Enumerable]::Count($Data.ListSource.Summaries,$e::Lambda([Func[WtTicketSummary,bool]],$test,[Linq.Expressions.ParameterExpression[]]@($row)).Compile())
    foreach ($item in $Data.Contacts.Values) {
        if (!$item.deleted -and $item.role -ceq $Key) { $counts.Contacts++ }
    }
    $columns=Get-WtReplyColumns $Data
    foreach ($form in (Get-WtTicketReplies $Data)) {
        foreach ($name in (Get-WtTicketReplyVariables $form.body)) {
            if ($columns[$name] -ceq $Key) { $counts.Replies++; break }
        }
    }
    $counts
}
function Get-WtTicketReply($Data,[string]$ReplyId,[string]$Id) {
    $forms=@(Get-WtTicketReplies $Data)
    $auto=@{}
    if ($Id) {
        $row=Get-WtTicketRow $Data $Id
        $detail=Get-WtTicketDetail $Data $row.id
        $picked=$detail.Sources
        if (!$ReplyId -and $row.template) {
            $template=Get-WtTicketTemplates $Data | Where-Object id -CEQ $row.template.id
            if ($template.reply -in $forms.id) { $ReplyId=$template.reply }
        }
        $auto=@{'제목'=$row.title;'번호'=$row.id
            '마감일'=(Format-WtTicketDate $row.due);'생성일'=(Format-WtTicketDate $row.created)}
        $columns=Get-WtReplyColumns $Data
    } else { $picked=$Data.DraftSources }
    if (!$ReplyId) { $ReplyId=$Data.Preferences.LastReply -in $forms.id ? $Data.Preferences.LastReply : $forms[0].id }
    $form=$forms | Where-Object id -CEQ $ReplyId
    if (!$form) { return }
    $saved=if ($Id) { Get-WtField $detail.Replies $ReplyId } else { Get-WtField $Data.Drafts $ReplyId }
    $values=@{}; $manual=@{}; $origins=@{}
    $names=@(Get-WtTicketReplyVariables $form.body)
    $sources=@(Invoke-WtReadAction { Get-WtReplySources $names $picked })
    $given=@{}
    foreach ($source in $sources) { foreach ($key in $source.Names) { if ($source.Key) { $given[$key]=$source.Values[$key] } } }
    $old=@{}
    foreach ($key in (Get-WtReplyFieldNames $saved.values)) { $token=ConvertFrom-WtReplyToken $key; if ($token.Name -ne $key -and $null -eq $old[$token.Name]) { $old[$token.Name]=Get-WtField $saved.values $key } }
    $blank=@(foreach ($key in $saved.blank) { $key; if ($key) { $token=ConvertFrom-WtReplyToken $key; if ($token.Name -ne $key) { $token.Name } } })
    foreach ($key in $names) {
        if ($Id -and !$auto.ContainsKey($key) -and $columns[$key]) {
            $axis=$columns[$key]
            $auto[$key]=if ($axis -cin $script:axes) { Get-WtTicketClassName $Data $axis $row.$axis } else { Get-WtReplyPeopleText $Data $row $axis }
        }
        $written=(Get-WtField $saved.values $key) ?? $old[$key]
        if ($null -ne $written) { $manual[$key]=$written }
        $first=([string]$given[$key]).Trim() ? 'source' : 'ticket'
        $origins[$key]=if ($key -in $blank) { 'blank' } elseif ($null -ne $written) { 'manual' } elseif ($first -eq 'source' -or $auto[$key]) { $first } else { '' }
        $values[$key]=$key -in $blank ? '' : ($written ?? ($first -eq 'source' ? $given[$key] : $auto[$key]) ?? '')
    }
    $result=ConvertTo-WtTicketReply $form.body $values $blank
    $result.Form=$form; $result.Manual=$manual; $result.Origins=$origins; $result.Sources=$sources
    $result
}
function Get-WtTicketReplyNames($Data,[string]$Id) {
    $row=if ($Id) { Get-WtTicketRow $Data $Id }
    foreach ($role in @(Get-WtTicketRoles $Data)) { @{Name=$role.name;Value=($row ? (Get-WtReplyPeopleText $Data $row $role.key) : '')} }
    @{Name='제목';Value=[string]$row.title}; @{Name='번호';Value=[string]$row.id}
    @{Name='마감일';Value=($row ? (Format-WtTicketDate $row.due) : '')}; @{Name='생성일';Value=($row ? (Format-WtTicketDate $row.created) : '')}
    foreach ($column in @(Get-WtTicketColumns $Data)) { @{Name=$column.name;Value=($row ? (Get-WtTicketClassName $Data $column.key $row.($column.key)) : '')} }
}
function Get-WtReplyFieldNames($Object) {
    if ($Object -is [Collections.IDictionary]) { $Object.Keys } elseif ($Object) { $Object.PSObject.Properties.Name }
}
function Get-WtReplyPeopleText($Data,$Row,[string]$Role) {
    $mailed=$false
    $people=@(foreach ($line in $Row.people) {
        if ($line.role -cne $Role) { continue }
        $name=Get-WtTicketPersonName $Data $line
        $contact=$Data.Contacts[[string]$line.contact]
        if ($contact -and !$contact.deleted -and $contact.mail -match "\A\s*$($script:replyMail)\s*\z") { $mailed=$true; "$name $($contact.mail.Trim())" } else { $name }
    })
    $people -join ($mailed ? '; ' : ', ')
}

<#
폼에 이름이 하나라도 있는 값 공급자와 고른 항목. 값은 저장하지 않고 볼 때마다 새로 읽는다.
@{Id;Name;Item;Names(이 폼이 쓰는 이름);Key;Title;Values;Error}. 고르지 않았거나 고른 항목이 없어졌으면 Key가 빈 글이다.
#>
function Get-WtReplySources([string[]]$Names,$Picked) {
    if (!$Names.Count) { return }
    foreach ($source in (Get-WtValueSource)) {
        $used=@(foreach ($name in $source.Names) { if ($name -in $Names) { $name } })
        if (!$used.Count) { continue }
        $entry=@{Id=$source.Id;Name=$source.Name;Item=$source.Item;Names=$used;Key='';Title='';Values=@{};Error=''}
        $key=[string](Get-WtField $Picked $source.Id)
        if ($key) {
            try {
                $given=& $source.Values $key
                if ($given) {
                    $entry.Values=$given; $entry.Key=$key
                    foreach ($item in (& $source.Find '')) { if ($item.Key -ceq $key) { $entry.Title=[string]$item.Title; break } }
                }
            } catch { $entry.Error=$_.Exception.Message }
        }
        $entry
    }
}

function Save-WtReplyPicks($Data,$Detail,$Replies,$Sources) {
    if ($Detail) {
        $Detail.Store=Save-WtStore $Detail.Store $Detail.Items @{replies=$Replies;sources=$Sources} -Deferred
        $Detail.Replies=$Replies; $Detail.Sources=$Sources
    } else {
        $Data.Drafts=@{}; foreach ($form in $Replies.PSObject.Properties) { $Data.Drafts[$form.Name]=$form.Value }
        $Data.DraftSources=$Sources
    }
}
<#
값 공급자의 항목을 고른다. 티켓에 하나이고 그 티켓의 모든 폼이 같이 쓴다. 고른 항목의 값이 먼저이므로, 이 티켓의 폼 모두에서 같은 이름으로 직접 쓴 값과 비워 둔 표시를 지운다.
#>
function Set-WtTicketReplySource($Data,[string]$SourceId,[string]$Key,[string]$Id) {
    Invoke-WtTicketChange {
        $source=Get-WtValueSource | Where-Object Id -CEQ $SourceId | Select-Object -First 1
        if (!$source) { throw '값을 가져올 곳을 찾을 수 없습니다.' }
        $given=if ($Key) { & $source.Values $Key }
        if ($Key -and !$given) { throw "고른 $($source.Item) 항목을 찾을 수 없습니다." }
        $detail=if ($Id) { Get-WtTicketDetail $Data (Get-WtTicketRow $Data $Id).id }
        $replies=Copy-WtItem (($detail ? $detail.Replies : $Data.Drafts) ?? @{})
        $sources=Copy-WtItem (($detail ? $detail.Sources : $Data.DraftSources) ?? @{})
        $was=[string](Get-WtField $sources $SourceId)
        $names=@(foreach ($name in $source.Names) { if ($given -and ([string]$given[$name]).Trim()) { $name } })
        $cleared=@(foreach ($form in $replies.PSObject.Properties) {
            foreach ($name in @(Get-WtReplyFieldNames $form.Value.values)) {
                if ((ConvertFrom-WtReplyToken $name).Name -notin $names) { continue }
                @{Form=$form.Name;Name=$name;Value=[string]$form.Value.values.$name}
                $form.Value.values.PSObject.Properties.Remove($name)
            }
            $kept=@(foreach ($name in $form.Value.blank) { if ($name -and (ConvertFrom-WtReplyToken $name).Name -in $names) { @{Form=$form.Name;Name=$name;Blank=$true} } })
            if ($kept.Count) { $kept; Set-WtField $form.Value blank @($form.Value.blank | Where-Object { $_ -notin $kept.Name }) }
        })
        if ($Key) { Set-WtField $sources $SourceId $Key } else { $sources.PSObject.Properties.Remove($SourceId) }
        Save-WtReplyPicks $Data $detail $replies $sources
        @{Cleared=@($cleared | Where-Object { ([string]$_.Value).Trim() }).Count; Undo=@{Id=$Id;SourceId=$SourceId;Key=$Key;Was=$was;Cleared=$cleared}}
    }
}
function Restore-WtTicketReplySource($Data,$Undo) {
    Invoke-WtTicketChange {
        $detail=if ($Undo.Id) { Get-WtTicketDetail $Data (Get-WtTicketRow $Data $Undo.Id).id }
        $replies=Copy-WtItem (($detail ? $detail.Replies : $Data.Drafts) ?? @{})
        $sources=Copy-WtItem (($detail ? $detail.Sources : $Data.DraftSources) ?? @{})
        if ([string](Get-WtField $sources $Undo.SourceId) -cne $Undo.Key) { throw '그 뒤에 바뀐 것이 있어 되돌리지 않았습니다.' }
        foreach ($item in $Undo.Cleared) {
            $form=Get-WtField $replies $item.Form
            if (!$form) { continue }
            $written=Get-WtField $form.values $item.Name
            if ($item.Blank) { if ($null -eq $written -and $item.Name -notin $form.blank) { Set-WtField $form blank (@($form.blank)+$item.Name) } }
            elseif ($null -eq $written) { Set-WtField $form.values $item.Name $item.Value }
        }
        if ($Undo.Was) { Set-WtField $sources $Undo.SourceId $Undo.Was } else { $sources.PSObject.Properties.Remove($Undo.SourceId) }
        Save-WtReplyPicks $Data $detail $replies $sources
    }
}

function Add-WtTicketReplyRecord($Data,[string]$Id,[string]$ReplyId) {
    Invoke-WtTicketChange {
        if (!$Id) { throw '티켓을 먼저 골라야 합니다.' }
        $result=Get-WtTicketReply $Data $ReplyId $Id
        if (!$result.Ready -and (!$result.Extended -or $result.Gaps.Count -or $result.NoAccount.Count)) { throw '빈 값이 있어 기록으로 남기지 않았습니다.' }
        $file=Write-WtDataText "tickets/$(Get-WtTicketNumber $Id)" '응답.txt' $result.Text
        $record=Set-WtTicketRecord $Data $Id add "응답: $($result.Form.name)" @($file)
        if (!$record.Success) { throw $record.Reason }
        $record.Value
    }
}
Export-ModuleMember -Function Get-WtTicketReplies, Set-WtTicketReply, Get-WtTicketReplyVariables,
    Set-WtTicketReplyValues, Split-WtTicketReplyDocument, ConvertTo-WtTicketReply, Get-WtTicketReply, Add-WtTicketReplyRecord,
    Set-WtTicketReplySource, Restore-WtTicketReplySource, Get-WtTicketReplyNames

function Get-WtStarterDefinitions {
    $categories=[ordered]@{
        '공유폴더'=@('접근 권한 부여','접근 권한 회수','용량 증설','폴더 생성','접근 불가')
        '계정'=@('계정 생성','계정 회수','권한 변경','잠금 해제','비밀번호 초기화')
        '서버'=@('정기 점검','장애 대응','디스크 교체','펌웨어 업데이트','부품 증설')
        '백업'=@('실패 확인','복원')
        '네트워크'=@('방화벽 정책','IP 할당')
    }
    $forms=@(
        @{name='권한 부여 완료 안내'; body='제목: [처리 완료] {상세 분류} 안내

안녕하세요, {요청자}님.
요청하신 {상세 분류} 건을 처리했습니다.

| 요청자 | {요청자} |
| 대상 | {대상} |
| 권한 | {권한} |
| 조치 | {조치 내용} |

PC에서 로그오프한 뒤 다시 로그인하고, 탐색기 주소창에 {대상} 경로를 넣어 열리는지 확인해 주세요.
열리지 않으면 이 메일에 회신해 주세요.

감사합니다.
인프라 담당 김철수'}
        @{name='용량 증설 완료 안내'; body='제목: [처리 완료] 공유폴더 용량 증설 안내

안녕하세요, {요청자}님.
요청하신 공유폴더 용량을 증설했습니다.

| 대상 | {대상} |
| 변경 전 | {변경 전} |
| 변경 후 | {변경 후} |

용량이 그대로 보이면 탐색기를 닫았다가 다시 열어 주세요.

감사합니다.
인프라 담당 김철수'}
        @{name='계정 생성 안내'; body='제목: [처리 완료] 신규 계정 안내

안녕하세요, {요청자}님.
요청하신 계정을 만들었습니다.

| 사용자 | {사용자} |
| 계정 | {계정} |
| 사용 시작 | {사용 시작일} |

초기 비밀번호는 따로 전달드립니다. 첫 로그인 때 비밀번호를 바꿔 주세요.

감사합니다.
인프라 담당 김철수'}
        @{name='작업 일정 안내'; body='제목: [작업 안내] {대상} {작업 내용}

안녕하세요, {요청자}님.
아래와 같이 작업을 진행합니다.

| 대상 | {대상} |
| 작업 | {작업 내용} |
| 일시 | {작업 일시} |
| 영향 | {영향} |

일정이 어려우면 {회신 기한}까지 이 메일에 회신해 주세요.

감사합니다.
인프라 담당 김철수'}
        @{name='추가 정보 요청'; body='제목: [확인 요청] {제목}

안녕하세요, {요청자}님.
요청하신 내용을 처리하려면 아래 정보가 더 필요합니다.

1. {확인할 내용}

{회신 기한}까지 이 메일에 회신해 주시면 바로 진행하겠습니다.

감사합니다.
인프라 담당 김철수'}
    )
    $templates=@(
        @{ name='공유폴더 접근 권한 부여'; work='공유폴더'; detail='접근 권한 부여'; reply='권한 부여 완료 안내'
           checks=@('신청 내용 확인 (대상 폴더, 읽기 · 쓰기)','승인 메일 확인','권한 그룹에 사용자 추가','요청자 접속 확인','완료 회신'); notes=@(@{check='승인 메일 확인';note='승인 메일을 기록에 첨부'},@{check='요청자 접속 확인';note='로그오프한 뒤 다시 로그인해야 적용됨'+"`n"+'`whoami /groups`'}) }
        @{ name='공유폴더 접근 권한 회수'; work='공유폴더'; detail='접근 권한 회수'; reply=$null
           checks=@('회수 대상과 기준일 확인','권한 그룹에서 사용자 제거','접속되지 않는지 확인','완료 회신'); notes=@() }
        @{ name='공유폴더 용량 증설'; work='공유폴더'; detail='용량 증설'; reply='용량 증설 완료 안내'
           checks=@('현재 할당량과 사용량 확인','스토리지 여유 용량 확인','할당량 변경','변경 뒤 용량 확인','완료 회신'); notes=@(@{check='현재 할당량과 사용량 확인';note='바꾸기 전 화면을 기록에 첨부'+"`n"+'`Get-FsrmQuota | Select Path, Size, Usage`'},@{check='변경 뒤 용량 확인';note='바꾸기 전과 같은 화면을 기록에 첨부'}) }
        @{ name='공유폴더 생성'; work='공유폴더'; detail='폴더 생성'; reply='권한 부여 완료 안내'
           checks=@('폴더 이름 · 용량 · 관리 부서 확인','읽기 · 쓰기 권한 그룹 생성','폴더 생성과 할당량 설정','권한 그룹 연결과 상속 확인','접속 확인','완료 회신'); notes=@(@{check='권한 그룹 연결과 상속 확인';note='권한 화면을 기록에 첨부'}) }
        @{ name='계정 생성'; work='계정'; detail='계정 생성'; reply='계정 생성 안내'
           checks=@('신청서와 승인 확인','이름 · 부서 · 사용 기간 확인','AD 계정 생성과 부서 그룹 추가','공유폴더 · 프린터 권한 연결','초기 비밀번호 전달','첫 로그인 확인'); notes=@(@{check='신청서와 승인 확인';note='신청서를 기록에 첨부'},@{check='초기 비밀번호 전달';note='메일에 적지 않고 전화로 전달'}) }
        @{ name='계정 회수'; work='계정'; detail='계정 회수'; reply=$null
           checks=@('퇴사 · 이동일 확인','계정 비활성화','그룹과 공유폴더 권한 제거','개인 폴더 보관','완료 회신'); notes=@() }
        @{ name='계정 잠금 해제'; work='계정'; detail='잠금 해제'; reply=$null
           checks=@('본인 확인','잠금 원인 확인','잠금 해제와 로그인 확인'); notes=@(@{check='잠금 원인 확인';note='이전 비밀번호가 남은 휴대폰 · 다른 PC 확인'+"`n"+'`Search-ADAccount -LockedOut`'}) }
        @{ name='서버 정기 점검'; work='서버'; detail='정기 점검'; reply='작업 일정 안내'
           checks=@('작업 시간 공지','하드웨어 상태와 이벤트 로그 확인','디스크 사용량과 RAID 상태 확인','백업 결과 확인','보안 업데이트와 재시작','서비스 정상 확인','점검 결과 기록'); notes=@(@{check='디스크 사용량과 RAID 상태 확인';note='`Get-Volume`'+"`n"+'`ssacli ctrl all show config`'},@{check='점검 결과 기록';note='점검표와 이상 화면을 기록에 첨부'}) }
        @{ name='서버 장애 대응'; work='서버'; detail='장애 대응'; reply=$null
           checks=@('증상과 발생 시각 기록','영향 범위 확인과 공유','하드웨어 · OS 로그 수집','임시 조치','서비스 정상 확인','원인과 재발 방지 기록'); notes=@(@{check='하드웨어 · OS 로그 수집';note='재시작하기 전에 먼저 수집'}) }
        @{ name='디스크 교체'; work='서버'; detail='디스크 교체'; reply='작업 일정 안내'
           checks=@('장애 디스크 위치와 부품 번호 확인','교체 일정 협의','RAID 상태와 최근 백업 확인','디스크 교체','리빌드 완료 확인','결과 회신'); notes=@(@{check='장애 디스크 위치와 부품 번호 확인';note='표시등 사진을 기록에 첨부'},@{check='리빌드 완료 확인';note='`ssacli ctrl slot=0 pd all show status`'}) }
        @{ name='백업 실패 확인'; work='백업'; detail='실패 확인'; reply=$null
           checks=@('실패한 작업과 시각 확인','로그에서 원인 확인','원인 조치','백업 다시 실행','성공 확인과 기록'); notes=@() }
        @{ name='방화벽 정책 신청'; work='네트워크'; detail='방화벽 정책'; reply='추가 정보 요청'
           checks=@('출발지 · 목적지 · 포트 확인','신청서 작성','승인 확인','적용 뒤 통신 확인','완료 회신'); notes=@(@{check='적용 뒤 통신 확인';note='`Test-NetConnection 10.0.0.10 -Port 443`'+"`n"+'결과 화면을 기록에 첨부'}) }
    )
    @{Categories=$categories; Forms=$forms; Templates=$templates}
}

function Import-WtTicketStarterPack($Data, [switch]$Undo, [switch]$Dismiss) {
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Setup
        if ($Dismiss) {
            Save-WtTicketSetup $Data $Data.Setup.Items $Data.Classes $Data.Columns $true
            return
        }
        $store=Get-WtReplyStore $Data
        Assert-WtStoreCurrent $store
        if ($Undo) {
            $old=$Data.StarterUndo
            if (!$old -or $old.SetupVersion -ne $Data.Setup.Version -or $old.ReplyVersion -ne $store.Version) {
                throw '가져온 뒤 설정이 바뀌어 되돌릴 수 없습니다.'
            }
            $Data.ReplyStore=Save-WtStore $store $old.Replies -Background
            Save-WtTicketSetup $Data $old.Items $old.Classes $old.Columns $false
            $Data.StarterUndo=$null
            $Data.Preferences=Get-WtTicketPreferences $Data
            return
        }
        if ($Data.Starter) { throw '이미 기본 자료를 처리했습니다.' }
        $old=@{Classes=$Data.Classes;Columns=$Data.Columns;Items=$Data.Setup.Items;Replies=$store.Items}
        $groups=[Collections.Generic.List[object]]::new([object[]]@(Copy-WtItem ($Data.Classes+$Data.Columns)))
        $work=$groups | Where-Object name -EQ '업무'
        if (!$work) { $work=Set-WtColumnName $Data $groups $null '업무' $false }
        $detail=$groups | Where-Object name -EQ '상세 분류'
        if (!$detail) { $detail=Set-WtColumnName $Data $groups $null '상세 분류' $false }
        if ($work.removed -or $detail.removed -or $work.parent -or ($detail.parent -and $detail.parent -ne $work.key)) {
            throw '기존 업무 또는 상세 분류의 연결을 확인해야 합니다.'
        }
        $pack=Get-WtStarterDefinitions
        $ids=@{}
        foreach ($name in $pack.Categories.Keys) {
            $item=$work.items | Where-Object name -EQ $name | Select-Object -First 1
            if (!$item) { $item=Set-WtColumnItem $groups $work addItem $name '' '' -1 }
            $ids[$name]=$item.id
        }
        Set-WtColumnParent $groups $detail $work.key
        foreach ($name in $pack.Categories.Keys) {
            foreach ($sub in $pack.Categories[$name]) {
                $item=$detail.items | Where-Object { $_.name -eq $sub -and $_.parent -eq $ids[$name] } | Select-Object -First 1
                if (!$item) { $item=Set-WtColumnItem $groups $detail addItem $sub '' $ids[$name] -1 }
                $ids["$name/$sub"]=$item.id
            }
        }
        $at=Get-WtStamp
        $replies=$store.Items.Clone()
        $templates=$Data.Setup.Items.Clone()
        foreach ($form in $pack.Forms) {
            $oldForm=$replies | Where-Object { !$_.deleted -and $_.name -and $_.name.Trim() -eq $form.name } | Select-Object -First 1
            if ($oldForm) { $ids[$form.name]=$oldForm.id; continue }
            $form.id=New-WtId; $form.created=$at; $form.deleted=$null
            Set-WtItemEdited $form $at
            $ids[$form.name]=$form.id
            $replies+=$form
        }
        foreach ($t in $pack.Templates) {
            if (@($templates | Where-Object { !$_.deleted -and $_.name -and $_.name.Trim() -eq $t.name }).Count) { continue }
            $template=@{id=(New-WtId);name=$t.name;checks=$t.checks;notes=$t.notes;created=$at;deleted=$null
                reply=($t.reply ? $ids[$t.reply] : $null); class1=$null;class2=$null}
            $template[$work.key]=$ids[$t.work]
            $template[$detail.key]=$ids["$($t.work)/$($t.detail)"]
            Set-WtItemEdited $template $at
            $templates+=$template
        }
        $fresh=$Data.Setup.State -eq 'missing'
        $Data.ReplyStore=Save-WtStore $store $replies -Background
        Save-WtTicketGroups $Data $groups $templates $true
        if (!$fresh) {
            $old.SetupVersion=$Data.Setup.Version; $old.ReplyVersion=$Data.ReplyStore.Version
            $Data.StarterUndo=$old
            $Data.Preferences=Get-WtTicketPreferences $Data
        }
        @{Templates=$templates.Count-$old.Items.Count; Replies=$replies.Count-$old.Replies.Count}
    }
}
function Get-WtReplyStore($Data) {
    if (!$Data.ReplyStore) { $Data.ReplyStore=Open-WtTicketStore ticket-replies }
    $Data.ReplyStore
}
Export-ModuleMember -Function Import-WtTicketStarterPack

function Restore-WtTicketIndex($Data) {
    Invoke-WtTicketChange {
        Assert-WtStoreCurrent $Data.Store
        if ($Data.Store.State -ne 'missing' -or (Test-WtStore tickets)) { throw '목록이 없을 때만 되살릴 수 있습니다.' }
        $failed = [Collections.Generic.List[string]]::new()
        $found = [Collections.Generic.List[object]]::new()
        $next = 1L
        foreach ($file in (Get-WtDataStoreFiles tickets)) {
            $id = [IO.Path]::GetFileNameWithoutExtension($file)
            if (!$script:number.IsMatch($id)) { $failed.Add($file); continue }
            $numberValue=0L
            if (![long]::TryParse($id,[ref]$numberValue) -or $numberValue -lt 1 -or $numberValue -ge [long]::MaxValue) { $failed.Add($file); continue }
            $next=[Math]::Max($next,($numberValue+1))
            $store = Open-WtTicketStore "tickets/$id"
            $row = $store.Doc.ticket
            if ($store.State -ne 'ok' -or $row.id -cne $id) { $failed.Add($file); continue }
            $found.Add($row)
        }
        $Data.Store = Save-WtStore $Data.Store $found.ToArray() @{next=$next} -Background
        $Data.Detail=$null
        Initialize-WtTicketIndex $Data
        @{Count=$found.Count; Failed=$failed.ToArray()}
    }
}
Export-ModuleMember -Function Invoke-WtTicketChange, Copy-WtTicketFields, New-WtTicketReader, Get-WtTicketRoles, Get-WtTicketRoleUsage,
    Get-WtTicketPeople, Get-WtTicketPersonName, Get-WtTicketPeopleText, Set-WtTicketPerson
Export-ModuleMember -Function Get-WtTicketColumns, Set-WtTicketColumn, Save-WtTicketColumn, Get-WtTicketTemplateChecks,
    Restore-WtTicketTemplate, Resolve-WtTicketDueColor, Get-WtTicketDueStage
Export-ModuleMember -Function Open-WtTicketData, Get-WtTicketClasses, Get-WtTicketClassName, Get-WtTicketTemplates,
    Set-WtTicketClass, Set-WtTicketTemplate, Get-WtTicketPreferences, Set-WtTicketPreferences,
    Format-WtTicketDate, Get-WtTicketStatus, Test-WtTicketOverdue, Find-WtTicket,
    Open-WtTicketDetail, New-WtTicket, Set-WtTicketFields, Set-WtTicketStatus,
    Set-WtTicketDeleted, Get-WtTicketRelations, Set-WtTicketRelation, Get-WtTicketRecords,
    Get-WtTicketUnchecked, Set-WtTicketCheck, Add-WtTicketChecks, Reset-WtTicketChecks, Get-WtTicketPath, Format-WtTicketAttachment,
    Add-WtTicketAttachment, Remove-WtTicketAttachment, Set-WtTicketRecord, Restore-WtTicketIndex

# ---- 사람을 뺀 뒤의 실행 취소: 빼기 앞에 그 줄을 모르는 칸까지 그대로 받아 두고 같은 자리에 다시 넣는다.
function Get-WtTicketPersonLine($Data,[string]$Id,[int]$Index) { (New-WtTicketChange $Data $Id).Row.people[$Index] }
function Restore-WtTicketPerson($Data,[string]$Id,[int]$Index,$Line,[string]$At=(Get-WtStamp)) {
    Invoke-WtTicketChange {
        $change=New-WtTicketChange $Data $Id
        $lines=[Collections.Generic.List[object]]::new([object[]]($change.Row.people ?? @()))
        $lines.Insert([Math]::Min($Index,$lines.Count),$Line)
        Set-WtTicketPeople $change.Row $lines.ToArray()
        Save-WtTicketChanges $Data $change $At
        $change.Row
    }
}
Export-ModuleMember -Function Get-WtTicketPersonLine, Restore-WtTicketPerson
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketData.psm1 끝 ----

# ---- addons\tickets\TicketEdit.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketEdit' -ScriptBlock {
# 고치는 창 하나: 새 티켓 · 티켓 편집 · 템플릿 편집이 같이 쓴다(폭 720, 칸 세 열). 창 틀은 연락처 편집(TicketPeople.psm1)도 쓴다.
# 창은 값만 모으고, 저장한 뒤 할 일(OnSaved · OnRemove)은 부른 화면이 정한다.
$ErrorActionPreference = 'Stop'
$script:editor=$null   # 떠 있는 창

function New-WtTicketCombo([string]$Label,[string]$First,$Choices) {
    $box=[Windows.Controls.ComboBox]::new()
    Set-WtStyle $box 'Combo'
    $box.SelectedValuePath='Tag'
    [Windows.Controls.ToolTipService]::SetShowOnDisabled($box,$true)
    [Windows.Automation.AutomationProperties]::SetName($box,$Label)
    Set-WtTicketComboItems $box $First $Choices
    $box
}
function Set-WtTicketComboItems($Box,[string]$First,$Choices,[string]$Value) {
    $Box.Items.Clear()
    foreach ($choice in @(@{id='';name=$First}) + @($Choices)) {
        if (!$choice) { continue }
        $option=[Windows.Controls.ComboBoxItem]::new()
        $option.Content=$choice.name
        $option.Tag=[string]$choice.id
        [void]$Box.Items.Add($option)
    }
    $Box.SelectedValue=$Value
    if ($Box.SelectedIndex -lt 0) { $Box.SelectedIndex=0 }
}
function ConvertTo-WtTicketFormDate([string]$Text) {
    $value=$Text.Trim()
    if (!$value) { return }
    if ($value -match '^\d{2}[-/]\d{2}$') { $value="$([datetime]::Today.Year)-" + $value.Replace('/','-') }
    $date=[datetime]::MinValue
    if ([datetime]::TryParseExact($value,[string[]]@('yyyy-MM-dd','yyyyMMdd'),[cultureinfo]::InvariantCulture,'None',[ref]$date)) { $date }
}

# ---- 창 틀: 큰 제목 아래에 같은 폭의 열을 두고(Add-WtTicketEditField), 맨 아래에 저장 · 취소와 왼쪽의 삭제를 둔다
function New-WtTicketEditorFrame([string]$Heading,[double]$Width,[int]$Across=3) {
    $ed=New-WtModal $Heading
    $ed.Window.Width=$Width
    $ed.Fields=[ordered]@{}; $ed.Done=$false; $ed.Slot=0; $ed.Across=$Across
    $ed.Body.Tag=[double]0; $ed.Body.Margin='0,16,0,0'
    $ed.Grid=[Windows.Controls.Grid]::new()
    foreach ($i in 0..($Across*2-2)) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i % 2) { $c.Width=16 }; $ed.Grid.ColumnDefinitions.Add($c) }
    [void]$ed.Body.Children.Add($ed.Grid)
    $ed.Grid.Tag=$ed
    $ed.Grid.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,[Windows.Controls.TextChangedEventHandler]{ param($s,$e) if ($s.Tag.ErrorText.Text) { Show-WtTicketEditorError $s.Tag '' } })
    $ed.ErrorText=New-WtText '' 'T.Error'; $ed.ErrorText.Visibility='Collapsed'; $ed.ErrorText.Margin='0,4,0,0'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($ed.ErrorText,'Assertive')
    $ed
}
<#
단추 줄과 닫기. 고친 채 닫으면 저장할지 묻고, 저장하지 못하면 닫지 않는다. 칸을 다 채운 뒤에 부른다
$What: 앱을 끝낼 때 묻는 글에 쓰는 이름. $Commit { param($Editor) } → 저장했으면 $true. $State { param($Editor) } → 지금 값을 이은 글
#>
function Complete-WtTicketEditorFrame($Editor,[string]$What,$First,[scriptblock]$Commit,[scriptblock]$State,[string]$RemoveText,[scriptblock]$OnRemove) {
    $ed=$Editor
    $ed.What=$What; $ed.First=$First; $ed.Commit=$Commit; $ed.State=$State; $ed.OnRemove=$OnRemove
    $ed.ErrorHome=$ed.ErrorText.Parent; $ed.ErrorAt=$ed.ErrorHome.Children.IndexOf($ed.ErrorText)
    foreach ($box in $ed.Fields.Values) { if ($box -is [Windows.Controls.TextBox]) { [Windows.Controls.ToolTipService]::SetIsEnabled($box,$false) } }
    if ($OnRemove) {
        $ed.Remove=New-WtButton $RemoveText Danger
        $ed.Remove.Margin='-13,0,0,0'; $ed.Remove.Tag=$ed
        $ed.Remove.Add_Click({ param($s,$e) $x=$s.Tag; Complete-WtTicketEditor $x { & $x.OnRemove $x.Item }.GetNewClosure() })
        [void](Add-WtChild $ed.LeftButtons $ed.Remove)
    }
    $ed.Save=New-WtButton '저장' Primary; $ed.Cancel=New-WtButton '취소'
    $ed.Save.IsDefault=$ed.Cancel.IsCancel=$true
    $ed.Save.Tag=$ed.Window.Tag=$ed
    $ed.Save.Add_Click({ param($s,$e) [void](& $s.Tag.Commit $s.Tag) })
    [void](Add-WtChild $ed.Buttons $ed.Save); [void](Add-WtChild $ed.Buttons $ed.Cancel)
    $ed.Window.MaxHeight=[Math]::Max(480,[Windows.SystemParameters]::WorkArea.Height-48)
    $ed.Window.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; [void](& $s.Tag.Commit $s.Tag) } })
    $ed.Window.Add_Closing({ param($s,$e)
        $x=$s.Tag
        if ($x.Done -or !(Test-WtTicketEditorChanged $x)) { return }
        switch (Read-WtSaveChoice '') {
            save { $e.Cancel=$true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,[Action[object]]{ param($editor) [void](& $editor.Commit $editor) },$x) }
            discard { $x.Done=$true }
            default { $e.Cancel=$true }
        }
    })
    $ed.Window.Add_ContentRendered({ param($s,$e) $x=$s.Tag; [void]$x.First.Focus(); if ($x.Item) { $x.First.SelectAll() } })
    $ed.Initial=& $State $ed
}

<#
$Mode: new(새 티켓) · edit(티켓 $Item 편집) · template(템플릿 $Item 편집, 없으면 새 템플릿)
결과: @{ Window; Title; Fields(이름 → 칸); Free(컬럼 키 → 고르기 칸); People(새 티켓의 사람 @{ Role; Contact; Name }); Lines; LineEditor; Save; Cancel; Remove; ErrorText; … }
#>
function New-WtTicketEditor($Data,[ValidateSet('new','edit','template')][string]$Mode,$Item,[scriptblock]$OnSaved,[scriptblock]$OnRemove) {
    $isTemplate=$Mode -eq 'template'
    $heading=switch ($Mode) { new {'새 티켓'} edit {'티켓 편집'} template { $Item ? '템플릿 편집' : '새 템플릿' } }
    $ed=New-WtTicketEditorFrame $heading 720
    $ed.Data=$Data; $ed.Mode=$Mode; $ed.Item=$Item; $ed.OnSaved=$OnSaved
    $ed.Free=[ordered]@{}; $ed.Filled=@{}
    $ed.Columns=@(Get-WtTicketColumns $Data)
    $title=[Windows.Controls.TextBox]::new(); Set-WtStyle $title 'Form.Input'; $title.MaxLength=$isTemplate ? 100 : 200
    $title.Text=$isTemplate ? $Item.name : $Item.title
    $ed.Fields.Title=$title
    if ($isTemplate) {
        Add-WtTicketEditField $ed '이름 (필수)' $title 2
        $ed.Fields.Reply=New-WtTicketCombo '응답 폼' '없음' @(Get-WtTicketReplies $Data)
        $ed.Fields.Reply.SelectedValue=[string]$Item.reply
        if ($ed.Fields.Reply.SelectedIndex -lt 0) { $ed.Fields.Reply.SelectedIndex=0 }
        Add-WtTicketEditField $ed '응답 폼' $ed.Fields.Reply
    } else {
        Add-WtTicketEditField $ed '제목 (필수)' $title 3
        $ed.Templates=@{}
        if ($Mode -eq 'new') {
            Add-WtTicketEditField $ed '사람' (New-WtTicketPeopleInput $ed) 3
            $templates=@(Get-WtTicketTemplates $Data)
            foreach ($template in $templates) { $ed.Templates[$template.id]=$template }
            $combo=New-WtTicketCombo '템플릿' '없음' $templates
            $combo.Tag=$ed
            $combo.Add_SelectionChanged({ param($s,$e) Use-WtTicketEditorTemplate $s.Tag })
        } else {
            $combo=New-WtTicketCombo '템플릿' ($Item.template.name ? $Item.template.name : '없음') @()
            $combo.IsEnabled=$false; $combo.ToolTip='만든 뒤에는 바꿀 수 없습니다.'
        }
        $ed.Fields.Template=$combo
        Add-WtTicketEditField $ed '템플릿' $combo 2
        Add-WtTicketEditField $ed '마감일' (New-WtTicketDueInput $ed ([string]$Item.due))
    }
    foreach ($column in $ed.Columns) {
        $combo=New-WtTicketCombo $column.name '없음' @()
        $combo.Tag=@{Editor=$ed; Key=$column.key}
        $ed.Free[$column.key]=$combo
        Add-WtTicketEditField $ed $column.name $combo
    }
    $ed.Applying=$true
    foreach ($column in $ed.Columns) { if (!(Get-WtTicketEditorParent $ed $column)) { Update-WtTicketEditorColumn $ed $column ([string]$Item.($column.key)) } }
    foreach ($column in $ed.Columns) { if (Get-WtTicketEditorParent $ed $column) { Update-WtTicketEditorColumn $ed $column ([string]$Item.($column.key)) } }
    $ed.Applying=$false
    foreach ($combo in $ed.Free.Values) {
        $combo.Add_SelectionChanged({ param($s,$e) if (!$s.Tag.Editor.Applying) { Update-WtTicketEditorChildren $s.Tag.Editor $s.Tag.Key } })
    }
    [void]$ed.Body.Children.Add($ed.ErrorText)   # 칸 아래, 체크 위

    $head=New-WtSectionHead '체크'; $head.Root.Margin='0,20,0,0'; [void]$ed.Body.Children.Add($head.Root)
    $sources=@(Get-WtRelatedSource)
    if ($sources.Count) {
        $ed.CheckImport=Add-WtSectionAction $head (Get-WtTicketImportLabel $sources) { param($e) Import-WtTicketEditorChecks $e } $ed '원본을 유지한 채 체크 항목 사본만 가져옵니다.'
        [Windows.Automation.AutomationProperties]::SetAutomationId($ed.CheckImport,'Ticket-EditorCheckImport')
    }
    $ed.Lines=[Collections.Generic.List[object]]::new()
    $checks=if ($isTemplate) { if ($Item) { Get-WtTicketTemplateChecks $Item } } elseif ($Item) { (Get-WtTicketEditorDetail $Data $Item.id).Checks }
    foreach ($line in $checks) { if ($line.text -is [string]) { $ed.Lines.Add((New-WtTicketEditorLine $line)) } }
    $ed.LineEditor=New-WtLineEditor $ed.Lines '줄 추가' '줄 빼기' -Notes -MaxLength 200
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.MaxHeight=320; $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.Margin='-8,0'
    $scroll.Content=$ed.LineEditor.Root
    [void]$ed.Body.Children.Add($scroll)

    Complete-WtTicketEditorFrame $ed '티켓' $title { param($e) Save-WtTicketEditor $e } { param($e) Get-WtTicketEditorState $e } `
        ($isTemplate ? '템플릿 삭제' : '티켓 삭제') ($Item ? $OnRemove : $null)
    $ed
}
function Get-WtTicketEditorDetail($Data,[string]$Id) { if ($Data.Detail.Id -ceq $Id) { $Data.Detail } else { Open-WtTicketDetail $Data $Id } }
function New-WtTicketEditorLine($Line,[switch]$Template) { @{Text=[string]$Line.text; Note=[string]$Line.note; At=$Line.at; Own=$false; Template=[bool]$Template} }

function Add-WtTicketEditField($Editor,[string]$Label,$Control,[int]$Span=1) {
    $grid=$Editor.Grid; $across=$Editor.Across
    if ($Editor.Slot % $across + $Span -gt $across) { $Editor.Slot+=$across-$Editor.Slot % $across }
    $row=[Math]::Floor($Editor.Slot/$across)
    while ($grid.RowDefinitions.Count -le $row) { $r=[Windows.Controls.RowDefinition]::new(); $r.Height='Auto'; $grid.RowDefinitions.Add($r) }
    $cell=New-WtStack
    if ($row) { $cell.Margin='0,16,0,0' }
    $name=New-WtText $Label 'Form.Label'; $name.ToolTip=$Label.Length -gt 14 ? $Label : $null
    [void]$cell.Children.Add($name); [void]$cell.Children.Add($Control)
    if (![Windows.Automation.AutomationProperties]::GetName($Control)) { [Windows.Automation.AutomationProperties]::SetName($Control,$Label) }
    [Windows.Controls.Grid]::SetRow($cell,$row); [Windows.Controls.Grid]::SetColumn($cell,($Editor.Slot % $across)*2); [Windows.Controls.Grid]::SetColumnSpan($cell,$Span*2-1)
    [void]$grid.Children.Add($cell)
    $Editor.Slot+=$Span
}
function New-WtTicketDueInput($Editor,[string]$Text) {
    $xaml=@'
<Grid {NS} AutomationProperties.Name="마감일 칸">
  <TextBox x:Name="Due" Style="{DynamicResource Form.Input}" AutomationProperties.Name="마감일" Padding="8,0,32,0" Typography.NumeralAlignment="Tabular"/>
  <TextBlock x:Name="Hint" Text="없음" Style="{DynamicResource Ticket.Hint}"/>
  <Button x:Name="Calendar" Style="{DynamicResource Ticket.Calendar}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE787;" FontSize="14"/></Button>
</Grid>
'@
    $root=ConvertFrom-WtXaml $xaml
    $parts=Get-WtNamedElements $root $xaml
    $due=$parts.Due
    $due.Tag=$parts.Hint
    $due.Add_TextChanged({ param($s,$e) $s.Tag.Visibility=if ($s.Text) {'Collapsed'} else {'Visible'} })
    $due.Text=$Text
    $Editor.Fields.Due=$due; $Editor.Calendar=$parts.Calendar
    $popup=[Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen=$false; $popup.Placement='Bottom'; $popup.PlacementTarget=$root
    [void]$root.Children.Add($popup)
    $Editor.Picker=New-WtDayPicker $popup ({ param($date) $due.Text=$date.ToString('yyyy-MM-dd'); [void]$due.Focus() }.GetNewClosure())
    $parts.Calendar.Tag=$root.Tag=$Editor
    $parts.Calendar.Add_Click({ param($s,$e) Open-WtTicketEditorCalendar $s.Tag })
    $root.Add_PreviewKeyDown({ param($s,$e)
        if ($s.Tag.Picker.Popup.IsOpen) { return }
        if ($e.Key -eq 'F4' -or ($e.SystemKey -eq 'Down' -and (Get-WtKeyModifiers) -eq 'Alt')) { Open-WtTicketEditorCalendar $s.Tag; $e.Handled=$true }
    })
    $root
}
function Open-WtTicketEditorCalendar($Editor) { Open-WtDayPicker $Editor.Picker (ConvertTo-WtTicketFormDate $Editor.Fields.Due.Text) ([datetime]::Today) }

# ---- 사람: 고른 사람은 「역할: 이름」 칩이다. 칩의 글은 역할 고르기, ×는 빼기. 연락처는 저장할 때 만든다
function New-WtTicketPeopleInput($Editor) {
    $slot=[Windows.Controls.Grid]::new()
    $frame=[Windows.Controls.Border]::new(); Set-WtStyle $frame 'Ticket.Tokens'
    $wrap=[Windows.Controls.WrapPanel]::new(); $wrap.Margin='0,0,0,-4'; $frame.Child=$wrap
    $box=[Windows.Controls.TextBox]::new(); Set-WtStyle $box 'Ticket.TokenInput'
    [Windows.Automation.AutomationProperties]::SetName($box,'사람 이름')
    [void]$wrap.Children.Add($box); [void]$slot.Children.Add($frame)
    $Editor.People=[Collections.Generic.List[object]]::new()
    $Editor.Tokens=$wrap; $Editor.PersonFrame=$frame; $Editor.PersonBox=$box
    $Editor.Finder=New-WtPersonFinder $slot $box $Editor.Data $frame { param($pick,$ed) Add-WtTicketToken $ed $pick } $Editor
    $Editor.RoleFly=New-WtRolePicker $slot
    $frame.Add_MouseLeftButtonDown({ param($s,$e) $e.Handled=$true; [void]$s.Child.Children[$s.Child.Children.Count-1].Focus() })
    $slot
}
function Update-WtTicketTokens($Editor) {
    $chips=$Editor.Tokens.Children
    while ($chips.Count -gt 1) { $chips.RemoveAt(0) }   # 글 칸은 남겨 두어 포커스를 잃지 않는다
    $names=@{}; foreach ($role in (Get-WtTicketRoles $Editor.Data)) { $names[$role.key]=$role.name }
    foreach ($person in $Editor.People) {
        $chip=New-WtFilterChip "$($names[$person.Role]): $($person.Name)" -Open
        $chip.Root.Margin='0,0,4,4'
        $chip.Open.ToolTip='역할 바꾸기'; $chip.Remove.ToolTip='빼기'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($person.Name) 빼기")
        $person.Chip=$chip.Root
        $chip.Open.Tag=$chip.Remove.Tag=@{Editor=$Editor; Person=$person}
        $chip.Open.Add_Click({ param($s,$e) Open-WtTicketTokenRole $s.Tag.Editor $s.Tag.Person })
        $chip.Remove.Add_Click({ param($s,$e) $x=$s.Tag; [void]$x.Editor.People.Remove($x.Person); Show-WtTicketEditorError $x.Editor ''; Update-WtTicketTokens $x.Editor; [void]$x.Editor.PersonBox.Focus() })
        $chips.Insert($chips.Count-1,$chip.Root)
    }
}
function Get-WtTicketTokenTaken($Editor,$Person) {
    ,@(foreach ($other in $Editor.People) {
        if (![object]::ReferenceEquals($other,$Person) -and $other.Contact -ceq $Person.Contact -and ($Person.Contact -or $other.Name -ieq $Person.Name)) { $other.Role }
    })
}
function Add-WtTicketToken($Editor,$Pick) {
    $person=@{Contact=[string]$Pick.Contact.id; Name=($Pick.Contact ? $Pick.Contact.name : $Pick.Name); Role=''; Chip=$null}
    $taken=Get-WtTicketTokenTaken $Editor $person
    $role=Get-WtPersonRole $Editor.Data $Pick.Contact $taken
    if ($role.Key -cin $taken) { Show-WtTicketEditorError $Editor '같은 역할에 같은 연락처가 있습니다.' $Editor.PersonBox; return }
    Show-WtTicketEditorError $Editor ''
    $person.Role=$role.Key; $Editor.People.Add($person)
    $Editor.PersonBox.Clear()
    Update-WtTicketTokens $Editor
    if ($role.Ask) { Open-WtTicketTokenRole $Editor $person }
}
function Open-WtTicketTokenRole($Editor,$Person) {
    $Editor.Tokens.UpdateLayout()
    [void](Open-WtRolePicker $Editor.RoleFly $Editor.Data $Person.Chip $Person.Role (Get-WtTicketTokenTaken $Editor $Person) {
        param($key,$x)
        Show-WtTicketEditorError $x.Editor ''
        $x.Person.Role=$key
        Update-WtTicketTokens $x.Editor
    } @{Editor=$Editor; Person=$Person} $Editor.PersonBox)
}

# ---- 자유 컬럼: 하위는 상위를 고르기 전에 고를 수 없고, 상위를 바꾸면 비운다
function Get-WtTicketEditorParent($Editor,$Column) { if ($Column.parent) { $Editor.Columns | Where-Object key -CEQ $Column.parent | Select-Object -First 1 } }
function Update-WtTicketEditorColumn($Editor,$Column,[string]$Value) {
    $combo=$Editor.Free[$Column.key]
    $parent=Get-WtTicketEditorParent $Editor $Column
    $top=$parent ? [string]$Editor.Free[$parent.key].SelectedValue : ''
    if ($parent -and !$top -and !$Value) {
        Set-WtTicketComboItems $combo "$($parent.name) 먼저 고르기" @()
        $combo.IsEnabled=$false
        return
    }
    $choices=@($parent ? (Get-WtTicketClasses $Editor.Data $Column.key -Parent $top | Where-Object { $top }) : (Get-WtTicketClasses $Editor.Data $Column.key))
    if ($Value -and $Value -cnotin $choices.id) { $choices+=@(Get-WtTicketClasses $Editor.Data $Column.key -All | Where-Object id -CEQ $Value) }
    Set-WtTicketComboItems $combo '없음' $choices $Value
    $combo.IsEnabled=$true
}
function Update-WtTicketEditorChildren($Editor,[string]$Key) {
    $Editor.Applying=$true
    try { foreach ($column in $Editor.Columns) { if ($column.parent -ceq $Key) { Update-WtTicketEditorColumn $Editor $column '' } } } finally { $Editor.Applying=$false }
}

# ---- 템플릿: 앞 템플릿이 채운 것만 바꾸고, 직접 쓰거나 고른 것은 그대로 둔다
function Test-WtTicketEditorOwn($Editor,[string]$Key) {
    $value=[string]$Editor.Free[$Key].SelectedValue
    if ($value -and $value -cne [string]$Editor.Filled[$Key]) { return $true }
    foreach ($column in $Editor.Columns) { if ($column.parent -ceq $Key -and (Test-WtTicketEditorOwn $Editor $column.key)) { return $true } }
    $false
}
function Use-WtTicketEditorTemplate($Editor) {
    $template=$Editor.Templates[[string]$Editor.Fields.Template.SelectedValue]
    [void](Close-WtLine $Editor.LineEditor)
    $own=@($Editor.Columns | Where-Object { Test-WtTicketEditorOwn $Editor $_.key } | ForEach-Object key)
    $filled=@{Title=[string]$template.name}
    $Editor.Applying=$true
    try {
        foreach ($column in @($Editor.Columns | Sort-Object -Stable { [bool]$_.parent })) {
            $value=$column.key -cin $own ? [string]$Editor.Free[$column.key].SelectedValue : [string]$template.($column.key)
            if ($value -and $column.key -cnotin $own) {
                $parent=Get-WtTicketEditorParent $Editor $column
                $item=Get-WtTicketClasses $Editor.Data $column.key | Where-Object id -CEQ $value
                if (!$item -or ($parent -and $item.parent -cne [string]$Editor.Free[$parent.key].SelectedValue)) { $value='' }
            }
            Update-WtTicketEditorColumn $Editor $column $value
            if ($column.key -cnotin $own) { $filled[$column.key]=$value }
        }
    } finally { $Editor.Applying=$false }
    $title=$Editor.Fields.Title
    if (!$title.Text.Trim() -or $title.Text -ceq [string]$Editor.Filled.Title) { $title.Text=$filled.Title }
    $kept=@($Editor.Lines | Where-Object { !$_.Template -or $_.Own })
    $Editor.Lines.Clear()
    if ($template) { foreach ($line in (Get-WtTicketTemplateChecks $template)) { $Editor.Lines.Add((New-WtTicketEditorLine $line -Template)) } }
    foreach ($line in $kept) { $Editor.Lines.Add($line) }
    $Editor.Filled=$filled
    Update-WtLineEditor $Editor.LineEditor
}
function Import-WtTicketEditorChecks($Editor) {
    $picked=Select-WtTicketChecklistFromSource
    if ($null -eq $picked) { return }
    if ($picked.Error) { Show-WtTicketEditorError $Editor $picked.Error; return }
    Show-WtTicketEditorError $Editor ''
    [void](Close-WtLine $Editor.LineEditor)
    foreach ($text in $picked.Lines) { $line=New-WtTicketEditorLine @{text=$text}; $line.Own=$true; $Editor.Lines.Add($line) }
    Update-WtLineEditor $Editor.LineEditor
}

# ---- 저장
function Show-WtTicketEditorError($Editor,[string]$Reason,$Control) {
    foreach ($box in $Editor.Fields.Values) { Set-WtInputError $box '' }
    if ($Reason) {
        $cell=$Control
        while ($cell -and ![object]::ReferenceEquals($cell.Parent,$Editor.Grid)) { $cell=$cell.Parent }
        $Editor.ErrorText.Parent.Children.Remove($Editor.ErrorText)
        if ($cell) { [void]$cell.Children.Add($Editor.ErrorText) } else { $Editor.ErrorHome.Children.Insert($Editor.ErrorAt,$Editor.ErrorText) }
    }
    $Editor.ErrorText.Text=$Reason
    $Editor.ErrorText.Visibility=$Reason ? 'Visible' : 'Collapsed'
    if ($Editor.PersonFrame) { $Editor.PersonFrame.Tag=$null }
    if ($Control -and [object]::ReferenceEquals($Control,$Editor.PersonBox)) { $Editor.PersonFrame.Tag='error'; [void]$Control.Focus(); return }
    if ($Control) { Set-WtInputError $Control $Reason; [void](Set-WtInputFocus $Control) }
}
function Get-WtTicketEditorState($Editor) {
    $lines=@(foreach ($line in $Editor.Lines) {
        if ([object]::ReferenceEquals($Editor.LineEditor.Editing,$line)) { "$($Editor.LineEditor.Box.Text.Trim())`t$($Editor.LineEditor.NoteBox.Text.TrimEnd())" } else { "$($line.Text)`t$($line.Note)" }
    }) + $Editor.LineEditor.Add.Text.Trim()
    $people=@(foreach ($person in $Editor.People) { "$($person.Role)`t$($person.Contact)`t$($person.Name)" })+[string]$Editor.PersonBox.Text
    ConvertTo-Json -Compress @(@($Editor.Fields.Values)+@($Editor.Free.Values) | ForEach-Object { $_ -is [Windows.Controls.TextBox] ? $_.Text.Trim() : [string]$_.SelectedValue }; $lines; $people)
}
function Test-WtTicketEditorChanged($Editor) { $Editor.Initial -cne (& $Editor.State $Editor) }
function Save-WtTicketEditor($Editor) {
    $fields=$Editor.Fields; $isTemplate=$Editor.Mode -eq 'template'
    if (!(Complete-WtLineEditor $Editor.LineEditor)) { return $false }
    $title=$fields.Title.Text.Trim()
    if (!$title) { Show-WtTicketEditorError $Editor ($isTemplate ? '이름을 입력하세요.' : '제목을 입력하세요.') $fields.Title; return $false }
    $values=@{}
    foreach ($key in $Editor.Free.Keys) { $values[$key]=[string]$Editor.Free[$key].SelectedValue }
    $checks=@($Editor.Lines | ForEach-Object { @{text=$_.Text; at=$_.At; note=$_.Note} })
    if ($isTemplate) {
        $result=Set-WtTicketTemplate $Editor.Data $title $checks -Id ([string]$Editor.Item.id) -Fields $values -Reply ([string]$fields.Reply.SelectedValue)
    } else {
        $due=ConvertTo-WtTicketFormDate $fields.Due.Text
        if ($fields.Due.Text.Trim() -and !$due) { Show-WtTicketEditorError $Editor "마감일은 $([datetime]::Today.ToString('yyyy-MM-dd'))처럼 입력하세요." $fields.Due; return $false }
        if ($Editor.PersonBox.Text) { Show-WtTicketEditorError $Editor '사람을 목록에서 고르거나 지우세요.' $Editor.PersonBox; return $false }
        $values.title=$title; $values.due=$due ? $due.ToString('yyyy-MM-dd') : ''
        $result=if ($Editor.Mode -eq 'new') {
            New-WtTicket $Editor.Data $values ([string]$fields.Template.SelectedValue) -Checks $checks -People @(foreach ($person in $Editor.People) { @{role=$person.Role; contact=$person.Contact; name=$person.Name} })
        } else { Set-WtTicketFields $Editor.Data $Editor.Item.id $values -Checks $checks }
    }
    if (!$result.Success) {
        $where=switch -Regex ($result.Reason) { '연락처' { $Editor.PersonBox; break } '이름|제목' { $fields.Title } }
        Show-WtTicketEditorError $Editor $result.Reason $where
        return $false
    }
    $value=$result.Value
    Complete-WtTicketEditor $Editor { if ($Editor.OnSaved) { & $Editor.OnSaved $value } }.GetNewClosure()
    $true
}
function Complete-WtTicketEditor($Editor,[scriptblock]$After) {
    $Editor.Done=$true
    if ($Editor.Window.IsVisible) { $Editor.After=$After; $Editor.Window.Close() } else { & $After }
}

# ---- 띄우기 · 끝내기 전 확인
function Show-WtTicketEditor($Editor) {
    $script:editor=$Editor
    try { Show-WtModal $Editor.Window } finally { $script:editor=$null }
    if ($Editor.After) { & $Editor.After }
}
function Test-WtTicketEditorDirty { [bool]($script:editor -and !$script:editor.Done -and (Test-WtTicketEditorChanged $script:editor)) }
function Close-WtTicketEditor {
    $editor=$script:editor
    if (!$editor) { return $true }
    if (Test-WtTicketEditorChanged $editor) {
        switch (Read-WtSaveChoice "$($editor.What) 편집 창에 저장하지 않은 내용이 있습니다.") {
            save { return (& $editor.Commit $editor) }
            discard { }
            default { return $false }
        }
    }
    $editor.Done=$true
    if ($editor.Window.IsVisible) { $editor.Window.Close() }
    $true
}
Export-ModuleMember -Function New-WtTicketCombo, Set-WtTicketComboItems, ConvertTo-WtTicketFormDate, New-WtTicketEditor, Save-WtTicketEditor, Show-WtTicketEditor,
    Test-WtTicketEditorDirty, Close-WtTicketEditor, Open-WtTicketEditorCalendar,
    New-WtTicketEditorFrame, Complete-WtTicketEditorFrame, Add-WtTicketEditField, Show-WtTicketEditorError, Complete-WtTicketEditor
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketEdit.psm1 끝 ----

# ---- addons\tickets\TicketPage.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketPage' -ScriptBlock {
# 티켓 한 건의 페이지: 왼쪽은 기록과 입력 상자, 오른쪽 320은 정보 · 사람 · 체크 · 관련 티켓이다.
# 틀은 한 번만 만들고 티켓을 옮길 때 내용만 바꾼다. 구역마다 「제목 … 동작」 한 줄이고 머리에는 응답 폼 아이콘 하나만 둔다.
$ErrorActionPreference = 'Stop'
$script:activeDetail=$null

# ---- 다른 탭의 체크리스트 출처 조회 · 선택. 코어 등록 목록(Get-WtRelatedSource)만 경유한다.
function Get-WtTicketImportLabel([object[]]$Sources) {
    if ($Sources.Count -eq 1 -and $Sources[0].Name) { "$($Sources[0].Name)에서 가져오기" } else { '체크리스트 가져오기' }
}
function Select-WtTicketChecklistFromSource {
    $sources = @(Get-WtRelatedSource)
    if (!$sources.Count) { return $null }
    $src = $sources[0]
    if ($sources.Count -gt 1) {
        $rows = @($sources | ForEach-Object { @{ Title = $_.Name; Sub = "$($_.Name) 체크리스트"; Value = $_ } })
        $src = Read-WtListChoice '체크리스트 출처 고르기' $rows '선택' '출처 목록'
        if (!$src) { return $null }
    }
    $options=@{ ChecklistOnly=$true; AcceptLabel='가져오기' }
    $pickedKey = [string](@(& $src.Pick @() $options) | Select-Object -Last 1)
    if (!$pickedKey) { return $null }
    $hit=$options.Hit
    if (!$hit -or [string]$hit.Key -cne $pickedKey) {
        $found = @(& $src.Find ([string[]]@($pickedKey)))
        $hit = @($found | Where-Object { $_ -and [string]$_.Key -ceq $pickedKey })[0]
        if (!$hit -and $found.Count) { $hit = $found[0] }
    }
    if (!$hit -or $hit.Missing) { return @{ Error = '고른 항목을 찾을 수 없습니다.'; Lines = @() } }
    $lines = if ($hit.PSObject.Properties['Checklist']) {
        @($hit.Checklist | ForEach-Object { ([string]$_).Trim() } | Where-Object { $_ })
    } else { @() }
    if (!$lines.Count) { return @{ Error = '가져올 체크리스트 항목이 없습니다.'; Lines = @() } }
    @{ Error = ''; Lines = [string[]]$lines }
}

# ---- 틀
function Add-WtTicketBackButton($Slot) {
    $back=New-WtButton '' Icon 0xE76B '뒤로 (Esc)'
    [Windows.Automation.AutomationProperties]::SetName($back,'뒤로')
    $back.Add_Click({ if (Save-WtTicketReplyPending) { Move-WtTicketBack } })
    [void]$Slot.Children.Add($back)
    $back
}
function New-WtTicketNumberText {
    $number=New-WtText '' 'T.CaptionMuted'
    [Windows.Documents.Typography]::SetNumeralAlignment($number,'Tabular')
    $number.VerticalAlignment='Center'
    $number.Margin='8,2,0,0'
    $number
}
function New-WtTicketDetailFrame([object[]]$Sources) {
    $xaml=@'
<DockPanel {NS} AllowDrop="True" Background="Transparent">
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DockPanel>
  <Grid x:Name="Body">
    <Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <Grid>
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
      <Grid x:Name="RecordHead" Margin="52,4,24,0"/>
      <ListBox x:Name="Records" Grid.Row="1" Style="{DynamicResource Ticket.Records}" AutomationProperties.Name="기록"/>
      <TextBlock x:Name="NoRecords" Grid.Row="1" Text="기록이 없습니다." Style="{DynamicResource T.CaptionMuted}" Margin="52,12,24,0" VerticalAlignment="Top" Visibility="Collapsed"/>
      <Border x:Name="Notice" Grid.Row="1" Style="{DynamicResource Ticket.RecordNotice}" Visibility="Collapsed">
        <StackPanel Orientation="Horizontal"><TextBlock x:Name="NoticeText" Style="{DynamicResource Plan.NoticeText}" AutomationProperties.LiveSetting="Polite"/><Button x:Name="Undo" Content="실행 취소" Style="{DynamicResource Plan.NoticeUndo}"/></StackPanel>
      </Border>
      <Border x:Name="Composer" Grid.Row="2" Style="{DynamicResource Ticket.Composer}" Margin="52,0,24,16">
        <StackPanel>
          <WrapPanel x:Name="Chips" Margin="1,5,0,0"/>
          <DockPanel>
            <Button x:Name="Attach" DockPanel.Dock="Right" VerticalAlignment="Center" Style="{DynamicResource Btn.Icon}" AutomationProperties.Name="파일 붙이기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE723;"/></Button>
            <Grid VerticalAlignment="Center"><TextBox x:Name="Input" Style="{DynamicResource Input.Bare}" MaxLength="2000" AutomationProperties.Name="기록 추가"/>
              <TextBlock x:Name="Hint" Text="기록 추가" Style="{DynamicResource Line.AddHint}" Margin="2,0"/></Grid>
          </DockPanel>
        </StackPanel>
      </Border>
    </Grid>
    <Border Grid.Column="1" Style="{DynamicResource Ticket.Side}">
      <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
        <StackPanel Margin="24,4,16,16">
          <Grid x:Name="InfoHead"/><StackPanel x:Name="Info"/>
          <Grid x:Name="PeopleHead" Margin="0,20,0,0"/><StackPanel x:Name="People" Margin="-8,0,-8,0"/><StackPanel x:Name="PersonSlot" Visibility="Collapsed"><TextBox x:Name="PersonBox" Style="{DynamicResource Ticket.PersonAdd}" AutomationProperties.Name="사람 이름" ToolTipService.IsEnabled="False"/><TextBlock x:Name="PersonError" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/></StackPanel>
          <Grid x:Name="CheckHead" Margin="0,20,0,0"/><StackPanel x:Name="Checks" Margin="-8,0,0,0"/>
          <Grid x:Name="RelatedHead" Margin="0,20,0,0"/><StackPanel x:Name="Related" Margin="-8,0,-8,0"/>
        </StackPanel>
      </ScrollViewer>
    </Border>
  </Grid>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Root=$root
    $p.Attach.ToolTip="파일 붙이기`nCtrl+V와 끌어 놓기로 메일 · 그림 · 파일이 붙습니다."
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Number=New-WtTicketNumberText
    [void]$p.BackSlot.Children.Add($p.Number)
    $p.Reply=Add-WtTicketIcon $p.Actions 0xE715 '응답 폼' '응답 폼 (R)' { param($page) Open-WtTicketReplyPage $page.Data $page.Id } $p

    $head=New-WtSectionHead '기록'; [void]$p.RecordHead.Children.Add($head.Root)
    $p.Folder=Add-WtSectionAction $head '첨부 폴더 열기' { param($page) Open-WtTicketFolder $page } $p
    $head=New-WtSectionHead '정보'; [void]$p.InfoHead.Children.Add($head.Root)
    $p.Edit=Add-WtSectionAction $head '편집' { Show-WtTicketEdit } $p '티켓 편집 (E)'
    $head=New-WtSectionHead '사람'; [void]$p.PeopleHead.Children.Add($head.Root)
    $p.PersonAdd=Add-WtSectionAction $head '추가' { param($page) Open-WtTicketPersonAdd $page } $p '사람 추가 (P)'
    $head=New-WtSectionHead '체크'; [void]$p.CheckHead.Children.Add($head.Root); $p.CheckCount=$head.Note
    $p.CheckReset=Add-WtSectionAction $head '모두 해제' { param($page) Invoke-WtTicketResetChecks $page } $p -Muted
    [Windows.Automation.AutomationProperties]::SetAutomationId($p.CheckReset,'Ticket-CheckReset')
    if ($Sources.Count) {
        $p.CheckImport=Add-WtSectionAction $head (Get-WtTicketImportLabel $Sources) { param($page) Invoke-WtTicketImportChecks $page } $p '원본을 유지한 채 체크 항목 사본을 추가합니다.'
        [Windows.Automation.AutomationProperties]::SetAutomationId($p.CheckImport,'Ticket-CheckImport')
    }
    $head=New-WtSectionHead '관련 티켓'; [void]$p.RelatedHead.Children.Add($head.Root)
    $p.Relate=Add-WtSectionAction $head '추가' { param($page) Show-WtTicketRelationDialog $page } $p '관련 티켓 추가 (L)'

    $p.RecordMenu=New-WtTicketRecordMenu $p
    $p.Records.Tag=$p
    $style=[Windows.Style]::new([Windows.Controls.ListBoxItem],(Get-WtStyleDictionary Table)['Ticket.Record'])
    $style.Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::LoadedEvent,[Windows.RoutedEventHandler]{
        param($s,$e) if (!$s.Tag -and $s.HasContent) { Initialize-WtTicketRecordRow $s }
    }))
    $p.Records.ItemContainerStyle=$style
    New-WtTicketTimeFly $p
    New-WtTicketFileFly $p
    New-WtTicketPeopleParts $p
    Initialize-WtTicketInput $p
    $p
}

function Reset-WtTicketDetail($Page) {
    $Page.Timer.Stop()
    if ($Page.OpenMenu) { $Page.OpenMenu.IsOpen=$false }
    $Page.RecordMenu.PlacementTarget=$null
    $Page.Notice.Visibility='Collapsed'
    $Page.NoticeText.Text=''
    $Page.Undo.Tag=$null
    $Page.Undo.Visibility='Collapsed'
    if ($Page.Editor) { Close-WtTicketRecordEditor $Page.Editor.Tag -Leaving }
    Close-WtTicketPersonAdd $Page
    $Page.Records.SelectedIndex=-1
    $Page.Records.ItemsSource=$null
    $scroll=Get-WtVisualChild $Page.Records ([Windows.Controls.ScrollViewer])
    if ($scroll) { $scroll.ScrollToTop() }
    $Page.Composing=$false
    if ([Windows.Controls.Validation]::GetHasError($Page.Input)) { Set-WtInputError $Page.Input '' }
    $Page.Input.IsUndoEnabled=$false
    try {
        $Page.Draft=$Page.Drafts[$Page.Id] ?? @{Text=''; Chips=[Collections.Generic.List[object]]::new()}
        $Page.Input.Text=$Page.Draft.Text
        $Page.Input.Select(0,0)
        $Page.Hint.Visibility=$Page.Input.Text ? 'Collapsed' : 'Visible'
    } finally { $Page.Input.IsUndoEnabled=$true }
    Update-WtTicketDraftChips $Page
}
function Open-WtTicketDetailView($Data,[string]$Id,$Drafts) {
    $detail=Open-WtTicketDetail $Data $Id
    $sources=@(Get-WtRelatedSource)
    $signature=$sources.Name -join '|'
    $p=$script:activeDetail
    if (!$p -or $p.SourceSignature -cne $signature -or ![object]::ReferenceEquals($p.Data,$Data)) {
        if ($p) { $p.Timer.Stop() }
        $p=New-WtTicketDetailFrame $sources
        $p.SourceSignature=$signature
        $script:activeDetail=$p
    }
    $p.Id=$Id; $p.Data=$p.Finder.Data=$Data; $p.Drafts=$Drafts; $p.Detail=$detail
    Reset-WtTicketDetail $p
    $p.Number.Text=$Id
    if ($p.Failure) { $p.Root.Children.Remove($p.Failure); $p.Failure=$null; $p.Body.Visibility='Visible' }
    $p.Root.AllowDrop=$p.Reply.IsEnabled=$detail.State -ne 'error'
    $p.Title.Text=$p.Title.ToolTip=$Data.Rows[$Id].title
    if ($detail.State -eq 'error') {
        $retry=New-WtButton '다시 시도'
        $retry.Tag=$p
        $retry.Add_Click({ param($s,$e) Show-WtTicketDetail $s.Tag.Id })
        $p.Failure=(New-WtEmptyState $detail.Error @($retry)).Root
        $p.Body.Visibility='Collapsed'
        [void]$p.Root.Children.Add($p.Failure)
        $p.Draft=$null
        return $p
    }
    Update-WtTicketDetailView $p
    $p
}
function Update-WtTicketDetailView($Page) {
    $Page.Detail=$Page.Data.Detail ?? $Page.Detail
    $Page.Title.Text=$Page.Title.ToolTip=$Page.Data.Rows[$Page.Id].title
    Update-WtTicketInfo $Page
    Update-WtTicketPeopleView $Page
    Update-WtTicketChecksView $Page
    Update-WtTicketRelationsView $Page
    Update-WtTicketRecordsView $Page
}
function Open-WtTicketFolder($Page) { Open-WtPath (Get-WtDataFolder "tickets/$($Page.Id)" -Create) }

# ---- 정보: 첫 줄은 상태(글자 셋, 지금 것만 칠함). 아래는 값이 있는 것만
function New-WtTicketInfoRow($Page,[string]$Name,$Control) {
    $row=[Windows.Controls.DockPanel]::new(); Set-WtStyle $row 'Ticket.InfoRow'
    [void]$row.Children.Add((New-WtText $Name 'Ticket.InfoLabel'))
    $Control.VerticalAlignment='Center'
    [void]$row.Children.Add($Control)
    [void]$Page.Info.Children.Add($row)
}
function Update-WtTicketInfo($Page) {
    $row=$Page.Data.Rows[$Page.Id]
    $Page.Info.Children.Clear()
    $line=New-WtStack Horizontal; $line.Margin='-6,0,0,0'
    $Page.Status=[ordered]@{}
    foreach ($key in 'open','hold','done') {
        $button=[Windows.Controls.RadioButton]::new(); Set-WtStyle $button 'Ticket.Status'
        $button.GroupName='WtTicketStatus'
        $button.Content=Get-WtTicketStatus $key
        $button.IsChecked=$row.status -ceq $key
        $button.Tag=@{Page=$Page; Status=$key}
        $button.Add_Click({ param($s,$e) Set-WtTicketStatusFrom $s.Tag.Page $s.Tag.Status })
        [void]$line.Children.Add($button); $Page.Status[$key]=$button
    }
    New-WtTicketInfoRow $Page '상태' $line
    $today=[datetime]::Today
    foreach ($group in (Get-WtTicketColumns $Page.Data)) {
        $value=Get-WtTicketClassName $Page.Data $group.key $row.($group.key)
        if ($value) { New-WtTicketInfoRow $Page $group.name (New-WtText $value) }
    }
    if ($row.due) {
        $text=New-WtText (Format-WtTicketDate $row.due $today)
        $brush=Get-WtColorBrush $Page.Data.Preferences.Due[(Get-WtTicketDueStage $row $today $Page.Data.Preferences.Due.days)]
        if ($brush -and $row.status -cne 'done') {
            $text.VerticalAlignment='Center'
            $tint=[Windows.Controls.Border]::new(); Set-WtStyle $tint 'Tint.Due'; $tint.Background=$brush; $tint.Child=$text
            $tint.ToolTip=Get-WtTicketDueTip $row $today
            New-WtTicketInfoRow $Page '마감일' $tint
        } else { New-WtTicketInfoRow $Page '마감일' $text }
    }
    New-WtTicketInfoRow $Page '생성일' (New-WtText "$(Format-WtTicketDate $row.created $today) $((ConvertFrom-WtStamp $row.created).ToString('HH:mm'))")
    if ($row.done) { New-WtTicketInfoRow $Page '완료일' (New-WtText "$(Format-WtTicketDate $row.done $today) $((ConvertFrom-WtStamp $row.done).ToString('HH:mm'))") }
}
function Set-WtTicketStatusFrom($Page,[string]$Status) {
    $now=$Page.Data.Rows[$Page.Id].status
    if ($Status -ceq $now) { return }
    $left=$Status -eq 'done' ? (Get-WtTicketUnchecked $Page.Detail) : 0
    $result=if ($left -and !(Show-WtConfirm "체크하지 않은 줄이 ${left}개 있습니다. 완료할까요?" '' '완료')) { $null } else { Set-WtTicketStatus $Page.Data $Page.Id $Status }
    if ($result.Success) { $Page.Detail=$Page.Data.Detail; Set-WtTicketViewChanged -DeferBadge }
    elseif ($result) { Show-WtRecordNotice $Page $result.Reason }
    Update-WtTicketInfo $Page   # 취소했거나 실패했으면 누른 표시도 지금 상태로 돌린다
    [void]$Page.Status[$Page.Data.Rows[$Page.Id].status].Focus()
}

# ---- 사람: 정보와 같은 두 열(역할 · 이름). 같은 역할이 이어지면 역할은 첫 줄에만 쓴다
function New-WtTicketPeopleParts($Page) {
    $Page.CardFly=New-WtContactCard $Page.Body
    $Page.RoleFly=New-WtRolePicker $Page.Body
    $Page.Finder=New-WtPersonFinder $Page.PersonSlot $Page.PersonBox $Page.Data $Page.PersonBox { param($pick,$p) Add-WtTicketPersonFrom $p $pick } $Page
    $Page.PersonBox.Add_TextChanged({ param($s,$e) if ($s.Tag.Value.PersonError.Text) { Show-WtTicketPersonError $s.Tag.Value '' } })
    $Page.PersonBox.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Escape') { $e.Handled=$true; Close-WtTicketPersonAdd $s.Tag.Value; [void]$s.Tag.Value.PersonAdd.Focus() } })
    $Page.PersonBox.Add_LostKeyboardFocus({ param($s,$e)
        if ($e.NewFocus -and $e.NewFocus -isnot [Windows.Controls.Primitives.MenuBase] -and $e.NewFocus -isnot [Windows.Controls.MenuItem]) { Close-WtTicketPersonAdd $s.Tag.Value }
    })
}
function Update-WtTicketPeopleView($Page,[int]$Focus=-1) {
    $Page.People.Children.Clear()
    $Page.PersonRows=[Collections.Generic.List[object]]::new()
    $last=''; $target=$null
    foreach ($person in (Get-WtTicketPeople $Page.Data $Page.Data.Rows[$Page.Id])) {
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Ticket.Person'
        $row=@{Page=$Page; Person=$person; Line=$line; Role=$null; Name=$null; Remove=$null}
        $dock=[Windows.Controls.DockPanel]::new(); $dock.Tag=$row; $line.Child=$dock
        $line.Add_MouseLeftButtonUp({ param($s,$e) $e.Handled=$true; Open-WtTicketPersonCard $s.Child.Tag })   # 역할과 이름 사이의 빈 곳
        $remove=New-WtButton '' Icon 0xE711 '사람 빼기'; $remove.Content.FontSize=10; Set-WtStyle $remove 'Row.Remove'; $remove.Margin='4,0,4,0'
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($person.Name) 빼기")
        $remove.Add_Click({ param($s,$e) Remove-WtTicketPersonFrom $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $slot=[Windows.Controls.Grid]::new(); Set-WtStyle $slot 'Ticket.RoleSlot'
        $role=[Windows.Controls.Button]::new(); Set-WtStyle $role ($person.Role -ceq $last ? 'Ticket.Role.Same' : 'Ticket.Role')
        $role.Content=New-WtText $person.RoleName 'Ticket.RoleText'
        $role.ToolTip=$person.RoleName.Length -gt 6 ? "$($person.RoleName)`n역할 바꾸기" : '역할 바꾸기'
        [Windows.Automation.AutomationProperties]::SetName($role,"$($person.Name)의 역할 $($person.RoleName), 바꾸기")
        $role.Add_Click({ param($s,$e) Open-WtTicketPersonRole $s.Tag })
        [void]$slot.Children.Add($role); [void]$dock.Children.Add($slot)
        $name=[Windows.Controls.Button]::new(); Set-WtStyle $name 'Ticket.PersonName'
        $name.Content=New-WtText $person.Name 'Ticket.CheckText'; $name.ToolTip=$person.Name.Length -gt 10 ? $person.Name : $null
        [Windows.Automation.AutomationProperties]::SetName($name,"$($person.RoleName) $($person.Name)")
        $name.Add_Click({ param($s,$e) Open-WtTicketPersonCard $s.Tag })
        [void]$dock.Children.Add($name)
        $row.Role=$role; $row.Name=$name; $row.Remove=$remove
        $role.Tag=$name.Tag=$remove.Tag=$row
        [Windows.Input.KeyboardNavigation]::SetTabNavigation($dock,'Local'); $role.TabIndex=0; $name.TabIndex=1; $remove.TabIndex=2
        $last=$person.Role
        $Page.PersonRows.Add($row); [void]$Page.People.Children.Add($line)
        if ($person.Index -eq $Focus) { $target=$row }
    }
    if ($target) { $Page.People.UpdateLayout(); [void]$target.Name.Focus() }
}
function Invoke-WtTicketPersonChange($Page,[hashtable]$Arguments) {
    $result=Set-WtTicketPerson $Page.Data $Page.Id @Arguments
    if (!$result.Success) {
        if ($Arguments.Action -eq 'add') { Show-WtTicketPersonError $Page $result.Reason } else { Show-WtRecordNotice $Page $result.Reason }
        return $false
    }
    $Page.Detail=$Page.Data.Detail
    $focus=switch ($Arguments.Action) { remove { -1 } link { $Arguments.Index } default { $result.Value.people.Count-1 } }
    Update-WtTicketPeopleView $Page $focus
    Set-WtTicketViewChanged -DeferBadge
    $true
}
function Open-WtTicketPersonAdd($Page) {
    $Page.PersonBox.Clear()
    $Page.PersonSlot.Visibility='Visible'
    $Page.PersonSlot.UpdateLayout(); $Page.PersonSlot.BringIntoView()
    [void]$Page.PersonBox.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]{ [void]$script:activeDetail.PersonBox.Focus() })
}
function Show-WtTicketPersonError($Page,[string]$Reason) {
    $Page.PersonError.Text=$Reason
    $Page.PersonError.Visibility=$Reason ? 'Visible' : 'Collapsed'
    Set-WtInputError $Page.PersonBox $Reason
    if ($Reason) { $Page.PersonSlot.UpdateLayout(); $Page.PersonSlot.BringIntoView() }
}
function Close-WtTicketPersonAdd($Page) {
    if ($Page.PersonSlot.Visibility -ne 'Visible') { return }
    $Page.PersonBox.Clear()
    $Page.PersonSlot.Visibility='Collapsed'
}
function Add-WtTicketPersonFrom($Page,$Pick) {
    $id=$Pick.Contact.id
    $taken=@(if ($id) { foreach ($row in $Page.PersonRows) { if ($row.Person.Contact -ceq $id) { $row.Person.Role } } })
    $role=Get-WtPersonRole $Page.Data $Pick.Contact $taken
    $arguments=@{Action='add'; Role=$role.Key}
    if ($id) { $arguments.Contact=$id } else { $arguments.Name=$Pick.Name }
    if (!(Invoke-WtTicketPersonChange $Page $arguments)) { return }
    Close-WtTicketPersonAdd $Page
    if ($role.Ask) { Open-WtTicketPersonRole @($Page.PersonRows | Sort-Object { $_.Person.Index })[-1] }
}
function Open-WtTicketPersonRole($Row) {
    $p=$Row.Page; $p.People.UpdateLayout()
    $taken=@(foreach ($other in $p.PersonRows) { if ($Row.Person.Contact -and $other.Person.Index -ne $Row.Person.Index -and $other.Person.Contact -ceq $Row.Person.Contact) { $other.Person.Role } })
    if (Open-WtRolePicker $p.RoleFly $p.Data $Row.Line $Row.Person.Role $taken { param($key,$row)
        if ($key -cne $row.Person.Role) { [void](Invoke-WtTicketPersonChange $row.Page @{Action='role'; Index=$row.Person.Index; Role=$key}) }
    } $Row $Row.Name) { $Row.Line.Tag='role' }
}
function Open-WtTicketPersonCard($Row) {
    $p=$Row.Page; $p.People.UpdateLayout()
    $contact=$Row.Person.Contact ? $p.Data.Contacts[$Row.Person.Contact] : $null
    if (Open-WtContactCard $p.CardFly $p.Data $contact $Row.Line @{
        Tickets={ param($row) Show-WtTicketsOfContact $row.Person.Contact }
        Edit={ param($row) Show-WtContactEditor $row.Page.Data $row.Page.Data.Contacts[$row.Person.Contact] { param($text,$undo,$value) Show-WtRecordNotice $script:activeDetail $text $undo $value } }
        Link={ param($row)
            if (Invoke-WtTicketPersonChange $row.Page @{Action='link'; Index=$row.Person.Index}) { Show-WtRecordNotice $row.Page "「$($row.Person.Name)」 연락처를 만들었습니다." }
        }
        Failed={ param($why,$row) Show-WtRecordNotice $row.Page $why }
    } $Row $Row.Name) { $Row.Line.Tag='card' }
}
function Remove-WtTicketPersonFrom($Row) {
    $p=$Row.Page; $index=$Row.Person.Index
    $line=Get-WtTicketPersonLine $p.Data $p.Id $index
    if (!(Invoke-WtTicketPersonChange $p @{Action='remove'; Index=$index})) { return }
    [void]$p.PersonAdd.Focus()   # 누른 단추가 줄과 함께 사라져도 포커스가 화면 밖으로 빠지지 않게(이어서 P · E가 먹는다)
    Show-WtRecordNotice $p "$($Row.Person.Name) 님을 뺐습니다." {
        param($old)
        $p=$script:activeDetail
        $result=Restore-WtTicketPerson $p.Data $old.Id $old.Index $old.Line
        if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
        if ($p.Id -ceq $old.Id) { $p.Detail=$p.Data.Detail; Update-WtTicketPeopleView $p }
        Set-WtTicketViewChanged -DeferBadge
    } @{Id=$p.Id; Index=$index; Line=$line}
}

# ---- 체크: 늘 한 줄. 상자를 누르면 완료, 글을 누르면(참고가 있을 때만) 참고 창
function Update-WtTicketChecksView($Page) {
    $Page.Checks.Children.Clear()
    $Page.CheckRows=[Collections.Generic.List[object]]::new()
    for ($i=0; $i -lt $Page.Detail.Checks.Count; $i++) {
        $line=$Page.Detail.Checks[$i]
        if ($line.text -isnot [string]) { continue }
        $row=@{Page=$Page; Index=$i; HasNote=[bool]([string]$line.note).Trim(); Text=$null; Time=$null; Box=$null}
        $dock=[Windows.Controls.DockPanel]::new(); $dock.Height=28
        $box=[Windows.Controls.CheckBox]::new(); Set-WtStyle $box 'Ticket.CheckBox'; $box.Tag=$row
        [Windows.Automation.AutomationProperties]::SetName($box,$line.text)
        $box.Add_Click({ param($s,$e) Set-WtTicketCheckFrom $s.Tag ([bool]$s.IsChecked) })
        [void]$dock.Children.Add($box)
        $time=New-WtText '' 'T.CaptionMuted'; $time.VerticalAlignment='Center'; $time.Margin='8,0,0,0'
        [Windows.Documents.Typography]::SetNumeralAlignment($time,'Tabular')
        [Windows.Controls.DockPanel]::SetDock($time,'Right')
        [void]$dock.Children.Add($time)
        if ($row.HasNote) {
            $text=[Windows.Controls.Button]::new(); $text.Content=$line.text; $text.Tag=$row
            [Windows.Automation.AutomationProperties]::SetName($text,$line.text)
            [Windows.Automation.AutomationProperties]::SetHelpText($text,'참고 보기')
            $text.Add_Click({ param($s,$e) Show-WtTicketNote $s.Tag.Page $s.Tag.Index })
        } else { $text=New-WtText $line.text 'Ticket.CheckText'; $text.ToolTip=$line.text }
        [void]$dock.Children.Add($text)
        $row.Box=$box; $row.Text=$text; $row.Time=$time
        Update-WtTicketCheckRow $row
        $Page.CheckRows.Add($row)
        [void]$Page.Checks.Children.Add($dock)
    }
    Update-WtTicketCheckCount $Page
}
function Update-WtTicketCheckRow($Row) {
    $line=$Row.Page.Detail.Checks[$Row.Index]
    $Row.Box.IsChecked=[bool]$line.at
    $Row.Time.Text=Format-WtTicketDate $line.at -Check
    Set-WtStyle $Row.Text (($Row.HasNote ? 'Ticket.NoteLine' : 'Ticket.CheckText')+($line.at ? '.Done' : ''))
}
function Update-WtTicketCheckCount($Page) {
    $done=@($Page.CheckRows | Where-Object { $_.Box.IsChecked }).Count
    $Page.CheckCount.Text=$Page.CheckRows.Count ? "$done/$($Page.CheckRows.Count)" : ''
    $Page.CheckReset.Visibility=$done ? 'Visible' : 'Collapsed'
}
function Set-WtTicketCheckFrom($Row,[bool]$Checked) {
    $page=$Row.Page
    $result=Set-WtTicketCheck $page.Data $page.Id $Row.Index $Checked
    if ($result.Success) { $page.Detail=$page.Data.Detail; Set-WtTicketViewChanged -DeferBadge }
    else { Show-WtRecordNotice $page $result.Reason }
    Update-WtTicketCheckRow $Row
    Update-WtTicketCheckCount $page
}
function Set-WtTicketCheckList($Page,$Checks,[string]$Message) {
    $before=$Page.Detail.Checks
    $result=Set-WtTicketFields $Page.Data $Page.Id @{} -Checks @($Checks)
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    $Page.Detail=$Page.Data.Detail
    Update-WtTicketChecksView $Page
    Set-WtTicketViewChanged -DeferBadge
    if (!$Message) { return }
    Show-WtRecordNotice $Page $Message { param($old) $p=$script:activeDetail; if ($p.Id -ceq $old.Id) { Set-WtTicketCheckList $p $old.Checks } } @{Id=$Page.Id; Checks=$before}
}
function Invoke-WtTicketResetChecks($Page) {
    Set-WtTicketCheckList $Page @(foreach ($line in $Page.Detail.Checks) { @{text=$line.text; at=$null; note=$line.note} }) '체크를 모두 해제했습니다.'
}
function Invoke-WtTicketImportChecks($Page) {
    $picked=Select-WtTicketChecklistFromSource
    if ($null -eq $picked) { return }
    if ($picked.Error) { Show-WtRecordNotice $Page $picked.Error; return }
    Set-WtTicketCheckList $Page (@($Page.Detail.Checks)+@($picked.Lines | ForEach-Object { @{text=$_; at=$null; note=''} })) "체크 $($picked.Lines.Count)줄을 가져왔습니다."
}

function New-WtTicketNoteDialog([string]$Title,[string]$Note) {
    Import-WtMarkdownCore
    $modal=New-WtCardModal '참고' 640 480
    $body=[Windows.Controls.DockPanel]::new(); Set-WtStyle $body 'Note.Body'
    $heading=New-WtText $Title 'T.Dialog'; $heading.Margin='0,0,8,12'
    [Windows.Controls.DockPanel]::SetDock($heading,'Top'); [void]$body.Children.Add($heading)
    $view=New-WtMarkdownView -Scroll -BaseDir (Get-WtDataRoot)
    [Windows.Automation.AutomationProperties]::SetName($view,'참고')
    Set-WtMarkdownText $view $Note
    [void]$body.Children.Add($view)
    $modal.Body.Child=$body
    $close=New-WtButton '닫기'; $close.IsCancel=$true
    [void]$modal.Buttons.Children.Add($close)
    $modal.View=$view; $modal.Heading=$heading; $modal.CloseText=$close
    $modal.Window.Tag=$view
    $modal.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Focus() })
    $modal
}
function Show-WtTicketNote($Page,[int]$Index) {
    $line=$Page.Detail.Checks[$Index]
    if (!([string]$line.note).Trim()) { return }
    try { [void](New-WtTicketNoteDialog $line.text $line.note).Window.ShowDialog() }
    catch { Show-WtRecordNotice $Page $_.Exception.Message }
}

# ---- 관련 티켓: 번호와 제목. 올리면 오른쪽 끝에 ×
function Update-WtTicketRelationsView($Page) {
    $Page.Related.Children.Clear()
    foreach ($other in (Get-WtTicketRelations $Page.Data $Page.Id)) {
        $row=[Windows.Controls.Border]::new(); Set-WtStyle $row 'Row.Soft'
        $dock=[Windows.Controls.DockPanel]::new(); $row.Child=$dock
        $target=@{Page=$Page; Id=$other.id}
        $remove=New-WtButton '' Icon 0xE711 '관련 빼기'; $remove.Content.FontSize=10; Set-WtStyle $remove 'Row.Remove'; $remove.Margin='4,0,4,0'
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($other.id) 관련 빼기")
        $remove.Tag=$target
        $remove.Add_Click({ param($s,$e) Remove-WtTicketRelationFrom $s.Tag.Page $s.Tag.Id })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $open=[Windows.Controls.Button]::new(); Set-WtStyle $open 'Row.Open'; $open.Tag=$target
        $open.ToolTip="$($other.title) · $(Get-WtTicketStatus $other.status)"
        [Windows.Automation.AutomationProperties]::SetName($open,"$($other.id) $($other.title)")
        $line=[Windows.Controls.DockPanel]::new(); $line.Margin='8,0,0,0'
        $number=New-WtText $other.id 'T.CaptionMuted'; $number.VerticalAlignment='Center'; $number.Margin='0,1,8,0'; [Windows.Documents.Typography]::SetNumeralAlignment($number,'Tabular')
        [void]$line.Children.Add($number)
        [void]$line.Children.Add((New-WtText $other.title ($other.status -ceq 'done' ? 'Ticket.CheckText.Done' : 'Ticket.CheckText')))
        $open.Content=$line
        $open.Add_Click({ param($s,$e) Open-WtTicketPage $s.Tag.Id })
        [void]$dock.Children.Add($open)
        [void]$Page.Related.Children.Add($row)
    }
}
function Remove-WtTicketRelationFrom($Page,[string]$Other) {
    $result=Set-WtTicketRelation $Page.Data $Page.Id $Other -Remove
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    Update-WtTicketRelationsView $Page
    Set-WtTicketViewChanged -DeferBadge
    Show-WtRecordNotice $Page "$Other 관련을 뺐습니다." {
        param($pair)
        $p=$script:activeDetail
        $result=Set-WtTicketRelation $p.Data $pair.Id $pair.Other
        if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
        if ($p.Id -ceq $pair.Id) { Update-WtTicketRelationsView $p }
        Set-WtTicketViewChanged -DeferBadge
    } @{Id=$Page.Id; Other=$Other}
}
function New-WtTicketRelationDialog($Page) {
    $d=New-WtModal '관련 티켓 추가'
    $d.Page=$Page
    $search=New-WtSearchBox '찾기'; $d.Box=$search.Box
    [Windows.Automation.AutomationProperties]::SetName($d.Box,'관련 티켓 찾기')
    [void](Add-WtChild $d.Body $search.Root)
    $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Memo.PickList'; $d.List=$list
    [Windows.Automation.AutomationProperties]::SetName($list,'티켓')
    [void](Add-WtChild $d.Body $list)
    $d.Empty=New-WtText '찾은 것이 없습니다.' 'T.Sub'; $d.Empty.Visibility='Collapsed'; [void](Add-WtChild $d.Body $d.Empty)
    $d.Accept=New-WtButton '추가' Primary; $d.Cancel=New-WtButton '취소'
    $d.Accept.IsDefault=$d.Cancel.IsCancel=$true
    foreach ($element in $d.Box,$list,$d.Accept) { if ($element -ne $d.Box) { $element.Tag=$d } }
    $d.Window.Tag=$d
    $d.Box.Add_TextChanged({ param($s,$e) Update-WtTicketRelationList $script:relationDialog })
    $d.Box.Add_PreviewKeyDown({
        param($s,$e)
        $dialog=$script:relationDialog
        $step=switch ($e.Key) { Down {1} Up {-1} default {0} }
        if (!$step -or !$dialog.List.Items.Count) { return }
        $dialog.List.SelectedIndex=[Math]::Clamp($dialog.List.SelectedIndex+$step,0,$dialog.List.Items.Count-1)
        $dialog.List.ScrollIntoView($dialog.List.SelectedItem)
        $e.Handled=$true
    })
    $accept={ param($s,$e) Complete-WtTicketRelation $s.Tag }
    $d.Accept.Add_Click($accept)
    $list.Add_MouseDoubleClick($accept)
    [void](Add-WtChild $d.Buttons $d.Accept); [void](Add-WtChild $d.Buttons $d.Cancel)
    $d.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Box.Focus() })
    $script:relationDialog=$d
    Update-WtTicketRelationList $d
    $d
}
function Update-WtTicketRelationList($Dialog) {
    $page=$Dialog.Page
    $found=Find-WtTicket $page.Data $Dialog.Box.Text @{} id desc $Dialog.Last
    if ($found.Reason) { return }   # 치는 중인 찾기 식은 앞 목록을 그대로 둔다
    $Dialog.Last=$found
    $skip=@($page.Id)+@($page.Data.Rows[$page.Id].related)
    $rows=[Collections.Generic.List[object]]::new()
    foreach ($item in $found.Items) {
        if ($item.id -cin $skip) { continue }
        $rows.Add([pscustomobject]@{Title=$item.title; Sub="$($item.id) · $(Get-WtTicketStatus $item.status)"; Value=$item.id; Linked=$false; LinkedShown='Collapsed'; Selectable=$true})
        if ($rows.Count -ge 50) { break }
    }
    $Dialog.List.ItemsSource=$rows
    $Dialog.List.SelectedIndex=$rows.Count ? 0 : -1
    $Dialog.List.Visibility=$rows.Count ? 'Visible' : 'Collapsed'
    $Dialog.Empty.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    $Dialog.Accept.IsEnabled=$rows.Count -gt 0
}
function Complete-WtTicketRelation($Dialog) {
    $item=$Dialog.List.SelectedItem
    if (!$item) { return }
    $p=$Dialog.Page
    $result=Set-WtTicketRelation $p.Data $p.Id $item.Value
    if (!$result.Success) { $Dialog.Error.Text=$result.Reason; $Dialog.Error.Visibility='Visible'; return }
    Update-WtTicketRelationsView $p
    Set-WtTicketViewChanged -DeferBadge
    if ($Dialog.Window.IsVisible) { $Dialog.Window.DialogResult=$true }
}
function Show-WtTicketRelationDialog($Page) { [void](New-WtTicketRelationDialog $Page).Window.ShowDialog() }

# ---- 기록: 시각 순. 날짜는 바뀌는 줄에만 쓴다. 화면에 들어온 줄만 만들고 편집 중인 줄은 가상화 대상에서 잠깐 뺀다
function Update-WtTicketRecordsView($Page,[string]$Select) {
    if ($Page.Editor) { Close-WtTicketRecordEditor $Page.Editor.Tag -Leaving }
    $scroll=Get-WtVisualChild $Page.Records ([Windows.Controls.ScrollViewer]); $offset=$scroll.VerticalOffset
    $rows=[Collections.Generic.List[object]]::new(); $last=''; $chosen=$null
    foreach ($record in (Get-WtTicketRecords $Page.Detail).Items) {
        $day=([string]$record.at).Substring(0,10)
        $row=@{Record=$record; Day=($day -cne $last ? (Format-WtTicketDate $day) : ''); Gap=($rows.Count -and $day -cne $last)}
        $last=$day
        $rows.Add($row)
        if ($Select -and $record.id -ceq $Select) { $chosen=$row }
    }
    $Page.RecordItems=$rows
    $Page.Records.ItemsSource=$rows
    $Page.NoRecords.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    if ($chosen) { $Page.Records.SelectedItem=$chosen; $Page.Records.ScrollIntoView($chosen) }
    elseif ($scroll) { $scroll.ScrollToVerticalOffset($offset) }
}
function Initialize-WtTicketRecordRow($Item) {
    $page=[Windows.Controls.ItemsControl]::ItemsControlFromItemContainer($Item).Tag
    $grid=Get-WtVisualChild $Item ([Windows.Controls.Grid])
    if (!$grid -or !$page) { return }
    $record=$Item.Content.Record
    $day,$time,$text,$more,$tag=$grid.Children
    $row=@{Grid=$grid; Page=$page; Record=$record; Item=$Item; Day=$day; Time=$time; Text=$text; More=$more; TagButton=$tag}
    $Item.Tag=$time.Tag=$more.Tag=$tag.Tag=$row
    if ($Item.Content.Gap) { $Item.Margin='0,8,0,0' }
    $day.Text=$Item.Content.Day
    $when=(ConvertFrom-WtStamp $record.at).DateTime
    $time.Content=$when.ToString('HH:mm')
    $time.ToolTip='시각 고치기'+$($record.entered ? "`n처음 적은 시각 $(Format-WtTicketDate $record.entered -Check)" : '')
    [Windows.Automation.AutomationProperties]::SetName($time,"$($when.ToString('HH:mm')) 시각 고치기")
    $time.Add_Click({ param($s,$e) Open-WtTicketTime $s.Tag $s })
    $names=@($record.files | ForEach-Object name)
    if ($record.text) { $text.Text=$record.text } else { $text.Text=$names -join ', '; Set-WtResource $text Foreground 'B.Text.Tertiary' }
    $tag.Visibility=$names.Count ? 'Visible' : 'Collapsed'
    if ($names.Count) {
        $tag.Content="첨부 $($names.Count)"; $tag.ToolTip=$names -join "`n"
        $tag.Add_Click({ param($s,$e) Open-WtTicketFiles $s.Tag $s; $e.Handled=$true })
    }
    $more.Add_Click({ param($s,$e)
        $p=$s.Tag.Page
        $p.Records.SelectedItem=$s.Tag.Item.Content
        $p.MenuRow=$s.Tag
        $s.ContextMenu=$p.RecordMenu
        Open-WtButtonMenu $s -Right
    })
    [Windows.Automation.AutomationProperties]::SetName($Item,"$($when.ToString('MM-dd HH:mm')) $($text.Text)")
    $Item.Add_KeyDown({param($s,$e)
        $r=$s.Tag
        if ($e.Key -eq 'Return' -and $r.Record.files.Count -and !$r.Page.Editor) { Open-WtTicketFiles $r $r.TagButton; $e.Handled=$true }
    })
    $Item.ContextMenu=$page.RecordMenu
    $Item.Add_ContextMenuOpening({ param($s,$e) $s.Tag.Page.MenuRow=$s.Tag; $s.Tag.Page.RecordMenu.Placement='MousePoint' })
}
function New-WtTicketRecordMenu($Page) {
    $menu=New-WtHomePinContextMenu
    $menu.Tag=$Page
    $menu.Add_Opened({ param($s,$e) $s.Tag.OpenMenu=$s })
    $menu.Add_Closed({ param($s,$e) if ($s.Tag.OpenMenu -eq $s) { $s.Tag.OpenMenu=$null } })
    [void]$menu.Items.Add((New-WtMenuItem '편집' { param($p) if ($p.MenuRow) { Edit-WtTicketRecordRow $p.MenuRow } } $Page -Icon 0xE70F))
    [void]$menu.Items.Add((New-WtMenuItem '시각 고치기' { param($p) if ($p.MenuRow) { Open-WtTicketTime $p.MenuRow $p.MenuRow.Time } } $Page -Icon 0xE823))
    [void]$menu.Items.Add((New-WtMenuItem '복사' { param($p) if ($p.MenuRow) { Set-WtTicketClipboardText $p.MenuRow.Record.text; Show-WtRecordNotice $p '기록을 복사했습니다.' } } $Page -Icon 0xE8C8))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '삭제' { param($p) if ($p.MenuRow) { Remove-WtTicketRecordRow $p.MenuRow } } $Page -Icon 0xE74D -Danger))
    $menu
}
function Set-WtTicketClipboardText([string]$Text) { [Windows.Clipboard]::SetText($Text) }
function Invoke-WtTicketRecordChange($Page,[hashtable]$Arguments,[string]$Select) {
    $result=Set-WtTicketRecord $Page.Data $Page.Id @Arguments
    if (!$result.Success) { Show-WtRecordNotice $Page $result.Reason; return }
    $Page.Detail=$Page.Data.Detail
    Update-WtTicketRecordsView $Page $Select
    Set-WtTicketViewChanged -DeferBadge
    $result.Value
}
function Show-WtRecordUndo($Page,[string]$Message,[hashtable]$Arguments) {
    Show-WtRecordNotice $Page $Message {
        param($old)
        $p=$script:activeDetail
        if ($p.Id -ceq $old.Id -and (Invoke-WtTicketRecordChange $p $old.Arguments $old.Arguments.RecordId)) { Hide-WtRecordNotice $p }
    } @{Id=$Page.Id; Arguments=$Arguments}
}
function Remove-WtTicketRecordRow($Row) {
    $p=$Row.Page; $id=$Row.Record.id
    if (!(Invoke-WtTicketRecordChange $p @{Action='delete'; RecordId=$id})) { return }
    Show-WtRecordUndo $p '기록을 삭제했습니다.' @{Action='restore'; RecordId=$id}
}
function Close-WtTicketRecordEditor($Row,[switch]$Leaving) {
    $Row.Grid.Children.Remove($Row.Page.Editor)
    $Row.Page.Editor=$null
    $Row.Text.Visibility='Visible'
    [Windows.Controls.VirtualizingPanel]::SetIsContainerVirtualizable($Row.Item,$true)
    if (!$Leaving) { [void]$Row.Item.Focus() }
}
function Edit-WtTicketRecordRow($Row) {
    $p=$Row.Page
    if ($p.Editor) { Close-WtTicketRecordEditor $p.Editor.Tag }
    $box=[Windows.Controls.TextBox]::new()
    Set-WtStyle $box 'Form.Input'
    $box.Height=28; $box.MinHeight=0; $box.Margin='-10,-4,0,-4'; $box.VerticalAlignment='Top'; $box.MaxLength=2000
    $box.Text=$Row.Record.text
    $box.Tag=$Row
    [Windows.Automation.AutomationProperties]::SetName($box,'기록 편집')
    $p.Editor=$box
    [Windows.Controls.VirtualizingPanel]::SetIsContainerVirtualizable($Row.Item,$false)
    $Row.Text.Visibility='Collapsed'
    [Windows.Controls.Grid]::SetColumn($box,2)
    [void]$Row.Grid.Children.Add($box)
    $box.Add_PreviewKeyDown({param($s,$e)
        if ($e.Key -notin 'Return','Escape') { return }
        $e.Handled=$true
        if ($e.Key -eq 'Escape') { Close-WtTicketRecordEditor $s.Tag; return }
        Save-WtTicketRecordEditor $s
    })
    $box.Add_LostKeyboardFocus({param($s,$e)
        [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background,[Action[object]]{
            param($b) if ([object]::ReferenceEquals($b.Tag.Page.Editor,$b) -and !$b.IsKeyboardFocusWithin -and $b.IsVisible -and !$b.ContextMenu.IsOpen) { Save-WtTicketRecordEditor $b }
        },$s)
    })
    [void](Set-WtInputFocus $box)
    $box.SelectAll()
}
function Save-WtTicketRecordEditor($Box) {
    $r=$Box.Tag; $p=$r.Page
    if ($Box.Text -ceq $r.Record.text) { Close-WtTicketRecordEditor $r; return }
    $result=Set-WtTicketRecord $p.Data $p.Id edit -Text $Box.Text -RecordId $r.Record.id
    if (!$result.Success) { Set-WtInputError $Box $result.Reason; Show-WtRecordNotice $p $result.Reason; [void]$Box.Focus(); return }
    $p.Detail=$p.Data.Detail
    $p.Editor=$null
    Update-WtTicketRecordsView $p $r.Record.id
    Set-WtTicketViewChanged -DeferBadge
}

# ---- 시각 고치기: 저장하면 시각 순으로 다시 놓인다. 처음 적은 시각은 자료가 entered에 남긴다
function New-WtTicketTimeFly($Page) {
    $xaml=@'
<StackPanel {NS} Margin="8">
  <StackPanel Orientation="Horizontal">
    <Grid x:Name="DateSlot" Width="136">
      <TextBox x:Name="Date" Style="{DynamicResource Form.Input}" AutomationProperties.Name="기록 날짜" Typography.NumeralAlignment="Tabular"/>
      <Button x:Name="Calendar" Style="{DynamicResource Ticket.Calendar}" ToolTip="달력에서 고르기 (F4)" AutomationProperties.Name="달력에서 고르기"><TextBlock Style="{DynamicResource T.Icon}" Text="&#xE787;" FontSize="14"/></Button>
    </Grid>
    <TextBox x:Name="Time" Style="{DynamicResource Form.Input}" Width="72" Margin="8,0" AutomationProperties.Name="기록 시각" Typography.NumeralAlignment="Tabular"/>
    <Button x:Name="Save" Style="{DynamicResource Btn}" Content="저장"/>
  </StackPanel>
  <TextBlock x:Name="Note" Style="{DynamicResource T.CaptionMuted}" Margin="0,8,0,0"/>
</StackPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $t=Get-WtNamedElements $root $xaml
    $t.Page=$Page
    $Page.TimeUi=$t
    $Page.TimeFly=New-WtFly $Page.Body $root
    $Page.TimeFly.First=$t.Time
    $t.Save.Tag=$t.Calendar.Tag=$root.Tag=$t
    $t.Save.Add_Click({ param($s,$e) Save-WtTicketTime $s.Tag })
    $popup=[Windows.Controls.Primitives.Popup]::new(); $popup.StaysOpen=$false; $popup.Placement='Bottom'; $popup.PlacementTarget=$t.DateSlot
    [void]$t.DateSlot.Children.Add($popup)
    $date=$t.Date
    $t.Picker=New-WtDayPicker $popup ({ param($day) $date.Text=$day.ToString('yyyy-MM-dd'); [void]$date.Focus() }.GetNewClosure())
    $t.Calendar.Add_Click({ param($s,$e) Open-WtDayPicker $s.Tag.Picker (ConvertTo-WtTicketFormDate $s.Tag.Date.Text) ([datetime]::Today) })
    $root.Add_KeyDown({ param($s,$e)
        if ($e.Key -eq 'Return') { $e.Handled=$true; Save-WtTicketTime $s.Tag }
        elseif ($e.Key -eq 'F4') { $e.Handled=$true; Open-WtDayPicker $s.Tag.Picker (ConvertTo-WtTicketFormDate $s.Tag.Date.Text) ([datetime]::Today) }
    })
}
function Open-WtTicketTime($Row,$Anchor) {
    $p=$Row.Page; $t=$p.TimeUi
    $when=(ConvertFrom-WtStamp $Row.Record.at).DateTime
    $t.Row=$Row
    $t.Date.Text=$when.ToString('yyyy-MM-dd'); $t.Time.Text=$when.ToString('HH:mm')
    Set-WtTicketTimeNote $t ''
    $p.Records.SelectedItem=$Row.Item.Content
    [void](Open-WtFly $p.TimeFly $Anchor)
}
function Set-WtTicketTimeNote($Ui,[string]$Reason) {
    $record=$Ui.Row.Record
    $Ui.Note.Text=$Reason ? $Reason : "처음 적은 시각($(Format-WtTicketDate ($record.entered ?? $record.at) -Check))도 남습니다."
    Set-WtStyle $Ui.Note ($Reason ? 'T.Error' : 'T.CaptionMuted')
}
function Save-WtTicketTime($Ui) {
    $row=$Ui.Row; $p=$row.Page; $record=$row.Record
    $date=ConvertTo-WtTicketFormDate $Ui.Date.Text; $time=ConvertFrom-WtTimeInput $Ui.Time.Text
    if (!$date) { Set-WtTicketTimeNote $Ui "날짜는 $([datetime]::Today.ToString('yyyy-MM-dd'))처럼 입력하세요."; [void](Set-WtInputFocus $Ui.Date); return }
    if ($null -eq $time) { Set-WtTicketTimeNote $Ui (Get-WtTimeInputHint); [void](Set-WtInputFocus $Ui.Time); return }
    $minute="$($date.ToString('yyyy-MM-dd'))T$time"
    if ($minute -gt [datetime]::Now.ToString('yyyy-MM-ddTHH:mm')) { Set-WtTicketTimeNote $Ui '앞으로의 시각은 넣을 수 없습니다.'; [void](Set-WtInputFocus $Ui.Time); return }
    Close-WtFly $p.TimeFly
    if (([string]$record.at).StartsWith($minute)) { return }
    $first=[string]($record.entered ?? $record.at)
    $at=$first.StartsWith($minute) ? $first : (Get-WtStamp ([datetime]::ParseExact($minute,'yyyy-MM-ddTHH:mm',[cultureinfo]::InvariantCulture)))
    $old=$record.at; $id=$record.id
    if (!(Invoke-WtTicketRecordChange $p @{Action='retime'; RecordId=$id; RecordAt=$at} $id)) { return }
    Show-WtRecordUndo $p '기록 시각을 고쳤습니다.' @{Action='retime'; RecordId=$id; RecordAt=$old}
}

# ---- 첨부 목록: 그 줄 아래에 펼친다. 이름은 열기, ×와 Delete는 그 파일만 빼기
function Get-WtTicketFileIcon([string]$Name) {
    switch -Regex ($Name) { '\.(msg|eml)$' { return 0xE715 } '\.(png|jpe?g|gif|bmp|webp)$' { return 0xE8B9 } default { return 0xE8A5 } }
}
function New-WtTicketFileFly($Page) {
    $Page.FileBody=New-WtStack
    $Page.FileFly=New-WtFly $Page.Body $Page.FileBody 400
}
function Open-WtTicketFiles($Row,$Anchor) {
    $p=$Row.Page
    $p.FileBody.Children.Clear(); $p.FileRows=[Collections.Generic.List[object]]::new()
    foreach ($file in $Row.Record.files) {
        $target=@{Row=$Row; Name=$file.name}
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Row.Soft'; $line.MinHeight=36
        $dock=[Windows.Controls.DockPanel]::new(); $line.Child=$dock
        $remove=New-WtButton '' Icon 0xE711 '이 첨부만 삭제 (Delete)'; $remove.Content.FontSize=10; $remove.Margin='4,0,4,0'; $remove.Tag=$target
        [Windows.Automation.AutomationProperties]::SetName($remove,"$($file.name) 삭제")
        $remove.Add_Click({ param($s,$e) Remove-WtTicketRecordFile $s.Tag })
        [Windows.Controls.DockPanel]::SetDock($remove,'Right'); [void]$dock.Children.Add($remove)
        $open=[Windows.Controls.Button]::new(); Set-WtStyle $open 'Row.Open'; $open.Tag=$target
        [Windows.Automation.AutomationProperties]::SetName($open,"$($file.name) 열기")
        $content=[Windows.Controls.DockPanel]::new(); $content.Margin='12,0,0,0'
        $icon=New-WtIcon (Get-WtTicketFileIcon $file.name); Set-WtStyle $icon 'Menu.Icon'; $icon.Margin='0,0,12,0'; [void]$content.Children.Add($icon)
        $size=New-WtText (Format-WtTicketFileSize $file.size) 'T.CaptionMuted'; $size.VerticalAlignment='Center'; $size.Margin='12,0,0,0'; [Windows.Controls.DockPanel]::SetDock($size,'Right'); [void]$content.Children.Add($size)
        [void]$content.Children.Add((New-WtText $file.name 'Ticket.CheckText'))
        $open.Content=$content
        $open.Add_Click({ param($s,$e) $t=$s.Tag; Close-WtFly $t.Row.Page.FileFly; Open-WtPath (Get-WtTicketPath $t.Row.Page.Id $t.Name) -NotFound '파일이 없습니다.' })
        $open.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Delete') { $e.Handled=$true; Remove-WtTicketRecordFile $s.Tag } })
        [void]$dock.Children.Add($open)
        [void]$p.FileBody.Children.Add($line)
        $p.FileRows.Add(@{Open=$open; Remove=$remove; Name=$file.name})
    }
    $p.FileFly.First=$p.FileRows[0].Open
    $p.Records.SelectedItem=$Row.Item.Content
    [void](Open-WtFly $p.FileFly $Anchor -Right)
}
function Format-WtTicketFileSize([long]$Size) {
    if ($Size -ge 1MB) { '{0:0.#} MB' -f ($Size/1MB) } elseif ($Size -ge 1KB) { '{0:0} KB' -f ($Size/1KB) } else { "$Size B" }
}
function Remove-WtTicketRecordFile($Target) {
    $p=$Target.Row.Page; $id=$Target.Row.Record.id
    Close-WtFly $p.FileFly
    $line=Invoke-WtTicketRecordChange $p @{Action='removeFile'; RecordId=$id; FileName=$Target.Name} $id
    if (!$line) { return }
    $message=$line.deleted ? '기록을 삭제했습니다.' : "「$($Target.Name)」 첨부를 삭제했습니다."
    Show-WtRecordUndo $p $message @{Action='restoreFile'; RecordId=$id; FileName=@($line.removed)[-1].removedName}
}

# ---- 알림 줄: 입력 상자 위에 10초
function Show-WtRecordNotice($Page,[string]$Message,[scriptblock]$OnUndo,$Value) {
    $Page.Timer.Stop()
    $Page.NoticeText.Text=$Message
    $Page.Undo.Tag=$OnUndo ? @{Do=$OnUndo; Value=$Value} : $null
    $Page.Undo.Visibility=$OnUndo ? 'Visible' : 'Collapsed'
    $Page.Notice.Visibility='Visible'
    $Page.Timer.Start()
}
function Hide-WtRecordNotice($Page) { $Page.Timer.Stop(); $Page.Undo.Tag=$null; $Page.Notice.Visibility='Collapsed' }

# ---- 입력 상자: 글과 붙인 파일. 적던 것은 티켓마다 남는다
function Initialize-WtTicketInput($Page) {
    $Page.Timer=[Windows.Threading.DispatcherTimer]::new()
    $Page.Timer.Interval=[timespan]::FromSeconds(10)
    $Page.Timer.Tag=$Page
    $Page.Timer.Add_Tick({param($s,$e) Hide-WtRecordNotice $s.Tag })
    $Page.Undo.Add_Click({param($s,$e)
        $undo=$s.Tag
        Hide-WtRecordNotice $script:activeDetail
        if ($undo) { & $undo.Do $undo.Value }
    })
    $Page.Input.Tag=$Page
    $Page.Input.Add_TextChanged({param($s,$e)
        $p=$s.Tag
        if (!$p.Draft) { return }
        $p.Draft.Text=$s.Text
        if ($s.Text -or $p.Draft.Chips.Count) { $p.Drafts[$p.Id]=$p.Draft } else { $p.Drafts.Remove($p.Id) }
        $p.Hint.Visibility=$s.Text ? 'Collapsed' : 'Visible'
    })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputStartHandler($Page.Input,{
        param($s,$e) $s.Tag.Composing=$true
    })
    [Windows.Input.TextCompositionManager]::AddPreviewTextInputUpdateHandler($Page.Input,{
        param($s,$e) $s.Tag.Composing=[bool]$e.TextComposition.CompositionText
    })
    $Page.Input.AddHandler([Windows.Input.TextCompositionManager]::PreviewTextInputEvent,
        [Windows.Input.TextCompositionEventHandler]{param($s,$e) $s.Tag.Composing=$false},$true)
    $Page.Input.Add_LostKeyboardFocus({param($s,$e) $s.Tag.Composing=$false})
    $Page.Input.Add_PreviewKeyDown({param($s,$e)
        if ($e.Key -eq 'Return' -and !$s.Tag.Composing) { Save-WtTicketDraft $s.Tag; $e.Handled=$true }
    })
    $Page.Attach.Tag=$Page
    $Page.Attach.Add_Click({ param($s,$e)
        $paths=@(Open-WtTicketFileDialog)
        if ($paths.Count) { Add-WtTicketFiles $s.Tag $paths }
    })
    $Page.Root.Tag=$Page
    $Page.Root.Add_PreviewDragOver({param($s,$e)
        if (!$s.Tag.Draft -or !(Test-WtTicketDropData $e.Data)) { return }
        $e.Effects='Copy'; $e.Handled=$true
        Set-WtTicketDropLook $s.Tag $true
    })
    $Page.Root.Add_PreviewDragLeave({param($s,$e) Set-WtTicketDropLook $s.Tag $false })
    $Page.Root.Add_PreviewDrop({param($s,$e)
        Set-WtTicketDropLook $s.Tag $false
        if (!$s.Tag.Draft -or !(Test-WtTicketDropData $e.Data)) { return }
        $e.Handled=$true
        try { Add-WtTicketPayload $s.Tag (Get-WtClipboardPayload $e.Data) } catch { Show-WtRecordNotice $s.Tag $_.Exception.Message }
    })
}
function Test-WtTicketDropData($Data) { $Data.GetDataPresent([Windows.DataFormats]::FileDrop) -or $Data.GetDataPresent('FileGroupDescriptorW') }
function Set-WtTicketDropLook($Page,[bool]$On) {
    $Page.Composer.Tag=$On ? 'drop' : $null
    $Page.Hint.Text=$On ? '여기에 놓으면 붙습니다' : '기록 추가'
}
function Open-WtTicketFileDialog {
    $picker=[Microsoft.Win32.OpenFileDialog]::new()
    $picker.Multiselect=$true
    if ($picker.ShowDialog()) { $picker.FileNames }
}
function Update-WtTicketDraftChips($Page) {
    $Page.Chips.Children.Clear()
    $chips=$Page.Draft.Chips
    $Page.Chips.Visibility=$chips.Count ? 'Visible' : 'Collapsed'
    foreach ($chip in $chips) {
        $border=[Windows.Controls.Border]::new()
        Set-WtStyle $border ($chip.State -eq 'error' ? 'Ticket.DraftChipError' : 'Ticket.DraftChip')
        $border.ToolTip=$chip.Error ? $chip.Error : $chip.Name
        $panel=New-WtStack Horizontal
        $icon=New-WtIcon (Get-WtTicketFileIcon $chip.Name)
        Set-WtStyle $icon 'Menu.Icon'
        $icon.FontSize=12
        [void]$panel.Children.Add($icon)
        $label=New-WtText ($chip.State -eq 'pending' ? "$($chip.Name) · 복사 중" : $chip.Name) 'T.Sub'
        Set-WtResource $label Foreground 'B.Text.Primary'
        $label.VerticalAlignment='Center'
        $label.Margin='6,0,4,0'
        $label.MaxWidth=320
        $label.TextWrapping='NoWrap'
        $label.TextTrimming='CharacterEllipsis'
        [void]$panel.Children.Add($label)
        $close=New-WtButton ''
        Set-WtStyle $close 'Chip.Remove'
        $close.ClearValue([Windows.Controls.ContentControl]::ContentProperty)
        $close.ToolTip="$($chip.Name) 빼기"
        [Windows.Automation.AutomationProperties]::SetName($close,$close.ToolTip)
        $close.IsEnabled=$chip.State -ne 'pending'
        $close.Tag=@{Page=$Page; Chip=$chip}
        $close.Add_Click({param($s,$e)
            $p=$s.Tag.Page
            $c=$s.Tag.Chip
            if ($c.State -eq 'pending') { return }
            if ($c.State -eq 'ready') {
                $result=Remove-WtTicketAttachment $p.Data $p.Id $c.Name
                if (!$result.Success) { Show-WtRecordNotice $p $result.Reason; return }
            }
            [void]$p.Draft.Chips.Remove($c)
            if (!$p.Draft.Chips.Count -and !$p.Draft.Text) { $p.Drafts.Remove($p.Id) }
            Update-WtTicketDraftChips $p
        })
        [void]$panel.Children.Add($close)
        $border.Child=$panel
        [void]$Page.Chips.Children.Add($border)
    }
}
function Add-WtTicketDraftChip($Page,[string]$Name,[hashtable]$Arguments) {
    $chip=@{Name=$Name; Size=0; Error=''; State='pending'}
    $Page.Draft.Chips.Add($chip)
    $Page.Drafts[$Page.Id]=$Page.Draft
    Update-WtTicketDraftChips $Page
    $draft=$Page.Draft
    $update=${function:Complete-WtTicketDraftChip}
    $onDone={param($result) & $update $draft $chip $result}.GetNewClosure()
    Start-WtTicketAttachment $Page.Data $Page.Id @Arguments -OnDone $onDone
}
function Complete-WtTicketDraftChip($Draft,$Chip,$Result) {
    if ($Result.Success) {
        $Chip.Name=$Result.Name
        $Chip.Size=$Result.Size
        $Chip.State='ready'
    } else { $Chip.State='error'; $Chip.Error=$Result.Error }
    if ($script:activeDetail.Draft -eq $Draft) { Update-WtTicketDraftChips $script:activeDetail }
}
function Add-WtTicketFiles($Page,[string[]]$Paths) {
    if (!$Paths.Count -or $Paths.Count -gt 20) { Show-WtRecordNotice $Page '한 번에 파일을 1개에서 20개까지 붙일 수 있습니다.'; return }
    foreach ($path in $Paths) {
        $leaf=[IO.Path]::GetFileName($path.TrimEnd('\','/'))
        if (!$leaf) { $leaf='폴더' }
        Add-WtTicketDraftChip $Page $leaf @{Paths=@($path)}
    }
    $mail=@($Paths | Where-Object { $_ -match '\.(msg|eml)$' })[0]
    Set-WtTicketMailSubject $Page ($mail ? [IO.Path]::GetFileNameWithoutExtension($mail) : '')
}
function Set-WtTicketMailSubject($Page,[string]$Subject) {
    $fill=$Subject -and !$Page.Input.Text.Trim()
    if ($fill) { $Page.Input.Text=$Subject }
    [void]$Page.Input.Focus()
    if ($fill) { $Page.Input.SelectAll() } else { $Page.Input.Select($Page.Input.Text.Length,0) }
}
function Add-WtTicketPayload($Page,$Payload) {
    $box=$Page.Input
    $now=[datetime]::Now
    $stamp=$now.ToString('MM-dd HHmmss')
    switch ($Payload.Kind) {
        files { Add-WtTicketFiles $Page $Payload.Paths }
        file { Add-WtTicketDraftChip $Page $Payload.Name @{Bytes=$Payload.Bytes; FileName=$Payload.Name}; Set-WtTicketMailSubject $Page $Payload.Text }
        text {
            $text=$Payload.Text.Trim()
            if ($text.Length -gt 200 -or $text -match '[\r\n]') {
                Add-WtTicketDraftChip $Page "글 $stamp.txt" @{Text=$text; Now=$now}
            } elseif ($text) {
                if ((Get-WtTicketFocus) -ne $box) { [void](Set-WtInputFocus $box); $box.Select($box.Text.Length,0) }
                $at=$box.SelectionStart
                $box.SelectedText=$text
                $box.Select($at+$text.Length,0)
            }
        }
        image { Add-WtTicketDraftChip $Page "그림 $stamp.png" @{Bytes=$Payload.Bytes; Now=$now} }
        other { Show-WtRecordNotice $Page ($Payload.Reason ? $Payload.Reason : '붙여넣을 수 있는 것은 메일 · 그림 · 파일 · 글입니다.') }
    }
}
function Get-WtTicketFocus { [Windows.Input.Keyboard]::FocusedElement }
function Invoke-WtTicketPaste($Page) {
    $focus=Get-WtTicketFocus
    if (!$Page.Draft -or ($focus -is [Windows.Controls.Primitives.TextBoxBase] -and $focus -ne $Page.Input)) { return $false }
    try { Add-WtTicketPayload $Page (Get-WtClipboardPayload) } catch { Show-WtRecordNotice $Page $_.Exception.Message }
    return $true
}
function Save-WtTicketDraft($Page) {
    $draft=$Page.Draft
    if ('pending' -in $draft.Chips.State) { Show-WtRecordNotice $Page '파일을 붙이는 중입니다. 잠시 후 다시 누르세요.'; return }
    if ('error' -in $draft.Chips.State) { Show-WtRecordNotice $Page '오류가 난 첨부를 먼저 빼세요.'; return }
    $text=$draft.Text.Trim()
    if (!$text -and !$draft.Chips.Count) { return }
    $result=Set-WtTicketRecord $Page.Data $Page.Id add -Text $text -Files $draft.Chips.ToArray()
    if (!$result.Success) { Set-WtInputError $Page.Input $result.Reason; Show-WtRecordNotice $Page $result.Reason; return }
    if ([Windows.Controls.Validation]::GetHasError($Page.Input)) { Set-WtInputError $Page.Input '' }
    $Page.Detail=$Page.Data.Detail
    $hadChips=$draft.Chips.Count -gt 0
    $draft.Chips.Clear()
    $Page.Input.Clear()
    $Page.Drafts.Remove($Page.Id)
    if ($hadChips) { Update-WtTicketDraftChips $Page }
    Update-WtTicketRecordsView $Page $result.Value.id
    Set-WtTicketViewChanged -DeferBadge
}
Export-ModuleMember -Function Open-WtTicketDetailView, Update-WtTicketDetailView, Update-WtTicketInfo, Update-WtTicketPeopleView, Open-WtTicketPersonAdd, Update-WtTicketRecordsView, Open-WtTicketFolder, Invoke-WtTicketPaste,
    Show-WtRecordNotice, New-WtTicketNoteDialog, Show-WtTicketNote, New-WtTicketRelationDialog, Show-WtTicketRelationDialog,
    Add-WtTicketBackButton, New-WtTicketNumberText, Get-WtTicketImportLabel, Select-WtTicketChecklistFromSource
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketPage.psm1 끝 ----

# ---- addons\tickets\TicketPeople.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketPeople' -ScriptBlock {
# 사람 부품(이름 찾기 · 역할 고르기 · 연락처 카드)과 연락처 목록 페이지 · 편집 창.
# 부품은 티켓 화면(TicketPage.psm1)과 새 티켓 창(TicketEdit.psm1)이 같이 쓴다. 자료는 TicketContacts.psm1 · TicketData.psm1의 함수만 거친다.
$ErrorActionPreference='Stop'
$script:page=$null      # 떠 있는 연락처 목록
$script:copied=$null    # 방금 복사한 단추
$script:setText={ param($Text) [Windows.Clipboard]::SetText($Text) }   # 검사가 바꿔 끼운다

# ---- 넣을 역할: 연락처의 역할이다. 없거나 지운 역할이면 컬럼 순서에서 아직 들어가지 않은($Taken) 첫 역할로 넣고 바로 고르게 한다(Ask)
function Get-WtPersonRole($Data,$Contact,[string[]]$Taken) {
    $keys=@(Get-WtTicketRoles $Data | ForEach-Object key)
    if ($Contact.role -cin $keys) { return @{Key=$Contact.role; Ask=$false} }
    @{Key=(@($keys | Where-Object { $_ -cnotin $Taken })[0] ?? $keys[0]); Ask=$true}
}

# ---- 펼침은 닫을 때 연 줄의 표시를 풀고, 포커스가 펼침 안에 있었으면 $Fly.Back으로 돌려준다
function New-WtPersonFly($Owner,$Content) {
    $fly=New-WtFly $Owner $Content
    $fly.OnClose={ param($f) $f.Anchor.Tag=$null; if ($f.Back -and $f.Panel.IsKeyboardFocusWithin) { [void]$f.Back.Focus() } }
    $fly
}
function New-WtRolePicker($Owner) {
    $scroll=[Windows.Controls.ScrollViewer]::new(); Set-WtStyle $scroll 'Fly.Scroll'
    $body=New-WtStack; $scroll.Content=$body
    $why=New-WtText '같은 역할에 같은 연락처가 있습니다.' 'T.Error'; $why.Margin='12,4,12,8'
    [Windows.Automation.AutomationProperties]::SetLiveSetting($why,'Assertive')
    $content=New-WtStack; [void]$content.Children.Add($scroll); [void]$content.Children.Add($why)
    $fly=New-WtPersonFly $Owner $content
    $fly.Panel.MinWidth=160; $fly.Body=$body; $fly.Why=$why
    $fly
}
function Open-WtRolePicker($Fly,$Data,$Anchor,[string]$Now,[string[]]$Taken,[scriptblock]$OnPick,$Value,$Back) {
    $Fly.Body.Children.Clear(); $Fly.First=$null; $Fly.Back=$Back; $Fly.Why.Visibility='Collapsed'
    foreach ($role in (Get-WtTicketRoles $Data)) {
        $item=New-WtFlyItem $role.name -On:($role.key -ceq $Now)
        $item.Tag=@{Fly=$Fly; Key=$role.key; Taken=$role.key -cin $Taken; OnPick=$OnPick; Value=$Value}
        $item.Add_Click({ param($s,$e)
            $t=$s.Tag
            if ($t.Taken) { $t.Fly.Why.MaxWidth=[Math]::Max(120,$t.Fly.Body.ActualWidth-24); $t.Fly.Why.Visibility='Visible'; return }   # 면의 폭은 그대로 두고 줄을 바꾼다
            Close-WtFly $t.Fly; & $t.OnPick $t.Key $t.Value
        })
        if ($role.key -ceq $Now) { $Fly.First=$item }
        [void]$Fly.Body.Children.Add($item)
    }
    Open-WtFly $Fly $Anchor
}

<# ---- 이름 찾기: 치는 대로 이름 · 회사명 · 부서명에서 찾아 글 칸 아래에 보인다. 포커스는 늘 글 칸에 있다
고르면 & $OnPick @{ Contact } $Value, 맨 아래 「새 연락처로 추가」면 & $OnPick @{ Name } $Value. 글 칸은 부르는 쪽이 비운다
열려 있는 동안 면의 크기와 자리는 그대로다. 찾은 사람은 네 줄 자리에 놓이고 그 뒤는 스크롤한다 #>
function New-WtPersonFinder($Owner,$Box,$Data,$Anchor,[scriptblock]$OnPick,$Value) {
    $body=New-WtStack
    $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Fly.Contacts'
    [Windows.Automation.AutomationProperties]::SetName($list,'찾은 연락처')
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'
    $new=New-WtFlyItem ''; $new.Focusable=$false
    $slot=[Windows.Controls.Grid]::new(); $none=New-WtText '맞는 연락처가 없습니다.' 'Fly.Group'; $none.VerticalAlignment='Top'
    foreach ($part in $list,$none) { [void]$slot.Children.Add($part) }
    foreach ($part in $slot,$line,$new) { [void]$body.Children.Add($part) }
    $fly=New-WtFly $Owner $body
    $fly.Panel.Focusable=$false; $fly.First=$fly.Panel   # 포커스를 받지 않는 면을 주어, 펼침을 열어도 글 칸의 포커스와 커서가 그대로다
    $settle=New-WtPollTimer { param($s,$e) Set-WtPersonFinderAt $s.Tag $s.Tag.List.Items.Count }
    $settle.Interval=[TimeSpan]::FromMilliseconds(400)
    $finder=@{Box=$Box; Data=$Data; Anchor=$Anchor; Fly=$fly; Slot=$slot; List=$list; None=$none; Line=$line; New=$new; At=0; IsNew=$false; Settle=$settle; OnPick=$OnPick; Value=$Value}
    $Box.Tag=$list.Tag=$new.Tag=$settle.Tag=$fly.Finder=$finder
    $fly.OnClose={ param($f) $f.Finder.Settle.Stop() }
    $Box.Add_TextChanged({ param($s,$e) Update-WtPersonFinder $s.Tag })
    $Box.Add_PreviewKeyDown({ param($s,$e)
        $f=$s.Tag
        if (!$f.Fly.IsOpen) {
            if ($e.Key -eq 'Down') { Update-WtPersonFinder $f; $e.Handled=$true }   # 닫은 목록을 다시 연다
            return
        }
        switch ([string]$e.Key) {
            Down { Set-WtPersonFinderAt $f ($f.At+1) }
            Up { Set-WtPersonFinderAt $f ($f.At-1) }
            Escape { Close-WtFly $f.Fly }
            { $_ -eq 'Return' -or ($_ -eq 'Tab' -and !(Get-WtKeyModifiers)) } { Complete-WtPersonFinder $f }
            default { return }
        }
        $e.Handled=$true
    })
    $list.Add_PreviewMouseLeftButtonUp({ param($s,$e)
        $row=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
        if ($row -isnot [Windows.Controls.ListBoxItem]) { return }
        $e.Handled=$true
        Set-WtPersonFinderAt $s.Tag $s.Items.IndexOf($row.Content)
        Complete-WtPersonFinder $s.Tag
    })
    $new.Add_Click({ param($s,$e) Set-WtPersonFinderAt $s.Tag $s.Tag.List.Items.Count; Complete-WtPersonFinder $s.Tag })
    $finder
}
function Update-WtPersonFinder($Finder) {
    $text=$Finder.Box.Text.Trim()
    if (!$text) { Close-WtFly $Finder.Fly; return }
    $hits=[object[]]@(Find-WtTicketContact $Finder.Data $text)
    if (!$Finder.Fly.IsOpen) { Set-WtPersonFinderSize $Finder; $Finder.List.ItemsSource=$null }
    if ($null -eq $Finder.List.ItemsSource -or ![Linq.Enumerable]::SequenceEqual([object[]]$Finder.List.ItemsSource,$hits)) { $Finder.List.ItemsSource=$hits }
    $Finder.None.Visibility=$hits.Count ? 'Collapsed' : 'Visible'
    $label="'$text' 새 연락처로 추가"
    $Finder.New.Content.Children[0].Text=$label
    [Windows.Automation.AutomationProperties]::SetName($Finder.New,$label)
    Set-WtPersonFinderAt $Finder 0
    $first=$hits[0]
    if ($first -and !@($first.name,$first.company,$first.dept | Where-Object { $_ -and $_.Contains($text,[StringComparison]::OrdinalIgnoreCase) }).Count) { $Finder.Settle.Start() }
    if (!$Finder.Fly.IsOpen) { [void](Open-WtFly $Finder.Fly $Finder.Anchor) }
}
function Set-WtPersonFinderSize($Finder) {
    $rows=0
    foreach ($contact in $Finder.Data.Contacts.Values) { if (!$contact.deleted -and ++$rows -eq 4) { break } }
    $Finder.Slot.Height=$rows*$Finder.New.MinHeight
    $Finder.Slot.Visibility=$Finder.Line.Visibility=$rows ? 'Visible' : 'Collapsed'
    $Finder.Fly.Panel.Width=[Math]::Clamp($Finder.Anchor.ActualWidth,160,360)
}
function Set-WtPersonFinderAt($Finder,[int]$At) {
    $Finder.Settle.Stop()
    $count=$Finder.List.Items.Count
    $Finder.At=[Math]::Clamp($At,0,$count)
    $isNew=$Finder.At -eq $count
    $Finder.List.SelectedIndex=$isNew ? -1 : $Finder.At
    if ($isNew -ne $Finder.IsNew) { $Finder.IsNew=$isNew; Set-WtStyle $Finder.New ($isNew ? 'Fly.Item.On' : 'Fly.Item') }
    if ($Finder.Fly.IsOpen) { $Finder.Fly.Panel.UpdateLayout() }
    if (!$isNew) { $Finder.List.ScrollIntoView($Finder.List.SelectedItem) }
}
function Complete-WtPersonFinder($Finder) {
    if ($Finder.Settle.IsEnabled) { Set-WtPersonFinderAt $Finder $Finder.List.Items.Count }   # 아직 옮기지 않았어도 없는 이름은 새 연락처다
    $contact=$Finder.List.SelectedItem
    $pick=$contact ? @{Contact=$contact} : @{Name=$Finder.Box.Text.Trim()}
    Close-WtFly $Finder.Fly
    & $Finder.OnPick $pick $Finder.Value
}

# ---- 누르면 복사: 2초 동안 체크로 바뀐다(Fly.Copy · Table.Copy가 ItemStatus를 보고 그린다). 복사하지 못하면 이유를 돌려준다
function Copy-WtContactValue($Button) {
    Reset-WtContactCopied
    try { & $script:setText ([string]$Button.Content) } catch { return '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' }
    if (!$script:copyTimer) { $script:copyTimer=New-WtPollTimer { Reset-WtContactCopied }; $script:copyTimer.Interval=[TimeSpan]::FromSeconds(2) }
    [Windows.Automation.AutomationProperties]::SetItemStatus($Button,'복사함')
    $script:copied=$Button
    $script:copyTimer.Start()
}
function Reset-WtContactCopied {
    if (!$script:copied) { return }
    $script:copyTimer.Stop()
    $script:copied.ClearValue([Windows.Automation.AutomationProperties]::ItemStatusProperty)
    $script:copied=$null
}

# ---- 연락처 카드: 줄에 이미 있는 이름과 역할은 되풀이하지 않고, 값이 없는 줄은 두지 않는다
function New-WtContactCard($Owner) { $body=New-WtStack; $fly=New-WtPersonFly $Owner $body; $fly.Body=$body; $fly }
<# $On: @{ Tickets; Edit; Link; Failed } 누르면 & $On.이름 $Value(Failed는 이유를 앞에 준다). $Contact가 없으면(이어지지 않은 줄) 「연락처 만들기」만 있다 #>
function Open-WtContactCard($Fly,$Data,$Contact,$Anchor,[hashtable]$On,$Value,$Back) {
    $body=$Fly.Body; $body.Children.Clear(); $Fly.Back=$Back; $Fly.Panel.Width=$Anchor.ActualWidth
    $add={ param($item,$do) $item.Tag=@{Fly=$Fly; Do=$do; Value=$Value}; $item.Add_Click({ param($s,$e) $t=$s.Tag; Close-WtFly $t.Fly; & $t.Do $t.Value }); [void]$body.Children.Add($item) }
    $cut={ $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$body.Children.Add($line) }
    if ($Contact) {
        $place="$($Contact.company) $($Contact.dept)".Trim()
        if ($place) { $text=New-WtText $place 'Fly.Text'; $text.ToolTip=$place.Length -gt 18 ? $place : $null; [void]$body.Children.Add($text); & $cut }
        foreach ($text in $Contact.phone,$Contact.mail) {
            if (!$text) { continue }
            $copy=[Windows.Controls.Button]::new(); Set-WtStyle $copy 'Fly.Copy'; $copy.Content=$text; $copy.Tag=@{On=$On; Value=$Value}
            $copy.ToolTip=$text.Length -gt 30 ? "$text`n복사" : '복사'
            [Windows.Automation.AutomationProperties]::SetName($copy,"$text 복사")
            $copy.Add_Click({ param($s,$e) $why=Copy-WtContactValue $s; if ($why) { & $s.Tag.On.Failed $why $s.Tag.Value } })
            [void]$body.Children.Add($copy)
        }
        if ($Contact.phone -or $Contact.mail) { & $cut }
        & $add (New-WtFlyItem '티켓' "$((Find-WtTicket $Data '' @{person=$Contact.id}).Items.Count)") $On.Tickets
        & $add (New-WtFlyItem '연락처 편집') $On.Edit
    } else { & $add (New-WtFlyItem '연락처 만들기') $On.Link }
    Open-WtFly $Fly $Anchor
}

# ---- 연락처 편집 창: 짝끼리 한 줄(이름 · 역할, 회사명 · 부서명, 전화 · 메일), 비고만 두 열을 다 쓴다
function New-WtContactEditor($Data,$Contact,[scriptblock]$OnSaved,[scriptblock]$OnRemove) {
    $ed=New-WtTicketEditorFrame ($Contact ? '연락처 편집' : '새 연락처') 560 2
    $ed.Data=$Data; $ed.Item=$Contact; $ed.OnSaved=$OnSaved
    $roles=@(Get-WtTicketRoles $Data)
    foreach ($spec in @('name','이름 (필수)',100),@('role','역할'),@('company','회사명',100),@('dept','부서명',100),@('phone','전화',50),@('mail','메일',200),@('note','비고',1000)) {
        $key,$label,$max=$spec
        if ($key -eq 'role') {
            $box=New-WtTicketCombo $label '없음' @($roles | ForEach-Object { @{id=$_.key; name=$_.name} })
            $ed.Role=$Contact.role -cin $roles.key ? $Contact.role : ''   # 지운 역할은 없음으로 보이고, 고치지 않으면 자료에 남는다
            $box.SelectedValue=$ed.Role
        } else {
            $box=[Windows.Controls.TextBox]::new(); Set-WtStyle $box ($key -eq 'note' ? 'Form.Note' : 'Form.Input')
            $box.MaxLength=$max; $box.Text=[string]$Contact.$key
        }
        $ed.Fields[$key]=$box
        Add-WtTicketEditField $ed $label $box ($key -eq 'note' ? 2 : 1)
    }
    [void]$ed.Fields.name.Parent.Children.Add($ed.ErrorText)   # 이름 칸 아래
    Complete-WtTicketEditorFrame $ed '연락처' $ed.Fields.name { param($e) Save-WtContactEditor $e } `
        { param($e) @(foreach ($box in $e.Fields.Values) { $box -is [Windows.Controls.TextBox] ? $box.Text.Trim() : [string]$box.SelectedValue }) -join "`t" } '연락처 삭제' ($Contact ? $OnRemove : $null)
    $ed
}
function Save-WtContactEditor($Editor) {
    $fields=$Editor.Fields; $values=@{}
    foreach ($key in $fields.Keys) { if ($key -ne 'role') { $values[$key]=$fields[$key].Text } }
    if ([string]$fields.role.SelectedValue -cne $Editor.Role) { $values.role=[string]$fields.role.SelectedValue }
    if (!$values.name.Trim()) { Show-WtTicketEditorError $Editor '이름을 입력하세요.' $fields.name; return $false }
    $result=$Editor.Item ? (Set-WtTicketContact $Editor.Data edit $Editor.Item.id $values) : (Set-WtTicketContact $Editor.Data add -Fields $values)
    if (!$result.Success) { Show-WtTicketEditorError $Editor $result.Reason ($result.Reason -match '이름' ? $fields.name : $null); return $false }
    $contact=$result.Value
    Complete-WtTicketEditor $Editor { & $Editor.OnSaved $contact }.GetNewClosure()
    $true
}
function Show-WtContactEditor($Data,$Contact,[scriptblock]$Tell,[scriptblock]$OnSaved={ Update-WtTicketAfterSetting }) {
    $removed={ param($contact) Remove-WtTicketContact $Data $contact $Tell }.GetNewClosure()
    Show-WtTicketEditor (New-WtContactEditor $Data $Contact -OnSaved $OnSaved -OnRemove $removed)
}
function Remove-WtTicketContact($Data,$Contact,[scriptblock]$Tell) {
    $count=(Find-WtTicket $Data '' @{person=$Contact.id}).Items.Count
    $result=Set-WtTicketContact $Data delete $Contact.id
    if (!$result.Success) { & $Tell $result.Reason; return }
    Update-WtTicketAfterSetting
    & $Tell "「$($Contact.name)」 연락처를 삭제했습니다.$($count ? " 티켓 ${count}개에 이름이 남아 있습니다." : '')" {
        param($old)
        $result=Set-WtTicketContact $old.Data restore $old.Id
        if (!$result.Success) { & $old.Tell $result.Reason; return }
        Update-WtTicketAfterSetting $old.Id
    } @{Data=$Data; Id=$Contact.id; Tell=$Tell}
}

# ---- 연락처 목록: 티켓 목록과 같은 표 부품. 자동 정렬은 없다. 남는 폭은 메일이 쓴다
$script:columns=@(
    @{Key='name'; Name='이름'; Width=120; Field='name'; Kind='main'; Default=$true}
    @{Key='company'; Name='회사명'; Width=160; Field='company'; Kind='sub'; Default=$true}
    @{Key='dept'; Name='부서명'; Width=160; Field='dept'; Kind='sub'; Default=$true}
    @{Key='phone'; Name='전화'; Width=144; Field='phone'; Kind='copy'; Default=$true}
    @{Key='mail'; Name='메일'; Width=0; Field='mail'; Kind='copy'; Default=$true}
    @{Key='role'; Name='역할'; Width=136; Field='RoleName'; Kind='sub'; Default=$true}
    @{Key='note'; Name='비고'; Width=240; Field='note'; Kind='note'}
    @{Key='tickets'; Name='티켓'; Width=72; Field='Tickets'; Kind='act'}
)
function Get-WtTicketContactPage { $script:page }
function Open-WtTicketContacts($Data,[switch]$Back) {
    if (!$Back) { Push-WtTicketHistory }
    $xaml=@'
<Grid {NS} x:Name="Pages">
  <DockPanel>
    <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
      <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
      <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
      <TextBlock Text="연락처" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
      <TextBlock x:Name="CountText" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="8,2,0,0" Typography.NumeralAlignment="Tabular" AutomationProperties.LiveSetting="Polite"/>
    </DockPanel>
    <Grid DockPanel.Dock="Top" Margin="16,0,16,12">
      <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
      <Grid x:Name="SearchSlot" Width="360" VerticalAlignment="Top"/>
      <StackPanel x:Name="Tools" Grid.Column="1" Orientation="Horizontal" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Top" Margin="8,0,12,0"/>
      <WrapPanel x:Name="Conditions" Grid.Column="2" Margin="0,4,0,0"/>
    </Grid>
    <Grid Margin="16,0">
      <ScrollViewer x:Name="Across" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Disabled" HorizontalContentAlignment="Stretch" CanContentScroll="False" Focusable="False">
        <DockPanel x:Name="Table">
          <Border x:Name="Head" DockPanel.Dock="Top" Style="{DynamicResource Ticket.Head}"><Grid x:Name="Headers"/></Border>
          <ListBox x:Name="List" Style="{DynamicResource Ticket.Contacts}" AutomationProperties.Name="연락처 목록"/>
        </DockPanel>
      </ScrollViewer>
      <Grid x:Name="Empty" Margin="0,32,0,0" Visibility="Collapsed"/>
    </Grid>
  </DockPanel>
</Grid>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Data=$Data; $p.FilterField='company'
    $script:page=$p
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Add=Add-WtTicketIcon $p.Actions 0xE710 '새 연락처' '새 연락처 (N)' { Show-WtTicketContactNew }
    Add-WtTicketSearch $p '이름 · 회사명 · 부서명 · 전화 · 메일 · 역할 · 비고에서 찾습니다. (Ctrl+F)' { Update-WtTicketContactList }
    $p.Filter=Add-WtTicketIcon $p.Tools 0xE71C '필터' '필터' { Open-WtContactFilter }
    $p.Columns=Add-WtTicketIcon $p.Tools 0xE80A '컬럼' '컬럼' { Update-WtContactColumnFly; [void](Open-WtFly $script:page.ColumnFly $script:page.Columns) }
    Register-WtTicketTable $p { param($item) Show-WtContactPageEditor $script:page.Data.Contacts[$item.id] }
    $p.List.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent,[Windows.RoutedEventHandler]{ param($s,$e)
        $button=$e.OriginalSource
        if ($button.Tag -eq 'Tickets') { Show-WtTicketsOfContact $button.DataContext.id; return }
        $why=Copy-WtContactValue $button
        if ($why) { Show-WtTicketNotice $why }
    })
    Update-WtTicketContactList
    Show-WtTicketPage 'contacts' $root
    if ($p.List.Items.Count) { $p.List.SelectedIndex=0 }
    [void]$root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]{
        $list=$script:page.List
        if (!$list.IsVisible -or $script:page.Pages.IsKeyboardFocusWithin) { return }
        [void]($list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex) ?? $list).Focus()
    })
}
function Set-WtContactOptions([hashtable]$Options) {
    $result=Set-WtTicketContactPreferences @Options
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
    Update-WtTicketContactList
    $true
}
function Get-WtContactFilter {
    $saved=(Get-WtTicketContactPreferences).filter; $filter=@{}
    $roles=@(Get-WtTicketRoles $script:page.Data | ForEach-Object key)
    foreach ($key in 'company','dept','role') {
        $values=@($saved.$key | Where-Object { $null -ne $_ -and ($key -ne 'role' -or !$_ -or $_ -cin $roles) })
        if ($values.Count) { $filter[$key]=$values }
    }
    $filter
}
function Update-WtContactColumns {
    $p=$script:page; $keys=@((Get-WtTicketContactPreferences).columns)
    if ($p.ColumnSignature -ceq ($keys -join '|')) { return }
    $p.ColumnSignature=$keys -join '|'
    $columns=@(foreach ($c in $script:columns) { if ($c.Key -eq 'name' -or $c.Key -in $keys) { $c.Clone() } })
    if ('mail' -notin $keys) { $rest='note' -in $keys ? 'note' : 'name'; foreach ($c in $columns) { if ($c.Key -eq $rest) { $c.Width=0 } } }
    $p.List.ItemTemplate=New-WtRowTemplate (Set-WtTicketHeaders $p $columns { param($key) Set-WtContactSort $key }) -FromItem
}
function Set-WtContactSort([string]$Key) {
    $sort=(Get-WtTicketContactPreferences).sort
    [void](Set-WtContactOptions @{Sort=@{column=$Key; direction=($sort.column -ceq $Key -and $sort.direction -eq 'asc' ? 'desc' : 'asc')}})
}
function Update-WtTicketContactList([string]$Select) {
    $p=$script:page; $data=$p.Data; $p.Debounce.Stop()
    $broken=$data.ContactStore.State -eq 'error'
    foreach ($button in $p.Add,$p.Filter,$p.Columns) { $button.IsEnabled=!$broken; if ($broken) { $button.ToolTip='연락처를 읽지 못해서 쓸 수 없습니다.' } }
    $p.Empty.Children.Clear()
    $p.Table.Visibility=$broken ? 'Hidden' : 'Visible'
    if ($broken) {
        $retry=New-WtButton '다시 시도'
        $retry.Add_Click({ Open-WtTicketContacts (Reset-WtTicketAppData) -Back })
        [void]$p.Empty.Children.Add((New-WtEmptyState $data.ContactStore.Error @($retry)).Root); $p.Empty.Visibility='Visible'
        return
    }
    Update-WtContactColumns
    $sort=(Get-WtTicketContactPreferences).sort; $filter=Get-WtContactFilter
    $chosen=$Select ? $Select : $p.List.SelectedItem.id; $at=$p.List.SelectedIndex
    if (!$p.Counts -and ($sort.column -eq 'tickets' -or 'tickets' -in $p.VisibleColumns.Key)) { $p.Counts=Get-WtTicketContactCounts $data }
    $rows=@(Get-WtTicketContacts $data $p.Search.Text $filter $sort.column $sort.direction $p.Counts)
    $p.List.ItemsSource=$rows
    foreach ($row in $rows) { if ($row.id -ceq $chosen) { $p.List.SelectedItem=$row; break } }
    if (!$p.List.SelectedItem -and $chosen -and ($Select -or $data.Contacts[$chosen].deleted)) { $p.List.SelectedIndex=[Math]::Min([Math]::Max($at,0),$rows.Count-1) }
    if ($Select) { Set-WtTicketRowFocus $p.List -Show }
    $total=0; foreach ($contact in $data.Contacts.Values) { if (!$contact.deleted) { $total++ } }
    $p.CountText.Text=$filter.Count -or $p.Search.Text.Trim() ? "${total}명 중 $($rows.Count)명" : "${total}명"
    $p.Empty.Visibility=$rows.Count ? 'Collapsed' : 'Visible'
    if (!$rows.Count) { [void]$p.Empty.Children.Add((New-WtEmptyState ($total ? '조건에 맞는 연락처가 없습니다.' : '연락처가 없습니다.')).Root) }
    $p.Conditions.Children.Clear()
    foreach ($field in (Get-WtContactFields)) {
        if (!$filter.ContainsKey($field.Key)) { continue }
        $names=@(foreach ($value in $filter[$field.Key]) {
            if ($field.Key -eq 'dept') { $company,$dept=$value -split "`n"; $filter.company.Count -eq 1 ? $dept : "$company $dept".Trim() }
            else { $field.Names[$value] ?? ($value ? $value : '없음') }
        })
        $chip=New-WtFilterChip "$($field.Name): $($names -join ', ')" -Open
        $chip.Root.Margin='0,0,4,4'
        $chip.Open.Tag=$chip.Remove.Tag=$field.Key
        $chip.Remove.ToolTip='조건 해제'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($field.Name) 조건 해제")
        $chip.Open.Add_Click({ param($s,$e) Open-WtContactFilter $s.Tag })
        $chip.Remove.Add_Click({ param($s,$e) $next=Get-WtContactFilter; $next.Remove($s.Tag); [void](Set-WtContactOptions @{Filter=$next}) })
        [void]$p.Conditions.Children.Add($chip.Root)
    }
    Set-WtStyle $p.Filter ($filter.Count ? 'Btn.Icon.On' : 'Btn.Icon')
    Update-WtTicketSortMarks $p $sort.column $sort.direction
}
function Show-WtContactPageEditor($Contact) {
    Show-WtContactEditor $script:page.Data $Contact { param($text,$undo,$value) Show-WtTicketNotice $text $undo $value } { param($saved) Set-WtTicketViewChanged -DeferBadge; Update-WtTicketContactList $saved.id }
}
function Show-WtTicketContactNew { if ($script:page.Add.IsEnabled) { Show-WtContactPageEditor } }

# ---- 필터: 회사명 · 부서명(회사명 아래로 묶음, 조건 값은 「회사명 줄바꿈 부서명」) · 역할. 값이 없는 연락처는 「없음」이고 조건 값은 빈 글이다
function Get-WtContactFields {
    $roles=@{}; foreach ($role in (Get-WtTicketRoles $script:page.Data)) { $roles[$role.key]=$role.name }
    @{Key='company'; Name='회사명'; Names=@{}}
    @{Key='dept'; Name='부서명'; Names=@{}}
    @{Key='role'; Name='역할'; Names=$roles}
}
function Get-WtContactPlaces {
    $places=[Collections.Generic.SortedDictionary[string,object]]::new([StringComparer]::CurrentCultureIgnoreCase)
    $none=[Collections.Generic.SortedSet[string]]::new([StringComparer]::CurrentCultureIgnoreCase); $blank=$false
    foreach ($contact in $script:page.Data.Contacts.Values) {
        if ($contact.deleted) { continue }
        if ($contact.company) {
            if (!$places.ContainsKey($contact.company)) { $places[$contact.company]=[Collections.Generic.SortedSet[string]]::new([StringComparer]::CurrentCultureIgnoreCase) }
            $depts=$places[$contact.company]
        } else { $blank=$true; $depts=$none }
        if ($contact.dept) { [void]$depts.Add($contact.dept) }
    }
    foreach ($company in $places.Keys) { @{Value=$company; Name=$company; Depts=$places[$company]} }
    if ($blank) { @{Value=''; Name='없음'; Depts=$none} }
}
function Get-WtContactChoices([string]$Field,[hashtable]$Filter) {
    $line={ param($text,$value,$group) [pscustomobject]@{Text=$text; Value=$value; Group=[bool]$group; On=(!$group -and $value -in $Filter[$Field])} }
    switch ($Field) {
        company { foreach ($place in (Get-WtContactPlaces)) { & $line $place.Name $place.Value } }
        dept {
            foreach ($place in (Get-WtContactPlaces)) {
                if (!$place.Depts.Count -or ($Filter.ContainsKey('company') -and $place.Value -notin $Filter.company)) { continue }
                & $line $place.Name '' $true
                foreach ($dept in $place.Depts) { & $line $dept "$($place.Value)`n$dept" }
            }
        }
        role { foreach ($role in (Get-WtTicketRoles $script:page.Data)) { & $line $role.name $role.key }; & $line '없음' '' }
    }
}
function Open-WtContactFilter([string]$Field) {
    $p=$script:page
    if (!$p.FilterFly) {
        $p.FilterRight=[Windows.Controls.ItemsControl]::new(); Set-WtStyle $p.FilterRight 'Fly.Checks'
        New-WtTicketFilterFly $p $p.FilterRight { if (Set-WtContactOptions @{Filter=@{}}) { Update-WtContactFilterFly } }
        $p.FilterRight.AddHandler([Windows.Controls.Primitives.ButtonBase]::ClickEvent,[Windows.RoutedEventHandler]{ param($s,$e) Set-WtContactFilterChoice $e.OriginalSource.DataContext ([bool]$e.OriginalSource.IsChecked) })
    }
    $same=$p.FilterFly.IsOpen -and (!$Field -or $Field -ceq $p.FilterField)
    if ($Field) { $p.FilterField=$Field }
    Update-WtContactFilterFly
    if ($p.FilterFly.IsOpen -and !$same) { return }
    [void](Open-WtFly $p.FilterFly $p.Filter)
}
function Update-WtContactFilterFly([switch]$CountsOnly) {
    $p=$script:page; $filter=Get-WtContactFilter
    Set-WtTicketFilterLeft $p @(Get-WtContactFields) $filter $p.FilterField { param($key) $script:page.FilterField=$key; Update-WtContactFilterFly }
    if (!$CountsOnly) { $p.FilterRight.ItemsSource=@(Get-WtContactChoices $p.FilterField $filter) }
}
function Set-WtContactFilterChoice($Choice,[bool]$On) {
    $p=$script:page; $field=$p.FilterField; $next=Get-WtContactFilter
    $next[$field]=@(@($next[$field] | Where-Object { $null -ne $_ -and $_ -ine $Choice.Value }) + @(if ($On) { $Choice.Value }))
    if ($next.company.Count -and $next.dept.Count) { $next.dept=@($next.dept | Where-Object { ($_ -split "`n")[0] -in $next.company }) }
    foreach ($key in @($next.Keys)) { if (!$next[$key].Count) { $next.Remove($key) } }
    if (!(Set-WtContactOptions @{Filter=$next})) { return }
    $Choice.On=$On   # 스크롤로 다시 만든 줄도 지금 값을 보인다
    Update-WtContactFilterFly -CountsOnly
}

# ---- 컬럼: 이름은 늘 보이므로 여기에 없다
function Test-WtContactDefaultColumns {
    $keys=@((Get-WtTicketContactPreferences).columns)
    foreach ($c in $script:columns) { if ($c.Key -ne 'name' -and [bool]$c.Default -ne ($c.Key -in $keys)) { return $false } }
    $true
}
function Update-WtContactColumnFly {
    Set-WtTicketColumnFly $script:page @($script:columns | Where-Object Key -ne 'name') (Get-WtTicketContactPreferences).columns (Test-WtContactDefaultColumns) {
        param($key,$on)
        $keys=@(@((Get-WtTicketContactPreferences).columns | Where-Object { $_ -cne $key }) + @(if ($on) { $key }))
        if (Set-WtContactOptions @{Columns=$keys}) { $script:page.ColumnReset.IsEnabled=!(Test-WtContactDefaultColumns) }
    } { if (Set-WtContactOptions @{Columns=@($script:columns | Where-Object Default | ForEach-Object Key)}) { Update-WtContactColumnFly } }
}

Export-ModuleMember -Function Get-WtPersonRole, New-WtRolePicker, Open-WtRolePicker, New-WtPersonFinder, New-WtContactCard, Open-WtContactCard, New-WtContactEditor, Show-WtContactEditor, Remove-WtTicketContact,
    Get-WtTicketContactPage, Open-WtTicketContacts, Update-WtTicketContactList, Show-WtTicketContactNew
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketPeople.psm1 끝 ----

# ---- addons\tickets\TicketReply.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketReply' -ScriptBlock {
# 응답 폼 페이지: 왼쪽은 넣는 것(값 표와 대장의 값, 또는 원문), 오른쪽은 나오는 것(작업, 메일). 일하는 순서대로 위에서 아래로 복사한다.
# 티켓에서 열면 티켓의 칸으로 저절로 채우고 쓴 값은 그 티켓에 남는다. 티켓 없이 열면 앱을 끌 때까지만 남는다.
# 오른쪽은 복사할 글을 만드는 함수(ConvertTo-WtTicketReply)가 준 조각을 그대로 그린다. 그래서 보이는 것과 복사되는 것이 늘 같다.
# 다른 탭의 대장은 이름으로만 안다(Get-WtValueSource). 폼이 그 이름을 하나라도 쓸 때만 고르는 칸이 나온다.
$ErrorActionPreference='Stop'
$script:reply=$null   # 떠 있는 페이지
$script:copied=@{}    # 복사한 것: 티켓/폼 → @{ 줄의 Key = 복사한 글 }. 값을 고쳐 글이 달라지면 그 줄의 체크만 풀린다. 앱을 끄면 사라진다
$script:setClipboardData={ param($Data) [Windows.Clipboard]::SetDataObject($Data,$true) }   # 검사가 바꿔 끼운다
$script:setClipboardText={ param($Text) [Windows.Clipboard]::SetText($Text) }
$script:bodyKey='본문'

function Open-WtTicketReplyPage($Data,[string]$Id,[string]$FormId,[switch]$Stay) {
    if (!$Stay) { Push-WtTicketHistory }
    $xaml=@'
<DockPanel {NS}>
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,16,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="8,0,0,0"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock x:Name="Title" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center" TextWrapping="NoWrap" TextTrimming="CharacterEllipsis"/>
  </DockPanel>
  <Grid x:Name="Body">
    <Grid.ColumnDefinitions><ColumnDefinition Width="45*" MinWidth="320" MaxWidth="560"/><ColumnDefinition Width="55*"/></Grid.ColumnDefinitions>
    <Border x:Name="Side" Style="{DynamicResource Reply.Side}">
      <DockPanel Margin="52,4,0,0">
        <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Section.Head}" Margin="0,0,20,0">
          <StackPanel x:Name="FormActions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center" Margin="8,0,-5,0"/>
          <Button x:Name="FormName" Style="{DynamicResource Reply.Name}" ToolTip="다른 응답 폼 고르기"/>
        </DockPanel>
        <Grid>
          <ScrollViewer x:Name="ValuePane" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False">
            <StackPanel Style="{DynamicResource Reply.Values}">
              <Border x:Name="SheetBox" Style="{DynamicResource Reply.Sheet}"><StackPanel x:Name="Sheet"/></Border>
              <TextBlock x:Name="NoValues" Text="채울 값이 없습니다." Style="{DynamicResource T.CaptionMuted}" Margin="0,12,0,0"/>
              <TextBlock x:Name="GapText" Style="{DynamicResource T.Error}" Margin="0,8,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Assertive"/>
              <StackPanel x:Name="Ledgers"/>
            </StackPanel>
          </ScrollViewer>
          <DockPanel x:Name="SourcePane" Margin="0,0,20,16" Visibility="Collapsed">
            <DockPanel DockPanel.Dock="Top" Height="28" Margin="0,4,0,4">
              <StackPanel x:Name="GuideSlot" DockPanel.Dock="Right" Orientation="Horizontal" Margin="4,0,-5,0"/>
              <StackPanel x:Name="Tools" Orientation="Horizontal" Margin="-5,0,0,0"/>
            </DockPanel>
            <TextBlock x:Name="BadText" DockPanel.Dock="Bottom" Style="{DynamicResource T.Error}" Margin="0,4,0,0" Visibility="Collapsed" AutomationProperties.LiveSetting="Polite"/>
            <Grid><Canvas x:Name="Marks" ClipToBounds="True" IsHitTestVisible="False" Margin="1"/><TextBox x:Name="Source" Style="{DynamicResource Reply.Source}" Background="Transparent" AutomationProperties.Name="응답 폼 원문"/></Grid>
          </DockPanel>
        </Grid>
      </DockPanel>
    </Border>
    <Grid x:Name="Out" Grid.Column="1">
      <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition/></Grid.RowDefinitions>
      <ScrollViewer x:Name="RowPane" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" Focusable="False"><StackPanel x:Name="Rows" Margin="24,4,16,0"/></ScrollViewer>
      <RichTextBox x:Name="Paper" Grid.Row="1" Style="{DynamicResource Mail.Page}" AutomationProperties.Name="메일 미리보기"/>
    </Grid>
  </Grid>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $r=Get-WtNamedElements $root $xaml
    $r.Root=$root; $r.Data=$Data; $r.Id=$Id; $r.FormId=$FormId; $r.Focus=''; $r.Editing=$false; $r.Cells=[ordered]@{}; $r.Picks=@{}; $r.Slots=@{}; $r.RowKeys=''; $r.Files=@{}; $r.Narrow=$false
    $script:reply=$r
    $r.Back=Add-WtTicketBackButton $r.BackSlot
    if ($Id) { $r.Number=New-WtTicketNumberText; $r.Number.Text=$Id; [void]$r.BackSlot.Children.Add($r.Number) }
    $r.Title.Text=$r.Title.ToolTip=$Id ? $Data.Rows[$Id].title : '응답 폼'
    $r.Actions.Tag=[double]8
    $r.Keep=New-WtButton '기록으로 남기기' -ToolTip ($Id ? '완성된 글을 이 티켓의 기록에 첨부합니다.' : '티켓에서 열면 쓸 수 있습니다.')
    $r.Keep.IsEnabled=[bool]$Id
    $r.Keep.Add_Click({ Save-WtTicketReplyRecord })
    $r.Copy=New-WtButton '본문 복사' Primary 0xE8C8 '서식을 그대로 Outlook에 붙입니다. (Ctrl+Enter)'
    [Windows.Automation.AutomationProperties]::SetName($r.Copy,'본문 복사')
    $r.Copy.Add_Click({ Copy-WtTicketReplyBody })
    [void](Add-WtChild $r.Actions $r.Keep); [void](Add-WtChild $r.Actions $r.Copy)

    $actions=@{Actions=$r.FormActions}; $r.FormActions.Tag=[double]4
    $r.Saved=New-WtText '' 'T.CaptionMuted'; $r.Saved.VerticalAlignment='Center'; $r.Saved.Visibility='Collapsed'; [void](Add-WtChild $r.FormActions $r.Saved)
    $r.Clear=Add-WtSectionAction $actions '값 비우기' { Clear-WtTicketReplyValues } $null '이 폼에 직접 쓴 값을 모두 비웁니다.' -Muted
    $r.EditLink=Add-WtSectionAction $actions '본문 편집' { Switch-WtTicketReplyEdit }
    $r.FormName.Add_Click({ Open-WtTicketReplyMenu })
    $r.FormName.Add_ContextMenuOpening({ param($s,$e) $e.Handled=$true; Open-WtTicketReplyMenu })
    Initialize-WtTicketReplyTools

    $r.Timer=New-WtPollTimer { [void](Save-WtTicketReplyPending) }
    $r.Timer.Interval=[TimeSpan]::FromMilliseconds(600)
    $r.OutTimer=New-WtPollTimer { Complete-WtTicketReplyOutput }
    $r.OutTimer.Interval=[TimeSpan]::FromMilliseconds(100)
    $r.Source.Add_TextChanged({
        $x=$script:reply
        if ($x.Loading -or !$x.Editing) { return }
        $x.Text=$x.Source.Text -replace '\r\n',"`n"
        $x.SourceDirty=$true; $x.Saved.Text='저장 중…'; $x.Timer.Stop(); $x.Timer.Start()
        $x.OutTimer.Stop(); $x.OutTimer.Start()
        Request-WtTicketReplyMarks
    })
    $r.Source.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent,[Windows.Controls.ScrollChangedEventHandler]{ Update-WtTicketReplyMarks })
    $r.Source.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'B' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; Add-WtTicketReplyText '**' '**' '굵은 글' } })
    $r.Out.Add_SizeChanged({ param($s,$e)
        $x=$script:reply; $x.RowPane.MaxHeight=[Math]::Max(120,$s.ActualHeight-160)
        if (!$e.WidthChanged -or !$x.Made) { return }
        if ($e.PreviousSize.Width) { $x.OutTimer.Stop(); $x.OutTimer.Start() } else { Update-WtTicketReplyMail }
    })
    $r.Body.Add_SizeChanged({ param($s,$e)
        $narrow=$s.ActualWidth -lt 1144   # 창 폭 1200: 줄 끝의 덧글을 인원만으로 줄인다
        if ($narrow -ne $script:reply.Narrow) { $script:reply.Narrow=$narrow; if ($script:reply.Form) { Update-WtTicketReplyRows } }
    })
    Read-WtTicketReply
    Show-WtTicketPage 'reply' $root $(if ($r.Cells.Count) { @($r.Cells.Values)[0].Box } else { $r.FormName })
}

function Invoke-WtTicketReplyLoad([scriptblock]$Work) {
    $lazy=@(Get-WtValueSource | Where-Object {
        if ($_.PartId) { (Get-WtPart $_.Parent $_.PartId).Lazy } else { (Get-WtAddon -Id $_.Parent).Lazy }
    }).Count
    if (!$lazy) { return (& $Work) }
    $before=[Windows.Input.Mouse]::OverrideCursor
    [Windows.Input.Mouse]::OverrideCursor=[Windows.Input.Cursors]::Wait
    try { & $Work } finally { [Windows.Input.Mouse]::OverrideCursor=$before }
}
function Read-WtTicketReply {
    $r=$script:reply
    if ($r.Failure) { $r.Root.Children.Remove($r.Failure); $r.Failure=$null; $r.Body.Visibility='Visible' }
    $problem=''; $result=$null
    try { $result=Invoke-WtTicketReplyLoad { $x=Get-WtTicketReply $r.Data $r.FormId $r.Id; if (!$x -and $r.FormId) { $x=Get-WtTicketReply $r.Data '' $r.Id }; $x } } catch { $problem=$_.Exception.Message }
    $r.Copy.IsEnabled=[bool]$result; $r.Keep.IsEnabled=$result -and $r.Id
    if (!$result) {
        $add=New-WtButton '새 응답 폼'; $add.Add_Click({ Add-WtTicketReplyForm })
        $r.Failure=(New-WtEmptyState ($problem ? $problem : '응답 폼이 없습니다.') @($problem ? @() : $add)).Root
        $r.Body.Visibility='Collapsed'; [void]$r.Root.Children.Add($r.Failure); $r.Form=$null
        return
    }
    $r.Form=$result.Form; $r.FormId=$result.Form.id; $r.Text=[string]$result.Form.body
    $r.Manual=$result.Manual; $r.Values=$result.Values; $r.Sources=@($result.Sources); $r.Names=$result.Names; $r.Optional=$result.Optional
    $r.Blank=[Collections.Generic.List[string]]::new([string[]]@($result.Blank | Where-Object { $_ }))
    $r.ValuesDirty=$r.SourceDirty=$false
    $key="$($r.Id)/$($r.FormId)"; if (!$script:copied[$key]) { $script:copied[$key]=@{} }; $r.Done=$script:copied[$key]
    if ($r.Data.Preferences.LastReply -cne $r.FormId) { [void](Set-WtTicketPreferences $r.Data -LastReply $r.FormId) }
    $line=New-WtStack Horizontal 8
    $name=New-WtText $r.Form.name 'T.Strong'; $name.TextWrapping='NoWrap'; $name.TextTrimming='CharacterEllipsis'; $name.MaxWidth=240
    $arrow=New-WtIcon 0xE70D; Set-WtStyle $arrow 'Line.Glyph'
    [void](Add-WtChild $line $name); [void](Add-WtChild $line $arrow)
    $r.FormName.Content=$line
    [Windows.Automation.AutomationProperties]::SetName($r.FormName,"$($r.Form.name), 다른 응답 폼 고르기")
    if ($r.Editing) { Set-WtTicketReplyEditor }
    Update-WtTicketReplySheet
    Update-WtTicketReplyOutput $result
}
function Update-WtTicketReplyView { if ($script:reply.Form -and (Save-WtTicketReplyPending)) { Read-WtTicketReply } }

# ---- 값 표: 폼에 처음 나온 순서대로 한 줄씩. 대장이 주는 이름은 그 대장의 표에 모은다
function Test-WtTicketReplyGap([string]$Name) { $r=$script:reply; $Name -cnotin $r.Blank -and $Name -notin $r.Optional -and !([string]$r.Values[$Name]).Trim() }
function Update-WtTicketReplySheet {
    $r=$script:reply
    $r.Sheet.Children.Clear(); $r.Ledgers.Children.Clear(); $r.Cells=[ordered]@{}; $r.Picks=@{}
    $theirs=@{}; foreach ($source in $r.Sources) { foreach ($name in $source.Names) { $theirs[$name]=$source } }
    foreach ($name in $r.Names) { if (!$theirs[$name]) { Add-WtTicketReplyCell $r.Sheet $name } }
    $r.SheetBox.Visibility=$r.Sheet.Children.Count ? 'Visible' : 'Collapsed'
    foreach ($source in $r.Sources) { Add-WtTicketReplyLedger $source }
    $r.NoValues.Visibility=$r.Cells.Count ? 'Collapsed' : 'Visible'
    $r.GapText.Visibility='Collapsed'
    Update-WtTicketReplyCells
}
function Add-WtTicketReplyCell($Panel,[string]$Name,$Source) {
    $r=$script:reply
    $row=[Windows.Controls.Border]::new(); Set-WtStyle $row ($Panel.Children.Count ? 'Reply.Row' : 'Reply.RowFirst')
    $dock=[Windows.Controls.DockPanel]::new()
    $label=[Windows.Controls.Border]::new(); Set-WtStyle $label ($Source.Key ? 'Reply.LabelBare' : 'Reply.Label')
    $label.Child=New-WtText $Name 'Reply.LabelText'; $label.ToolTip=$Name.Length -gt 7 ? $Name : $null
    [Windows.Controls.DockPanel]::SetDock($label,'Left'); [void]$dock.Children.Add($label)
    $slot=[Windows.Controls.Grid]::new()
    $box=[Windows.Controls.TextBox]::new(); $box.Text=[string]$r.Values[$Name]; $box.Tag=$Name
    [Windows.Automation.AutomationProperties]::SetName($box,$Name)
    $box.Add_TextChanged({ param($s,$e) if (!$script:reply.Loading) { Set-WtTicketReplyValue $s.Tag $s.Text } })
    $box.Add_GotKeyboardFocus({ param($s,$e) Set-WtTicketReplyFocus $s.Tag })
    $box.Add_PreviewKeyDown({ param($s,$e)
        if ($e.Key -ne 'Return' -or [int](Get-WtKeyModifiers)) { return }
        $e.Handled=$true
        $names=@(foreach ($key in $script:reply.Cells.Keys) { if ($key -ceq $s.Tag -or !$script:reply.Cells[$key].Box.IsReadOnly) { $key } })
        $next=$names[([array]::IndexOf($names,[string]$s.Tag)+1) % $names.Count]
        [void](Set-WtInputFocus $script:reply.Cells[$next].Box)
    })
    $hint=New-WtText '' 'T.CaptionMuted'; $hint.Margin='12,0'; $hint.VerticalAlignment='Center'; $hint.IsHitTestVisible=$false
    $act=New-WtButton ''; $act.Tag=@{Name=$Name; Do=''}
    $act.Add_Click({ param($s,$e) Invoke-WtTicketReplyCell $s.Tag.Name $s.Tag.Do })
    foreach ($element in $box,$hint,$act) { [void]$slot.Children.Add($element) }
    [void]$dock.Children.Add($slot); $row.Child=$dock
    [void]$Panel.Children.Add($row)
    $r.Cells[$Name]=@{Row=$row; Box=$box; Skip=$act; Hint=$hint; Source=$Source; Look=''}
}
function Add-WtTicketReplyLedger($Source) {
    $r=$script:reply
    $xaml=@'
<Grid {NS} Margin="0,20,0,0" Height="{DynamicResource F.Height.Control}">
  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="0.01*"/><ColumnDefinition Width="240*" MaxWidth="240"/></Grid.ColumnDefinitions>
  <StackPanel Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,12,0"><TextBlock x:Name="Title" Style="{DynamicResource T.Strong}" TextWrapping="NoWrap"/><TextBlock x:Name="Note" Style="{DynamicResource T.CaptionMuted}" Margin="8,0,0,0" VerticalAlignment="Center"/></StackPanel>
  <Button x:Name="Pick" Grid.Column="2" Style="{DynamicResource Reply.Pick}"/>
</Grid>
'@
    $head=ConvertFrom-WtXaml $xaml; $parts=Get-WtNamedElements $head $xaml; $pick=$parts.Pick
    $parts.Title.Text=$Source.Name; $parts.Note.Text=$Source.Key ? '읽기 전용' : ''
    $text=New-WtText ($Source.Key ? $Source.Title : "$($Source.Item) 고르기") 'Share.Line'
    if (!$Source.Key) { Set-WtResource $text Foreground 'B.Text.Tertiary' }
    $pick.Content=$text; $pick.Tag=$Source.Id
    [Windows.Automation.AutomationProperties]::SetName($pick,"$($Source.Name)에서 불러올 $($Source.Item)$($Source.Key ? ": $($Source.Title)" : '')")
    $pick.Add_Click({ param($s,$e) Open-WtTicketReplyPicker $s })
    [void]$r.Ledgers.Children.Add($head)
    if ($Source.Error) { $why=New-WtText $Source.Error 'T.Error'; $why.Margin='0,4,0,0'; [void]$r.Ledgers.Children.Add($why) }
    $box=[Windows.Controls.Border]::new(); Set-WtStyle $box ($Source.Key ? 'Reply.Auto' : 'Reply.Sheet')
    if (!$Source.Key) { $box.Margin='0,8,0,0' }
    $box.Child=New-WtStack; [void]$r.Ledgers.Children.Add($box)
    foreach ($name in $Source.Names) { Add-WtTicketReplyCell $box.Child $name $Source }
    $r.Picks[$Source.Id]=@{Button=$pick; Source=$Source; Note=$parts.Note; Box=$box}
}
function Get-WtTicketReplyState([string]$Name) {
    $r=$script:reply; $source=$r.Cells[$Name].Source
    if ($Name -cin $r.Blank) { return 'blank' }
    if ($source.Key -and ([string]$source.Values[$Name]).Trim()) { return ($r.Manual.ContainsKey($Name) ? 'own' : 'given') }
    if (Test-WtTicketReplyGap $Name) { return 'gap' }
    ([string]$r.Values[$Name]).Trim() ? '' : 'empty'
}
function Update-WtTicketReplyCell([string]$Name) {
    $r=$script:reply; $cell=$r.Cells[$Name]; $state=Get-WtTicketReplyState $Name
    $look=$state+([bool]$cell.Box.Text)
    if ($cell.Look -ceq $look) { return }
    $cell.Look=$look
    $waits=$cell.Source -and !$cell.Source.Key
    Set-WtStyle $cell.Box $(if ($state -eq 'given') { 'Reply.Given' } elseif ($state -eq 'gap' -and !$waits) { 'Reply.Gap' } elseif ($cell.Source.Key) { 'Reply.Own' } else { 'Reply.Value' })
    $cell.Box.IsReadOnly=$state -eq 'given'
    $act=switch ($state) { given { '바꾸기','own','이 응답에서만 바꿉니다. 대장은 그대로입니다.' } own { '되돌리기','give','대장의 값으로 되돌립니다.' } blank { '되돌리기','fill',$null } gap { '비워 두기','skip',$null } }
    $cell.Skip.Visibility=$act ? 'Visible' : 'Collapsed'
    if ($act) {
        Set-WtStyle $cell.Skip ($state -eq 'own' ? 'Reply.Keep' : 'Reply.Skip')
        $cell.Skip.Content=$act[0]; $cell.Skip.Tag.Do=$act[1]; $cell.Skip.ToolTip=$act[2]
        [Windows.Automation.AutomationProperties]::SetName($cell.Skip,"$Name $($act[0])")
    }
    $cell.Hint.Text=$state -eq 'blank' ? '비워 둠' : ($Name -in $r.Optional ? '없으면 비움' : '')
    $cell.Hint.Visibility=$cell.Hint.Text -and !$cell.Box.Text ? 'Visible' : 'Collapsed'
}
function Update-WtTicketReplyCells([string]$Changed) {
    $r=$script:reply
    if ($Changed) { Update-WtTicketReplyCell $Changed }
    else { foreach ($name in $r.Cells.Keys) { Update-WtTicketReplyCell $name } }
    foreach ($pick in $r.Picks.Values) {
        if ($Changed -and $pick.Source -ne $r.Cells[$Changed].Source) { continue }
        $gap=!$pick.Source.Key -and $pick.Source.Names.Where({ Test-WtTicketReplyGap $_ }, 'First').Count
        Set-WtStyle $pick.Button ($gap ? 'Reply.Pick.Gap' : 'Reply.Pick')
    }
    $r.Clear.Visibility=!$r.Editing -and $r.Manual.Values.Where({ ([string]$_).Trim() }, 'First').Count ? 'Visible' : 'Collapsed'
}
function Start-WtTicketReplySave { $r=$script:reply; $r.ValuesDirty=$true; $r.Timer.Stop(); $r.Timer.Start(); $r.GapText.Visibility='Collapsed' }
function Set-WtTicketReplyFocus([string]$Name) { $r=$script:reply; if ($r.Focus -cne $Name) { $r.Focus=$Name; Update-WtTicketReplyRows; Update-WtTicketReplyMail } }
function Set-WtTicketReplyValue([string]$Name,[string]$Text) {
    $r=$script:reply
    if ([string]$r.Values[$Name] -ceq $Text) { return }
    $r.Values[$Name]=$r.Manual[$Name]=$Text
    [void]$r.Blank.Remove($Name)
    Start-WtTicketReplySave
    Update-WtTicketReplyCells $Name
    $r.OutTimer.Stop(); $r.OutTimer.Start()
}
function Invoke-WtTicketReplyCell([string]$Name,[string]$Do) {
    $r=$script:reply; $cell=$r.Cells[$Name]; $focus=$cell.Box
    switch ($Do) {
        skip { $r.Blank.Add($Name) }
        fill { [void]$r.Blank.Remove($Name) }
        own { $r.Manual[$Name]=[string]$r.Values[$Name] }
        give {
            [void]$r.Manual.Remove($Name); $r.Values[$Name]=[string]$cell.Source.Values[$Name]
            $r.Loading=$true; try { $cell.Box.Text=$r.Values[$Name] } finally { $r.Loading=$false }
        }
    }
    Start-WtTicketReplySave
    Update-WtTicketReplyCells
    Update-WtTicketReplyOutput
    if ($Do -eq 'skip') { foreach ($key in $r.Cells.Keys) { if ((Get-WtTicketReplyState $key) -eq 'gap') { $focus=$r.Cells[$key].Box; break } } }
    [void]$focus.Focus()
    if ($Do -eq 'own') { $focus.SelectAll() }
}
function Clear-WtTicketReplyValues {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $old=@{Id=$r.Id; FormId=$r.FormId; Manual=$r.Manual.Clone(); Blank=$r.Blank.ToArray()}
    $result=Set-WtTicketReplyValues $r.Data $r.FormId -Id $r.Id
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Read-WtTicketReply
    if ($r.Cells.Count) { [void]@($r.Cells.Values)[0].Box.Focus() }
    Show-WtTicketNotice '쓴 값을 비웠습니다.' {
        param($old)
        $r=$script:reply
        $result=Set-WtTicketReplyValues $r.Data $old.FormId -Values $old.Manual -Blank $old.Blank -Id $old.Id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        if ($r.Id -ceq $old.Id -and $r.FormId -ceq $old.FormId) { $r.ValuesDirty=$false; Read-WtTicketReply }
    } $old
}

# ---- 대장에서 고르기: 치면 바로 좁혀지고 Enter로 고른다
function Open-WtTicketReplyPicker($Button) {
    $r=$script:reply
    $source=@(Get-WtValueSource | Where-Object Id -CEQ $Button.Tag)[0]
    if (!$source) { Update-WtTicketReplyView; return }
    if (!$r.PickFly) {
        $body=New-WtStack
        $find=New-WtSearchBox '찾기'; [Windows.Automation.AutomationProperties]::SetName($find.Box,'찾기'); [void]$body.Children.Add($find.Root)
        $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'Reply.Choices'; [void]$body.Children.Add($list)
        $none=New-WtText '' 'T.Sub'; $none.Margin='12,12,12,12'; [void]$body.Children.Add($none)
        $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'
        $drop=New-WtFlyItem '선택 안 함'
        foreach ($part in $line,$drop) { [void]$body.Children.Add($part) }
        $fly=New-WtFly $r.Body $body 336
        $fly.First=$find.Box
        $r.PickFly=$fly; $r.PickBox=$find.Box; $r.PickList=$list; $r.PickNone=$none; $r.PickLine=$line; $r.PickDrop=$drop
        $find.Box.Add_TextChanged({ if ($script:reply.PickFly.IsOpen) { Update-WtTicketReplyPicker } })
        $find.Box.Add_PreviewKeyDown({ param($s,$e)
            $list=$script:reply.PickList
            switch ([string]$e.Key) {
                Down { Step-WtTicketReplyPicker 1 }
                Up { Step-WtTicketReplyPicker -1 }
                Return { if ($list.SelectedItem) { Complete-WtTicketReplyPicker $list.SelectedItem.Key } }
                default { return }
            }
            $e.Handled=$true
        })
        $list.Add_PreviewMouseLeftButtonUp({ param($s,$e)
            $row=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
            if ($row -isnot [Windows.Controls.ListBoxItem] -or $row.Content.Head) { return }
            $e.Handled=$true; Complete-WtTicketReplyPicker $row.Content.Key
        })
        $drop.Add_Click({ Complete-WtTicketReplyPicker '' })
    }
    $r.PickSource=$source; $r.PickKey=[string]$r.Picks[$source.Id].Source.Key
    [Windows.Automation.AutomationProperties]::SetName($r.PickList,$source.Name)
    $r.PickBox.Text=''
    $r.PickDrop.Visibility=$r.PickLine.Visibility=$r.PickKey ? 'Visible' : 'Collapsed'
    Update-WtTicketReplyPicker
    [void](Open-WtFly $r.PickFly $Button -Right)
}
function Update-WtTicketReplyPicker {
    $r=$script:reply; $text=$r.PickBox.Text.Trim(); $why=''
    try { $hits=@(Invoke-WtTicketReplyLoad { & $r.PickSource.Find $text }) } catch { $hits=@(); $why=$_.Exception.Message }
    $group=$null; $at=-1; $rows=[Collections.Generic.List[object]]::new()
    foreach ($hit in $hits) {
        if ($hit.Group -cne $group) { $group=[string]$hit.Group; if ($group) { $rows.Add([pscustomobject]@{Head=$true;Title=$group;Sub='';Key=''}) } }
        if ($at -lt 0 -or $hit.Key -ceq $r.PickKey) { $at=$rows.Count }
        $rows.Add([pscustomobject]@{Head=$false;Title=[string]$hit.Title;Sub=[string]$hit.Sub;Key=[string]$hit.Key})
    }
    $r.PickList.ItemsSource=$rows.ToArray()
    $r.PickList.SelectedIndex=$at
    $r.PickList.Visibility=$hits.Count ? 'Visible' : 'Collapsed'
    $r.PickNone.Text=if ($why) { $why } elseif ($text) { "찾은 $(Join-WtTicketReplyParticle $r.PickSource.Item '이' '가') 없습니다." } else { "$(Join-WtTicketReplyParticle $r.PickSource.Name '이' '가') 비어 있습니다." }
    $r.PickNone.Visibility=$hits.Count ? 'Collapsed' : 'Visible'
    if ($at -ge 0) { $r.PickList.ScrollIntoView($r.PickList.SelectedItem) }
}
function Join-WtTicketReplyParticle([string]$Text,[string]$Closed,[string]$Open) { $code=$Text ? [int]$Text[-1]-0xAC00 : -1; $Text+($code -ge 0 -and $code -lt 11172 -and $code % 28 ? $Closed : $Open) }
function Step-WtTicketReplyPicker([int]$Step) {
    $list=$script:reply.PickList
    for ($i=$list.SelectedIndex+$Step; $i -ge 0 -and $i -lt $list.Items.Count; $i+=$Step) { if (!$list.Items[$i].Head) { $list.SelectedIndex=$i; $list.ScrollIntoView($list.Items[$i]); return } }
}
function Complete-WtTicketReplyPicker([string]$Key) {
    $r=$script:reply; $source=$r.PickSource
    Close-WtFly $r.PickFly
    if ($Key -cne $r.PickKey) {
        if (!(Save-WtTicketReplyPending)) { return }
        $result=Invoke-WtTicketReplyLoad { Set-WtTicketReplySource $r.Data $source.Id $Key $r.Id }
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Read-WtTicketReply
        if ($result.Value.Cleared) {
            Show-WtTicketNotice "직접 쓴 값 $($result.Value.Cleared)개를 $($source.Name)의 값으로 바꿨습니다." {
                param($undo)
                $back=Restore-WtTicketReplySource $script:reply.Data $undo
                if (!$back.Success) { Show-WtTicketNotice $back.Reason; return }
                Read-WtTicketReply
            } $result.Value.Undo
        }
    }
    if ($r.Picks[$source.Id]) { [void]$r.Picks[$source.Id].Button.Focus() }
}

# ---- 나오는 것: 작업과 메일의 줄, 본문 미리보기
function Complete-WtTicketReplyOutput { if ($script:reply.OutTimer.IsEnabled) { Update-WtTicketReplyOutput } }
function Update-WtTicketReplyOutput($Made) {
    $r=$script:reply
    $r.OutTimer.Stop()
    if (!$r.Form) { return }
    $r.Made=$Made ?? (ConvertTo-WtTicketReply $r.Text $r.Values $r.Blank.ToArray())
    if ($r.Editing) {
        $bad=@($r.Made.Errors)
        $r.BadText.Text=$bad.Count -gt 1 ? "$($bad[0].Message) 외 $($bad.Count-1)곳" : [string]$bad[0].Message
        $r.BadText.Visibility=$bad.Count ? 'Visible' : 'Collapsed'
    }
    Update-WtTicketReplyRows
    Update-WtTicketReplyMail
    if (!$r.SourceDirty -and !$r.ValuesDirty) { Test-WtTicketReplyFiles }
}
function Test-WtTicketReplyDone([string]$Key) {
    $r=$script:reply; $now=$Key -ceq $script:bodyKey ? $r.Made.Html : (@($r.Made.Rows | Where-Object Key -CEQ $Key)[0]).Text
    [bool]$now -and $r.Done[$Key] -ceq $now
}
function New-WtTicketReplyRow($Row) {
    $xaml=@'
<Border {NS} Style="{DynamicResource Copy.Row}">
  <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="96"/><ColumnDefinition/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
    <Border x:Name="LabelBox"><TextBlock x:Name="Label"/></Border>
    <ScrollViewer Grid.Column="1" Style="{DynamicResource Copy.Scroll}"><TextBlock x:Name="Text"/></ScrollViewer>
    <TextBlock x:Name="Note" Grid.Column="2"/>
    <StackPanel Grid.Column="3" Orientation="Horizontal" Margin="4,0,0,0">
      <Button x:Name="Reveal" Style="{DynamicResource Copy.Button}" ToolTip="폴더에서 보기" AutomationProperties.Name="첨부 파일을 폴더에서 보기" Visibility="Collapsed"><TextBlock Style="{DynamicResource T.Icon}" FontSize="14" Text="&#xE838;"/></Button>
      <Button x:Name="Copy" ToolTipService.ShowOnDisabled="True"><TextBlock x:Name="Glyph" Style="{DynamicResource T.Icon}" FontSize="14"/></Button>
    </StackPanel>
  </Grid>
</Border>
'@
    $root=ConvertFrom-WtXaml $xaml
    $slot=Get-WtNamedElements $root $xaml
    $slot.Root=$root; $slot.Sig=''
    Set-WtStyle $slot.Text ($Row.Kind -eq 'work' ? 'Copy.Code' : 'Copy.Text')
    $slot.Copy.Tag=$Row.Key
    $slot.Copy.Add_Click({ param($s,$e) Copy-WtTicketReplyPart $s.Tag })
    if ($Row.Kind -eq 'files') {
        $slot.Reveal.Visibility='Visible'
        $slot.Reveal.Add_Click({ $row=@($script:reply.Made.Rows | Where-Object Kind -EQ files)[0]; if ($row.Files.Count) { Open-WtPath $row.Files[0] -Reveal -NotFound "첨부 파일을 찾지 못했습니다.`n$($row.Files[0])" } })
    }
    $slot
}
function Update-WtTicketReplyRows {
    $r=$script:reply; $rows=@($r.Made.Rows)
    $keys=@($rows | ForEach-Object { "$($_.Kind):$($_.Key)" }) -join '|'
    if ($keys -cne $r.RowKeys) {
        $r.RowKeys=$keys; $r.Rows.Children.Clear(); $was=$r.Slots; $r.Slots=@{}
        foreach ($part in @(@{Name='작업'; Rows=@($rows | Where-Object Kind -EQ work)},@{Name='메일'; Rows=@($rows | Where-Object Kind -NE work)})) {
            if (!$part.Rows.Count) { continue }
            $head=New-WtSectionHead $part.Name; if ($r.Rows.Children.Count) { $head.Root.Margin='0,12,0,0' }
            [void]$r.Rows.Children.Add($head.Root)
            foreach ($row in $part.Rows) { $slot=$was["$($row.Kind):$($row.Key)"] ?? (New-WtTicketReplyRow $row); $r.Slots["$($row.Kind):$($row.Key)"]=$slot; [void]$r.Rows.Children.Add($slot.Root) }
        }
        $r.Rows.Margin=$rows.Count ? '24,4,16,0' : '0'
    }
    $sent=Test-WtTicketReplyDone $script:bodyKey
    foreach ($row in $rows) { Update-WtTicketReplyRow $r.Slots["$($row.Kind):$($row.Key)"] $row $sent }
    if ($r.CopySent -ne $sent) { $r.CopySent=$sent; $r.Copy.Content=New-WtButtonContent '본문 복사' ($sent ? 0xE73E : 0xE8C8) }
}
function Update-WtTicketReplyRow($Slot,$Row,[bool]$Sent) {
    $r=$script:reply
    $done=[bool]$Row.Text -and $r.Done[$Row.Key] -ceq $Row.Text
    $left=$Sent -and !$done -and $Row.Kind -in 'cc','files' -and ($Row.Text -or $Row.Gaps.Count)
    $lines=@($Row.Lines); $note=''; $noteTip=$null; $bad=$false
    if ($Row.Kind -in 'to','cc') {
        if (!$Row.Count -and !$Row.Gaps.Count) { $lines=@(,@(@{Gap="$($Row.Label)에 넣을 사람이 없습니다"})) }
        $note="$($Row.Count)명"
        if ($Row.Excluded.Count) { if (!$r.Narrow) { $note+=", 중복 $($Row.Excluded.Count) 제외" }; $noteTip="겹친 사람을 뺐습니다: $($Row.Excluded -join ', ')" }
    }
    $lost=@(if ($Row.Kind -eq 'files') { $Row.Files | Where-Object { $r.Files[$_] -eq 'missing' } })
    if ($lost.Count) { $note='파일을 찾지 못했습니다'; $bad=$true; $noteTip=$lost -join "`n" }
    elseif ($Row.Kind -eq 'files' -and @($Row.Files | Where-Object { $r.Files[$_] -eq 'unknown' }).Count) { $note='파일을 확인하지 못했습니다' }
    $sig=@($Row.Label,$done,$left,$note,(@(foreach ($line in $lines) { @(foreach ($part in $line) { "$($part.Text)`t$($part.Gap)`t$($part.Name -and $part.Name -ceq $r.Focus)" }) -join "`v" }) -join "`f")) -join "`n"
    if ($Slot.Sig -ceq $sig) { return }
    $Slot.Sig=$sig
    $Slot.Label.Text=$Row.Label; $Slot.Label.ToolTip=$Row.Label.Length -gt 12 ? $Row.Label : $null
    Set-WtStyle $Slot.LabelBox ($left ? 'Copy.Left' : 'Copy.LabelBox'); Set-WtStyle $Slot.Label ($left ? 'Copy.LabelLeft' : 'Copy.Label')
    $Slot.Text.Inlines.Clear(); $Slot.Text.ToolTip=$null
    if ($Row.Kind -eq 'files' -and $Row.Files.Count) {
        $first=$true
        foreach ($path in $Row.Files) {
            if (!$first) { $Slot.Text.Inlines.Add([Windows.Documents.LineBreak]::new()) }; $first=$false
            $icon=[Windows.Documents.Run]::new([string][char]0xE8A5); $icon.SetResourceReference([Windows.Documents.TextElement]::FontFamilyProperty,'Font.Icon'); $icon.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Text.Secondary')
            $Slot.Text.Inlines.Add($icon); $Slot.Text.Inlines.Add([Windows.Documents.Run]::new('  '+($path -split '\\')[-1]))
        }
        $Slot.Text.ToolTip=$Row.Files -join "`n"
    } else {
        for ($i=0; $i -lt $lines.Count; $i++) {
            if ($i) { $Slot.Text.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            foreach ($part in $lines[$i]) { Add-WtTicketReplyRun $Slot.Text.Inlines $part }
        }
    }
    $Slot.Note.Text=$note; $Slot.Note.ToolTip=$noteTip; $Slot.Note.Visibility=$note ? 'Visible' : 'Collapsed'
    Set-WtStyle $Slot.Note ($bad ? 'Copy.NoteBad' : 'Copy.Note')
    Set-WtStyle $Slot.Copy ($done ? 'Copy.Done' : 'Copy.Button')
    $Slot.Glyph.Text=[string][char]($done ? 0xE73E : 0xE8C8)
    $Slot.Copy.IsEnabled=!$lost.Count -and ($Row.Text -or $Row.Gaps.Count -or $Row.NoAccount.Count)
    $Slot.Reveal.IsEnabled=$Row.Files.Count -gt 0
    $Slot.Copy.ToolTip=if ($lost.Count) { '파일을 찾지 못했습니다. 경로를 확인하세요.' } elseif (!$Slot.Copy.IsEnabled) { '복사할 것이 없습니다.' } elseif ($done) { '복사했습니다. 누르면 다시 복사합니다.' } elseif ($Row.Kind -eq 'files') { '파일 복사. 메일에 Ctrl+V로 첨부합니다.' } else { "$($Row.Label) 복사" }
    [Windows.Automation.AutomationProperties]::SetName($Slot.Copy,"$($Row.Label) $($done ? '복사함' : '복사')")
}
function Add-WtTicketReplyRun($Inlines,$Part) {
    $now=$Part.Name -and $Part.Name -ceq $script:reply.Focus
    if ($Part.Gap) { $run=[Windows.Documents.Run]::new(" $($Part.Gap) "); Set-WtTicketMailStyle $run ($now ? 'Mail.GapNow' : 'Mail.Gap'); $Inlines.Add($run); return }
    $first=$true
    foreach ($text in ([string]$Part.Text -split '\r?\n')) {
        if (!$first) { $Inlines.Add([Windows.Documents.LineBreak]::new()) }; $first=$false
        if (!$text) { continue }
        $run=[Windows.Documents.Run]::new($text)
        if ($now) { Set-WtTicketMailStyle $run 'Mail.Now' }
        if ($Part.Look) { $run.FontWeight='Bold' }
        if ($Part.Link) { $run.TextDecorations=[Windows.TextDecorations]::Underline; $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Mail.Link') }
        elseif ($Part.Look -eq 'red') { $run.SetResourceReference([Windows.Documents.TextElement]::ForegroundProperty,'B.Mail.Red') }
        $Inlines.Add($run)
    }
}
function Set-WtTicketMailStyle($Element,[string]$Key) { $Element.SetResourceReference([Windows.FrameworkContentElement]::StyleProperty,$Key) }
function New-WtTicketMailParagraph($Runs) {
    $p=[Windows.Documents.Paragraph]::new(); Set-WtTicketMailStyle $p 'Mail.P'
    foreach ($run in $Runs) { Add-WtTicketReplyRun $p.Inlines $run }
    $p
}
function Measure-WtTicketMailCell($Runs) {
    $paper=$script:reply.Paper; $wide=0
    $face=[Windows.Media.Typeface]::new($paper.FontFamily,'Normal',$(if (@($Runs | Where-Object { $_.Look }).Count) { 'Bold' } else { 'Normal' }),'Normal')
    foreach ($line in ((@($Runs | ForEach-Object { $_.Gap ? " $($_.Gap) " : $_.Text }) -join '') -split '\r?\n')) {
        $wide=[Math]::Max($wide,[Windows.Media.FormattedText]::new($line,[cultureinfo]::CurrentUICulture,'LeftToRight',$face,$paper.FontSize,$paper.Foreground,1).WidthIncludingTrailingWhitespace)
    }
    [Math]::Ceiling($wide)+18
}
function Update-WtTicketReplyMail {
    $r=$script:reply
    $doc=[Windows.Documents.FlowDocument]::new(); Set-WtTicketMailStyle $doc 'Mail.Doc'
    $table=$null; $list=$null; $room=[Math]::Max(240,$r.Paper.ActualWidth-64)
    foreach ($block in $r.Made.Blocks) {
        if ($block.Kind -eq 'table') {
            $list=$null
            if (!$table) {
                $table=[Windows.Documents.Table]::new(); Set-WtTicketMailStyle $table 'Mail.Table'
                $table.RowGroups.Add([Windows.Documents.TableRowGroup]::new()); $doc.Blocks.Add($table); $widths=[Collections.Generic.List[double]]::new()
            }
            $row=[Windows.Documents.TableRow]::new(); $n=0
            foreach ($cell in $block.Cells) {
                $wide=Measure-WtTicketMailCell $cell
                if ($n -ge $widths.Count) { $widths.Add($wide); $table.Columns.Add([Windows.Documents.TableColumn]::new()) } elseif ($wide -gt $widths[$n]) { $widths[$n]=$wide }
                $table.Columns[$n].Width=$n ? [Math]::Max(80,[Math]::Min($widths[$n],$room-$widths[0])) : $widths[0]
                $td=[Windows.Documents.TableCell]::new((New-WtTicketMailParagraph $cell)); Set-WtTicketMailStyle $td ($n++ ? 'Mail.Td' : 'Mail.Th'); $row.Cells.Add($td)
            }
            $table.RowGroups[0].Rows.Add($row)
            continue
        }
        $table=$null
        if ($block.Kind -eq 'ol') {
            if (!$list) { $list=[Windows.Documents.List]::new(); Set-WtTicketMailStyle $list 'Mail.List'; $doc.Blocks.Add($list) }
            $list.ListItems.Add([Windows.Documents.ListItem]::new((New-WtTicketMailParagraph $block.Cells[0])))
            continue
        }
        $list=$null
        $doc.Blocks.Add((New-WtTicketMailParagraph $block.Cells[0]))
    }
    $offset=$r.Paper.VerticalOffset
    $r.Paper.Document=$doc
    if ($offset) { $r.Paper.ScrollToVerticalOffset($offset) }
}
function Test-WtTicketReplyFiles {
    $r=$script:reply
    $paths=@(foreach ($row in $r.Made.Rows) { if ($row.Kind -eq 'files') { foreach ($path in $row.Files) { if (!$r.Files[$path]) { $path } } } })
    if (!$paths.Count) { return }
    foreach ($path in $paths) { $r.Files[$path]='checking' }
    [void](Start-WtWork -Script { param($paths) foreach ($path in $paths) { [IO.File]::Exists($path) } } -ArgumentList @(,[string[]]$paths) -Key 'ticket-reply-files' -TimeoutMs 5000 -Context @{Page=$r; Paths=$paths} -OnDone {
        param($w)
        $page=$w.Context.Page; $found=@($w.Result)
        for ($i=0; $i -lt $w.Context.Paths.Count; $i++) { $page.Files[$w.Context.Paths[$i]]=if ($w.State -ne 'done') { 'unknown' } elseif ($found[$i]) { 'ok' } else { 'missing' } }
        if ([object]::ReferenceEquals($page,$script:reply) -and $page.Form) { Update-WtTicketReplyRows }
    })
}

# ---- 원문 편집: 왼쪽만 바뀌고 오른쪽 미리보기는 그대로 살아 있다
function Set-WtTicketReplyEditor {
    $r=$script:reply; $text=$r.Text -replace '\r?\n',"`r`n"
    if ($r.Source.Text -ceq $text) { return }
    $r.Loading=$true
    try { $r.Source.Text=$text } finally { $r.Loading=$false }
    Request-WtTicketReplyMarks
}
function Switch-WtTicketReplyEdit([switch]$Open) {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending)) { return }
    $r.Editing=$Open -or !$r.Editing
    $r.EditLink.Content=$r.Editing ? '편집 끝내기' : '본문 편집'
    [Windows.Automation.AutomationProperties]::SetName($r.EditLink,$r.EditLink.Content)
    $r.SourcePane.Visibility=$r.Saved.Visibility=$r.Editing ? 'Visible' : 'Collapsed'
    $r.ValuePane.Visibility=$r.Editing ? 'Collapsed' : 'Visible'
    $r.Focus=''
    if (!$r.Editing) { Read-WtTicketReply; [void]$r.EditLink.Focus(); return }
    $r.Saved.Text='저장됨'; $r.Clear.Visibility='Collapsed'
    Set-WtTicketReplyEditor
    Update-WtTicketReplyOutput
    Request-WtTicketReplyMarks
    [void]$r.Source.Focus(); $r.Source.Select(0,0)
}
function Close-WtTicketReplyEdit { if (!$script:reply.Editing) { return $false }; Switch-WtTicketReplyEdit; $true }
function Initialize-WtTicketReplyTools {
    $r=$script:reply
    $tools=@(@('값','{ }','티켓과 대장이 주는 값 넣기',{ param($s,$e) Open-WtTicketReplyNames $s }),@('굵게','** **','굵게 (Ctrl+B)',{ Add-WtTicketReplyText '**' '**' '굵은 글' }),
        @('빨강','!! !!','빨간 굵은 글',{ Add-WtTicketReplyText '!!' '!!' '빨간 글' }),@('표','| |','표 한 줄',{ Add-WtTicketReplyText '| 이름 | ' ' |' '값' -Line }),@('쓰는 법','','쓰는 법',{ param($s,$e) Open-WtTicketReplyGuide $s }))
    $r.ToolButtons=@(foreach ($tool in $tools) {
        $button=New-WtButton '' -ToolTip $tool[2]; Set-WtStyle $button 'Reply.Tool'
        [Windows.Automation.AutomationProperties]::SetName($button,$tool[0])
        $line=New-WtStack Horizontal; $name=[Windows.Controls.TextBlock]::new(); $name.Text=$tool[0]; $name.VerticalAlignment='Center'; [void]$line.Children.Add($name)
        if ($tool[1]) { [void]$line.Children.Add((New-WtText $tool[1] 'Reply.ToolCode')) }
        $button.Content=$line; $button.Add_Click($tool[3])
        [void]($tool[1] ? $r.Tools : $r.GuideSlot).Children.Add($button)
        $button
    })
}
function Add-WtTicketReplyText([string]$Before,[string]$After,[string]$Middle,[switch]$Line) {
    $box=$script:reply.Source; $from=$box.SelectionStart
    $picked=$box.SelectedText ? $box.SelectedText : $Middle
    if ($Line -and $from -and $box.Text[$from-1] -ne "`n") { $Before="`r`n$Before" }
    $box.SelectedText="$Before$picked$After"
    [void]$box.Focus()
    if ($picked) { $box.Select($from+$Before.Length,$picked.Length) } else { $box.Select($from+$Before.Length+$After.Length,0) }
}
function New-WtTicketReplyFly([double]$Width) {
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.MaxHeight=384
    $scroll.Content=New-WtStack
    $fly=New-WtFly $script:reply.Body $scroll $Width; $fly.Rows=$scroll.Content
    $fly
}
function Open-WtTicketReplyNames($Button) {
    $r=$script:reply
    if (!$r.NameFly) { $r.NameFly=New-WtTicketReplyFly 312 }
    $rows=$r.NameFly.Rows; $rows.Children.Clear()
    $add={ param($name,$value,$put)
        $note=([string]$value -split '\r?\n')[0]
        if (!$put) { $people=@($note -split ';' | ForEach-Object { ($_ -replace '\S+@\S+').Trim() } | Where-Object { $_ }); if ($note -match '@' -and $people.Count) { $note=$people -join ', ' } }
        $item=New-WtFlyItem $name $note
        if ($note) { $sub=$item.Content.Children[0]; $sub.MaxWidth=168; $sub.TextWrapping='NoWrap'; $sub.TextTrimming='CharacterEllipsis'; $sub.ToolTip=$note }
        $item.Tag=$name
        if ($put) { $item.Add_Click({ Close-WtFly $script:reply.NameFly; Add-WtTicketReplyText '{' '}' '새 값' }) }
        else { $item.Add_Click({ param($s,$e) Close-WtFly $script:reply.NameFly; Add-WtTicketReplyText "{$($s.Tag)}" '' '' }) }
        [void]$rows.Children.Add($item)
    }
    [void]$rows.Children.Add((New-WtText '티켓' 'Fly.Group'))
    foreach ($entry in (Get-WtTicketReplyNames $r.Data $r.Id)) { & $add $entry.Name $entry.Value }
    foreach ($source in (Get-WtValueSource)) {
        [void]$rows.Children.Add((New-WtText $source.Name 'Fly.Group'))
        $given=@($r.Sources | Where-Object Id -CEQ $source.Id)[0].Values
        foreach ($name in $source.Names) { & $add $name $(if ($given) { $given[$name] }) }
    }
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$rows.Children.Add($line)
    & $add '직접 쓸 값' '' $true
    [void](Open-WtFly $r.NameFly $Button)
}
$script:guide=@(@('{이름}','채울 값. 왼쪽 표에 한 줄이 생깁니다'),@('{이름?}','비면 그 줄이 빠집니다'),@('{이름.계정}','사람 값에서 계정만. .이름 .메일도 됩니다'),@('**글**','굵게'),@('!!글!!','빨간 굵은 글'),@('\\서버\공유','링크. 공백이 있으면 <\\서버\공유 폴더>'),
    @('| 이름 | 값 |','표 한 줄'),@('1. 글','번호'),@('작업: 이름','메일 위에 따로 복사할 칸. --- 줄까지'),@('수신: 참조: 제목: 첨부:','메일의 맨 앞 줄들'))
function Open-WtTicketReplyGuide($Button) {
    $r=$script:reply
    if (!$r.GuideFly) {
        $r.GuideFly=New-WtTicketReplyFly 440; $rows=$r.GuideFly.Rows; $rows.Margin='12,8'
        foreach ($pair in $script:guide) {
            $line=[Windows.Controls.DockPanel]::new(); $line.MinHeight=24
            $code=New-WtText $pair[0] 'Reply.GuideCode'; $code.Width=160; [Windows.Controls.DockPanel]::SetDock($code,'Left')
            [void]$line.Children.Add($code); [void]$line.Children.Add((New-WtText $pair[1] 'T.CaptionMuted')); [void]$rows.Children.Add($line)
        }
        $edge=[Windows.Controls.Border]::new(); Set-WtStyle $edge 'Fly.Divider'; $edge.Margin='0,4,0,8'; [void]$rows.Children.Add($edge)
        [void]$rows.Children.Add((New-WtText '「홍길동 gdhong@corp.example」처럼 메일이 든 값은 본문에서는 이름, 그 밖에서는 메일로 들어갑니다.' 'T.CaptionMuted'))
        $r.GuideFly.Panel.Focusable=$true; $r.GuideFly.Panel.FocusVisualStyle=$null; $r.GuideFly.First=$r.GuideFly.Panel
    }
    [void](Open-WtFly $r.GuideFly $Button -Right)
}
function Get-WtTicketReplyFlies { $r=$script:reply; if ($r) { $r.PickFly; $r.NameFly; $r.GuideFly } }
function Request-WtTicketReplyMarks {
    $r=$script:reply
    if ($r.MarkJob.Status -eq 'Pending') { return }
    $r.MarkJob=$r.Source.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Loaded,[Action]{ Update-WtTicketReplyMarks })
}
function Update-WtTicketReplyMarks {
    $r=$script:reply
    $r.Marks.Children.Clear()
    if (!$r.Editing -or !$r.Source.ActualWidth) { return }
    $box=$r.Source
    foreach ($m in [regex]::Matches($box.Text,'\{[^\s{}$][^{}\r\n]{0,39}\}')) {
        $at=$m.Index; $last=$at+$m.Length-1; $left=$box.GetRectFromCharacterIndex($at); $right=$box.GetRectFromCharacterIndex($last,$true)
        $spans=@(if ($left.Top -eq $right.Top) { ,@($left,$right) } else {
            for ($i=$at; $i -le $last; $i++) {
                $end=$box.GetRectFromCharacterIndex($i,$true)
                if ($end.Top -gt $left.Top) { ,@($left,$before); $left=$box.GetRectFromCharacterIndex($i); if ($left.Top -lt $end.Top) { $left=[Windows.Rect]::new($box.GetRectFromCharacterIndex($i+1).Left,$end.Top,0,$end.Height) } }
                $before=$end
            }
            ,@($left,$before)
        })
        foreach ($span in $spans) {
            $left,$right=$span
            if ($left.IsEmpty -or $right.IsEmpty -or $right.Left -le $left.Left -or $left.Bottom -lt 0 -or $left.Top -gt $box.ActualHeight) { continue }
            $mark=[Windows.Controls.Border]::new(); Set-WtStyle $mark 'Reply.Token'
            $mark.Width=$right.Left-$left.Left; $mark.Height=$left.Height+1
            [Windows.Controls.Canvas]::SetLeft($mark,$left.Left-1); [Windows.Controls.Canvas]::SetTop($mark,$left.Top-1); [void]$r.Marks.Children.Add($mark)
        }
    }
}

# ---- 저장: 치다가 멈추면 저절로. 떠나거나 복사하기 앞에서는 바로. 저장하지 못하면 $false
function Save-WtTicketReplyPending {
    $r=$script:reply
    if (!$r.Form) { return $true }
    $r.Timer.Stop()
    if (!$r.SourceDirty) { Complete-WtTicketReplyOutput }
    if ($r.SourceDirty) {
        $result=Set-WtTicketReply $r.Data save $r.FormId -Body $r.Text
        if (!$result.Success) { $r.Saved.Text='저장하지 못했습니다'; Show-WtTicketNotice $result.Reason; return $false }
        $r.SourceDirty=$false; $r.Form=$result.Value; $r.Saved.Text='저장됨'
        $fresh=Get-WtTicketReply $r.Data $r.FormId $r.Id
        $r.Sources=@($fresh.Sources); $r.Names=$fresh.Names; $r.Optional=$fresh.Optional
        foreach ($name in $fresh.Values.Keys) { if (!$r.Values.ContainsKey($name)) { $r.Values[$name]=$fresh.Values[$name] } }
        Update-WtTicketReplySheet
        Update-WtTicketReplyOutput
    }
    if ($r.ValuesDirty) {
        $result=Set-WtTicketReplyValues $r.Data $r.FormId -Values $r.Manual -Blank $r.Blank.ToArray() -Id $r.Id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
        $r.ValuesDirty=$false
        Test-WtTicketReplyFiles
    }
    $true
}
function Stop-WtTicketReply { if ($script:reply) { [void](Save-WtTicketReplyPending); $script:reply.Timer.Stop(); $script:reply.OutTimer.Stop() } }

# ---- 복사와 기록: 그 글에 쓰는 값이 비었을 때만 멈추고 첫 빈칸으로 데려간다. 다른 줄의 빈칸은 막지 않는다
function Test-WtTicketReplyReady([string[]]$Gaps,[object[]]$NoAccount,[string]$Told) {
    $r=$script:reply
    if (!$Gaps.Count -and !$NoAccount.Count) { $r.GapText.Visibility='Collapsed'; return $true }
    if ($r.Editing) { Switch-WtTicketReplyEdit }
    $name=$Gaps.Count ? $Gaps[0] : $NoAccount[0].Name
    $cell=$r.Cells[$name]; $source=$cell.Source; $focus=$cell.Box
    if (!$Gaps.Count) { $why="「$name」에 계정을 알 수 없는 사람($(@($NoAccount[0].People) -join ', '))이 있어 $Told 않았습니다. 이름 뒤에 메일을 쓰세요." }
    elseif ($source -and !$source.Key) { $focus=$r.Picks[$source.Id].Button; $why="$(Join-WtTicketReplyParticle $source.Item '을' '를') 고르지 않아 $Told 않았습니다. 아래에서 고르거나 값을 직접 쓰세요." }
    else { $why="「$name」 값이 비어 있어 $Told 않았습니다." }
    $r.GapText.Text=$why; $r.GapText.Visibility='Visible'
    if ($focus) { $focus.BringIntoView(); [void]$focus.Focus() }
    $false
}
function Copy-WtTicketReplyPart([string]$Key) {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending)) { return }
    $row=@($r.Made.Rows | Where-Object Key -CEQ $Key)[0]
    if (!$row -or !(Test-WtTicketReplyReady $row.Gaps $row.NoAccount '복사하지') -or !$row.Text) { return }
    try {
        if ($row.Kind -eq 'files') {
            if (@($row.Files | Where-Object { $r.Files[$_] -eq 'missing' }).Count) { return }
            $files=[Collections.Specialized.StringCollection]::new(); $files.AddRange([string[]]$row.Files)
            $data=[Windows.DataObject]::new(); $data.SetFileDropList($files)
            & $script:setClipboardData $data
        } else { & $script:setClipboardText ([string]$row.Text) }
    } catch { Show-WtTicketNotice '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'; return }
    $r.Done[$Key]=$row.Text
    Update-WtTicketReplyRows
    if ($row.Kind -eq 'files') { Show-WtTicketNotice '첨부 파일을 복사했습니다. 메일에서 Ctrl+V를 누르면 첨부됩니다.' }
}
function Copy-WtTicketReplyBody {
    $r=$script:reply
    if (!$r.Form -or !(Save-WtTicketReplyPending) -or !(Test-WtTicketReplyReady $r.Made.Gaps $r.Made.NoAccount '복사하지')) { return }
    try { & $script:setClipboardData (New-WtHtmlClipboardData $r.Made.Html $r.Made.Text) }
    catch { Show-WtTicketNotice '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.'; return }
    $r.Done[$script:bodyKey]=$r.Made.Html
    Update-WtTicketReplyRows
    $left=@(foreach ($row in $r.Made.Rows) { if ($row.Kind -in 'cc','files' -and ($row.Text -or $row.Gaps.Count) -and !(Test-WtTicketReplyDone $row.Key)) { $row.Label } })
    Show-WtTicketNotice ($left.Count ? "본문을 복사했습니다. $($left -join '와 ')가 남았습니다." : '본문을 복사했습니다.')
}
function Save-WtTicketReplyRecord {
    $r=$script:reply
    if (!$r.Id -or !$r.Form -or !(Save-WtTicketReplyPending)) { return }
    if (!(Test-WtTicketReplyReady ($r.Made.Extended ? $r.Made.Gaps : $r.Made.Missing) $r.Made.NoAccount '기록으로 남기지')) { return }
    $result=Add-WtTicketReplyRecord $r.Data $r.Id $r.FormId
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Set-WtTicketViewChanged -DeferBadge
    Open-WtTicketRecord $r.Id $result.Value.id
}

# ---- 폼 고르기와 관리
function Open-WtTicketReplyMenu {
    $r=$script:reply
    $menu=New-WtHomePinContextMenu; $menu.MinWidth=240
    $forms=@(Get-WtTicketReplies $r.Data)
    foreach ($form in $forms) {
        $item=New-WtMenuItem $form.name { param($id) Select-WtTicketReplyForm $id -Edit:$script:reply.Editing } $form.id
        if ($form.id -ceq $r.FormId) { Set-WtStyle $item 'Menu.Item.Current' }
        [void]$menu.Items.Add($item)
    }
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    [void]$menu.Items.Add((New-WtMenuItem '새 응답 폼' { Add-WtTicketReplyForm }))
    [void]$menu.Items.Add((New-WtMenuItem '복사해서 만들기' { Add-WtTicketReplyForm -Copy }))
    [void]$menu.Items.Add((New-WtMenuItem '이름 바꾸기' { Rename-WtTicketReplyForm }))
    [void]$menu.Items.Add([Windows.Controls.Separator]::new())
    $remove=New-WtMenuItem '삭제' { Remove-WtTicketReplyForm } -Danger
    if ($forms.Count -lt 2) { $remove.IsEnabled=$false; $remove.ToolTip='응답 폼은 하나 이상 남겨 두세요.'; [Windows.Controls.ToolTipService]::SetShowOnDisabled($remove,$true) }
    [void]$menu.Items.Add($remove)
    $r.FormName.ContextMenu=$menu
    Open-WtButtonMenu $r.FormName
}
function Select-WtTicketReplyForm([string]$FormId,[switch]$Edit) {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $r.FormId=$FormId; $r.Focus=''
    Read-WtTicketReply
    if ([bool]$Edit -ne $r.Editing) { Switch-WtTicketReplyEdit }
    elseif ($r.Editing) { [void]$r.Source.Focus(); $r.Source.Select(0,0) }
    elseif ($r.Cells.Count) { [void]@($r.Cells.Values)[0].Box.Focus() }
}
function Add-WtTicketReplyForm([switch]$Copy) {
    $r=$script:reply
    if (!(Save-WtTicketReplyPending)) { return }
    $name=Read-WtName ($Copy ? '복사해서 만들기' : '새 응답 폼') '이름' '' ($Copy ? "$($r.Form.name) 복사" : '')
    if (!$name) { return }
    $result=if ($Copy) { Set-WtTicketReply $r.Data copy $r.FormId $name } else { Set-WtTicketReply $r.Data add -Name $name -Body "수신: {요청자}`n제목: `n`n안녕하세요, {요청자}님.`n`n`n감사합니다." }
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Select-WtTicketReplyForm $result.Value.id -Edit
}
function Rename-WtTicketReplyForm {
    $r=$script:reply
    $name=Read-WtName '이름 바꾸기' '이름' '' $r.Form.name
    if (!$name -or $name -ceq $r.Form.name) { return }
    $result=Set-WtTicketReply $r.Data rename $r.FormId $name
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Update-WtTicketReplyView
}
function Remove-WtTicketReplyForm {
    $r=$script:reply; $form=$r.Form
    if (!(Save-WtTicketReplyPending)) { return }
    $result=Set-WtTicketReply $r.Data delete $form.id
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    Select-WtTicketReplyForm ''
    Show-WtTicketNotice "「$($form.name)」 응답 폼을 삭제했습니다." {
        param($id)
        $result=Set-WtTicketReply $script:reply.Data restore $id
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Select-WtTicketReplyForm $id
    } $form.id
}
Export-ModuleMember -Function Open-WtTicketReplyPage, Update-WtTicketReplyView, Save-WtTicketReplyPending, Copy-WtTicketReplyBody, Close-WtTicketReplyEdit, Get-WtTicketReplyFlies, Stop-WtTicketReply
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketReply.psm1 끝 ----

# ---- addons\tickets\Tickets.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.Tickets' -ScriptBlock {
# 티켓 탭의 목록과 화면 이동. 자료는 첫 Refresh(또는 설정 → 기능 → 티켓)에서만 연다.
# 보는 것은 페이지(목록 · 티켓 · 템플릿 · 응답 폼 · 연락처), 고치는 것은 창(TicketEdit.psm1)이다.
# 표의 머리 · 열 폭 · 정렬 표시 · 찾기 칸 · 필터와 컬럼 펼침은 연락처 목록(TicketPeople.psm1)과 같이 쓴다.
$ErrorActionPreference = 'Stop'
$script:loaded = $false
$script:data = $null
$script:ui = @{}
$script:page = 'list'
$script:history=[Collections.Generic.Stack[object]]::new()
$script:drafts=@{}          # 티켓마다 적던 기록 글과 붙인 파일
$script:listChanged=$false  # 목록이 보이지 않는 동안 바뀌었다
$script:fixedColumns=[ordered]@{ status=@('상태',72); created=@('생성일',96); edited=@('수정일',96); due=@('마감일',96); done=@('완료일',96) }
$script:freeWidths=@{ class1=80; class2=96; class3=128 }

class WtTicketListRow {
    [string]$Id
    [string]$Title
    [string]$Class1
    [string]$Class2
    [string]$Class3
    [string]$Class4
    [string]$Class5
    [string]$Class6
    [string]$Class7
    [string]$Class8
    [string[]]$People      # 보이는 사람 컬럼마다 한 칸(Display.Roles 순서)
    [string[]]$PeopleTip
    [string]$Status
    [string]$Created
    [string]$Edited
    [string]$Due
    [string]$Done
    [bool]$Completed
    [object]$DueBrush
    [string]$DueTip
}

function Get-WtTicketBadge { if ($script:loaded -and $script:data.OpenCount) { $script:data.OpenCount } }

function Update-WtTicketBadge {
    if ($script:shownCount -eq $script:data.OpenCount) { return }
    $script:shownCount=$script:data.OpenCount
    Update-WtNavBadges
}

function Get-WtTicketAppData {
    if (!$script:loaded) {
        $script:data=Open-WtTicketData; $script:loaded=$true; $script:listChanged=$true
        Update-WtTicketBadge
    }
    $script:data
}

function Reset-WtTicketAppData { $script:loaded=$false; $script:lastResult=$null; Get-WtTicketAppData }

function New-WtTicketsView {
    $xaml = @'
<Border {NS} Style="{DynamicResource Panel.Surface}">
  <Grid x:Name="Pages">
    <DockPanel x:Name="ListPage">
      <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="28,0,10,0">
        <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
        <TextBlock Text="티켓" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
        <TextBlock x:Name="CountText" Style="{DynamicResource T.CaptionMuted}" VerticalAlignment="Center" Margin="8,2,0,0" Typography.NumeralAlignment="Tabular" AutomationProperties.LiveSetting="Polite"/>
      </DockPanel>
      <Grid DockPanel.Dock="Top" Margin="16,0,16,12">
        <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
        <Grid x:Name="SearchSlot" Width="360" VerticalAlignment="Top"/>
        <StackPanel x:Name="Tools" Grid.Column="1" Orientation="Horizontal" Height="{DynamicResource F.Height.Control}" VerticalAlignment="Top" Margin="8,0,12,0"/>
        <WrapPanel x:Name="Conditions" Grid.Column="2" Margin="0,4,0,0"/>
      </Grid>
      <Grid Margin="16,0">
        <ScrollViewer x:Name="Across" HorizontalScrollBarVisibility="Auto" VerticalScrollBarVisibility="Disabled" HorizontalContentAlignment="Stretch" CanContentScroll="False" Focusable="False">
          <DockPanel x:Name="Table">
            <Border x:Name="Head" DockPanel.Dock="Top" Style="{DynamicResource Ticket.Head}"><Grid x:Name="Headers"/></Border>
            <ListBox x:Name="List" Style="{DynamicResource Ticket.List}" AutomationProperties.Name="티켓 목록"/>
          </DockPanel>
        </ScrollViewer>
        <Grid x:Name="Empty" Margin="0,32,0,0" Visibility="Collapsed"/>
      </Grid>
    </DockPanel>
    <Border x:Name="FormHost" Visibility="Collapsed"/>
    <Border x:Name="Notice" Style="{DynamicResource Ticket.Notice}" Visibility="Collapsed">
      <StackPanel Orientation="Horizontal">
        <TextBlock x:Name="NoticeText" Style="{DynamicResource Plan.NoticeText}" AutomationProperties.LiveSetting="Polite"/>
        <Button x:Name="NoticeUndo" Content="실행 취소" Style="{DynamicResource Plan.NoticeUndo}"/>
      </StackPanel>
    </Border>
  </Grid>
</Border>
'@
    $view = ConvertFrom-WtXaml $xaml
    $u = Get-WtNamedElements $view $xaml
    $script:ui = $u
    Add-WtViewStyles $u.Pages
    $script:page = 'list'
    $u.Templates = Add-WtTicketIcon $u.Actions 0xF0E3 '템플릿' '템플릿 (T)' { Open-WtTicketTemplates $script:data }
    $u.Replies = Add-WtTicketIcon $u.Actions 0xE715 '응답 폼' '응답 폼 (R)' { Open-WtTicketReplyPage $script:data }
    $u.Contacts = Add-WtTicketIcon $u.Actions 0xE716 '연락처' '연락처 (C)' { Open-WtTicketContacts $script:data }
    $u.Add = Add-WtTicketIcon $u.Actions 0xE710 '새 티켓' '새 티켓 (Ctrl+N)' { Show-WtTicketNew }

    Add-WtTicketSearch $u '번호 · 제목 · 사람 · 컬럼 값 · 템플릿 이름에서 찾습니다. (Ctrl+F)' { Update-WtTicketList }
    $u.Filter = Add-WtTicketIcon $u.Tools 0xE71C '필터' '필터' { Open-WtTicketFilter }
    $u.Columns = Add-WtTicketIcon $u.Tools 0xE80A '컬럼' '컬럼' { Open-WtTicketColumnFly }
    $u.Auto = Add-WtTicketIcon $u.Tools 0xE8CB '자동 정렬' '' { Switch-WtTicketAutoSort }

    $fontProperty = [ComponentModel.DependencyPropertyDescriptor]::FromProperty([Windows.Controls.TextBlock]::FontSizeProperty,[Windows.Controls.TextBlock])
    $u.FontProperty=$fontProperty
    $u.FontChanged=[EventHandler]{ Update-WtTicketWidths $script:ui; Update-WtTicketWidths (Get-WtTicketContactPage) }
    $fontProperty.AddValueChanged($u.CountText,$u.FontChanged)
    $rowStyle=[Windows.Style]::new([Windows.Controls.ListBoxItem],(Get-WtStyleDictionary Table)['Ticket.Row'])
    $prepare=[Windows.RoutedEventHandler]{
        param($s,$e)
        if (!$s.HasContent) { return }
        if (!$s.Uid) {
            $s.Uid='ticket-row'
            $s.Add_DataContextChanged({ param($container,$change) Set-WtTicketContainer $container $change.NewValue })
        }
        Set-WtTicketContainer $s $s.Content
    }
    $rowStyle.Setters.Add([Windows.EventSetter]::new([Windows.FrameworkElement]::LoadedEvent,$prepare))
    $u.List.ItemContainerStyle=$rowStyle
    Register-WtTicketTable $u { param($item) Open-WtTicketPage $item.id }
    $view.Add_PreviewKeyDown({ param($s,$e)
        $key = switch ([string]$e.Key) { System { $e.SystemKey } ImeProcessed { $e.ImeProcessedKey } default { $e.Key } }
        if (Invoke-WtTicketsKey $key ([Windows.Input.Keyboard]::Modifiers) -Ime:($e.Key -eq 'ImeProcessed')) { $e.Handled = $true }
    })
    $u.NoticeTimer = New-WtPollTimer { Hide-WtTicketNotice }
    $u.NoticeTimer.Interval = [TimeSpan]::FromSeconds(10)
    $u.NoticeUndo.Add_Click({ $undo=$script:ui.NoticeUndo.Tag; Hide-WtTicketNotice; if ($undo) { & $undo.Do $undo.Value } })
    $view
}
# ---- 표 부품(티켓 목록과 연락처 목록). $View는 Pages(펼침을 붙이고 열 폭을 두는 Grid) · SearchSlot · Across · Table · Head · Headers · List를 가진 이름표다
function Add-WtTicketSearch($View,[string]$ToolTip,[scriptblock]$OnSearch) {
    $search=New-WtSearchBox '찾기'
    $View.Search=$search.Box
    $View.Search.ToolTip=$ToolTip
    [Windows.Automation.AutomationProperties]::SetName($View.Search,'찾기')
    [void]$View.SearchSlot.Children.Add($search.Root)
    $View.Debounce=New-WtPollTimer ({ $View.Debounce.Stop(); & $OnSearch }.GetNewClosure())
    $View.Debounce.Interval=[TimeSpan]::FromMilliseconds(120)
    $View.Search.Add_TextChanged({ $View.Debounce.Stop(); $View.Debounce.Start() }.GetNewClosure())
    $View.Search.Add_PreviewKeyDown({
        param($s,$e)
        if ($e.Key -eq 'Escape' -and $s.Text) { $s.Clear(); & $OnSearch; $e.Handled=$true; return }
        if ($e.Key -ne 'Down') { return }
        if ($View.Debounce.IsEnabled) { & $OnSearch }
        $list=$View.List
        if (!$list.Items.Count) { return }
        $list.SelectedIndex=0
        $list.ScrollIntoView($list.SelectedItem)
        $list.UpdateLayout()
        $row=$list.ItemContainerGenerator.ContainerFromIndex(0)
        if ($row) { [void]$row.Focus() }
        $e.Handled=$true
    }.GetNewClosure())
}
function Register-WtTicketTable($View,[scriptblock]$OnOpen) {
    $View.List.Tag=$View.Across.Tag=@{View=$View; OnOpen=$OnOpen; Pressed=$null}
    Register-WtTableHead $View.Head $View.List { param($list) Set-WtTicketTableWidth $list.Tag.View }
    $View.Across.Add_SizeChanged({ param($s,$e) Set-WtTicketTableWidth $s.Tag.View })
    $View.List.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return' -and $s.SelectedItem) { $e.Handled=$true; & $s.Tag.OnOpen $s.SelectedItem } })
    $View.List.Add_GotKeyboardFocus({ param($s,$e) if ([object]::ReferenceEquals($e.NewFocus,$s)) { Set-WtTicketRowFocus $s } })
    $View.List.Add_PreviewMouseLeftButtonDown({ param($s,$e) $s.Tag.Pressed=Get-WtTicketRowItem $s $e.OriginalSource })
    $View.List.Add_MouseLeftButtonUp({ param($s,$e)
        $pressed=$s.Tag.Pressed; $s.Tag.Pressed=$null
        if ($pressed -and [object]::ReferenceEquals($pressed,(Get-WtTicketRowItem $s $e.OriginalSource))) { $e.Handled=$true; & $s.Tag.OnOpen $pressed }
    })
}
function Set-WtTicketRowFocus($List,[switch]$Show) {
    [void]$List.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action[object,object]]{
        param($list,$scroll)
        if (!$list.IsVisible -or $list.SelectedIndex -lt 0) { return }
        $list.UpdateLayout()
        if ($scroll) { $list.ScrollIntoView($list.SelectedItem); $list.UpdateLayout() }
        $row=$list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex)
        if ($row) { [void]$row.Focus() }
    },$List,[bool]$Show)
}
function Get-WtTicketRowItem($List,$Source) {
    $row=[Windows.Controls.ItemsControl]::ContainerFromElement($List,$Source)
    if ($row -is [Windows.Controls.ListBoxItem]) { $row.Content }
}
function Add-WtTicketIcon($Panel,[int]$Icon,[string]$Name,[string]$ToolTip,[scriptblock]$OnClick,$Value) {
    $button=New-WtButton '' Icon $Icon $ToolTip
    [Windows.Automation.AutomationProperties]::SetName($button,$Name)
    $button.VerticalAlignment='Center'
    if ($Panel.Children.Count) { $button.Margin='4,0,0,0' }
    $button.Tag=@{OnClick=$OnClick; Value=$Value}
    $button.Add_Click({ param($s,$e) & $s.Tag.OnClick $s.Tag.Value })
    [void]$Panel.Children.Add($button)
    $button
}

# ---- 컬럼: 번호 · 제목은 늘 보이고, 나머지는 설정의 순서와 목록에서 고른 표시를 따른다
function Get-WtTicketShown { $script:data.Preferences.View ?? $script:data.Preferences.Columns.shown }
function Get-WtTicketRoleWidth([string]$Name) {
    $text=0; foreach ($char in $Name.ToCharArray()) { $text+=$char -eq ' ' ? 4 : [int]$char -lt 0x1100 ? 7 : 12 }
    [Math]::Clamp([Math]::Ceiling(($text+38)/8)*8,88,120)   # 38 = 좌우 12씩 + 사이 4 + 화살표 10
}
function Get-WtTicketAllColumns {
    $free=@{}; $roles=@{}
    foreach ($group in (Get-WtTicketColumns $script:data)) { $free[$group.key]=$group.name }
    foreach ($role in (Get-WtTicketRoles $script:data)) { $roles[$role.key]=$role.name }
    foreach ($key in $script:data.Preferences.Columns.order) {
        if ($free.ContainsKey($key)) { @{Key=$key; Name=$free[$key]; Width=($script:freeWidths[$key] ?? 104); Kind='sub'} }
        elseif ($roles.ContainsKey($key)) { @{Key=$key; Name=$roles[$key]; Width=(Get-WtTicketRoleWidth $roles[$key]); Kind='names'} }
        elseif ($script:fixedColumns.Contains($key)) {
            $spec=$script:fixedColumns[$key]
            @{Key=$key; Name=$spec[0]; Width=$spec[1]; Kind=($key -eq 'status' ? 'sub' : 'number')}
        }
    }
}
function Update-WtTicketColumns {
    $u=$script:ui
    $shown=@(Get-WtTicketShown)
    $columns=@(@{Key='id'; Name='번호'; Width=80; Kind='number'}; @{Key='title'; Name='제목'; Width=0; Kind='main'}) +
        @(Get-WtTicketAllColumns | Where-Object { $_.Key -in $shown })
    $tinted='due' -in $shown ? 'due' : 'id'
    $signature=(@($columns | ForEach-Object { "$($_.Key)=$($_.Name)" }) -join '|')
    if ($u.ColumnSignature -ceq $signature) { return }
    $u.ColumnSignature=$signature
    $people=0
    foreach ($c in $columns) {
        if ($c.Kind -eq 'names') { $c.Field="People[$people]"; $c.Tip="PeopleTip[$people]"; $people++ }
        else { $c.Field=$c.Key.Substring(0,1).ToUpperInvariant()+$c.Key.Substring(1) }
        if ($c.Key -ceq $tinted) { $c.Tint='DueBrush'; $c.Tip='DueTip' }
    }
    $u.List.ItemTemplate=New-WtRowTemplate (Set-WtTicketHeaders $u $columns { param($key) Set-WtTicketSort $key }) -MutedBy Completed
}
function Set-WtTicketHeaders($View,[object[]]$Columns,[scriptblock]$OnSort) {
    $View.VisibleColumns=$Columns
    $View.Headers.Children.Clear(); $View.Headers.ColumnDefinitions.Clear(); $View.SortButtons=[ordered]@{}
    foreach ($c in $Columns) {
        $col=[Windows.Controls.ColumnDefinition]::new()
        $width=$c.Width ? "Ticket.Width.$($c.Key)" : ''
        if ($width) { $col.SetResourceReference([Windows.Controls.ColumnDefinition]::WidthProperty,$width) }
        $View.Headers.ColumnDefinitions.Add($col)
        $button=New-WtButton ''
        Set-WtStyle $button 'Ticket.Sort'
        [Windows.Automation.AutomationProperties]::SetName($button,$c.Name)
        $caption=New-WtText $c.Name 'Table.CellSub'; $caption.Margin=0; $caption.ToolTip=$c.Name
        $arrow=New-WtIcon 0xE70D; $arrow.FontSize=10; $arrow.Visibility='Collapsed'; $arrow.Margin='4,0,0,0'
        $row=[Windows.Controls.DockPanel]::new(); [Windows.Controls.DockPanel]::SetDock($arrow,'Right')
        foreach ($part in $arrow,$caption) { [void]$row.Children.Add($part) }
        $button.Content=$row
        $button.Tag=@{Key=$c.Key; Caption=$caption; Arrow=$arrow; OnSort=$OnSort}
        $button.Add_Click({ param($s,$e) & $s.Tag.OnSort $s.Tag.Key })
        [Windows.Controls.Grid]::SetColumn($button,$View.Headers.Children.Count)
        [void]$View.Headers.Children.Add($button)
        $View.SortButtons[$c.Key]=$button
        @{Field=$c.Field; Width=$width; Kind=$c.Kind; Tint=$c.Tint; Tip=$c.Tip}
    }
    $View.Scale=0
    Update-WtTicketWidths $View
}
function Update-WtTicketSortMarks($View,[string]$Key,[string]$Direction) {
    foreach ($button in $View.SortButtons.Values) {
        $active=$button.Tag.Key -ceq $Key
        Set-WtResource $button.Tag.Caption Foreground ($active ? 'B.Text.Primary' : 'B.Text.Tertiary')
        $button.Tag.Arrow.Visibility=$active ? 'Visible' : 'Collapsed'
        $button.Tag.Arrow.Text=[string][char]($Direction -eq 'desc' ? 0xE70D : 0xE70E)
    }
}
function Update-WtTicketWidths($View) {
    $scale=Get-WtFontScale
    if (!$View.VisibleColumns -or $View.Scale -eq $scale) { return }
    $View.Scale=$scale
    $minWidth=[Math]::Round($scale*200)   # 남는 폭을 쓰는 열의 최소 폭
    foreach ($c in $View.VisibleColumns) {
        if (!$c.Width) { continue }
        $width=[Math]::Round($scale*$c.Width); $minWidth+=$width
        $View.Pages.Resources["Ticket.Width.$($c.Key)"]=[Windows.GridLength]::new($width)
    }
    $View.ColumnWidth=$minWidth
    Set-WtTicketTableWidth $View
}
function Set-WtTicketTableWidth($View) {
    if (!$View.ColumnWidth) { return }
    $need=$View.ColumnWidth+$View.Head.Padding.Right; $most=[Math]::Max($need,$View.Across.ActualWidth)
    if ($View.Table.MinWidth -ne $need) { $View.Table.MinWidth=$need }
    if ($View.Table.MaxWidth -ne $most) { $View.Table.MaxWidth=$most }
}

# ---- 찾기 줄: 정렬 · 필터 · 컬럼
function Set-WtTicketListOptions($Options) {
    $result=Set-WtTicketPreferences $script:data @Options
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return $false }
    Update-WtTicketList -Reapply
    $true
}
function Set-WtTicketSort([string]$Key) {
    $sort=$script:data.Preferences.Sort
    $direction=!$sort.auto -and $sort.column -ceq $Key -and $sort.direction -eq 'asc' ? 'desc' : 'asc'
    [void](Set-WtTicketListOptions @{Sort=@{auto=$false; column=$Key; direction=$direction}})
}
function Switch-WtTicketAutoSort { [void](Set-WtTicketListOptions @{Sort=@{auto=(!$script:data.Preferences.Sort.auto); column='id'; direction='desc'}}) }

function Get-WtTicketFilterFields {
    $filter=$script:data.Preferences.Filter
    @{Key='status'; Name='상태'; Groups=@(,@{Name=''; Items=@(foreach ($id in 'open','hold','done') { @{Id=$id; Name=(Get-WtTicketStatus $id)} })})}
    $columns=@(Get-WtTicketColumns $script:data)
    foreach ($column in $columns) {
        $items=@(Get-WtTicketClasses $script:data $column.key)
        $top=$column.parent ? ($columns | Where-Object key -CEQ $column.parent) : $null
        $groups=if ($top) {
            foreach ($parent in (Get-WtTicketClasses $script:data $top.key)) {
                if ($filter[$top.key] -and $parent.id -cnotin $filter[$top.key]) { continue }
                $own=@($items | Where-Object parent -CEQ $parent.id | ForEach-Object { @{Id=$_.id; Name=$_.name} })
                if ($own.Count) { @{Name=$parent.name; Items=$own} }
            }
        } else { ,@{Name=''; Items=@($items | ForEach-Object { @{Id=$_.id; Name=$_.name} })} }
        @{Key=$column.key; Name=$column.name; Groups=@($groups)}
    }
    $days=$script:data.Preferences.Due.days
    @{Key='due'; Name='마감일'; Groups=@(,@{Name=''; Items=@(@{Id='late';Name='지남'},@{Id='today';Name='오늘'},@{Id='soon';Name="${days}일 안"},@{Id='later';Name='그 뒤'},@{Id='none';Name='없음'})})}
}
function Open-WtTicketFilter([string]$Field) {
    $u=$script:ui
    if (!$u.FilterFly) {
        $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.Focusable=$false; $scroll.Padding='4'
        $u.FilterRight=New-WtStack; $scroll.Content=$u.FilterRight
        New-WtTicketFilterFly $u $scroll { if (Set-WtTicketListOptions @{Filter=@{}}) { Update-WtTicketFilterFly } }
        $u.FilterField='status'
    }
    $same=$u.FilterFly.IsOpen -and (!$Field -or $Field -ceq $u.FilterField)
    if ($Field) { $u.FilterField=$Field }
    if ($u.FilterFly.IsOpen -and !$same) { Update-WtTicketFilterFly; return }
    Update-WtTicketFilterFly
    [void](Open-WtFly $u.FilterFly $u.Filter)
}
function New-WtTicketFilterFly($View,$Right,[scriptblock]$OnReset) {
    $grid=ConvertFrom-WtXaml @'
<Grid {NS}><Grid.RowDefinitions><RowDefinition Height="240"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
  <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition/></Grid.ColumnDefinitions>
  <Border Style="{DynamicResource Fly.Left}"><ScrollViewer VerticalScrollBarVisibility="Auto" Focusable="False"><StackPanel/></ScrollViewer></Border>
  <Border Grid.Row="1" Grid.ColumnSpan="2" Style="{DynamicResource Fly.Foot}"/>
</Grid>
'@
    $View.FilterFly=New-WtFly $View.Pages $grid 392 -Plain
    $View.FilterLeft=$grid.Children[0].Child.Content
    $View.FilterReset=New-WtButton '초기화'; Set-WtStyle $View.FilterReset 'Checklist.ActionLink'; $View.FilterReset.HorizontalAlignment='Left'
    $View.FilterReset.Add_Click($OnReset)
    $grid.Children[1].Child=$View.FilterReset
    [Windows.Controls.Grid]::SetColumn($Right,1); [void]$grid.Children.Add($Right)
}
function Set-WtTicketFilterLeft($View,[object[]]$Fields,[hashtable]$Filter,[string]$Now,[scriptblock]$OnField) {
    $View.FilterReset.IsEnabled=@($Filter.Values | Where-Object { $_.Count }).Count -gt 0
    $View.FilterLeft.Children.Clear(); $View.FilterFly.First=$null
    foreach ($field in $Fields) {
        $count=@($Filter[$field.Key]).Where({ $null -ne $_ }).Count
        $item=New-WtFlyItem $field.Name ($count ? "$count" : '') -On:($field.Key -ceq $Now)
        $item.Tag=@{View=$View; Key=$field.Key; OnField=$OnField}
        $item.Add_Click({ param($s,$e) & $s.Tag.OnField $s.Tag.Key; [void]$s.Tag.View.FilterFly.First.Focus() })
        [void]$View.FilterLeft.Children.Add($item)
        if ($field.Key -ceq $Now) { $View.FilterFly.First=$item }
    }
}
function Update-WtTicketFilterFly([switch]$CountsOnly) {
    $u=$script:ui; $filter=$script:data.Preferences.Filter
    $fields=@(Get-WtTicketFilterFields)
    $now=@($fields | Where-Object Key -CEQ $u.FilterField)[0] ?? $fields[0]
    $u.FilterField=$now.Key
    Set-WtTicketFilterLeft $u $fields $filter $now.Key { param($key) $script:ui.FilterField=$key; Update-WtTicketFilterFly }
    if ($CountsOnly) { return }
    $u.FilterRight.Children.Clear()
    foreach ($group in $now.Groups) {
        if ($group.Name) { [void]$u.FilterRight.Children.Add((New-WtText $group.Name 'Fly.Group')) }
        foreach ($item in $group.Items) {
            $check=New-WtFlyCheck $item.Name ($item.Id -cin $filter[$now.Key])
            $check.Tag=@{Field=$now.Key; Id=$item.Id}
            $check.Add_Click({ param($s,$e) Set-WtTicketFilterChoice $s.Tag.Field $s.Tag.Id ([bool]$s.IsChecked) })
            [void]$u.FilterRight.Children.Add($check)
        }
    }
    if (!$u.FilterRight.Children.Count) { [void]$u.FilterRight.Children.Add((New-WtText '항목이 없습니다.' 'Fly.Group')) }
}
function Set-WtTicketFilterChoice([string]$Field,[string]$Id,[bool]$On) {
    $next=$script:data.Preferences.Filter.Clone()
    $next[$Field]=@(@($next[$Field]) | Where-Object { $_ -and $_ -cne $Id }) + @($On ? $Id : $null | Where-Object { $_ })
    if (Set-WtTicketListOptions @{Filter=$next}) { Update-WtTicketFilterFly -CountsOnly }
}
function Clear-WtTicketFilterField([string]$Field) {
    $next=$script:data.Preferences.Filter.Clone(); $next.Remove($Field)
    [void](Set-WtTicketListOptions @{Filter=$next})
}
function Show-WtTicketsOfContact([string]$Id) {
    $script:ui.Search.Clear()
    $script:listChanged=$false
    Show-WtTicketList
    [void](Set-WtTicketListOptions @{Filter=@{person=$Id}})
}
function Open-WtTicketColumnFly {
    Update-WtTicketColumnFly
    [void](Open-WtFly $script:ui.ColumnFly $script:ui.Columns)
}
function Update-WtTicketColumnFly {
    $shown=@(Get-WtTicketShown)
    Set-WtTicketColumnFly $script:ui @(Get-WtTicketAllColumns) $shown (Test-WtTicketDefaultView $shown) { param($key,$on) Set-WtTicketShown $key $on } {
        if (Set-WtTicketListOptions @{View=$null}) { Update-WtTicketColumnFly }
    }
}
function Set-WtTicketColumnFly($View,[object[]]$Columns,[string[]]$Shown,[bool]$IsDefault,[scriptblock]$OnPick,[scriptblock]$OnReset) {
    if (!$View.ColumnFly) { $View.ColumnBody=New-WtStack; $View.ColumnFly=New-WtFly $View.Pages $View.ColumnBody 184 }
    $View.ColumnBody.Children.Clear()
    $click={ param($s,$e) & $OnPick $s.Tag ([bool]$s.IsChecked) }.GetNewClosure()
    foreach ($c in $Columns) {
        $check=New-WtFlyCheck $c.Name ($c.Key -in $Shown)
        $check.Tag=$c.Key
        $check.Add_Click($click)
        [void]$View.ColumnBody.Children.Add($check)
    }
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Fly.Divider'; [void]$View.ColumnBody.Children.Add($line)
    $View.ColumnReset=New-WtFlyItem '기본값으로'
    $View.ColumnReset.Add_Click($OnReset)
    $View.ColumnReset.IsEnabled=!$IsDefault
    [void]$View.ColumnBody.Children.Add($View.ColumnReset)
}
function Test-WtTicketDefaultView([string[]]$Shown) { !(Compare-Object @($Shown) @($script:data.Preferences.Columns.shown)) }
function Set-WtTicketShown([string]$Key,[bool]$On) {
    $shown=@(@(Get-WtTicketShown) | Where-Object { $_ -cne $Key }) + @($On ? $Key : $null | Where-Object { $_ })
    if (!(Set-WtTicketListOptions @{View=(Test-WtTicketDefaultView $shown) ? $null : $shown})) { return }
    $script:ui.ColumnReset.IsEnabled=!(Test-WtTicketDefaultView $shown)
}

# ---- 목록
function Initialize-WtTicketDisplay {
    $due=$script:data.Preferences.Due
    $script:display=@{Dates=@{}; Today=[datetime]::Today; Days=$due.days; Status=@{}; Names=[ordered]@{}; Roles=@(); Fields=@(); Brush=@{}}
    $keys=@($script:ui.VisibleColumns.Key)
    foreach ($group in (Get-WtTicketColumns $script:data)) {
        if ($group.key -notin $keys) { continue }
        $names=@{}
        foreach ($choice in (Get-WtTicketClasses $script:data $group.key -All)) { $names[$choice.id]=$choice.name }
        $script:display.Names[$group.key]=$names
    }
    $script:display.Roles=[string[]]@($script:ui.VisibleColumns | Where-Object Kind -eq 'names' | ForEach-Object Key)
    $script:display.Fields=@('created','edited','due','done' | Where-Object { $_ -in $keys })
    foreach ($status in 'open','hold','done') { $script:display.Status[$status]=Get-WtTicketStatus $status }
    foreach ($stage in 'late','today','soon') { $script:display.Brush[$stage]=Get-WtColorBrush $due.$stage }
}
function Set-WtTicketContainer($Container,$Item) {
    if (!$Item.id) { $Container.Tag=$null; return }
    $cache=$script:display
    $row=$Container.Tag
    if ($row -isnot [WtTicketListRow]) { $row=[WtTicketListRow]::new() }
    else { $Container.Tag=$null }  # 같은 객체여도 모든 바인딩을 새로 읽게 한다.
    $row.Id=$Item.id
    $row.Title=$Item.title
    foreach ($key in $cache.Names.Keys) { $row.$key=$cache.Names[$key][[string]$Item.$key] }
    if ($cache.Roles.Count) { Set-WtTicketRowPeople $row $Item $cache.Roles }
    $row.Status=$cache.Status[$Item.status]
    $row.Completed=$Item.status -ceq 'done'
    foreach ($field in $cache.Fields) {
        $value=[string]$Item.$field
        if (!$value) { $row.$field=''; continue }
        $day=$value.Substring(0,10)
        if (!$cache.Dates.ContainsKey($day)) { $cache.Dates[$day]=Format-WtTicketDate $day $cache.Today }
        $row.$field=$cache.Dates[$day]
    }
    $row.DueBrush=$row.DueTip=$null
    if ($Item.due -and !$row.Completed) {
        $row.DueBrush=$cache.Brush[(Get-WtTicketDueStage $Item $cache.Today $cache.Days)]
        if ($row.DueBrush) { $row.DueTip=Get-WtTicketDueTip $Item $cache.Today }
    }
    $Container.Tag=$row
    [Windows.Automation.AutomationProperties]::SetName($Container,"$($row.Id) $($row.Title)")
}
function Set-WtTicketRowPeople($Row,$Item,[string[]]$Roles) {
    $Row.People=[string[]]::new($Roles.Count); $Row.PeopleTip=[string[]]::new($Roles.Count)
    for ($i=0; $i -lt $Roles.Count; $i++) {
        $Row.People[$i]=$Row.PeopleTip[$i]=Get-WtTicketPeopleText $script:data $Item $Roles[$i]
        if ($Item.people.Count -lt 2) { continue }
        $Row.PeopleTip[$i]=@(foreach ($line in $Item.people) { if ($line.role -ceq $Roles[$i]) { Get-WtTicketPersonName $script:data $line } }) -join ', '
    }
}
function Get-WtTicketDueTip($Item,[datetime]$Today=[datetime]::Today) {
    $left=((ConvertFrom-WtDateText $Item.due)-$Today).Days
    "마감 $(Format-WtTicketDate $Item.due $Today) · $($left -lt 0 ? "$(-$left)일 지남" : ($left ? "${left}일 남음" : '오늘'))"
}

function Update-WtTicketsView {
    [void](Get-WtTicketAppData)
    if ($script:listChanged -or !$script:display -or $script:display.Today -ne [datetime]::Today) {
        if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false } else { $script:listChanged=$true }
    }
}
function Update-WtTicketList([switch]$Reapply) {
    $u = $script:ui
    $u.Debounce.Stop()
    $dataNow = $script:data
    $errorStore = @($dataNow.Store,$dataNow.Setup,$dataNow.Preferences | Where-Object State -eq 'error')[0]
    foreach ($button in $u.Add,$u.Templates,$u.Replies,$u.Contacts,$u.Filter,$u.Columns,$u.Auto) { $button.IsEnabled=!$errorStore }
    if ($errorStore) {
        $u.Empty.Children.Clear()
        $retry = New-WtButton '다시 시도'
        $retry.Add_Click({ [void](Reset-WtTicketAppData); Update-WtTicketsView })
        [void]$u.Empty.Children.Add((New-WtEmptyState $errorStore.Error @($retry)).Root)
        $u.Empty.Visibility='Visible'
        $u.Table.Visibility='Hidden'
        return
    }
    Update-WtTicketColumns
    $sort = $dataNow.Preferences.Sort
    $options=@{Filter=$dataNow.Preferences.Filter; Sort=$sort.column; Direction=$sort.direction; Auto=[bool]$sort.auto; Today=[datetime]::Today}
    $result = Find-WtTicket $dataNow $u.Search.Text -Previous $script:lastResult @options
    Set-WtInputError $u.Search $result.Reason
    if ($result.Reason) {
        if (!$Reapply) { return }
        $result = Find-WtTicket $dataNow $script:lastQuery @options
    } else { $script:lastQuery=$u.Search.Text }
    $script:lastResult=$result
    $u.Empty.Children.Clear()
    $u.Table.Visibility='Visible'
    $selected = $u.List.SelectedItem.Id
    Initialize-WtTicketDisplay
    $u.List.ItemsSource = $result.Items
    $panel=Get-WtVisualChild $u.List ([Windows.Controls.VirtualizingStackPanel])
    foreach ($container in $panel.Children) {
        if ($container -is [Windows.Controls.ListBoxItem]) { Set-WtTicketContainer $container $container.Content }
    }
    if ($selected) { $u.List.SelectedItem = $dataNow.Rows[$selected] }
    $u.CountText.Text=$result.CountText
    if ($result.Items.Count) { $u.Empty.Visibility='Collapsed' }
    else {
        $message = if ($result.Total) { '조건에 맞는 티켓이 없습니다.' } else { '티켓이 없습니다.' }
        [void]$u.Empty.Children.Add((New-WtEmptyState $message).Root)
        $u.Empty.Visibility='Visible'
    }
    $u.Conditions.Children.Clear()
    foreach ($condition in $result.ChipItems) {
        $isPerson=$condition.Key -ceq 'person'
        $chip = New-WtFilterChip $condition.Text -Open:(!$isPerson) -Trim
        $chip.Root.Margin='0,0,4,4'
        $chip.Remove.Tag=$condition.Key
        $chip.Remove.ToolTip='조건 해제'
        [Windows.Automation.AutomationProperties]::SetName($chip.Remove,"$($condition.Text) 해제")
        if (!$isPerson) { $chip.Open.Tag=$condition.Key; $chip.Open.Add_Click({ param($s,$e) Open-WtTicketFilter $s.Tag }) }
        $chip.Remove.Add_Click({ param($s,$e) Clear-WtTicketFilterField $s.Tag })
        [void]$u.Conditions.Children.Add($chip.Root)
    }
    Set-WtStyle $u.Filter ($result.ChipItems.Count ? 'Btn.Icon.On' : 'Btn.Icon')
    Set-WtStyle $u.Auto ($sort.auto ? 'Btn.Icon.On' : 'Btn.Icon')
    $u.Auto.ToolTip=$sort.auto ? "자동 정렬 켜짐`n마감 촉박한 순 → 최근 생성 순 → 완료" : '자동 정렬 꺼짐'
    [Windows.Automation.AutomationProperties]::SetItemStatus($u.Auto,($sort.auto ? '켜짐' : '꺼짐'))
    Update-WtTicketSortMarks $u ($sort.auto ? '' : $sort.column) $sort.direction
}
function Select-WtTicketListItem([string]$Id) {
    $list = $script:ui.List
    $row = $script:data.Rows[$Id]
    if (!$row -or !$list.Items.Contains($row)) { return $false }
    $list.SelectedItem=$row
    $list.ScrollIntoView($row)
    return $true
}

# ---- 알림 줄 (목록 · 템플릿 · 응답 폼). 티켓 화면은 기록 칸 위에 제 줄이 있다
function Hide-WtTicketNotice {
    $script:ui.NoticeTimer.Stop()
    $script:ui.NoticeUndo.Tag=$null
    $script:ui.Notice.Visibility = 'Collapsed'
}
function Show-WtTicketNotice([string]$Message,[scriptblock]$OnUndo,$Value) {
    $u = $script:ui
    if (!$u.NoticeTimer) { return }
    $u.NoticeTimer.Stop()
    $u.NoticeText.Text = $Message
    $u.NoticeUndo.Tag = $OnUndo ? @{Do=$OnUndo; Value=$Value} : $null
    $u.NoticeUndo.Visibility = $OnUndo ? 'Visible' : 'Collapsed'
    $u.Notice.Visibility = 'Visible'
    $u.NoticeTimer.Start()
}

# ---- 화면 이동
function Get-WtTicketFlies {
    $script:ui.FilterFly; $script:ui.ColumnFly
    if ($script:page -eq 'detail') { foreach ($key in 'TimeFly','FileFly','CardFly','RoleFly') { $script:detail.$key }; $script:detail.Finder.Fly }
    if ($script:page -eq 'contacts') { $contacts=Get-WtTicketContactPage; $contacts.FilterFly; $contacts.ColumnFly }
    if ($script:page -eq 'reply') { Get-WtTicketReplyFlies }
}
function Close-WtTicketFlies { foreach ($fly in (Get-WtTicketFlies)) { Close-WtFly $fly } }
function Test-WtTicketFlyOpen { @(Get-WtTicketFlies | Where-Object IsOpen).Count -gt 0 }
function Show-WtTicketPage([string]$Page,$Root,$Focus) {
    Close-WtTicketFlies
    Hide-WtTicketNotice
    $script:page=$Page
    $script:ui.ListPage.Visibility='Collapsed'
    $script:ui.FormHost.Child=$Root
    $script:ui.FormHost.Visibility='Visible'
    if (!$Focus) { return }
    [void]$Focus.Focus()
    [void]$Root.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,[Action]({
        if ($Root.IsVisible -and !$Root.IsKeyboardFocusWithin) { [void]$Focus.Focus() }
    }.GetNewClosure()))
}
function Push-WtTicketHistory { $script:history.Push(@{Page=$script:page; Id=($script:page -eq 'detail' ? $script:detail.Id : '')}) }
function Open-WtTicketPage([string]$Id,[switch]$Compose) {
    if (!$Id -or !$script:data.Rows[$Id] -or $script:data.Rows[$Id].deleted) { return }
    Push-WtTicketHistory
    [void](Select-WtTicketListItem $Id)
    Show-WtTicketDetail $Id -Compose:$Compose
}
function Show-WtTicketDetail([string]$Id,[switch]$Compose,[string]$Record) {
    Close-WtTicketFlies
    $script:detail=Open-WtTicketDetailView $script:data $Id $script:drafts
    $script:detail.Root.Focusable=$true
    $script:detail.Root.FocusVisualStyle=$null
    Show-WtTicketPage 'detail' $script:detail.Root ($Compose ? $script:detail.Input : $script:detail.Root)
    if ($Record) { Update-WtTicketRecordsView $script:detail $Record }
}
function Open-WtTicketRecord([string]$Id,[string]$Record) {
    if ($script:history.Count) { [void]$script:history.Pop() }
    Show-WtTicketDetail $Id -Record $Record
}
function Move-WtTicketBack {
    $previous=if ($script:history.Count) { $script:history.Pop() }
    if ($previous.Page -eq 'detail') { Show-WtTicketDetail $previous.Id }
    elseif ($previous.Page -eq 'templates') { Open-WtTicketTemplates $script:data -Back }
    else { Show-WtTicketList }
}
function Show-WtTicketList {
    $u=$script:ui
    Close-WtTicketFlies
    $script:page='list'
    $u.FormHost.Child=$null
    $u.FormHost.Visibility='Collapsed'
    $u.ListPage.Visibility='Visible'
    $script:history.Clear()
    if ($script:listChanged) {
        $scroll=Get-WtVisualChild $u.List ([Windows.Controls.ScrollViewer])
        if ($scroll) { $offset=$scroll.VerticalOffset }
        Update-WtTicketList -Reapply
        if ($scroll) { $scroll.ScrollToVerticalOffset($offset) }
        Update-WtTicketBadge
        $script:listChanged=$false
    }
    $focusList=[Action]{
        if ($script:page -ne 'list' -or !$script:ui.List.IsVisible -or [Windows.Input.Keyboard]::FocusedElement.IsVisible) { return }
        $list=$script:ui.List
        $target=$list
        if ($list.SelectedIndex -ge 0) {
            $list.UpdateLayout()
            $target=$list.ItemContainerGenerator.ContainerFromIndex($list.SelectedIndex) ?? $list
        }
        [void]$target.Focus()
    }
    $focusList.Invoke()
    [void]$u.List.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Input,$focusList)
}
function Set-WtTicketViewChanged([switch]$DeferBadge) {
    $script:listChanged=$true
    if (!$DeferBadge) { Update-WtTicketBadge; return }
    if ($script:shownCount -eq $script:data.OpenCount -or $script:badgeUpdate.Status -eq 'Pending') { return }
    $script:badgeUpdate=$script:ui.Pages.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background,[Action]{ Update-WtTicketBadge })
}
function Update-WtTicketAfterSetting([string]$Contact) {
    $script:listChanged=$true
    if (!$script:ui.Pages) { return }
    if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false }
    elseif ($script:page -eq 'detail') { Update-WtTicketInfo $script:detail; Update-WtTicketPeopleView $script:detail }
    elseif ($script:page -eq 'contacts') { Update-WtTicketContactList $Contact }
    elseif ($script:page -eq 'templates') { Open-WtTicketTemplates $script:data -Back }
    elseif ($script:page -eq 'reply') { Update-WtTicketReplyView }
}

# ---- 고치는 창으로 가는 길
function Show-WtTicketNew {
    if ($script:page -ne 'list' -or !$script:ui.Add.IsEnabled) { return }
    Close-WtTicketFlies
    Hide-WtTicketNotice
    Show-WtTicketEditor (New-WtTicketEditor $script:data new -OnSaved {
        param($row)
        Set-WtTicketViewChanged
        Update-WtTicketList -Reapply
        Open-WtTicketPage $row.id -Compose
    })
}
function Show-WtTicketEdit {
    $id=$script:detail.Id
    Show-WtTicketEditor (New-WtTicketEditor $script:data edit $script:data.Rows[$id] -OnSaved {
        param($row)
        Set-WtTicketViewChanged
        Update-WtTicketDetailView $script:detail
    } -OnRemove { Remove-WtTicketFromView })
}
function Remove-WtTicketFromView {
    $id=$script:detail.Id
    $result=Set-WtTicketDeleted $script:data $id $true
    if (!$result.Success) { Show-WtRecordNotice $script:detail $result.Reason; return }
    $script:listChanged=$true
    Show-WtTicketList
    Show-WtTicketNotice "$id 티켓을 삭제했습니다." {
        param($id)
        $result=Set-WtTicketDeleted $script:data $id $false
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Set-WtTicketViewChanged
        if ($script:page -eq 'list') { Update-WtTicketList -Reapply; $script:listChanged=$false; [void](Select-WtTicketListItem $id) }
    } $id
}

# ---- 키: 글자 하나짜리는 글 칸 · 고르기 칸 · 메뉴 · 펼침 · 창에 있지 않을 때만 듣는다
function Get-WtTicketFocusNow { [Windows.Input.Keyboard]::FocusedElement }
function Test-WtTicketTyping {
    $focus=Get-WtTicketFocusNow
    $focus -is [Windows.Controls.Primitives.TextBoxBase] -or $focus -is [Windows.Controls.ComboBox] -or $focus -is [Windows.Controls.ComboBoxItem] -or $focus -is [Windows.Controls.MenuItem]
}
function Invoke-WtTicketsKey($Pressed,$Modifiers,[switch]$Ime) {
    $mod = [string]$Modifiers; $key=[string]$Pressed
    if (Test-WtTicketFlyOpen) { return $false }
    $page=$script:page
    if ($mod -eq 'None' -and $key.Length -eq 1 -and !(Test-WtTicketTyping)) {
        switch ("$page/$key") {
            'list/T' { if ($script:ui.Templates.IsEnabled) { Open-WtTicketTemplates $script:data }; return $true }
            'list/R' { if ($script:ui.Replies.IsEnabled) { Open-WtTicketReplyPage $script:data }; return $true }
            'list/C' { if ($script:ui.Contacts.IsEnabled) { Open-WtTicketContacts $script:data }; return $true }
            'contacts/N' { Show-WtTicketContactNew; return $true }
            'detail/E' { if ($script:detail.Draft) { Show-WtTicketEdit }; return $true }
            'detail/L' { if ($script:detail.Draft) { Show-WtTicketRelationDialog $script:detail }; return $true }
            'detail/P' { if ($script:detail.Draft) { Open-WtTicketPersonAdd $script:detail }; return $true }
            'detail/R' { if ($script:detail.Draft) { Open-WtTicketReplyPage $script:data $script:detail.Id }; return $true }
        }
    }
    if ($Ime) { return $false }   # 한글을 치는 중의 다른 키는 글 칸의 것이다
    if ($mod -eq 'Control' -and $key -eq 'N') {
        if ($page -eq 'list') { Show-WtTicketNew; return $true }
        if ($page -eq 'templates') { Show-WtTicketTemplateEditor $script:data; return $true }
        if ($page -eq 'contacts') { Show-WtTicketContactNew; return $true }
    }
    if ($mod -eq 'Control' -and $key -eq 'F') {
        if ($page -eq 'list') { [void](Set-WtInputFocus $script:ui.Search); return $true }
        if ($page -eq 'contacts') { [void](Set-WtInputFocus (Get-WtTicketContactPage).Search); return $true }
    }
    if ($page -eq 'contacts' -and $key -eq 'Escape') { $search=(Get-WtTicketContactPage).Search; if ($search.Text -and $search.IsKeyboardFocusWithin) { return $false } }
    if ($page -eq 'detail') {
        if ($mod -eq 'Control' -and $key -eq 'V') { return (Invoke-WtTicketPaste $script:detail) }
        if ($mod -eq 'Control, Shift' -and $key -eq 'O') { Open-WtTicketFolder $script:detail; return $true }
        if ($key -eq 'Escape' -and ($script:detail.Editor -or $script:detail.OpenMenu.IsOpen -or $script:detail.PersonSlot.Visibility -eq 'Visible')) { return $false }
    }
    if ($page -eq 'reply' -and $mod -eq 'Control' -and $key -eq 'Return') { Copy-WtTicketReplyBody; return $true }
    if ($page -eq 'reply' -and $mod -eq 'None' -and $key -eq 'Escape' -and (Close-WtTicketReplyEdit)) { return $true }   # 원문 편집만 끝낸다
    if ($page -ne 'list' -and (($mod -eq 'None' -and $key -eq 'Escape') -or ($mod -eq 'Alt' -and $key -eq 'Left'))) {
        if ($page -eq 'reply' -and !(Save-WtTicketReplyPending)) { return $true }
        Move-WtTicketBack
        return $true
    }
    return $false
}
function Stop-WtTickets {
    if (!$script:ui.Debounce) { return }
    $script:ui.Debounce.Stop()
    $script:ui.NoticeTimer.Stop()
    $script:ui.FontProperty.RemoveValueChanged($script:ui.CountText,$script:ui.FontChanged)
    Stop-WtTicketReply
}

Register-WtAddon -Id 'tickets' -Title '티켓' -Icon 0xE9D5 -Group '일과' -Order 25 `
    -Badge { Get-WtTicketBadge } -BadgeToolTip '진행중 {0}' -BadgeKind count `
    -NewView { New-WtTicketsView } -Refresh { param($view) Update-WtTicketsView } `
    -PageKey { param($Key,$Modifiers) Invoke-WtTicketsKey $Key $Modifiers } `
    -SettingRows { New-WtTicketSettingRows } `
    -SavePending { Save-WtTicketReplyPending } `
    -ConfirmExit @{Pending={ Test-WtTicketEditorDirty }; Confirm={ Close-WtTicketEditor }} -OnExit { Stop-WtTickets } `
    -Help @('끝낼 때까지 챙길 일을 번호로 관리합니다. 기록에 메일 · 그림 · 파일을 붙이고, 응답 폼으로 회신 메일을 만듭니다.',
        '기록의 시각을 누르면 고칠 수 있고 시각 순으로 다시 놓입니다. 처음 적은 시각은 남습니다.',
        '템플릿과 응답 폼은 목록 오른쪽 위에서 엽니다. 템플릿의 체크 줄에 참고(명령 · 주의할 점)를 마크다운으로 달아 두면, 티켓에서 밑줄이 있는 그 줄의 글을 눌러 봅니다.',
        '응답 폼은 다른 탭의 대장에서 값을 불러올 수 있습니다. 위에서부터 작업, 수신, 참조, 제목, 첨부, 본문 순서로 복사하고, 복사한 줄은 체크로 남습니다.',
        '티켓의 사람은 연락처에서 고릅니다. 이름을 누르면 전화 · 메일을 복사할 수 있고, 없는 이름을 쓰면 그 자리에서 연락처가 생깁니다.',
        '자동 정렬은 마감이 가까운 티켓을 위로 올립니다. 마감일 글자 뒤의 색은 지남 · 오늘 · 임박을 뜻합니다.',
        '컬럼 · 마감일 색 · 임박 기준은 설정 → 기능 → 티켓에서 고칩니다.') `
    -Shortcuts @(@('Ctrl + N','새 티켓 · 새 템플릿','목록'),@('Ctrl + F','찾기','목록'),@('Enter','고른 티켓 열기','목록'),@('T','템플릿','목록'),@('R','응답 폼','목록'),@('C','연락처','목록'),
        @('E','편집','티켓'),@('P','사람 추가','티켓'),@('L','관련 티켓 추가','티켓'),@('R','응답 폼','티켓'),@('Ctrl + Shift + O','첨부 폴더 열기','티켓'),
        @('Ctrl + V','메일 · 그림 · 파일 · 글 붙이기','티켓'),@('Enter','기록 추가','티켓'),@('Esc / Alt + ←','뒤로','티켓'),
        @('N / Ctrl + N','새 연락처','연락처'),@('Ctrl + F','찾기','연락처'),@('Enter','고른 연락처 편집','연락처'),
        @('Enter / Shift + Enter','다음 칸 / 칸 안에서 줄 바꾸기','응답 폼'),@('Ctrl + Enter','본문 복사','응답 폼'),@('Ctrl + B','원문에서 굵게','응답 폼'),@('Esc','본문 편집 끝내기 / 뒤로','응답 폼'),
        @('Ctrl + S','저장','편집 창'),@('Shift + Enter','체크 줄에 참고 쓰기','편집 창'),@('F4 / Alt + ↓','마감일 달력','편집 창'),@('Alt + ↑ / Alt + ↓','체크 줄 · 컬럼 항목 순서 바꾸기','편집 창'))

Export-ModuleMember -Function Add-WtTicketSearch, Register-WtTicketTable, Set-WtTicketRowFocus, Set-WtTicketHeaders, Update-WtTicketSortMarks, Update-WtTicketWidths,
    New-WtTicketFilterFly, Set-WtTicketFilterLeft, Set-WtTicketColumnFly, Show-WtTicketsOfContact, Reset-WtTicketAppData
Export-ModuleMember -Function Get-WtTicketAppData, Add-WtTicketIcon, Move-WtTicketBack, Show-WtTicketPage, Push-WtTicketHistory, Show-WtTicketDetail, Show-WtTicketEdit,
    Set-WtTicketViewChanged, Update-WtTicketAfterSetting, Show-WtTicketList, Open-WtTicketPage, Open-WtTicketRecord, Show-WtTicketNotice, Get-WtTicketDueTip
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\Tickets.psm1 끝 ----

# ---- addons\tickets\TicketSetup.psm1 ----
New-Module -Name 'WorkTool.addon.tickets.TicketSetup' -ScriptBlock {
# 템플릿 목록 페이지와 설정 → 기능 → 티켓(컬럼 · 마감일 색 · 마감 임박 기준)
$ErrorActionPreference = 'Stop'

# ---- 템플릿 목록: 줄을 누르면 고치는 창이 열린다
function Show-WtTicketTemplateEditor($Data,$Template) {
    Show-WtTicketEditor (New-WtTicketEditor $Data template $Template -OnSaved { param($saved) Open-WtTicketTemplates (Get-WtTicketAppData) -Back; Set-WtTicketViewChanged -DeferBadge } -OnRemove {
        param($item)
        $data=Get-WtTicketAppData
        $result=Set-WtTicketTemplate $data -Id $item.id -Delete
        Open-WtTicketTemplates $data -Back
        if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
        Show-WtTicketNotice "「$($item.name)」 템플릿을 삭제했습니다." {
            param($id)
            $data=Get-WtTicketAppData
            $result=Restore-WtTicketTemplate $data $id
            Open-WtTicketTemplates $data -Back
            if (!$result.Success) { Show-WtTicketNotice $result.Reason }
        } $item.id
    })
}
function New-WtTicketTemplateRow($Columns,[string[]]$Cells,[switch]$Header) {
    $grid=[Windows.Controls.Grid]::new()
    for ($i=0; $i -lt $Columns.Count; $i++) {
        $col=[Windows.Controls.ColumnDefinition]::new()
        if ($Columns[$i].Width) { $col.Width=[Math]::Round((Get-WtFontScale)*$Columns[$i].Width) }
        $grid.ColumnDefinitions.Add($col)
        $cell=New-WtText $Cells[$i] ($Header ? 'Table.HeadText' : ($i ? 'Table.CellSub' : 'Table.Cell'))
        if (!$Header) { $cell.ToolTip=$Cells[$i] }
        $cell.TextTrimming='CharacterEllipsis'; $cell.TextWrapping='NoWrap'
        [Windows.Controls.Grid]::SetColumn($cell,$i)
        [void]$grid.Children.Add($cell)
    }
    $grid
}
function Open-WtTicketTemplates($Data,[switch]$Back) {
    if (!$Back) { Push-WtTicketHistory }
    $xaml=@'
<DockPanel {NS}>
  <DockPanel DockPanel.Dock="Top" Style="{DynamicResource Card.Head}" Margin="16,0,10,0">
    <StackPanel x:Name="Actions" DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center"/>
    <StackPanel x:Name="BackSlot" DockPanel.Dock="Left" Orientation="Horizontal" VerticalAlignment="Center" Margin="0,0,8,0"/>
    <TextBlock Text="템플릿" Style="{DynamicResource T.Dialog}" VerticalAlignment="Center"/>
  </DockPanel>
  <StackPanel x:Name="Offer" DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="28,8,16,16" Visibility="Collapsed"/>
  <Grid x:Name="Body" Margin="16,8,16,0"/>
</DockPanel>
'@
    $root=ConvertFrom-WtXaml $xaml
    $p=Get-WtNamedElements $root $xaml
    $p.Root=$root; $p.Data=$Data
    $p.Back=Add-WtTicketBackButton $p.BackSlot
    $p.Add=Add-WtTicketIcon $p.Actions 0xE710 '새 템플릿' '새 템플릿 (Ctrl+N)' { param($data) Show-WtTicketTemplateEditor $data } $Data
    $templates=@(Get-WtTicketTemplates $Data)
    if ($templates.Count) {
        $used=@(Get-WtTicketColumns $Data | Where-Object { $key=$_.key; @($templates | Where-Object { $_.$key }).Count })
        $columns=@(@{Name='이름'})+@($used | ForEach-Object { @{Name=$_.name; Width=136; Key=$_.key} })+@(@{Name='체크'; Width=72},@{Name='응답 폼'; Width=184})
        $replies=@{}; foreach ($form in (Get-WtTicketReplies $Data)) { $replies[$form.id]=$form.name }
        $table=[Windows.Controls.DockPanel]::new()
        $head=[Windows.Controls.Border]::new(); Set-WtStyle $head 'Ticket.Head'
        $p.Headers=New-WtTicketTemplateRow $columns @($columns.Name) -Header
        $head.Child=$p.Headers
        [Windows.Controls.DockPanel]::SetDock($head,'Top'); [void]$table.Children.Add($head)
        $list=[Windows.Controls.ListBox]::new(); Set-WtStyle $list 'List'
        [Windows.Automation.AutomationProperties]::SetName($list,'템플릿 목록')
        $list.SetResourceReference([Windows.Controls.ItemsControl]::ItemContainerStyleProperty,'Ticket.Row')
        $list.Tag=$p
        foreach ($t in $templates) {
            $item=[Windows.Controls.ListBoxItem]::new(); $item.Tag=$t
            [Windows.Automation.AutomationProperties]::SetName($item,$t.name)
            $cells=@($t.name)+@($used | ForEach-Object { Get-WtTicketClassName $Data $_.key $t.($_.key) })+@("$($t.checks.Count)줄",[string]$replies[[string]$t.reply])
            $item.Content=New-WtTicketTemplateRow $columns $cells
            [void]$list.Items.Add($item)
        }
        $list.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return' -and $s.SelectedItem) { $e.Handled=$true; Show-WtTicketTemplateEditor $s.Tag.Data $s.SelectedItem.Tag } })
        $list.Add_PreviewMouseLeftButtonDown({ param($s,$e) $s.Tag.Pressed=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource) })
        $list.Add_MouseLeftButtonUp({ param($s,$e)
            $item=[Windows.Controls.ItemsControl]::ContainerFromElement($s,$e.OriginalSource)
            $pressed=$s.Tag.Pressed; $s.Tag.Pressed=$null
            if ($item -is [Windows.Controls.ListBoxItem] -and [object]::ReferenceEquals($item,$pressed)) { $e.Handled=$true; Show-WtTicketTemplateEditor $s.Tag.Data $item.Tag }
        })
        Register-WtTableHead $head $list
        [void]$table.Children.Add($list)
        [void]$p.Body.Children.Add($table)
        $list.SelectedIndex=0
        $p.List=$list
    } else { [void]$p.Body.Children.Add((New-WtEmptyState '템플릿이 없습니다.').Root) }
    if (!$Data.Starter) {
        $text=New-WtText '기본 템플릿 12개를 넣을 수 있습니다.' 'T.Sub'; $text.VerticalAlignment='Center'; [void]$p.Offer.Children.Add($text)
        foreach ($spec in @('넣기',$false),@('닫기',$true)) {
            $link=New-WtButton $spec[0]; Set-WtStyle $link ($spec[1] ? 'Checklist.ActionLinkMuted' : 'Checklist.ActionLink'); $link.Margin='8,0,0,0'
            $link.Tag=@{Data=$Data; Dismiss=$spec[1]}
            $link.Add_Click({ param($s,$e) Invoke-WtTicketStarter $s.Tag.Data -Dismiss:$s.Tag.Dismiss })
            [void]$p.Offer.Children.Add($link)
        }
        $p.Offer.Visibility='Visible'
    }
    $script:templatePage=$p
    Show-WtTicketPage 'templates' $root ($p.List ? $p.List.SelectedItem : $p.Add)
}
function Invoke-WtTicketStarter($Data,[switch]$Dismiss) {
    $result=if ($Dismiss) { Import-WtTicketStarterPack $Data -Dismiss } else { Import-WtTicketStarterPack $Data }
    Open-WtTicketTemplates $Data -Back
    if (!$result.Success) { Show-WtTicketNotice $result.Reason; return }
    if ($Dismiss) { return }
    Set-WtTicketViewChanged -DeferBadge
    Show-WtTicketNotice "템플릿 $($result.Value.Templates)개와 응답 폼 $($result.Value.Replies)개를 넣었습니다." {
        param($data)
        $result=Import-WtTicketStarterPack $data -Undo
        Open-WtTicketTemplates $data -Back
        if (!$result.Success) { Show-WtTicketNotice $result.Reason } else { Set-WtTicketViewChanged -DeferBadge }
    } $Data
}

# ---- 설정 → 기능 → 티켓
$script:setupNames=[ordered]@{ status='상태'; created='생성일'; edited='수정일'; due='마감일'; done='완료일' }
$script:setupUi=$null
function New-WtTicketSettingRows {
    $data=Get-WtTicketAppData
    $broken=@($data.Setup,$data.Preferences | Where-Object State -eq 'error')[0]
    if ($broken) { throw $broken.Error }
    $table=New-WtStack; Set-WtStyle $table 'Setting.Table'
    $tints=New-WtStack Horizontal 8
    $days=[Windows.Controls.TextBox]::new(); Set-WtStyle $days 'Form.Input'; $days.Width=56; $days.MaxLength=2; $days.Text=[string]$data.Preferences.Due.days
    [Windows.Automation.AutomationProperties]::SetName($days,'마감 임박 기준 일수')
    $line=New-WtStack Horizontal 8; $unit=New-WtText '일 안'; $unit.VerticalAlignment='Center'; Set-WtResource $unit Foreground 'B.Text.Secondary'
    [void](Add-WtChild $line $days); [void](Add-WtChild $line $unit)
    $slot=[Windows.Controls.Grid]::new(); [void]$slot.Children.Add($tints)
    $script:setupUi=@{Data=$data; Table=$table; Tints=$tints; TintSlot=$slot; Days=$days; Rows=[ordered]@{}; TintButtons=[ordered]@{}; Fly=$null}
    $days.Add_TextChanged({ param($s,$e) Save-WtTicketDueDays $s })
    $days.Add_LostKeyboardFocus({ param($s,$e) $s.Text=[string]$script:setupUi.Data.Preferences.Due.days; Set-WtInputError $s '' })
    Update-WtTicketColumnTable
    Update-WtTicketTints
    @{ Group='컬럼'; Wide=$table; Action=@{ Text='컬럼 추가'; Click={ Show-WtTicketColumnDialog } } }
    @{ Label='마감일 색'; Control=$slot; Note='마감일 컬럼을 숨기면 번호에, 보이면 마감일에 칠합니다.' }
    @{ Label='마감 임박 기준'; Control=$line; Note='1 ~ 30일. 목록의 색과 필터가 같이 바뀝니다.' }
}

function New-WtTicketTableGrid([object[]]$Cells) {
    $grid=[Windows.Controls.Grid]::new()
    foreach ($width in 88,160,0,12) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($width) { $c.Width=$width }; $grid.ColumnDefinitions.Add($c) }
    for ($i=0; $i -lt $Cells.Count; $i++) { if ($Cells[$i]) { [Windows.Controls.Grid]::SetColumn($Cells[$i],$i); [void]$grid.Children.Add($Cells[$i]) } }
    $grid
}
function Get-WtTicketColumnSummary($Data,$Column) {
    $items=@(Get-WtTicketClasses $Data $Column.key)
    $top=$Column.parent ? (Get-WtTicketColumns $Data | Where-Object key -CEQ $Column.parent) : $null
    if ($top) { "$($top.name)별 $($items.Count)개" } elseif ($items.Count) { $items.name -join ', ' } else { '없음' }
}
function Update-WtTicketColumnTable([string]$Focus) {
    $ui=$script:setupUi; $data=$ui.Data
    $ui.Table.Children.Clear(); $ui.Rows=[ordered]@{}
    $head=[Windows.Controls.Border]::new(); Set-WtStyle $head 'Setting.TableHead'
    $head.Child=New-WtTicketTableGrid @('기본 표시','이름','선택 항목' | ForEach-Object { New-WtText $_ 'T.CaptionMuted' })
    foreach ($cell in $head.Child.Children) { $cell.VerticalAlignment='Center' }
    [void]$ui.Table.Children.Add($head)
    $free=@{}; foreach ($group in (Get-WtTicketColumns $data)) { $free[$group.key]=$group }
    $roles=@{}; foreach ($role in (Get-WtTicketRoles $data)) { $free[$role.key]=$roles[$role.key]=$role }
    $shown=@($data.Preferences.Columns.shown); $order=@($data.Preferences.Columns.order)
    foreach ($key in $order) {
        $column=$free[$key]; $name=$column ? $column.name : $script:setupNames[$key]
        if (!$name) { continue }
        $row=[Windows.Controls.Border]::new(); Set-WtStyle $row 'Setting.TableRow'
        if ($key -ceq $order[-1]) { $row.BorderThickness='0' }
        [Windows.Automation.AutomationProperties]::SetName($row,$name)
        $check=[Windows.Controls.CheckBox]::new(); Set-WtStyle $check 'Check'; $check.Margin='0'; $check.HorizontalAlignment='Left'; $check.Background=[Windows.Media.Brushes]::Transparent
        $check.Padding='0,0,8,0'
        $check.IsChecked=$key -in $shown; $check.Tag=$key
        [Windows.Automation.AutomationProperties]::SetName($check,"$name 기본 표시")
        $check.Add_Click({ param($s,$e) Set-WtTicketColumnShown $s.Tag ([bool]$s.IsChecked); $e.Handled=$true })
        $next=if ($column) { $icon=New-WtIcon 0xE76C; Set-WtStyle $icon 'Line.Glyph'; $icon }
        $grid=New-WtTicketTableGrid @($check,(New-WtText $name 'Setting.TableText'),$(if ($column) { New-WtText ($roles[$key] ? '연락처' : (Get-WtTicketColumnSummary $data $column)) 'Setting.TableSub' }),$next)
        $grip=[Windows.Controls.Border]::new(); Set-WtStyle $grip 'Setting.Grip'; $grip.ToolTip='끌어서 순서 바꾸기 (Alt+↑ · Alt+↓)'
        $mark=New-WtIcon 0xE76F; Set-WtStyle $mark 'Line.Glyph'; $grip.Child=$mark
        [Windows.Controls.DockPanel]::SetDock($grip,'Left')
        $dock=[Windows.Controls.DockPanel]::new(); [void]$dock.Children.Add($grip); [void]$dock.Children.Add($grid)
        $row.Child=$dock
        $state=@{Key=$key; Column=$column; Row=$row; Check=$check; Grip=$grip}
        $row.Tag=$grip.Tag=$state
        if ($column) {
            $row.Cursor='Hand'
            $row.Add_MouseLeftButtonUp({ param($s,$e) if (!$script:setupUi.Drag) { $e.Handled=$true; Show-WtTicketColumnDialog $s.Tag.Key } })
        }
        $row.Add_PreviewKeyDown({ param($s,$e)
            $key=$e.Key -eq 'System' ? $e.SystemKey : $e.Key
            if ((Get-WtKeyModifiers) -eq 'Alt' -and $key -in 'Up','Down') { $e.Handled=$true; Move-WtTicketColumnRow $s.Tag.Key ($key -eq 'Up' ? -1 : 1) }
            elseif ($key -eq 'Return' -and $s.Tag.Column) { $e.Handled=$true; Show-WtTicketColumnDialog $s.Tag.Key }
        })
        $grip.Add_MouseLeftButtonDown({ param($s,$e) $e.Handled=$true; $script:setupUi.Drag=@{Key=$s.Tag.Key; To=-1}; [void]$s.CaptureMouse() })
        $grip.Add_MouseMove({ param($s,$e) if ($s.IsMouseCaptured) { Update-WtTicketColumnDrag ($e.GetPosition($script:setupUi.Table).Y) } })
        $grip.Add_MouseLeftButtonUp({ param($s,$e) $e.Handled=$true; $s.ReleaseMouseCapture(); Complete-WtTicketColumnDrag })
        $grip.Add_LostMouseCapture({ $script:setupUi.Drag=$null; Update-WtTicketDropLine -1 })
        $ui.Rows[$key]=$state
        [void]$ui.Table.Children.Add($row)
    }
    if ($Focus -and $ui.Rows[$Focus]) { $ui.Table.UpdateLayout(); [void]$ui.Rows[$Focus].Row.Focus() }
}
function Set-WtTicketColumnPreference([string[]]$Order,[string[]]$Shown) {
    $ui=$script:setupUi
    $result=Set-WtTicketPreferences $ui.Data -Columns @{order=$Order; shown=$Shown}
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return $false }
    Update-WtTicketAfterSetting
    $true
}
function Set-WtTicketColumnShown([string]$Key,[bool]$On) {
    $columns=$script:setupUi.Data.Preferences.Columns
    [void](Set-WtTicketColumnPreference $columns.order @(@($columns.shown | Where-Object { $_ -cne $Key })+@(if ($On) { $Key })))
}
function Move-WtTicketColumnTo([string]$Key,[int]$To) {
    $columns=$script:setupUi.Data.Preferences.Columns
    $order=[Collections.Generic.List[string]]::new([string[]]$columns.order)
    $from=$order.IndexOf($Key)
    if ($To -lt 0 -or $To -ge $order.Count -or $To -eq $from) { return }
    $order.RemoveAt($from); $order.Insert($To,$Key)
    if (Set-WtTicketColumnPreference $order.ToArray() $columns.shown) { Update-WtTicketColumnTable $Key }
}
function Move-WtTicketColumnRow([string]$Key,[int]$Step) { Move-WtTicketColumnTo $Key ([array]::IndexOf(@($script:setupUi.Data.Preferences.Columns.order),$Key)+$Step) }
function Update-WtTicketColumnDrag([double]$Y) {
    $ui=$script:setupUi
    if (!$ui.Drag) { return }
    $to=0
    foreach ($state in $ui.Rows.Values) {
        $top=$state.Row.TranslatePoint([Windows.Point]::new(0,0),$ui.Table).Y
        if ($Y -lt $top+$state.Row.ActualHeight/2) { break }
        $to++
    }
    $ui.Drag.To=$to
    Update-WtTicketDropLine $to
}
function Update-WtTicketDropLine([int]$At) {
    $ui=$script:setupUi
    if ($ui.DropLine) { $ui.DropLine.Host.Children.Remove($ui.DropLine.Line); $ui.DropLine=$null }
    if ($At -lt 0) { return }
    $states=@($ui.Rows.Values); $last=$At -ge $states.Count
    $target=$states[$last ? -1 : $At].Row.Child.Children[1]
    $line=[Windows.Controls.Border]::new(); Set-WtStyle $line 'Setting.DropLine'; [Windows.Controls.Grid]::SetColumnSpan($line,4)
    $line.Margin=$last ? '-20,0,-20,-1' : '-20,-1,-20,0'; $line.VerticalAlignment=$last ? 'Bottom' : 'Top'
    [void]$target.Children.Add($line); $ui.DropLine=@{Host=$target; Line=$line}
}
function Complete-WtTicketColumnDrag {
    $ui=$script:setupUi; $drag=$ui.Drag
    $ui.Drag=$null; Update-WtTicketDropLine -1
    if (!$drag -or $drag.To -lt 0) { return }
    $from=[array]::IndexOf(@($ui.Data.Preferences.Columns.order),$drag.Key)
    Move-WtTicketColumnTo $drag.Key ($drag.To -gt $from ? $drag.To-1 : $drag.To)
}

# ---- 마감일 색과 임박 기준
function Get-WtTicketStageName([string]$Stage) { switch ($Stage) { late {'지남'} today {'오늘'} soon {"$($script:setupUi.Data.Preferences.Due.days)일 안"} } }
function Update-WtTicketTints {
    $ui=$script:setupUi; $due=$ui.Data.Preferences.Due
    if (!$ui.TintButtons.Count) {
        foreach ($stage in 'late','today','soon') {
            $button=[Windows.Controls.Button]::new(); Set-WtStyle $button 'Setting.Tint'; $button.Tag=$stage
            $box=[Windows.Controls.Border]::new(); Set-WtStyle $box 'Setting.TintBox'
            $label=New-WtText '' 'T.Sub'; $label.VerticalAlignment='Center'; $box.Child=$label
            $arrow=New-WtIcon 0xE70D; Set-WtStyle $arrow 'Line.Glyph'
            $line=New-WtStack Horizontal 8; [void](Add-WtChild $line $box); [void](Add-WtChild $line $arrow)
            $button.Content=$line
            $button.Add_Click({ param($s,$e) Open-WtTicketTint $s.Tag $s })
            $ui.TintButtons[$stage]=@{Button=$button; Box=$box; Label=$label}
            [void](Add-WtChild $ui.Tints $button)
        }
    }
    foreach ($stage in $ui.TintButtons.Keys) {
        $t=$ui.TintButtons[$stage]
        $t.Label.Text=Get-WtTicketStageName $stage
        $t.Box.Background=Get-WtColorBrush $due.$stage
        [Windows.Automation.AutomationProperties]::SetName($t.Button,"$($t.Label.Text) 색 고르기")
    }
}
function Get-WtTicketTintChoices {
    @{Name='살구'; Color=(Get-WtThemeColors)['Tint.Due']}
    $palette=Get-WtPalette
    foreach ($key in 'pink','yellow','green','sky','purple','gray') { @{Name=$palette[$key].Label; Color=$palette[$key].Tint} }
}
function Open-WtTicketTint([string]$Stage,$Anchor) {
    $ui=$script:setupUi
    if (!$ui.Fly) {
        $body=New-WtStack; $body.Margin='8'
        $ui.Swatches=New-WtStack Horizontal; [void]$body.Children.Add($ui.Swatches)
        $line=[Windows.Controls.DockPanel]::new(); $line.Margin='0,12,0,0'
        $apply=New-WtButton '넣기'; $apply.Margin='8,0,0,0'; [Windows.Controls.DockPanel]::SetDock($apply,'Right'); [void]$line.Children.Add($apply)
        $slot=[Windows.Controls.Grid]::new(); [void]$line.Children.Add($slot)
        $hex=[Windows.Controls.TextBox]::new(); Set-WtStyle $hex 'Form.Input'; Set-WtResource $hex 'FontFamily' 'Font.Mono'; $hex.MaxLength=7
        $hex.ToolTip='진한 색을 넣어도 은은하게 바꿉니다.'
        [Windows.Automation.AutomationProperties]::SetName($hex,'색 직접 넣기')
        $hint=New-WtText '#RRGGBB' 'Ticket.Hint'; $hex.Tag=$hint
        $hex.Add_TextChanged({ param($s,$e) $s.Tag.Visibility=$s.Text ? 'Collapsed' : 'Visible'; Set-WtInputError $s '' })
        $hex.Add_KeyDown({ param($s,$e) if ($e.Key -eq 'Return') { $e.Handled=$true; Save-WtTicketTintText } })
        [void]$slot.Children.Add($hex); [void]$slot.Children.Add($hint); [void]$body.Children.Add($line)
        $apply.Add_Click({ Save-WtTicketTintText })
        $none=New-WtButton '색 없음'; Set-WtStyle $none 'Checklist.ActionLink'; $none.HorizontalAlignment='Left'; $none.Margin='-5,8,0,0'
        $none.Add_Click({ Save-WtTicketTint '' }); [void]$body.Children.Add($none)
        $ui.Hex=$hex; $ui.TintApply=$apply; $ui.TintNone=$none
        $ui.Fly=New-WtFly $ui.TintSlot $body 246
    }
    $ui.Stage=$Stage
    $now=[string]$ui.Data.Preferences.Due.$Stage
    $ui.Swatches.Children.Clear(); $known=$false
    foreach ($choice in (Get-WtTicketTintChoices)) {
        $on=$choice.Color -eq $now; if ($on) { $known=$true }
        $swatch=[Windows.Controls.Button]::new(); Set-WtStyle $swatch ($on ? 'Setting.Swatch.On' : 'Setting.Swatch')
        $swatch.Background=Get-WtColorBrush $choice.Color; $swatch.ToolTip=$choice.Name; $swatch.Tag=$choice.Color
        [Windows.Automation.AutomationProperties]::SetName($swatch,$choice.Name)
        $swatch.Add_Click({ param($s,$e) Save-WtTicketTint $s.Tag })
        [void]$ui.Swatches.Children.Add($swatch)
    }
    $ui.Swatches.Children[$ui.Swatches.Children.Count-1].Margin='0'
    $ui.Hex.Text=$now -and !$known ? $now : ''
    [void](Open-WtFly $ui.Fly $Anchor -Right)
}
function Save-WtTicketTintText {
    $hex=$script:setupUi.Hex; $text=$hex.Text.Trim(); if ($text -and !$text.StartsWith('#')) { $text="#$text" }
    try { $color=Resolve-WtTicketDueColor $text; if (!$color) { throw '색은 #RRGGBB 형식으로 입력해야 합니다.' } }
    catch { Set-WtInputError $hex $_.Exception.Message; [void](Set-WtInputFocus $hex); return }
    Save-WtTicketTint $color
}
function Save-WtTicketTint([string]$Color) {
    $ui=$script:setupUi
    $due=$ui.Data.Preferences.Due.Clone(); $due[$ui.Stage]=$Color
    Close-WtFly $ui.Fly -Focus
    $result=Set-WtTicketPreferences $ui.Data -Due $due
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketTints
    Update-WtTicketAfterSetting
}
function Save-WtTicketDueDays($Box) {
    $ui=$script:setupUi; $days=ConvertFrom-WtWhole ($Box.Text -match '^[0-9]{1,2}$' ? [int]$Box.Text : $null) 1 30
    Set-WtInputError $Box ($null -eq $days ? '1 ~ 30의 숫자를 넣으세요.' : '')
    if ($null -eq $days -or $days -eq $ui.Data.Preferences.Due.days) { return }
    $due=$ui.Data.Preferences.Due.Clone(); $due.days=[int]$days
    $result=Set-WtTicketPreferences $ui.Data -Due $due
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketTints
    Update-WtTicketAfterSetting
}

# ---- 컬럼 편집 창. 고르기 컬럼은 상위 컬럼을 고르면 왼쪽에서 상위 항목을 고르고 오른쪽에 그 하위 항목을 적는다
function New-WtTicketColumnDialog([string]$Key) {
    $data=$script:setupUi.Data
    $columns=@(Get-WtTicketColumns $data)
    $role=$Key ? (Get-WtTicketRoles $data | Where-Object key -CEQ $Key) : $null
    $source=$role ?? ($Key ? ($columns | Where-Object key -CEQ $Key) : $null)
    $d=New-WtModal ($source ? '컬럼 편집' : '컬럼 추가')
    $d.Window.Width=640
    $d.Data=$data; $d.Key=$Key; $d.Source=$source; $d.Columns=$columns; $d.Done=$false; $d.Placed=@{}; $d.Person=[bool]$role
    $d.Body.Tag=[double]0; $d.Body.Margin='0,16,0,0'
    $isParent=$source -and @($columns | Where-Object parent -CEQ $Key).Count
    $tops=@($columns | Where-Object { $_.key -cne $Key -and !($_.parent -and $_.parent -cin $columns.key) })
    $d.Parent=($source.parent -and $source.parent -cin $tops.key) ? [string]$source.parent : ''
    $d.Items=[Collections.Generic.List[object]]::new()
    if ($source -and !$role) { foreach ($item in (Get-WtTicketClasses $data $Key)) { $d.Items.Add(@{Text=$item.name; Id=$item.id; Parent=($d.Parent ? [string]$item.parent : '')}) } }

    $grid=[Windows.Controls.Grid]::new()
    foreach ($i in 0..2) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i -eq 1) { $c.Width=16 }; $grid.ColumnDefinitions.Add($c) }
    $d.Name=[Windows.Controls.TextBox]::new(); Set-WtStyle $d.Name 'Form.Input'; $d.Name.MaxLength=20; $d.Name.Text=[string]$source.name
    [Windows.Automation.AutomationProperties]::SetName($d.Name,'이름')
    [Windows.Controls.ToolTipService]::SetIsEnabled($d.Name,$false)
    $d.Name.Add_TextChanged({ if ($script:columnDialog.NameError.Visibility -eq 'Visible') { Show-WtTicketColumnError $script:columnDialog '' } })
    $d.ParentBox=New-WtTicketCombo '상위 컬럼' '없음' @($tops | ForEach-Object { @{id=$_.key; name=$_.name} })
    $d.ParentBox.SelectedValue=$d.Parent
    if ($isParent) { $d.ParentBox.IsEnabled=$false; $d.ParentBox.ToolTip='다른 컬럼의 상위로 쓰고 있어 고를 수 없습니다.' }
    $second=if ($role) {
        $d.Usage=New-WtText (Get-WtTicketRoleUsageText $data $Key) 'Form.Value'
        @('쓰는 곳',$d.Usage)
    } elseif ($source) { @('상위 컬럼',$d.ParentBox) }
    else {
        $d.Kinds=New-WtSegmented @(@('choice','고르기'),@('person','사람')) 'choice' 'WtTicketColumnKind' { param($kind) Set-WtTicketColumnKind $script:columnDialog $kind } -Stretch
        @('종류',$d.Kinds)
    }
    $slot=0
    foreach ($pair in @('이름 (필수)',$d.Name),$second) {
        $cell=New-WtStack; [void]$cell.Children.Add((New-WtText $pair[0] 'Form.Label')); [void]$cell.Children.Add($pair[1])
        [Windows.Controls.Grid]::SetColumn($cell,$slot); $slot+=2; [void]$grid.Children.Add($cell)
    }
    $d.NameError=New-WtText '' 'T.Error'; $d.NameError.Visibility='Collapsed'; $d.NameError.Margin='0,4,0,0'; [void]$grid.Children[0].Children.Add($d.NameError)
    [void]$d.Body.Children.Add($grid)
    $d.Choice=New-WtStack; [void]$d.Body.Children.Add($d.Choice)
    if (!$source) {
        $cell=New-WtStack; $cell.Margin='0,16,0,0'; [void]$cell.Children.Add((New-WtText '상위 컬럼' 'Form.Label')); [void]$cell.Children.Add($d.ParentBox)
        [void]$d.Choice.Children.Add($cell)
    }
    $d.Panes=[Windows.Controls.Grid]::new(); $d.Panes.Margin='0,16,0,0'
    foreach ($i in 0..2) { $c=[Windows.Controls.ColumnDefinition]::new(); if ($i -eq 1) { $c.Width=16 }; $d.Panes.ColumnDefinitions.Add($c) }
    [void]$d.Choice.Children.Add($d.Panes)
    if ($role) { $d.Choice.Visibility='Collapsed' }
    $d.ErrorText=New-WtText '' 'T.Error'; $d.ErrorText.Visibility='Collapsed'; $d.ErrorText.Margin='0,4,0,0'; [void]$d.Body.Children.Add($d.ErrorText)
    if ($source) {
        $d.Remove=New-WtButton '컬럼 삭제' Danger -ToolTip '목록과 고르는 칸에서 빠집니다. 티켓에 적은 값은 남습니다.'
        if ($Key -ceq 'requester') { $d.Remove.IsEnabled=$false; $d.Remove.ToolTip='처음부터 있는 사람 컬럼이라 삭제할 수 없습니다.' }
        $d.Remove.Margin='-13,0,0,0'; $d.Remove.Tag=$d
        $d.Remove.Add_Click({ param($s,$e) $x=$s.Tag; $x.Done=$true; if ($x.Window.IsVisible) { $x.Window.Close() }; Remove-WtTicketColumnFrom $x.Key $x.Source.name })
        [void](Add-WtChild $d.LeftButtons $d.Remove)
    }
    $d.Save=New-WtButton '저장' Primary; $d.Cancel=New-WtButton '취소'
    $d.Save.IsDefault=$d.Cancel.IsCancel=$true
    $d.Save.Tag=$d.ParentBox.Tag=$d.Window.Tag=$d
    $d.Save.Add_Click({ param($s,$e) [void](Save-WtTicketColumnDialog $s.Tag) })
    [void](Add-WtChild $d.Buttons $d.Save); [void](Add-WtChild $d.Buttons $d.Cancel)
    $d.ParentBox.Add_SelectionChanged({ param($s,$e) Set-WtTicketColumnDialogParent $s.Tag ([string]$s.SelectedValue) })
    $d.Window.Add_PreviewKeyDown({ param($s,$e) if ($e.Key -eq 'S' -and (Get-WtKeyModifiers) -eq 'Control') { $e.Handled=$true; [void](Save-WtTicketColumnDialog $s.Tag) } })
    $d.Window.Add_Closing({ param($s,$e)
        $x=$s.Tag
        if ($x.Done -or $x.Initial -ceq (Get-WtTicketColumnDialogState $x)) { return }
        switch (Read-WtSaveChoice '') {
            save { $e.Cancel=$true; [void]$s.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Normal,[Action[object]]{ param($dialog) [void](Save-WtTicketColumnDialog $dialog) },$x) }
            discard { $x.Done=$true }
            default { $e.Cancel=$true }
        }
    })
    $d.Window.Add_ContentRendered({ param($s,$e) [void]$s.Tag.Name.Focus(); $s.Tag.Name.SelectAll() })
    Update-WtTicketColumnPanes $d
    $d.Initial=Get-WtTicketColumnDialogState $d
    $d
}
function Set-WtTicketColumnKind($Dialog,[string]$Kind) {
    $Dialog.Person=$Kind -eq 'person'
    $Dialog.Choice.Visibility=$Dialog.Person ? 'Collapsed' : 'Visible'
    Show-WtTicketColumnError $Dialog ''
}
function Get-WtTicketRoleUsageText($Data,[string]$Key) {
    $usage=Get-WtTicketRoleUsage $Data $Key
    $parts=@(if ($usage.Tickets) { "티켓 $($usage.Tickets)개" }; if ($usage.Contacts) { "연락처 $($usage.Contacts)명" }; if ($usage.Replies) { "응답 폼 $($usage.Replies)개" })
    $parts.Count ? $parts -join ', ' : '없음'
}
function Get-WtTicketColumnDialogState($Dialog) {
    Sync-WtTicketColumnItems $Dialog
    ConvertTo-Json -Compress @($Dialog.Name.Text.Trim(),$Dialog.Person,$Dialog.Parent,$Dialog.LineEditor.Add.Text.Trim(),$Dialog.LineEditor.Box.Text,@($Dialog.Items | ForEach-Object { "$($_.Id)|$($_.Text)|$($_.Parent)" }))
}
function Sync-WtTicketColumnItems($Dialog) {
    if (!$Dialog.LineEditor) { return }
    $others=@($Dialog.Items | Where-Object { $_.Parent -cne $Dialog.Now })
    foreach ($line in $Dialog.LineEditor.Lines) { $line.Parent=$Dialog.Now }
    $all=$others+$Dialog.LineEditor.Lines.ToArray()
    $Dialog.Items.Clear(); foreach ($item in $all) { $Dialog.Items.Add($item) }
}
function Get-WtTicketColumnParents($Dialog) { if ($Dialog.Parent) { Get-WtTicketClasses $Dialog.Data $Dialog.Parent } }
function Update-WtTicketColumnPanes($Dialog,[string]$Now) {
    $d=$Dialog
    $parents=@(Get-WtTicketColumnParents $d)
    $d.Now=if (!$d.Parent) { '' } elseif ($Now -and $Now -cin $parents.id) { $Now } elseif ($d.Now -and $d.Now -cin $parents.id) { $d.Now } else { [string]$parents[0].id }
    $d.Panes.Children.Clear(); $d.ParentRows=[ordered]@{}
    $column=0
    if ($d.Parent) {
        $left=New-WtStack; $top=$d.Columns | Where-Object key -CEQ $d.Parent
        [void]$left.Children.Add((New-WtText $top.name 'Form.Label'))
        $rows=New-WtStack; $rows.SetValue([Windows.Input.KeyboardNavigation]::DirectionalNavigationProperty,[Windows.Input.KeyboardNavigationMode]::Contained)
        foreach ($parent in $parents) {
            $count=@($d.Items | Where-Object Parent -CEQ $parent.id).Count
            $item=New-WtFlyItem $parent.name ($count ? "$count" : '') -On:($parent.id -ceq $d.Now)
            $item.Tag=@{Dialog=$d; Id=$parent.id}; $item.AllowDrop=$true
            $item.Add_Click({ param($s,$e) Select-WtTicketColumnParent $s.Tag.Dialog $s.Tag.Id })
            $item.Add_DragOver({ param($s,$e) $e.Effects=$e.Data.GetDataPresent('WtTicketColumnItem') -and $s.Tag.Id -cne $s.Tag.Dialog.Now ? 'Move' : 'None'; $e.Handled=$true })
            $item.Add_Drop({ param($s,$e) $e.Handled=$true; $line=$s.Tag.Dialog.Dragging; if ($line) { [void](Move-WtTicketColumnItem $s.Tag.Dialog $line $s.Tag.Id) } })
            $d.ParentRows[$parent.id]=$item
            [void]$rows.Children.Add($item)
        }
        if (!$parents.Count) { [void]$rows.Children.Add((New-WtText '상위 항목이 없습니다.' 'Fly.Group')) }
        [void]$left.Children.Add((New-WtTicketPane $rows)); [void]$d.Panes.Children.Add($left)
        $column=2
    }
    $d.Visible=[Collections.Generic.List[object]]::new()
    foreach ($item in $d.Items) { if ($item.Parent -ceq $d.Now) { $d.Visible.Add($item) } }
    $d.LineEditor=New-WtLineEditor $d.Visible '항목 추가' '항목 빼기' -MaxLength 50
    $d.LineEditor.Root.Tag=$d
    $d.LineEditor.Check={ param($text,$line) Test-WtTicketColumnItem $script:columnDialog $text $line }
    $d.LineEditor.OnError={ param($reason) Show-WtTicketColumnError $script:columnDialog $reason }
    $d.LineEditor.OnChange={ Update-WtTicketColumnCounts $script:columnDialog }
    $d.LineEditor.OnEdge={ param($line,$step) Move-WtTicketColumnItemAcross $script:columnDialog $line $step }
    $script:columnDialog=$d
    if ($d.Parent) {
        $d.LineEditor.Rows.Add_PreviewMouseLeftButtonDown({ param($s,$e) $script:columnDialog.DragFrom=$e.GetPosition($s); $script:columnDialog.DragRow=Get-WtTicketLineOf $e.OriginalSource })
        $d.LineEditor.Rows.Add_PreviewMouseMove({ param($s,$e)
            $x=$script:columnDialog
            if ($e.LeftButton -ne 'Pressed' -or !$x.DragRow -or $x.LineEditor.Editing) { return }
            if (($e.GetPosition($s)-$x.DragFrom).Length -lt 6) { return }
            $x.Dragging=$x.DragRow; $x.DragRow=$null
            try { [void][Windows.DragDrop]::DoDragDrop($s,[Windows.DataObject]::new('WtTicketColumnItem',$x.Dragging.Text),'Move') } finally { $x.Dragging=$null }
        })
    }
    $right=New-WtStack; [Windows.Controls.Grid]::SetColumn($right,$column); [Windows.Controls.Grid]::SetColumnSpan($right,3-$column)
    [void]$right.Children.Add((New-WtText '선택 항목' 'Form.Label')); [void]$right.Children.Add((New-WtTicketPane $d.LineEditor.Root))
    if ($d.Parent -and !$parents.Count) { $right.IsEnabled=$false }
    [void]$d.Panes.Children.Add($right)
}
function New-WtTicketPane($Content) {
    $pane=[Windows.Controls.Border]::new(); Set-WtStyle $pane 'Form.Pane'
    $scroll=[Windows.Controls.ScrollViewer]::new(); $scroll.VerticalScrollBarVisibility='Auto'; $scroll.HorizontalScrollBarVisibility='Disabled'; $scroll.Focusable=$false; $scroll.Content=$Content
    $pane.Child=$scroll
    $pane
}
function Get-WtTicketLineOf($Source) {
    for ($node=$Source; $node -is [Windows.DependencyObject]; $node=[Windows.Media.VisualTreeHelper]::GetParent($node)) {
        if ($node -is [Windows.Controls.Border] -and $node.Tag -is [hashtable] -and $node.Tag.Line) { return $node.Tag.Line }
    }
}
function Show-WtTicketColumnError($Dialog,[string]$Reason,$Control) {
    Set-WtInputError $Dialog.Name ''
    $Dialog.ErrorText.Visibility=$Dialog.NameError.Visibility='Collapsed'
    $line=$Control ? $Dialog.NameError : $Dialog.ErrorText
    $line.Text=$Reason; $line.Visibility=$Reason ? 'Visible' : 'Collapsed'
    if ($Control) { Set-WtInputError $Control $Reason; [void](Set-WtInputFocus $Control) }
}
function Test-WtTicketColumnItem($Dialog,[string]$Text,$Line) {
    foreach ($other in $Dialog.LineEditor.Lines) { if (![object]::ReferenceEquals($other,$Line) -and $other.Text -ieq $Text) { return '같은 이름의 항목이 있습니다.' } }
    if (!$Line -and $Dialog.LineEditor.Lines.Count -ge 100) { return '항목은 100개까지 쓸 수 있습니다.' }
    ''
}
function Update-WtTicketColumnCounts($Dialog) {
    if (!$Dialog.Parent) { return }
    $count=$Dialog.LineEditor.Lines.Count; $dock=$Dialog.ParentRows[$Dialog.Now].Content
    if ($dock.Children.Count -gt 1) { $dock.Children[0].Text=$count ? "$count" : ''; return }
    if (!$count) { return }
    $sub=New-WtText "$count" 'T.CaptionMuted'; $sub.VerticalAlignment='Center'; $sub.Margin='8,0,0,0'
    [Windows.Controls.DockPanel]::SetDock($sub,'Right'); $dock.Children.Insert(0,$sub)
}
function Select-WtTicketColumnParent($Dialog,[string]$Id) {
    if (!(Complete-WtLineEditor $Dialog.LineEditor)) { return }
    Sync-WtTicketColumnItems $Dialog
    Update-WtTicketColumnPanes $Dialog $Id
    $Dialog.Panes.UpdateLayout(); [void]$Dialog.ParentRows[$Id].Focus()
}
function Set-WtTicketColumnDialogParent($Dialog,[string]$Parent) {
    if ($Parent -ceq $Dialog.Parent) { return }
    [void](Close-WtLine $Dialog.LineEditor -Discard)
    Sync-WtTicketColumnItems $Dialog
    $places=[Collections.Generic.List[object]]::new(); foreach ($item in $Dialog.Items) { $places.Add(@($item,$item.Parent)) }
    $Dialog.Placed[$Dialog.Parent]=$places
    $Dialog.Parent=$Parent; $Dialog.Now=''
    $parents=@(Get-WtTicketColumnParents $Dialog)
    foreach ($item in $Dialog.Items) {
        $before=$Dialog.Placed[$Parent] | Where-Object { [object]::ReferenceEquals($_[0],$item) } | Select-Object -First 1
        $item.Parent=if (!$Parent) { '' } elseif ($before) { $before[1] } else { [string]$parents[0].id }
    }
    $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog
}
function Move-WtTicketColumnItem($Dialog,$Line,[string]$To,[switch]$First) {
    if ($To -ceq $Dialog.Now) { return $false }
    if (@($Dialog.Items | Where-Object { $_.Parent -ceq $To -and $_.Text -ieq $Line.Text }).Count) { Show-WtTicketColumnError $Dialog '옮길 곳에 같은 이름의 항목이 있습니다.'; return $false }
    Remove-WtLine $Dialog.LineEditor $Line
    Sync-WtTicketColumnItems $Dialog
    $Line.Parent=$To
    if ($First) { $Dialog.Items.Insert(0,$Line) } else { $Dialog.Items.Add($Line) }
    $now=$Dialog.Now; $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog $now
    $true
}
function Move-WtTicketColumnItemAcross($Dialog,$Line,[int]$Step) {
    if (!$Dialog.Parent) { return }
    $ids=@($Dialog.ParentRows.Keys); $to=[array]::IndexOf($ids,$Dialog.Now)+$Step
    if ($to -lt 0 -or $to -ge $ids.Count -or !(Move-WtTicketColumnItem $Dialog $Line $ids[$to] -First:($Step -gt 0))) { return }
    $Dialog.LineEditor=$null
    Update-WtTicketColumnPanes $Dialog $ids[$to]
    $Dialog.Panes.UpdateLayout()
    $row=$Dialog.LineEditor.Rows.Children | Where-Object { [object]::ReferenceEquals($_.Tag.Line,$Line) } | Select-Object -First 1
    if ($row) { [void]$row.Tag.Text.Focus() }
}
function Save-WtTicketColumnDialog($Dialog) {
    $d=$Dialog; $name=$d.Name.Text.Trim(); $before=[string]$d.Source.name
    if (!$d.Person -and !(Complete-WtLineEditor $d.LineEditor)) { return $false }
    if (!$name) { Show-WtTicketColumnError $d '이름을 입력하세요.' $d.Name; return $false }
    $result=if ($d.Person) {
        $d.Key ? (Set-WtTicketColumn $d.Data rename $d.Key $name) : (Set-WtTicketColumn $d.Data add -Name $name -Kind person)
    } else {
        Sync-WtTicketColumnItems $d
        Save-WtTicketColumn $d.Data $d.Key $name $d.Parent @($d.Items | ForEach-Object { @{id=$_.Id; name=$_.Text; parent=$_.Parent} })
    }
    if (!$result.Success) { Show-WtTicketColumnError $d $result.Reason ($result.Reason -match '컬럼' ? $d.Name : $null); return $false }
    $view=$d.Data.Preferences.View
    if ($d.Person -and !$d.Key -and $null -ne $view) { [void](Set-WtTicketPreferences $d.Data -View (@($view)+$result.Value.key)) }
    $d.Done=$true
    if ($d.Window.IsVisible) { $d.Window.Close() }
    Update-WtTicketColumnTable $result.Value.key
    Update-WtTicketAfterSetting
    if ($before -and $before -cne $name) { Show-WtTicketRenamed $result.Value.key $before $name }
    $true
}
function Show-WtTicketRenamed([string]$Key,[string]$Before,[string]$Now) {
    $final=[int]$Now[-1]-0xAC00; $final=$final -ge 0 -and $final -lt 11172 ? $final % 28 : 0   # 끝 글자의 받침. 없거나 ㄹ(8)이면 「로」
    Show-WtSettingNotice "「$Before」 컬럼의 이름을 「$Now」$($final -in 0,8 ? '로' : '으로') 바꿨습니다." {
        param($old)
        $result=Set-WtTicketColumn $script:setupUi.Data rename $old.Key $old.Name
        if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
        Update-WtTicketColumnTable $old.Key
        Update-WtTicketAfterSetting
    } @{Key=$Key; Name=$Before}
}
function Show-WtTicketColumnDialog([string]$Key) { Show-WtModal (New-WtTicketColumnDialog $Key).Window }
function Remove-WtTicketColumnFrom([string]$Key,[string]$Name) {
    $data=$script:setupUi.Data
    $before=@{Key=$Key; Order=@($data.Preferences.Columns.order); Shown=@($data.Preferences.Columns.shown); View=$data.Preferences.View}
    $left=(Get-WtTicketRoleUsage $data $Key).Tickets
    $result=Set-WtTicketColumn $data remove $Key
    if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
    Update-WtTicketColumnTable
    Update-WtTicketAfterSetting
    Show-WtSettingNotice "「$Name」 컬럼을 삭제했습니다.$($left ? " 티켓 ${left}개에 남아 있습니다." : '')" {
        param($before)
        $data=$script:setupUi.Data
        $result=Set-WtTicketColumn $data restore $before.Key
        if ($result.Success) { $result=Set-WtTicketPreferences $data -Columns @{order=$before.Order; shown=$before.Shown} -View $before.View }
        if (!$result.Success) { Show-WtSettingNotice $result.Reason; return }
        Update-WtTicketColumnTable $before.Key
        Update-WtTicketAfterSetting
    } $before
}

Export-ModuleMember -Function Open-WtTicketTemplates, Show-WtTicketTemplateEditor, New-WtTicketSettingRows
} | Import-Module -Force -DisableNameChecking -Global
# ---- addons\tickets\TicketSetup.psm1 끝 ----

Export-ModuleMember -Function @()
