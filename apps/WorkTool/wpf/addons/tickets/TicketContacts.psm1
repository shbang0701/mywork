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
# 한글은 치는 동안 끝 글자가 바뀐다(이 → 잉 → 이여 → 이영). 끝 글자를 마저 치면 될 수 있는 글자까지 넣은 식을 돌려준다. 끝이 한글이 아니면 $null
function Get-WtTypingPattern([string]$Text) {
    $first='ㄱㄲㄴㄷㄸㄹㅁㅂㅃㅅㅆㅇㅈㅉㅊㅋㅌㅍㅎ'; $last=' ㄱㄲㄳㄴㄵㄶㄷㄹㄺㄻㄼㄽㄾㄿㅀㅁㅂㅄㅅㅆㅇㅈㅊㅋㅌㅍㅎ'
    # 첫소리 하나로 시작하는 글자 전부
    $any={ param($sound) $at=0xAC00+588*$first.IndexOf($sound); "[$sound$([char]$at)-$([char]($at+587))]" }
    $end=$Text[-1]; $head=[regex]::Escape($Text.Substring(0,$Text.Length-1))
    if ($first.Contains($end)) { return $head+(& $any $end) }
    $code=[int]$end-0xAC00
    if ($code -lt 0 -or $code -gt 11171) { return }
    $tail=$code%28; $open=0xAC00+$code-$tail
    if (!$tail) {
        # 받침이 없으면 받침이 붙거나, ㅗ · ㅜ · ㅡ 뒤에 모음이 하나 더 온다
        $more=@{8=3;13=3;18=1}[[int][Math]::Floor($code%588/28)]
        return "$head[$end-$([char]($open+28*$more+27))]"
    }
    # 받침은 겹받침이 되거나, 다음 글자의 첫소리로 넘어간다
    $grown=[char]($open+(@{1=3;4=6;8=15;17=18}[$tail] ?? $tail))
    $split=@{ㄳ='ㄱㅅ';ㄵ='ㄴㅈ';ㄶ='ㄴㅎ';ㄺ='ㄹㄱ';ㄻ='ㄹㅁ';ㄼ='ㄹㅂ';ㄽ='ㄹㅅ';ㄾ='ㄹㅌ';ㄿ='ㄹㅍ';ㅀ='ㄹㅎ';ㅄ='ㅂㅅ'}[[string]$last[$tail]]
    $stay=$split ? [char]($open+$last.IndexOf($split[0])) : [char]$open
    "$head(?:[$end-$grown]|$stay$(& $any ($split ? $split[1] : $last[$tail])))"
}
function Find-WtTicketContact($Data,[string]$Query) {
    # 세 칸을 따로 견준다. 글자를 칠 때마다 연락처마다 스크립트를 부르지 않는다.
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
# 한 티켓에 여러 역할로 있어도 하나로 센다. 티켓마다 스크립트를 부르지 않는다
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
# 열마다 빈 칸인지와 정렬할 값. 한 번만 컴파일한다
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
# Filter: company · role은 값들이고 값이 없는 연락처는 빈 글이다. dept는 「회사명 줄바꿈 부서명」 한 글이라 다른 회사의 같은 부서와 섞이지 않는다.
# 티켓 수는 티켓을 모두 돌아야 하므로 여기서 세지 않는다. 필요한 화면이 Counts(Get-WtTicketContactCounts)를 한 번 세어 넘긴다
function Get-WtTicketContacts($Data,[string]$Query,$Filter=@{},[string]$Sort='name',[string]$Direction='asc',$Counts) {
    if (!$Counts -and $Sort -eq 'tickets') { $Counts=Get-WtTicketContactCounts $Data }
    $roles=[Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
    foreach ($role in (Get-WtTicketRoles $Data)) { $roles[$role.key]=$role.name }
    $e=[Linq.Expressions.Expression]; $empty=$e::Constant(''); $extensions=[Collections.Generic.CollectionExtensions]
    # 화면에 쓰는 줄. 생성자를 거치지 않고 칸만 채운다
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

    # 빈 칸은 방향과 상관없이 끝에. 값이 같으면 이름순이다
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
