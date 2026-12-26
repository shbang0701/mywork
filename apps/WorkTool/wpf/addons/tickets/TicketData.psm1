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

# 원자료는 저장 핸들에 둔다. 표에서 읽는 칸만 형식이 정해진 작은 객체로 만든다.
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

# 날짜의 엄격한 형식 검사를 관리 코드 호출 하나로 묶는다. 줄마다 참조 인수를 포장하지 않는다.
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


# 옛 판의 요청자 글은 첫 요청자의 저장 이름과만 견준다. 다른 역할은 순서대로 남긴다.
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
# 저장 원소를 순서대로 읽는 대리자다. 실행 중인 스크립트에 줄마다 되돌아오지 않고
# 형식 변환과 날짜 검사를 마친다. 실패한 원소의 원문과 번호는 호출자가 따로 보존한다.
function New-WtTicketReader([type]$SummaryType=[WtTicketSummary]) {
    $e=[Linq.Expressions.Expression]
    $inputItem=$e::Parameter([object],'item')
    # 목록 형식은 초기값과 생성자 동작이 없는 자료 칸뿐이다. 읽을 때마다 스크립트 생성자를 거치지 않는다.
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
# 정상 목록은 번호 검사와 두 사전 채우기도 한 번의 관리 코드 루프로 끝낸다.
# 손상·중복·옛 객체가 섞이면 원문 순서에 따라 아래 복구 경로가 정확히 다시 센다.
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
    # 원문 위치가 저장할 자리다. 큰 목록은 각 줄의 변환만 나눠서 하고 번호표는 원래 순서로 채운다.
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

# Index는 같은 상위 안에서 0부터 센다. 상위를 옮기면 새 상위 끝에 놓는다.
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
# 편집 창에서 고친 것을 한 번에 저장한다. 목록에서 빠진 항목은 지우지 않고 removed로 남기고, 같은 이름을 다시 넣으면 그 항목을 되살린다.
# 뺀 상위 항목 아래의 항목은 창에 보이지 않으므로 그대로 둔다(상위를 되살리면 함께 돌아온다)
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
        # 새 컬럼은 목록에서 표시를 바꿔 둔 사람에게도 바로 보인다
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
    # 검증 중에는 복사본만 고친다. 실패한 칸의 위치는 폼에 돌려준다.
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
            # 옛 화면은 글만 넘긴다. 설명을 함께 편집한 경우에만 기존 짝을 교체한다.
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

# 방금 지운 템플릿을 되돌린다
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

# 손상된 행을 제외했거나 복구한 경우에만 저장 위치와 검색 위치가 다르다.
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

# 역할 키와 찾는 글은 식을 부를 때 받는다. 사람 이름은 검색 글에 복사하지 않는다.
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

# 연산과 열별로 한 번만 컴파일한다. 행·분류·조건은 호출마다 묶고 캐시에 남기지 않는다.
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
                # 오늘과 임박 마지막 날은 조회마다 한 번만 계산한다.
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
    # 바꿀 칸만 교체한다. 안쪽 배열이나 객체를 제자리에서 고치지 않는다.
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
    # 상세와 목록 모두 같은 저장 대기열에 넣고, 변경 행과 검색 결과는 즉시 교체한다.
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

# 새 이름으로 넣을 때만 연락처를 만든다. 옛 티켓을 읽거나 고칠 때에는 이름만 있는 줄을 그대로 둔다.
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
            # 경로 뒤에 붙은 문장 부호는 링크에 넣지 않는다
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
                    # {{로 연 것이 있을 때만 }}가 괄호 글자 하나다. 아니면 PowerShell의 괄호 둘이다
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
        # 작업 하나가 끝나면 닫지 않은 괄호를 거둔다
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
        # 작업의 괄호는 위에서 줄을 넘어 셌다. 나머지는 한 줄 안에서 본다
        if ($braces.Bad -or ($places[$i] -eq 'plain' -and ($rest -replace '\{[^{}]*\}') -match '[{}]')) { [void]$bad.Add($i+1) }
    }
    foreach ($n in $braces.Open) { [void]$bad.Add($n) }
    foreach ($n in $bad) { $doc.Errors+=@{Line=$n;Message="${n}번째 줄의 { } 짝이 맞지 않습니다."} }
    $doc.Names=@($names.Keys); $doc.Optional=@($optional.Keys); $doc.People=@($people.Keys)
    $doc
}

function Get-WtTicketReplyVariables([string]$Body) { (Split-WtTicketReplyDocument $Body).Names }

# Values에는 직접 입력한 값만 둔다. 티켓에서 가져올 값은 읽을 때마다 계산한다.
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

# 한 사람씩 나눈 글. 메일이 하나이고 그 뒤에 쉼표로 이은 글이 없으면 「성, 이름 <메일>」일 수 있어 쉼표로 나누지 않는다. 따옴표 안의 쉼표도 그대로 둔다
function Split-WtReplyPeople([string]$Text) {
    foreach ($part in ($Text -split '[;\r\n]+')) {
        $one=[regex]::Matches($part,$script:replyMail).Count -eq 1 -and $part -notmatch "$($script:replyMail)[\s>)`"']*,\s*[^\s,]"
        foreach ($line in $(if ($one) { $part } else { foreach ($m in [regex]::Matches($part,'(?:"[^"@]*"|''[^''@]*''|[^,])+')) { $m.Value } })) { if ($line.Trim()) { $line } }
    }
}

# → @{Name;Mail;Account} 목록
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

# 이 값을 사람으로 볼지. 받는 사람이나 .계정으로 쓰는 이름($Known)은 메일이 있으면 사람이다.
# 그 밖에는 토막이 모두 「이름 메일」 꼴일 때만 그렇게 본다. 메일 주소가 섞인 안내 글에서 주소가 빠지지 않게 한다
# 메일이 없는 토막은 짧은 이름만 받는다. 이름 뒤 괄호의 부서는 숫자가 있어도 된다(영업1팀). 세 자리부터는 전화번호로 본다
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

# 조각의 값에 글을 채운다. 비워도 되는 값이 비었으면 $false이고, 그 줄은 빠진다. 제목(subject)은 한 줄뿐이라 빼지 않고 그 값만 비운다. 빈 값(Gaps)과 계정을 모르는 사람(NoAccount)은 $Out에 모은다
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

# 화면에 보일 조각: @{Text; Name(값에서 온 글이면 그 이름); Gap(비어 있으면 그 자리에 보일 글)}. 링크 안의 값도 하나씩 준다
function Get-WtReplyParts([object[]]$Pieces) {
    foreach ($piece in $Pieces) { foreach ($part in $(if ($piece.Kind -eq 'link') { $piece.Parts } else { $piece })) { @{Text=[string]$part.Text;Name=[string]$part.Token.Name;Gap=[string]$part.Gap} } }
}

# 서식이 없는 글(작업, 제목, 첨부). 그 줄이 빠지면 $null. $Out.Lines에 줄마다 화면에 보일 조각을 모은다
function Expand-WtReplyLine($State,[string]$Line,[string]$Place,$Out,$Braces) {
    $pieces=@(Split-WtReplyLine $Line ($Place -eq 'subject' ? 'plain' : $Place) $State.Doc.Limit $Braces)
    if (!(Set-WtReplyPieces $State $pieces $Place $Out)) { return $null }
    $Out.Lines+=,@(Get-WtReplyParts $pieces)
    -join @(foreach ($piece in $pieces) { $piece.Text })
}

# 받는 사람 한 줄. 메일로 겹침을 보고 이미 나온 사람($Seen)은 뺀다. 비워도 되는 값이 비면 그 사람만 빠진다
function Get-WtReplyRecipients($State,[string]$Line,[hashtable]$Seen) {
    $out=@{Gaps=@();NoAccount=@();Text='';Count=0;People=@();Excluded=@();Lines=@()}
    $parts=[Collections.Generic.List[object]]::new()
    # 쉼표로 적은 사람도 하나씩 본다. 따옴표 안의 쉼표는 이름의 일부다
    foreach ($part in [regex]::Split($Line,';(?![^{}]*\})|,(?![^{}]*\})(?=(?:[^"]*"[^"]*")*[^"]*\z)')) {
        $pieces=@(Split-WtReplyLine $part plain $State.Doc.Limit)
        foreach ($piece in $pieces) { if ($piece.Kind -eq 'value' -and !$piece.Token.Part) { $piece.Token.Part='메일'; $piece.Whole=$true } }
        $gaps=$out.Gaps.Count
        if (!(Set-WtReplyPieces $State $pieces plain $out) -or $out.Gaps.Count -gt $gaps) { continue }
        $from=[string]@(foreach ($piece in $pieces) { if ($piece.Whole) { $piece.Token.Name } })[0]
        # 이름도 알아야 뺀 사람을 알릴 수 있으므로 값은 쓴 그대로 읽는다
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

# 본문 한 줄(표에서는 한 칸)의 HTML과 보통 글, 화면에 그릴 조각 Runs @{Text;Name;Gap;Look(red, bold);Link}. 표시를 먼저 짝지은 뒤 값은 글자로만 넣으므로 값 안의 **, !!, |, <가 서식이 되지 않는다
function ConvertTo-WtReplyInline([object[]]$Pieces,$Style) {
    # 짝이 없는 표시와 사이에 아무것도 없는 표시(****)는 글자 그대로 둔다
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

    # 1차로 원문에서 표와 번호를 구분하고, 그 다음에 변수 값을 글자로 넣는다.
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
        # 비워도 되는 값이 빈 줄은 없는 줄이다. 표나 번호가 거기서 끊기지 않는다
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
            # 앞의 번호 줄이 빠졌으면 보통 글의 번호도 이어지게 다시 센다. HTML의 번호는 Outlook이 센다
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

# 지금 이름에 먼저 자리를 준다. 같은 폼에서 옛 이름을 여러 번 써도 쓰는 곳은 하나다.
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
    # 티켓마다 스크립트를 부르지 않게 식으로 센다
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
    # 앞 판에서 {이름?}, {이름.메일}처럼 이름의 일부로 쓰던 값은 지금 이름의 직접 쓴 값으로 읽는다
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
        # 직접 쓴 값 > 고른 공급자의 값 > 티켓의 칸. 공급자에서 비어 있는 값은 없는 것으로 본다
        $first=([string]$given[$key]).Trim() ? 'source' : 'ticket'
        $origins[$key]=if ($key -in $blank) { 'blank' } elseif ($null -ne $written) { 'manual' } elseif ($first -eq 'source' -or $auto[$key]) { $first } else { '' }
        $values[$key]=$key -in $blank ? '' : ($written ?? ($first -eq 'source' ? $given[$key] : $auto[$key]) ?? '')
    }
    $result=ConvertTo-WtTicketReply $form.body $values $blank
    $result.Form=$form; $result.Manual=$manual; $result.Origins=$origins; $result.Sources=$sources
    $result
}
# 티켓이 폼에 주는 이름과 지금 값, 원문에 넣을 이름을 고르는 자리에 보인다. 티켓 없이 열었으면 값은 비어 있다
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
# 티켓의 사람 칸 하나. 연락처에 메일이 있으면 「이름 메일」로 준다. 메일이 하나도 없으면 앞 판과 같이 이름만 쉼표로 잇는다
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
            # 대장을 읽지 못해도 폼은 열린다. 값은 직접 쓸 수 있다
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

# 폼마다 직접 쓴 값과 고른 항목을 함께 저장한다. 티켓이 없으면 메모리에만 둔다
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
# 고르기 앞으로 되돌린다. 그사이 새로 쓴 값은 지우지 않고, 그 뒤에 다른 항목을 골랐으면 되돌리지 않는다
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
        # 새 규격의 폼은 본문만 다 찼으면 남긴다. 결재선을 아직 몰라도 본문은 완성일 수 있다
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

# 기본 자료는 가져올 때만 만든다. 번호 대신 이름으로 기존 자료와 연결한다.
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
# Set-WtTicketPerson의 add는 끝에 넣고, 이어지지 않은 줄이면 새 연락처를 만들기 때문에 되돌리기에 쓸 수 없다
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
