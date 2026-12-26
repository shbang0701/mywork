<#
.SYNOPSIS
    공유폴더 대장의 자료(저장, 역인덱스, 편집, 변경 이력, 다른 탭에 주는 값)와 AD에서 가져오기(명령어, 결과 읽기, 비교, 반영, 실행 취소)를 임시 데이터로 검사한다.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 창을 띄우지 않고 실제 데이터 폴더(문서\WorkTool)를 쓰지 않는다. 이름, 경로, 계정은 모두 가짜다.
    성능은 가짜 결과 파일 2 MB(2만 줄)와 6 MB(7만 줄)를 화면 밖에서 읽고 비교한 시간이다. 세 번 가운데 가장 빠른 것으로 판정한다.
    공유폴더 300개가 한꺼번에 바뀐 결과를 반영하고 이력을 저장하는 시간, 구성원 3,000명의 표를 만드는 시간도 잰다. 한도는 바쁜 PC에서도 지나가게 넉넉하다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/workflows/shares/Test-Shares.ps1
#>
#Requires -Version 7.6
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot '../../../tests/TestKit.ps1')
Import-WtTestCore
Import-Module (Join-Path (Split-Path $PSScriptRoot -Parent) 'Workflows.psm1') -Force -DisableNameChecking
foreach ($file in 'SharesData', 'SharesSync') { Import-Module (Join-Path $PSScriptRoot "$file.psm1") -Force -DisableNameChecking }

$at = '2026-12-21T08:50:00+09:00'
$later = '2026-12-23T09:40:00+09:00'
$csvHead = '"Domain","Group","SamAccountName","Name","Department","Mail","Enabled"'

function Invoke-ShareCase([string]$CaseName, [scriptblock]$Check) {
    $test = New-WtTestData 'shares'
    try {
        $data = Open-WtShareData
        . $Check
        Wait-WtTestWrites
        if (@(Get-WtDataUnsaved).Count) { throw '보류된 쓰기가 있습니다.' }
    } catch { throw "$CaseName (줄 $($_.InvocationInfo.ScriptLineNumber)) $($_.Exception.Message)" }
    finally { Remove-WtTestData $test }
}
function Confirm-Share($Result) { if (-not $Result.Success) { throw "$($Result.Field) $($Result.Reason)" }; $Result }
function Test-ShareRefused($Result, [string]$Field) { -not $Result.Success -and $Result.Reason -and $Result.Field -ceq $Field }

# 가짜 결과 글: 그룹 → 계정 목록. 사람 정보는 $People에 준 것만 다르다
function New-AdText([Collections.IDictionary]$Groups, [string]$Fqdn = 'corp.example', [hashtable]$People = @{}, [switch]$Bare) {
    $rows = @(foreach ($group in $Groups.Keys) {
            "`"$Fqdn`",`"$group`",,,,,"
            foreach ($account in $Groups[$group]) {
                $p = $People[$account] ?? @{}
                $cells = @($account, ($p.name ?? "이름-$account".ToLowerInvariant()), ($p.dept ?? '영업1팀'), ($p.mail ?? "$account@$Fqdn".ToLowerInvariant()), ($p.enabled ?? 'True'))
                "`"$Fqdn`",`"$group`"," + (@(foreach ($cell in $cells) { if ($cell -eq '') { '' } else { '"' + $cell.Replace('"', '""') + '"' } }) -join ',')
            }
        })
    $lines = @($csvHead; $rows) + $(if (-not $Bare) { "`"$Fqdn`",`"#end`",,`"$($rows.Count)`",,," })
    ($lines -join "`r`n") + "`r`n"
}
# 도메인 하나와, AD에서 온 공유폴더 둘(Sales: 그룹 둘, HR: 그룹 둘)이 있는 대장
function New-ShareLedger($Data) {
    $domain = (Confirm-Share (Add-WtShareDomain $Data '본사' 'corp.example')).Value
    $plan = Compare-WtShareAdText (New-AdText ([ordered]@{ SG_Sales_W = 'yhpark', 'SGSon'; SG_Sales_R = 'sgson', 'cskim', 'hnjung'; SG_HR_W = @('yhpark'); SG_HR_R = @('cskim') }) -People @{ SGSon = @{ enabled = 'False' } }) (New-WtShareAdSnapshot $Data $domain.id)
    foreach ($new in $plan.NewFolders) { $new.Selected = $true; $new.Path = "\\NAS-01\$($new.Key -replace '^SG_')_Share" }
    [void](Confirm-Share (Apply-WtShareAdSync $Data $plan $at))
    $domain
}
# 대장의 모습 하나를 글로. 앞뒤가 같은지 견줄 때 쓴다(사전의 순서는 뜻이 없으므로 키 순서로 적는다)
function Get-ShareShape($Data) {
    $lines = @(foreach ($table in 'Users', 'Groups') { foreach ($key in ($Data.$table.Keys | Sort-Object)) { "$table $key " + (ConvertTo-Json $Data.$table[$key] -Compress) } }
        foreach ($item in $Data.Items) { ConvertTo-Json $item -Depth 6 -Compress })
    $lines -join "`n"
}
function Get-ShareByName($Data, [string]$Name) { $Data.Folders | Where-Object name -CEQ $Name }

# ---- 자료 ------------------------------------------------------------------------------------
Invoke-ShareCase '입력 읽기' {
    $sizes = foreach ($text in '500', '500 GB', '500gb', '1.5 TB', '1.5T', ' 0.5 TB ', '0', '12.5', '', '1,024', '-1', '5 PB', '500 B', '1e3') { $size = ConvertFrom-WtShareSize $text; if ($null -eq $size) { 'x' } else { $size.ToString([cultureinfo]::InvariantCulture) } }
    Assert-WtTest '용량: 500, 500 GB, 1.5 TB를 GB로 읽고(1 TB는 1024 GB) 나머지는 거절한다' (($sizes -join '|') -ceq '500|500|500|1536|1536|512|0|12.5|x|x|x|x|x|x') ($sizes -join '|')
    Assert-WtTest '용량: 1024 GB부터 TB로 적고, 정수는 정수로 둔다' (
        (@(500, 412.25, 1024, 1536, 0, $null | ForEach-Object { Format-WtShareSize $_ }) -join '|') -ceq '500 GB|412.3 GB|1 TB|1.5 TB|0 GB|' -and (ConvertFrom-WtShareSize '500 GB') -is [long])
    $dates = foreach ($text in '2019-03-14', '2019-03', '2019', '20190314', '2019.3.14', '2019/3/4', '201903', '2019-02-30', '2019-13', '2019-3.14', '19-03-14', '0019', '') { (ConvertFrom-WtShareDate $text) ?? 'x' }
    Assert-WtTest '최초 생성일: 아는 데까지만 읽고, 없는 날과 섞인 구분은 거절한다' (($dates -join '|') -ceq '2019-03-14|2019-03|2019|2019-03-14|2019-03-14|2019-03-04|2019-03|x|x|x|x|x|x') ($dates -join '|')
    $split = Split-WtSharePath ' "\\NAS-01\Team\Sales_Share\" '
    Assert-WtTest '경로에서 스토리지와 이름을 얻는다' ($split.Storage -ceq 'NAS-01' -and $split.Name -ceq 'Sales_Share' -and (Split-WtSharePath '\\NAS-01').Name -ceq '')
}

Invoke-ShareCase '도메인과 새 공유폴더' {
    Assert-WtTest '처음에는 비어 있고 파일을 만들지 않는다' (-not $data.Error -and $data.Folders.Count -eq 0 -and @(Find-WtShare '').Count -eq 0 -and -not (Test-WtStore 'shares/folders'))
    $hq = (Confirm-Share (Add-WtShareDomain $data ' 본사 ' 'Corp.Example' '')).Value
    $br = (Confirm-Share (Add-WtShareDomain $data '지사' 'sub.example' '지사 AD 서버')).Value
    Assert-WtTest '도메인: 짧은 id를 차례로 붙이고, 같은 이름과 주소는 거절한다' ($hq.id -ceq 'd1' -and $br.id -ceq 'd2' -and $hq.name -ceq '본사' -and
        (Test-ShareRefused (Add-WtShareDomain $data '본사' 'new.example') 'name') -and (Test-ShareRefused (Add-WtShareDomain $data '새 도메인' 'CORP.example') 'fqdn') -and
        (Test-ShareRefused (Add-WtShareDomain $data '' 'x.example') 'name') -and (Test-ShareRefused (Add-WtShareDomain $data '새 도메인' 'a b') 'fqdn') -and $data.Domains.Count -eq 2)
    $made = Confirm-Share (Save-WtShareFolder $data '' @{ path = '\\NAS-01\Sales_Share\'; name = 'Sales_Share'; storage = 'NAS-01'; domain = $hq.id; quota = '1.5 TB'; used = '412 GB'; owner = '박영희 yhpark@corp.example'
            groups = @(@{ name = 'SG_Sales_W'; right = 'w' }, @{ name = 'SG_Sales_R'; right = 'r' }, @{ name = ' '; right = 'r' }) } $null $at)
    $item = $made.Value
    Assert-WtTest '새 공유폴더: 경로 끝의 \를 떼고, 용량은 GB, 확인한 날과 최초 생성일은 오늘, 빈 그룹 줄은 버린다' ($item.path -ceq '\\NAS-01\Sales_Share' -and $item.quota -eq 1536 -and $item.used -eq 412 -and
        $item.checked -ceq '2026-12-21' -and $item.created -ceq '2026-12-21' -and $item.groups.Count -eq 2 -and $data.Groups.Count -eq 2 -and $item.id -match '^[0-9a-f]{12}$')
    $refused = @(
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; path = '\\nas-01\SALES_share' }) 'path'), (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; path = 'C:\Share' }) 'path'),
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; path = '\\NAS-01' }) 'path'), (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; path = '\\NAS-01\a|b' }) 'path'),
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ path = '\\NAS-01\B' }) 'name'), (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; quota = '많이' }) 'quota'),
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; used = '-1' }) 'used'), (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; domain = 'd9' }) 'domain'),
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = "A`nB" }) 'name'), (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; domain = 'd1'; groups = @(@{ name = 'G_W'; right = 'w' }, @{ name = 'g_w'; right = 'r' }) }) 'groups'),
        (Test-ShareRefused (Save-WtShareFolder $data '' @{ name = 'A'; created = '2026-12-22' } $null $at) 'created'))
    Assert-WtTest '틀린 입력은 어느 칸인지 알리고 아무것도 바꾸지 않는다' ($refused -notcontains $false -and $refused.Count -eq 11 -and $data.Items.Count -eq 1 -and $data.Groups.Count -eq 2) ($refused -join ',')
    $bare = (Confirm-Share (Save-WtShareFolder $data '' @{ name = 'Old_Share'; created = '2019' } $null $at)).Value
    Assert-WtTest '이름만 있어도 넣을 수 있고, 새 공유폴더의 실행 취소는 등록을 거둔다' ($bare.path -ceq '' -and $null -eq $bare.quota -and $bare.checked -ceq '' -and $bare.created -ceq '2019' -and
        (Undo-WtShareChange $data (Save-WtShareFolder $data '' @{ name = 'Temp' }).Undo).Success -and ($data.Folders.name -join ',') -ceq 'Sales_Share,Old_Share') ($data.Folders.name -join ',')
    Wait-WtTestWrites
    $saved = Read-WtJsonFile (Get-WtStorePath 'shares/folders')
    Assert-WtTest '파일: 공유폴더는 그룹 id만, 비밀번호 칸은 없고, 등록만으로는 이력 파일을 만들지 않는다' (
        ($saved.items[0].PSObject.Properties.Name -join ',') -ceq 'id,name,path,domain,storage,quota,used,checked,created,owner,memo,groups,added' -and
        ($saved.items[0].groups[0].PSObject.Properties.Name -join ',') -ceq 'id,right' -and -not (Test-WtStore 'shares-history/d1') -and
        [IO.File]::ReadAllText((Get-WtStorePath 'shares/folders')) -notmatch '(?i)password|비밀번호')
}

Invoke-ShareCase '정규화와 역인덱스' {
    $domain = New-ShareLedger $data
    $sales = Get-ShareByName $data 'Sales_Share'; $hr = Get-ShareByName $data 'HR_Share'
    Wait-WtTestWrites
    $saved = Read-WtJsonFile (Get-WtStorePath 'shares/folders')
    $userKeys = @($saved.users.PSObject.Properties.Name | Sort-Object) -join ','
    Assert-WtTest '사람은 계정마다 한 번, 계정은 소문자, 비활성만 off로 적고 그룹은 계정 키만 가진다' ($userKeys -ceq 'd1/cskim,d1/hnjung,d1/sgson,d1/yhpark' -and
        $saved.users.'d1/sgson'.off -eq $true -and $null -eq $saved.users.'d1/yhpark'.PSObject.Properties['off'] -and
        @($saved.groups.PSObject.Properties.Value | ForEach-Object { $_.members } | Where-Object { $_ -isnot [string] }).Count -eq 0) $userKeys
    $son = @(Get-WtShareUserFolders $data 'd1/sgson'); $park = @(Get-WtShareUserFolders $data 'd1/yhpark')
    Assert-WtTest '역인덱스: 두 권한에 모두 든 사람은 한 줄에 읽기/쓰기와 Both, 그룹 이름 둘' ($son.Count -eq 1 -and $son[0].Right -ceq 'w' -and $son[0].Both -and ($son[0].Groups -join ',') -ceq 'SG_Sales_W,SG_Sales_R')
    Assert-WtTest '역인덱스: 한쪽 권한만이면 Both가 아니고, 폴더마다 한 줄' ($park.Count -eq 2 -and ($park.Name -join ',') -ceq 'HR_Share,Sales_Share' -and -not $park[0].Both -and -not $park[1].Both)
    Assert-WtTest '사전: id, 경로, 그룹 이름(대소문자 구분 없음), 그룹의 공유폴더' ($data.FolderById[$sales.id].name -ceq 'Sales_Share' -and $data.FolderByPath['\\nas-01\sales_share'].id -ceq $sales.id -and
        $data.GroupByName['d1/sg_sales_w'].Group.name -ceq 'SG_Sales_W' -and $data.FoldersByGroup[$sales.groups[0].id][0].id -ceq $sales.id -and @($data.FoldersByUser['d1/nobody']).Count -eq 0)
    $members = @(Get-WtShareMembers $data $sales.id); $row = $members | Where-Object Account -CEQ 'sgson'
    Assert-WtTest '구성원 표: 한 사람 한 줄, 비활성과 중복 소속 표시' ($members.Count -eq 4 -and $row.Both -and $row.Right -ceq 'w' -and -not $row.Enabled -and ($members | Where-Object Account -CEQ 'cskim').Enabled)
    $readOnly = $sales.groups | Where-Object right -CEQ 'r'
    Assert-WtTest '구성원 표: 읽기 그룹만 골라 봐도 권한과 중복 표시는 폴더 전체 기준이다' ((@(Get-WtShareMembers $data $sales.id $readOnly.id | Where-Object Both).Account -join ',') -ceq 'sgson' -and
        (@(Get-WtShareGroups $data $sales.id).Right -join ',') -ceq 'w,r' -and (@(Get-WtShareGroups $data $sales.id).Count) -eq 2 -and @(Get-WtShareGroups $data $sales.id)[1].Count -eq 3)
    $empty = (Confirm-Share (Save-WtShareFolder $data '' @{ name = 'Empty_Share'; domain = 'd1'; groups = @(@{ name = 'SG_Empty_R'; right = 'r' }) })).Value
    Assert-WtTest '목록과 구성원 표는 넣은 순서가 아니라 이름 순서다' (($data.Folders.name -join ',') -ceq 'Empty_Share,HR_Share,Sales_Share' -and ($members.Account -join ',') -ceq 'cskim,hnjung,sgson,yhpark') "$($data.Folders.name -join ',') / $($members.Account -join ',')"
    $none = @(Get-WtShareMembers $data $empty.id).Count, @(Get-WtShareMembers $data $sales.id $hr.groups[0].id).Count, @(Get-WtShareMembers $data 'gone').Count
    Assert-WtTest '새로 적은 그룹에는 구성원이 없다' ($data.Groups[$empty.groups[0].id].members.Length -eq 0 -and @(Get-WtShareGroups $data $empty.id)[0].Count -eq 0)
    Assert-WtTest '구성원 표: 구성원이 없거나 그 공유폴더의 그룹이 아니면 빈 목록이다' (($none -join ',') -ceq '0,0,0') ($none -join ',')
    [void](Confirm-Share (Remove-WtShareFolder $data $empty.id))
    # 같은 권한의 그룹 둘, 그룹 셋에 든 사람
    [void](Confirm-Share (Save-WtShareFolder $data $hr.id @{ groups = @(@{ name = 'SG_Sales_W'; right = 'w' }, @{ name = 'SG_HR_W'; right = 'w' }, @{ name = 'SG_Sales_R'; right = 'r' }) }))
    $park = @(Get-WtShareUserFolders $data 'd1/yhpark')[0]; $son = @(Get-WtShareUserFolders $data 'd1/sgson')[0]
    Assert-WtTest '같은 권한의 그룹 둘에 든 사람은 Both가 아니고, 다른 권한이 섞이면 Both다' ($park.Name -ceq 'HR_Share' -and -not $park.Both -and $park.Right -ceq 'w' -and ($park.Groups -join ',') -ceq 'SG_Sales_W,SG_HR_W' -and
        $son.Both -and ($son.Groups -join ',') -ceq 'SG_Sales_W,SG_Sales_R') "$($park.Groups -join ',') / $($son.Groups -join ',')"
    $wrong = @(foreach ($folder in $data.Folders) {
            foreach ($row in (Get-WtShareMembers $data $folder.id)) {
                $entry = $data.FoldersByUser[$row.Key] | Where-Object Id -CEQ $folder.id
                if ($row.Right -cne $entry.Right -or $row.Both -ne $entry.Both -or ($row.Groups -join ',') -cne ($entry.Groups -join ',')) { "$($folder.name) $($row.Key)" }
            }
        })
    Assert-WtTest '구성원 표의 권한, 중복 표시, 그룹 이름은 역인덱스와 같다' (-not $wrong.Count) ($wrong -join ' / ')
    Assert-WtTest '어느 공유폴더에도 없는 그룹은 저장할 때 뺀다' ($null -eq $data.GroupByName['d1/SG_HR_R'] -and $data.Groups.Count -eq 3 -and $data.Users.Count -eq 4)
    [void](Confirm-Share (Remove-WtShareFolder $data $sales.id)); [void](Confirm-Share (Save-WtShareFolder $data $hr.id @{ groups = @(@{ name = 'SG_HR_W'; right = 'w' }) }))
    Assert-WtTest '어느 그룹에도 없는 사람은 저장할 때 뺀다' ((@($data.Users.Keys) -join ',') -ceq 'd1/yhpark') (@($data.Users.Keys) -join ',')
}

Invoke-ShareCase '다시 읽기와 밖에서 바뀐 파일' {
    [void](New-ShareLedger $data)
    Wait-WtTestWrites
    $revision = $data.Revision; $folders = $data.Folders
    [void](Open-WtShareData)
    Assert-WtTest '그대로면 다시 읽지 않는다' ($data.Revision -eq $revision -and [object]::ReferenceEquals($folders, $data.Folders))
    $before = Get-ShareShape $data
    [void](Open-WtShareData -Force)
    Assert-WtTest '파일에서 다시 읽어도 같은 대장이다' ((Get-ShareShape $data) -ceq $before -and @($data.Groups.Values)[0].members -is [string[]])
    $undo = (Confirm-Share (Save-WtShareFolder $data $data.Folders[0].id @{ memo = '첫째' })).Undo
    Wait-WtTestWrites
    $path = Get-WtStorePath 'shares/folders'
    [IO.File]::WriteAllText($path, [IO.File]::ReadAllText($path).Replace('SG_Sales_W', 'SG_Moved_W'))
    Assert-WtTest '밖에서 바뀐 파일은 다음에 열 때 읽고 사전도 다시 만든다' ($null -eq (Open-WtShareData).GroupByName['d1/SG_Sales_W'] -and $data.GroupByName['d1/SG_Moved_W'] -and @(Find-WtShare 'moved').Count -eq 1)
    Assert-WtTest '그 뒤에 바뀐 대장에는 실행 취소를 하지 않는다' (Test-ShareRefused (Undo-WtShareChange $data $undo) '')
    $was = $data.FolderById[$data.Folders[0].id]
    [IO.File]::WriteAllText($path, [IO.File]::ReadAllText($path).Replace('첫째', '밖에서'))
    Assert-WtTest '고치는 사이 밖에서 바뀐 공유폴더는 덮어쓰지 않는다' ((Test-ShareRefused (Save-WtShareFolder $data $was.id @{ memo = '둘째' } $was) '') -and $data.FolderById[$was.id].memo -ceq '밖에서')
    [IO.File]::WriteAllText($path, '{ 깨진 파일')
    $refused = Save-WtShareFolder $data '' @{ name = '새 폴더' }
    Assert-WtTest '깨진 파일은 이유를 남기고 덮어쓰지 않는다' ($data.Error -and (Test-ShareRefused $refused '') -and [IO.File]::ReadAllText($path) -ceq '{ 깨진 파일' -and @(Find-WtShare '').Count -eq 0) $refused.Reason
}

Invoke-ShareCase '이름과 경로, 그룹 이름 변경' {
    [void](New-ShareLedger $data)
    $id = (Get-ShareByName $data 'Sales_Share').id
    [void](Confirm-Share (Set-WtShareCreated $data $id '2019.3.14' $later))
    $groupId = $data.GroupByName['d1/SG_Sales_W'].Id
    $edit = Confirm-Share (Save-WtShareFolder $data $id @{ path = '\\NAS-01\Sales_Team'; name = 'Sales_Team'; owner = '고은별 ebko@corp.example' } $null $later)
    $history = @(Get-WtShareHistory $data $id)
    Assert-WtTest '이름과 경로를 바꿔도 같은 공유폴더다: 최초 생성일이 남고 이력에 앞뒤가 남는다' ($data.FolderById[$id].created -ceq '2019-03-14' -and $edit.Changes -eq 3 -and $history.Count -eq 2 -and
        $history[0].kind -ceq '이름 변경' -and $history[0].title -ceq '이름 Sales_Share → Sales_Team 외 2건' -and ($history[0].rows.op -join '') -ceq '~~+' -and
        $history[1].title -ceq '대장에 등록' -and $history[1].kind -ceq 'AD에서 가져옴' -and $history[1].at -ceq $at) ($history[0] | ConvertTo-Json -Depth 5 -Compress)
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ path = '\\NAS-02\Sales_Team' } $null $later))
    $lines = foreach ($link in $data.FolderById[$id].groups) { @{ id = $link.id; name = $data.Groups[$link.id].name.Replace('SG_Sales', 'SG_Team'); right = $link.right } }
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = $lines } $null $later))
    $history = @(Get-WtShareHistory $data $id)
    Assert-WtTest '경로만 바꾸면 경로 변경, 그룹 이름만 고치면 같은 그룹이라 구성원이 이어진다' ($history[1].kind -ceq '경로 변경' -and $data.GroupByName['d1/SG_Team_W'].Id -ceq $groupId -and
        $data.Groups[$groupId].members.Length -eq 2 -and $history[0].rows.Count -eq 2 -and $history[0].rows[0].before -ceq 'SG_Sales_W' -and $history[0].rows[0].after -ceq 'SG_Team_W' -and $history[0].rows[0].label -ceq '읽기/쓰기')
    $count = $history.Count; $revision = $data.Revision
    $same = Confirm-Share (Save-WtShareFolder $data $id @{ name = 'Sales_Team'; groups = $lines } $null $later)
    Assert-WtTest '바뀐 것이 없으면 이력도 저장도 없다' ($same.Changes -eq 0 -and $null -eq $same.Undo -and $data.Revision -eq $revision -and @(Get-WtShareHistory $data $id).Count -eq $count)
    # 공유폴더 둘이 같은 그룹을 쓸 때
    $hr = (Get-ShareByName $data 'HR_Share').id
    [void](Confirm-Share (Save-WtShareFolder $data $hr @{ groups = @(@{ name = 'SG_Team_W'; right = 'w' }) } $null $later))
    [void](Confirm-Share (Save-WtShareFolder $data $hr @{ groups = @(@{ id = $groupId; name = 'SG_People_W'; right = 'w' }) } $null $later))
    $split = $data.GroupByName['d1/SG_People_W']; $row = @(Get-WtShareHistory $data $hr)[0].rows
    Assert-WtTest '같이 쓰던 그룹의 이름을 한쪽만 고치면 구성원을 복사한 새 그룹으로 나눈다' ($split.Id -cne $groupId -and $data.Groups[$groupId].name -ceq 'SG_Team_W' -and
        ($split.Group.members -join ',') -ceq ($data.Groups[$groupId].members -join ',') -and @($row).Count -eq 1 -and $row[0].op -ceq '~' -and $row[0].before -ceq 'SG_Team_W' -and $row[0].after -ceq 'SG_People_W') ($row | ConvertTo-Json -Compress)
    $w = $data.FolderById[$id].groups
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = @(@{ id = $w[0].id; name = 'SG_Team_R'; right = 'w' }, @{ id = $w[1].id; name = 'SG_Team_W'; right = 'r' }) } $null $later))
    Assert-WtTest '두 줄의 이름을 맞바꾸면 그룹을 바꿔 이을 뿐 이름은 그대로다' ($data.Groups[$groupId].name -ceq 'SG_Team_W' -and ($data.FolderById[$id].groups | Where-Object id -CEQ $groupId).right -ceq 'r')
}

Invoke-ShareCase '권한 그룹의 이름을 이어서 바꾸기' {
    [void](New-ShareLedger $data)
    $id = (Get-ShareByName $data 'Sales_Share').id
    $w = $data.GroupByName['d1/SG_Sales_W']; $r = $data.GroupByName['d1/SG_Sales_R']
    $people = @{ $w.Id = $w.Group.members -join ','; $r.Id = $r.Group.members -join ',' }; $users = $data.Users.Count; $before = Get-ShareShape $data
    $shape = { @($data.FolderById[$id].groups | ForEach-Object { "$($data.Groups[$_.id].name)/$($_.right)/$(if ($people[$_.id]) { ($data.Groups[$_.id].members -join ',') -ceq $people[$_.id] })" }) -join ' ' }
    # 읽기 그룹이 읽기/쓰기 그룹의 이름을 받고, 읽기/쓰기 그룹은 다른 이름이 된다. 줄 순서는 상관없다
    $lines = @(@{ id = $r.Id; name = 'SG_Sales_W'; right = 'w' }, @{ id = $w.Id; name = 'SG_Sales_Old'; right = 'r' })
    foreach ($order in @(0, 1), @(1, 0)) {
        $edit = Confirm-Share (Save-WtShareFolder $data $id @{ groups = $lines[$order] } $null $later)
        $links = $data.FolderById[$id].groups; $rows = @(Get-WtShareHistory $data $id)[0].rows
        Assert-WtTest "한 그룹이 받은 이름을 가진 그룹도 함께 바꾸면 둘 다 이름만 바뀐다. 그룹, 권한, 구성원, 사람을 잃지 않는다($($order -join ', '))" ($links.Count -eq 2 -and $links[0].id -cne $links[1].id -and
            $data.Groups[$r.Id].name -ceq 'SG_Sales_W' -and $data.Groups[$w.Id].name -ceq 'SG_Sales_Old' -and ($links | Where-Object id -CEQ $r.Id).right -ceq 'w' -and ($links | Where-Object id -CEQ $w.Id).right -ceq 'r' -and
            ($data.Groups[$r.Id].members -join ',') -ceq $people[$r.Id] -and ($data.Groups[$w.Id].members -join ',') -ceq $people[$w.Id] -and $data.Users.Count -eq $users -and $data.Groups.Count -eq 4 -and
            -not @($rows | Where-Object who).Count) (& $shape)
        [void](Confirm-Share (Undo-WtShareChange $data $edit.Undo))
        Assert-WtTest '이어서 바꾼 것도 실행 취소 한 번으로 돌아온다' ((Get-ShareShape $data) -ceq $before)
    }
    # 셋이 이어지고, 새로 적은 줄이 비는 이름을 받는다
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = @(@{ id = $w.Id; name = 'SG_Sales_W'; right = 'w' }, @{ id = $r.Id; name = 'SG_Sales_R'; right = 'r' }, @{ name = 'SG_Third_R'; right = 'r' }) } $null $later))
    $third = $data.GroupByName['d1/SG_Third_R'].Id
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = @(@{ name = 'SG_Third_R'; right = 'r' }, @{ id = $w.Id; name = 'SG_Sales_R'; right = 'w' }, @{ id = $r.Id; name = 'SG_Next_R'; right = 'r' }, @{ id = $third; name = 'SG_Sales_W'; right = 'w' }) } $null $later))
    Assert-WtTest '셋이 이어져도 저마다 이름만 바뀌고, 새로 적은 줄은 빈 이름을 받아 새 그룹이 된다' ((& $shape) -ceq 'SG_Third_R/r/ SG_Sales_R/w/True SG_Next_R/r/True SG_Sales_W/w/' -and $data.Groups[$third].name -ceq 'SG_Sales_W' -and
        @($data.FolderById[$id].groups.id | Sort-Object -Unique).Count -eq 4 -and $data.FolderById[$id].groups[0].id -cnotin $w.Id, $r.Id, $third) (& $shape)
    # 줄 둘이 같은 그룹 id를 들고 와도 한 그룹에 둘을 잇지 않는다
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = @(@{ id = $w.Id; name = 'SG_One_W'; right = 'w' }, @{ id = $w.Id; name = 'SG_Two_R'; right = 'r' }) } $null $later))
    Assert-WtTest '같은 그룹 id를 두 번 적으면 뒤의 줄은 새 그룹이다' ((& $shape) -ceq 'SG_One_W/w/True SG_Two_R/r/' -and $data.FolderById[$id].groups[0].id -ceq $w.Id)
}

Invoke-ShareCase '도메인마다 하나인 이력' {
    [void](New-ShareLedger $data)
    [void](Confirm-Share (Add-WtShareDomain $data '지사' 'sub.example'))
    $sales = (Get-ShareByName $data 'Sales_Share').id; $hr = (Get-ShareByName $data 'HR_Share').id
    $lone = (Confirm-Share (Save-WtShareFolder $data '' @{ name = 'Lone_Share' } $null $at)).Value.id
    foreach ($id in $sales, $hr, $lone) { [void](Confirm-Share (Save-WtShareFolder $data $id @{ memo = '첫 비고' } $null $later)) }
    Wait-WtTestWrites
    $files = @(Get-ChildItem (Split-Path (Get-WtStorePath 'shares-history/d1')) -Filter *.json | ForEach-Object BaseName | Sort-Object) -join ','
    $saved = Read-WtJsonFile (Get-WtStorePath 'shares-history/d1')
    Assert-WtTest '이력은 도메인마다 파일 하나, 도메인이 없으면 none이다. 안에서는 공유폴더마다 나뉜다' ($files -ceq 'd1,none' -and ($saved.items.id -join ',') -ceq "$sales,$hr" -and $saved.items[0].entries.Count -eq 1 -and
        (($saved.items[0].PSObject.Properties.Name | Sort-Object) -join ',') -ceq 'entries,id' -and @(Get-WtShareHistory $data $lone).Count -eq 2) "$files $($saved | ConvertTo-Json -Depth 9 -Compress)"
    $other = [IO.File]::ReadAllText((Get-WtStorePath 'shares-history/d1'))
    $moved = Confirm-Share (Save-WtShareFolder $data $sales @{ domain = 'd2'; groups = @() } $null $later)
    $history = @(Get-WtShareHistory $data $sales)
    Assert-WtTest '도메인을 바꿔도 이력이 이어지고 새 도메인의 파일 하나만 쓴다' ($history.Count -eq 3 -and $history[0].rows[0].label -ceq '도메인' -and $history[0].rows[0].after -ceq '지사' -and $history[1].title -ceq '비고 첫 비고 추가' -and @($moved.Undo.Logs).Count -eq 1 -and
        $moved.Undo.Logs[0].Name -ceq 'shares-history/d2' -and @(Get-WtShareHistory $data $hr).Count -eq 2)
    Wait-WtTestWrites
    Assert-WtTest '앞 도메인의 이력 파일은 그대로다' ([IO.File]::ReadAllText((Get-WtStorePath 'shares-history/d1')) -ceq $other)
    [void](Confirm-Share (Undo-WtShareChange $data $moved.Undo))
    Assert-WtTest '도메인을 되돌리면 앞 도메인의 이력이 보인다' ($data.FolderById[$sales].domain -ceq 'd1' -and @(Get-WtShareHistory $data $sales).Count -eq 2)
    # 밖에서 이력만 바뀐 뒤의 실행 취소
    $edit = Confirm-Share (Save-WtShareFolder $data $hr @{ memo = '둘째' } $null $later); Wait-WtTestWrites
    $path = Get-WtStorePath 'shares-history/d1'
    [IO.File]::WriteAllText($path, [IO.File]::ReadAllText($path).Replace('첫 비고', '밖에서'))
    Assert-WtTest '이력 파일이 그 뒤에 바뀌었으면 되돌리지 않고 대장도 그대로다' ((Test-ShareRefused (Undo-WtShareChange $data $edit.Undo) '') -and $data.FolderById[$hr].memo -ceq '둘째' -and [IO.File]::ReadAllText($path).Contains('밖에서'))
}

Invoke-ShareCase '한꺼번에 바뀐 구성원의 이력' {
    $domain = New-ShareLedger $data
    $many = [string[]]@(foreach ($n in 1..250) { 'm{0:D3}' -f $n })
    $sync = { param($groups) $plan = Compare-WtShareAdText (New-AdText $groups) (New-WtShareAdSnapshot $data $domain.id); foreach ($group in $plan.Groups) { $group.Selected = $true }; Confirm-Share (Apply-WtShareAdSync $data $plan $later) }
    $id = (Get-ShareByName $data 'Sales_Share').id
    $applied = & $sync ([ordered]@{ SG_Sales_W = $many; SG_Sales_R = @('cskim') })
    $top = @(Get-WtShareHistory $data $id)[0]; $last = $top.rows[-1]
    Assert-WtTest '이력 한 건에는 구성원을 200명까지 적고, 나머지는 맨 끝의 한 줄로 센다. 제목과 바뀐 수는 모두 센다' ($top.rows.Count -eq 201 -and $last.label -ceq '외 54명' -and $last.who -and $last.op -ceq '' -and -not $last.before -and -not $last.after -and
        @($top.rows | Where-Object op -CEQ '+').Count -eq 200 -and $top.title -ceq '구성원 추가 250, 제거 4' -and $applied.Changes -eq 254) "$($top.rows.Count) $($last.label) $($top.title)"
    Wait-WtTestWrites
    $saved = @((Read-WtJsonFile (Get-WtStorePath 'shares-history/d1')).items | Where-Object id -CEQ $id)[0].entries[0]
    Assert-WtTest '파일에도 그대로 남는다' ($saved.rows.Count -eq 201 -and $saved.rows[200].label -ceq '외 54명' -and $saved.rows[0].sec -ceq '읽기/쓰기  SG_Sales_W')
    [void](& $sync ([ordered]@{ SG_Sales_W = $many[50..249]; SG_Sales_R = [string[]]@('cskim') + $many[0..149] }))
    $top = @(Get-WtShareHistory $data $id)[0]
    Assert-WtTest '그룹 둘을 합쳐 꼭 200명이면 모두 적고 나머지 줄은 없다' ($top.rows.Count -eq 200 -and -not @($top.rows | Where-Object op -CEQ '').Count -and $top.title -ceq '구성원 추가 150, 제거 50') "$($top.rows.Count) $($top.title)"
}

Invoke-ShareCase '실행 취소와 삭제' {
    [void](New-ShareLedger $data)
    $id = (Get-ShareByName $data 'Sales_Share').id
    $before = Get-ShareShape $data
    $first = Confirm-Share (Set-WtShareUsage $data $id '412' '500 GB' $later)
    Assert-WtTest '용량만 갱신: 확인한 날과 이력 한 건' ($data.FolderById[$id].checked -ceq '2026-12-23' -and @(Get-WtShareHistory $data $id)[0].title -ceq '할당량 500 GB 추가 외 1건' -and $first.Changes -eq 2)
    $second = Confirm-Share (Set-WtShareUsage $data $id '450' '500' $later)
    Assert-WtTest '앞의 실행 취소는 뒤의 변경을 지우므로 거절하고, 마지막 것만 되돌린다' ((Test-ShareRefused (Undo-WtShareChange $data $first.Undo) '') -and (Undo-WtShareChange $data $second.Undo).Success -and
        $data.FolderById[$id].used -eq 412 -and @(Get-WtShareHistory $data $id).Count -eq 2 -and (Test-ShareRefused (Undo-WtShareChange $data $second.Undo) ''))
    $gone = Confirm-Share (Remove-WtShareFolder $data $id)
    Wait-WtTestWrites
    Assert-WtTest '삭제: 대장에서 빠지고 변경 이력은 남는다. 값은 $null이다' ($null -eq $data.FolderById[$id] -and $data.Folders.Count -eq 1 -and (Open-WtStore 'shares-history/d1').Items[0].id -ceq $id -and $null -eq (Get-WtShareValues $id) -and
        $null -eq $data.GroupByName['d1/SG_Sales_W'] -and -not $data.Users.ContainsKey('d1/hnjung'))
    [void](Confirm-Share (Undo-WtShareChange $data $gone.Undo))
    Assert-WtTest '삭제를 되돌리면 구성원, 사람, 이력이 그대로 돌아온다' (@(Get-WtShareHistory $data $id).Count -eq 2 -and @(Get-WtShareMembers $data $id).Count -eq 4 -and $data.Users.ContainsKey('d1/hnjung'))
    # 저장 앞뒤가 정확히 같은지: 편집 하나를 하고 되돌린 파일
    Wait-WtTestWrites
    $snapshot = Get-ShareShape $data
    $edit = Confirm-Share (Save-WtShareFolder $data $id @{ name = '다른 이름'; groups = @(@{ name = 'SG_New_W'; right = 'w' }); memo = "한 줄`n두 줄" } $null $later)
    [void](Confirm-Share (Undo-WtShareChange $data $edit.Undo)); Wait-WtTestWrites
    [void](Open-WtShareData -Force)
    Assert-WtTest '편집을 되돌린 파일을 다시 읽어도 앞 모습과 같다' ((Get-ShareShape $data) -ceq $snapshot -and @(Get-WtShareHistory $data $id).Count -eq 2)
    $text = [IO.File]::ReadAllText((Get-WtStorePath 'shares-history/d1'))
    Assert-WtTest '이력 파일에는 되돌릴 앞 모습이나 구성원 목록이 없다' ($text -notmatch 'members|users|undo' -and $before)
}

Invoke-ShareCase '최초 생성일과 이력 200건' {
    [void](New-ShareLedger $data)
    $id = (Get-ShareByName $data 'HR_Share').id
    Assert-WtTest 'AD에서 온 공유폴더의 최초 생성일은 비어 있다' ($data.FolderById[$id].created -ceq '')
    $late = Set-WtShareCreated $data $id '2026-12-22' $later
    Assert-WtTest '대장에 등록한 날보다 늦은 날짜는 거절한다. 달이나 연도만 적은 것은 그 자리까지만 견준다' ((Test-ShareRefused $late 'created') -and $late.Reason -ceq '가장 오래된 변경 이력(2026-12-21)보다 늦을 수 없습니다.' -and
        (Set-WtShareCreated $data $id '2026-12' $later).Success -and (Set-WtShareCreated $data $id '2026-12-21' $later).Success -and (Test-ShareRefused (Set-WtShareCreated $data $id '2027' $later) 'created') -and
        (Test-ShareRefused (Set-WtShareCreated $data $id '어제' $later) 'created') -and (Set-WtShareCreated $data $id '2018-07' $later).Success)
    Assert-WtTest '최초 생성일은 이력을 늘리지 않는다' (@(Get-WtShareHistory $data $id).Count -eq 1 -and -not (Test-WtStore 'shares-history/d1'))
    $lines = @(foreach ($n in 1..200) { @{ at = $at; kind = '편집'; title = "지난 $n"; rows = @(@{ sec = '정보'; op = '~'; label = '이름'; before = "이름$n"; after = '뒤' }) } })
    [void](Save-WtStore (Open-WtStore 'shares-history/d1') @(@{ id = 'gone'; entries = @($lines[0]) }, $null, @{ id = $id; entries = $lines }))
    $edit = Confirm-Share (Save-WtShareFolder $data $id @{ memo = '새 비고' } $null $later)
    $history = @(Get-WtShareHistory $data $id)
    Assert-WtTest '이력은 최근 200건이고 대장에 등록은 늘 맨 끝에 남는다' ($history.Count -eq 201 -and $history[0].title -ceq '비고 새 비고 추가' -and $history[199].title -ceq '지난 2' -and $history[200].title -ceq '대장에 등록')
    [void](Confirm-Share (Undo-WtShareChange $data $edit.Undo))
    Assert-WtTest '실행 취소하면 밀려난 이력도 돌아온다' (@(Get-WtShareHistory $data $id).Count -eq 201 -and @(Get-WtShareHistory $data $id)[199].title -ceq '지난 1')
    Wait-WtTestWrites
    $kept = Read-WtJsonFile (Get-WtStorePath 'shares-history/d1')
    Assert-WtTest '같은 파일에 든 다른 공유폴더의 이력과 모르는 줄은 그대로 둔다' ($kept.items.Count -eq 3 -and $kept.items[0].id -ceq 'gone' -and $kept.items[0].entries[0].title -ceq '지난 1' -and $null -eq $kept.items[1] -and $kept.items[2].entries.Count -eq 200)
    [IO.File]::WriteAllText((Get-WtStorePath 'shares-history/d1'), '깨짐')
    Assert-WtTest '이력을 읽지 못하면 대장도 바꾸지 않는다' ((Test-ShareRefused (Save-WtShareFolder $data $id @{ memo = '또 고침' }) '') -and $data.FolderById[$id].memo -ceq '' -and (Get-WtShareValues $id)['공유폴더'] -ceq 'HR_Share')
}

Invoke-ShareCase '다른 탭에 주는 값' {
    [void](New-ShareLedger $data)
    $id = (Get-ShareByName $data 'Sales_Share').id
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ quota = '300'; used = '268'; owner = '고은별 ebko@corp.example' } $null $later))
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ name = 'Sales_Team'; path = '\\NAS-01\Sales_Team'; quota = '500' } $null $later))
    [void](Confirm-Share (Set-WtShareUsage $data $id '412' '1.5 TB' $later))
    $source = Get-WtValueSource | Where-Object Id -CEQ 'shares'
    $values = & $source.Values $id
    $want = [ordered]@{ '공유폴더' = 'Sales_Team'; '경로' = '\\NAS-01\Sales_Team'; '관리자' = '고은별 ebko@corp.example'; '읽기/쓰기 그룹' = 'SG_Sales_W'; '읽기 그룹' = 'SG_Sales_R'; '도메인' = '본사'; '스토리지' = 'NAS-01'
        '할당량' = '1.5 TB'; '사용량' = '412 GB'; '남은 용량' = '1.1 TB'; '이전 이름' = 'Sales_Share'; '이전 경로' = '\\NAS-01\Sales_Share'; '이전 할당량' = '500 GB' }
    $wrong = @(foreach ($name in $want.Keys) { if ($values[$name] -cne $want[$name]) { "$name=$($values[$name])" } })
    Assert-WtTest '값 공급자로 등록하고, 대장의 값과 마지막으로 바뀌기 전 값을 글로 준다' ($source.Parent -ceq 'workflows' -and $source.Item -ceq '공유폴더' -and $source.Names.Length -eq 13 -and $values.Count -eq 13 -and -not $wrong.Count -and
        -not @($source.Names | Where-Object { $_ -notin $want.Keys }).Count) ($wrong -join ' / ')
    $head = ConvertFrom-Json ([IO.File]::ReadAllLines((Join-Path $PSScriptRoot 'SharesData.psm1'))[0] -replace '^# @wt-value ')
    Assert-WtTest '파일 첫 줄의 선언이 실제 등록과 같다' ($head.id -ceq $source.Id -and $head.name -ceq $source.Name -and $head.item -ceq $source.Item -and ($head.names -join '|') -ceq ($source.Names -join '|'))
    Wait-WtTestWrites
    $prev = @((Read-WtJsonFile (Get-WtStorePath 'shares/folders')).items | Where-Object id -CEQ $id)[0].prev
    $path = Get-WtStorePath 'shares-history/d1'; $kept = [IO.File]::ReadAllBytes($path); [IO.File]::WriteAllText($path, '깨짐')
    $blind = & $source.Values $id
    Assert-WtTest '앞의 이름, 경로, 할당량은 공유폴더에 적어 두고 이력 파일을 읽지 않고 준다' (($prev.PSObject.Properties.Name -join ',') -ceq 'name,path,quota' -and $prev.quota -eq 500 -and $blind['이전 이름'] -ceq 'Sales_Share' -and $blind['이전 할당량'] -ceq '500 GB' -and
        -not @($want.Keys | Where-Object { $blind[$_] -cne $want[$_] }).Count)
    [IO.File]::WriteAllBytes($path, $kept)
    $edit = Confirm-Share (Save-WtShareFolder $data $id @{ name = 'Sales_Next' } $null $later)
    $next = & $source.Values $id; [void](Confirm-Share (Undo-WtShareChange $data $edit.Undo))
    Assert-WtTest '다시 바꾸면 바뀐 것만 새로 적고, 실행 취소하면 함께 돌아온다' ($next['이전 이름'] -ceq 'Sales_Team' -and $next['이전 경로'] -ceq '\\NAS-01\Sales_Share' -and (& $source.Values $id)['이전 이름'] -ceq 'Sales_Share' -and
        $null -eq (Get-ShareByName $data 'HR_Share').PSObject.Properties['prev'])
    $values['경로'] = '고침'
    Assert-WtTest '받은 값을 고쳐도 대장은 그대로다. 없는 항목은 $null' ((& $source.Values $id)['경로'] -ceq '\\NAS-01\Sales_Team' -and $null -eq (& $source.Values 'gone') -and $null -eq (& $source.Values ''))
    [void](Confirm-Share (Save-WtShareFolder $data $id @{ groups = @(@{ name = 'SG_Sales_W'; right = 'w' }, @{ name = 'SG_Extra_W'; right = 'w' }); quota = ''; used = '' } $null $later))
    $values = & $source.Values $id
    Assert-WtTest '같은 권한의 그룹이 둘이거나 없으면, 그리고 적지 않은 용량이면 빈 글이다' (-not $values['읽기/쓰기 그룹'] -and -not $values['읽기 그룹'] -and -not $values['할당량'] -and -not $values['남은 용량'] -and $values['읽기 그룹'] -is [string])
    $all = @(& $source.Find ''); $hit = @(Find-WtShare 'sales NAS-01')
    Assert-WtTest '찾기: 이름, 경로, 관리자, 그룹 이름을 대소문자 없이, 낱말은 모두 맞아야 한다' ($all.Count -eq 2 -and $hit.Count -eq 1 -and $hit[0].Key -ceq $id -and $hit[0].Title -ceq 'Sales_Team' -and $hit[0].Sub -ceq '\\NAS-01\Sales_Team' -and
        $hit[0].Group -ceq '본사' -and @(Find-WtShare '고은별').Count -eq 1 -and @(Find-WtShare 'sg_extra').Count -eq 1 -and @(Find-WtShare 'sales hr').Count -eq 0)
}

# ---- AD에서 가져오기 ---------------------------------------------------------------------------
Invoke-ShareCase '명령어' {
    $domain = New-ShareLedger $data
    $command = Get-WtShareAdCommand $data $domain.id
    $errors = $null; $ast = [Management.Automation.Language.Parser]::ParseInput($command, [ref]$null, [ref]$errors)
    $names = @($ast.FindAll({ $args[0] -is [Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Where-Object { $_ -like '*-AD*' } | Sort-Object -Unique)
    Assert-WtTest '명령어: 문법이 맞고 AD에는 Get- 명령만 쓴다' (-not $errors.Count -and ($names -join ',') -ceq 'Get-ADDomain,Get-ADGroup,Get-ADUser' -and $command.Contains("Where-Object SamAccountName -match '_[WR]$' |")) ($names -join ',')
    [void](Confirm-Share (Save-WtShareFolder $data (Get-ShareByName $data 'HR_Share').id @{ groups = @(@{ name = 'Old Share''s'; right = 'r' }, @{ name = "HR$([char]0x2019)team"; right = 'w' }) }))
    $odd = Get-WtShareAdCommand $data $domain.id
    [void][Management.Automation.Language.Parser]::ParseInput($odd, [ref]$null, [ref]$errors)
    Assert-WtTest '명령어: _W, _R로 끝나지 않는 그룹은 조건에 덧붙이고 따옴표를 겹쳐 적는다' (-not $errors.Count -and $odd.Contains("`$_.SamAccountName -in 'HR$([char]0x2019)$([char]0x2019)team', 'Old Share''s' }") -and
        (Get-WtShareAdCommand $data 'd9').Contains("Where-Object SamAccountName -match")) ($odd -split "`r`n")[5]
    # 가짜 AD로 실제로 돌려, 만든 파일을 그대로 읽는다. 그룹 안의 그룹, 서로를 담은 그룹, 컴퓨터 계정, 빈 그룹, 쉼표와 따옴표가 든 부서, 비활성
    $folder = Join-Path $test.Root 'ad'; [void][IO.Directory]::CreateDirectory($folder)
    $fake = @'
$ErrorActionPreference = 'Stop'
function Get-ADDomain { [pscustomobject]@{ DNSRoot = 'corp.example' } }
function Get-ADGroup($Filter, $Properties) {
    foreach ($g in @(@('SG_Sales_W', 'CN=yhpark', 'CN=team'), @('SG_Sales_R', 'CN=cskim', 'CN=pc01'), @('SG_Empty_R'), @('team', 'CN=sgson', 'CN=loop'), @('loop', 'CN=team', 'CN=hnjung'), @('Old Share''s', 'CN=cskim'), @('Other', 'CN=cskim'))) {
        [pscustomobject]@{ DistinguishedName = "CN=$($g[0])"; SamAccountName = $g[0]; Members = @($g | Select-Object -Skip 1) }
    }
}
function Get-ADUser($Filter, $Properties) {
    foreach ($u in 'yhpark', 'SGSon', 'cskim', 'hnjung', 'nobody') { [pscustomobject]@{ DistinguishedName = "CN=$u"; SamAccountName = $u; Name = "이름-$u"; Department = $(if ($u -eq 'cskim') { '영업, "특수"팀' }); Mail = "$u@corp.example"; Enabled = $u -ne 'SGSon' } }
}

'@
    $script = Join-Path $folder 'run.ps1'
    [IO.File]::WriteAllText($script, $fake + $odd.Replace('C:\temp', $folder), [Text.UTF8Encoding]::new($true))
    & (Get-Process -Id $PID).Path -NoProfile -File $script | Out-Null
    $result = Join-Path $folder 'ad-shares-corp.example.txt'
    $plan = Compare-WtShareAdFile $result (New-WtShareAdSnapshot $data $domain.id)
    $byName = @{}; foreach ($line in $plan.Groups) { $byName[$line.Name] = $line }
    Assert-WtTest '명령어를 가짜 AD로 돌린 파일을 읽는다: 그룹 안의 그룹까지 풀고, 사용자만, 빈 그룹도 나온다' (-not $plan.Error -and $plan.File.Name -ceq 'ad-shares-corp.example.txt' -and $plan.File.Modified -is [datetime] -and
        ($byName['SG_Sales_W'].Members -join ',') -ceq 'd1/yhpark,d1/sgson,d1/hnjung' -and ($byName['SG_Sales_R'].Members -join ',') -ceq 'd1/cskim' -and
        ($plan.NewFolders.Key -join ',') -ceq 'SG_Empty' -and $plan.NewFolders[0].Groups[0].Members.Length -eq 0 -and ($byName["Old Share's"].Members -join ',') -ceq 'd1/cskim' -and
        ($plan.Missing -join ',') -ceq "HR$([char]0x2019)team") "$($plan.Error) $($plan.Groups | ConvertTo-Json -Depth 4 -Compress)"
    $dept = $plan.People | Where-Object { $_.Account -ceq 'cskim' -and $_.Label -ceq '부서' }
    Assert-WtTest '부서의 쉼표와 따옴표는 그대로 읽고, 부서가 비면 빈 글이다' ($dept.After -ceq '영업, "특수"팀' -and $dept.Before -ceq '영업1팀' -and ($plan.People | Where-Object { $_.Account -ceq 'yhpark' -and $_.Label -ceq '부서' }).After -ceq '')
    # Members가 $null인 그룹: 맨 위 그룹과 안에 든 그룹. AD 서버의 PowerShell 5.1에서도 같은 명령어를 돌린다
    $null1 = $fake.Replace("@('SG_Empty_R'), ", "@('SG_Empty_R'), @('SG_Null_R'), @('SG_Null_W', 'CN=hollow', 'CN=yhpark'), @('hollow'), ").Replace(
        'Members = @($g | Select-Object -Skip 1) }', 'Members = $(if ($g[0] -notin ''SG_Null_R'', ''hollow'') { @($g | Select-Object -Skip 1) }) }')
    $shells = @((Get-Process -Id $PID).Path; Join-Path $env:SystemRoot 'System32/WindowsPowerShell/v1.0/powershell.exe') | Where-Object { [IO.File]::Exists($_) }
    $n = 0
    $made = @(foreach ($shell in $shells) {
            $place = Join-Path $test.Root "ad-null$n"; $n++; [void][IO.Directory]::CreateDirectory($place)
            # 실행 정책에 걸리지 않게 파일이 아니라 글로 넘긴다
            $said = & $shell -NoProfile -NonInteractive -Command ($null1 + $command.Replace('C:\temp', $place)) 2>&1
            $plan = try { Compare-WtShareAdFile (Join-Path $place 'ad-shares-corp.example.txt') (New-WtShareAdSnapshot $data $domain.id) } catch { @{ Error = "$said" } }
            $new = $plan.NewFolders | Where-Object Key -CEQ 'SG_Null'
            "$($plan.Error)$(($new.Groups | ForEach-Object { "$($_.Name)=$($_.Members -join '+')" }) -join ' ') $(($plan.Groups | Where-Object Name -CEQ 'SG_Sales_W').Members -join '+')"
        })
    Assert-WtTest "명령어: 구성원이 없어 Members가 비어 있는 그룹이 맨 위나 안에 있어도 멈추지 않는다(PowerShell $($made.Count)가지)" ($made.Count -ge 1 -and -not @($made | Where-Object { $_ -cne 'SG_Null_W=d1/yhpark SG_Null_R= d1/yhpark+d1/sgson+d1/hnjung' }).Count) ($made -join ' / ')
    Assert-WtTest '저장 자리는 도메인 주소로 정해진다' ((Get-WtShareAdResultPath 'corp.example') -ceq 'C:\temp\ad-shares-corp.example.txt' -and $command.Contains('"C:\temp\ad-shares-$d.txt"'))
}

Invoke-ShareCase '결과 읽기의 경우마다' {
    $domain = New-ShareLedger $data
    [void](Confirm-Share (Add-WtShareDomain $data '지사' 'sub.example'))
    $people = @{ SGSon = @{ enabled = 'False' } }
    $base = [ordered]@{ SG_Sales_W = 'yhpark', 'SGSon'; SG_Sales_R = 'sgson', 'cskim', 'hnjung'; SG_HR_W = @('yhpark'); SG_HR_R = @('cskim') }
    $read = { param($text, $id = $domain.id) Compare-WtShareAdText $text (New-WtShareAdSnapshot $data $id) }
    $good = New-AdText $base -People $people
    $plan = & $read $good
    Assert-WtTest '그대로인 결과: 바뀐 그룹이 없고 사람 정보도 그대로다' (-not $plan.Error -and $plan.Groups.Count -eq 0 -and $plan.Same.Count -eq 4 -and $plan.People.Count -eq 0 -and $plan.Users.Count -eq 0 -and $plan.NewFolders.Count -eq 0 -and
        $plan.Missing.Count -eq 0 -and $plan.Domain.Id -ceq $domain.id -and -not $plan.Domain.IsNew) ($plan | ConvertTo-Json -Depth 4 -Compress)
    $noise = & $read ("PS C:\> .\run.ps1`r`n경고: 앞에 섞인 `"줄`r`n`r`n" + $good)
    Assert-WtTest '앞에 섞인 줄은 건너뛰고, 줄바꿈이 LF여도, BOM이 있어도, 따옴표가 없어도 읽는다' (-not $noise.Error -and $noise.Same.Count -eq 4 -and (& $read $good.Replace("`r`n", "`n")).Same.Count -eq 4 -and
        (& $read ([char]0xFEFF + $good)).Same.Count -eq 4 -and (& $read $good.Replace('"', '')).Same.Count -eq 4) $noise.Error
    $other = & $read (New-AdText $base 'sub.example')
    Assert-WtTest '대장에 있는 다른 도메인의 결과는 이름을 알리고 받지 않는다' ($other.Error -ceq '지사 sub.example의 결과입니다. 본사에서 만든 파일을 고르세요.') $other.Error
    $new = & $read (New-AdText $base 'center.example')
    Assert-WtTest '대장에 없는 도메인은 새 도메인으로 알리고 이어서 보여 준다' (-not $new.Error -and $new.Domain.IsNew -and $new.Domain.Fqdn -ceq 'center.example' -and $new.Domain.Id -ceq 'd3' -and $new.NewFolders.Count -eq 2 -and
        (Test-ShareRefused (Apply-WtShareAdSync $data $new) ''))
    $cut = '결과가 중간에 잘렸습니다. 처음부터 끝까지 다시 가져오세요.'; $rows = $good.TrimEnd().Split("`r`n")
    $broken = [ordered]@{
        '끝줄 없음' = New-AdText $base -People $people -Bare; '끝줄만 있고 줄이 빠짐' = ($rows[0..3] + $rows[5..($rows.Count - 1)]) -join "`r`n"; '줄이 더 있음' = ($rows[0..3] + $rows[3..($rows.Count - 1)]) -join "`r`n"
        '끝줄 뒤에 줄이 더 있음' = $good + $rows[2]; '줄 가운데가 잘림' = $good.Replace($rows[2], $rows[2].Substring(0, 40)); '칸이 모자람' = $good.Replace($rows[2], $rows[2] -replace ',"True"$'); '칸이 남음' = $good.Replace($rows[2], $rows[2] + ',"x"')
        '머리줄만' = $rows[0]; '줄 수가 글자' = $good -replace '"#end",,"\d+"', '"#end",,"여럿"' }
    $wrong = @(foreach ($name in $broken.Keys) { $result = & $read $broken[$name]; if ($result.Error -cne $cut) { "$name → $($result.Error)" } })
    Assert-WtTest '끝줄이 없거나 줄 수, 칸 수가 다르면 잘린 결과로 보고 반영하지 않는다' (-not $wrong.Count) ($wrong -join ' / ')
    $wrong = @(foreach ($text in '', ' ', '아무 글', '"Domain","Group"', "`"Name`",`"Dept`"`r`n`"a`",`"b`"") { $result = & $read $text; if ($result.Error -cne '명령어 결과가 아닙니다. 위 명령어를 실행해 만든 파일을 고르세요.') { "[$text] $($result.Error)" } })
    Assert-WtTest '명령어 결과가 아닌 파일은 그렇다고 알린다' (-not $wrong.Count) ($wrong -join ' / ')
    Assert-WtTest '도메인 둘이 섞인 결과는 받지 않는다' ((& $read $good.Replace($rows[2], $rows[2].Replace('corp.example","SG', 'sub.example","SG'))).Error -like '여러 도메인의 결과가 섞여 있습니다.*')
    $few = & $read (New-AdText ([ordered]@{ sg_sales_w = 'yhpark', 'SGSon'; SG_HR_W = @(); SG_HR_R = 'cskim', 'cskim' }) -People $people)
    $wiped = $few.Groups[0]
    Assert-WtTest '결과에 없는 그룹은 이름만 알리고, 모두 빠지는 그룹은 꺼 둔다. 그룹 이름은 대소문자를 가리지 않고 겹친 줄은 한 사람이다' (($few.Missing -join ',') -ceq 'SG_Sales_R' -and $few.Groups.Count -eq 1 -and $wiped.Wiped -and
        -not $wiped.Selected -and $wiped.Before -eq 1 -and $wiped.After -eq 0 -and $few.Same.Count -eq 2) ($few | ConvertTo-Json -Depth 4 -Compress)
    $info = & $read (New-AdText $base -People @{ sgson = @{ enabled = '' }; cskim = @{ enabled = '0'; dept = '영업기획팀' }; hnjung = @{ enabled = 'FALSE' }; yhpark = @{ name = '박새이름'; mail = '' } })
    $facts = @($info.People | ForEach-Object { "$($_.Account) $($_.Label) $($_.Before)>$($_.After)" } | Sort-Object)
    Assert-WtTest '사람 정보만 따로 모은다. Enabled가 비면 활성, False와 0은 비활성이다' ($info.Groups.Count -eq 0 -and $info.PeopleCount -eq 4 -and $info.PeopleSelected -and
        ($facts -join '|') -ceq 'cskim 부서 영업1팀>영업기획팀|cskim 상태 활성>비활성|hnjung 상태 활성>비활성|sgson 상태 비활성>활성|yhpark 메일 yhpark@corp.example>|yhpark 이름 이름-yhpark>박새이름') ($facts -join '|')
    $wrap = & $read (New-AdText $base -People ($people + @{ cskim = @{ dept = "영업1팀`r`n강남" } }))
    Assert-WtTest '칸 안에 줄바꿈이 있어도 줄 수를 맞춰 읽고 한 줄로 바꾼다' (-not $wrap.Error -and $wrap.People.Count -eq 1 -and $wrap.People[0].After -ceq '영업1팀 강남' -and $wrap.Same.Count -eq 4) "$($wrap.Error) $($wrap.People.After)"
    # 파일: UTF-8이 아닌 파일, 다른 프로그램이 연 파일, 없는 파일
    $file = Join-Path $test.Root 'result.txt'; $snapshot = New-WtShareAdSnapshot $data $domain.id
    $same = foreach ($encoding in [Text.UTF8Encoding]::new($true), [Text.UTF8Encoding]::new($false), [Text.Encoding]::Unicode, [Text.Encoding]::GetEncoding(949)) {
        [IO.File]::WriteAllText($file, $good, $encoding); $result = Compare-WtShareAdFile $file $snapshot; "$($result.Same.Count)/$($result.People.Count)"
    }
    Assert-WtTest '파일: UTF-8, UTF-16, CP949로 저장한 결과를 모두 읽는다' (($same -join ',') -ceq '4/0,4/0,4/0,4/0') ($same -join ',')
    $open = [IO.File]::Open($file, 'Open', 'ReadWrite', 'ReadWrite')
    try { $result = Compare-WtShareAdFile $file $snapshot } finally { $open.Dispose() }
    $stamp = (Get-Item $file).LastWriteTimeUtc
    Assert-WtTest '파일: 다른 프로그램이 열어 두어도 읽고, 결과 파일은 바꾸지 않는다' ($result.Same.Count -eq 4 -and (Get-Item $file).LastWriteTimeUtc -eq $stamp)
    $global:shareDone = $null
    $job = Start-WtShareAdCompare (Join-Path $test.Root 'none.txt') $snapshot { param($w) $global:shareDone = $w }
    [void](Wait-WtWork $job -Milliseconds 20000)
    Assert-WtTest '파일: 없으면 화면 밖 작업이 이유와 함께 실패한다' ($global:shareDone.State -ceq 'failed' -and $global:shareDone.Error -and -not $global:shareDone.Result)
    $job = Start-WtShareAdCompare $file $snapshot { param($w) $global:shareDone = 'late' }
    Stop-WtWork $job
    Assert-WtTest '창을 닫으면 앞 작업의 결과는 오지 않는다' ($job.State -ceq 'stopped' -and $global:shareDone -isnot [string])
    Remove-Variable shareDone -Scope Global
}

Invoke-ShareCase '비교와 반영' {
    $domain = New-ShareLedger $data
    $sales = (Get-ShareByName $data 'Sales_Share').id; $hr = (Get-ShareByName $data 'HR_Share').id
    $people = @{ sgson = @{ enabled = 'False' }; cskim = @{ dept = '영업기획팀' } }
    # Sales_W: 새 사람 둘, Sales_R: 한 명 빠짐, HR_W: 모두 빠짐, HR_R: 그대로. 새 공유폴더 둘(하나는 읽기 그룹만). 끝이 다른 그룹 하나
    $text = New-AdText ([ordered]@{ SG_Sales_W = 'yhpark', 'sgson', 'gdhong', 'yhlee'; SG_Sales_R = 'sgson', 'cskim'; SG_HR_W = @(); SG_HR_R = @('cskim'); SG_Purchase_R = 'gdhong', 'srpark'; SG_Purchase_W = @('yhlee'); SG_Archive_R = @('dsbae'); Domain_Team = @('dsbae') }) -People $people
    $plan = Compare-WtShareAdText $text (New-WtShareAdSnapshot $data $domain.id $sales)
    $lines = @($plan.Groups | ForEach-Object { "$($_.FolderNames -join '+') $($_.Name) $($_.Before)>$($_.After) $(@($_.Lines | ForEach-Object { $_.Op + $_.Account }) -join ' ')" })
    Assert-WtTest '비교: 보던 공유폴더가 맨 위, 읽기/쓰기부터. 더하고 빠진 사람만 나온다' (($lines -join '|') -ceq 'Sales_Share SG_Sales_W 2>4 +gdhong +yhlee|Sales_Share SG_Sales_R 3>2 -hnjung|HR_Share SG_HR_W 1>0 -yhpark' -and
        $plan.Totals.Added -eq 2 -and $plan.Totals.Removed -eq 2 -and $plan.Totals.Changed -eq 1 -and $plan.Same.Count -eq 1 -and $plan.Groups[0].Lines[0].Name -ceq '이름-gdhong' -and $plan.Groups[0].Lines[0].Dept -ceq '영업1팀') ($lines -join '|')
    Assert-WtTest '비교: 대장에 없는 _W, _R 그룹은 공유폴더 하나로 묶어 꺼 두고, 끝이 다른 그룹은 넣지 않는다' (($plan.NewFolders.Key -join ',') -ceq 'SG_Archive,SG_Purchase' -and ($plan.NewFolders[1].Groups.Right -join ',') -ceq 'w,r' -and
        -not @($plan.NewFolders | Where-Object Selected).Count -and $plan.NewFolders[1].Groups[1].Members.Length -eq 2)
    $before = Get-ShareShape $data
    $plan.NewFolders[1].Selected = $true; $plan.NewFolders[1].Path = '\\nas-01\sales_share'
    $dup = Apply-WtShareAdSync $data $plan $later
    $plan.NewFolders[1].Path = '\\NAS-02\Purchase_Share'; $plan.NewFolders[0].Selected = $true; $plan.NewFolders[0].Path = '\\NAS-02\purchase_share\'
    $twice = Apply-WtShareAdSync $data $plan $later
    $plan.NewFolders[0].Path = '경로'
    $bad = Apply-WtShareAdSync $data $plan $later
    Assert-WtTest '반영: 틀린 경로는 어느 줄인지 알리고 아무것도 바꾸지 않는다' ((Test-ShareRefused $dup 'path/SG_Purchase') -and (Test-ShareRefused $twice 'path/SG_Purchase') -and $twice.Reason -ceq '같은 경로를 두 번 적었습니다.' -and
        (Test-ShareRefused $bad 'path/SG_Archive') -and (Get-ShareShape $data) -ceq $before) "$($dup.Field) $($twice.Field) $($bad.Field)"
    $plan.NewFolders[0].Path = ''; $plan.Groups[1].Selected = $false
    $applied = Confirm-Share (Apply-WtShareAdSync $data $plan $later)
    $purchase = Get-ShareByName $data 'Purchase_Share'; $archive = Get-ShareByName $data 'SG_Archive'
    Assert-WtTest '반영: 고른 것만 바뀐다. 끈 그룹과 모두 빠지는 그룹은 그대로, 그대로인 그룹은 가져온 시각만' ($applied.Value.Folders -eq 2 -and $applied.Value.Changes -eq 3 -and $data.GroupByName['d1/SG_Sales_W'].Group.members.Length -eq 4 -and
        $data.GroupByName['d1/SG_Sales_R'].Group.members.Length -eq 3 -and $data.GroupByName['d1/SG_Sales_R'].Group.synced -ceq $at -and $data.GroupByName['d1/SG_HR_W'].Group.members.Length -eq 1 -and
        $data.GroupByName['d1/SG_HR_R'].Group.synced -ceq $later -and $data.Users['d1/cskim'].dept -ceq '영업기획팀') "$($applied.Value.Folders)/$($applied.Value.Changes)"
    Assert-WtTest '반영: 새 공유폴더는 경로에서 이름과 스토리지를, 경로가 없으면 그룹 이름을 쓰고 최초 생성일은 비운다' ($purchase.storage -ceq 'NAS-02' -and $purchase.groups.Count -eq 2 -and $purchase.created -ceq '' -and $archive.path -ceq '' -and
        $archive.storage -ceq '' -and @(Get-WtShareHistory $data $purchase.id).Count -eq 1 -and @(Get-WtShareHistory $data $purchase.id)[0].kind -ceq 'AD에서 가져옴')
    $history = @(Get-WtShareHistory $data $sales)
    Assert-WtTest '이력: 구성원 줄에 부서와 계정이 남고, 부서 이동은 남지 않는다' ($history.Count -eq 2 -and $history[0].kind -ceq 'AD에서 가져옴' -and $history[0].title -ceq '구성원 추가 2' -and $history[0].rows[0].who -and
        $history[0].rows[0].sec -ceq '읽기/쓰기  SG_Sales_W' -and $history[0].rows[0].after -ceq '영업1팀 (gdhong)' -and ($history[0].rows | ConvertTo-Json) -notmatch '기획' -and @(Get-WtShareHistory $data $hr).Count -eq 1)
    Assert-WtTest '같은 결과를 두 번 반영하지 않는다' (Test-ShareRefused (Apply-WtShareAdSync $data $plan $later) '')
    [void](Confirm-Share (Undo-WtShareChange $data $applied.Undo))
    Assert-WtTest '실행 취소 한 번으로 등록, 구성원, 사람 정보, 이력이 함께 돌아간다' ((Get-ShareShape $data) -ceq $before -and @(Get-WtShareHistory $data $sales).Count -eq 1 -and $data.Users['d1/cskim'].dept -ceq '영업1팀')
    # 사람 정보를 끄면 아는 사람은 그대로, 처음 보는 사람은 넣는다
    $plan = Compare-WtShareAdText $text (New-WtShareAdSnapshot $data $domain.id); $plan.PeopleSelected = $false
    [void](Confirm-Share (Apply-WtShareAdSync $data $plan $later))
    Assert-WtTest '사람 정보를 끄면 아는 사람의 부서는 그대로고 처음 보는 사람은 들어온다. 등록하지 않은 공유폴더의 사람은 남기지 않는다' ($data.Users['d1/cskim'].dept -ceq '영업1팀' -and $data.Users['d1/gdhong'] -and -not $data.Users['d1/srpark'] -and -not $data.Users['d1/dsbae'])
    # 짝 그룹만 대장에 있을 때
    [void](Confirm-Share (Save-WtShareFolder $data $hr @{ groups = @(@{ id = $data.GroupByName['d1/SG_HR_W'].Id; name = 'SG_HR_W'; right = 'w' }) } $null $later))
    $plan = Compare-WtShareAdText $text (New-WtShareAdSnapshot $data $domain.id)
    $join = $plan.Groups | Where-Object Joins
    [void](Confirm-Share (Apply-WtShareAdSync $data $plan $later))
    Assert-WtTest '짝 그룹만 대장에 있으면 새 공유폴더가 아니라 그 공유폴더에 붙인다' ($join.Name -ceq 'SG_HR_R' -and $join.FolderNames[0] -ceq 'HR_Share' -and $join.Selected -and ($plan.NewFolders.Key -join ',') -ceq 'SG_Archive,SG_Purchase' -and
        (@(Get-WtShareGroups $data $hr).Name -join ',') -ceq 'SG_HR_W,SG_HR_R' -and @(Get-WtShareHistory $data $hr)[0].title -ceq '읽기 SG_HR_R 추가')
    # 바뀐 것이 없으면 시각만
    $plan = Compare-WtShareAdText (New-AdText ([ordered]@{ SG_HR_R = @('cskim') }) -People $people) (New-WtShareAdSnapshot $data $domain.id)
    $same = Confirm-Share (Apply-WtShareAdSync $data $plan '2026-12-24T10:00:00+09:00')
    Assert-WtTest '바뀐 것이 없으면 확인한 시각만 적고 되돌릴 것이 없다' ($same.Changes -eq 0 -and $null -eq $same.Undo -and $data.GroupByName['d1/SG_HR_R'].Group.synced -ceq '2026-12-24T10:00:00+09:00')
    # 새 도메인: 이름을 물어 넣은 뒤 같은 결과를 그대로 반영한다
    $plan = Compare-WtShareAdText (New-AdText ([ordered]@{ SG_Lab_W = @('yhpark') }) 'center.example') (New-WtShareAdSnapshot $data $domain.id)
    $added = Confirm-Share (Add-WtShareDomain $data '센터' $plan.Domain.Fqdn '센터 접속 서버'); $plan.NewFolders[0].Selected = $true
    [void](Confirm-Share (Apply-WtShareAdSync $data $plan $later))
    Assert-WtTest '새 도메인을 넣고 이어서 반영한다. 계정이 같아도 도메인이 다르면 다른 사람이다' ($added.Value.id -ceq $plan.Domain.Id -and (Get-ShareByName $data 'SG_Lab').domain -ceq $added.Value.id -and
        $data.Users["$($added.Value.id)/yhpark"].mail -ceq 'yhpark@center.example' -and $data.Users['d1/yhpark'].mail -ceq 'yhpark@corp.example' -and @(Get-WtShareUserFolders $data "$($added.Value.id)/yhpark").Count -eq 1)
    # 짝이 되는 공유폴더에 같은 권한의 그룹이 이미 있을 때
    [void](Confirm-Share (Save-WtShareFolder $data $hr @{ groups = @(@{ id = $data.GroupByName['d1/SG_HR_W'].Id; name = 'SG_HR_W'; right = 'w' }, @{ name = 'SG_Reader_R'; right = 'r' }) } $null $later))
    $plan = Compare-WtShareAdText $text (New-WtShareAdSnapshot $data $domain.id)
    $new = $plan.NewFolders | Where-Object Key -CEQ 'SG_HR'
    Assert-WtTest '짝 공유폴더에 같은 권한의 그룹이 이미 있으면 붙이지 않고 대장에 없는 공유폴더로 꺼 둔다' (-not @($plan.Groups | Where-Object Joins).Count -and $new -and -not $new.Selected -and ($new.Groups.Name -join ',') -ceq 'SG_HR_R')
    [void](Confirm-Share (Save-WtShareFolder $data $hr @{ groups = @(@{ id = $data.GroupByName['d1/SG_HR_W'].Id; name = 'SG_HR_W'; right = 'w' }, @{ name = 'SG_Lab_W'; right = 'w' }) } $null $later))
    $plan = Compare-WtShareAdText (New-AdText ([ordered]@{ SG_HR_R = @('cskim'); SG_HR_W = @('yhpark'); SG_Lab_R = @('cskim') }) -People $people) (New-WtShareAdSnapshot $data $domain.id)
    Assert-WtTest '한 공유폴더에 같은 권한의 짝이 둘 나오면 하나만 붙인다' ((@($plan.Groups | Where-Object Joins).Name -join ',') -ceq 'SG_HR_R' -and ($plan.NewFolders.Key -join ',') -ceq 'SG_Lab')
}

# ---- 크기와 속도 -------------------------------------------------------------------------------
# 사람 3,000명, 그룹 600개의 가짜 결과. 그룹마다 $Per명이고, $Shift를 주면 그룹마다 네 명이 다른 사람으로 바뀐다
function New-BigText([int]$Per, [int]$Shift = 0) {
    $info = foreach ($n in 0..2999) { $id = '{0:D5}' -f $n; "`"user$id`",`"사용자 $n`",`"영업$($n % 40)팀`",`"user$id@corp.example`",`"$($n % 50 -ne 0)`"" }
    $rows = foreach ($g in 0..599) {
        $head = '"corp.example","SG_Share{0:D3}_{1}",' -f ($g -shr 1), ('W', 'R')[$g -band 1]
        "$head,,,,"
        foreach ($i in 0..($Per - 1)) { $head + $info[($g * 37 + $i * 7 + $(if ($i -lt 4) { $Shift } else { 0 })) % 3000] }
    }
    ($csvHead, ($rows -join "`r`n"), "`"corp.example`",`"#end`",,`"$($rows.Count)`",,,") -join "`r`n"
}
Invoke-ShareCase '3,000명, 그룹 600개' {
    $domain = (Confirm-Share (Add-WtShareDomain $data '본사' 'corp.example')).Value
    $empty = Get-ShareShape $data
    $plan = Compare-WtShareAdText (New-BigText 60) (New-WtShareAdSnapshot $data $domain.id)
    foreach ($new in $plan.NewFolders) { $new.Selected = $true }
    $watch = [Diagnostics.Stopwatch]::StartNew()
    $applied = Confirm-Share (Apply-WtShareAdSync $data $plan $at)
    $applyMs = $watch.ElapsedMilliseconds
    Wait-WtTestWrites
    $kb = (Get-Item (Get-WtStorePath 'shares/folders')).Length / 1KB
    Assert-WtTest '공유폴더 300개, 그룹 600개, 3,000명을 한 번에 등록한다' ($applied.Value.Folders -eq 300 -and $data.Groups.Count -eq 600 -and $data.Users.Count -eq 3000 -and @(Get-ChildItem (Split-Path (Get-WtStorePath 'shares/folders')) -Filter '*.json').Count -eq 2)
    Assert-WtTest ('파일 크기: 그룹마다 60명일 때 {0:n0} KB' -f $kb) ($kb -lt 1000) $kb
    [void](Confirm-Share (Undo-WtShareChange $data $applied.Undo)); Wait-WtTestWrites
    Assert-WtTest '한꺼번에 등록한 것을 실행 취소 한 번으로 거둔다' ((Get-ShareShape $data) -ceq $empty -and $data.Folders.Count -eq 0 -and $data.Users.Count -eq 0)
    [void](Confirm-Share (Apply-WtShareAdSync $data (& { $plan.Revision = $data.Revision; $plan }) $at)); Wait-WtTestWrites

    $best = { param([scriptblock]$Run) $ms = foreach ($n in 1..3) { $watch.Restart(); [void](& $Run); $watch.Elapsed.TotalMilliseconds }; ($ms | Measure-Object -Minimum).Minimum }
    $indexMs = & $best { Rebuild-WtShareIndex $data }
    $openMs = & $best { Open-WtShareData -Force }
    $keys = [string[]]@($data.Users.Keys)
    $lookupMs = & $best { foreach ($n in 0..999) { $data.FoldersByUser[$keys[$n]] } }
    $memberMs = & $best { Get-WtShareMembers $data $data.Folders[0].id }
    $valueMs = & $best { Get-WtShareValues $data.Folders[0].id }
    Write-Host ('     등록 {0:n0} ms, 처음 읽기 {1:n0} ms, 역인덱스(소속 36,000건) {2:n0} ms, 사람으로 찾기 1,000번 {3:n1} ms, 구성원 표 {4:n1} ms, 값 읽기 {5:n1} ms' -f $applyMs, $openMs, $indexMs, $lookupMs, $memberMs, $valueMs)
    Assert-WtTest '역인덱스는 0.5초 안에 만들고, 한 사람을 찾는 데 0.1 ms가 들지 않는다' ($indexMs -lt 500 -and $lookupMs / 1000 -lt 0.1) "$indexMs / $lookupMs"
    $total = 0; foreach ($key in $keys) { $total += @($data.FoldersByUser[$key]).Count }
    $sum = 0; foreach ($folder in $data.Folders) { $sum += @(Get-WtShareMembers $data $folder.id).Count }
    Assert-WtTest '역인덱스와 구성원 표의 소속 수가 같다' ($total -eq $sum -and $total -gt 30000) "$total / $sum"

    # 그룹 600개가 모두 바뀐 결과. 두 번째에는 앞의 이력에 이어 적는다
    foreach ($round in 1, 2) {
        $plan = Compare-WtShareAdText (New-BigText 60 (1500 * ($round % 2))) (New-WtShareAdSnapshot $data $domain.id)
        $watch.Restart(); $applied = Confirm-Share (Apply-WtShareAdSync $data $plan $later); $applyMs = $watch.ElapsedMilliseconds
        $watch.Restart(); Wait-WtTestWrites; $saveMs = $watch.ElapsedMilliseconds
        Write-Host ('     그룹 {0}개, 공유폴더 {1}개, 바뀐 줄 {2:n0}개: 반영 {3:n0} ms, 뒤에서 저장 {4:n0} ms' -f $plan.Groups.Count, $data.Folders.Count, $applied.Changes, $applyMs, $saveMs)
        Assert-WtTest "공유폴더 300개의 구성원이 한꺼번에 바뀌어도 이력은 파일 하나에 한 번 쓴다($round)" ($plan.Groups.Count -eq 600 -and $applied.Changes -eq 4800 -and @($applied.Undo.Logs).Count -eq 1 -and $applyMs -lt 3000 -and $saveMs -lt 4000 -and
            @(Get-ChildItem (Split-Path (Get-WtStorePath 'shares-history/d1')) -Filter '*.json').Count -eq 1 -and @(Get-WtShareHistory $data $data.Folders[299].id).Count -eq $round + 1) "$applyMs / $saveMs"
    }
    $logMs = & $best { Get-WtShareHistory $data $data.Folders[0].id }
    [void](Confirm-Share (Undo-WtShareChange $data $applied.Undo)); Wait-WtTestWrites
    Assert-WtTest ('한꺼번에 바뀐 것도 실행 취소 한 번으로 이력까지 돌아온다(이력 보기 {0:n1} ms)' -f $logMs) (@($data.Folders | Where-Object { @(Get-WtShareHistory $data $_.id).Count -ne 2 }).Count -eq 0)
    # 전 직원이 두 권한에 모두 든 공유폴더
    $all = [string[]]@(foreach ($n in 0..2999) { 'user{0:D5}' -f $n })
    $plan = Compare-WtShareAdText (New-AdText ([ordered]@{ SG_All_W = $all; SG_All_R = $all })) (New-WtShareAdSnapshot $data $domain.id); $plan.NewFolders[0].Selected = $true; $plan.PeopleSelected = $false
    [void](Confirm-Share (Apply-WtShareAdSync $data $plan $later))
    $id = (Get-ShareByName $data 'SG_All').id; $memberMs = & $best { Get-WtShareMembers $data $id }; $members = @(Get-WtShareMembers $data $id)
    Write-Host ('     구성원 3,000명인 공유폴더의 구성원 표 {0:n0} ms' -f $memberMs)
    Assert-WtTest '3,000명이 두 권한에 모두 들어도 한 사람 한 줄이고 1초가 들지 않는다' ($members.Count -eq 3000 -and -not @($members | Where-Object { -not $_.Both -or $_.Right -cne 'w' }).Count -and $memberMs -lt 1000) $memberMs
    [void](Confirm-Share (Remove-WtShareFolder $data $id))

    foreach ($case in @(@{ Name = '2 MB(2만 줄)'; Per = 33; Limit = 1000 }, @{ Name = '6 MB(7만 줄)'; Per = 116; Limit = 3000 })) {
        # 대장과 결과의 인원은 같고 4천 줄 남짓이 바뀐다
        $plan = Compare-WtShareAdText (New-BigText $case.Per) (New-WtShareAdSnapshot $data $domain.id)
        [void](Confirm-Share (Apply-WtShareAdSync $data $plan $at))
        $file = Join-Path $test.Root 'big.txt'
        [IO.File]::WriteAllText($file, (New-BigText $case.Per 1500), [Text.UTF8Encoding]::new($true))
        $ms = foreach ($n in 1..3) {
            $watch.Restart()
            $job = Start-WtShareAdCompare $file (New-WtShareAdSnapshot $data $domain.id)
            [void](Wait-WtWork $job -Milliseconds 60000)
            $watch.ElapsedMilliseconds
        }
        $result = $job.Result
        $changes = $result.Totals.Added + $result.Totals.Removed
        Write-Host ('     {0} 파일 {1:n1} MB, {2:n0}줄, 바뀐 줄 {3:n0}개: 읽기와 비교 {4} ms' -f $case.Name, ((Get-Item $file).Length / 1MB), (600 * ($case.Per + 1) + 2), $changes, ($ms -join ', '))
        Assert-WtTest "$($case.Name)를 $($case.Limit / 1000)초 안에 읽고 비교한다" (-not $job.Error -and -not $result.Error -and $changes -gt 4000 -and ($ms | Measure-Object -Minimum).Minimum -le $case.Limit) "$($ms -join ', ') $($job.Error) $($result.Error)"
    }
}
Write-Host '공유폴더 검사 통과'
