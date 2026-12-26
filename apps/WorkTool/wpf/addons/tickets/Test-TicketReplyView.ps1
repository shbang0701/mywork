<#
.SYNOPSIS
    넓힌 응답 폼 화면을 임시 데이터로 검사한다: 작업, 수신, 참조, 제목, 첨부의 복사와 체크, 빠뜨림 알림, 첨부 파일 확인, 대장에서 고르기와 바꾸기, 업무 탭의 공유폴더 대장, 탭을 껐을 때.

.DESCRIPTION
    tests\Test-Core.ps1이 찾아서 돌린다. 혼자 돌려도 된다. 실제 데이터 폴더(문서\WorkTool)는 쓰지 않는다. 이름, 경로, 계정은 모두 가짜다.
    화면은 숨김 호스트에 배치하고 펼침 면은 열린 것으로만 친다. 클립보드는 바꿔 끼운 함수로 받아 실제 클립보드를 건드리지 않는다.
    앞 판의 폼과 폼 관리, 원문 편집은 Test-TicketsView.ps1, 자료와 변환은 Test-TicketReply.ps1이 본다.

.EXAMPLE
    pwsh -NoProfile -STA -File apps/WorkTool/wpf/addons/tickets/Test-TicketReplyView.ps1
#>
#Requires -Version 7.6
[CmdletBinding()]
param()

$ErrorActionPreference='Stop'
. (Join-Path $PSScriptRoot '../../tests/TestKit.ps1')
Import-WtTestCore
foreach ($file in Get-ChildItem $PSScriptRoot -Filter '*.psm1' | Sort-Object Name) { Import-Module $file.FullName -Force -DisableNameChecking }
if (!(Test-WtTestWpf)) { Write-Host 'SKIP 응답 폼 화면 (Windows STA에서만)'; return }
$test=New-WtTestData 'reply-view'
$hosts=[Collections.Generic.List[object]]::new()
$module=Get-Module TicketReply; $tickets=Get-Module Tickets

function Sync-ReplyView([int]$Width=1224,[int]$Height=736) {
    foreach ($pass in 1,2) {
        $view.Measure([Windows.Size]::new($Width,$Height)); $view.Arrange([Windows.Rect]::new(0,0,$Width,$Height)); $view.UpdateLayout()
        [Windows.Threading.Dispatcher]::CurrentDispatcher.Invoke([Action]{},'ApplicationIdle')
    }
}
function Update-ReplyOutput { & $module { Complete-WtTicketReplyOutput }; Sync-ReplyView }   # 손이 멈춘 뒤의 그리기를 바로 부른다
function Invoke-ReplyClick($Control) { $Control.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent,$Control)) }
function Assert-ReplyHit($Control,[string]$Label) { $hit=Test-WtTestInputPath $view $Control $Control; Assert-WtTest "숨김 좌표: $Label" $hit.Ok $hit.Path }
function Send-ReplyKey($Control,[string]$Key) {
    $event=[Windows.Input.KeyEventArgs]::new([Windows.Input.Keyboard]::PrimaryDevice,$hosts[0],0,[Windows.Input.Key]$Key); $event.RoutedEvent=[Windows.Input.Keyboard]::PreviewKeyDownEvent
    $Control.RaiseEvent($event); $event.Handled
}
function Get-ReplyPage { & $module { $script:reply } }
function Get-ReplySlot([string]$Key) { foreach ($name in $r.Slots.Keys) { if ($name -clike "*:$Key") { return $r.Slots[$name] } } }
function Get-ReplyText([string]$Key) { -join @(foreach ($run in (Get-ReplySlot $Key).Text.Inlines) { $run -is [Windows.Documents.LineBreak] ? "`n" : $run.Text }) }
function Test-ReplyCheck([string]$Key) { (Get-ReplySlot $Key).Glyph.Text -ceq [string][char]0xE73E }
function Test-ReplyStyle($Element,[string]$Key) { [object]::ReferenceEquals($Element.Style,$view.FindResource($Key)) }
function Get-ReplyMail { $doc=$r.Paper.Document; [Windows.Documents.TextRange]::new($doc.ContentStart,$doc.ContentEnd).Text }
function Get-ReplyRuns($Blocks) {
    foreach ($block in $Blocks) {
        if ($block -is [Windows.Documents.Paragraph]) { $block.Inlines }
        elseif ($block -is [Windows.Documents.List]) { foreach ($item in $block.ListItems) { Get-ReplyRuns $item.Blocks } }
        elseif ($block -is [Windows.Documents.Table]) { foreach ($row in $block.RowGroups[0].Rows) { foreach ($cell in $row.Cells) { Get-ReplyRuns $cell.Blocks } } }
    }
}
function Wait-ReplyFiles { $until=[datetime]::Now.AddSeconds(10); while ('checking' -in $r.Files.Values -and [datetime]::Now -lt $until) { Update-WtWork; Start-Sleep -Milliseconds 5 }; Sync-ReplyView }

$form=@'
작업: ADUC 읽기/쓰기
{읽기/쓰기 대상?}
작업: ADUC 읽기
{읽기 대상?}
작업: PowerShell
Add-ADGroupMember '{읽기/쓰기 그룹}' -Members {읽기/쓰기 대상.계정?}
---
수신: {요청자}; {읽기/쓰기 대상?}
참조: {결재선}; {관리자}
제목: [처리 완료] {공유폴더} 접근 권한 안내
첨부: MANUAL

안녕하세요, {요청자}님.

| 경로 | **{경로}** |
| 읽기 | {읽기 대상?} |

1. **다시 로그인해야 적용됩니다.**
2. !!열리지 않으면 매뉴얼을 확인해 주세요.!!
'@ -replace '\r',''
$fake=$form.Replace('{공유폴더}','{창고}').Replace('{경로}','{위치}').Replace('{관리자}','{책임자}').Replace('{읽기/쓰기 그룹}','{쓰기 모임}')   # 가짜 대장의 이름은 진짜와 겹치지 않게 짓는다
$given=@{ a=@{'창고'='Sales_Share';'위치'='\\NAS-01\Sales_Share';'책임자'='박영희 yhpark@corp.example';'쓰기 모임'='SG_Sales_W'}; b=@{'창고'='HR_Share';'위치'='\\NAS-01\HR_Share';'책임자'='';'쓰기 모임'='SG_HR_W'} }

try {
    # ---- 가짜 탭의 값 공급자. 티켓은 이름과 함수만 안다
    Register-WtAddon -Id probe -Title '시험' -Icon 0xE8A5 -Group '작업' -Order 90 -NewView { [Windows.Controls.Grid]::new() }
    Register-WtValueSource -Parent probe -Id ledger -Name '시험 대장' -Item '창고' -Names '창고','위치','책임자','쓰기 모임' `
        -Find { param($Text) foreach ($pair in @('a','Sales_Share','본사'),@('b','HR_Share','본사'),@('c','Plant_Share','지사')) { if (!$Text -or $pair[1] -like "*$Text*") { @{Key=$pair[0];Title=$pair[1];Sub="\\NAS-01\$($pair[1])";Group=$pair[2]} } } } `
        -Values { param($Key) $given[$Key] }
    $manual=Join-Path $test.Root '접속 매뉴얼.pdf'; [IO.File]::WriteAllText($manual,'x')
    $spy=@{}
    & $module { param($s) $script:probe=$s; $script:setClipboardData={ param($Data) $script:probe.Data=$Data }; $script:setClipboardText={ param($Text) $script:probe.Text=$Text }
        function script:Open-WtPath($Path,[switch]$Reveal,[string]$NotFound) { $script:probe.Path=$Path; $script:probe.Reveal=[bool]$Reveal } } $spy
    $view=New-WtTestView tickets
    $parameters=[Windows.Interop.HwndSourceParameters]::new('응답 폼 화면 검사'); $parameters.WindowStyle=0; $parameters.Width=1224; $parameters.Height=736
    $source=[Windows.Interop.HwndSource]::new($parameters); $hosts.Add($source); $source.RootVisual=$view; Sync-ReplyView
    $addon=Get-WtAddon tickets; & $addon.Refresh $view; Sync-ReplyView
    $data=& $tickets { $script:data }; $ui=& $tickets { $script:ui }
    $first=(Set-WtTicketReply $data add -Name '접근 권한 안내' -Body $fake.Replace('MANUAL',$manual)).Value.id
    $real=(Set-WtTicketReply $data add -Name '공유폴더 안내' -Body $form.Replace('MANUAL',$manual)).Value.id
    $plain=(Set-WtTicketReply $data add -Name '일반 안내' -Body "제목: 안내`n`n{요청자}님, {내용}").Value.id
    $lost=(Set-WtTicketReply $data add -Name '없는 첨부' -Body "제목: 안내`n첨부: $(Join-Path $test.Root '없는 파일.pdf')`n`n본문입니다.").Value.id
    $id=(New-WtTicket $data @{title='권한 요청'; requester='홍길동 gdhong@corp.example'}).Value.id
    Open-WtTicketPage $id; Open-WtTicketReplyPage $data $id $first; Sync-ReplyView; $r=Get-ReplyPage

    # ---- 고르기 전
    Assert-WtTest '왼쪽: 직접 쓸 값과 대장의 표를 나눈다. 폼에 쓰인 이름만' ((@($r.Cells.Keys) -join ',') -ceq '읽기/쓰기 대상,읽기 대상,요청자,결재선,창고,위치,책임자,쓰기 모임' -and $r.Sheet.Children.Count -eq 4 -and $r.Picks.Count -eq 1) (@($r.Cells.Keys) -join ',')
    $pick=$r.Picks.ledger
    Assert-WtTest '고르기 전: 고르는 칸 하나에만 색을 켜고 칸마다 재촉하지 않는다' ($pick.Button.Content.Text -ceq '창고 고르기' -and (Test-ReplyStyle $pick.Button 'Reply.Pick.Gap') -and (Test-ReplyStyle $r.Cells['위치'].Box 'Reply.Value') -and !$r.Cells['위치'].Box.IsReadOnly -and !$pick.Note.Text)
    Assert-WtTest '비워도 되는 값은 빈칸으로 치지 않는다' ((Test-ReplyStyle $r.Cells['읽기 대상'].Box 'Reply.Value') -and $r.Cells['읽기 대상'].Hint.Text -ceq '없으면 비움' -and (Test-ReplyStyle $r.Cells['결재선'].Box 'Reply.Gap'))
    $r.Cells['읽기/쓰기 대상'].Box.Text="이영희 yhlee@corp.example`n홍길동 gdhong@corp.example"; Update-ReplyOutput
    Assert-WtTest '오른쪽: 일하는 순서대로 작업, 수신, 참조, 제목, 첨부. 값이 빈 작업은 빠진다' ((@($r.Rows.Children | ForEach-Object { $_ -is [Windows.Controls.Border] ? ($_.Child.Children[0].Child.Text) : (Get-WtTestTexts $_)[0] }) -join ',') -ceq '작업,ADUC 읽기/쓰기,PowerShell,메일,수신,참조,제목,첨부') (@($r.Slots.Keys) -join ',')
    Assert-WtTest '작업에는 메일과 계정, 빈 값은 그 자리에 이름' ((Get-ReplyText work0) -ceq 'yhlee@corp.example; gdhong@corp.example' -and (Get-ReplyText work2) -ceq "Add-ADGroupMember ' 쓰기 모임 ' -Members yhlee, gdhong") (Get-ReplyText work2)
    Assert-WtTest '수신: 겹친 사람은 한 번만, 뺀 수와 이름' ((Get-ReplyText '수신') -ceq 'gdhong@corp.example; yhlee@corp.example' -and (Get-ReplySlot '수신').Note.Text -ceq '2명, 중복 1 제외' -and (Get-ReplySlot '수신').Note.ToolTip -like '*홍길동')
    foreach ($key in 'work0','수신','참조','제목','첨부') { Assert-ReplyHit (Get-ReplySlot $key).Copy "$key 복사" }
    Assert-ReplyHit (Get-ReplySlot '첨부').Reveal '폴더에서 보기'; Assert-ReplyHit $pick.Button '대장 고르기'; Assert-ReplyHit $r.Clear '값 비우기'

    # ---- 복사와 막기
    Invoke-ReplyClick (Get-ReplySlot work0).Copy
    Assert-WtTest '빈칸이 있어도 그 값을 쓰지 않는 줄은 복사된다. 체크로 남는다' ($spy.Text -ceq 'yhlee@corp.example; gdhong@corp.example' -and (Test-ReplyCheck work0) -and !(Test-ReplyCheck '수신'))
    $spy.Text=''; Invoke-ReplyClick (Get-ReplySlot work2).Copy
    Assert-WtTest '대장의 값이 비었으면 복사하지 않고 고르는 칸으로 데려간다' (!$spy.Text -and $r.GapText.Text -ceq '창고를 고르지 않아 복사하지 않았습니다. 아래에서 고르거나 값을 직접 쓰세요.' -and $pick.Button.IsFocused) $r.GapText.Text
    Invoke-ReplyClick (Get-ReplySlot '참조').Copy
    Assert-WtTest '참조의 첫 빈칸은 결재선' ($r.GapText.Text -ceq '「결재선」 값이 비어 있어 복사하지 않았습니다.' -and $r.Cells['결재선'].Box.IsFocused)

    # ---- 대장에서 고르기
    $r.Cells['위치'].Box.Text='\\직접\쓴 경로'
    Invoke-ReplyClick $pick.Button
    Assert-WtTest '고르는 목록: 찾기 칸과 묶음 이름, 고르기 전에는 선택 안 함이 없다' ($r.PickFly.IsOpen -and (@($r.PickList.Items | ForEach-Object { $_.Head ? "[$($_.Title)]" : $_.Title }) -join ',') -ceq '[본사],Sales_Share,HR_Share,[지사],Plant_Share' -and $r.PickDrop.Visibility -eq 'Collapsed' -and !(& $addon.PageKey Escape None))
    $r.PickBox.Text='hr'
    Assert-WtTest '치면 바로 좁혀지고 첫 줄이 골라진다' ($r.PickList.SelectedItem.Key -ceq 'b' -and $r.PickList.Items.Count -eq 2)
    $r.PickBox.Text='없는 것'
    Assert-WtTest '찾은 것이 없으면 한 줄' ($r.PickNone.Text -ceq '찾은 창고가 없습니다.' -and $r.PickList.Visibility -eq 'Collapsed' -and (Send-ReplyKey $r.PickBox Return) -and $r.PickFly.IsOpen)
    $r.PickBox.Text=''; [void](Send-ReplyKey $r.PickBox Down); $down=$r.PickList.SelectedItem.Key; [void](Send-ReplyKey $r.PickBox Down); $skip=$r.PickList.SelectedItem.Key; [void](Send-ReplyKey $r.PickBox Up); [void](Send-ReplyKey $r.PickBox Up)
    Assert-WtTest '↑ ↓로 옮기고 묶음 이름은 건너뛴다' ($down -ceq 'b' -and $skip -ceq 'c' -and $r.PickList.SelectedItem.Key -ceq 'a')
    [void](Send-ReplyKey $r.PickBox Return); Update-ReplyOutput; $pick=$r.Picks.ledger
    Assert-WtTest 'Enter로 고르면 값이 채워지고 읽기 전용이 된다' (!$r.PickFly.IsOpen -and $pick.Button.Content.Text -ceq 'Sales_Share' -and $pick.Note.Text -ceq '읽기 전용' -and (Test-ReplyStyle $pick.Button 'Reply.Pick') -and $r.Cells['위치'].Box.Text -ceq '\\NAS-01\Sales_Share' -and $r.Cells['위치'].Box.IsReadOnly -and
        (Test-ReplyStyle $r.Cells['위치'].Box 'Reply.Given') -and (Test-ReplyStyle $pick.Box 'Reply.Auto'))
    Assert-WtTest '직접 쓴 같은 이름의 값은 비우고 되돌릴 수 있게 한다' ($ui.NoticeText.Text -ceq '직접 쓴 값 1개를 시험 대장의 값으로 바꿨습니다.' -and $ui.NoticeUndo.Visibility -eq 'Visible')
    Wait-WtTestWrites
    $file=Get-Content (Join-Path $test.Data "tickets/$id.json") -Raw | ConvertFrom-Json
    Assert-WtTest '티켓에는 고른 항목의 키만 남고 대장의 값은 저장하지 않는다' ($file.sources.ledger -ceq 'a' -and !$file.replies.$first.values.'위치' -and (Get-Content (Join-Path $test.Data "tickets/$id.json") -Raw) -notlike '*Sales_Share*')
    Invoke-ReplyClick $ui.NoticeUndo; $undone=(Get-ReplyPage).Cells['위치'].Box.Text
    Assert-WtTest '고르기 실행 취소: 고르지 않은 상태와 쓴 값이 돌아온다' ($undone -ceq '\\직접\쓴 경로' -and !$r.Picks.ledger.Source.Key)
    Invoke-ReplyClick $r.Picks.ledger.Button; [void](Send-ReplyKey $r.PickBox Return); Update-ReplyOutput

    # 바꾸기와 되돌리기
    Assert-ReplyHit $r.Cells['위치'].Skip '바꾸기'
    Invoke-ReplyClick $r.Cells['위치'].Skip
    Assert-WtTest '바꾸기: 그 칸만 흰 면이 되어 고칠 수 있다' (!$r.Cells['위치'].Box.IsReadOnly -and (Test-ReplyStyle $r.Cells['위치'].Box 'Reply.Own') -and $r.Cells['위치'].Skip.Content -ceq '되돌리기' -and (Test-ReplyStyle $r.Cells['위치'].Skip 'Reply.Keep') -and $r.Cells['책임자'].Box.IsReadOnly)
    $r.Cells['위치'].Box.Text='\\NAS-01\Sales_Share\하위'; Update-ReplyOutput
    Assert-WtTest '바꾼 값은 이 응답에만 들어가고 대장은 그대로다' ((Get-ReplyMail) -like '*Sales_Share\하위*' -and $given.a['위치'] -ceq '\\NAS-01\Sales_Share')
    Invoke-ReplyClick $r.Cells['위치'].Skip; Update-ReplyOutput
    Assert-WtTest '되돌리기: 대장의 값으로 돌아오고 다시 읽기 전용' ($r.Cells['위치'].Box.Text -ceq '\\NAS-01\Sales_Share' -and $r.Cells['위치'].Box.IsReadOnly -and !$r.Manual.ContainsKey('위치'))

    # ---- 첨부, 메일 서식, 빠뜨림 알림
    $r.Cells['결재선'].Box.Text='정하늘 hnjung@corp.example'; Update-ReplyOutput; Wait-ReplyFiles
    Assert-WtTest '첨부: 파일 이름만 보이고 경로는 툴팁, 있는 파일이면 아무 말도 없다' ((Get-ReplyText '첨부') -clike '*접속 매뉴얼.pdf' -and (Get-ReplySlot '첨부').Text.ToolTip -ceq $manual -and $r.Files[$manual] -ceq 'ok' -and !(Get-ReplySlot '첨부').Note.Text)
    Invoke-ReplyClick (Get-ReplySlot '첨부').Reveal
    Assert-WtTest '폴더에서 보기는 그 파일을 고른다' ($spy.Path -ceq $manual -and $spy.Reveal)
    $runs=@(Get-ReplyRuns $r.Paper.Document.Blocks); $link=@($runs | Where-Object Text -CEQ '\\NAS-01\Sales_Share')[0]; $red=@($runs | Where-Object { $_.Text -like '열리지 않으면*' })[0]; $bold=@($runs | Where-Object { $_.Text -like '다시 로그인*' })[0]
    Assert-WtTest '미리보기: 경로는 링크 색과 밑줄, 빨강은 진한 빨강 굵게, 굵게' ($link.Foreground -eq $view.FindResource('B.Mail.Link') -and $link.TextDecorations.Count -eq 1 -and $red.Foreground -eq $view.FindResource('B.Mail.Red') -and $red.FontWeight -eq 'Bold' -and $bold.FontWeight -eq 'Bold' -and
        @($r.Paper.Document.Blocks | Where-Object { $_ -is [Windows.Documents.Table] })[0].RowGroups[0].Rows.Count -eq 1)
    & $module { Set-WtTicketReplyFocus '요청자' }
    Assert-WtTest '칸에 들어가면 오른쪽의 같은 자리를 옅게 칠한다' ($r.Focus -ceq '요청자' -and @(Get-ReplyRuns $r.Paper.Document.Blocks | Where-Object { $_.Style -eq $view.FindResource('Mail.Now') }).Text -ceq '홍길동' -and @((Get-ReplySlot '수신').Text.Inlines | Where-Object { $_.Style -eq $view.FindResource('Mail.Now') }).Count -eq 1)
    Invoke-ReplyClick (Get-ReplySlot '수신').Copy; [void](& $addon.PageKey Return Control); Sync-ReplyView
    Assert-WtTest '본문을 복사했는데 참조와 첨부가 남았으면 이름표에 색이 켜지고 알린다. 막지는 않는다' ($spy.Data.GetDataPresent([Windows.DataFormats]::Html) -and $ui.NoticeText.Text -ceq '본문을 복사했습니다. 참조와 첨부가 남았습니다.' -and
        (Test-ReplyStyle (Get-ReplySlot '참조').LabelBox 'Copy.Left') -and (Test-ReplyStyle (Get-ReplySlot '첨부').LabelBox 'Copy.Left') -and (Test-ReplyStyle (Get-ReplySlot '수신').LabelBox 'Copy.LabelBox') -and (Test-ReplyStyle (Get-ReplySlot '제목').LabelBox 'Copy.LabelBox'))
    Invoke-ReplyClick (Get-ReplySlot '참조').Copy; Invoke-ReplyClick (Get-ReplySlot '첨부').Copy
    Assert-WtTest '참조: 관리자와 결재선이 메일로. 복사하면 색이 꺼진다' ($spy.Text -ceq 'hnjung@corp.example; yhpark@corp.example' -and (Test-ReplyStyle (Get-ReplySlot '참조').LabelBox 'Copy.LabelBox') -and (Test-ReplyCheck '참조'))
    Assert-WtTest '첨부: 경로 글이 아니라 파일 자체를 넣는다' ($spy.Data.ContainsFileDropList() -and $spy.Data.GetFileDropList()[0] -ceq $manual -and (Test-ReplyCheck '첨부') -and $ui.NoticeText.Text -like '*Ctrl+V*')
    $r.Cells['결재선'].Box.Text='이슬비 sblee@corp.example'; Update-ReplyOutput
    Assert-WtTest '값을 고치면 글이 달라진 줄의 체크만 풀린다' (!(Test-ReplyCheck '참조') -and (Test-ReplyCheck '수신') -and (Test-ReplyCheck work0))
    $paper = $r.Paper.Document
    $r.Cells['결재선'].Box.Text='이슬비 sblee2@corp.example'
    $r.Cells['결재선'].Box.Text='이슬비 sblee3@corp.example'
    Assert-WtTest '연속 입력은 값을 바로 바꾸고 미리보기는 기다린다' (
        $r.OutTimer.IsEnabled -and $r.Values['결재선'] -like '*sblee3@*' -and [object]::ReferenceEquals($paper,$r.Paper.Document))
    Invoke-ReplyClick (Get-ReplySlot '참조').Copy
    Assert-WtTest '바로 복사해도 마지막 입력을 반영하고 예약한 미리보기를 마친다' (
        !$r.OutTimer.IsEnabled -and $spy.Text -ceq 'sblee3@corp.example; yhpark@corp.example') $spy.Text
    $r.Cells['읽기/쓰기 대상'].Box.Text='이영희'; Update-ReplyOutput; Invoke-ReplyClick (Get-ReplySlot work2).Copy
    Assert-WtTest '메일을 모르는 사람은 계정이 필요한 줄만 막고 이유를 알린다' ($r.GapText.Text -like '「읽기/쓰기 대상」에 계정을 알 수 없는 사람(이영희)이 있어*' -and (Get-ReplyText work2) -like '*이영희 계정*') $r.GapText.Text
    [void](& $addon.PageKey Escape None); [void](& $addon.PageKey R None); $r=Get-ReplyPage; Sync-ReplyView
    Assert-WtTest '티켓에 갔다 와도 복사한 표시와 고른 항목이 남는다' ($r.FormId -ceq $first -and (Test-ReplyCheck '첨부') -and $r.Picks.ledger.Source.Key -ceq 'a')
    $view.Measure([Windows.Size]::new(976,576)); Sync-ReplyView 976 576
    Assert-WtTest '좁은 창: 줄 끝에는 인원만, 왼쪽은 320 이상이고 미리보기가 남는다' ((Get-ReplySlot '참조').Note.Text -match '^\d+명$' -and $r.Side.ActualWidth -ge 320 -and $r.Side.ActualWidth -le 560 -and $r.Paper.ActualHeight -ge 140) "$((Get-ReplySlot '참조').Note.Text) $($r.Side.ActualWidth) $($r.Paper.ActualHeight)"
    Sync-ReplyView

    # ---- 선택 안 함, 일반 폼, 없는 첨부
    Invoke-ReplyClick $r.Picks.ledger.Button; Invoke-ReplyClick $r.PickDrop
    Assert-WtTest '선택 안 함: 다시 직접 쓰는 칸이 된다' (!$r.Picks.ledger.Source.Key -and !$r.Cells['위치'].Box.IsReadOnly -and !$r.Cells['위치'].Box.Text)
    & $module { param($f) Select-WtTicketReplyForm $f } $plain; Sync-ReplyView
    Assert-WtTest '대장의 이름을 쓰지 않는 폼에는 고르는 칸이 없다' (!$r.Picks.Count -and !$r.Ledgers.Children.Count -and (@($r.Cells.Keys) -join ',') -ceq '요청자,내용')
    & $module { param($f) Select-WtTicketReplyForm $f } $lost; Sync-ReplyView; Wait-ReplyFiles; $slot=Get-ReplySlot '첨부'
    Assert-WtTest '없는 첨부: 그 줄에 알리고 복사를 막는다. 본문은 복사된다' ($slot.Note.Text -ceq '파일을 찾지 못했습니다' -and !$slot.Copy.IsEnabled -and (Test-ReplyStyle $slot.Note 'Copy.NoteBad') -and $(Copy-WtTicketReplyBody; $ui.NoticeText.Text -ceq '본문을 복사했습니다. 첨부가 남았습니다.')) $slot.Note.Text

    # ---- 탭을 끄면 직접 쓰는 폼
    Set-WtSetting 'addons.disabled' @('probe')
    & $module { param($f) Select-WtTicketReplyForm $f } $first; Sync-ReplyView
    Assert-WtTest '대장이 있는 탭을 끄면 고르는 칸이 사라지고 폼은 직접 쓰는 칸으로 열린다' (!$r.Picks.Count -and $r.Cells.Contains('위치') -and !$r.Cells['위치'].Box.IsReadOnly -and (Test-ReplyStyle $r.Cells['위치'].Box 'Reply.Gap'))
    [void](& $addon.PageKey Escape None); [void](& $addon.PageKey Escape None)

    # ---- 업무 탭의 공유폴더 대장. 티켓 탭은 이 모듈을 모르고 등록된 이름만 본다
    $work=Join-Path (Split-Path $PSScriptRoot -Parent) 'workflows'
    Import-Module (Join-Path $work 'Workflows.psm1') -Force -DisableNameChecking
    foreach ($file in Get-ChildItem (Join-Path $work 'shares') -Filter '*.psm1' | Sort-Object Name) { Import-Module $file.FullName -Force -DisableNameChecking }
    $ledger=Open-WtShareData; $domain=(Add-WtShareDomain $ledger '본사' 'corp.example').Value
    $share=(Save-WtShareFolder $ledger '' @{path='\\NAS-01\Lab_Share';name='Lab_Share';domain=$domain.id;storage='NAS-01';owner='한누리 nrhan@corp.example';groups=@(@{name='SG_Lab_W';right='w'})}).Value
    Open-WtTicketPage $id; Open-WtTicketReplyPage $data $id $real; $r=Get-ReplyPage; Sync-ReplyView
    Invoke-ReplyClick $r.Picks.shares.Button; $r.PickBox.Text='sg_lab'; [void](Send-ReplyKey $r.PickBox Return); Update-ReplyOutput
    Assert-WtTest '공유폴더 대장에서 그룹 이름으로 찾아 고르면 경로, 관리자, 그룹이 채워진다' ($r.Picks.shares.Button.Content.Text -ceq 'Lab_Share' -and $r.Cells['경로'].Box.Text -ceq '\\NAS-01\Lab_Share' -and $r.Cells['관리자'].Box.Text -like '한누리*' -and $r.Cells['읽기/쓰기 그룹'].Box.Text -ceq 'SG_Lab_W')
    [void](Save-WtShareFolder $ledger $share.id @{path='\\NAS-01\Lab_New'}); & $module { Update-WtTicketReplyView }; Update-ReplyOutput
    Assert-WtTest '대장을 고치면 열어 둔 응답도 새 값이 된다' ($r.Cells['경로'].Box.Text -ceq '\\NAS-01\Lab_New')
    Set-WtSetting 'addons.disabled' @('workflows'); & $module { Update-WtTicketReplyView }
    Assert-WtTest '업무 탭을 꺼도 폼은 열리고 직접 쓸 수 있다' (!$r.Picks.Count -and !$r.Cells['경로'].Box.IsReadOnly)
    Set-WtSetting 'addons.disabled' @(); & $module { Update-WtTicketReplyView }
    Assert-WtTest '다시 켜면 고른 항목이 그대로 돌아온다' ($r.Picks.shares.Source.Key -ceq $share.id -and $r.Cells['경로'].Box.Text -ceq '\\NAS-01\Lab_New')
    Write-Host '응답 폼 화면 검사 통과'
} finally {
    if ($addon.OnExit) { & $addon.OnExit }
    foreach ($source in $hosts) { $source.RootVisual=$null; $source.Dispose() }
    Wait-WtTestWrites
    Remove-WtTestData $test
}
