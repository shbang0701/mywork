# WorkTool 새 버전(WPF) — 마크다운 묶음 (자동 생성)
# 직접 고치지 않는다. apps/WorkTool/wpf 원본을 고친 뒤 build/Build-Bundle.ps1로 다시 만든다.

# ---- core\Highlight.psm1 ----
New-Module -Name 'WorkTool.Highlight' -ScriptBlock {
# 코드 색칠. 마크다운 코드 블록 등에서 쓴다. WPF 없이 동작한다 (글을 조각 목록으로 나누기만 한다).
# 언어 하나 = 규칙 목록 하나 (Register-WtCodeLanguage). 새 언어는 이 파일 아래쪽 목록에 하나 더 등록하면 된다.
#
# 규칙: @{ Kind = '색 이름'; Pattern = '정규식' } 또는 @{ Kind = …; Words = '낱말 낱말 …' }
# - 같은 자리에서는 위에 있는 규칙이 먼저다. 주석 · 문자열을 맨 위에 둔다.
# - Kind는 Theme.psm1의 Code.* 색 이름이다: Comment · String · Keyword · Number · Command · Variable · Type · Attr · Inserted · Deleted
# - 정규식은 여러 줄 모드(^ $가 줄 단위)다. 규칙 안에서는 이름 붙은 그룹을 쓰지 않는다.

$ErrorActionPreference = 'Stop'

$script:languages = @{}   # 이름 → @{ Name; Regex; Kinds }
$script:aliases = @{}     # 별칭 → 이름

function Register-WtCodeLanguage {
    param(
        [Parameter(Mandatory)][string]$Name,
        [string[]]$Aliases = @(),
        [Parameter(Mandatory)][object[]]$Rules,
        [switch]$IgnoreCase
    )
    $script:languages[$Name] = @{ Rules = $Rules; IgnoreCase = $IgnoreCase }
    foreach ($a in @($Name) + $Aliases) { $script:aliases[$a.ToLowerInvariant()] = $Name }
}

function Get-WtCodeLanguage([string]$Name) {
    if (-not $Name) { return $null }
    $key = $Name.Trim().ToLowerInvariant()
    if ($script:aliases.ContainsKey($key)) { return $script:aliases[$key] }
    $null
}

$script:xmlRegex = [regex]::new(@'
    (?<comment> <!-- [\s\S]*? (?: --> | \z ))
  | <!\[CDATA\[ [\s\S]*? (?: \]\]> | \z )
  | (?<pi> <\? ) (?: [^?<]* \?> )?
  | (?<doctype> <!DOCTYPE ) (?: [^<>]* > )?
  | </? (?<name> [\p{L}_:][\w:.-]* )
    (?>
          (?<field> (?>[\w:.-]+) ) (?=\s*=)  # 속성 이름
        | [\w:.-]+                           # 등호가 없는 이름
        | = (?>\s*) (?<field> "[^"]*" | '[^']*' )?
        | [^\w:.=<>\-]+
    )* >?
  | &[#\w]+;
'@, [Text.RegularExpressions.RegexOptions]'CultureInvariant, IgnoreCase, IgnorePatternWhitespace, Compiled')

function Get-WtXmlCodeTokens([string]$Code) {
    $plain = 0
    $missingEnd = @{}
    $m = $script:xmlRegex.Match($Code)
    while ($m.Success) {
        $end = $m.Index + $m.Length
        $name = $m.Groups['name']
        if ($name.Success) {
            @{ Kind = ''; Text = $Code.Substring($plain, $name.Index - $plain) }
            @{ Kind = 'Type'; Text = $name.Value }
            $plain = $name.Index + $name.Length
            foreach ($field in $m.Groups['field'].Captures) {
                if ($field.Index -gt $plain) { @{ Kind = ''; Text = $Code.Substring($plain, $field.Index - $plain) } }
                $value = $field.Value
                $kind = if ($value[0] -in '"', "'") { 'String' } else { 'Attr' }
                @{ Kind = $kind; Text = $value }
                $plain = $field.Index + $field.Length
            }
        } else {
            $kind = 'Keyword'
            if ($Code[$m.Index] -eq '&') { $kind = 'Variable' }
            elseif ($m.Groups['comment'].Success) { $kind = 'Comment' }
            elseif ($m.Groups['pi'].Length -eq $m.Length -or $m.Groups['doctype'].Length -eq $m.Length) {
                $close = if ($m.Groups['pi'].Success) { '?>' } else { '>' }
                $at = if ($missingEnd[$close]) { -1 } else { $Code.IndexOf($close, $end, [StringComparison]::Ordinal) }
                if ($at -lt 0) { $missingEnd[$close] = $true; $m = $m.NextMatch(); continue }
                $end = $at + $close.Length
            }
            if ($m.Index -gt $plain) { @{ Kind = ''; Text = $Code.Substring($plain, $m.Index - $plain) } }
            @{ Kind = $kind; Text = $Code.Substring($m.Index, $end - $m.Index) }
            $plain = $end
        }
        $m = if ($end -eq $m.Index + $m.Length) { $m.NextMatch() } else { $script:xmlRegex.Match($Code, $end) }
    }
    if ($plain -lt $Code.Length) { @{ Kind = ''; Text = $Code.Substring($plain) } }
}

function Get-WtCodeTokens([string]$Code, [string]$Language) {
    $out = [Collections.Generic.List[object]]::new()
    if (-not $Code) { return }
    $name = Get-WtCodeLanguage $Language
    if (-not $name) { return @{ Kind = ''; Text = $Code } }
    $lang = $script:languages[$name]
    if ($name -eq 'xml' -and -not $lang) { Get-WtXmlCodeTokens $Code; return }
    if (-not $lang.Regex) {
        $Rules = $lang.Rules
        $parts = for ($i = 0; $i -lt $Rules.Count; $i++) {
            $r = $Rules[$i]
            $pattern = if ($r.Words) {
                $words = @($r.Words -split '\s+' | Where-Object { $_ } | ForEach-Object { [regex]::Escape($_) })
                '(?<![\w$-])(?:' + ($words -join '|') + ')(?![\w-])'
            } else { $r.Pattern }
            "(?<k$i>$pattern)"
        }
        $options = [Text.RegularExpressions.RegexOptions]'Multiline, CultureInvariant, Compiled'
        if ($lang.IgnoreCase) { $options = $options -bor [Text.RegularExpressions.RegexOptions]::IgnoreCase }
        $regex = [regex]::new(($parts -join '|'), $options, [TimeSpan]::FromSeconds(2))
        $groupNumbers = [int[]]@(for ($i = 0; $i -lt $Rules.Count; $i++) { $regex.GroupNumberFromName("k$i") })
        $lang.Regex = $regex
        $lang.GroupNumbers = $groupNumbers
        $lang.Kinds = [string[]]$Rules.Kind
    }
    $groups = $lang.GroupNumbers
    $kinds = $lang.Kinds
    $pos = 0
    try {
        foreach ($m in $lang.Regex.Matches($Code)) {
            if ($m.Length -eq 0) { continue }
            if ($m.Index -gt $pos) { $out.Add(@{ Kind = ''; Text = $Code.Substring($pos, $m.Index - $pos) }) }
            $kind = ''
            for ($i = 0; $i -lt $kinds.Count; $i++) {
                if ($m.Groups[$groups[$i]].Success) { $kind = $kinds[$i]; break }
            }
            $out.Add(@{ Kind = $kind; Text = $m.Value })
            $pos = $m.Index + $m.Length
        }
    } catch [Text.RegularExpressions.RegexMatchTimeoutException] {
        return @{ Kind = ''; Text = $Code }
    }
    if ($pos -lt $Code.Length) { $out.Add(@{ Kind = ''; Text = $Code.Substring($pos) }) }
    $out.ToArray()
}

# ---- 언어 목록
$num = '\b(?:0x[0-9a-fA-F]+|\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)\b'
$dq = '"(?:\\.|[^"\\\n])*"'
$sq = '''(?:\\.|[^''\\\n])*'''
$cBlock = '/\*[\s\S]*?(?:\*/|\z)'

Register-WtCodeLanguage -Name 'powershell' -Aliases 'ps1', 'ps', 'pwsh', 'posh', 'psm1' -IgnoreCase -Rules @(
    @{ Kind = 'Comment'; Pattern = '<#[\s\S]*?(?:#>|\z)|(?<![\w`])#.*' }
    @{ Kind = 'String'; Pattern = '@"[\s\S]*?^"@|@''[\s\S]*?^''@|"(?:`[\s\S]|""|[^"`])*"|''(?:''''|[^''])*''' }
    @{ Kind = 'Variable'; Pattern = '\$(?:\{[^}\n]*\}|(?:[A-Za-z]+:)?[\w?]+|\$|\^)' }
    @{ Kind = 'Type'; Pattern = '\[[A-Za-z][\w.]*(?:\[\])?(?:,\s*[\w.]+)*\](?!\s*\()' }
    @{ Kind = 'Command'; Pattern = '\b[A-Za-z]+-[A-Za-z][A-Za-z0-9]*\b' }
    @{ Kind = 'Keyword'; Pattern = '(?<![\w-])-(?:c|i)?(?:eq|ne|gt|ge|lt|le|like|notlike|match|notmatch|contains|notcontains|in|notin|replace|split)\b|(?<![\w-])-(?:and|or|not|xor|band|bor|bxor|bnot|shl|shr|is|isnot|as|join|f)\b' }
    @{ Kind = 'Keyword'; Words = 'begin break catch class clean continue data default do dynamicparam else elseif end enum exit filter finally for foreach function hidden if in param process return static switch throw trap try until using while' }
    @{ Kind = 'Attr'; Pattern = '(?<![\w-])-[A-Za-z][\w]*' }
    @{ Kind = 'Number'; Pattern = '\b\d+(?:\.\d+)?(?:[kmgtp]b)?\b|\b0x[0-9a-f]+\b' }
)

Register-WtCodeLanguage -Name 'bash' -Aliases 'sh', 'shell', 'zsh', 'console', 'shellscript' -Rules @(
    @{ Kind = 'Comment'; Pattern = '(?<=^|[ \t;])#.*' }
    @{ Kind = 'String'; Pattern = "$dq|'[^']*'" }
    @{ Kind = 'Variable'; Pattern = '\$(?:\{[^}\n]*\}|\w+|[@*#?$!0-9-])' }
    @{ Kind = 'Keyword'; Words = 'if then else elif fi for while until do done case esac function in return break continue local export readonly declare select time' }
    @{ Kind = 'Command'; Words = 'echo printf cd ls cat grep egrep sed awk find xargs sort uniq head tail wc cut tr tee sudo su chmod chown chgrp cp mv rm mkdir rmdir ln touch tar gzip gunzip zip unzip curl wget ssh scp rsync systemctl journalctl service kill killall ps top htop df du free mount umount lsblk blkid fdisk parted mkfs ip ifconfig ping traceroute ss netstat nmcli firewall-cmd iptables yum dnf apt apt-get rpm dpkg pip source set unset exit test read sleep date hostname uname whoami id useradd usermod passwd crontab nohup git docker kubectl podman vi vim nano less more which env alias' }
    @{ Kind = 'Attr'; Pattern = '(?<=\s)--?[A-Za-z][\w-]*' }
    @{ Kind = 'Number'; Pattern = '\b\d+(?:\.\d+)?\b' }
)

Register-WtCodeLanguage -Name 'python' -Aliases 'py', 'python3' -Rules @(
    @{ Kind = 'Comment'; Pattern = '#.*' }
    @{ Kind = 'String'; Pattern = '(?i:[rbfu]{0,2})(?:"""[\s\S]*?(?:"""|\z)|''''''[\s\S]*?(?:''''''|\z)|' + $dq + '|' + $sq + ')' }
    @{ Kind = 'Attr'; Pattern = '^[ \t]*@[\w.]+' }
    @{ Kind = 'Keyword'; Words = 'False None True and as assert async await break class continue def del elif else except finally for from global if import in is lambda nonlocal not or pass raise return try while with yield match case' }
    @{ Kind = 'Command'; Pattern = '(?<=\b(?:def|class)\s+)\w+|\b(?:print|len|range|open|str|int|float|bool|list|dict|set|tuple|type|isinstance|enumerate|zip|map|filter|sorted|sum|min|max|abs|any|all|super|input|format|round|repr|getattr|setattr|hasattr)\b(?=\s*\()' }
    @{ Kind = 'Variable'; Words = 'self cls' }
    @{ Kind = 'Number'; Pattern = $num }
)

Register-WtCodeLanguage -Name 'javascript' -Aliases 'js', 'jsx', 'mjs', 'cjs', 'typescript', 'ts', 'tsx' -Rules @(
    @{ Kind = 'Comment'; Pattern = "//.*|$cBlock" }
    @{ Kind = 'String'; Pattern = "$dq|$sq|``(?:\\[\s\S]|[^``\\])*``" }
    @{ Kind = 'Keyword'; Words = 'break case catch class const continue debugger default delete do else export extends finally for function if import in instanceof let new return super switch this throw try typeof var void while with yield async await of static get set interface type enum implements private public protected readonly as from null undefined true false' }
    @{ Kind = 'Type'; Pattern = '\b[A-Z][A-Za-z0-9_]*\b' }
    @{ Kind = 'Command'; Pattern = '\b[A-Za-z_$][\w$]*(?=\s*\()' }
    @{ Kind = 'Number'; Pattern = $num }
)

Register-WtCodeLanguage -Name 'json' -Aliases 'jsonc', 'json5' -Rules @(
    @{ Kind = 'Comment'; Pattern = "//.*|$cBlock" }
    @{ Kind = 'Attr'; Pattern = '"(?:\\.|[^"\\\n])*"(?=\s*:)' }
    @{ Kind = 'String'; Pattern = $dq }
    @{ Kind = 'Keyword'; Words = 'true false null' }
    @{ Kind = 'Number'; Pattern = '-?\b\d+(?:\.\d+)?(?:[eE][+-]?\d+)?\b' }
)

Register-WtCodeLanguage -Name 'yaml' -Aliases 'yml' -Rules @(
    @{ Kind = 'Comment'; Pattern = '(?<=^|\s)#.*' }
    @{ Kind = 'Attr'; Pattern = '(?<=^[ \t]*(?:-[ \t]+)?)[^\s#:''"\-][^:#\n]*?(?=[ \t]*:(?:[ \t]|$))' }
    @{ Kind = 'String'; Pattern = "$dq|'(?:''|[^'\n])*'" }
    @{ Kind = 'Type'; Pattern = '^(?:---|\.\.\.)[ \t]*$|!!?[\w/]+' }
    @{ Kind = 'Variable'; Pattern = '[&*][\w-]+' }
    @{ Kind = 'Keyword'; Pattern = '(?i)(?<=:[ \t]+|-[ \t]+|^)(?:true|false|null|yes|no|on|off|~)(?=[ \t]*(?:#|$))' }
    @{ Kind = 'Number'; Pattern = '(?<=:[ \t]+|-[ \t]+)-?\d+(?:\.\d+)?(?=[ \t]*(?:#|$))' }
)

foreach ($alias in 'xml', 'html', 'htm', 'xaml', 'svg', 'xhtml', 'plist') { $script:aliases[$alias] = 'xml' }

Register-WtCodeLanguage -Name 'sql' -Aliases 'mysql', 'tsql', 'plsql', 'postgresql', 'psql', 'sqlite' -IgnoreCase -Rules @(
    @{ Kind = 'Comment'; Pattern = "--.*|$cBlock" }
    @{ Kind = 'String'; Pattern = "'(?:''|[^'])*'" }
    @{ Kind = 'Type'; Words = 'int integer bigint smallint tinyint varchar nvarchar char nchar text ntext date datetime datetime2 time timestamp decimal numeric float real bit boolean money uniqueidentifier blob clob' }
    @{ Kind = 'Keyword'; Words = 'select from where and or not insert into values update set delete create alter drop truncate table index view database schema join left right inner outer full cross on group by order having limit offset top distinct as is null like in between exists case when then else end union all primary key foreign references default constraint unique check begin commit rollback transaction declare exec execute procedure function returns return if while grant revoke with desc asc use go' }
    @{ Kind = 'Command'; Pattern = '\b(?:count|sum|avg|min|max|coalesce|isnull|ifnull|nullif|cast|convert|concat|substring|len|length|upper|lower|trim|getdate|now|row_number|rank|dense_rank)\b(?=\s*\()' }
    @{ Kind = 'Variable'; Pattern = '@@?\w+' }
    @{ Kind = 'Number'; Pattern = '\b\d+(?:\.\d+)?\b' }
)

Register-WtCodeLanguage -Name 'csharp' -Aliases 'cs', 'c#' -Rules @(
    @{ Kind = 'Comment'; Pattern = "//.*|$cBlock" }
    @{ Kind = 'String'; Pattern = '@"(?:""|[^"])*"|\$?' + $dq + "|'(?:\\.|[^'\\\n])'" }
    @{ Kind = 'Keyword'; Words = 'abstract as base bool break byte case catch char checked class const continue decimal default delegate do double else enum event explicit extern false finally fixed float for foreach goto if implicit in int interface internal is lock long namespace new null object operator out override params private protected public readonly ref return sbyte sealed short sizeof stackalloc static string struct switch this throw true try typeof uint ulong unchecked unsafe ushort using virtual void volatile while var async await get set value record init' }
    @{ Kind = 'Type'; Pattern = '\b[A-Z]\w*\b' }
    @{ Kind = 'Command'; Pattern = '\b[a-z_]\w*(?=\s*\()' }
    @{ Kind = 'Number'; Pattern = $num }
)

Register-WtCodeLanguage -Name 'ini' -Aliases 'toml', 'conf', 'cfg', 'properties', 'env', 'dotenv', 'editorconfig' -Rules @(
    @{ Kind = 'Comment'; Pattern = '^[ \t]*[;#].*' }
    @{ Kind = 'Type'; Pattern = '^[ \t]*\[[^\]\n]*\]' }
    @{ Kind = 'Attr'; Pattern = '^[ \t]*[^=:\s\[;#][^=:\n]*?(?=[ \t]*[=:])' }
    @{ Kind = 'String'; Pattern = "$dq|'[^'\n]*'" }
    @{ Kind = 'Keyword'; Pattern = '(?i)(?<=[=:][ \t]*)(?:true|false|yes|no|on|off)\b' }
    @{ Kind = 'Number'; Pattern = '(?<=[=:][ \t]*)-?\d+(?:\.\d+)?\b' }
)

Register-WtCodeLanguage -Name 'diff' -Aliases 'patch', 'udiff' -Rules @(
    @{ Kind = 'Type'; Pattern = '^(?:@@.*|diff .*|index .*|---(?: .*)?|\+\+\+(?: .*)?)$' }
    @{ Kind = 'Inserted'; Pattern = '^[+>].*' }
    @{ Kind = 'Deleted'; Pattern = '^[-<].*' }
)

Register-WtCodeLanguage -Name 'css' -Aliases 'scss', 'less' -Rules @(
    @{ Kind = 'Comment'; Pattern = "$cBlock|(?<=^|\s)//.*" }
    @{ Kind = 'String'; Pattern = "$dq|$sq" }
    @{ Kind = 'Keyword'; Pattern = '@[\w-]+|!important' }
    @{ Kind = 'Attr'; Pattern = '(?<=[{;\s])[\w-]+(?=\s*:[^{}\n]*[;}\n])' }
    @{ Kind = 'Number'; Pattern = '#[0-9a-fA-F]{3,8}\b|-?\b\d+(?:\.\d+)?(?:px|em|rem|%|vh|vw|s|ms|pt|deg)?' }
    @{ Kind = 'Type'; Pattern = '[.#][A-Za-z_][\w-]*' }
)

Register-WtCodeLanguage -Name 'dockerfile' -Aliases 'docker', 'containerfile' -IgnoreCase -Rules @(
    @{ Kind = 'Comment'; Pattern = '^[ \t]*#.*' }
    @{ Kind = 'Keyword'; Pattern = '^[ \t]*(?:FROM|RUN|CMD|LABEL|MAINTAINER|EXPOSE|ENV|ADD|COPY|ENTRYPOINT|VOLUME|USER|WORKDIR|ARG|ONBUILD|STOPSIGNAL|HEALTHCHECK|SHELL)\b|\bAS\b' }
    @{ Kind = 'String'; Pattern = "$dq|'[^'\n]*'" }
    @{ Kind = 'Variable'; Pattern = '\$(?:\{[^}\n]*\}|\w+)' }
    @{ Kind = 'Attr'; Pattern = '(?<=\s)--?[A-Za-z][\w-]*' }
)

Register-WtCodeLanguage -Name 'batch' -Aliases 'bat', 'cmd' -IgnoreCase -Rules @(
    @{ Kind = 'Comment'; Pattern = '^[ \t@]*(?:rem(?:\s.*)?|::.*)$' }
    @{ Kind = 'String'; Pattern = '"[^"\n]*"' }
    @{ Kind = 'Variable'; Pattern = '%~?[\w]*%|%%~?\w|%~?\d|![\w]+!' }
    @{ Kind = 'Type'; Pattern = '^[ \t]*:\w+' }
    @{ Kind = 'Keyword'; Words = 'if else for in do goto call set setlocal endlocal echo exit not exist defined errorlevel equ neq lss leq gtr geq pause shift start cd pushd popd title' }
    @{ Kind = 'Attr'; Pattern = '(?<=\s)/[\w?]+' }
    @{ Kind = 'Number'; Pattern = '\b\d+\b' }
)

Export-ModuleMember -Function Register-WtCodeLanguage, Get-WtCodeLanguage, Get-WtCodeTokens
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Highlight.psm1 끝 ----

# ---- core\Markdown.psm1 ----
New-Module -Name 'WorkTool.Markdown' -ScriptBlock {
# 마크다운 보기. 메모 · 문서 등 여러 화면이 같이 쓴다. 이 파일에는 특정 화면(메모 등)을 위한 코드를 넣지 않는다.
#
# 1) ConvertTo-WtMarkdownModel: 글 → 블록 · 인라인 목록(해시테이블). WPF 없이 동작한다 (tests/Test-Core.ps1이 검사).
#    PowerShell 7에 들어 있는 Markdig로 읽고, Markdig가 모르는 Obsidian 문법(콜아웃, [[위키 링크]], #태그, %%주석%%)은 여기서 더 읽는다.
# 2) New-WtMarkdownView + Set-WtMarkdownText: 모델 → WPF 문서(읽기 전용 RichTextBox).
#    모양은 Ui.psm1의 Md.* 스타일과 Theme.psm1의 색 · 크기 리소스만 쓴다.
#
# 화면마다 다른 것은 매개변수 · 등록으로 받는다
# - 링크 · [[위키 링크]] · #태그를 눌렀을 때: New-WtMarkdownView -OnLink { param($link) ...; $true }
#   $link = @{ Kind = 'url' | 'file' | 'wiki' | 'tag'; Target; Text }. $true를 돌려주면 처리한 것, 아니면 기본 동작(Invoke-WtMarkdownLink).
# - 할 일 체크 표시를 눌렀을 때: New-WtMarkdownView -OnTask { param($line) ... } ($line = 그 항목의 원문 줄 번호, 1부터)
# - 상대 경로(그림 · 파일 링크)의 기준 폴더: -BaseDir (메모처럼 파일이 아닌 글은 비워 둔다)
# - 코드 블록을 언어별로 따로 그리기: Register-WtMarkdownCodeRenderer (예: Mermaid.psm1이 mermaid를 등록)
# - 콜아웃 종류 더하기: Register-WtMarkdownCallout
#
# 이벤트 처리기는 나중에 불리므로 보낸 요소($s)의 Tag와 $script: 변수만 쓴다.

$ErrorActionPreference = 'Stop'

$script:pipeline = $null
$script:codeRenderers = @{}   # 언어 이름(소문자) → @{ Label; Render; Remeasure }
$script:callouts = @{}        # 종류(소문자) → @{ Kind; Color; Icon }
$script:views = [Collections.Generic.List[WeakReference]]::new()

$script:openable = @('.md', '.txt', '.log', '.csv', '.tsv', '.json', '.xml', '.yaml', '.yml', '.ini', '.conf', '.cfg',
    '.pdf', '.png', '.jpg', '.jpeg', '.gif', '.bmp', '.webp', '.svg',
    '.xlsx', '.xls', '.xlsm', '.docx', '.doc', '.pptx', '.ppt', '.vsdx', '.vsd', '.htm', '.html', '.zip')
$script:imageExt = @('.png', '.jpg', '.jpeg', '.gif', '.bmp', '.tif', '.tiff', '.ico', '.webp')

$script:imageWaitMs = 150        # 그리기를 끝내기 전에 그림을 기다리는 시간. 로컬 그림은 이 안에 읽혀 자리가 바뀌지 않는다
$script:imageTimeoutMs = 10000   # 이 시간 안에 못 읽으면 「응답하지 않음」으로 둔다
$script:imageMaxBytes = 64MB     # 이보다 큰 그림 파일은 그리지 않는다
$script:imageParallel = 6        # 한 번에 읽는 그림 수. 나머지는 차례를 기다린다 (그림이 많은 글도 스레드가 한꺼번에 늘지 않게)
$script:imageQueue = [Collections.Generic.List[object]]::new()   # 읽을 차례를 기다리는 그림 자리
$script:imageActive = [Collections.Generic.List[object]]::new()  # 읽고 있는 그림 작업
$script:imageSlowKeys = [Collections.Generic.HashSet[string]]::new()   # 기다리는 시간 안에 못 읽은 곳(드라이브 · 공유). 다음 그리기에서는 기다리지 않는다
$script:imageCall = { param($path) New-WtCall ([IO.File]) ReadAllBytes $path }

# ---- 등록
<#
코드 블록 그리기 등록
  Language   ```뒤에 쓰는 이름 (여러 개 가능)
  Label      코드 블록 머리에 보일 이름
  Render     { param($code) ... } → 화면 요소 하나. 못 그리면 throw → 원문을 코드 블록으로 보여 준다
  Remeasure  글자 크기를 바꾸면 다시 그린다 (글자 크기를 재서 배치하는 그림)
#>
function Register-WtMarkdownCodeRenderer {
    param(
        [Parameter(Mandatory)][string[]]$Language,
        [Parameter(Mandatory)][scriptblock]$Render,
        [string]$Label = '',
        [switch]$Remeasure
    )
    foreach ($l in $Language) {
        $script:codeRenderers[$l.ToLowerInvariant()] = @{ Label = $(if ($Label) { $Label } else { $l }); Render = $Render; Remeasure = [bool]$Remeasure }
    }
}

<#
콜아웃 종류 등록. > [!종류] 제목
  Color  Theme.psm1의 Callout.<Color> · Callout.<Color>Bg (Blue · Teal · Green · Orange · Red · Purple · Gray)
  Icon   Segoe 아이콘 글꼴 글자 코드
#>
function Register-WtMarkdownCallout {
    param(
        [Parameter(Mandatory)][string]$Kind,
        [Parameter(Mandatory)][string]$Color,
        [Parameter(Mandatory)][int]$Icon,
        [string[]]$Aliases = @()
    )
    $c = @{ Kind = $Kind; Color = $Color; Icon = $Icon }
    foreach ($k in @($Kind) + $Aliases) { $script:callouts[$k.ToLowerInvariant()] = $c }
}

Register-WtMarkdownCallout -Kind 'note' -Color 'Blue' -Icon 0xE70F
Register-WtMarkdownCallout -Kind 'abstract' -Color 'Teal' -Icon 0xE8A5 -Aliases 'summary', 'tldr'
Register-WtMarkdownCallout -Kind 'info' -Color 'Blue' -Icon 0xE946
Register-WtMarkdownCallout -Kind 'todo' -Color 'Blue' -Icon 0xE73A
Register-WtMarkdownCallout -Kind 'tip' -Color 'Teal' -Icon 0xEA80 -Aliases 'hint', 'important'
Register-WtMarkdownCallout -Kind 'success' -Color 'Green' -Icon 0xE73E -Aliases 'check', 'done'
Register-WtMarkdownCallout -Kind 'question' -Color 'Orange' -Icon 0xE9CE -Aliases 'help', 'faq'
Register-WtMarkdownCallout -Kind 'warning' -Color 'Orange' -Icon 0xE7BA -Aliases 'caution', 'attention'
Register-WtMarkdownCallout -Kind 'failure' -Color 'Red' -Icon 0xE711 -Aliases 'fail', 'missing'
Register-WtMarkdownCallout -Kind 'danger' -Color 'Red' -Icon 0xEA39 -Aliases 'error'
Register-WtMarkdownCallout -Kind 'bug' -Color 'Red' -Icon 0xEBE8
Register-WtMarkdownCallout -Kind 'example' -Color 'Purple' -Icon 0xE8FD
Register-WtMarkdownCallout -Kind 'quote' -Color 'Gray' -Icon 0xE8BD -Aliases 'cite'

# ---- 글 → 모델 (WPF 없이)
<#
모델
  블록: @{ T = 'heading' (Level, Inl, Text) | 'para' (Inl) | 'list' (Ordered, Start, Loose, Items[@{ Task; Blocks; Line }])
             | 'quote' (Blocks) | 'callout' (Kind, Color, Icon, Title[인라인], Fold '' · '+' · '-', Blocks)
             | 'code' (Lang, Text) | 'math' (Text) | 'hr' | 'html' (Text) | 'table' (Align[], Rows[@{ Header; Cells[블록[]] }])
             | 'props' (Items[@{ Key; Value }]) | 'footnotes' (Items[@{ Order; Blocks }]); Line = 원문 줄 번호(1부터) }
  인라인: @{ T = 'text' (Text) | 'soft'(줄바꿈 한 번) | 'br' | 'em' · 'strong' · 'del' · 'mark' · 'sup' · 'sub' · 'ins' · 'span' (Inl)
             | 'code' (Text) | 'math' (Text) | 'link' (Kind, Target, Url, Title, Inl) | 'image' (Url, Alt, Width)
             | 'tag' (Text) | 'fn' · 'fnback' (Order) | 'task' (Checked) }
  링크 Kind: url · file · wiki · anchor(같은 문서 안 제목 · 각주)
#>
function ConvertTo-WtMarkdownModel([AllowEmptyString()][string]$Text) {
    $src = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    $doc = [Markdig.Markdown]::Parse($src, (Get-WtMarkdownPipeline))
    $ctx = @{ Src = $src; Headings = [Collections.Generic.List[object]]::new() }
    $blocks = ConvertFrom-WtMdBlocks $doc $ctx
    @{ Blocks = $blocks; Headings = $ctx.Headings.ToArray() }
}

<#
블록 단위 (글을 고치면서 블록 하나씩 바꿔 그리는 화면용. 메모 편집기가 쓴다)
  Get-WtMarkdownUnits $text [-LineOffset n] → 단위 배열. 단위 = @{ Start; End; Kind; Depth; Last; Text; ListId }
    Start · End  원문 줄 번호(0부터, End는 들지 않음). 블록 사이의 빈 줄은 어느 단위에도 들지 않는다.
                 -LineOffset을 주면 그만큼 더한다(글 일부만 다시 나눌 때)
    Kind         heading · para · list-item · quote · callout · code · math · hr · html · table · props · raw
                 raw = 그리면 보이지 않는 줄(링크 정의 · 주석 · 각주 정의 등). 원문을 흐리게 보여 준다
    Depth        목록 항목의 깊이. 목록 항목은 항목 하나씩 단위가 되고, 안쪽 목록도 따로 단위가 된다
    Last         목록 항목: 목록의 마지막 줄인지 (아래 여백)
    Text         단위의 원문 (줄바꿈은 \n). 그린 것을 다시 쓸지 비교할 때 쓴다
  그릴 모델은 나눌 때 만들지 않고 New-WtMarkdownUnitSection이 그릴 때 만든다 (긴 글을 빨리 나누려고).
#>
function Get-WtMarkdownUnits([AllowEmptyString()][string]$Text, [int]$LineOffset = 0) {
    $src = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
    $pad = 0
    if ($LineOffset -gt 0) { $src = "`n" + $src; $pad = 1 }
    $lines = $src -split "`n"
    $starts = [int[]]::new($lines.Count)
    $pos = 0
    for ($i = 0; $i -lt $lines.Count; $i++) { $starts[$i] = $pos; $pos += $lines[$i].Length + 1 }
    $doc = [Markdig.Markdown]::Parse($src, (Get-WtMarkdownPipeline))
    $LineOffset -= $pad
    $ctx = @{ Src = $src; Headings = [Collections.Generic.List[object]]::new(); Starts = $starts; Lines = $lines; Offset = $LineOffset }
    $units = [Collections.Generic.List[object]]::new()
    foreach ($b in $doc) { Add-WtMdUnitsOf $units $b $ctx 0 }

    $covered = [bool[]]::new($lines.Count)
    foreach ($u in $units) { for ($l = $u.Start; $l -lt $u.End; $l++) { $covered[$l] = $true } }
    $l = 0
    while ($l -lt $lines.Count) {
        if ($covered[$l] -or -not $lines[$l].Trim()) { $l++; continue }
        $s = $l
        while ($l -lt $lines.Count -and -not $covered[$l] -and $lines[$l].Trim()) { $l++ }
        $units.Add((New-WtMdUnit 'raw' $s $l $null $ctx))
    }
    $sorted = @($units | Sort-Object { $_.Start })
    for ($i = 0; $i + 1 -lt $sorted.Count; $i++) {
        $u = $sorted[$i]; $n = $sorted[$i + 1]
        if ($u.End -gt $n.Start -and $n.Start -gt $u.Start) {
            $u.End = $n.Start
            $u.Text = ($lines[$u.Start..($u.End - 1)]) -join "`n"
        }
    }
    for ($i = 0; $i -lt $sorted.Count; $i++) {
        $u = $sorted[$i]
        if ($u.Kind -ne 'list-item') { continue }
        $next = if ($i + 1 -lt $sorted.Count) { $sorted[$i + 1] } else { $null }
        $u.Last = -not ($next -and $next.Kind -eq 'list-item' -and $next.ListId -eq $u.ListId)
    }
    if ($LineOffset) { foreach ($u in $sorted) { $u.Start += $LineOffset; $u.End += $LineOffset } }
    foreach ($u in $sorted) { $u.Base = $u.Start }
    , $sorted
}

function New-WtMdUnit([string]$Kind, [int]$Start, [int]$End, $Md, $Ctx, [int]$Depth = 0) {
    $text = ($Ctx.Lines[$Start..($End - 1)]) -join "`n"
    @{ Kind = $Kind; Start = $Start; End = $End; Md = $Md; Ctx = $Ctx; Depth = $Depth; Last = $true; Text = $text; ListId = 0; Block = $null }
}

function Get-WtMdUnitModel($Unit) {
    if ($Unit.Block -or $Unit.Kind -eq 'raw' -or -not $Unit.Md) { return $Unit.Block }
    $ctx = $Unit.Ctx
    if ($Unit.Kind -eq 'list-item') {
        $li = $Unit.Md
        $blocks = ConvertFrom-WtMdBlocks $Unit.Own $ctx
        $task = $null
        if ($blocks.Count -and $blocks[0].T -eq 'para' -and $blocks[0].Inl.Count -and $blocks[0].Inl[0].T -eq 'task') {
            $task = [bool]$blocks[0].Inl[0].Checked
            $rest = @($blocks[0].Inl | Select-Object -Skip 1)
            if ($rest.Count -and $rest[0].T -eq 'text') { $rest[0].Text = $rest[0].Text.TrimStart() }
            $blocks[0].Inl = $rest
        }
        $list = $Unit.List
        $start = 1
        if ($list.IsOrdered) {
            if ($li.Order) { $start = [int]$li.Order } else { [void][int]::TryParse([string]$list.OrderedStart, [ref]$start) }
        }
        $line = $li.Line + 1 + [int]$ctx.Offset
        $Unit.Block = @{ T = 'list'; Ordered = [bool]$list.IsOrdered; Start = $start; Loose = [bool]$list.IsLoose; Items = @(@{ Task = $task; Blocks = $blocks; Line = $line }); Line = $line }
    } else {
        $Unit.Block = ConvertFrom-WtMdBlock $Unit.Md $ctx
    }
    $Unit.Md = $null; $Unit.Ctx = $null; $Unit.Own = $null; $Unit.List = $null
    $Unit.Block
}

function Get-WtMdBlockLines($B, $Ctx) {
    $start = [Math]::Max(0, [int]$B.Line)
    $endChar = [Math]::Max($B.Span.Start, $B.Span.End)
    $i = [array]::BinarySearch($Ctx.Starts, [int]$endChar)
    if ($i -lt 0) { $i = (-bnot $i) - 1 }
    $end = [Math]::Max($start + 1, $i + 1)
    if ($B -is [Markdig.Syntax.LeafBlock] -and $B.Lines.Count -gt 0) {
        $end = [Math]::Max($end, [int]$B.Lines.Lines[$B.Lines.Count - 1].Line + 1)
    }
    @($start, [Math]::Min($end, $Ctx.Lines.Count))
}

function Add-WtMdUnitsOf($Units, $B, $Ctx, [int]$Depth, [int]$ListId = 0) {
    $type = $B.GetType().Name
    if ($type -in 'LinkReferenceDefinitionGroup', 'FootnoteGroup', 'BlankLineBlock') { return }   # 원문 위치가 흩어져 있어 raw로 채운다
    if ($B.Span.End -lt $B.Span.Start) { return }
    $range = Get-WtMdBlockLines $B $Ctx
    if ($type -eq 'ListBlock') {
        $id = [int]$B.Span.Start + 1
        if ($Depth -gt 0) { $id = $ListId }
        foreach ($li in $B) { Add-WtMdListItemUnits $Units $B $li $Ctx $Depth $id }
        return
    }
    $text = ($Ctx.Lines[$range[0]..($range[1] - 1)]) -join "`n"
    $kind = switch ($type) {
        'HeadingBlock' { 'heading' }
        'ParagraphBlock' {
            if (-not ($text -replace '%%[\s\S]*?%%', '').Trim()) { 'raw' } else { 'para' }
        }
        'QuoteBlock' { if ($text -match '^\s*>\s*\[![A-Za-z][\w-]*\]') { 'callout' } else { 'quote' } }
        'FencedCodeBlock' { 'code' }
        'CodeBlock' { 'code' }
        'MathBlock' { 'math' }
        'ThematicBreakBlock' { 'hr' }
        'HtmlBlock' {
            $plain = ($text -replace '<br\s*/?>', ' ' -replace '<[^>]+>', '').Trim()
            if ($text.TrimStart().StartsWith('<!--') -or -not $plain) { 'raw' } else { 'html' }
        }
        'Table' { 'table' }
        'YamlFrontMatterBlock' { 'props' }
        default { 'raw' }
    }
    $md = $null
    if ($kind -ne 'raw') { $md = $B }
    $Units.Add((New-WtMdUnit $kind $range[0] $range[1] $md $Ctx $Depth))
}

function Add-WtMdListItemUnits($Units, $List, $Li, $Ctx, [int]$Depth, [int]$ListId) {
    $children = @($Li)
    $firstNested = -1
    for ($i = 0; $i -lt $children.Count; $i++) { if ($children[$i].GetType().Name -eq 'ListBlock') { $firstNested = $i; break } }
    $split = $firstNested -ge 1
    if ($split) { for ($i = $firstNested; $i -lt $children.Count; $i++) { if ($children[$i].GetType().Name -ne 'ListBlock') { $split = $false } } }
    $own = $children
    if ($split) { $own = @($children[0..($firstNested - 1)]) }
    $range = Get-WtMdBlockLines $Li $Ctx
    $end = if ($split) { (Get-WtMdBlockLines $children[$firstNested] $Ctx)[0] } else { $range[1] }
    while ($end - 1 -gt $range[0] -and -not $Ctx.Lines[$end - 1].Trim()) { $end-- }
    $u = New-WtMdUnit 'list-item' $range[0] $end $Li $Ctx $Depth
    $u.ListId = $ListId
    $u.List = $List
    $u.Own = $own
    if ($Depth -gt 0 -and $List.IsOrdered) {
        $ancestor = $List.Parent
        $prefix = ''
        while ($ancestor -is [Markdig.Syntax.ListItemBlock] -and $ancestor.Parent.IsOrdered) {
            $prefix = "$([Math]::Max(1, [int]$ancestor.Order)).$prefix"
            $ancestor = $ancestor.Parent.Parent
        }
        $u.ParentNumber = $prefix
    }
    $Units.Add($u)
    if ($split) {
        for ($i = $firstNested; $i -lt $children.Count; $i++) { Add-WtMdUnitsOf $Units $children[$i] $Ctx ($Depth + 1) $ListId }
    }
}

function Get-WtMarkdownPipeline {
    if (-not $script:pipeline) {
        if (-not ('Markdig.Markdown' -as [type])) { [void](ConvertFrom-Markdown -InputObject ' ') }
        $ext = [Markdig.MarkdownExtensions]
        $b = [Markdig.MarkdownPipelineBuilder]::new()
        $b = $ext::UseYamlFrontMatter($b)
        $b = $ext::UsePipeTables($b)
        $b = $ext::UseTaskLists($b)
        $b = $ext::UseEmphasisExtras($b, [Markdig.Extensions.EmphasisExtras.EmphasisExtraOptions]'Strikethrough, Marked')
        $b = $ext::UseAutoLinks($b)
        $b = $ext::UseFootnotes($b)
        $b = $ext::UseMathematics($b)
        $script:pipeline = $b.Build()
    }
    $script:pipeline
}

function ConvertFrom-WtMdBlocks($Container, $Ctx) {
    $out = [Collections.Generic.List[object]]::new()
    foreach ($b in $Container) {
        $m = ConvertFrom-WtMdBlock $b $Ctx
        if ($m) { $out.Add($m) }
    }
    , $out.ToArray()
}

function Get-WtMdLines($Block) { ([string]$Block.Lines.ToString()).Replace("`r", '').TrimEnd("`n") }

function ConvertFrom-WtMdBlock($B, $Ctx) {
    $line = $B.Line + 1
    switch ($B.GetType().Name) {
        'HeadingBlock' {
            $inl = ConvertFrom-WtMdInlines $B.Inline $Ctx
            $text = Get-WtMdInlineText $inl
            $Ctx.Headings.Add(@{ Level = $B.Level; Text = $text; Line = $line })
            return @{ T = 'heading'; Level = $B.Level; Inl = $inl; Text = $text; Line = $line }
        }
        'ParagraphBlock' { return @{ T = 'para'; Inl = (ConvertFrom-WtMdInlines $B.Inline $Ctx); Line = $line } }
        'ListBlock' { return ConvertFrom-WtMdList $B $Ctx }
        'QuoteBlock' { return ConvertFrom-WtMdQuote $B $Ctx }
        'MathBlock' { return @{ T = 'math'; Text = (Get-WtMdLines $B); Line = $line } }
        'FencedCodeBlock' { return @{ T = 'code'; Lang = ([string]$B.Info).Trim(); Text = (Get-WtMdLines $B); Line = $line } }
        'CodeBlock' { return @{ T = 'code'; Lang = ''; Text = (Get-WtMdLines $B); Line = $line } }
        'ThematicBreakBlock' { return @{ T = 'hr'; Line = $line } }
        'HtmlBlock' {
            $raw = Get-WtMdLines $B
            if ($raw.TrimStart().StartsWith('<!--')) { return $null }
            $text = [Net.WebUtility]::HtmlDecode(($raw -replace '<br\s*/?>', "`n" -replace '<[^>]+>', '')).Trim()
            if (-not $text) { return $null }
            return @{ T = 'html'; Text = $text; Line = $line }
        }
        'Table' { return ConvertFrom-WtMdTable $B $Ctx }
        'YamlFrontMatterBlock' { return ConvertFrom-WtMdFrontMatter (Get-WtMdLines $B) }
        'FootnoteGroup' {
            $items = foreach ($fn in $B) { @{ Order = $fn.Order; Blocks = (ConvertFrom-WtMdBlocks $fn $Ctx) } }
            return @{ T = 'footnotes'; Items = @($items); Line = $line }
        }
    }
    $null   # 링크 정의 등 보이지 않는 블록
}

function ConvertFrom-WtMdList($B, $Ctx) {
    $items = [Collections.Generic.List[object]]::new()
    $start = 1
    if ($B.IsOrdered) { [void][int]::TryParse([string]$B.OrderedStart, [ref]$start) }
    $gaps = $false
    foreach ($li in $B) {
        $blocks = ConvertFrom-WtMdBlocks $li $Ctx
        $task = $null
        if ($blocks.Count -and $blocks[0].T -eq 'para' -and $blocks[0].Inl.Count -and $blocks[0].Inl[0].T -eq 'task') {
            $task = [bool]$blocks[0].Inl[0].Checked
            $rest = @($blocks[0].Inl | Select-Object -Skip 1)
            if ($rest.Count -and $rest[0].T -eq 'text') { $rest[0].Text = $rest[0].Text.TrimStart() }
            $blocks[0].Inl = $rest
        }
        if ($B.IsOrdered -and $li.Order -ne $start + $items.Count) { $gaps = $true }
        $items.Add(@{ Task = $task; Blocks = $blocks; Line = $li.Line + 1; Order = $li.Order })
    }
    @{ T = 'list'; Ordered = [bool]$B.IsOrdered; Start = $start; Gaps = $gaps; Loose = [bool]$B.IsLoose; Items = $items.ToArray(); Line = $B.Line + 1 }
}

function ConvertFrom-WtMdQuote($B, $Ctx) {
    $blocks = ConvertFrom-WtMdBlocks $B $Ctx
    $first = $null
    foreach ($c in $B) { $first = $c; break }
    if (-not $first -or $first.GetType().Name -ne 'ParagraphBlock' -or -not $blocks.Count) {
        return @{ T = 'quote'; Blocks = $blocks; Line = $B.Line + 1 }
    }
    $start = $first.Span.Start
    $end = $Ctx.Src.IndexOf("`n", $start)
    $head = if ($end -lt 0) { $Ctx.Src.Substring($start) } else { $Ctx.Src.Substring($start, $end - $start) }
    $m = [regex]::Match($head, '^\[!([A-Za-z][\w-]*)\]([+-]?)')
    if (-not $m.Success) { return @{ T = 'quote'; Blocks = $blocks; Line = $B.Line + 1 } }

    $title = [Collections.Generic.List[object]]::new()
    $body = [Collections.Generic.List[object]]::new()
    $inBody = $false
    foreach ($x in $blocks[0].Inl) {
        if (-not $inBody -and $x.T -in 'soft', 'br') { $inBody = $true; continue }
        if ($inBody) { $body.Add($x) } else { $title.Add($x) }
    }
    if ($title.Count -and $title[0].T -eq 'text') { $title[0].Text = $title[0].Text -replace '^\s*\[![^\]]*\][+-]?\s*', '' }
    if ($title.Count -and $title[$title.Count - 1].T -eq 'text') { $title[$title.Count - 1].Text = $title[$title.Count - 1].Text.TrimEnd() }
    $title = @($title | Where-Object { -not ($_.T -eq 'text' -and -not $_.Text) })

    $raw = $m.Groups[1].Value.ToLowerInvariant()
    $info = $script:callouts[$raw]
    if (-not $info) { $info = $script:callouts['note'] }
    if (-not $title.Count) {
        $name = [Globalization.CultureInfo]::InvariantCulture.TextInfo.ToTitleCase($raw)
        $title = @(@{ T = 'text'; Text = $name })
    }
    $rest = [Collections.Generic.List[object]]::new()
    if ($body.Count) { $rest.Add(@{ T = 'para'; Inl = $body.ToArray(); Line = $blocks[0].Line + 1 }) }
    for ($i = 1; $i -lt $blocks.Count; $i++) { $rest.Add($blocks[$i]) }
    @{
        T = 'callout'; Kind = $info.Kind; Raw = $raw; Color = $info.Color; Icon = $info.Icon
        Title = $title; Fold = $m.Groups[2].Value; Blocks = $rest.ToArray(); Line = $B.Line + 1
    }
}

function ConvertFrom-WtMdTable($B, $Ctx) {
    $align = @(foreach ($cd in $B.ColumnDefinitions) {
            switch ([string]$cd.Alignment) { 'Left' { 'left' } 'Center' { 'center' } 'Right' { 'right' } default { '' } }
        })
    $rows = [Collections.Generic.List[object]]::new()
    $n = 0
    foreach ($row in $B) {
        $cells = [Collections.Generic.List[object]]::new()
        foreach ($cell in $row) { $cells.Add((ConvertFrom-WtMdBlocks $cell $Ctx)) }
        $rows.Add(@{ Header = [bool]$row.IsHeader; Cells = $cells.ToArray() })
        $n = [Math]::Max($n, $cells.Count)
    }
    if ($align.Count -gt $n) { $align = @($align | Select-Object -First $n) }
    @{ T = 'table'; Align = $align; Rows = $rows.ToArray(); Line = $B.Line + 1 }
}

function ConvertFrom-WtMdFrontMatter([string]$Raw) {
    $items = [Collections.Generic.List[object]]::new()
    $cur = $null
    foreach ($l in ($Raw -split "`n")) {
        if ($l -match '^\s*(---|\.\.\.)\s*$' -or -not $l.Trim() -or $l.TrimStart().StartsWith('#')) { continue }
        if ($l -match '^([^\s:#-][^:]*):\s*(.*)$') {
            $key = $Matches[1].Trim()
            $v = $Matches[2].Trim()
            if ($v -match '^\[(.*)\]$') { $v = (($Matches[1] -split ',') | ForEach-Object { $_.Trim().Trim('"', "'") }) -join ', ' }
            $cur = @{ Key = $key; Value = $v.Trim('"', "'") }
            $items.Add($cur)
        } elseif ($cur -and $l -match '^\s+-\s*(.*)$') {
            $v = $Matches[1].Trim().Trim('"', "'")
            $cur.Value = if ($cur.Value) { "$($cur.Value), $v" } else { $v }
        }
    }
    if (-not $items.Count) { return $null }
    @{ T = 'props'; Items = $items.ToArray(); Line = 1 }
}

$script:obsidianRe = [regex]::new(
    '%%[\s\S]*?%%|(?<embed>!)?\[\[(?<target>[^\[\]|\n]+?)(?:\|(?<alias>[^\[\]\n]*))?\]\]|(?<=^|[\s(\[])#(?<tag>[\p{L}\p{N}_/-]*[\p{L}_/-][\p{L}\p{N}_/-]*)',
    [Text.RegularExpressions.RegexOptions]'Multiline, Compiled')

function ConvertFrom-WtMdInlines($Container, $Ctx) {
    $out = [Collections.Generic.List[object]]::new()
    if ($null -eq $Container) { return , $out.ToArray() }
    $buf = [Text.StringBuilder]::new()
    foreach ($i in $Container) {
        $name = $i.GetType().Name
        if ($name -eq 'LiteralInline') { [void]$buf.Append($i.Content.ToString()); continue }
        if ($name -eq 'HtmlEntityInline') { [void]$buf.Append($i.Transcoded.ToString()); continue }
        if ($name -eq 'LineBreakInline' -and -not $i.IsHard) { [void]$buf.Append("`n"); continue }
        if ($name -eq 'HtmlInline') {
            if ([string]$i.Tag -match '^<br\s*/?>$') {
                Add-WtMdText $out $buf
                $out.Add(@{ T = 'br' })
            }
            continue
        }
        Add-WtMdText $out $buf
        $m = ConvertFrom-WtMdInline $i $Ctx
        if ($m) { $out.Add($m) }
    }
    Add-WtMdText $out $buf
    , $out.ToArray()
}

function ConvertFrom-WtMdInline($I, $Ctx) {
    switch ($I.GetType().Name) {
        'EmphasisInline' {
            $kind = switch ("$($I.DelimiterChar)$($I.DelimiterCount)") {
                { $_ -in '*1', '_1' } { 'em' }
                { $_ -in '*2', '_2' } { 'strong' }
                '~2' { 'del' }
                '~1' { 'sub' }
                '=2' { 'mark' }
                '^1' { 'sup' }
                '+2' { 'ins' }
                default { 'span' }
            }
            return @{ T = $kind; Inl = (ConvertFrom-WtMdInlines $I $Ctx) }
        }
        'CodeInline' { return @{ T = 'code'; Text = [string]$I.Content } }
        'LinkInline' {
            $inl = ConvertFrom-WtMdInlines $I $Ctx
            if ($I.IsImage) { return New-WtMdImageModel ([string]$I.Url) (Get-WtMdInlineText $inl) }
            return New-WtMdLinkModel ([string]$I.Url) $inl ([string]$I.Title)
        }
        'AutolinkInline' {
            $url = if ($I.IsEmail) { "mailto:$($I.Url)" } else { [string]$I.Url }
            return New-WtMdLinkModel $url @(@{ T = 'text'; Text = [string]$I.Url })
        }
        'LineBreakInline' { return @{ T = 'br' } }
        'FootnoteLink' { return @{ T = $(if ($I.IsBackLink) { 'fnback' } else { 'fn' }); Order = $I.Footnote.Order } }
        'MathInline' { return @{ T = 'math'; Text = $I.Content.ToString() } }
        'TaskList' { return @{ T = 'task'; Checked = [bool]$I.Checked } }
    }
    if ($I -is [Markdig.Syntax.Inlines.ContainerInline]) { return @{ T = 'span'; Inl = (ConvertFrom-WtMdInlines $I $Ctx) } }
    @{ T = 'text'; Text = $I.ToString() }
}

function Add-WtMdText($Out, [Text.StringBuilder]$Buf) {
    if (-not $Buf.Length) { return }
    $text = $Buf.ToString()
    [void]$Buf.Clear()
    $pos = 0
    foreach ($m in $script:obsidianRe.Matches($text)) {
        if ($m.Index -gt $pos) { Add-WtMdPlain $Out $text.Substring($pos, $m.Index - $pos) }
        $pos = $m.Index + $m.Length
        if ($m.Groups['tag'].Success) {
            $Out.Add(@{ T = 'tag'; Text = $m.Groups['tag'].Value })
        } elseif ($m.Groups['target'].Success) {
            $target = $m.Groups['target'].Value.Trim()
            $alias = if ($m.Groups['alias'].Success) { $m.Groups['alias'].Value.Trim() } else { '' }
            $isImage = $script:imageExt -contains [IO.Path]::GetExtension($target).ToLowerInvariant()
            if ($m.Groups['embed'].Success -and $isImage) {
                $Out.Add((New-WtMdImageModel $target $(if ($alias) { "$target|$alias" } else { $target })))
                continue
            }
            $show = if ($alias) { $alias } elseif ($target.StartsWith('#')) { $target.Substring(1) } else { $target -replace '#', ' › ' }
            $kind = if ($target.StartsWith('#')) { 'anchor' } else { 'wiki' }
            $Out.Add(@{ T = 'link'; Kind = $kind; Target = $target.TrimStart('#'); Url = $target; Title = ''; Inl = @(@{ T = 'text'; Text = $show }) })
        }
    }
    if ($pos -lt $text.Length) { Add-WtMdPlain $Out $text.Substring($pos) }
}

function Add-WtMdPlain($Out, [string]$Text) {
    $parts = $Text -split "`n"
    for ($i = 0; $i -lt $parts.Count; $i++) {
        if ($i -gt 0) { $Out.Add(@{ T = 'soft' }) }
        if ($parts[$i]) { $Out.Add(@{ T = 'text'; Text = $parts[$i] }) }
    }
}

function Get-WtMdLinkKind([string]$Url) {
    if ($Url.StartsWith('#')) { return 'anchor' }
    if ($Url -match '^[A-Za-z]:[\\/]|^\\\\|^//|^file:') { return 'file' }   # //서버/공유: 메모 편집기가 UNC를 슬래시로 쓴다
    if ($Url -match '^[A-Za-z][A-Za-z0-9+.-]+:') { return 'url' }
    if ($Url -match '^www\.') { return 'url' }
    'file'
}

function New-WtMdLinkModel([string]$Url, $Inl, [string]$Title = '') {
    $kind = Get-WtMdLinkKind $Url
    $target = switch ($kind) {
        'anchor' { [uri]::UnescapeDataString($Url.Substring(1)) }
        'file' { [uri]::UnescapeDataString($Url) }
        default { if ($Url -match '^www\.') { "https://$Url" } else { $Url } }
    }
    if (-not @($Inl).Count) { $Inl = @(@{ T = 'text'; Text = $Url }) }
    @{ T = 'link'; Kind = $kind; Target = $target; Url = $Url; Title = $Title; Inl = @($Inl) }
}

function New-WtMdImageModel([string]$Url, [string]$Alt) {
    $width = 0
    if ($Alt -match '^(.*?)\|(\d+)(?:x\d+)?$') { $Alt = $Matches[1]; $width = [int]$Matches[2] }
    @{ T = 'image'; Url = $Url; Alt = $Alt; Width = $width }
}

function Get-WtMdInlineText($Inl) {
    $sb = [Text.StringBuilder]::new()
    foreach ($x in @($Inl)) {
        if ($null -eq $x) { continue }
        switch ($x.T) {
            { $_ -in 'text', 'code', 'math' } { [void]$sb.Append($x.Text) }
            'tag' { [void]$sb.Append('#' + $x.Text) }
            { $_ -in 'soft', 'br' } { [void]$sb.Append(' ') }
            'image' { [void]$sb.Append($x.Alt) }
            default { if ($x.Inl) { [void]$sb.Append((Get-WtMdInlineText $x.Inl)) } }
        }
    }
    $sb.ToString()
}

function Get-WtMdBlocksText($Blocks) {
    (@($Blocks) | ForEach-Object { if ($_.Inl) { Get-WtMdInlineText $_.Inl } elseif ($_.Text) { $_.Text } }) -join ' '
}

function Get-WtMdAnchorKey([string]$Text) { ($Text.ToLowerInvariant() -replace '[^\p{L}\p{N}]', '') }

$script:snippetReOptions = [Text.RegularExpressions.RegexOptions]'IgnoreCase, Compiled'
$script:snippetRe = @{
    Frontmatter = [regex]::new('\A---\n[\s\S]*?\n---(\n|\z)', $script:snippetReOptions)
    Comment     = [regex]::new('%%[\s\S]*?%%', $script:snippetReOptions)
    Fence       = [regex]::new('^(```|~~~)', $script:snippetReOptions)
    TableRule   = [regex]::new('^\|?\s*:?-+:?\s*(\|\s*:?-+:?\s*)*\|?$', $script:snippetReOptions)
    Hr          = [regex]::new('^([*_]\s*){3,}$', $script:snippetReOptions)
    Quote       = [regex]::new('^(>\s*)+', $script:snippetReOptions)
    Callout     = [regex]::new('^\[![\w-]+\][+-]?\s*', $script:snippetReOptions)
    Heading     = [regex]::new('^#{1,6}\s+', $script:snippetReOptions)
    FootnoteDef = [regex]::new('^\[\^[^\]]+\]:\s*', $script:snippetReOptions)
    ListMarker  = [regex]::new('^([-*+]|\d+[.)])\s+(\[[ xX]\]\s+)?', $script:snippetReOptions)
    WikiEmbed   = [regex]::new('!\[\[[^\]]*\]\]', $script:snippetReOptions)
    WikiAlias   = [regex]::new('\[\[([^\]|]+)\|([^\]]+)\]\]', $script:snippetReOptions)
    WikiLink    = [regex]::new('\[\[#?([^\]]+)\]\]', $script:snippetReOptions)
    MdImage     = [regex]::new('!\[([^\]]*)\]\([^)]*\)', $script:snippetReOptions)
    MdLink      = [regex]::new('\[([^\]]*)\]\([^)]*\)', $script:snippetReOptions)
    FootnoteRef = [regex]::new('\[\^[^\]]+\]', $script:snippetReOptions)
    EmphStrong  = [regex]::new('(\*\*|__|~~|==)(.+?)\1', $script:snippetReOptions)
    EmphItalic  = [regex]::new('(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])', $script:snippetReOptions)
    InlineCode  = [regex]::new('`([^`]*)`', $script:snippetReOptions)
    HtmlTag     = [regex]::new('<[^>]+>', $script:snippetReOptions)
    TablePipe   = [regex]::new('\s*\|\s*', $script:snippetReOptions)
    MultiSpace  = [regex]::new('\s{3,}', $script:snippetReOptions)
}

<#
목록 한 줄 요약용: 마크다운 기호를 떼고 줄을 ' · '로 잇는다. 전체를 읽지 않고 줄 단위로 빠르게 처리한다.
#>
function Get-WtMarkdownSnippet([AllowEmptyString()][string]$Text, [int]$MaxLength = 300) {
    if (-not $Text) { return '' }
    $re = $script:snippetRe
    $t = $Text.Replace("`r", '')
    $t = $re.Frontmatter.Replace($t, '')
    $t = $re.Comment.Replace($t, '')
    $length = 0
    $lines = foreach ($line in $t.Split([char]"`n")) {
        $l = $line.Trim()
        if (-not $l) { continue }
        if ($re.Fence.IsMatch($l)) { continue }
        if ($l.Contains('-') -and $re.TableRule.IsMatch($l)) { continue }   # 표 구분 줄 · 가로줄
        if ($re.Hr.IsMatch($l)) { continue }
        $l = $re.Quote.Replace($l, '')
        $l = $re.Callout.Replace($l, '')
        $l = $re.Heading.Replace($l, '')
        $l = $re.FootnoteDef.Replace($l, '')
        $l = $re.ListMarker.Replace($l, '')
        $l = $re.WikiLink.Replace($re.WikiAlias.Replace($re.WikiEmbed.Replace($l, ''), '$2'), '$1')
        $l = $re.FootnoteRef.Replace($re.MdLink.Replace($re.MdImage.Replace($l, ''), '$1'), '')
        $l = $re.InlineCode.Replace($re.EmphItalic.Replace($re.EmphStrong.Replace($l, '$2'), '$1'), '$1')
        $l = [Net.WebUtility]::HtmlDecode($re.HtmlTag.Replace($l, ' '))
        if ($l.StartsWith('|')) { $l = $re.TablePipe.Replace($l.Trim('|'), '  ') }
        $l = $re.MultiSpace.Replace($l, '  ').Trim()
        if ($l) {
            $l
            $length += $l.Length + 3   # 줄 사이의 ' · '까지 센다
            if ($MaxLength -ge 0 -and $length - 3 -ge $MaxLength) { break }
        }
    }
    $s = @($lines) -join ' · '
    if ($s.Length -gt $MaxLength) { $s = $s.Substring(0, $MaxLength) }
    $s
}

# ---- 모델 → WPF
<#
마크다운 보기 요소(읽기 전용 RichTextBox)를 만든다. 글은 Set-WtMarkdownText로 넣는다.
  -Scroll            스스로 스크롤한다 (남는 높이를 채우는 자리). 없으면 글 높이만큼 커진다 (바깥이 스크롤하는 자리)
  -OnLink            { param($link) ... $true } 링크 · 위키 링크 · 태그를 눌렀을 때. 이게 있으면 #태그도 누를 수 있게 그린다
  -OnTask            { param($line) ... } 할 일 체크 표시를 눌렀을 때 (그 항목의 원문 줄 번호). 없으면 체크 표시는 누를 수 없다
  -BaseDir           상대 경로의 기준 폴더
  -StrictLineBreaks  줄바꿈 한 번은 이어 붙인다 (표준 마크다운). 없으면 Obsidian 기본값처럼 줄을 바꾼다
#>
function New-WtMarkdownView {
    param([switch]$Scroll, [scriptblock]$OnLink, [scriptblock]$OnTask, [string]$BaseDir = '', [switch]$StrictLineBreaks)
    $v = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $v 'Md.View'
    $v.IsReadOnly = $true
    $v.IsDocumentEnabled = $true
    $v.VerticalScrollBarVisibility = if ($Scroll) { 'Auto' } else { 'Disabled' }
    $v.Tag = @{
        Text = ''; BaseDir = $BaseDir; OnLink = $OnLink; OnTask = $OnTask; Strict = [bool]$StrictLineBreaks
        Anchors = @{}; HeadingBlocks = @{}; Remeasure = $false; Error = $null; ListDepth = 0
        Images = [Collections.Generic.List[object]]::new()   # 이번에 그리면서 읽기 시작한 그림 (끝내기 전에 잠깐 기다린다)
        TableFocus = $true     # 표 칸 안쪽 상자가 포커스를 받는가 (New-WtMdTableBox). 그린 뒤 바꾸면 다음에 그리는 표부터
        SelectionBox = $null   # Select-WtMarkdownRange가 마지막으로 고른 상자 (보기 또는 표 칸)
        Tables = [Collections.Generic.List[object]]::new()   # 고를 수 있는 표 칸 블록 (TableFocus일 때만 모음, 선택 색 맞추기)
        Drag = $null           # 끌어 고르기: @{ Anchor = 누른 자리; Cross = 표 경계를 넘었나 }
        TableKey = $null       # { param($holder) 키 } 표마다 가로 위치를 기억할 때 (메모 편집 보기). 없으면 기억하지 않음
        TableScroll = @{}      # 키 → 가로 위치
    }
    for ($i = $script:views.Count - 1; $i -ge 0; $i--) { if (-not $script:views[$i].IsAlive) { $script:views.RemoveAt($i) } }
    $script:views.Add([WeakReference]::new($v))
    $v.Add_SizeChanged({ param($s, $e) if ($e.WidthChanged) { Set-WtDocumentTablesLayout $s } })
    $v.AddHandler([Windows.Controls.ScrollViewer]::ScrollChangedEvent, [Windows.Controls.ScrollChangedEventHandler]{
        param($s, $e)
        if ($e.ViewportWidthChange -ne 0 -and [object]::ReferenceEquals($e.OriginalSource, (Get-WtVisualChild $s ([Windows.Controls.ScrollViewer])))) { Set-WtDocumentTablesLayout $s }
    })
    [Windows.Input.CommandManager]::AddPreviewExecutedHandler($v, [Windows.Input.ExecutedRoutedEventHandler]{ param($s, $e) Invoke-WtMdCopy $s $e })
    $v.Add_SelectionChanged({ param($s, $e) if ([object]::ReferenceEquals($e.OriginalSource, $s)) { Sync-WtMdTableSelection $s } })
    $v.Add_PreviewMouseLeftButtonDown({ param($s, $e) Start-WtMdDrag $s $e })
    $v.AddHandler([Windows.UIElement]::MouseMoveEvent, [Windows.Input.MouseEventHandler]{ param($s, $e) Update-WtMdDrag $s $e }, $true)
    $v.AddHandler([Windows.UIElement]::MouseLeftButtonUpEvent, [Windows.Input.MouseButtonEventHandler]{ param($s, $e) Stop-WtMdDrag $s }, $true)
    $v
}

function Set-WtMarkdownText {
    param([Parameter(Mandatory)]$View, [AllowEmptyString()][string]$Text, [string]$BaseDir)
    $st = $View.Tag
    $st.Text = [string]$Text
    if ($PSBoundParameters.ContainsKey('BaseDir')) { $st.BaseDir = $BaseDir }
    $st.Anchors = @{}
    $st.HeadingBlocks = @{}
    $st.Remeasure = $false
    $st.Error = $null
    $st.ListDepth = 0
    $st.SelectionBox = $null
    $st.Tables.Clear(); $st.Drag = $null
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    try {
        $model = ConvertTo-WtMarkdownModel $st.Text
        foreach ($b in $model.Blocks) { Add-WtMdBlock $doc.Blocks $b $st }
        Set-WtMdEdgeMargins $doc.Blocks
    } catch {
        $st.Error = $_
        $doc.Blocks.Clear()
        $p = New-WtMdPara 'Md.P'
        $warn = New-WtMdRun "마크다운을 그리지 못해 원문을 보여 줍니다. $($_.Exception.Message)"
        Set-WtResource $warn 'Foreground' 'B.Danger'
        $p.Inlines.Add($warn)
        $doc.Blocks.Add($p)
        $raw = New-WtMdPara 'Md.CodeText'
        $raw.Inlines.Add((New-WtMdRun $st.Text))
        $doc.Blocks.Add($raw)
    }
    Wait-WtMdImages $st
    $View.Document = $doc
}

function Wait-WtMdImages($St) {
    if ($null -eq $St.Images -or -not $St.Images.Count) { return }
    $boxes = @($St.Images)
    $St.Images.Clear()
    $watch = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $done = [Collections.Generic.List[object]]::new()
        $waitFor = $null
        foreach ($b in $boxes) {
            $w = $b.Tag.Work
            if (-not $w -or $w.Finished) { continue }
            if ($w.Handle.IsCompleted) { $done.Add($w) }
            elseif (-not $waitFor -and -not $script:imageSlowKeys.Contains($w.Key)) { $waitFor = $w }
        }
        if ($done.Count) { [void](Wait-WtWork $done.ToArray() -Milliseconds 1); continue }
        $left = $script:imageWaitMs - $watch.ElapsedMilliseconds
        if ($left -le 0 -or -not $waitFor) { break }
        [void](Wait-WtWork $waitFor -Milliseconds $left)
    }
    foreach ($b in $boxes) {
        $w = $b.Tag.Work
        if ($w -and -not $w.Finished) { [void]$script:imageSlowKeys.Add($w.Key) }
        if (-not $b.Child) { Set-WtMdImageNote $b 'loading' }   # 아직 못 읽은 그림 (읽기 전 자리는 비워 두었다)
    }
}

function Start-WtMdImageReads {
    for ($i = $script:imageActive.Count - 1; $i -ge 0; $i--) {
        if ($script:imageActive[$i].Finished -or $script:imageActive[$i].State -ne 'running') { $script:imageActive.RemoveAt($i) }
    }
    while ($script:imageActive.Count -lt $script:imageParallel -and $script:imageQueue.Count) {
        $box = $script:imageQueue[0]
        $script:imageQueue.RemoveAt(0)
        $key = Get-WtPathKey $box.Tag.Path
        if (Test-WtWorkStuck $key) { Set-WtMdImageNote $box 'slow'; continue }
        try {
            $box.Tag.Work = Start-WtWork -Call (& $script:imageCall $box.Tag.Path) -Key $key -TimeoutMs $script:imageTimeoutMs -Context $box `
                -OnDone { param($w) Complete-WtMdImageRead $w }
            $script:imageActive.Add($box.Tag.Work)
        } catch { Set-WtMdImageNote $box 'error' $_.Exception.Message }
    }
}

function Complete-WtMdImageRead($Work) {
    if ($Work.State -eq 'done') { [void]$script:imageSlowKeys.Remove($Work.Key) }
    try { Set-WtMdImageResult $Work }
    catch { Set-WtMdImageNote $Work.Context 'error' $_.Exception.Message }
    finally { Start-WtMdImageReads }
}

function New-WtMarkdownUnitSection {
    param([Parameter(Mandatory)]$View, [Parameter(Mandatory)]$Unit)
    $st = $View.Tag
    $sec = [Windows.Documents.Section]::new()
    $sec.Tag = $Unit
    try {
        $model = Get-WtMdUnitModel $Unit
        if ($Unit.Kind -eq 'raw' -or -not $model) {
            $p = New-WtMdPara 'Md.Raw'
            $parts = $Unit.Text -split "`n"
            for ($i = 0; $i -lt $parts.Count; $i++) {
                if ($i) { $p.Inlines.Add([Windows.Documents.LineBreak]::new()) }
                if ($parts[$i]) { $p.Inlines.Add((New-WtMdRun $parts[$i])) }
            }
            $sec.Blocks.Add($p)
            return $sec
        }
        $st.ListDepth = [int]$Unit.Depth
        $st.ParentNumber = $Unit.ParentNumber
        try { Add-WtMdBlock $sec.Blocks $model $st } finally { $st.ListDepth = 0; $st.ParentNumber = ''; Wait-WtMdImages $st }
        if ($Unit.Kind -eq 'list-item') {
            $list = $sec.Blocks.FirstBlock
            if ($list -is [Windows.Documents.List]) {
                $li = $list.ListItems.FirstListItem
                $gap = if ($li) { $li.Margin.Bottom } else { 0 }
                $bottom = if ($Unit.Last) { $list.Margin.Bottom } else { $gap }
                $list.Margin = [Windows.Thickness]::new($list.Padding.Left * $Unit.Depth, 0, 0, $bottom)
                if ($li) { $li.Margin = [Windows.Thickness]::new(0) }
            }
        }
    } catch {
        $sec.Blocks.Clear()
        $p = New-WtMdPara 'Md.Raw'
        $p.Inlines.Add((New-WtMdRun $Unit.Text))
        $sec.Blocks.Add($p)
    }
    $sec
}

function New-WtMarkdownItemMarker {
    $v = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $v 'Md.View'
    $v.IsReadOnly = $true; $v.Focusable = $false; $v.IsTabStop = $false; $v.IsHitTestVisible = $false
    $v.VerticalScrollBarVisibility = 'Disabled'; $v.VerticalAlignment = 'Top'
    $v.IsUndoEnabled = $false
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    $list = [Windows.Documents.List]::new()
    Set-WtMdStyle $list 'Md.List'
    $item = [Windows.Documents.ListItem]::new()
    $para = New-WtMdPara 'Md.PTight'
    $item.Blocks.Add($para); $list.ListItems.Add($item); $doc.Blocks.Add($list)
    $v.Document = $doc
    $v.Tag = @{ List = $list; Para = $para; Key = '' }
    $v
}

function Set-WtMarkdownItemMarker {
    param([Parameter(Mandatory)]$Marker, [Parameter(Mandatory)]$From, $Task = $null)
    $src = $From.Blocks.FirstBlock
    if ($src -isnot [Windows.Documents.List]) { return $null }
    $st = $Marker.Tag
    $list = $st.List
    $taskKey = if ($null -eq $Task) { '' } else { [string][bool]$Task }
    $number = [string]$src.Tag
    $key = '{0}|{1}|{2}|{3}|{4}' -f $src.MarkerStyle, $src.StartIndex, $src.Margin.Left, $taskKey, $number
    if ($st.Key -cne $key) {
        $st.Key = $key
        $list.MarkerStyle = $src.MarkerStyle
        $list.StartIndex = $src.StartIndex
        $list.Margin = [Windows.Thickness]::new($src.Margin.Left, 0, 0, 0)
        Set-WtMdMarkerSize $list
        $st.Para.Inlines.Clear()
        if ($number) { $st.Para.Inlines.Add((New-WtMdRun $number)) }
        if ($null -ne $Task) {
            $st.Para.Inlines.Add((New-WtMdTaskBox ([bool]$Task)))
            $st.Para.Inlines.Add((New-WtMdRun '  '))
        }
    }
    $left = $src.Margin.Left + $src.Padding.Left
    $lead = 0.0
    if ($number) { $left += Get-WtMdTaskLeadWidth $Marker $number }
    if ($null -ne $Task) { $lead = Get-WtMdTaskLeadWidth $Marker }
    @{ Left = $left + $lead; Bottom = $src.Margin.Bottom; Lead = $lead }
}

$script:taskLead = @{ Key = ''; Width = 0.0 }
function Get-WtMdTaskLeadWidth($Element, [string]$Number = '') {
    $ui = $Element.TryFindResource('Font.UI'); $icon = $Element.TryFindResource('Font.Icon'); $size = $Element.TryFindResource('F.Memo.Body')
    if (-not $ui -or -not $icon -or -not $size) { return 0.0 }
    $mode = [Windows.Media.TextOptions]::GetTextFormattingMode($Element)
    $dip = [Windows.Media.VisualTreeHelper]::GetDpi($Element).PixelsPerDip
    $box = New-WtMdTaskBox $false
    $key = '{0}|{1}|{2}|{3}|{4}|{5}' -f $ui, $icon, $size, $box.FontSize, $mode, $dip
    if (-not $Number -and $script:taskLead.Key -ceq $key) { return $script:taskLead.Width }
    $culture = [Globalization.CultureInfo]::CurrentUICulture
    $brush = [Windows.Media.Brushes]::Black
    $measure = {
        param([string]$Text, $Family, [double]$Size)
        $face = [Windows.Media.Typeface]::new($Family, [Windows.FontStyles]::Normal, [Windows.FontWeights]::Normal, [Windows.FontStretches]::Normal)
        [Windows.Media.FormattedText]::new($Text, $culture, [Windows.FlowDirection]::LeftToRight, $face, $Size, $brush, $null, $mode, $dip).WidthIncludingTrailingWhitespace
    }
    if ($Number) { return (& $measure $Number $ui ([double]$size)) }
    $width = (& $measure $box.Text $icon ([double]$box.FontSize)) + (& $measure '  ' $ui ([double]$size))
    $script:taskLead = @{ Key = $key; Width = $width }
    $width
}

function Get-WtMarkdownHeadings([AllowEmptyString()][string]$Text) { (ConvertTo-WtMarkdownModel $Text).Headings }

function Set-WtMdStyle($Element, [string]$Key) {
    $style = (Get-WtStyleDictionary Editor)[$Key]
    if (-not $style) { throw "Ui.psm1에 스타일 '$Key'가 없습니다." }
    $Element.Style = $style
}

function New-WtMdRun([string]$Text) { [Windows.Documents.Run]::new($Text) }

function New-WtMdPara([string]$Style) {
    $p = [Windows.Documents.Paragraph]::new()
    Set-WtMdStyle $p $Style
    $p
}

function New-WtMdIconRun([int]$Code) {
    $r = New-WtMdRun ([string][char]$Code)
    Set-WtResource $r 'FontFamily' 'Font.Icon'
    $r
}

function Set-WtMdEdgeMargins($Blocks) {
    $first = $Blocks.FirstBlock
    $last = $Blocks.LastBlock
    if ($first) { $m = $first.Margin; $first.Margin = [Windows.Thickness]::new($m.Left, 0, $m.Right, $m.Bottom) }
    if ($last) { $m = $last.Margin; $last.Margin = [Windows.Thickness]::new($m.Left, $m.Top, $m.Right, 0) }
}

function Add-WtMdBlock($Blocks, $B, $St, [bool]$Tight = $false) {
    switch ($B.T) {
        'heading' {
            $p = New-WtMdPara "Md.H$([Math]::Min([int]$B.Level, 6))"
            Add-WtMdInlines $p.Inlines $B.Inl $St
            $key = Get-WtMdAnchorKey $B.Text
            if ($key -and -not $St.Anchors.ContainsKey($key)) { $St.Anchors[$key] = $p }
            if ($St.HeadingBlocks -is [hashtable]) { $St.HeadingBlocks[[int]$B.Line] = $p }
            $Blocks.Add($p)
        }
        'para' {
            $style = if ($Tight) { 'Md.PTight' } else { 'Md.P' }
            if (@($B.Inl).Count -eq 1 -and $B.Inl[0].T -eq 'image') {
                $img = New-WtMdImage $B.Inl[0] $St
                if ($img) {
                    $c = [Windows.Documents.BlockUIContainer]::new($img)
                    Set-WtMdStyle $c $(if ($Tight) { 'Md.FigureTight' } else { 'Md.Figure' })
                    $Blocks.Add($c)
                    return
                }
            }
            $p = New-WtMdPara $style
            if (-not $Tight -and $St.ParagraphMargin) { $p.Margin = $St.ParagraphMargin }
            Add-WtMdInlines $p.Inlines $B.Inl $St
            $Blocks.Add($p)
        }
        'html' {
            $p = New-WtMdPara $(if ($Tight) { 'Md.PTight' } else { 'Md.P' })
            Add-WtMdInlines $p.Inlines @(Get-WtMdPlainInlines $B.Text) $St
            $Blocks.Add($p)
        }
        'list' { $Blocks.Add((New-WtMdList $B $St $Tight)) }
        'quote' {
            $s = [Windows.Documents.Section]::new()
            Set-WtMdStyle $s 'Md.Quote'
            foreach ($c in $B.Blocks) { Add-WtMdBlock $s.Blocks $c $St }
            Set-WtMdEdgeMargins $s.Blocks
            $Blocks.Add($s)
        }
        'callout' { $Blocks.Add((New-WtMdCallout $B $St)) }
        'code' { $Blocks.Add((New-WtMdCode $B $St)) }
        'math' {
            $p = New-WtMdPara 'Md.Math'
            $p.Inlines.Add((New-WtMdRun $B.Text))
            $Blocks.Add($p)
        }
        'hr' {
            $line = [Windows.Controls.Border]::new()
            Set-WtMdStyle $line 'Divider'
            $c = [Windows.Documents.BlockUIContainer]::new($line)
            Set-WtMdStyle $c 'Md.Hr'
            $Blocks.Add($c)
        }
        'table' { $Blocks.Add((New-WtMdTable $B $St)) }
        'props' { $Blocks.Add((New-WtMdProps $B $St)) }
        'footnotes' {
            $s = [Windows.Documents.Section]::new()
            Set-WtMdStyle $s 'Md.Footnotes'
            foreach ($it in $B.Items) {
                $before = $s.Blocks.Count
                foreach ($c in $it.Blocks) { Add-WtMdBlock $s.Blocks $c $St $true }
                $p = $s.Blocks | Select-Object -Skip $before -First 1
                if ($p -is [Windows.Documents.Paragraph]) {
                    $n = New-WtMdRun "$($it.Order). "
                    if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $n) } else { $p.Inlines.Add($n) }
                    $St.Anchors[(Get-WtMdAnchorKey "fn:$($it.Order)")] = $p
                }
            }
            $Blocks.Add($s)
        }
    }
}

function Get-WtMdPlainInlines([string]$Text) {
    $out = [Collections.Generic.List[object]]::new()
    Add-WtMdPlain $out $Text
    $out.ToArray()
}

function Add-WtMdInlines($Inlines, $Items, $St) {
    foreach ($x in @($Items)) {
        if ($null -eq $x) { continue }
        $el = New-WtMdInline $x $St
        foreach ($e in @($el)) { if ($e) { $Inlines.Add($e) } }
    }
}

function New-WtMdSpan($Items, $St) {
    $s = [Windows.Documents.Span]::new()
    Add-WtMdInlines $s.Inlines $Items $St
    $s
}

function New-WtMdInline($X, $St) {
    switch ($X.T) {
        'text' { return New-WtMdRun $X.Text }
        'soft' { if ($St.Strict) { return New-WtMdRun ' ' } else { return [Windows.Documents.LineBreak]::new() } }
        'br' { return [Windows.Documents.LineBreak]::new() }
        'em' { $s = New-WtMdSpan $X.Inl $St; $s.FontStyle = 'Italic'; return $s }
        'strong' { $s = New-WtMdSpan $X.Inl $St; $s.FontWeight = 'Bold'; return $s }
        'del' { $s = New-WtMdSpan $X.Inl $St; $s.TextDecorations = [Windows.TextDecorations]::Strikethrough; return $s }
        'ins' { $s = New-WtMdSpan $X.Inl $St; $s.TextDecorations = [Windows.TextDecorations]::Underline; return $s }
        'mark' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Mark'; return $s }
        'sup' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Sup'; return $s }
        'sub' { $s = New-WtMdSpan $X.Inl $St; Set-WtMdStyle $s 'Md.Sub'; return $s }
        'span' { return New-WtMdSpan $X.Inl $St }
        'code' { $r = New-WtMdRun $X.Text; Set-WtMdStyle $r 'Md.InlineCode'; return $r }
        'math' { $r = New-WtMdRun $X.Text; Set-WtMdStyle $r 'Md.InlineCode'; return $r }
        'task' { return New-WtMdTaskBox $X.Checked }
        'link' {
            if ($X.Kind -eq 'anchor' -and $X.Target -match '^\^') { return New-WtMdSpan $X.Inl $St }   # 블록 참조는 아직 없음
            $h = New-WtMdHyperlink @{ Kind = $X.Kind; Target = $X.Target; Text = (Get-WtMdInlineText $X.Inl) } $St
            $where = $X.Target
            if ($X.Kind -eq 'file') {
                $where = Resolve-WtMdPath $X.Target $St.BaseDir
                if (-not $where) { $where = $X.Target.Replace('/', '\') }
                $h.Inlines.Add((New-WtMdIconRun $(if (Test-WtMdFolderLike $where) { 0xE8B7 } else { 0xE8A5 })))
                $h.Inlines.Add((New-WtMdRun ' '))
            }
            Add-WtMdInlines $h.Inlines $X.Inl $St
            $tip = if ($X.Title) { "$($X.Title)`n$where" } else { $where }
            if ($X.Kind -eq 'wiki') { $tip = "문서: $($X.Target)" }
            $h.ToolTip = $tip
            return $h
        }
        'tag' {
            if ($St.OnLink) {
                $h = New-WtMdHyperlink @{ Kind = 'tag'; Target = $X.Text; Text = "#$($X.Text)" } $St
                Set-WtMdStyle $h 'Md.TagLink'
                $h.Inlines.Add((New-WtMdRun "#$($X.Text)"))
                $h.ToolTip = "#$($X.Text) 찾기"
                return $h
            }
            $s = [Windows.Documents.Span]::new()
            Set-WtMdStyle $s 'Md.Tag'
            $s.Inlines.Add((New-WtMdRun "#$($X.Text)"))
            return $s
        }
        'image' {
            $img = New-WtMdImage $X $St -Inline
            if ($img) { return [Windows.Documents.InlineUIContainer]::new($img) }
            $label = if ($X.Alt) { $X.Alt } else { $X.Url }
            $kind = Get-WtMdLinkKind $X.Url
            $h = New-WtMdHyperlink @{ Kind = $(if ($kind -eq 'anchor') { 'wiki' } else { $kind }); Target = $X.Url; Text = $label } $St
            $icon = New-WtMdIconRun 0xE91B
            $h.Inlines.Add($icon)
            $h.Inlines.Add((New-WtMdRun " $label"))
            $h.ToolTip = "그림: $($X.Url)"
            return $h
        }
        'fn' {
            $h = New-WtMdHyperlink @{ Kind = 'anchor'; Target = "fn:$($X.Order)"; Text = "$($X.Order)" } $St
            Set-WtMdStyle $h 'Md.FnRef'
            $h.Inlines.Add((New-WtMdRun "[$($X.Order)]"))
            $key = Get-WtMdAnchorKey "fnref:$($X.Order)"
            if (-not $St.Anchors.ContainsKey($key)) { $St.Anchors[$key] = $h }
            return $h
        }
        'fnback' {
            $h = New-WtMdHyperlink @{ Kind = 'anchor'; Target = "fnref:$($X.Order)"; Text = '↩' } $St
            $h.Inlines.Add((New-WtMdRun ' ↩'))
            $h.ToolTip = '본문으로'
            return $h
        }
    }
    $null
}

function New-WtMdTaskBox([bool]$Checked) {
    $r = New-WtMdIconRun $(if ($Checked) { 0xE73D } else { 0xE739 })
    Set-WtMdStyle $r $(if ($Checked) { 'Md.TaskBox.Done' } else { 'Md.TaskBox' })
    $r
}

function New-WtMdTaskLink($Box, [int]$Line, $St) {
    $h = [Windows.Documents.Hyperlink]::new($Box)
    Set-WtMdStyle $h 'Md.TaskLink'
    $h.ToolTip = '완료 표시 / 해제'
    $h.Tag = @{ Line = $Line; State = $St }
    $h.Add_Click({
            param($s, $e)
            try { [void](& $s.Tag.State.OnTask $s.Tag.Line $s) } catch { Show-WtError $_ '할 일 표시' }
        })
    $h
}

function New-WtMdHyperlink($Link, $St) {
    $h = [Windows.Documents.Hyperlink]::new()
    Set-WtMdStyle $h 'Md.Link'
    $h.Tag = @{ Link = $Link; State = $St }
    $h.Add_Click({
            param($s, $e)
            try { Invoke-WtMarkdownLink $s.Tag.State $s.Tag.Link } catch { Show-WtError $_ '링크 열기' }
        })
    $h
}

<#
링크를 눌렀을 때. 같은 문서 안(제목 · 각주)은 그 자리로 스크롤한다.
그 밖에는 -OnLink를 먼저 부르고, 처리하지 않았으면 기본 동작:
  url  http · https · mailto만 기본 브라우저 · 메일 프로그램으로 연다
  file 폴더는 탐색기로, 문서 · 그림은 기본 프로그램으로 연다. 실행 파일 · 스크립트는 열지 않고 탐색기에서 그 파일을 보여 준다
       있는지 · 폴더인지 확인과 열기는 화면 밖에서 한다 (core\Work.psm1 Open-WtPath). 응답 없는 공유 폴더에서도 화면이 멈추지 않는다
  wiki 연결할 곳을 모른다고 알린다 (메모 · 문서 화면이 -OnLink로 처리한다)
#>
function Invoke-WtMarkdownLink($St, $Link) {
    if ($Link.Kind -eq 'anchor') {
        $el = $St.Anchors[(Get-WtMdAnchorKey $Link.Target)]
        if ($el) { $el.BringIntoView() }
        return
    }
    if ($St.OnLink) {
        $handled = & $St.OnLink $Link $St | Select-Object -Last 1
        if ($handled -eq $true) { return }
    }
    switch ($Link.Kind) {
        'url' {
            if ($Link.Target -match '^(?i)(https?|mailto):') { Start-Process $Link.Target }
            else { Show-WtMessage "이 주소는 열지 않습니다.`n$($Link.Target)" }
        }
        'file' {
            $path = Resolve-WtMdPath $Link.Target $St.BaseDir
            if (-not $path) { Show-WtMessage "파일을 찾지 못했습니다.`n$($Link.Target)"; return }
            Open-WtPath $path -OpenTypes $script:openable -NotFound "파일을 찾지 못했습니다.`n$($Link.Target)"
        }
        'wiki' { Show-WtMessage "연결된 문서를 찾지 못했습니다: $($Link.Target)" }
    }
}

function Resolve-WtMdPath([string]$Target, [string]$BaseDir) {
    $t = $Target
    if ($t -match '^file:') {
        try { $t = ([uri]$t).LocalPath } catch { return $null }
    }
    if ($t -notmatch '^([A-Za-z]:[\\/]|[\\/]{2})') { $t = $t -replace '#.*$', '' }
    if (-not $t) { return $null }
    try {
        if ([IO.Path]::IsPathRooted($t)) { return [IO.Path]::GetFullPath($t) }
        if ($BaseDir) { return [IO.Path]::GetFullPath((Join-Path $BaseDir $t)) }
    } catch { }
    $null
}

function Test-WtMdFolderLike([string]$Path) {
    $p = $Path.Replace('/', '\')
    if (-not $p) { return $false }
    if ($p.EndsWith('\') -or $p -match '^[A-Za-z]:$' -or $p -match '^\\\\[^\\]+(\\[^\\]+)?$') { return $true }
    -not [IO.Path]::GetExtension($p)
}

<#
로컬 그림 파일이면 그림 자리(Border)를, 아니면 $null (웹 주소의 그림은 내려받지 않는다).
그리는 중에 디스크 · 네트워크를 건드리지 않는다: 파일은 화면 밖에서 읽고(Start-WtMdImageReads), 읽히면 자리에 그림을 넣는다.
읽는 동안 · 없을 때 · 응답이 없을 때는 자리에 그림 아이콘과 이름을 두고, 마우스를 올리면 이유가 보인다.
같은 곳(드라이브 · 공유)에 답 없는 그림이 남아 있으면 다시 묻지 않고 「응답하지 않음」으로 둔다.
#>
function New-WtMdImage($X, $St, [switch]$Inline) {
    if ((Get-WtMdLinkKind $X.Url) -ne 'file') { return $null }
    $path = Resolve-WtMdPath ([uri]::UnescapeDataString($X.Url)) $St.BaseDir
    if (-not $path) { return $null }
    if ($script:imageExt -notcontains [IO.Path]::GetExtension($path).ToLowerInvariant()) { return $null }
    $box = [Windows.Controls.Border]::new()
    $box.HorizontalAlignment = 'Left'
    $box.Tag = @{ X = $X; Inline = [bool]$Inline; Path = $path; Work = $null }
    $script:imageQueue.Add($box)
    Start-WtMdImageReads
    if ($null -ne $St.Images) { $St.Images.Add($box) } elseif (-not $box.Child) { Set-WtMdImageNote $box 'loading' }
    $box
}

function Set-WtMdImageResult($Work) {
    $box = $Work.Context
    if ($Work.State -ne 'done') {
        $state = if ($Work.TimedOut) { 'slow' }
        elseif ($Work.Exception -is [IO.FileNotFoundException] -or $Work.Exception -is [IO.DirectoryNotFoundException]) { 'missing' }
        else { 'error' }
        Set-WtMdImageNote $box $state $(if ($state -eq 'error') { $Work.Error })
        return
    }
    if (([byte[]]$Work.Result).Length -gt $script:imageMaxBytes) { Set-WtMdImageNote $box 'large'; return }
    try {
        $bmp = [Windows.Media.Imaging.BitmapImage]::new()
        $bmp.BeginInit()
        $bmp.CacheOption = 'OnLoad'
        $bmp.StreamSource = [IO.MemoryStream]::new([byte[]]$Work.Result, $false)
        $bmp.EndInit()
        $bmp.Freeze()
    } catch { Set-WtMdImageNote $box 'error' $_.Exception.Message; return }
    $x = $box.Tag.X
    $img = [Windows.Controls.Image]::new()
    $img.Source = $bmp
    $img.Stretch = 'Uniform'
    $img.StretchDirection = 'DownOnly'
    $img.HorizontalAlignment = 'Left'
    $img.MaxWidth = if ($x.Width) { $x.Width } else { $bmp.PixelWidth }
    if ($box.Tag.Inline -and -not $x.Width) { $img.MaxHeight = 240 }
    if ($x.Alt) { $img.ToolTip = $x.Alt }
    $box.ToolTip = $null
    $box.Child = $img
}

function Set-WtMdImageNote($Box, [string]$State, [string]$Detail = '') {
    $x = $Box.Tag.X
    $path = $Box.Tag.Path
    $t = [Windows.Controls.TextBlock]::new()
    $t.TextWrapping = 'Wrap'
    Set-WtResource $t 'Foreground' 'B.SubText'
    $icon = [Windows.Documents.Run]::new([string][char]0xE91B)
    Set-WtResource $icon 'FontFamily' 'Font.Icon'
    $t.Inlines.Add($icon)
    $t.Inlines.Add([Windows.Documents.Run]::new(" $(if ($x.Alt) { $x.Alt } else { $x.Url })"))
    $why = switch ($State) {
        'loading' { '그림을 읽는 중입니다' }
        'missing' { '그림 파일을 찾지 못했습니다' }
        'slow' { '그림 경로가 응답하지 않습니다. 네트워크 연결이나 공유 폴더를 확인하세요' }
        'large' { "그림 파일이 너무 커서($([int]($script:imageMaxBytes / 1MB))MB 넘음) 보여 주지 않습니다" }
        default { '그림을 읽지 못했습니다' }
    }
    $Box.ToolTip = (@($why, $Detail, $path) | Where-Object { $_ }) -join "`n"
    $Box.Child = $t
}

function New-WtMdList($B, $St, [bool]$Nested) {
    $list = [Windows.Documents.List]::new()
    Set-WtMdStyle $list $(if ($Nested) { 'Md.ListNested' } else { 'Md.List' })
    $hasTask = @($B.Items | Where-Object { $null -ne $_.Task }).Count -gt 0
    $parent = [string]$St.ParentNumber
    $outline = $St.Outline -and $B.Ordered -and ($parent -or $B.Gaps)
    if ($B.Ordered) {
        $list.MarkerStyle = if ($outline) { 'None' } else { 'Decimal' }
        $list.StartIndex = [Math]::Max(1, $B.Start)
    } elseif ($hasTask) {
        $list.MarkerStyle = 'None'
    } else {
        $list.MarkerStyle = @('Disc', 'Circle', 'Square')[$St.ListDepth % 3]
    }
    $St.ListDepth++
    $number = $list.StartIndex
    try {
        foreach ($it in $B.Items) {
            if ($St.Outline) {
                if ($it.Order) { $number = [int]$it.Order }
                $St.ParentNumber = if ($B.Ordered) { "$parent$number." } else { '' }
            }
            $li = [Windows.Documents.ListItem]::new()
            Set-WtMdStyle $li 'Md.ListItem'
            foreach ($c in $it.Blocks) { Add-WtMdBlock $li.Blocks $c $St (-not $B.Loose) }
            if (-not $li.Blocks.Count) { $li.Blocks.Add((New-WtMdPara 'Md.PTight')) }
            $p = $li.Blocks.FirstBlock
            if ($null -ne $it.Task -and $p -is [Windows.Documents.Paragraph]) {
                $text = [Windows.Documents.Span]::new()
                foreach ($x in @($p.Inlines)) { [void]$p.Inlines.Remove($x); $text.Inlines.Add($x) }
                if ($it.Task) {
                    Set-WtMdStyle $text 'Md.TaskDone'
                }
                $box = New-WtMdTaskBox $it.Task
                if ($St.OnTask) { $box = New-WtMdTaskLink $box $it.Line $St }
                $p.Inlines.Add($box)
                $p.Inlines.Add((New-WtMdRun '  '))
                $p.Inlines.Add($text)
            } elseif ($hasTask -and -not $B.Ordered -and $p -is [Windows.Documents.Paragraph]) {
                $dot = New-WtMdRun '•   '
                if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $dot) } else { $p.Inlines.Add($dot) }
            }
            if ($outline) {
                $list.Tag = if ($parent) { "$parent$number " } else { "$number. " }
                $label = New-WtMdRun $list.Tag
                $label.Tag = 'OutlineNumber'
                if ($p -isnot [Windows.Documents.Paragraph]) {
                    $p = New-WtMdPara 'Md.PTight'
                    $li.Blocks.InsertBefore($li.Blocks.FirstBlock, $p)
                }
                if ($p.Inlines.FirstInline) { $p.Inlines.InsertBefore($p.Inlines.FirstInline, $label) }
                else { $p.Inlines.Add($label) }
            }
            $number++
            Set-WtMdEdgeMargins $li.Blocks
            $list.ListItems.Add($li)
        }
    } finally { $St.ListDepth--; $St.ParentNumber = $parent }
    Set-WtMdMarkerSize $list
    $list
}

function Set-WtMdMarkerSize($List) {
    $size = [Windows.Documents.TextElement]::FontSizeProperty
    if ([string]$List.MarkerStyle -in 'Circle', 'Square') {
        $List.SetResourceReference($size, 'F.Memo.Marker')
        foreach ($li in $List.ListItems) { $li.SetResourceReference($size, 'F.Memo.Body') }
    } else {
        $List.ClearValue($size)
        foreach ($li in $List.ListItems) { $li.ClearValue($size) }
    }
}

function New-WtMdCallout($B, $St) {
    $sec = [Windows.Documents.Section]::new()
    Set-WtMdStyle $sec 'Md.Callout'
    Set-WtResource $sec 'Background' "B.Callout.$($B.Color)Bg"
    Set-WtResource $sec 'BorderBrush' "B.Callout.$($B.Color)"

    $title = New-WtMdPara 'Md.CalloutTitle'
    Set-WtResource $title 'Foreground' "B.Callout.$($B.Color)"
    $body = [Windows.Documents.Section]::new()
    foreach ($c in $B.Blocks) { Add-WtMdBlock $body.Blocks $c $St }
    Set-WtMdEdgeMargins $body.Blocks
    $hasBody = $body.Blocks.Count -gt 0

    if ($B.Fold -and $hasBody) {
        $open = $B.Fold -eq '+'
        $link = [Windows.Documents.Hyperlink]::new()
        Set-WtMdStyle $link 'Md.FoldLink'
        Set-WtResource $link 'Foreground' "B.Callout.$($B.Color)"
        $chev = New-WtMdIconRun $(if ($open) { 0xE70D } else { 0xE76C })
        $link.Inlines.Add((New-WtMdIconRun $B.Icon))
        $link.Inlines.Add((New-WtMdRun "  $(Get-WtMdInlineText $B.Title)  "))
        $link.Inlines.Add($chev)
        $link.ToolTip = '접기 / 펼치기'
        $link.Tag = @{ Section = $sec; Title = $title; Body = $body; Chevron = $chev; Open = $open }
        $link.Add_Click({ param($s, $e) Switch-WtMdFold $s.Tag })
        $title.Inlines.Add($link)
        $sec.Blocks.Add($title)
        if ($open) { $sec.Blocks.Add($body) } else { $title.Margin = [Windows.Thickness]::new(0) }
    } else {
        $title.Inlines.Add((New-WtMdIconRun $B.Icon))
        $title.Inlines.Add((New-WtMdRun '  '))
        Add-WtMdInlines $title.Inlines $B.Title $St
        $sec.Blocks.Add($title)
        if ($hasBody) { $sec.Blocks.Add($body) } else { $title.Margin = [Windows.Thickness]::new(0) }
    }
    $sec
}

function Switch-WtMdFold($F) {
    $F.Open = -not $F.Open
    $F.Chevron.Text = [string][char]$(if ($F.Open) { 0xE70D } else { 0xE76C })
    if ($F.Open) {
        $F.Section.Blocks.Add($F.Body)
        $F.Title.ClearValue([Windows.Documents.Block]::MarginProperty)
    } else {
        [void]$F.Section.Blocks.Remove($F.Body)
        $F.Title.Margin = [Windows.Thickness]::new(0)
    }
}

function New-WtMdCodeHeader([string]$Label, [string]$Code) {
    $d = [Windows.Controls.DockPanel]::new()
    $copy = New-WtButton '복사' -Kind Link -Icon 0xE8C8 -ToolTip '코드 복사'
    $copy.Tag = $Code
    $copy.Add_Click({ param($s, $e) Copy-WtMdCode $s })
    [Windows.Controls.DockPanel]::SetDock($copy, 'Right')
    [void]$d.Children.Add($copy)
    $name = New-WtText $Label 'T.Sub'
    $name.VerticalAlignment = 'Center'
    [void]$d.Children.Add($name)
    $d
}

function Copy-WtMdCode($Button) {
    $text = [string]$Button.Tag
    $ok = $false
    for ($i = 0; $i -lt 3 -and -not $ok; $i++) {
        try { [Windows.Clipboard]::SetText($text); $ok = $true } catch { Start-Sleep -Milliseconds 50 }
    }
    if (-not $ok) { Show-WtMessage '클립보드를 다른 프로그램이 쓰고 있어서 복사하지 못했습니다. 다시 누르세요.' 'WorkTool' 'Warning'; return }
    $Button.Content = New-WtButtonContent '복사됨' 0xE73E
    $t = [Windows.Threading.DispatcherTimer]::new()
    $t.Interval = [TimeSpan]::FromMilliseconds(1500)
    $t.Tag = $Button
    $t.Add_Tick({
            param($s, $e)
            $s.Stop()
            $s.Tag.Content = New-WtButtonContent '복사' 0xE8C8
        })
    $t.Start()
}

function New-WtMdCode($B, $St) {
    $lang = (([string]$B.Lang) -split '\s+')[0].ToLowerInvariant()
    $note = $null
    $r = $script:codeRenderers[$lang]
    if ($r) {
        try {
            $el = @(& $r.Render $B.Text | Where-Object { $_ -is [Windows.UIElement] }) | Select-Object -Last 1
            if (-not $el) { throw '그림을 만들지 못했습니다.' }
            if ($r.Remeasure) { $St.Remeasure = $true }
            $box = [Windows.Controls.Border]::new()
            Set-WtMdStyle $box 'Md.FigureBox'
            $dock = [Windows.Controls.DockPanel]::new()
            $head = New-WtMdCodeHeader $r.Label $B.Text
            [Windows.Controls.DockPanel]::SetDock($head, 'Top')
            [void]$dock.Children.Add($head)
            [void]$dock.Children.Add($el)
            $box.Child = $dock
            $c = [Windows.Documents.BlockUIContainer]::new($box)
            Set-WtMdStyle $c 'Md.Figure'
            return $c
        } catch {
            $note = "그리지 못해 원문을 보여 줍니다. $($_.Exception.Message)"
        }
    }

    $sec = [Windows.Documents.Section]::new()
    Set-WtMdStyle $sec 'Md.CodeBlock'
    $label = if ($lang) { $lang } else { '코드' }
    $headC = [Windows.Documents.BlockUIContainer]::new((New-WtMdCodeHeader $label $B.Text))
    Set-WtMdStyle $headC 'Md.CodeHead'
    $sec.Blocks.Add($headC)
    if ($note) {
        $np = New-WtMdPara 'Md.CodeNote'
        $np.Inlines.Add((New-WtMdIconRun 0xE7BA))
        $np.Inlines.Add((New-WtMdRun "  $note"))
        $sec.Blocks.Add($np)
    }
    $p = New-WtMdPara 'Md.CodeText'
    foreach ($tok in (Get-WtCodeTokens $B.Text $lang)) {
        $parts = $tok.Text -split "`n"
        for ($i = 0; $i -lt $parts.Count; $i++) {
            if ($i -gt 0) { $p.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            if (-not $parts[$i]) { continue }
            $run = New-WtMdRun $parts[$i]
            if ($tok.Kind) { Set-WtResource $run 'Foreground' "B.Code.$($tok.Kind)" }
            $p.Inlines.Add($run)
        }
    }
    $sec.Blocks.Add($p)
    $sec
}

function New-WtMdTable($B, $St) {
    $t = [Windows.Documents.Table]::new()
    Set-WtMdStyle $t 'Md.Table'
    $n = @($B.Align).Count
    foreach ($row in $B.Rows) { $n = [Math]::Max($n, @($row.Cells).Count) }
    for ($i = 0; $i -lt $n; $i++) {
        $w = 3
        foreach ($row in $B.Rows) {
            if ($i -lt @($row.Cells).Count) { $w = [Math]::Max($w, (Get-WtMdBlocksText $row.Cells[$i]).Length) }
        }
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new([Math]::Min($w, 40), 'Star')
        $t.Columns.Add($col)
    }
    $g = [Windows.Documents.TableRowGroup]::new()
    foreach ($row in $B.Rows) {
        $tr = [Windows.Documents.TableRow]::new()
        for ($i = 0; $i -lt $n; $i++) {
            $cell = [Windows.Documents.TableCell]::new()
            Set-WtMdStyle $cell $(if ($row.Header) { 'Md.Th' } else { 'Md.Td' })
            $a = if ($i -lt @($B.Align).Count) { $B.Align[$i] } else { '' }
            if ($a) { $cell.TextAlignment = switch ($a) { 'center' { 'Center' } 'right' { 'Right' } default { 'Left' } } }
            if ($i -lt @($row.Cells).Count) { foreach ($c in $row.Cells[$i]) { Add-WtMdBlock $cell.Blocks $c $St $true } }
            if (-not $cell.Blocks.Count) { $cell.Blocks.Add((New-WtMdPara 'Md.PTight')) }
            $tr.Cells.Add($cell)
        }
        $g.Rows.Add($tr)
    }
    $t.RowGroups.Add($g)
    $t.Tag = @{ Weights = @($t.Columns | ForEach-Object { $_.Width.Value }) }
    New-WtMdTableBox $t $St
}

<#
표는 가로 스크롤 칸 안의 문서에 둔다(값 문서 8절 메모 「표」, apps/design.md 4.3).
  블록(BlockUIContainer, 아래 여백) > 스크롤(ScrollViewer) > 읽기 전용 상자(RichTextBox) > 문서 > 표
열 폭 · 가로 스크롤 켜기는 Set-WtDocumentTableWidths가 정한다(칸이 넉넉하면 지금처럼 글 폭을 채움).
링크 · 그림은 안쪽 문서에서 그대로 눌린다. 세로 휠은 바깥 보기로 넘기고, Shift+휠은 표를 가로로 옮긴다.
글자색은 둘레(인용 등)를 따르게 바깥 블록에 묶는다. 보기 상태의 TableFocus가 $false면(메모 편집 보기처럼 누름을 보기가 받는 곳)
안쪽 상자는 포커스를 받지 않는다.
#>
function New-WtMdTableBox($Table, $St) {
    $doc = [Windows.Documents.FlowDocument]::new()
    Set-WtMdStyle $doc 'Md.Doc'
    $doc.Blocks.Add($Table)
    $box = [Windows.Controls.RichTextBox]::new()
    Set-WtMdStyle $box 'Md.TableView'
    if ($St -is [hashtable] -and $St.TableFocus -eq $false) { $box.Focusable = $false }
    $box.Document = $doc
    $scroll = [Windows.Controls.ScrollViewer]::new()
    Set-WtMdStyle $scroll 'Md.TableScroll'
    $scroll.Content = $box
    $scroll.Tag = @{ State = $St; Ready = $false }   # Ready: 붙어서 폭을 정한 뒤에만 가로 위치를 기억한다(붙는 중 0으로 돌아가는 것은 빼고)
    $scroll.Add_PreviewMouseWheel({
            param($s, $e)
            Invoke-WtMdTableWheel $s $e ((([Windows.Input.Keyboard]::Modifiers) -band [Windows.Input.ModifierKeys]::Shift) -ne 0)
        })
    $scroll.Add_Loaded({ param($s, $e) Restore-WtMdTableScroll $s })
    $scroll.Add_Unloaded({ param($s, $e) $s.Tag.Ready = $false })
    $scroll.Add_ScrollChanged({
            param($s, $e)
            if (-not $s.Tag.Ready) { if ($s.IsLoaded) { Restore-WtMdTableScroll $s }; return }
            if ($e.HorizontalChange -ne 0 -or $s.HorizontalScrollBarVisibility -eq 'Disabled') { Save-WtMdTableScroll $s }
        })
    $holder = [Windows.Documents.BlockUIContainer]::new($scroll)
    Set-WtMdStyle $holder 'Md.TableBox'
    if ($St -is [hashtable] -and $St.TableFocus -ne $false -and $null -ne $St.Tables) { $St.Tables.Add($holder) }
    $bind = [Windows.Data.Binding]::new('Foreground')
    $bind.Source = $holder
    [void]$doc.SetBinding([Windows.Documents.FlowDocument]::ForegroundProperty, $bind)
    $holder
}

function Invoke-WtMdTableWheel($Scroll, $E, [bool]$Shift) {
    if ($Shift -and $Scroll.ScrollableWidth -gt 0) {
        $Scroll.ScrollToHorizontalOffset($Scroll.HorizontalOffset - $E.Delta / 120 * 48)
        $E.Handled = $true
        return
    }
    $up = [Windows.Media.VisualTreeHelper]::GetParent($Scroll)
    while ($up -and $up -isnot [Windows.UIElement]) { $up = [Windows.Media.VisualTreeHelper]::GetParent($up) }
    if (-not $up) { return }
    $E.Handled = $true
    $a = [Windows.Input.MouseWheelEventArgs]::new($E.MouseDevice, $E.Timestamp, $E.Delta)
    $a.RoutedEvent = [Windows.UIElement]::MouseWheelEvent
    $a.Source = $Scroll
    $up.RaiseEvent($a)
}

function Restore-WtMdTableScroll($Scroll) {
    $t = $Scroll.Content.Document.Blocks.FirstBlock
    if ($t -is [Windows.Documents.Table]) { Set-WtDocumentTableWidths $t }
    if (-not ($t.Tag -is [hashtable] -and $t.Tag.Laid)) { return }   # 아직 바깥 배치 전: 폭을 정한 뒤 첫 스크롤 변경에서 다시 부른다
    $key = Get-WtMdTableScrollKey $Scroll
    $saved = $Scroll.Tag.State.TableScroll
    if ($null -ne $key -and $saved -is [hashtable] -and $saved.ContainsKey($key)) { $Scroll.ScrollToHorizontalOffset([double]$saved[$key]) }
    $Scroll.Tag.Ready = $true
}
function Save-WtMdTableScroll($Scroll) {
    if (-not $Scroll.Tag.Ready) { return }
    $key = Get-WtMdTableScrollKey $Scroll
    $saved = $Scroll.Tag.State.TableScroll
    if ($null -ne $key -and $saved -is [hashtable]) { $saved[$key] = if ($Scroll.HorizontalScrollBarVisibility -eq 'Disabled') { 0 } else { $Scroll.HorizontalOffset } }
}
function Get-WtMdTableScrollKey($Scroll) {
    $st = $Scroll.Tag.State
    if ($st -isnot [hashtable] -or -not $st.TableKey -or -not $Scroll.Parent) { return $null }
    try { & $st.TableKey $Scroll.Parent | Select-Object -Last 1 } catch { $null }
}

function Sync-WtMdTableSelection($View, [switch]$Clear) {
    foreach ($holder in @(Get-WtMdViewTables $View)) {
        $box = Get-WtMarkdownTableView $holder
        if (-not $Clear -and $box.IsKeyboardFocused) { continue }
        Set-WtMdTableMark $box $null $null
        if (-not $box.Selection.IsEmpty) { $box.Selection.Select($box.Document.ContentStart, $box.Document.ContentStart) }
    }
}
function Get-WtMdViewTables($View) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or $null -eq $st.Tables) { return }
    foreach ($holder in @($st.Tables)) {
        $box = Get-WtMarkdownTableView $holder
        if (-not $box -or -not $box.Document) { continue }
        try { if ([object]::ReferenceEquals($holder.ContentStart.DocumentStart.Parent, $View.Document)) { $holder } } catch { }
    }
}

function Set-WtMdTableMark($Box, $From, $To) {
    $mark = if ($Box.Template) { $Box.Template.FindName('Mark', $Box) }
    if ($null -eq $From) {
        if ($Box.Tag -is [hashtable]) { $Box.Tag.Mark = $null }
        if ($mark -and $mark.Data) { $mark.Data = $null }
        return
    }
    if ($Box.Tag -isnot [hashtable]) {
        $Box.Tag = @{ Mark = $null }
        $Box.Add_SizeChanged({ param($s, $e) $m = $s.Tag.Mark; if ($m) { Set-WtMdTableMark $s $m.From $m.To } })
    }
    $Box.Tag.Mark = @{ From = $From; To = $To }
    if (-not $mark) { return }
    $geometry = [Windows.Media.GeometryGroup]::new()
    foreach ($r in (Get-WtMdRangeRects $From $To)) { $geometry.Children.Add([Windows.Media.RectangleGeometry]::new($r)) }
    $mark.Data = $geometry
}

function Get-WtMdRangeRects($From, $To) {
    $rects = [Collections.Generic.List[Windows.Rect]]::new()
    $tp = $From
    while ($tp -and $tp.CompareTo($To) -lt 0) {
        if ($tp.GetPointerContext('Forward') -eq 'Text') {
            $n = [Math]::Min($tp.GetTextInRun('Forward').Length, $tp.GetOffsetToPosition($To))
            $a = $tp.GetCharacterRect('Forward'); $z = $tp.GetPositionAtOffset($n).GetCharacterRect('Backward')
            if ([Math]::Abs($a.Top - $z.Top) -lt 0.5) {
                if ($z.X -gt $a.X) { $rects.Add([Windows.Rect]::new($a.X, $a.Top, $z.X - $a.X, [Math]::Max($a.Height, $z.Height))) }
            } else {
                $line = $null
                for ($i = 0; $i -lt $n; $i++) {
                    $c = $tp.GetPositionAtOffset($i).GetCharacterRect('Forward'); $d = $tp.GetPositionAtOffset($i + 1).GetCharacterRect('Backward')
                    if ([Math]::Abs($c.Top - $d.Top) -ge 0.5 -or $d.X -le $c.X) { continue }
                    if ($line -and [Math]::Abs($line.Top - $c.Top) -lt 0.5) { $line = [Windows.Rect]::new($line.X, $line.Top, $d.X - $line.X, $line.Height) }
                    else { if ($line) { $rects.Add($line) }; $line = [Windows.Rect]::new($c.X, $c.Top, $d.X - $c.X, $c.Height) }
                }
                if ($line) { $rects.Add($line) }
            }
            $tp = $tp.GetPositionAtOffset($n)
            continue
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    , $rects
}

function Get-WtMdTableRangeText($From, $To) {
    $sb = [Text.StringBuilder]::new()
    $tp = $From
    while ($tp -and $tp.CompareTo($To) -lt 0) {
        $context = $tp.GetPointerContext('Forward')
        if ($context -eq 'Text') {
            $n = [Math]::Min($tp.GetTextInRun('Forward').Length, $tp.GetOffsetToPosition($To))
            [void]$sb.Append($tp.GetTextInRun('Forward').Substring(0, $n))
            $tp = $tp.GetPositionAtOffset($n)
            continue
        }
        if ($context -eq 'ElementEnd') {
            $element = $tp.GetAdjacentElement('Forward')
            if ($element -is [Windows.Documents.TableCell] -and $element.Parent.Cells.IndexOf($element) -lt $element.Parent.Cells.Count - 1) { [void]$sb.Append("`t") }
            elseif ($element -is [Windows.Documents.TableRow]) { [void]$sb.Append("`r`n") }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    $sb.ToString().TrimEnd("`r", "`n")
}

function Test-WtMdPassThrough($El, $Stop) {
    $pending = [Collections.Generic.Queue[object]]::new()
    $seen = [Collections.Generic.HashSet[Windows.DependencyObject]]::new()
    if ($El -is [Windows.DependencyObject]) { $pending.Enqueue($El) }
    while ($pending.Count) {
        $node = $pending.Dequeue()
        if ([object]::ReferenceEquals($node, $Stop) -or -not $seen.Add($node)) { continue }
        if ($node -is [Windows.Controls.Primitives.ButtonBase] -or $node -is [Windows.Documents.Hyperlink] -or $node -is [Windows.Controls.Primitives.ScrollBar]) { return $true }
        $logical = [Windows.LogicalTreeHelper]::GetParent($node)
        if ($logical) { $pending.Enqueue($logical) }
        if ($node -is [Windows.Media.Visual]) { $visual = [Windows.Media.VisualTreeHelper]::GetParent($node); if ($visual) { $pending.Enqueue($visual) } }
    }
    $false
}

<#
끌어 고르기(읽기 보기). 같은 문서(본문 또는 한 표 칸) 안은 WPF 기본 고르기 그대로다.
표 경계를 넘으면 바깥 보기가 이어받아(표 칸에서 시작했으면 그 마우스 잡기를 가져옴) 본문 선택은 표 블록 앞 · 뒤까지,
시작 · 끝 표 칸은 고른 쪽 칸 글만, 사이 표 칸은 전체를 고른다(Sync-WtMdTableSelection). 표를 가로로 옮겨도 좌표는 Get-WtMarkdownPositionFromPoint가 따라간다
#>
function Start-WtMdDrag($View, $E) {
    $st = $View.Tag
    if ($st -isnot [hashtable]) { return }
    $st.Drag = $null
    if ($st.TableFocus -eq $false -or $null -eq $st.Tables -or -not $st.Tables.Count) { return }
    if (Test-WtMdPassThrough $E.OriginalSource $View) { return }
    if (([Windows.Input.Keyboard]::Modifiers -band [Windows.Input.ModifierKeys]::Shift) -ne 0) { return }   # Shift+누름 넓히기는 기본 동작
    $pos = Get-WtMarkdownPositionFromPoint $View ($E.GetPosition($View))
    if (-not $pos) { return }
    $st.Drag = @{ Anchor = $pos; Cross = $false }
    if ((Get-WtMarkdownTableBlock $pos) -and -not $View.Selection.IsEmpty) { $View.Selection.Select($View.Selection.Start, $View.Selection.Start) }
    Sync-WtMdTableSelection $View -Clear
}
function Update-WtMdDrag($View, $E) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or -not $st.Drag -or $st.Drag.Busy) { return }   # 마우스를 잡을 때 WPF가 바로 보내는 이동은 건너뛴다
    if ($E.LeftButton -ne [Windows.Input.MouseButtonState]::Pressed) { $st.Drag = $null; return }
    $drag = $st.Drag
    $cur = Get-WtMarkdownPositionFromPoint $View ($E.GetPosition($View))
    if (-not $cur) { return }
    $drag.Busy = $true
    try {
        if (-not $drag.Cross) {
            if ([object]::ReferenceEquals($drag.Anchor.DocumentStart.Parent, $cur.DocumentStart.Parent)) { return }
            $drag.Cross = $true
            if (-not $View.IsMouseCaptured) { [void]$View.Focus(); [void]$View.CaptureMouse() }
        }
        Set-WtMdCrossSelection $View $drag.Anchor $cur
    } finally { $drag.Busy = $false }
}
function Stop-WtMdDrag($View) {
    $st = $View.Tag
    if ($st -isnot [hashtable] -or -not $st.Drag) { return }
    if ($st.Drag.Cross -and $View.IsMouseCaptured) { $View.ReleaseMouseCapture() }
    $st.Drag = $null
}
function Set-WtMdCrossSelection($View, $Anchor, $Cur) {
    $aHolder = Get-WtMarkdownTableBlock $Anchor
    $cHolder = Get-WtMarkdownTableBlock $Cur
    if ([object]::ReferenceEquals($Anchor.DocumentStart.Parent, $Cur.DocumentStart.Parent)) {
        if ($aHolder) {
            $View.Selection.Select($aHolder.ElementStart, $aHolder.ElementStart)
            Sync-WtMdTableSelection $View -Clear
            $first, $last = if ($Anchor.CompareTo($Cur) -le 0) { $Anchor, $Cur } else { $Cur, $Anchor }
            Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $first $last
        } else { $View.Selection.Select($Anchor, $Cur); Sync-WtMdTableSelection $View -Clear }
        return
    }
    $aKey = if ($aHolder) { $aHolder.ElementStart } else { $Anchor }
    $cKey = if ($cHolder) { $cHolder.ElementStart } else { $Cur }
    $forward = $aKey.CompareTo($cKey) -le 0
    $from = if (-not $aHolder) { $Anchor } elseif ($forward) { $aHolder.ElementEnd } else { $aHolder.ElementStart }
    $to = if (-not $cHolder) { $Cur } elseif ($forward) { $cHolder.ElementStart } else { $cHolder.ElementEnd }
    $View.Selection.Select($from, $to)
    Sync-WtMdTableSelection $View -Clear   # 본문 선택이 그대로여서 선택 변경이 오지 않은 경우에도 앞 칠을 지운다
    if ($aHolder) {
        $doc = (Get-WtMarkdownTableView $aHolder).Document
        if ($forward) { Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $Anchor $doc.ContentEnd } else { Set-WtMdTableMark (Get-WtMarkdownTableView $aHolder) $doc.ContentStart $Anchor }
    }
    if ($cHolder) {
        $doc = (Get-WtMarkdownTableView $cHolder).Document
        if ($forward) { Set-WtMdTableMark (Get-WtMarkdownTableView $cHolder) $doc.ContentStart $Cur } else { Set-WtMdTableMark (Get-WtMarkdownTableView $cHolder) $Cur $doc.ContentEnd }
    }
}

function Get-WtMarkdownTableView($Block) {
    if ($Block -isnot [Windows.Documents.BlockUIContainer]) { return $null }
    $scroll = $Block.Child
    if ($scroll -is [Windows.Controls.ScrollViewer] -and $scroll.Content -is [Windows.Controls.RichTextBox]) { return $scroll.Content }
    $null
}

function Get-WtMarkdownTableBlock($Pointer) {
    if (-not $Pointer) { return $null }
    $doc = $Pointer.DocumentStart.Parent
    $box = if ($doc -is [Windows.Documents.FlowDocument]) { $doc.Parent }
    $scroll = if ($box -is [Windows.Controls.RichTextBox]) { $box.Parent }
    $holder = if ($scroll -is [Windows.Controls.ScrollViewer]) { $scroll.Parent }
    if ($holder -is [Windows.Documents.BlockUIContainer] -and [object]::ReferenceEquals((Get-WtMarkdownTableView $holder), $box)) { return $holder }
    $null
}

function Get-WtMarkdownPositionFromPoint($View, [Windows.Point]$Point) {
    $node = $View.InputHitTest($Point)
    while ($node -and -not [object]::ReferenceEquals($node, $View)) {
        if ($node -is [Windows.Controls.RichTextBox]) {
            $tp = $node.GetPositionFromPoint($View.TranslatePoint($Point, $node), $true)
            if ($tp) { return $tp }
            break
        }
        $node = if ($node -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($node) } else { [Windows.LogicalTreeHelper]::GetParent($node) }
    }
    $View.GetPositionFromPoint($Point, $true)
}

<#
보기 안 글 범위를 고른다(찾기). 표 안이면 그 표 상자에서 고르고 바깥 선택은 지운다. 앞서 고른 다른 표 상자의 선택도 지운다.
표는 고른 곳이 보이게 가로로 옮기고, 바깥 보기는 그 줄이 보이게 세로로 옮긴다. 두 문서에 걸친 범위는 시작 문서 안까지만 고른다
#>
function Select-WtMarkdownRange($View, $Start, $End) {
    if (-not [object]::ReferenceEquals($Start.DocumentStart.Parent, $End.DocumentStart.Parent)) {
        $block = Get-WtMarkdownTableBlock $End
        $End = if ($block -and [object]::ReferenceEquals($block.ElementStart.DocumentStart.Parent, $Start.DocumentStart.Parent)) { $block.ElementStart } else { $Start.DocumentEnd }
    }
    $holder = Get-WtMarkdownTableBlock $Start
    $box = if ($holder) { Get-WtMarkdownTableView $holder } else { $View }
    $st = $View.Tag
    $last = if ($st -is [hashtable]) { $st.SelectionBox }
    if ($last -and -not [object]::ReferenceEquals($last, $box) -and $last.Document) { $last.Selection.Select($last.Document.ContentStart, $last.Document.ContentStart) }
    if ($holder) { $View.Selection.Select($View.Document.ContentStart, $View.Document.ContentStart) }
    $box.Selection.Select($Start, $End)
    if ($st -is [hashtable]) { $st.SelectionBox = $box }
    if (-not $holder) {
        $p = $Start.Parent
        if ($p -is [Windows.FrameworkContentElement]) { $p.BringIntoView() }
        return
    }
    $scroll = $holder.Child
    $box.UpdateLayout()
    $a = $Start.GetCharacterRect('Forward'); $z = $End.GetCharacterRect('Backward')
    if ($a.IsEmpty) { return }
    $left = $a.X; $right = if ($z.IsEmpty) { $a.X } else { [Math]::Max($a.X, $z.X) }
    $from = $scroll.HorizontalOffset; $port = $scroll.ViewportWidth
    if ($right - $left -gt $port - 16 -or $left -lt $from) { $scroll.ScrollToHorizontalOffset($left - 8) }
    elseif ($right -gt $from + $port) { $scroll.ScrollToHorizontalOffset($right - $port + 8) }
    $top = $box.TranslatePoint([Windows.Point]::new(0, $a.Y), $scroll).Y
    $scroll.BringIntoView([Windows.Rect]::new(0, $top, 1, [Math]::Max(1, $a.Height)))
}

function Get-WtMarkdownSelectedText($View) {
    $text = Get-WtMdSelectionText $View
    if ($text) { return $text }
    $focused = [Windows.Input.Keyboard]::FocusedElement
    if ($focused -is [Windows.Controls.RichTextBox] -and -not [object]::ReferenceEquals($focused, $View) -and $View.IsAncestorOf($focused)) { return $focused.Selection.Text }
    ''
}

function Get-WtMdSelectionText($View, [ref]$Tables) {
    $sel = $View.Selection
    $before = [Collections.Generic.List[string]]::new(); $after = [Collections.Generic.List[string]]::new()
    foreach ($holder in @(Get-WtMdViewTables $View)) {
        $box = Get-WtMarkdownTableView $holder
        $mark = if ($box.Tag -is [hashtable]) { $box.Tag.Mark }
        $part = if ($mark) { Get-WtMdTableRangeText $mark.From $mark.To } elseif (-not $box.Selection.IsEmpty) { $box.Selection.Text.TrimEnd("`r", "`n") }
        if (-not $part) { continue }
        $at = $holder.ContentStart
        if ($at.CompareTo($sel.Start) -lt 0) { $before.Add($part) }
        elseif ($sel.IsEmpty -or $at.CompareTo($sel.End) -ge 0) { $after.Add($part) }
    }
    $count = 0
    $middle = if ($sel.IsEmpty) { '' } else { (Get-WtMdRangeText $sel.Start $sel.End ([ref]$count)).TrimEnd("`r", "`n") }
    if ($Tables) { $Tables.Value = $count + $before.Count + $after.Count }
    $parts = @(@($before) + @($middle) + @($after) | Where-Object { $_ })
    $text = $parts -join "`r`n"
    if (-not $sel.IsEmpty -and $View.Selection.Text.EndsWith("`n") -and -not $after.Count) { $text += "`r`n" }
    $text
}

function Get-WtMdRangeText($Start, $End, [ref]$Tables) {
    $sb = [Text.StringBuilder]::new()
    $count = 0
    $from = $Start; $tp = $Start
    while ($tp -and $tp.CompareTo($End) -lt 0) {
        if ($tp.GetPointerContext('Forward') -eq 'EmbeddedElement') {
            $child = $tp.GetAdjacentElement('Forward')
            $inner = if ($child -is [Windows.FrameworkElement]) { Get-WtMarkdownTableView $child.Parent }
            if ($inner -and $inner.Document) {
                [void]$sb.Append([Windows.Documents.TextRange]::new($from, $tp).Text)
                if ($sb.Length -and $sb.ToString($sb.Length - 1, 1) -ne "`n") { [void]$sb.Append("`r`n") }
                [void]$sb.Append([Windows.Documents.TextRange]::new($inner.Document.ContentStart, $inner.Document.ContentEnd).Text.TrimEnd("`r", "`n"))
                $count++
                $tp = $tp.GetNextContextPosition('Forward'); $from = $tp
                continue
            }
        }
        $tp = $tp.GetNextContextPosition('Forward')
    }
    if ($from -and $from.CompareTo($End) -lt 0) { [void]$sb.Append([Windows.Documents.TextRange]::new($from, $End).Text) }
    if ($Tables) { $Tables.Value = $count }
    $sb.ToString()
}

function Invoke-WtMdCopy($View, $E) {
    if ($E.Command -ne [Windows.Input.ApplicationCommands]::Copy -or -not [object]::ReferenceEquals($E.OriginalSource, $View)) { return }
    $tables = 0
    $text = Get-WtMdSelectionText $View ([ref]$tables)
    if (-not $tables) { return }
    try { [Windows.Clipboard]::SetText($text); $E.Handled = $true } catch { }
}

function New-WtMdProps($B, $St) {
    $t = [Windows.Documents.Table]::new()
    Set-WtMdStyle $t 'Md.Props'
    foreach ($w in 1, 3) {
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new($w, 'Star')
        $t.Columns.Add($col)
    }
    $g = [Windows.Documents.TableRowGroup]::new()
    foreach ($it in $B.Items) {
        $tr = [Windows.Documents.TableRow]::new()
        foreach ($pair in @(@('Md.PropKey', $it.Key), @('Md.PropValue', $it.Value))) {
            $cell = [Windows.Documents.TableCell]::new()
            Set-WtMdStyle $cell $pair[0]
            $p = New-WtMdPara 'Md.PTight'
            $p.Inlines.Add((New-WtMdRun $pair[1]))
            $cell.Blocks.Add($p)
            $tr.Cells.Add($cell)
        }
        $g.Rows.Add($tr)
    }
    $t.RowGroups.Add($g)
    $t
}

# ---- 인쇄용 마크다운 FlowDocument 생성 (화면과 독립된 고정 용지 색 · 표 페이지 흐름 · 접힌 콜아웃 펼침)
$script:printBrushCache = @{}

function Get-WtMdPrintBrush([string]$Hex) {
    if (-not $Hex) { return $null }
    if (-not $script:printBrushCache.ContainsKey($Hex)) {
        $brush = [Windows.Media.SolidColorBrush]::new([Windows.Media.ColorConverter]::ConvertFromString($Hex))
        $brush.Freeze()
        $script:printBrushCache[$Hex] = $brush
    }
    $script:printBrushCache[$Hex]
}

function New-WtMdPrintPalette([bool]$Shading) {
    $ink = Get-WtMdPrintBrush '#1D2B3A'
    $sub = Get-WtMdPrintBrush '#465668'
    $muted = Get-WtMdPrintBrush '#526172'
    $paper = Get-WtMdPrintBrush '#FFFFFF'
    if ($Shading) {
        return @{
            Paper         = $paper
            Ink           = $ink
            SubInk        = $sub
            MutedInk      = $muted
            Border        = Get-WtMdPrintBrush '#DAE0E6'
            Divider       = Get-WtMdPrintBrush '#E6EDF4'
            ControlBorder = Get-WtMdPrintBrush '#74808F'
            QuoteBar      = Get-WtMdPrintBrush '#C2C8D0'
            Accent        = Get-WtMdPrintBrush '#226EBE'
            AccentSoft    = Get-WtMdPrintBrush '#E8F2FC'
            SubtleBg      = Get-WtMdPrintBrush '#F5F9FE'
            InlineCodeBg  = Get-WtMdPrintBrush '#DCEBFA'
            MarkBg        = Get-WtMdPrintBrush '#E8F2FC'
            Code          = @{
                Command  = Get-WtMdPrintBrush '#6639BA'
                String   = Get-WtMdPrintBrush '#0A3069'
                Keyword  = Get-WtMdPrintBrush '#C4243B'
                Variable = Get-WtMdPrintBrush '#953800'
                Comment  = $muted
                Inserted = Get-WtMdPrintBrush '#1A6E3E'
                Deleted  = Get-WtMdPrintBrush '#B42820'
                Number   = $ink
                Type     = $ink
                Attr     = $ink
            }
            Callout       = @{
                Blue   = @{ Bar = (Get-WtMdPrintBrush '#226EBE'); Title = (Get-WtMdPrintBrush '#226EBE'); Bg = (Get-WtMdPrintBrush '#E8F2FC') }
                Teal   = @{ Bar = (Get-WtMdPrintBrush '#0B6B69'); Title = (Get-WtMdPrintBrush '#0B6B69'); Bg = (Get-WtMdPrintBrush '#E2F1F0') }
                Green  = @{ Bar = (Get-WtMdPrintBrush '#1A6E3E'); Title = (Get-WtMdPrintBrush '#1A6E3E'); Bg = (Get-WtMdPrintBrush '#E6F4EC') }
                Orange = @{ Bar = (Get-WtMdPrintBrush '#8A5300'); Title = (Get-WtMdPrintBrush '#8A5300'); Bg = (Get-WtMdPrintBrush '#FCF2DE') }
                Red    = @{ Bar = (Get-WtMdPrintBrush '#B42820'); Title = (Get-WtMdPrintBrush '#B42820'); Bg = (Get-WtMdPrintBrush '#FBE9E7') }
                Purple = @{ Bar = (Get-WtMdPrintBrush '#6A44B5'); Title = (Get-WtMdPrintBrush '#6A44B5'); Bg = (Get-WtMdPrintBrush '#F0ECFA') }
                Gray   = @{ Bar = $sub; Title = $sub; Bg = (Get-WtMdPrintBrush '#EEF0F3') }
            }
        }
    }
    $plainCallout = @{ Bar = $sub; Title = $ink; Bg = $null }
    @{
        Paper         = $paper
        Ink           = $ink
        SubInk        = $sub
        MutedInk      = $muted
        Border        = Get-WtMdPrintBrush '#8C96A2'
        Divider       = Get-WtMdPrintBrush '#B8C0CA'
        ControlBorder = $muted
        QuoteBar      = $muted
        Accent        = $ink
        AccentSoft    = $null
        SubtleBg      = $null
        InlineCodeBg  = $null
        MarkBg        = $null
        Code          = @{
            Command  = $ink
            String   = $ink
            Keyword  = $ink
            Variable = $ink
            Comment  = $muted
            Inserted = $ink
            Deleted  = $ink
            Number   = $ink
            Type     = $ink
            Attr     = $ink
        }
        Callout       = @{
            Blue = $plainCallout; Teal = $plainCallout; Green = $plainCallout; Orange = $plainCallout
            Red = $plainCallout; Purple = $plainCallout; Gray = $plainCallout
        }
    }
}

function New-WtMdPrintTagChip([string]$TagText, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $clean = if ($TagText.StartsWith('#')) { $TagText } else { "#$TagText" }
    $chip = [Windows.Controls.Border]::new()
    $chip.CornerRadius = [Windows.CornerRadius]::new(3)
    $chip.Padding = [Windows.Thickness]::new([Math]::Round(6 * $sc, 1), [Math]::Round(1 * $sc, 1), [Math]::Round(6 * $sc, 1), [Math]::Round(1 * $sc, 1))
    $chip.Margin = [Windows.Thickness]::new(0, 0, [Math]::Round(5 * $sc, 1), 0)
    $chip.VerticalAlignment = 'Center'
    if ($Pctx.Shading) {
        $chip.Background = $pal.AccentSoft
        $chip.BorderThickness = [Windows.Thickness]::new(0)
    } else {
        $chip.Background = $pal.Paper
        $chip.BorderBrush = $pal.ControlBorder
        $chip.BorderThickness = [Windows.Thickness]::new(0.75)
    }
    $tb = [Windows.Controls.TextBlock]::new()
    $tb.Text = $clean
    $tb.FontFamily = $Pctx.UiFont
    $tb.FontSize = [Math]::Round(10.5 * $sc, 2)
    $tb.Foreground = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
    $chip.Child = $tb
    $ic = [Windows.Documents.InlineUIContainer]::new($chip)
    $ic.BaselineAlignment = 'Center'
    $ic
}

function New-WtMdPrintTaskBox([bool]$Checked, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $side = [Math]::Round(12 * $sc, 1)
    $box = [Windows.Controls.Border]::new()
    $box.Width = $side
    $box.Height = $side
    $box.CornerRadius = [Windows.CornerRadius]::new(2)
    $box.VerticalAlignment = 'Center'
    if ($Checked) {
        $box.Background = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
        $box.BorderThickness = [Windows.Thickness]::new(0)
        $path = [Windows.Shapes.Path]::new()
        $path.Data = [Windows.Media.Geometry]::Parse('M 2.5,6 L 5,8.5 L 9.5,3.5')
        $path.Stroke = $pal.Paper
        $path.StrokeThickness = 1.5
        $path.StrokeStartLineCap = 'Round'
        $path.StrokeEndLineCap = 'Round'
        $path.StrokeLineJoin = 'Round'
        $path.Stretch = 'Uniform'
        $path.Margin = [Windows.Thickness]::new([Math]::Round(2 * $sc, 1))
        $box.Child = $path
    } else {
        $box.Background = $pal.Paper
        $box.BorderBrush = $pal.ControlBorder
        $box.BorderThickness = [Windows.Thickness]::new(1)
    }
    $ic = [Windows.Documents.InlineUIContainer]::new($box)
    $ic.BaselineAlignment = 'Center'
    $ic
}

function New-WtMdPrintImage($ImgModel, $Pctx, [switch]$Inline) {
    if ((Get-WtMdLinkKind $ImgModel.Url) -ne 'file') { return $null }
    $resolved = Resolve-WtMdPath ([uri]::UnescapeDataString($ImgModel.Url)) $Pctx.BaseDir
    if (-not $resolved) { return $null }
    if ($script:imageExt -notcontains [IO.Path]::GetExtension($resolved).ToLowerInvariant()) { return $null }
    if (-not [IO.File]::Exists($resolved)) { return $null }
    try {
        $fi = [IO.FileInfo]::new($resolved)
        if ($fi.Length -le 0 -or $fi.Length -gt $script:imageMaxBytes) { return $null }
        $bytes = [IO.File]::ReadAllBytes($resolved)
        $ms = [IO.MemoryStream]::new($bytes, $false)
        try {
            $bmp = [Windows.Media.Imaging.BitmapImage]::new()
            $bmp.BeginInit()
            $bmp.CacheOption = 'OnLoad'
            $bmp.StreamSource = $ms
            $bmp.EndInit()
            $bmp.Freeze()
        } finally { $ms.Dispose() }
        $img = [Windows.Controls.Image]::new()
        $img.Source = $bmp
        $img.Stretch = 'Uniform'
        $img.StretchDirection = 'DownOnly'
        $img.HorizontalAlignment = 'Left'
        $wantW = if ($ImgModel.Width -gt 0) { [double]$ImgModel.Width } else { [double]$bmp.PixelWidth }
        $img.MaxWidth = [Math]::Max(32.0, [Math]::Min($wantW, $Pctx.ContentWidth))
        $img.MaxHeight = if ($Inline -and -not $ImgModel.Width) { [Math]::Min(220.0, $Pctx.MaxFigureHeight) } else { $Pctx.MaxFigureHeight }
        return $img
    } catch { return $null }
}

function Add-WtMdPrintInlines($Inlines, $Items, $Pctx) {
    foreach ($item in @($Items)) {
        if ($null -eq $item) { continue }
        $el = New-WtMdPrintInline $item $Pctx
        foreach ($node in @($el)) { if ($node) { $Inlines.Add($node) } }
    }
}

function New-WtMdPrintSpan($Items, $Pctx) {
    $sp = [Windows.Documents.Span]::new()
    Add-WtMdPrintInlines $sp.Inlines $Items $Pctx
    $sp
}

function New-WtMdPrintInline($Item, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    switch ($Item.T) {
        'text' { return [Windows.Documents.Run]::new($Item.Text) }
        'soft' { return [Windows.Documents.LineBreak]::new() }
        'br' { return [Windows.Documents.LineBreak]::new() }
        'em' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.FontStyle = 'Italic'; return $sp }
        'strong' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.FontWeight = 'SemiBold'; return $sp }
        'del' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.TextDecorations = [Windows.TextDecorations]::Strikethrough; return $sp }
        'ins' { $sp = New-WtMdPrintSpan $Item.Inl $Pctx; $sp.TextDecorations = [Windows.TextDecorations]::Underline; return $sp }
        'mark' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            if ($pal.MarkBg) { $sp.Background = $pal.MarkBg } else { $sp.FontWeight = 'SemiBold' }
            return $sp
        }
        'sup' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            $sp.BaselineAlignment = 'Superscript'
            $sp.FontSize = [Math]::Round(10 * $sc, 2)
            return $sp
        }
        'sub' {
            $sp = New-WtMdPrintSpan $Item.Inl $Pctx
            $sp.BaselineAlignment = 'Subscript'
            $sp.FontSize = [Math]::Round(10 * $sc, 2)
            return $sp
        }
        'span' { return New-WtMdPrintSpan $Item.Inl $Pctx }
        { $_ -in 'code', 'math' } {
            $run = [Windows.Documents.Run]::new($Item.Text)
            $run.FontFamily = $Pctx.MonoFont
            $run.FontSize = [Math]::Round(12 * $sc, 2)
            if ($pal.InlineCodeBg) { $run.Background = $pal.InlineCodeBg }
            return $run
        }
        'task' { return New-WtMdPrintTaskBox ([bool]$Item.Checked) $Pctx }
        'link' {
            if ($Item.Kind -eq 'anchor' -and $Item.Target -match '^\^') { return New-WtMdPrintSpan $Item.Inl $Pctx }
            $sp = [Windows.Documents.Span]::new()
            $sp.Foreground = $pal.Accent
            $sp.TextDecorations = [Windows.TextDecorations]::Underline
            Add-WtMdPrintInlines $sp.Inlines $Item.Inl $Pctx
            return $sp
        }
        'tag' {
            $run = [Windows.Documents.Run]::new("#$($Item.Text)")
            $run.Foreground = if ($Pctx.Shading) { $pal.Accent } else { $pal.SubInk }
            if ($pal.AccentSoft) { $run.Background = $pal.AccentSoft }
            return $run
        }
        'image' {
            $img = New-WtMdPrintImage $Item $Pctx -Inline
            if ($img) { return [Windows.Documents.InlineUIContainer]::new($img) }
            $label = if ($Item.Alt) { $Item.Alt } else { $Item.Url }
            $run = [Windows.Documents.Run]::new("[그림: $label]")
            $run.Foreground = $pal.MutedInk
            return $run
        }
        'fn' {
            $run = [Windows.Documents.Run]::new("[$($Item.Order)]")
            $run.BaselineAlignment = 'Superscript'
            $run.FontSize = [Math]::Round(10 * $sc, 2)
            $run.Foreground = $pal.Accent
            return $run
        }
        'fnback' { return $null }
    }
    $null
}

function New-WtMdPrintPara([double]$Bottom = 0.0, [double]$Top = 0.0) {
    $para = [Windows.Documents.Paragraph]::new()
    $para.Margin = [Windows.Thickness]::new(0, $Top, 0, $Bottom)
    $para
}

function New-WtMdPrintCode($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $lang = (([string]$Block.Lang) -split '\s+')[0].ToLowerInvariant()
    $renderer = $script:codeRenderers[$lang]
    if ($renderer) {
        try {
            $el = @(& $renderer.Render $Block.Text | Where-Object { $_ -is [Windows.UIElement] }) | Select-Object -Last 1
            if (-not $el) { throw '다이어그램을 만들지 못했습니다.' }
            $vb = [Windows.Controls.Viewbox]::new()
            $vb.Stretch = 'Uniform'
            $vb.StretchDirection = 'DownOnly'
            $vb.MaxWidth = [Math]::Max(80.0, $Pctx.ContentWidth - 20.0)
            $vb.MaxHeight = $Pctx.MaxFigureHeight
            $vb.HorizontalAlignment = 'Left'
            $vb.Child = $el
            $frame = [Windows.Controls.Border]::new()
            $frame.Resources.MergedDictionaries.Add($Pctx.DiagramTheme)
            $frame.Background = $pal.Paper
            $frame.BorderBrush = $pal.Border
            $frame.BorderThickness = [Windows.Thickness]::new(1)
            $frame.CornerRadius = [Windows.CornerRadius]::new(4)
            $frame.Padding = [Windows.Thickness]::new(8)
            $frame.HorizontalAlignment = 'Left'
            $frame.Child = $vb
            $holder = [Windows.Documents.BlockUIContainer]::new($frame)
            $holder.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
            return $holder
        } catch { }
    }
    $sec = [Windows.Documents.Section]::new()
    if ($pal.SubtleBg) { $sec.Background = $pal.SubtleBg }
    $sec.BorderBrush = $pal.Border
    $sec.BorderThickness = [Windows.Thickness]::new(1)
    $padX = [Math]::Round(10 * $sc, 1)
    $padY = [Math]::Round(8 * $sc, 1)
    $sec.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
    $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
    $para = New-WtMdPrintPara 0
    $para.FontFamily = $Pctx.MonoFont
    $para.FontSize = [Math]::Round(12 * $sc, 2)
    $para.LineHeight = [Math]::Round(18.5 * $sc, 2)
    $para.Foreground = $pal.Ink
    foreach ($tok in (Get-WtCodeTokens $Block.Text $lang)) {
        $parts = $tok.Text -split "`n"
        for ($idx = 0; $idx -lt $parts.Count; $idx++) {
            if ($idx -gt 0) { $para.Inlines.Add([Windows.Documents.LineBreak]::new()) }
            if (-not $parts[$idx]) { continue }
            $run = [Windows.Documents.Run]::new($parts[$idx])
            if ($tok.Kind -and $pal.Code.ContainsKey($tok.Kind)) { $run.Foreground = $pal.Code[$tok.Kind] }
            $para.Inlines.Add($run)
        }
    }
    $sec.Blocks.Add($para)
    $sec
}

function New-WtMdPrintTable($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $tbl = [Windows.Documents.Table]::new()
    $tbl.CellSpacing = 0
    $tbl.BorderBrush = $pal.Border
    $tbl.BorderThickness = [Windows.Thickness]::new(1)
    $tbl.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
    $colCount = @($Block.Align).Count
    foreach ($row in $Block.Rows) { $colCount = [Math]::Max($colCount, @($row.Cells).Count) }
    if ($colCount -lt 1) { $colCount = 1 }
    $weights = [double[]]::new($colCount)
    $wSum = 0.0
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $cw = 4.0
        foreach ($row in $Block.Rows) {
            if ($ci -lt @($row.Cells).Count) {
                $len = (Get-WtMdBlocksText $row.Cells[$ci]).Length
                if ($len -gt $cw) { $cw = [double]$len }
            }
        }
        $weights[$ci] = [Math]::Min($cw, 36.0)
        $wSum += $weights[$ci]
    }
    for ($ci = 0; $ci -lt $colCount; $ci++) {
        $col = [Windows.Documents.TableColumn]::new()
        $col.Width = [Windows.GridLength]::new((10.0 * $weights[$ci] / $wSum), 'Star')
        $tbl.Columns.Add($col)
    }
    $group = [Windows.Documents.TableRowGroup]::new()
    $padX = [Math]::Round(8 * $sc, 1)
    $padY = [Math]::Round(5 * $sc, 1)
    $rowCount = @($Block.Rows).Count
    for ($ri = 0; $ri -lt $rowCount; $ri++) {
        $row = $Block.Rows[$ri]
        $tr = [Windows.Documents.TableRow]::new()
        $isLastRow = ($ri -eq $rowCount - 1)
        for ($ci = 0; $ci -lt $colCount; $ci++) {
            $cell = [Windows.Documents.TableCell]::new()
            $cell.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
            $rightW = if ($ci -lt $colCount - 1) { 0.75 } else { 0.0 }
            $bottomW = if ($row.Header) { 1.0 } elseif ($isLastRow) { 0.0 } else { 0.75 }
            $cell.BorderBrush = if ($row.Header) { $pal.Border } else { $pal.Divider }
            $cell.BorderThickness = [Windows.Thickness]::new(0, 0, $rightW, $bottomW)
            if ($row.Header) {
                $cell.FontWeight = 'SemiBold'
                if ($pal.SubtleBg) { $cell.Background = $pal.SubtleBg }
            }
            $align = if ($ci -lt @($Block.Align).Count) { $Block.Align[$ci] } else { '' }
            if ($align) {
                $cell.TextAlignment = switch ($align) { 'center' { 'Center' } 'right' { 'Right' } default { 'Left' } }
            }
            if ($ci -lt @($row.Cells).Count) {
                foreach ($cb in $row.Cells[$ci]) { Add-WtMdPrintBlock $cell.Blocks $cb $Pctx $true }
            }
            if (-not $cell.Blocks.Count) { $cell.Blocks.Add((New-WtMdPrintPara 0)) }
            Set-WtMdEdgeMargins $cell.Blocks
            $tr.Cells.Add($cell)
        }
        $group.Rows.Add($tr)
    }
    $tbl.RowGroups.Add($group)
    $tbl
}

function New-WtMdPrintCallout($Block, $Pctx) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $cInfo = $pal.Callout[$Block.Color]
    if (-not $cInfo) { $cInfo = $pal.Callout['Blue'] }
    $sec = [Windows.Documents.Section]::new()
    if ($cInfo.Bg) { $sec.Background = $cInfo.Bg }
    $sec.BorderBrush = $cInfo.Bar
    $sec.BorderThickness = if ($Pctx.Shading) { [Windows.Thickness]::new(3, 0, 0, 0) } else { [Windows.Thickness]::new(3, 0.75, 0.75, 0.75) }
    $padX = [Math]::Round(12 * $sc, 1)
    $padY = [Math]::Round(8 * $sc, 1)
    $sec.Padding = [Windows.Thickness]::new($padX, $padY, $padX, $padY)
    $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))

    $headPara = New-WtMdPrintPara ([Math]::Round(5 * $sc, 1))
    $headPara.FontWeight = 'SemiBold'
    $headPara.Foreground = $cInfo.Title
    $headPara.KeepWithNext = $true
    $iconRun = [Windows.Documents.Run]::new([string][char]$Block.Icon)
    $iconRun.FontFamily = $Pctx.IconFont
    $headPara.Inlines.Add($iconRun)
    $headPara.Inlines.Add([Windows.Documents.Run]::new('  '))
    Add-WtMdPrintInlines $headPara.Inlines $Block.Title $Pctx
    $sec.Blocks.Add($headPara)

    $bodySec = [Windows.Documents.Section]::new()
    foreach ($child in $Block.Blocks) { Add-WtMdPrintBlock $bodySec.Blocks $child $Pctx $false }
    if ($bodySec.Blocks.Count) {
        Set-WtMdEdgeMargins $bodySec.Blocks
        $sec.Blocks.Add($bodySec)
    } else {
        $headPara.Margin = [Windows.Thickness]::new(0)
    }
    $sec
}

function New-WtMdPrintList($Block, $Pctx, [bool]$Nested) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    $list = [Windows.Documents.List]::new()
    $list.Margin = if ($Nested) { [Windows.Thickness]::new(0, [Math]::Round(3 * $sc, 1), 0, 0) } else { [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1)) }
    $list.Padding = [Windows.Thickness]::new([Math]::Round(22 * $sc, 1), 0, 0, 0)
    $hasTask = @($Block.Items | Where-Object { $null -ne $_.Task }).Count -gt 0
    $parentNum = [string]$Pctx.ParentNumber
    $outline = $Pctx.Outline -and $Block.Ordered -and ($parentNum -or $Block.Gaps)
    if ($Block.Ordered) {
        $list.MarkerStyle = if ($outline) { 'None' } else { 'Decimal' }
        $list.StartIndex = [Math]::Max(1, $Block.Start)
    } elseif ($hasTask) {
        $list.MarkerStyle = 'None'
    } else {
        $list.MarkerStyle = @('Disc', 'Circle', 'Square')[$Pctx.ListDepth % 3]
    }
    $smallMarker = [string]$list.MarkerStyle -in 'Circle', 'Square'
    if ($smallMarker) { $list.FontSize = [Math]::Round(8.5 * $sc, 2) }
    $Pctx.ListDepth++
    $num = $list.StartIndex
    try {
        foreach ($it in $Block.Items) {
            if ($Pctx.Outline) {
                if ($it.Order) { $num = [int]$it.Order }
                $Pctx.ParentNumber = if ($Block.Ordered) { "$parentNum$num." } else { '' }
            }
            $li = [Windows.Documents.ListItem]::new()
            $li.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(3 * $sc, 1))
            if ($smallMarker) { $li.FontSize = [Math]::Round(13.5 * $sc, 2) }
            foreach ($cb in $it.Blocks) { Add-WtMdPrintBlock $li.Blocks $cb $Pctx (-not $Block.Loose) }
            if (-not $li.Blocks.Count) { $li.Blocks.Add((New-WtMdPrintPara 0)) }
            $firstBlock = $li.Blocks.FirstBlock
            if ($null -ne $it.Task -and $firstBlock -is [Windows.Documents.Paragraph]) {
                $textSpan = [Windows.Documents.Span]::new()
                foreach ($inl in @($firstBlock.Inlines)) { [void]$firstBlock.Inlines.Remove($inl); $textSpan.Inlines.Add($inl) }
                if ($it.Task) { $textSpan.Foreground = $pal.MutedInk }
                $firstBlock.Inlines.Add((New-WtMdPrintTaskBox ([bool]$it.Task) $Pctx))
                $firstBlock.Inlines.Add([Windows.Documents.Run]::new('  '))
                $firstBlock.Inlines.Add($textSpan)
            } elseif ($hasTask -and -not $Block.Ordered -and $firstBlock -is [Windows.Documents.Paragraph]) {
                $dot = [Windows.Documents.Run]::new('•   ')
                if ($firstBlock.Inlines.FirstInline) { $firstBlock.Inlines.InsertBefore($firstBlock.Inlines.FirstInline, $dot) } else { $firstBlock.Inlines.Add($dot) }
            }
            if ($outline) {
                $labelTxt = if ($parentNum) { "$parentNum$num " } else { "$num. " }
                $labelRun = [Windows.Documents.Run]::new($labelTxt)
                if ($firstBlock -isnot [Windows.Documents.Paragraph]) {
                    $firstBlock = New-WtMdPrintPara 0
                    $li.Blocks.InsertBefore($li.Blocks.FirstBlock, $firstBlock)
                }
                if ($firstBlock.Inlines.FirstInline) { $firstBlock.Inlines.InsertBefore($firstBlock.Inlines.FirstInline, $labelRun) } else { $firstBlock.Inlines.Add($labelRun) }
            }
            $num++
            Set-WtMdEdgeMargins $li.Blocks
            $list.ListItems.Add($li)
        }
    } finally { $Pctx.ListDepth--; $Pctx.ParentNumber = $parentNum }
    $list
}

function Add-WtMdPrintBlock($Blocks, $Block, $Pctx, [bool]$Tight = $false) {
    $pal = $Pctx.Pal
    $sc = $Pctx.Scale
    switch ($Block.T) {
        'heading' {
            $lvl = [Math]::Clamp([int]$Block.Level, 1, 6)
            $hSizes = @(20.0, 16.5, 15.0, 14.0, 13.5, 13.5)
            $hLines = @(28.0, 24.0, 22.0, 21.0, 20.0, 20.0)
            $hTops  = @(18.0, 16.0, 12.0, 10.0, 8.0, 8.0)
            $hBots  = @(8.0, 6.0, 6.0, 4.0, 4.0, 4.0)
            $para = New-WtMdPrintPara ([Math]::Round($hBots[$lvl - 1] * $sc, 1)) ([Math]::Round($hTops[$lvl - 1] * $sc, 1))
            $para.FontSize = [Math]::Round($hSizes[$lvl - 1] * $sc, 2)
            $para.LineHeight = [Math]::Round($hLines[$lvl - 1] * $sc, 2)
            $para.FontWeight = 'SemiBold'
            $para.KeepWithNext = $true
            if ($lvl -eq 6) { $para.Foreground = $pal.SubInk }
            Add-WtMdPrintInlines $para.Inlines $Block.Inl $Pctx
            $Blocks.Add($para)
        }
        'para' {
            if (@($Block.Inl).Count -eq 1 -and $Block.Inl[0].T -eq 'image') {
                $img = New-WtMdPrintImage $Block.Inl[0] $Pctx
                if ($img) {
                    $holder = [Windows.Documents.BlockUIContainer]::new($img)
                    $holder.Margin = if ($Tight) { [Windows.Thickness]::new(0) } else { [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1)) }
                    $Blocks.Add($holder)
                    return
                }
            }
            $bottom = if ($Tight) { 0.0 } else { [Math]::Round(8 * $sc, 1) }
            $para = New-WtMdPrintPara $bottom
            Add-WtMdPrintInlines $para.Inlines $Block.Inl $Pctx
            $Blocks.Add($para)
        }
        'html' {
            $bottom = if ($Tight) { 0.0 } else { [Math]::Round(8 * $sc, 1) }
            $para = New-WtMdPrintPara $bottom
            Add-WtMdPrintInlines $para.Inlines @(Get-WtMdPlainInlines $Block.Text) $Pctx
            $Blocks.Add($para)
        }
        'list' { $Blocks.Add((New-WtMdPrintList $Block $Pctx $Tight)) }
        'quote' {
            $sec = [Windows.Documents.Section]::new()
            $sec.BorderBrush = $pal.QuoteBar
            $sec.BorderThickness = [Windows.Thickness]::new(3, 0, 0, 0)
            $sec.Padding = [Windows.Thickness]::new([Math]::Round(12 * $sc, 1), 3, 0, 3)
            $sec.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(9 * $sc, 1))
            $sec.Foreground = $pal.SubInk
            foreach ($child in $Block.Blocks) { Add-WtMdPrintBlock $sec.Blocks $child $Pctx $false }
            Set-WtMdEdgeMargins $sec.Blocks
            $Blocks.Add($sec)
        }
        'callout' { $Blocks.Add((New-WtMdPrintCallout $Block $Pctx)) }
        'code' { $Blocks.Add((New-WtMdPrintCode $Block $Pctx)) }
        'math' {
            $para = New-WtMdPrintPara ([Math]::Round(10 * $sc, 1))
            $para.FontFamily = $Pctx.MonoFont
            $para.FontSize = [Math]::Round(12.5 * $sc, 2)
            $para.TextAlignment = 'Center'
            $para.Padding = [Windows.Thickness]::new(10, 6, 10, 6)
            if ($pal.SubtleBg) { $para.Background = $pal.SubtleBg } else { $para.BorderBrush = $pal.Border; $para.BorderThickness = [Windows.Thickness]::new(1) }
            $para.Inlines.Add([Windows.Documents.Run]::new($Block.Text))
            $Blocks.Add($para)
        }
        'hr' {
            $line = [Windows.Controls.Border]::new()
            $line.Height = 1
            $line.Background = $pal.Divider
            $holder = [Windows.Documents.BlockUIContainer]::new($line)
            $holder.Margin = [Windows.Thickness]::new(0, [Math]::Round(8 * $sc, 1), 0, [Math]::Round(12 * $sc, 1))
            $Blocks.Add($holder)
        }
        'table' { $Blocks.Add((New-WtMdPrintTable $Block $Pctx)) }
        'props' {
            $tbl = [Windows.Documents.Table]::new()
            $tbl.CellSpacing = 0
            $tbl.BorderBrush = $pal.Border
            $tbl.BorderThickness = [Windows.Thickness]::new(1)
            $tbl.Margin = [Windows.Thickness]::new(0, 0, 0, [Math]::Round(10 * $sc, 1))
            if ($pal.SubtleBg) { $tbl.Background = $pal.SubtleBg }
            foreach ($wt in 2.5, 7.5) {
                $col = [Windows.Documents.TableColumn]::new()
                $col.Width = [Windows.GridLength]::new($wt, 'Star')
                $tbl.Columns.Add($col)
            }
            $grp = [Windows.Documents.TableRowGroup]::new()
            foreach ($it in $Block.Items) {
                $tr = [Windows.Documents.TableRow]::new()
                foreach ($pair in @(@($it.Key, $pal.SubInk), @($it.Value, $pal.Ink))) {
                    $cell = [Windows.Documents.TableCell]::new()
                    $cell.Padding = [Windows.Thickness]::new(8, 4, 8, 4)
                    $pCell = New-WtMdPrintPara 0
                    $pCell.Foreground = $pair[1]
                    $pCell.Inlines.Add([Windows.Documents.Run]::new([string]$pair[0]))
                    $cell.Blocks.Add($pCell)
                    $tr.Cells.Add($cell)
                }
                $grp.Rows.Add($tr)
            }
            $tbl.RowGroups.Add($grp)
            $Blocks.Add($tbl)
        }
        'footnotes' {
            $sec = [Windows.Documents.Section]::new()
            $sec.BorderBrush = $pal.Border
            $sec.BorderThickness = [Windows.Thickness]::new(0, 1, 0, 0)
            $sec.Padding = [Windows.Thickness]::new(0, [Math]::Round(10 * $sc, 1), 0, 0)
            $sec.Margin = [Windows.Thickness]::new(0, [Math]::Round(12 * $sc, 1), 0, 0)
            $sec.FontSize = [Math]::Round(11.5 * $sc, 2)
            $sec.Foreground = $pal.SubInk
            foreach ($it in $Block.Items) {
                $before = $sec.Blocks.Count
                foreach ($child in $it.Blocks) { Add-WtMdPrintBlock $sec.Blocks $child $Pctx $true }
                $firstP = $sec.Blocks | Select-Object -Skip $before -First 1
                if ($firstP -is [Windows.Documents.Paragraph]) {
                    $numRun = [Windows.Documents.Run]::new("$($it.Order). ")
                    if ($firstP.Inlines.FirstInline) { $firstP.Inlines.InsertBefore($firstP.Inlines.FirstInline, $numRun) } else { $firstP.Inlines.Add($numRun) }
                }
            }
            $Blocks.Add($sec)
        }
    }
}

<#
인쇄 · PDF 출력용 FlowDocument를 만든다.
  Text          마크다운 본문
  Title         문서 제목 (IncludeMeta일 때 맨 위에 표시)
  Tags          태그 목록 (IncludeMeta일 때 제목 아래 칩으로 표시)
  Meta          보조 정보(예: '수정일 2026-12-21 10:15')
  IncludeMeta   제목 · 태그 · 수정일 포함 여부
  Shading       배경색 · 코드 음영 인쇄 여부 ($false면 색 바탕을 빼고 흑백 친화 테두리 · 잉크로)
  RawMarkdown   원문 마크다운(고정폭 줄바꿈)으로 인쇄 여부
  FontScale     글자 배율 (0.8 · 0.9 · 1.0 · 1.1 · 1.25)
  PageWidth     용지 폭 (DIP)
  PageHeight    용지 높이 (DIP)
  PagePadding   용지 여백 (DIP, 머리글 · 바닥글 자리 포함)
  BaseDir       상대 경로 그림의 기준 폴더
  Outline       하위 번호 목록을 1.1 1.2 형식으로 그릴지 여부
#>
function New-WtMarkdownPrintDocument {
    param(
        [AllowEmptyString()][string]$Text = '',
        [string]$Title = '',
        [string[]]$Tags = @(),
        [string]$Meta = '',
        [bool]$IncludeMeta = $true,
        [bool]$Shading = $true,
        [bool]$RawMarkdown = $false,
        [double]$FontScale = 1.0,
        [double]$PageWidth = 793.7,
        [double]$PageHeight = 1122.5,
        [Windows.Thickness]$PagePadding = ([Windows.Thickness]::new(75.6)),
        [string]$BaseDir = '',
        [bool]$Outline = $false
    )
    $sc = [Math]::Clamp($FontScale, 0.5, 2.5)
    $pal = New-WtMdPrintPalette $Shading
    $uiFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'UI'))
    $monoFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'Mono'))
    $iconFont = [Windows.Media.FontFamily]::new((Get-WtFontName 'Icon'))
    $contentW = [Math]::Max(120.0, $PageWidth - $PagePadding.Left - $PagePadding.Right)
    $contentH = [Math]::Max(160.0, $PageHeight - $PagePadding.Top - $PagePadding.Bottom)

    $diaTheme = New-WtThemeDictionary
    $diaTheme['B.Card'] = $pal.Paper
    $diaTheme['B.Text'] = $pal.Ink
    $diaTheme['B.SubText'] = $pal.SubInk
    if (-not $Shading) {
        $diaTheme['B.Dia.NodeBg'] = $pal.Paper
        $diaTheme['B.Dia.GroupBg'] = $pal.Paper
        $diaTheme['B.Dia.NoteBg'] = $pal.Paper
        $diaTheme['B.Dia.NodeLine'] = $pal.ControlBorder
        $diaTheme['B.Dia.GroupLine'] = $pal.Border
        $diaTheme['B.Dia.NoteLine'] = $pal.ControlBorder
        $diaTheme['B.Dia.Line'] = $pal.SubInk
    }

    $pctx = @{
        Pal             = $pal
        Shading         = $Shading
        Scale           = $sc
        UiFont          = $uiFont
        MonoFont        = $monoFont
        IconFont        = $iconFont
        ContentWidth    = $contentW
        MaxFigureHeight = [Math]::Max(140.0, $contentH * 0.72)
        BaseDir         = $BaseDir
        ListDepth       = 0
        Outline         = $Outline
        ParentNumber    = ''
        DiagramTheme    = $diaTheme
    }

    $doc = [Windows.Documents.FlowDocument]::new()
    $doc.PageWidth = $PageWidth
    $doc.PageHeight = $PageHeight
    $doc.ColumnWidth = [double]::PositiveInfinity
    $doc.PagePadding = $PagePadding
    $doc.Background = $pal.Paper
    $doc.Foreground = $pal.Ink
    $doc.FontFamily = $uiFont
    $doc.FontSize = [Math]::Round(13.5 * $sc, 2)
    $doc.LineHeight = [Math]::Round(21.5 * $sc, 2)
    $doc.TextAlignment = 'Left'
    $doc.IsOptimalParagraphEnabled = $false
    $doc.IsHyphenationEnabled = $false

    $cleanTags = @($Tags | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim() })
    if ($IncludeMeta -and ($Title -or $cleanTags.Count -or $Meta)) {
        if ($Title) {
            $titlePara = New-WtMdPrintPara ([Math]::Round($(if ($cleanTags.Count -or $Meta) { 6 } else { 14 }) * $sc, 1))
            $titlePara.FontSize = [Math]::Round(22 * $sc, 2)
            $titlePara.FontWeight = 'SemiBold'
            $titlePara.LineHeight = [Math]::Round(30 * $sc, 2)
            $titlePara.Foreground = $pal.Ink
            $titlePara.KeepWithNext = $true
            $titlePara.Inlines.Add([Windows.Documents.Run]::new($Title))
            $doc.Blocks.Add($titlePara)
        }
        if ($cleanTags.Count -or $Meta) {
            $metaPara = New-WtMdPrintPara ([Math]::Round(14 * $sc, 1))
            $metaPara.KeepWithNext = $true
            foreach ($tg in $cleanTags) {
                $metaPara.Inlines.Add((New-WtMdPrintTagChip $tg $pctx))
            }
            if ($Meta) {
                if ($cleanTags.Count) { $metaPara.Inlines.Add([Windows.Documents.Run]::new(' ')) }
                $metaRun = [Windows.Documents.Run]::new($Meta)
                $metaRun.FontSize = [Math]::Round(11.5 * $sc, 2)
                $metaRun.Foreground = $pal.MutedInk
                $metaPara.Inlines.Add($metaRun)
            }
            $doc.Blocks.Add($metaPara)
        }
    }

    if ($RawMarkdown) {
        $rawSrc = ([string]$Text).Replace("`r`n", "`n").Replace("`r", "`n")
        $rawLines = $rawSrc.Split([char]"`n")
        $rawSize = [Math]::Round(12.5 * $sc, 2)
        $rawLineH = [Math]::Round(19 * $sc, 2)
        foreach ($ln in $rawLines) {
            $rp = New-WtMdPrintPara 0
            $rp.FontFamily = $monoFont
            $rp.FontSize = $rawSize
            $rp.LineHeight = $rawLineH
            $rp.Foreground = $pal.Ink
            $rp.Inlines.Add([Windows.Documents.Run]::new($(if ($ln.Length) { $ln } else { ' ' })))
            $doc.Blocks.Add($rp)
        }
    } else {
        $model = ConvertTo-WtMarkdownModel $Text
        $bodyStart = $doc.Blocks.Count
        foreach ($blk in $model.Blocks) { Add-WtMdPrintBlock $doc.Blocks $blk $pctx $false }
        if ($bodyStart -eq 0) {
            Set-WtMdEdgeMargins $doc.Blocks
        } elseif ($doc.Blocks.LastBlock) {
            $lastM = $doc.Blocks.LastBlock.Margin
            $doc.Blocks.LastBlock.Margin = [Windows.Thickness]::new($lastM.Left, $lastM.Top, $lastM.Right, 0)
        }
    }

    if (-not $doc.Blocks.Count) {
        $emptyPara = New-WtMdPrintPara 0
        $emptyPara.Inlines.Add([Windows.Documents.Run]::new(' '))
        $doc.Blocks.Add($emptyPara)
    }
    $doc
}

Register-WtSettingHandler {
    param($key, $value)
    if ($key -ne 'ui.fontScale') { return }
    foreach ($w in @($script:views)) {
        $v = $w.Target
        if ($v -and $v.Tag.Remeasure) { Set-WtMarkdownText $v $v.Tag.Text }
    }
}

Export-ModuleMember -Function Register-WtMarkdownCodeRenderer, Register-WtMarkdownCallout, ConvertTo-WtMarkdownModel,
    Get-WtMarkdownSnippet, Get-WtMarkdownHeadings, New-WtMarkdownView, Set-WtMarkdownText, Invoke-WtMarkdownLink,
    Get-WtMarkdownUnits, New-WtMarkdownUnitSection, New-WtMarkdownItemMarker, Set-WtMarkdownItemMarker,
    Get-WtMarkdownTableView, Get-WtMarkdownTableBlock, Get-WtMarkdownPositionFromPoint, Select-WtMarkdownRange, Get-WtMarkdownSelectedText,
    New-WtMarkdownPrintDocument
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Markdown.psm1 끝 ----

# ---- core\Mermaid.psm1 ----
New-Module -Name 'WorkTool.Mermaid' -ScriptBlock {
# Mermaid 다이어그램. 마크다운의 ```mermaid 코드 블록을 그린다 (Markdown.psm1에 코드 블록 그리기로 등록).
# 이 창에는 브라우저(WebBrowser)를 넣을 수 없어서, 자주 쓰는 문법을 직접 읽고 배치해서 WPF 도형으로 그린다.
#
# 지원
# - flowchart · graph: 방향 TB TD BT LR RL, 노드 모양 14종, 선(실선 · 점선 · 굵은 선 · 안 보이는 선), 끝(화살표 · 원 · X),
#   라벨(-->|글| 와 -- 글 -->), A & B 묶음, subgraph(중첩 포함)
# - sequenceDiagram: participant · actor(as 별칭), 메시지 화살표 10종, Note(left of · right of · over),
#   loop · alt/else · opt · par/and · critical/option · break · rect, autonumber
# - stateDiagram · stateDiagram-v2: 상태, [*] 시작 · 끝, 전이 라벨, state "설명" as X, X : 설명, 복합 상태 { }, choice · fork · join
# 그 밖의 종류(gantt · classDiagram · pie …)는 NotSupportedException을 던진다 → 마크다운 쪽이 원문을 코드 블록으로 보여 준다.
# 색 · 모양 꾸미기(style · classDef · class · linkStyle)와 click은 읽고 무시한다. 색은 Theme.psm1의 Dia.* 만 쓴다.
#
# 1) ConvertFrom-WtMermaid: 글 → 모델                              (WPF 없이 동작)
# 2) Get-WtMermaidLayout: 모델 → 도형 목록(좌표). 글자 크기 재는 함수를 받는다  (WPF 없이 동작)
# 3) New-WtMermaidView: 글 → 그림 요소(Viewbox + Canvas)             (WPF)

$ErrorActionPreference = 'Stop'

$script:gap = @{
    Margin   = 8    # 그림 가장자리
    PadX     = 16   # 노드 안 글자 좌우 여백
    PadY     = 10   # 노드 안 글자 위아래 여백
    NodeSep  = 32   # 같은 층 노드 사이
    DummySep = 16   # 같은 층에서 선이 지나가는 점 · 라벨 사이
    RankGap  = 24   # 층 사이. 선 하나는 두 층을 건너므로 노드 사이는 48 + 라벨 높이
    GroupPad = 12   # subgraph 상자 안 여백
    Arrow    = 9    # 화살표 길이
}

# ---- 글 → 모델
function New-WtMmdMap { [Collections.Specialized.OrderedDictionary]::new([StringComparer]::Ordinal) }

function ConvertFrom-WtMermaid([string]$Text) {
    $lines = @(([string]$Text).Replace("`r", '') -split "`n")
    $title = ''
    $i = 0
    while ($i -lt $lines.Count -and -not $lines[$i].Trim()) { $i++ }
    if ($i -lt $lines.Count -and $lines[$i].Trim() -eq '---') {
        $i++
        while ($i -lt $lines.Count -and $lines[$i].Trim() -ne '---') {
            if ($lines[$i] -match '^\s*title:\s*(.+)$') { $title = $Matches[1].Trim().Trim('"', "'") }
            $i++
        }
        $i++
    }
    $stmts = Split-WtMmdStatements @($lines | Select-Object -Skip $i)
    if (-not $stmts.Count) { throw '다이어그램 내용이 없습니다.' }
    $kind = ($stmts[0] -split '\s+')[0].ToLowerInvariant()
    $m = switch -Regex ($kind) {
        '^(graph|flowchart)(-elk)?$' { ConvertFrom-WtMmdFlowchart $stmts }
        '^sequencediagram$' { ConvertFrom-WtMmdSequence $stmts }
        '^statediagram(-v2)?$' { ConvertFrom-WtMmdState $stmts }
        default { throw [NotSupportedException]::new("'$kind' 종류는 아직 지원하지 않습니다 (flowchart · sequenceDiagram · stateDiagram만 그립니다).") }
    }
    if ($title -and -not $m.Title) { $m.Title = $title }
    $m
}

function Split-WtMmdStatements([string[]]$Lines) {
    $out = [Collections.Generic.List[string]]::new()
    foreach ($raw in $Lines) {
        $line = ([string]$raw).Trim()
        if (-not $line -or $line.StartsWith('%%')) { continue }
        $buf = [Text.StringBuilder]::new()
        $quote = $false
        $depth = 0
        foreach ($ch in $line.ToCharArray()) {
            if ($ch -eq '"') { $quote = -not $quote }
            elseif (-not $quote) {
                if ('[({'.IndexOf($ch) -ge 0) { $depth++ }
                elseif (')]}'.IndexOf($ch) -ge 0) { if ($depth -gt 0) { $depth-- } }
                elseif ($ch -eq ';' -and $depth -eq 0) {
                    $s = $buf.ToString().Trim()
                    if ($s) { $out.Add($s) }
                    [void]$buf.Clear()
                    continue
                }
            }
            [void]$buf.Append($ch)
        }
        $s = $buf.ToString().Trim()
        if ($s) { $out.Add($s) }
    }
    , $out.ToArray()
}

function ConvertTo-WtMmdText([string]$Text) {
    $t = ([string]$Text).Trim()
    if ($t.Length -ge 2 -and $t.StartsWith('"') -and $t.EndsWith('"')) { $t = $t.Substring(1, $t.Length - 2) }
    if ($t.Length -ge 2 -and $t.StartsWith('`') -and $t.EndsWith('`')) { $t = $t.Substring(1, $t.Length - 2) -replace '\*\*|__', '' }
    $t = $t -replace '<br\s*/?>', "`n"
    $t = $t -replace '#quot;', '"' -replace '#amp;', '&' -replace '#lt;', '<' -replace '#gt;', '>' -replace '#35;', '#' -replace '#59;', ';'
    $t = $t -replace '<[^>]+>', ''
    (@($t -split "`n") | ForEach-Object { $_.Trim() }) -join "`n"
}

function New-WtMmdFlowModel([string]$Dir) {
    @{ Type = 'flowchart'; Dir = $Dir; Nodes = (New-WtMmdMap); Edges = [Collections.Generic.List[object]]::new(); Groups = (New-WtMmdMap); Title = '' }
}

function Add-WtMmdNode($M, [string]$Id, $Text, [string]$Shape, $Group, [string]$DefaultShape = 'rect') {
    if (-not $M.Nodes.Contains($Id)) { $M.Nodes[$Id] = @{ Id = $Id; Text = $Id; Shape = $DefaultShape; Group = $null } }
    $n = $M.Nodes[$Id]
    if ($null -ne $Text) { $n.Text = ConvertTo-WtMmdText $Text }
    if ($Shape) { $n.Shape = $Shape }
    if ($Group) { $n.Group = $Group }
    $Id
}

function ConvertFrom-WtMmdFlowchart([string[]]$Stmts) {
    $dir = 'TB'
    if ($Stmts[0] -match '^\S+\s+(TB|TD|BT|LR|RL)\b') { $dir = $Matches[1].ToUpperInvariant() }
    if ($dir -eq 'TD') { $dir = 'TB' }
    $m = New-WtMmdFlowModel $dir
    $stack = [Collections.Generic.List[string]]::new()
    for ($i = 1; $i -lt $Stmts.Count; $i++) {
        $s = $Stmts[$i]
        $group = if ($stack.Count) { $stack[$stack.Count - 1] } else { $null }
        if ($s -match '^subgraph\b\s*(.*)$') {
            $g = Read-WtMmdSubgraphHead $Matches[1] $m.Groups.Count
            $g.Parent = $group
            $m.Groups[$g.Id] = $g
            $stack.Add($g.Id)
            continue
        }
        if ($s -match '^end\s*$') { if ($stack.Count) { $stack.RemoveAt($stack.Count - 1) }; continue }
        if ($s -match '^(direction|classDef|class|style|linkStyle|click|accTitle|accDescr)\b') { continue }
        Read-WtMmdChain $m $s $group
    }
    $m
}

function Read-WtMmdSubgraphHead([string]$Rest, [int]$N) {
    $r = $Rest.Trim()
    if ($r -match '^([^\s\[\]"]+)\s*\[(.*)\]$') { return @{ Id = $Matches[1]; Title = (ConvertTo-WtMmdText $Matches[2]) } }
    if ($r -match '^"(.*)"$') { return @{ Id = "subgraph$N"; Title = $Matches[1] } }
    if (-not $r) { return @{ Id = "subgraph$N"; Title = '' } }
    @{ Id = $r; Title = $r }
}

$script:shapes = @(
    @('(((', ')))', 'dcircle'), @('([', '])', 'stadium'), @('[[', ']]', 'subroutine'), @('[(', ')]', 'cylinder'),
    @('((', '))', 'circle'), @('{{', '}}', 'hexagon'), @('[/', '/]', 'para'), @('[/', '\]', 'trap'),
    @('[\', '\]', 'paraAlt'), @('[\', '/]', 'trapAlt'), @('>', ']', 'asym'), @('[', ']', 'rect'),
    @('(', ')', 'round'), @('{', '}', 'diamond')
)
$script:idRe = [regex]::new('\G\s*([\p{L}\p{N}_]+(?:[-.][\p{L}\p{N}_]+)*)')
$script:classRe = [regex]::new('\G:::[\w-]+')
$endPat = '(?<h>>|[ox](?![\p{L}\p{N}_]))?'
$script:edgeRes = @(
    [regex]::new('\G\s*(?<s>[<ox])?==\s+(?<t>[^=|>][^=|]*?)\s*(?<e>={2,})' + $endPat)   # == 글 ==>
    [regex]::new('\G\s*(?<s>[<ox])?-\.\s+(?<t>[^|.>-][^|]*?)\s*(?<e>\.-+)' + $endPat)   # -. 글 .->
    [regex]::new('\G\s*(?<s>[<ox])?--\s+(?<t>[^|>-][^|]*?)\s+(?<e>-{2,})' + $endPat)    # -- 글 -->
    [regex]::new('\G\s*(?<s>[<ox])?(?<e>-{2,}|={2,}|-\.+-|~{3,})' + $endPat)            # --> --- -.-> ==> ~~~
)
$script:pipeRe = [regex]::new('\G\s*\|(?<p>[^|]*)\|')

function Read-WtMmdChain($M, [string]$S, $Group) {
    $pos = [ref]0
    $left = Read-WtMmdNodeGroup $M $S $pos $Group
    if (-not $left) { return }   # 읽지 못하는 문장은 건너뛴다
    while ($pos.Value -lt $S.Length) {
        $edge = Read-WtMmdEdge $S $pos
        if (-not $edge) { return }
        $right = Read-WtMmdNodeGroup $M $S $pos $Group
        if (-not $right) { return }
        foreach ($a in $left) {
            foreach ($b in $right) {
                $M.Edges.Add(@{ From = $a; To = $b; Text = $edge.Text; Style = $edge.Style; Start = $edge.Start; End = $edge.End; Len = $edge.Len })
            }
        }
        $left = $right
    }
}

function Read-WtMmdNodeGroup($M, [string]$S, [ref]$Pos, $Group) {
    $ids = [Collections.Generic.List[string]]::new()
    while ($true) {
        $id = Read-WtMmdNode $M $S $Pos $Group
        if (-not $id) { break }
        $ids.Add($id)
        $mm = [regex]::Match($S.Substring($Pos.Value), '^\s*&\s*')
        if (-not $mm.Success) { break }
        $Pos.Value += $mm.Length
    }
    , $ids.ToArray()
}

function Find-WtMmdClose([string]$S, [int]$Start, [string]$Close) {
    $i = $Start
    if ($i -lt $S.Length -and $S[$i] -eq '"') {
        $q = $S.IndexOf('"', $i + 1)
        if ($q -lt 0) { return -1 }
        $i = $q + 1
    }
    $S.IndexOf($Close, $i, [StringComparison]::Ordinal)
}

function Read-WtMmdNode($M, [string]$S, [ref]$Pos, $Group) {
    $mm = $script:idRe.Match($S, $Pos.Value)
    if (-not $mm.Success) { return $null }
    $id = $mm.Groups[1].Value
    if ($id -eq 'end') { return $null }
    $p = $mm.Index + $mm.Length
    $rest = $S.Substring($p)
    $best = $null
    foreach ($sh in $script:shapes) {
        if ($best -and $best.Open -ne $sh[0]) { break }
        if (-not $rest.StartsWith($sh[0], [StringComparison]::Ordinal)) { continue }
        $start = $p + $sh[0].Length
        $close = Find-WtMmdClose $S $start $sh[1]
        if ($close -lt 0) { continue }
        if (-not $best -or $close -lt $best.At) { $best = @{ Open = $sh[0]; At = $close; Len = $sh[1].Length; Shape = $sh[2]; Start = $start } }
    }
    $text = $null
    $shape = $null
    if ($best) {
        $text = $S.Substring($best.Start, $best.At - $best.Start)
        $shape = $best.Shape
        $p = $best.At + $best.Len
    }
    $cm = $script:classRe.Match($S, $p)
    if ($cm.Success) { $p += $cm.Length }
    $Pos.Value = $p
    Add-WtMmdNode $M $id $text $shape $Group
}

function Get-WtMmdEnd([string]$C) {
    switch -CaseSensitive ($C) { '>' { 'arrow' } '<' { 'arrow' } 'o' { 'circle' } 'x' { 'cross' } default { 'none' } }
}

function Read-WtMmdEdge([string]$S, [ref]$Pos) {
    for ($k = 0; $k -lt $script:edgeRes.Count; $k++) {
        $mm = $script:edgeRes[$k].Match($S, $Pos.Value)
        if (-not $mm.Success) { continue }
        $Pos.Value = $mm.Index + $mm.Length
        $body = $mm.Groups['e'].Value
        $text = if ($mm.Groups['t'].Success) { $mm.Groups['t'].Value } else { '' }
        $pm = $script:pipeRe.Match($S, $Pos.Value)
        if ($pm.Success) { $text = $pm.Groups['p'].Value; $Pos.Value = $pm.Index + $pm.Length }
        $head = $mm.Groups['h'].Value
        $style = if ($k -eq 0 -or $body.Contains('=')) { 'thick' }
        elseif ($k -eq 1 -or $body.Contains('.')) { 'dotted' }
        elseif ($body.StartsWith('~')) { 'invisible' }
        else { 'normal' }
        $len = if ($style -eq 'dotted') { @($body.ToCharArray() | Where-Object { $_ -eq '.' }).Count }
        else { $body.Length - $(if ($head) { 1 } else { 2 }) }
        return @{
            Text = (ConvertTo-WtMmdText $text); Style = $style; Len = [Math]::Max(1, $len)
            Start = (Get-WtMmdEnd $mm.Groups['s'].Value); End = (Get-WtMmdEnd $head)
        }
    }
    $null
}

function ConvertFrom-WtMmdState([string[]]$Stmts) {
    $m = New-WtMmdFlowModel 'TB'
    $m.Kind = 'state'
    $stack = [Collections.Generic.List[string]]::new()
    $inNote = $false
    $idp = '[\p{L}\p{N}_.-]+'
    for ($i = 1; $i -lt $Stmts.Count; $i++) {
        $s = $Stmts[$i]
        if ($inNote) { if ($s -match '^end\s+note$') { $inNote = $false }; continue }
        $group = if ($stack.Count) { $stack[$stack.Count - 1] } else { $null }
        $scope = if ($group) { $group } else { 'root' }
        if ($s -match '^direction\s+(TB|TD|BT|LR|RL)$') {
            if (-not $stack.Count) { $m.Dir = $Matches[1].ToUpperInvariant() -replace 'TD', 'TB' }
            continue
        }
        if ($s -match '^note\s') { if (-not $s.Contains(':')) { $inNote = $true }; continue }
        if ($s -eq '}') { if ($stack.Count) { $stack.RemoveAt($stack.Count - 1) }; continue }
        if ($s -eq '--' -or $s -match '^(classDef|class|style|accTitle|accDescr|scale|hide)\b') { continue }
        if ($s -match "^state\s+(?:`"([^`"]*)`"\s+as\s+)?($idp)\s*\{$") {
            $gid = $Matches[2]
            $title = if ($Matches[1]) { $Matches[1] } elseif ($m.Nodes.Contains($gid)) { $m.Nodes[$gid].Text } else { $gid }
            $m.Groups[$gid] = @{ Id = $gid; Title = $title; Parent = $group }
            $stack.Add($gid)
            continue
        }
        if ($s -match "^state\s+($idp)\s*<<(choice|fork|join)>>$") {
            [void](Add-WtMmdNode $m $Matches[1] '' $(if ($Matches[2] -eq 'choice') { 'choice' } else { 'fork' }) $group 'round')
            continue
        }
        if ($s -match "^state\s+`"([^`"]*)`"\s+as\s+($idp)$") { [void](Add-WtMmdNode $m $Matches[2] $Matches[1] $null $group 'round'); continue }
        if ($s -match "^state\s+($idp)$") { [void](Add-WtMmdNode $m $Matches[1] $null $null $group 'round'); continue }
        if ($s -match "^($idp|\[\*\])\s*-->\s*($idp|\[\*\])\s*(?::\s*(.*))?$") {
            $a = $Matches[1]; $b = $Matches[2]; $label = [string]$Matches[3]
            $a = if ($a -eq '[*]') { Add-WtMmdNode $m "[*]start.$scope" '' 'start' $group } else { Add-WtMmdNode $m $a $null $null $group 'round' }
            $b = if ($b -eq '[*]') { Add-WtMmdNode $m "[*]end.$scope" '' 'end' $group } else { Add-WtMmdNode $m $b $null $null $group 'round' }
            $m.Edges.Add(@{ From = $a; To = $b; Text = (ConvertTo-WtMmdText $label); Style = 'normal'; Start = 'none'; End = 'arrow'; Len = 1 })
            continue
        }
        if ($s -match "^($idp)\s*:\s*(.+)$") {
            $id = Add-WtMmdNode $m $Matches[1] $null $null $group 'round'
            $n = $m.Nodes[$id]
            $n.Text = "$($n.Text)`n$(ConvertTo-WtMmdText $Matches[2])"
            continue
        }
        if ($s -match "^($idp)$") { [void](Add-WtMmdNode $m $Matches[1] $null $null $group 'round') }
    }
    foreach ($gid in @($m.Groups.Keys)) {
        $members = @($m.Nodes.Values | Where-Object { $_.Group -ceq $gid } | ForEach-Object { $_.Id })
        if (-not $members.Count) { continue }
        if ($m.Nodes.Contains($gid)) { $m.Nodes.Remove($gid) }
        $in = if ($m.Nodes.Contains("[*]start.$gid")) { "[*]start.$gid" } else { $members[0] }
        $out = if ($m.Nodes.Contains("[*]end.$gid")) { "[*]end.$gid" } else { $members[$members.Count - 1] }
        foreach ($e in $m.Edges) {
            if ($e.To -ceq $gid) { $e.To = $in }
            if ($e.From -ceq $gid) { $e.From = $out }
        }
    }
    $m
}

$script:msgRe = [regex]::new('^(?<from>[^\s>:+-](?:[^>:]*?[^\s>:-])?)\s*(?<arrow><<-->>|<<->>|-->>|->>|--x|-x|--\)|-\)|-->|->)\s*(?<act>[+-])?\s*(?<to>[^\s:+-][^:]*?)\s*(?::\s*(?<text>.*))?$')

function Add-WtMmdParticipant($M, [string]$Id, [string]$Label, [bool]$Actor) {
    if (-not $M.Participants.Contains($Id)) { $M.Participants[$Id] = @{ Id = $Id; Label = $Id; Actor = $false } }
    $p = $M.Participants[$Id]
    if ($Label) { $p.Label = ConvertTo-WtMmdText $Label }
    if ($Actor) { $p.Actor = $true }
}

function ConvertFrom-WtMmdSequence([string[]]$Stmts) {
    $m = @{ Type = 'sequence'; Participants = (New-WtMmdMap); Items = [Collections.Generic.List[object]]::new(); AutoNumber = $false; Title = '' }
    $open = [Collections.Generic.List[string]]::new()   # 열린 블록 (box는 그리지 않는다)
    for ($i = 1; $i -lt $Stmts.Count; $i++) {
        $s = $Stmts[$i] -replace '^create\s+', ''
        if ($s -match '^(participant|actor)\s+(.+?)(?:\s+as\s+(.+))?$') {
            Add-WtMmdParticipant $m $Matches[2].Trim() ([string]$Matches[3]) ($Matches[1] -eq 'actor')
            continue
        }
        if ($s -match '^autonumber\b') { $m.AutoNumber = $true; continue }
        if ($s -match '^title\s*:?\s*(.*)$') { $m.Title = $Matches[1]; continue }
        if ($s -match '^(activate|deactivate|destroy|links?|properties|details)\b') { continue }
        if ($s -match '^box\b') { $open.Add('box'); continue }
        if ($s -match '^(loop|alt|opt|par_over|par|critical|break|rect)\b\s*(.*)$') {
            $kind = $Matches[1]
            $open.Add($kind)
            $m.Items.Add(@{ K = 'start'; Kind = $kind; Text = $(if ($kind -eq 'rect') { '' } else { ConvertTo-WtMmdText $Matches[2] }) })
            continue
        }
        if ($s -match '^(else|and|option)\b\s*(.*)$') { $m.Items.Add(@{ K = 'else'; Text = (ConvertTo-WtMmdText $Matches[2]) }); continue }
        if ($s -match '^end$') {
            if ($open.Count) {
                $k = $open[$open.Count - 1]
                $open.RemoveAt($open.Count - 1)
                if ($k -ne 'box') { $m.Items.Add(@{ K = 'end' }) }
            }
            continue
        }
        if ($s -match '^note\s+(left of|right of|over)\s+([^:]+?)\s*:\s*(.*)$') {
            $pos = ($Matches[1] -split ' ')[0]
            $text = ConvertTo-WtMmdText $Matches[3]
            $ids = @($Matches[2] -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
            foreach ($id in $ids) { Add-WtMmdParticipant $m $id '' $false }
            $m.Items.Add(@{ K = 'note'; Pos = $pos; Ids = $ids; Text = $text })
            continue
        }
        $mm = $script:msgRe.Match($s)
        if ($mm.Success) {
            $from = $mm.Groups['from'].Value.Trim()
            $to = $mm.Groups['to'].Value.Trim()
            Add-WtMmdParticipant $m $from '' $false
            Add-WtMmdParticipant $m $to '' $false
            $a = $mm.Groups['arrow'].Value
            $head = if ($a.EndsWith('>>')) { 'arrow' } elseif ($a.EndsWith('x')) { 'cross' } elseif ($a.EndsWith(')')) { 'async' } else { 'none' }
            $m.Items.Add(@{
                    K = 'msg'; From = $from; To = $to; Text = (ConvertTo-WtMmdText $mm.Groups['text'].Value)
                    Line = $(if ($a.Contains('--')) { 'dashed' } else { 'normal' }); Head = $head; Both = $a.StartsWith('<<')
                })
        }
    }
    if (-not $m.Participants.Count) { throw '참여자(participant)나 메시지가 없습니다.' }
    $m
}

# ---- 모델 → 도형 목록 (WPF 없이)
<#
도형 목록 (좌표는 epx, 왼쪽 위가 0,0)
  node   Shape X Y W H Text TH [Fill Line]   노드 · 참여자 · 노트 (글은 가운데)
  rect   X Y W H Fill Line Dash Radius       subgraph · 블록 틀
  text   X Y W Text Size Align Bold Color Bg  라벨 · 제목
  line   Pts(x,y,x,y…) Style Start End Smooth 선 (끝: arrow · circle · cross · async · none)
  actor  X Y W H                             사람 모양
#>
function Get-WtMermaidLayout($Model, [scriptblock]$Measure) {
    if (-not $Measure) { $Measure = { param($t, $s) Measure-WtMmdTextEstimate $t $s } }
    switch ($Model.Type) {
        'flowchart' { return Get-WtMmdFlowLayout $Model $Measure }
        'sequence' { return Get-WtMmdSeqLayout $Model $Measure }
    }
    throw "알 수 없는 다이어그램: $($Model.Type)"
}

function Measure-WtMmdTextEstimate([string]$Text, [string]$Size) {
    $em = Get-WtFontSize $Size
    $w = 0.0
    $lines = @(([string]$Text) -split "`n")
    foreach ($l in $lines) {
        $lw = 0.0
        foreach ($ch in $l.ToCharArray()) {
            $lw += if ([int]$ch -ge 0x1100) { $em } elseif ('iljtf.,:;|!''I '.IndexOf($ch) -ge 0) { $em * 0.32 } elseif ('mwMW@'.IndexOf($ch) -ge 0) { $em * 0.85 } else { $em * 0.58 }
        }
        $w = [Math]::Max($w, $lw)
    }
    @{ W = [Math]::Ceiling($w); H = [Math]::Ceiling($lines.Count * $em * 1.35) }
}

function Get-WtMmdNodeSize($N, $Measure) {
    $g = $script:gap
    switch ($N.Shape) {
        'start' { return @{ W = 16; H = 16; TH = 0 } }
        'end' { return @{ W = 20; H = 20; TH = 0 } }
        'fork' { return @{ W = 72; H = 8; TH = 0 } }
        'choice' { return @{ W = 28; H = 28; TH = 0 } }
    }
    $t = & $Measure $N.Text 'Body'
    $tw = $t.W
    $th = $t.H
    $w = $tw + 2 * $g.PadX
    $h = $th + 2 * $g.PadY
    switch ($N.Shape) {
        'diamond' { $w = $tw * 1.6 + 24; $h = $th * 2.4 + 12 }
        'circle' { $w = [Math]::Sqrt($tw * $tw + $th * $th) + 16; $h = $w }
        'dcircle' { $w = [Math]::Sqrt($tw * $tw + $th * $th) + 28; $h = $w }
        'hexagon' { $w += $h * 0.5 }
        { $_ -in 'para', 'paraAlt', 'trap', 'trapAlt' } { $w += $h * 0.8 }
        'asym' { $w += $h * 0.4 }
        'stadium' { $w += $h * 0.3 }
        'cylinder' { $h += 16 }
        'subroutine' { $w += 16 }
    }
    @{ W = [Math]::Max([Math]::Ceiling($w), 40); H = [Math]::Ceiling($h); TH = $th }
}

function Get-WtMmdClip($Vx, [double]$Cx, [double]$Cy, [double]$Tx, [double]$Ty) {
    if ($Vx.Dummy) { return @($Cx, $Cy) }
    $dx = $Tx - $Cx
    $dy = $Ty - $Cy
    if ([Math]::Abs($dx) -lt 0.01 -and [Math]::Abs($dy) -lt 0.01) { return @($Cx, $Cy) }
    $hw = $Vx.W / 2
    $hh = $Vx.H / 2
    $t = switch ($Vx.Shape) {
        { $_ -in 'circle', 'dcircle', 'start', 'end' } { $hw / [Math]::Sqrt($dx * $dx + $dy * $dy) }
        { $_ -in 'diamond', 'choice' } { 1 / ([Math]::Abs($dx) / $hw + [Math]::Abs($dy) / $hh) }
        default {
            $fx = if ([Math]::Abs($dx) -gt 0.001) { $hw / [Math]::Abs($dx) } else { [double]::MaxValue }
            $fy = if ([Math]::Abs($dy) -gt 0.001) { $hh / [Math]::Abs($dy) } else { [double]::MaxValue }
            [Math]::Min($fx, $fy)
        }
    }
    if ($t -gt 1) { $t = 1 }
    @(($Cx + $dx * $t), ($Cy + $dy * $t))
}

<#
flowchart 배치 (층 나누기 방식)
1. 순환을 끊는다: 깊이 우선으로 돌며 거꾸로 가는 선은 배치할 때만 뒤집는다
2. 층: 가장 긴 경로. 선 하나는 두 층 이상 건너고, 가운데 층에 라벨 자리를 둔다
3. 두 층 넘게 건너는 선은 층마다 지나가는 점을 둔다
4. 층 안 순서: 이웃의 평균 위치로 위아래 번갈아 정렬. 같은 subgraph는 붙여 둔다
5. 좌표: 이웃 평균 쪽으로 당기면서 간격을 지킨다
#>
function Get-WtMmdFlowLayout($M, $Measure) {
    $g = $script:gap
    $horiz = $M.Dir -in 'LR', 'RL'
    $verts = [Collections.Generic.List[hashtable]]::new()
    $index = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    foreach ($id in $M.Nodes.Keys) {
        $n = $M.Nodes[$id]
        $sz = Get-WtMmdNodeSize $n $Measure
        if ($horiz -and $n.Shape -eq 'fork') { $sz = @{ W = $sz.H; H = $sz.W; TH = 0 } }
        $index[$id] = $verts.Count
        $verts.Add(@{ Id = $id; Text = $n.Text; Shape = $n.Shape; W = $sz.W; H = $sz.H; TH = $sz.TH; Dummy = $false; Group = $n.Group; Rank = 0; Extra = 0.0; Self = $null })
    }
    $real = $verts.Count
    if (-not $real) { throw '노드가 없습니다.' }

    $edges = [Collections.Generic.List[hashtable]]::new()
    foreach ($e in $M.Edges) {
        if (-not $index.ContainsKey($e.From) -or -not $index.ContainsKey($e.To)) { continue }
        $a = $index[$e.From]
        $b = $index[$e.To]
        if ($a -eq $b) {
            $lw = if ($e.Text) { (& $Measure $e.Text 'Small').W + 8 } else { 0 }
            $verts[$a].Self = $e
            $verts[$a].Extra = [Math]::Max($verts[$a].Extra, 30 + $lw)
            continue
        }
        $edges.Add(@{ A = $a; B = $b; E = $e; Rev = $false })
    }

    $outE = @(for ($i = 0; $i -lt $real; $i++) { , [Collections.Generic.List[int]]::new() })
    for ($k = 0; $k -lt $edges.Count; $k++) { $outE[$edges[$k].A].Add($k) }
    $state = [int[]]::new($real)
    for ($r = 0; $r -lt $real; $r++) {
        if ($state[$r]) { continue }
        $st = [Collections.Generic.Stack[int[]]]::new()
        $st.Push([int[]]@($r, 0))
        $state[$r] = 1
        while ($st.Count) {
            $top = $st.Peek()
            $v = $top[0]
            if ($top[1] -lt $outE[$v].Count) {
                $ei = $outE[$v][$top[1]]
                $top[1]++
                $w = $edges[$ei].B
                if ($state[$w] -eq 1) { $edges[$ei].Rev = $true }
                elseif ($state[$w] -eq 0) { $state[$w] = 1; $st.Push([int[]]@($w, 0)) }
            } else {
                $state[$v] = 2
                [void]$st.Pop()
            }
        }
    }
    foreach ($e in $edges) { if ($e.Rev) { $t = $e.A; $e.A = $e.B; $e.B = $t } }

    $outE = @(for ($i = 0; $i -lt $real; $i++) { , [Collections.Generic.List[int]]::new() })
    $inCount = [int[]]::new($real)
    for ($k = 0; $k -lt $edges.Count; $k++) { $outE[$edges[$k].A].Add($k); $inCount[$edges[$k].B]++ }
    $rank = [int[]]::new($real)
    $deg = [int[]]$inCount.Clone()
    $queue = [Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $real; $i++) { if (-not $deg[$i]) { $queue.Enqueue($i) } }
    $topo = [Collections.Generic.List[int]]::new()
    while ($queue.Count) {
        $v = $queue.Dequeue()
        $topo.Add($v)
        foreach ($k in $outE[$v]) {
            $w = $edges[$k].B
            $rank[$w] = [Math]::Max($rank[$w], $rank[$v] + 2 * $edges[$k].E.Len)
            $deg[$w]--
            if (-not $deg[$w]) { $queue.Enqueue($w) }
        }
    }
    for ($j = $topo.Count - 1; $j -ge 0; $j--) {
        $v = $topo[$j]
        if ($inCount[$v] -or -not $outE[$v].Count) { continue }
        $best = [int]::MaxValue
        foreach ($k in $outE[$v]) { $best = [Math]::Min($best, $rank[$edges[$k].B] - 2 * $edges[$k].E.Len) }
        if ($best -gt $rank[$v]) { $rank[$v] = $best }
    }
    for ($i = 0; $i -lt $real; $i++) { $verts[$i].Rank = $rank[$i] }

    $chains = [Collections.Generic.List[hashtable]]::new()
    foreach ($e in $edges) {
        $ra = $verts[$e.A].Rank
        $rb = $verts[$e.B].Rank
        $mid = $ra + [int][Math]::Floor(($rb - $ra) / 2)
        $grp = if ($verts[$e.A].Group -and $verts[$e.A].Group -ceq $verts[$e.B].Group) { $verts[$e.A].Group } else { $null }
        $chain = [Collections.Generic.List[int]]::new()
        $chain.Add($e.A)
        $labelAt = -1
        for ($r = $ra + 1; $r -lt $rb; $r++) {
            $d = @{ Id = ''; Dummy = $true; W = 0.0; H = 0.0; Group = $grp; Rank = $r; Extra = 0.0; Shape = '' }
            if ($r -eq $mid -and $e.E.Text) {
                $t = & $Measure $e.E.Text 'Small'
                $d.W = $t.W + 8
                $d.H = $t.H + 4
                $d.Label = $e.E.Text
                $labelAt = $chain.Count
            }
            $chain.Add($verts.Count)
            $verts.Add($d)
        }
        $chain.Add($e.B)
        $chains.Add(@{ Chain = $chain.ToArray(); E = $e.E; Rev = $e.Rev; LabelAt = $labelAt })
    }

    $rankCount = 0
    foreach ($x in $verts) { $rankCount = [Math]::Max($rankCount, $x.Rank + 1) }
    $layers = @(for ($r = 0; $r -lt $rankCount; $r++) { , [Collections.Generic.List[int]]::new() })
    for ($i = 0; $i -lt $verts.Count; $i++) { $layers[$verts[$i].Rank].Add($i) }
    $up = @(for ($i = 0; $i -lt $verts.Count; $i++) { , [Collections.Generic.List[int]]::new() })
    $down = @(for ($i = 0; $i -lt $verts.Count; $i++) { , [Collections.Generic.List[int]]::new() })
    foreach ($c in $chains) {
        for ($k = 0; $k -lt $c.Chain.Count - 1; $k++) { $down[$c.Chain[$k]].Add($c.Chain[$k + 1]); $up[$c.Chain[$k + 1]].Add($c.Chain[$k]) }
    }
    $order = [double[]]::new($verts.Count)
    foreach ($l in $layers) { for ($i = 0; $i -lt $l.Count; $i++) { $order[$l[$i]] = $i } }
    for ($iter = 0; $iter -lt 6; $iter++) {
        for ($r = 1; $r -lt $rankCount; $r++) { Sort-WtMmdLayer $layers[$r] $up $order $verts $M }
        for ($r = $rankCount - 2; $r -ge 0; $r--) { Sort-WtMmdLayer $layers[$r] $down $order $verts $M }
    }

    $cs = [double[]]::new($verts.Count)
    $ms = [double[]]::new($verts.Count)
    for ($i = 0; $i -lt $verts.Count; $i++) {
        $cs[$i] = if ($horiz) { $verts[$i].H } else { $verts[$i].W }
        $ms[$i] = if ($horiz) { $verts[$i].W } else { $verts[$i].H }
    }
    $titleH = (& $Measure 'Ag' 'Small').H + 6
    $gaps = @(foreach ($l in $layers) {
            $arr = [double[]]::new([Math]::Max(0, $l.Count - 1))
            for ($i = 0; $i -lt $l.Count - 1; $i++) {
                $a = $verts[$l[$i]]
                $b = $verts[$l[$i + 1]]
                $sep = if ($a.Dummy -or $b.Dummy) { $g.DummySep } else { $g.NodeSep }
                if (($a.Group -or $b.Group) -and -not ($a.Group -ceq $b.Group)) { $sep += 2 * $g.GroupPad + $(if ($horiz) { $titleH } else { 0 }) }
                $extra = if ($horiz) { 0 } else { $a.Extra }
                $arr[$i] = ($cs[$l[$i]] + $cs[$l[$i + 1]]) / 2 + $sep + $extra
            }
            , $arr
        })
    $x = [double[]]::new($verts.Count)
    for ($r = 0; $r -lt $rankCount; $r++) {
        $l = $layers[$r]
        if (-not $l.Count) { continue }
        $x[$l[0]] = 0
        for ($i = 1; $i -lt $l.Count; $i++) { $x[$l[$i]] = $x[$l[$i - 1]] + $gaps[$r][$i - 1] }
        $shift = ($x[$l[0]] + $x[$l[$l.Count - 1]]) / 2
        foreach ($v in $l) { $x[$v] -= $shift }
    }
    for ($iter = 0; $iter -lt 8; $iter++) {
        for ($r = 1; $r -lt $rankCount; $r++) { Set-WtMmdLayerX $layers[$r] $gaps[$r] $up $x }
        for ($r = $rankCount - 2; $r -ge 0; $r--) { Set-WtMmdLayerX $layers[$r] $gaps[$r] $down $x }
    }

    $band = [double[]]::new($rankCount)
    for ($i = 0; $i -lt $verts.Count; $i++) { $band[$verts[$i].Rank] = [Math]::Max($band[$verts[$i].Rank], $ms[$i]) }
    $mainPos = [double[]]::new($rankCount)
    $cursor = 0.0
    for ($r = 0; $r -lt $rankCount; $r++) { $mainPos[$r] = $cursor + $band[$r] / 2; $cursor += $band[$r] + $g.RankGap }
    $total = $cursor - $g.RankGap
    $cx = [double[]]::new($verts.Count)
    $cy = [double[]]::new($verts.Count)
    for ($i = 0; $i -lt $verts.Count; $i++) {
        $mp = $mainPos[$verts[$i].Rank]
        if ($M.Dir -in 'BT', 'RL') { $mp = $total - $mp }
        if ($horiz) { $cx[$i] = $mp; $cy[$i] = $x[$i] } else { $cx[$i] = $x[$i]; $cy[$i] = $mp }
    }

    $depth = @{}
    foreach ($gid in $M.Groups.Keys) {
        $d = 0; $p = $M.Groups[$gid].Parent
        while ($p -and $d -lt 50) { $d++; $p = $M.Groups[$p].Parent }
        $depth[$gid] = $d
    }
    $boxes = New-WtMmdMap
    foreach ($gid in @($M.Groups.Keys | Sort-Object { - $depth[$_] })) {
        $l = [double]::MaxValue; $t = [double]::MaxValue; $rr = [double]::MinValue; $b = [double]::MinValue
        for ($i = 0; $i -lt $real; $i++) {
            if (-not ($verts[$i].Group -ceq $gid)) { continue }
            $l = [Math]::Min($l, $cx[$i] - $verts[$i].W / 2); $rr = [Math]::Max($rr, $cx[$i] + $verts[$i].W / 2 + $(if ($horiz) { 0 } else { $verts[$i].Extra }))
            $t = [Math]::Min($t, $cy[$i] - $verts[$i].H / 2); $b = [Math]::Max($b, $cy[$i] + $verts[$i].H / 2 + $(if ($horiz) { $verts[$i].Extra } else { 0 }))
        }
        foreach ($cid in $boxes.Keys) {
            if (-not ($M.Groups[$cid].Parent -ceq $gid)) { continue }
            $cb = $boxes[$cid]
            $l = [Math]::Min($l, $cb.X); $t = [Math]::Min($t, $cb.Y); $rr = [Math]::Max($rr, $cb.X + $cb.W); $b = [Math]::Max($b, $cb.Y + $cb.H)
        }
        if ($l -eq [double]::MaxValue) { continue }
        $title = [string]$M.Groups[$gid].Title
        $tsz = if ($title) { & $Measure $title 'Small' } else { @{ W = 0; H = 0 } }
        $l -= $g.GroupPad; $rr += $g.GroupPad; $b += $g.GroupPad
        $t -= $g.GroupPad + $(if ($title) { $tsz.H + 4 } else { 0 })
        if ($rr - $l -lt $tsz.W + 2 * $g.GroupPad) { $rr = $l + $tsz.W + 2 * $g.GroupPad }
        $boxes[$gid] = @{ X = $l; Y = $t; W = $rr - $l; H = $b - $t; Title = $title }
    }

    $lines = [Collections.Generic.List[hashtable]]::new()
    foreach ($c in $chains) {
        $ids = $c.Chain
        $pts = [Collections.Generic.List[double]]::new()
        foreach ($v in $ids) { $pts.Add($cx[$v]); $pts.Add($cy[$v]) }
        $n = $ids.Count
        $p0 = Get-WtMmdClip $verts[$ids[0]] $pts[0] $pts[1] $pts[2] $pts[3]
        $pn = Get-WtMmdClip $verts[$ids[$n - 1]] $pts[2 * $n - 2] $pts[2 * $n - 1] $pts[2 * $n - 4] $pts[2 * $n - 3]
        $pts[0] = $p0[0]; $pts[1] = $p0[1]; $pts[2 * $n - 2] = $pn[0]; $pts[2 * $n - 1] = $pn[1]
        $arr = $pts.ToArray()
        if ($c.Rev) {
            $rev = [double[]]::new($arr.Length)
            for ($k = 0; $k -lt $n; $k++) { $rev[2 * $k] = $arr[2 * ($n - 1 - $k)]; $rev[2 * $k + 1] = $arr[2 * ($n - 1 - $k) + 1] }
            $arr = $rev
        }
        $lbl = $null
        if ($c.LabelAt -ge 0) {
            $d = $verts[$ids[$c.LabelAt]]
            $lbl = @{ X = $cx[$ids[$c.LabelAt]] - $d.W / 2; Y = $cy[$ids[$c.LabelAt]] - $d.H / 2; W = $d.W; H = $d.H; Text = $d.Label }
        }
        $lines.Add(@{ Pts = $arr; E = $c.E; Label = $lbl })
    }
    for ($i = 0; $i -lt $real; $i++) {
        $se = $verts[$i].Self
        if (-not $se) { continue }
        $hw = $verts[$i].W / 2; $hh = $verts[$i].H / 2
        if ($horiz) {
            $pts = [double[]]@(($cx[$i] - 8), ($cy[$i] + $hh), ($cx[$i] - 12), ($cy[$i] + $hh + 24), ($cx[$i] + 12), ($cy[$i] + $hh + 24), ($cx[$i] + 8), ($cy[$i] + $hh))
            $lpos = @(($cx[$i] + 16), ($cy[$i] + $hh + 14))
        } else {
            $pts = [double[]]@(($cx[$i] + $hw), ($cy[$i] - 8), ($cx[$i] + $hw + 24), ($cy[$i] - 12), ($cx[$i] + $hw + 24), ($cy[$i] + 12), ($cx[$i] + $hw), ($cy[$i] + 8))
            $lpos = @(($cx[$i] + $hw + 30), $cy[$i])
        }
        $lbl = $null
        if ($se.Text) {
            $t = & $Measure $se.Text 'Small'
            $lbl = @{ X = $lpos[0]; Y = $lpos[1] - ($t.H + 4) / 2; W = $t.W + 8; H = $t.H + 4; Text = $se.Text }
        }
        $lines.Add(@{ Pts = $pts; E = $se; Label = $lbl })
    }

    $minX = [double]::MaxValue; $minY = [double]::MaxValue; $maxX = [double]::MinValue; $maxY = [double]::MinValue
    for ($i = 0; $i -lt $verts.Count; $i++) {
        $minX = [Math]::Min($minX, $cx[$i] - $verts[$i].W / 2); $maxX = [Math]::Max($maxX, $cx[$i] + $verts[$i].W / 2)
        $minY = [Math]::Min($minY, $cy[$i] - $verts[$i].H / 2); $maxY = [Math]::Max($maxY, $cy[$i] + $verts[$i].H / 2)
    }
    foreach ($bx in $boxes.Values) {
        $minX = [Math]::Min($minX, $bx.X); $maxX = [Math]::Max($maxX, $bx.X + $bx.W)
        $minY = [Math]::Min($minY, $bx.Y); $maxY = [Math]::Max($maxY, $bx.Y + $bx.H)
    }
    foreach ($ln in $lines) {
        for ($k = 0; $k -lt $ln.Pts.Length; $k += 2) {
            $minX = [Math]::Min($minX, $ln.Pts[$k]); $maxX = [Math]::Max($maxX, $ln.Pts[$k])
            $minY = [Math]::Min($minY, $ln.Pts[$k + 1]); $maxY = [Math]::Max($maxY, $ln.Pts[$k + 1])
        }
        if ($ln.Label) { $maxX = [Math]::Max($maxX, $ln.Label.X + $ln.Label.W); $maxY = [Math]::Max($maxY, $ln.Label.Y + $ln.Label.H) }
    }
    $items = [Collections.Generic.List[hashtable]]::new()
    $top = $g.Margin
    if ($M.Title) {
        $ts = & $Measure $M.Title 'Body'
        $items.Add(@{ K = 'text'; X = $g.Margin; Y = $g.Margin; W = [Math]::Max($ts.W, $maxX - $minX); Text = $M.Title; Size = 'Body'; Align = 'Center'; Bold = $true; Color = 'Text' })
        $top += $ts.H + 12
    }
    $ox = $g.Margin - $minX
    $oy = $top - $minY

    foreach ($gid in @($boxes.Keys | Sort-Object { $depth[$_] })) {
        $bx = $boxes[$gid]
        $items.Add(@{ K = 'rect'; X = $bx.X + $ox; Y = $bx.Y + $oy; W = $bx.W; H = $bx.H; Fill = 'Dia.GroupBg'; Line = 'Dia.GroupLine'; Radius = 6 })
        if ($bx.Title) {
            $items.Add(@{ K = 'text'; X = $bx.X + $ox + $g.GroupPad; Y = $bx.Y + $oy + 4; W = $bx.W - 2 * $g.GroupPad; Text = $bx.Title; Size = 'Small'; Align = 'Left'; Color = 'SubText' })
        }
    }
    foreach ($ln in $lines) {
        if ($ln.E.Style -eq 'invisible') { continue }
        $pts = [double[]]::new($ln.Pts.Length)
        for ($k = 0; $k -lt $pts.Length; $k += 2) { $pts[$k] = $ln.Pts[$k] + $ox; $pts[$k + 1] = $ln.Pts[$k + 1] + $oy }
        $items.Add(@{ K = 'line'; Pts = $pts; Style = $ln.E.Style; Start = $ln.E.Start; End = $ln.E.End; Smooth = $true })
    }
    for ($i = 0; $i -lt $real; $i++) {
        $v = $verts[$i]
        $items.Add(@{ K = 'node'; Shape = $v.Shape; X = $cx[$i] - $v.W / 2 + $ox; Y = $cy[$i] - $v.H / 2 + $oy; W = $v.W; H = $v.H; Text = $v.Text; TH = $v.TH })
    }
    foreach ($ln in $lines) {
        if (-not $ln.Label) { continue }
        $lb = $ln.Label
        $items.Add(@{ K = 'text'; X = $lb.X + $ox; Y = $lb.Y + $oy; W = $lb.W; H = $lb.H; Text = $lb.Text; Size = 'Small'; Align = 'Center'; Color = 'Text'; Bg = 'Card' })
    }
    @{ Width = [Math]::Ceiling($maxX - $minX + 2 * $g.Margin); Height = [Math]::Ceiling($maxY - $minY + $top + $g.Margin); Items = $items.ToArray() }
}

function Sort-WtMmdLayer($Layer, $Nbr, [double[]]$Order, $verts, $M) {
    if ($Layer.Count -lt 2) { return }
    $key = @{}
    foreach ($v in $Layer) {
        $ns = $Nbr[$v]
        if ($ns.Count) {
            $sum = 0.0
            foreach ($u in $ns) { $sum += $Order[$u] }
            $key[$v] = $sum / $ns.Count
        } else { $key[$v] = $Order[$v] }
    }
    $outer = @{}
    $groupSum = @{}
    $groupCnt = @{}
    foreach ($v in $Layer) {
        $gname = $verts[$v].Group
        $top = $gname
        $guard = 0
        while ($top -and $M.Groups -and $M.Groups.Contains($top) -and $M.Groups[$top].Parent -and $guard -lt 50) { $top = $M.Groups[$top].Parent; $guard++ }
        $outer[$v] = $top
        foreach ($k in @($gname, "^$top")) {
            if (-not $k -or $k -eq '^') { continue }
            $groupSum[$k] = [double]$groupSum[$k] + $key[$v]
            $groupCnt[$k] = [int]$groupCnt[$k] + 1
        }
    }
    $rows = foreach ($v in $Layer) {
        $k1 = if ($outer[$v]) { $groupSum["^$($outer[$v])"] / $groupCnt["^$($outer[$v])"] } else { $key[$v] }
        $k2 = if ($verts[$v].Group) { $groupSum[$verts[$v].Group] / $groupCnt[$verts[$v].Group] } else { $key[$v] }
        [pscustomobject]@{ V = $v; K1 = $k1; K2 = $k2; K3 = $key[$v]; K4 = $Order[$v] }
    }
    $sorted = @($rows | Sort-Object K1, K2, K3, K4)
    $Layer.Clear()
    for ($i = 0; $i -lt $sorted.Count; $i++) { $Layer.Add($sorted[$i].V); $Order[$sorted[$i].V] = $i }
}

function Set-WtMmdLayerX($Layer, [double[]]$Gaps, $Nbr, [double[]]$X) {
    $n = $Layer.Count
    if (-not $n) { return }
    $d = [double[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) {
        $v = $Layer[$i]
        $ns = $Nbr[$v]
        if ($ns.Count) {
            $sum = 0.0
            foreach ($u in $ns) { $sum += $X[$u] }
            $d[$i] = $sum / $ns.Count
        } else { $d[$i] = $X[$v] }
    }
    $a = [double[]]::new($n)
    $b = [double[]]::new($n)
    $a[0] = $d[0]
    for ($i = 1; $i -lt $n; $i++) { $a[$i] = [Math]::Max($d[$i], $a[$i - 1] + $Gaps[$i - 1]) }
    $b[$n - 1] = $d[$n - 1]
    for ($i = $n - 2; $i -ge 0; $i--) { $b[$i] = [Math]::Min($d[$i], $b[$i + 1] - $Gaps[$i]) }
    $prev = 0.0
    for ($i = 0; $i -lt $n; $i++) {
        $val = ($a[$i] + $b[$i]) / 2
        if ($i -gt 0) { $val = [Math]::Max($val, $prev + $Gaps[$i - 1]) }
        $X[$Layer[$i]] = $val
        $prev = $val
    }
}

function Get-WtMmdSeqLayout($M, $Measure) {
    $g = $script:gap
    $items = [Collections.Generic.List[hashtable]]::new()
    $parts = @($M.Participants.Values)
    $n = $parts.Count
    $idx = [Collections.Generic.Dictionary[string, int]]::new([StringComparer]::Ordinal)
    for ($i = 0; $i -lt $n; $i++) { $idx[$parts[$i].Id] = $i }
    $boxW = [double[]]::new($n)
    $boxTH = [double[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) {
        $t = & $Measure $parts[$i].Label 'Body'
        $boxW[$i] = [Math]::Max($t.W + 2 * $g.PadX, 72)
        $boxTH[$i] = $t.H
    }
    $maxTH = ($boxTH | Measure-Object -Maximum).Maximum
    $boxH = $maxTH + 2 * $g.PadY
    $hasActor = @($parts | Where-Object { $_.Actor }).Count -gt 0
    $headH = if ($hasActor) { [Math]::Max($boxH, 36 + $maxTH) } else { $boxH }
    $gapX = [double[]]::new([Math]::Max(0, $n - 1))
    for ($i = 0; $i -lt $n - 1; $i++) { $gapX[$i] = ($boxW[$i] + $boxW[$i + 1]) / 2 + 28 }
    $leftExtra = 0.0
    $rightExtra = 0.0

    $info = [Collections.Generic.List[hashtable]]::new()
    $num = 0
    foreach ($it in $M.Items) {
        $x = @{ It = $it }
        if ($it.K -eq 'msg') {
            $text = $it.Text
            if ($M.AutoNumber) { $num++; $text = if ($text) { "$num. $text" } else { "$num." } }
            $x.Text = $text
            $t = if ($text) { & $Measure $text 'Small' } else { @{ W = 0; H = 0 } }
            $x.TW = $t.W; $x.TH = $t.H
            $a = $idx[$it.From]; $b = $idx[$it.To]
            if ($a -eq $b) {
                $need = 40 + $t.W + 12
                if ($a -lt $n - 1) { $gapX[$a] = [Math]::Max($gapX[$a], $need) } else { $rightExtra = [Math]::Max($rightExtra, $need - $boxW[$a] / 2) }
            } else {
                $lo = [Math]::Min($a, $b); $hi = [Math]::Max($a, $b)
                $need = $t.W + 24
                $sum = 0.0
                for ($k = $lo; $k -lt $hi; $k++) { $sum += $gapX[$k] }
                if ($sum -lt $need) { for ($k = $lo; $k -lt $hi; $k++) { $gapX[$k] += ($need - $sum) / ($hi - $lo) } }
            }
        } elseif ($it.K -eq 'note') {
            $t = & $Measure $it.Text 'Small'
            $x.TW = $t.W; $x.TH = $t.H
            $nw = $t.W + 20
            $ids = @($it.Ids | ForEach-Object { $idx[$_] })
            $i0 = ($ids | Measure-Object -Minimum).Minimum
            $i1 = ($ids | Measure-Object -Maximum).Maximum
            switch ($it.Pos) {
                'left' { if ($i0 -eq 0) { $leftExtra = [Math]::Max($leftExtra, $nw + 10 - $boxW[0] / 2) } else { $gapX[$i0 - 1] = [Math]::Max($gapX[$i0 - 1], $nw + 20) } }
                'right' { if ($i1 -eq $n - 1) { $rightExtra = [Math]::Max($rightExtra, $nw + 10 - $boxW[$i1] / 2) } else { $gapX[$i1] = [Math]::Max($gapX[$i1], $nw + 20) } }
                default {
                    if ($i0 -eq 0) { $leftExtra = [Math]::Max($leftExtra, $nw / 2 - $boxW[0] / 2) }
                    if ($i1 -eq $n - 1) { $rightExtra = [Math]::Max($rightExtra, $nw / 2 - $boxW[$i1] / 2) }
                }
            }
        } elseif ($it.K -in 'start', 'else') {
            $t = & $Measure $(if ($it.Text) { "[$($it.Text)]" } else { 'Ag' }) 'Small'
            $x.TW = $t.W; $x.TH = $t.H
        }
        $info.Add($x)
    }
    $cx = [double[]]::new($n)
    $cx[0] = $g.Margin + [Math]::Max(0, $leftExtra) + $boxW[0] / 2
    for ($i = 1; $i -lt $n; $i++) { $cx[$i] = $cx[$i - 1] + $gapX[$i - 1] }

    $top = $g.Margin
    if ($M.Title) {
        $ts = & $Measure $M.Title 'Body'
        $items.Add(@{ K = 'text'; X = $g.Margin; Y = $top; W = [Math]::Max($ts.W, $cx[$n - 1] + $boxW[$n - 1] / 2 - $g.Margin); Text = $M.Title; Size = 'Body'; Align = 'Center'; Bold = $true; Color = 'Text' })
        $top += $ts.H + 12
    }
    $y = $top + $headH + 20
    $frames = [Collections.Generic.List[hashtable]]::new()
    $frameItems = [Collections.Generic.List[hashtable]]::new()
    $body = [Collections.Generic.List[hashtable]]::new()
    $maxRight = $cx[$n - 1] + $boxW[$n - 1] / 2 + [Math]::Max(0, $rightExtra)
    foreach ($x in $info) {
        $it = $x.It
        switch ($it.K) {
            'msg' {
                $a = $idx[$it.From]; $b = $idx[$it.To]
                if ($a -eq $b) {
                    $loopH = [Math]::Max(22, $x.TH)
                    $pts = [double[]]@($cx[$a], $y, ($cx[$a] + 30), $y, ($cx[$a] + 30), ($y + $loopH), $cx[$a], ($y + $loopH))
                    $body.Add(@{ K = 'line'; Pts = $pts; Style = $it.Line; Start = 'none'; End = $it.Head; Smooth = $false })
                    if ($x.Text) { $body.Add(@{ K = 'text'; X = $cx[$a] + 38; Y = $y + $loopH / 2 - $x.TH / 2; W = $x.TW; Text = $x.Text; Size = 'Small'; Align = 'Left'; Color = 'Text' }) }
                    Add-WtMmdFrameSpan $frames $a $a ($cx[$a] + 38 + $x.TW)
                    $y += $loopH + 18
                } else {
                    if ($x.Text) {
                        $mid = ($cx[$a] + $cx[$b]) / 2
                        $body.Add(@{ K = 'text'; X = $mid - $x.TW / 2; Y = $y; W = $x.TW; Text = $x.Text; Size = 'Small'; Align = 'Center'; Color = 'Text' })
                    }
                    $ly = $y + $x.TH + 4
                    $body.Add(@{ K = 'line'; Pts = [double[]]@($cx[$a], $ly, $cx[$b], $ly); Style = $it.Line; Start = $(if ($it.Both) { $it.Head } else { 'none' }); End = $it.Head; Smooth = $false })
                    Add-WtMmdFrameSpan $frames ([Math]::Min($a, $b)) ([Math]::Max($a, $b)) 0
                    $y = $ly + 18
                }
            }
            'note' {
                $ids = @($it.Ids | ForEach-Object { $idx[$_] })
                $i0 = ($ids | Measure-Object -Minimum).Minimum
                $i1 = ($ids | Measure-Object -Maximum).Maximum
                $nw = $x.TW + 20
                $nh = $x.TH + 12
                switch ($it.Pos) {
                    'left' { $nx = $cx[$i0] - 10 - $nw }
                    'right' { $nx = $cx[$i1] + 10 }
                    default {
                        if ($i0 -ne $i1) { $nw = [Math]::Max($nw, $cx[$i1] - $cx[$i0] + 40) }
                        $nx = ($cx[$i0] + $cx[$i1]) / 2 - $nw / 2
                    }
                }
                $body.Add(@{ K = 'node'; Shape = 'rect'; X = $nx; Y = $y; W = $nw; H = $nh; Text = $it.Text; TH = $x.TH; Size = 'Small'; Fill = 'Dia.NoteBg'; Line = 'Dia.NoteLine' })
                Add-WtMmdFrameSpan $frames $i0 $i1 ($nx + $nw)
                $maxRight = [Math]::Max($maxRight, $nx + $nw)
                $y += $nh + 14
            }
            'start' {
                $frames.Add(@{ Kind = $it.Kind; Text = $it.Text; Y = $y; Lo = -1; Hi = -1; MaxX = 0.0; Inner = 0; Elses = [Collections.Generic.List[hashtable]]::new(); TH = $x.TH })
                $y += $x.TH + 6 + 12
            }
            'else' {
                if ($frames.Count) { $frames[$frames.Count - 1].Elses.Add(@{ Y = $y; Text = $it.Text; TW = $x.TW }) }
                $y += $x.TH + 14
            }
            'end' {
                if (-not $frames.Count) { break }
                $f = $frames[$frames.Count - 1]
                $frames.RemoveAt($frames.Count - 1)
                $lo = if ($f.Lo -ge 0) { $f.Lo } else { 0 }
                $hi = if ($f.Hi -ge 0) { $f.Hi } else { $n - 1 }
                $left = $cx[$lo] - $boxW[$lo] / 2 - 6 - $f.Inner * 6
                $right = [Math]::Max($cx[$hi] + $boxW[$hi] / 2 + 6 + $f.Inner * 6, $f.MaxX + 10)
                $bottom = $y + 2
                $frameItems.Add(@{ K = 'rect'; X = $left; Y = $f.Y; W = $right - $left; H = $bottom - $f.Y; Fill = $null; Line = 'Dia.GroupLine'; Radius = 2 })
                $kt = & $Measure $f.Kind 'Small'
                $tabW = $kt.W + 16
                $frameItems.Add(@{ K = 'rect'; X = $left; Y = $f.Y; W = $tabW; H = $f.TH + 6; Fill = 'Dia.GroupBg'; Line = 'Dia.GroupLine'; Radius = 2 })
                $frameItems.Add(@{ K = 'text'; X = $left; Y = $f.Y + 3; W = $tabW; Text = $f.Kind; Size = 'Small'; Align = 'Center'; Bold = $true; Color = 'Text' })
                if ($f.Text) { $frameItems.Add(@{ K = 'text'; X = $left + $tabW + 8; Y = $f.Y + 3; W = [Math]::Max(10, $right - $left - $tabW - 12); Text = "[$($f.Text)]"; Size = 'Small'; Align = 'Left'; Color = 'SubText' }) }
                foreach ($el in $f.Elses) {
                    $frameItems.Add(@{ K = 'line'; Pts = [double[]]@($left, $el.Y, $right, $el.Y); Style = 'dashed'; Start = 'none'; End = 'none'; Smooth = $false; Color = 'Dia.GroupLine' })
                    if ($el.Text) { $frameItems.Add(@{ K = 'text'; X = $left + 8; Y = $el.Y + 3; W = $el.TW + 4; Text = "[$($el.Text)]"; Size = 'Small'; Align = 'Left'; Color = 'SubText' }) }
                }
                if ($frames.Count) {
                    $p = $frames[$frames.Count - 1]
                    $p.Inner = [Math]::Max($p.Inner, $f.Inner + 1)
                    $p.MaxX = [Math]::Max($p.MaxX, $right)
                    if ($p.Lo -lt 0 -or $lo -lt $p.Lo) { $p.Lo = $lo }
                    if ($hi -gt $p.Hi) { $p.Hi = $hi }
                }
                $maxRight = [Math]::Max($maxRight, $right)
                $y += 14
            }
        }
    }
    $bottomY = $y + 4
    $boxTop = $top
    foreach ($row in @($boxTop, $bottomY)) {
        for ($i = 0; $i -lt $n; $i++) {
            $p = $parts[$i]
            if ($p.Actor) {
                $items.Add(@{ K = 'actor'; X = $cx[$i] - 12; Y = $row; W = 24; H = 30 })
                $items.Add(@{ K = 'text'; X = $cx[$i] - $boxW[$i] / 2; Y = $row + 34; W = $boxW[$i]; Text = $p.Label; Size = 'Body'; Align = 'Center'; Color = 'Text' })
            } else {
                $items.Add(@{ K = 'node'; Shape = 'rect'; X = $cx[$i] - $boxW[$i] / 2; Y = $row + ($headH - $boxH); W = $boxW[$i]; H = $boxH; Text = $p.Label; TH = $boxTH[$i] })
            }
        }
    }
    $lifelines = for ($i = 0; $i -lt $n; $i++) {
        @{ K = 'line'; Pts = [double[]]@($cx[$i], ($boxTop + $headH), $cx[$i], $bottomY); Style = 'dashed'; Start = 'none'; End = 'none'; Smooth = $false; Color = 'Dia.GroupLine' }
    }
    $all = [Collections.Generic.List[hashtable]]::new()
    foreach ($x in $frameItems) { if ($x.K -eq 'rect' -and -not $x.Fill) { $all.Add($x) } }
    foreach ($x in @($lifelines)) { $all.Add($x) }
    foreach ($x in $frameItems) { if (-not ($x.K -eq 'rect' -and -not $x.Fill)) { $all.Add($x) } }
    foreach ($x in $items) { $all.Add($x) }
    foreach ($x in $body) { $all.Add($x) }
    @{ Width = [Math]::Ceiling($maxRight + $g.Margin); Height = [Math]::Ceiling($bottomY + $headH + $g.Margin); Items = $all.ToArray() }
}

function Add-WtMmdFrameSpan($Frames, [int]$Lo, [int]$Hi, [double]$Right) {
    foreach ($f in $Frames) {
        if ($f.Lo -lt 0 -or $Lo -lt $f.Lo) { $f.Lo = $Lo }
        if ($Hi -gt $f.Hi) { $f.Hi = $Hi }
        if ($Right -gt $f.MaxX) { $f.MaxX = $Right }
    }
}

# ---- 도형 목록 → WPF
$script:typeface = $null

function Measure-WtMmdText([string]$Text, [string]$Size) {
    if (-not $script:typeface) {
        $script:typeface = [Windows.Media.Typeface]::new([Windows.Media.FontFamily]::new((Get-WtFontName 'UI')),
            [Windows.FontStyles]::Normal, [Windows.FontWeights]::Normal, [Windows.FontStretches]::Normal)
    }
    $em = Get-WtFontSize $Size
    $w = 0.0
    $h = 0.0
    foreach ($l in (([string]$Text) -split "`n")) {
        $ft = [Windows.Media.FormattedText]::new($(if ($l) { $l } else { ' ' }), [Globalization.CultureInfo]::CurrentUICulture,
            [Windows.FlowDirection]::LeftToRight, $script:typeface, $em, [Windows.Media.Brushes]::Black, 1.0)
        $w = [Math]::Max($w, $ft.WidthIncludingTrailingWhitespace)
        $h += $ft.Height
    }
    @{ W = [Math]::Ceiling($w) + 4; H = [Math]::Ceiling($h) }
}

function New-WtMermaidView([string]$Code) {
    $model = ConvertFrom-WtMermaid $Code
    $layout = Get-WtMermaidLayout $model { param($t, $s) Measure-WtMmdText $t $s }
    $canvas = [Windows.Controls.Canvas]::new()
    $canvas.Width = $layout.Width
    $canvas.Height = $layout.Height
    $canvas.SnapsToDevicePixels = $true
    foreach ($it in $layout.Items) {
        foreach ($el in @(New-WtMmdElement $it)) { if ($el) { [void]$canvas.Children.Add($el) } }
    }
    $vb = [Windows.Controls.Viewbox]::new()
    $vb.Stretch = 'Uniform'
    $vb.StretchDirection = 'DownOnly'
    $vb.HorizontalAlignment = 'Center'
    $vb.Margin = [Windows.Thickness]::new(0, 4, 0, 0)
    $vb.Child = $canvas
    $vb
}

function Set-WtMmdPos($El, [double]$X, [double]$Y) {
    [Windows.Controls.Canvas]::SetLeft($El, $X)
    [Windows.Controls.Canvas]::SetTop($El, $Y)
    $El
}

function New-WtMmdPoints([double[]]$P) {
    $c = [Windows.Media.PointCollection]::new()
    for ($i = 0; $i -lt $P.Length; $i += 2) { $c.Add([Windows.Point]::new($P[$i], $P[$i + 1])) }
    , $c   # 모음 그대로 돌려준다 (그냥 돌려주면 PowerShell이 낱개로 풀어 버린다)
}

function New-WtMmdTextBlock([string]$Text, [string]$Size, [string]$Align, [double]$boxW, [bool]$Bold, [string]$Color) {
    $t = [Windows.Controls.TextBlock]::new()
    $t.Text = $Text
    Set-WtResource $t 'FontFamily' 'Font.UI'
    Set-WtResource $t 'FontSize' "F.$Size"
    Set-WtResource $t 'Foreground' "B.$Color"
    $t.TextAlignment = $Align
    $t.Width = $boxW
    if ($Bold) { $t.FontWeight = 'SemiBold' }
    $t
}

function New-WtMmdElement($It) {
    switch ($It.K) {
        'rect' {
            $r = [Windows.Shapes.Rectangle]::new()
            $r.Width = $It.W; $r.Height = $It.H
            $r.RadiusX = [double]$It.Radius; $r.RadiusY = [double]$It.Radius
            if ($It.Fill) { Set-WtResource $r 'Fill' "B.$($It.Fill)" }
            Set-WtResource $r 'Stroke' "B.$($It.Line)"
            $r.StrokeThickness = 1
            return Set-WtMmdPos $r $It.X $It.Y
        }
        'text' {
            $size = if ($It.Size) { $It.Size } else { 'Body' }
            $t = New-WtMmdTextBlock $It.Text $size $It.Align $It.W ([bool]$It.Bold) $(if ($It.Color) { $It.Color } else { 'Text' })
            if ($It.Bg) {
                $b = [Windows.Controls.Border]::new()
                Set-WtResource $b 'Background' "B.$($It.Bg)"
                $b.CornerRadius = [Windows.CornerRadius]::new(3)
                $b.Width = $It.W
                $b.Height = $It.H
                $t.Width = [double]::NaN
                $t.VerticalAlignment = 'Center'
                $t.HorizontalAlignment = 'Center'
                $b.Child = $t
                return Set-WtMmdPos $b $It.X $It.Y
            }
            return Set-WtMmdPos $t $It.X $It.Y
        }
        'node' { return New-WtMmdNode $It }
        'line' { return New-WtMmdLine $It }
        'actor' {
            $p = [Windows.Shapes.Path]::new()
            $w = $It.W; $hh = $It.H
            $geo = "M $($w/2),11 L $($w/2),$($hh*0.68) M 1,$($hh*0.45) L $($w-1),$($hh*0.45) M $($w/2),$($hh*0.68) L 2,$hh M $($w/2),$($hh*0.68) L $($w-2),$hh"
            $p.Data = [Windows.Media.Geometry]::Parse($geo)
            Set-WtResource $p 'Stroke' 'B.Dia.Line'
            $p.StrokeThickness = 1.5
            $head = [Windows.Shapes.Ellipse]::new()
            $head.Width = 11; $head.Height = 11
            Set-WtResource $head 'Fill' 'B.Dia.NodeBg'
            Set-WtResource $head 'Stroke' 'B.Dia.Line'
            $head.StrokeThickness = 1.5
            return @((Set-WtMmdPos $p $It.X $It.Y), (Set-WtMmdPos $head ($It.X + $w / 2 - 5.5) $It.Y))
        }
    }
    $null
}

function New-WtMmdNode($It) {
    $w = [double]$It.W
    $hh = [double]$It.H
    $fill = if ($It.Fill) { "B.$($It.Fill)" } else { 'B.Dia.NodeBg' }
    $line = if ($It.Line) { "B.$($It.Line)" } else { 'B.Dia.NodeLine' }
    $shapes = [Collections.Generic.List[object]]::new()
    $k = [Math]::Min($hh / 2, $w / 4)
    switch ($It.Shape) {
        { $_ -in 'rect', 'round', 'stadium', 'subroutine' } {
            $r = [Windows.Shapes.Rectangle]::new()
            $rad = switch ($It.Shape) { 'round' { 10 } 'stadium' { $hh / 2 } default { 3 } }
            $r.RadiusX = $rad; $r.RadiusY = $rad
            $shapes.Add($r)
            if ($It.Shape -eq 'subroutine') {
                foreach ($lx in 8, ($w - 8)) {
                    $l = [Windows.Shapes.Line]::new()
                    $l.X1 = $lx; $l.X2 = $lx; $l.Y1 = 0; $l.Y2 = $hh
                    $shapes.Add($l)
                }
            }
        }
        { $_ -in 'circle', 'dcircle', 'start', 'end' } {
            $e = [Windows.Shapes.Ellipse]::new()
            $shapes.Add($e)
            if ($It.Shape -in 'dcircle', 'end') {
                $in = [Windows.Shapes.Ellipse]::new()
                $inset = if ($It.Shape -eq 'end') { 4 } else { 5 }
                $in.Width = $w - 2 * $inset; $in.Height = $hh - 2 * $inset
                $in.Margin = [Windows.Thickness]::new($inset)
                $shapes.Add($in)
            }
        }
        'fork' { $shapes.Add([Windows.Shapes.Rectangle]::new()) }
        'cylinder' {
            $ry = 7
            $p = [Windows.Shapes.Path]::new()
            $ci = [Globalization.CultureInfo]::InvariantCulture
            $data = [string]::Format($ci, 'M0,{0} A{1},{0} 0 0 1 {2},{0} L{2},{3} A{1},{0} 0 0 1 0,{3} Z M0,{0} A{1},{0} 0 0 0 {2},{0}', $ry, ($w / 2), $w, ($hh - $ry))
            $p.Data = [Windows.Media.Geometry]::Parse($data)
            $shapes.Add($p)
        }
        default {
            $pts = switch ($It.Shape) {
                { $_ -in 'diamond', 'choice' } { @(($w / 2), 0, $w, ($hh / 2), ($w / 2), $hh, 0, ($hh / 2)) }
                'hexagon' { @($k, 0, ($w - $k), 0, $w, ($hh / 2), ($w - $k), $hh, $k, $hh, 0, ($hh / 2)) }
                'para' { $s = $hh * 0.4; @($s, 0, $w, 0, ($w - $s), $hh, 0, $hh) }
                'paraAlt' { $s = $hh * 0.4; @(0, 0, ($w - $s), 0, $w, $hh, $s, $hh) }
                'trap' { $s = $hh * 0.4; @($s, 0, ($w - $s), 0, $w, $hh, 0, $hh) }
                'trapAlt' { $s = $hh * 0.4; @(0, 0, $w, 0, ($w - $s), $hh, $s, $hh) }
                'asym' { @(0, 0, $w, 0, $w, $hh, 0, $hh, ($hh / 2), ($hh / 2)) }
                default { @(0, 0, $w, 0, $w, $hh, 0, $hh) }
            }
            $pg = [Windows.Shapes.Polygon]::new()
            $pg.Points = New-WtMmdPoints ([double[]]$pts)
            $shapes.Add($pg)
        }
    }
    $out = [Collections.Generic.List[object]]::new()
    $solid = $It.Shape -in 'start', 'fork'
    for ($i = 0; $i -lt $shapes.Count; $i++) {
        $s = $shapes[$i]
        if ($s -is [Windows.Shapes.Rectangle] -or $s -is [Windows.Shapes.Ellipse]) {
            if ([double]::IsNaN($s.Width)) { $s.Width = $w; $s.Height = $hh }
        }
        if ($s -isnot [Windows.Shapes.Line]) {
            $f = if ($solid -or ($It.Shape -eq 'end' -and $i -eq 1)) { 'B.Dia.Line' } elseif ($It.Shape -eq 'end') { 'B.Card' } else { $fill }
            Set-WtResource $s 'Fill' $f
        }
        Set-WtResource $s 'Stroke' $(if ($solid) { 'B.Dia.Line' } else { $line })
        $s.StrokeThickness = 1
        $out.Add((Set-WtMmdPos $s $It.X $It.Y))
    }
    if ($It.Text -and $It.Shape -notin 'start', 'end', 'fork', 'choice') {
        $size = if ($It.Size) { $It.Size } else { 'Body' }
        $t = New-WtMmdTextBlock $It.Text $size 'Center' $w $false 'Text'
        $out.Add((Set-WtMmdPos $t $It.X ($It.Y + ($hh - [double]$It.TH) / 2)))
    }
    $out.ToArray()
}

function New-WtMmdLine($It) {
    $p = [double[]]$It.Pts.Clone()
    $n = $p.Length / 2
    if ($n -lt 2) { return $null }
    $g = $script:gap
    $color = if ($It.Color) { "B.$($It.Color)" } else { 'B.Dia.Line' }
    $thick = switch ($It.Style) { 'thick' { 3.0 } default { 1.5 } }
    $out = [Collections.Generic.List[object]]::new()
    foreach ($end in @(@{ Kind = $It.End; I = $n - 1; J = $n - 2 }, @{ Kind = $It.Start; I = 0; J = 1 })) {
        if (-not $end.Kind -or $end.Kind -eq 'none') { continue }
        $tx = $p[2 * $end.I]; $ty = $p[2 * $end.I + 1]
        $dx = $tx - $p[2 * $end.J]; $dy = $ty - $p[2 * $end.J + 1]
        $len = [Math]::Sqrt($dx * $dx + $dy * $dy)
        if ($len -lt 0.01) { continue }
        $ux = $dx / $len; $uy = $dy / $len
        $back = switch ($end.Kind) { 'arrow' { $g.Arrow } 'circle' { 8 } default { 0 } }
        $back = [Math]::Min($back, $len - 1)
        $p[2 * $end.I] = $tx - $ux * $back
        $p[2 * $end.I + 1] = $ty - $uy * $back
        $out.Add((New-WtMmdMarker $end.Kind $tx $ty $ux $uy $color))
    }
    $path = [Windows.Shapes.Path]::new()
    $path.Data = New-WtMmdGeometry $p ([bool]$It.Smooth)
    Set-WtResource $path 'Stroke' $color
    $path.StrokeThickness = $thick
    switch ($It.Style) {
        'dotted' { $path.StrokeDashArray = [Windows.Media.DoubleCollection]::new([double[]]@(2, 2)) }
        'dashed' { $path.StrokeDashArray = [Windows.Media.DoubleCollection]::new([double[]]@(4, 3)) }
    }
    $out.Insert(0, $path)
    $out.ToArray()
}

function New-WtMmdGeometry([double[]]$P, [bool]$Smooth) {
    $n = $P.Length / 2
    $fig = [Windows.Media.PathFigure]::new()
    $fig.StartPoint = [Windows.Point]::new($P[0], $P[1])
    $fig.IsFilled = $false
    if ($Smooth -and $n -gt 2) {
        for ($i = 0; $i -lt $n - 1; $i++) {
            $i0 = [Math]::Max($i - 1, 0); $i3 = [Math]::Min($i + 2, $n - 1)
            $c1 = [Windows.Point]::new($P[2 * $i] + ($P[2 * ($i + 1)] - $P[2 * $i0]) / 6, $P[2 * $i + 1] + ($P[2 * ($i + 1) + 1] - $P[2 * $i0 + 1]) / 6)
            $c2 = [Windows.Point]::new($P[2 * ($i + 1)] - ($P[2 * $i3] - $P[2 * $i]) / 6, $P[2 * ($i + 1) + 1] - ($P[2 * $i3 + 1] - $P[2 * $i + 1]) / 6)
            $fig.Segments.Add([Windows.Media.BezierSegment]::new($c1, $c2, [Windows.Point]::new($P[2 * ($i + 1)], $P[2 * ($i + 1) + 1]), $true))
        }
    } else {
        for ($i = 1; $i -lt $n; $i++) { $fig.Segments.Add([Windows.Media.LineSegment]::new([Windows.Point]::new($P[2 * $i], $P[2 * $i + 1]), $true)) }
    }
    $geo = [Windows.Media.PathGeometry]::new()
    $geo.Figures.Add($fig)
    $geo
}

function New-WtMmdMarker([string]$Kind, [double]$Tx, [double]$Ty, [double]$Ux, [double]$Uy, [string]$Color) {
    $arrowLen = $script:gap.Arrow
    $px = -$Uy; $py = $Ux   # 선에 수직
    switch ($Kind) {
        'arrow' {
            $pg = [Windows.Shapes.Polygon]::new()
            $bx = $Tx - $Ux * $arrowLen; $by = $Ty - $Uy * $arrowLen
            $pg.Points = New-WtMmdPoints ([double[]]@($Tx, $Ty, ($bx + $px * 4.5), ($by + $py * 4.5), ($bx - $px * 4.5), ($by - $py * 4.5)))
            Set-WtResource $pg 'Fill' $Color
            return $pg
        }
        'async' {
            $pl = [Windows.Shapes.Polyline]::new()
            $bx = $Tx - $Ux * $arrowLen; $by = $Ty - $Uy * $arrowLen
            $pl.Points = New-WtMmdPoints ([double[]]@(($bx + $px * 4.5), ($by + $py * 4.5), $Tx, $Ty, ($bx - $px * 4.5), ($by - $py * 4.5)))
            Set-WtResource $pl 'Stroke' $Color
            $pl.StrokeThickness = 1.5
            return $pl
        }
        'circle' {
            $e = [Windows.Shapes.Ellipse]::new()
            $e.Width = 8; $e.Height = 8
            Set-WtResource $e 'Fill' 'B.Card'
            Set-WtResource $e 'Stroke' $Color
            $e.StrokeThickness = 1.5
            return Set-WtMmdPos $e ($Tx - $Ux * 4 - 4) ($Ty - $Uy * 4 - 4)
        }
        'cross' {
            $cx = $Tx - $Ux * 5; $cy = $Ty - $Uy * 5
            $pth = [Windows.Shapes.Path]::new()
            $ci = [Globalization.CultureInfo]::InvariantCulture
            $d = [string]::Format($ci, 'M{0},{1} L{2},{3} M{4},{5} L{6},{7}',
                ($cx + ($Ux + $px) * 4), ($cy + ($Uy + $py) * 4), ($cx - ($Ux + $px) * 4), ($cy - ($Uy + $py) * 4),
                ($cx + ($Ux - $px) * 4), ($cy + ($Uy - $py) * 4), ($cx - ($Ux - $px) * 4), ($cy - ($Uy - $py) * 4))
            $pth.Data = [Windows.Media.Geometry]::Parse($d)
            Set-WtResource $pth 'Stroke' $Color
            $pth.StrokeThickness = 1.5
            return $pth
        }
    }
    $null
}

Register-WtMarkdownCodeRenderer -Language 'mermaid' -Label 'mermaid' -Remeasure -Render { param($code) New-WtMermaidView $code }

Export-ModuleMember -Function ConvertFrom-WtMermaid, Get-WtMermaidLayout, New-WtMermaidView
} | Import-Module -Force -DisableNameChecking -Global
# ---- core\Mermaid.psm1 끝 ----

Export-ModuleMember -Function @()
