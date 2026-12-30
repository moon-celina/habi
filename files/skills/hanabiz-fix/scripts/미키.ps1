# 미키 = 화면을 눌러 주는 도구 agent-desktop 1.2.0 (Apache-2.0, github.com/vercel-labs/agent-desktop). 하비는 이 파일로만 부른다(결정 246, R144).
#   미키.ps1 -Check                                    있는지 → [있음] / [없음]
#   미키.ps1 -Install                                  직원이 좋다고 한 뒤에만. 공식 GitHub 릴리스(1.7MB, Node.js 필요 없음)를 받아 해시가 맞을 때만 {도구}에 넣음
#   미키.ps1 -Run windows  -App <실행 파일 이름>        그 프로그램의 창 목록
#   미키.ps1 -Run snapshot -App <이름> [-WindowId w-…] [-Surface menu] [-Root '@…']   창 하나의 단추·메뉴(번호 @…:e<n>)
#   미키.ps1 -Run find     -App <이름> [-WindowId w-…] -Name "<단추 글>"
#   미키.ps1 -Run click|toggle|expand|scroll-to|get -Ref '@…:e<n>'  /  -Run select -Ref '@…' -Value "<고를 것>"  /  -Run restore -App <이름>
# 일부러 없는 것: 글자 넣기(비밀번호를 하비가 넣지 않게 모든 입력은 직원이), 클립보드, 알림, 창·프로그램 끄기, 마우스 좌표 누르기, 화면 사진.
# 읽지 않는 창: 메일·메신저·보안 프로그램·관리자 허락. 누르지 않는 단추: 결재·보내기·삭제·로그인·끄기.
param([switch]$Check, [switch]$Install, [ValidateSet('windows', 'snapshot', 'find', 'click', 'toggle', 'expand', 'scroll-to', 'get', 'select', 'restore')][string]$Run,
      [string]$App, [string]$WindowId, [ValidateSet('window', 'menu', 'sheet', 'alert', 'popover')][string]$Surface = 'window', [string]$Root, [string]$Name, [string]$Ref, [string]$Value)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8; $OutputEncoding = New-Object Text.UTF8Encoding $false
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }   # 스킬 폴더가 연결(정션)이면 실제 자리로
. (Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'); $HB = Get-HabiPaths
$Version = '1.2.0'
$Url = "https://github.com/vercel-labs/agent-desktop/releases/download/v$Version/agent-desktop-v$Version-x86_64-pc-windows-msvc.tar.gz"
$TgzHash = 'A4199F741A441CEDD349BF56C5EBA01783B1261258B498EFEB7EC9945220C3E8'   # 릴리스의 checksums.txt와 같음(2026-12-24)
$ExeHash = 'D274667031322E50B9C2B1AB81C2CA46835D52CC932769A5C34BD4D481FD94C3'
$mine = Join-Path $HB['도구'] 'agent-desktop.exe'
# 화면 기록(단추 이름) 자리: 기본 자리 ~\.agent-desktop은 다른 계정이 읽을 수 있는 PC에서 도구가 스스로 멈춘다. 하비 안에 두고, 새 일(-Run windows)마다 앞 기록을 비운다
$env:AGENT_DESKTOP_HOME = Join-Path $HB['도구'] '화면기록'
# 창 제목·프로그램 이름 / 단추 글
$NoApp = '(?i)outlook|^olk|hxoutlook|thunderbird|talk|teams|slack|telegram|whatsapp|discord|messenger|^consent|credentialui|securityhealth|regedit|^lsass|^logonui'
$NoTitle = '(?i)메일|mail|outlook|편지함|톡\b|카카오톡|talk|teams|slack|메신저|messenger|보안|방화벽|바이러스|백신|security|firewall|defender|antivirus|레지스트리|registry|사용자 계정 컨트롤|user account control'
$NoName = '(?i)상신|결재|승인|보내기|전송|발송|삭제|제거|지우기|휴지통|로그인|서명|끄기|사용 안 ?함|\b(send|submit|approve|delete|remove|uninstall|erase|discard|log ?in|sign ?in|turn off|disable)\b'

function Find-Miki {
    if ((Test-Path -LiteralPath $mine) -and (Get-FileHash -LiteralPath $mine -Algorithm SHA256).Hash -eq $ExeHash) { return $mine }
    foreach ($c in @(Get-Command agent-desktop -All -CommandType Application -ErrorAction SilentlyContinue)) { if ($c.Source -match '\.(cmd|exe)$' -and "$(& $c.Source --version)" -match "\b$([regex]::Escape($Version))\b") { return $c.Source } }
}
function Stop-No($m) { "[안 함] $m"; exit 3 }
function Call([string[]]$a) { $o = (& $script:exe @a | Out-String).Trim(); try { $o | ConvertFrom-Json } catch { "[안 됨] 화면 도구의 답을 읽지 못했습니다: $o"; exit 1 } }

if ($Install) {
    if (Find-Miki) { '[있음] 이미 있어서 받지 않음'; exit 0 }
    $t = Join-Path $env:TEMP "하비미키_$([guid]::NewGuid().ToString('N'))"; New-Item -ItemType Directory -Force $t | Out-Null
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultCredentials
        $ProgressPreference = 'SilentlyContinue'; Invoke-WebRequest $Url -OutFile "$t\m.tgz" -UseBasicParsing -UseDefaultCredentials -TimeoutSec 120
        if ((Get-FileHash "$t\m.tgz" -Algorithm SHA256).Hash -ne $TgzHash) { throw '받은 파일이 공식 파일과 다릅니다' }
        & "$env:SystemRoot\System32\tar.exe" -xzf "$t\m.tgz" -C $t agent-desktop.exe
        if ((Get-FileHash "$t\agent-desktop.exe" -Algorithm SHA256).Hash -ne $ExeHash) { throw '압축을 푼 파일이 공식 파일과 다릅니다' }
        New-Item -ItemType Directory -Force $HB['도구'] | Out-Null; Copy-Item "$t\agent-desktop.exe" $mine -Force
        if ("$(& $mine --version)" -notmatch [regex]::Escape($Version)) { throw '프로그램이 켜지지 않습니다(보안 프로그램이 막았을 수 있음)' }
        "[있음] 설치함: agent-desktop $Version"; exit 0
    } catch { "[안 됨] 화면 도구를 설치하지 못했습니다($($_.Exception.Message)). 방법 안내로 이어 가세요."; exit 1 }
    finally { Remove-Item -LiteralPath $t -Recurse -Force -ErrorAction SilentlyContinue }
}
$script:exe = Find-Miki
if ($Check) { if ($script:exe) { "[있음] agent-desktop $Version" } else { '[없음] 화면 도구(미키)가 없습니다. 직원에게 설치해도 되는지 묻고 -Install' }; exit 0 }
if (-not $Run) { '쓸 기능: -Check | -Install | -Run <명령>'; exit 1 }
if (-not $script:exe) { '[없음] 화면 도구(미키)가 없습니다. 직원에게 설치해도 되는지 묻고 -Install, 싫다고 하면 방법만 안내'; exit 2 }

New-Item -ItemType Directory -Force $HB['도구'] | Out-Null; if ($Run -eq 'windows') { Remove-Item -LiteralPath $env:AGENT_DESKTOP_HOME -Recurse -Force -ErrorAction SilentlyContinue }
if ($Run -in 'windows', 'snapshot', 'find', 'restore') {
    if (-not $App) { Stop-No '-App(프로그램 하나)이 꼭 필요합니다. 화면 전체는 보지 않습니다.' }
    if ($App -match $NoApp) { Stop-No "메일·메신저·보안·관리자 창은 보지 않습니다: $App" }
    $l = Call @('list-windows', '--app', $App)
    if (-not $l.ok) { "[안 됨] $($l.error.message)"; exit 1 }
    $all = @($l.data); $ok = @($all | Where-Object { "$($_.title)" -notmatch $NoTitle })
    if ($Run -eq 'windows') { foreach ($w in $ok) { "$($w.id) | $($w.title)" }; if ($all.Count -gt $ok.Count) { "(보지 않는 창 $($all.Count - $ok.Count)개는 뺌)" }; if (-not $all.Count) { "(열린 창 없음: $App)" }; exit 0 }
    if ($WindowId) { $ok = @($ok | Where-Object { $_.id -eq $WindowId }) }
    if (-not $ok.Count) { Stop-No '볼 수 있는 창이 없습니다(없거나, 메일·메신저·보안 창).' }
    if ($ok.Count -gt 1) { Stop-No "창이 여러 개입니다. -Run windows로 보고 -WindowId로 하나만 고르세요." }
    $a = if ($Run -eq 'restore') { @('restore', '--app', $App) } else { @($Run, '--app', $App, '--window-id', $ok[0].id, '--surface', $Surface) }
    if ($Run -eq 'snapshot') { $a += '-i', '--compact'; if ($Root) { $a += '--root', $Root } }
    if ($Run -eq 'find') { if (-not $Name) { Stop-No '-Name(찾을 단추 글)이 필요합니다.' }; $a += '--name', $Name }
    & $script:exe @a; exit $LASTEXITCODE
}
if ($Ref -notmatch '^@\w+:e\d+$') { Stop-No "-Ref는 snapshot·find에서 받은 번호(@…:e<n>)여야 합니다." }
if ($Run -eq 'get') { & $script:exe get $Ref; exit $LASTEXITCODE }
if ($Run -ne 'scroll-to') {   # 누르기 전에 단추 글을 읽어 본다. 못 읽거나 이름이 없으면 누르지 않는다
    $g = Call @('get', $Ref, '--property', 'title'); $label = "$($g.data.value)"
    if (-not $label) { $g = Call @('get', $Ref); $label = "$($g.data.value)" }
    if (-not $g.ok -or -not $label) { Stop-No '단추 이름을 읽지 못해 누르지 않습니다. 직원에게 직접 눌러 달라고 하세요.' }
    if ("$label $Value" -match $NoName) { Stop-No "하비가 대신 누르지 않는 단추입니다: $label" }
}
$a = @($Run, $Ref); if ($Run -eq 'select') { if (-not $Value) { Stop-No '-Value(고를 것)가 필요합니다.' }; $a += $Value }
& $script:exe @a; exit $LASTEXITCODE
