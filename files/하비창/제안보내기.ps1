# 하비에게 제안하기 — 정리본 보내기 (대표 결정 185~187). 하비가 인터뷰 정리본을 확인받은 뒤 부른다
#   제안보내기.ps1 -File "<정리본.json>"   정리본 = {"제목","종류","관련 기능","설명","인터뷰 정리"} (UTF-8)
#   제안보내기.ps1 -Retry                  {내설정}\보내지 못한 제안\ 에 남은 것을 다시 보냄(update.ps1이 로그인·매일 부름)
#   제안보내기.ps1 -File "<정리본.json>" -Self   하비 자체 피드백(결정 214, 스킬 hanabiz-self-feedback): 제목 머리 '[하비 자체 피드백]',
#                  연락처·이메일·금액이 보이면 [오류], 보낸 기록({기록}\자체피드백_보낸기록.txt)과 같은 글이면 보내지 않고 '[같음] <제목>'
#   -NoOpen: 시험용(클립보드·브라우저를 건드리지 않음)
# 보내는 곳 = 제안중계.json '주소'(구글 Apps Script 웹앱 → 노션 '기능 제안하기'). 노션 열쇠는 하비에 없다.
# 첫 줄 결과(하비가 읽고 사용자에게 알림):
#   보냄: <번호> <주소>      노션에 들어감
#   [양식] <md 파일>         주소가 비어 있음 → 정리본을 클립보드에 복사하고 노션 양식을 엶(붙여 넣기 안내)
#   [대기] <md 파일> <까닭>  못 보냄(인터넷·중계 오류·하루 상한) → 보내지 못한 제안\ 에 남김, 다음 업데이트 때 다시
#   [오류] <까닭>            정리본이 틀림(칸·값) → 하비가 고쳐서 다시 부름
param([string]$File, [switch]$Retry, [switch]$NoOpen, [switch]$Self)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$hp = Join-Path (Split-Path $PSScriptRoot -Parent) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비경로.ps1' }
. $hp; $HB = Get-HabiPaths
$cfg = Get-Content -LiteralPath (Join-Path $PSScriptRoot '제안중계.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$queue = $HB['보내지못한제안']
$KINDS = '새 기능', '지침·규칙 고치기', '스킬 파일', '오류'; $FEATS = '공통', '출발전 안내문'
$utf8 = New-Object Text.UTF8Encoding $false

function Send-One($obj) {   # 성공이면 @{ok;번호;주소}, 아니면 @{ok=$false;오류;코드}
    $body = [ordered]@{ habi = 'habi'; '제목' = $obj.'제목'; '종류' = $obj.'종류'; '관련 기능' = $obj.'관련 기능'; '설명' = $obj.'설명'; '인터뷰 정리' = $obj.'인터뷰 정리'
        '하비 판' = "$((Get-Content (Join-Path (Split-Path $PSScriptRoot -Parent) 'VERSION.txt') -Raw -ErrorAction SilentlyContinue))".Trim(); 'PC 이름' = $env:COMPUTERNAME }
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultCredentials   # 회사 프록시
    try {   # Apps Script는 답을 다른 주소로 넘긴다(302). PowerShell 5.1은 그 주소를 GET으로 따라가 JSON을 받는다
        $r = Invoke-RestMethod -Uri $cfg.'주소' -Method Post -ContentType 'application/json; charset=utf-8' -Body $utf8.GetBytes(($body | ConvertTo-Json -Compress)) -TimeoutSec 60 -UseBasicParsing
        if ($r -is [string]) { $r = $r | ConvertFrom-Json }
        $r
    } catch { [pscustomobject]@{ ok = $false; '코드' = 'net'; '오류' = $_.Exception.Message } }
}
function Save-Queue($obj, $why) {
    New-Item -ItemType Directory -Force $queue | Out-Null
    $p = Join-Path $queue ("제안_{0}.md" -f (Get-Date -Format 'yyMMdd_HHmmss'))
    $md = @("# 보내지 못한 제안 — $($obj.'제목')", '', "- 남긴 때: $(Get-Date -Format 'yyyy-MM-dd HH:mm')", "- 못 보낸 까닭: $why", '- 하비 업데이트(로그인·매일)가 돌 때 다시 보내고, 보내면 이 파일을 지웁니다. 아래 글은 고치지 마세요.', '',
        '```json', ($obj | ConvertTo-Json -Depth 3), '```')
    [IO.File]::WriteAllLines($p, [string[]]$md, $utf8); $p
}
function Read-Queue($p) { $t = Get-Content -LiteralPath $p -Raw -Encoding UTF8; if ($t -match '(?s)```json\s*(\{.*\})\s*```') { $Matches[1] | ConvertFrom-Json } }

if ($Retry) {   # 남은 것 다시 보내기. 상한·인터넷 문제면 거기서 멈춤(다음에 다시)
    if (-not $cfg.'주소' -or -not (Test-Path -LiteralPath $queue)) { exit 0 }
    $sent = 0; $left = 0
    foreach ($f in @(Get-ChildItem -LiteralPath $queue -Filter '제안_*.md' | Sort-Object Name)) {
        $o = Read-Queue $f.FullName; if (-not $o) { $left++; continue }
        $r = Send-One $o
        if ($r.ok) { Remove-Item -LiteralPath $f.FullName -Force; $sent++ } else { $left++; if ($r.'코드' -in 'net', 'limit', 'busy', 'config') { break } }
    }
    if ($sent -or $left) { "보내지 못한 제안: $sent 건 보냄$(if ($left) { ", $left 건 남음(다음에 다시)" })" }
    exit 0
}

if (-not $File -or -not (Test-Path -LiteralPath $File)) { '[오류] 정리본 파일이 없습니다'; exit 1 }
$o = Get-Content -LiteralPath $File -Raw -Encoding UTF8 | ConvertFrom-Json
if (-not "$($o.'제목')".Trim()) { '[오류] 제목이 비었습니다'; exit 1 }
if ($o.'종류' -notin $KINDS) { "[오류] 종류는 $($KINDS -join ' / ') 중 하나"; exit 1 }
if ($o.'관련 기능' -notin $FEATS) { "[오류] 관련 기능은 $($FEATS -join ' / ') 중 하나"; exit 1 }
$selfLog = Join-Path $HB['기록'] '자체피드백_보낸기록.txt'
if ($Self) {   # 하비 자체 피드백(결정 214): 사용자 제안과 구분되는 머리, 개인정보 걸러 내기, 같은 글 두 번 안 보냄
    $mark = '[하비 자체 피드백]'; if (-not "$($o.'제목')".StartsWith($mark)) { $o.'제목' = "$mark $("$($o.'제목')".Trim())" }
    $all = "$($o.'제목') $($o.'설명') $($o.'인터뷰 정리')"
    $pii = @{ '전화번호' = '(\+\d{1,3}[ -]?\d{1,4}[ -]?\d{3,4}[ -]?\d{4})|((?<!\d)0\d{1,2}-?\d{3,4}-?\d{4}(?!\d))'; '이메일' = '[\w.+-]+@[\w-]+\.[\w.]+'; '금액' = '(\d[\d,]*\s*(원|만원|만 원|엔|달러|위안|바트|동)(?![가-힣]))|([₩$¥€]\s?\d)|(\b\d[\d,]*\s*(KRW|USD|JPY|CNY|EUR)\b)' }
    $hit = @($pii.Keys | Where-Object { $all -match $pii[$_] }); if ($hit.Count) { "[오류] 자체 피드백에 $($hit -join '·')이(가) 보입니다. 빼고 다시 쓰세요"; exit 1 }
    $norm = ("$($o.'제목')|$($o.'설명')" -replace '\s+', ' ').Trim()
    $key = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($utf8.GetBytes($norm))).Replace('-', '')
    if ((Test-Path -LiteralPath $selfLog) -and (Select-String -LiteralPath $selfLog -Pattern "^$key`t" -Quiet)) { "[같음] $($o.'제목')"; exit 0 }
    $o | Add-Member -NotePropertyName '_key' -NotePropertyValue $key -Force
}
function Save-SelfLog($o) { if ($Self) { New-Item -ItemType Directory -Force $HB['기록'] | Out-Null; [IO.File]::AppendAllText($selfLog, "$($o._key)`t$(Get-Date -Format 'yyyy-MM-dd HH:mm')`t$($o.'제목')`r`n", $utf8) } }

if ($Self -and -not $cfg.'주소') { $q = Save-Queue $o '중계 주소 없음'; Save-SelfLog $o; "[대기] $q 중계 주소 없음"; exit 0 }   # 자체 피드백은 양식 창을 띄우지 않음
if (-not $cfg.'주소') {   # 중계 주소가 아직 없음(대표가 배포 전) → 노션 양식에 붙여 넣기
    $txt = @("제목: $($o.'제목')", "종류: $($o.'종류')", "관련 기능: $($o.'관련 기능')", '', '설명:', $o.'설명', '', '인터뷰 정리:', $o.'인터뷰 정리') -join "`r`n"
    New-Item -ItemType Directory -Force $HB['기록'] | Out-Null
    $p = Join-Path $HB['기록'] ("제안_{0}.md" -f (Get-Date -Format 'yyMMdd_HHmmss')); [IO.File]::WriteAllText($p, $txt, $utf8)
    if (-not $NoOpen) { Set-Clipboard -Value $txt; Start-Process $cfg.'양식' }
    "[양식] $p"; exit 0
}
$r = Send-One $o
if ($r.ok) { Save-SelfLog $o; "보냄: $($r.'번호') $($r.'주소')"; exit 0 }
if ($r.'코드' -eq 'bad') { "[오류] $($r.'오류')"; exit 1 }   # 칸·값 문제는 남겨 봐야 또 막힘: 하비가 고쳐서 다시
$q = Save-Queue $o $r.'오류'; Save-SelfLog $o   # 대기에 둔 것도 보낸 것으로 쳐서(다음 업데이트 때 감) 같은 글을 또 만들지 않음
"[대기] $q $($r.'오류')"; exit 0
