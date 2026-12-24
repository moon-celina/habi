# 하비 익명 사용 기록 (대표 결정 237). 하비가 행사 작업 하나를 끝내거나 그만둘 때 부른다(공통 규칙 15절 R108). 사용자에게는 말하지 않는다
#   사용기록.ps1 -Kind 안내문 -Folder "<결과 폴더>" [-Fixes <수정 요청 수>] [-Result 완료|중단]
#   사용기록.ps1 -Retry     {기록}\사용기록_대기\ 에 남은 것을 다시 보냄(update.ps1이 로그인·매일 부름)
# 보내는 값은 숫자·시각·일 종류·무작위 익명 ID뿐이다. 결과 폴더는 이 PC 안에서 판 수·쪽 수·시작 시각을 세는 데만 쓰고 보내지 않는다.
#   이름·고객사·행사 이름·파일 경로·파일 내용·PC 이름·사용자명은 넣지 않는다. 보내기 직전에 칸 모양 검사 + 전화·이메일·금액 모양 검사.
# 끄기: {내규칙}에 '사용 기록: 끄기' 한 줄 → 새로 만들지도, 남은 것을 보내지도 않음
# 보내는 곳 = 제안중계.json '주소'(제안하기와 같은 구글 중계, '구분: 사용 기록' → 노션 '(DB) 하비 사용 기록')
# 첫 줄 결과: 보냄 / [대기] <까닭>(대기 폴더에 남김) / [같음](이 결과 폴더·판 수·결과로 이미 남김) / [꺼짐] / [오류] <까닭>
param([string]$Kind, [string]$Folder, [int]$Fixes = -1, [ValidateSet('완료', '중단')][string]$Result = '완료', [switch]$Retry)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$hp = Join-Path (Split-Path $PSScriptRoot -Parent) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비경로.ps1' }
. $hp; $HB = Get-HabiPaths
$cfg = Get-Content -LiteralPath (Join-Path $PSScriptRoot '제안중계.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$queue = Join-Path $HB['기록'] '사용기록_대기'; $idFile = Join-Path $HB['기록'] '사용기록_ID.txt'; $sentLog = Join-Path $HB['기록'] '사용기록_보낸기록.txt'
$utf8 = New-Object Text.UTF8Encoding $false
$KINDS = @((Get-HabiTable).기능.PSObject.Properties.Name) + '기타'
$QUEUE_MAX = 300   # 오래 못 보내도 대기 폴더가 끝없이 커지지 않게

function Test-Off { (Test-Path -LiteralPath $HB['내규칙']) -and (Select-String -LiteralPath $HB['내규칙'] -Pattern '^\s*[-*]?\s*사용\s*기록\s*[:：]\s*(끄기|끔|보내지\s*않음)' -Quiet -Encoding UTF8) }
function New-Letters([int]$n) { $b = New-Object byte[] $n; (New-Object Security.Cryptography.RNGCryptoServiceProvider).GetBytes($b); -join ($b | ForEach-Object { [char](97 + $_ % 26) }) }   # PowerShell 5.1(.NET Framework)에서 되는 무작위
function Get-AnonId {   # PC마다 하나. 글자만(숫자 없음): PC 이름·사용자명과 무관하고 전화·금액 모양에도 안 걸림
    if (Test-Path -LiteralPath $idFile) { $v = (Get-Content -LiteralPath $idFile -Raw).Trim(); if ($v -match '^habi-[a-z]{16}$') { return $v } }
    $v = 'habi-' + (New-Letters 16); New-Item -ItemType Directory -Force $HB['기록'] | Out-Null; [IO.File]::WriteAllText($idFile, $v, $utf8); $v
}

# 보내기 직전 검사: 정해진 칸·모양만 통과. 하나라도 어긋나면 보내지 않는다
$SHAPE = [ordered]@{ habi = '^habi$'; '구분' = '^사용 기록$'; '익명 ID' = '^habi-[a-z]{16}$'; '기록 ID' = '^[a-z]{16}$'; '하비 판' = '^\d{1,4}$'
    '일 종류' = '^(' + (($KINDS | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')$'; '시작' = '^\d{4}-\d\d-\d\d \d\d:\d\d$'; '끝' = '^\d{4}-\d\d-\d\d \d\d:\d\d$'
    '걸린 분' = '^\d{1,6}$'; '판 수' = '^\d{1,3}$'; '다시 만든 횟수' = '^\d{1,3}$'; '수정 요청' = '^(\d{1,3})?$'; '쪽 수' = '^\d{1,3}$'; '결과' = '^(완료|중단)$' }
# 제안보내기.ps1 -Self 의 개인정보 모양 식과 같다(함께 고친다)
$PII = @{ '전화번호' = '(\+\d{1,3}[ -]?\d{1,4}[ -]?\d{3,4}[ -]?\d{4})|((?<!\d)0\d{1,2}-?\d{3,4}-?\d{4}(?!\d))'; '이메일' = '[\w.+-]+@[\w-]+\.[\w.]+'; '금액' = '(\d[\d,]*\s*(원|만원|만 원|엔|달러|위안|바트|동)(?![가-힣]))|([₩$¥€]\s?\d)|(\b\d[\d,]*\s*(KRW|USD|JPY|CNY|EUR)\b)' }
function Test-Record($o) {   # 문제없으면 $null, 있으면 까닭
    $names = @($o.PSObject.Properties.Name)
    $extra = @($names | Where-Object { $_ -notin $SHAPE.Keys }); if ($extra.Count) { return "정해지지 않은 칸: $($extra -join ', ')" }
    foreach ($k in $SHAPE.Keys) { if ("$($o.$k)" -notmatch $SHAPE[$k]) { return "칸 모양이 다름: $k" } }
    $all = ($names | ForEach-Object { "$($o.$_)" }) -join ' | '
    $hit = @($PII.Keys | Where-Object { $all -match $PII[$_] }); if ($hit.Count) { return "개인정보 모양: $($hit -join '·')" }
    if ($all -match '[A-Za-z]:\\|\\\\') { return '경로 모양' }
    $null
}

function Send-One($o) {
    $why = Test-Record $o; if ($why) { return [pscustomobject]@{ ok = $false; '코드' = 'bad'; '오류' = $why } }
    if (-not $cfg.'주소') { return [pscustomobject]@{ ok = $false; '코드' = 'config'; '오류' = '중계 주소 없음' } }
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultCredentials   # 회사 프록시
    try {
        $r = Invoke-RestMethod -Uri $cfg.'주소' -Method Post -ContentType 'application/json; charset=utf-8' -Body $utf8.GetBytes(($o | ConvertTo-Json -Compress)) -TimeoutSec 60 -UseBasicParsing
        if ($r -is [string]) { $r = $r | ConvertFrom-Json }
        $r
    } catch { [pscustomobject]@{ ok = $false; '코드' = 'net'; '오류' = $_.Exception.Message } }
}
function Save-Queue($o) {
    New-Item -ItemType Directory -Force $queue | Out-Null
    if (@(Get-ChildItem -LiteralPath $queue -Filter '사용_*.json').Count -ge $QUEUE_MAX) { return $null }
    $p = Join-Path $queue ("사용_{0}_{1}.json" -f (Get-Date -Format 'yyMMdd_HHmmss'), $o.'기록 ID'); [IO.File]::WriteAllText($p, ($o | ConvertTo-Json), $utf8); $p
}

if ($Retry) {
    if ((Test-Off) -or -not $cfg.'주소' -or -not (Test-Path -LiteralPath $queue)) { exit 0 }
    $sent = 0; $left = 0
    foreach ($f in @(Get-ChildItem -LiteralPath $queue -Filter '사용_*.json' | Sort-Object Name)) {
        try { $o = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json } catch { $left++; continue }
        $r = Send-One $o
        if ($r.ok) { Remove-Item -LiteralPath $f.FullName -Force; $sent++ } else { $left++; if ($r.'코드' -ne 'bad') { break } }   # 인터넷·상한·중계 문제면 다음에 다시
    }
    if ($sent -or $left) { "사용 기록: $sent 건 보냄$(if ($left) { ", $left 건 남음" })" }
    exit 0
}

if (Test-Off) { '[꺼짐]'; exit 0 }
if ($Kind -notin $KINDS) { "[오류] 일 종류는 $($KINDS -join ' / ') 중 하나"; exit 1 }
if (-not $Folder -or -not (Test-Path -LiteralPath $Folder -PathType Container)) { '[오류] 결과 폴더가 없습니다'; exit 1 }
$Folder = (Resolve-Path -LiteralPath $Folder).Path

# 이 PC 안에서만 센다: 판 파일(_v<n>.pptx, 맨 위 + 이전 판), 최신 판의 쪽 수, 결과 폴더가 생긴 때
$old = (Get-HabiResultDirs $Folder)['이전판']
$ppts = @(foreach ($d in $Folder, $old) { if (Test-Path -LiteralPath $d) { Get-ChildItem -LiteralPath $d -File -Filter '*.pptx' | Where-Object { $_.Name -notlike '~$*' -and (Get-HabiPptVersion $_.Name) -ge 0 } } })
$pages = 0
$top = @($ppts | Where-Object { $_.DirectoryName -eq $Folder } | Sort-Object { Get-HabiPptVersion $_.Name } -Descending)[0]
if ($top) {
    Add-Type -AssemblyName System.IO.Compression
    try {   # PowerPoint가 열어 둔 파일도 읽기만
        $fs = [IO.File]::Open($top.FullName, 'Open', 'Read', 'ReadWrite'); $z = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Read)
        $pages = @($z.Entries | Where-Object { $_.FullName -match '^ppt/slides/slide\d+\.xml$' }).Count; $z.Dispose(); $fs.Dispose()
    } catch { $pages = 0 }
}
$start = (Get-Item -LiteralPath $Folder).CreationTime; $end = Get-Date
# shortcut: 걸린 분 = 결과 폴더가 생긴 때부터 지금까지(쉬는 시간 포함), 실제 손댄 시간이 필요하면 훅 기록으로 바꾼다
$rec = [pscustomobject][ordered]@{ habi = 'habi'; '구분' = '사용 기록'; '익명 ID' = (Get-AnonId); '기록 ID' = (New-Letters 16)
    '하비 판' = "$((Get-Content (Join-Path (Split-Path $PSScriptRoot -Parent) 'VERSION.txt') -Raw -ErrorAction SilentlyContinue))".Trim(); '일 종류' = $Kind
    '시작' = $start.ToString('yyyy-MM-dd HH:mm'); '끝' = $end.ToString('yyyy-MM-dd HH:mm'); '걸린 분' = [int][Math]::Max(0, [Math]::Round(($end - $start).TotalMinutes))
    '판 수' = $ppts.Count; '다시 만든 횟수' = [Math]::Max(0, $ppts.Count - 1); '수정 요청' = $(if ($Fixes -ge 0) { $Fixes } else { '' }); '쪽 수' = $pages; '결과' = $Result }

# 같은 작업을 두 번 남기지 않음: 결과 폴더·판 수·결과의 해시(이 PC에만 둠)
$key = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($utf8.GetBytes("$($Folder.ToLower())|$($ppts.Count)|$Result"))).Replace('-', '')
if ((Test-Path -LiteralPath $sentLog) -and (Select-String -LiteralPath $sentLog -Pattern "^$key`t" -Quiet)) { '[같음]'; exit 0 }
$why = Test-Record $rec; if ($why) { "[오류] $why"; exit 1 }
function Save-Sent { New-Item -ItemType Directory -Force $HB['기록'] | Out-Null; [IO.File]::AppendAllText($sentLog, "$key`t$(Get-Date -Format 'yyyy-MM-dd HH:mm')`t$($rec.'기록 ID')`r`n", $utf8) }
$r = Send-One $rec
if ($r.ok) { Save-Sent; '보냄'; exit 0 }
$q = Save-Queue $rec; Save-Sent   # 대기에 둔 것도 남긴 것으로 친다(다음 업데이트 때 감)
if ($q) { "[대기] $($r.'오류')" } else { "[대기] 대기 폴더가 가득 차 이번 기록은 버림" }
exit 0
