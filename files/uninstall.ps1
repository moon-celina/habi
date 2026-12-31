# 하나비즈 도우미 지우기 (지우기.bat이 부른다)
#  - 이 설치기가 넣은 것만 지운다: 표시(hanabiz-bundle)가 있는 에이전트·스킬, 설치 기록에 적힌 글꼴·바로가기.
#  - 행사별 작업({행사별작업})·내 설정({내설정})·회사 양식 사본과 Git·Node.js·파이썬은 지우지 않는다. 폴더 이름은 경로표.json 한 곳에(결정 174~178).
#  - 하비 설정은 C:\HABI\.claude(프로젝트 범위, 결정 154). 옛 판이 사용자 설정(~\.claude)에 남긴 하비 것도 함께 정리한다.
#  - 정션·심볼릭 링크로 된 폴더 안의 파일은 지우지 않고 [확인] 줄로 알린다(다른 곳 파일 보호).
# 시험용: uninstall.ps1 -TestMode   /  -LegacyOnly -ClaudeDir <~\.claude>: 그 클로드 설정 쪽 하비 것만 정리(설치기가 부름)
param([switch]$TestMode, [string]$ClaudeDir, [switch]$LegacyOnly)

$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$cl = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $(if ($env:HABI_HOME) { $env:HABI_HOME } else { 'C:\HABI' }) '.claude' }
function Get-LinkedAncestor($p) { $d = [IO.Path]::GetFullPath($p); while ($d) { if ((Test-Path -LiteralPath $d) -and ((Get-Item -LiteralPath $d -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $d }; $d = Split-Path $d -Parent }; $null }
$marker = 'hanabiz-bundle'
$manPath = Join-Path $cl 'hanabiz_install.json'
$logFile = Join-Path $cl 'hanabiz_install.log'
function Say($m, $c = 'Gray') { Write-Host $m -ForegroundColor $c; if (-not $LegacyOnly -and (Test-Path $cl)) { Add-Content $logFile "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [지우기] $m" -Encoding UTF8 } }

$legacy = Join-Path $env:USERPROFILE '.claude'
if (-not $LegacyOnly -and (Test-Path (Join-Path $legacy 'hanabiz_install.json')) -and ([IO.Path]::GetFullPath($legacy) -ne [IO.Path]::GetFullPath($cl))) {
    & $PSCommandPath -LegacyOnly -ClaudeDir $legacy   # 옛 판 흔적 먼저
}
if (-not (Test-Path $manPath)) { Say '설치 기록이 없습니다. 지울 것이 없습니다.' Yellow; exit 0 }
$man = Get-Content $manPath -Raw -Encoding UTF8 | ConvertFrom-Json
$hp = Join-Path $PSScriptRoot '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths $(if ($man.habi) { $man.habi } else { Split-Path $cl })
$left = @(); $left2 = @()

foreach ($a in @($man.agents)) {
    $p = Join-Path $cl "agents\$a"
    if (-not ((Test-Path $p) -and (Select-String -Path $p -Pattern $marker -SimpleMatch -Quiet))) { continue }
    $ln = Get-LinkedAncestor (Split-Path $p); if ($ln) { $left2 += $p; Write-Host "[확인] 하비 에이전트 $p 가 링크 폴더($ln) 안에 있어 지우지 않았습니다. 그 폴더 관리자가 지워 주세요." -ForegroundColor Yellow; continue }
    Remove-Item $p -Force; Say "지움: 에이전트 $a"
}
foreach ($s in @($man.skills)) {
    $p = Join-Path $cl "skills\$s"
    if (-not (Test-Path (Join-Path $p ".$marker"))) { continue }
    $ln = Get-LinkedAncestor (Split-Path $p); if ($ln) { $left2 += $p; Write-Host "[확인] 하비 스킬 연결 $p 가 링크 폴더($ln) 안에 있어 지우지 않았습니다. 그 폴더 관리자가 지워 주세요." -ForegroundColor Yellow; continue }
    if ((Get-Item -LiteralPath $p -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { cmd /c "rmdir `"$p`"" | Out-Null }   # 정션만 지운다(내용은 아래 프로그램 폴더와 함께)
    else { Remove-Item $p -Recurse -Force }   # 예전 판이 복사해 둔 폴더
    Say "지움: 스킬 $s"
}
# 하비 상태 창: 켜져 있으면 끈다(이 설치기가 넣은 하비창.ps1을 돌리는 창만), 그다음 클로드 설정에서 하비 훅만 뺀다
if ($man.prog -and -not $LegacyOnly) {
    $winPs1 = Join-Path $man.prog '하비창\하비창.ps1'
    Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" | Where-Object { $_.CommandLine -and $_.CommandLine.Contains($winPs1) } |
        ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue; Say '하비 창을 껐습니다' }
}
$hooksLinked = $man.hooks -and (Get-LinkedAncestor $man.hooks)
if ($hooksLinked) { $left2 += $man.hooks; Write-Host "[확인] 하비 훅이 든 $($man.hooks) 가 링크 안에 있어 손대지 않았습니다. '상태알림.py' 줄을 직접 지워 주세요." -ForegroundColor Yellow }
elseif ($man.hooks -and $man.python -and (Test-Path $man.python) -and (Test-Path $man.hooks)) {
    $hk = Join-Path $man.prog '하비창\훅설정.py'; if (-not (Test-Path $hk)) { $hk = Join-Path $PSScriptRoot '하비창\훅설정.py' }
    $r = & $man.python $hk uninstall --settings $man.hooks 2>&1
    if ($LASTEXITCODE -eq 0) { Say "클로드 설정: $r" } else { Say "클로드 설정에서 하비 훅을 빼지 못했습니다($r). $($man.hooks) 의 '상태알림.py' 줄을 지우거나 망치에게 알려 주세요." Yellow }
}
if ($LegacyOnly) {   # 옛 판 흔적 정리는 클로드 설정 쪽까지만. 프로그램·바로가기·projects는 새 판 것이니 그대로
    if (-not $left2.Count) { Remove-Item $manPath -Force; Say "옛 판 설치 기록 지움: $manPath" }
    exit 0
}
# 자동 업데이트 예약 작업과 바로가기('하비 지금 업데이트'·'하비 점검'·시작프로그램) 빼기(위험분석 25). 시험 모드 설치는 예약 작업을 만들지 않아 기록에 없다
if ($man.task -and -not $TestMode) {
    if (Get-ScheduledTask -TaskName $man.task -ErrorAction SilentlyContinue) {
        try { Unregister-ScheduledTask -TaskName $man.task -Confirm:$false -ErrorAction Stop; Say "지움: 예약 작업 '$($man.task)'" } catch { Say "예약 작업 '$($man.task)'을 지우지 못했습니다. 작업 스케줄러에서 직접 지워 주세요." Yellow }
    }
}
foreach ($l in @($man.links)) { if ($l -and (Test-Path -LiteralPath $l)) { Remove-Item -LiteralPath $l -Force; Say "지움: $l" } }
if ($man.PSObject.Properties['startMenu'] -and $man.startMenu -and (Test-Path -LiteralPath $man.startMenu) -and -not @(Get-ChildItem -LiteralPath $man.startMenu -Force).Count) { Remove-Item -LiteralPath $man.startMenu -Force; Say "지움: $($man.startMenu)" }   # 시작 메뉴 '하비' 폴더(비었을 때만)
# 하비 프로그램 파일(결정 128)과 직전 판·업데이트 중 남은 폴더(경로표 자리 + 설치 기록 자리). 사용자 것은 건드리지 않는다
if ($man.prog) { foreach ($d in @(@($man.prog, $HB['프로그램']) | Select-Object -Unique | ForEach-Object { $_; "$($_)_이전판"; "$($_)_새"; "$($_)_맞바꿈"; Join-Path (Split-Path $_) '업데이트_임시' }) + @($HB['이전판'], $HB['새판폴더'], $HB['업데이트임시']) | Select-Object -Unique) { if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force; Say "지움: $d" } } }
if (-not $TestMode) { Add-Type -Namespace Hb -Name Font -MemberDefinition '[DllImport("gdi32.dll", CharSet=CharSet.Unicode)] public static extern int RemoveFontResourceW(string f);' }
foreach ($f in @($man.fonts)) {
    if (-not $f) { continue }
    $p = Join-Path $man.fontDir $f
    Remove-ItemProperty $man.fontReg -Name "$([IO.Path]::GetFileNameWithoutExtension($f)) (TrueType)" -ErrorAction SilentlyContinue
    if (-not $TestMode) { [void][Hb.Font]::RemoveFontResourceW($p) }
    try { if (Test-Path $p) { Remove-Item $p -Force -ErrorAction Stop }; Say "지움: 글꼴 $f" }
    catch { $left += $f }   # PowerPoint 등이 쓰는 중이면 파일이 잠겨 있다
}
$done = $HB['설치확인']   # 처음 실행 도구 확인 표시: 지우면 다시 설치할 때 한 번 더 확인한다
$habiFiles = @($HB['상태'], $HB['창위치'], $HB['놀이기록'], $HB['대화목록'], $HB['설치결과'], $HB['업데이트기록'], $HB['채널'], $HB['건너뛸판'], $HB['안내문.기본템플릿_새판'], $HB['안내문.추가페이지_새판']) + @('하비창.log', '상태알림.log', '상태알림.log.old' | ForEach-Object { Join-Path $HB['로그'] $_ })
foreach ($d in @($man.logos, $man.images, $HB['업무매뉴얼'], $HB['도구'])) { if ($d -and (Test-Path $d)) { Remove-Item $d -Recurse -Force; Say "지움: $d" } }   # 설치가 넣은 회사 로고·사내 그림·업무매뉴얼 정리본(결정 244), 하비가 받은 화면 도구(결정 246)
foreach ($p in @($man.shortcut, $man.launcher, $man.usage, $done) + @($habiFiles) + @($man.habiCfg)) { if ($p -and (Test-Path $p)) { Remove-Item $p -Force; Say "지움: $p" } }
if ($man.habi) { $cd = Join-Path $man.habi '.claude'; if ((Test-Path $cd) -and -not (Get-ChildItem $cd -Force)) { Remove-Item $cd -Force } }   # 우리가 만든 설정만 지운 뒤 비었으면
# 비었을 때만 지우는 폴더: 로그·기록·하비 프로그램 칸, 로고를 뺀 회사 공통 칸·회사 양식 칸(사용자 파일이 있으면 그대로). 행사별 작업·내 설정은 손대지 않는다
foreach ($d in $HB['로그'], $HB['기록'], $HB['하비프로그램'], (Split-Path $HB['로고']), $HB['회사자료']) { if ((Test-Path -LiteralPath $d) -and -not @(Get-ChildItem -LiteralPath $d -Force).Count) { Remove-Item -LiteralPath $d -Force } }

if ($left.Count) {
    $man.fonts = $left
    [IO.File]::WriteAllText($manPath, ($man | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
    Say "글꼴 $($left.Count)개는 사용 중이라 못 지웠습니다. PowerPoint를 닫거나 컴퓨터를 다시 켠 뒤 지우기.bat을 한 번 더 실행해 주세요." Yellow
    exit 1
}
Remove-Item $manPath -Force
Say "다 지웠습니다. 행사별 작업($($HB['행사별작업'])), 내 설정($($HB['내설정'])), 회사 양식 사본($($HB['안내문.회사'])), Git·Node.js·파이썬은 남겨 두었습니다." Green
exit 0
