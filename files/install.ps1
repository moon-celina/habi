# 하나비즈 도우미 설치 (설치하기.bat이 부른다)
#  - 관리자 권한이 필요 없다. 프로그램은 {프로그램}(폴더 이름은 경로표.json 한 곳에, 결정 174~178), 에이전트·스킬·상태 훅은 프로젝트 범위 C:\HABI\.claude\ 에만(결정 154), 글꼴은 사용자 글꼴로 넣는다.
#  - 사용자 클로드 설정(~\.claude)은 쓰지 않는다. 다른 도우미·공용 폴더와 섞이지 않게. 옛 판이 거기 남긴 하비 흔적만 정리한다.
#  - 정션·심볼릭 링크로 된 폴더 안에는 쓰지 않는다(링크면 멈추고 설치결과에 남김).
#  - 여러 번 실행해도 안전하다. 이미 있는 것은 건너뛰거나 새 판으로 바꾼다.
#  - 받는 사람 PC에 같은 이름의 에이전트·스킬이 이미 있고, 그것이 이 설치기가 넣은 것이 아니면 덮어쓰지 않는다.
#  - 로그인 정보·API 키는 다루지 않는다.
# 시험용: install.ps1 -TestMode  (USERPROFILE·LOCALAPPDATA·APPDATA를 가짜 폴더로 바꾼 뒤 실행. 레지스트리는 시험용 키에, 바탕화면은 가짜 폴더에)
param([switch]$TestMode, [string]$HabiRoot, [string]$ClaudeDir, [ValidateSet('', 'pilot', 'all')][string]$Channel = '')   # -Channel pilot: 새 판을 먼저 받는 시범 팀원(설치하기_시범.bat, 위험분석 15)   # -HabiRoot·-ClaudeDir: 시험 때 설치 위치를 바꾼다

$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$here    = $PSScriptRoot
$version = (Get-Content (Join-Path $here 'VERSION.txt') -Raw).Trim()
# 작업 폴더(대표 결정 127·176): C:\HABI (행사 결과는 {행사별작업}\<YYMM 행사명 지역>\<기능>\). 시험 때는 HABI_HOME 또는 가짜 사용자 폴더 안 HABI
$work    = if ($HabiRoot) { $HabiRoot } elseif ($env:HABI_HOME) { $env:HABI_HOME } elseif ($TestMode) { Join-Path $env:USERPROFILE 'HABI' } else { 'C:\HABI' }
. (Join-Path $here '하비경로.ps1'); $HB = Get-HabiPaths $work   # 폴더 이름은 경로표.json 한 곳에
$cl      = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $work '.claude' }   # 프로젝트 범위: C:\HABI에서 연 대화만 읽는다
$userCl  = Join-Path $env:USERPROFILE '.claude'   # 옛 판(v13 앞) 흔적을 찾는 곳. 여기에는 새로 쓰지 않는다
$prog    = $HB['프로그램']   # 하비 프로그램 파일 실제 위치(결정 128·174)
$desktop = if ($TestMode) { Join-Path $env:USERPROFILE 'Desktop' } else { [Environment]::GetFolderPath('Desktop') }
$fontReg = if ($TestMode) { 'HKCU:\Software\HanabizInstallTest\Fonts' } else { 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts' }
$fontDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
$marker  = 'hanabiz-bundle'
$manPath = Join-Path $cl 'hanabiz_install.json'
# 링크 폴더 안에 쓰지 않기: 쓸 폴더와 그 위 폴더 중 정션·심볼릭 링크가 있으면 멈춘다
function Get-LinkedAncestor($p) { $d = [IO.Path]::GetFullPath($p); while ($d) { if ((Test-Path -LiteralPath $d) -and ((Get-Item -LiteralPath $d -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $d }; $d = Split-Path $d -Parent }; $null }
foreach ($d in $work, $cl, (Join-Path $cl 'agents'), (Join-Path $cl 'skills'), $prog) {
    $ln = Get-LinkedAncestor $d
    if ($ln) {
        $m = "설치를 멈췄습니다: $d 가 링크 폴더($ln) 안에 있습니다. 다른 곳의 파일이 섞이지 않게 링크 폴더 안에는 설치하지 않습니다. 망치에게 알려 주세요."
        Write-Host $m -ForegroundColor Red; [IO.File]::WriteAllLines((Join-Path $env:TEMP '하비_설치결과.txt'), @("[확인] $m"), (New-Object Text.UTF8Encoding $true))
        if (-not (Get-LinkedAncestor $work)) { New-Item -ItemType Directory -Force (Split-Path $HB['설치결과']) | Out-Null; [IO.File]::WriteAllLines($HB['설치결과'], @("[확인] $m"), (New-Object Text.UTF8Encoding $true)) }
        exit 2
    }
}
New-Item -ItemType Directory -Force $cl | Out-Null
$logFile = Join-Path $cl 'hanabiz_install.log'
$ok = @(); $warn = @()
function Log($m) { Add-Content $logFile "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $m" -Encoding UTF8 }
function Say($m, $c = 'Gray') { Write-Host $m -ForegroundColor $c; Log $m }

Say "하비(하나비즈 도우미) 설치 (판 $version)" Green
# 인터넷에서 받은 파일 표시(MOTW)를 풀어 스크립트가 막히지 않게(위험분석 2). 바로가기·예약 작업은 -NoProfile -ExecutionPolicy Bypass로 돈다
Get-ChildItem (Split-Path $here -Parent) -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
if ($TestMode) { Say "시험 모드: $env:USERPROFILE" Cyan }

# 옛 판이 사용자 클로드 설정(~\.claude)에 넣은 하비 것(에이전트·스킬 연결·상태 훅·설치 기록)만 정리한다. 링크 폴더 안은 건드리지 않고 알린다
$legacyMan = if (Test-Path (Join-Path $userCl 'hanabiz_install.json')) { Get-Content (Join-Path $userCl 'hanabiz_install.json') -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }   # 옛 판이 만든 C:\HABI 설정 파일도 우리 것으로 본다
if ((Test-Path (Join-Path $userCl 'hanabiz_install.json')) -and ([IO.Path]::GetFullPath($userCl) -ne [IO.Path]::GetFullPath($cl))) {
    $o = & (Join-Path $here 'uninstall.ps1') -LegacyOnly -ClaudeDir $userCl 2>&1 | Out-String
    Log "옛 판 정리: $o"
    foreach ($l in ($o -split "`r?`n" | Where-Object { $_ -match '^\[확인\]' })) { $warn += $l.Substring(5).Trim() }
    $ok += '옛 판이 사용자 클로드 설정에 남긴 하비 흔적 정리'
}

# 지난번 설치 기록 (지우기.bat이 우리가 넣은 것만 지우려고 쓴다)
$man = if (Test-Path $manPath) { Get-Content $manPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
# 이미 깐 PC(판 17 이하 등)는 먼저 폴더 자리를 맞춘다(결정 174~178): 사용자 파일은 복사 → 해시 대조 → 옛 것 정리. 연결·훅·예약 작업은 아래 설치가 새로 한다
if ($man) {
    $mv = @(& (Join-Path $here 'update.ps1') -Migrate -MoveOnly -HabiRoot $work -ClaudeDir $cl 2>&1 | ForEach-Object { "$_" })
    if ($mv -match '폴더 정리') { $ok += ($mv -match '폴더 정리' | Select-Object -Last 1) -replace '^\S+ \S+ ', '' }
    if ($mv -match '\[확인\]|실패') { $warn += "폴더 정리: $(($mv -match '\[확인\]|실패') -join ' ')" }
    $man = Get-Content $manPath -Raw -Encoding UTF8 | ConvertFrom-Json
}
$fontsMine = @(); if ($man -and $man.fonts) { $fontsMine = @($man.fonts) }

# 1) 터미널용 claude 명령 확인 (설치는 하지 않는다). 있으면 바탕화면 바로가기, 없으면 클로드 앱 Code 탭 안내 (결정 26)
$hasCli = [bool](Get-Command claude -ErrorAction SilentlyContinue)
$appTip = "클로드 앱을 열고 Code 탭에서 '출발전 안내문 만들어 줘'라고 말하세요."
if ($hasCli) {   # 로그인 상태만 본다(이메일 등은 읽지 않음, 위험분석 8)
    $li = try { (cmd /c "claude auth status --json 2>nul" | Out-String | ConvertFrom-Json).loggedIn } catch { $null }
    if ($li) { $ok += '클로드 코드 명령(claude): 있음, 로그인됨' } else { $warn += "클로드 코드 명령(claude)에 로그인되어 있지 않습니다. 클로드 앱에서 로그인했는지 확인해 주세요." }
} else { $ok += '클로드 코드 명령(claude): 없음(하비 대화 열기는 클로드 앱만으로 됨, 판 28)' }

# 2·3) 프로그램 파일은 {프로그램}\ 에 두고(대표 결정 128·174), 클로드가 찾는 .claude 쪽에는 연결만 둔다.
#   스킬: .claude\skills\<이름> = 프로그램\skills\<이름>을 가리키는 디렉터리 정션(mklink /J, 관리자 권한 불필요)
#   에이전트: .claude\agents\<이름>.md = 프로그램\agents\<이름>.md의 하드링크(안 되면 복사본). agents 폴더 통째 정션은 사용자 기존 에이전트를 가려서 쓰지 않는다
#   같은 이름의 남의 파일·폴더(우리 표시 없음)는 덮어쓰지 않는다(결정 116). 예전 판이 복사해 둔 우리 폴더는 정션으로 바꾼다.
function Test-Junction($p) { (Test-Path -LiteralPath $p) -and ((Get-Item -LiteralPath $p -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) }
function Remove-Junction($p) { cmd /c "rmdir `"$p`"" | Out-Null }   # 정션만 지운다(가리키는 폴더 내용은 그대로). Remove-Item -Recurse는 내용까지 지울 수 있어 쓰지 않는다
New-Item -ItemType Directory -Force (Join-Path $prog 'agents'), (Join-Path $prog 'skills'), (Join-Path $cl 'agents'), (Join-Path $cl 'skills') | Out-Null
foreach ($a in Get-ChildItem (Join-Path $here 'agents') -Filter *.md) {
    $src = Join-Path $prog "agents\$($a.Name)"; $dst = Join-Path $cl "agents\$($a.Name)"
    if ((Test-Path $dst) -and -not (Select-String -Path $dst -Pattern $marker -SimpleMatch -Quiet)) { $warn += "에이전트 $($a.Name): 같은 이름의 다른 파일이 있어 건너뜀 ($dst)"; continue }
    if (Test-Path $dst) { Remove-Item $dst -Force }
    Copy-Item $a.FullName $src -Force
    try { New-Item -ItemType HardLink -Path $dst -Target $src -ErrorAction Stop | Out-Null; $how = '연결' } catch { Copy-Item $src $dst -Force; $how = '복사' }
    $ok += "에이전트 $($a.BaseName) ($how)"
}
$skillsMine = @()
foreach ($s in Get-ChildItem (Join-Path $here 'skills') -Directory) {
    $src = Join-Path $prog "skills\$($s.Name)"; $dst = Join-Path $cl "skills\$($s.Name)"
    # 판이 되돌려져 가리킬 곳이 없어진 우리 연결은 지우고 다시 잇는다(update.ps1 Sync-Links와 같음)
    $it = Get-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue; if ($it -and $it.LinkType -and @($it.Target)[0] -eq $src -and -not (Test-Path -LiteralPath $src)) { Remove-Junction $dst }
    if ((Test-Path $dst) -and -not (Test-Path (Join-Path $dst ".$marker"))) { $warn += "스킬 $($s.Name): 같은 이름의 다른 폴더가 있어 건너뜀 ($dst)"; continue }
    robocopy $s.FullName $src /MIR /XD logs /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { $warn += "스킬 $($s.Name): 복사 실패 (robocopy $LASTEXITCODE)"; continue }
    Set-Content (Join-Path $src ".$marker") "하나비즈 도우미 설치기가 넣은 폴더 (판 $version). 지우기.bat이 이 표시가 있는 폴더만 지웁니다." -Encoding UTF8
    if (Test-Junction $dst) { Remove-Junction $dst } elseif (Test-Path $dst) { Remove-Item $dst -Recurse -Force }   # 우리 표시가 있는 예전 복사본
    cmd /c "mklink /J `"$dst`" `"$src`"" | Out-Null
    if (-not (Test-Junction $dst)) {   # 보안 프로그램이 연결을 막으면 복사본으로 대신한다(위험분석 1). 업데이트가 복사본도 새 판으로 맞춘다
        robocopy $src $dst /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
        foreach ($f in '경로표.json', '하비경로.ps1') { Copy-Item (Join-Path $here $f) (Join-Path $cl $f) -Force }   # 복사본 스킬이 경로표를 찾는 자리(스킬 폴더 두 칸 위)
        if ($LASTEXITCODE -ge 8) { $warn += "스킬 $($s.Name): 연결(정션)도 복사도 못 했습니다 ($dst). 보안 프로그램이 막는지 확인해 주세요."; continue }
        $ok += "스킬 $($s.Name) (연결이 막혀 복사본으로)"; $skillsMine += $s.Name; continue
    }
    $skillsMine += $s.Name; $ok += "스킬 $($s.Name)"
}
# 3b) 하비 상태 창(결정 115·129·130·133): 프로그램\하비창\(창·그림·훅 설정 도구) + 프로그램\상태알림.py
#   윈도우 시작 때 자동 실행은 넣지 않는다. 하비를 쓸 때(바로가기, 하비 창의 첫 훅) 켜진다.
if (Test-Path -LiteralPath (Join-Path $prog 'plugins')) { Remove-Item -LiteralPath (Join-Path $prog 'plugins') -Recurse -Force -ErrorAction SilentlyContinue }   # 루루는 판 19부터 넣지 않음(결정 181). 판 18까지 넣은 것을 지운다
robocopy (Join-Path $here '하비창') (Join-Path $prog '하비창') /MIR /NFL /NDL /NJH /NJS /NP | Out-Null
if ($LASTEXITCODE -ge 8) { $warn += "하비 상태 창: 복사 실패 (robocopy $LASTEXITCODE)" }
Copy-Item (Join-Path $here '상태알림.py') (Join-Path $prog '상태알림.py') -Force
# 3c) 자동 업데이트 프로그램·판 번호·점검 모으기(결정 96, 위험분석 28), 회사 로고(결정 105: 공개 묶음에는 없고 처음 설치 파일의 '로고' 폴더에만), 기본 템플릿 사본(결정 122·128)
foreach ($f in 'VERSION.txt', 'update.ps1', 'uninstall.ps1', '업데이트주소.txt', '점검모으기.ps1', 'manifest.txt', '경로표.json', '하비경로.ps1') { if (Test-Path (Join-Path $here $f)) { Copy-Item (Join-Path $here $f) (Join-Path $prog $f) -Force } }   # manifest = 받은 그대로의 해시(팀원이 고친 파일 찾기, 결정 155)
# 내 규칙(결정 155): 팀원이 하비에게 "앞으로 이렇게 해 줘" 한 것을 하비가 적는 곳. 빈 틀만 만들고, 업데이트·지우기는 손대지 않는다
$myRules = $HB['내규칙']; New-Item -ItemType Directory -Force $HB['행사별작업'], $HB['회사자료'], (Split-Path $myRules), $HB['하비프로그램'] | Out-Null
if (-not (Test-Path -LiteralPath $myRules)) { [IO.File]::WriteAllText($myRules, "# 내 규칙 (이 PC에서만, 업데이트·지우기가 손대지 않음)`n- 하비에게 `"앞으로 이렇게 해 줘`"라고 하면 하비가 아래에 날짜와 한 줄로 적고 다음부터 따릅니다. 직접 적어도 됩니다.`n", (New-Object Text.UTF8Encoding $false)); $ok += "내 규칙 파일: $myRules" }
if ($Channel) { [IO.File]::WriteAllText($HB['채널'], $Channel, (New-Object Text.UTF8Encoding $false)); $ok += "업데이트 채널: $Channel" }
$logoSrc = Join-Path (Split-Path $here -Parent) '로고'; $logoDir = $HB['로고']
if (Test-Path (Join-Path $logoSrc '*.png')) { New-Item -ItemType Directory -Force $logoDir | Out-Null; Copy-Item (Join-Path $logoSrc '*.png') $logoDir -Force; $ok += "회사 로고: $logoDir" }
$imgSrc = Join-Path (Split-Path $here -Parent) '그림'; $imgDir = $HB['안내문.그림']   # 남이 만든 공항 지도·물품 사진(결정 151): 처음 설치 파일에만
if (Test-Path (Join-Path $imgSrc '그림_목록.txt')) { New-Item -ItemType Directory -Force $imgDir | Out-Null; Copy-Item (Join-Path $imgSrc '*') $imgDir -Recurse -Force; $ok += "사내 그림: $imgDir" }
elseif (-not (Test-Path (Join-Path $imgDir '그림_목록.txt'))) { $warn += "'그림' 폴더가 없습니다. 처음 설치 파일을 압축을 푼 그대로 다시 실행해 주세요. 없으면 공항 지도·반입 물품 사진 칸이 '그림 자리'로 남습니다." }
if (-not (Test-Path (Join-Path $logoSrc '*.png')) -and -not (Test-Path (Join-Path $logoDir '*.png'))) { $warn += "회사 로고 폴더가 없습니다. 처음 설치 파일(노션 첨부)을 압축을 푼 그대로(설치하기.bat 옆에 '로고' 폴더) 다시 실행해 주세요. 로고 없이 만들면 로고 칸이 빠집니다." }
# 업무매뉴얼 정리본(결정 244): 처음 설치 파일의 '업무매뉴얼' 폴더에만 있다. {업무매뉴얼}은 프로그램 폴더 밖이라 업데이트가 손대지 않는다
$docSrc = Join-Path (Split-Path $here -Parent) '업무매뉴얼'; $docDir = $HB['업무매뉴얼']
if (Test-Path -LiteralPath (Join-Path $docSrc '목차.md')) {
    try {
        New-Item -ItemType Directory -Force $docDir | Out-Null; $docs = @(Get-ChildItem -LiteralPath $docSrc -Filter *.md -File)
        foreach ($d in $docs) { Copy-Item -LiteralPath $d.FullName $docDir -Force -ErrorAction Stop }
        Get-ChildItem -LiteralPath $docDir -Filter *.md -File | Where-Object { $_.Name -notin $docs.Name } | Remove-Item -Force   # 새 정리본에서 빠진 옛 글로 답하지 않게
        $ok += "업무매뉴얼 정리본: 글 $($docs.Count)개"
    } catch { $warn += "업무매뉴얼 정리본을 다 넣지 못했습니다($($_.Exception.Message)). 설치하기.bat을 다시 실행해 주세요." }
} elseif (-not (Test-Path -LiteralPath (Join-Path $docDir '목차.md'))) { $warn += "'업무매뉴얼' 폴더가 없습니다. 회사 업무 방법을 하비에게 물으려면 처음 설치 파일을 압축을 푼 그대로 다시 실행해 주세요." }
foreach ($m in @(& (Join-Path $prog 'update.ps1') -SyncTemplate -HabiRoot $work -ClaudeDir $cl)) { if ($m) { $warn += "기본 템플릿: $m" } }
if (Test-Path -LiteralPath $HB['안내문.기본템플릿']) { $ok += "회사 양식 사본: $($HB['안내문.회사'])" }
else { $warn += "기본 템플릿 사본($($HB['안내문.기본템플릿']))을 만들지 못했습니다. 설치하기.bat을 다시 실행하거나 망치에게 알려 주세요." }

# 4) 글꼴: 사용자 글꼴로 설치 (관리자 권한 없이). 이미 있으면 건너뜀. 목록·해시는 하비창\글꼴목록.txt, zip에 없으면 그 글꼴만 받는다(판 33)
$fr = try { & (Join-Path $here '하비창\글꼴맞춤.ps1') -FontDir $fontDir -FontReg $fontReg -Source (Join-Path $here 'fonts') } catch { [pscustomobject]@{ Added = @(); Missing = @('전부'); Why = $_.Exception.Message } }
$fontsMine = @(@($fontsMine) + @($fr.Added) | Where-Object { $_ } | Select-Object -Unique)
if ($fr.Missing.Count) { $warn += "글꼴 $($fr.Missing.Count)개가 설치되지 않았습니다($($fr.Missing -join ', '): $($fr.Why)). 안내문이 다른 글꼴로 보일 수 있습니다. 설치하기.bat을 다시 실행하거나 망치에게 알려 주세요." }
else { $ok += "글꼴: 새로 $($fr.Added.Count)개, 모두 있음 (Pretendard·Paperlogy)" }

# 5) 파이썬: 없으면 설치 (사용자 전용, 관리자 권한 없음). 엑셀·워드·HWP 읽기에 쓴다
function Find-Python {
    foreach ($c in @(Get-Command python, py -All -ErrorAction SilentlyContinue)) {
        if ($c.Source -like '*\WindowsApps\*') { continue }   # 스토어 바로가기(가짜 python)는 건너뛴다
        cmd /c "`"$($c.Source)`" --version >nul 2>&1"; if ($LASTEXITCODE -eq 0) { return $c.Source }
    }
    foreach ($p in Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe" -ErrorAction SilentlyContinue) { return $p.FullName }
    $null
}
$py = Find-Python
if (-not $py -and -not $TestMode) {   # 하비 처음 실행 도구 설치(결정 126)와 같은 프로그램: winget Python.Python.3.13 → 안 되면 python.org 설치 파일, PATH에 넣기
    Say '파이썬을 설치합니다 (몇 분 걸릴 수 있습니다)...' Yellow
    & (Join-Path $prog 'skills\hanabiz-departure-guide\scripts\setup_tools.ps1') -Install Python *>> $logFile
    $py = Find-Python
}
if ($py) {
    $ok += "파이썬: $py"
    # 패키지: markitdown(엑셀·워드·PPT·PDF 읽기), olefile(HWP), Pillow·defusedxml·lxml(PPT 스킬)
    $pkgs = 'markitdown[pdf,docx,pptx,xlsx,xls]', 'olefile', 'pillow', 'defusedxml', 'lxml'
    $pkgArgs = ($pkgs | ForEach-Object { '"' + $_ + '"' }) -join ' '
    cmd /c "`"$py`" -m pip install --user -q --disable-pip-version-check $pkgArgs >> `"$logFile`" 2>&1"
    cmd /c "`"$py`" -c `"import markitdown, olefile, PIL, defusedxml, lxml`" >nul 2>&1"
    if ($LASTEXITCODE -eq 0) { $ok += '파이썬 패키지: 준비됨' } else { $warn += "파이썬 패키지 설치가 끝나지 않았습니다. 인터넷 연결을 확인하고 설치하기.bat을 다시 실행해 주세요. (기록: $logFile)" }
} else { $warn += '파이썬을 설치하지 못했습니다. 엑셀·워드 파일 대신 PDF나 글로 일정표를 넣으면 쓸 수 있습니다. https://www.python.org 에서 설치 후 설치하기.bat을 다시 실행해 주세요.' }

# 5a) C:\HABI\.claude\settings.json 의 "agent": "hanabiz-helper" (결정 135). 훅(5b)이 같은 파일에 더해지므로 먼저 만든다. 이미 우리 파일이면 그대로(훅 보존)
$habiCfg = @()
$cfgDir = $cl; $cfgFile = Join-Path $cfgDir 'settings.json'
if ((@($man.habiCfg) + @($legacyMan.habiCfg)) -contains $cfgFile -and (Test-Path $cfgFile)) { $habiCfg += $cfgFile }
elseif (-not (Test-Path $cfgFile)) {   # 사용자가 만든 파일이면 덮어쓰지 않는다
    New-Item -ItemType Directory -Force $cfgDir | Out-Null
    [IO.File]::WriteAllText($cfgFile, "{`n  `"agent`": `"hanabiz-helper`"`n}`n", (New-Object Text.UTF8Encoding $false)); $habiCfg += $cfgFile
} else { $warn += "$cfgFile 이 이미 있어 그대로 두었습니다. 클로드 앱 대화가 하비로 시작하지 않으면 이 파일에 `"agent`": `"hanabiz-helper`" 를 넣어 주세요." }
# 5b) 하비 상태 훅: 프로젝트 설정(C:\HABI\.claude\settings.json)에 하비 훅만 더한다(공식 문서: 프로젝트 settings.json의 hooks). 남의 설정은 그대로, 처음 설정은 settings.json.hanabiz_backup으로 남김
#   훅은 하비 세션(hanabiz-helper)에서만 상태를 쓰고, 실패해도 Claude 작업을 멈추지 않는다(비동기·종료 코드 0)
$settings = Join-Path $cl 'settings.json'; $hooksDone = $false
if ($py) {
    $r = & $py (Join-Path $prog '하비창\훅설정.py') install --settings $settings --python $py --script (Join-Path $prog '상태알림.py') 2>&1
    Log "훅설정: $r"
    if ($LASTEXITCODE -eq 0) { $hooksDone = $true; $ok += '하비 상태 창: 훅을 클로드 설정에 넣음 (원래 설정은 그대로)' }
    else { $warn += "하비 상태 창: 클로드 설정 파일($settings)을 읽지 못해 훅을 넣지 않았습니다. 하비는 쓸 수 있고, 하비 창 그림만 안 바뀝니다." }
} else { $warn += '하비 상태 창: 파이썬이 없어 훅을 넣지 않았습니다. 파이썬 설치 후 설치하기.bat을 다시 실행해 주세요.' }

# 6) PowerPoint 확인 (안내문 만들기와 그림 점검에 필요)
$ppt = Test-Path 'Registry::HKEY_CLASSES_ROOT\PowerPoint.Application'
if ($ppt) { $cv = (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\PowerPoint.Application\CurVer' -ErrorAction SilentlyContinue).'(default)'; $ok += "PowerPoint: 있음 ($cv)" } else { $warn += 'PowerPoint를 찾지 못했습니다. 안내문 PPT를 만들려면 PowerPoint가 필요합니다.' }

# 7) 작업 폴더, 하비 대화 설정, "하비" 바로가기 (결정 135·136·137: 대화는 터미널이 아니라 클로드 앱 Code 탭)
#   - C:\HABI\.claude\settings.json 의 "agent": "hanabiz-helper" → 클로드 앱에서 C:\HABI 폴더로 연 대화는 처음부터 하비로 일한다(공식 문서: 프로젝트 기본 에이전트 설정)
#   - 바로가기 = pythonw 상태알림.py --start : 하비 창을 켜고, 마지막 하비 대화(없으면 새 대화)를 클로드 앱에서 연다. 검은 창 없음
New-Item -ItemType Directory -Force $HB['행사별작업'] | Out-Null
$mdFile = Join-Path $work 'CLAUDE.md'
if (-not (Test-Path $mdFile) -or (@($man.habiCfg) + @($legacyMan.habiCfg)) -contains $mdFile) {
    # 규칙은 하비 공통 규칙 한 곳에만 둔다(결정 140). 여기에는 가리키는 말만.
    # 하비 폴더 표(결정 174~178): 지침의 {열쇠}가 가리키는 실제 경로. 업데이트가 폴더 정리 때 다시 쓴다
    $md = @('# 하비 작업 폴더', '', "이 폴더($work)에서 연 클로드 대화는 하비(hanabiz-helper, 하나투어비즈니스 업무 도우미)로 일한다.", "규칙은 하비 공통 규칙($cl\agents\hanabiz-helper.md) 한 곳에만 있다. 이 파일에 규칙을 적지 않는다.", '이 파일은 하비 설치기·업데이트가 만들었다. 지우기.bat이 지운다.', '') + @(Format-HabiTable $HB)
    $h = Get-Item -LiteralPath $mdFile -Force -ErrorAction SilentlyContinue; if ($h) { $h.Attributes = 'Normal' }   # 숨김 파일은 바로 덮어쓸 수 없다
    [IO.File]::WriteAllLines($mdFile, [string[]]$md, (New-Object Text.UTF8Encoding $false)); $habiCfg += $mdFile
}
$lnk = Join-Path $desktop '하비.lnk'; $launcher = $null
foreach ($old in @($man.shortcut, $man.launcher)) { if ($old -and $old -ne $lnk -and (Test-Path $old)) { Remove-Item $old -Force; Log "예전 바로가기 지움: $old" } }   # v10까지의 터미널용 '하비 열기.bat'·'하나비즈 도우미'
$usage = $HB['사용법']   # {열쇠}를 실제 경로로 바꿔 넣는다
$us = Join-Path (Split-Path $here -Parent) '사용법.md'; if (Test-Path -LiteralPath $us) { [IO.File]::WriteAllText($usage, (Expand-HabiText (Get-Content -LiteralPath $us -Raw -Encoding UTF8) $HB), (New-Object Text.UTF8Encoding $false)) }
$pyw = if ($py) { Join-Path (Split-Path $py -Parent) 'pythonw.exe' }
if (-not ($pyw -and (Test-Path $pyw))) { $lnk = $null; $warn += "파이썬이 없어 바탕화면 '하비'를 만들지 않았습니다. 클로드 앱에서 C:\HABI 폴더로 새 대화를 열면 하비로 일합니다." }
# 바탕화면 '하비'·시작 메뉴 '하비' 폴더는 설치 기록을 쓴 뒤 바로가기.ps1이 만든다(결정 161, 업데이트도 같은 파일을 씀)

# 7b) 자동 업데이트(결정 96, 위험분석 3·14): 작업 스케줄러 '하비 업데이트' = 로그인 때 + 매일 12:30, 놓친 실행은 켜지면 바로, 네트워크 있을 때만, 배터리에서도.
#   관리자 권한 없이 내 계정으로만. 로그인 트리거가 막히면 매일만 등록하고 로그인 때는 '시작프로그램' 바로가기로.
#   '하비 지금 업데이트'·'하비 점검'은 바탕화면이 아니라 시작 메뉴 '하비' 폴더와 하비 창 우클릭 메뉴에(결정 161)
$taskName = '하비 업데이트'; $upd = Join-Path $prog 'update.ps1'; $startupLnk = $null
$psArgs = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$upd`""
$taskPlan = "작업 이름 '$taskName' · 실행 powershell.exe $psArgs · 때: 로그인 + 매일 12:30 · 놓치면 켜진 뒤 바로 · 네트워크 있을 때만"
if ($TestMode) { Log "시험 모드: 작업 스케줄러에 등록하지 않음. 등록할 내용: $taskPlan"; $ok += '자동 업데이트: (시험 모드라 작업 스케줄러 등록은 건너뜀)' }
else {
    $act = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument $psArgs -WorkingDirectory $work
    $daily = New-ScheduledTaskTrigger -Daily -At '12:30'; $logon = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
    $set = New-ScheduledTaskSettingsSet -StartWhenAvailable -RunOnlyIfNetworkAvailable -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
    try { Register-ScheduledTask -TaskName $taskName -Action $act -Trigger @($logon, $daily) -Settings $set -Description '하비(하나비즈 도우미) 새 판 받기' -Force -ErrorAction Stop | Out-Null; $ok += '자동 업데이트: 로그인 때 + 매일 12:30' }
    catch {
        try {
            Register-ScheduledTask -TaskName $taskName -Action $act -Trigger $daily -Settings $set -Description '하비(하나비즈 도우미) 새 판 받기' -Force -ErrorAction Stop | Out-Null
            $startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) '하비 업데이트.lnk'
            $ok += '자동 업데이트: 매일 12:30(작업 스케줄러) + 로그인 때(시작프로그램)'
        } catch { $taskName = $null; $warn += "자동 업데이트를 작업 스케줄러에 넣지 못했습니다(관리자 필요 또는 보안 프로그램). 시작 메뉴 '하비' 폴더의 '하비 지금 업데이트'로 받을 수 있습니다." }
    }
}
if ($startupLnk) {
    try {
        $sh = New-Object -ComObject WScript.Shell; $s = $sh.CreateShortcut($startupLnk); $s.TargetPath = 'powershell.exe'; $s.WorkingDirectory = $work; $s.IconLocation = (@(Get-ChildItem (Join-Path $prog '하비창') -Filter '하비_v*.ico' | ForEach-Object FullName) + (Join-Path $prog '하비창\하비.ico'))[0]   # 바로가기.ps1이 다시 맞춤
        $s.Arguments = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$upd`""; $s.Description = '하비 새 판 받기'; $s.WindowStyle = 7; $s.Save()
    } catch { $warn += '시작프로그램 업데이트 바로가기를 만들지 못했습니다.'; $startupLnk = $null }
}

# 8) 설치 기록
$rec = [ordered]@{ version = $version; installed = (Get-Date -Format 'yyyy-MM-dd HH:mm'); agents = @(Get-ChildItem (Join-Path $here 'agents') -Filter *.md | ForEach-Object Name)
    skills = $skillsMine; fonts = $fontsMine; fontReg = $fontReg; fontDir = $fontDir; launcher = $launcher; shortcut = $lnk; habiCfg = $habiCfg; usage = $usage; python = $py; habi = $work; prog = $prog; claude = $cl; hooks = $(if ($hooksDone) { $settings } else { $null }); task = $(if ($TestMode) { $null } else { $taskName }); desktop = $desktop; links = @(@($man.links) + @($startupLnk) | Where-Object { $_ } | Select-Object -Unique); logos = $logoDir; images = $imgDir; 경로 = [pscustomobject](Get-HabiRel).옮길것 }
[IO.File]::WriteAllText($manPath, ($rec | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
# 바로가기(결정 161·162): 바탕화면 '하비' 하나 + 시작 메뉴 '하비' 폴더. 예전 판의 바탕화면 바로가기 2개는 하비 것만 지움. 기록(links 등)도 이 파일이 고친다
try { foreach ($m in @(& (Join-Path $prog '하비창\바로가기.ps1') -HabiRoot $work -ClaudeDir $cl)) { if ($m -like '`[확인`]*') { $warn += $m.Substring(4).Trim() } else { $ok += $m }; Log $m } }
catch { $warn += "바로가기를 만들지 못했습니다: $($_.Exception.Message)" }

# 단계별 결과를 쉬운 말로 남긴다(위험분석 1). 하비 첫 인사가 [확인] 줄을 알려 준다(규칙 R24). 개인정보 없음
$res = @("하비 설치 결과 (판 $version, $(Get-Date -Format 'yyyy-MM-dd HH:mm'))") + @($ok | ForEach-Object { "[완료] $_" }) + @($warn | ForEach-Object { "[확인] $_" })
[IO.File]::WriteAllLines($HB['설치결과'], $res, (New-Object Text.UTF8Encoding $true))
# 맨 위 고정 파일은 숨김만(결정 175): .claude·.codex·CLAUDE.md·AGENTS.md는 클로드·코덱스가 이 자리에서 읽어야 해서 옮기지 않는다
foreach ($n in '.claude', '.codex', 'CLAUDE.md', 'AGENTS.md') { $p = Join-Path $work $n; if (Test-Path -LiteralPath $p) { $i = Get-Item -LiteralPath $p -Force; $i.Attributes = $i.Attributes -bor [IO.FileAttributes]::Hidden } }
Write-Host ''
foreach ($m in $ok) { Say "  [완료] $m" Green }
foreach ($m in $warn) { Say "  [확인] $m" Yellow }
Write-Host ''
if ($warn.Count) { Say "설치가 끝났지만 확인할 것이 $($warn.Count)개 있습니다. 기록: $logFile" Yellow }
else { Say '설치가 끝났습니다.' Green }
Say "쓰는 법: 바탕화면의 '하비'를 두 번 누르면 하비 창과 클로드 앱 하비 대화가 열립니다. '출발전 안내문 만들어 줘'라고 말하세요." Green
if ($warn.Count) { exit 1 }
exit 0
