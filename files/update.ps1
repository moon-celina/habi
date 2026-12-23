# 하비 자동 업데이트 (결정 89·96·105·122, 배포 위험분석 v1)
#  - 작업 스케줄러가 로그인 때 + 매일 한 번, 바탕화면 '하비 지금 업데이트'가 누를 때 부른다. 클로드 밖에서 돈다.
#  - 업데이트주소.txt의 VERSION을 보고 지금 판과 다르면 묶음(zip)을 통째로 받아, 파일 목록·해시(manifest.txt)가 다 맞을 때만
#    새 프로그램 폴더를 옆에 만들고 폴더 이름만 맞바꾼다(받다 끊김·반쪽 판 없음, 위험 12). 직전 판 1개는 프로그램_이전판에 남긴다.
#  - 판 번호는 정수만 비교한다(시계와 무관, 위험 18). 공개 판이 지금 판과 다르면 바꾼다 → 옛 번호로 다시 올리면 모두 되돌아감(위험 15).
#  - 손대지 않는 것(위험 17): 프로그램 폴더 밖 전부(projects\, 로고\, 그림\, 내규칙.md, 내가고친_백업\, 내기본안내문.md, 내양식\, 내기본_백업\, 대화목록.json, 하비창_위치.json, 상태.json, 채널.txt, .claude\, 설치결과.txt,
#    기본템플릿 파일들 — 단, 안 고친 기본템플릿만 새 판으로), 프로그램 안의 하비창\피할창.txt(사용자가 고침). 바꾼 뒤 정말 그대로인지 확인한다.
#  - 파일이 잠겨(하비·PowerPoint가 쓰는 중) 바꾸지 못하면 이번엔 건너뛰고 다음 기회(위험 13). 켜 둔 하비 창은 바꾼 뒤 다시 켠다.
#  - 결과는 C:\HABI\업데이트기록.txt 에 한 줄씩.
# 명령:
#   update.ps1                  새 판 확인·받기 (작업 스케줄러)
#   update.ps1 -Show            위와 같고 결과를 작은 창으로 (바탕화면 '하비 지금 업데이트')
#   update.ps1 -Rollback        직전 판으로 되돌리고, 문제 판은 다시 받지 않음(하비가 '이전 판으로' 부탁을 받으면, 위험 15)
#   update.ps1 -UseNewTemplate  받아 둔 새 기본 템플릿으로 바꾸고 고친 파일은 날짜 붙여 남김 / -KeepTemplate 지금 것 그대로(결정 122)
#   update.ps1 -SyncTemplate    설치기가 부름
param([string]$HabiRoot, [string]$ClaudeDir, [switch]$Show, [switch]$SyncTemplate, [switch]$UseNewTemplate, [switch]$KeepTemplate, [switch]$Rollback)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$work = if ($HabiRoot) { $HabiRoot } elseif ($env:HABI_HOME) { $env:HABI_HOME } else { 'C:\HABI' }
$env:HABI_HOME = $work   # 그림채우기.ps1 등 아래 도구가 같은 C:\HABI를 보게(이 프로세스 안에서만)
$cl   = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $work '.claude' }   # 프로젝트 범위(결정 154). 사용자 ~\.claude는 옛 판 흔적 정리 때만
function Get-LinkedAncestor($p) { $d = [IO.Path]::GetFullPath($p); while ($d) { if ((Test-Path -LiteralPath $d) -and ((Get-Item -LiteralPath $d -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $d }; $d = Split-Path $d -Parent }; $null }
$prog = Join-Path $work '프로그램'; $prev = Join-Path $work '프로그램_이전판'
$rec  = Join-Path $work '업데이트기록.txt'
$skipFile = Join-Path $work '업데이트_건너뛸판.txt'
$tplUser = Join-Path $work '기본템플릿_출발전안내문.pptx'
$tplNew  = Join-Path $work '기본템플릿_출발전안내문_새판.pptx'
$tplHashName = '기본템플릿_받은판.sha256'   # 마지막으로 넣은 판의 해시. 지금 파일과 다르면 팀원이 고친 것
$marker = 'hanabiz-bundle'
$keepInProg = '하비창\피할창.txt', $tplHashName   # 프로그램 안이지만 새 판으로 바꾸지 않고 옮겨 갈 것

function Write-Rec($m) { $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm') $m"; Add-Content $rec $line -Encoding UTF8; Write-Host $line; $script:last = $m }
function Hash($p) { (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash }
function Int-Version($s) { $s = "$s".Trim(); if ($s -notmatch '^\d+$') { throw "판 번호가 정수가 아닙니다: '$s'" }; [int]$s }

# 기본 템플릿 사본(C:\HABI\기본템플릿_출발전안내문.pptx, 결정 128): 안 고쳤으면 새 판으로, 고쳤으면 옆에 '_새판'으로만 받아 둔다(결정 122)
#  사본에는 사내만 그림(C:\HABI\그림\, 결정 151)을 채워 넣는다. 해시 기록 두 줄 = 받은 묶음 템플릿 해시, 우리가 써 넣은 사본 해시
function Fill-Template($src, $dst) { foreach ($m in @(& (Join-Path $prog 'skills\hanabiz-departure-guide\scripts\그림채우기.ps1') -In $src -Out $dst)) { if ($m) { $script:fillNote = " · $m" } } }
function Sync-Template($src) {
    $hf = Join-Path $prog $tplHashName
    if (-not (Test-Path -LiteralPath $src)) { return '' }
    $h = Hash $src; $script:fillNote = ''
    $rec = if (Test-Path $hf) { @(Get-Content $hf) } else { @() }
    if (-not (Test-Path -LiteralPath $tplUser)) { Fill-Template $src $tplUser; Set-Content $hf @($h, (Hash $tplUser)); return $script:fillNote }
    if ($rec.Count -ge 2 -and $rec[0].Trim() -eq $h) { return '' }   # 같은 판
    $mine = if ($rec.Count -ge 2) { $rec[1].Trim() } else { Hash $tplUser }
    if ((Hash $tplUser) -eq $mine) { Fill-Template $src $tplUser; Set-Content $hf @($h, (Hash $tplUser)); return " · 기본 템플릿 새 판으로$script:fillNote" }
    Fill-Template $src $tplNew; Set-Content $hf @($h, $mine)
    return ' · 고친 기본 템플릿은 그대로 두고 새 판을 옆에 받아 둠(다음에 하비가 바꿀지 물음)'
}
function Bundle-Template { Join-Path $prog 'skills\hanabiz-departure-guide\template\안내문_템플릿.pptx' }

# 클로드 쪽 연결 맞추기: 에이전트(하드링크)는 새 파일로 다시 잇고, 새 스킬은 정션, 보안 프로그램 때문에 복사본이면 복사본을 새 판으로. 남의 것(우리 표시 없음)은 안 건드림
function Sync-Links {
    $manPath = Join-Path $cl 'hanabiz_install.json'
    $man = if (Test-Path $manPath) { Get-Content $manPath -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
    $agents = @(); $skills = @()
    foreach ($a in Get-ChildItem (Join-Path $prog 'agents') -Filter *.md) {
        $dst = Join-Path $cl "agents\$($a.Name)"
        if ((Test-Path $dst) -and -not (Select-String -Path $dst -Pattern $marker -SimpleMatch -Quiet)) { continue }
        if (Test-Path $dst) { Remove-Item $dst -Force }
        try { New-Item -ItemType HardLink -Path $dst -Target $a.FullName -ErrorAction Stop | Out-Null } catch { Copy-Item $a.FullName $dst -Force }
        $agents += $a.Name
    }
    foreach ($s in Get-ChildItem (Join-Path $prog 'skills') -Directory) {
        $dst = Join-Path $cl "skills\$($s.Name)"
        if (Test-Path $dst) {
            if (-not (Test-Path (Join-Path $dst ".$marker"))) { continue }
            if (-not ((Get-Item -LiteralPath $dst -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { robocopy $s.FullName $dst /MIR /NFL /NDL /NJH /NJS /NP | Out-Null }   # 복사본
            $skills += $s.Name; continue   # 정션은 같은 경로를 가리키니 그대로 이어짐
        }
        cmd /c "mklink /J `"$dst`" `"$($s.FullName)`"" | Out-Null
        if (-not (Test-Path (Join-Path $dst ".$marker"))) { robocopy $s.FullName $dst /MIR /NFL /NDL /NJH /NJS /NP | Out-Null }
        if (Test-Path (Join-Path $dst ".$marker")) { $skills += $s.Name }
    }
    if ($man) {   # 새 판에서 빠진 스킬의 연결은 링크만 지운다(rmdir, 내용 안 따라감, 위험 24). 지우기.bat이 새로 생긴 것도 지우게 기록을 맞춘다
        foreach ($s in @($man.skills)) {
            $j = Join-Path $cl "skills\$s"
            if ($s -and $s -notin $skills -and (Test-Path (Join-Path $j ".$marker"))) {
                if ((Get-Item -LiteralPath $j -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { cmd /c "rmdir `"$j`"" | Out-Null } else { Remove-Item -LiteralPath $j -Recurse -Force }
            }
        }
        $man.version = (Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim(); $man.skills = $skills; $man.agents = $agents
        [IO.File]::WriteAllText($manPath, ($man | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
    }
}
# 지킬 것 사진: 프로그램 폴더 밖 모든 파일의 경로·크기·시각(+ 프로그램 안 옮겨 갈 파일 해시). 바꾼 뒤 같아야 한다
function Snap-Protected {
    $skip = '^(프로그램|프로그램_이전판|프로그램_새|프로그램_옛|업데이트_임시)(\\|$)|^업데이트기록\.txt$|^기본템플릿_출발전안내문(_새판)?\.pptx$|^업데이트_건너뛸판\.txt$|^\.claude\\(agents|skills)(\\|$)|^\.claude\\hanabiz_install\.(json|log)$'   # .claude 안 하비 연결·설치 기록은 업데이트가 맞추는 것
    $l = foreach ($f in Get-ChildItem -LiteralPath $work -Recurse -Force -File -ErrorAction SilentlyContinue) {
        $r = $f.FullName.Substring($work.TrimEnd('\').Length + 1); if ($r -match $skip) { continue }; "$r|$($f.Length)|$($f.LastWriteTimeUtc.Ticks)"
    }
    # 해시 기록(기본템플릿_받은판.sha256)은 업데이트가 쓰는 것이라 뺀다
    $l = @($l) + @(foreach ($k in $keepInProg | Where-Object { $_ -ne $tplHashName }) { $p = Join-Path $prog $k; if (Test-Path $p) { "프로그램\$k|$(Hash $p)" } })
    ($l | Sort-Object) -join "`n"
}
function Habi-Window { @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -and $_.CommandLine.Contains((Join-Path $prog '하비창\하비창.ps1')) }) }
function Restart-Window($procs) {
    foreach ($p in $procs) { $a = ($p.CommandLine -replace '^\s*("[^"]+"|\S+)\s*', ''); Start-Process powershell.exe -ArgumentList $a -WindowStyle Hidden }
}
# 두 프로그램 폴더 맞바꾸기: a를 b 이름으로, b를 a 이름으로. 실패하면 처음대로
function Swap-Dirs($a, $b) {
    $t = "$a`_맞바꿈"
    Rename-Item $a (Split-Path $t -Leaf)
    try { Rename-Item $b (Split-Path $a -Leaf) } catch { Rename-Item $t (Split-Path $a -Leaf); throw }
    Rename-Item $t (Split-Path $b -Leaf)
}

if ($UseNewTemplate -or $KeepTemplate) {
    if (-not (Test-Path -LiteralPath $tplNew)) { Write-Host '받아 둔 새 기본 템플릿이 없습니다.'; exit 0 }
    if ($KeepTemplate) { Remove-Item -LiteralPath $tplNew -Force; Write-Rec '기본 템플릿: 지금 것 그대로 둠(받아 둔 새 판 지움)'; exit 0 }
    $keep = Join-Path $work ("기본템플릿_출발전안내문_{0}.pptx" -f (Get-Date -Format 'yyMMdd')); $n = 2
    while (Test-Path -LiteralPath $keep) { $keep = Join-Path $work ("기본템플릿_출발전안내문_{0}_{1}.pptx" -f (Get-Date -Format 'yyMMdd'), $n++) }
    Move-Item -LiteralPath $tplUser $keep; Move-Item -LiteralPath $tplNew $tplUser; Set-Content (Join-Path $prog $tplHashName) @((Hash (Bundle-Template)), (Hash $tplUser))
    Write-Rec "기본 템플릿: 새 판으로 바꿈, 고친 파일은 $(Split-Path $keep -Leaf)로 남김"; exit 0
}
if ($SyncTemplate) { $m = Sync-Template (Bundle-Template); if ($m) { Write-Output $m.Trim(' ·') }; exit 0 }   # 설치기가 부른다

# 바로가기(결정 161·162): 판이 바뀌면 바로가기.ps1로 바탕화면 '하비' 하나 + 시작 메뉴 '하비' 폴더로 맞추고 새 아이콘으로 다시 만든다.
#   옛 판의 업데이트 프로그램이 새 판을 받은 경우(판 14 → 15)는 그 판에 이 코드가 없으니, 다음 업데이트 실행(로그인·매일·지금 업데이트) 때 아래 Shortcut-Due로 맞춘다
#   바로가기.ps1은 하비창 폴더 안: 옛 판 업데이트도 폴더는 통째로 옮기지만 맨 위 새 파일은 안 옮김
function Fix-Shortcuts { $bg = Join-Path $prog '하비창\바로가기.ps1'; if (-not (Test-Path $bg)) { return '' }; try { (@(& $bg -HabiRoot $work -ClaudeDir $cl) -join ' · ') } catch { "바로가기 실패: $($_.Exception.Message)" } }
function Shortcut-Due { $mp = Join-Path $cl 'hanabiz_install.json'; if (-not (Test-Path $mp)) { return $false }; $v = (Get-Content $mp -Raw -Encoding UTF8 | ConvertFrom-Json).shortcutVersion; "$v" -ne (Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim() }

# 여러 개가 한꺼번에 돌지 않게(로그인 + 매일 + 바로가기)
$mutex = New-Object Threading.Mutex($false, 'Local\HabiUpdate')
if (-not $mutex.WaitOne(0)) { exit 0 }
$tmp = Join-Path $work '업데이트_임시'; $new = Join-Path $work '프로그램_새'
$script:last = ''; $code = 0; $win = @()
try { & {   # 블록 안의 return = 할 일 없음(최신·주소 없음)으로 끝냄
    if (-not (Test-Path $prog)) { throw '하비가 설치되어 있지 않습니다(프로그램 폴더 없음).' }
    foreach ($d in $work, $prog, (Join-Path $cl 'agents'), (Join-Path $cl 'skills')) { $ln = Get-LinkedAncestor $d; if ($ln) { throw "$d 가 링크 폴더($ln) 안에 있어 업데이트하지 않습니다(다른 곳 파일 보호). 망치에게 알려 주세요." } }
    if (Shortcut-Due) { Write-Rec "바로가기 맞춤(판 $((Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim())): $(Fix-Shortcuts)" }
    foreach ($d in "$prog`_맞바꿈", (Join-Path $work '프로그램_옛')) { if (Test-Path $d) { Remove-Item $d -Recurse -Force -ErrorAction SilentlyContinue } }   # 지난번 남은 것

    if ($Rollback) {
        if (-not (Test-Path (Join-Path $prev 'VERSION.txt'))) { throw '되돌릴 직전 판이 없습니다.' }
        $bad = (Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim(); $to = (Get-Content (Join-Path $prev 'VERSION.txt') -Raw).Trim()
        $script:win = Habi-Window; $script:win | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        foreach ($k in $keepInProg) { $p = Join-Path $prog $k; if (Test-Path $p) { Copy-Item $p (Join-Path $prev $k) -Force } }
        try { Swap-Dirs $prog $prev } catch { throw "직전 판으로 바꾸지 못했습니다(파일을 쓰는 중일 수 있음): $($_.Exception.Message)" }
        Set-Content $skipFile $bad; Sync-Links
        Write-Rec "이전 판으로: 판 $bad → $to 되돌림(판 $bad 은 다시 받지 않음)"; return
    }

    # 주소: 채널(채널.txt = pilot(시범 팀원)이면 pilot_ 주소, 위험 15), 주소마다 두 곳(…2 = 다른 주소로 같은 묶음, 위험 10). 주소는 묶음 안 이 파일이 정하니 새 판이 다음 주소를 알려 줄 수 있다(위험 19)
    $cfg = @{}; Get-Content (Join-Path $prog '업데이트주소.txt') -Encoding UTF8 | Where-Object { $_ -match '^\s*(\w+)\s*=\s*(\S+)' } | ForEach-Object { $cfg[$Matches[1]] = $Matches[2] }
    $chan = if (Test-Path (Join-Path $work '채널.txt')) { (Get-Content (Join-Path $work '채널.txt') -Raw -Encoding UTF8).Trim() } else { 'all' }
    $pre = if ($chan -eq 'pilot' -and $cfg.pilot_version) { 'pilot_' } else { '' }
    $pairs = New-Object Collections.ArrayList   # 쌍이 하나뿐이어도 풀리지 않게 목록으로
    foreach ($sfx in '', '2') { $vu = $cfg["${pre}version$sfx"]; $zu = $cfg["${pre}zip$sfx"]; if ($vu -and $zu) { [void]$pairs.Add(@($vu, $zu)) } }
    if (-not $pairs.Count) { Write-Rec '업데이트 주소가 아직 없어 건너뜀'; return }
    $mine = Int-Version (Get-Content (Join-Path $prog 'VERSION.txt') -Raw)
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    [Net.WebRequest]::DefaultWebProxy.Credentials = [Net.CredentialCache]::DefaultCredentials   # 회사 프록시(시스템 설정)를 내 계정으로 지나간다
    function Fetch($url, $out) { if ($url -match '^https?://') { Invoke-WebRequest $url -OutFile $out -UseBasicParsing -UseDefaultCredentials -TimeoutSec 300 } else { Copy-Item -LiteralPath $url $out } }
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force }
    New-Item -ItemType Directory -Force $tmp | Out-Null

    # 1) 판 번호 → 묶음 받기·풀기·확인. 첫 주소가 안 되면 둘째 주소. 여기서 실패하면 옛 판 그대로
    $errs = @(); $src = $null
    foreach ($pr in $pairs) {
        try {
            Fetch $pr[0] (Join-Path $tmp 'VERSION.txt'); $theirs = Int-Version (Get-Content (Join-Path $tmp 'VERSION.txt') -Raw)
            if ($theirs -eq $mine) { Write-Rec "최신 판($mine$(if ($pre) { ', 시범' }))"; return }
            if ((Test-Path $skipFile) -and (Get-Content $skipFile -Raw).Trim() -eq "$theirs") { Write-Rec "판 $theirs 은 '이전 판으로' 되돌린 판이라 받지 않음(지금 $mine)"; return }
            Fetch $pr[1] (Join-Path $tmp 'bundle.zip')
            $x = Join-Path $tmp 'x'; if (Test-Path $x) { Remove-Item $x -Recurse -Force }
            try { Expand-Archive (Join-Path $tmp 'bundle.zip') $x -Force } catch { throw "묶음을 풀지 못했습니다(받다 끊겼을 수 있음)" }
            Get-ChildItem $x -Recurse -File | Unblock-File -ErrorAction SilentlyContinue   # 인터넷 표시 풀기(위험 2)
            $root = @(Get-ChildItem $x -Recurse -Filter manifest.txt | Where-Object { Test-Path (Join-Path $_.DirectoryName 'VERSION.txt') } | Select-Object -First 1)
            if (-not $root) { throw '묶음 안에 manifest.txt가 없습니다.' }
            $s = $root[0].DirectoryName
            if ((Int-Version (Get-Content (Join-Path $s 'VERSION.txt') -Raw)) -ne $theirs) { throw '묶음 판 번호가 공개 판 번호와 다릅니다(올리는 중일 수 있음).' }
            $bad = @(foreach ($line in Get-Content (Join-Path $s 'manifest.txt') -Encoding UTF8) {   # 한 줄 = 해시 두 칸 띄고 상대 경로
                if ($line -notmatch '^([0-9A-Fa-f]{64})  (.+)$') { continue }
                $p = Join-Path $s $Matches[2]; if (-not (Test-Path -LiteralPath $p) -or (Hash $p) -ne $Matches[1].ToUpper()) { $Matches[2] }
            })
            if ($bad.Count) { throw "받은 파일 $($bad.Count)개가 목록과 다릅니다(예: $($bad[0]))" }
            foreach ($need in 'agents', 'skills', '하비창', '상태알림.py', '업데이트주소.txt', 'update.ps1') { if (-not (Test-Path (Join-Path $s $need))) { throw "묶음에 $need 이(가) 없습니다." } }
            $src = $s; break
        } catch { $errs += $_.Exception.Message }
    }
    if (-not $src) { throw ($errs -join ' / ') }

    # 2) 새 프로그램 폴더를 옆에 다 만든다(설치기가 프로그램에 두는 것과 같게)
    if (Test-Path $new) { Remove-Item $new -Recurse -Force }
    New-Item -ItemType Directory -Force $new | Out-Null
    foreach ($d in 'agents', 'skills', '하비창', 'plugins') {
        if (-not (Test-Path (Join-Path $src $d))) { continue }
        robocopy (Join-Path $src $d) (Join-Path $new $d) /E /XD logs /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "$d 복사 실패(robocopy $LASTEXITCODE)" }
    }
    foreach ($f in '상태알림.py', 'VERSION.txt', 'update.ps1', 'uninstall.ps1', '업데이트주소.txt', '점검모으기.ps1', 'manifest.txt') { if (Test-Path (Join-Path $src $f)) { Copy-Item (Join-Path $src $f) (Join-Path $new $f) } }
    foreach ($sk in Get-ChildItem (Join-Path $new 'skills') -Directory) { Set-Content (Join-Path $sk.FullName ".$marker") "하나비즈 도우미 설치기가 넣은 폴더 (판 $theirs). 지우기.bat이 이 표시가 있는 폴더만 지웁니다." -Encoding UTF8 }
    foreach ($k in $keepInProg) { $p = Join-Path $prog $k; if (Test-Path $p) { Copy-Item $p (Join-Path $new $k) -Force } }

    # 3) 이름만 맞바꾼다: 프로그램 → 프로그램_이전판(직전 판 1개 보관), 프로그램_새 → 프로그램. 잠겨 있으면 이번엔 건너뜀(위험 13)
    # 팀원이 프로그램 파일을 직접 고쳤으면(받은 판 manifest 해시와 다름) 바꾸기 전에 C:\HABI\내가고친_백업\<날짜>\ 로 복사(결정 155). 하비가 다음에 내 규칙으로 옮길지 묻는다(R28)
    $oldMan = Join-Path $prog 'manifest.txt'; $edited = @()
    if (Test-Path $oldMan) {
        foreach ($line in Get-Content $oldMan -Encoding UTF8) {
            if ($line -notmatch '^([0-9A-Fa-f]{64})  (.+)$' -or $Matches[2] -in ($keepInProg + '업데이트주소.txt')) { continue }   # 주소 파일은 규칙이 아니라 뺀다
            $want = $Matches[1].ToUpper(); $r = $Matches[2]; $p = Join-Path $prog $r
            if (-not (Test-Path -LiteralPath $p)) { continue }
            try { $got = Hash $p } catch { throw "하비·PowerPoint가 파일을 쓰는 중이라 이번엔 건너뜀. 다음에 다시 합니다." }
            if ($got -ne $want) { $edited += $r }
        }
    }
    if ($edited.Count) {
        $bk = Join-Path $work ("내가고친_백업\{0}" -f (Get-Date -Format 'yyMMdd_HHmm'))
        foreach ($r in $edited) { $d = Join-Path $bk $r; New-Item -ItemType Directory -Force (Split-Path $d) | Out-Null; Copy-Item -LiteralPath (Join-Path $prog $r) $d -Force }
        [IO.File]::WriteAllLines((Join-Path $bk '_옮길까요.txt'), @("판 $mine 에서 팀원이 고친 파일 $($edited.Count)개를 새 판 $theirs 로 바꾸기 전에 여기 남김. 하비가 내 규칙으로 옮길지 묻는다(R28).") + $edited, (New-Object Text.UTF8Encoding $false))
        $script:editNote = " · 고친 파일 $($edited.Count)개는 $(Split-Path $bk -Leaf) 백업에 남김"
    } else { $script:editNote = '' }
    $before = Snap-Protected
    $script:win = Habi-Window; $script:win | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }; if ($script:win) { Start-Sleep 1 }
    if (Test-Path $prev) { Remove-Item $prev -Recurse -Force -ErrorAction SilentlyContinue }
    if (Test-Path $prev) { throw '지난 직전 판 폴더를 지우지 못했습니다(쓰는 중). 다음에 다시 합니다.' }
    try { Rename-Item $prog (Split-Path $prev -Leaf) } catch { throw "하비·PowerPoint가 파일을 쓰는 중이라 이번엔 건너뜀. 다음에 다시 합니다." }
    try { Rename-Item $new (Split-Path $prog -Leaf) } catch { Rename-Item $prev (Split-Path $prog -Leaf); throw "새 판으로 바꾸지 못했습니다: $($_.Exception.Message)" }
    try { Sync-Links; $t = Sync-Template (Bundle-Template) }
    catch {   # 클로드 쪽 연결을 맞추다 실패하면 옛 판으로 되돌리고, 실패한 새 판은 지운다(반쪽 상태 없음)
        $why = $_.Exception.Message
        Swap-Dirs $prog $prev; Remove-Item $prev -Recurse -Force -ErrorAction SilentlyContinue
        try { Sync-Links } catch { }
        throw "새 판을 클로드에 잇지 못해 되돌렸습니다: $why"
    }
    if (Test-Path $skipFile) { Remove-Item $skipFile -Force }
    $sc = Fix-Shortcuts; if ($sc) { $t += " · $sc" }
    $after = Snap-Protected
    $legacy = Join-Path $env:USERPROFILE '.claude'   # 옛 판이 사용자 클로드 설정에 남긴 하비 흔적 정리(결정 154)
    if ((Test-Path (Join-Path $legacy 'hanabiz_install.json')) -and ([IO.Path]::GetFullPath($legacy) -ne [IO.Path]::GetFullPath($cl))) { $lo = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $prog 'uninstall.ps1') -LegacyOnly -ClaudeDir $legacy 2>&1 | Out-String; $t += ' · 옛 판 흔적 정리'; if ($lo -match '\[확인\]') { $t += '(링크 폴더 안 것은 남김, 하비 점검 참고)' } }
    if ($after -ne $before) { $d = @(Compare-Object ($before -split "`n") ($after -split "`n") | ForEach-Object { $_.InputObject.Split('|')[0] } | Select-Object -Unique -First 3); Write-Rec "경고: 업데이트 중 프로그램 밖 파일이 바뀌었습니다($($d -join ', ')). 망치에게 알려 주세요." }   # 일어나면 안 됨(시험으로 막음)
    Write-Rec "판 $mine → $theirs 바꿈$(if ($pre) { '(시범)' })$t$script:editNote"
} } catch {
    $code = 1; Write-Rec "실패: $($_.Exception.Message) (옛 판 그대로)"
    if (Test-Path $new) { Remove-Item $new -Recurse -Force -ErrorAction SilentlyContinue }
} finally {
    if (Test-Path $tmp) { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue }
    if ($script:win) { Restart-Window $script:win }   # 껐던 하비 창 다시 켜기(새 판이든 옛 판이든)
    $mutex.ReleaseMutex()
}
if ($Show) {   # 바탕화면 '하비 지금 업데이트': 결과를 작은 창으로 10초
    $msg = if ($script:last -like '판 *') { "하비를 새 판으로 바꿨습니다.`n$script:last" } else { $script:last }
    [void](New-Object -ComObject WScript.Shell).Popup($msg, 10, '하비 업데이트', $(if ($code) { 48 } else { 64 }))
}
exit $code
