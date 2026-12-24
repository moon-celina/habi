# 하비 자동 업데이트 (결정 89·96·105·122, 배포 위험분석 v1)
#  - 작업 스케줄러가 로그인 때 + 매일 한 번, 바탕화면 '하비 지금 업데이트'가 누를 때 부른다. 클로드 밖에서 돈다.
#  - 업데이트주소.txt의 VERSION을 보고 지금 판과 다르면 묶음(zip)을 통째로 받아, 파일 목록·해시(manifest.txt)가 다 맞을 때만
#    새 프로그램 폴더를 옆에 만들고 폴더 이름만 맞바꾼다(받다 끊김·반쪽 판 없음, 위험 12). 직전 판 1개는 프로그램_이전판에 남긴다.
#  - 판 번호는 정수만 비교한다(시계와 무관, 위험 18). 공개 판이 지금 판과 다르면 바꾼다 → 옛 번호로 다시 올리면 모두 되돌아감(위험 15).
#  - 손대지 않는 것(위험 17): 프로그램 폴더 밖 전부({행사별작업}, {내설정} 전부, 로고·사내 그림, 대화목록·창 위치·상태·채널, .claude\, 설치결과,
#    기본 템플릿·추가 페이지 사본 — 단, 안 고친 사본만 새 판으로(결정 122)), 프로그램 안의 하비창\피할창.txt(사용자가 고침). 바꾼 뒤 정말 그대로인지 확인한다.
#  - 폴더 자리(결정 174~178): 이름은 경로표.json 한 곳에. 지난번 표(설치 기록의 '경로', 판 17 이하는 경로표의 '판17까지_자리')와 다르면 먼저 옮긴다(Move-Layout).
#    사용자 파일은 복사 → 해시 대조 → 옛 것 정리. 열린 파일은 남기고 다음 실행 때 다시. 옛 자리 안내 파일은 남기지 않는다.
#  - 행사 결과 폴더 안(결정 183·184): 판 19까지 한 폴더에 모아 둔 것을 경로표 '기능결과틀'대로 나눈다(Tidy-Results). 하비가 만든 이름만, 같은 방식(복사 → 해시 → 정리)
#  - 파일이 잠겨(하비·PowerPoint가 쓰는 중) 바꾸지 못하면 이번엔 건너뛰고 다음 기회(위험 13). 켜 둔 하비 창은 바꾼 뒤 다시 켠다.
#  - 결과는 {업데이트기록} 에 한 줄씩.
# 명령:
#   update.ps1                  새 판 확인·받기 (작업 스케줄러)
#   update.ps1 -Show            위와 같고 결과를 작은 창으로 (바탕화면 '하비 지금 업데이트')
#   update.ps1 -Rollback        직전 판으로 되돌리고, 문제 판은 다시 받지 않음(하비가 '이전 판으로' 부탁을 받으면, 위험 15)
#   update.ps1 -UseNewTemplate  받아 둔 새 기본 템플릿으로 바꾸고 고친 파일은 날짜 붙여 남김 / -KeepTemplate 지금 것 그대로(결정 122)
#   update.ps1 -SyncTemplate    설치기가 부름
#   update.ps1 -Migrate [-MoveOnly]  폴더 자리만 맞춤. 옛 판 업데이트가 새 판을 옛 자리에 받은 뒤 바로가기.ps1이 따로 띄운다(그 업데이트가 끝나길 기다림). -MoveOnly = 설치기가 부름(옮기기만)
param([string]$HabiRoot, [string]$ClaudeDir, [switch]$Show, [switch]$SyncTemplate, [switch]$UseNewTemplate, [switch]$KeepTemplate, [switch]$Rollback, [switch]$Migrate, [switch]$MoveOnly)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
foreach ($f in '경로표.json', '하비경로.ps1') { $a = Join-Path $PSScriptRoot $f; $b = Join-Path $PSScriptRoot "하비창\$f"; if (-not (Test-Path -LiteralPath $a) -and (Test-Path -LiteralPath $b)) { Copy-Item -LiteralPath $b $a } }   # 판 17 이하 업데이트는 맨 위 새 파일을 안 옮겨 하비창\ 안 사본으로 채움
. (Join-Path $PSScriptRoot '하비경로.ps1'); $HB = Get-HabiPaths $HabiRoot   # 폴더 이름은 경로표.json 한 곳에(결정 176~178). 표는 불러올 때 읽어 둔다(이 파일이 옮겨져도 됨)
$work = $HB['뿌리']
$env:HABI_HOME = $work   # 그림채우기.ps1 등 아래 도구가 같은 C:\HABI를 보게(이 프로세스 안에서만)
$cl   = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $work '.claude' }   # 프로젝트 범위(결정 154). 사용자 ~\.claude는 옛 판 흔적 정리 때만
function Get-LinkedAncestor($p) { $d = [IO.Path]::GetFullPath($p); while ($d) { if ((Test-Path -LiteralPath $d) -and ((Get-Item -LiteralPath $d -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { return $d }; $d = Split-Path $d -Parent }; $null }
$prog = $HB['프로그램']; $prev = $HB['이전판']
$rec  = $HB['업데이트기록']
$skipFile = $HB['건너뛸판']
$tplUser = $HB['안내문.기본템플릿']; $tplNew = $HB['안내문.기본템플릿_새판']
$tplHashName = '기본템플릿_받은판.sha256'   # 마지막으로 넣은 판의 해시. 지금 파일과 다르면 팀원이 고친 것
# 회사 양식 사본(결정 122·178): [사본, 고쳤을 때 받아 둘 새 판, 해시 기록 이름(프로그램 안), 묶음 안 원본]
$tplSets = @(@($tplUser, $tplNew, $tplHashName, 'template\안내문_템플릿.pptx'), @($HB['안내문.추가페이지'], $HB['안내문.추가페이지_새판'], '추가페이지_받은판.sha256', 'template\추가 페이지\추가 페이지.pptx'))
$marker = 'hanabiz-bundle'
$keepInProg = @('하비창\피할창.txt') + @($tplSets | ForEach-Object { $_[2] })   # 프로그램 안이지만 새 판으로 바꾸지 않고 옮겨 갈 것

function Write-Rec($m) { $line = "$(Get-Date -Format 'yyyy-MM-dd HH:mm') $m"; New-Item -ItemType Directory -Force (Split-Path $rec) | Out-Null; Add-Content $rec $line -Encoding UTF8; Write-Host $line; $script:last = $m }
function Hash($p) { (Get-FileHash -LiteralPath $p -Algorithm SHA256).Hash }
function Int-Version($s) { $s = "$s".Trim(); if ($s -notmatch '^\d+$') { throw "판 번호가 정수가 아닙니다: '$s'" }; [int]$s }

# 회사 양식 사본({안내문.기본템플릿}·{안내문.추가페이지}, 결정 128·178): 안 고쳤으면 새 판으로, 고쳤으면 옆에 '_새판'으로만 받아 둔다(결정 122)
#  사본에는 사내만 그림({안내문.그림}, 결정 151)을 채워 넣는다. 해시 기록 두 줄 = 받은 묶음 템플릿 해시, 우리가 써 넣은 사본 해시
function Fill-Template($src, $dst) { New-Item -ItemType Directory -Force (Split-Path $dst) | Out-Null; foreach ($m in @(& (Join-Path $prog 'skills\hanabiz-departure-guide\scripts\그림채우기.ps1') -In $src -Out $dst)) { if ($m) { $script:fillNote = " · $m" } } }
function Sync-One($src, $user, $newCopy, $hashName) {
    $hf = Join-Path $prog $hashName; $what = [IO.Path]::GetFileNameWithoutExtension($user)
    if (-not (Test-Path -LiteralPath $src)) { return '' }
    $h = Hash $src; $script:fillNote = ''
    $rec = if (Test-Path -LiteralPath $hf) { @(Get-Content -LiteralPath $hf) } else { @() }
    if (-not (Test-Path -LiteralPath $user)) { Fill-Template $src $user; Set-Content -LiteralPath $hf @($h, (Hash $user)); return $script:fillNote }
    if ($rec.Count -ge 2 -and $rec[0].Trim() -eq $h) { return '' }   # 같은 판
    $mine = if ($rec.Count -ge 2) { $rec[1].Trim() } else { Hash $user }
    if ((Hash $user) -eq $mine) { Fill-Template $src $user; Set-Content -LiteralPath $hf @($h, (Hash $user)); return " · $what 새 판으로$script:fillNote" }
    Fill-Template $src $newCopy; Set-Content -LiteralPath $hf @($h, $mine)
    return " · 고친 $what 은 그대로 두고 새 판을 옆에 받아 둠(다음에 하비가 바꿀지 물음)"
}
function Sync-Template { -join @(foreach ($t in $tplSets) { Sync-One (Join-Path $prog "skills\hanabiz-departure-guide\$($t[3])") $t[0] $t[1] $t[2] }) }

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
        $it = Get-Item -LiteralPath $dst -Force -ErrorAction SilentlyContinue   # 프로그램 폴더가 옮겨져(결정 174) 가리킬 곳이 없어진 우리 연결은 지우고 다시 잇는다
        if ($it -and $it.LinkType -and -not (Test-Path -LiteralPath "$(@($it.Target)[0])") -and (Split-Path "$(@($it.Target)[0])" -Leaf) -eq $s.Name) { cmd /c "rmdir `"$dst`"" | Out-Null }
        if (Test-Path $dst) {
            if (-not (Test-Path (Join-Path $dst ".$marker"))) { continue }
            if (-not ((Get-Item -LiteralPath $dst -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { robocopy $s.FullName $dst /MIR /NFL /NDL /NJH /NJS /NP | Out-Null; foreach ($f in '경로표.json', '하비경로.ps1') { Copy-Item (Join-Path $prog $f) (Join-Path $cl $f) -Force } }   # 복사본(경로표는 스킬 두 칸 위에서 찾음)
            $skills += $s.Name; continue   # 정션은 같은 경로를 가리키니 그대로 이어짐
        }
        cmd /c "mklink /J `"$dst`" `"$($s.FullName)`"" | Out-Null
        if (-not (Test-Path (Join-Path $dst ".$marker"))) { robocopy $s.FullName $dst /MIR /NFL /NDL /NJH /NJS /NP | Out-Null; foreach ($f in '경로표.json', '하비경로.ps1') { Copy-Item (Join-Path $prog $f) (Join-Path $cl $f) -Force } }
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
    function Rel($p) { [regex]::Escape($p.Substring($work.TrimEnd('\').Length + 1)) }
    $dirs = @($prog, $prev, $HB['새판폴더'], "$prog`_옛", "$prog`_맞바꿈", $HB['업데이트임시'] | ForEach-Object { Rel $_ })
    $files = @($rec, $skipFile, $HB['사용법'], (Join-Path $work 'CLAUDE.md')) + @($tplSets | ForEach-Object { $_[0]; $_[1] }) | ForEach-Object { Rel $_ }   # 업데이트가 쓰는 것: 기록, 회사 양식 사본(결정 122), 사용법·CLAUDE.md(폴더 표)
    $skip = "^($($dirs -join '|'))(\\|$)|^($($files -join '|'))$|^\.claude\\(agents|skills)(\\|$)|^\.claude\\hanabiz_install\.(json|log)$"   # .claude 안 하비 연결·설치 기록은 업데이트가 맞추는 것
    $l = foreach ($f in Get-ChildItem -LiteralPath $work -Recurse -Force -File -ErrorAction SilentlyContinue) {
        $r = $f.FullName.Substring($work.TrimEnd('\').Length + 1); if ($r -match $skip) { continue }; "$r|$($f.Length)|$($f.LastWriteTimeUtc.Ticks)"
    }
    # 해시 기록(…_받은판.sha256)은 업데이트가 쓰는 것이라 뺀다
    $l = @($l) + @(foreach ($k in $keepInProg | Where-Object { $_ -notin @($tplSets | ForEach-Object { $_[2] }) }) { $p = Join-Path $prog $k; if (Test-Path $p) { "프로그램\$k|$(Hash $p)" } })
    ($l | Sort-Object) -join "`n"
}
# 하비 창: 이 하비 폴더 안 어느 자리의 하비창.ps1이든(옛 자리에서 켠 창 포함, 결정 174)
function Habi-Window { @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" -ErrorAction SilentlyContinue | Where-Object { $_.CommandLine -and $_.CommandLine.Contains('하비창\하비창.ps1') -and $_.CommandLine.Contains($work.TrimEnd('\') + '\') }) }
function Restart-Window($procs) {   # 옛 자리에서 켠 창은 지금 프로그램 폴더의 창으로 다시 켠다
    foreach ($p in $procs) { $a = ($p.CommandLine -replace '^\s*("[^"]+"|\S+)\s*', ''); if ($script:movedFrom) { $a = $a.Replace($script:movedFrom, $prog) }; Start-Process powershell.exe -ArgumentList $a -WindowStyle Hidden }
}
# ---- 폴더 자리 맞추기(결정 174~178) ----
# 지난번 표 = 설치 기록의 '경로'(판 18부터 씀). 없으면(판 17 이하) 경로표의 '판17까지_자리'. 지금 표와 다른 열쇠만 옮긴다
function Get-Man { $mp = Join-Path $cl 'hanabiz_install.json'; if (Test-Path -LiteralPath $mp) { Get-Content -LiteralPath $mp -Raw -Encoding UTF8 | ConvertFrom-Json } }
function Set-ManKey($man, $k, $v) { if ($man.PSObject.Properties[$k]) { $man.$k = $v } else { $man | Add-Member -NotePropertyName $k -NotePropertyValue $v } }
function Get-OldRel($man) {
    $src = if ($man -and $man.PSObject.Properties['경로'] -and $man.경로) { $man.경로 } else { (Get-HabiTable).판17까지_자리 }
    $h = @{}; foreach ($p in $src.PSObject.Properties) { if ($p.Name -notlike '_*') { $h[$p.Name] = $p.Value } }; $h
}
# 파일 하나: 복사 → 해시 대조 → 옛 것 지움. 새 자리에 다른 내용이 이미 있으면 기록·로그는 이어 붙이고, 대화목록은 합치고, 그 밖은 _옮김2로 같이 둔다(잃지 않음)
#  지우지 못하면(열려 있음) 옛 것을 남기고 다음 실행 때 다시(새 자리에 같은 해시가 있으면 지우기만 함)
function Move-OneFile($s, $d, $key) {
    try {
        if (Test-Path -LiteralPath $d) {
            if ((Hash $s) -ne (Hash $d)) {
                if ($key -eq '업데이트기록' -or $d -like '*.log') { [IO.File]::WriteAllLines($d, [string[]](@(Get-Content -LiteralPath $s -Encoding UTF8) + @(Get-Content -LiteralPath $d -Encoding UTF8)), (New-Object Text.UTF8Encoding $false)) }
                elseif ($key -eq '대화목록') { $a = Get-Content -LiteralPath $d -Raw -Encoding UTF8 | ConvertFrom-Json; $b = Get-Content -LiteralPath $s -Raw -Encoding UTF8 | ConvertFrom-Json; $ids = @($a.sessions | ForEach-Object { $_.id }); $a.sessions = @($a.sessions) + @($b.sessions | Where-Object { $_.id -notin $ids }); [IO.File]::WriteAllText($d, ($a | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding $false)) }
                else {
                    $stem = Join-Path (Split-Path $d) ([IO.Path]::GetFileNameWithoutExtension($d)); $ext = [IO.Path]::GetExtension($d); $n = 2
                    do { $d = "{0}_옮김{1}{2}" -f $stem, $n++, $ext } while (Test-Path -LiteralPath $d)
                    Copy-Item -LiteralPath $s $d; if ((Hash $s) -ne (Hash $d)) { Remove-Item -LiteralPath $d -Force; throw '복사본 해시가 다름' }
                }
            }
        } else {
            New-Item -ItemType Directory -Force (Split-Path $d) | Out-Null
            Copy-Item -LiteralPath $s $d
            if ((Hash $s) -ne (Hash $d)) { Remove-Item -LiteralPath $d -Force; throw '복사본 해시가 다름' }
        }
        Remove-Item -LiteralPath $s -Force   # 읽기 전용(원본\)도
        $script:mvDone++
    } catch { $script:mvLeft += $s.Substring($work.TrimEnd('\').Length + 1); $script:mvWhy = $_.Exception.Message }
}
# 폴더 통째: 파일마다 Move-OneFile, 빈 폴더도 같은 모양으로 만들고, 다 옮긴 옛 폴더는 비었을 때만 지운다. $mapRel = 안쪽 이름 바꾸기(행사 폴더 안 기능 폴더)
function Move-Tree($s, $d, $key, $mapRel) {
    if (Test-Path -LiteralPath $s -PathType Leaf) { Move-OneFile $s $d $key; return }
    $base = $s.TrimEnd('\').Length + 1
    foreach ($x in @(Get-ChildItem -LiteralPath $s -Recurse -Force)) {
        $r = $x.FullName.Substring($base); if ($mapRel) { $r = & $mapRel $r }
        if ($x.PSIsContainer) { New-Item -ItemType Directory -Force (Join-Path $d $r) | Out-Null } else { Move-OneFile $x.FullName (Join-Path $d $r) $key }
    }
    New-Item -ItemType Directory -Force $d | Out-Null
    foreach ($x in @(@(Get-ChildItem -LiteralPath $s -Recurse -Directory -Force | Sort-Object { $_.FullName.Length } -Descending) + @(Get-Item -LiteralPath $s -Force))) {
        if (-not @(Get-ChildItem -LiteralPath $x.FullName -Force).Count) { Remove-Item -LiteralPath $x.FullName -Force -ErrorAction SilentlyContinue }
    }
}
# 맨 위 고정 파일은 숨김만(결정 175): 클로드·코덱스가 이 자리에서 읽어야 해서 옮기지 않는다
function Hide-Fixed { foreach ($n in '.claude', '.codex', 'CLAUDE.md', 'AGENTS.md') { $p = Join-Path $work $n; if (Test-Path -LiteralPath $p) { $i = Get-Item -LiteralPath $p -Force; $i.Attributes = $i.Attributes -bor [IO.FileAttributes]::Hidden } } }
# C:\HABI\CLAUDE.md: 가리키는 말 + 하비 폴더 표(지침의 {열쇠} → 실제 경로). 우리가 만든 파일일 때만 다시 쓴다
function Write-ClaudeMd($man) {
    $md = Join-Path $work 'CLAUDE.md'
    if ((Test-Path -LiteralPath $md) -and -not (@($man.habiCfg) -contains $md)) { return }
    $txt = @('# 하비 작업 폴더', '', "이 폴더($work)에서 연 클로드 대화는 하비(hanabiz-helper, 하나투어비즈니스 업무 도우미)로 일한다.", "규칙은 하비 공통 규칙($cl\agents\hanabiz-helper.md) 한 곳에만 있다. 이 파일에 규칙을 적지 않는다.", '이 파일은 하비 설치기·업데이트가 만들었다. 지우기.bat이 지운다.', '') + @(Format-HabiTable $HB)
    $h = (Get-Item -LiteralPath $md -Force -ErrorAction SilentlyContinue); if ($h) { $h.Attributes = 'Normal' }   # 숨김 파일은 바로 덮어쓸 수 없다
    [IO.File]::WriteAllLines($md, [string[]]$txt, (New-Object Text.UTF8Encoding $false))
    Hide-Fixed
}
# 행사 결과 폴더 정리(결정 183·184): 맨 위엔 가장 높은 _v<n>.pptx 하나, 옛 판은 {결과.이전판}, PNG_…_v<n> → {결과.미리보기}\v<n>, 내용*.json → {결과.내용},
#  기록·사진·조사메모.md → {결과.작업} 아래 같은 이름, 원본\ 파일 이름으로 시작하는 .md·.txt(글로 바꾼 것) → {결과.읽은자료}.
#  그 밖(사용자 파일)은 맨 위에 그대로 두고, 옮긴 실행에서 한 번 알린다. 매 실행 다시 보므로 열려 있던 파일은 다음에 옮긴다
function Tidy-Results {
    $t = Get-HabiTable; $script:tidyDone = 0; $script:tidyEx = ''
    if (-not (Test-Path -LiteralPath $HB['행사별작업'])) { return }
    foreach ($e in @(Get-ChildItem -LiteralPath $HB['행사별작업'] -Directory -Force)) {
        $orig = Join-Path $e.FullName $HB['이름.원본']
        $src = @(if (Test-Path -LiteralPath $orig) { Get-ChildItem -LiteralPath $orig -File -Force | ForEach-Object { $_.BaseName } | Where-Object { $_ } })
        foreach ($fid in @($t.기능.PSObject.Properties.Name)) {
            $F = Join-Path $e.FullName $HB["이름.$fid"]; if (-not (Test-Path -LiteralPath $F -PathType Container)) { continue }
            $R = Get-HabiResultDirs $F; $before = $script:mvDone; $odd = @()
            $items = @(Get-ChildItem -LiteralPath $F -Force | Where-Object { $_.FullName -ne $R['이전판'] -and $_.FullName -ne $R['작업'] })
            $top = @($items | Where-Object { -not $_.PSIsContainer -and $_.Name -notlike '~$*' -and (Get-HabiPptVersion $_.Name) -ge 0 } | Sort-Object { Get-HabiPptVersion $_.Name }, LastWriteTime) | Select-Object -Last 1
            foreach ($x in $items) {
                $n = $x.Name; $to = $null
                if ($x.PSIsContainer) {
                    if ($n -match '^PNG_.*_v(\d+)$') { $to = Join-Path $R['미리보기'] "v$($Matches[1])" }
                    elseif ($n -like 'PNG_*') { $to = Join-Path $R['미리보기'] $n.Substring(4) }
                    elseif ($n -eq '기록') { $to = $R['기록'] } elseif ($n -eq '사진') { $to = $R['사진'] }
                }
                elseif ($n -like '~$*') { continue }   # PowerPoint가 연 동안 만드는 잠금 파일
                elseif ((Get-HabiPptVersion $n) -ge 0) { if ($n -eq $top.Name) { continue }; $to = Join-Path $R['이전판'] $n }
                elseif ($n -match '^내용.*\.json$') { $to = Join-Path $R['내용'] $n }
                elseif ($n -eq (Split-Path $R['조사메모'] -Leaf)) { $to = $R['조사메모'] }
                elseif ($x.Extension -in '.md', '.txt' -and @($src | Where-Object { $n.StartsWith($_) }).Count) { $to = Join-Path $R['읽은자료'] $n }
                if ($to) { $m0 = $script:mvDone; Move-Tree $x.FullName $to '행사'; if ($script:mvDone -gt $m0 -and -not $script:tidyEx) { $script:tidyEx = "$($e.Name)\$($HB["이름.$fid"])\$n" } } else { $odd += "$($e.Name)\$($HB["이름.$fid"])\$n" }
            }
            if ($script:mvDone -gt $before) { $script:tidyDone += $script:mvDone - $before; $odd }
        }
    }
}
function Move-Layout {
    $man = Get-Man; $old = Get-OldRel $man; $newRel = (Get-HabiRel).옮길것
    $script:mvDone = 0; $script:mvLeft = @(); $script:mvWhy = ''
    $abs = { param($r) Join-Path $work $r }
    # 1) 프로그램 폴더(우리 것): 폴더째 이름만 옮김. 하비 창은 끄고 옮긴 뒤 새 자리 창으로 다시 켠다. 못 옮기면 아무것도 안 하고 다음에
    $progMoves = @(foreach ($k in '프로그램', '이전판') { if ($old.ContainsKey($k) -and $old[$k] -ne $newRel[$k]) { $o = & $abs $old[$k]; $n = & $abs $newRel[$k]; if ((Test-Path -LiteralPath $o) -and -not (Test-Path -LiteralPath $n)) { , @($o, $n) } } })
    $win = @()
    if ($progMoves.Count) {
        $win = Habi-Window; $win | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }; if ($win) { Start-Sleep 1 }
        foreach ($m in $progMoves) {
            New-Item -ItemType Directory -Force (Split-Path $m[1]) | Out-Null
            try { Move-Item -LiteralPath $m[0] $m[1] -ErrorAction Stop } catch { if ($win) { Restart-Window $win }; throw "프로그램 폴더를 새 자리로 옮기지 못했습니다(쓰는 중). 다음에 다시 합니다: $($_.Exception.Message)" }
            if ($m[1] -eq $prog) { $script:movedFrom = $m[0] }
        }
    }
    # 2) 사용자·상태 파일: 복사 → 해시 대조 → 옛 것 정리. 행사 폴더 안 기능 폴더 이름(판 17 '수정본' → '출발전안내문')도 같이
    $inner = @{}; foreach ($k in $newRel.Keys) { if ($k -like '이름.*' -and $old.ContainsKey($k) -and $old[$k] -ne $newRel[$k]) { $inner[$old[$k]] = $newRel[$k] } }
    $mapEvent = { param($r) $parts = @($r -split '\\', 3); if ($parts.Count -ge 2 -and $inner.ContainsKey($parts[1])) { $parts[1] = $inner[$parts[1]] }; $parts -join '\' }
    $oldAbs = @($old.Values | ForEach-Object { & $abs $_ })
    foreach ($k in @($newRel.Keys)) {
        if ($k -like '이름.*' -or $k -like '결과.*' -or $k -in '프로그램', '이전판' -or -not $old.ContainsKey($k) -or $old[$k] -eq $newRel[$k]) { continue }
        $o = & $abs $old[$k]; $n = & $abs $newRel[$k]
        if (Test-Path -LiteralPath $o) { Move-Tree $o $n $k $(if ($k -eq '행사별작업') { $mapEvent }) }
        $ext = [IO.Path]::GetExtension($o)   # 날짜 붙은 형제(기본템플릿_출발전안내문_241223.pptx 등)도 같은 폴더로
        if ($ext -and (Test-Path -LiteralPath (Split-Path $o))) { foreach ($f in @(Get-ChildItem -LiteralPath (Split-Path $o) -File -Force -Filter "$([IO.Path]::GetFileNameWithoutExtension($o))_*$ext")) { if ($f.FullName -notin $oldAbs) { Move-OneFile $f.FullName (Join-Path (Split-Path $n) $f.Name) $k } } }
    }
    if ($inner.Count -and (Test-Path -LiteralPath $HB['행사별작업'])) {   # 행사 폴더 자리는 그대로이고 안쪽 이름만 바뀐 경우
        foreach ($e in @(Get-ChildItem -LiteralPath $HB['행사별작업'] -Directory -Force)) { foreach ($o in @($inner.Keys)) { $s = Join-Path $e.FullName $o; if (Test-Path -LiteralPath $s) { Move-Tree $s (Join-Path $e.FullName $inner[$o]) '행사' } } }
    }
    $odd = @(Tidy-Results)   # 결과 폴더 안 정리(결정 183·184)
    $same = $man -and $man.PSObject.Properties['경로'] -and (($man.경로 | ConvertTo-Json -Compress) -eq ([pscustomobject]$newRel | ConvertTo-Json -Compress))
    if (-not $progMoves.Count -and -not $script:mvDone -and -not $script:mvLeft.Count -and $same) { return '' }   # 할 일 없음
    # 3) 새 자리로 다시 잇기: 클로드 연결·상태 훅·예약 작업·바로가기(설치기가 부를 때는 설치기가 함)
    $did = @()
    if ($man -and -not $MoveOnly) {
        if ($script:movedFrom) {
            try { Sync-Links; $did += '클로드 연결' } catch { $did += "[확인] 클로드 연결 실패: $($_.Exception.Message)" }
            if ($man.hooks -and $man.python -and (Test-Path -LiteralPath $man.python) -and (Test-Path -LiteralPath (Join-Path $prog '하비창\훅설정.py'))) {
                $o = & $man.python (Join-Path $prog '하비창\훅설정.py') install --settings $man.hooks --python $man.python --script (Join-Path $prog '상태알림.py') 2>&1
                $did += $(if ($LASTEXITCODE -eq 0) { '상태 훅' } else { "[확인] 상태 훅 못 고침: $o" })
            }
            if ($man.task -and ($t = Get-ScheduledTask -TaskName $man.task -ErrorAction SilentlyContinue)) {   # 예약 작업이 새 자리의 update.ps1을 부르게
                $act = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$(Join-Path $prog 'update.ps1')`"" -WorkingDirectory $work
                try { Set-ScheduledTask -TaskName $man.task -Action $act -ErrorAction Stop | Out-Null; $did += '예약 작업' }
                catch { try { Register-ScheduledTask -TaskName $man.task -Action $act -Trigger $t.Triggers -Settings $t.Settings -Description $t.Description -Force -ErrorAction Stop | Out-Null; $did += '예약 작업(다시 등록)' } catch { $did += "[확인] 예약 작업을 새 자리로 못 바꿈. 시작 메뉴 '하비 지금 업데이트'를 눌러 주세요: $($_.Exception.Message)" } }
            }
            # 옛 판 업데이트가 이 판을 받으며 만든 회사 양식 사본은 사내 그림이 아직 옛 자리라 '그림 자리'로 남았을 수 있다: 안 고친 사본만 다시 채운다(결정 151)
            foreach ($t in $tplSets) { $hf = Join-Path $prog $t[2]; if ((Test-Path -LiteralPath $t[0]) -and (Test-Path -LiteralPath $hf)) { $r = @(Get-Content -LiteralPath $hf); if ($r.Count -ge 2 -and (Hash $t[0]) -eq $r[1].Trim()) { Fill-Template $t[0] $t[0]; Set-Content -LiteralPath $hf @($r[0], (Hash $t[0])) } } }
            foreach ($t in $tplSets) { if (Test-Path -LiteralPath $t[1]) { Fill-Template $t[1] $t[1] } }   # 옛 판 업데이트가 받아 둔 _새판도 같은 까닭으로 다시 채움(그림 자리만 바꿈)
            $st = Sync-Template; if ($st) { $did += $st.Trim(' ·') }   # 판 17까지 없던 사본(추가 페이지, 결정 178)은 여기서 만든다
            $sh = New-Object -ComObject WScript.Shell   # 시작프로그램 '하비 업데이트' 등 옛 자리를 부르는 바로가기
            foreach ($l in @($man.links)) { if ($l -and (Test-Path -LiteralPath $l)) { $s = $sh.CreateShortcut($l); if ($s.Arguments.Contains($script:movedFrom)) { $s.Arguments = $s.Arguments.Replace($script:movedFrom, $prog); $s.Save() } } }
        }
    }
    # 4) 설치 기록·숨김·CLAUDE.md. 못 옮긴 파일이 있으면 '경로'는 지난번 것을 두어 다음 실행이 남은 것을 다시 옮긴다
    if ($man) {
        if (-not $script:mvLeft.Count) { Set-ManKey $man '경로' ([pscustomobject]$newRel) }; Set-ManKey $man 'prog' $prog; Set-ManKey $man 'logos' $HB['로고']; Set-ManKey $man 'images' $HB['안내문.그림']
        if ($man.PSObject.Properties['usage'] -and $man.usage) { $man.usage = $HB['사용법'] }
        [IO.File]::WriteAllText((Join-Path $cl 'hanabiz_install.json'), ($man | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
        Write-ClaudeMd $man
    }
    Hide-Fixed
    if ($script:movedFrom -and -not $MoveOnly -and (Test-Path -LiteralPath (Join-Path $prog '하비경로.ps1'))) { $env:HABI_MIGRATING = '1'; $sc = Fix-Shortcuts; $env:HABI_MIGRATING = $null; if ($sc) { $did += '바로가기' } }
    if ($win) { Restart-Window $win }
    $m = "폴더 정리(결정 174~178): 파일 $($script:mvDone)개 새 자리로$(if ($script:movedFrom) { ', 프로그램 폴더 옮김' })$(if ($did.Count) { ' · ' + ($did -join ' · ') })"
    if ($script:tidyDone) { $m += " · 결과 폴더 틀(결정 183): $($script:tidyDone)개(예: $($script:tidyEx))" }
    if ($odd.Count) { $m += " · [확인] 하비가 만든 이름이 아니라 결과 폴더 맨 위에 그대로 둔 파일 $($odd.Count)개(예: $($odd[0]))" }
    if ($script:mvLeft.Count) { $m += " · [확인] 열려 있어 못 옮긴 파일 $($script:mvLeft.Count)개(다음 실행 때 다시, 예: $($script:mvLeft[0]), $($script:mvWhy))" }
    $m
}
# 두 프로그램 폴더 맞바꾸기: a를 b 이름으로, b를 a 이름으로. 실패하면 처음대로
function Swap-Dirs($a, $b) {
    $t = "$a`_맞바꿈"
    Rename-Item $a (Split-Path $t -Leaf)
    try { Rename-Item $b (Split-Path $a -Leaf) } catch { Rename-Item $t (Split-Path $a -Leaf); throw }
    Rename-Item $t (Split-Path $b -Leaf)
}

if ($UseNewTemplate -or $KeepTemplate) {   # 기본 템플릿·추가 페이지 둘 다(받아 둔 것만)
    $sets = @($tplSets | Where-Object { Test-Path -LiteralPath $_[1] })
    if (-not $sets.Count) { Write-Host '받아 둔 새 기본 템플릿이 없습니다.'; exit 0 }
    foreach ($t in $sets) {
        $user = $t[0]; $newCopy = $t[1]; $what = [IO.Path]::GetFileNameWithoutExtension($user)
        if ($KeepTemplate) { Remove-Item -LiteralPath $newCopy -Force; Write-Rec "${what}: 지금 것 그대로 둠(받아 둔 새 판 지움)"; continue }
        $stem = Join-Path (Split-Path $user) $what; $keep = "{0}_{1}.pptx" -f $stem, (Get-Date -Format 'yyMMdd'); $n = 2
        while (Test-Path -LiteralPath $keep) { $keep = "{0}_{1}_{2}.pptx" -f $stem, (Get-Date -Format 'yyMMdd'), $n++ }
        Move-Item -LiteralPath $user $keep; Move-Item -LiteralPath $newCopy $user; Set-Content -LiteralPath (Join-Path $prog $t[2]) @((Hash (Join-Path $prog "skills\hanabiz-departure-guide\$($t[3])")), (Hash $user))
        Write-Rec "${what}: 새 판으로 바꿈, 고친 파일은 $(Split-Path $keep -Leaf)로 남김"
    }
    exit 0
}
if ($SyncTemplate) { $m = Sync-Template; if ($m) { Write-Output $m.Trim(' ·') }; exit 0 }   # 설치기가 부른다

# 바로가기(결정 161·162): 판이 바뀌면 바로가기.ps1로 바탕화면 '하비' 하나 + 시작 메뉴 '하비' 폴더로 맞추고 새 아이콘으로 다시 만든다.
#   옛 판의 업데이트 프로그램이 새 판을 받은 경우(판 14 → 15)는 그 판에 이 코드가 없으니, 다음 업데이트 실행(로그인·매일·지금 업데이트) 때 아래 Shortcut-Due로 맞춘다
#   바로가기.ps1은 하비창 폴더 안: 옛 판 업데이트도 폴더는 통째로 옮기지만 맨 위 새 파일은 안 옮김
function Fix-Shortcuts { $bg = Join-Path $prog '하비창\바로가기.ps1'; if (-not (Test-Path $bg)) { return '' }; try { (@(& $bg -HabiRoot $work -ClaudeDir $cl) -join ' · ') } catch { "바로가기 실패: $($_.Exception.Message)" } }
function Shortcut-Due { $mp = Join-Path $cl 'hanabiz_install.json'; if (-not (Test-Path $mp)) { return $false }; $v = (Get-Content $mp -Raw -Encoding UTF8 | ConvertFrom-Json).shortcutVersion; "$v" -ne (Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim() }

# 루루(model-router) 빼기(대표 결정 181, 159의 루루 부분 취소). 하비가 넣은 것만: 하비 설정의 habi-mods 마켓·model-router@habi-mods 줄,
#  프로그램\plugins 폴더, 클로드 마켓 목록의 habi-mods(이 하비 폴더를 가리킬 때만). 사용자가 따로 넣은 마켓·플러그인(예: my-mods)은 그대로. 할 것이 없으면 아무것도 안 함
function Remove-Ruru {
    $did = @(); $man = Get-Man
    $st = if ($man -and $man.hooks) { $man.hooks } else { Join-Path $cl 'settings.json' }
    $py = if ($man -and $man.python -and (Test-Path -LiteralPath $man.python)) { $man.python }
    if ((Test-Path -LiteralPath $st) -and (Select-String -LiteralPath $st -Pattern 'habi-mods' -SimpleMatch -Quiet)) {
        if ($py) { $o = & $py (Join-Path $prog '하비창\훅설정.py') strip-plugins --settings $st 2>&1; $did += $(if ($LASTEXITCODE -eq 0) { '하비 설정' } else { "[확인] 하비 설정에서 루루를 못 뺌: $o" }) }
        else { $did += '[확인] 파이썬이 없어 하비 설정의 루루 줄을 못 뺌' }
    }
    foreach ($d in @((Join-Path $prog 'plugins'), (Join-Path $prev 'plugins')) | Where-Object { Test-Path -LiteralPath $_ }) { Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue; $did += $(if (Test-Path -LiteralPath $d) { "[확인] $d 를 못 지움(쓰는 중, 다음에 다시)" } else { 'plugins 폴더' }) }
    $km = Join-Path $env:USERPROFILE '.claude\plugins\known_marketplaces.json'
    $ours = { if (-not (Test-Path -LiteralPath $km)) { return $false }; try { $e = (Get-Content -LiteralPath $km -Raw -Encoding UTF8 | ConvertFrom-Json).'habi-mods' } catch { return $false }; $p = "$($e.installLocation)$(if (-not $e.installLocation) { $e.source.path })"; [bool]($e -and $p -and $p.StartsWith($work, [StringComparison]::OrdinalIgnoreCase)) }
    if (& $ours) {
        $claude = @(Get-Command claude -CommandType Application -ErrorAction SilentlyContinue | ForEach-Object Source) + @(Join-Path $env:USERPROFILE '.local\bin\claude.exe') | Where-Object { $_ -and (Test-Path -LiteralPath $_) } | Select-Object -First 1
        if ($claude) { $o = & $claude plugin marketplace remove habi-mods 2>&1 | Out-String }
        $did += $(if (-not (& $ours)) { '클로드 마켓 목록의 habi-mods' } else { "[확인] 클로드 마켓 목록에 habi-mods가 남음. 클로드 창에서 '/plugin marketplace remove habi-mods'를 해 주세요$(if ($o) { ': ' + $o.Trim() })" })
    }
    if ($did.Count) { "루루 뺌(결정 181): $($did -join ' · ')" }
}

# 글꼴(결정 243): 묶음에 글꼴이 없으니 빠진 PC는 여기서 그것만 받는다. 그래도 없으면 {설치결과}에 [확인] 줄을 남겨 하비가 첫 답에서 알린다(R24)
function Fix-Fonts {
    $gf = Join-Path $prog '하비창\글꼴맞춤.ps1'; $man = Get-Man
    if (-not (Test-Path -LiteralPath $gf) -or -not $man -or -not $man.fontDir -or -not $man.fontReg) { return }
    try { $r = & $gf -FontDir $man.fontDir -FontReg $man.fontReg } catch { Write-Rec "[확인] 글꼴 확인 실패: $($_.Exception.Message)"; return }
    if ($r.Added.Count) {
        Set-ManKey $man 'fonts' @(@($man.fonts) + @($r.Added) | Where-Object { $_ } | Select-Object -Unique)   # 지우기가 함께 지우게
        [IO.File]::WriteAllText((Join-Path $cl 'hanabiz_install.json'), ($man | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
        Write-Rec "빠진 글꼴 $($r.Added.Count)개를 받아 넣음: $($r.Added -join ', ')"
    }
    $f = $HB['설치결과']; $was = @(if (Test-Path -LiteralPath $f) { Get-Content -LiteralPath $f -Encoding UTF8 }); $now = @($was | Where-Object { $_ -notmatch '^\[확인\] 글꼴 \d+개' })
    if ($r.Missing.Count) {
        $now += "[확인] 글꼴 $($r.Missing.Count)개가 이 PC에 없습니다($($r.Missing -join ', ')). 안내문이 다른 글꼴로 보일 수 있습니다. 인터넷이 되면 다음 업데이트 때 다시 받고, 계속 그러면 처음 설치 파일로 다시 설치해 주세요."
        Write-Rec "[확인] 글꼴 $($r.Missing.Count)개를 넣지 못함: $($r.Why)"
    }
    if (($now -join "`n") -ne ($was -join "`n")) { [IO.File]::WriteAllLines($f, [string[]]$now, (New-Object Text.UTF8Encoding $true)) }
}

# 여러 개가 한꺼번에 돌지 않게(로그인 + 매일 + 바로가기)
$mutex = New-Object Threading.Mutex($false, 'Local\HabiUpdate')
try { $got = $mutex.WaitOne($(if ($Migrate) { 600000 } else { 0 })) } catch [Threading.AbandonedMutexException] { $got = $true }   # -Migrate: 새 판을 받은 옛 업데이트가 끝나길 10분까지 기다림
if (-not $got) { exit 0 }
if ($Migrate) {
    $code = 0
    try { $m = Move-Layout; if ($m) { Write-Rec $m }; $r = Remove-Ruru; if ($r) { Write-Rec $r }; Fix-Fonts } catch { $code = 1; Write-Rec "폴더 정리 실패: $($_.Exception.Message) (다음 업데이트 때 다시)" } finally { $mutex.ReleaseMutex() }
    exit $code
}
$tmp = $HB['업데이트임시']; $new = $HB['새판폴더']
$script:last = ''; $code = 0; $win = @()
try { & {   # 블록 안의 return = 할 일 없음(최신·주소 없음)으로 끝냄
    $lm = Move-Layout; if ($lm) { Write-Rec $lm }; $rr = Remove-Ruru; if ($rr) { Write-Rec $rr }
    $sg = Join-Path $prog '하비창\제안보내기.ps1'; if (Test-Path -LiteralPath $sg) { try { $sgMsg = @(& $sg -Retry) -join ' '; if ($sgMsg) { Write-Rec $sgMsg } } catch { Write-Rec "[확인] 보내지 못한 제안 다시 보내기 실패: $($_.Exception.Message)" } }
    $ug = Join-Path $prog '하비창\사용기록.ps1'; if (Test-Path -LiteralPath $ug) { try { $ugMsg = @(& $ug -Retry) -join ' '; if ($ugMsg) { Write-Rec $ugMsg } } catch { Write-Rec "[확인] 사용 기록 다시 보내기 실패: $($_.Exception.Message)" } }   # 결정 237: 못 보낸 익명 사용 기록도 같은 때 다시   # 결정 187: 못 보낸 제안은 로그인·매일 다시   # 폴더 자리·루루 빼기 먼저(결정 174~178). 판 17 이하에서 받은 판 18이 옛 자리에서 처음 돌 때도 여기서 옮긴다
    if (-not (Test-Path $prog)) { throw '하비가 설치되어 있지 않습니다(프로그램 폴더 없음).' }
    foreach ($d in $work, $prog, (Join-Path $cl 'agents'), (Join-Path $cl 'skills')) { $ln = Get-LinkedAncestor $d; if ($ln) { throw "$d 가 링크 폴더($ln) 안에 있어 업데이트하지 않습니다(다른 곳 파일 보호). 망치에게 알려 주세요." } }
    Fix-Fonts
    if (Shortcut-Due) { Write-Rec "바로가기 맞춤(판 $((Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim())): $(Fix-Shortcuts)" }
    foreach ($d in "$prog`_맞바꿈", "$prog`_옛") { if (Test-Path $d) { Remove-Item $d -Recurse -Force -ErrorAction SilentlyContinue } }   # 지난번 남은 것

    if ($Rollback) {
        if (-not (Test-Path (Join-Path $prev 'VERSION.txt'))) { throw '되돌릴 직전 판이 없습니다.' }
        $bad = (Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim(); $to = (Get-Content (Join-Path $prev 'VERSION.txt') -Raw).Trim()
        if (-not (Test-Path (Join-Path $prev '하비경로.ps1'))) { throw "직전 판($to)은 폴더 정리(결정 174) 전 판이라 이 폴더 모양에서 돌지 않아 되돌리지 않습니다. 망치에게 알려 주세요." }
        $script:win = Habi-Window; $script:win | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        foreach ($k in $keepInProg) { $p = Join-Path $prog $k; if (Test-Path $p) { Copy-Item $p (Join-Path $prev $k) -Force } }
        try { Swap-Dirs $prog $prev } catch { throw "직전 판으로 바꾸지 못했습니다(파일을 쓰는 중일 수 있음): $($_.Exception.Message)" }
        Set-Content $skipFile $bad; Sync-Links
        Write-Rec "이전 판으로: 판 $bad → $to 되돌림(판 $bad 은 다시 받지 않음)"; return
    }

    # 주소: 채널(채널.txt = pilot(시범 팀원)이면 pilot_ 주소, 위험 15), 주소마다 두 곳(…2 = 다른 주소로 같은 묶음, 위험 10). 주소는 묶음 안 이 파일이 정하니 새 판이 다음 주소를 알려 줄 수 있다(위험 19)
    $cfg = @{}; Get-Content (Join-Path $prog '업데이트주소.txt') -Encoding UTF8 | Where-Object { $_ -match '^\s*(\w+)\s*=\s*(\S+)' } | ForEach-Object { $cfg[$Matches[1]] = $Matches[2] }
    $chan = if (Test-Path -LiteralPath $HB['채널']) { (Get-Content -LiteralPath $HB['채널'] -Raw -Encoding UTF8).Trim() } else { 'all' }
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
            foreach ($need in 'agents', 'skills', '하비창', '상태알림.py', '업데이트주소.txt', 'update.ps1', '경로표.json', '하비경로.ps1') { if (-not (Test-Path (Join-Path $s $need))) { throw "묶음에 $need 이(가) 없습니다." } }
            $src = $s; break
        } catch { $errs += $_.Exception.Message }
    }
    if (-not $src) { throw ($errs -join ' / ') }

    # 2) 새 프로그램 폴더를 옆에 다 만든다(설치기가 프로그램에 두는 것과 같게)
    if (Test-Path $new) { Remove-Item $new -Recurse -Force }
    New-Item -ItemType Directory -Force $new | Out-Null
    foreach ($d in 'agents', 'skills', '하비창') {
        if (-not (Test-Path (Join-Path $src $d))) { continue }
        robocopy (Join-Path $src $d) (Join-Path $new $d) /E /XD logs /NFL /NDL /NJH /NJS /NP | Out-Null
        if ($LASTEXITCODE -ge 8) { throw "$d 복사 실패(robocopy $LASTEXITCODE)" }
    }
    foreach ($f in '상태알림.py', 'VERSION.txt', 'update.ps1', 'uninstall.ps1', '업데이트주소.txt', '점검모으기.ps1', 'manifest.txt', '경로표.json', '하비경로.ps1') { if (Test-Path (Join-Path $src $f)) { Copy-Item (Join-Path $src $f) (Join-Path $new $f) } }
    foreach ($sk in Get-ChildItem (Join-Path $new 'skills') -Directory) { Set-Content (Join-Path $sk.FullName ".$marker") "하나비즈 도우미 설치기가 넣은 폴더 (판 $theirs). 지우기.bat이 이 표시가 있는 폴더만 지웁니다." -Encoding UTF8 }
    foreach ($k in $keepInProg) { $p = Join-Path $prog $k; if (Test-Path $p) { Copy-Item $p (Join-Path $new $k) -Force } }

    # 3) 이름만 맞바꾼다: 프로그램 → 프로그램_이전판(직전 판 1개 보관), 프로그램_새 → 프로그램. 잠겨 있으면 이번엔 건너뜀(위험 13)
    # 팀원이 프로그램 파일을 직접 고쳤으면(받은 판 manifest 해시와 다름) 바꾸기 전에 {안내문.내가고친_백업}\<날짜>\ 로 복사(결정 155). 하비가 다음에 내 규칙으로 옮길지 묻는다(R28)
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
        $bk = Join-Path $HB['안내문.내가고친_백업'] (Get-Date -Format 'yyMMdd_HHmm')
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
    try { Sync-Links; $t = Sync-Template }
    catch {   # 클로드 쪽 연결을 맞추다 실패하면 옛 판으로 되돌리고, 실패한 새 판은 지운다(반쪽 상태 없음)
        $why = $_.Exception.Message
        Swap-Dirs $prog $prev; Remove-Item $prev -Recurse -Force -ErrorAction SilentlyContinue
        try { Sync-Links } catch { }
        throw "새 판을 클로드에 잇지 못해 되돌렸습니다: $why"
    }
    if (Test-Path $skipFile) { Remove-Item $skipFile -Force }
    $sc = Fix-Shortcuts; if ($sc) { $t += " · $sc" }
    $man0 = Get-Man; $us = Join-Path (Split-Path $src) '사용법.md'   # 사용법·폴더 표를 새 판 글로({열쇠} → 실제 경로)
    if ($man0 -and $man0.usage -and (Test-Path -LiteralPath $us)) { [IO.File]::WriteAllText($HB['사용법'], (Expand-HabiText (Get-Content -LiteralPath $us -Raw -Encoding UTF8) $HB), (New-Object Text.UTF8Encoding $false)) }
    if ($man0) { Write-ClaudeMd $man0 }
    $after = Snap-Protected
    $legacy = Join-Path $env:USERPROFILE '.claude'   # 옛 판이 사용자 클로드 설정에 남긴 하비 흔적 정리(결정 154)
    if ((Test-Path (Join-Path $legacy 'hanabiz_install.json')) -and ([IO.Path]::GetFullPath($legacy) -ne [IO.Path]::GetFullPath($cl))) { $lo = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $prog 'uninstall.ps1') -LegacyOnly -ClaudeDir $legacy 2>&1 | Out-String; $t += ' · 옛 판 흔적 정리'; if ($lo -match '\[확인\]') { $t += '(링크 폴더 안 것은 남김, 하비 점검 참고)' } }
    if ($after -ne $before) { $d = @(Compare-Object ($before -split "`n") ($after -split "`n") | ForEach-Object { $_.InputObject.Split('|')[0] } | Select-Object -Unique -First 3); Write-Rec "경고: 업데이트 중 프로그램 밖 파일이 바뀌었습니다($($d -join ', ')). 망치에게 알려 주세요." }   # 일어나면 안 됨(시험으로 막음)
    Fix-Fonts   # 새 판이 쓰는 글꼴이 늘었으면 바로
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
