# 하비 바로가기 맞추기 (결정 161·162). install.ps1이 설치 끝에, update.ps1이 새 판마다 부른다.
#  - 바탕화면: '하비' 하나만. 예전 판이 만든 '하비 지금 업데이트'·'하비 점검'은 하비가 만든 것(대상이 이 프로그램 폴더)만 지운다.
#  - 시작 메뉴: '하비' 폴더에 하비 / 하비 지금 업데이트 / 하비 점검.
#  - 아이콘은 하비창\하비_v<그림 번호>.ico(가장 큰 번호). 윈도우는 아이콘을 파일 경로로 기억하므로 그림이 바뀌면 파일 이름을 바꾼다(결정 162, 판 16).
#    바로가기는 지우고 다시 만들지 않고 그 자리에서 고쳐 저장한다(같은 이름으로 곧바로 다시 만들면 윈도우가 옛 파일로 여김). 실제 바탕화면이면 아이콘 캐시를 새로 고친다(ie4uinit -show, 탐색기는 끄지 않음).
#  - 설치 기록(hanabiz_install.json)의 shortcut·startMenu·links·shortcutVersion을 고친다. 한 일은 한 줄씩 출력(호출한 쪽이 기록에 남김).
param([string]$HabiRoot, [string]$ClaudeDir)
$ErrorActionPreference = 'Stop'
$progReal = Split-Path $PSScriptRoot -Parent   # 이 파일이 실제로 있는 프로그램 폴더
$hp = Join-Path $progReal '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $progReal '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths $HabiRoot   # 폴더 이름은 경로표.json 한 곳에(결정 176~178)
$work = $HB['뿌리']
$prog = $progReal   # 바로가기는 지금 프로그램이 있는 자리를 가리킨다(폴더 정리 뒤에는 다시 맞춘다)
$cl = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $work '.claude' }
$manPath = Join-Path $cl 'hanabiz_install.json'
if (-not (Test-Path $manPath)) { '바로가기: 설치 기록이 없어 건너뜀'; exit 0 }
$man = Get-Content $manPath -Raw -Encoding UTF8 | ConvertFrom-Json
# 폴더 자리가 표와 다르면(판 17 이하 업데이트가 이 판을 옛 자리에 받음, 결정 174) 그 업데이트가 끝난 뒤 폴더를 맞추도록 따로 띄운다(update.ps1 -Migrate가 기다림)
$layoutNow = ([pscustomobject](Get-HabiRel).옮길것 | ConvertTo-Json -Compress)
$layoutWas = if ($man.PSObject.Properties['경로'] -and $man.경로) { $man.경로 | ConvertTo-Json -Compress } else { '' }
# 판 18까지 넣던 루루(habi-mods)가 남아 있어도 같이 띄운다(결정 181, update.ps1 Remove-Ruru)
$ruru = (Test-Path -LiteralPath (Join-Path $prog 'plugins')) -or (Select-String -LiteralPath (Join-Path $cl 'settings.json'), (Join-Path $env:USERPROFILE '.claude\plugins\known_marketplaces.json') -Pattern 'habi-mods' -SimpleMatch -Quiet -ErrorAction SilentlyContinue)
if (($layoutNow -ne $layoutWas -or $ruru) -and -not $env:HABI_MIGRATING -and (Test-Path -LiteralPath (Join-Path $prog 'update.ps1'))) {   # 폴더 정리 중에 부른 것이면 띄우지 않음
    Start-Process powershell.exe -WindowStyle Hidden -ArgumentList "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$(Join-Path $prog 'update.ps1')`" -Migrate -HabiRoot `"$work`" -ClaudeDir `"$cl`""
    $(if ($layoutNow -ne $layoutWas) { '폴더 정리' } else { '루루 빼기' }) + '를 이어서 함(업데이트가 끝난 뒤)'
}
function Set-Key($k, $v) { if ($man.PSObject.Properties[$k]) { $man.$k = $v } else { $man | Add-Member -NotePropertyName $k -NotePropertyValue $v } }

# 실제 바탕화면·시작 메뉴는 레지스트리(펼친 경로)로 본다. GetFolderPath는 USERPROFILE 같은 환경 변수를 따라가서 시험(가짜 사용자 폴더)과 구별이 안 됨
$sf = Get-ItemProperty 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders' -ErrorAction SilentlyContinue
$realDesktop = if ($sf.Desktop) { $sf.Desktop } else { [Environment]::GetFolderPath('Desktop') }
$desktop = if ($man.PSObject.Properties['desktop'] -and $man.desktop) { $man.desktop } elseif ($man.shortcut) { Split-Path $man.shortcut } else { $realDesktop }
$isReal = [IO.Path]::GetFullPath($desktop).TrimEnd('\') -eq [IO.Path]::GetFullPath($realDesktop).TrimEnd('\')
$programs = if ($isReal -and $sf.Programs) { $sf.Programs } else { Join-Path $env:APPDATA 'Microsoft\Windows\Start Menu\Programs' }   # 시험(가짜 사용자 폴더)은 가짜 쪽에
$menuDir = Join-Path $programs '하비'
$icoFile = Get-ChildItem (Join-Path $prog '하비창') -Filter '하비_v*.ico' | Sort-Object { [int]($_.BaseName -replace '\D', '') } | Select-Object -Last 1
$icon = if ($icoFile) { $icoFile.FullName } else { Join-Path $prog '하비창\하비.ico' }
$pyw = if ($man.python) { Join-Path (Split-Path $man.python -Parent) 'pythonw.exe' }
$sh = New-Object -ComObject WScript.Shell
$out = @()

# 1) 예전 판이 바탕화면에 만든 바로가기 2개: 하비가 만든 것(이 프로그램 폴더의 파일을 부르는 것)만 지운다
foreach ($n in '하비 지금 업데이트.lnk', '하비 점검.lnk') {
    $p = Join-Path $desktop $n
    if (-not (Test-Path -LiteralPath $p)) { continue }
    $args0 = $sh.CreateShortcut($p).Arguments
    if ($args0 -and $args0.Contains($prog)) { Remove-Item -LiteralPath $p -Force; $out += "바탕화면 옛 바로가기 지움: $n" }
    else { $out += "[확인] 바탕화면 '$n'은 하비가 만든 것이 아니라 그대로 둠" }
}

# 2) 바로가기 만들기·고치기(있으면 그 파일을 열어 고쳐 저장)
function New-Link($path, $target, $arguments, $desc, [int]$style = 1) {
    New-Item -ItemType Directory -Force (Split-Path $path) | Out-Null
    $s = $sh.CreateShortcut($path); $s.TargetPath = $target; $s.Arguments = $arguments; $s.WorkingDirectory = $work
    $s.IconLocation = "$icon,0"; $s.Description = $desc; $s.WindowStyle = $style; $s.Save(); $path
}
$links = @()
$habiArgs = "`"$(Join-Path $prog '상태알림.py')`" --start"
$sugArgs = "`"$(Join-Path $prog '상태알림.py')`" --talk suggest"   # 결정 185
$updArgs = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$(Join-Path $prog 'update.ps1')`" -Show"
$chkArgs = "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$(Join-Path $prog '점검모으기.ps1')`""
$shortcut = $null
if ($pyw -and (Test-Path $pyw)) {
    $shortcut = New-Link (Join-Path $desktop '하비.lnk') $pyw $habiArgs '하비 (하나비즈 업무 도우미)'
    $links += New-Link (Join-Path $menuDir '하비.lnk') $pyw $habiArgs '하비 (하나비즈 업무 도우미)'
    $links += New-Link (Join-Path $menuDir '하비에게 제안하기.lnk') $pyw $sugArgs '하비에게 바라는 기능·고칠 점·오류 알리기(노션 기능 제안하기로)'
} else { $out += "[확인] 파이썬이 없어 '하비' 바로가기를 만들지 않음" }
$links += New-Link (Join-Path $menuDir '하비 지금 업데이트.lnk') 'powershell.exe' $updArgs '하비 새 판 받기' 7
$links += New-Link (Join-Path $menuDir '하비 점검.lnk') 'powershell.exe' $chkArgs '하비 점검 파일 만들기(대표에게 보낼 것)' 7
$out += "바로가기: 바탕화면 '하비', 시작 메뉴 '하비' 폴더($(@($links).Count)개)"

# 2b) 그 밖에 하비가 만든 바로가기(시작프로그램의 '하비 업데이트' 등)도 아이콘 경로가 다르면 새 아이콘으로
foreach ($l in @($man.links)) {
    if (-not $l -or -not (Test-Path -LiteralPath $l) -or $l -in $links) { continue }
    $s = $sh.CreateShortcut($l); if ($s.IconLocation -notlike "$icon*") { $s.IconLocation = "$icon,0"; $s.Save(); $out += "아이콘 경로 고침: $(Split-Path $l -Leaf)" }
}

# 3) 아이콘 캐시 새로 고침: 실제 바탕화면일 때만, 윈도우 기본 도구로(탐색기를 끄지 않음)
if ($isReal) {
    try { Start-Process "$env:SystemRoot\System32\ie4uinit.exe" -ArgumentList '-show' -WindowStyle Hidden -Wait -ErrorAction Stop; $out += '아이콘 새로 고침' } catch { $out += "[확인] 아이콘 새로 고침 못 함: $($_.Exception.Message)" }
}

# 4) 설치 기록: 시작프로그램 같은 다른 바로가기는 그대로, 이번에 지운·만든 것만 바꾼다
$keep = @($man.links | Where-Object { $_ -and $_ -notlike (Join-Path $menuDir '*') -and (Split-Path $_ -Leaf) -notin '하비 지금 업데이트.lnk', '하비 점검.lnk' })
Set-Key 'links' @($keep + $links); Set-Key 'shortcut' $shortcut; Set-Key 'desktop' $desktop; Set-Key 'startMenu' $menuDir
Set-Key 'shortcutVersion' ((Get-Content (Join-Path $prog 'VERSION.txt') -Raw).Trim())
[IO.File]::WriteAllText($manPath, ($man | ConvertTo-Json -Depth 5), (New-Object Text.UTF8Encoding $false))
$out
