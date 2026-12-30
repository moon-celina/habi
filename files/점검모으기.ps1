# 하비 점검 파일 만들기 (바탕화면 '하비 점검', 배포 위험분석 28)
#  문제가 생겼을 때 한 번 누르면 판·설치 결과·업데이트 기록·예약 작업 상태·오류 줄을 한 파일로 모아 바탕화면에 둔다. 메신저로 대표에게 보내면 된다.
#  개인정보를 넣지 않는다: 사용자 이름은 ~, 이메일·전화번호·행사 폴더 이름은 가린다. 안내문·명단 파일은 읽지 않는다.
param([string]$HabiRoot, [string]$ClaudeDir, [string]$OutDir, [switch]$NoOpen)
$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$hp = Join-Path $PSScriptRoot '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths $HabiRoot   # 폴더 이름은 경로표.json 한 곳에(결정 176~178)
$work = $HB['뿌리']
$cl   = if ($ClaudeDir) { $ClaudeDir } else { Join-Path $work '.claude' }
$prog = $HB['프로그램']
$out  = Join-Path $(if ($OutDir) { $OutDir } else { [Environment]::GetFolderPath('Desktop') }) ("하비점검_{0}.txt" -f (Get-Date -Format 'yyMMdd_HHmm'))

function Clean([string]$s) {
    $s = $s.Replace($env:USERPROFILE, '~').Replace($env:USERNAME, '<이름>')
    $s = $s -replace '[\w.+-]+@[\w-]+(\.[\w-]+)+', '<이메일>'
    $s = $s -replace '\b01[016789][-. ]?\d{3,4}[-. ]?\d{4}\b', '<전화>'
    $ev = [regex]::Escape((Split-Path $HB['행사별작업'] -Leaf)); $s -replace "$ev\\[^\\`"\r\n]+", "$(Split-Path $HB['행사별작업'] -Leaf)\<행사>"
}
function Tail($p, $n, $pat) { if (Test-Path -LiteralPath $p) { $l = Get-Content -LiteralPath $p -Encoding UTF8 -ErrorAction SilentlyContinue; if ($pat) { $l = $l | Where-Object { $_ -match $pat } }; @($l)[-$n..-1] | Where-Object { $_ } } else { "(없음: $(Split-Path $p -Leaf))" } }

$L = New-Object Collections.Generic.List[string]
$L.Add("하비 점검 $(Get-Date -Format 'yyyy-MM-dd HH:mm')")
$L.Add("판: $(if (Test-Path "$prog\VERSION.txt") { (Get-Content "$prog\VERSION.txt" -Raw).Trim() } else { '(프로그램 폴더 없음)' })  ·  직전 판: $(if (Test-Path "$($HB['이전판'])\VERSION.txt") { (Get-Content "$($HB['이전판'])\VERSION.txt" -Raw).Trim() } else { '없음' })  ·  채널: $(if (Test-Path $HB['채널']) { (Get-Content $HB['채널'] -Raw).Trim() } else { 'all' })")
$L.Add("Windows: $([Environment]::OSVersion.Version)  ·  PowerShell: $($PSVersionTable.PSVersion)")
$t = Get-ScheduledTask -TaskName '하비 업데이트' -ErrorAction SilentlyContinue
$L.Add("예약 작업 '하비 업데이트': $(if ($t) { "$($t.State), 마지막 실행 $((Get-ScheduledTaskInfo $t).LastRunTime), 결과 $((Get-ScheduledTaskInfo $t).LastTaskResult)" } else { '없음' })")
$L.Add("PowerPoint: $(if (Test-Path 'Registry::HKEY_CLASSES_ROOT\PowerPoint.Application') { (Get-ItemProperty 'Registry::HKEY_CLASSES_ROOT\PowerPoint.Application\CurVer' -ErrorAction SilentlyContinue).'(default)' } else { '없음' })")
$L.Add("claude 명령: $(if (Get-Command claude -ErrorAction SilentlyContinue) { try { if ((cmd /c 'claude auth status --json 2>nul' | Out-String | ConvertFrom-Json).loggedIn) { '있음, 로그인됨' } else { '있음, 로그인 안 됨' } } catch { '있음, 상태 모름' } } else { '없음' })")
$L.Add("있는지: 로고 $(@(Get-ChildItem "$($HB['로고'])\*.png" -ErrorAction SilentlyContinue).Count)개 · 기본템플릿 $(Test-Path $HB['안내문.기본템플릿']) · 업무매뉴얼 $(Test-Path (Join-Path $HB['업무매뉴얼'] '목차.md')) · 새판 대기 $(Test-Path $HB['안내문.기본템플릿_새판']) · 행사 폴더 $(@(Get-ChildItem $HB['행사별작업'] -Directory -ErrorAction SilentlyContinue | Where-Object Name -notlike '_*').Count)개 · 옛 자리(판 17까지) 남은 것 $(@((Get-HabiTable).판17까지_자리.PSObject.Properties | Where-Object { $_.Name -notlike '_*' -and $_.Name -notlike '이름.*' } | ForEach-Object Value | Select-Object -Unique | Where-Object { Test-Path -LiteralPath (Join-Path $work $_) }) -join ', ')")
foreach ($s in Get-ChildItem "$cl\skills" -Directory -ErrorAction SilentlyContinue | Where-Object { Test-Path (Join-Path $_.FullName '.hanabiz-bundle') }) { $L.Add("스킬 연결: $($s.Name) ($(if ($s.Attributes -band [IO.FileAttributes]::ReparsePoint) { '연결' } else { '복사본' }))") }
$L.Add(''); $L.Add('--- 설치 결과 ---'); Tail $HB['설치결과'] 40 $null | ForEach-Object { $L.Add($_) }
$L.Add(''); $L.Add('--- 업데이트 기록(최근 15줄) ---'); Tail $HB['업데이트기록'] 15 $null | ForEach-Object { $L.Add($_) }
$L.Add(''); $L.Add('--- 하비 창·상태 알림 오류 줄(최근 15줄) ---'); foreach ($lg in '하비창.log', '상태알림.log') { Tail (Join-Path $HB['로그'] $lg) 15 '오류|실패|error|Exception|Traceback' | ForEach-Object { $L.Add("[$lg] $_") } }
[IO.File]::WriteAllLines($out, @($L | ForEach-Object { Clean $_ }), (New-Object Text.UTF8Encoding $true))
Write-Host "점검 파일: $out"
if (-not $NoOpen) { Start-Process explorer.exe "/select,`"$out`""; [void](New-Object -ComObject WScript.Shell).Popup("바탕화면에 점검 파일을 만들었습니다.`n$(Split-Path $out -Leaf)`n`n메신저로 대표님께 보내 주세요.", 15, '하비 점검', 64) }
