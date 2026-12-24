# 처음 실행 때 Git · Node.js LTS · Python 3.13 · Claude Code 명령 준비 (대표 결정 126·139)
#   setup_tools.ps1 -Check              세 가지가 있는지 본다(있으면 버전)
#   setup_tools.ps1 -Install Git        하나만 설치(Git / Node / Python / Claude). winget → 안 되면 공식 홈페이지 설치 파일
#                                       Claude는 공식 설치 명령(irm https://claude.ai/install.ps1 | iex, code.claude.com/docs/en/setup) → 안 되면 winget Anthropic.ClaudeCode.
#                                       로그인은 사용자가 클로드 앱과 같은 계정으로 한다(이 도구는 계정 정보를 넣지 않음)
#   setup_tools.ps1 -Finish             버전을 다시 보고 표를 보여 주고 {설치확인}에 적는다(다음부터 다시 묻지 않게)
# 하비가 한 단계씩 부르고, 단계가 끝날 때마다 사용자에게 짧게 알린다.
# 시험할 때만 환경 변수 HABI_HOME으로 C:\HABI 대신 다른 폴더를 쓴다.
param([switch]$Check, [ValidateSet('Git', 'Node', 'Python', 'Claude')][string]$Install, [switch]$Finish)

$ErrorActionPreference = 'Continue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$tools = [ordered]@{
    Git    = @{ Show = 'Git';          Cmd = 'git';    Arg = '--version'; Id = 'Git.Git';              Ok = '^git version' }
    Node   = @{ Show = 'Node.js';      Cmd = 'node';   Arg = '-v';        Id = 'OpenJS.NodeJS.LTS';    Ok = '^v\d+' }
    Python = @{ Show = 'Python';       Cmd = 'python'; Arg = '--version'; Id = 'Python.Python.3.13';   Ok = '^Python 3\.' }
    Claude = @{ Show = 'Claude Code 명령'; Cmd = 'claude'; Arg = '--version'; Id = 'Anthropic.ClaudeCode'; Ok = '^\d+\.\d+' }   # 하비 두 번 누르기 → 지난 대화로 가기에 씀(결정 139)
}
$startPath = $env:Path   # 클로드 앱이 지금 보고 있는 PATH. 새로 깐 것은 앱을 껐다 켜야 여기에 보인다
function Update-SessionPath { $env:Path = [Environment]::GetEnvironmentVariable('Path', 'Machine') + ';' + [Environment]::GetEnvironmentVariable('Path', 'User') }
function Get-Version($t, [string]$pathToUse) {
    $keep = $env:Path; $env:Path = $pathToUse
    try {
        foreach ($c in @(Get-Command $t.Cmd -All -CommandType Application -ErrorAction SilentlyContinue)) {
            if ($c.Source -like '*\WindowsApps\*') { continue }   # 스토어 바로가기(가짜 python)는 건너뛴다
            $v = (& $c.Source $t.Arg 2>&1 | Out-String).Trim()
            if ($v -match $t.Ok) { return $v }
        }
        $null
    } finally { $env:Path = $keep }
}
function Get-Status {
    Update-SessionPath
    foreach ($k in $tools.Keys) {
        $t = $tools[$k]; $now = Get-Version $t $env:Path
        [pscustomobject]@{ Key = $k; 프로그램 = $t.Show; 버전 = $(if ($now) { $now } else { '-' }); 결과 = $(if ($now) { '성공' } else { '실패' }); 재시작 = [bool]($now -and -not (Get-Version $t $startPath)) }
    }
}
function Add-UserPath([string]$dir) {
    $key = Get-Item 'HKCU:\Environment'; $cur = [string]$key.GetValue('Path', '', 'DoNotExpandEnvironmentNames')
    if (($cur -split ';') -contains $dir) { return }
    [Environment]::SetEnvironmentVariable('Path', ($(if ($cur) { $cur.TrimEnd(';') + ';' } else { '' }) + $dir), 'User')
}
function Get-File($url, $name) { $f = Join-Path $env:TEMP $name; Invoke-WebRequest $url -OutFile $f -UseBasicParsing; $f }

if ($Check) {
    foreach ($s in Get-Status) { Write-Host ("{0}: {1}" -f $s.프로그램, $(if ($s.결과 -eq '성공') { "있음 ($($s.버전)) → 건너뜀" } else { '없음 → 설치 필요' })) }
    exit 0
}

if ($Install) {
    $t = $tools[$Install]; Update-SessionPath
    if (Get-Version $t $env:Path) { Write-Host "$($t.Show): 이미 있어서 건너뜀"; exit 0 }
    $how = ''
    if ($Install -eq 'Claude') {   # 공식 네이티브 설치(관리자 권한 필요 없음, 저절로 업데이트). ~\.local\bin\claude.exe
        try { Invoke-RestMethod 'https://claude.ai/install.ps1' -UseBasicParsing | Invoke-Expression } catch { Write-Host "($($_.Exception.Message))" }
        Add-UserPath (Join-Path $env:USERPROFILE '.local\bin'); Update-SessionPath; if (Get-Version $t $env:Path) { $how = '공식 설치 명령' }
    }
    if (-not $how -and (Get-Command winget -ErrorAction SilentlyContinue)) {
        foreach ($scope in @(@('--scope', 'user'), @())) {   # 관리자 권한 없이 되는 사용자 설치를 먼저, 안 되면 winget 기본으로
            winget install -e --id $t.Id --silent --accept-source-agreements --accept-package-agreements @scope | Out-Null
            Update-SessionPath; if (Get-Version $t $env:Path) { $how = 'winget'; break }
        }
    }
    if (-not $how) {   # winget이 없거나 실패: 공식 홈페이지 설치 파일
        try {
            switch ($Install) {
                'Git' {
                    $rel = Invoke-RestMethod 'https://api.github.com/repos/git-for-windows/git/releases/latest' -UseBasicParsing
                    $a = @($rel.assets | Where-Object { $_.name -match '^Git-[\d.]+-64-bit\.exe$' })[0]
                    $f = Get-File $a.browser_download_url $a.name
                    Start-Process $f -ArgumentList '/VERYSILENT /NORESTART /NOCANCEL /SP- /CURRENTUSER' -Wait; Remove-Item $f -Force -ErrorAction SilentlyContinue
                }
                'Node' {   # 관리자 권한 없이: 공식 zip을 사용자 폴더에 풀고 PATH에 넣는다
                    $lts = @((Invoke-RestMethod 'https://nodejs.org/dist/index.json' -UseBasicParsing) | Where-Object { $_.lts })[0].version   # 괄호: PowerShell 5.1은 목록을 한 덩어리로 넘겨 모든 판 번호가 주소에 붙었다(오류 400)
                    $f = Get-File "https://nodejs.org/dist/$lts/node-$lts-win-x64.zip" "node-$lts-win-x64.zip"
                    $dst = Join-Path $env:LOCALAPPDATA 'Programs\nodejs'
                    Expand-Archive $f (Join-Path $env:TEMP 'hb_node') -Force; Remove-Item $dst -Recurse -Force -ErrorAction SilentlyContinue
                    Move-Item (Join-Path $env:TEMP "hb_node\node-$lts-win-x64") $dst; Remove-Item $f, (Join-Path $env:TEMP 'hb_node') -Recurse -Force -ErrorAction SilentlyContinue
                    Add-UserPath $dst
                }
                'Python' {   # 3.13의 가장 새 판 설치 파일을 찾는다. 사용자 전용 설치 + PATH에 넣기
                    $list = (Invoke-WebRequest 'https://www.python.org/ftp/python/' -UseBasicParsing).Content
                    $vers = @([regex]::Matches($list, '>(3\.13\.\d+)/<') | ForEach-Object { $_.Groups[1].Value } | Sort-Object { [version]$_ } -Descending)
                    foreach ($v in $vers) {
                        $u = "https://www.python.org/ftp/python/$v/python-$v-amd64.exe"
                        try { Invoke-WebRequest $u -Method Head -UseBasicParsing | Out-Null } catch { continue }
                        $f = Get-File $u "python-$v-amd64.exe"
                        Start-Process $f -ArgumentList '/quiet InstallAllUsers=0 PrependPath=1 Include_test=0' -Wait; Remove-Item $f -Force -ErrorAction SilentlyContinue
                        break
                    }
                }
            }
            Update-SessionPath; if (Get-Version $t $env:Path) { $how = '공식 설치 파일' }
        } catch { Write-Host "($($_.Exception.Message))" }
    }
    if ($Install -eq 'Python') {   # Python은 PATH에 꼭 넣는다: 깔렸는데 PATH에 없으면 사용자 PATH에 더한다
        $py = Get-ChildItem "$env:LOCALAPPDATA\Programs\Python\Python313\python.exe" -ErrorAction SilentlyContinue | Select-Object -First 1
        if ($py) { Add-UserPath $py.DirectoryName; Add-UserPath (Join-Path $py.DirectoryName 'Scripts'); Update-SessionPath; if (-not $how -and (Get-Version $t $env:Path)) { $how = '설치됨, PATH 추가' } }
    }
    if ($how) { Write-Host "$($t.Show): 설치 성공 ($how) - $(Get-Version $t $env:Path)"; exit 0 }
    Write-Host "$($t.Show): 설치 실패. 인터넷 연결이나 회사 보안 프로그램을 확인해 주세요."; exit 1
}

if ($Finish) {
    $st = @(Get-Status)
    $lines = @('| 프로그램 | 버전 | 성공·실패 |', '|---|---|---|') + @($st | ForEach-Object { "| $($_.프로그램) | $($_.버전) | $($_.결과) |" })
    New-Item -ItemType Directory -Force $HB['행사별작업'], (Split-Path $HB['설치확인']) | Out-Null
    $note = @("# 하비 처음 실행 도구 확인 ($(Get-Date -Format 'yyyy-MM-dd HH:mm'))", '이 파일이 있으면 하비가 처음 실행 설치를 다시 하지 않습니다. 다시 하려면 이 파일을 지우거나 하비에게 "도구 다시 설치해 줘"라고 하세요.', '') + $lines
    [IO.File]::WriteAllLines($HB['설치확인'], [string[]]$note, (New-Object Text.UTF8Encoding $true))
    $lines | ForEach-Object { Write-Host $_ }
    if (@($st | Where-Object 재시작).Count) { Write-Host "새로 깐 프로그램($((@($st | Where-Object 재시작) | ForEach-Object 프로그램) -join ', '))은 클로드 앱을 껐다 켜야 보입니다." }
    if (@($st | Where-Object { $_.결과 -eq '실패' }).Count) { exit 1 }
    exit 0
}
Write-Host '사용법: setup_tools.ps1 -Check | -Install Git|Node|Python|Claude | -Finish'; exit 1
