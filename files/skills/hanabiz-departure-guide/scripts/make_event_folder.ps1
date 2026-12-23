# 행사 폴더 만들기 (대표 결정 125·127)
#   make_event_folder.ps1 -Month 2701 -Name "가나다은행" -Region "도쿄" ["<첨부1>" "<첨부2>" …]   (첨부 파일은 이름 없이 뒤에 나열)
#   → {행사별작업}\2701 가나다은행 도쿄\  안에  {이름.원본}\(첨부 사본, 읽기 전용)  기능 폴더 {이름.안내문}\(만든 것 모두). 실제 이름은 경로표.json(결정 176)
#     기능 폴더 안에는 {결과.작업}\ 아래 내용·미리보기·사진·읽은 자료·기록 폴더를 만든다(결정 183·184). {결과.이전판}\은 두 번째 판을 만들 때 생긴다
#   -Feature <기능>: 안내문 말고 다른 기능의 폴더를 만들 때(경로표 '기능'의 열쇠, 기본 안내문)
# - Month = 출발 연월 YYMM. 같은 폴더가 있으면 그대로 쓴다(같은 행사를 다시 할 때).
# - 원본\ 파일은 읽기 전용으로 둔다. 같은 이름이 이미 있으면 내용이 같으면 건너뛰고, 다르면 _2, _3을 붙여 따로 둔다(덮어쓰지 않음).
# - 시험할 때만 환경 변수 HABI_HOME으로 C:\HABI 대신 다른 폴더를 쓴다.
[CmdletBinding(PositionalBinding = $false)]   # 첨부 파일이 -Feature 자리로 들어가지 않게
param([Parameter(Mandatory)][string]$Month, [Parameter(Mandatory)][string]$Name, [Parameter(Mandatory)][string]$Region, [string]$Feature = '안내문', [Parameter(ValueFromRemainingArguments)][string[]]$Files)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
if ($Month -notmatch '^\d{2}(0[1-9]|1[0-2])$') { Write-Host "오류: 출발 연월은 YYMM 네 자리로 적어 주세요 (예: 2701). 받은 값: $Month"; exit 1 }
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$bad = '[{0}]' -f [Regex]::Escape(-join [IO.Path]::GetInvalidFileNameChars())
$folderName = (("$Month $Name $Region" -replace $bad, ' ') -replace '\s+', ' ').Trim()
# 경로가 너무 길면 Windows·PowerPoint가 저장을 못 한다(260자, 위험분석 26). 행사 폴더 이름은 40자까지: 넘으면 행사명을 줄이고 지역은 남긴다
$maxName = 40
if ($folderName.Length -gt $maxName) {
    $keep = $maxName - $Month.Length - $Region.Length - 3
    $folderName = ("$Month $($Name.Substring(0, [Math]::Max(1, [Math]::Min($Name.Length, $keep))).TrimEnd())… $Region" -replace $bad, ' ').Trim()
    Write-Host "확인: 행사 이름이 길어 폴더 이름을 줄였습니다: $folderName"
}
if (-not $HB.Contains("이름.$Feature")) { Write-Host "오류: 경로표에 없는 기능입니다: $Feature"; exit 1 }
$dir = Get-HabiEventDir $HB $folderName; $outDir = Get-HabiEventDir $HB $folderName $Feature
New-Item -ItemType Directory -Force $outDir | Out-Null
$R = Get-HabiResultDirs $outDir; foreach ($k in '내용', '미리보기', '사진', '읽은자료', '기록') { New-Item -ItemType Directory -Force $R[$k] | Out-Null }

# powershell -File로 부르면 "a","b"가 한 덩어리로 오기도 한다: 그대로 파일이 아니면 쉼표로 나눈다
$Files = @(foreach ($x in @($Files | Where-Object { $_ })) { if (Test-Path -LiteralPath $x -PathType Leaf) { $x } else { $x -split ',' | Where-Object { $_.Trim() } | ForEach-Object { $_.Trim().Trim('"') } } })
foreach ($f in $Files) {
    if (-not (Test-Path -LiteralPath $f -PathType Leaf)) { Write-Host "확인: 파일을 찾지 못해 건너뜀: $f"; continue }
    $orig = Join-Path $dir $HB['이름.원본']; New-Item -ItemType Directory -Force $orig | Out-Null
    $src = Get-Item -LiteralPath $f; $dst = Join-Path $orig $src.Name; $n = 1
    $h = (Get-FileHash -LiteralPath $src.FullName -Algorithm SHA256).Hash
    while (Test-Path -LiteralPath $dst) {
        if ((Get-FileHash -LiteralPath $dst -Algorithm SHA256).Hash -eq $h) { break }
        $n++; $dst = Join-Path $orig ('{0}_{1}{2}' -f $src.BaseName, $n, $src.Extension)
    }
    if (-not (Test-Path -LiteralPath $dst)) { Copy-Item -LiteralPath $src.FullName $dst; (Get-Item -LiteralPath $dst).IsReadOnly = $true; Write-Host "원본에 넣음(읽기 전용): $dst" }
    else { Write-Host "원본에 이미 있음: $dst" }
}
Write-Host "행사 폴더: $dir"
Write-Host "결과 폴더: $outDir (맨 위엔 최신 판 하나, 내용 파일은 $($R['내용'])\)"
Write-Host "$($HB['이름.원본'])\ 파일은 읽기만 합니다."
exit 0
