# 사내만 그림 채우기 (대표 결정 151). 공개 템플릿의 '그림 자리' 그림을 {안내문.그림} 의 실제 그림으로 바꾼 pptx를 만든다.
#   그림채우기.ps1 -In <pptx> -Out <pptx>     (In과 Out이 같아도 된다)
#   - {안내문.그림}\그림_목록.txt 한 줄 = <pptx 안 이름>|<파일>|<자리 그림 MD5>|<무엇>. 자리 그림 MD5가 맞는 그림만 바꾼다(pptx 안 이름은 안 봄)(이미 채운 파일·고친 칸은 그대로).
#   - 그림 폴더·파일이 없으면 그 칸은 '그림 자리'로 두고 한 줄 알린다(알릴 것이 없으면 아무것도 내보내지 않음).
param([Parameter(Mandatory)][string]$In, [Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$dir = $HB['안내문.그림']
$list = Join-Path $dir '그림_목록.txt'
$rows = if (Test-Path $list) { @(Get-Content $list -Encoding UTF8 | Where-Object { $_ -and $_ -notmatch '^#' } | ForEach-Object { , ($_ -split '\|') }) } else { @() }
$tmp = "$Out.채우는중"
Copy-Item -LiteralPath $In $tmp -Force
$md5 = [Security.Cryptography.MD5]::Create(); $left = 0
$z = [IO.Compression.ZipFile]::Open($tmp, 'Update')
try {
    foreach ($e in @($z.Entries | Where-Object { $_.FullName -like 'ppt/media/*' })) {
        $s = $e.Open(); $h = -join ($md5.ComputeHash($s) | ForEach-Object { $_.ToString('X2') }); $s.Close()
        $r = $rows | Where-Object { $_[2] -eq $h } | Select-Object -First 1   # 자리 그림 MD5로만 찾음: 판 17에서 pptx 안 이름이 바뀌어도 옛 목록 그대로 맞음
        if (-not $r) { continue }
        $f = Join-Path $dir $r[1]
        if (-not (Test-Path -LiteralPath $f)) { $left++; continue }
        $name = $e.FullName; $e.Delete()
        $n = $z.CreateEntry($name); $w = $n.Open(); $b = [IO.File]::ReadAllBytes($f); $w.Write($b, 0, $b.Length); $w.Close()
    }
} finally { $z.Dispose() }
Move-Item -LiteralPath $tmp $Out -Force
if (-not $rows.Count) { Write-Output "그림 폴더가 없습니다($dir). 공항 지도·반입 물품 사진 칸이 '그림 자리'로 남습니다. 처음 설치 파일의 '그림' 폴더를 넣고 다시 만드세요." }
elseif ($left) { Write-Output "그림 파일 ${left}개가 없어 '그림 자리'로 남았습니다($dir)." }
