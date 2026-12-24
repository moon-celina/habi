# 관광지 보관함 (대표 결정 216): 한 번 쓴 관광지의 사진·설명·출처·확인일을 도시별로 이 PC에 모아 두고 다음 행사에서 먼저 찾아 다시 쓴다
#   넣기:  tour_box.ps1 -Save -City "오사카" -Name "오사카성" -Desc "<관광지 설명>" -Photo "<사진 파일>" -Source "<출처 주소>" -Checked 2026-12-24
#   찾기:  tour_box.ps1 -Find -City "오사카" [-Name "오사카성"] [-MaxDays 180]
# 자리: {안내문.관광지보관함}\<도시>\<관광지>\ (정보.json + 사진.<확장자>). 사진은 이 PC에만 있고 하비 묶음(GitHub)에는 넣지 않는다(결정 151)
# 찾기 결과 한 줄씩:  [있음] <도시>/<관광지> | 확인일 <날짜> (<n>일 전) | 사진 <경로> | 출처 <주소>
#                    확인일이 MaxDays(기본 180일)보다 오래면 [다시 확인]으로 시작 → 출처를 다시 열어 바뀐 것을 고친 뒤 -Save로 확인일을 새로
#                    없으면 [없음]
param([switch]$Save, [switch]$Find, [string]$City, [string]$Name, [string]$Desc, [string]$Photo, [string]$Source, [string]$Checked, [int]$MaxDays = 180)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }
. $hp; $HB = Get-HabiPaths
$box = $HB['안내문.관광지보관함']
function Safe([string]$s) { ($s.Trim() -replace '[\\/:*?"<>|]', ' ' -replace '\s+', ' ').Trim() }
$utf8 = New-Object Text.UTF8Encoding $false

if ($Save) {
    if (-not $City -or -not $Name -or -not $Desc -or -not $Source -or -not $Checked) { '[오류] -City -Name -Desc -Source -Checked 모두 필요'; exit 1 }
    $d0 = [datetime]::MinValue; if (-not [datetime]::TryParseExact($Checked, 'yyyy-MM-dd', $null, 'None', [ref]$d0)) { '[오류] -Checked는 YYYY-MM-DD'; exit 1 }
    $dir = Join-Path (Join-Path $box (Safe $City)) (Safe $Name); New-Item -ItemType Directory -Force $dir | Out-Null
    $pic = $null
    if ($Photo) {
        if (-not (Test-Path -LiteralPath $Photo)) { "[오류] 사진 파일이 없습니다: $Photo"; exit 1 }
        $pic = '사진' + [IO.Path]::GetExtension($Photo).ToLower()
        Copy-Item -LiteralPath $Photo (Join-Path $dir $pic) -Force
    } elseif (Test-Path -LiteralPath (Join-Path $dir '정보.json')) { $pic = (Get-Content -LiteralPath (Join-Path $dir '정보.json') -Raw -Encoding UTF8 | ConvertFrom-Json).사진 }
    $info = [ordered]@{ 도시 = $City.Trim(); 이름 = $Name.Trim(); 설명 = $Desc; 출처 = $Source; 확인일 = $Checked; 사진 = $pic; 저장일 = (Get-Date -Format 'yyyy-MM-dd') }
    [IO.File]::WriteAllText((Join-Path $dir '정보.json'), ($info | ConvertTo-Json), $utf8)
    "[저장] $City/$Name → $dir"; exit 0
}
if ($Find) {
    $root = if ($City) { Join-Path $box (Safe $City) } else { $box }
    $hits = @(if (Test-Path -LiteralPath $root) { Get-ChildItem -LiteralPath $root -Recurse -Filter '정보.json' })
    $n = 0
    foreach ($f in $hits) {
        $i = Get-Content -LiteralPath $f.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
        if ($Name -and $i.이름 -notlike "*$($Name.Trim())*" -and $Name.Trim() -notlike "*$($i.이름)*") { continue }
        $age = ((Get-Date).Date - [datetime]::ParseExact($i.확인일, 'yyyy-MM-dd', $null)).Days
        $p = if ($i.사진) { Join-Path $f.DirectoryName $i.사진 } else { '(없음)' }
        "$(if ($age -gt $MaxDays) { '[다시 확인]' } else { '[있음]' }) $($i.도시)/$($i.이름) | 확인일 $($i.확인일) (${age}일 전) | 사진 $p | 출처 $($i.출처)"
        "    설명: $($i.설명 -replace "`r?`n", ' / ')"
        $n++
    }
    if (-not $n) { "[없음] $City $Name" }
    exit 0
}
'쓸 기능: -Save 또는 -Find'; exit 1
