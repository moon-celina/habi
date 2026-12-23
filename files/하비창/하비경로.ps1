# 하비 폴더 경로 읽기 (대표 결정 174~178). 이름은 옆의 경로표.json 한 곳에만 있다. 다른 .ps1은 이 파일을 불러(. 하비경로.ps1) 쓴다.
#   $P = Get-HabiPaths [-Root <C:\HABI>]   → $P['행사별작업'], $P['안내문.기본템플릿'], $P['이름.안내문'](행사 폴더 안 기능 폴더 이름) …
#   뿌리(C:\HABI) 찾는 순서: -Root → 환경 변수 HABI_HOME(시험) → 이 파일 위로 올라가며 .claude\hanabiz_install.json이 있는 폴더 → C:\HABI
#   .ps1·.py가 함께 쓰는 규칙이라 상태알림.py의 habi_paths()도 같은 순서로 읽는다(둘을 함께 고친다).
$script:HabiTableFile = Join-Path $PSScriptRoot '경로표.json'

function Join-HabiPath($a, $b) { [IO.Path]::Combine($a, $b) }   # Join-Path는 없는 드라이브(시험 경로)에서 멈춰 쓰지 않는다
# 불러올 때 한 번 읽어 둔다(업데이트가 프로그램 폴더를 옮긴 뒤에도 쓸 수 있게)
$script:HabiTable = Get-Content -LiteralPath $script:HabiTableFile -Raw -Encoding UTF8 | ConvertFrom-Json
function Get-HabiTable { $script:HabiTable }

function Find-HabiRoot([string]$Root) {
    if ($Root) { return $Root }
    if ($env:HABI_HOME) { return $env:HABI_HOME }
    $d = $PSScriptRoot
    while ($d) { if (Test-Path -LiteralPath (Join-HabiPath $d '.claude\hanabiz_install.json')) { return $d }; $d = Split-Path $d -Parent }
    'C:\HABI'
}

# 열쇠 → 뿌리 기준 상대 경로. '이름.원본'·'이름.<기능>'은 행사 폴더 안 폴더 이름(경로 아님)
# 옮길 것(사용자 파일·상태 파일·프로그램 폴더)과 담는 폴더(회사자료 등)를 나눠 돌려준다
function Get-HabiRel($t = (Get-HabiTable)) {
    $top = $t.맨위; $move = [ordered]@{}; $box = [ordered]@{}
    $box['회사자료'] = $top.회사자료; $box['내설정'] = $top.내설정; $box['하비프로그램'] = $top.하비프로그램
    $move['행사별작업'] = $top.행사별작업; $move['사용법'] = $top.사용법
    $move['이름.원본'] = $t.행사폴더.원본
    foreach ($p in $t.행사밖.PSObject.Properties) { $move[$p.Name] = Join-HabiPath $top.행사별작업 $p.Value }
    foreach ($p in $t.회사자료.PSObject.Properties) { $move[$p.Name] = Join-HabiPath $top.회사자료 $p.Value }
    foreach ($p in $t.내설정.PSObject.Properties) { $move[$p.Name] = Join-HabiPath $top.내설정 $p.Value }
    foreach ($p in $t.하비프로그램.PSObject.Properties) { $move[$p.Name] = Join-HabiPath $top.하비프로그램 $p.Value }
    foreach ($f in $t.기능.PSObject.Properties) {
        $id = $f.Name; $dir = $f.Value.폴더
        $move["이름.$id"] = $dir
        $box["$id.회사"] = Join-HabiPath $top.회사자료 $dir; $box["$id.내설정"] = Join-HabiPath $top.내설정 $dir
        foreach ($p in $f.Value.회사자료.PSObject.Properties) { $move["$id.$($p.Name)"] = Join-HabiPath $box["$id.회사"] $p.Value }
        foreach ($p in $f.Value.내설정.PSObject.Properties) { $move["$id.$($p.Name)"] = Join-HabiPath $box["$id.내설정"] $p.Value }
    }
    foreach ($p in $t.기능결과틀.PSObject.Properties) { $move["결과.$($p.Name)"] = $p.Value }   # 결과 폴더 안 이름(경로 아님, 결정 183)
    @{ 옮길것 = $move; 담는폴더 = $box }
}

function Get-HabiPaths([string]$Root) {
    $r = Find-HabiRoot $Root; $rel = Get-HabiRel; $P = [ordered]@{ '뿌리' = $r }
    foreach ($m in $rel.담는폴더, $rel.옮길것) { foreach ($k in $m.Keys) { $P[$k] = if ($k -like '이름.*' -or $k -like '결과.*') { $m[$k] } else { Join-HabiPath $r $m[$k] } } }
    $P
}

# 행사 폴더 안 기능 폴더: Get-HabiEventDir $P '<행사 폴더 이름>' '안내문'
function Get-HabiEventDir($P, [string]$EventName, [string]$Feature) { $e = Join-HabiPath $P['행사별작업'] $EventName; if ($Feature) { Join-HabiPath $e $P["이름.$Feature"] } else { $e } }

# 행사 결과 폴더 안 틀(대표 결정 183·184): 맨 위엔 최신 판 하나, 옛 판은 {결과.이전판}, 하비가 만든 나머지는 {결과.작업} 아래
function Get-HabiResultDirs([string]$F) { $r = [ordered]@{ '결과' = $F }; foreach ($p in (Get-HabiTable).기능결과틀.PSObject.Properties) { $r[$p.Name] = Join-HabiPath $F $p.Value }; $r }
# 틀 안 파일·폴더(이전 판·하비 작업 파일 아래)에서 결과 폴더를 찾는다. 틀 밖이면 $null
function Find-HabiResultRoot([string]$Path) {
    $T = (Get-HabiTable).기능결과틀; $tops = @($T.이전판, $T.작업); $x = $Path
    for ($i = 0; $x -and $i -lt 4; $i++) { if ((Split-Path $x -Leaf) -in $tops) { return (Split-Path $x -Parent) }; $x = Split-Path $x -Parent }
    $null
}
function Get-HabiPptVersion([string]$Name) { if ($Name -match '_v(\d+)\.pptx$') { [int]$Matches[1] } else { -1 } }
# 맨 위의 판 파일(_v<n>.pptx)을 {결과.이전판}으로 옮긴다. $Keep은 남김. 열려 있거나 같은 이름이 이미 있어 못 옮긴 이름을 돌려준다(다음에 다시)
function Move-HabiOldPpt([string]$F, [string]$Keep) {
    $to = (Get-HabiResultDirs $F)['이전판']
    foreach ($x in @(Get-ChildItem -LiteralPath $F -File -Filter '*.pptx' | Where-Object { $_.Name -ne $Keep -and $_.Name -notlike '~$*' -and (Get-HabiPptVersion $_.Name) -ge 0 })) {
        New-Item -ItemType Directory -Force $to | Out-Null; $d = Join-Path $to $x.Name
        if (Test-Path -LiteralPath $d) { $x.Name; continue }
        try { Move-Item -LiteralPath $x.FullName $d -ErrorAction Stop } catch { $x.Name }
    }
}

# 지침(md)의 {열쇠}를 실제 경로로(사용법.md 복사 때). 모르는 열쇠는 그대로 둔다
function Expand-HabiText([string]$Text, $P) { [regex]::Replace($Text, '\{([^{}\r\n]+)\}', { param($m) $k = $m.Groups[1].Value; if ($P.Contains($k)) { $P[$k] } else { $m.Value } }) }

# C:\HABI\CLAUDE.md의 '하비 폴더 표': 지침의 {열쇠}가 가리키는 실제 경로(설치·업데이트가 다시 씀)
function Format-HabiTable($P) {
    @('## 하비 폴더 표 (설치·업데이트가 경로표.json으로 만듦, 직접 고치지 않음)', '', '하비 지침(에이전트·스킬)에 나오는 `{열쇠}`는 아래 실제 경로다. `<행사 폴더>` = `{행사별작업}\<YYMM 행사명 지역>`.', '', '| 열쇠 | 실제 경로 |', '|---|---|') +
    @(foreach ($k in $P.Keys) { if ($k -ne '뿌리') { "| {$k} | $($P[$k]) |" } })
}
