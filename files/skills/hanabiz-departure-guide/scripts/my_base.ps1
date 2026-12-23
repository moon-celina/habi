# 내 기본 안내문 (대표 결정 168~170, 114를 합침). 팀원마다 '늘 넣을 장과 순서'를 {안내문.내기본안내문} 하나에 둔다.
#   my_base.ps1 -Status            지금 쓰는 구성(없으면 회사 기본) + 회사 디자인이 바뀌었으면 '[물어볼 것]' 한 줄
#   my_base.ps1 -Default           회사 기본 장 목록(기본 n) + 추가 페이지 목록(추가 n). 말로 고칠 때 이 이름으로 md를 쓴다
#   my_base.ps1 -Save "기본 1,기본 3,추가 10,기본 12"   말로 정한 장 순서를 저장(버튼 확인 뒤). 앞의 것은 백업, 디자인·양식 파일 줄은 그대로
#   my_base.ps1 -Import <pptx> [-Name <이름>]   직접 고친 PPT를 내 양식으로: {안내문.내양식}\<yyMMdd>_<이름>.pptx로 복사, 목차 줄 이름을 그 파일 장 번호에 맞추고, 장 목록을 md에
#   my_base.ps1 -Ack               회사 디자인이 바뀌었다는 질문을 한 번 했음(다시 안 물음, 내 양식은 그대로)
#   my_base.ps1 -UseCompanyDesign  내 장 구성은 그대로, 디자인만 회사 새 판으로(양식 n → 같은 이름의 기본 n·추가 n, 없는 장만 양식 파일에서)
#   my_base.ps1 -Reset             '회사 기본으로 돌려줘': md·내양식\을 {안내문.내기본_백업}\<yyMMdd_HHmm>\ 로 옮김
#   my_base.ps1 -Restore [-From <백업 폴더 이름>]   백업에서 되살림(없으면 가장 최근). 지금 것은 먼저 백업
#   my_base.ps1 -Backups           백업 목록
# 업데이트·지우기는 이 파일들을 건드리지 않는다(update.ps1·uninstall.ps1은 정해진 파일만 다룸, 시험_업데이트가 확인).
param([switch]$Status, [switch]$Default, [string]$Save, [string]$Import, [string]$Name, [switch]$Ack, [switch]$UseCompanyDesign, [switch]$Reset, [switch]$Restore, [string]$From, [switch]$Backups)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$skill = Split-Path $PSScriptRoot -Parent
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$md = $HB['안내문.내기본안내문']; $formDir = $HB['안내문.내양식']; $bakRoot = $HB['안내문.내기본_백업']
New-Item -ItemType Directory -Force $HB['안내문.내설정'] | Out-Null
$company = Join-Path $skill 'template\안내문_템플릿.pptx'; $addFile = Join-Path $skill 'template\추가 페이지\추가 페이지.pptx'
$utf8 = New-Object Text.UTF8Encoding $true

# pptx 장 순서대로 [번호, 장 이름, 슬라이드 xml 경로]. 장 이름 = 장윗제목(방문 기관 등) > 장제목, 없으면 표지·뒤표지
function Get-Chapters($pptx) {
    $z = [IO.Compression.ZipFile]::OpenRead($pptx)
    try {
        $read = { param($n) $e = $z.GetEntry($n); $r = New-Object IO.StreamReader($e.Open()); try { [xml]$r.ReadToEnd() } finally { $r.Close() } }
        $pres = & $read 'ppt/presentation.xml'; $rels = & $read 'ppt/_rels/presentation.xml.rels'
        $target = @{}; foreach ($r in $rels.Relationships.Relationship) { $target[$r.Id] = 'ppt/' + $r.Target }
        $ids = @($pres.presentation.sldIdLst.sldId); $out = @(); $i = 0
        foreach ($s in $ids) {
            $i++; $path = $target[$s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')]
            $x = & $read $path; $ns = New-Object Xml.XmlNamespaceManager $x.NameTable
            $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main'); $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
            $txt = { param($nm) $sp = $x.SelectSingleNode("//p:sp[p:nvSpPr/p:cNvPr/@name='$nm']", $ns); if ($sp) { ((@($sp.SelectNodes('.//a:t', $ns)) | ForEach-Object { $_.InnerText }) -join '').Trim() } }
            $t = & $txt '장윗제목'; if (-not $t) { $t = & $txt '장제목' }
            if ($t -eq 'Contents') { $t = '목차' }
            if (-not $t) { $t = if (& $txt '행사명') { '표지' } elseif ($i -eq $ids.Count) { '뒤표지' } else { '(제목 없음)' } }
            $out += , @($i, $t, $path)
        }
        , $out
    } finally { $z.Dispose() }
}
function Hash12($f) { (Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash.Substring(0, 12) }
function Read-Md { if (Test-Path -LiteralPath $md) { @(Get-Content -LiteralPath $md -Encoding UTF8) } else { @() } }
function Md-Value($lines, $key) { foreach ($l in $lines) { if ($l -match "^- ${key}:\s*(.*)$") { return $Matches[1].Trim() } }; '' }
function Write-Md($form, $design, $chapters) {
    $l = @('# 내 기본 안내문', '', '하비가 안내문을 만들 때 이 장과 순서를 기본으로 씁니다. 하비에게 말로 고치거나("내 기본에 골프장 장 넣어줘"), 이 파일을 직접 고쳐도 됩니다.',
        '쪽 수는 늘 4의 배수로 맞춥니다(모자라면 뒤표지 앞에 MEMO). 업데이트·지우기는 이 파일을 건드리지 않습니다.', '',
        "- 디자인: $design", "- 양식 파일: $(if ($form) { $form } else { '없음' })", "- 회사 템플릿: $(Hash12 $company)", "- 바꾼 날: $(Get-Date -Format 'yyyy-MM-dd')", '',
        "## 장 순서 ('기본 n' = 회사 기본 템플릿 n장, '추가 n' = 추가 페이지 n장, '양식 n' = 내 양식 파일 n장)")
    $k = 0; foreach ($c in $chapters) { $k++; $l += "$k. $c" }
    [IO.File]::WriteAllLines($md, [string[]]$l, $utf8)
}
function Backup-Now {
    if (-not (Test-Path -LiteralPath $md) -and -not (Test-Path $formDir)) { return $null }
    $d = Join-Path $bakRoot (Get-Date -Format 'yyMMdd_HHmmss'); New-Item -ItemType Directory -Force $d | Out-Null
    if (Test-Path -LiteralPath $md) { Copy-Item -LiteralPath $md $d }
    if (Test-Path $formDir) { Copy-Item $formDir $d -Recurse }
    $d
}

if ($Default) {
    '회사 기본 템플릿 (기본 n):'; foreach ($c in (Get-Chapters $company)) { "  기본 $($c[0]) $($c[1])" }
    '추가 페이지 (추가 n):'; foreach ($c in (Get-Chapters $addFile)) { "  추가 $($c[0]) $($c[1])" }
    exit 0
}
if ($Backups) { if (Test-Path $bakRoot) { Get-ChildItem $bakRoot -Directory | Sort-Object Name | ForEach-Object { $_.Name } } else { '백업 없음' }; exit 0 }

if ($Status) {
    $l = Read-Md
    if (-not $l.Count) { '내 기본 안내문 없음: 회사 기본 구성으로 만듭니다(my_base.ps1 -Default).'; exit 0 }
    $l | Where-Object { $_ -match '^- |^\d+\. ' }
    $form = Md-Value $l '양식 파일'
    if ((Md-Value $l '디자인') -eq '내 양식' -and $form -ne '없음' -and (Md-Value $l '회사 템플릿') -ne (Hash12 $company)) { '[물어볼 것] 회사 디자인이 바뀌었어요. 내 장 구성으로 새 디자인을 만들까요? (예 → -UseCompanyDesign / 아니오 → -Ack)' }
    if ($form -ne '없음' -and $form -and -not (Test-Path -LiteralPath $form)) { "[확인] 양식 파일이 없습니다: $form" }
    exit 0
}

if ($Import) {
    if (-not (Test-Path -LiteralPath $Import) -or [IO.Path]::GetExtension($Import) -ne '.pptx') { throw "pptx 파일을 찾지 못했습니다: $Import" }
    $nm = if ($Name) { $Name } else { [IO.Path]::GetFileNameWithoutExtension($Import) }
    $nm = ($nm -replace '[\\/:*?"<>|]', '_').Trim()
    $bak = Backup-Now
    New-Item -ItemType Directory -Force $formDir | Out-Null
    $dst = Join-Path $formDir ("{0}_{1}.pptx" -f (Get-Date -Format 'yyMMdd'), $nm); $n = 2
    while (Test-Path -LiteralPath $dst) { $dst = Join-Path $formDir ("{0}_{1}_{2}.pptx" -f (Get-Date -Format 'yyMMdd'), $nm, $n); $n++ }
    Copy-Item -LiteralPath $Import $dst
    # 목차 줄 이름(목차_<회사 기본 장 번호>)을 이 양식의 장 번호로. 같은 이름의 장이 없으면 목차_빠짐_<n>(만들 때 지워짐). 추가·지역 줄은 그대로
    $mine = Get-Chapters $dst; $comp = Get-Chapters $company
    $titleAt = @{}; foreach ($c in $comp) { $titleAt["$($c[0])"] = $c[1] }
    $z = [IO.Compression.ZipFile]::Open($dst, 'Update')
    try {
        foreach ($c in $mine) {
            $e = $z.GetEntry($c[2]); $r = New-Object IO.StreamReader($e.Open()); $x = $r.ReadToEnd(); $r.Close()
            if ($x -notmatch 'name="목차_\d+"') { continue }
            $y = [regex]::Replace($x, 'name="목차_(\d+)"', {
                param($m) $t = $titleAt[$m.Groups[1].Value]
                $hit = @($mine | Where-Object { $t -and $_[1] -eq $t } | Select-Object -First 1)
                if ($hit.Count) { "name=""목차_$($hit[0][0])""" } else { "name=""목차_빠짐_$($m.Groups[1].Value)""" } })
            $e.Delete(); $w = New-Object IO.StreamWriter($z.CreateEntry($c[2]).Open(), (New-Object Text.UTF8Encoding $false)); $w.Write($y); $w.Close()
        }
    } finally { $z.Dispose() }
    Write-Md $dst '내 양식' @(foreach ($c in $mine) { "양식 $($c[0]) $($c[1])" })
    "내 양식으로 저장: $dst ($($mine.Count)장)"; foreach ($c in $mine) { "  양식 $($c[0]) $($c[1])" }
    if ($bak) { "앞의 내 기본은 백업: $bak" }
    exit 0
}

if ($Save) {
    $l = Read-Md; $form = Md-Value $l '양식 파일'; if ($form -eq '없음') { $form = '' }
    $design = if ((Md-Value $l '디자인')) { Md-Value $l '디자인' } else { '회사 기본' }
    $names = @{ '기본' = (Get-Chapters $company); '추가' = (Get-Chapters $addFile); '양식' = $(if ($form -and (Test-Path -LiteralPath $form)) { Get-Chapters $form } else { @() }) }
    $ch = foreach ($s in ($Save -split '[,\r\n]+' | Where-Object { $_.Trim() })) {
        if ($s.Trim() -notmatch '^(기본|추가|양식)\s*(\d+)') { throw "장 이름을 알 수 없습니다: '$s' (예: 기본 3, 추가 10)" }
        $hit = @($names[$Matches[1]] | Where-Object { "$($_[0])" -eq $Matches[2] } | Select-Object -First 1)
        if (-not $hit.Count) { throw "$($Matches[1]) $($Matches[2]) 장이 없습니다." }
        "$($Matches[1]) $($Matches[2]) $($hit[0][1])"
    }
    $bak = Backup-Now
    Write-Md $form $design @($ch)
    "내 기본 안내문을 저장했습니다 ($(@($ch).Count)장$(if (@($ch).Count % 4) { ", 만들 때 MEMO $(4 - @($ch).Count % 4)쪽이 더해집니다" })):"; $ch
    if ($bak) { "앞의 것은 백업: $bak" }
    exit 0
}

if ($Ack) { $l = Read-Md; if (-not $l.Count) { exit 0 }; $l = $l | ForEach-Object { if ($_ -match '^- 회사 템플릿:') { "- 회사 템플릿: $(Hash12 $company)" } else { $_ } }; [IO.File]::WriteAllLines($md, [string[]]$l, $utf8); '알겠습니다. 내 양식 디자인을 그대로 씁니다.'; exit 0 }

if ($UseCompanyDesign) {
    $l = Read-Md; if (-not $l.Count) { throw '내 기본 안내문이 없습니다.' }
    $form = Md-Value $l '양식 파일'
    $comp = Get-Chapters $company; $add = Get-Chapters $addFile
    $bak = Backup-Now
    $ch = foreach ($x in $l) {
        if ($x -notmatch '^\d+\.\s+(기본|추가|양식)\s+(\d+)\s+(.+)$') { continue }
        if ($Matches[1] -ne '양식') { "$($Matches[1]) $($Matches[2]) $($Matches[3])"; continue }
        $t = $Matches[3].Trim(); $c = @($comp | Where-Object { $_[1] -eq $t } | Select-Object -First 1); $a = @($add | Where-Object { $_[1] -eq $t } | Select-Object -First 1)
        if ($c.Count) { "기본 $($c[0][0]) $t" } elseif ($a.Count) { "추가 $($a[0][0]) $t" } else { "양식 $($Matches[2]) $t" }
    }
    Write-Md $form '회사 기본' @($ch)
    '디자인을 회사 새 판으로 바꿨습니다. 장 순서:'; $ch
    if ($bak) { "앞의 것은 백업: $bak" }
    exit 0
}

if ($Reset) {
    $bak = Backup-Now
    if (-not $bak) { '이미 회사 기본 구성입니다.'; exit 0 }
    if (Test-Path -LiteralPath $md) { Remove-Item -LiteralPath $md -Force }
    if (Test-Path $formDir) { Remove-Item $formDir -Recurse -Force }   # 백업 폴더에 사본이 있다
    "회사 기본 구성으로 되돌렸습니다. 지난 내 기본은 여기 있습니다: $bak (되살리기: '내 기본 되살려줘')"
    exit 0
}

if ($Restore) {
    if (-not (Test-Path $bakRoot)) { throw '백업이 없습니다.' }
    $src = if ($From) { Join-Path $bakRoot $From } else { (Get-ChildItem $bakRoot -Directory | Sort-Object Name | Select-Object -Last 1).FullName }
    if (-not $src -or -not (Test-Path $src)) { throw "백업을 찾지 못했습니다: $From" }
    $bak = Backup-Now
    if (Test-Path -LiteralPath $md) { Remove-Item -LiteralPath $md -Force }
    if (Test-Path $formDir) { Remove-Item $formDir -Recurse -Force }
    if (Test-Path (Join-Path $src (Split-Path $md -Leaf))) { Copy-Item (Join-Path $src (Split-Path $md -Leaf)) $md }
    if (Test-Path (Join-Path $src (Split-Path $formDir -Leaf))) { Copy-Item (Join-Path $src (Split-Path $formDir -Leaf)) $formDir -Recurse }
    "되살렸습니다: $(Split-Path $src -Leaf)$(if ($bak) { " (되살리기 전 것은 $bak)" })"
    exit 0
}
'사용법: my_base.ps1 -Status | -Default | -Save "기본 1,추가 10,..." | -Import <pptx> [-Name 이름] | -Ack | -UseCompanyDesign | -Reset | -Restore [-From 폴더] | -Backups'
