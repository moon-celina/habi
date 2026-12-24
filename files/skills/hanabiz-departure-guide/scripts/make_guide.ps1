# 출발전 안내문 PPT 만들기 (PowerPoint를 화면 없이 써서 템플릿을 채운다. 파이썬 필요 없음)
#   만들기:   make_guide.ps1 -Spec "<내용.json>"
#   템플릿 지도: make_guide.ps1 -Map            (템플릿을 바꿔 끼운 뒤 한 번. 지역별 페이지 지도도 같이 만든다)
#   PNG만:    make_guide.ps1 -Png "<만든.pptx>"
#   판 되돌리기: make_guide.ps1 -Restore "<결과 폴더>" -Version 2   ({결과.이전판}의 v2를 맨 위로, 지금 맨 위 판은 {결과.이전판}으로)
# 내용.json 모양은 SKILL.md "4단계" 참고.
# 다른 디자인 양식(결정 197): scripts\양식준비.ps1로 만든 사본(도형 이름 양식_<장>_<n>_<종류>)을 template으로 쓰면 '양식 길'. 장은 from, 양식에 없는 장은 {"layout": …},
#   바꾸지 않은 양식 글·사진·연락처는 점검에서 잡는다(keep에 적은 것만 그대로 둠). MEMO는 그 양식의 레이아웃으로 만든다.
# 결과 폴더 틀(결정 183·184): 맨 위엔 최신 판 pptx 하나, 옛 판은 {결과.이전판}, 내용·미리보기(PNG)·사진·기록은 {결과.작업} 아래(경로표.json '기능결과틀')
param([string]$Spec, [switch]$Map, [string]$Png, [string]$Template, [string]$Restore, [int]$Version)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$skill = Split-Path $PSScriptRoot -Parent
$defaultTemplate = Join-Path $skill 'template\안내문_템플릿.pptx'
$regDir = Join-Path $skill 'template\지역별 페이지'   # 지역별 페이지(결정 106): <지역>.pptx + <지역>.json(자동으로 붙는 장·목차 글)
$addFile = Join-Path $skill 'template\추가 페이지\추가 페이지.pptx'   # 추가 페이지(결정 164·166): 기본 템플릿에 없는 장. 내용.json {"add": n}
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$mapOnlyTemplate = $Map -and $Template   # -Map -Template <파일>: 그 파일 지도만 옆에 만든다
if (-not $Template) { $Template = $defaultTemplate }
# 기록은 결과 폴더의 {결과.기록}에 남긴다(스킬 폴더에는 아무것도 만들지 않는다). 결과 폴더를 모를 때(-Map, 내용 파일 오류)는 {기록}
$logDir = $HB['기록']
$specErr = $null; $resRoot = $null
# 결과 폴더: 틀 안({결과.이전판}·{결과.작업} 아래)이면 그 위, 아니면 그 폴더(판 19까지 한 폴더에 모아 둔 것)
function Get-ResultRoot($dir) { $r = Find-HabiResultRoot $dir; if ($r) { $r } else { $dir } }
function Get-PreviewDir($ppt) { $v = Get-HabiPptVersion (Split-Path $ppt -Leaf); Join-Path (Get-HabiResultDirs (Get-ResultRoot (Split-Path $ppt -Parent)))['미리보기'] $(if ($v -ge 0) { "v$v" } else { [IO.Path]::GetFileNameWithoutExtension($ppt) }) }
if ($Png) { if (Test-Path $Png) { $Png = (Resolve-Path $Png).Path; $logDir = (Get-HabiResultDirs (Get-ResultRoot (Split-Path $Png -Parent)))['기록'] } }   # 전체 경로로 바꿔야 PNG 폴더가 결과 폴더 안에 생긴다
elseif ($Restore) { if (Test-Path -LiteralPath $Restore) { $rp = (Resolve-Path -LiteralPath $Restore).Path; if (Test-Path -LiteralPath $rp -PathType Leaf) { $rp = Split-Path $rp -Parent }; $resRoot = Get-ResultRoot $rp; $logDir = (Get-HabiResultDirs $resRoot)['기록'] } }
elseif ($Spec) {
    try {
        $specRaw = Get-Content $Spec -Raw -Encoding UTF8; $cfg = $specRaw | ConvertFrom-Json
        if ($cfg.template) { $Template = $cfg.template }
        $specDir = Split-Path (Resolve-Path $Spec).Path -Parent
        $outPath = [Environment]::ExpandEnvironmentVariables($cfg.output)
        if (-not [IO.Path]::IsPathRooted($outPath)) { $outPath = Join-Path (Get-ResultRoot $specDir) $outPath }   # 파일 이름만 쓰면 결과 폴더 맨 위에(내용.json은 {결과.내용}에 있어도)
        $outPath = [IO.Path]::GetFullPath($outPath); $resRoot = Split-Path $outPath -Parent
        # 원본 지키기(결정 127): 사용자가 준 파일을 둔 원본\ 폴더 안에는 결과도 기록도 만들지 않는다
        if ($outPath -match ('\\' + [regex]::Escape($HB['이름.원본']) + '(\\|$)')) { $specErr = "원본 폴더에는 만들지 않습니다. output을 $($HB['이름.안내문'])\ 아래로 바꿔 주세요: $outPath" }
        else { $logDir = (Get-HabiResultDirs $resRoot)['기록'] }
    } catch { $specErr = "내용 파일을 읽지 못했습니다: $Spec ($($_.Exception.Message))" }
}
New-Item -ItemType Directory -Force $logDir | Out-Null
$logFile = Join-Path $logDir ("make_guide_{0}.log" -f (Get-Date -Format 'yyMMdd'))
function Log($m) { $line = "$(Get-Date -Format 'HH:mm:ss') $m"; Write-Host $m; Add-Content $logFile $line -Encoding UTF8 }
if ($Png -and -not (Test-Path $Png)) { Log "오류: PNG로 만들 파일이 없습니다: $Png"; exit 1 }
# 판 되돌리기(결정 183): "v2로 되돌려줘" → {결과.이전판}의 v2를 맨 위로, 지금 맨 위 판은 {결과.이전판}으로. 아무것도 지우지 않는다
if ($Restore) {
    if (-not $resRoot) { Log "오류: 결과 폴더가 없습니다: $Restore"; exit 1 }
    if ($Version -lt 1) { Log '오류: 되돌릴 판 번호를 -Version 2 처럼 적어 주세요.'; exit 1 }
    $R = Get-HabiResultDirs $resRoot
    if (@(Get-ChildItem -LiteralPath $resRoot -File -Filter '*.pptx' | Where-Object { (Get-HabiPptVersion $_.Name) -eq $Version }).Count) { Log "이미 맨 위가 v$Version 입니다: $resRoot"; exit 0 }
    $pick = @(Get-ChildItem -LiteralPath $R['이전판'] -File -Filter '*.pptx' -ErrorAction SilentlyContinue | Where-Object { (Get-HabiPptVersion $_.Name) -eq $Version } | Sort-Object LastWriteTime) | Select-Object -Last 1
    if (-not $pick) { Log "오류: $($R['이전판'])\ 에 v$Version 파일이 없습니다."; exit 1 }
    $left = @(Move-HabiOldPpt $resRoot $pick.Name)
    if ($left.Count) { Log "오류: 맨 위 판을 $($R['이전판'])\ 으로 옮기지 못했습니다. PowerPoint에서 열려 있으면 닫고 다시 해 주세요: $($left -join ', ')"; exit 1 }
    try { Move-Item -LiteralPath $pick.FullName (Join-Path $resRoot $pick.Name) -ErrorAction Stop } catch { Log "오류: v$Version 을 맨 위로 옮기지 못했습니다(열려 있음?): $($_.Exception.Message)"; exit 1 }
    Log "되돌림: 맨 위 = $(Join-Path $resRoot $pick.Name) (다른 판은 $($R['이전판'])\)"; exit 0
}
if ($specErr) { Log "오류: $specErr"; exit 1 }
# 글 넣기: **굵게** 표시가 있으면 표시를 빼고 그 부분만 굵게(나머지는 보통 굵기). 표시가 없으면 글만 바꾸고 템플릿 굵기 그대로
# -Purple: 굵은 곳을 보라 #7030A0으로도(글 상자 강조, 결정 62·R49). 표(일정표 관광지 이름 R64)는 굵게만
function Set-Rich($tr, [string]$s, [switch]$Purple) {
    $s = $s -replace "`r?`n", "`r"
    # 템플릿 줄이 '시각<탭>글'이고 두 부분 글꼴이 다르면(일정표: SemiBold / Medium) 새 글에도 그대로 둔다. 안 그러면 글 전체가 첫 글꼴(SemiBold)이 되어 굵은 관광지 이름이 안 보임(R64)
    $headFont = $null; $p1 = $tr.Paragraphs(1)
    if ($p1.Runs().Count -ge 2 -and $p1.Runs(1).Text.EndsWith("`t") -and $p1.Runs(1).Font.NameFarEast -ne $p1.Runs(2).Font.NameFarEast) { $headFont = $p1.Runs(1).Font.NameFarEast; $bodyFont = $p1.Runs(2).Font.NameFarEast }
    if ($s -notmatch '\*\*') { $tr.Text = $s; if ($headFont) { Set-TabFonts $tr $headFont $bodyFont }; return }
    $plain = New-Object Text.StringBuilder; $spans = @(); $bold = $false
    foreach ($part in ($s -split '\*\*')) { if ($bold -and $part.Length) { $spans += , @(($plain.Length + 1), $part.Length) }; [void]$plain.Append($part); $bold = -not $bold }
    $tr.Text = $plain.ToString(); $tr.Font.Bold = 0
    if ($headFont) { Set-TabFonts $tr $headFont $bodyFont }
    foreach ($sp in $spans) {
        $f = $tr.Characters($sp[0], $sp[1]).Font; $f.Bold = -1; if ($Purple) { $f.Color.RGB = 0xA03070 }   # PowerPoint RGB는 BGR 순서: #7030A0
        if ($f.NameFarEast -match '^Pretendard( (Thin|ExtraLight|Light|Regular|Medium|SemiBold))?$') { $f.Name = 'Pretendard Bold'; $f.NameFarEast = 'Pretendard Bold' }   # 굵기마다 글꼴 이름이 따로라 '굵게'만으로는 거의 안 굵어짐(템플릿 호텔 강조도 Pretendard Bold)
    }
}
function Set-TabFonts($tr, $head, $body) {
    $tr.Font.Name = $body; $tr.Font.NameFarEast = $body   # 한글은 NameFarEast 글꼴로 그려짐
    for ($i = 1; $i -le $tr.Paragraphs().Count; $i++) { $pg = $tr.Paragraphs($i); $k = $pg.Text.IndexOf("`t"); if ($k -ge 0) { $f = $pg.Characters(1, $k + 1).Font; $f.Name = $head; $f.NameFarEast = $head } }
}

# PowerPoint 열기: 사용자가 이미 켜 둔 PowerPoint는 끄지 않는다. 이 스크립트가 띄운 것만 끈다.
$before = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id)
$app = $null
for ($try = 1; -not $app; $try++) {   # PowerPoint가 막 켜지는 중이면 "Call was rejected"가 나니 5초씩 기다렸다 다시 연다(최대 1분)
    try { $app = New-Object -ComObject PowerPoint.Application }
    catch {
        if ($try -lt 12 -and $_.Exception.Message -match '80010001|RPC_E_CALL_REJECTED') { Start-Sleep 5; continue }
        # 80080005: 컴퓨터를 켜고 처음 열 때 PowerPoint가 늦게 떠서 실패하기도 한다. 반쯤 뜬 것을 정리하고 다시 연다
        if ($try -lt 4 -and $_.Exception.Message -match '80080005|CO_E_SERVER_EXEC_FAILURE') { foreach ($id in @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $_ -notin $before })) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }; Start-Sleep 5; continue }
        # 실패해도 이 스크립트가 띄운 PowerPoint는 남기지 않는다(남으면 다음 실행이 계속 거절당함)
        foreach ($id in @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $_ -notin $before })) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
        Log "오류: PowerPoint를 열 수 없습니다. PowerPoint가 설치되어 있는지 확인하세요. ($($_.Exception.Message))"; exit 2
    }
}
$mine = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $_ -notin $before })
function Close-PowerPoint { if ($mine.Count) { try { $app.Quit() } catch {}; Start-Sleep 1; foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue } } }

function Find-Pic([string]$v) {   # 그림 칸 경로 찾기(결정 215): 경로를 먼저 찾고, 있는지는 부르는 쪽이 본다. 이름만 → {로고} 먼저, 짧은 경로 → 지금 폴더·결과 폴더·작업 폴더·{안내문.그림}
    if ([IO.Path]::IsPathRooted($v)) { return $v }
    $bases = @(); if ($v -notmatch '[\\/]') { $bases += $HB['로고'] } elseif (Test-Path -LiteralPath $v) { return (Resolve-Path -LiteralPath $v).Path }
    if ($resRoot) { $bases += $resRoot, (Get-HabiResultDirs $resRoot)['작업'], (Get-HabiResultDirs $resRoot)['사진'] }; $bases += $HB['안내문.그림']
    foreach ($b in $bases) { if ($b) { $g = Join-Path $b $v; if (Test-Path -LiteralPath $g) { return $g } } }
    if ($v -notmatch '[\\/]') { Join-Path $HB['로고'] $v } else { $v }   # 못 찾음: 알림·오류 글에 보일 경로
}
function Shape-Text($sh) {
    if ($sh.HasTable) { $t = $sh.Table; $rows = for ($r = 1; $r -le $t.Rows.Count; $r++) { (@(for ($c = 1; $c -le $t.Columns.Count; $c++) { $t.Cell($r, $c).Shape.TextFrame.TextRange.Text }) -join ' | ') -replace "[`r`v]", ' / ' }; return "TABLE $($t.Rows.Count)x$($t.Columns.Count): " + ($rows -join ' // ') }
    if ($sh.Type -eq 6) { return 'GROUP: ' + (@(foreach ($g in $sh.GroupItems) { if ($g.HasTextFrame -and $g.TextFrame.HasText) { $g.TextFrame.TextRange.Text } }) -join ' ; ') -replace "[`r`v]", ' / ' }
    if ($sh.HasTextFrame -and $sh.TextFrame.HasText) { return $sh.TextFrame.TextRange.Text -replace "[`r`v]", ' / ' }
    if ($sh.Type -eq 14 -and $sh.PlaceholderFormat.ContainedType -eq 1 -and $sh.PlaceholderFormat.Type -eq 18) { return '(사진 빈칸)' }
    ''
}

function Export-Png($pres, $dir) {
    New-Item -ItemType Directory -Force $dir | Out-Null
    $ratio = $pres.PageSetup.SlideHeight / $pres.PageSetup.SlideWidth   # 회사 템플릿(A5 세로)은 1240x1754 그대로, 다른 양식(결정 197)은 그 쪽 비율로
    $ew = 1240; $eh = 1754; if ([Math]::Abs($ratio - 1754 / 1240) -gt 0.03) { if ($ratio -lt 1) { $ew = 1754 }; $eh = [int]($ew * $ratio) }
    $files = foreach ($s in $pres.Slides) { $f = Join-Path $dir ('{0:D2}.png' -f $s.SlideIndex); $s.Export($f, 'PNG', $ew, $eh); $f }
    # 모아보기: 15쪽씩 한 장(모아보기_01-15.png, 16-30 …). 끝에 8쪽 미만이 남으면 앞 장에 붙인다(52쪽 → 01-15, 16-30, 31-52)
    Add-Type -AssemblyName System.Drawing
    $files = @($files); $n = $files.Count; $starts = @(for ($a = 0; $a -lt $n; $a += 15) { $a })
    if ($starts.Count -gt 1 -and $n - $starts[-1] -lt 8) { $starts = $starts[0..($starts.Count - 2)] }
    $font = New-Object Drawing.Font 'Malgun Gothic', 12; $cols = 5; $tw = 300; $th = [int](300 * $eh / $ew); $sheets = @()
    for ($k = 0; $k -lt $starts.Count; $k++) {
        $a = $starts[$k]; $b = if ($k + 1 -lt $starts.Count) { $starts[$k + 1] - 1 } else { $n - 1 }
        $rowsN = [Math]::Ceiling(($b - $a + 1) / $cols)
        $bmp = New-Object Drawing.Bitmap ($cols * ($tw + 10) + 10), ($rowsN * ($th + 30) + 10)
        $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::FromArgb(230, 230, 230)); $g.InterpolationMode = 'HighQualityBicubic'
        for ($i = $a; $i -le $b; $i++) {
            $x = 10 + (($i - $a) % $cols) * ($tw + 10); $y = 10 + [Math]::Floor(($i - $a) / $cols) * ($th + 30)
            $im = [Drawing.Image]::FromFile($files[$i]); $g.DrawImage($im, $x, $y + 20, $tw, $th); $im.Dispose()
            $g.DrawString(('{0}쪽' -f ($i + 1)), $font, [Drawing.Brushes]::Black, $x, $y)
        }
        $name = '모아보기_{0:D2}-{1:D2}.png' -f ($a + 1), ($b + 1); $sheets += $name
        $bmp.Save((Join-Path $dir $name), [Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $bmp.Dispose()
    }
    Log "PNG ${n}장 + $($sheets -join ', ') -> $dir"
}

# 자기 점검: "[ X 휴대 ]"처럼 [ 다음에 빈칸이 있는 것은 디자인 표시라 자리표시로 보지 않는다
# 자기 점검: 남은 자리표시·지울 표시·9pt 미만 글자·넘친 글·빈 사진 칸
function Check-Deck($pres) {
    $issues = New-Object Collections.ArrayList
    $H = $pres.PageSetup.SlideHeight
    foreach ($s in $pres.Slides) {
        $no = $s.SlideIndex
        $list = New-Object Collections.ArrayList
        foreach ($sh in $s.Shapes) { if ($sh.Type -eq 6) { foreach ($g in $sh.GroupItems) { [void]$list.Add($g) } } else { [void]$list.Add($sh) } }
        # 바탕(레이아웃·마스터)에 찍힌 글도 쪽에 보인다. 자리표시 틀(14)은 안 보이니 뺀다
        foreach ($b in @($s.CustomLayout, $pres.SlideMaster)) { foreach ($sh in $b.Shapes) { if ($sh.Type -ne 14 -and $sh.HasTextFrame -and $sh.TextFrame.HasText -and $sh.TextFrame.TextRange.Text -match '\[(?! )[^\]]{1,90}\]|\{\{[^}]{1,40}\}\}') { [void]$issues.Add("${no}쪽 바탕: 자리표시가 남음 '$($Matches[0])' ($($sh.Name)) → 내용.json master로 채우기") } } }
        foreach ($sh in $list) {
            if ($sh.Name -match '쓸 때 지우기|확인 필요 표시') { [void]$issues.Add("${no}쪽: 지워야 할 표시가 남음 ($($sh.Name))"); continue }
            if ($sh.Type -eq 14 -and $sh.PlaceholderFormat.Type -eq 18 -and $sh.PlaceholderFormat.ContainedType -ne 13) { [void]$issues.Add("${no}쪽: 사진 빈칸 ($($sh.Name))"); continue }
            $ranges = @()
            if ($sh.HasTable) { $t = $sh.Table; for ($r = 1; $r -le $t.Rows.Count; $r++) { for ($c = 1; $c -le $t.Columns.Count; $c++) { $ranges += $t.Cell($r, $c).Shape.TextFrame.TextRange } } }
            elseif ($sh.HasTextFrame -and $sh.TextFrame.HasText) { $ranges += $sh.TextFrame.TextRange }
            foreach ($tr in $ranges) {
                $txt = $tr.Text
                if ($txt -match '\[(?! )[^\]]{1,90}\]|\{\{[^}]{1,40}\}\}') { [void]$issues.Add("${no}쪽: 자리표시가 남음 '$($Matches[0])' ($($sh.Name))") }
                if ($sh.Name -like '관광지*' -and $txt -match '\d\s*일차|\d{1,2}:\d{2}') { [void]$issues.Add("${no}쪽: 관광지 장에 방문 일자·시각 '$($Matches[0])' ($($sh.Name)) → 넣지 않는다(대표 결정 19)") }
                # 관광지 설명 4~5줄(R98). 첨부 양식 길(197)은 도형 이름이 양식_…로 바뀌어 여기 걸리지 않음
                if ($sh.Name -match '^관광지\d+_소개$') { $ln = 0; while ($tr.Lines($ln + 1, 1).Length -gt 0) { $ln++ }; if ($ln -lt 4 -or $ln -gt 5) { [void]$issues.Add("${no}쪽: 관광지 설명이 ${ln}줄 ($($sh.Name)) → 특징·볼거리·체험 포인트·알아 둘 점으로 4~5줄(R98·결정 202)") } }
                if ($txt -match '출발 전 공식 확인|확인 필요') { [void]$issues.Add("${no}쪽: '확인' 문구가 남음 ($($sh.Name))") }
                if ($txt -match '^\s*(사진|지도|그림|QR) 자리') { [void]$issues.Add("${no}쪽: 사진 칸이 비어 있음 ($($sh.Name)) → 사진_고르기.md 순서로 찾아 넣기. 사진_선정기준.md에 맞는 사진이 끝내 없으면 결과 알림에 '직접 넣을 사진 칸'으로 적기(R39·결정 200)") }
                if ($sh.Name -ne '쪽번호' -and $sh.Name -notlike '목차_*' -and $txt -match '\d+\s*쪽') { [void]$issues.Add("${no}쪽: 본문에 쪽 번호 '$($Matches[0])' ($($sh.Name)) → 쪽 번호 대신 장 이름으로 (대표 결정 112)") }
                foreach ($run in $tr.Runs()) { if ($sh.Name -like '*_STEP') { break }; if ($run.Text.Trim() -and $run.Font.Size -lt 9) { [void]$issues.Add("${no}쪽: 9pt보다 작은 글자 $($run.Font.Size)pt '$($run.Text.Trim())' ($($sh.Name))"); break } }
            }
            if (-not $sh.HasTable -and $sh.HasTextFrame -and $sh.TextFrame.HasText -and $sh.TextFrame2.AutoSize -eq 0) {
                $bh = $sh.TextFrame2.TextRange.BoundHeight
                if ($bh -gt $sh.Height + 3) { [void]$issues.Add("${no}쪽: 글이 상자를 넘침 ($($sh.Name), 글 높이 $([int]$bh) > 상자 $([int]$sh.Height))") }
            }
            if ($sh.Top + $sh.Height -gt $H - 22 -and $sh.Name -ne '쪽번호' -and $sh.Height -lt $H - 5) { if ($sh.HasTable -or $sh.Name -like '목차_*') { [void]$issues.Add("${no}쪽: 표·목차가 쪽 아래로 넘침 ($($sh.Name))") } }
        }
    }
    , $issues
}

try {
    if ($Map) {
      # 기본: 템플릿 → template\템플릿_지도.txt, 지역별 페이지 <지역>.pptx → 같은 폴더 <지역>_지도.txt.  -Template <파일>: 그 파일 옆 <이름>_지도.txt
      $jobs = New-Object Collections.ArrayList
      if ($mapOnlyTemplate) { [void]$jobs.Add(@($Template, (Join-Path (Split-Path $Template -Parent) ([IO.Path]::GetFileNameWithoutExtension($Template) + '_지도.txt')))) }
      else {
          [void]$jobs.Add(@($Template, (Join-Path $skill 'template\템플릿_지도.txt')))
          if (Test-Path $addFile) { [void]$jobs.Add(@($addFile, (Join-Path (Split-Path $addFile) '추가 페이지_지도.txt'))) }
          foreach ($f in @(Get-ChildItem $regDir -Filter *.pptx -ErrorAction SilentlyContinue)) { [void]$jobs.Add(@($f.FullName, (Join-Path $regDir ($f.BaseName + '_지도.txt')))) }
      }
      foreach ($job in $jobs) {
        $pres = $app.Presentations.Open($job[0], $true, $false, $false)
        $sb = New-Object Text.StringBuilder
        [void]$sb.AppendLine("# 템플릿 지도: $(Split-Path $job[0] -Leaf)  (만든 날 $(Get-Date -Format 'yyyy-MM-dd'))")
        [void]$sb.AppendLine("# 장 번호 = 내용.json의 from. 도형 이름 = text·tables·pictures·delete에 쓰는 이름. 위치는 (왼쪽,위,너비,높이) pt")
        [void]$sb.AppendLine("# 모든 쪽 바탕(마스터) 도형: " + ((@(foreach ($sh in $pres.SlideMaster.Shapes) { if ($sh.Type -ne 14) { $sh.Name + $(if ($sh.HasTextFrame -and $sh.TextFrame.HasText) { "='" + $sh.TextFrame.TextRange.Text + "'" }) } })) -join ', '))
        foreach ($s in $pres.Slides) {
            [void]$sb.AppendLine("")
            [void]$sb.AppendLine("=== $($s.SlideIndex)장  레이아웃: $($s.CustomLayout.Name)")
            $deco = @()
            foreach ($sh in $s.Shapes) {
                if ($sh.Name -like '아이콘*' -or $sh.Type -eq 9) { $deco += $sh.Name; continue }   # 아이콘·선은 지울 때만 쓰니 한 줄로
                [void]$sb.AppendLine(("  {0}  ({1:N0},{2:N0},{3:N0},{4:N0})  {5}" -f $sh.Name, $sh.Left, $sh.Top, $sh.Width, $sh.Height, (Shape-Text $sh)))
            }
            if ($deco) { [void]$sb.AppendLine("  (아이콘·선: $($deco -join ', '))") }
            $lay = @(foreach ($sh in $s.CustomLayout.Shapes) { if ($sh.Type -ne 14) { $sh.Name } })
            if ($lay) { [void]$sb.AppendLine("  (바탕에 있는 도형 — master.delete로만 지움, 같은 바탕을 쓰는 모든 쪽에서 지워짐: $($lay -join ', '))") }
        }
        $pres.Close(); $pres = $null
        [IO.File]::WriteAllText($job[1], $sb.ToString(), (New-Object Text.UTF8Encoding $true))
        Log "템플릿 지도를 만들었습니다: $($job[1])"
      }
      exit 0
    }

    if ($Png) {
        $pres = $app.Presentations.Open((Resolve-Path $Png).Path, $true, $false, $false)
        Export-Png $pres (Get-PreviewDir $Png)
        $pres.Close(); exit 0
    }

    if (-not $Spec) { Log '사용법: make_guide.ps1 -Spec <내용.json>  |  -Map  |  -Png <pptx>'; exit 1 }
    # 내용.json은 맨 위에서 읽었다($cfg, $specDir, $outPath)
    Set-Location $specDir   # 사진 경로는 내용.json이 있는 폴더 기준으로도 쓸 수 있다
    $old = Join-Path (Get-HabiResultDirs $resRoot)['이전판'] (Split-Path $outPath -Leaf)
    foreach ($x in $outPath, $old) { if (Test-Path -LiteralPath $x) { Log "오류: 같은 이름의 파일이 이미 있습니다. 덮어쓰지 않습니다. 버전 번호(_v2 등)를 맨 위·$((Get-HabiTable).기능결과틀.이전판) 통틀어 가장 큰 번호 + 1로 올려 주세요: $x"; exit 1 } }
    New-Item -ItemType Directory -Force (Split-Path $outPath -Parent) | Out-Null

    # 공개 템플릿의 '그림 자리'(남이 만든 공항 지도·물품 사진, 결정 151)를 {안내문.그림} 그림으로 채운 임시 사본을 연다
    $filledTpl = Join-Path $env:TEMP "하비_템플릿_$PID.pptx"
    $fillMsg = & (Join-Path $PSScriptRoot '그림채우기.ps1') -In $Template -Out $filledTpl
    $pres = $app.Presentations.Open($filledTpl, $true, $true, $false)   # 읽기 전용 + 제목 없는 복사본: 템플릿은 바뀌지 않는다
    $notes = New-Object Collections.ArrayList   # 고친 것은 아니지만 사람이 알아야 할 것 (점검결과.txt에 같이 적음)
    # 양식 길(결정 197): 양식준비.ps1이 이름 붙인 다른 디자인 양식. 회사 그림 채우기·회사 MEMO 장은 쓰지 않는다
    $foreign = @(foreach ($s in $pres.Slides) { foreach ($x in $s.Shapes) { if ($x.Name -like '양식_*') { 1 } } }).Count -gt 0
    if (-not $foreign) { foreach ($m in @($fillMsg)) { if ($m) { [void]$notes.Add($m) } } }
    $baseOrig = @{}; if ($foreign) { foreach ($b in @($pres.SlideMaster) + @(foreach ($l in $pres.SlideMaster.CustomLayouts) { $l })) { foreach ($x in $b.Shapes) { if ($x.Name -like '양식바탕_*') { $baseOrig[$x.Name] = Shape-Text $x } } } }
    $contact = '0\d{1,2}[-. )]\d{3,4}[-. ]\d{4}|\+\d{1,3}[- ]?\d[\d -]{6,}\d|[\w.+-]+@[\w-]+\.[\w.]+'   # 전화·이메일: 양식에 남은 다른 행사 연락처 찾기
    function Find-Layout($want) {   # 레이아웃 이름·번호. 비면 제목만 있는 레이아웃(MEMO용)
        $all = @(foreach ($d in $pres.Designs) { foreach ($l in $d.SlideMaster.CustomLayouts) { $l } })
        if ($want -and "$want" -match '^\d+$') { return $pres.SlideMaster.CustomLayouts.Item([int]$want) }
        if ($want) { foreach ($l in $all) { if ($l.Name -eq $want) { return $l } }; throw "양식에 레이아웃 '$want'이(가) 없습니다. 양식 지도의 레이아웃 목록에서 고르세요: $(@($all | ForEach-Object { $_.Name }) -join ', ')" }
        $ttl = @($all | Where-Object { $l = $_; $k = @(foreach ($x in $l.Shapes) { if ($x.Type -eq 14) { $x.PlaceholderFormat.Type } }); ($k -contains 1 -or $k -contains 3) })
        $only = @($ttl | Where-Object { $l = $_; -not @(foreach ($x in $l.Shapes) { if ($x.Type -eq 14 -and $x.PlaceholderFormat.Type -in 2, 7, 18) { 1 } }).Count })
        if ($only.Count) { return $only[0] }; if ($ttl.Count) { return $ttl[0] }; return $all[0]
    }
    $leftIssues = New-Object Collections.ArrayList   # 템플릿 예시(가짜 행사) 글이 남은 곳
    $srcId = @{}   # 장 열쇠("5" = 템플릿 5장, "일본_1" = 일본 지역별 페이지 1장) → 원본 장 SlideID
    $i = 0; foreach ($s in $pres.Slides) { $i++; $srcId["$i"] = $s.SlideID }
    $tplCount = $i

    # 장 묶음(팩): 템플릿 밖 파일의 장을 끼워 쓴다. 열쇠 = <팩>_<n>
    #   {"add": n}  = 추가 페이지 n장(결정 164·166) → 팩 '추가'
    #   {"file": "<pptx>", "from": n} = 내 양식 등 다른 파일 n장(결정 168~170) → 팩 '양식'
    #   {"region": "일본", "from": n} = 지역별 페이지(결정 106~108). 최상위 "region": "일본"이면 그 지역의 자동 장(세관·전자입국신고)을 입국 안내 장 앞에 붙인다.
    $items = New-Object Collections.ArrayList
    $packPath = @{}
    foreach ($it in @($cfg.slides)) {
        if ($null -ne $it.add) { $it = [pscustomobject]@{ region = '추가'; from = [int]$it.add; replace = $it.replace; text = $it.text; tables = $it.tables; pictures = $it.pictures; delete = $it.delete; toc = $it.toc }; $packPath['추가'] = $addFile }
        elseif ($it.file) { $fp = [Environment]::ExpandEnvironmentVariables([string]$it.file); if (-not [IO.Path]::IsPathRooted($fp)) { $fp = Join-Path $specDir $fp }; if ($packPath['양식'] -and $packPath['양식'] -ne $fp) { throw "file 장은 한 파일만 쓸 수 있습니다: $fp" }; $packPath['양식'] = $fp; $it = [pscustomobject]@{ region = '양식'; from = [int]$it.from; replace = $it.replace; text = $it.text; tables = $it.tables; pictures = $it.pictures; delete = $it.delete; toc = $it.toc } }
        # 비상연락망(추가 장의 '비상연락표')에 연락처가 4명을 넘으면 장을 나눈다(결정 216, 209와 이어짐): 앞 장들은 연락처만(장마다 10명까지),
        # 마지막 장에 남은 연락처(4명 이하) + 숙소·긴급 번호. 이어지는 장은 장제목 '비상연락망 (계속)', 목차 줄 없음. 늘어난 쪽은 아래 4의 배수 맞춤이 셈
        if ($it.region -eq '추가' -and $it.tables -and $it.tables.PSObject.Properties['비상연락표'] -and @($it.tables.비상연락표).Count -gt 5) {
            $all = @($it.tables.비상연락표); $head = $all[0]; $rest = @($all | Select-Object -Skip 1); $pg = 0
            $title = $(if ($it.text -and $it.text.PSObject.Properties['장제목']) { [string]$it.text.장제목 } else { '비상연락망' })
            while ($rest.Count -gt 0) {
                $last = $rest.Count -le 4; $take = if ($last) { $rest.Count } else { [Math]::Min(10, $rest.Count - 1) }
                $c = $it | ConvertTo-Json -Depth 20 | ConvertFrom-Json
                $c.tables.비상연락표 = @(, $head) + @($rest | Select-Object -First $take); $rest = @($rest | Select-Object -Skip $take)
                if (-not $last) { $c.delete = @(@($c.delete) | Where-Object { $_ }) + @('Alternate process 7', '숙소표', '긴급번호상자_바탕') }
                if ($pg -gt 0) { if (-not $c.text) { $c | Add-Member -NotePropertyName text -NotePropertyValue ([pscustomobject]@{}) -Force }; $c.text | Add-Member -NotePropertyName 장제목 -NotePropertyValue "$title (계속)" -Force; $c.toc = $null }
                [void]$items.Add($c); $pg++
            }
            continue
        }
        [void]$items.Add($it)
    }
    function Item-Key($it) { if ($it.region) { "$($it.region)_$([int]$it.from)" } else { "$([int]$it.from)" } }
    function Is-Region($it) { $it.region -and $it.region -notin '추가', '양식' }   # 진짜 지역 장(목차 줄을 다음 장 앞에 끼우는 장)
    $regCfg = @{}
    $regions = @(@($cfg.region) + @(foreach ($it in $items) { $it.region }) | Where-Object { $_ } | Select-Object -Unique)
    foreach ($r in $regions) {
        $rp = if ($packPath[$r]) { $packPath[$r] } else { Join-Path $regDir "$r.pptx" }; $rj = Join-Path $regDir "$r.json"
        if (-not (Test-Path -LiteralPath $rp)) { throw "$(if ($r -eq '추가') { '추가 페이지' } elseif ($r -eq '양식') { '내 양식 파일' } else { "지역별 페이지 '$r'" })이(가) 없습니다: $rp" }
        $regCfg[$r] = if (-not $packPath[$r] -and (Test-Path $rj)) { Get-Content $rj -Raw -Encoding UTF8 | ConvertFrom-Json } else { $null }
        $before = $pres.Slides.Count; [void]$pres.Slides.InsertFromFile($rp, $before)
        for ($k = $before + 1; $k -le $pres.Slides.Count; $k++) { $srcId["${r}_$($k - $before)"] = $pres.Slides.Item($k).SlideID }
    }
    if ($cfg.region -and $regCfg[$cfg.region]) {
        $r = [string]$cfg.region; $rc = $regCfg[$r]
        $at = -1; for ($k = 0; $k -lt $items.Count; $k++) { if (-not (Is-Region $items[$k]) -and ((Item-Key $items[$k]) -in @($rc.앞에 | ForEach-Object { [string]$_ }))) { $at = $k; break } }
        foreach ($p in @($rc.장 | Where-Object { $_.자동 })) {
            if (@($items | Where-Object { $_.region -eq $r -and [int]$_.from -eq [int]$p.from }).Count) { continue }   # 직접 넣었으면 그것을 쓴다
            if ($at -lt 0) { [void]$notes.Add("$r 지역별 페이지 '$($p.이름)' 장을 붙이지 않았습니다(입국 안내 장 $(@($rc.앞에) -join '·')장을 하나도 쓰지 않음). 필요하면 slides에 직접 넣으세요."); continue }
            $items.Insert($at, [pscustomobject]@{ region = $r; from = [int]$p.from }); $at++
            [void]$notes.Add("$r 지역별 페이지 '$($p.이름)' 장을 기본 글 그대로 붙였습니다. 이번 행사에 맞게 확인하세요.")
        }
    }
    # 4의 배수 쪽(소책자, 결정 164·R79): 모자라면 뒤표지 앞에 MEMO 장을 더 넣는다. MEMO = 장제목이 MEMO인 장(템플릿에 없으면 회사 기본 템플릿에서 가져옴)
    $need = (4 - $items.Count % 4) % 4
    if ($need) {
        $memoKey = $null
        if ($foreign) { $memoKey = '양식MEMO' }   # 다른 디자인 양식: 그 양식의 제목 레이아웃에 MEMO(회사 템플릿 장을 섞지 않음)
        else { foreach ($k in @($srcId.Keys)) { $sl = $pres.Slides.FindBySlideID($srcId[$k]); foreach ($x in $sl.Shapes) { if ($x.Name -eq '장제목' -and $x.TextFrame.TextRange.Text.Trim() -eq 'MEMO') { if (-not $memoKey -or $k -notmatch '_') { $memoKey = $k } } } }
        }; if (-not $memoKey -and (Test-Path $defaultTemplate)) {
            $before = $pres.Slides.Count; [void]$pres.Slides.InsertFromFile($defaultTemplate, $before)
            for ($k = $before + 1; $k -le $pres.Slides.Count; $k++) { $srcId["회사_$($k - $before)"] = $pres.Slides.Item($k).SlideID; foreach ($x in $pres.Slides.Item($k).Shapes) { if ($x.Name -eq '장제목' -and $x.TextFrame.TextRange.Text.Trim() -eq 'MEMO') { $memoKey = "회사_$($k - $before)" } } }
        }
        if (-not $memoKey) { [void]$notes.Add("쪽 수 $($items.Count)쪽이 4의 배수가 아닌데 MEMO 장을 찾지 못해 맞추지 못했습니다.") }
        else {
            $memoItem = if ($memoKey -eq '양식MEMO') { [pscustomobject]@{ layout = ''; text = [pscustomobject]@{ '양식_제목' = 'MEMO' } } } elseif ($memoKey -match '^(.+)_(\d+)$') { [pscustomobject]@{ region = $Matches[1]; from = [int]$Matches[2] } } else { [pscustomobject]@{ from = [int]$memoKey } }
            $lastIsBack = $items.Count -and -not $items[$items.Count - 1].region -and [int]$items[$items.Count - 1].from -eq $tplCount
            $at = if ($lastIsBack) { $items.Count - 1 } else { $items.Count }
            for ($k = 0; $k -lt $need; $k++) { $items.Insert($at, $memoItem) }
            [void]$notes.Add("쪽 수를 4의 배수($($items.Count)쪽)로 맞추려고 MEMO ${need}쪽을 $(if ($lastIsBack) { '뒤표지 앞에' } else { '맨 뒤에(뒤표지가 마지막 장이 아니라서)' }) 넣었습니다.")
        }
    }
    $origIds = @($srcId.Values); $origCount = $origIds.Count
    $pageOf = @{}; $fromOf = @{}; $tocAdds = New-Object Collections.ArrayList   # 장 열쇠 → 만든 쪽 번호, 목차에 넣을 줄
    $markers = @(Get-Content (Join-Path $skill 'template\템플릿_예시단어.txt') -Encoding UTF8 -ErrorAction SilentlyContinue | Where-Object { $_.Trim() -and $_ -notmatch '^#' } | ForEach-Object { $_.Trim() })

    for ($ix = 0; $ix -lt $items.Count; $ix++) {
        $item = $items[$ix]
        $from = [int]$item.from; $reg = [string]$item.region
        $key = Item-Key $item
        if ($item.PSObject.Properties.Name -contains 'layout') {   # 양식에 없는 장을 양식 디자인의 빈 장(레이아웃)으로(결정 197). 자리표시 이름: 양식_제목·양식_본문(2,3…)·양식_사진(2,3…)
            $lay = Find-Layout $item.layout
            $new = $pres.Slides.AddSlide($pres.Slides.Count + 1, $lay)
            $cnt = @{}; foreach ($x in @(foreach ($y in $new.Shapes) { $y })) { if ($x.Type -ne 14) { continue }; $base = switch ($x.PlaceholderFormat.Type) { { $_ -in 1, 3 } { '양식_제목' } { $_ -in 2, 7 } { '양식_본문' } 18 { '양식_사진' } default { $null } }; if ($base) { $cnt[$base]++; $x.Name = $(if ($cnt[$base] -gt 1) { "$base$($cnt[$base])" } else { $base }) } }
            $key = "layout_$ix"; $page = $pres.Slides.Count - $origCount; $nm = "레이아웃 '$($lay.Name)'→새 ${page}쪽"; $fromOf[$page] = -1
        } else {
        if (-not $srcId.ContainsKey($key)) { throw $(if ($reg -eq '추가') { "slides의 add=$from 장이 추가 페이지에 없습니다." } elseif ($reg -eq '양식') { "slides의 file 장 from=$from 이 내 양식 파일에 없습니다." } elseif ($reg) { "slides의 region=$reg from=$from 장이 지역별 페이지에 없습니다." } else { "slides의 from=$from 이 템플릿 장 수(1~$tplCount)를 벗어났습니다." }) }
        $src = $pres.Slides.FindBySlideID($srcId[$key])
        $new = $src.Duplicate().Item(1)
        $new.MoveTo($pres.Slides.Count)
        $page = $pres.Slides.Count - $origCount; $nm = $(if ($reg) { "$reg ${from}장" } else { "${from}장" }) + "→새 ${page}쪽"
        if ($pageOf.ContainsKey($key)) { $key = "${key}_p$page" }; $pageOf[$key] = $page; $fromOf[$page] = $(if ($reg -eq '추가') { 1000 + $from } elseif ($reg -eq '양식') { 2000 + $from } elseif ($reg) { -1 } else { $from })   # 지역 장은 단계 번호를 앞 장에 잇지 않는다. 추가 페이지끼리는 잇는다(추가 4→5 입국 수속→현지 미팅)
        }
        $toc = $item.toc
        if (-not $toc -and $reg -and $regCfg[$reg]) {   # 지역 자동 장은 뒤에 오는 장 중 목차 줄이 있는 첫 장 앞에 넣는다(예: 국내 입국 면세 한도 앞). MEMO처럼 줄이 없는 장은 건너뛰고, 뒤에 하나도 없으면 앞 장 줄 아래
            $pc = @($regCfg[$reg].장 | Where-Object { [int]$_.from -eq $from -and $_.자동 })
            if ($pc.Count) {
                [void]$tocAdds.Add(@{ key = $key; after = ''; before = ''; text = [string]$pc[0].목차
                    nx = @(for ($k = $ix + 1; $k -lt $items.Count; $k++) { if (-not (Is-Region $items[$k])) { "목차_$(Item-Key $items[$k])" } }); pv = @(for ($k = $ix - 1; $k -ge 0; $k--) { "목차_$(Item-Key $items[$k])" }) })
            }
        }
        if ($toc) { [void]$tocAdds.Add(@{ key = $key; after = [string]$toc.after; before = [string]$toc.before; text = [string]$toc.text }) }
        $origTxt = @{}; foreach ($x in $new.Shapes) { $origTxt[$x.Name] = Shape-Text $x }
        $bh0 = $null; foreach ($x in $new.Shapes) { if ($x.Name -eq '행사명') { $bh0 = $x.TextFrame.TextRange.BoundHeight; $bh0Size = $x.TextFrame.TextRange.Font.Size } }

        # 1) replace: 쪽 안 모든 글(표·묶음 포함)에서 글자를 바꾼다. 글 모양은 그대로 둔다
        if ($item.replace) {
            $targets = New-Object Collections.ArrayList
            foreach ($sh in $new.Shapes) {
                if ($sh.Type -eq 6) { foreach ($g in $sh.GroupItems) { if ($g.HasTextFrame) { [void]$targets.Add($g.TextFrame.TextRange) } } }
                elseif ($sh.HasTable) { $t = $sh.Table; for ($r = 1; $r -le $t.Rows.Count; $r++) { for ($c = 1; $c -le $t.Columns.Count; $c++) { [void]$targets.Add($t.Cell($r, $c).Shape.TextFrame.TextRange) } } }
                elseif ($sh.HasTextFrame) { [void]$targets.Add($sh.TextFrame.TextRange) }
            }
            foreach ($p in $item.replace.PSObject.Properties) {
                $val = ([string]$p.Value) -replace "`n", "`r"
                foreach ($tr in $targets) { $guard = 0; while (($tr.Find($p.Name)) -and $guard++ -lt 50) { [void]$tr.Replace($p.Name, $val) } }
            }
        }
        # 1-1) 제공 물품 칸 늘리기(결정 216): 제공_13~16을 쓰면 4줄 × 4칸으로 다시 놓고, 없는 칸은 1번 칸을 본떠 만든다
        $want = 0; foreach ($q in @($item.text, $item.pictures)) { if ($q) { foreach ($pp in $q.PSObject.Properties) { if ($pp.Name -match '^(사진_)?제공_(\d+)$') { $want = [Math]::Max($want, [int]$Matches[2]) } } } }
        $nmG = @(foreach ($x in $new.Shapes) { $x.Name })
        if ($want -gt 16) { throw "${nm}: 제공 물품은 16칸까지입니다(제공_$want). 나머지는 '그 밖에' 한 칸에 모아 적으세요." }
        if ($want -gt 12 -and $nmG -contains '사진_제공_1' -and $nmG -contains '제공_1') {
            $p1 = $new.Shapes.Item('사진_제공_1'); $t1 = $new.Shapes.Item('제공_1'); $top = $p1.Top; $bot = 545; $rowsN = [Math]::Ceiling($want / 4)
            $pitch = ($bot - $top) / $rowsN; $phH = $pitch - $t1.Height - 8; $colW = (374 - 3 * ($new.Shapes.Item('사진_제공_2').Left - $p1.Left - $p1.Width)) / 4; $gap = $new.Shapes.Item('사진_제공_2').Left - $p1.Left - $p1.Width
            for ($k = 1; $k -le $want; $k++) {
                $ps = if ($nmG -contains "사진_제공_$k") { $new.Shapes.Item("사진_제공_$k") } else { $d = $p1.Duplicate().Item(1); $d.Name = "사진_제공_$k"; $d }
                $ts = if ($nmG -contains "제공_$k") { $new.Shapes.Item("제공_$k") } else { $d = $t1.Duplicate().Item(1); $d.Name = "제공_$k"; $d }
                $col = ($k - 1) % 4; $row = [Math]::Floor(($k - 1) / 4)
                $ps.Left = [single](23 + $col * ($colW + $gap)); $ps.Top = [single]($top + $row * $pitch); $ps.Width = [single]$colW; $ps.Height = [single]$phH
                $ts.Left = $ps.Left; $ts.Top = [single]($ps.Top + $phH + 3); $ts.Width = [single]$colW
            }
            [void]$notes.Add("${nm}: 제공 물품이 ${want}칸이라 칸을 4줄로 다시 놓았습니다.")
        }
        # 2) text: 도형 글 전체를 바꾼다 (줄바꿈은 \n)
        if ($item.text) { foreach ($p in $item.text.PSObject.Properties) {
            # 판 32에서 '배터리_기내_2'(100Wh 초과 불가)와 합친 칸. 그 전에 만든 내용.json으로 다시 만들 때 멈추지 않게 건너뛴다
            if ($p.Name -eq '배터리_기내_3' -and '배터리_기내_3' -notin @(foreach ($x in $new.Shapes) { $x.Name })) { [void]$notes.Add("${nm}: '배터리_기내_3' 칸은 새 템플릿에 없어 건너뛰었습니다('배터리_기내_2'와 합침)."); continue }
            Set-Rich $new.Shapes.Item($p.Name).TextFrame.TextRange ([string]$p.Value) -Purple } }
        # 3) tables: 표 내용 [[칸,칸..],..]. 줄 수가 다르면 끝에서 늘리거나 줄인다. null 칸은 그대로 둔다
        if ($item.tables) {
            foreach ($p in $item.tables.PSObject.Properties) {
                $t = $new.Shapes.Item($p.Name).Table; $rows = @($p.Value)
                while ($t.Rows.Count -lt $rows.Count) { [void]$t.Rows.Add() }
                while ($t.Rows.Count -gt $rows.Count) { $t.Rows.Item($t.Rows.Count).Delete() }
                for ($r = 1; $r -le $rows.Count; $r++) {
                    $cells = @($rows[$r - 1])
                    for ($c = 1; $c -le [Math]::Min($cells.Count, $t.Columns.Count); $c++) {
                        if ($null -ne $cells[$c - 1]) { Set-Rich $t.Cell($r, $c).Shape.TextFrame.TextRange ([string]$cells[$c - 1]) }
                    }
                }
            }
        }
        # 3-1) 일정표 아래가 비면 사진 2장(결정 216): 표 실제 높이를 칸 글로 재서 '일정_안내' 위까지 90pt 넘게 비면 사진_일정_1·2 칸을 만든다.
        #      사진을 안 줬으면 알림(하비가 사진_선정기준으로 찾아 넣음), 자리가 모자라면 준 사진을 빼고 알림
        $nmS = @(foreach ($x in $new.Shapes) { $x.Name })
        if ($nmS -contains '일정표' -and $nmS -contains '일정_안내') {
            $ts = $new.Shapes.Item('일정표'); $tb = $ts.Table; $th = 0
            for ($r = 1; $r -le $tb.Rows.Count; $r++) { $rh = $tb.Rows.Item($r).Height; for ($c = 1; $c -le $tb.Columns.Count; $c++) { $tf = $tb.Cell($r, $c).Shape.TextFrame; $rh = [Math]::Max($rh, $tf.TextRange.BoundHeight + $tf.MarginTop + $tf.MarginBottom) }; $th += $rh }
            $y0 = $ts.Top + $th + 12; $y1 = $new.Shapes.Item('일정_안내').Top - 10; $free = $y1 - $y0
            $given = @(if ($item.pictures) { @($item.pictures.PSObject.Properties | Where-Object { $_.Name -match '^사진_일정_[12]$' }) })
            if ($free -ge 90 -and $given.Count) {
                $h = [Math]::Min($free, 170); $w = (374 - 10) / 2
                foreach ($k in 1, 2) { $b = $new.Shapes.AddShape(1, [single](23 + ($k - 1) * ($w + 10)), [single]$y0, [single]$w, [single]$h); $b.Fill.ForeColor.RGB = 0xEEEEEE; $b.Line.Visible = 0; $b.Shadow.Visible = 0; $b.Name = "사진_일정_$k" }
            } elseif ($free -ge 90) { [void]$notes.Add("${nm}: 일정표 아래가 $([int]$free)pt 비어 있습니다. 사진_선정기준으로 일정 속 장소 사진 2장을 pictures 사진_일정_1·2로 넣으세요.")
            } elseif ($given.Count) { foreach ($g in $given) { $item.pictures.PSObject.Properties.Remove($g.Name) }; [void]$notes.Add("${nm}: 일정표 아래 자리가 $([int][Math]::Max(0, $free))pt뿐이라 일정 사진을 넣지 않았습니다.") }
        }
        # 4-0) 공항 첫만남(기본 4): 표가 길어지거나(항공 여러 개, 결정 212) 비상연락표를 지우면(3명 이상, 결정 209) 표·지도 머리를 위에서부터 원래 간격으로 다시 쌓고,
        #      지도 칸은 남은 높이에 맞춘다(넣을 그림이 있을 때만 크기를 바꿈, 표를 지웠으면 표 폭으로 넓힘). 사진 넣기 전에 해야 칸에 맞춰 들어간다
        $nm0 = @(foreach ($x in $new.Shapes) { $x.Name })
        if ($nm0 -contains '사진_터미널지도' -and $nm0 -contains '지도_머리' -and $nm0 -contains '미팅표') {
            $mp = $new.Shapes.Item('사진_터미널지도'); $hd = $new.Shapes.Item('지도_머리'); $mt = $new.Shapes.Item('미팅표')
            $drop = @($item.delete) -contains '비상연락표'; $bottom = $mp.Top + $mp.Height; $g2 = $mp.Top - ($hd.Top + $hd.Height); $hd0 = $hd.Top
            $y = $null; foreach ($n in '미팅표', '항공표', '비상연락표') { if ($nm0 -contains $n -and -not ($drop -and $n -eq '비상연락표')) {
                $t = $new.Shapes.Item($n); if ($null -ne $y) { $t.Top = [single]($y + 11) }
                $th = 0; $tb = $t.Table   # 표 높이는 글을 바꾼 뒤에도 바로 안 바뀌어서, 줄마다 칸 글 높이로 다시 잰다(줄바꿈된 칸만큼 줄을 키움)
                for ($r = 1; $r -le $tb.Rows.Count; $r++) { $rh = $tb.Rows.Item($r).Height; for ($c = 1; $c -le $tb.Columns.Count; $c++) { $tf = $tb.Cell($r, $c).Shape.TextFrame; $need = $tf.TextRange.BoundHeight + $tf.MarginTop + $tf.MarginBottom; if ($need -gt $rh + 0.5) { $rh = $need } }; if ($rh -gt $tb.Rows.Item($r).Height + 0.5) { $tb.Rows.Item($r).Height = [single]$rh }; $th += $rh }
                $y = $t.Top + $th } }
            $hd.Top = [single]($y + 19); $dy = $hd.Top - $hd0
            foreach ($n in '장식_미팅표시', '장식_미팅표시_글') { if ($nm0 -contains $n) { $s0 = $new.Shapes.Item($n); $s0.Top = [single]($s0.Top + $dy) } }
            $mp.Top = [single]($hd.Top + $hd.Height + $g2)
            if ($item.pictures -and $item.pictures.PSObject.Properties.Name -contains '사진_터미널지도') {
                $mp.LockAspectRatio = 0   # 비율 잠금이면 높이를 줄일 때 폭도 줄어 지도가 왼쪽으로 붙는다(칸 폭은 그대로 두고 그 안 가운데에 맞춤)
                $mp.Height = [single]($bottom - $mp.Top - $(if ($drop) { 10 } else { 0 }))   # 넓힐 때는 아래 10pt를 쪽 번호와 띄움
                if ($drop) { $mp.Left = [single]$mt.Left; $mp.Width = [single]$mt.Width }
                if ($mp.Height -lt 150) { [void]$notes.Add("${nm}: 표가 길어 공항 지도가 작아졌습니다(높이 $([int]$mp.Height)pt). 항공표 줄을 줄이거나 첫만남 장을 항공별로 나누세요(결정 212).") }
            }
        }
        # 4) pictures: 사진 칸을 사진으로 채운다 (칸 크기에 맞게 가운데를 잘라 채움)
        #    PowerPoint는 사진을 "첫 번째 빈 사진 칸"에 넣어 버린다. 그러면 빈 목표 칸과 자리·이름을 맞바꿔 정리한다.
        if ($item.pictures) {
            Add-Type -AssemblyName System.Drawing
            foreach ($p in $item.pictures.PSObject.Properties) {
                $ph = $new.Shapes.Item($p.Name); $val = [Environment]::ExpandEnvironmentVariables([string]$p.Value)
                # 회사 로고는 공개 묶음에 없고 처음 설치 때 {로고}\ 에만 있다(결정 105). 이름만 쓰면(예: "로고_하나투어.png") 거기서 찾는다
                if ($p.Name -match '로고' -and $val -match '\|') {
                    $parts = @($val -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ }); $L = $ph.Left; $T = $ph.Top; $W = $ph.Width / $parts.Count; $Hh = $ph.Height; $k = 0; $miss = @()
                    foreach ($f0 in $parts) {
                        $f1 = Find-Pic $f0
                        if (-not (Test-Path -LiteralPath $f1)) { $miss += $f0; $k++; continue }
                        $im = [Drawing.Image]::FromFile((Resolve-Path -LiteralPath $f1).Path); $iw = $im.Width; $ih = $im.Height; $im.Dispose()
                        $sc = [Math]::Min(($W - 4) / $iw, $Hh / $ih); $lw = $iw * $sc; $lh = $ih * $sc
                        $logo = $new.Shapes.AddShape(1, $L + $k * $W + ($W - $lw) / 2, $T + ($Hh - $lh) / 2, $lw, $lh); $logo.Fill.UserPicture((Resolve-Path -LiteralPath $f1).Path); $logo.Line.Visible = 0; $logo.Shadow.Visible = 0; $logo.Name = "$($p.Name)_$($k + 1)"; $k++
                    }
                    if ($miss.Count) { [void]$notes.Add("${nm}: 로고 파일이 없어 '$($p.Name)' 칸에서 뺐습니다: $($miss -join ', ')") }
                    $ph.Delete(); continue
                }
                $val = Find-Pic $val   # 경로를 먼저 찾고(결과 폴더 기준 짧은 경로 포함) 그다음 있는지 본다(결정 215)
                if ($p.Name -match '로고' -and -not (Test-Path -LiteralPath $val)) { [void]$notes.Add("${nm}: 로고 파일이 없어 '$($p.Name)' 칸을 지웠습니다($val). 처음 설치 파일의 '로고' 폴더를 $($HB['로고'])\ 에 넣고 다시 만드세요."); $ph.Delete(); continue }
                if (-not [IO.Path]::IsPathRooted($val) -and -not (Test-Path -LiteralPath $val)) { foreach ($b in $resRoot, (Get-HabiResultDirs $resRoot)['작업']) { $g = Join-Path $b $val; if (Test-Path -LiteralPath $g) { $val = $g; break } } }   # 결과 폴더 기준(..\원본\…, 9. 하비 작업 파일\사진\…)·판 19까지 쓴 '사진\…'(결정 183)
                if (-not [IO.Path]::IsPathRooted($val) -and -not (Test-Path -LiteralPath $val)) { $g = Join-Path $HB['안내문.그림'] $val; if (Test-Path -LiteralPath $g) { $val = $g } }   # 사내 그림(예: 미팅포인트\인천T2_….jpg, 결정 164)은 {안내문.그림}에서
                if (-not (Test-Path -LiteralPath $val)) { throw "${nm}: 사진 파일이 없습니다($($p.Name) = $val)" }
                $file = (Resolve-Path -LiteralPath $val).Path
                $fit = $p.Name -match '터미널지도|미팅포인트'   # 미팅포인트 그림은 표시·글이 가장자리에 있어 자르지 않고 칸 안에 맞춘다
                $L = $ph.Left; $T = $ph.Top; $W = $ph.Width; $Hh = $ph.Height
                $im = [Drawing.Image]::FromFile($file); $iw = $im.Width; $ih = $im.Height; $im.Dispose()
                if ($p.Name -match '로고') {   # 로고는 자르지 않고 비율을 지켜 칸 안에 가운데 맞춤. 사진 칸에 빨려 들어가지 않게 도형 채우기로 넣는다
                    $sc = [Math]::Min($W / $iw, $Hh / $ih); $lw = $iw * $sc; $lh = $ih * $sc
                    $logo = $new.Shapes.AddShape(1, $L + ($W - $lw) / 2, $T + ($Hh - $lh) / 2, $lw, $lh)
                    $logo.Fill.UserPicture($file); $logo.Line.Visible = 0; $logo.Shadow.Visible = 0; $ph.Delete(); $logo.Name = $p.Name   # 새 도형은 테마 기본 그림자가 붙으니 끈다
                    continue
                }
                $namesBefore = @(foreach ($x in $new.Shapes) { $x.Name })
                $pic = $new.Shapes.AddPicture($file, $false, $true, $L, $T, -1, -1)
                $gone = @(foreach ($x in $new.Shapes) { $x.Name }); $gone = @($namesBefore | Where-Object { $_ -notin $gone })
                if ($pic.Type -eq 14 -and $gone.Count) {
                    if ($gone[0] -ne $p.Name) {   # 다른 빈 칸(gone[0])에 들어감: 비어 있는 목표 칸을 그 자리로 옮기고 이름을 맞바꾼다
                        $ph.Left = $pic.Left; $ph.Top = $pic.Top; $ph.Width = $pic.Width; $ph.Height = $pic.Height; $ph.Name = $gone[0]
                    }
                    $pic.Name = $p.Name
                } else {   # 회색 상자 칸: 사진은 따로 들어오니 상자를 지우고 칸 이름·앞뒤 순서를 사진에 물려준다(이름이 '그림 N'이 되면 다시 채울 때 못 찾음)
                    $z = $ph.ZOrderPosition; $ph.Delete(); $pic.Name = $p.Name
                    while ($pic.ZOrderPosition -gt $z) { $pic.ZOrder(3) }   # 3 = 한 칸 뒤로
                }
                $sc = if ($fit) { [Math]::Min($W / $iw, $Hh / $ih) } else { [Math]::Max($W / $iw, $Hh / $ih) }   # 칸을 꽉 채우는 배율, 넘치는 쪽은 가운데 기준으로 잘림(fit이면 다 보이게)
                if ($fit) { $L = $L + ($W - $iw * $sc) / 2; $T = $T + ($Hh - $ih * $sc) / 2; $W = $iw * $sc; $Hh = $ih * $sc }
                $c = $pic.PictureFormat.Crop
                $c.ShapeLeft = [single]$L; $c.ShapeTop = [single]$T; $c.ShapeWidth = [single]$W; $c.ShapeHeight = [single]$Hh
                $c.PictureWidth = [single]($iw * $sc); $c.PictureHeight = [single]($ih * $sc); $c.PictureOffsetX = 0; $c.PictureOffsetY = 0
            }
        }
        # 5) delete: 쓰지 않는 도형을 지운다
        if ($item.delete) {
            $goneDel = @()
            foreach ($n in @($item.delete)) {
                $sh = $null; try { $sh = $new.Shapes.Item([string]$n) } catch {}
                if (-not $sh) { if ($n -notin $goneDel) { [void]$notes.Add("${nm}: 지울 도형 '$n'이(가) 이 장에 없어 건너뛰었습니다(이름 확인).") }; continue }   # 결정 215: 'TextBox 10 not found'로 멈추지 않음
                if ($sh.Name -like '*_바탕') {   # 상자(<접두>_<n>_바탕)를 지우면 그 안의 같은 접두 도형(<접두>_<n>_번호 등)과 이름 없는 원·글·선·화살표(바로 위 20pt 안)도 같이 지운다
                    $x1 = $sh.Left; $x2 = $sh.Left + $sh.Width; $y1 = $sh.Top - 20; $y2 = $sh.Top + $sh.Height + 1
                    $pair = $sh.Name -replace '_바탕$', ''   # 짝 글 도형(예: 긴급번호상자_바탕 ↔ 긴급번호상자)은 자리와 상관없이 같이 지운다(결정 215)
                    $inside = @(foreach ($x in $new.Shapes) { if ($x.Name -eq $pair) { $x; continue }; if (($x.Name -match '^(Oval|TextBox|Isosceles Triangle|Rectangle|Connector) \d+$' -or $x.Name -like ($sh.Name -replace '바탕$', '*')) -and $x.Name -ne $sh.Name -and ($x.Left + $x.Width / 2) -ge $x1 -and ($x.Left + $x.Width / 2) -le $x2 -and $x.Top -ge $y1 -and ($x.Top + $x.Height) -le $y2) { $x } })
                    foreach ($x in $inside) { $goneDel += $x.Name; $x.Delete() }
                }
                $sh.Delete()
            }
        }
        # 6) 표지 제목: 템플릿보다 줄이 늘면(28pt는 13자 넘으면 3줄) 글자를 1pt씩 줄인다. 9pt 아래로는 안 줄인다
        if ($bh0) {
            $tr = $new.Shapes.Item('행사명').TextFrame.TextRange; $sz = $tr.Font.Size
            while ($tr.BoundHeight -gt $bh0 + 3 -and $sz -gt 9) { $sz--; $tr.Font.Size = $sz }
            if ($sz -lt $bh0Size) { [void]$notes.Add("${nm}: 표지 제목이 길어 글자를 ${bh0Size}pt → ${sz}pt로 줄였습니다. PNG로 보고, 더 짧은 제목이 좋으면 고치세요.") }
        }
        # 7-2) 다른 디자인 양식(결정 197): 빈 레이아웃 자리표시는 지우고, 바꾸지 않은 양식 글·사진과 남은 연락처를 잡는다(keep에 적은 도형은 그대로 둠)
        if ($foreign) {
            foreach ($x in @(foreach ($y in $new.Shapes) { $y })) { if ($x.Type -eq 14 -and $x.Name -like '양식_*' -and -not ($x.HasTextFrame -and $x.TextFrame.HasText) -and $x.PlaceholderFormat.ContainedType -ne 13) { $x.Delete() } }
            $keep = @($item.keep | ForEach-Object { [string]$_ }); $picKeys = @(if ($item.pictures) { $item.pictures.PSObject.Properties.Name })
            foreach ($x in $new.Shapes) {
                if ($x.Name -notmatch '^양식_\d+_\d+_(.+)$' -or $x.Name -in $keep) { continue }
                $f = Shape-Text $x
                if ($Matches[1] -eq '사진' -and $x.Name -notin $picKeys) { [void]$leftIssues.Add("${page}쪽: 양식 사진이 그대로 남음 ($($x.Name)) → 이번 행사 사진(pictures)·지우기(delete)·그대로 둘 장식이면 keep") }
                elseif ($origTxt[$x.Name] -and $f -eq $origTxt[$x.Name]) { [void]$leftIssues.Add("${page}쪽: 양식 글이 그대로 남음 '$(if ($f.Length -gt 30) { $f.Substring(0, 30) + '…' } else { $f })' ($($x.Name)) → 이번 행사 글로 바꾸기·지우기, 그대로 둘 제목 글이면 keep") }
            }
            foreach ($x in $new.Shapes) { $f = Shape-Text $x; foreach ($mm in [regex]::Matches($f, $contact)) { if (-not $specRaw.Contains($mm.Value)) { [void]$leftIssues.Add("${page}쪽: 양식의 연락처가 남음 '$($mm.Value)' ($($x.Name)) → 이번 행사 연락처로 바꾸거나 지우기") } } }
        }
        # 7) 템플릿 예시 흔적: 템플릿에 채워 둔 가짜 행사(도쿄 등) 글이 그대로 남았는지. 예시 단어가 내용.json에 없을 때만 걸린다(그 행사가 진짜 도쿄면 안 걸림)
        foreach ($x in $new.Shapes) {
            $o = $origTxt[$x.Name]; if (-not $o) { continue }; $f = Shape-Text $x
            $hit = @($markers | Where-Object { $f.Contains($_) -and $o.Contains($_) -and -not $specRaw.Contains($_) })
            if ($hit.Count) { [void]$leftIssues.Add("${page}쪽: 템플릿 예시 글이 남음 '$($hit -join "', '")' ($($x.Name)) → 이번 행사 내용으로 바꾸거나 지우기") }
        }
        # 7-3) 옛 보조배터리 기준(2026-04-20부터 1인 2개, 2027-01-01부터 100Wh 초과 불가)이 남았는지: 판 31까지의 템플릿 글 그대로인 것만 잡는다. 내 양식·옛 내용.json에서 온다(R45)
        foreach ($x in $new.Shapes) {
            $f = Shape-Text $x
            if ($f -match '100Wh 이하 / 가능 \(1인 5개|100Wh 초과 ~ 160Wh 이하 / 항공사 승인|보조배터리 · 여분 배터리\s+160Wh 이하|^160Wh 초과 고용량 배터리$') { [void]$leftIssues.Add("${page}쪽: 옛 보조배터리 기준이 남음 '$f' ($($x.Name)) → 지금 기준(100Wh 이하 1인 2개까지, 100Wh 초과 불가)으로 고치기") }
        }
        Log "채움: $nm"
    }
    foreach ($id in $origIds) { $pres.Slides.FindBySlideID($id).Delete() }
    # 목차: 줄 이름 목차_<열쇠>의 열쇠 = 템플릿 장 번호(지역 장은 <지역>_<n>). 쓴 장이면 끝 번호를 만든 쪽 번호로 고치고, 안 쓴 장이면 줄을 지우고 같은 칸 아래 줄을 당긴다.
    #       slides의 "toc": {"after": "목차_9", "text": "· 온라인 체크인"} 이 있으면 after 줄을 복제해 그 아래에 목차_<열쇠>로 넣는다(선택 장).
    #       "before": "목차_9"를 쓰면 그 줄 바로 위에 넣는다(지역 자동 장: 국내 입국 면세 한도 앞).
    function Get-Pitch($s, $ln) {
        $below = @(@(foreach ($x in $s.Shapes) { if ($x.Name -like '목차_*' -and [Math]::Abs($x.Left - $ln.Left) -lt 2 -and $x.Top -gt $ln.Top + 1) { $x } }) | Sort-Object Top)
        if ($below -and $below[0].Name -notlike '목차_묶음*' -and ($below[0].Top - $ln.Top) -lt 2 * $ln.Height) { $below[0].Top - $ln.Top } else { $ln.Height + 0.6 }
    }
    function Move-Below($s, $ln, $dy) { foreach ($x in $s.Shapes) { if ($x.Name -like '목차_*' -and [Math]::Abs($x.Left - $ln.Left) -lt 2 -and $x.Top -gt $ln.Top + 1) { $x.Top += $dy } } }
    function Find-Shape($name) { foreach ($s in $pres.Slides) { foreach ($x in $s.Shapes) { if ($x.Name -eq $name) { return @($s, $x) } } } }
    foreach ($q in $tocAdds) {
        if ($q.ContainsKey('nx')) {
            $q.before = [string](@($q.nx | Where-Object { Find-Shape $_ })[0]); if (-not $q.before) { $q.after = [string](@($q.pv | Where-Object { Find-Shape $_ })[0]) }
            if (-not $q.before -and -not $q.after) { [void]$notes.Add("'$($q.text)' 장은 만들었지만 목차에 줄을 넣을 자리가 없어 뺐습니다."); continue }
        }
        $ref = if ($q.before) { $q.before } else { $q.after }
        $hit = Find-Shape $ref; if (-not $hit) { throw "toc '$ref' 목차 줄을 찾지 못했습니다." }
        $s = $hit[0]; $ln = $hit[1]; $dy = Get-Pitch $s $ln
        if ($q.before) {   # 그 줄과 아래 줄을 내리고 빈자리에 새 줄
            $top = [single]$ln.Top
            Move-Below $s $ln $dy
            $ln.Top = [single]($top + $dy)
            $c = $ln.Duplicate().Item(1)
            $c.Left = $ln.Left
            $c.IncrementTop([single]($top - $c.Top))   # $c.Top = $top 은 여기서 "Specified cast is not valid"가 나서 상대 이동으로 맞춘다
        }
        else { Move-Below $s $ln $dy; $c = $ln.Duplicate().Item(1); $c.Left = $ln.Left; $c.Top = $ln.Top + $dy }
        $c.Name = "목차_$($q.key)"
        $tr = $c.TextFrame.TextRange; $t = $tr.Text.TrimEnd()
        if ($t -match '^(.*?)(\d+)$') { $tr.Characters(1, $Matches[1].TrimEnd().Length).Text = $q.text }   # 앞 글만 바꿔 줄 모양(번호 색 등)을 그대로 둔다
    }
    foreach ($s in $pres.Slides) {
        foreach ($x in @(foreach ($y in $s.Shapes) { $y })) {
            if ($x.Name -notmatch '^목차_(?!묶음)(.+)$') { continue }
            $n = $Matches[1]
            if ($pageOf.ContainsKey($n)) {
                $tr = $x.TextFrame.TextRange; $t = $tr.Text.TrimEnd()
                if ($t -match '(\d+)$') { $tr.Characters($t.Length - $Matches[1].Length + 1, $Matches[1].Length).Text = [string]$pageOf[$n] }
            } else { $dy = Get-Pitch $s $x; Move-Below $s $x (-$dy); $x.Delete() }
        }
    }
    # 줄이 하나도 안 남은 목차 묶음 머리(예: '6. 안전')는 지우고 같은 칸 아래를 당긴다
    foreach ($s in $pres.Slides) {
        $heads = @(@(foreach ($y in $s.Shapes) { if ($y.Name -like '목차_묶음*') { $y } }) | Sort-Object Top)
        foreach ($h in $heads) {
            $col = @(@(foreach ($y in $s.Shapes) { if ($y.Name -like '목차_*' -and [Math]::Abs($y.Left - $h.Left) -lt 2 -and $y.Top -gt $h.Top + 1) { $y } }) | Sort-Object Top)
            if ($col.Count -and $col[0].Name -notlike '목차_묶음*') { continue }
            $dy = if ($col.Count) { $col[0].Top - $h.Top } else { 0 }
            if ($dy) { Move-Below $s $h (-$dy) }; $h.Delete()
        }
    }    # 쪽번호 글상자는 템플릿 장 번호가 적혀 있으니, 만든 순서대로 다시 적는다
    # 단계 번호(<접두>_<n>_번호): 지운 단계가 있어도 1, 2, 3…으로 이어 적는다. 템플릿에서 이름 번호보다 큰 번호가 적힌 장(추가 5 미팅_1_번호 = 7)은
    # 바로 앞 쪽이 템플릿 바로 앞 장(추가 4)이면 그 쪽 마지막 번호 다음부터, 아니면 1부터 적는다. 도형 모양이 아니라 이름만 본다.
    $lastNo = @{}
    foreach ($s in $pres.Slides) {
        $nums = @(@(foreach ($x in $s.Shapes) { if ($x.Name -match '_(\d+)_번호$') { $key = [int]$Matches[1]; $t = $x.TextFrame.TextRange.Text.Trim(); if ($t -match '^\d+$') { [pscustomobject]@{ Shape = $x; Key = $key; Orig = [int]$t } } } }) | Sort-Object Key)
        $k = 0
        if ($nums.Count -gt 0) {
            if ($nums[0].Orig -gt $nums[0].Key -and $fromOf[$s.SlideIndex] -gt 1 -and $fromOf[$s.SlideIndex - 1] -eq $fromOf[$s.SlideIndex] - 1 -and $lastNo.ContainsKey($s.SlideIndex - 1)) { $k = $lastNo[$s.SlideIndex - 1] }
            foreach ($g in $nums) { $k++; if ($g.Orig -ne $k) { $g.Shape.TextFrame.TextRange.Text = [string]$k } }
            $lastNo[$s.SlideIndex] = $k
        }
    }    foreach ($s in $pres.Slides) { foreach ($x in $s.Shapes) { if ($x.Name -eq '쪽번호') { $x.TextFrame.TextRange.Text = [string]$s.SlideIndex } } }

    # 6) master: 모든 쪽 바탕(마스터·레이아웃)의 글과 로고. 회사 이름·주소, 고객사 로고 자리
    if ($cfg.master) {
        $bases = @($pres.SlideMaster) + @(foreach ($l in $pres.SlideMaster.CustomLayouts) { $l })
        foreach ($b in $bases) {
            $shapes = @(foreach ($sh in $b.Shapes) { $sh })
            foreach ($sh in $shapes) {
                if ($cfg.master.logos -and $cfg.master.logos.PSObject.Properties.Name -contains $sh.Name) {
                    $v = [string]$cfg.master.logos.($sh.Name)
                    if ($v) {   # 빈 글("")이면 지우기만 한다
                        $pic = $b.Shapes.AddPicture((Resolve-Path $v).Path, $false, $true, $sh.Left, $sh.Top, -1, -1)
                        $pic.LockAspectRatio = -1
                        $sc = [Math]::Min($sh.Width / $pic.Width, $sh.Height / $pic.Height); $pic.Width = $pic.Width * $sc   # 칸 안에 다 보이게
                        $pic.Left = $sh.Left + ($sh.Width - $pic.Width) / 2; $pic.Top = $sh.Top + ($sh.Height - $pic.Height) / 2
                    }
                    $sh.Delete(); continue
                }
                if (@($cfg.master.delete) -contains $sh.Name) { $sh.Delete(); continue }
                if ($cfg.master.replace -and $sh.HasTextFrame -and $sh.TextFrame.HasText) {
                    foreach ($p in $cfg.master.replace.PSObject.Properties) { $tr = $sh.TextFrame.TextRange; $guard = 0; while (($tr.Find($p.Name)) -and $guard++ -lt 20) { [void]$tr.Replace($p.Name, [string]$p.Value) } }
                }
            }
        }
        Log '채움: 바탕(마스터·레이아웃)'
    }
    if ($foreign) {   # 다른 디자인 양식의 바탕 글·그림(다른 회사 이름·로고·연락처). 이번에 쓴 레이아웃과 마스터만 본다. master.keep에 적은 것은 그대로 둠
        $used = @(foreach ($s in $pres.Slides) { $s.CustomLayout.Name }) | Select-Object -Unique; $mkeep = @($cfg.master.keep | ForEach-Object { [string]$_ })
        foreach ($b in @($pres.SlideMaster) + @(foreach ($l in $pres.SlideMaster.CustomLayouts) { if ($l.Name -in $used) { $l } })) {
            foreach ($x in $b.Shapes) {
                if (-not $baseOrig.ContainsKey($x.Name) -or $x.Name -in $mkeep) { continue }
                $f = Shape-Text $x
                if ($x.Name -like '*_사진') { [void]$leftIssues.Add("바탕($($b.Name)): 양식 그림(로고 등)이 그대로 남음 ($($x.Name)) → master.logos로 바꾸기·master.delete, 그대로 둘 장식이면 master.keep") }
                elseif ($f -and $f -eq $baseOrig[$x.Name]) { [void]$leftIssues.Add("바탕($($b.Name)): 양식 글이 그대로 남음 '$f' ($($x.Name)) → master.replace·master.delete, 그대로 둘 글이면 master.keep") }
                foreach ($mm in [regex]::Matches($f, $contact)) { if (-not $specRaw.Contains($mm.Value)) { [void]$leftIssues.Add("바탕($($b.Name)): 양식의 연락처가 남음 '$($mm.Value)' ($($x.Name))") } }
            }
        }
    }

    $pres.SaveAs($outPath, 24)   # 24 = pptx
    Log "저장: $outPath ($($pres.Slides.Count)쪽)"
    $left = @(Move-HabiOldPpt $resRoot (Split-Path $outPath -Leaf))   # 맨 위엔 새 판 하나만, 앞 판은 {결과.이전판}으로(결정 183)
    if ($left.Count) { [void]$notes.Add("앞 판이 열려 있어 $((Get-HabiTable).기능결과틀.이전판)\ 으로 못 옮겼습니다(PowerPoint를 닫으면 다음에 옮김): $($left -join ', ')") }
    $issues = Check-Deck $pres
    foreach ($n in $leftIssues) { [void]$issues.Add($n) }
    foreach ($n in $notes) { [void]$issues.Add("알림 - $n") }
    $pngDir = Get-PreviewDir $outPath
    Export-Png $pres $pngDir
    $pres.Close()
    $rep = Join-Path $pngDir '점검결과.txt'
    if ($issues.Count) { [IO.File]::WriteAllLines($rep, [string[]]$issues, (New-Object Text.UTF8Encoding $true)); Log "점검: 고칠 곳 $($issues.Count)개 -> $rep"; $issues | ForEach-Object { Write-Host "  - $_" } }
    else { [IO.File]::WriteAllText($rep, '자동 점검에서 걸린 곳 없음. PNG를 눈으로 확인하세요.', (New-Object Text.UTF8Encoding $true)); Log '점검: 자동 점검에서 걸린 곳 없음' }
    exit 0
}
catch { Log "오류: $($_.Exception.Message) (줄 $($_.InvocationInfo.ScriptLineNumber))"; exit 1 }
finally {
    if ($pres) { try { $pres.Saved = -1; $pres.Close() } catch {} }   # 오류로 멈춰도 숨은 창을 남기지 않는다
    Close-PowerPoint
}
