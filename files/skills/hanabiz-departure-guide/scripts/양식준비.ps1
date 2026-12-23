# 다른 디자인 PPT 양식 준비 (대표 결정 197). 담당자가 "이 양식으로 만들어 줘"라며 준 PPT(다른 회사 안내문·예전 안내문 등, 도형 이름이 없는 것)를
# make_guide.ps1이 채울 수 있게 사본을 만든다. 첨부 원본은 열기만 하고 고치지 않는다.
#   양식준비.ps1 -In "<원본\양식.pptx>" -Out "<결과 폴더>\9. 하비 작업 파일\양식\<이름>_양식.pptx"
#   - 사본의 모든 쪽 도형 이름을 양식_<장>_<n>_<종류>(글·사진·표·묶음·차트·도형)로, 바탕(마스터·레이아웃)의 글·그림을 양식바탕_<n>_<종류>로 바꾼다
#   - 사본 옆에 <이름>_양식_지도.txt: 쪽 크기, 장마다 도형 이름·위치·글, 레이아웃 목록(빈 장을 더할 때 내용.json "layout")
#   - 회사 템플릿 기반(장제목·쪽번호 도형이 있음)이면 만들지 않고 "내 양식(R94) 길"이라고 알린다(종료 코드 3)
#   - PPT(.pptx·.ppt·.potx·.pptm)가 아니면 "PPT 양식만 받아요"(종료 코드 4)
param([Parameter(Mandatory)][string]$In, [Parameter(Mandatory)][string]$Out)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
if ([IO.Path]::GetExtension($In).ToLower() -notin '.pptx', '.ppt', '.potx', '.pptm', '.pot') { Write-Output "PPT 양식만 받아요: $(Split-Path $In -Leaf) 는 PPT 파일이 아닙니다. 워드·PDF·사진 양식은 PowerPoint 파일(.pptx)로 주세요."; exit 4 }
if (-not (Test-Path -LiteralPath $In)) { Write-Output "오류: 양식 파일이 없습니다: $In"; exit 1 }
if (Test-Path -LiteralPath $Out) { Write-Output "오류: 같은 이름의 사본이 이미 있습니다. 덮어쓰지 않습니다(_2 등으로): $Out"; exit 1 }
$In = (Resolve-Path -LiteralPath $In).Path
New-Item -ItemType Directory -Force (Split-Path $Out -Parent) | Out-Null
$Out = [IO.Path]::GetFullPath($Out)

# PowerPoint: 사용자가 켜 둔 것은 끄지 않고, 이 스크립트가 띄운 것만 끈다(make_guide.ps1과 같은 방식)
$before = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id)
$app = $null
for ($try = 1; -not $app; $try++) {
    try { $app = New-Object -ComObject PowerPoint.Application }
    catch { if ($try -lt 12 -and $_.Exception.Message -match '80010001|80080005') { Start-Sleep 5; continue }; Write-Output "오류: PowerPoint를 열 수 없습니다. ($($_.Exception.Message))"; exit 2 }
}
$mine = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object Id | Where-Object { $_ -notin $before })
$pres = $null
function Kind($sh) {
    if ($sh.HasTable) { return '표' }
    if ($sh.Type -eq 6) { return '묶음' }
    if ($sh.HasChart) { return '차트' }
    if ($sh.Type -eq 13) { return '사진' }
    if ($sh.Type -eq 14) { $pt = $sh.PlaceholderFormat.Type; if ($pt -eq 18 -or $sh.PlaceholderFormat.ContainedType -eq 13) { return '사진' } }
    if ($sh.HasTextFrame -and $sh.TextFrame.HasText) { return '글' }
    if ($sh.Type -eq 14 -and $sh.HasTextFrame) { return '글' }
    try { if ($sh.Fill.Type -eq 6) { return '사진' } } catch {}   # 그림으로 채운 도형
    '도형'
}
function Text1($sh) {
    if ($sh.HasTable) { $t = $sh.Table; return 'TABLE ' + (@(for ($r = 1; $r -le $t.Rows.Count; $r++) { (@(for ($c = 1; $c -le $t.Columns.Count; $c++) { $t.Cell($r, $c).Shape.TextFrame.TextRange.Text }) -join ' | ') }) -join ' // ') -replace "[`r`v]", ' / ' }
    if ($sh.Type -eq 6) { return 'GROUP: ' + (@(foreach ($g in $sh.GroupItems) { if ($g.HasTextFrame -and $g.TextFrame.HasText) { $g.TextFrame.TextRange.Text } }) -join ' ; ') -replace "[`r`v]", ' / ' }
    if ($sh.HasTextFrame -and $sh.TextFrame.HasText) { return $sh.TextFrame.TextRange.Text -replace "[`r`v]", ' / ' }
    ''
}
try {
    $pres = $app.Presentations.Open($In, $true, $true, $false)   # 읽기 전용 + 제목 없는 복사본: 원본은 바뀌지 않는다
    foreach ($s in $pres.Slides) { foreach ($sh in $s.Shapes) { if ($sh.Name -in '장제목', '쪽번호', '행사명') { Write-Output "회사 템플릿을 고친 양식입니다(도형 '$($sh.Name)' 있음). 내 양식 길(규칙 R94, template·file)로 만드세요."; exit 3 } } }
    $sb = New-Object Text.StringBuilder
    $W = $pres.PageSetup.SlideWidth; $H = $pres.PageSetup.SlideHeight
    [void]$sb.AppendLine("# 양식 지도: $(Split-Path $In -Leaf) → $(Split-Path $Out -Leaf)  (만든 날 $(Get-Date -Format 'yyyy-MM-dd'), 대표 결정 197)")
    [void]$sb.AppendLine("# 쪽 크기 $([int]$W)x$([int]$H)pt ($(if ($W -gt $H) { '가로' } else { '세로' })). 장 번호 = 내용.json from, 도형 이름 = text·tables·pictures·delete·keep. 위치 (왼쪽,위,너비,높이) pt")
    [void]$sb.AppendLine("# 글이 있는 도형은 모두 이번 행사 글로 바꾸거나(text·replace·tables) 지우거나(delete) 그대로 둘 제목 글이면 keep에 적는다. 사진도 pictures·delete·keep 중 하나. 안 하면 점검결과에 '양식 글이 그대로 남음'")
    $n = 0
    $bases = @($pres.SlideMaster) + @(foreach ($l in $pres.SlideMaster.CustomLayouts) { $l })
    $baseLines = New-Object Collections.ArrayList
    foreach ($b in $bases) {
        foreach ($sh in @(foreach ($x in $b.Shapes) { $x })) {
            if ($sh.Type -eq 14) { continue }   # 자리표시 틀은 쪽에 안 보임
            $k = Kind $sh; if ($k -eq '도형') { continue }
            $n++; $sh.Name = "양식바탕_${n}_$k"; [void]$baseLines.Add("  $($sh.Name)  [$($b.Name)]  $(Text1 $sh)")
        }
    }
    [void]$sb.AppendLine("# 바탕(마스터·레이아웃)의 글·그림 — master.replace·master.delete·master.logos·master.keep으로 다룸(같은 바탕을 쓰는 모든 쪽에 보임):")
    foreach ($l in $baseLines) { [void]$sb.AppendLine($l) }
    [void]$sb.AppendLine("# 레이아웃(양식에 없는 장을 이 디자인으로 더할 때 내용.json {""layout"": ""<이름 또는 번호>"", ""text"": {""양식_제목"": …, ""양식_본문"": …}}):")
    $li = 0
    foreach ($l in $pres.SlideMaster.CustomLayouts) { $li++; $ph = @(foreach ($x in $l.Shapes) { if ($x.Type -eq 14) { switch ($x.PlaceholderFormat.Type) { { $_ -in 1, 3 } { '제목' } { $_ -in 2, 7 } { '본문' } 18 { '사진' } default { $null } } } }) | Where-Object { $_ }; [void]$sb.AppendLine("  $li. $($l.Name)  ($($ph -join ','))") }
    foreach ($s in $pres.Slides) {
        [void]$sb.AppendLine("")
        [void]$sb.AppendLine("=== $($s.SlideIndex)장  레이아웃: $($s.CustomLayout.Name)")
        $i = 0
        foreach ($sh in @(foreach ($x in $s.Shapes) { $x })) {
            $i++; $k = Kind $sh; $sh.Name = "양식_$($s.SlideIndex)_${i}_$k"
            if ($k -eq '도형' -and -not (Text1 $sh)) { continue }   # 글 없는 장식 도형은 지도에 안 적음(이름은 바꿈)
            [void]$sb.AppendLine(("  {0}  ({1:N0},{2:N0},{3:N0},{4:N0})  {5}" -f $sh.Name, $sh.Left, $sh.Top, $sh.Width, $sh.Height, (Text1 $sh)))
        }
    }
    $pres.SaveAs($Out, 24); $pres.Close(); $pres = $null
    $map = [IO.Path]::ChangeExtension($Out, $null).TrimEnd('.') + '_지도.txt'
    [IO.File]::WriteAllText($map, $sb.ToString(), (New-Object Text.UTF8Encoding $true))
    Write-Output "양식 사본: $Out"
    Write-Output "양식 지도: $map"
    exit 0
} catch { Write-Output "오류: $($_.Exception.Message) (줄 $($_.InvocationInfo.ScriptLineNumber))"; exit 1 }
finally {
    if ($pres) { try { $pres.Saved = -1; $pres.Close() } catch {} }
    if ($mine.Count) { try { $app.Quit() } catch {}; Start-Sleep 1; foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue } }
}
