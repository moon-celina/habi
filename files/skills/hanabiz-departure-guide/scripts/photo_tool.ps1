# 사진 칸 채우기 도우미 (파이썬 필요 없음). 사용법은 references\사진_고르기.md
#   쪽에서 사진 주소 뽑기: photo_tool.ps1 -Find "<공식 사이트·사진 쪽 주소>"
#   사진 내려받기:        photo_tool.ps1 -Get "<사진 주소>" -Out "<저장할 .jpg>"
#   항공사 로고 받기:     photo_tool.ps1 -Get "<공식 로고 PNG·SVG 주소>" -Out "<결과 폴더>\9. 하비 작업 파일\사진\로고_대한항공.png"  (SVG는 바탕 투명 PNG로 바꿈, 로컬 SVG는 -Svg "<파일>" -Out)
#   사진 칸 목록·크기:    photo_tool.ps1 -List                 (템플릿에서 바로 읽음)
#   후보 비교판:          photo_tool.ps1 -Sheet "<사진1>,<사진2>,..." -Slot 사진_호텔_1 -Out "<비교판.png>"
#   칸 비율로 미리 자르기: photo_tool.ps1 -Crop "<사진>" -Slot 사진_관광지1 -Focus top -Out "<새 파일.jpg>"
#   체크인 카운터 표시:   photo_tool.ps1 -Counter "인천T2_1번출입구_A카운터쪽.jpg" -From D -To F -Label "대한항공 체크인 D~F" -Out "<결과 폴더>\9. 하비 작업 파일\사진\미팅MAP_대한항공.jpg"
# -Slot 은 사진 칸 이름(템플릿에서 크기를 읽음) 또는 너비,높이(pt). 템플릿은 스킬의 template\안내문_템플릿.pptx,
#   내용.json에 "template"을 따로 썼으면 -Template "<그 pptx>"를 같이 적는다.
# 기록: -Out 이 결과 폴더 틀 안({결과.사진} 등)이면 그 결과 폴더의 {결과.기록}, 틀 밖이면 그 폴더의 기록\, -Out 없으면 {기록}
param([string]$Find, [string]$Get, [string]$Svg, [string]$Sheet, [string]$Crop, [Alias('Slot')][string]$SlotText, [switch]$List, [string]$Template,
      [string]$Counter, [string]$From, [string]$To, [string]$Label,
      [ValidateSet('center','top','bottom','left','right')][string]$Focus = 'center', [string]$Out)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$ua = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
$skill = Split-Path $PSScriptRoot -Parent
$addTpl = $null; if (-not $Template) { $Template = Join-Path $skill 'template\안내문_템플릿.pptx'; $addTpl = Join-Path $skill 'template\추가 페이지\추가 페이지.pptx' }   # 판 17: 추가 페이지 칸도 같이 본다
if ($Out) { $Out = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Out) }
# 스킬 폴더에는 아무것도 만들지 않는다
# 하비 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178). 스킬 폴더가 연결(정션)이면 실제 자리로 따라가 하비경로.ps1을 찾는다
$sk = Get-Item -LiteralPath (Split-Path $PSScriptRoot) -Force; if ($sk.LinkType) { $sk = Get-Item -LiteralPath @($sk.Target)[0] -Force }
$hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path (Split-Path (Split-Path $sk.FullName)) '하비창\하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$logDir = $HB['기록']
if ($Out) { $d = Split-Path $Out -Parent; $r = Find-HabiResultRoot $d; $logDir = if ($r) { (Get-HabiResultDirs $r)['기록'] } else { Join-Path $d '기록' } }
$logFile = Join-Path $logDir ("photo_tool_{0}.log" -f (Get-Date -Format 'yyMMdd'))
function Log($m) { Write-Host $m; New-Item -ItemType Directory -Force $logDir | Out-Null; Add-Content $logFile "$(Get-Date -Format 'HH:mm:ss') $m" -Encoding UTF8 }
function Stop-With($m) { Log "오류: $m"; exit 2 }

# SVG 로고를 바탕 투명 PNG로(결정 213). 이 PC의 Edge를 화면 없이 띄워 찍는다(Edge가 없으면 실패를 알림)
function Convert-Svg([string]$svg, [string]$png, [int]$W = 1200) {
    $edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
    if (-not $edge) { Stop-With "SVG를 PNG로 바꿀 Edge가 없습니다. 공식 사이트에서 PNG 로고를 찾아 주세요: $svg" }
    $x = [xml](Get-Content -LiteralPath $svg -Raw -Encoding UTF8); $r = $x.DocumentElement
    $vb = @("$($r.viewBox)" -split '[ ,]+' | Where-Object { $_ } | ForEach-Object { [double]$_ })
    $sw = if ($vb.Count -eq 4) { $vb[2] } else { [double]("$($r.width)" -replace '[^\d.]', '') }; $sh = if ($vb.Count -eq 4) { $vb[3] } else { [double]("$($r.height)" -replace '[^\d.]', '') }
    if (-not ($sw -gt 0 -and $sh -gt 0)) { Stop-With "SVG 크기를 읽지 못했습니다: $svg" }
    $H = [int][Math]::Ceiling($W * $sh / $sw)
    $dir = Join-Path $env:TEMP ("habi_svg_" + [guid]::NewGuid().ToString('N')); New-Item -ItemType Directory $dir | Out-Null
    try {
        Copy-Item -LiteralPath $svg (Join-Path $dir 'logo.svg')
        [IO.File]::WriteAllText((Join-Path $dir 'p.html'), "<html><body style='margin:0;background:transparent'><img src='logo.svg' style='display:block;width:${W}px;height:${H}px'></body></html>")
        $shot = Join-Path $dir 'shot.png'
        $p = Start-Process $edge -ArgumentList '--headless=new', '--disable-gpu', '--hide-scrollbars', '--default-background-color=00000000', "--user-data-dir=`"$dir\u`"", "--screenshot=`"$shot`"", "--window-size=$W,$H", "`"$dir\p.html`"" -PassThru -WindowStyle Hidden
        if (-not $p.WaitForExit(60000)) { try { $p.Kill() } catch {} }
        if (-not (Test-Path $shot)) { Stop-With "SVG를 PNG로 바꾸지 못했습니다: $svg" }
        Copy-Item $shot $png -Force
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}

# 템플릿 pptx(zip)의 쪽 XML에서 사진 칸 크기와, 그 위에 겹쳐 그려지는 도형(가리는 곳)을 읽는다. PowerPoint가 필요 없다
function Read-Slots([string]$pptx) {
    if (-not (Test-Path $pptx)) { Stop-With "템플릿이 없습니다: $pptx" }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead((Resolve-Path $pptx).Path)
    try {
        function Get-Xml($n) { $e = $zip.GetEntry($n); if (-not $e) { return $null }; $r = New-Object IO.StreamReader($e.Open()); try { [xml]$r.ReadToEnd() } finally { $r.Dispose() } }
        function Rel-Target($relsPath, $pattern) {   # 관계 파일에서 대상 경로를 zip 안 전체 경로로 ('../slideLayouts/..' 풀기)
            $x = Get-Xml $relsPath; $base = ($relsPath -replace '_rels/[^/]+$', '').TrimEnd('/')
            foreach ($r in $x.Relationships.Relationship) {
                if ($r.Id -eq $pattern -or $r.Type -like $pattern) {
                    if ($r.Target.StartsWith('/')) { return $r.Target.TrimStart('/') }
                    $p = "$base/$($r.Target)"; while ($p -match '[^/]+/\.\./') { $p = $p -replace '[^/]+/\.\./', '' }; return $p
                }
            }
        }
        $pres = Get-Xml 'ppt/presentation.xml'
        $ns = New-Object Xml.XmlNamespaceManager $pres.NameTable
        $ns.AddNamespace('p', 'http://schemas.openxmlformats.org/presentationml/2006/main'); $ns.AddNamespace('a', 'http://schemas.openxmlformats.org/drawingml/2006/main')
        function Box($el) {   # (왼쪽,위,너비,높이) pt. 쪽에 크기가 없는 자리표시는 바탕(레이아웃)에서 찾는다
            $xf = $el.SelectSingleNode('./p:spPr/a:xfrm|./p:grpSpPr/a:xfrm|./p:xfrm', $ns)
            if ($xf -and $xf.ext) { return @(([double]$xf.off.x / 12700), ([double]$xf.off.y / 12700), ([double]$xf.ext.cx / 12700), ([double]$xf.ext.cy / 12700)) }
        }
        $i = 0; $all = @()
        foreach ($sid in $pres.SelectNodes('//p:sldIdLst/p:sldId', $ns)) {
            $i++; $rid = $sid.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $path = Rel-Target 'ppt/_rels/presentation.xml.rels' $rid
            $sx = Get-Xml $path; $lay = $null; $z = 0
            foreach ($el in $sx.SelectNodes('/p:sld/p:cSld/p:spTree/*', $ns)) {
                $nm = $el.SelectSingleNode('./*[1]/p:cNvPr', $ns); if (-not $nm) { continue }; $z++
                $b = Box $el
                if (-not $b) {
                    $ph = $el.SelectSingleNode('./*[1]/p:nvPr/p:ph', $ns)
                    if ($ph) {
                        if (-not $lay) { $lay = Get-Xml (Rel-Target ($path -replace '/([^/]+)$', '/_rels/$1.rels') '*/slideLayout') }
                        foreach ($le in $lay.SelectNodes('//p:spTree/*', $ns)) { $lp = $le.SelectSingleNode('./*[1]/p:nvPr/p:ph', $ns); if ($lp -and $lp.GetAttribute('idx') -eq $ph.GetAttribute('idx') -and $lp.GetAttribute('type') -eq $ph.GetAttribute('type')) { $b = Box $le; break } }
                    }
                }
                if ($b) { $all += [pscustomobject]@{ Slide = $i; Z = $z; Name = $nm.name; X = $b[0]; Y = $b[1]; W = $b[2]; H = $b[3] } }
            }
        }
    } finally { $zip.Dispose() }
    foreach ($s in @($all | Where-Object { $_.Name -like '사진_*' })) {
        # 칸보다 위에 그려지는 같은 쪽 도형이 칸과 겹치는 곳 = 사진이 가려지는 곳(사선·띠 모양도 상자로 어림)
        $cover = @(foreach ($o in @($all | Where-Object { $_.Slide -eq $s.Slide -and $_.Z -gt $s.Z })) {
            $x1 = [Math]::Max($o.X, $s.X); $y1 = [Math]::Max($o.Y, $s.Y); $x2 = [Math]::Min($o.X + $o.W, $s.X + $s.W); $y2 = [Math]::Min($o.Y + $o.H, $s.Y + $s.H)
            if ($x2 - $x1 -gt 1 -and $y2 - $y1 -gt 1) { [pscustomobject]@{ Name = $o.Name; FX = ($x1 - $s.X) / $s.W; FY = ($y1 - $s.Y) / $s.H; FW = ($x2 - $x1) / $s.W; FH = ($y2 - $y1) / $s.H } }
        })
        $s | Add-Member Cover $cover -PassThru
    }
}
function Cover-Text($c) { (@($c | ForEach-Object { '{0} {1:N0}%(위에서 {2:N0}~{3:N0}%)' -f $_.Name, ($_.FW * $_.FH * 100), ($_.FY * 100), (($_.FY + $_.FH) * 100) }) -join ', ') }

$Cover = @()
if ($List) {
    foreach ($s in @(Read-Slots $Template | ForEach-Object { $_ | Add-Member -NotePropertyName Pre -NotePropertyValue '기본 ' -PassThru }) + @(if ($addTpl -and (Test-Path $addTpl)) { Read-Slots $addTpl | ForEach-Object { $_ | Add-Member -NotePropertyName Pre -NotePropertyValue '추가 ' -PassThru } })) {
        $t = $s.Pre + '{0}장  {1}  {2:N0}x{3:N0}pt  비율 {4:N2}' -f $s.Slide, $s.Name, $s.W, $s.H, ($s.W / $s.H)
        if ($s.Cover.Count) { $t += '  ※ 가려지는 곳: ' + (Cover-Text $s.Cover) }
        Write-Host $t
    }
    exit 0
}
if ($SlotText -and $SlotText -notmatch '^[\d.,x ]+$') {   # 칸 이름이면 템플릿에서 크기를 읽는다
    $hit = @(@(Read-Slots $Template) + @(if ($addTpl -and (Test-Path $addTpl)) { Read-Slots $addTpl }) | Where-Object { $_.Name -eq $SlotText }) | Select-Object -First 1
    if (-not $hit) { Stop-With "템플릿에 '$SlotText' 칸이 없습니다. photo_tool.ps1 -List 로 이름을 확인하세요. ($Template)" }
    $Slot = @($hit.W, $hit.H); $Cover = @($hit.Cover)
    Log ('칸 {0}: {1:N0}x{2:N0}pt, 비율 {3:N2}{4}' -f $SlotText, $hit.W, $hit.H, ($hit.W / $hit.H), $(if ($Cover.Count) { '  ※ 가려지는 곳: ' + (Cover-Text $Cover) } else { '' }))
} else { $Slot = @($SlotText -split '[,x ]+' | Where-Object { $_ } | ForEach-Object { [double]$_ }) }   # -File 로 부르면 "138,110"이 글로 들어온다
function Need-Out { if (-not $Out) { Stop-With '-Out (저장할 파일)을 적어 주세요.' }; if (Test-Path $Out) { Stop-With "같은 이름 파일이 있어 덮어쓰지 않습니다: $Out (이름 끝 _v<n>을 올리세요)" }; New-Item -ItemType Directory -Force (Split-Path $Out -Parent) | Out-Null }
function Need-Slot { if ($Slot.Count -ne 2 -or $Slot[0] -le 0 -or $Slot[1] -le 0) { Stop-With '-Slot 칸 이름 또는 너비,높이(pt)를 적어 주세요. 예: -Slot 사진_호텔_1' } }
# 칸 비율로 잘랐을 때 원본이 남는 비율(%) = 작은 비율 / 큰 비율
function Keep-Pct([double]$iw, [double]$ih) { $r = $iw / $ih; $s = $Slot[0] / $Slot[1]; [Math]::Round([Math]::Min($r, $s) / [Math]::Max($r, $s) * 100) }
# 칸 비율로 자를 원본 영역 (focus 쪽을 남김)
function Crop-Rect([int]$iw, [int]$ih) {
    $s = $Slot[0] / $Slot[1]
    if ($iw / $ih -gt $s) { $w = [int]($ih * $s); $h = $ih } else { $w = $iw; $h = [int]($iw / $s) }
    $x = [int](($iw - $w) / 2); $y = [int](($ih - $h) / 2)
    if ($Focus -eq 'top') { $y = 0 } elseif ($Focus -eq 'bottom') { $y = $ih - $h } elseif ($Focus -eq 'left') { $x = 0 } elseif ($Focus -eq 'right') { $x = $iw - $w }
    New-Object Drawing.Rectangle $x, $y, $w, $h
}

if ($Find) {
    # 그 쪽 하나만 읽는다(여러 쪽을 연달아 긁지 않는다). 큰 그림 주소 후보를 뽑아 보여 준다
    try { $html = (Invoke-WebRequest $Find -UserAgent $ua -UseBasicParsing -TimeoutSec 30).Content } catch { Stop-With "쪽을 못 열었습니다 ($($_.Exception.Message)). 다른 출처로 넘어가세요." }
    $base = [Uri]$Find; $seen = @{}
    $pat = '(?i)(?:og:image"\s+content|content="[^"]*"\s+property="og:image|src|data-src|data-lazy-src|href)\s*=\s*"([^"]+\.(?:jpe?g|png|webp)(?:\?[^"]*)?)"|srcset\s*=\s*"([^"]+)"|(https://images\.unsplash\.com/photo-[^"\s?]+)'
    foreach ($m in [regex]::Matches($html, $pat)) {
        $cands = if ($m.Groups[2].Success) { @(($m.Groups[2].Value -split ',' | Select-Object -Last 1).Trim().Split(' ')[0]) } else { @($m.Groups[1].Value + $m.Groups[3].Value) }
        foreach ($u in $cands) {
            if (-not $u -or $u -match '(?i)logo|icon|sprite|favicon|avatar|profile') { continue }
            try { $abs = (New-Object Uri($base, [Net.WebUtility]::HtmlDecode($u))).AbsoluteUri } catch { continue }
            if (-not $seen[$abs]) { $seen[$abs] = 1; $abs }
        }
    }
    if (-not $seen.Count) { Log "그림 주소를 못 찾았습니다(그림을 나중에 불러오는 쪽일 수 있음): $Find" }
    exit 0
}

if ($Get) {
    Need-Out
    $tmp = "$Out.part"
    try { Invoke-WebRequest $Get -UserAgent $ua -UseBasicParsing -OutFile $tmp -TimeoutSec 60 } catch { Remove-Item $tmp -ErrorAction SilentlyContinue; Stop-With "내려받기 실패 ($($_.Exception.Message)): $Get" }
    $head = [Text.Encoding]::UTF8.GetString([IO.File]::ReadAllBytes((Resolve-Path $tmp).Path), 0, [Math]::Min(400, (Get-Item $tmp).Length))
    if ($Get -match '\.svg(\?|$)' -or $head -match '<svg') {   # 항공사 로고가 SVG면 바탕 투명 PNG로 바꿔 저장(결정 213)
        $sv = "$Out.svg"; Move-Item $tmp $sv -Force; $Out = [IO.Path]::ChangeExtension($Out, '.png'); Convert-Svg $sv $Out; Remove-Item $sv
        $im = [Drawing.Image]::FromFile($Out); Log "저장(SVG→PNG, 바탕 투명): $Out  ($($im.Width) x $($im.Height) px)"; $im.Dispose(); exit 0
    }
    try { $im = [Drawing.Image]::FromFile((Resolve-Path $tmp).Path); $iw = $im.Width; $ih = $im.Height; $im.Dispose() }
    catch { Remove-Item $tmp -ErrorAction SilentlyContinue; Stop-With "받은 파일이 사진이 아닙니다(webp는 PowerPoint·Windows가 못 읽을 수 있음): $Get" }
    Move-Item $tmp $Out
    $note = if ($iw -lt 800 -and $Out -notmatch '로고') { '  ※ 가로 800px 미만: 쓰지 말고 다른 후보를 찾거나 사용자에게 알리세요' } else { '' }
    Log "저장: $Out  ($iw x $ih px)$note"
    exit 0
}

if ($Sheet) {
    Need-Out; Need-Slot
    $files = @($Sheet -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $cw = 360; $ch = [int]($cw * $Slot[1] / $Slot[0]); if ($ch -gt 360) { $ch = 360; $cw = [int]($ch * $Slot[0] / $Slot[1]) }
    $cols = [Math]::Min(3, $files.Count); $rows = [Math]::Ceiling($files.Count / $cols); $lab = 40; $gap = 12
    $bmp = New-Object Drawing.Bitmap ($cols * ($cw + $gap) + $gap), ($rows * ($ch + $lab + $gap) + $gap)
    $g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White); $g.InterpolationMode = 'HighQualityBicubic'
    $font = New-Object Drawing.Font 'Malgun Gothic', 11
    $hatch = New-Object Drawing.Drawing2D.HatchBrush ([Drawing.Drawing2D.HatchStyle]::WideUpwardDiagonal), ([Drawing.Color]::FromArgb(200, 255, 255, 255)), ([Drawing.Color]::FromArgb(110, 90, 40, 140))
    for ($i = 0; $i -lt $files.Count; $i++) {
        $x = $gap + ($i % $cols) * ($cw + $gap); $y = $gap + [Math]::Floor($i / $cols) * ($ch + $lab + $gap)
        try { $im = [Drawing.Image]::FromFile((Resolve-Path $files[$i]).Path) } catch { $g.DrawString("$($i+1). 못 읽음", $font, [Drawing.Brushes]::Red, $x, $y); continue }
        $r = Crop-Rect $im.Width $im.Height
        $g.DrawImage($im, (New-Object Drawing.Rectangle $x, $y, $cw, $ch), $r, [Drawing.GraphicsUnit]::Pixel)
        foreach ($c in $Cover) {   # 템플릿 도형에 가려지는 곳을 빗금으로: 주인공이 여기 들어가면 안 된다
            $rc = New-Object Drawing.Rectangle ([int]($x + $c.FX * $cw)), ([int]($y + $c.FY * $ch)), ([int]($c.FW * $cw)), ([int]($c.FH * $ch))
            $g.FillRectangle($hatch, $rc); $g.DrawString('가림', $font, [Drawing.Brushes]::White, $rc.X + 2, $rc.Y + 2)
        }
        $keep = Keep-Pct $im.Width $im.Height
        $bad = $im.Width -lt 800 -or $keep -lt 60
        $txt = "$($i+1). $([IO.Path]::GetFileName($files[$i]))`n$($im.Width)x$($im.Height)px · 남는 $keep%" + $(if ($bad) { ' · 탈락' } else { '' })
        $g.DrawString($txt, $font, $(if ($bad) { [Drawing.Brushes]::Red } else { [Drawing.Brushes]::Black }), $x, $y + $ch + 2)
        Log ("{0}. {1}  {2}x{3}px  남는 {4}%{5}" -f ($i + 1), $files[$i], $im.Width, $im.Height, $keep, $(if ($bad) { '  탈락(800px 미만 또는 60% 미만)' } else { '' }))
        $im.Dispose()
    }
    $bmp.Save($Out, [Drawing.Imaging.ImageFormat]::Png); $g.Dispose(); $bmp.Dispose()
    Log ("비교판: $Out  (칸 비율로 잘린 모습, focus=$Focus" + $(if ($Cover.Count) { ', 빗금 = 템플릿 도형에 가려지는 곳' } else { '' }) + ')')
    exit 0
}

if ($Crop) {
    Need-Out; Need-Slot
    $im = [Drawing.Image]::FromFile((Resolve-Path $Crop).Path); $r = Crop-Rect $im.Width $im.Height
    $bmp = New-Object Drawing.Bitmap $r.Width, $r.Height
    $g = [Drawing.Graphics]::FromImage($bmp); $g.InterpolationMode = 'HighQualityBicubic'
    $g.DrawImage($im, (New-Object Drawing.Rectangle 0, 0, $r.Width, $r.Height), $r, [Drawing.GraphicsUnit]::Pixel)
    $enc = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object MimeType -eq 'image/jpeg'
    $ep = New-Object Drawing.Imaging.EncoderParameters 1; $ep.Param[0] = New-Object Drawing.Imaging.EncoderParameter ([Drawing.Imaging.Encoder]::Quality), ([long]90)
    $bmp.Save($Out, $enc, $ep); $g.Dispose(); $bmp.Dispose(); $im.Dispose()
    Log "잘라 저장: $Out  ($($r.Width)x$($r.Height)px, focus=$Focus) → 내용.json pictures 에 이 파일을 넣으세요"
    exit 0
}

if ($Svg) { Need-Out; Convert-Svg (Resolve-Path -LiteralPath $Svg).Path $Out; $im = [Drawing.Image]::FromFile($Out); Log "SVG→PNG(바탕 투명): $Out  ($($im.Width) x $($im.Height) px)"; $im.Dispose(); exit 0 }

if ($Counter) {   # 미팅포인트 그림에 그 항공사 체크인 카운터 구역 표시(결정 206). 원본은 그대로 두고 표시한 사본을 -Out에
    Need-Out
    $src = $Counter; if (-not (Test-Path -LiteralPath $src)) { $g = Join-Path $HB['안내문.그림'] $src; if (Test-Path -LiteralPath $g) { $src = $g } else { $g = Join-Path $HB['안내문.그림'] "미팅포인트\$Counter"; if (Test-Path -LiteralPath $g) { $src = $g } } }
    if (-not (Test-Path -LiteralPath $src)) { Stop-With "그림이 없습니다: $Counter" }
    $name = Split-Path $src -Leaf
    $tbl = Get-Content -LiteralPath (Join-Path $skill 'template\미팅포인트_카운터좌표.json') -Raw -Encoding UTF8 | ConvertFrom-Json
    $info = $tbl.PSObject.Properties[$name].Value
    if (-not $info) { foreach ($q in $tbl.PSObject.Properties) { if ($q.Name -notlike '_*' -and $name -like "*$([IO.Path]::GetFileNameWithoutExtension($q.Name))*") { $info = $q.Value; break } } }
    if (-not $info) { Log "카운터 글자가 없는 그림이라 표시하지 않음: $name (인천 T1·T2 그림만 표시). 결과 알림에 적으세요."; exit 3 }
    $order = 'A','B','C','D','E','F','G','H','J','K','L','M','N'
    $a = [Array]::IndexOf($order, $From.ToUpper()); $b = [Array]::IndexOf($order, $To.ToUpper())
    if ($a -lt 0 -or $b -lt 0) { Stop-With "카운터 알파벳은 A~N(I 없음): $From~$To" }
    if ($a -gt $b) { $t = $a; $a = $b; $b = $t }
    $pts = @(foreach ($k in $order[$a..$b]) { $c = $info.카운터.$k; New-Object Drawing.PointF ([single]$c[0]), ([single]$c[1]) })
    $im = [Drawing.Image]::FromFile((Resolve-Path -LiteralPath $src).Path)
    $bmp = New-Object Drawing.Bitmap $im.Width, $im.Height
    $g = [Drawing.Graphics]::FromImage($bmp); $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
    $g.DrawImage($im, 0, 0, $im.Width, $im.Height)
    $band = [Drawing.Color]::FromArgb(110, 255, 140, 0); $edge = [Drawing.Color]::FromArgb(230, 230, 110, 0)
    if ($pts.Count -eq 1) { $p = $pts[0]; $g.FillEllipse((New-Object Drawing.SolidBrush $band), $p.X - 15, $p.Y - 15, 30, 30); $g.DrawEllipse((New-Object Drawing.Pen $edge, 2), $p.X - 15, $p.Y - 15, 30, 30) }
    else {
        $pen = New-Object Drawing.Pen $band, 28; $pen.StartCap = 'Round'; $pen.EndCap = 'Round'; $pen.LineJoin = 'Round'; $g.DrawLines($pen, $pts)
        $pe = New-Object Drawing.Pen $edge, 2; $pe.DashStyle = 'Dash'; $g.DrawLines($pe, $pts)
    }
    # 하나투어 핀은 가리지 않는다: 핀 자리를 원본으로 다시 그린다
    # 핀 모양(원 + 아래 뾰족한 끝 + 밑 글 상자) 안만 원본으로 다시 그린다. 네모로 되살리면 핀 옆 카운터 글자 위 띠까지 지워진다
    $pp = $info.핀; $path = New-Object Drawing.Drawing2D.GraphicsPath; $c0 = $pp.원; $path.AddEllipse([single]($c0[0] - $c0[2]), [single]($c0[1] - $c0[2]), [single](2 * $c0[2]), [single](2 * $c0[2]))
    $path.AddPolygon([Drawing.PointF[]]@(foreach ($q in $pp.끝) { New-Object Drawing.PointF ([single]$q[0]), ([single]$q[1]) })); if ($pp.표) { $t0 = $pp.표; $path.AddRectangle((New-Object Drawing.RectangleF ([single]$t0[0]), ([single]$t0[1]), ([single]$t0[2]), ([single]$t0[3]))) }
    $path.FillMode = 'Winding'; $g.SetClip($path); $g.DrawImage($im, 0, 0, $im.Width, $im.Height); $g.ResetClip()
    $pb = $path.GetBounds(); $pin = New-Object Drawing.Rectangle ([int]$pb.X), ([int]$pb.Y), ([int]$pb.Width), ([int]$pb.Height); $pr = @($pin.Left, $pin.Top, $pin.Right, $pin.Bottom)
    # 글: 구역 위쪽(터미널 안쪽)에, 핀·그림 밖과 겹치지 않게
    if (-not $Label) { $Label = "체크인 카운터 $($order[$a])~$($order[$b])" }
    $font = New-Object Drawing.Font('Malgun Gothic', 11, [Drawing.FontStyle]::Bold)
    $sz = $g.MeasureString($Label, $font); $w = [int]$sz.Width + 14; $h = [int]$sz.Height + 6
    $cx = ($pts | Measure-Object X -Average).Average; $top = ($pts | Measure-Object Y -Minimum).Minimum
    $x = [int]($cx - $w / 2); $y = [int]($top - 24 - $h)
    $box = { New-Object Drawing.Rectangle $x, $y, $w, $h }
    if ((& $box).IntersectsWith($pin)) { if ($cx -lt ($pr[0] + $pr[2]) / 2) { $x = [int]$pr[0] - $w - 6 } else { $x = [int]$pr[2] + 6 } }
    $x = [Math]::Max(2, [Math]::Min($x, $im.Width - $w - 2)); $y = [Math]::Max(2, $y)
    $r = & $box
    $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(240, 255, 255, 255))), $r); $g.DrawRectangle((New-Object Drawing.Pen $edge, 2), $r)
    $g.DrawString($Label, $font, (New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255, 150, 70, 0))), $x + 7, $y + 3)
    $overlap = $r.IntersectsWith($pin)
    $ext = [IO.Path]::GetExtension($Out).ToLower(); $fmt = if ($ext -eq '.png') { [Drawing.Imaging.ImageFormat]::Png } else { [Drawing.Imaging.ImageFormat]::Jpeg }
    $bmp.Save($Out, $fmt); $g.Dispose(); $bmp.Dispose(); $im.Dispose()
    Log "카운터 표시: $Out  ($name, $($order[$a])~$($order[$b]), 글 '$Label'$(if ($overlap) { ', 글이 핀과 겹침 - 확인' })) → 내용.json pictures 사진_터미널지도에 이 파일을 넣으세요"
    exit 0
}

Write-Host '쓸 기능을 고르세요: -List / -Find / -Get / -Sheet / -Crop / -Counter  (자세한 사용법: references\사진_고르기.md)'
