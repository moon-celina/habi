# 날짜 변경 점검표 (대표 결정 216): 작년(지난) 안내문을 새 출발일로 다시 만들 때 맨 먼저 돌린다
#   date_check.ps1 -Items "<일정.json>" -OldStart 2026-03-18 -NewStart 2027-03-17 [-Out "<결과.txt>"]
#   일정.json = [{"일차":1, "시각":"09:00", "내용":"인천 출발 KE723 · 11:25 간사이 도착", "종류":"항공"}, ...]
#     종류: 항공 / 기관(기관·공장·회사 방문) / 강연 / 관광 / 식당 / 호텔 / 연락처 / 기타
# 하는 일: 일차마다 옛 날짜·요일 → 새 날짜·요일, 요일이 바뀌면 걸리는 곳을 [확인]·[물어볼 것]으로 적고, 맨 끝에 '처음에 한 번에 물을 것'을 모은다
# 공휴일은 이 도구가 모른다: [확인] 줄대로 하비가 새 날짜의 한국·현지 공휴일을 찾는다
param([Parameter(Mandatory)][string]$Items, [Parameter(Mandatory)][string]$OldStart, [Parameter(Mandatory)][string]$NewStart, [string]$Out)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$o0 = [datetime]::ParseExact($OldStart, 'yyyy-MM-dd', $null); $n0 = [datetime]::ParseExact($NewStart, 'yyyy-MM-dd', $null)
$raw = Get-Content -LiteralPath $Items -Raw -Encoding UTF8 | ConvertFrom-Json; $list = @($raw)   # PS 5.1은 json 배열을 한 덩어리로 내보내니 변수에 받은 뒤 펼친다
$wd = '일', '월', '화', '수', '목', '금', '토'
function D($d) { "{0}.{1}({2})" -f $d.Month, $d.Day, $wd[[int]$d.DayOfWeek] }
$L = New-Object Collections.ArrayList; $ask = New-Object Collections.ArrayList
$same = $o0.DayOfWeek -eq $n0.DayOfWeek
[void]$L.Add("날짜 변경 점검표  (옛 출발 $(D $o0) → 새 출발 $(D $n0), $(($n0 - $o0).Days)일 이동, 요일 $(if ($same) { '같음' } else { '바뀜' }))")
[void]$L.Add('')
if (-not $same) { [void]$L.Add('[확인] 요일이 바뀝니다: 표지·일정표·첫만남·안내 글의 날짜와 요일을 모두 새로 씁니다.') }
$days = @($list | ForEach-Object { [int]$_.일차 } | Sort-Object -Unique)
foreach ($k in $days) {
    $od = $o0.AddDays($k - 1); $nd = $n0.AddDays($k - 1); $wk = $nd.DayOfWeek -in 'Saturday', 'Sunday'
    [void]$L.Add("${k}일차  $(D $od) → $(D $nd)$(if ($wk) { '  ← 주말' })")
    foreach ($it in @($list | Where-Object { [int]$_.일차 -eq $k })) {
        $what = "$($it.시각) $($it.내용)".Trim()
        switch ([string]$it.종류) {
            '항공' { [void]$L.Add("  [확인] $what → 새 날짜의 운항 요일·편명·출발/도착 시각을 항공사 공식 스케줄로 다시 조회(요일마다 다를 수 있음)")
                     [void]$L.Add("  [확인] 도착 시각이 바뀌면 그날 뒤 일정(이동·식사·첫 방문)이 틀어지는지 봄") }
            { $_ -in '기관', '강연' } { if ($wk) { [void]$L.Add("  [물어볼 것] $what 이(가) $(D $nd) 주말에 걸립니다. 그날 진행하나요, 다른 날로 옮기나요?"); [void]$ask.Add("${k}일차 $($it.내용) — $(D $nd) 주말") }
                                       else { [void]$L.Add("  [확인] $what → $(D $nd)에 그대로 진행하는지(방문처 일정)") } }
            { $_ -in '관광', '식당' } { [void]$L.Add("  [확인] $what → $(D $nd) 휴무·운영 시간") }
            '호텔' { [void]$L.Add("  [확인] $what → 새 날짜 예약·체크인 시각") }
            '연락처' { [void]$L.Add("  [물어볼 것] $what → 올해도 같은 사람·번호인가요?"); [void]$ask.Add("연락처 $($it.내용) — 올해도 같은지") }
            default { if ($what) { [void]$L.Add("  [확인] $what") } }
        }
    }
}
[void]$L.Add('')
[void]$L.Add("[확인] 새 날짜($(D $n0) ~ $(D $n0.AddDays($days[-1] - 1)))의 한국·현지 공휴일, 현지 행사·축제(교통·휴무)")
if (-not @($list | Where-Object { $_.종류 -eq '연락처' }).Count) { [void]$L.Add('[물어볼 것] 인솔자·가이드·현지 연락처가 작년과 같은가요?'); [void]$ask.Add('인솔자·가이드·현지 연락처 — 작년과 같은지') }
[void]$L.Add('')
[void]$L.Add("처음에 한 번에 물을 것 ($($ask.Count)개):")
$i = 0; foreach ($a in $ask) { $i++; [void]$L.Add("  $i. $a") }
if ($Out) { New-Item -ItemType Directory -Force (Split-Path $Out) | Out-Null; [IO.File]::WriteAllLines($Out, [string[]]$L, (New-Object Text.UTF8Encoding $true)) }
$L
