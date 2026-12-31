# 하비 상태 창 ({프로그램}\하비창\하비창.ps1). 폴더 이름은 프로그램 폴더의 경로표.json 한 곳에(결정 176~178)
#  - 바탕화면 위에 뜨는 작은 투명 창: 하비 그림(상태 01~07 움직임) + 왼쪽 한 줄 글(3초 보이고 사라짐)
#  - {상태}를 0.5초마다 읽는다(상태알림.py가 씀). 창이 꺼져 있어도 Claude 작업에는 상관없다.
#  - 끌어서 옮기면 자리를 기억({창위치}). 두 번 누르면 마지막 하비 대화로(클로드 앱).
#  - 오른쪽 클릭 → 하비와 대화하기 / 행사별 대화 이어서(최근 5개) / 새 일 시작 / 하비에게 제안하기(결정 185) / 지금 업데이트 / 하비 점검 / 처음 자리로 / 하비 창 닫기.
#  - 켤 때 그 자리에 다른 캐릭터 창(항상 위 + 투명/도구 창, 또는 피할창.txt에 적은 창)이 있으면 옆으로 비킨다(결정 115).
#  - 윈도우 기본 PowerShell 5.1 + WPF만 쓴다(설치할 것 없음). 오류는 {로그}\하비창.log
# 시험용: -Snap <png> -SnapDpi 144  → 1.5초 뒤 창 내용을 그 DPI로 그려 PNG로 저장(배율 150% 선명도 확인)
#         -SnapMenu 를 더하면 창 대신 우클릭 메뉴를 열어(첫 행사 줄 키보드 선택) 그 메뉴만 그린다
# 말풍선 자리(결정 134): 오른쪽 끝 = 하비 그림의 보이는 부분 왼쪽 끝 - 8(화면 배율만큼 커짐). 글이 길면 왼쪽으로만 늘어남.
#   상태마다 그림 왼쪽 끝(투명 뺀 부분)을 재고, 그 상태 움직임(둥실·기울기·부르르)으로 가장 왼쪽까지 가는 곳을 기준으로 한다 → 움직여도 안 겹침.
#   세로: 말풍선 가운데 = 그림 높이 62%(움직임 중심점, 비행기 몸통 높이), 모든 상태 같음.
param([string]$Snap, [int]$SnapDpi = 144, [int]$Size = 128, [switch]$SnapExit, [string]$Py, [switch]$SnapMenu)   # -Py: 대화 열기에 쓸 파이썬(상태알림.py가 넘김)   # -Size: 하비 크기(기본 128 — 결정 141, 시험 때 256·64)

$ErrorActionPreference = 'Stop'
$hp = Join-Path (Split-Path $PSScriptRoot -Parent) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비경로.ps1' }   # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
. $hp; $HB = Get-HabiPaths
$state  = $HB['상태']
$posFile = $HB['창위치']
$logDir = $HB['로그']; New-Item -ItemType Directory -Force $logDir | Out-Null
$logFile = Join-Path $logDir '하비창.log'
# 보일 상태(결정 223): '다 됐어요'(06) 뒤 새 일 없이 5분이면 '기다리는 중'(01). '질문 있음'(04)은 답을 기다리니 그대로. 시험이 이 함수만 떼어 부른다
function Get-ShownState($s, [datetime]$now) {
    $k = [string]$s.state
    if ($k -eq '06' -and $s.time) { try { if (($now - [datetime]$s.time).TotalSeconds -ge 300) { return '01' } } catch {} }
    $k
}
# [쓰다듬기 1] 판정(결정 258). 창 없이 시험할 수 있게 계산만. $p = @{ dir; edge; turns }, $x = 하비 그림 상자 기준 가로 자리, $t = 초
#  좌우 방향이 3번 바뀌면(첫 번째부터 2초 안) $true. $min보다 작은 움직임은 손떨림으로 보고 안 센다. 단추를 누르고 있으면 처음부터
function New-Pet { @{ dir = 0; edge = $null; turns = @() } }
function Step-Pet($p, [double]$x, [double]$t, [bool]$pressed, [double]$min = 6) {
    if ($pressed) { $p.dir = 0; $p.edge = $null; $p.turns = @(); return $false }
    if ($null -eq $p.edge) { $p.edge = $x; return $false }
    $d = $x - $p.edge; $way = [Math]::Sign($d)
    if ($way -eq $p.dir) { $p.edge = $x; return $false }   # 가던 쪽으로 계속
    if ([Math]::Abs($d) -lt $min) { return $false }
    $turned = $p.dir -ne 0; $p.dir = $way; $p.edge = $x
    if (-not $turned) { return $false }
    $p.turns = @(@($p.turns) + $t | Where-Object { $t - $_ -le 2 })
    if ($p.turns.Count -lt 3) { return $false }
    $p.dir = 0; $p.edge = $null; $p.turns = @(); $true
}
# 쓰다듬었을 때 할 일: tickle(간지러워요) / fly(게임 열기) / ''(간지러워요 직후 1초: 계속 문지르다 바로 열리지 않게)
function Get-PetAct($last, [double]$t, [bool]$open) {
    if ($null -ne $last -and $t - $last -lt 1) { return '' }
    if (-not $open -and $null -ne $last -and $t - $last -le 10) { 'fly' } else { 'tickle' }
}
function Log($m) { try { Add-Content $logFile "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') $m" -Encoding UTF8 } catch {} }

# 한 번에 하나만 (상태알림.py도 같은 이름으로 켜져 있는지 본다)
$mutex = New-Object Threading.Mutex($false, 'Local\HabiStatusWindow')
$mine = try { $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $true }   # 지난 창이 강제로 꺼졌으면 '버려진' 표시만 오고 내 것이 된다
if (-not $mine) { exit 0 }

# 고해상도(배율 125·150%): WPF를 불러오기 전에 모니터별 DPI 인식을 켠다 → 흐린 늘림 없이 그 배율로 다시 그림
Add-Type -Namespace Habi -Name Dpi -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr v);'
[AppContext]::SetSwitch('Switch.System.Windows.DoNotScaleForDpiChanges', $false)
$dpiOk = [Habi.Dpi]::SetProcessDpiAwarenessContext([IntPtr](-4))   # PER_MONITOR_AWARE_V2
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

Add-Type -ReferencedAssemblies PresentationFramework, PresentationCore, WindowsBase, System.Xaml -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace Habi {
  // 기획 v4 2절 움직임 수치(120px 기준)를 CSS 하비_모션_v3과 같게 옮김. transform·opacity만.
  public class Anim {
    struct Pose { public double X, Y, R, SX, SY; public Pose(double x, double y, double r, double sx, double sy) { X = x; Y = y; R = r; SX = sx; SY = sy; } }
    static readonly Pose Zero = new Pose(0, 0, 0, 1, 1);
    readonly FrameworkElement[] layers; readonly string[] keys = new string[2]; readonly double[] starts = new double[2];
    int front = -1; double fadeStart = -1; readonly Stopwatch clock = Stopwatch.StartNew();
    public double U = 1;  // 크기/120 (기획 수치는 120px 기준)
    public bool Reduce;   // 윈도우 '애니메이션 효과' 끔 = 움직임 줄이기: 그림만 바꾼다
    public readonly TranslateTransform Follow = new TranslateTransform();   // 말풍선이 하비의 옮겨 가는 움직임(둥실·뛰기·03 좌우 흔들기)을 따라가게(결정 134: 간격이 출렁이지 않게). 07 부르르는 빨라 글이 떨리므로 안 따라감
    public Anim(FrameworkElement a, FrameworkElement b) {
      layers = new[] { a, b };
      foreach (var l in layers) { var g = new TransformGroup(); g.Children.Add(new ScaleTransform()); g.Children.Add(new RotateTransform()); g.Children.Add(new TranslateTransform()); l.RenderTransform = g; l.RenderTransformOrigin = new Point(.5, .62); l.Opacity = 0; }
      // 1초에 30번만 다시 그린다(투명 창은 그릴 때마다 CPU를 써서, 60번이면 한 코어의 약 11%였음)
      var tm = new System.Windows.Threading.DispatcherTimer(System.Windows.Threading.DispatcherPriority.Render) { Interval = TimeSpan.FromMilliseconds(33) };
      tm.Tick += (s, e) => Tick(); tm.Start();
    }
    double Now { get { return clock.Elapsed.TotalSeconds; } }
    // 새 그림을 위 판에 얹고 0.2초 동안 나타나게 한다. 그동안 새 움직임은 첫 자세로 멈춰 둔다(v1 운영메모)
    public void SetState(string key, ImageSource img, string name) {
      int next = front < 0 ? 0 : 1 - front;
      var im = (Image)((Panel)layers[next]).Children[0]; im.Source = img;
      System.Windows.Automation.AutomationProperties.SetName(im, "하비: " + name);
      keys[next] = key; starts[next] = Now;
      Panel.SetZIndex(layers[next], 1); if (front >= 0) Panel.SetZIndex(layers[front], 0);
      front = next; fadeStart = Reduce ? -1 : Now;
      Tick();
    }
    void Tick() {
      double now = Now;
      for (int i = 0; i < 2; i++) {
        if (keys[i] == null) continue;
        double local = Math.Max(0, now - starts[i] - (i == front ? .2 : 0));   // 나타나는 0.2초 동안 멈춤
        if (i == front && fadeStart >= 0 && now - starts[i] < .2) local = 0;
        Pose p = Reduce ? Zero : PoseOf(keys[i], local);
        var g = (TransformGroup)layers[i].RenderTransform;
        var sc = (ScaleTransform)g.Children[0]; sc.ScaleX = p.SX; sc.ScaleY = p.SY;
        ((RotateTransform)g.Children[1]).Angle = p.R;
        var tr = (TranslateTransform)g.Children[2]; tr.X = p.X * U; tr.Y = p.Y * U;
        if (i == front) {
          Follow.Y = p.Y * U;
          // 07 말고는 지금 이 순간 윤곽까지 따라가 간격을 늘 GAP으로(자리는 가장 왼쪽 순간 기준이라 다른 순간엔 벌어졌음: 256 03에서 25px)
          double now1 = keys[i] == bKey && bContour != null ? ReachAt(keys[i], p, bContour, bSize, bY0, bY1) : double.MaxValue;
          Follow.X = keys[i] == "07" ? 0 : p.X * U + (now1 == double.MaxValue ? 0 : Math.Max(0, now1 - bBase));
        }
      }
      if (front < 0) return;
      double f = fadeStart < 0 ? 1 : Math.Min(1, (now - fadeStart) / .2);
      layers[front].Opacity = f;
      int back = 1 - front; if (keys[back] != null) layers[back].Opacity = f >= 1 ? 0 : 1;
    }
    // 그림의 보이는 왼쪽 윤곽(줄마다 가장 왼쪽 불투명 점, 그림 크기 0~1 비율). 알파 40 이상을 '보임'으로 본다
    public static List<Point> LeftContour(BitmapSource src) {
      var b = new FormatConvertedBitmap(src, PixelFormats.Bgra32, null, 0);
      int w = b.PixelWidth, h = b.PixelHeight; var px = new byte[w * h * 4]; b.CopyPixels(px, w * 4, 0);
      var pts = new List<Point>();
      for (int y = 0; y < h; y++) for (int x = 0; x < w; x++) if (px[(y * w + x) * 4 + 3] >= 40) { pts.Add(new Point((double)x / w, (double)y / h)); break; }
      return pts;
    }
    // 그 상태 움직임 6초 동안 윤곽이 가장 왼쪽으로 가는 x(그림 상자 왼쪽 기준, 화면 단위). 움직임 줄이기면 서 있는 자리
    // 말풍선이 실제로 차지하는 높이(그림 위 기준 y0~y1) 안에 들어오는 점만 센다: 띠 밖(위 새싹·아래 비행기 꼬리)은 말풍선과 겹칠 수 없어서(결정 134 간격 고르게)
    public double LeftReach(string key, List<Point> contour, double size, double y0, double y1) {
      double best = double.MaxValue;
      for (double t = 0; t <= 6; t += 1.0 / 60) {
        best = Math.Min(best, ReachAt(key, Reduce ? Zero : PoseOf(key, t), contour, size, y0, y1));
        if (Reduce) break;
      }
      return best == double.MaxValue ? 0 : best;
    }
    // 한 자세에서 말풍선 높이(y0~y1) 안 윤곽의 가장 왼쪽 x. 옮겨 가는 움직임은 말풍선이 따라가므로 빼고, 07 부르르만 넣는다
    double ReachAt(string key, Pose p, List<Point> contour, double size, double y0, double y1) {
      double best = double.MaxValue, a = p.R * Math.PI / 180, c = Math.Cos(a), s = Math.Sin(a);
      foreach (var q in contour) {
        double dx = (q.X - .5) * size * p.SX, dy = (q.Y - .62) * size * p.SY;   // 중심점(50%, 62%) 기준 크기 바꾸기 → 돌리기 → 옮기기
        double y = .62 * size + dx * s + dy * c; if (y < y0 || y > y1) continue;
        double x = .5 * size + dx * c - dy * s + (key == "07" ? p.X * U : 0); if (x < best) best = x;
      }
      return best;
    }
    // 지금 말풍선 기준(Place-Doing이 넣음): 이 상태 윤곽·높이와 자리 잡을 때 쓴 가장 왼쪽 값
    string bKey; List<Point> bContour; double bSize, bY0, bY1, bBase;
    public void SetBubble(string key, List<Point> contour, double size, double y0, double y1, double reach) { bKey = key; bContour = contour; bSize = size; bY0 = y0; bY1 = y1; bBase = reach; }
    // ---- CSS 시간 곡선 ----
    static double Bez(double x1, double y1, double x2, double y2, double x) {
      if (x <= 0) return 0; if (x >= 1) return 1;
      double t = x;
      for (int i = 0; i < 20; i++) { double cx = 3*x1*t*(1-t)*(1-t) + 3*x2*t*t*(1-t) + t*t*t - x; double d = 3*x1*(1-t)*(1-t) + 6*(x2-x1)*t*(1-t) + 3*(1-x2)*t*t; if (Math.Abs(cx) < 1e-6 || d == 0) break; t -= cx / d; t = Math.Max(0, Math.Min(1, t)); }
      return 3*y1*t*(1-t)*(1-t) + 3*y2*t*t*(1-t) + t*t*t;
    }
    static double InOut(double x) { return Bez(.42, 0, .58, 1, x); }
    static double Lerp(double a, double b, double k) { return a + (b - a) * k; }
    static Pose Mix(Pose a, Pose b, double k) { return new Pose(Lerp(a.X, b.X, k), Lerp(a.Y, b.Y, k), Lerp(a.R, b.R, k), Lerp(a.SX, b.SX, k), Lerp(a.SY, b.SY, k)); }
    // 키프레임 목록(위치 0~1, 자세, 그 구간 곡선)
    static Pose Frames(double p, double[] at, Pose[] v, Func<double, double>[] ease) {
      for (int i = 0; i < at.Length - 1; i++) if (p <= at[i + 1]) { double k = (p - at[i]) / (at[i + 1] - at[i]); return Mix(v[i], v[i + 1], ease[i](k)); }
      return v[v.Length - 1];
    }
    static double Loop(double t, double len) { return (t % len) / len; }
    static double Alt(double t, double len) { int n = (int)(t / len); double p = (t % len) / len; return n % 2 == 1 ? 1 - p : p; }
    static Pose Idle(double t) { var p = Loop(t, 3.2); Func<double, double> e = InOut; return Frames(p, new[] { 0, .5, 1.0 }, new[] { new Pose(0, 0, -1, 1, 1), new Pose(0, -6, 1, 1, 1), new Pose(0, 0, -1, 1, 1) }, new[] { e, e }); }
    static Pose PoseOf(string k, double t) {
      Func<double, double> io = InOut, lin = x => x, eo = x => Bez(0, 0, .58, 1, x), ei = x => Bez(.42, 0, 1, 1, x), ease = x => Bez(.25, .1, .25, 1, x);
      switch (k) {
        case "01": return Idle(t);
        case "02": return Frames(Loop(t, 2.4), new[] { 0, .25, .5, .75, 1.0 },
          new[] { new Pose(0, 0, 0, 1, 1), new Pose(0, -2, 2, 1, 1), new Pose(0, -4, 0, 1, 1), new Pose(0, -2, 2, 1, 1), new Pose(0, 0, 0, 1, 1) }, new[] { io, io, io, io });
        case "03": { double k3 = io(Alt(t, 1.8)); return Mix(new Pose(-8, 0, -3, 1, 1), new Pose(8, 0, 3, 1, 1), k3); }
        case "04": return Frames(Loop(t, 2.0), new[] { 0, .12, .24, .30, .42, .54, .60, 1.0 },
          new[] { new Pose(0, 0, 0, 1, 1), new Pose(0, -14, 0, .97, 1.04), new Pose(0, 0, 0, 1.05, .95), new Pose(0, 0, 0, 1, 1), new Pose(0, -10, 0, 1, 1), new Pose(0, 0, 0, 1.04, .96), new Pose(0, 0, 0, 1, 1), new Pose(0, 0, 0, 1, 1) },
          new[] { eo, ei, eo, eo, ei, eo, ease });
        case "05": return Mix(new Pose(0, 0, -2.5, 1, 1), new Pose(0, -3, 2.5, 1, 1), io(Alt(t, .6)));
        case "06": {
          if (t >= .9) return Idle(t - .9);   // 한 번 뛰고 기다림 움직임(그림은 06 그대로)
          Func<double, double> sp = x => Bez(.3, 1.6, .5, 1, x);
          return Frames(t / .9, new[] { 0, .35, .70, 1.0 }, new[] { new Pose(0, 0, 0, 1, 1), new Pose(0, -20, -4, 1.12, 1.12), new Pose(0, 0, 0, 1.06, .94), new Pose(0, 0, 0, 1, 1) }, new[] { sp, sp, sp });
        }
        case "07": {
          if (t < .5) return Frames(t / .5, new[] { 0, .167, .333, .5, .667, .833, 1.0 },   // 부르르
            new[] { new Pose(0, 0, 0, 1, 1), new Pose(-6, 0, 0, 1, 1), new Pose(6, 0, 0, 1, 1), new Pose(-4, 0, 0, 1, 1), new Pose(4, 0, 0, 1, 1), new Pose(-2, 0, 0, 1, 1), new Pose(0, 0, 0, 1, 1) }, new[] { lin, lin, lin, lin, lin, lin });
          if (t < .9) return Mix(new Pose(0, 0, 0, 1, 1), new Pose(0, 5, 5, 1, 1), eo((t - .5) / .4));   // 고꾸라짐(결정 117)
          return Mix(new Pose(0, 5, 4, 1, 1), new Pose(0, 5, 6, 1, 1), io(Alt(t + 1.1, 4)));   // 4°↔6° 천천히(5°에서 이어 받음)
        }
      }
      return Zero;
    }
  }

  // 다른 캐릭터 창 찾기와 자리 잡기(결정 115). 좌표는 모두 화면 실제 픽셀.
  public static class Place {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
    [StructLayout(LayoutKind.Sequential)] struct MONITORINFO { public int cb; public RECT rcMonitor, rcWork; public int dwFlags; }
    delegate bool EnumProc(IntPtr h, IntPtr l);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc cb, IntPtr l);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern bool IsIconic(IntPtr h);
    [DllImport("user32.dll")] static extern int GetWindowLong(IntPtr h, int i);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("dwmapi.dll")] static extern int DwmGetWindowAttribute(IntPtr h, int a, out int v, int size);
    [DllImport("user32.dll")] static extern IntPtr MonitorFromRect(ref RECT r, int flags);
    [DllImport("user32.dll")] static extern bool GetMonitorInfo(IntPtr m, ref MONITORINFO mi);
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int hgt, uint flags);
    static readonly string[] SkipClass = { "Shell_TrayWnd", "Shell_SecondaryTrayWnd", "Progman", "WorkerW", "tooltips_class32", "#32768", "Windows.UI.Core.CoreWindow", "MSCTFIME UI", "IME", "ThumbnailDeviceHelperWnd" };
    public static string Report = "";

    // 피할 창: (1) 피할창.txt의 낱말이 창 제목이나 프로그램 이름에 들어 있음, 또는
    //          (2) 항상 위(TOPMOST) + 투명 창(LAYERED)이나 도구 창(TOOLWINDOW)이고, 화면 작업 영역의 절반보다 작고, 가로·세로 32px 이상
    //          보이지 않는 창·최소화·가려진(cloaked) 창·작업 표시줄·바탕화면·풍선 도움말과 이 프로그램 자신의 창은 뺀다.
    public static List<RECT> Blockers(string[] names) {
      var list = new List<RECT>(); var sb = new StringBuilder();
      uint self = (uint)Process.GetCurrentProcess().Id;
      EnumWindows((h, l) => {
        if (!IsWindowVisible(h) || IsIconic(h)) return true;
        uint pid; GetWindowThreadProcessId(h, out pid); if (pid == self) return true;
        int cloaked; if (DwmGetWindowAttribute(h, 14, out cloaked, 4) == 0 && cloaked != 0) return true;
        var c = new StringBuilder(256); GetClassName(h, c, 256); if (Array.IndexOf(SkipClass, c.ToString()) >= 0) return true;
        RECT r; GetWindowRect(h, out r); int w = r.R - r.L, hh = r.B - r.T; if (w < 32 || hh < 32) return true;
        var t = new StringBuilder(256); GetWindowText(h, t, 256); string title = t.ToString(), proc = "";
        try { proc = Process.GetProcessById((int)pid).ProcessName; } catch { }
        bool named = false;
        foreach (var n in names) if (n.Length > 0 && (title.IndexOf(n, StringComparison.OrdinalIgnoreCase) >= 0 || proc.Equals(n, StringComparison.OrdinalIgnoreCase))) named = true;
        int ex = GetWindowLong(h, -20);
        bool overlay = (ex & 0x8) != 0 && (ex & (0x80000 | 0x80)) != 0;
        if (overlay && !named) { RECT wa = WorkArea(r); if ((double)w * hh > .5 * (wa.R - wa.L) * (wa.B - wa.T)) return true; }
        if (named || overlay) { list.Add(r); sb.AppendFormat("{0}|{1}|{2},{3} {4}x{5}; ", proc, title, r.L, r.T, w, hh); }
        return true;
      }, IntPtr.Zero);
      Report = sb.ToString();
      return list;
    }
    public static RECT WorkArea(RECT r) { var m = MonitorFromRect(ref r, 2); var mi = new MONITORINFO(); mi.cb = Marshal.SizeOf(mi); GetMonitorInfo(m, ref mi); return mi.rcWork; }
    static bool Hit(RECT a, RECT b) { return a.L < b.R && b.L < a.R && a.T < b.B && b.T < a.B; }
    static RECT Rect(int x, int y, int w, int h) { var r = new RECT(); r.L = x; r.T = y; r.R = x + w; r.B = y + h; return r; }
    static bool Inside(RECT a, RECT wa) { return a.L >= wa.L && a.T >= wa.T && a.R <= wa.R && a.B <= wa.B; }
    // 원하는 자리(x,y)를 화면 안으로 넣고, 피할 창과 겹치면 오른쪽 → 왼쪽 → 위 → 아래 순서로 비킨다. 돌려주는 값 = 새 x,y
    public static int[] Choose(int x, int y, int w, int h, List<RECT> blockers, int gap) {
      var wa = WorkArea(Rect(x, y, w, h));
      x = Math.Max(wa.L, Math.Min(x, wa.R - w)); y = Math.Max(wa.T, Math.Min(y, wa.B - h));
      var d = Rect(x, y, w, h);
      Func<RECT, bool> free = c => { if (!Inside(c, wa)) return false; foreach (var b in blockers) if (Hit(c, b)) return false; return true; };
      if (free(d)) return new[] { x, y };
      foreach (var b in blockers) {
        if (!Hit(d, b)) continue;
        int cy = Math.Max(wa.T, Math.Min(y, wa.B - h)), cx = Math.Max(wa.L, Math.Min(x, wa.R - w));
        var cands = new[] { Rect(b.R + gap, cy, w, h), Rect(b.L - gap - w, cy, w, h), Rect(cx, b.T - gap - h, w, h), Rect(cx, b.B + gap, w, h) };
        foreach (var c in cands) if (free(c)) return new[] { c.L, c.T };
      }
      return new[] { x, y };   // 비킬 곳이 없으면 원래 자리
    }
  }
}
'@

# 크기(결정 134 시험용 -Size). 기획 수치는 120px 기준 → u배. 위 여백은 04 물음표·07 낙서 구름·06 점프가 위로 나가지 않게
$u = $Size / 120; $topM = [Math]::Max(15, 15 * $u) + 3; $botM = [Math]::Max(14, 8 * $u); $rightM = [Math]::Max(10, 12 * $u)
$SX = 340; $SX0 = $SX   # 하비 그림 상자 왼쪽. 그 왼쪽은 말풍선 자리(320 + 간격 8 + 여유). 더 긴 글이면 창을 왼쪽으로 넓힌다(Grow-Left, 하비 화면 자리 그대로). 빈 곳은 완전 투명이라 클릭은 뒤 창으로
$GAP = 8    # 말풍선 오른쪽 끝 ↔ 하비 보이는 그림 왼쪽 끝 간격(화면 배율만큼 커짐)
$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="하비" WindowStyle="None" AllowsTransparency="True" Background="Transparent" Topmost="True"
        ShowInTaskbar="False" ResizeMode="NoResize" ShowActivated="False" Width="{W}" Height="{H}" Opacity="0"
        FontFamily="Malgun Gothic" UseLayoutRounding="True">
  <Canvas x:Name="Root">
    <!-- 지금 하는 일 한 줄(결정 130·132·134): 하비 왼쪽. 자리는 Place-Doing이 상태별로 잡는다 -->
    <!-- 말풍선 상자: 오른쪽 끝(Canvas.Right)만 정하고 글 길이는 WPF가 왼쪽으로 늘린다. 세로는 상자 가운데 -->
    <Grid x:Name="DoingBox" Height="60">
      <Border x:Name="Doing" Opacity="0" Background="#F1EBFD" BorderBrush="#CDBDF0" BorderThickness="1" CornerRadius="16" Padding="12,5"
              HorizontalAlignment="Right" VerticalAlignment="Center">
        <TextBlock x:Name="DoingText" Foreground="#3A2770" FontWeight="Bold" FontSize="14.4" TextWrapping="NoWrap"/>
      </Border>
    </Grid>
    <Grid x:Name="Stage" Canvas.Left="{SX}" Canvas.Top="{TOP}" Width="{SIZE}" Height="{SIZE}" Cursor="SizeAll" Background="#01FFFFFF">
      <!-- [쓰다듬기 2] Pet = 새싹 판정(투명). 그림과 같은 판 안이라 둥실 움직임을 저절로 따라간다 -->
      <Grid x:Name="L0"><Image RenderOptions.BitmapScalingMode="HighQuality"/><Ellipse x:Name="Pet0" Fill="Transparent" Cursor="Hand" HorizontalAlignment="Left" VerticalAlignment="Top"/></Grid>
      <Grid x:Name="L1"><Image RenderOptions.BitmapScalingMode="HighQuality"/><Ellipse x:Name="Pet1" Fill="Transparent" Cursor="Hand" HorizontalAlignment="Left" VerticalAlignment="Top"/></Grid>
      <Grid.ContextMenu>
        <!-- 우클릭 메뉴 A안 흰 카드(결정 145·146, 수치는 하비_메뉴시안_v1\디자인_명세.md). 나타날 때 효과 없음. Margin 12 = 그림자 자리 -->
        <ContextMenu x:Name="Menu" HasDropShadow="False" Placement="MousePoint" HorizontalOffset="-12" VerticalOffset="-12"
                     FontFamily="Pretendard, Malgun Gothic" FontSize="13" Foreground="#2B2540">
          <ContextMenu.Template>
            <ControlTemplate TargetType="ContextMenu">
              <Border Margin="12" Background="White" BorderBrush="#E3DAF7" BorderThickness="1" CornerRadius="12" Padding="6" MinWidth="232" MaxWidth="360">
                <Border.Effect><DropShadowEffect Color="#3A2770" Opacity="0.18" BlurRadius="18" ShadowDepth="4" Direction="270"/></Border.Effect>
                <StackPanel IsItemsHost="True" KeyboardNavigation.DirectionalNavigation="Cycle"/>
              </Border>
            </ControlTemplate>
          </ContextMenu.Template>
          <ContextMenu.Resources>
            <Style TargetType="MenuItem">
              <Setter Property="Template"><Setter.Value>
                <ControlTemplate TargetType="MenuItem">
                  <Border x:Name="Bd" Background="Transparent" CornerRadius="8" MinHeight="{TemplateBinding MinHeight}">
                    <ContentPresenter ContentSource="Header" VerticalAlignment="Center" RecognizesAccessKey="False"/>
                  </Border>
                  <ControlTemplate.Triggers>
                    <Trigger Property="IsHighlighted" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F1EBFD"/></Trigger>
                    <Trigger Property="IsPressed" Value="True"><Setter TargetName="Bd" Property="Background" Value="#E4D9FB"/></Trigger>
                  </ControlTemplate.Triggers>
                </ControlTemplate>
              </Setter.Value></Setter>
            </Style>
          </ContextMenu.Resources>
        </ContextMenu>
      </Grid.ContextMenu>
    </Grid>
  </Canvas>
</Window>
'@
$xaml = $xaml.Replace('{W}', [string]($SX + $Size + $rightM)).Replace('{H}', [string]($topM + $Size + $botM)).Replace('{SX}', [string]$SX).Replace('{TOP}', [string]$topM).Replace('{SIZE}', [string]$Size)
# 메모: Stage 바탕 #01FFFFFF(거의 투명)는 하비 그림 사이 빈 곳도 잡아 끌 수 있게 하려는 것. 글 칸 빈 곳은 완전 투명이라 클릭이 뒤 창으로 간다.

try {
    $win = [Windows.Markup.XamlReader]::Parse($xaml)
    $doing = $win.FindName('Doing'); $doingBox = $win.FindName('DoingBox'); $doingText = $win.FindName('DoingText'); $stage = $win.FindName('Stage')
    $reduce = -not [Windows.SystemParameters]::ClientAreaAnimation
    $anim = New-Object Habi.Anim($win.FindName('L0'), $win.FindName('L1')); $anim.Reduce = $reduce; $anim.U = $u
    $win.FindName('DoingBox').RenderTransform = $anim.Follow

    $names = @{ '01' = '기다림'; '02' = '자료 읽는 중'; '03' = '조사 중'; '04' = '질문 있음'; '05' = '만드는 중'; '06' = '완료'; '07' = '막힘·오류' }
    $img = @{}
    foreach ($k in $names.Keys) {   # 파일을 잡고 있지 않게 바로 읽어 둔다(지우기·업데이트가 막히지 않게)
        $b = New-Object Windows.Media.Imaging.BitmapImage; $b.BeginInit(); $b.CacheOption = 'OnLoad'
        $b.UriSource = [Uri](Join-Path $PSScriptRoot "그림\habi_${k}_256.png"); $b.EndInit(); $b.Freeze(); $img[$k] = $b
    }
    # 상태별 말풍선 기준(결정 134): 보이는 그림 왼쪽 윤곽이 그 상태 움직임 중 가장 왼쪽으로 가는 x(그림 상자 왼쪽 기준)
    # 말풍선 오른쪽 끝 자리 = 그림 윤곽 중 말풍선이 실제로 걸치는 높이(그림 62% ± 말풍선 높이/2) 안에서 가장 왼쪽 - 간격
    $contour = @{}; foreach ($k in $img.Keys) { $contour[$k] = [Habi.Anim]::LeftContour($img[$k]) }
    $reachCache = @{}
    function Reach {
        $h = [Math]::Round($doing.DesiredSize.Height, 1); if ($h -le 0) { $h = 29 }
        $key = "$($script:cur)|$h"; $y0 = 0.62 * $Size - $h / 2
        if (-not $reachCache.ContainsKey($key)) { $reachCache[$key] = $anim.LeftReach($script:cur, $contour[$script:cur], $Size, $y0, $y0 + $h) }
        $anim.SetBubble($script:cur, $contour[$script:cur], $Size, $y0, $y0 + $h, $reachCache[$key])
        $reachCache[$key]
    }
    Log ("말풍선 기준(크기 $Size, 말풍선 높이 29): " + (($img.Keys | Sort-Object | ForEach-Object { "$_=$([Math]::Round($anim.LeftReach($_, $contour[$_], $Size, 0.62 * $Size - 14.5, 0.62 * $Size + 14.5), 1))" }) -join ' '))
    $script:cur = $null; $script:lastDoing = ''; $script:lastWrite = [datetime]::MinValue

    # [쓰다듬기 3] 새싹 가운데(256px 그림에서 잰 값)와 판정 반지름(48×34, 새싹은 약 25×16). 그림을 바꾸면 다시 잰다
    $sprout = @{ '01' = 135, 46; '02' = 136, 43; '03' = 105, 55; '04' = 132, 44; '05' = 143, 43; '06' = 135, 44; '07' = 122, 58 }
    $pets = $win.FindName('Pet0'), $win.FindName('Pet1'); $petU = $Size / 256
    foreach ($e in $pets) { $e.Width = 96 * $petU; $e.Height = 68 * $petU }
    function Place-Pet($k) { foreach ($e in $pets) { $e.Margin = [Windows.Thickness]::new(($sprout[$k][0] - 48) * $petU, ($sprout[$k][1] - 34) * $petU, 0, 0) } }
    function Set-HabiState($k) {
        if (-not $img.ContainsKey($k) -or $k -eq $script:cur) { return }
        $anim.SetState($k, $img[$k], $names[$k]); $script:cur = $k; Place-Doing; Place-Pet $k   # [쓰다듬기 4]
    }
    # 오른쪽 끝 고정 = 그림 상자 왼쪽 + 이 상태 기준 - 간격, 글이 길면 왼쪽으로만 늘어남. 세로 가운데 = 그림 높이 62%(모든 상태 같음)
    function Place-Doing {
        if (-not $script:cur) { return }
        [Windows.Controls.Canvas]::SetRight($doingBox, $win.Width - ($script:SX + (Reach) - $GAP))
        [Windows.Controls.Canvas]::SetTop($doingBox, $topM + 0.62 * $Size - 30)
    }
    # 글이 바뀔 때만 나타나 3초 뒤 사라진다. 보이는 중에 새 글이 오면 바로 바꾸고 3초를 다시 센다. 같은 글은 다시 안 띄움
    $hideTimer = New-Object Windows.Threading.DispatcherTimer; $hideTimer.Interval = [TimeSpan]::FromSeconds(3)
    function Fade($to) {
        $ms = if ($reduce) { 0 } else { 250 }
        $doing.BeginAnimation([Windows.UIElement]::OpacityProperty, (New-Object Windows.Media.Animation.DoubleAnimation($to, [TimeSpan]::FromMilliseconds($ms))))
    }
    $script:queue = @()
    $hideTimer.Add_Tick({ $hideTimer.Stop(); if ($script:queue.Count) { $n, $script:queue = $script:queue; Show-Line $n } else { Fade 0 } })   # 일이 여럿이면 3초씩 차례로(결정 142)
    function Show-Doing($text) {
        if (-not $text -or $text -eq $script:lastDoing) { return }
        $script:lastDoing = $text
        $first, $script:queue = @($text -split '\|' | ForEach-Object { $_.Trim() } | Where-Object { $_ })   # 새 글이 오면 남은 줄은 버리고 새 것부터
        if ($null -eq $script:queue) { $script:queue = @() } else { $script:queue = @($script:queue) }
        Show-Line $first
    }
    function Show-Line($text) {
        $doingText.Text = $text
        # 칸(208)에 안 들어가면 한 단계 작게(0.78rem), 320도 넘으면 한 단계 더(0.7rem). 말줄임(…)은 쓰지 않는다(결정 132).
        # 그래도 말풍선 자리보다 길면 창을 왼쪽으로 넓혀 다 보이게 하고 로그만 남긴다(요약은 하비 몫)
        $doingText.FontSize = 14.4; $doing.Padding = '12,5'
        $doing.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
        if ($doing.DesiredSize.Width -gt 208) {
            $doingText.FontSize = 12.48; $doing.Padding = '8,5'
            $doing.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
            if ($doing.DesiredSize.Width -gt 208) { Log "한 줄 글이 칸보다 김(요약 필요): $text" }
            if ($doing.DesiredSize.Width -gt 320) {
                $doingText.FontSize = 11.2; $doing.Padding = '7,4'
                $doing.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
            }
        }
        $need = [Math]::Ceiling($doing.DesiredSize.Width + 12 - ($script:SX + (Reach) - $GAP))
        if ($need -gt 0) { try { Grow-Left $need } catch { Log "창 넓히기 오류: $_" } }
        Place-Doing
        try { Fit-Doing } catch { Log "말풍선 자리 오류: $_" }
        [Windows.Automation.AutomationProperties]::SetName($doing, $text)
        Fade 1; $hideTimer.Stop(); $hideTimer.Start()
    }
    function Read-State {
        try {
            if (-not (Test-Path -LiteralPath $state)) { return }
            $w = (Get-Item -LiteralPath $state).LastWriteTimeUtc
            if ($w -eq $script:lastWrite) {   # 파일이 그대로여도 '다 됐어요'가 5분 지나면 기다림으로(결정 223)
                if ($script:lastS) { $k = Get-ShownState $script:lastS (Get-Date); if ($k -ne $script:cur) { Set-HabiState $k; Log "완료 뒤 새 일 없이 5분: $k" } }
                return
            }
            $fs = New-Object IO.FileStream($state, 'Open', 'Read', 'ReadWrite, Delete')
            try { $txt = (New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)).ReadToEnd() } finally { $fs.Dispose() }
            $s = $txt | ConvertFrom-Json
            $script:lastWrite = $w; $script:lastS = $s
            if ($s.state) { Set-HabiState (Get-ShownState $s (Get-Date)) }
            if ($s.doing) { Show-Doing ([string]$s.doing) }
        } catch { }   # 쓰는 중이라 반쪽짜리면 다음 0.5초에 다시 읽는다
    }

    # ---- 자리 잡기 ----
    $avoidFile = Join-Path $PSScriptRoot '피할창.txt'
    $avoidNames = @(if (Test-Path $avoidFile) { Get-Content $avoidFile -Encoding UTF8 | ForEach-Object { $_.Trim() } | Where-Object { $_ -and -not $_.StartsWith('#') } })
    $script:userMoved = $false
    function Get-Hwnd { (New-Object Windows.Interop.WindowInteropHelper($win)).Handle }
    function Get-Rect { $r = New-Object Habi.Place+RECT; [void][Habi.Place]::GetWindowRect((Get-Hwnd), [ref]$r); $r }
    function Move-Habi($x, $y) { [void][Habi.Place]::SetWindowPos((Get-Hwnd), [IntPtr](-1), $x, $y, 0, 0, 0x0001 -bor 0x0010) }   # NOSIZE|NOACTIVATE, 항상 위
    function Grow-Left($d) {
        # 창을 왼쪽으로 d만큼 넓힌다. 하비 그림은 화면에서 그대로(그림 상자를 d만큼 오른쪽으로, 창을 d만큼 왼쪽으로)
        $r = Get-Rect; $scale = [Windows.Media.VisualTreeHelper]::GetDpi($win).DpiScaleX
        $script:SX += $d; [Windows.Controls.Canvas]::SetLeft($stage, $script:SX); $win.Width += $d
        Move-Habi ($r.L - [int][Math]::Round($d * $scale)) $r.T
        Log "긴 글이라 창을 왼쪽으로 $d 넓힘(하비 자리 그대로)"
    }
    function Off-X { [int][Math]::Round(($script:SX - $SX0) * [Windows.Media.VisualTreeHelper]::GetDpi($win).DpiScaleX) }   # 넓힌 만큼(픽셀). 기억 자리는 넓히기 전 창 기준으로 쓴다
    function Fit-Doing {
        # 하비를 화면 왼쪽 끝에 끌어다 놓아 말풍선이 화면 밖으로 나가면, 하비 창을 그만큼 오른쪽으로 비킨다(기억한 자리는 그대로 둠)
        $r = Get-Rect; $scale = [Windows.Media.VisualTreeHelper]::GetDpi($win).DpiScaleX
        $doing.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity))
        $leftDip = $script:SX + (Reach) - $GAP - $doing.DesiredSize.Width
        $leftPx = $r.L + [int][Math]::Floor($leftDip * $scale)
        $wa = [Habi.Place]::WorkArea($r)
        if ($leftPx -lt $wa.L) { Move-Habi ($r.L + $wa.L - $leftPx) $r.T; Log "말풍선이 화면 밖이라 오른쪽으로 $($wa.L - $leftPx)px 비킴" }
    }
    function Place-Habi([switch]$Reset) {
        $r = Get-Rect; $w = $r.R - $r.L; $h = $r.B - $r.T
        $scale = $w / $win.ActualWidth
        $saved = if (-not $Reset -and (Test-Path $posFile)) { try { Get-Content $posFile -Raw | ConvertFrom-Json } catch { $null } }
        if ($saved) { $x = [int]$saved.x - (Off-X); $y = [int]$saved.y }
        else {   # 처음: 주 모니터 작업 영역 오른쪽 아래
            $wa = [Windows.SystemParameters]::WorkArea
            $x = [int](($wa.Right) * $scale) - $w - [int](12 * $scale); $y = [int](($wa.Bottom) * $scale) - $h - [int](8 * $scale)
        }
        $bl = [Habi.Place]::Blockers([string[]]$avoidNames)
        $p = [Habi.Place]::Choose($x, $y, $w, $h, $bl, [int](8 * $scale))
        if ($p[0] -ne $r.L -or $p[1] -ne $r.T) {
            Move-Habi $p[0] $p[1]
            Log "자리: 원하는 곳 $x,$y → $($p[0]),$($p[1]) (피할 창: $([Habi.Place]::Report))"
        }
    }

    # 대화 열기(결정 135·137): 상태알림.py --talk last|new|<대화 id> 가 클로드 앱에서 그 대화를 연다
    $talkPy = Join-Path (Split-Path $PSScriptRoot -Parent) '상태알림.py'
    function Open-Talk([string]$which) {
        if (-not $Py -or -not (Test-Path $Py)) { $script:Py = (Get-Command pythonw, python -ErrorAction SilentlyContinue | Select-Object -First 1).Source }
        if (-not $Py) { Log '대화 열기: 파이썬을 못 찾음'; return }
        try { Start-Process $Py -ArgumentList @("`"$talkPy`"", '--talk', $which) -WindowStyle Hidden; Log "대화 열기: $which" } catch { Log "대화 열기 오류: $_" }
    }
    # [쓰다듬기 5] 첫 쓰다듬기 "간지러워요" → 10초 안에 한 번 더 → 게임(하비놀이.ps1, 따로 도는 프로그램)
    $script:pet = New-Pet; $script:petLast = $null; $script:game = $null; $petClock = [Diagnostics.Stopwatch]::StartNew()
    function Get-GamePos {   # 하비 창 바로 위(말풍선을 안 가림), 자리가 없으면 옆·아래. 496×310 = 게임 창 바깥 크기(배율 100%)
        $r = Get-Rect; $k = [Windows.Media.VisualTreeHelper]::GetDpi($win).DpiScaleX; $w = [int](496 * $k); $h = [int](310 * $k)
        $bl = [Habi.Place]::Blockers([string[]]$avoidNames); $bl.Add($r)
        [Habi.Place]::Choose($r.L + [int](($script:SX + $Size) * $k) - $w, $r.T - $h - [int](8 * $k), $w, $h, $bl, [int](8 * $k))
    }
    function Open-Game {
        $f = Join-Path $PSScriptRoot '하비놀이.ps1'; if (-not (Test-Path -LiteralPath $f)) { Log '게임 파일 없음'; return }
        # -Owner: 이 창이 닫히거나 업데이트로 꺼지면 게임도 스스로 닫힘. -Seen: 지금 상태(이미 '다 됐어요'였으면 알리지 않게)
        $at = (Get-GamePos) -join ','; $more = "-Owner $PID -Seen $(if ($script:lastS.state) { $script:lastS.state } else { 'none' })"; if ($Py) { $more += " -Py `"$Py`"" }
        $script:game = Start-Process powershell.exe -PassThru -WindowStyle Hidden -ArgumentList "-NoProfile -STA -ExecutionPolicy Bypass -File `"$f`" -At `"$at`" $more"
        Log "게임 열기: $at (PID $($script:game.Id))"
    }
    function Move-Pet([double]$x, [double]$t, [bool]$pressed) {
        if (-not (Step-Pet $script:pet $x $t $pressed (6 * $Size / 128))) { return }
        $act = Get-PetAct $script:petLast $t ($script:game -and -not $script:game.HasExited)
        if ($act -eq 'tickle') { $script:petLast = $t; Show-Line '간지러워요' }
        elseif ($act -eq 'fly') { $script:petLast = $null; Show-Line '한 번 날아 볼까요?'; Open-Game }
    }
    foreach ($e in $pets) { $e.Add_MouseMove({ param($s, $e)
        try { Move-Pet $e.GetPosition($stage).X $petClock.Elapsed.TotalSeconds ($e.LeftButton -eq 'Pressed' -or $e.RightButton -eq 'Pressed') } catch { Log "쓰다듬기 오류: $_" } }) }
    $stage.Add_MouseLeftButtonDown({
        param($s, $e)
        if ($e.ClickCount -ge 2) { Open-Talk 'last'; return }   # 두 번 누르면 마지막 하비 대화로
        $b = Get-Rect
        try { $win.DragMove() } catch {}
        $r = Get-Rect
        if ($r.L -eq $b.L -and $r.T -eq $b.T) { return }   # 누르기만 하고 안 움직였으면 자리 기억 안 함
        $script:userMoved = $true   # 직접 옮긴 자리를 우선하고 이번 실행 동안 자동 비키기를 멈춘다
        [IO.File]::WriteAllText($posFile, (@{ x = $r.L + (Off-X); y = $r.T } | ConvertTo-Json -Compress))
        Log "사용자가 옮김: $($r.L),$($r.T)"
    })
    # 오른쪽 클릭 메뉴: 열 때마다 대화목록.json에서 행사별 대화(최근 5개)를 다시 읽는다. 모양은 A안 흰 카드(결정 146)
    $menu = $win.FindName('Menu')
    $ICON_PATH = @{   # 이름 주의: PowerShell은 대소문자를 안 가려 $icon과 겹치면 안 됨
        talk  = 'M5,3 H11 A3,3 0 0 1 14,6 V8 A3,3 0 0 1 11,11 H8.5 L4.5,13.8 L5.5,11 H5 A3,3 0 0 1 2,8 V6 A3,3 0 0 1 5,3 Z'
        plane = 'M2,7.5 L14,2.5 L10.5,14 L7.5,9.5 Z M7.5,9.5 L14,2.5'
        new   = 'M8,2 A6,6 0 1 1 7.99,2 Z M8,5 V11 M5,8 H11'
        home  = 'M8,3 A5,5 0 1 1 7.99,3 Z M8,0.5 V3 M8,13 V15.5 M0.5,8 H3 M13,8 H15.5'
        close = 'M4,4 L12,12 M12,4 L4,12'
        update = 'M13,8 A5,5 0 1 1 11.5,4.5 M11.8,1.8 V4.8 H8.8'
        check = 'M7,2.5 A4.5,4.5 0 1 1 6.99,2.5 Z M10.3,10.3 L14,14'
        idea  = 'M8,1.8 A4.4,4.4 0 0 1 10.6,9.8 V11.2 H5.4 V9.8 A4.4,4.4 0 0 1 8,1.8 Z M6,13.4 H10 M7,15 H9'   # 전구(제안하기)
    }
    $progDir = Split-Path $PSScriptRoot -Parent   # {프로그램}
    function Start-Tool($file, $extra = '') {   # 하비 지금 업데이트 / 하비 점검 (결정 161: 바탕화면 대신 이 메뉴와 시작 메뉴에)
        $f = Join-Path $progDir $file; if (-not (Test-Path $f)) { return }
        Start-Process powershell.exe -WindowStyle Hidden -ArgumentList "-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$f`" $extra".TrimEnd()
    }
    $HOT = '#3A2770'; $GREY = '#6B6480'
    function Brush($c) { [Windows.Media.BrushConverter]::new().ConvertFromString($c) }
    function New-Text($text, $size, $weight, $color) {
        $tb = New-Object Windows.Controls.TextBlock; $tb.Text = $text; $tb.FontSize = $size; $tb.FontWeight = $weight
        $tb.Foreground = Brush $color; $tb.VerticalAlignment = 'Center'; $tb
    }
    # 마우스 올림·키보드 선택(IsHighlighted)이면 글자·회색 아이콘을 #3A2770으로. 보라·민트 아이콘은 그 색 그대로(명세 3절)
    $hotDesc = [ComponentModel.DependencyPropertyDescriptor]::FromProperty([Windows.Controls.MenuItem]::IsHighlightedProperty, [Windows.Controls.MenuItem])
    $script:recolor = @{}
    function Add-Row($icon, $iconColor, $content, $action, [double]$h = 34) {
        $mi = New-Object Windows.Controls.MenuItem; $mi.MinHeight = $h; $dot = $null
        $dock = New-Object Windows.Controls.DockPanel; $dock.Margin = '12,0,16,0'
        $box = New-Object Windows.Controls.Grid; $box.Width = 16; $box.Height = 16; $box.Margin = '0,0,10,0'; $box.VerticalAlignment = 'Center'
        $path = New-Object Windows.Shapes.Path; $path.Data = [Windows.Media.Geometry]::Parse($ICON_PATH[$icon]); $path.Stroke = Brush $iconColor
        $path.StrokeThickness = 1.5; $path.StrokeStartLineCap = 'Round'; $path.StrokeEndLineCap = 'Round'; $path.StrokeLineJoin = 'Round'
        [void]$box.Children.Add($path)
        if ($icon -eq 'home') { $dot = New-Object Windows.Shapes.Path; $dot.Data = [Windows.Media.Geometry]::Parse('M8,6.6 A1.4,1.4 0 1 1 7.99,6.6 Z'); $dot.Fill = Brush $iconColor; [void]$box.Children.Add($dot) }
        [Windows.Controls.DockPanel]::SetDock($box, 'Left'); [void]$dock.Children.Add($box); [void]$dock.Children.Add($content)
        $mi.Header = $dock; $mi.Add_Click($action)
        $parts = @()   # [요소, 평소 색, 속성]
        if ($iconColor -eq $GREY) { $parts += , @($path, $iconColor, 'Stroke'); if ($dot) { $parts += , @($dot, $iconColor, 'Fill') } }
        $els = @($content); if ($content -is [Windows.Controls.Panel]) { $els += @($content.Children) }
        foreach ($tb in @($els)) { if ($tb -is [Windows.Controls.TextBlock]) { $els += @($tb.Inlines) } }
        foreach ($el in $els) { if ($el -and $el.PSObject.Properties['Foreground'] -and $el.Foreground) { $parts += , @($el, $el.Foreground.ToString(), 'Foreground') } }
        $script:recolor[$mi] = $parts
        $hotDesc.AddValueChanged($mi, { param($s, $e) foreach ($q in $script:recolor[$s]) { $q[0].($q[2]) = Brush $(if ($s.IsHighlighted) { $HOT } else { $q[1] }) } })
        [void]$menu.Items.Add($mi); $mi
    }
    function Add-Plain($element, [double]$h) {   # 누를 수 없는 줄(머리말·안내·구분선): 키보드도 건너뛴다
        $mi = New-Object Windows.Controls.MenuItem; $mi.Header = $element; $mi.MinHeight = $h; $mi.IsEnabled = $false; $mi.Focusable = $false; $mi.IsHitTestVisible = $false
        [void]$menu.Items.Add($mi)
    }
    function New-EventText($ev, [double]$size) {   # '2702 삼성 오사카' → [2702 보라 SemiBold] [삼성 오사카 + 이어서 회색], 넘치면 이름 칸만 줄바꿈(둘째 줄은 번호 뒤에서)
        $name = ($ev -replace '_', ' ').Trim(); $num = ''
        if ($name -match '^(\d{4})\s*(.*)$') { $num = $Matches[1]; $name = $Matches[2] }
        $g = New-Object Windows.Controls.Grid; $g.VerticalAlignment = 'Center'
        foreach ($w in 'Auto', '*') { $cd = New-Object Windows.Controls.ColumnDefinition; $cd.Width = [Windows.GridLengthConverter]::new().ConvertFromString($w); $g.ColumnDefinitions.Add($cd) }
        if ($num) { $n = New-Text $num $size 'SemiBold' '#6B3FD4'; $n.Margin = '0,0,4,0'; $n.VerticalAlignment = 'Top'; [void]$g.Children.Add($n) }
        $tb = New-Object Windows.Controls.TextBlock; $tb.FontSize = $size; $tb.TextWrapping = 'Wrap'; $tb.VerticalAlignment = 'Top'; $tb.Foreground = Brush '#2B2540'
        $glued = ($name -split ' ' | ForEach-Object { ($_.ToCharArray() -join [char]0x2060) }) -join ' '   # 한글은 글자마다 줄이 바뀌어서, 낱말 안은 못 끊게(명세 4절: 낱말 단위)
        $r1 = New-Object Windows.Documents.Run "$glued "; $r1.FontWeight = 'Medium'; $r1.Foreground = Brush '#2B2540'
        $r2 = New-Object Windows.Documents.Run '이어서'; $r2.FontWeight = 'Medium'; $r2.Foreground = Brush $GREY
        $tb.Inlines.Add($r1); $tb.Inlines.Add($r2); [Windows.Controls.Grid]::SetColumn($tb, 1); [void]$g.Children.Add($tb)
        $g.Measure([Windows.Size]::new([double]::PositiveInfinity, [double]::PositiveInfinity)); $g
    }
    function Fill-Menu {
        $menu.Items.Clear(); $script:recolor = @{}
        $t1 = New-Text '하비와 대화하기' 13.5 'Bold' '#3A2770'
        Add-Row 'talk' '#6B3FD4' $t1 { Open-Talk 'last' } | Out-Null
        $h = New-Text '이어서 하기' 11 'SemiBold' $GREY; $h.Margin = '14,0,0,0'; Add-Plain $h 22
        $talks = @()
        try { $talks = @((Get-Content $HB['대화목록'] -Raw -Encoding UTF8 | ConvertFrom-Json).sessions | Where-Object { $_.event }) } catch {}
        $seen = [ordered]@{}
        foreach ($t in $talks) { if ($seen.Count -lt 5 -and -not $seen.Contains($t.event)) { $seen[$t.event] = $t.id } }
        if ($seen.Count -eq 0) {
            $z = New-Text '아직 이어서 할 행사가 없어요' 12 'Normal' $GREY; $z.Margin = '38,0,0,0'; Add-Plain $z 30
        } else {
            # 긴 이름은 자르지 않는다(결정 132): 메뉴 폭 360까지 → 행사 줄 모두 글자 12 → 그래도 넘는 줄만 두 줄
            $room = 360 - 2 - 12 - 38 - 16
            $size = 13; foreach ($ev in $seen.Keys) { if ((New-EventText $ev 13).DesiredSize.Width -gt $room) { $size = 12 } }
            foreach ($ev in $seen.Keys) {
                $g = New-EventText $ev $size
                $g.Margin = '0,8,0,8'   # 한 줄이면 34, 두 줄로 넘어가면 저절로 약 52
                $mi = Add-Row 'plane' $GREY $g { Open-Talk $this.Tag }
                $mi.Tag = $seen[$ev]; $mi.ToolTip = $ev
            }
        }
        Add-Row 'new' '#13806A' (New-Text '새 일 시작' 13 'Medium' '#2B2540') { Open-Talk 'new' } | Out-Null
        Add-Row 'idea' '#6B3FD4' (New-Text '하비에게 제안하기' 13 'Medium' '#2B2540') { Open-Talk 'suggest' } | Out-Null   # 결정 185: 인터뷰 → 노션 '기능 제안하기'
        $line = New-Object Windows.Controls.Border; $line.Height = 1; $line.Margin = '6,0,6,0'; $line.Background = Brush '#ECE6F8'; Add-Plain $line 13
        Add-Row 'update' $GREY (New-Text '지금 업데이트' 13 'Medium' '#2B2540') { Start-Tool 'update.ps1' '-Show' } | Out-Null
        Add-Row 'check' $GREY (New-Text '하비 점검' 13 'Medium' '#2B2540') { Start-Tool '점검모으기.ps1' } | Out-Null
        Add-Row 'home' $GREY (New-Text '처음 자리로' 13 'Medium' '#2B2540') { Remove-Item $posFile -ErrorAction SilentlyContinue; $script:userMoved = $false; Place-Habi -Reset } | Out-Null
        Add-Row 'close' $GREY (New-Text '하비 창 닫기' 13 'Medium' '#2B2540') { $win.Close() } | Out-Null
    }
    $stage.Add_ContextMenuOpening({ Fill-Menu })   # 메뉴가 뜨기 직전에 채운다

    $poll = New-Object Windows.Threading.DispatcherTimer; $poll.Interval = [TimeSpan]::FromMilliseconds(500)
    $poll.Add_Tick({ Read-State })
    $avoid = New-Object Windows.Threading.DispatcherTimer; $avoid.Interval = [TimeSpan]::FromSeconds(3)
    $avoid.Add_Tick({ if (-not $script:userMoved) { try { Place-Habi } catch { Log "자리 오류: $_" } } })   # 피할 창이 움직여도 따라 비킨다

    $win.Add_ContentRendered({
        try { Place-Habi } catch { Log "자리 오류: $_" } finally { $win.Opacity = 1 }   # 자리를 잡은 뒤에 보인다(처음 자리에서 번쩍이지 않게)
        $poll.Start(); $avoid.Start()
        $src = [Windows.PresentationSource]::FromVisual($win)
        Log ("켜짐: DPI 인식 설정 {0}, 화면 배율 {1:P0}, 움직임 줄이기 {2}" -f $dpiOk, $src.CompositionTarget.TransformToDevice.M11, $reduce)
    })
    $win.Add_Closed({ $mutex.ReleaseMutex(); Log '꺼짐' })

    # 처음: 파일에 있는 상태로(없으면 01). 오래된 글(10초 넘음)은 다시 띄우지 않는다
    Set-HabiState '01'
    if (Test-Path -LiteralPath $state) {
        try {
            $s0 = Get-Content -LiteralPath $state -Raw -Encoding UTF8 | ConvertFrom-Json
            if ($s0.state) { Set-HabiState (Get-ShownState $s0 (Get-Date)) }; $script:lastS = $s0
            $script:lastWrite = (Get-Item -LiteralPath $state).LastWriteTimeUtc
            if ($s0.doing -and $s0.time -and ((Get-Date) - [datetime]$s0.time).TotalSeconds -lt 10) { Show-Doing ([string]$s0.doing) } else { $script:lastDoing = [string]$s0.doing }
        } catch { }
    }

    if ($Snap) {   # 시험: 지금 창 내용을 SnapDpi로 그려 저장
        $snapTimer = New-Object Windows.Threading.DispatcherTimer; $snapTimer.Interval = [TimeSpan]::FromSeconds(1.5)
        $snapTimer.Add_Tick({
            $snapTimer.Stop(); $root0 = $win.Content; $k = $SnapDpi / 96
            if ($SnapMenu -and -not $menu.IsOpen) {
                Fill-Menu; $menu.PlacementTarget = $stage; $menu.Placement = 'Right'
                $menu.IsOpen = $true; $menu.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [Action] { if ($menu.Items.Count -gt 2) { [void]$menu.Items[2].Focus() } }) | Out-Null
                $snapTimer.Start(); return
            }
            if ($SnapMenu) { $root0 = $menu }
            $w0 = if ($SnapMenu) { $menu.ActualWidth } else { $win.ActualWidth }; $h0 = if ($SnapMenu) { $menu.ActualHeight } else { $win.ActualHeight }
            $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap([int]($w0 * $k), [int]($h0 * $k), $SnapDpi, $SnapDpi, [Windows.Media.PixelFormats]::Pbgra32)
            $rtb.Render($root0); $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
            $f = [IO.File]::Create($Snap); $enc.Save($f); $f.Close(); Log "시험 그림 저장: $Snap ($SnapDpi DPI)"; if ($SnapExit) { $win.Close() }
        })
        $snapTimer.Start()
    }

    $app = New-Object Windows.Application
    $app.add_DispatcherUnhandledException({ param($s, $e) Log "오류: $($e.Exception.Message)"; $e.Handled = $true })
    [void]$app.Run($win)
} catch {
    Log "켜지 못함: $($_.Exception.Message)"
    exit 1
}
