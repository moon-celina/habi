# 하비의 종이비행 (결정 257~262, 숨은 기능). 하비 창의 새싹을 쓰다듬으면 하비창.ps1이 연다. 1분짜리 비행 게임 창 하나. 윈도우 기본 PowerShell 5.1 + WPF만. 인터넷·소리 없음.
# 조정할 수치는 아래 C# 맨 위 '난이도 표'(난이도마다 다른 것)와 Flight '조정할 수치'(같은 것)에 모여 있다. 난이도별 최고 기록과 지난번 난이도는 {놀이기록} 하나(이 PC에만, 어디로도 보내지 않음), 오류는 {로그}\하비창.log의 '게임' 줄.
# 하비가 묻거나(04) 일을 끝내거나(06) 막히면(07) 멈추고 알린다. -Owner = 하비 창 PID(없어지면 게임도 닫힘), -Seen = 열 때 하비 상태, -Py = 대화 열기에 쓸 파이썬
# 시험용 -Test: load = 함수만 불러옴 / hidden = 화면 밖에 활성화 없이 띄웠다 3초 뒤 Esc와 같은 길로 닫음
param([ValidateSet('', 'load', 'hidden')][string]$Test = '', [string]$TestCode = '', [string]$At = '', [int]$Owner, [string]$Seen, [string]$Py)   # -At '가로,세로' = 창을 열 화면 자리(하비창이 넘김, 실제 픽셀)

$ErrorActionPreference = 'Stop'
$hp = Join-Path (Split-Path $PSScriptRoot -Parent) '하비경로.ps1'; if (-not (Test-Path -LiteralPath $hp)) { $hp = Join-Path $PSScriptRoot '하비경로.ps1' }
. $hp; $HB = Get-HabiPaths
$bestFile = $HB['놀이기록']; $logFile = Join-Path $HB['로그'] '하비창.log'; $imgDir = Join-Path $PSScriptRoot '그림'
function Log($m) { try { Add-Content -LiteralPath $logFile "$(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') 게임 $m" -Encoding UTF8 } catch {} }

if (-not $Test) {   # 한 번에 하나만
    $mutex = New-Object Threading.Mutex($false, 'Local\HabiGameWindow')
    $mine = try { $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $true }
    if (-not $mine) { exit 0 }
}

# 하비창.ps1과 같게: WPF를 불러오기 전에 모니터별 DPI 인식을 켠다
Add-Type -Namespace Habi -Name Dpi -MemberDefinition '[DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr v); [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int w, int hgt, uint flags);'
[AppContext]::SetSwitch('Switch.System.Windows.DoNotScaleForDpiChanges', $false)
[void][Habi.Dpi]::SetProcessDpiAwarenessContext([IntPtr](-4))
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml

$code = @'
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Windows;
using System.Windows.Media;

namespace Habi {
  public enum Phase { Ready, Fly, Pause, Fell, Arrived }
  public class Thing { public double X, Y; }   // 먹구름 = 왼쪽 위, 별 = 가운데

  // ── 난이도 표(기획 5-1절) ── 빠르기·간격은 처음 → 60초
  public class Level {
    public string Name, To, Say; public int Hearts, AimEvery;   // AimEvery: 먹구름 몇 개마다 하나는 하비가 있는 높이로(한자리에 가만히 있으면 지게)
    public double Speed0, Speed1, Cloud0, Cloud1, StarGap;      // 지나가는 빠르기(초당 px), 먹구름 간격(초), 별 간격(초)
    public static readonly Level[] All = {
      new Level { Name = "쉬움", To = "제주행", Say = "바람이 잔잔해요", Hearts = 5, Speed0 = 110, Speed1 = 160, Cloud0 = 2.4, Cloud1 = 1.8, AimEvery = 6, StarGap = 0.8 },
      new Level { Name = "보통", To = "타이베이행", Say = "구름이 조금 있어요", Hearts = 3, Speed0 = 140, Speed1 = 220, Cloud0 = 1.8, Cloud1 = 1.2, AimEvery = 5, StarGap = 0.8 },
      new Level { Name = "어려움", To = "뉴욕행", Say = "난기류를 조심하세요", Hearts = 2, Speed0 = 180, Speed1 = 300, Cloud0 = 1.3, Cloud1 = 0.85, AimEvery = 4, StarGap = 0.7 } };
  }

  // 게임 계산만(화면 없음). 길이는 px, 시간은 초
  public class Flight {
    // ── 조정할 수치 ──
    public static double Up = 150, Down = 130;        // 올라감·내려감 빠르기(초당)
    public static double Ease = 0.08;                 // 방향을 바꿀 때 부드러움(초). 0에 가까울수록 딱딱함
    public static double StarStep = 90;              // 앞 별과의 높이 차이 최대
    public static double Total = 60, Safe = 1.0, Hurt = 0.8;  // 한 판 길이, 부딪힌 뒤 안 부딪히는 시간, 놀란 얼굴 시간
    public static double HitR = 16, StarR = 13;       // 부딪힘 판정 반지름, 별 줍기 여유
    // ── 여기까지 ──

    public const double W = 480, H = 270, HabiX = 100, Edge = 28, CloudW = 84, CloudH = 48, Dt = 1.0 / 120;
    public static readonly double[][] Puffs = { new[] { 18.0, 31, 17 }, new[] { 41.0, 23, 23 }, new[] { 65.0, 29, 19 } };   // 먹구름 동그라미(x, y, 반지름): 그림과 판정이 같이 쓴다

    public Phase Phase = Phase.Ready;
    public double Y = H / 2, Vy, Time, HitAt = -9, Lag;   // Lag: 아직 계산 안 한 자투리 시간(그릴 때만 앞으로 밀어 떨림을 없앰)
    public int Stars, Hearts, StarsMade; public readonly Level Lv;
    public List<Thing> Clouds = new List<Thing>(), StarList = new List<Thing>();
    readonly Random rnd; int steps, made; double nextCloud = 0.3, nextStar = 0.5, starY = H / 2;
    public Flight(int seed, Level lv) { rnd = new Random(seed); Lv = lv; Hearts = lv.Hearts; }
    public double Speed { get { return Mix(Lv.Speed0, Lv.Speed1); } }
    double Mix(double a, double b) { return a + (b - a) * Math.Min(1, Time / Total); }

    // 지난 시간만큼 1/120초씩 계산 → 화면이 느려도 같은 속도. 0.1초 넘게 멈췄으면 넘친 시간은 버린다(순간 이동 막기)
    public void Advance(double seconds, bool hold) {
      Lag += Math.Min(Math.Max(seconds, 0), 0.1);
      while (Lag >= Dt && Phase == Phase.Fly) { Step(hold); Lag -= Dt; }
    }

    public void Step(bool hold) {
      Time = ++steps * Dt;
      Vy += ((hold ? -Up : Down) - Vy) * Math.Min(1, Dt / Ease);
      Y += Vy * Dt;
      if (Y < Edge) { Y = Edge; Vy = 0; } else if (Y > H - Edge) { Y = H - Edge; Vy = 0; }

      double dx = Speed * Dt;
      foreach (Thing c in Clouds) c.X -= dx;
      foreach (Thing s in StarList) s.X -= dx;
      Clouds.RemoveAll(c => c.X < -CloudW); StarList.RemoveAll(s => s.X < -20);
      if ((nextCloud -= Dt) <= 0) { nextCloud += Mix(Lv.Cloud0, Lv.Cloud1);
        double any = rnd.NextDouble() * (H - CloudH), aimed = Math.Max(0, Math.Min(H - CloudH, Y - CloudH / 2));
        Clouds.Add(new Thing { X = W + 120, Y = ++made % Lv.AimEvery == 0 ? aimed : any }); }
      if ((nextStar -= Dt) <= 0) { nextStar += Lv.StarGap; AddStar(); }

      Stars += StarList.RemoveAll(s => Near(s.X, s.Y, HitR + StarR));
      if (Time - HitAt >= Safe && Clouds.Exists(Hits)) { Hearts--; HitAt = Time; if (Hearts == 0) { Phase = Phase.Fell; return; } }
      if (Time >= Total - 1e-9) Phase = Phase.Arrived;
    }

    bool Near(double x, double y, double r) { x -= HabiX; y -= Y; return x * x + y * y < r * r; }
    bool Hits(Thing c) { foreach (double[] p in Puffs) if (Near(c.X + p[0], c.Y + p[1], HitR + p[2])) return true; return false; }

    // 먹구름은 별보다 100px 넘게 앞서 만들어지므로, 별을 놓을 때만 겹침을 보면 된다
    void AddStar() {
      for (int i = 0; i < 40; i++) {
        double x = W + 16, y = starY + (rnd.NextDouble() * 2 - 1) * StarStep;
        if (y < Edge || y > H - Edge) continue;
        if (Clouds.Exists(c => x > c.X - 24 && x < c.X + CloudW + 24 && y > c.Y - 24 && y < c.Y + CloudH + 24)) continue;
        starY = y; StarsMade++; StarList.Add(new Thing { X = x, Y = y }); return;
      }
    }
  }

  // 그리기 + 화면 갱신. 나는 동안만 돈다(멈춤·결과 화면에서는 CPU를 쓰지 않음)
  public class Sky : FrameworkElement {
    public Flight Game; public ImageSource Calm, Dizzy, Happy; public bool Reduce, Hold; public Action Ended;
    readonly Stopwatch clock = Stopwatch.StartNew(); double last; bool on; public int Frames;

    static Brush B(string c) { var b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(c)); b.Freeze(); return b; }
    static Pen P(string c, double w) { var p = new Pen(B(c), w) { LineJoin = PenLineJoin.Round }; p.Freeze(); return p; }
    static Geometry G(string d) { var g = Geometry.Parse(d); g.Freeze(); return g; }
    static readonly Brush Ink = B("#3A2770"), Pale = B("#F1EBFD"), Gold = B("#FFC94D"), Red = B("#EE6A8B"), Storm = B("#7D7496"), Glass = B("#E6FFFFFF");
    static readonly Pen Line = P("#CDBDF0", 1), GoldLine = P("#D9982B", 1.2), StormLine = P("#5B5375", 1.5), HeartLine = P("#B79FE3", 1.4);
    static readonly Geometry Star = G("M0,-11 L3.2,-4.1 10.5,-3.4 5,1.6 6.6,8.9 0,5.1 -6.6,8.9 -5,1.6 -10.5,-3.4 -3.2,-4.1Z");
    static readonly Geometry Heart = G("M8,14.5 C-5,6 1.5,-1.5 8,3.6 C14.5,-1.5 21,6 8,14.5Z");
    static readonly Geometry CloudShape = MakeCloud();
    static readonly Brush Air = MakeAir();
    static readonly Typeface Face = new Typeface(new FontFamily("Malgun Gothic"), FontStyles.Normal, FontWeights.Bold, FontStretches.Normal);
    static Geometry MakeCloud() {
      Geometry g = new RectangleGeometry(new Rect(18, 28, 47, 20));
      foreach (double[] p in Flight.Puffs) g = Geometry.Combine(g, new EllipseGeometry(new Point(p[0], p[1]), p[2], p[2]), GeometryCombineMode.Union, null);
      g.Freeze(); return g;
    }
    static Brush MakeAir() { var b = new LinearGradientBrush(Color.FromRgb(0xE2, 0xD8, 0xFA), Color.FromRgb(0xFD, 0xFB, 0xFF), 90); b.Freeze(); return b; }

    public void Run(bool go) {
      if (go != on) { on = go; last = clock.Elapsed.TotalSeconds; if (go) CompositionTarget.Rendering += Tick; else CompositionTarget.Rendering -= Tick; }
      InvalidateVisual();
    }
    void Tick(object s, EventArgs e) {
      double now = clock.Elapsed.TotalSeconds, d = now - last;
      if (d < 0.012) return;   // 144Hz 모니터에서 쓸데없이 두 배로 그리지 않게
      last = now; Frames++; Game.Advance(d, Hold); InvalidateVisual();
      if (Game.Phase == Phase.Fell || Game.Phase == Phase.Arrived) { Run(false); if (Ended != null) Ended(); }
    }

    FormattedText Text(string t, double size) { return new FormattedText(t, CultureInfo.CurrentCulture, FlowDirection.LeftToRight, Face, size, Ink, VisualTreeHelper.GetDpi(this).PixelsPerDip); }
    static void Shape(DrawingContext dc, Geometry g, Brush b, Pen p, double x, double y, double k) {
      dc.PushTransform(new MatrixTransform(k, 0, 0, k, x, y)); dc.DrawGeometry(b, p, g); dc.Pop();
    }

    protected override void OnRender(DrawingContext dc) {
      Flight f = Game; bool ready = f.Phase == Phase.Ready; double lag = f.Phase == Phase.Fly ? f.Lag : 0, dx = f.Speed * lag;
      dc.DrawRectangle(Air, null, new Rect(0, 0, Flight.W, Flight.H));
      foreach (Thing s in f.StarList) Shape(dc, Star, Gold, GoldLine, s.X - dx, s.Y, Reduce ? 1 : 1 + 0.08 * Math.Sin(f.Time * 6 + s.Y));
      foreach (Thing c in f.Clouds) Shape(dc, CloudShape, Storm, StormLine, c.X - dx, c.Y, 1);

      double since = f.Time - f.HitAt, y = Math.Max(Flight.Edge, Math.Min(Flight.H - Flight.Edge, f.Y + f.Vy * lag));
      ImageSource face = f.Phase == Phase.Arrived ? Happy : (f.Phase == Phase.Fell || since < Flight.Hurt) ? Dizzy : Calm;
      dc.PushTransform(ready ? new TranslateTransform(Flight.W / 2, 36) : new TranslateTransform(Flight.HabiX, y));   // 고르는 화면에서는 탑승권 위에
      if (!Reduce) dc.PushTransform(new RotateTransform(f.Vy * 0.06));
      dc.PushOpacity(f.Phase == Phase.Fly && since < Flight.Safe ? 0.6 : 1);
      dc.PushTransform(new ScaleTransform(-1, 1));   // 그림 속 비행기는 왼쪽을 보므로 뒤집는다
      dc.DrawImage(face, new Rect(-28, -28, 56, 56));
      dc.Pop(); dc.Pop(); if (!Reduce) dc.Pop(); dc.Pop();

      if (f.Phase == Phase.Fly && f.Time < 2) {
        FormattedText t = Text("안전벨트 매셨죠?", 13); double ty = Math.Max(38, y - 46);
        dc.DrawRoundedRectangle(Pale, Line, new Rect(Flight.HabiX + 26, ty, t.Width + 22, t.Height + 8), 12, 12);
        dc.DrawText(t, new Point(Flight.HabiX + 37, ty + 4));
      }
      if (ready) return;
      for (int i = 0; i < f.Lv.Hearts; i++) Shape(dc, Heart, i < f.Hearts ? Red : Glass, HeartLine, 10 + i * 20, 10, 1);
      FormattedText to = Text(f.Lv.To, 12); double tx = 22 + f.Lv.Hearts * 20;
      dc.DrawRoundedRectangle(Glass, null, new Rect(tx - 8, 9, to.Width + 16, 20), 10, 10); dc.DrawText(to, new Point(tx, 18.5 - to.Height / 2));   // 먹구름이 뒤로 지나가도 읽히게
      FormattedText n = Text(f.Stars.ToString(), 14), left = Text(Math.Ceiling(Flight.Total - f.Time) + "초", 14);
      dc.DrawRoundedRectangle(Glass, Line, new Rect(Flight.W - 118, 7, 110, 25), 12.5, 12.5);
      Shape(dc, Star, Gold, GoldLine, Flight.W - 102, 20, 0.75);
      dc.DrawText(n, new Point(Flight.W - 89, 19.5 - n.Height / 2));
      dc.DrawText(left, new Point(Flight.W - 18 - left.Width, 19.5 - left.Height / 2));
    }
  }
}
'@
Add-Type -ReferencedAssemblies PresentationFramework, PresentationCore, WindowsBase, System.Xaml -TypeDefinition ($code + $TestCode)

$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" xmlns:h="clr-namespace:Habi;assembly={ASM}"
        Title="하비의 종이비행" SizeToContent="WidthAndHeight" ResizeMode="CanMinimize" WindowStartupLocation="CenterScreen"
        FontFamily="Malgun Gothic" UseLayoutRounding="True" InputMethod.IsInputMethodEnabled="False">
  <Grid x:Name="Root" Width="480" Height="270">
  <Grid.Resources>
    <Style TargetType="Button">
      <Setter Property="FontSize" Value="13"/><Setter Property="FontWeight" Value="Bold"/><Setter Property="Foreground" Value="#3A2770"/>
      <Setter Property="Background" Value="#F1EBFD"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Margin" Value="0,0,8,0"/><Setter Property="Padding" Value="16,6"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="#CDBDF0" BorderThickness="1" CornerRadius="15" Padding="{TemplateBinding Padding}">
            <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/>
          </Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#3A2770"/></Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="#3A2770"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
    <Style x:Key="Ticket" TargetType="Button">
      <Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#CDBDF0"/><Setter Property="Cursor" Value="Hand"/><Setter Property="Width" Value="146"/><Setter Property="Margin" Value="4,0"/><Setter Property="FocusVisualStyle" Value="{x:Null}"/>
      <Setter Property="Template"><Setter.Value>
        <ControlTemplate TargetType="Button">
          <Border x:Name="Bd" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="2" CornerRadius="11"><ContentPresenter/></Border>
          <ControlTemplate.Triggers>
            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F1EBFD"/></Trigger>
            <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="Background" Value="#F1EBFD"/></Trigger>
          </ControlTemplate.Triggers>
        </ControlTemplate>
      </Setter.Value></Setter>
    </Style>
  </Grid.Resources>
    <h:Sky x:Name="Sky" Focusable="True" ClipToBounds="True" FocusVisualStyle="{x:Null}" AutomationProperties.Name="하비의 종이비행 게임 화면"/>
    <Border x:Name="Hint" IsHitTestVisible="False" Background="#F1EBFD" BorderBrush="#CDBDF0" BorderThickness="1" CornerRadius="16" Padding="20,11"
            HorizontalAlignment="Center" VerticalAlignment="Center" Margin="70,0,0,0">
      <StackPanel>
        <TextBlock x:Name="HintText" Foreground="#3A2770" FontWeight="Bold" FontSize="16" HorizontalAlignment="Center"/>
        <TextBlock x:Name="HintSub" Foreground="#5B5375" FontSize="12" Margin="0,4,0,0" HorizontalAlignment="Center"/>
      </StackPanel>
    </Border>
    <StackPanel x:Name="Pick" VerticalAlignment="Top" Margin="0,72,0,0">
      <StackPanel x:Name="Tickets" Orientation="Horizontal" HorizontalAlignment="Center">{TICKETS}</StackPanel>
      <TextBlock Text="누르고 있으면 올라가요" Foreground="#3A2770" FontWeight="Bold" FontSize="14" HorizontalAlignment="Center" Margin="0,10,0,0"/>
      <TextBlock Text="스페이스 키나 마우스 · 숫자 1·2·3으로도 골라요 · 닫기는 Esc" Foreground="#5B5375" FontSize="12" HorizontalAlignment="Center" Margin="0,3,0,0"/>
    </StackPanel>
    <Grid x:Name="Card" Visibility="Collapsed" Background="#66E2D8FA">
      <Border Width="428" Height="208" Background="White" BorderBrush="#CDBDF0" BorderThickness="1" CornerRadius="14">
        <Grid>
          <Grid.ColumnDefinitions><ColumnDefinition Width="*"/><ColumnDefinition Width="124"/></Grid.ColumnDefinitions>
          <Grid.RowDefinitions><RowDefinition Height="38"/><RowDefinition Height="*"/></Grid.RowDefinitions>
          <Border Grid.ColumnSpan="2" Background="#3A2770" CornerRadius="13,13,0,0"/>
          <TextBlock Text="하비 항공" Foreground="White" FontWeight="Bold" FontSize="15" Margin="20,0" VerticalAlignment="Center"/>
          <TextBlock x:Name="Dest" Foreground="White" FontSize="13" Margin="0,0,14,0" HorizontalAlignment="Right" VerticalAlignment="Center"/>
          <TextBlock Grid.Column="1" Text="탑승권" Foreground="#CDBDF0" FontWeight="Bold" FontSize="13" HorizontalAlignment="Center" VerticalAlignment="Center"/>
          <DockPanel Grid.Row="1" Margin="20,12,10,14" LastChildFill="False">
            <TextBlock x:Name="Say" DockPanel.Dock="Top" Foreground="#3A2770" FontWeight="Bold" FontSize="13" TextWrapping="Wrap"/>
            <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal">
              <Button x:Name="Again" Content="한 번 더" Padding="10,6" Margin="0,0,6,0"/>
              <Button x:Name="Change" Content="난이도 바꾸기" Background="White" Padding="10,6" Margin="0,0,6,0"/>
              <Button x:Name="Quit" Content="그만하기" Background="White" Padding="10,6" Margin="0"/>
            </StackPanel>
            <StackPanel DockPanel.Dock="Top" Orientation="Horizontal" Margin="0,12,0,0">
              <StackPanel Width="120"><TextBlock Text="모은 별" Foreground="#5B5375" FontSize="12"/><TextBlock x:Name="Got" Foreground="#3A2770" FontWeight="Bold" FontSize="26"/></StackPanel>
              <StackPanel><TextBlock Text="내 최고 기록" Foreground="#5B5375" FontSize="12"/><TextBlock x:Name="Top" Foreground="#3A2770" FontWeight="Bold" FontSize="26"/></StackPanel>
            </StackPanel>
          </DockPanel>
          <Line Grid.Row="1" Grid.Column="1" Y2="168" Stroke="#CDBDF0" StrokeThickness="2" StrokeDashArray="2,3" HorizontalAlignment="Left"/>
          <Image x:Name="Pic" Grid.Row="1" Grid.Column="1" Width="104" Height="104" RenderOptions.BitmapScalingMode="HighQuality"/>
        </Grid>
      </Border>
    </Grid>
    <Grid x:Name="Note" Visibility="Collapsed" Background="#66E2D8FA">
      <Border Background="White" BorderBrush="#CDBDF0" BorderThickness="1" CornerRadius="14" Padding="24,18" HorizontalAlignment="Center" VerticalAlignment="Center">
        <StackPanel>
          <TextBlock x:Name="NoteText" Foreground="#3A2770" FontWeight="Bold" FontSize="16" HorizontalAlignment="Center"/>
          <StackPanel Orientation="Horizontal" HorizontalAlignment="Center" Margin="0,14,0,0">
            <Button x:Name="Talk" Content="대화로 가기" Margin="4,0"/>
            <Button x:Name="Resume" Content="마저 날기" Background="White" Margin="4,0"/>
          </StackPanel>
        </StackPanel>
      </Border>
    </Grid>
  </Grid>
</Window>
'@

$LV = [Habi.Level]::All
$tickets = -join (0..2 | ForEach-Object { @"
<Button x:Name="P$_" Style="{StaticResource Ticket}" AutomationProperties.Name="$($LV[$_].Name), $($LV[$_].To), 하트 $($LV[$_].Hearts)개">
  <StackPanel Height="124" Width="142">
    <Border Background="#3A2770" CornerRadius="9,9,0,0" Height="28"><Grid Margin="10,0">
      <TextBlock Text="$($LV[$_].Name) · $($LV[$_].To)" Foreground="White" FontWeight="Bold" FontSize="13" VerticalAlignment="Center"/>
      <TextBlock Text="$($_ + 1)" Foreground="#CDBDF0" FontWeight="Bold" FontSize="12" HorizontalAlignment="Right" VerticalAlignment="Center"/></Grid></Border>
    <TextBlock Text="$('♥' * $LV[$_].Hearts)" Foreground="#EE6A8B" FontSize="16" Margin="10,8,0,0"/>
    <TextBlock Text="$($LV[$_].Say)" Foreground="#5B5375" FontSize="12" Margin="10,5,0,0"/>
    <TextBlock x:Name="B$_" Foreground="#3A2770" FontWeight="Bold" FontSize="13" Margin="10,8,0,0"/>
  </StackPanel>
</Button>
"@ })

function Read-Record {   # 난이도별 최고 기록과 지난번 난이도. 없거나 깨진 줄은 처음 값, 숫자 하나뿐인 옛 파일은 보통 기록
    $o = @{ Best = @(0, 0, 0); Last = 1 }
    try {
        $t = [IO.File]::ReadAllText($bestFile).Trim()
        if ($t -match '^\d{1,3}$') { $o.Best[1] = [int]$t }
        foreach ($i in 0..2) { if ($t -match "(?m)^$($LV[$i].Name)=(\d{1,3})\r?$") { $o.Best[$i] = [int]$Matches[1] }; if ($t -match "(?m)^지난번=$($LV[$i].Name)\r?$") { $o.Last = $i } }
    } catch {}
    $o
}
function Save-Record { try { [IO.File]::WriteAllLines($bestFile, [string[]](@(0..2 | ForEach-Object { "$($LV[$_].Name)=$($rec.Best[$_])" }) + "지난번=$($LV[$rec.Last].Name)")) } catch { Log "기록 저장 못 함: $($_.Exception.Message)" } }
function Read-Face($k, $px) {   # 하비창과 같게 파일을 잡고 있지 않는다
    $b = New-Object Windows.Media.Imaging.BitmapImage; $b.BeginInit(); $b.CacheOption = 'OnLoad'; $b.DecodePixelWidth = $px
    $b.UriSource = [Uri][IO.Path]::GetFullPath((Join-Path $imgDir "habi_${k}_256.png")); $b.EndInit(); $b.Freeze(); $b
}
function Show-Hint($text, $sub) { $ui.HintText.Text = $text; $ui.HintSub.Text = $sub; $ui.Hint.Visibility = 'Visible' }
function New-Round { $sky.Hold = $false; $sky.Game = New-Object Habi.Flight([Guid]::NewGuid().GetHashCode(), $LV[$rec.Last]) }
function Show-Pick {   # 뜬 직후 0.8초는 안 눌린다(창을 연 클릭·누르고 있던 키·두 번 누르기로 저절로 출발하지 않게)
    foreach ($i in 0..2) { $ui["B$i"].Text = if ($rec.Best[$i]) { "최고 별 $($rec.Best[$i])개" } else { '아직 기록 없음' }; $ui["P$i"].BorderBrush = if ($i -eq $rec.Last) { '#3A2770' } else { '#CDBDF0' } }
    $ui.Hint.Visibility = 'Collapsed'; $ui.Card.Visibility = 'Collapsed'; $ui.Tickets.IsEnabled = $false; $ui.Pick.Visibility = 'Visible'; [void]$sky.Focus(); $sky.InvalidateVisual(); $pickWait.Stop(); $pickWait.Start()
}
function Start-Level($i) { if ($i -ne $rec.Last) { $rec.Last = $i; Save-Record }; New-Round; Start-Fly }
function Start-Fly { $ui.Pick.Visibility = 'Collapsed'; $ui.Hint.Visibility = 'Collapsed'; $ui.Card.Visibility = 'Collapsed'; $sky.Game.Phase = 'Fly'; [void]$sky.Focus(); $sky.Run($true) }
function Press-Up { if ($ui.Note.Visibility -eq 'Visible') { return }; if ("$($sky.Game.Phase)" -eq 'Pause') { Start-Fly }; $sky.Hold = "$($sky.Game.Phase)" -eq 'Fly' }
function Suspend-Fly {
    $sky.Hold = $false
    if ("$($sky.Game.Phase)" -eq 'Fly') { $sky.Game.Phase = 'Pause'; $sky.Run($false); Show-PhaseHint }
}
function Show-PhaseHint {
    if ("$($sky.Game.Phase)" -eq 'Pause') { Show-Hint '잠깐 멈췄어요' '누르면 이어서 날아요' }
    elseif ("$($sky.Game.Phase)" -eq 'Ready') { Show-Pick }
}
# ---- 일과 겹칠 때(기획 6절): 0.5초마다 하비 상태를 보고, 04·06·07로 바뀌는 순간에만 멈추고 알린다 ----
$NOTES = @{ '04' = '하비가 여쭤볼 게 있어요'; '06' = '다 만들었어요!'; '07' = '확인이 필요해요' }
$script:stamp = $null
function Read-StateKey {   # 파일이 그대로이거나 못 읽으면 $null(쓰는 중이면 다음 0.5초에 다시)
    try {
        $w = (Get-Item -LiteralPath $HB['상태'] -ErrorAction Stop).LastWriteTimeUtc; if ($w -eq $script:stamp) { return }
        $fs = New-Object IO.FileStream($HB['상태'], 'Open', 'Read', 'ReadWrite, Delete')
        try { $t = (New-Object IO.StreamReader($fs, [Text.Encoding]::UTF8)).ReadToEnd() } finally { $fs.Dispose() }
        $k = [string]($t | ConvertFrom-Json).state; $script:stamp = $w; $k
    } catch {}
}
function Watch-Habi {
    if ($Owner -and (-not $ownerProc -or $ownerProc.HasExited)) { $win.Close(); return }
    $k = Read-StateKey; if (-not $k -or $k -eq $script:Seen) { return }
    $first = -not $script:Seen; $script:Seen = $k; if ($first) { return }
    if ($NOTES.ContainsKey($k)) { Show-Note $k } elseif ($ui.Note.Visibility -eq 'Visible') { Hide-Note }   # 대화에서 이미 답했으면 알림을 거둔다
}
function Show-Note($k) {
    Suspend-Fly; $ui.Hint.Visibility = 'Collapsed'; $ui.Pick.Visibility = 'Collapsed'; $ui.Card.IsEnabled = $false; $ui.NoteText.Text = $NOTES[$k]
    $ui.Resume.Visibility = if ($k -eq '06') { 'Visible' } else { 'Collapsed' }
    $ui.Talk.IsEnabled = $false; $ui.Resume.IsEnabled = $false; $ui.Note.Visibility = 'Visible'; [void]$sky.Focus(); $noteWait.Stop(); $noteWait.Start()
}
function Hide-Note { $ui.Note.Visibility = 'Collapsed'; $ui.Card.IsEnabled = $true; Show-PhaseHint; if ($ui.Card.Visibility -eq 'Visible') { [void]$ui.Again.Focus() } }
function Open-Talk {   # 하비를 두 번 누를 때와 같은 길: 상태알림.py --talk last
    if (-not $Py -or -not (Test-Path -LiteralPath $Py)) { $script:Py = (Get-Command pythonw, python -ErrorAction SilentlyContinue | Select-Object -First 1).Source }
    if (-not $Py) { Log '대화 열기: 파이썬을 못 찾음'; return }
    try { Start-Process $Py -ArgumentList @("`"$(Join-Path (Split-Path $PSScriptRoot -Parent) '상태알림.py')`"", '--talk', 'last') -WindowStyle Hidden } catch { Log "대화 열기 오류: $_" }
}
function Show-Result {
    $got = $sky.Game.Stars; $i = $rec.Last; $new = $got -gt $rec.Best[$i]; $arrived = "$($sky.Game.Phase)" -eq 'Arrived'
    if ($new) { $rec.Best[$i] = $got; Save-Record }
    $ui.Say.Text = if ($new) { '신기록이에요! 새싹이 쑥 자랐어요.' } elseif ($arrived) { '도착했습니다. 이제 일하러 가요!' } else { '구름이 좀 많았네요. 다시 가 볼까요?' }
    $ui.Got.Text = "$got"; $ui.Top.Text = "$($rec.Best[$i])"; $ui.Dest.Text = "$($LV[$i].Name) · $($LV[$i].To)"
    $ui.Pic.Source = if ($new -or $arrived) { $face06 } else { $face07 }
    $ui.Again.IsEnabled = $false; $ui.Change.IsEnabled = $false; $ui.Quit.IsEnabled = $false; $ui.Card.Visibility = 'Visible'; $cardWait.Start()
}
function New-GameWindow {
    $script:win = [Windows.Markup.XamlReader]::Parse($xaml.Replace('{TICKETS}', $tickets).Replace('{ASM}', [Habi.Sky].Assembly.GetName().Name))
    $script:ui = @{}; foreach ($n in 'Root', 'Hint', 'HintText', 'HintSub', 'Card', 'Say', 'Got', 'Top', 'Pic', 'Again', 'Change', 'Quit', 'Dest', 'Pick', 'Tickets', 'P0', 'P1', 'P2', 'B0', 'B1', 'B2', 'Note', 'NoteText', 'Talk', 'Resume') { $ui[$n] = $win.FindName($n) }
    $script:sky = $win.FindName('Sky'); $script:face06 = Read-Face '06' 256; $script:face07 = Read-Face '07' 256
    $sky.Calm = Read-Face '01' 112; $sky.Dizzy = Read-Face '07' 112; $sky.Happy = Read-Face '06' 112
    $sky.Reduce = -not [Windows.SystemParameters]::ClientAreaAnimation
    $win.Icon = $sky.Calm; $sky.Ended = [Action] { Show-Result }
    # 결과가 뜬 직후 0.8초는 단추를 막는다(누르고 있던 스페이스로 결과가 휙 지나가지 않게)
    $script:cardWait = New-Object Windows.Threading.DispatcherTimer; $cardWait.Interval = [TimeSpan]::FromSeconds(0.8)
    $cardWait.Add_Tick({ $cardWait.Stop(); $ui.Again.IsEnabled = $true; $ui.Change.IsEnabled = $true; $ui.Quit.IsEnabled = $true; [void]$ui.Again.Focus() })
    # 알림 단추도 0.8초 뒤에 열고, 초점은 옮기지 않는다(게임하던 스페이스·마우스로 대화가 갑자기 열리지 않게)
    $script:noteWait = New-Object Windows.Threading.DispatcherTimer; $noteWait.Interval = [TimeSpan]::FromSeconds(0.8)
    $noteWait.Add_Tick({ $noteWait.Stop(); $ui.Talk.IsEnabled = $true; $ui.Resume.IsEnabled = $true })
    $ui.Talk.Add_Click({ Hide-Note; Open-Talk }); $ui.Resume.Add_Click({ Hide-Note; if ("$($sky.Game.Phase)" -eq 'Pause') { Start-Fly } })
    $script:pickWait = New-Object Windows.Threading.DispatcherTimer; $pickWait.Interval = [TimeSpan]::FromSeconds(0.8); $pickWait.Add_Tick({ $pickWait.Stop(); $ui.Tickets.IsEnabled = $true })
    $ui.P0.Add_Click({ Start-Level 0 }); $ui.P1.Add_Click({ Start-Level 1 }); $ui.P2.Add_Click({ Start-Level 2 })
    $script:ownerProc = if ($Owner) { Get-Process -Id $Owner -ErrorAction SilentlyContinue }
    $script:watch = New-Object Windows.Threading.DispatcherTimer; $watch.Interval = [TimeSpan]::FromMilliseconds(500); $watch.Add_Tick({ Watch-Habi }); $watch.Start()
    $ui.Again.Add_Click({ New-Round; Start-Fly }); $ui.Change.Add_Click({ New-Round; Show-Pick }); $ui.Quit.Add_Click({ $win.Close() })
    $win.Add_PreviewKeyDown({ param($s, $e)
        if ($e.Key -eq 'Escape') { $e.Handled = $true; $win.Close() }
        elseif ($e.IsRepeat -and ($e.Key -eq 'Space' -or $ui.Pick.Visibility -eq 'Visible')) { $e.Handled = $true }
        elseif ($ui.Pick.Visibility -eq 'Visible') {
            $i = switch -Regex ("$($e.Key)") { '^(D|NumPad)([1-3])$' { [int]$Matches[2] - 1 } '^Space$' { $f = 0..2 | Where-Object { $ui["P$_"].IsKeyboardFocused }; if ($null -ne $f) { $f } else { $rec.Last } } }
            if ($null -ne $i) { $e.Handled = $true; if ($ui.Tickets.IsEnabled) { Start-Level $i; $sky.Hold = $e.Key -eq 'Space' } }
        }
        elseif ($e.Key -eq 'Space' -and $ui.Card.Visibility -ne 'Visible' -and $ui.Note.Visibility -ne 'Visible') { $e.Handled = $true; Press-Up }
    })
    $win.Add_PreviewKeyUp({ param($s, $e) if ($e.Key -eq 'Space') { $sky.Hold = $false } })
    $sky.Add_MouseLeftButtonDown({ [void]$sky.CaptureMouse(); Press-Up })
    $sky.Add_MouseLeftButtonUp({ $sky.ReleaseMouseCapture() })
    $sky.Add_LostMouseCapture({ $sky.Hold = $false })
    $win.Add_Deactivated({ Suspend-Fly })
    $win.Add_Closed({ $sky.Run($false); $cardWait.Stop(); $noteWait.Stop(); $pickWait.Stop(); $watch.Stop() })
    $script:rec = Read-Record; New-Round; Show-Pick
}
function Hide-OffScreen { $win.WindowStartupLocation = 'Manual'; $win.Left = -4000; $win.Top = -4000; $win.ShowActivated = $false; $win.ShowInTaskbar = $false }   # 시험용

if ($Test -eq 'load') { return }
try {
    New-GameWindow
    if ($Test -eq 'hidden') {
        Hide-OffScreen; $bye = New-Object Windows.Threading.DispatcherTimer; $bye.Interval = [TimeSpan]::FromSeconds(3)
        $bye.Add_Tick({ $bye.Stop(); $k = New-Object Windows.Input.KeyEventArgs([Windows.Input.Keyboard]::PrimaryDevice, [Windows.PresentationSource]::FromVisual($win), 0, [Windows.Input.Key]::Escape)
            $k.RoutedEvent = [Windows.Input.Keyboard]::PreviewKeyDownEvent; $win.RaiseEvent($k) }); $bye.Start()
    } else { $win.Add_ContentRendered({ [void]$win.Activate(); [void]$sky.Focus() }) }
    if ($At -match '^(-?\d+),(-?\d+)$') {
        $atX = [int]$Matches[1]; $atY = [int]$Matches[2]; $win.WindowStartupLocation = 'Manual'
        $win.Add_SourceInitialized({ [void][Habi.Dpi]::SetWindowPos((New-Object Windows.Interop.WindowInteropHelper($win)).Handle, [IntPtr]::Zero, $atX, $atY, 0, 0, 0x15) })   # 크기·앞뒤·활성은 그대로
    }
    $app = New-Object Windows.Application
    $app.add_DispatcherUnhandledException({ param($s, $e) Log "오류: $($e.Exception.Message)"; $e.Handled = $true; $win.Close() })
    [void]$app.Run($win)
} catch {
    Log "켜지 못함: $($_.Exception.Message)"
    if (-not $Test) { [void][Windows.MessageBox]::Show("게임을 열지 못했어요.`n까닭: $logFile", '하비의 종이비행') }
    exit 1
}
