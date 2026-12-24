# PowerPoint 확인 창 점검 (대표 결정 216): 안내문 만들기를 시작할 때 사용자 PowerPoint에 확인 창(문서 복구·보안 경고·저장 묻기 등)이 떠 있는지 본다
#   ppt_dialog_check.ps1        → [확인 창] <창 제목> 줄(있으면) 또는 '없음'
# 확인 창이 떠 있으면 하비의 PowerPoint 작업이 그 창에 막혀 멈출 수 있다. 하비는 사용자에게 바로 알리고(닫아 달라고), 사용자 PowerPoint를 끄지 않는다.
# 창을 누르거나 닫지 않는다(보기만 함).
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Collections.Generic; using System.Runtime.InteropServices;
public static class HabiWin {
    delegate bool EnumProc(IntPtr h, IntPtr p);
    [DllImport("user32.dll")] static extern bool EnumWindows(EnumProc f, IntPtr p);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
    public static List<string> Dialogs(uint[] pids) {
        var r = new List<string>(); var set = new HashSet<uint>(pids);
        EnumWindows((h, p) => {
            uint pid; GetWindowThreadProcessId(h, out pid);
            if (set.Contains(pid) && IsWindowVisible(h)) {
                var c = new StringBuilder(256); GetClassName(h, c, 256); var t = new StringBuilder(512); GetWindowText(h, t, 512);
                string cls = c.ToString(); if (cls == "#32770" || cls == "NUIDialog" || cls.StartsWith("bosa_sdm")) r.Add(t.ToString() + "\t" + cls);
            }
            return true; }, IntPtr.Zero);
        return r;
    }
}
'@
$pids = @(Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object { [uint32]$_.Id })
if (-not $pids.Count) { '없음 (PowerPoint가 켜져 있지 않음)'; exit 0 }
$d = @([HabiWin]::Dialogs([uint32[]]$pids))
if (-not $d.Count) { '없음'; exit 0 }
foreach ($x in $d) { $t, $c = $x -split "`t"; "[확인 창] $(if ($t) { $t } else { '(제목 없음)' })  ($c)" }
exit 0
