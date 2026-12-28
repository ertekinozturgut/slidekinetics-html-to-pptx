# Plays a copy of a .pptx in desktop PowerPoint and records what is on screen. Started by powerpoint_test.py; needs Windows PowerShell 5.1.
param([Parameter(Mandatory=$true)][string]$Plan, [Parameter(Mandatory=$true)][string]$Out)
$ErrorActionPreference = 'Stop'
$pl = [IO.File]::ReadAllText($Plan, [Text.Encoding]::UTF8) | ConvertFrom-Json
$R = [ordered]@{ player = 'PowerPoint'; status = 'started'; version = ''; sha256 = $pl.sha256; deck = $pl.deck; windowed = $true; capture = ''; slides = @(); states = @(); fonts = @(); errors = @() }
function Save { [IO.File]::WriteAllText($Out, ($R | ConvertTo-Json -Depth 9), (New-Object Text.UTF8Encoding $false)) }
Add-Type -AssemblyName System.Drawing
Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System; using System.Drawing; using System.Drawing.Imaging; using System.Runtime.InteropServices;
public static class KdWin {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; }
  [DllImport("user32.dll")] static extern bool GetClientRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] static extern bool ClientToScreen(IntPtr h, ref POINT p);
  [DllImport("user32.dll")] static extern bool PrintWindow(IntPtr h, IntPtr dc, uint f);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr h);
  public static Bitmap Grab(IntPtr h, bool screen) {
    RECT w, c; GetWindowRect(h, out w); GetClientRect(h, out c); POINT p = new POINT(); ClientToScreen(h, ref p);
    int W = Math.Max(1, w.R - w.L), H = Math.Max(1, w.B - w.T), cw = Math.Max(1, c.R), ch = Math.Max(1, c.B);
    if (screen) { Bitmap s = new Bitmap(cw, ch, PixelFormat.Format24bppRgb); using (Graphics g = Graphics.FromImage(s)) g.CopyFromScreen(p.X, p.Y, 0, 0, new Size(cw, ch)); return s; }
    using (Bitmap b = new Bitmap(W, H, PixelFormat.Format24bppRgb)) { using (Graphics g = Graphics.FromImage(b)) { IntPtr dc = g.GetHdc(); PrintWindow(h, dc, 2); g.ReleaseHdc(dc); } return b.Clone(new Rectangle(p.X - w.L, p.Y - w.T, Math.Min(cw, W), Math.Min(ch, H)), PixelFormat.Format24bppRgb); }
  }
  public static bool Blank(Bitmap b) { int a = b.GetPixel(b.Width / 2, b.Height / 2).ToArgb(); for (int i = 1; i < 24; i++) for (int j = 1; j < 24; j++) if (b.GetPixel(b.Width * i / 24, b.Height * j / 24).ToArgb() != a) return false; return true; }
}
'@
[void][KdWin]::SetProcessDPIAware()
$app = $null; $pres = $null; $win = $null
$running = @(Get-Process POWERPNT -ErrorAction SilentlyContinue).Count -gt 0
try {
  try { $app = New-Object -ComObject PowerPoint.Application } catch { $R.status = 'unavailable'; $R.errors += "PowerPoint could not be started: $($_.Exception.Message)"; Save; exit 3 }
  $R.version = "$($app.Version).$($app.Build)"; $openBefore = $app.Presentations.Count
  $pres = $app.Presentations.Open($pl.copy, -1, 0, -1)          # read-only copy, own window
  $R.slideCount = $pres.Slides.Count
  foreach ($f in $pres.Fonts) { try { $R.fonts += [ordered]@{ name = $f.Name; embedded = [bool]$f.Embedded } } catch { } }
  function Texts($shapes, $list) {
    foreach ($s in $shapes) {
      if ($s.Type -eq 6) { Texts $s.GroupItems $list; continue }
      if ($s.HasTable) {
        for ($r = 1; $r -le $s.Table.Rows.Count; $r++) { for ($c = 1; $c -le $s.Table.Columns.Count; $c++) {
          $z = $s.Table.Cell($r, $c).Shape; $t = $z.TextFrame2.TextRange
          if ($t.Text) { [void]$list.Add([ordered]@{ id = $s.Id; row = $r; col = $c; text = $t.Text; lines = $t.Lines(-1, -1).Count; w = $t.BoundWidth; h = $t.BoundHeight; boxW = $z.Width; boxH = $z.Height; font = $t.Font.Name }) } } }
        continue }
      if ($s.HasTextFrame) { $t = $s.TextFrame2.TextRange
        if ($t.Text) { $fn = @(); foreach ($q in $t.Runs(-1, -1)) { $fn += $q.Font.Name }
          [void]$list.Add([ordered]@{ id = $s.Id; text = $t.Text; lines = $t.Lines(-1, -1).Count; x = $t.BoundLeft; y = $t.BoundTop; w = $t.BoundWidth; h = $t.BoundHeight; boxW = $s.Width; boxH = $s.Height; rot = $s.Rotation; font = (($fn | Select-Object -Unique) -join ', ') }) } }
    } }
  foreach ($s in $pres.Slides) {
    $n = $s.SlideIndex; $e = @(); $q = $s.TimeLine.MainSequence
    for ($i = 1; $i -le $q.Count; $i++) { $x = $q.Item($i); $e += [ordered]@{ n = $i; id = $x.Shape.Id; trigger = $x.Timing.TriggerType; exit = [bool]$x.Exit; type = $x.EffectType; delay = $x.Timing.TriggerDelayTime; dur = $x.Timing.Duration } }
    $list = New-Object Collections.ArrayList; try { Texts $s.Shapes $list } catch { $R.errors += "slide $n, text measurement: $($_.Exception.Message)" }
    $still = "pp_still$n.png"; try { $s.Export((Join-Path $pl.dir $still), 'PNG', $pl.w, $pl.h) } catch { $still = $null; $R.errors += "slide $n, still: $($_.Exception.Message)" }
    $R.slides += [ordered]@{ slide = $n; effects = $e; texts = @($list); still = $still }
  }
  Save
  $set = $pres.SlideShowSettings; $set.ShowType = 2; $set.AdvanceMode = 1; $set.LoopUntilStopped = 0; $set.ShowWithAnimation = -1; $set.StartingSlide = 1; $set.EndingSlide = $pres.Slides.Count; $set.RangeType = 2
  $win = $set.Run(); $sw = [Diagnostics.Stopwatch]::StartNew()
  while ($true) {   # bounded wait for the show window
    try { if ($win.View.State -eq 1 -and [KdWin]::IsWindow([IntPtr]$win.HWND)) { break } } catch { }
    if ($sw.Elapsed.TotalSeconds -gt 20) { throw 'the slide show window was not ready within 20 seconds' }; Start-Sleep -Milliseconds 100 }
  $h = [IntPtr]$win.HWND; $v = $win.View; $screen = $false
  try { $win.Left = 40; $win.Top = 40; $win.Width = $pl.winW; $win.Height = $pl.winH } catch { }
  $v.GotoSlide(1, -1); $clock = [Diagnostics.Stopwatch]::StartNew(); $k = 0
  foreach ($p in $pl.steps) {
    if ($k -gt 0) { $v.Next(); $clock.Restart() }
    $k++; $fr = @(); $j = 0
    foreach ($ms in $p.times) {
      $left = $ms - $clock.ElapsedMilliseconds; if ($left -gt 0) { Start-Sleep -Milliseconds $left }
      $at = $clock.ElapsedMilliseconds; $b = [KdWin]::Grab($h, $screen)
      if (-not $screen -and [KdWin]::Blank($b)) { $b.Dispose(); $screen = $true; [void][KdWin]::SetForegroundWindow($h); Start-Sleep -Milliseconds 60; $b = [KdWin]::Grab($h, $true) }
      $f = "pp$($p.slide)_$($p.step)_$j.jpg"; $b.Save((Join-Path $pl.dir $f), [Drawing.Imaging.ImageFormat]::Jpeg); $b.Dispose(); $j++
      $fr += [ordered]@{ t = $at; file = $f; rest = ($j -eq $p.times.Count) } }
    $si = 0; $ci = -1; $cc = -1; try { $si = $v.Slide.SlideIndex; $ci = $v.GetClickIndex(); $cc = $v.GetClickCount() } catch { }
    $R.states += [ordered]@{ slide = $p.slide; step = $p.step; shown_slide = $si; click_index = $ci; click_count = $cc; frames = $fr }
    Save
  }
  $R.capture = $(if ($screen) { 'screen' } else { 'window' }); $R.status = 'done'
} catch { $R.status = 'failed'; $R.errors += $_.Exception.Message }
finally {   # close only what this test opened
  try { if ($win) { $win.View.Exit() } } catch { }
  try { if ($pres) { $pres.Saved = -1; $pres.Close() } } catch { }
  try { if ($app -and -not $running -and $app.Presentations.Count -eq 0) { $app.Quit() } } catch { }
  foreach ($o in $win, $pres, $app) { if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { } } }
  [GC]::Collect(); Save
}
if ($R.status -eq 'done') { exit 0 } else { exit 1 }
