#==APP==#
# Office Signal app - downloaded and run by the Office Signal launcher.
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, Microsoft.VisualBasic
try {
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
$global:appVersion = '2026-12-28.10'

function Get-VerNum([string]$v) { try { $q = $v.Trim().Split('.'); return ([int64]($q[0].Replace('-', '')) * 1000 + [int64]$q[1]) } catch { return [int64]0 } }
function Get-TextVer([string]$t) { if ($t -match "appVersion = '([^']+)'") { return $matches[1] } else { return '' } }
$global:goodFile = Join-Path (Join-Path $env:APPDATA 'OfficeSignal') 'app.good.ps1'
# never run an older copy than the newest one that already worked
if (-not $global:fallbackTried -and (Test-Path $global:goodFile)) {
  $goodText = [IO.File]::ReadAllText($global:goodFile)
  if ((Get-VerNum (Get-TextVer $goodText)) -gt (Get-VerNum $global:appVersion)) { $global:fallbackTried = $true; iex $goodText; return }
}

# ---- only one copy running: if already running, ask it to show the window ----
$created = $false
$global:mutex = New-Object System.Threading.Mutex($true, 'Local\OfficeSignalApp', [ref]$created)
$verFile = Join-Path (Join-Path $env:APPDATA 'OfficeSignal') 'running.txt'
if (-not $created) {
  $runningVer = ''; try { $runningVer = ([IO.File]::ReadAllText($verFile)).Trim() } catch {}
  if ($runningVer -eq $global:appVersion) {
    try { ([System.Threading.EventWaitHandle]::OpenExisting('Local\OfficeSignalShow')).Set() | Out-Null } catch {}
    return
  }
  # a newer version was just downloaded: ask the old one to close, then take over
  try { ([System.Threading.EventWaitHandle]::OpenExisting('Local\OfficeSignalQuit')).Set() | Out-Null } catch {}
  $got = $false
  try { $got = $global:mutex.WaitOne(8000) } catch [System.Threading.AbandonedMutexException] { $got = $true }
  if (-not $got) {
    try { ([System.Threading.EventWaitHandle]::OpenExisting('Local\OfficeSignalShow')).Set() | Out-Null } catch {}
    return
  }
}
try { [IO.Directory]::CreateDirectory((Split-Path $verFile)) | Out-Null; [IO.File]::WriteAllText($verFile, $global:appVersion) } catch {}

# ---- who am I (asked once, saved) ----
$global:dir = Join-Path $env:APPDATA 'OfficeSignal'
New-Item -ItemType Directory -Force -Path $global:dir | Out-Null
$cfg = Join-Path $global:dir 'me.txt'
$global:myName = $null; $global:myCid = $null
if (Test-Path $cfg) { $lines = @(Get-Content $cfg -Encoding UTF8); if ($lines.Count -ge 2) { $global:myName = $lines[0].Trim(); $global:myCid = $lines[1].Trim() } }
if (-not $global:myName) {
  $n = [Microsoft.VisualBasic.Interaction]::InputBox('Your name (your colleague will see it):', 'Office Signal', $env:USERNAME)
  if (-not $n -or -not $n.Trim()) { return }
  $global:myName = $n.Trim()
  $global:myCid = [guid]::NewGuid().ToString('N').Substring(0, 12)
  [IO.File]::WriteAllLines($cfg, [string[]]@($global:myName, $global:myCid), (New-Object Text.UTF8Encoding $false))
}

# ---- the app itself (native Windows window) ----
$cs = @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

public class OsMsg {
  public string Key = "", Name = "", C = "", Text = "", Type = "";
  public long Time, SeenT;
  public bool Mine;
  public string Url = "";
  public Image Img;
  public bool ImgFailed, ImgLoading;
  // "own": a creation made in the app (text + emoji + picture + sound)
  public string Say = "", Emo = "", Snd = "", SndExt = "";
  public int PicW, PicH;
  public bool HasOwnPic { get { return Type == "own" && Url != "" && PicW > 0 && PicH > 0; } }
}

// one creation, saved on this PC in mine\<id>
public class OwnItem {
  public string Id = "", Dir = "", Say = "", Emo = "", SndExt = "", SndName = "";
  public int PicW, PicH;
  public string PicUrl, SndUrl;
  public DateTime PicAt = DateTime.MinValue, SndAt = DateTime.MinValue;
  public bool Busy;
  public string PicFile { get { return Path.Combine(Dir, "pic.jpg"); } }
  public string SndFile { get { return Path.Combine(Dir, "sound" + SndExt); } }
  public string FullText { get { return (Emo + " " + Say).Trim(); } }
}

public static class OsNative {
  [DllImport("user32.dll")] public static extern IntPtr WindowFromPoint(Point p);
  [DllImport("user32.dll")] public static extern IntPtr GetAncestor(IntPtr h, uint flags);
  [DllImport("user32.dll")] public static extern bool ReleaseCapture();
  [DllImport("user32.dll")] public static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, string l);
  [DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string id);
  [DllImport("user32.dll")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr ctx);
  [DllImport("user32.dll")] public static extern IntPtr GetDC(IntPtr h);
  [DllImport("user32.dll")] public static extern int ReleaseDC(IntPtr h, IntPtr dc);
  [DllImport("gdi32.dll")] public static extern int GetDeviceCaps(IntPtr dc, int index);
  [DllImport("winmm.dll", CharSet = CharSet.Unicode)] public static extern int mciSendString(string cmd, StringBuilder ret, int len, IntPtr cb);
  [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr FindWindow(string cls, string title);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);
  public static void MediaKey(byte vk) { keybd_event(vk, 0, 1, UIntPtr.Zero); keybd_event(vk, 0, 3, UIntPtr.Zero); }
  [DllImport("user32.dll")] public static extern bool RegisterHotKey(IntPtr h, int id, uint mods, uint vk);
  [DllImport("user32.dll")] public static extern bool UnregisterHotKey(IntPtr h, int id);
  public static void Drag(Form f) { ReleaseCapture(); SendMessage(f.Handle, 0xA1, (IntPtr)2, IntPtr.Zero); }
}

// Keyboard shortcuts that work from any app (changed in Settings, saved in keys.txt)
public class OsHotkeys : NativeWindow, IDisposable {
  public event Action<int> Pressed;
  public const int Count = 5;
  public static string[] Names = { "Emergency", "Come please", "Call off", "Open Messages", "Music pause" };
  public static uint[] DefMods = { 3, 3, 3, 3, 3 };                 // Ctrl + Alt
  public static uint[] DefVk = { 0x31, 0x32, 0x33, 0x4D, 0x50 };    // 1, 2, 3, M, P
  public uint[] Mods = new uint[Count], Vk = new uint[Count];
  public List<string> Failed = new List<string>();
  string file;
  public OsHotkeys(string cfgDir) {
    file = Path.Combine(cfgDir, "keys.txt");
    CreateHandle(new CreateParams());
    for (int i = 0; i < Count; i++) { Mods[i] = DefMods[i]; Vk[i] = DefVk[i]; }
    try {
      if (File.Exists(file)) {
        string[] l = File.ReadAllLines(file);
        for (int i = 0; i < Count && i < l.Length; i++) { string[] q = l[i].Split(','); Mods[i] = uint.Parse(q[0]); Vk[i] = uint.Parse(q[1]); }
      }
    } catch { }
    Apply();
  }
  public void Apply() {
    Failed.Clear();
    for (int i = 0; i < Count; i++) {
      OsNative.UnregisterHotKey(Handle, i + 1);
      if (Vk[i] == 0) continue;
      if (!OsNative.RegisterHotKey(Handle, i + 1, Mods[i] | 0x4000, Vk[i])) Failed.Add(Label(Mods[i], Vk[i]));
    }
  }
  public void Set(int i, uint mods, uint vk) {
    Mods[i] = mods; Vk[i] = vk; Apply();
    try { string[] l = new string[Count]; for (int k = 0; k < Count; k++) l[k] = Mods[k] + "," + Vk[k]; File.WriteAllLines(file, l); } catch { }
  }
  public void Reset() { for (int i = 0; i < Count; i++) Set(i, DefMods[i], DefVk[i]); }
  public static string Label(uint mods, uint vk) {
    if (vk == 0) return "None";
    List<string> p = new List<string>();
    if ((mods & 2) != 0) p.Add("Ctrl"); if ((mods & 1) != 0) p.Add("Alt"); if ((mods & 4) != 0) p.Add("Shift"); if ((mods & 8) != 0) p.Add("Win");
    Keys k = (Keys)vk; string n = k.ToString();
    if (k >= Keys.D0 && k <= Keys.D9) n = ((int)k - (int)Keys.D0).ToString();
    else if (k >= Keys.NumPad0 && k <= Keys.NumPad9) n = "Num " + ((int)k - (int)Keys.NumPad0);
    p.Add(n);
    return string.Join(" + ", p.ToArray());
  }
  protected override void WndProc(ref Message m) {
    if (m.Msg == 0x0312 && Pressed != null) { int id = m.WParam.ToInt32(); Pressed(id); }
    base.WndProc(ref m);
  }
  public void Dispose() { try { for (int i = 1; i <= Count; i++) OsNative.UnregisterHotKey(Handle, i); DestroyHandle(); } catch { } }
}

// A box that records a shortcut: click it, then press the keys
public class KeyBox : Control {
  public int Index; public bool Recording;
  public event EventHandler Changed;
  public uint Mods, Vk;
  Font f = new Font("Segoe UI Semibold", 10f);
  public KeyBox() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
    Cursor = Cursors.Hand; TabStop = true;
  }
  protected override void OnClick(EventArgs e) { base.OnClick(e); Recording = true; Focus(); Invalidate(); }
  protected override void OnLostFocus(EventArgs e) { base.OnLostFocus(e); Recording = false; Invalidate(); }
  protected override bool IsInputKey(Keys k) { return true; }
  protected override bool ProcessCmdKey(ref Message msg, Keys keyData) {
    if (!Recording) return base.ProcessCmdKey(ref msg, keyData);
    Keys k = keyData & Keys.KeyCode;
    if (k == Keys.ControlKey || k == Keys.ShiftKey || k == Keys.Menu || k == Keys.LWin || k == Keys.RWin) return true;
    if (k == Keys.Escape) { Recording = false; Invalidate(); return true; }
    uint mods = 0;
    if ((keyData & Keys.Control) != 0) mods |= 2; if ((keyData & Keys.Alt) != 0) mods |= 1; if ((keyData & Keys.Shift) != 0) mods |= 4;
    if (Control.ModifierKeys.HasFlag(Keys.LWin)) mods |= 8;
    if ((k == Keys.Back || k == Keys.Delete) && mods == 0) { Mods = 0; Vk = 0; }
    else {
      bool alone = (k >= Keys.F1 && k <= Keys.F24) || (k >= Keys.NumPad0 && k <= Keys.NumPad9);
      if (mods == 0 && !alone) { Recording = true; Text = "Add Ctrl or Alt (or use F1-F12)"; Invalidate(); return true; }
      Mods = mods; Vk = (uint)k;
    }
    Recording = false; Text = ""; Invalidate();
    if (Changed != null) Changed(this, EventArgs.Empty);
    return true;
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(Parent != null ? Parent.BackColor : OsUi.Bg);
    Color border = Recording ? OsUi.Blue : OsUi.Line;
    using (GraphicsPath p = OsUi.Round(new RectangleF(0.5f, 0.5f, Width - 1, Height - 1), 9)) {
      using (SolidBrush b = new SolidBrush(OsUi.Box)) g.FillPath(b, p);
      using (Pen pn = new Pen(border, Recording ? 1.6f : 1f)) g.DrawPath(pn, p);
    }
    string t = Recording ? (Text != "" ? Text : "Press the keys...") : OsHotkeys.Label(Mods, Vk);
    TextRenderer.DrawText(g, t, f, ClientRectangle, Recording ? OsUi.Blue : OsUi.Ink, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
  }
}

public static class OsUi {
  public static bool Light;
  public static Color Bg = Color.FromArgb(22, 24, 28);
  public static Color Box = Color.FromArgb(32, 35, 39);
  public static Color Bubble = Color.FromArgb(47, 51, 54);
  public static Color Line = Color.FromArgb(47, 51, 54);
  public static Color Ink = Color.FromArgb(231, 233, 234);
  public static Color Mute = Color.FromArgb(113, 118, 123);
  public static Color PillBg = Color.FromArgb(32, 35, 39);
  public static Color PillLine = Color.FromArgb(47, 51, 54);
  public static Color PillInk = Color.FromArgb(231, 233, 234);
  public static void SetTheme(bool light) {
    Light = light;
    if (light) {
      Bg = Color.FromArgb(250, 249, 245); Box = Color.White; Bubble = Color.FromArgb(240, 238, 230);
      Line = Color.FromArgb(229, 226, 216); Ink = Color.FromArgb(61, 57, 41); Mute = Color.FromArgb(135, 134, 127);
    } else {
      Bg = Color.FromArgb(38, 38, 36); Box = Color.FromArgb(48, 48, 46); Bubble = Color.FromArgb(20, 20, 19);
      Line = Color.FromArgb(62, 62, 58); Ink = Color.FromArgb(240, 238, 230); Mute = Color.FromArgb(166, 163, 154);
    }
  }
  public static Color Clay = Color.FromArgb(217, 119, 87);
  public static Color Hover() { return Mix(Bg, Ink, 0.09f); }
  public static void DrawCentered(Graphics g, string text, Font f, RectangleF r, Color c) {
    using (SolidBrush b = new SolidBrush(c)) using (StringFormat sf = new StringFormat()) {
      sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
      TextRenderingHint old = g.TextRenderingHint; g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
      g.DrawString(text, f, b, new RectangleF(r.X, r.Y + 0.5f, r.Width, r.Height), sf);
      g.TextRenderingHint = old;
    }
  }
  public static void DrawAvatar(Graphics g, string name, RectangleF r, Color ring, Font f) {
    Color c = AvatarColor(name);
    using (SolidBrush b = new SolidBrush(c)) g.FillEllipse(b, r);
    if (ring != Color.Empty) { using (Pen pn = new Pen(ring, 2f)) g.DrawEllipse(pn, r); }
    DrawCentered(g, Initial(name), f, r, Color.White);
  }
  public static Color Blue = Color.FromArgb(29, 155, 240);
  public static Color Red = Color.FromArgb(244, 33, 46);
  public static Color Yellow = Color.FromArgb(255, 212, 0);
  public static Color Green = Color.FromArgb(0, 186, 124);
  public static Color DarkText = Color.FromArgb(15, 20, 25);
  public static Color[] Avatars = { Color.FromArgb(120, 86, 255), Color.FromArgb(0, 186, 124), Color.FromArgb(249, 24, 128), Color.FromArgb(255, 122, 0), Color.FromArgb(29, 155, 240), Color.FromArgb(212, 165, 0) };

  public static GraphicsPath Round(RectangleF r, float rad) {
    GraphicsPath p = new GraphicsPath();
    float d = rad * 2;
    if (d > r.Height) d = r.Height;
    if (d > r.Width) d = r.Width;
    if (d < 1) { p.AddRectangle(r); return p; }
    p.AddArc(r.X, r.Y, d, d, 180, 90);
    p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
    p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
    p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
    p.CloseFigure();
    return p;
  }
  public static bool IsSignal(string k) { return k == "red" || k == "yellow" || k == "green"; }
  public static bool IsChip(string k) { return IsSignal(k) || k == "live" || k == "livestop"; }
  public static Color Purple = Color.FromArgb(127, 90, 240);
  public static Color KindColor(string k) { if (k == "music") return Purple; if (k == "red") return Red; if (k == "yellow") return Yellow; if (k == "msg" || k == "live") return Blue; if (k == "livestop") return Bubble; return Green; }
  public static Color KindDark(string k) { if (k == "music") return Color.FromArgb(58, 36, 128); if (k == "red") return Color.FromArgb(122, 0, 0); if (k == "yellow") return Color.FromArgb(122, 96, 0); if (k == "msg" || k == "live") return Color.FromArgb(11, 79, 128); return Color.FromArgb(0, 84, 56); }
  public static Color KindText(string k) { if (k == "livestop") return Ink; return k == "yellow" ? DarkText : Color.White; }
  public static string KindLabel(string k) { if (k == "red") return "Emergency"; if (k == "yellow") return "Come please"; return "Call off - break"; }
  public static Color AvatarColor(string s) {
    int h = 0;
    foreach (char ch in s) { h = unchecked(h * 31 + ch); }
    return Avatars[(int)((uint)h % (uint)Avatars.Length)];
  }
  public static string Initial(string s) { s = (s ?? "").Trim(); return s.Length > 0 ? s.Substring(0, 1).ToUpper() : "?"; }
  public static Color Mix(Color a, Color b, float t) {
    return Color.FromArgb((int)(a.R + (b.R - a.R) * t), (int)(a.G + (b.G - a.G) * t), (int)(a.B + (b.B - a.B) * t));
  }
  public static Bitmap MakeBitmap(int size) {
    Bitmap bmp = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
    using (Graphics g = Graphics.FromImage(bmp)) {
      g.SmoothingMode = SmoothingMode.AntiAlias;
      g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
      g.Clear(Color.Transparent);
      using (GraphicsPath p = Round(new RectangleF(0, 0, size - 1, size - 1), size * 0.2f))
      using (SolidBrush b = new SolidBrush(Color.FromArgb(51, 6, 10))) { g.FillPath(b, p); }
      using (Font f = new Font("Segoe UI Semibold", Math.Max(6f, size * 0.42f), FontStyle.Regular, GraphicsUnit.Pixel))
      using (SolidBrush tb = new SolidBrush(Color.FromArgb(255, 92, 92)))
      using (StringFormat sf = new StringFormat()) {
        sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
        g.DrawString("Os", f, tb, new RectangleF(0, size * 0.02f, size, size), sf);
      }
    }
    return bmp;
  }
  public const string JokeText = "nta 9090lian";
  public const string CryText = "ti gha b3di mni hal3ar";
  public const string AngryText = "rani m9ele9!";
  public static bool IsPic(string t) { return t == "joke" || t == "cry" || t == "angry" || t == "cringe" || t == "heart" || t == "india" || t == "food" || t == "police" || t == "danger"; }
  public const string CringeText = "WA LHERGAWI";
  public const string HeartText = "\u2764";
  public const string IndiaText = "\uD83C\uDDEE\uD83C\uDDF3 Namaste!";
  public const string FoodText = "\uD83E\uDD58 Wa9t lmakla!";
  // the emojis of "My creations": one picture (sounds/emoji1.png on GitHub), 12 per line, 64 px each
  public static readonly string[] Emos = { "\uD83D\uDE02", "\uD83E\uDD23", "\uD83D\uDE05", "\uD83D\uDE0A", "\uD83D\uDE0D", "\uD83D\uDE18", "\uD83D\uDE0E", "\uD83E\uDD29", "\uD83E\uDD73", "\uD83D\uDE1C", "\uD83E\uDD2A", "\uD83D\uDE0F", "\uD83D\uDE12", "\uD83D\uDE44", "\uD83D\uDE2C", "\uD83D\uDE34", "\uD83E\uDD71", "\uD83E\uDD14", "\uD83E\uDD28", "\uD83D\uDE10", "\uD83D\uDE33", "\uD83E\uDD7A", "\uD83D\uDE22", "\uD83D\uDE2D", "\uD83D\uDE21", "\uD83E\uDD2C", "\uD83E\uDD2F", "\uD83D\uDE31", "\uD83E\uDD76", "\uD83E\uDD75", "\uD83E\uDD22", "\uD83E\uDD2E", "\uD83E\uDD27", "\uD83E\uDD12", "\uD83E\uDD21", "\uD83D\uDC7B", "\uD83D\uDC80", "\uD83D\uDC7D", "\uD83E\uDD16", "\uD83D\uDCA9", "\uD83D\uDE08", "\uD83D\uDC40", "\uD83D\uDE48", "\uD83D\uDE49", "\uD83D\uDE4A", "\uD83D\uDC4D", "\uD83D\uDC4E", "\uD83D\uDC4C", "\uD83D\uDC4F", "\uD83D\uDE4F", "\uD83D\uDCAA", "\uD83E\uDD1D", "\uD83E\uDD19", "\uD83D\uDC4B", "\uD83E\uDD1E", "\uD83D\uDC4A", "\uD83E\uDEE1", "\uD83E\uDEE0", "\uD83E\uDD26", "\uD83E\uDD37", "\uD83D\uDC94", "\uD83D\uDCAF", "\uD83D\uDCA5", "\uD83D\uDD25", "\u2B50", "\uD83C\uDF89", "\uD83C\uDF81", "\uD83C\uDFC6", "\uD83D\uDC51", "\uD83D\uDC8E", "\uD83D\uDCB0", "\uD83D\uDE80", "\u2615", "\uD83C\uDF75", "\uD83E\uDD50", "\uD83C\uDF55", "\uD83C\uDF54", "\uD83C\uDF5F", "\uD83C\uDF2E", "\uD83E\uDD58", "\uD83C\uDF57", "\uD83C\uDF49", "\uD83C\uDF4C", "\uD83C\uDF70", "\uD83D\uDC31", "\uD83D\uDC36", "\uD83D\uDC35", "\uD83D\uDC14", "\uD83D\uDC22", "\uD83D\uDC10", "\uD83D\uDC11", "\uD83D\uDC34", "\uD83E\uDD81", "\uD83D\uDC38", "\uD83D\uDC0D", "\uD83E\uDD84", "\u26BD", "\uD83C\uDFC0", "\uD83C\uDFAE", "\uD83C\uDFA7", "\uD83C\uDFB5", "\uD83C\uDFA4", "\uD83D\uDCF8", "\uD83C\uDFAC", "\uD83D\uDCBB", "\uD83D\uDCF1", "\uD83D\uDCDE", "\uD83D\uDD14", "\u23F0", "\u23F3", "\uD83D\uDCCC", "\uD83D\uDCCE", "\uD83D\uDCE6", "\uD83D\uDCE7", "\u2705", "\u274C", "\u2753", "\u2757", "\uD83D\uDCA1", "\uD83C\uDF19" };
  public static string EmoFile = "";
  static Image emoSheet;
  static Image EmoSheet() {
    if (emoSheet == null) { try { if (EmoFile != "" && File.Exists(EmoFile)) emoSheet = Image.FromStream(new MemoryStream(File.ReadAllBytes(EmoFile))); } catch { } }
    return emoSheet;
  }
  public static bool HasEmo(string e) { return !string.IsNullOrEmpty(e) && Array.IndexOf(Emos, e) >= 0 && EmoSheet() != null; }
  public static void DrawEmo(Graphics g, string e, Rectangle r) {
    int i = Array.IndexOf(Emos, e); Image sh = EmoSheet();
    if (i < 0 || sh == null) return;
    InterpolationMode old = g.InterpolationMode; g.InterpolationMode = InterpolationMode.HighQualityBicubic;
    g.DrawImage(sh, r, new Rectangle((i % 12) * 64, (i / 12) * 64, 64, 64), GraphicsUnit.Pixel);
    g.InterpolationMode = old;
  }
  static Image food, foodIcon;
  // the chef photo, shown above the "food" message
  public static Image FoodImage() {
    if (food == null) { try { food = Image.FromStream(new MemoryStream(Convert.FromBase64String(FoodB64))); } catch { } }
    return food;
  }
  // the food emoji in color, used on the button
  public static Image FoodIcon() {
    if (foodIcon == null) { try { foodIcon = Image.FromStream(new MemoryStream(Convert.FromBase64String(FoodIconB64))); } catch { } }
    return foodIcon;
  }
  public const string FoodIconB64 = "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";
  public const string FoodB64 = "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";
  // "lick": the words, then the tongue emoji in color
  public const string LickWord = "Hyeddd fomk";
  public const string LickText = LickWord + " \uD83D\uDC45";
  static Image lickIcon;
  public static Image LickIcon() {
    if (lickIcon == null) { try { lickIcon = Image.FromStream(new MemoryStream(Convert.FromBase64String(LickIconB64))); } catch { } }
    return lickIcon;
  }
  public const string LickIconB64 = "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";
  // "nod" (wake up): the word, then the eggplant emoji in color
  public const string NodWord = "Nooooodd";
  public const string NodText = NodWord + " \uD83C\uDF46";
  static Image nodIcon;
  public static Image NodIcon() {
    if (nodIcon == null) { try { nodIcon = Image.FromStream(new MemoryStream(Convert.FromBase64String(NodIconB64))); } catch { } }
    return nodIcon;
  }
  public const string NodIconB64 = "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";
  public const string PoliceText = "\uD83D\uDC6E";
  static Image police, policeIcon, clipFrame;
  static int clipIdx = -1;
  static List<byte[]> clipFrames;
  public const double ClipFps = 15;
  // which "police" message is playing its video now, and since when
  public static string ClipKey = "";
  public static DateTime ClipStart = DateTime.MinValue;
  public static Image PoliceImage() {
    if (police == null) { try { police = Image.FromStream(new MemoryStream(Convert.FromBase64String(PoliceB64))); } catch { } }
    return police;
  }
  public static Image PoliceIcon() {
    if (policeIcon == null) { try { policeIcon = Image.FromStream(new MemoryStream(Convert.FromBase64String(PoliceIconB64))); } catch { } }
    return policeIcon;
  }
  // the video file: number of frames, then (size + JPEG) for each frame
  public static bool LoadClip(string file) {
    if (clipFrames != null) return true;
    try {
      List<byte[]> l = new List<byte[]>();
      using (BinaryReader br = new BinaryReader(File.OpenRead(file))) {
        int n = br.ReadInt32();
        for (int i = 0; i < n; i++) { int len = br.ReadInt32(); byte[] d = br.ReadBytes(len); if (d.Length != len) return false; l.Add(d); }
      }
      if (l.Count == 0) return false;
      clipFrames = l; return true;
    } catch { return false; }
  }
  public static bool ClipPlaying() {
    return ClipKey != "" && clipFrames != null && (DateTime.Now - ClipStart).TotalSeconds < clipFrames.Count / ClipFps;
  }
  // the frame to show now (it follows the clock, so picture and sound stay together)
  public static Image ClipImage() {
    try {
      int i = Math.Max(0, Math.Min(clipFrames.Count - 1, (int)((DateTime.Now - ClipStart).TotalSeconds * ClipFps)));
      if (i != clipIdx || clipFrame == null) {
        Image next = Image.FromStream(new MemoryStream(clipFrames[i]));
        if (clipFrame != null) clipFrame.Dispose();
        clipFrame = next; clipIdx = i;
      }
      return clipFrame;
    } catch { return PoliceImage(); }
  }
  public const string PoliceIconB64 = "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";
  public const string PoliceB64 = "/9j/4AAQSkZJRgABAgABlQGUAAD//gAQTGF2YzYwLjMxLjEwMgD/2wBDAAgKCgsKCw0NDQ0NDRAPEBAQEBAQEBAQEBASEhIVFRUSEhIQEBISFBQVFRcXFxUVFRUXFxkZGR4eHBwjIyQrKzP/xAB9AAACAwEBAQEAAAAAAAAAAAAGBQIDBAcBAAgBAQAAAAAAAAAAAAAAAAAAAAAQAAIBAwIEBAQEAwcEAwEBAQECAwQAERIhBTFBE2FRInEUMpEGQoEjsVIVoXLBc+FiQ9EzNSQlNIJjshaSEQEAAAAAAAAAAAAAAAAAAAAA/8AAEQgA8AFAAwEiAAIRAAMRAP/aAAwDAQACEQMRAD8A3cIooWoIFaNG9AzqUH972y8C4fJ81NEfYY/a9FHEY4ox5IB/S2ILCwD5vtXhjg4jdP7LH++0cn2jAQSk0i+4BvqgAI3F0yRrYcbP2rUEntzI2P4gRa6f7c4lB+BZB5ow/Y32QLgnAv0qr7Gw4FJQ1UPzwyD8s/teQq681Ye4N/ob4RH6XW3DIW2Kg+6iw/PV/ab7pUfb1E4yIEz7Y/axuX7cpd/Q6ex/5sOXab+0+Nnkn21Hn0zOPcA3gk+3Khfkljb3BFgI6T735hvKyB+D1yfgDf2WvA9NUxfNBIP/AKmwWZv0G9h8VI9xi/MKegsMubkCLv7SG/PhweRNhC5c78NO3Rr87cq2HuL9yRcNUo6H6XHuHqo/aw2x1dREfRLIvsxtlHx3iUf++zeDAH9xaDWPK/tQNgaR/dVYuNaRP57Ff2NlXCOODiUrRGLtsF1ZzkG+R2Zfaf8A86T/AAj+9h1M8r8F+m/LD43G54uJsKGukr43sxdRA8rDKbzspNsMXSRYLyhukobZ4uplsMQjyRZLR1KUYzGF1Y5m0RueCRYbeJcQNYAGVMg/MBv7ZsH4ymqikP8ADg/1shZbX1cPdgkT+JTYG0c4wL1CbNia1UROzr9b0LxBYhnUMfWwL0mHI3YSh62Gw8ZjlfSRjxO1sjUBsYOLB3pXzFwMQNqBKejZ/O5rUlTubDdh0O1z7rj8N1Cp1eV36m6r9LD74gjmtw9MnMX53B1Fz0qwsMrUUJ5E3Q1CvneplIOzXAtKPGwXGj3vI9KRbsNIeYF26M8xYDXwcbj1Ire4BvE/BqOTnCn0x+1mGkKeV/NGj+BsAF/tyjbkHX2Y/wB94z9rhj6J3X+0Ab6EIrkExYcwf7ZrV+SWJ/fIvBJwPiUXOEN/ZYX2QaU3IHveKeupUQnVv5bWHHGpqqH56eUf/XP7XSWT8S4/tL/lfQm4q3cyFGnxF2x1EVQ+HgjIPXGDYc27dPIcYU+10VNLFEgZQc587PON0lLDAksGjJkAOBjpYVVnKD3sFRsz+0v/AJ0n+Ef3Fhtmv2iP/Pk/wm/cWHUtN/Yu7F+4sKcX4Vu/Fy02GIi4EXrK3ApYZcXWReordJWwzab8K3oAuttrDN2S129vQMXoi535JubBcVucSorAsM3Ii61BJsBl6XMmVKMvlnTbOmpofVlX3/CxB+mLWBmUYu9JDowVU+O+f6WBRTwcMWP9ZEyDzIPL8rtSGilOtCBoPp3OB4WHkBhjLL7Mb9hLxB01uVbpnrYFs0FDGrTKQknL5+ZvFBTltmlbc9P87GzGh56j+Zu96qVBlW5WBy9D2csJSRgDTjkT1zeg0zwoGV2JzyFgqcYrnwNYPkCo6XuPF6xB63j9hsbAoqKgUaq07D1eFzgraacel1+uL57XV71mhXz6SevndNOv6qhbDpryQKCxYYHPG91o8EoBSRTnlv8A3Wtipspp8xj63bTcH+HZWODpPjYM+3439g3rkBdl8t83VoEY559+dhDR4XTJhOe12ySaCpz6TsR4nldVURjlmwrUqeRza2u4nT8PX1nLkelBzP8Ala7vy0qMzAgDfexCKJ+MVjTSkhM/08gLBv8AzKu4v+lCuhTzOML9bf0v29GcGZ2c+Q2FtqSnihVVRQoFv4VsF0PBaOMACIfnve08Dp5lwFCe21uVXAvbEbDknGftWsSImNu8inVp5NsPLrfJasMNmBUg4IPS/wBg7EXyj7r+3Fqg9TTKA6gl1A+bxHjYcEFmf2l/3Bh/+Tf3WKzQNFzso+0f+5H/AA2sOv4v7FzxcWIVSfKwiziPc2ySWCeLZQGsTkkZzeuimWOUajtYEtPTLMxyQoF7m4ZBjaYZ8cWMVlQof9M4Hhav4uT+I/WwJZ+GzRbgah4b2qZCOe1wg4lPEfmJHjbSRxUoJABnrYKjGbokgY7i95OLgZLBeEeO47teh3BvZR8PlqN+QsM1OijJYZvUQnRRd0lG8J3tVNKflFhzoOT1vQr7XiEUg5Kx9r+xJ5GwuNRhvO9CyZ8LXYz03uxcg4sNjSb3XKSvpYEHGd7ZvSrHFDKRqVh6tJzgg8j5XZxml7lVSdldJnhj2PIHlvYJ6ckRg9cNdNLEJI2kcknJx15W9l4aaQKjSxtqByUOdPnm6YIE4fNLG7iRWgZhj/Utgj/GviM2yp30SZPS1RbdfBcXojWRstg4Fh0ykm1or5smEyMovl3D6sgrGbdy13Zk3b0g2BS1RTjIEkYYdCwF2o6GPLYY+G98mk1VE+EOC8gAPu1ldHL8EWgkOSrEFulgXNHG3MDzumSFGGc2HcXqJmlQQO3ybhTge94OH1VdrAkdiunVg7jFhL7kcosVKh3mOWPko/5uij7dJEMkDF562Q1Fc7t+BFUWvdTIfVy8rAlfj0EQ2yfa/YPuj1bI2PysPeGIb37E0ecYFh2em4zFUxBxseoN6BxWNPmIF84gyqejOPC11ZOxGkE2HcouI08i7Oufe/pZNV/nH4mrh3SVtvGyjh33PVIVSf1ryPnYK/unhvw07yxj0SerwB62t+0D/wCzx5xtfQOPslTw4uhyMZzfPvtPbi4/sPYdotZUvk6ba4tPUqRJ72GE7XbS03xLnJwoumSnlb5X0/lf1Ij08w9ZbPPysHf8sTPqYkeXKxOtJhnZF5A30EkmwPjShZ8rzI3sKYpG6myThspkk7QPOwuIE8zZZw6VaY6xzsHVVSyJvY3PM0ZK4INk7cQ7uMi745I5PmUH3AsBbh8MlTMCQdINnBqVp10rtbaigiC5CjPtYxxynkhkMiglG8uhsMNZXas72lQGQ5uynoausIwhC+Z2FmFJwZIRmRs2HHNOr1xHB/h87Z08qnCzLpJ8xztPFESdzptoIm04f1gfKRzFhKWng17AnJ5jldJolPW/CSm2TckYk9bC6KicK6930npc+ISM0geQhSiIqAXdEkj9DeGup5RiUnAGPewivFJIpEVoYlZeWpT+pn3vfxSL46KKXQIyNtgAcHzxzserp3kFMGOrCtuefOyfJakpVG+UybANalI5YNsYJJIY9LKCnUG2ZomL55C9C0OrawXK9IT5fkRbQLRSadWW/M3eOF0+N9Wf6XRPTxRrgLjOwsFtVM1FUMY41xzQlc+nz/K7opP5gJ2cgMygjGwyLzBKlo2RiHOkqmWXYH33vZw2nePWGGCLCuFjTt6t9sZP7XsMw1HRgAwkfTlbIwBhggG0FdileNVHz5sMccZ0ljuTubXTiQtscDrZTTKCt3SUkcvQZsOcy0bmTUrEDPLJv1IZy4VQTZ7/AC1LtjSCDIC5blmwJ+AUiiILIgYkYObAfuaifh9awUHtv6kP7j8r6dwlwAD7XLjlHT8TjETkKfwt5Gw4CZyoz5XqhqqedN10t52+qeAVFKxSSIkdGAJB/O8Y4HI3yDfysGVMzNQzx5yugnfztD9pnHGkH+l/2stg4dU0tJP3kwO22/5WIfap/wDex+z/ALWHdMWprRhlOLe4tfWoDFnysFOfTaSpmaJwU5g3v14utafvNkiwzNx2tA/6MX9f+bFKviE08peRce3K+itQxOuMWlm4SM4FgOU8usi3661Fxj4TobOrFtkiZfSd/GwqhYm31N8wtYtPjlb+kgbYnlYElMxAtphZFwwBHjaHvdu6ZOIFRtYNp5UgXCgDHQWhlrz02tZNWluZvAWMhsAFcHri90bqBjWv1tEJIm/3V+ouYWM8mX6iwfLKhO+lrveeBB6V3sfDaOVxLk2DQ8SdNgo+t0zVzVEfbIQZPPV/leHSz8lJuXw7dUx72GKXdguzaRzG43spov1Y4s7dtcD3tOiGPPpzdwlx+HFgStqPNgLiGWPcvmx3uE9Tdonxz3sH0dbGP+oSPyzdkjx1O6bjxFjpnB6XfHK2NrBg1MQMiMHxxfgaSMeV2RVEoAGdrm0glyCM/lYeLUg2qrtMskbH8IP1zezsgNkE+14aoZcY6WGmmbbFsg4FoEbSbvM1gwlqcA4tDPWClXWVZyW5AZvQMsc3XLFqFhfT8YIhMil48cwbvg41FxCCXDMsi4K56kG0Bp2Owss4HweCNGkkwcjCjlueZx+1gccN4mlXAolA1YvVJ2lPpVfoL5wJGoZWQHkTbQcSLjc2DziEsb08iHHqUr7ZF8Z4DD8L9wxRhw4y3qHIgg2dVU7NE+f4TfPuASh/uCnPiw/obD9AXmqU1Qv7E3qF+SrmNh5giwBVHqtvFytYMByLYI1gzTc3o+FMhGLXK+DbuOrVFC9TYZvgcy+A53kqxGGAUDayAHEZ8zYrJu597C2Ib2/WZFUDwseTa7C9gznmDeFo5pPG/XkOLqhj7rZPIWFsMOrd70afK9OLjiw/L9yBYdT9bp1i/dYsNAkcfjb6m9C1lQnKV/reDUL91CwajiVavKZh9Ls/m1cecpPvi0+oX7kWDxeNVijGVP5XYONzdY0P1Fj2b9sCUca84vo13DjcfWNvqLFMX5iwNU41Rn5klH5D/m96ccoQP9z8xfO8X9YdOXjtF/H9Rcv5vTMciVR+eL5bf1h1X+aRNylQ/mLj3xJyIPsc3yy3vB2IqDucFSLA9F+nlm8qvejORiwrE6JzuJrYvG7+yhG4vM1LH4WFyVUPPUL3LX7YR7RNw9GzhsG8b0lRANQOQPKweTzGRs5ybpV287rplMgGb2aFU2FdbMYqOVm/h/qbDvto/wDuqT+0f2NuOPzhadIx+Nt/YWj+2j/7qj/xD/8AybD9LJczyuC3bYANQvaqHXxvTGbv4xEVmWQDYjF4ImsGBbSM37SZkk1HkOVrJ5el6opiqACwJXnwuLSFsm6O6x636DYac3Etfl0sbD75jgW4hi7aeJuilpz8zC2jCwzEXA3eRdeLD8oX7bH+W1Y/2muBoapecT/Sww39en4aYf7b/wD/ACbiYZB+BvobCm/rnoYfhP0NxwfKw8v7N/Yv6w9yfO/snzv4Ak4AzZBTcB4jUJ3BTyhANXynJHmBzNggy3mb9BfoTfTeHfbdJNCZ5o51QDZWB1SHltjGBm6peFw00aTQxRumThsHV6Tgg58rDn8cdRK2lFLHy025XhNaFDyKAPIAFvpZHDxHSFAiiXVJ63xvj/i7qtuHwqHjaZ5HOO2JNmPnYDclGkKEtqBGPmAA39iblSduKUsrBlAGWA5ZtnWRU/w/ejZWOyumdweoI/iXzscWWNY5AmRrKjHtvYGisDyu9X3sQoashtLGyQNnewcgahcWie8qSkdbtao252EhC43vUx9Bzak1Z87qerJUiwrMugkDa4/EteEtm8FRKdJRMlyDsOeBzsFlfVyVL4bGEJx53s+3P+80X+J/cbQEkne3fADji1Ef/wBVsP06t2XWt2CwXV8HegbzG4sSRCBZ+yhgQeu1hBXRLInkTYYpkJxco+V7tIN+LDvYRF2A4vSsNz7NhkLXppIDK+TyuRgFvKZNEdhbgKMC67uuBFhURdJF6DdJsLTw+lP+2v0uhuF0h/21txcbBEeDUZ/21uhuBUR/2xZHfmLAXb7doT+C85+2KI9P6Cy+/LAJf7VoT0A/K8sn2jRYPL6X0A2prquOAaCRk49OdyD0x42HMfgKalkUQKCXJBIG+3LHvZJBV8QpYwq0c4YBUjlKkrjO5IOBy5Ww4nT92h71LTxPKZlDKmrupjyP7i5pU8YFCziNMNlZIpGYvGi/iBc4ziwUVnGOIUclRQ1Mi51o6yhcFVPNcEYIsc4TNMxl4fKA6yEyQnY4kG436BhsbffcGuplj9av3IEWJ9ALOG6HH4l5HrfstDNwqp4VkRao5VEjKMdxHGPUD187AT4kqyKW7CwvEdLFcYfx22samXIRlUkrux8L6RxykjipqmZ4lpMSYUKcrLvsQPM3zmGeIR1EbMfWh0nHI55GwxKhJKqrsD6hscnx9rWaWLOApBAzywR430/gnw8VKtQ+e7nQrhS2RyCACxL7g1UPEZGXfvLqx5Z6EWCOJW0rIOTEjPiLJaafKgG0CYEa421746ZvdC+BYEg5XA5tclQRzvR31xYena87vfrSA8rznew8klCDJscWoc1SyLzB2/4smThlRxRhTwYLt57bAEn9rzcPpqaN9chOuNgBH1Zgetg+T7ej4n/5CP8ADK2xUrkK/Xr8p53mpuCVPDOL0eWinTvJ+pC+pd/Mcwfysw4RVVD8Slp0jTGkFkc+jlnB8jbQU0ZrJHnjSkdGBUwtlNGPLqeubA7W7xYUvGYY6gRpM7xn8csRBBHkV2Obf/zOnEQk1BgTgAc/pYOLD64aaprMBuoPnvYbxGRWqiFIOMcjmwil7kW16He28Q2sJhbnpuwC56bDLjBtlH8lr5L3QnK2F2LiRdlxsKiLhi7jcLDZm/rhcc2FtxJuu/rCWb8vy/M2HrHSCTyG5/K+Q1tc8tU1SmGZZARnGFVTttfS+IS6Ye2o1PKe2q+era+N1lMtNJUR7sIzjPkc9bAobjdRI61ceIaSmkjDRAgGdydTdNyd8+Quyr+6a2ejfMMfakMgGN2HUA58LHqP4d4khZTUMSWRBlf1CMdDv45uEEqQOxmB7Z1n0j09wD0L9bAq+1OJUbGVK1kBj0vH3NtPmR5Wp+4+IxfzOlSknNRB3Ec5OcNr3UNzxj6Xj4dVR/FDMMRLSJoZhkKp2II5He4/ccaLLT1Ea6JS5WSNQO2Cv41x0P72D7j9C8lHDMmrWkjxyHdlcEagy+OPSTfL4Ilkk0DOl2Gc41Adb7jTV8Ap6WlNdThxEWYuNTByOQA2zvi+b8Q4FHHK5gqkkK6mdvlQMGGU2zvvYUxUksc4o4JJGCMZWZWwoUbjPkcc7o+4KVpXp2PkSSN2YHHXreP/AMwVSkFWwwJKelTjzJxcOJq0tSYqd2ZdOtVBJMed2T2BsE/bBg1hSqqxAB57dbujKsu3PG94YqmZU7b+pMMMEef+dypwH1qX0Pto8d8Y97Bqt24u1qaWnGiQYYc78xYV4NzCk3oUC/i4Ww6D9uUaRD4p/Tj0r0yWH918/r6ccJ4tKWKyhH7gI5HO4/re2qq5lhoo4XIJUswzsNR2z+Vh/Ep5JdDszNnIJPmDYd74BR0Fbw6ORAzzs7TSOpw5JO6avLpdVfNSUbOiQKpOVckF5YtumpsHPnYZ9ncXqYaOaKGLumMNqw2HRT+JR1wTbqerpqiaD4jX+tjVJkMGHIk43BHUWDSbj9LLSLRw0eWIwHcBRj+L0758Lr4fxKPh9JIksKSIW9RAHc3888x7Xuq5+CUUcdPTyksXUs3a1kL4lxsMeV7KmPhFTTl6QQZVh6pCY+fUg4zYK4amtrppVplkjilRWWJm5LyJQnBwfCw+WVuH8RlhcnYjIPS2VVUTd5Ita/proDR8gM9CLEa9JVm7hJfVzbn9bDplNIJQGG4t9Fyvk/B+ISLL21DOPLyvp1PUo23I+RsGou26QRciwA52Gd+d54q5I6taZv8AcHo9/G81RVqt834jxGT+Z0zx84239s+Fh2/Fxv6NxIiMPxKD/S/TYQuNzuJsJarjm/L8sJX5m45uJsLM39m6s3EnANgJcU4gUqCF/CNOrqufxL4iwylgauqWhLOUaQGXG5ZQdz7m9heWrqp4I8awSwLb5Grf6C8kFVLwivJRUnYk6gDgBfP3sM/Z7XFdMMb0w7mED51Kp9Orf631j+Q8MhpJqUoZtIE2nWQ8hC/Mp8/a+XvWy13Ffi5FxHqCZA9KryAzfW6WudqqOj+FDKiAiboB0+tgLfbvD+C1atJgmRWP6ZYh1XoCORHiLyfcfA6IQieGsMPddtKvlgBz2x6udrqqkSHjFVJA7xQhyNcZ3ViMkDzAPS6OIVstLSGmFV8ak2rdk0yR+ByD18jYCcdLLC0RzqMmrRIpyrYOCM9D4G2UM6rG9HOjq6yM+rlzGTqz7ZsZSodP01JA1aufyPyyvlnrZsOEVFdSQVHxRk7pZ5hjfSm27czgdOVgNygzSRimJmJ5KgJP0uumn0zt6VWZdW7ZGdsFbOeFGHhckkcRhZijYlYb5G+M+A54sBq5Y6iYyaF1s7MwXIXJPPfzsK6yaKWl2VO7kA9CBnORjnY/JTyoI5GBCyfK3Q48bJ4uETzxS1PbfSroulBv6/xf2eluk4DLUUs6dwoitGY0cePqZT58wRYDcfE5WGJj3ABjJ5+G/he/GOYxaWekSjrmpp39CyaWZeqnrblVkVxAza92SJv4gp2/pysJFroKs+OeCQM3CRjHL2xG0zZxpTffy2zZrWV0fB4I4K6hg1vGH7ayFnTPItjkeuM2AlJLF8UU5+hVU+1vpPtqaspIuzjBWSR2f0omn/V/qFilNHPxWoWOmiCk6yMfMQN8DPOyWBq00pp43cqDllJO+Dy/ysEXDRJwitIL41oVJGRgG2ksmJ0QHIXGMeJvIv8A51fSLKojDypGT5721+4aN+HcQNLANS61fuHmB0XNh0ZeEUXE1E8dSv8AtnBHqQgYZGBP0tXx6gj4c8CxOZC53BG1q2r4tY7YODEncKjnIOo/vuyCKreSOsrO9NCwfRk7KF55z/Sw0cPou5U1EFQEjk7YkQscADzHuLHJjG3dWRtIGrBAyDizOl+Eq+GTT1BGvUVjYN+oqj5V9vCwAyxEtGxwSDiwp4ACtY2ME6W0562Y0czz1LrUK0eORAxfOYmq6acSwqxKnmAT+1nK/cdM0XrjImxhhjrYNJOLCjm7LNq8j53fJxUMuRkWJU0cPENU7N+op2GbsE7plCw26EA/vYMlNRXyaIgWJt1SUlDDT1CSRBqkfO3MqPCw/hHGGp6whmCB8rqHTNl9TLRUcM8/fDSSjlnJObAu4bNBLSx9ptQVQp97YGxD7WYNQsw6ubL7Cu/Lkbgo1kgY2sI5uGbjm/M2Es3HN+XA2Es2u4jU/DUksnUDb3N7rFPuOXRTxJn5nyfZbBRw6EAd+QEPNrERAzy+YnwuviHBo5O7Ug/DqYVkwzZJbONIP+o7gXhpeKyvDHSFVjQM+qXqEbnjyttUca4ckyCItUKkSRgsPQMHng8z42A7DwHisiak9OVWURl9JZCca9J2265svhHFqONTHOauVmAk3GhF5aV6k+ZGwumg4utalS89QsMmpwmo4AiP4V8PC3VH8NkU8UyiWQCXrl0G4CHxxy62AvPWVHFaqPhmmKg0Mysxz6n/ANRPUm8FbSVHBw8VR+vGSQsg5hvAnceIN76uWm/m8rSUsolZt+63bG/4sY28xaiteWeSd3k+fYLuVbBwMeTeNgJzoaWZJNGtHIIz72V0nxtbUoIZuxGVl7h/Asb7tgeN4HqI0WKkqIyHibGTuNydjezicbx0tLJTxTIGyGwfQw8/PNhGWJIITTby7l4pRthj6TnfPKxqaYiUxOF9BA2ABPvjnZHRU1OagIO5+vF1+ZXBzkfn/S1scMSv3XBctMMY/Dhvxf2ugsCKi44tPQy02ZNS/wDTAXOfLfpvaiu4lUSh0zJEEWJW3/ED6ivvZ09NTfHz00cZQs0k3yAaw3yhc/n4C11fQSR0UkjouckpkD5l/fw87DltSonm1qCAdgMknPmc+fO9My1FOISzBy2y9SOVsvhXCwII31sRy5k3UKlY6iNJYtLxTeovzUDpjpvYF7qVjp6h6PtJoEkoj/TGRtpzzBOMt13sL4nTzVEjVLMXV8czuueSjO+AOVlks6SIsVTUZUzM4AOxXyOL1cOigmqmikgeSnchQyjPbI3Bz0sM1HS0icOp6mE9iogjkPpPqkkEg0/Qc7T1857xZCys/rfmo1NzAHlZ39xUUVF25aOOTuyOoVUH6ca422x8xNrq7h9fJSQyVsRMiyD1KBrEWN9WPHFgm/8AXiOjwdE4c6mf5lcY+gJ5WQfcHdljiaVUSUxoxZWyGAJGrPj1vnlRmSbuTDSA4blsbdccMssEcjxvBqA7WD6WDbn/AJxYSoeIjVlgMx7gjHKyrifGpOKQxx0z9uJAvc2xlvL2sK4dNQU0VQKjfMKrnGcEuNx44t5S8Qo21U1KgnhOCdQKNn8uv52DSgpqIrIQy6lRyy6savSbH+H0kHEg5fKvGcZz8w6XhrJY0YqkJiYE5yST4X9RcSWnXRjDMR6h/fYa34nxHg+I+1EqnOkkBs2J1FXLWTGR9Opj+EBR9BZfx6SJ40Qxs0ux1g5XBtDw6giqZQkhKs3y+WbC+g4fPMWKuYzjn0Nv6XgczbySEt4b/wBbYUTSR05ikQq6EjOOeOt4F4zJBLo7uBnGcZsByrpBBUSRgklTvbamp44KCSec5dto1PP3vX34eK1A7cWKnOMr8smPPPW954NLWQu82qAxEjQR5czYFH2o4ahwOjb2Z5sH+117UcsYOdJ52bWHxvOpxKfFf2u61tS8sTK8SazuCLC3N/E35dZNhPN+ZuF+WFmbEOMlXlfUAwjg+hc7H+lll8z43O5q5QDhW0q3/wBOVgNSqymRNLFgudvrn2thLTQLFTsjhkkj1ZxhlYfMp9jy8Lr4fUYrfX8rpIjZ8mW41advuiNGaNW0o2DpHnv5mw00NHHNWJHErVeFLaACoz0DHy87dNwmtWP4qVGRo5ABpz6UxsVI/COV5Ptquk4bK02kGNz23/izgkY8M87Jf/8AWxig7bKyVKOF5Aqyatyfy6WA5NR8S4tWBQGm2AEmrUoXxa1lZRzUdWKapk0qjAawCV88i+p8P4hDK7VVOTHSRgK40hF7jfjKjysI+53k/miJJJ3ovTJ6QM6W3PLrj+lgGcUqFBqJIAXSRgNT7sCMYPhki244i8NFBJO/cjYgIo3xhTn+tmHGuE8PlopBSwkO1MalNOysF6b9b4wHeRIotR0Ic4PQnnYFMVVLNWwNDGdSg7DfPtZVwGfMklLNTEhe3MBp5FCT6/LJNqvt6sihq1TQC7uio38Oedt6ys+H4gZY5OyatJFl075YD0keQJ6CwNeLLEZ6GoMS9x3Ud0t6EwPSjLnrYDWTcQrqqak1O0jyadBGAuk7YH4QB/S1VbU8Sr/1ZTqEChSVGkbcmbHNvGyLhnGFk4nFVVMQVhTmF3XJ1tyDkeeNjjnYUT/bckNG08NX3pYt3Ven9nrtYBxClnVFqHSQazhmYHdvc32uDjPCOHyyppk9R1tqU756b254pHDU0kqHsh2hWZVfAVRnb6Cw/OVExWQ91SQACufMHcfmL6jOtRAiVHDhIsFSn6iJkhSByI6WAV9FLCe4r95DljpGNG/l0voX2bxptS8OlXGrLKzbDAHy72EKWulmq6QVDSLHTn8ed/E+3SyGo4nBQiqm+JFT3MpFHqDYLbD8hZFWinqh29KHUh0yZX1aThkHXI53yeoo4oKStB3eOqQx/wBk+XhYaquJq2CSKaSOOQYOgKMBf4vDa9v3AsVNwOCPUHkUow/sONiPDaxiTiaVLuJI+3NL24tQ29PLNrq3u96WAytMlPiNSeQXNhKtWKqpqRYkKvKyhiRjOnb976NQ8FjoI1idFVCoaSbPqJxyUXyiSpf9OLXqEBbt45DfO1lEPFq6pMPelyIhsvIEDz87B/8AcFHAywqp/UZdRbG5XzNg8FAJpSGfCj8Q87e1vEpqtEqyBnTJFgdPI2tokRqRTrCsWJbfewrlhlpgzRzdwDYhhzHhvdtHTT1VPLUQ7PAQ+B5C9FSmaZyrAkb5/uu37ckqY46zTGZEZCDj8J6beVgmi4rKZmeRiQQQRnzuFLwyeucmMMw56j/ebxMgw7tGR6j4YPlZLQcbnWL4ZTHCuD6tO/1sCfg3D+G0xC1EnbqVOpWD+PlbjifE+1II30yCQEAp+98/pm+CqlqpNFQjZBJ9RB88XtFW09d3MxsgHpAGLAr4XL8DJ+p6Ul2z42cZvjdXVyVKyxltOASuPMWV/a3GDXU7QyH9SHbxK+dgc3WbmbhYYdV+ZuN/WEs35m43Q79BYWF7AuLvApWN1BZ5tbN1C77WY5vmfFHZqzURkath4Cwc0nCqKSAyyudRTUCv4VU5JHiRtebg1LXVZkIDtSYdG1fK2cgY8fG8UVbU0yICFQGNhHt8wLHf3BsuoRM1DRiKftBX1yAHCncncWAonD6t2SGOGUFM9z0kjIOx28LIuHwcHRitZDJJPnGgow38Fzm3cdea6ubssiU8ZCSy9TgdM7Xj45Q1UTrxGiqe5gCPbBcZOBgjn+9g/X4OjpTNEkcIP/Upn9JI8R7b8rD+LxkVvfgR4VlXC/KQQAOXhejh/B5alZl4gkrTS7xvqzp89W9sKsQ8NiWhqtcsOjVHKV0SI520qSTkeYsF0PHGp+DNHPSuykSQQzjHtg3yOCAytIqg5UMfzvtU3CS/BY9EmqOHVMQfxZ8/a+XBe23ECnIBQPYjNgV8A+2pJUFRJKseV2/iDdPy8bsahoeHd+SqlNTUR5EMK5I8C359LvoPuCNqKnBV2mDKhVeRUdc2q4tWkVkdXCiR4XLJ83X8Z6seth0ngNOr8J9USF5AWfuD5nPmPLysV4FSPW8Xk+IVF+Hy/bUbMQcAAeQsPHHuIyRyU6yHTK+vb518FPQeFtIO/TS/Ex1BVootbE82bPyeObAj42vcpayWaBYpSyiPYaiobHvY5xGaWekjk1EMixREA/7adTjzN4a7itRxioV6mQRoAAQo2AHhzJtvwuFKinq5iT2IzpOr5tLDSD5czmwppKJayaatiz21cpp6Ha0/FZIoKqOelkOtfmPLSRtizaClipqaLh4JdHyxfkSWOcnxGLEeL8NnoWcdtpIpF7mSPlO4sJ0dd6x3XbAC6DnkxcZI+ps0m4PL8BJKpBlhY61PJhnIPn8pyL5vwsQS9kTNp0kSeeQD8p+l9Sh4g1Xqnp5CPR25U2IIXqB4LtYcSr1mWo1Md8+k+ftbeOqElPNC2kNKBl+u2+9t+MUMIjk0l2dGyp6aG3z4WOTUTUjwqWBZ4w7D+HV0+lhnRaUyv23OBgDPXbc/W2aRu0/Zpz3SR+GxGND3XAzgHfHlfSaOqh4ZEPhxqdgMnmRYexiGhV6esPbO/pO5BItPR9vXIGmjVTyDDn4+F1yw1XF6iSQ4B1YJJtuOFrJD2JYzrRTpdOv1sGMNLHHCH1B9TFdtxyujhFVPw+onlER7TZB2wLG6Suk4axidCwDZ0nzFmFHxhqxgDSFohz04/rYYOJVtDVLL2/Q0mMqRgBgeY9+tjlVQT8PdO+uA6hlIOQynqDZgnC6SvqZWaB0zkjDYx+XK6+LVCzJTUkoAWJsCT8WnyNgig7EmPUQOt2duAyYgZi3vb7iv29DTU0csB2bGSPHlY5SwNS1Qzz05/pYaaOCarnKhflzm8cbVHBuIF4z7joRf1PxWejqnMZA1nScjPW2HE45e7HqXeVdQ8Tmw6jwniP8AMacORhhztzmwr7WytPIp2w1mlgvzf2bjdbGw+drzZzfxJNxO1hVK+kXz6vGqpX1BN85PSzGV9TGwutpGlEs2clXCqvv1sFksiuoQ5JR2I9m/zvfR4appkmd0ikLZwSM4HK3lLwp6VFzGsss6n5mwI2/D+fnY5M8qVHbnVRJCSARtv5eR97BzwqtpqcVVNLnEzYB5bcufnZNxTi0XBY6amowjkep0b1dNifHO984ZowCViyTnLEnb2F1U8wFZA9Tl0V01jrpB5WHUqP7jgpeHwPUAtUmU64+TFXJOseGLQfcXE4q7OI5YpI2GnURpZeefA2or0n4jXT1GFSPOVOQECD5QPPa4xf8AmlQ4DMAfD0pYP+G8Urq6hbhsSoPSQ0jHHpPTlz8rD6uKVameIjS2AHHmAuM2Y8Jq6MdyER6J5Cyc/TkDY2g4wJTxOEaxvHpJHhtYQ4RWmnDwRJFIxUgKw391PmLV1oKRgatWo+rnlcdDe1+GLRqaqCUyCPn5+9knA6D+bRu0m4XnnrnpYCXwU5jjrUiKwAhBjZmI6jzybthrO2zsysTpZVVv4mGATny6Wacb4fU96ighYmLYGEHTpx1F5a2mpFpu2W09iQuXONeAM4J677WCKi4aGgapqMqiT06YO2RI2/8AS+pcS4fSpwydYdMKyKMleRA5cr5p8StbRmKSfQjuJWZv9IwoH7487z/zmsqVSj7mYl2XI3IHLJsLYuPSUy9p4leRPSshJ2HTazTiVHHVDufEv3JIhiLPpX09B5Xz2ajimcsHCFME5/EfIeNv/wCaUaMZGYtKIe3gctWMZz5iw5qC0M7gN6kJGOhsl4LxKoTuaGjjJOPUMjfwsUqAFq9UeplznU34j1/LN74gQsj8snaw6lMymWF5o1KyhFcLnT5ZF4/uakpaSHKhdcmkRnrpHj5WKvxypWCKNCF083OCfYZvS0TcQhhlaRnbdACScAeVgAAtHKcZBObMOHVCx07BwC2tefPHWx941jrmRyBoJ59SOQ/O7e4zMTjmelgTQF2Sq7Zwe5qB/uswpayA0cckxCtp0t5gjraGkkiak9KBSdm8SLCpJ3Ejrk4ydrDTWvrqHOde5w3mLa8H4oeH9xe2X7gxzxi0RkQIfMi4wmSX0qQD42HQp+I/D8NjqYxiR2KmwGTiE1Q+ZDnNtk7wo5Fc6lRs46b88WhcAvlRgWBg3FGmo4oS5OjAPsOV4KqoaWUSRnkoXx2F5FOIQuPzvfw6nE0y55A2GaigaWVndCe36znayasnmrYope2oWH5T1/O48TqoaEugG7wlRjzPnaWid3hGWYr5dLDqHBBG0Bkj/GckeR6iyPNpuEIiUUekYzztvYf/2Q==";
  public const string DangerText = "\u26A0";
  static Image danger, dangerIcon;
  public static Image DangerImage() {
    if (danger == null) { try { danger = Image.FromStream(new MemoryStream(Convert.FromBase64String(DangerB64))); } catch { } }
    return danger;
  }
  public static Image DangerIcon() {
    if (dangerIcon == null) { try { dangerIcon = Image.FromStream(new MemoryStream(Convert.FromBase64String(DangerIconB64))); } catch { } }
    return dangerIcon;
  }
  // messages shown as a color emoji only (no text)
  public static Image EmojiFor(string t) { return t == "police" ? PoliceIcon() : t == "danger" ? DangerIcon() : null; }
  public const string DangerIconB64 = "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";
  public const string DangerB64 = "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";
  static Image india;
  // the India photo, shown above the "india" message
  public static Image IndiaImage() {
    if (india == null) { try { india = Image.FromStream(new MemoryStream(Convert.FromBase64String(IndiaB64))); } catch { } }
    return india;
  }
  public const string IndiaB64 = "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";
  // put a shared GIPHY key here to skip asking on each PC
  public static string GiphyKey = "";
  static Image heart;
  // the red heart, shown above the "heart" message
  public static Image HeartImage() {
    if (heart == null) { try { heart = Image.FromStream(new MemoryStream(Convert.FromBase64String(HeartB64))); } catch { } }
    return heart;
  }
  public const string HeartB64 = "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";
  // sound effects page: each effect has its own button; the sound file is sounds/fx<n>.wav
  public static string[] FxNames = new string[] { "B9afiya lhal", "W lkhdma lkhdma", "Jatou zmirld", "Faaah", "L3n amoun likom", "Knock knock" };
  public static string[] FxKeys = new string[] { "fx1", "fx2", "fx3", "fx4", "fx5", "fx6" };
  // links in a message (http://, https://, www.) - shown blue and underlined, click opens them
  public static List<string> Links(string t) {
    List<string> r = new List<string>();
    if (string.IsNullOrEmpty(t)) return r;
    foreach (System.Text.RegularExpressions.Match mt in System.Text.RegularExpressions.Regex.Matches(t, @"(https?://|www\.)[^\s<>""]+", System.Text.RegularExpressions.RegexOptions.IgnoreCase)) {
      string u = mt.Value.TrimEnd('.', ',', ';', ':', '!', '?', ')', ']', '}', '\'');
      if (u.Length < 5) continue;
      if (u.StartsWith("www.", StringComparison.OrdinalIgnoreCase)) u = "http://" + u;
      if (!r.Contains(u)) r.Add(u);
    }
    return r;
  }
  public static void OpenLink(string u) { try { System.Diagnostics.Process.Start(u); } catch { } }
  public static int FxIndex(string name) { for (int i = 0; i < FxNames.Length; i++) if (FxNames[i] == name) return i; return -1; }
  static Image cringe;
  // the cringe picture, shown above the "cringe" message
  public static Image CringeImage() {
    if (cringe == null) { try { cringe = Image.FromStream(new MemoryStream(Convert.FromBase64String(CringeB64))); } catch { } }
    return cringe;
  }
  public const string CringeB64 = "/9j/4AAQSkZJRgABAQAAAQABAAD/2wBDAAMCAgMCAgMDAwMEAwMEBQgFBQQEBQoHBwYIDAoMDAsKCwsNDhIQDQ4RDgsLEBYQERMUFRUVDA8XGBYUGBIUFRT/2wBDAQMEBAUEBQkFBQkUDQsNFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBQUFBT/wAARCADhAOEDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9oADAMBAAIRAxEAPwD9U6KKKACiiigAooooAKKKKACiiigAooooAKKKKACikzRmgBaKKKACiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKKKKACiisjxF4j0vwpo15rGtala6TpdnGZbm8vJVjiiT1dm6CgDXrF8S+J9I8JaLPqmvapZ6HpcI/e3mo3CQRR/wC8zHbXwl8eP+CnUNt52kfCjTftzf6s+I9WiYRE/wDTCD5Wb/el2f7rV5D4Z/ZV+Ov7UOpw+KviJql1oOlg+adX8Wyt5sSHlvIs/l8tf9n9ytXymfMfVnxH/wCClPws8IiaDw+dR8aXw6f2fH5Ft/39l27l/wBqNXr5y8Rf8FO/ih4u1L+zPCfhjQ9BuJv9XaCKfVbr/gJ/dK3/AH7q7B4Q/ZE+AeDr+vah8XvEUX/Lpp5M9t5i/eRUiZbf/gEsrU7U/wDgpNZeC9MuNL+F3wn0XwnpUX+qmuyscY/3ra3VV/8AItXy9iOYwYPGP7Z3xIyIIPG0EMpyR/ZkGlY/3WaOP5f+BUz/AIUH+2TrREs1743t/aXxyqf+Opd06H9qD9q74qqJvD1jq1vbydD4d8M5tv8Av7LHL/6FXnfj3xV+0TpuowQeKvFnjDSZrq1S9ihGutB5lu27a22CTb/A1dVHD1sTP2dGPNLyOWriKVGHPWnynorfs9ftk6efMg1TxjcH0i8cr/7Pd0XF9+2p8ObbzCfGpMY6G2ttZz/3ys9eXeA/AnxX+NHiuDQdO8W6jNqksTyZ1HXLnyvlXc3zfNXc+Fv2Nf2g/Eei6XqVnqot4NRj8yPztdnSW2Rt215V+8qttH3d7fP8235tu1bB4jDT9niY8r8yKGKw+JXtKM+Y6HS/+Cj/AMZPAOpQWXjPw/pN93MOraZPpl8f/Htq/wDfuvfPh5/wU/8Ah34kEcPizR9V8Gz/AMc2Pt1sP+BRL5n/AJDr4Y8Wj4veDdZ1Tw3q/ifxCZdPke2ubSXXZ54vl/2Wbayt977vzLXnFz4f1P7T/wAgyXz5pf8AljF/6Aq1cssxMYe1dOXJ6ERzDDyn7ONSPN6n7reCfiF4a+JGjf2n4V1/T9esc487TrlZhGcfdbb91v8AZaunyK/ALwr4q1nwTrcGs+H9Zu9C1WH919s065aCX/aRmX+H/ZavtT4F/wDBTbWdHNtpvxR0063ZA+X/AG9pkax3Mf8AtSwfdk/3o9v+61eY6TR6HtLn6VUVyngH4geG/ij4ag17wtrVpr2mTfL9os5Oj/xI6/eRl/ut8y11dYm4UUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUV86ftZ/tZaN+zj4a+x2gi1TxxqUROm6Zn93Ep/5eZz/DGG4C/ekb5V/iZQDo/2hP2mvCP7OHhsXesyNfa1dA/YNCtT/pNyc/eP/POP+9I3/jzYU/nc118ZP+CgHjWWWaaKw8K6dL5knnb4dI0SP/b/AOe023/fb5/+Wcf3bXwd+AWv/tG6nrfxd+L3iC60nwHal7nUtdvJfLl1KOP7yQf3IV5Xcvyr92Jd33OY+N/7Rd98WbWDwN4B07/hDfhbp37qx0GzH2f7TH/z2vP7397b93c/zbm+auqjRnVn7On8RyVq0KUOep8J30PxW+DX7J2YPhrpkXxX+IkP+t8aav8A8eNvJ/07Kv3v+2X3lf8A17V418Q/il8Uf2hbkzeK9fu76xzmOz/1FjH/AHdsC/K23+8yu3+1X0j+xb8APhd47/trTNf0e613xJFZeZJqN5Iv2a33tt/0WL+9/wBNG+b+7t3V678T/gL8DfgLp0Gsa+NUv5vMH2bSftu+W82j7mz5fk/vEsF/762n6TCYDD0MV9XzGEnP+WJ8/isfVrYX6xgZx5f5pHz58O/2Tvhpc/CDRPGHjPxXrdudcleyF3DbKljp90rNtWdfmkeNirfvNyr/AHtuRt9q8F+HvhF+z38KNZ8d+EtNPiPXbWX+zNN8R6hbf8fF8ybD9mVvuxr825h95VkXc1T6j4t8CftaB/CWlaVrWia3p+k3Eug2k1ykGmx3Eafu18uNyu75+6/cRvSpj4++Ff7Nlxrfw31Ox8R+JYfs0UerWg8m5sZJmiVmdVlkXY3sv/sny+jHARg/Zeyn7Tm5vZ2XwX/m3PKljpz/AHvtY+z5eX2n9702Pml/jN43bxrZ+MZ/Et3f+IbWTzI5ppf3Uf8AeRYvurG38Sr8tfRP7Ufwu1j4reCPDPxe02ITLLoNu+o6bD84ijZWmEqf3lUytu/2fm/vVoeBv2S/hJ8XtFOv+FPFPiA2Ur5+xiWHzLKT/niytFvVl/2mP97c33q9D+IH7QPh39mDRtM8A/YtU1bUtO0G3+wylE8u4ChoI/NbduBzF83y172NzSnWx2GeT0bVYaOPLbTt/Wx5ODy+ccLW/tOr+7l9rmvr3PKv2Mvg7qmied8UNXj+y6XDZSf2Za4/eXPy/NL/ALMZUYX+9977uN3z5rPxp8X618Q7jxudYu7HXJektpIyCKP+GFU/55r/AHW+9/Fu3V9q/Bj9prQPjZb2Xg06VfaTr91pssd0bWNDZRbV2tsbdux/dG35fumuG8W/sZfC74ZeHpte8SeMNct9KtBk7pIQZP8AYX93uLN/s1eFzaFHMMRPOKL9rP3Yx5b+7rp/W4q+WzqYGlDK6v7uOspXtqU767+Hfx++Cll428aW8+leIrK4j0jV/EWkQ/vLaf5fLlmjXiSJt0X8L7PO2rt+Zlf8L/D3wv8AhF4L8W+N9OaXxvf+GYkJ8QzR+XZSXbfditV+bH3ot0nzbfNXa33grNP+Ivwf+NB8P/DDTdL8U+G9EmPlWttEIbayM21nVpdkjSO25f4v4uf9qm6TrHg/9kCDS9E8QQ6/q3ifVtM+06vZ6dJHPZyFmZdrRyuq/wADLuUfdT/arzJxq+ylg4e0jKUrxpW05fXf9NtDqhKlzRxU/Zy5Y8sqn97+v1PkTx9q958Udan1jxZN/a2qy/6yab5P91F2/dX/AGVrL+L/AOzje/Dj4X+EPH1leG+8OeIT5Uv7r97ZXnzfI395W8pmVv8AgLfws32t8M/gh8Dv2gBfanoM2taNP5okuNCW4jj+zf7q7W/dt/sNt/h+X7tY/wC3dDovwo/Zq0b4X6bZ3VxFLL9psLuaRX8kQ3MTybv+A3DKv/1qnP8AF4PGKGGw+H5Ksfi0toonRkdDE4NzxGIq89KXw+9fW58ieAP+Fsfs8+G9D+L/AITmlg8O6t+7lvId09jJJHO0TW1/F/D+8R1Vv9tfKbc1fo3+y9+2V4Z/aKsxpciroPjaGIPc6NNJxcAfeltm/wCWif7P3l/i+XazcP8A8E272z8Xfsy6noF5DFfWNnrN5YS2l1EHjkjljinZWVvvK32hq8O/az/Yj1P4KzzfEX4T/bP7EtJPtVzp1pI32nRdvzedbv8AeaJf++o/9pf9X+dfGfoB+nNFfIP7Fv7aUXxrtoPB3jCaGw8fwxZjl+WOPV41X5nRf4ZVX5nj/wCBL8u5Y/r6sTUKKKKACiiigAooooAKKKKACiisvW9ZsfDmi3+q6ldxWWm2UMlzc3U5xHFGqlmdv9kKKAPL/wBpj9oXR/2cvhxceIL5Bd6rPm30nTc83Nx2/wB2NR8zN2UY5ZlVvgH9mf8AZ98QftlfE/VPH/j68mufDsV15mpXedh1O4/hs4v7kSrtVtv3V2qvzfMuVq9/4m/4KEftOwWdq01l4cUPHbtj/kE6WrfNMyfd82T5f+2jKv3V+X9UvA3gzRvhx4T0nw3oVpFYaNp0S21rFGMcev8AtM33mb+JizHrWvwGPxnyf/wUu1ifwT+zx4d8NaNFDY6VqWsQ2MsMMeyKO3hikljhVV+6u6KP/vmvjjw78JNX0P4dWHiuHR7qfRbyKG6k1fy/9G/efdTd/dVv3f8Avbq+3/8Agp1og1P9nGzvv+gTrttdf99JNB/7Wrzb4EftKaR8Mv2LvCmmXlnD4i8QyyX9tFpMgGzyPtcrb5/7se11X/a/76ZfosgxVbC4uE8NS55nz2fUKWIwsoYiryRLv7G3wQ1mL4iHxLr2m6zokFpZJcabL80EVzv7Ow6rt+by/wCL+Kun/a8/Zm1fxDr0/jrw39r1u4liSO90glp5E2/de3XuPWP/AL5r0vx/8WdN+Iv7LvifxX4avJrY/Y23+RLtubKZWXcjFfusv/oOG6NXwpo/xp8e+HtRhvLTxjrZmtZPMPnX0k8X/Aombay/7LV9tl0M2zbG1MzpyUJw93ll/wCknx+Onl2XYOGWzjzRn73NE9Q/Zf8Ah5r3hn4w23ibxLo+qeFNE8PWV3qVzeajZTQReWsbIybnX/pru/3UasD9oj4Z+JdN+Mvi6W30vVtVt7q+e+iu4bWSaKSOb95sVkX+Hdt/4BX0N8XdA+J3xT8AeFoNNt7/AEjX9atgNf0mK5/4lkVvj70jSjdG7fL+7T5uW3btu5qum/EDx/8ABD4Eap4g8SjUtc8S2t0mlSafqvlpZ6WmMRz70XdOjZj+bcdzOF+XazApZxiJYn+0VySqS/d8l/P4vvuRUyvDxw/1OXNyR9/mt5EX7Gv7PfiXwlqX/Cc6zc3uiW91F5cWhgbJblOivcq33Qv3lX73P8PKt5F+2P4E1TSPjDf3xutW1qxu7Nb6S8vI2kjsg0si/Z9yrtVF2fL/AL//AAJvM9X/AGvPHguJ5pviHf8Any/8sbOT/wBBVV2rXtcX/BSzwnbeANK0G48G614svxpsVlqUurSQwQ3snlqsx3b5WYM277y1w4nMMVlOZrMK0o1JS05Y9EehhsDQzPAfUKUZU4x15pdTjP2Uvh5q/if4waHdx3eqaLp8RluY9RtYWxL5ZG6FZG+Xa3zK33/4lr6G/bL+AniX4gpa+I9DvbvVhp0ZEnh44xs/ilgX+J8feX7zY+XnatfOF5/wVA1jTvDg0fQPhzonhqyhtvs1tF/ack/2ePbtXbtij+7XjVj+2P8AGNvI+x+Nr+4+sjT/APoW7dXl4nPa2KzCOYQSi4/DHc9GjktLDYCWA+Lm+1serfBT4ZeJta+K3g6H+xtWsYBqcNzJeT2skflxxv5rNuZflbateh/tb+Atc8WfFeDxL4d03VfEmja3psMkc+nW0k8Ue392yfKvy/dRv+BNXivin/goJ8ada+z+dd6doXkx+XJ/Z1i0HmH/AGvNZv8Ax3ZVH4Mft4+KvhPbw2f2eHxJolpE8VtpEt95EcW5mZn+VWZvv/db5f8Ax3b6U+JalTFQzD3eaEeXl1/P7jgjw7GGG+oe9yylzc2n5fefTX7JP7M3iQeJLPxx4lXUfDltZSZstPy1vcXH97zR95YuPut/rP8Ad+9S/wCCgfwZ1XUNRPiXQ7PWdVW70y5k1Fgkk9tZR2yqyhW/5Zht8jbf9lm/vV8xa3+1/wCN/FOrzahqXiXxDYy3UnmCHSdUlhto/wDYWNWVQv8An5q+t/gf+1x8NT+zncaD4s8Zyz+I4ba+iubPUfN+1XAklm8tInk+WVvLZPut8vfbXHjsdWnW/tFVYynP3eSN/ha/r5nTgsFShS+oSpSjGPvc0rfEjC/4JP8AiD7TonxF0b/njdWd+PrIkkTf+k619+npX5e/8EqdbOnfGHxVosvBu/Dwuv8AvxcRr/7cV+oR6V8DP4z7qHwH5j/tufslXfwf1ofFL4cxS2Wh/akub600793Lotxu+W5g2/di3f8Aftv9hv3f1P8AsZ/tSRftDeCPsesPFbeONHjSPU4B+7+1R/wXcS/3W/iX+Fv9lkLfQOpabaarptzZXkEV7ZXUbRSwSoHjkjYbWVl/iGDivye+M/w98QfsI/tF6V4l8KGWfRJpHutH82VvLubf/l40+dv4tu7bub+Fo2+8vy38YvgP1yorkPhj8Q9G+LHgHQ/Fegzm40rVrYTxE/6yM52sjejIwZW/2lNdfWJsFFFFABRRRQAUUUUAFfBH/BTn49HRfDel/C7TZxBPq8a6lrEyniOzR/3UX1kkRm/3Yv8Aar7o1LUrTRtMvL69mEFnZxNLNNJ0jRV3M34Cvyk+BWk3f7ZX7Zlx4n1mCX+w4bp9duYJf+WdpC6raWzfw/8APBWX+JVkq4kSPtH9hP4Af8KU+EMGpanZNB4q8T7L/UxKP3lvHj9xb/8AAVYs3+28lfTNFIags+fP27NB/wCEk/ZV8eQnk2sVvfj2EFzFK3/jqNX59/s3fAfxX8XPBWqX3hqG0vvsep/ZrmGW58mWPdErK/zfKy/8C3f7NfqD8fNBPiv4F/ETRowGmvPD9/FH/vtbyBf/AB7Ffj78FPHWs+FLi/l0bWdQ0oHybki0uWT7u7532/K1fUcOTxEcdGOFnyy/vfDsfMZ/ChPByliIOUf7p90+CP7G/Za+Huq6H44u9A1vUPEOrRW+o6Tp1758kVi0WxnaPYrfL838POV+bc1U9N0j4B/A/wADn4izXF/4iMVzjQ11eTyTqFwrfL9mh2q0iqxG6RlfbsZv4a+a/jv+1OPit4L8IaaLOK+8X2u/+0/Ef2aOP7RudlhiiRf9Z8pX/Z3fdWup+Cv/AAT78f8AxfubbxB4/u7vwboZjTyobv8AeanJH/CixN/qB7Sfd/55V3Y3MXThO1aXtZyftOV+67f19xxYPLvaShzQj7OMfd5viRwPxf8A2xfHvxeuPsMl3Lb2M0vlRabZ7o4pN33U8pfmdv8AeZ66vw5+zD+0f+0bbWP/AAk0+rWGhxRoIpvGepywR7F/u2vzSbv9pok3f3q/RH4O/sz/AA7+Bttnwr4fhg1JhiXV7z9/ey5+9+9b5lX/AGV2r/s16sBkY618tWx063uRVo/gfSUMHGl77+I+FPAX/BK3wzpoim8ZeMtW124H/LHSoo7GIj+427zWb/gLJXu/hn9iX4H+FMfZ/h1pV8ev/E38zUQf/AhnFe57qdgetcvM2dnLE53RPh94Z8N2/k6N4a0nSYv7tnZRQf8AoK10eKWuN8O/FTwf4s8W6t4Z0fxJpeqeIdILfb9NtLtZJrba+xtyj+63yt/db5TzUGh2NY+qeFdF1sZ1PR9P1D/r7to5P/QlrZr54/af/bD8M/s0eTp09pNr3iu8tvtVro8cnkReVuZVlll2tsTcjL8qu3y/d70Abnif9jb4LeL1m+1/DrQ7Yy9ZtKg+wyf99QFK8F+IP/BLTwdqfmz+DfFWraBOfuWeoxrfWy/7v3ZB/vMz14qP27v2ivihcXE3gzw/+4ik5i8OeHZtR8v/AGHdvM+b/gKVPpv/AAUE+O/wu1K3h8c+GIp4Jf8Al013R59Kupf+uT7VVf8Av29bqMzDmic9+xJa3vwp/bcg8KawSl9F/anh+QxcRySRKz71/wBlvs+5f99a/Wmvxui+Mdl43/bd8OfEPR7KXSrHUvEGlSS2d6FMlvu8mC5+ZfvL/rWVv9v7q1+yNZyLiFeRftO/A+y+P3wl1TwzKsI1aPN3pF1L/wAu92qt5Z/3W+aNv9l2r12ioND80P8Agmv8aL3wV491X4TeIFmsrfUZZpLGC7/5dr+H/Xw+25Vb/gUX+1X6XY4r8tP+ChHw7vPgp8fdD+JfhnNgdblTUo5o/wDVx6nbMu7/AL6Xym2/xfvq/Rv4WfECy+KHw58O+LNOwsGr2MV15Of9U7L80Te6tuU/7tXL+czj/KdjRRRUGgUUUUAFFFFAHy//AMFDviV/wgX7N2q2cMxt77xRcpoURP8Azzfc9x+DQRSr/wADWuS/4JifDUeGvgtqnjGeLN/4ovm8qUdfsltuiiX/AL+faG/4GK8b/wCCrPjX7X498G+FIDkafpk2qSRD/lq88vlJ/wACX7O3/fdffnwj8ERfDb4X+FfCceCNH0y3sZGH/LR0jVWf/gTbmq/sEfaO1oooqCyrdW0VzbSwy48mVPLI/Ovwj8GfCvxN4t8bf8IB4ZspdW1z7U9jLDD8kX7ptrPK38Ma7N25v/Qq/eXrX5X/ALOLnwn/AMFHtW0yXreeIfENt/2z/wBKlX/0Ba2pTdPYwqw59D63/Zj/AGJfCnwFgt9Y1IReJPGpAY6lPFiOyc/eS2Q/d/66febLfdVtlfTHHpXPeKfHvhnwHaG78S+IdL0G37zalex28f8A4+wrwjxr/wAFDfgr4SNxFB4gu/EdxF/yx0Oxkkz/ALsjbY2/76qNZF+7A+krpzBbyyCMzYGfLHevymv/ABp+0f8Atp+LL7S9Lg1bQNKtJfLutMgkl02x03/pjdSNtaaT+8rb2/iWJa9R8V/8FXpRdmPwz8Oc2Z/1c+r6n5cv/Aooo2Vf+/teb6r/AMFPvi7cnNlpfhKxg/68LmSX/vprnb/47VxgyJSHr/wSs+Jdrbw3kOs+Dv7VB8z/AI+rlP3n+zL9m+9/wGgfD39sL4GiZtLn8V3NjD0Om38Wsxf8Agl81v8AyHXK3/8AwUS+ONyMQ+JdOsR/066PCf8A0NWrX0H9qn9q7xZpv9peH5vEGuaUS8cV5pvg+O6jlKttZN0Voy/K3y1fvke4bL/tq/tO6ZbDTLzw/ML6U+X5134Vnjuv+Ar8q7v+2derf8E+/wBmfxl4T8War8T/ABxZ3ek3V5aPb2NlqHyXVy80qyzXM6/ej+6FVW+b55Ny/d3eTJ+2f+1H4StTNrPh67/df9BzwpPB/wB9bVjr379lz/goRD8WfFlh4N8b6PaaD4i1D93Y6jp0jGxupP8Anltfc0TN/B8zq33dyttVokaRPtSvKfij+zj8O/jXrmlax4y8MxavqGk/u7WZ5ZY/3e7fslVGVZY938Dhl5b+81erV8cftd/t2w/AzWp/Bvg+ys9Y8XxRpNfTXu422nbk3ojqrKzyMu1tu5dqsp+b7tZxKkfW2m6ZZaNp8NlZ2cNlZQR+XFDaxLHHGn91VX7oqv4l8N6P4t0W40fXtMtdX0u6Hly2d7Es0Ug/2lYYNfkFrf7ePx41u5x/wnMthB/zx07TLSP/AMe8tm/8eqx4C+Lv7Svxk1u+0zwd4r8Va9e2kYupYbW5ig8tN+0bmfaq/wC7/F8392r5GR7Qt/tZfCnQP2ef2ldI0bwpDNBpc1rYaxHDPK0/2aRrqRNis3zbf9H/AImZvn+9X7BEZr8dvHH7O/7SPjbWoNZ8V+E/EGu6pDElrFeXd1BPL5auzKnyyfd3Mzf8CqXWf2tv2j/hl4hm0fXvFuq6XqcYSWTTtW0yxMhD/d+9BupyjzhGXIfsIDQRmvzu/ZI/bi+JfxR+Ofh3wZ4rGk32lavHcx+dDa+RcxSRwSTq+5W2sv7rbt2/x/7PzfoiDms5RsXGVz5z/bv+Gf8Awsf9mrxI0MXnan4fxrtrk94Q3nD/AIFC06/iK8q/4Jb/ABKGs/DfxH4JnmzNoF8l1be1vc7m2/8Af5J2/wC2q19q31nBf2k0E8QmgljeKSI9HRhhhX5afsKTy/B/9sy/8DTTTETDUvD37z/lrJbM0qu3/AbVv++6cPgCXxH6sUUUVBoFFFFABRRRQB+VH7R/nfEf/gotY6L/AK63g1zRNM/7d9lvLP8A+jZa/Vevyu8OP/bn/BUHDf8AQ1Xmf+2FrNt/9FV+qNXIziFcp8RPH2i/C/wZqnirxJeCy0bTYjNcTZ59FVV/iZmKqq/xMwFdXX55f8FVviTNb2vg/wADwygWUol1u/Ufx7P3cAP+zzO3+8i/3aIhI8/8U/tkfHb9pbxXNovwo0zUNDsR/qtO0SJJLry/4Xurpvlh/wCAsi/w7m+9XkPxI+Bvx3+G91P4+8WaB4gsL/zPtVz4jhv1nlj+Xazyz2srNH8vy7m2V9rDxLpn/BO79l/wfNH4X/t3xFrd3DHqQa6Fr5l5JA0khln2N8sap5aLt/hX/aaui+BH/BQXwJ8YtZg0DV7SXwbr14VitYdRlWa1uHfpCk/y/P8A7Lqm7IVdzcVp6CPgb9m/4AWX7S/ja90y98fWvhvxGf8ASYvtdi13c6jGv3ir+au5l/u7t235v4Wr7l8If8EwvhXogDeIL/xB4slP+sjmu/skX/AfIVZF/wC/lO1D/gnzotr+0Ponj/wpr/8AwjeiWepw6xLoEFrnE8bbmSCXd+7ikPDLt+VWZV+VlVPsWplMmMT8iP2x/wBkXU/gf4gvPFOi2UU/w5vbgG18nd5umyP92GVW+bbu+7J/wFtrbd3zNX7Q/tl+Ev8AhM/2XviHZeT580Om/wBpRxer2zLcjb+MVfjh4W8M6l418R6XoGgWct9reo3KW1taRf8ALSRv/QV/iZv4VRmrSEyJQPQf2bPgHqf7R3xGh8NWXnWOlQ7LrWNS/wCfa33fwfw+Y33VX/eb7qtX7Q+FfC2l+CfDmmeH9Gs47DStPhS3tbWIcRxrwB/9evPP2bvgHpn7PXw4svDtkyXWqzYudX1Pb/x9XB+9j+6i/dRf7o/vFmrN/ar/AGjdM/Zy+G02qM0Vz4j1Dfa6Np0h4ln28u//AEyjGGb/AICv3nWsZS5zaMOQ8P8A+Chf7VJ8EaJN8NPCl8YPEeoxf8Ti7i/5crRv+WKsPuzSL/wJY/m+XcjV+a1hfTaJqVje2U3kT2cqXUU3/PKRW3K//AWSpta1zU/EetXus6zeS32qajK9zc3cv+tkkb7z1sfDTwd/wn/xI8K+GfJ8/wDtfU7axl8n/nnJKqyP/wABXc3/AACt4+4Yy989n8W+Ov2o9F8O2Pj/AMQa/wCMNJ0S7kSKK8muVtI5JG3Mv+jKy7Vbb97y9v3f7y14Fr+val4r1q91jWLyW91TUJHubm7l/wBZI7feev2O/bO8EHxv+y/4+02GM+daaf8A2nEsfX/RnWcov+8sTL/wKvxg30oBI1fDfhzU/FviSx8P6NZTX+q6jKlra2cP/LWRv/QV/vN91V3NX7Mfsxfs96b+zp8OLfQYTHe6zdMLrV9SA5ubjH8PcIv3VX6t95mz4j/wT7/ZbPw08Nr8RfE1if8AhKtYtwLC0mj/AHmm2jf7P8Msv3m/urtX5f3mfq3xz4z0j4beD9V8Sa7dix0nTYmuLmXpj0C/3mZvlVf4mZV71E5XLjE88/ak/aH0z9nP4bz61L5d7rl4WttI00nm4uMffb/pnH95m/3V+8y5/GjxBr+p+LNavtZ1m8lvtV1GV7m5vJf9bJI33v8A9n+Gu4/aD+OWs/tDfEe+8V6kJbex/wCPXTNNEn/Hjb/wp/10b7zN/E3+yqqvms0n2a2rSECJSP0F/wCCeH7Kctvc6J8YtfvPJOLk6HpkPoyyQPcSt33K8u1Pfd32r+h1effAbwjN4C+CfgPw/Pxc6bodnbXH/XVYl8z/AMe3V6DWEjaIV+VHxb874b/8FJ7e9gPkwTeJtKus+sdylus3/oc9fqvX5Xf8FBpP7E/bF0K9/wCnDSrr/vm5m/8AjVEdxyP1RoooqCwooooAKKKKAPyu8Jp/Zv8AwVCJm/6Gq/8A/ItrNt/9Dr9Ua/Kj43yzfDr/AIKTW+qcQQTeIdHuv+2EkVvFK/8A6Nr9V6uRnESvy6/4Kt6LMvxg8N6l/wAsLvw79li/66RTzM3/AKURV+otfKH/AAUR+B958Vvg9Br2jQ/aNc8JyvfxxxR75ZbRl/0mNP8Aa+SOT/a8nb/FSh8QS+E+jLU6L8R/BdlcTWlpq2iaraw3McF3Es8UkbqrrlW+Vutfnr/wUR/Zi8K/DjR9F8e+D9Mg0GG7vv7N1PTbOPZbb3jZ45ok+7H/AKpkZV+U7l/2t3pf/BO39p3TfEvgyw+F+vXsVv4k0iLytI84/wDH7Z/eWJf9uJfl2/8APNFb5tr7frP4i/DPw18WfCk/hzxXpcesaJOUkkhaR4/nXlWV0ZWVvRlan8Ew+OJxv7J3xIvPiz+zz4K8TalMZ9VmtHtbuaQ8yTwSvBI7f7zRFv8AgVetLNGN370fuvv+1fJX7TP7QHhv9j34XWHgLwDa2tj4imtvL0zTIDv/ALNt23bruXdu3NuDbd/+sbc3zbXr4f8A2TvjpL8DfjnB4l1q9l/srXf9F8RTTSNJ5kcrblu5W/iaOT95u+9teT+9V+yc/fI9ooe4fsje2kOoWssM0QmimjMckR7o3Br8kvh3qsv7DH7Xd/D4l0yW40q086w87yt8v9mTOrQ3kX95tqLu2/3Jo/vV+t9vcw3tvHNDJ5sMnzpJHyCK8p+O/wCzV4N/aN0O3s/E9rNFfWof7FrFgVjurXd94I2GVh/surL/AMC+as4yNJRL8/7Rfw8X4b6n42i8WaXf+HdPtjdXE9jcrM6j+GPyx83mMSqiM/Nubb1r8gvj38bNZ+P3xIvvFms/uIJv3Vjpv/LKys1+7D/tN/EzfxM7fw7VX6d8Vf8ABKTxZbXRm0DxxomrY/1f9rWstrL/AN9J5tYNp/wS2+LInzPr/g63g9Ib67f/AMd+yLWkeQzlzHx9X2d/wTS+Bt54m+JE/wASNTtGGi+HontbGaTrcX8q7W2+qxxs+7/alX+61ej/AA3/AOCVumadqMN7438Zy6tB/wAtNO0i1+y+b/sNOzM23/dVG/2q+n/E3xS+Fv7NOmeHfDms6np3g2yuB9n0vTooW8sIv3m2Ro3lqN3zSNhfm5aiUwhE9Q1Gxt9QtZrSeITQzxtFJGe6Nw1fgh4n8JXvhLxbrnhmbzZ59Cvrmxlm/wCvZmVn/wBn7jNur94PD/inRvFujw6po2r2GraZIN8d7p9yk8RH++vy1+X2h6jpvi3/AIKWi88NzRatpd54gm8uaE74rmP7Gy3P+yy/6/8A2WWiASPpX9mv/goD4O8a+FLLTPiLrFp4U8X2cfl3N5fnyrK+2/8ALVZvuRs38Ub7Pm3bdy18w/t1/tUn41eK/wDhE/DV5jwRocpPmw/6rVrtfl83/aiX5lj/AIW+Zvm+Xb9O/FL/AIJm/DrxtqFxfeGb2/8AA08vW0s0SewH+7A/zL/upIi/7NeWP/wSZ1LOIfinaCH0Ph5v/kmhcgS5j4Kr2j9kf4I3nxz+Nelab5H2jw5p0qanrsw/1cVur7lhb/amZfL2/wB3zG/haqfx/wD2fJvgZ8YtK8AjxB/wks95a2d19shsPsn7yeWSLZs8yT+4rbt38Vfr/wDDP4V+Ffg/4Zh0Hwno0OkaaPnPlDMkr93lkY7nb/aarnMiETtaKKK5jqCvyu/4KJZ1L9rvQrKLr/Y+m23/AH1dXH/xdfqjX5U/H15vH3/BR+x0yAefBD4i0Sx/7Zxrbyz/APfP72riRI/VaiiioLCiiigAooooA/MH/gqZ4Wl0T4weFPEsGLc6to72sco7XFtLu3/XbcR/98V+jPw68Ww+Pvh/4c8S2pzBq+m29/H9JYlcf+hV83f8FKPh+PFn7PI16GPN74Xv4r4GPqYJP3Eo/wB0easn/bKl/wCCbfxLHjT4AnQZ5c33he+ex9zbyfvYW+nzvH/2yq/sGf2j61oooqDQ+Av2nv8AgnTPreuXHiz4TvbWF5LMLiXw7NL5EXmbt2+1k+7Gd3zeW3y/3WX7teTxXP7auiQf8I2R418r/VZ8q2uz/wCBm1m/4F5tfqp1r4C/bc/bI8TaJ43b4U/DSeay1aIwxalqdpH5lzLPLt22dr/tbXXcy/NuYKu1latoSb0MJxPjS00q98FfHT7F8UdGu9d1W0unl1PTtRvvPluZ/I3Q+fLubzI93kbvm+Zdy19LeMvgLoP7W2jTeKvhw1r4c8b21u8mo+Ep8RxSyf3oWH3Qzf8AAdzfNt+avk3xz4Y8Y+BPFdu3je01Wy1qb/SgdWMhuZdrff3t/rP96vavhJ4svPCnxF8K6xZTS/ur62z5W7zJI2ZfMT5fvbl3Ltr77KcrhmGBr2fLVh/Vj4bNcwngsXQl8VOZ6L+x/wDttz/CAQfDP4lma20Szl+wWGpSxN5ukyK2z7NOn3vKVvl/vR/d+7/qv0j0zVLPWrCC8sruK+sriNZYp4JFeORG+6ysvBB9a+Ev2sPg78KfiD488QTy6xL4H8eWuwSRw2P2o61JJErQvFErLubc21v935v71fPvgX4ufE/9hb4mTeFdRni1DSLSVJtS8ORXPn2sscm1me3b/llKVbd/Bliu5Wr4mthakYxny/EfX0sVCcuTmP101C9g061mu7iaOCGGNpJJJOAiLyzV+U3xz/be8f8Axz8bHQPA2tTeDPCs119msfKv1025ufm+WWe5ZlaHd/d3Iq7trbq/Rv4yaNefFj4C+KtM8KXVrPP4h0KaKwnkk2RSieL5fmHRWV+v+1Xwd4M/4Jn+K/EPwmv7zWpY/Cfj0XrtY6fLcrcWstvtX5J2i3bGaTd8ys/y/eX+7yROuR+gfwZ0jxHoHwu8K6f4x1KPVvFFtYxx395G5fzZMf3v4/TcfvY3V5/+0n+yP4U/aWgspdXvNQ0nWtOieK01CwZfutk7JY3+V13fNxtb/aGa+DvCvx6+Pn7FmpQeGfEum3dx4cgPlW2m+IY99tsH/PneJ/s/wqzqv91a+kPBP/BUzwDqdvDD4n8Na34cvv8Alp9k8q+th/wLcsn/AJDo5ZFc0TxvV/8AglP4+ttRMWmeLvC9/YS/66e7jubSST/tkqyL/wCPV9PfsqfsT6L+zjcz6/f6ifEfi+eL7Ot4IjBb2cZ5ZIk3N8zcbpG/4Dt3Puik/wCCj/wP2YOs6rM2P9UNHnP/ALLtrD8Pf8FLPAPiPx9oXhqx8P8AiFYdWv4tNi1C6igTy5ZZVij/AHayMzLudf8Aa5+7Ve8T7p9giq9xcQ2dvLNNJ5UMfzvJJwAKsCvhX/gp18cNT8IeHdE+HWizm3/4SOKa51iWI/vPsisqrD/uyNv3f7MW37rNWUTVnzd48+Itn+0L+3PoWs6P+/0SbxNpVjYzD/lraQTxq83+6372Rf8AZda/XsdK/GT9iHQJda/ay8AwtDxaXNzcy/8ATPy7WZl/8e21+zY6VrU7GNMWiiisjchdxEvPSvyq/Y/b/hd37c9x4xz58EVzqvib/tm+6KFP+A/a4v8Avivuj9sz4kj4Xfs4eMdQhnMN/qFt/ZFj5P8ArBPc/ug6f7Sq7Sf8Ar55/wCCVXw5GneGvGXjmeLA1C5h0iyz/wA84E3SOv8Ass0qr/2xq4/AZy+I++aKKKg0CiiigAooooAxfFnhmz8Z+GdX0DU4ftGmaraS2NzF6xyIyN/461fl3+xz4pvf2aP2sL7wN4kn+zw6lcv4evj9yL7Qr/6JN/us3yr/ALN1X6vV+cn/AAU5+CE1hqWlfFjRopYIZdmmax5P7vy5FP8Ao9xu/hLf6st/sw1cSJH6N0V4Z+yJ8d4vj98HNN1ieYf8JDp+LDV4u/2hV/1u3ssi7ZB/vMv8Ne51BY0nkV+PvwkvLO7/AGqfiB4r1nTYtbn0iTXvEMVpdf6uS4WdvL3f7K+b/wCOLX7BEcivyK8P6fpPhH9t3xloHiK8Gl+H9R1PXrG+uyfLFvb3MU0sb/7PzeRXbg+T2sfabHDiuf2MuTcxf2ofjJ4l+OC6VqWvw2EP9kedHbRafbbPLSXbu+ZmZm+aJa9k/Za/aB+Ffwy8BaZNN4U1qfxsLZra91e0jhn8vazKvk+bL8n7vY2Nv8W35ttZd5+x34w1Lx3qng6fyYNLjtnuP+Eplj/0L7J/DL/vf9M9397+H5q+afhva3v/AAm0HhnyYvt2o3KWsUPmrHFLcfdXazbV+b+Fv4vl/vV+kYijlUMwhTpztQqR97lfKvLm/wCCfn1GrmNTATnOP76nL3eZX9eU+6774R+D/iHZWPxbHiLxVYeGBZXd7qV1dXsbatFdwSqkKJ97azfPt2f3I9u3dXl37YHjf4bfF/4Z6Xe6Le6hfeO9EdD/AGjqOmqlzeWmdskUkkSKvGVkX5f4D/eNe0aL8ModF/Z8uPhHrGqQ6H421uCbX2hv7jFtb+VcQqqM43KAwVfu56SN/DXCaX+yFp3h/Q7TxJ42+IOjW3hMSZkl0uQz/aeuFikYdeP4Vb+KsuTL8VGcMXXk+RyjTSW8enTX/gFRqY3DThPC04+8uap/i6+n/BO8/wCCbnx7h8a/Dr/hXmpXe7XPDsX+g+aebiw3fLs/64s3l/7vk+tfaJr8avi7puj/AAo+L9v4y+COu3Q0S0H263khtpkk0mT7jI/mr+8hb+838Lsrf3m+6P2c/wBvbwb8X7Oz0zxVe2vgzxhxF5F1J5dlev8A3reVvl+b/nmzbv7u771fnWKw1XDS5akHH/Eff4fE0q0OaEuY+n9V0qx1rT5rLUbKC+spRiWC7iWSJ/8AeVutfPHib9kD9nDxF4hl0abw1oml66IhIdO0nUXsJUjbofs8Uirt/wCA19Lg8V+T3/BRL4G6J8OPicPEtv4hGoXvi25lvpdCurbzJLbbt3Tebu/1bN8qqy/wt8zbfl54nVI+pNf/AGDv2dfBNp9t8QzS6TZf89tX8Qtbxf8AfTOter/Db9lT4Q/Da5stY8M+D9PF/DiW11K6lkvpY/l4aKWZmK5H8S1+PXw08CaZ4t+JHhzw/rOpw+G7HV7qG1l1L7Ksn2bzP9X8u5fvM6r975d+7+Gv2x8DeGdG+CHwt0TQP7UMGh+HbGO1/tHVZlT93GuN8r/Kq9/atJxnT9xkQlGex25fivxq+PnxT0X4+ftQX2v6nPMfA8N0ljFPabXlOmW33ni/66t5rLu/56rXuP7ZH7c0PxG0+5+Hfwunmv8AS73/AEXU9Ys428y93fL9mtV+8ytyrN/F91flbc3i3jj4K6N8Hf2e4dY8QaxaX3j7xPfJHY6dpF9HPFZWixK03n7f4lb5W2tt3PH8zfNXRhqUebnrfCc2JnLl5IfEek/8Et/Cs+t/GzxD4lmGf7I0Pypfa4uZV2/+Owz1+o56V8Nf8Eqxo5+GPjTyJQfEQ1lPt0XeKDyF+z/Vd3n/APAt4/hr7lPSuOfxnXD4BaKK8++N3xU0v4K/DLW/GGpkGHTY8xQgkG5nb5Y4V92cqv8As/e/hqDU+DP+CmnxVl8afEfw78M9FEt8dDKXd1aQDf5uoTrtgi/3ljf/AMmq+8PgH8MIfg58H/Cng6Hy/O02xRbqWLpLcN880n/ApGdvxr89v2C/hfqnx1+Peq/FLxXm+h0S6bUpZ5f9XcanLuaNU/2Yv9Zt/h/c1+pmeKuWnuGcf5haKKKg0CiiigAooooAK5jx34K0n4i+ENW8Ma7B9o0vVrZ7W5iPUxt3VscMv3lb+FttdPRQB+Rnw88U6/8AsDftLX2jeIBLc6HNsttSEUf/AB/WDM3kXkS/3l+Ztv8A12j/ANqv1f0nVrLXdLsdS067ivbC8iS4trqGTfHJGy7ldW7qy14T+2L+y/b/ALRfw+/4lqw2vjfSA8uj3kowJePmtpW/55yf3v4W2t/eVvk/9iL9qq8+DPiSX4UfER5tP0MXT21rNqHySaLd7vmt5f7sTN/37b/Ybcu3xmPwH6bPyD9K/If9p2DRv+G+PFMOsTXVvof9r6b9tmtP9ZFG1ha+Y6/K3zfO38NfruRkfhX44/tHCbxr+2b43+xQS30/9r+V5EETSSSfZrWOJvlX/rk1dWXw9pioQfeP5nJjpunh5z8j6mb4/fC/UfBc/wAK7iXxLb+A49MSKDxIJWN7LIrbmRo9v3P4fu7f4dqrtryj9sr4K+FGtvh7qfgCHVNQ8UahotrCLQWRkm1K0ihVY7j92v8Ax8LGq7l2/Mo/h8v5vI0tprm4FjDBNPP5vleT5X73zP7m3+9X3r4I8Uah8JfhP8PNN1jS/FXiq51eyfOr6dpvnXGhRvEn7oJtaT92zL9/+4391Yq/R+IMnw2XxpxouUubm93m62+Lb/h+h+d5Hm2JxU5qtGMeX7Vul9v6+Z8I+B/jz/wm3xG8Ial8Sp4dchtZbO1ln1H/AFUlpG3/AC1/vNtdm+b738Vet/tZ6prt38Zta0fV72Wew0+RE0y0/wBXbW8DKrrtX7v3flZv9n/ZrC+PH7EPjDR9cOo6BZ3/AIrs9QP2mK8ht5JJJd3zH7TH95JP9r7rf73yrwWj/FDxX8FtYh8P/Fb4d/8ACV28VqkVra+JopLW+igX7qW9597yl3/d+dV+6u2uDBZssuxFGdVe1jCPLFr+tGd+Jyv+0aVWFF+zlKXNK/8AWqPf/wBiLwTeaz8Tr3XpbTzNFsLGaG9aUZjk81dqxY/i+Xc3+7/vLXyz4/8ACuj+LfEeq6noGmQ+G7K8uXlttIh/49baP+FE/u/L/wAB/uqq/LX1R8I/21fBemaz4d0bQPC914V8MRG4kutIs7j7VcXN3Mu2P5mKtIFH8P8Au/3VrpNW/Za+FXhPwjY6/r3jLxJ4W0yX/V2utJB9skTjhYlj37uf7u5f7tepLGYLMMZPE5lRfLNRVPl97v8Ay/aPOjh8bgsPCjgavvR5nLm07d+h8n/D/QPjhovhKbUvA+v63Y+HNOlhsbkWniZbG1tpJHVY/wB1LPGqqzPt3ba7Bv2UvGNxpvjbxl8V/E0JvdEtUlubOXU/7S1KSeT5baGeXcyxru2/8tHbb/Cu5Wr6hbRfAPj3wXe+Avgv4r0XTG1G3eW+tLvS5pL7UJI/mXdPKy7f++Tt/h21ynwG07RfAPwqsbzx74i0a08E+K5J5T4b1TSZJpbjyW2+bHIrhkYtsb7r/wAO35mr5/8As/DqUq0OZOMlanKPvSj9392X+Z7n9oV2o0Z8vw/xIy92Mv6aPjLxV4Q/tv8AfQ+V5/8Aq/33+qkrqdb+AXxd1v4U2PjDWr671bwTDs+yi81eW7+zfM0e9IGZvLXcu3/ga19YeHf2evgl8V9dvx4M8datOIsyjQ4isdx/2z+0orFf9r/vpqqeLfjrofwXttA8EWmka/e+HNKstRsta0jxNGttJewXDKyn5f4lbdtbb91/9rdXs5nDA5jilLC0Ze03nGXu+6l57M8vLq2LwVBwxFWPs9oyj73vHyX4CWX4T6zZeJdHvBDrenjzI9RO3938vzfJ93bt3LTfin45039oP9oOfVxEdE8OXdzDFczafbbJfsauqzXbr/FK3zSbf9pV+fbuq5488WRfHzxXpXhL4X/DyLw7Dk+VaWlzJdXV8/8AFNLK33Y1X5tv8PzMzN8u3P0rwr/wiX+h3sEsF9/y9edE0cv/AHy33Voo4bCZ/iY0MJS9lTpfF/MxVK+IyWhKriJe1qT+H+WJ7P8A8E2/En/CNftK6voEM/nWOraXc22cbPMkglV43/758/8A77r9TfWvx/8A2Kln0/8AbX8Kwf6j/S9Ujlh/7cbr/wBmSv2Br81xcFTrzgj9Ews3Uowmxa/KL9sH426l+1h8aNE+HngL/iZ6HZ3v2bTYoj+61G/bcslzu/55Ku5Vb+75kn3Gr1n9v79r0WlvffCfwNfE3spNv4g1G0P+qz96zib/AJ6Nz5jfw/d+8zbPQf2Df2TLj4PeHP8AhMfFlps8b6tGPKtJeulWjc+X/wBdW+8393hf727KPue+ay9/3T3v4C/CHTfgZ8LND8HaaPPFmhkurvGDc3DHdJL/AMCb7q/wrtX+GvSKKKxNwooooAKKKKACiiigAooooAK+Q/20/wBjGH412svjHwdBFb+P7SL95EdscerRqvyo7fdWVf4JP+At8u1o/rykNAH5m/sk/twX3wong+HPxW+12+i2cosLXU7uNxdaQ6nb9muVb5vKX7u770ff5P8AVeX/AAGGsfED9sLV9e0HXbTRZotT1XxDLq13tkit7Np28xv7rK0dxt/4H95a+6P2qv2MNC/aEt21nTJo/DvjaCPEepCLMV6F+7Fcr/EP7sn3l/2l+WvzG8U+DvFnwB8bT6N4l0aXSb3yvLlhl/1Vzb7lbfEy/LJHuVW/3l+bay/L6WDVJ4iPPLkj9/4Hl4z2vsZcvvfgfqLa/wDCv0+L1nc2XhHTzZXekTeNLbxpDKcvJuEUwK7dxGyZXxu2/Pnbu+aud8XTfEqL4D+KdVtfGI1WbT7n+19M8Q6L5SR3mmsv7yJk/haP52/BPm+9XlnwP+Ldv4t/Y+8fabZ+Vf654esbi1jhO37THYXG3zPk+9hfn/2fkX0rzX9nj4yal8MvGljZT3n/ABSGo3Pl6vp0p322yT5Wm2t93b95tv3lTbX22DyupiY1a9KXP7GW0teZR1+V102PicVmEKE6VGrDl9rHppy82nzsybwb+1d8SvCXiSDUpdfutdgx+907UZN8Usf/ALTb/aX/AMe+7Xtfxj+GHgq4ubL4k+P9S1DVvBF3psVzY+GLvU5rqS5vp9zNFAzNuSLb5bfK3/fKLtql8SPh98Efh1491rWNQN1DNon72XwN5X7vUXZVaF4m/wCeH95fur91tq/K2T8bzeftK/Dnw94+8N+VPe+Hbd7bXNCtS3mWW/Db0Xunyfe/u/7rbfWrPCY+tQrYel7GlL3ZS5bfFtH/AO289zz6UcRg6VWlVn7WpH3ox5r7bv8A4HkfPOmfs9eE/jP4hvtO8E6nL4M1SX/jy0LxPc/a7a9/2IrtFVo2/wBllm3f3v4a4j4meCfij8H9ags/G9nqEM32ZBbfa7pb6LyPuLtZGbaq/d2/JW0k/wBmHnwzeRND+9imh/8AHa+4Pir4V8OfG/QvBeg3epf2f8S5PDlvqWk6jdD91qO5f3tu7fxfMob+8u/cu751rDNcno5RjaVXD1JRhLt9nl/TubZbm9XM8LVhWhGU49/tf8E+DvhD8fZvhz8RvDviWaz8/wDs65SWX7H/AK2SP7siKr/xNG7L96vT/wBov9pDwp8YPFelf8I2ZtL8PadpiWttaXlt5HlyMzNJ/eX+4v3v4a9x+FX7L/w40fXdN8M/E7SbTXfHfiaJ5f7Kjl/5BUCxtIWaSJl/eNs27lb2T5Vdm+L9Y+Hml/2hPDZGW3h81/KHmeZ/F/tUYOWZYnMHXw0o1JUo+7KXu80Xf/gl4pZdRwXsa0ZU41X8MdeVq3/AEvfHllpv76ym8++h/exTWkvl+VJ/C+7+H/gNJ49+I/jL9oTWrHUtevPP+yWyWMX7vZFFGv8A488m52ZmZnbc/wDdr2r4Cfs5+GtB0iX4nfFC2S78E2sbfYrS/wA/8TS6P+rWKJdnmL9/73yt/uqzL6v4e0P4L/GDWtE8STxTaDqd5JDY3XgfR4vLju7tgu149u3ZBt3bm+T/AHlb70YqtWzDE+0zOH7ul/z7197+Xm/q3kXhqdDA4f2eXy/eS/n00/msS/si/B3XfCXwN8ReJPCs8Vj4h8R3KWFtrl2EIs7SF2864+bnG7zV2f3kj/2mr2vWrPwV4z8VeB7S+8N6d4//AOEn06aK/wDFpk8uKOOw6yovzbd0r4+Rl+8vzMq8fOP7V3xXl1HxZP8AD7wzOdL8E6Bssjp+nhYo5Z1/1m8L1VWO3Z93cm6ug074pQ/Dj9hKeabybDVLuW+0TSJZpFjllSeUtN5X8X/PT7v8SLXHjMtqUcPHHt8vtZe7Ha0Wvd5peVkzow+OhXxEsHbm5Y+9Le8k9dPPU8s/Y5aHx9+3xqviWxl+0WH27Xdcil/6ZTvIi/8ApQtes/thft+Qacb3wR8Lrtp9QBNtqXiq1P7u2/vRWrfxSf3pPuqPu7m+aL4T+G6eM9S1ufQPA0OoT6rrtq+mS2ekf625t2aNpId38Me5F3fMi7U+b5d1fpD+yT+wTpvwguLHxb43MWueNoh5traffstJP+xn/WTf9NP4f4f7zfAT5Ln3kOaxyH7EH7EMvhiey+IvxGsz/bmftGj6Ddf8uP8AduZ1/wCe391f+Wf3m/e/6v72AxSDrSmuZyN4xsLRRRQWFFFFABRRRQAUUUUAFFFFABRRRQAVxPxP+EvhT4yeGW0LxfosOrWf+si835JbeT+/HIvzRt/tKa7akNAH5d/G3/gnb44+HN/J4g+Gt9deLNMiD/6IJfI1a3jZdjKNu1Z127t23Yzfd2tXhnw1+JGneAvHdmPiH4b1DWrPT5MX2kkLa3IkX+CWKVfm/wCubbP96v21X3rz74n/AAL8BfGe2MHjHwvp+sEfJHdsnl3UQ/2J02yJ/wABYV6WGzHFYRTjSny8x52Jy/D4pwdaHNynyKvxg+BH7TnxGmspLLVrHxDq1jNY2Or63crax2Uixt5axRrLt+9kru/i/wB6tjxV8afDX7MXjtvDPhr4d6Xf6ppOm21tdavHJ9nlldo1dgzLE27+Bv8AerG+I/8AwSy067Es/gLxfNp+f+Ybrsfnxj/YWePayr/vK9fPviT9hb48eAP+PPw//bkEP/Lbw7qcTxf9+pfLkb/v3Xr4LNKClGnjFKVJR+Hmf9fI8XGZZValPCcsal/i5V/XzPra21/wR8Rvh7J4u8E/CLw34k1y0k/4nfh6WJEvYC38Ue2JvNH3v4fm5/iVlpfjh8adO+EOoeDZT8OtLTxjFoSy2zS3/OjOysvleWqfvFU7h95NwDYr4z8BePfjV+zlrV9rMPgzULG9mi+zed4i8PXP+r3bm2t8v91fm/2K4r4h/tEan498WXuv6zZ6JYardhBdf2dHPBHLIvyb9ss7bW27fu/L8lenhsTl0scvbOXsF682v2d9v6ZwV8Hj4YT9yo+1+Vv8W2594/s8ftCWXxQ+Jvh6y8TeFNMbxcLGW2/4S1JhFNMVVvk8ny9u5l3fxgff2qo+Wtmzk8HaHoGs+KviT8G/D/g7S7WSS2tYpoluLzUJ9zfJHG0S/L8rfN91vvfc+avzj8P/ABsm8OeI7HU4LPRL6e0lS5ihu/MkikkX7u7ypFb73zfer1L4i/HX4yftLLpQu/CUt9NZ7/ss3h3w9cyfe+8n/LXcvyL/AN808bictWLX1VyVKXxct/dtf4dev4dCMHg8weF/2nl9r9m9tdvi0/4fqfTelftQ+GvjB408L6B4j+F+jLZS3SadbS3MwuPsiSMqqFUxKq/Nsqn4r174H/speK9Fs9Ts9RvvF1gr3smraJe75bbfJJtieJpNh/d5X5l+7/vV83eGf2Nvj749EGfCl1pEH/PbV7qK0i/4HFu8z/yHXvHw4/4JVTKIpfHHjKK3ix+803wxDx/3/lUf+ia4cbmeGi3DAqUaf8vM9fxPRwuWYiXv46UZVP5rI+ev2ifjr4T+IvjyXUfAHhvUdEg1CTEpvfKzdXDN9+OBN3ls3+8+7+6rfe7f4NfsFfEr40XNlrPjOa88G6IIx5cuq7pL+SMvu2RWrf6pfmf/AFmzazbtjV+g/wAJv2ZPht8Ez5vhXwxZwaofvatdj7RekfxYmfcyj/ZXavtXrHAFeFXzHEYmnChUlzRie1QwGHoTlUjH3pHm3wZ/Z+8E/AXQf7N8J6OLaaUD7VqU37y8uv8ArrL1P+6uFX+FVr02iivNPSCiiigAooooAKKKKACiiigAooooAKKKKACiiigAooooAKTFLRQAUUUUAFVpraK6H72KOb61ZooArRWkNuP3MMcP0jxVjA9KWigApMUtFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFABRRRQAUUUUAFFFFAH/2Q==";
  static Image angry;
  // the angry photo, shown above the "angry" message
  public static Image AngryImage() {
    if (angry == null) { try { angry = Image.FromStream(new MemoryStream(Convert.FromBase64String(AngryB64))); } catch { } }
    return angry;
  }
  public const string AngryB64 = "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";
  static Image cry;
  // a crying face drawn in code, shown above the "cry" message
  public static Image CryImage() {
    if (cry != null) return cry;
    Bitmap b = new Bitmap(180, 140);
    using (Graphics g = Graphics.FromImage(b)) {
      g.SmoothingMode = SmoothingMode.AntiAlias;
      g.Clear(Color.FromArgb(32, 46, 74));
      float cx = 90, cy = 70, r = 46;
      using (SolidBrush y = new SolidBrush(Color.FromArgb(255, 200, 61))) g.FillEllipse(y, cx - r, cy - r, r * 2, r * 2);
      using (SolidBrush t = new SolidBrush(Color.FromArgb(79, 195, 247))) {
        g.FillRectangle(t, cx - 28, cy - 8, 12, 60); g.FillRectangle(t, cx + 16, cy - 8, 12, 60);
        g.FillEllipse(t, cx - 40, cy + 40, 36, 24); g.FillEllipse(t, cx + 4, cy + 40, 36, 24);
      }
      using (Pen e = new Pen(Color.FromArgb(90, 60, 20), 4f)) {
        e.StartCap = LineCap.Round; e.EndCap = LineCap.Round;
        g.DrawArc(e, cx - 32, cy - 22, 20, 16, 200, 140); g.DrawArc(e, cx + 12, cy - 22, 20, 16, 200, 140);
        g.DrawLine(e, cx - 30, cy - 30, cx - 16, cy - 34); g.DrawLine(e, cx + 16, cy - 34, cx + 30, cy - 30);
      }
      using (SolidBrush m = new SolidBrush(Color.FromArgb(90, 40, 20))) g.FillEllipse(m, cx - 14, cy + 6, 28, 22);
      using (SolidBrush tg = new SolidBrush(Color.FromArgb(230, 90, 90))) g.FillEllipse(tg, cx - 8, cy + 18, 16, 10);
    }
    cry = b; return cry;
  }
  static Image joke;
  public static Image JokeImage() {
    if (joke == null) { try { joke = Image.FromStream(new MemoryStream(Convert.FromBase64String(JokeB64))); } catch { } }
    return joke;
  }
  public const string JokeB64 = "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";
  public static Icon MakeIcon(int size) { Bitmap b = MakeBitmap(size); return Icon.FromHandle(b.GetHicon()); }
  public static string Clock(long unix) {
    DateTime d = new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc).AddSeconds(unix).ToLocalTime();
    if (d.Date == DateTime.Now.Date) return d.ToString("HH:mm");
    return d.ToString("ddd HH:mm");
  }
  public static long Now() { return (long)(DateTime.UtcNow - new DateTime(1970, 1, 1, 0, 0, 0, DateTimeKind.Utc)).TotalSeconds; }
}

// text box with Ctrl+A (select all), Ctrl+Z (undo, many steps) and Ctrl+Y / Ctrl+Shift+Z (redo)
public class EditBox : TextBox {
  List<string> undoT = new List<string>(); List<int> undoP = new List<int>();
  List<string> redoT = new List<string>(); List<int> redoP = new List<int>();
  string last = ""; int lastPos = 0; int lastTick = 0; bool busy;
  public Func<bool> PastePicture; // returns true when the clipboard had a picture
  // text set by the app (message sent, page opened) starts a new history
  public override string Text {
    get { return base.Text; }
    set {
      busy = true;
      try { base.Text = value; } finally { busy = false; }
      if (undoT != null) { undoT.Clear(); undoP.Clear(); redoT.Clear(); redoP.Clear(); }
      last = base.Text; lastPos = last.Length;
    }
  }
  protected override void OnTextChanged(EventArgs e) {
    if (!busy) {
      string now = base.Text;
      if (now != last) {
        int tick = Environment.TickCount;
        // letters typed in a row are undone word by word
        bool typing = now.Length == last.Length + 1 && undoT.Count > 0 && unchecked(tick - lastTick) < 1500 && !(last.Length > 0 && last[last.Length - 1] == ' ');
        if (!typing) {
          undoT.Add(last); undoP.Add(lastPos);
          if (undoT.Count > 200) { undoT.RemoveAt(0); undoP.RemoveAt(0); }
        }
        redoT.Clear(); redoP.Clear();
        last = now; lastPos = SelectionStart; lastTick = tick;
      }
    }
    base.OnTextChanged(e);
  }
  void Step(List<string> fromT, List<int> fromP, List<string> toT, List<int> toP) {
    if (fromT.Count == 0) return;
    int i = fromT.Count - 1; string t = fromT[i]; int p = fromP[i];
    fromT.RemoveAt(i); fromP.RemoveAt(i);
    toT.Add(base.Text); toP.Add(SelectionStart);
    busy = true;
    try { base.Text = t; } finally { busy = false; }
    last = t; lastPos = Math.Max(0, Math.Min(p, t.Length)); lastTick = Environment.TickCount - 5000;
    Select(lastPos, 0); ScrollToCaret();
  }
  protected override bool ProcessCmdKey(ref Message msg, Keys keyData) {
    if (keyData == (Keys.Control | Keys.A)) { SelectAll(); return true; }
    if ((keyData == (Keys.Control | Keys.V) || keyData == (Keys.Shift | Keys.Insert)) && PastePicture != null && PastePicture()) return true;
    if (keyData == (Keys.Control | Keys.Z)) { Step(undoT, undoP, redoT, redoP); return true; }
    if (keyData == (Keys.Control | Keys.Y) || keyData == (Keys.Control | Keys.Shift | Keys.Z)) { Step(redoT, redoP, undoT, undoP); return true; }
    return base.ProcessCmdKey(ref msg, keyData);
  }
}

public class RoundBtn : Control {
  public Color Fill, Fore;
  public Color Dot = Color.Empty;
  bool hover;
  public RoundBtn(string text, Color fill, Color fore) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.SupportsTransparentBackColor, true);
    Text = text; Fill = fill; Fore = fore; Cursor = Cursors.Hand;
    Font = new Font("Segoe UI Semibold", 10.5f);
    BackColor = OsUi.Bg;
  }
  protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
  protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(Parent != null ? Parent.BackColor : OsUi.Bg);
    if (Dot != Color.Empty) {
      Color bgc = Parent != null ? Parent.BackColor : OsUi.Bg;
      Color tf = OsUi.Mix(bgc, Dot, hover ? 0.26f : 0.15f);
      using (GraphicsPath p = OsUi.Round(new RectangleF(0.5f, 0.5f, Width - 2, Height - 2), Height / 2f)) {
        using (SolidBrush b = new SolidBrush(tf)) g.FillPath(b, p);
        using (Pen pn = new Pen(OsUi.Mix(bgc, Dot, 0.45f), 1f)) g.DrawPath(pn, p);
      }
      Size ts = TextRenderer.MeasureText(Text, Font);
      int tx = (Width - ts.Width - 14) / 2;
      using (SolidBrush db = new SolidBrush(Dot)) g.FillEllipse(db, tx, Height / 2f - 4, 8, 8);
      TextRenderer.DrawText(g, Text, Font, new Point(tx + 14, (Height - ts.Height) / 2), OsUi.Ink, tf);
      return;
    }
    Color c = hover ? OsUi.Mix(Fill, Color.White, 0.12f) : Fill;
    using (GraphicsPath p = OsUi.Round(new RectangleF(0, 0, Width - 1, Height - 1), Height / 2f))
    using (SolidBrush b = new SolidBrush(c)) { g.FillPath(b, p); }
    TextRenderer.DrawText(g, Text, Font, new Rectangle(0, 0, Width, Height), Fore, Fill, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
  }
}

public class IconBtn : Control {
  public string Kind;
  public bool Outline;
  public bool Hot;
  bool hover;
  public IconBtn(string kind) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    Kind = kind; Cursor = Cursors.Hand; BackColor = OsUi.Bg;
  }
  protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
  protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(BackColor);
    RectangleF r = new RectangleF(0.5f, 0.5f, Width - 2, Height - 2);
    if (Kind == "send") {
      RectangleF sr = new RectangleF(3, 3, Width - 7, Height - 7);
      using (GraphicsPath p = OsUi.Round(sr, 8)) using (SolidBrush b = new SolidBrush(hover ? OsUi.Mix(OsUi.Clay, Color.Black, 0.12f) : OsUi.Clay)) g.FillPath(b, p);
      using (Pen ap = new Pen(Color.White, 2f)) {
        ap.StartCap = LineCap.Round; ap.EndCap = LineCap.Round; ap.LineJoin = LineJoin.Round;
        float ccx = Width / 2f - 0.5f, ccy = Height / 2f - 0.5f;
        g.DrawLine(ap, ccx, ccy + 6, ccx, ccy - 6);
        g.DrawLines(ap, new PointF[] { new PointF(ccx - 5, ccy - 1), new PointF(ccx, ccy - 6), new PointF(ccx + 5, ccy - 1) });
      }
      return;
    }
    if (hover) { using (GraphicsPath p = OsUi.Round(r, 8)) using (SolidBrush b = new SolidBrush(OsUi.Hover())) g.FillPath(b, p); }
    if (Outline) { using (GraphicsPath p = OsUi.Round(r, 8)) using (Pen pn = new Pen(OsUi.Blue, 1)) g.DrawPath(pn, p); }
    float cx = Width / 2f, cy = Height / 2f;
    Color col = Kind == "stop" ? (Hot ? OsUi.Red : OsUi.Mute) : (Kind == "screen" || Kind == "gear" || Kind == "fx" || Kind == "min" || Kind == "expand" || Kind == "close") ? OsUi.Mute : OsUi.Ink;
    using (Pen pen = new Pen(col, 1.8f)) {
      pen.StartCap = LineCap.Round; pen.EndCap = LineCap.Round; pen.LineJoin = LineJoin.Round;
      if (Kind == "close") {
        g.DrawLine(pen, cx - 7, cy - 7, cx + 7, cy + 7);
        g.DrawLine(pen, cx + 7, cy - 7, cx - 7, cy + 7);
      } else if (Kind == "expand") {
        g.DrawLines(pen, new PointF[] { new PointF(cx + 1, cy - 7), new PointF(cx + 7, cy - 7), new PointF(cx + 7, cy - 1) });
        g.DrawLines(pen, new PointF[] { new PointF(cx - 1, cy + 7), new PointF(cx - 7, cy + 7), new PointF(cx - 7, cy + 1) });
      } else if (Kind == "min") {
        g.DrawLine(pen, cx - 7, cy + 1, cx + 7, cy + 1);
      } else if (Kind == "screen") {
        g.DrawRectangle(pen, cx - 8, cy - 7, 16, 11);
        g.DrawLine(pen, cx - 4, cy + 8, cx + 4, cy + 8);
        g.DrawLine(pen, cx, cy + 4, cx, cy + 8);
      } else if (Kind == "joke") {
        using (Pen jp = new Pen(OsUi.Yellow, 1.8f)) {
          g.DrawEllipse(jp, cx - 8, cy - 8, 16, 16);
          g.DrawArc(jp, cx - 4.5f, cy - 3, 9, 7, 20, 140);
          g.FillEllipse(Brushes.Gold, cx - 4, cy - 4, 2.4f, 2.4f);
          g.FillEllipse(Brushes.Gold, cx + 1.6f, cy - 4, 2.4f, 2.4f);
        }
      } else if (Kind == "cry") {
        using (Pen jp = new Pen(OsUi.Yellow, 1.8f)) {
          g.DrawEllipse(jp, cx - 8, cy - 8, 16, 16);
          g.DrawArc(jp, cx - 4.5f, cy + 1.5f, 9, 6, 200, 140);
          g.DrawArc(jp, cx - 5.5f, cy - 5, 4, 3, 200, 140); g.DrawArc(jp, cx + 1.5f, cy - 5, 4, 3, 200, 140);
        }
        using (SolidBrush tb = new SolidBrush(Color.FromArgb(79, 195, 247))) { g.FillEllipse(tb, cx - 5.5f, cy - 1.5f, 2.6f, 4.5f); g.FillEllipse(tb, cx + 3f, cy - 1.5f, 2.6f, 4.5f); }
      } else if (Kind == "stop") {
        g.DrawPolygon(pen, new PointF[] { new PointF(cx - 9, cy - 3), new PointF(cx - 5, cy - 3), new PointF(cx, cy - 7), new PointF(cx, cy + 7), new PointF(cx - 5, cy + 3), new PointF(cx - 9, cy + 3) });
        g.DrawLine(pen, cx + 3, cy - 3.5f, cx + 9, cy + 3.5f);
        g.DrawLine(pen, cx + 9, cy - 3.5f, cx + 3, cy + 3.5f);
      } else if (Kind == "fx") {
        g.DrawPolygon(pen, new PointF[] { new PointF(cx - 8, cy - 3), new PointF(cx - 4, cy - 3), new PointF(cx + 1, cy - 7), new PointF(cx + 1, cy + 7), new PointF(cx - 4, cy + 3), new PointF(cx - 8, cy + 3) });
        g.DrawArc(pen, cx - 1, cy - 4, 8, 8, -50, 100);
        g.DrawArc(pen, cx - 3, cy - 7.5f, 14, 15, -50, 100);
      } else if (Kind == "gif") {
        RectangleF gr = new RectangleF(cx - 10, cy - 7, 20, 14);
        using (GraphicsPath gp = OsUi.Round(gr, 3)) g.DrawPath(pen, gp);
        using (Font gf = new Font("Segoe UI", 6.5f, FontStyle.Bold)) using (SolidBrush gb = new SolidBrush(col)) {
          StringFormat sf = new StringFormat(); sf.Alignment = StringAlignment.Center; sf.LineAlignment = StringAlignment.Center;
          g.DrawString("GIF", gf, gb, new RectangleF(cx - 10, cy - 7, 20, 14.5f), sf);
        }
      } else if (Kind == "food" || Kind == "police" || Kind == "nod" || Kind == "lick" || Kind == "danger") {
        Image fi = Kind == "danger" ? OsUi.DangerIcon() : Kind == "nod" ? OsUi.NodIcon() : Kind == "lick" ? OsUi.LickIcon() : Kind == "police" ? OsUi.PoliceIcon() : OsUi.FoodIcon();
        if (fi != null) { g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.DrawImage(fi, new RectangleF(cx - 10, cy - 10, 20, 20)); }
      } else if (Kind == "india") {
        // small India flag
        RectangleF fr = new RectangleF(cx - 9, cy - 6.5f, 18, 13);
        using (GraphicsPath fp = OsUi.Round(fr, 2.5f)) {
          Region old = g.Clip; g.SetClip(fp);
          using (SolidBrush b1 = new SolidBrush(Color.FromArgb(255, 153, 51))) g.FillRectangle(b1, fr.X, fr.Y, fr.Width, fr.Height / 3f);
          g.FillRectangle(Brushes.White, fr.X, fr.Y + fr.Height / 3f, fr.Width, fr.Height / 3f);
          using (SolidBrush b3 = new SolidBrush(Color.FromArgb(19, 136, 8))) g.FillRectangle(b3, fr.X, fr.Y + 2 * fr.Height / 3f, fr.Width, fr.Height / 3f + 1);
          g.Clip = old;
          using (Pen cp = new Pen(Color.FromArgb(0, 0, 128), 1f)) g.DrawEllipse(cp, cx - 2, cy - 2, 4, 4);
        }
      } else if (Kind == "heart") {
        using (GraphicsPath hp = new GraphicsPath()) {
          hp.AddBezier(cx, cy + 7, cx - 3, cy + 4, cx - 9, cy, cx - 9, cy - 3);
          hp.AddBezier(cx - 9, cy - 3, cx - 9, cy - 8, cx - 2, cy - 9, cx, cy - 4);
          hp.AddBezier(cx, cy - 4, cx + 2, cy - 9, cx + 9, cy - 8, cx + 9, cy - 3);
          hp.AddBezier(cx + 9, cy - 3, cx + 9, cy, cx + 3, cy + 4, cx, cy + 7);
          hp.CloseFigure();
          using (SolidBrush hb = new SolidBrush(Color.FromArgb(232, 40, 72))) g.FillPath(hb, hp);
        }
      } else if (Kind == "cringe") {
        using (Pen jp = new Pen(OsUi.Yellow, 1.8f)) {
          g.DrawEllipse(jp, cx - 8, cy - 8, 16, 16);
          g.FillEllipse(Brushes.Gold, cx - 4.5f, cy - 4.5f, 2.4f, 2.4f); g.FillEllipse(Brushes.Gold, cx + 2.1f, cy - 4.5f, 2.4f, 2.4f);
        }
        using (Pen tp = new Pen(OsUi.Yellow, 1.2f)) {
          g.DrawRectangle(tp, cx - 5, cy + 0.5f, 10, 5);
          g.DrawLine(tp, cx - 5, cy + 3, cx + 5, cy + 3);
          g.DrawLine(tp, cx - 1.7f, cy + 0.5f, cx - 1.7f, cy + 5.5f); g.DrawLine(tp, cx + 1.7f, cy + 0.5f, cx + 1.7f, cy + 5.5f);
        }
      } else if (Kind == "angry") {
        using (SolidBrush rb = new SolidBrush(OsUi.Red)) g.FillEllipse(rb, cx - 8, cy - 8, 16, 16);
        using (Pen jp = new Pen(Color.White, 1.6f)) {
          jp.StartCap = LineCap.Round; jp.EndCap = LineCap.Round;
          g.DrawLine(jp, cx - 5, cy - 4.5f, cx - 1.5f, cy - 2.5f); g.DrawLine(jp, cx + 5, cy - 4.5f, cx + 1.5f, cy - 2.5f);
          g.DrawArc(jp, cx - 4, cy + 2.5f, 8, 5, 200, 140);
        }
      } else if (Kind == "own") {
        using (Pen op = new Pen(OsUi.Clay, 2f)) {
          op.StartCap = LineCap.Round; op.EndCap = LineCap.Round;
          using (GraphicsPath gp = OsUi.Round(new RectangleF(cx - 9, cy - 9, 18, 18), 5)) g.DrawPath(op, gp);
          g.DrawLine(op, cx - 4, cy, cx + 4, cy); g.DrawLine(op, cx, cy - 4, cx, cy + 4);
        }
      } else if (Kind == "gear") {
        g.DrawEllipse(pen, cx - 3, cy - 3, 6, 6);
        for (int i = 0; i < 8; i++) {
          double a = i * Math.PI / 4;
          g.DrawLine(pen, (float)(cx + Math.Cos(a) * 5.5), (float)(cy + Math.Sin(a) * 5.5), (float)(cx + Math.Cos(a) * 8), (float)(cy + Math.Sin(a) * 8));
        }
      } else {
        g.DrawPolygon(pen, new PointF[] { new PointF(cx - 8, cy), new PointF(cx + 8, cy - 7), new PointF(cx + 1, cy + 8), new PointF(cx - 1.5f, cy + 1.5f) });
      }
    }
  }
}

// snow mode: flakes fall over the messages and pile up on the bottom edge
public class SnowField {
  class Flake { public float X, Y, R, V, Amp, Ph, Rot, Spin; public int A; public bool Star; }
  public static bool On;
  static string FilePath() { return Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeSignal"), "snow.txt"); }
  public static void LoadSetting() { try { On = File.Exists(FilePath()) && File.ReadAllText(FilePath()).Trim() == "on"; } catch { On = false; } }
  public static void SaveSetting() { try { Directory.CreateDirectory(Path.GetDirectoryName(FilePath())); File.WriteAllText(FilePath(), On ? "on" : "off"); } catch { } }

  const int Step = 8;
  Random rnd = new Random();
  List<Flake> flakes = new List<Flake>();
  float[] pile = new float[0];
  int w, h, last;
  float time;

  float Rnd(float a, float b) { return a + (float)rnd.NextDouble() * (b - a); }
  Flake Make(bool anywhere) {
    Flake f = new Flake();
    float k = (float)Math.Pow(rnd.NextDouble(), 1.8); // many small ones, a few big ones
    f.R = 1.1f + 3.4f * k; f.V = 20f + 34f * k + Rnd(0f, 10f);
    f.Amp = Rnd(6f, 18f); f.Ph = Rnd(0f, 6.28f); f.Rot = Rnd(0f, 6.28f); f.Spin = Rnd(-0.7f, 0.7f);
    f.A = 120 + (int)(110 * k); f.Star = f.R > 2.9f;
    f.X = Rnd(0f, w); f.Y = anywhere ? Rnd(-10f, h) : -6f;
    return f;
  }
  float Cap(int i) { return 7f + 3.5f * (float)Math.Sin(i * 0.31) + 2f * (float)Math.Sin(i * 0.83 + 1.7); }
  public void Reset() { flakes.Clear(); pile = new float[0]; w = 0; h = 0; }
  public void Advance(int width, int height) {
    if (width < 20 || height < 20) return;
    int now = Environment.TickCount;
    float dt = Math.Min(0.1f, Math.Max(0f, unchecked(now - last) / 1000f)); last = now;
    if (width != w || height != h) {
      w = width; h = height; flakes.Clear();
      int n = Math.Min(170, Math.Max(24, w * h / 3000));
      for (int i = 0; i < n; i++) flakes.Add(Make(true));
      float[] np = new float[w / Step + 2];
      for (int i = 0; i < np.Length && i < pile.Length; i++) np[i] = pile[i];
      pile = np;
    }
    time += dt;
    for (int i = 0; i < flakes.Count; i++) {
      Flake f = flakes[i];
      f.Y += f.V * dt; f.Rot += f.Spin * dt;
      f.X += (float)Math.Cos(time * 0.8f + f.Ph) * f.Amp * 0.8f * dt;
      if (f.X < -8f) f.X = w + 6f; else if (f.X > w + 8f) f.X = -6f;
      int c = Math.Max(0, Math.Min(pile.Length - 1, (int)Math.Round(f.X / Step)));
      if (f.Y > h - pile[c]) {
        for (int d = -1; d <= 1; d++) {
          int q = c + d;
          if (q >= 0 && q < pile.Length) pile[q] = Math.Min(Cap(q), pile[q] + (d == 0 ? 0.5f : 0.3f) * f.R / 2f);
        }
        flakes[i] = Make(false);
      }
    }
  }
  public void Draw(Graphics g) {
    if (pile.Length < 2) return;
    g.SmoothingMode = SmoothingMode.AntiAlias;
    Color tint = OsUi.Light ? Color.FromArgb(142, 172, 208) : Color.White;
    foreach (Flake f in flakes) {
      Color c = Color.FromArgb(f.A, tint);
      if (f.Star) {
        using (Pen p = new Pen(c, 1.1f)) {
          for (int a = 0; a < 3; a++) {
            double t = f.Rot + a * Math.PI / 3;
            float dx = (float)Math.Cos(t) * f.R * 1.25f, dy = (float)Math.Sin(t) * f.R * 1.25f;
            g.DrawLine(p, f.X - dx, f.Y - dy, f.X + dx, f.Y + dy);
          }
        }
      } else {
        using (SolidBrush b = new SolidBrush(c)) g.FillEllipse(b, f.X - f.R, f.Y - f.R, f.R * 2f, f.R * 2f);
      }
    }
    PointF[] top = new PointF[pile.Length];
    for (int i = 0; i < pile.Length; i++) top[i] = new PointF(i * Step, h - pile[i] + 0.5f);
    using (GraphicsPath gp = new GraphicsPath()) {
      gp.AddCurve(top, 0.5f);
      gp.AddLine(top[top.Length - 1].X, h + 4f, 0f, h + 4f);
      gp.CloseFigure();
      using (SolidBrush b = new SolidBrush(OsUi.Light ? Color.FromArgb(235, 222, 233, 245) : Color.FromArgb(235, 236, 241, 247))) g.FillPath(b, gp);
    }
  }
}

public class ChatView : Control {
  public List<OsMsg> Items = new List<OsMsg>();
  public long SeenUpTo;
  public bool Loaded;
  int scroll;
  Font fBody = new Font("Segoe UI", 10.5f);
  Font fMeta = new Font("Segoe UI", 8.25f);
  Font fChip = new Font("Segoe UI Semibold", 9.5f);
  const TextFormatFlags WrapFlags = TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPadding;

  public ChatView() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw | ControlStyles.Selectable, true);
    BackColor = OsUi.Bg;
    // GIFs move: repaint when one of them has a new frame
    gifTimer = new System.Windows.Forms.Timer(); gifTimer.Interval = 70;
    bool clipOn = false;
    gifTimer.Tick += delegate {
      bool on = OsUi.ClipPlaying();
      if (on || clipOn) GifDirty = true;
      clipOn = on;
      if (GifDirty && Visible) { GifDirty = false; Invalidate(); }
    };
    gifTimer.Start();
    snowTimer = new System.Windows.Forms.Timer(); snowTimer.Interval = 40;
    snowTimer.Tick += delegate {
      Form f = FindForm();
      if (!Visible || f == null || f.WindowState == FormWindowState.Minimized) return;
      snow.Advance(Width, Height);
      snowTick = true; Invalidate(); snowTick = false;
    };
    ApplySnow();
  }
  // the messages are drawn once and kept, so moving the snow stays light for the PC
  SnowField snow = new SnowField();
  System.Windows.Forms.Timer snowTimer;
  bool snowTick, chatDirty = true;
  BufferedGraphicsContext chatCtx;
  BufferedGraphics chatBuf;
  Size chatBufSize;
  void DropChatBuf() {
    if (chatBuf != null) { chatBuf.Dispose(); chatBuf = null; }
    if (chatCtx != null) { chatCtx.Dispose(); chatCtx = null; }
  }
  public void ApplySnow() {
    snowTimer.Enabled = SnowField.On;
    if (!SnowField.On) { snow.Reset(); DropChatBuf(); }
    Invalidate();
  }
  protected override void OnInvalidated(InvalidateEventArgs e) { if (!snowTick) chatDirty = true; base.OnInvalidated(e); }
  protected override void OnPaint(PaintEventArgs e) {
    if (!SnowField.On || Width < 20 || Height < 20) { PaintChat(e.Graphics); return; }
    if (chatBuf == null || chatBufSize != Size) {
      DropChatBuf();
      chatCtx = new BufferedGraphicsContext(); chatCtx.MaximumBuffer = new Size(Width + 1, Height + 1);
      chatBuf = chatCtx.Allocate(e.Graphics, new Rectangle(0, 0, Width, Height));
      chatBufSize = Size; chatDirty = true;
    }
    if (chatDirty) { chatDirty = false; PaintChat(chatBuf.Graphics); }
    chatBuf.Render(e.Graphics);
    snow.Draw(e.Graphics);
  }
  public static void GifFrame(object o, EventArgs e) { GifDirty = true; }
  int MaxBubble() { return Math.Max(120, (int)(Width * 0.78)); }
  public OsApp App;
  List<KeyValuePair<Rectangle, OsMsg>> chipRects = new List<KeyValuePair<Rectangle, OsMsg>>();
  string ChipText(OsMsg m) {
    if (m.Type == "live") return m.Mine ? "You are sharing your screen" : m.Name + " is sharing the screen - click to watch";
    if (m.Type == "livestop") return m.Mine ? "You stopped sharing your screen" : m.Name + " stopped sharing the screen";
    return (m.Mine ? "You sent: " : "") + OsUi.KindLabel(m.Type) + (m.Text != "" ? " - " + m.Text : "");
  }
  Font fSerif = new Font("Georgia", 11f);
  Font MsgFont(OsMsg m) { return m.Mine ? fBody : fSerif; }
  Font fBodyU = new Font("Segoe UI", 10.5f, FontStyle.Underline);
  Font fSerifU = new Font("Georgia", 11f, FontStyle.Underline);
  List<KeyValuePair<Rectangle, OsMsg>> linkRects = new List<KeyValuePair<Rectangle, OsMsg>>();
  int MaxFor(OsMsg m) { return m.Mine ? MaxBubble() : Math.Max(120, Width - 20); }
  Size OwnPicSize(OsMsg m) {
    float k = Math.Min(1f, Math.Min(Math.Min(240, MaxBubble()) / (float)m.PicW, 300f / m.PicH));
    return new Size(Math.Max(70, (int)(m.PicW * k)), Math.Max(50, (int)(m.PicH * k)));
  }
  Size OwnTextSize(OsMsg m) { return TextRenderer.MeasureText(m.Say, MsgFont(m), new Size(MaxFor(m) - 28 - 32, int.MaxValue), WrapFlags); }
  static bool OwnEmo(OsMsg m) { return m.Type == "own" && OsUi.HasEmo(m.Emo); }
  Size BubbleSize(OsMsg m) {
    if (OwnEmo(m)) {
      if (m.Say == "") return new Size(72, 62);
      Size os = OwnTextSize(m);
      return new Size(Math.Min(MaxFor(m), os.Width + 28 + 32), Math.Max(os.Height, 24) + 18);
    }
    if (m.Type == "police" || m.Type == "danger") return new Size(56, 46); // only the emoji, no text
    if (m.Type == "nod" || m.Type == "lick") { // the word + the color emoji
      Size ns = TextRenderer.MeasureText(m.Type == "lick" ? OsUi.LickWord : OsUi.NodWord, MsgFont(m));
      return new Size(ns.Width + 28 + 28, Math.Max(ns.Height, 24) + 18);
    }
    Size s = TextRenderer.MeasureText(m.Text == "" ? " " : m.Text, MsgFont(m), new Size(MaxFor(m) - 28, int.MaxValue), WrapFlags);
    return new Size(Math.Min(MaxFor(m), s.Width + 28), s.Height + 18);
  }
  public string Peer = "";
  Font fVu = new Font("Segoe UI", 8.25f);
  Font fAv = new Font("Segoe UI Semibold", 6.5f);
  int LastSeenIndex() {
    int idx = -1;
    if (SeenUpTo <= 0) return -1;
    for (int i = 0; i < Items.Count; i++) { if (Items[i].Mine && Items[i].Time <= SeenUpTo) idx = i; }
    return idx;
  }
  Size JokeSize() { return JokeSize("joke"); }
  static Image PicFor(string type) { return type == "cry" ? OsUi.CryImage() : type == "angry" ? OsUi.AngryImage() : type == "cringe" ? OsUi.CringeImage() : type == "heart" ? OsUi.HeartImage() : type == "india" ? OsUi.IndiaImage() : type == "food" ? OsUi.FoodImage() : type == "police" ? OsUi.PoliceImage() : type == "danger" ? OsUi.DangerImage() : OsUi.JokeImage(); }
  Size JokeSize(string type) {
    Image im = PicFor(type);
    if (im == null) return new Size(0, 0);
    int w = Math.Min(type == "police" ? 240 : 180, MaxBubble());
    return new Size(w, w * im.Height / im.Width);
  }
  List<KeyValuePair<Rectangle, OsMsg>> shotRects = new List<KeyValuePair<Rectangle, OsMsg>>();
  List<KeyValuePair<Rectangle, OsMsg>> clipRects = new List<KeyValuePair<Rectangle, OsMsg>>();
  // a pasted picture carries its size in the text ("pic:800x600"), so it is shown in its own shape
  static bool IsPicture(OsMsg m) { return m.Type == "shot" && m.Text.StartsWith("pic:"); }
  Size ShotSize(OsMsg m) {
    if (!IsPicture(m)) return ShotSize();
    string[] q = m.Text.Substring(4).Split('x'); int pw, ph;
    if (q.Length != 2 || !int.TryParse(q[0], out pw) || !int.TryParse(q[1], out ph) || pw < 1 || ph < 1) return ShotSize();
    float k = Math.Min(1f, Math.Min(Math.Min(240, MaxBubble()) / (float)pw, 300f / ph));
    return new Size(Math.Max(70, (int)(pw * k)), Math.Max(50, (int)(ph * k)));
  }
  Size ShotSize() { int w = Math.Min(240, MaxBubble()); return new Size(w, w * 9 / 16); }
  Size GifSize() { int w = Math.Min(200, MaxBubble()); return new Size(w, 150); }
  // selecting messages to copy them: click a message (Ctrl+click on a link), then "Copy"
  List<string> selected = new List<string>();
  List<KeyValuePair<Rectangle, OsMsg>> msgRects = new List<KeyValuePair<Rectangle, OsMsg>>();
  Rectangle copyRect = Rectangle.Empty, clearRect = Rectangle.Empty;
  System.Windows.Forms.Timer gifTimer;
  public static volatile bool GifDirty;
  static string SelKey(OsMsg m) { return string.IsNullOrEmpty(m.Key) ? m.Time + "|" + m.Name + "|" + m.Text + "|" + m.Url : m.Key; }
  void ToggleSel(OsMsg m) { if (selected.Contains(SelKey(m))) selected.Remove(SelKey(m)); else selected.Add(SelKey(m)); Invalidate(); }
  public bool HasSelection() { return selected.Count > 0; }
  public void ClearSelection() { if (selected.Count > 0) { selected.Clear(); Invalidate(); } }
  public void CopySelection() {
    List<OsMsg> pick = new List<OsMsg>();
    foreach (OsMsg m in Items) if (selected.Contains(SelKey(m))) pick.Add(m);
    if (pick.Count == 0) return;
    StringBuilder sb = new StringBuilder();
    if (pick.Count == 1) sb.Append(MsgCopyText(pick[0]));
    else foreach (OsMsg m in pick) { if (sb.Length > 0) sb.Append("\r\n"); sb.Append((m.Mine ? "Me" : m.Name) + ": " + MsgCopyText(m)); }
    try { Clipboard.SetText(sb.ToString()); } catch { }
    selected.Clear(); Invalidate();
  }
  static string MsgCopyText(OsMsg m) { return (m.Type == "gif" || m.Type == "shot") && m.Url != "" ? m.Url : m.Text; }
  void CopyOne(OsMsg m) { try { string t = MsgCopyText(m); if (t != "") Clipboard.SetText(t); } catch { } }
  protected override void OnKeyDown(KeyEventArgs e) {
    base.OnKeyDown(e);
    if (e.Control && e.KeyCode == Keys.C && selected.Count > 0) { CopySelection(); e.Handled = true; }
  }
  void MsgMenu(OsMsg m, Point at) {
    ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
    cm.Items.Add(m.Type == "gif" ? "Copy GIF link" : "Copy message", null, delegate { CopyOne(m); });
    cm.Items.Add(selected.Contains(SelKey(m)) ? "Unselect" : "Select", null, delegate { ToggleSel(m); });
    if (m.Type == "own" && m.Snd != "" && App != null) cm.Items.Add("Play the sound", null, delegate { App.PlayOwn(m.Snd, m.SndExt); });
    if (selected.Count > 0) {
      cm.Items.Add("Copy " + selected.Count + " selected", null, delegate { CopySelection(); });
      cm.Items.Add("Clear selection", null, delegate { ClearSelection(); });
    }
    cm.Show(this, at);
  }
  protected override void OnMouseMove(MouseEventArgs e) {
    base.OnMouseMove(e);
    bool over = false;
    foreach (KeyValuePair<Rectangle, OsMsg> kv in shotRects) if (kv.Key.Contains(e.Location)) over = true;
    foreach (KeyValuePair<Rectangle, OsMsg> kv in chipRects) if (kv.Key.Contains(e.Location)) over = true;
    foreach (KeyValuePair<Rectangle, OsMsg> kv in linkRects) if (kv.Key.Contains(e.Location)) over = true;
    foreach (KeyValuePair<Rectangle, OsMsg> kv in msgRects) if (kv.Key.Contains(e.Location)) over = true;
    if (copyRect.Contains(e.Location) || clearRect.Contains(e.Location)) over = true;
    Cursor = over ? Cursors.Hand : Cursors.Default;
  }
  protected override void OnMouseClick(MouseEventArgs e) {
    base.OnMouseClick(e);
    Focus();
    if (e.Button == MouseButtons.Left && copyRect.Contains(e.Location)) { CopySelection(); return; }
    if (e.Button == MouseButtons.Left && clearRect.Contains(e.Location)) { ClearSelection(); return; }
    // Ctrl+click always selects; a plain click selects while a selection is going on
    if (e.Button == MouseButtons.Left && ((ModifierKeys & Keys.Control) != 0 || selected.Count > 0)) {
      foreach (KeyValuePair<Rectangle, OsMsg> kv in msgRects) if (kv.Key.Contains(e.Location)) { ToggleSel(kv.Value); return; }
    }
    foreach (KeyValuePair<Rectangle, OsMsg> kv in linkRects) {
      if (!kv.Key.Contains(e.Location)) continue;
      List<string> links = OsUi.Links(kv.Value.Text);
      if (links.Count == 0) return;
      if (e.Button == MouseButtons.Left && links.Count == 1) { OsUi.OpenLink(links[0]); return; }
      ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
      foreach (string u in links) {
        string link = u, shown = u.Length > 50 ? u.Substring(0, 47) + "..." : u;
        cm.Items.Add("Open " + shown, null, delegate { OsUi.OpenLink(link); });
        cm.Items.Add("Copy link", null, delegate { try { Clipboard.SetText(link); } catch { } });
      }
      cm.Items.Add("Copy message", null, delegate { try { Clipboard.SetText(kv.Value.Text); } catch { } });
      OsMsg lm = kv.Value;
      cm.Items.Add(selected.Contains(SelKey(lm)) ? "Unselect" : "Select", null, delegate { ToggleSel(lm); });
      cm.Show(this, e.Location);
      return;
    }
    if (e.Button == MouseButtons.Right) {
      foreach (KeyValuePair<Rectangle, OsMsg> kv in msgRects) if (kv.Key.Contains(e.Location)) { MsgMenu(kv.Value, e.Location); return; }
    }
    // click on the police video: play it, or stop it if it is playing
    foreach (KeyValuePair<Rectangle, OsMsg> kv in clipRects) {
      if (e.Button == MouseButtons.Left && kv.Key.Contains(e.Location) && App != null) {
        if (OsUi.ClipKey == kv.Value.Key && OsUi.ClipPlaying()) App.StopSounds(); else App.PlayPolice(kv.Value.Key);
        Invalidate(); return;
      }
    }
    foreach (KeyValuePair<Rectangle, OsMsg> kv in chipRects) {
      if (kv.Key.Contains(e.Location) && App != null) { App.OpenViewer(kv.Value.Name); return; }
    }
    foreach (KeyValuePair<Rectangle, OsMsg> kv in shotRects) {
      if (e.Button == MouseButtons.Left && kv.Key.Contains(e.Location) && kv.Value.Type == "gif") { OsUi.OpenLink(kv.Value.Url); return; }
      if (e.Button == MouseButtons.Left && kv.Key.Contains(e.Location) && kv.Value.Img != null) {
        try {
          string p = Path.Combine(Path.GetTempPath(), "OfficeSignal-" + Math.Abs(kv.Value.Key.GetHashCode()).ToString() + ".jpg");
          kv.Value.Img.Save(p, System.Drawing.Imaging.ImageFormat.Jpeg);
          System.Diagnostics.Process.Start(p);
        } catch { }
        return;
      }
    }
    // plain click on a message selects it (to copy it)
    if (e.Button == MouseButtons.Left) {
      foreach (KeyValuePair<Rectangle, OsMsg> kv in msgRects) if (kv.Key.Contains(e.Location)) { ToggleSel(kv.Value); return; }
    }
  }
  int ItemHeight(OsMsg m, bool vu) {
    if (m.Type == "gif") return GifSize().Height + 4 + 16 + 8 + (vu ? 18 : 0);
    if (m.Type == "shot") return ShotSize(m).Height + 4 + 16 + 8 + (vu ? 18 : 0);
    int h = OsUi.IsChip(m.Type) ? 30 + 4 + 16 + 12 : BubbleSize(m).Height + 4 + 16 + 8;
    if (OsUi.IsPic(m.Type)) h += JokeSize(m.Type).Height + 6;
    if (m.HasOwnPic) h += OwnPicSize(m).Height + 6;
    if (vu) h += 18;
    return h;
  }
  int ContentHeight() { int h = 14; int ls = LastSeenIndex(); for (int i = 0; i < Items.Count; i++) h += ItemHeight(Items[i], i == ls); return h + 6; }
  int MaxScroll() { return Math.Max(0, ContentHeight() - Height); }
  public void ScrollToEnd() { scroll = MaxScroll(); Invalidate(); }
  public void Add(OsMsg m) {
    bool atBottom = scroll >= MaxScroll() - 40;
    Items.Add(m);
    if (atBottom || m.Mine) scroll = MaxScroll();
    Invalidate();
  }
  public void UpdateTime(string key, long t) {
    foreach (OsMsg m in Items) { if (m.Key == key) { m.Time = t; Invalidate(); return; } }
  }
  protected override void OnResize(EventArgs e) { base.OnResize(e); scroll = Math.Min(scroll, MaxScroll()); }
  protected override void OnMouseWheel(MouseEventArgs e) {
    scroll -= e.Delta / 120 * 60;
    if (scroll < 0) scroll = 0;
    int mx = MaxScroll(); if (scroll > mx) scroll = mx;
    Invalidate();
  }
  void PaintChat(Graphics g) {
    g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(BackColor);
    if (Items.Count == 0) {
      TextRenderer.DrawText(g, Loaded ? "No messages yet.\nSay hello below." : "Loading...", fBody, new Rectangle(0, 0, Width, Height), OsUi.Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak);
      return;
    }
    int lastSeenMine = LastSeenIndex();
    shotRects.Clear(); clipRects.Clear(); chipRects.Clear(); linkRects.Clear(); msgRects.Clear();
    int y = 14 - scroll;
    for (int i = 0; i < Items.Count; i++) {
      OsMsg m = Items[i];
      int h = ItemHeight(m, i == lastSeenMine);
      if (y + h < 0 || y > Height) { y += h; continue; }
      string meta = (m.Mine ? "" : m.Name + " - ") + OsUi.Clock(m.Time);
      if (m.Type == "gif") {
        Size ss = GifSize();
        int sx = m.Mine ? Width - 14 - ss.Width : 14;
        Rectangle sr = new Rectangle(sx, y, ss.Width, ss.Height);
        using (GraphicsPath p = OsUi.Round(sr, 14)) {
          using (SolidBrush b = new SolidBrush(OsUi.Bubble)) g.FillPath(b, p);
          if (m.Img != null) {
            try { ImageAnimator.UpdateFrames(m.Img); } catch { }
            Region old = g.Clip; g.SetClip(p);
            float sc = Math.Min(ss.Width / (float)m.Img.Width, ss.Height / (float)m.Img.Height);
            int iw = (int)(m.Img.Width * sc), ih = (int)(m.Img.Height * sc);
            g.DrawImage(m.Img, new Rectangle(sx + (ss.Width - iw) / 2, y + (ss.Height - ih) / 2, iw, ih));
            g.Clip = old;
          } else {
            TextRenderer.DrawText(g, m.ImgFailed ? "GIF not available" : "Loading GIF...", fMeta, sr, OsUi.Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
          }
          if (selected.Contains(SelKey(m))) using (Pen sp = new Pen(OsUi.Blue, 2.5f)) g.DrawPath(sp, p);
        }
        shotRects.Add(new KeyValuePair<Rectangle, OsMsg>(sr, m));
        msgRects.Add(new KeyValuePair<Rectangle, OsMsg>(sr, m));
        TextRenderer.DrawText(g, meta + "  -  GIF", fMeta, new Rectangle(m.Mine ? 0 : sx + 6, y + ss.Height + 4, m.Mine ? Width - 20 : Width, 16), OsUi.Mute, m.Mine ? TextFormatFlags.Right : TextFormatFlags.Left);
      } else if (m.Type == "shot") {
        Size ss = ShotSize(m);
        int sx = m.Mine ? Width - 14 - ss.Width : 14;
        Rectangle sr = new Rectangle(sx, y, ss.Width, ss.Height);
        using (GraphicsPath p = OsUi.Round(sr, 14)) {
          using (SolidBrush b = new SolidBrush(OsUi.Bubble)) g.FillPath(b, p);
          if (m.Img != null) {
            Region old = g.Clip; g.SetClip(p);
            float sc = Math.Min(ss.Width / (float)m.Img.Width, ss.Height / (float)m.Img.Height);
            int iw = (int)(m.Img.Width * sc), ih = (int)(m.Img.Height * sc);
            g.DrawImage(m.Img, new Rectangle(sx + (ss.Width - iw) / 2, y + (ss.Height - ih) / 2, iw, ih));
            g.Clip = old;
          } else {
            string st = m.ImgFailed ? (IsPicture(m) ? "Picture expired" : "Screenshot expired") : "Loading...";
            TextRenderer.DrawText(g, st, fMeta, sr, OsUi.Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
          }
        }
        shotRects.Add(new KeyValuePair<Rectangle, OsMsg>(sr, m));
        TextRenderer.DrawText(g, meta + (IsPicture(m) ? "  -  Picture" : "  -  Screenshot"), fMeta, new Rectangle(m.Mine ? 0 : sx + 6, y + ss.Height + 4, m.Mine ? Width - 20 : Width, 16), OsUi.Mute, m.Mine ? TextFormatFlags.Right : TextFormatFlags.Left);
      } else if (OsUi.IsChip(m.Type)) {
        string t = ChipText(m);
        Size ts = TextRenderer.MeasureText(t, fChip);
        int w = Math.Min(Width - 40, ts.Width + 32);
        Rectangle r = new Rectangle((Width - w) / 2, y, w, 30);
        using (GraphicsPath p = OsUi.Round(r, 15)) using (SolidBrush b = new SolidBrush(OsUi.KindColor(m.Type))) g.FillPath(b, p);
        TextRenderer.DrawText(g, t, fChip, r, OsUi.KindText(m.Type), OsUi.KindColor(m.Type), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        if (m.Type == "live" && !m.Mine) chipRects.Add(new KeyValuePair<Rectangle, OsMsg>(r, m));
        TextRenderer.DrawText(g, meta, fMeta, new Rectangle(0, y + 34, Width, 16), OsUi.Mute, TextFormatFlags.HorizontalCenter);
      } else {
        int y0 = y;
        if (OsUi.IsPic(m.Type)) {
          Size js = JokeSize(m.Type);
          if (js.Width > 0) {
            int jx = m.Mine ? Width - 14 - js.Width : 14;
            using (GraphicsPath p = OsUi.Round(new Rectangle(jx, y, js.Width, js.Height), 16)) {
              Region old = g.Clip; g.SetClip(p);
              bool vid = m.Type == "police", vidOn = vid && OsUi.ClipKey == m.Key && OsUi.ClipPlaying();
              g.DrawImage(vidOn ? OsUi.ClipImage() : PicFor(m.Type), new Rectangle(jx, y, js.Width, js.Height)); g.Clip = old;
              if (vid && !vidOn) {
                // play button: click to watch (again)
                float px = jx + js.Width / 2f, py = y + js.Height / 2f;
                using (SolidBrush pb = new SolidBrush(Color.FromArgb(150, 0, 0, 0))) g.FillEllipse(pb, px - 22, py - 22, 44, 44);
                g.FillPolygon(Brushes.White, new PointF[] { new PointF(px - 7, py - 11), new PointF(px - 7, py + 11), new PointF(px + 12, py) });
              }
              if (vid) clipRects.Add(new KeyValuePair<Rectangle, OsMsg>(new Rectangle(jx, y, js.Width, js.Height), m));
            }
            y += js.Height + 6;
          }
        }
        if (m.HasOwnPic) {
          Size os = OwnPicSize(m);
          Rectangle or = new Rectangle(m.Mine ? Width - 14 - os.Width : 14, y, os.Width, os.Height);
          using (GraphicsPath p = OsUi.Round(or, 16)) {
            using (SolidBrush b = new SolidBrush(OsUi.Bubble)) g.FillPath(b, p);
            if (m.Img != null) { Region old = g.Clip; g.SetClip(p); g.DrawImage(m.Img, or); g.Clip = old; }
            else TextRenderer.DrawText(g, m.ImgFailed ? "Picture expired" : "Loading...", fMeta, or, OsUi.Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
          }
          shotRects.Add(new KeyValuePair<Rectangle, OsMsg>(or, m));
          y += os.Height + 6;
        }
        Size bs = BubbleSize(m);
        int x = m.Mine ? Width - 14 - bs.Width : 0;
        Rectangle r = new Rectangle(x, y, bs.Width, bs.Height);
        Color fill = m.Mine ? OsUi.Bubble : BackColor;
        if (m.Mine) { using (GraphicsPath p = OsUi.Round(r, Math.Min(16, bs.Height / 2f))) using (SolidBrush b = new SolidBrush(fill)) g.FillPath(b, p); }
        bool hasLink = OsUi.Links(m.Text).Count > 0;
        Font mf = hasLink ? (m.Mine ? fBodyU : fSerifU) : MsgFont(m);
        if (OsUi.EmojiFor(m.Type) != null) g.DrawImage(OsUi.EmojiFor(m.Type), new Rectangle(x + 14, y + 9, 28, 28));
        else if (OwnEmo(m)) {
          if (m.Say == "") OsUi.DrawEmo(g, m.Emo, new Rectangle(x + 14, y + 9, 44, 44));
          else {
            TextRenderer.DrawText(g, m.Say, MsgFont(m), new Rectangle(x + 14, y + 9, bs.Width - 60, bs.Height - 18), OsUi.Ink, fill, WrapFlags);
            OsUi.DrawEmo(g, m.Emo, new Rectangle(x + bs.Width - 14 - 24, y + (bs.Height - 24) / 2, 24, 24));
          }
        }
        else if (m.Type == "nod" && OsUi.NodIcon() != null) {
          TextRenderer.DrawText(g, OsUi.NodWord, mf, new Rectangle(x + 14, y + 9, bs.Width - 56, bs.Height - 18), OsUi.Ink, fill, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
          g.DrawImage(OsUi.NodIcon(), new Rectangle(x + bs.Width - 14 - 24, y + (bs.Height - 24) / 2, 24, 24));
        }
        else if (m.Type == "lick" && OsUi.LickIcon() != null) {
          TextRenderer.DrawText(g, OsUi.LickWord, mf, new Rectangle(x + 14, y + 9, bs.Width - 56, bs.Height - 18), OsUi.Ink, fill, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
          g.DrawImage(OsUi.LickIcon(), new Rectangle(x + bs.Width - 14 - 24, y + (bs.Height - 24) / 2, 24, 24));
        }
        else TextRenderer.DrawText(g, m.Text, mf, new Rectangle(x + 14, y + 9, bs.Width - 28, bs.Height - 18), hasLink ? OsUi.Blue : OsUi.Ink, fill, WrapFlags);
        if (hasLink) linkRects.Add(new KeyValuePair<Rectangle, OsMsg>(r, m));
        msgRects.Add(new KeyValuePair<Rectangle, OsMsg>(r, m));
        if (selected.Contains(SelKey(m))) using (GraphicsPath sp = OsUi.Round(new Rectangle(r.X + 1, r.Y + 1, r.Width - 2, r.Height - 2), Math.Min(16, bs.Height / 2f))) using (Pen pn = new Pen(OsUi.Blue, 2.5f)) g.DrawPath(pn, sp);
        TextRenderer.DrawText(g, meta, fMeta, new Rectangle(m.Mine ? 0 : x + 6, y + bs.Height + 4, m.Mine ? Width - 20 : Width, 16), OsUi.Mute, m.Mine ? TextFormatFlags.Right : TextFormatFlags.Left);
        y = y0;
      }
      if (i == lastSeenMine) {
        int vy = y + h - 18 - (OsUi.IsChip(m.Type) ? 10 : 6);
        Size vs = TextRenderer.MeasureText("Vu", fVu);
        int vx = OsUi.IsChip(m.Type) ? (Width + 18 - vs.Width) / 2 : Width - 20 - vs.Width;
        TextRenderer.DrawText(g, "Vu", fVu, new Point(vx, vy), OsUi.Mute);
        if (Peer != "") OsUi.DrawAvatar(g, Peer, new RectangleF(vx - 18, vy + 1, 14, 14), Color.Empty, fAv);
      }
      y += h;
    }
    int ch = ContentHeight();
    if (ch > Height) {
      int th = Math.Max(30, Height * Height / ch);
      int ty = (int)((Height - th) * (scroll / (float)Math.Max(1, ch - Height)));
      using (GraphicsPath p = OsUi.Round(new Rectangle(Width - 7, ty + 2, 4, th - 4), 2)) using (SolidBrush b = new SolidBrush(OsUi.Line)) g.FillPath(b, p);
    }
    copyRect = Rectangle.Empty; clearRect = Rectangle.Empty;
    if (selected.Count > 0) {
      string ct = "Copy " + selected.Count + (selected.Count == 1 ? " message" : " messages");
      Size cs = TextRenderer.MeasureText(ct, fChip);
      int bw = cs.Width + 28, xw = 34, gap = 6, tot = bw + gap + xw;
      copyRect = new Rectangle((Width - tot) / 2, Height - 44, bw, 32);
      clearRect = new Rectangle(copyRect.Right + gap, Height - 44, xw, 32);
      using (GraphicsPath p = OsUi.Round(copyRect, 16)) using (SolidBrush b = new SolidBrush(OsUi.Blue)) g.FillPath(b, p);
      TextRenderer.DrawText(g, ct, fChip, copyRect, Color.White, OsUi.Blue, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
      using (GraphicsPath p = OsUi.Round(clearRect, 16)) using (SolidBrush b = new SolidBrush(OsUi.Box)) g.FillPath(b, p);
      TextRenderer.DrawText(g, "X", fChip, clearRect, OsUi.Ink, OsUi.Box, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
  }
}

public class ConfirmForm : Form {
  public ConfirmForm() : this("Send emergency?", "Your colleague's Messages bar will blink red.", "Send emergency", OsUi.Red) { }
  public ConfirmForm(string title, string sub, string yesText, Color yesColor) {
    FormBorderStyle = FormBorderStyle.None; StartPosition = FormStartPosition.CenterParent; ShowInTaskbar = false;
    BackColor = Color.Black; Size = new Size(320, 190); TopMost = true;
    Region = new Region(OsUi.Round(new RectangleF(0, 0, 320, 190), 16));
    Label t = new Label(); t.Text = title; t.ForeColor = OsUi.Ink; t.Font = new Font("Segoe UI Semibold", 13f); t.AutoSize = false; t.TextAlign = ContentAlignment.MiddleCenter; t.Bounds = new Rectangle(0, 18, 320, 30);
    Label s = new Label(); s.Text = sub; s.ForeColor = OsUi.Mute; s.Font = new Font("Segoe UI", 9.5f); s.AutoSize = false; s.TextAlign = ContentAlignment.MiddleCenter; s.Bounds = new Rectangle(10, 50, 300, 22);
    RoundBtn yes = new RoundBtn(yesText, yesColor, Color.White); yes.BackColor = Color.Black; yes.Bounds = new Rectangle(24, 84, 272, 40);
    RoundBtn no = new RoundBtn("Cancel", Color.FromArgb(32, 35, 39), OsUi.Ink); no.BackColor = Color.Black; no.Bounds = new Rectangle(24, 132, 272, 40);
    yes.Click += delegate { DialogResult = DialogResult.Yes; Close(); };
    no.Click += delegate { DialogResult = DialogResult.No; Close(); };
    Controls.Add(t); Controls.Add(s); Controls.Add(yes); Controls.Add(no);
    KeyPreview = true;
    KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Escape) { DialogResult = DialogResult.No; Close(); } };
  }
}

public class Header : Control {
  ChatForm form;
  public IconBtn Expand, Close, Min, Gear, Fx, Stop;
  Font fTitle = new Font("Segoe UI Semibold", 14f);
  Font fSub = new Font("Segoe UI", 9f);
  public Header(ChatForm f) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    form = f; BackColor = OsUi.Bg;
    Gear = new IconBtn("gear"); Min = new IconBtn("min"); Expand = new IconBtn("expand"); Close = new IconBtn("close"); Fx = new IconBtn("fx"); Controls.Add(Fx); Stop = new IconBtn("stop"); Controls.Add(Stop);
    Controls.Add(Gear); Controls.Add(Min); Controls.Add(Expand); Controls.Add(Close);
  }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    Close.Bounds = new Rectangle(Width - 50, 16, 38, 38);
    Expand.Bounds = new Rectangle(Width - 94, 16, 38, 38);
    Min.Bounds = new Rectangle(Width - 138, 16, 38, 38);
    Gear.Bounds = new Rectangle(Width - 182, 16, 38, 38);
    Fx.Bounds = new Rectangle(Width - 226, 16, 38, 38);
    Stop.Bounds = new Rectangle(Width - 270, 16, 38, 38);
  }
  protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left) OsNative.Drag(form); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(BackColor);
    TextRenderer.DrawText(g, "Messages", fTitle, new Point(16, 10), OsUi.Ink);
    bool on = form.App.AnyConnected();
    using (SolidBrush b = new SolidBrush(on ? OsUi.Green : OsUi.Mute)) g.FillEllipse(b, 19, 45, 8, 8);
    TextRenderer.DrawText(g, form.App.StatusText(), fSub, new Rectangle(32, 41, Math.Max(40, Width - 270 - 36), 18), OsUi.Mute, TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
    using (Pen p = new Pen(OsUi.Line)) g.DrawLine(p, 0, Height - 1, Width, Height - 1);
  }
}

public class ChatForm : Form {
  public OsApp App;
  public ChatView View;
  public Header Head;
  Panel sig, bottom;
  RoundBtn bRed, bYel, bGrn;
  EditBox input;
  IconBtn sendBtn, jokeBtn, shotBtn, cryBtn, angryBtn, cringeBtn, heartBtn, gifBtn, indiaBtn, foodBtn, policeBtn, nodBtn, dangerBtn, lickBtn, ownBtn;
  public bool Quitting;
  bool wide;
  SettingsView settings;
  FxView fxPage;
  GifView gifPage;
  CreateView createPage;

  public ChatForm(OsApp app) {
    App = app;
    Text = "Messages"; Icon = app.AppIcon;
    FormBorderStyle = FormBorderStyle.None; StartPosition = FormStartPosition.Manual;
    BackColor = OsUi.Line; ShowInTaskbar = true; KeyPreview = true;
    Size = new Size(440, 680);
    Place();
    Head = new Header(this);
    sig = new Panel(); sig.BackColor = OsUi.Bg;
    sig.Paint += delegate(object o, PaintEventArgs e) { using (Pen p = new Pen(OsUi.Line)) e.Graphics.DrawLine(p, 0, sig.Height - 1, sig.Width, sig.Height - 1); };
    bRed = new RoundBtn("Emergency", OsUi.Red, Color.White); bRed.Dot = OsUi.Red;
    bYel = new RoundBtn("Come", OsUi.Yellow, OsUi.DarkText); bYel.Dot = Color.FromArgb(230, 180, 0);
    bGrn = new RoundBtn("Call off", OsUi.Green, Color.White); bGrn.Dot = OsUi.Green;
    bRed.Font = bYel.Font = bGrn.Font = new Font("Segoe UI", 10f);
    sig.Controls.Add(bRed); sig.Controls.Add(bYel); sig.Controls.Add(bGrn);
    sig.Resize += delegate { LayoutSignals(); };
    View = new ChatView(); View.App = app;
    bottom = new Panel(); bottom.BackColor = OsUi.Bg;
    bottom.Paint += delegate(object o, PaintEventArgs e) {
      Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
      using (GraphicsPath gp = OsUi.Round(new RectangleF(12, 50, bottom.Width - 24, 52), 18))
      using (GraphicsPath ep = OsUi.Round(new RectangleF(12, 8, bottom.Width - 24, 36), 18)) {
        using (SolidBrush b = new SolidBrush(OsUi.Box)) { g.FillPath(b, gp); g.FillPath(b, ep); }
        using (Pen p = new Pen(OsUi.Line, 1f)) { g.DrawPath(p, gp); g.DrawPath(p, ep); }
      }
    };
    input = new EditBox(); input.BorderStyle = BorderStyle.None; input.BackColor = OsUi.Box; input.ForeColor = OsUi.Ink; input.Font = new Font("Segoe UI", 11f);
    input.MaxLength = 2000;
    input.PastePicture = PastePictures;
    sendBtn = new IconBtn("send"); sendBtn.BackColor = OsUi.Box;
    jokeBtn = new IconBtn("joke"); jokeBtn.BackColor = OsUi.Box;
    cryBtn = new IconBtn("cry"); cryBtn.BackColor = OsUi.Box; bottom.Controls.Add(cryBtn);
    cryBtn.Click += delegate { App.Send(OsUi.CryText, "cry"); App.PlayCry(); FocusInput(); };
    angryBtn = new IconBtn("angry"); angryBtn.BackColor = OsUi.Box; bottom.Controls.Add(angryBtn);
    angryBtn.Click += delegate { App.Send(OsUi.AngryText, "angry"); App.PlayAngry(); FocusInput(); };
    cringeBtn = new IconBtn("cringe"); cringeBtn.BackColor = OsUi.Box; bottom.Controls.Add(cringeBtn);
    cringeBtn.Click += delegate { App.Send(OsUi.CringeText, "cringe"); App.PlayCringe(); FocusInput(); };
    heartBtn = new IconBtn("heart"); heartBtn.BackColor = OsUi.Box; bottom.Controls.Add(heartBtn);
    heartBtn.Click += delegate { App.Send(OsUi.HeartText, "heart"); App.PlayHeart(); FocusInput(); };
    gifBtn = new IconBtn("gif"); gifBtn.BackColor = OsUi.Box; bottom.Controls.Add(gifBtn);
    gifBtn.Click += delegate { gifPage.Open(); };
    indiaBtn = new IconBtn("india"); indiaBtn.BackColor = OsUi.Box; bottom.Controls.Add(indiaBtn);
    indiaBtn.Click += delegate { App.Send(OsUi.IndiaText, "india"); App.PlayIndia(); FocusInput(); };
    foodBtn = new IconBtn("food"); foodBtn.BackColor = OsUi.Box; bottom.Controls.Add(foodBtn);
    foodBtn.Click += delegate { App.Send(OsUi.FoodText, "food"); App.PlayFood(); FocusInput(); };
    nodBtn = new IconBtn("nod"); nodBtn.BackColor = OsUi.Box; bottom.Controls.Add(nodBtn);
    nodBtn.Click += delegate { App.Send(OsUi.NodText, "nod"); App.PlayNod(); FocusInput(); };
    lickBtn = new IconBtn("lick"); lickBtn.BackColor = OsUi.Box; bottom.Controls.Add(lickBtn);
    lickBtn.Click += delegate { App.Send(OsUi.LickText, "lick"); App.PlayLick(); FocusInput(); };
    dangerBtn = new IconBtn("danger"); dangerBtn.BackColor = OsUi.Box; bottom.Controls.Add(dangerBtn);
    dangerBtn.Click += delegate { App.Send(OsUi.DangerText, "danger"); App.PlayDanger(); FocusInput(); };
    ownBtn = new IconBtn("own"); ownBtn.BackColor = OsUi.Box; bottom.Controls.Add(ownBtn);
    ownBtn.Click += delegate { createPage.Open(); };
    policeBtn = new IconBtn("police"); policeBtn.BackColor = OsUi.Box; bottom.Controls.Add(policeBtn);
    policeBtn.Click += delegate {
      App.Send(OsUi.PoliceText, "police");
      if (View.Items.Count > 0) App.PlayPolice(View.Items[View.Items.Count - 1].Key);
      FocusInput();
    };
    shotBtn = new IconBtn("screen"); shotBtn.BackColor = OsUi.Box;
    bottom.Controls.Add(input); bottom.Controls.Add(sendBtn); bottom.Controls.Add(jokeBtn); bottom.Controls.Add(shotBtn);
    shotBtn.Click += delegate {
      ContextMenuStrip cm = new ContextMenuStrip();
      cm.Font = new Font("Segoe UI", 10f);
      if (App.Sharing) cm.Items.Add("Stop sharing my screen", null, delegate { App.StopShare(); });
      else cm.Items.Add("Share my screen (live)", null, delegate { StartLive(); });
      cm.Items.Add("Send a screenshot", null, delegate { SendScreenshot(); });
      cm.Show(shotBtn, new Point(0, -cm.PreferredSize.Height));
    };
    jokeBtn.Click += delegate { App.Send(OsUi.JokeText, "joke"); App.PlayJoke(); FocusInput(); };
    bottom.Resize += delegate { LayoutBottom(); };
    Controls.Add(Head); Controls.Add(sig); Controls.Add(View); Controls.Add(bottom);

    Head.Close.Click += delegate { Hide(); };
    Head.Min.Click += delegate { WindowState = FormWindowState.Minimized; };
    Head.Expand.Click += delegate { wide = !wide; Size = wide ? new Size(760, 820) : new Size(440, 680); Place(); };
    sendBtn.Click += delegate { SendInput(); };
    input.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; SendInput(); } };
    bRed.Click += delegate { Signal("red"); };
    bYel.Click += delegate { Signal("yellow"); };
    bGrn.Click += delegate { Signal("green"); };
    KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyData == (Keys.Control | Keys.V) && View.Focused) { e.SuppressKeyPress = true; PastePictures(); } };
    KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Escape) { if (createPage.Visible) createPage.Back(); else if (settings.Visible) settings.Visible = false; else if (fxPage.Visible) fxPage.Visible = false; else if (gifPage.Visible) gifPage.Visible = false; else if (View.HasSelection()) View.ClearSelection(); else Hide(); } };
    KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyData == (Keys.Control | Keys.V) && createPage.Visible && createPage.PasteFiles()) e.SuppressKeyPress = true; };
    settings = new SettingsView(this); settings.Visible = false;
    Controls.Add(settings);
    Head.Gear.Click += delegate { settings.Open(); };
    fxPage = new FxView(this); fxPage.Visible = false;
    gifPage = new GifView(this); gifPage.Visible = false; Controls.Add(gifPage);
    Controls.Add(fxPage);
    createPage = new CreateView(this); createPage.Visible = false; Controls.Add(createPage);
    Head.Fx.Click += delegate { fxPage.Open(); };
    Head.Stop.Click += delegate { App.StopSounds(); };
    // the stop button turns red while a sound is playing
    System.Windows.Forms.Timer stopTimer = new System.Windows.Forms.Timer(); stopTimer.Interval = 300;
    stopTimer.Tick += delegate { bool on = App.SoundPlaying(); if (Head.Stop.Hot != on) { Head.Stop.Hot = on; Head.Stop.Invalidate(); } };
    stopTimer.Start();
    DoLayout(); LayoutSignals(); LayoutBottom();
  }
  protected override CreateParams CreateParams {
    get { CreateParams cp = base.CreateParams; cp.ClassStyle |= 0x20000; cp.Style |= 0x20000; return cp; }
  }
  protected override void OnHandleCreated(EventArgs e) {
    base.OnHandleCreated(e);
    try { OsNative.SendMessage(input.Handle, 0x1501, (IntPtr)1, "Reply..."); } catch { }
  }
  protected override void OnFormClosing(FormClosingEventArgs e) {
    if (!Quitting && e.CloseReason == CloseReason.UserClosing) { e.Cancel = true; Hide(); return; }
    base.OnFormClosing(e);
  }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    DoLayout();
  }
  void DoLayout() {
    if (WindowState == FormWindowState.Minimized || Width < 50) return;
    Region = new Region(OsUi.Round(new RectangleF(0, 0, Width, Height), 14));
    int w = Width - 2, h = Height - 2;
    if (Head == null || sig == null || View == null || bottom == null) return;
    Head.Bounds = new Rectangle(1, 1, w, 70);
    sig.Bounds = new Rectangle(1, 71, w, 68);
    bottom.Bounds = new Rectangle(1, h + 1 - 112, w, 112);
    View.Bounds = new Rectangle(1, 139, w, h - 138 - 112);
    if (settings != null) settings.Bounds = new Rectangle(1, 1, w, h);
    if (fxPage != null) fxPage.Bounds = new Rectangle(1, 1, w, h);
    if (gifPage != null) gifPage.Bounds = new Rectangle(1, 1, w, h);
    if (createPage != null) createPage.Bounds = new Rectangle(1, 1, w, h);
  }
  public void ApplyTheme() {
    BackColor = OsUi.Line;
    foreach (Control c in new Control[] { Head, sig, View, bottom, Head.Gear, Head.Fx, Head.Stop, Head.Min, Head.Expand, Head.Close, bRed, bYel, bGrn }) { c.BackColor = OsUi.Bg; c.Invalidate(); }
    input.BackColor = OsUi.Box; input.ForeColor = OsUi.Ink; sendBtn.BackColor = OsUi.Box; sendBtn.Invalidate(); jokeBtn.BackColor = OsUi.Box; jokeBtn.Invalidate(); cryBtn.BackColor = OsUi.Box; cryBtn.Invalidate(); angryBtn.BackColor = OsUi.Box; angryBtn.Invalidate(); cringeBtn.BackColor = OsUi.Box; cringeBtn.Invalidate(); heartBtn.BackColor = OsUi.Box; heartBtn.Invalidate(); gifBtn.BackColor = OsUi.Box; gifBtn.Invalidate(); indiaBtn.BackColor = OsUi.Box; indiaBtn.Invalidate(); foodBtn.BackColor = OsUi.Box; foodBtn.Invalidate(); policeBtn.BackColor = OsUi.Box; policeBtn.Invalidate(); dangerBtn.BackColor = OsUi.Box; dangerBtn.Invalidate(); nodBtn.BackColor = OsUi.Box; nodBtn.Invalidate(); lickBtn.BackColor = OsUi.Box; lickBtn.Invalidate(); ownBtn.BackColor = OsUi.Box; ownBtn.Invalidate(); shotBtn.BackColor = OsUi.Box; shotBtn.Invalidate();
    settings.ApplyTheme();
    fxPage.ApplyTheme();
    gifPage.ApplyTheme();
    createPage.ApplyTheme();
    Invalidate(true);
  }
  void LayoutSignals() {
    int gap = 8, pad = 12, bw = (sig.Width - pad * 2 - gap * 2) / 3;
    bRed.Bounds = new Rectangle(pad, 12, bw, 44);
    bYel.Bounds = new Rectangle(pad + bw + gap, 12, bw, 44);
    bGrn.Bounds = new Rectangle(pad + (bw + gap) * 2, 12, bw, 44);
  }
  void LayoutBottom() {
    int boxW = bottom.Width - 24;
    // top bar: all the emoji buttons, spread evenly
    IconBtn[] em = new IconBtn[] { jokeBtn, cryBtn, angryBtn, cringeBtn, heartBtn, indiaBtn, foodBtn, policeBtn, nodBtn, lickBtn, dangerBtn, ownBtn };
    int step = Math.Min(54, (boxW - 16) / em.Length);
    int ex = 12 + (boxW - step * em.Length) / 2;
    for (int i = 0; i < em.Length; i++) em[i].Bounds = new Rectangle(ex + i * step + (step - 32) / 2, 11, 32, 30);
    // under it: the text box, screen, GIF and send
    input.Bounds = new Rectangle(28, 52 + (48 - input.PreferredHeight) / 2, boxW - 16 - 116, input.PreferredHeight);
    shotBtn.Bounds = new Rectangle(12 + boxW - 110, 61, 30, 30);
    gifBtn.Bounds = new Rectangle(12 + boxW - 78, 61, 30, 30);
    sendBtn.Bounds = new Rectangle(12 + boxW - 44, 58, 36, 36);
  }
  public void Place() {
    Rectangle wa = Screen.PrimaryScreen.WorkingArea;
    Location = new Point(wa.Right - Width - 16, wa.Bottom - Height - 16);
  }
  public void FxChanged() { if (fxPage != null && fxPage.Visible) fxPage.Rebuild(); }
  public void FocusInput() { try { input.Focus(); } catch { } }
  void StartLive() {
    using (ConfirmForm c = new ConfirmForm("Share your screen?", "Your colleague sees your screen (every 5 s) until you press Stop.", "Share screen", OsUi.Blue)) {
      if (c.ShowDialog(this) != DialogResult.Yes) return;
    }
    App.StartShare();
  }
  void SendScreenshot() {
    using (ConfirmForm c = new ConfirmForm("Send a screenshot?", "A picture of your whole screen goes to your colleague.", "Send screenshot", OsUi.Blue)) {
      if (c.ShowDialog(this) != DialogResult.Yes) return;
    }
    bool pillWas = App.Pill.Visible;
    Hide(); App.Pill.Hide();
    Application.DoEvents(); Thread.Sleep(350);
    Bitmap shot = null;
    shot = OsApp.CaptureScreen();
    Show(); Activate();
    if (shot != null) App.SendShot(shot);
  }
  // Ctrl+V: send the pictures copied from the web, a screenshot or picture files
  bool PastePictures() {
    List<Bitmap> pics = new List<Bitmap>();
    try {
      if (Clipboard.ContainsFileDropList()) {
        foreach (string f in Clipboard.GetFileDropList()) {
          if (pics.Count >= 10) break;
          string x = Path.GetExtension(f).ToLowerInvariant();
          if (x != ".jpg" && x != ".jpeg" && x != ".jfif" && x != ".png" && x != ".bmp" && x != ".gif") continue;
          try { using (MemoryStream ms = new MemoryStream(File.ReadAllBytes(f))) using (Image im = Image.FromStream(ms)) pics.Add(OsApp.FitPicture(im)); } catch { }
        }
      } else if (!Clipboard.ContainsText()) {
        // the PNG copy keeps see-through parts right, use it when there is one
        MemoryStream png = null;
        try { png = Clipboard.GetData("PNG") as MemoryStream; } catch { }
        if (png != null) { try { using (Image im = Image.FromStream(png)) pics.Add(OsApp.FitPicture(im)); } catch { } }
        if (pics.Count == 0 && Clipboard.ContainsImage()) { using (Image im = Clipboard.GetImage()) if (im != null) pics.Add(OsApp.FitPicture(im)); }
      }
    } catch { }
    if (pics.Count == 0) return false;
    bool one = pics.Count == 1;
    using (ConfirmForm c = new ConfirmForm(one ? "Send this picture?" : "Send " + pics.Count + " pictures?", "Press Enter to send, Esc to cancel.", one ? "Send picture" : "Send pictures", OsUi.Blue)) {
      c.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; c.DialogResult = DialogResult.Yes; } };
      if (c.ShowDialog(this) == DialogResult.Yes) { foreach (Bitmap b in pics) App.SendPicture(b); }
    }
    foreach (Bitmap b in pics) b.Dispose();
    FocusInput();
    return true;
  }
  void SendInput() {
    string t = input.Text.Trim();
    if (t == "") return;
    input.Text = "";
    App.Send(t, null);
  }
  void Signal(string kind) {
    if (kind == "red") {
      using (ConfirmForm c = new ConfirmForm()) { if (c.ShowDialog(this) != DialogResult.Yes) return; }
    }
    string note = input.Text.Trim(); input.Text = "";
    App.Send(note, kind);
  }
}

// GIF page: trending GIFs + search (GIPHY), click one to send it
public class GifView : Control {
  ChatForm form;
  IconBtn close;
  Panel searchBox, keyPanel;
  TextBox search, keyBox;
  FlowLayoutPanel grid;
  Label status, powered;
  System.Windows.Forms.Timer typeTimer;
  int reqId;
  Font fTitle = new Font("Segoe UI Semibold", 14f);
  Font fSub = new Font("Segoe UI", 9f);
  public GifView(ChatForm f) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    form = f; BackColor = OsUi.Bg;
    close = new IconBtn("close"); Controls.Add(close);
    close.Click += delegate { Visible = false; form.FocusInput(); };
    searchBox = new Panel(); searchBox.BackColor = OsUi.Box; Controls.Add(searchBox);
    search = new EditBox(); search.BorderStyle = BorderStyle.None; search.Font = new Font("Segoe UI", 11f); search.BackColor = OsUi.Box; search.ForeColor = OsUi.Ink;
    searchBox.Controls.Add(search);
    searchBox.Paint += delegate(object o, PaintEventArgs e) {
      e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
      if (search.Text == "" && !search.Focused) TextRenderer.DrawText(e.Graphics, "Search GIFs (ex: mbrok, haha, merci...)", search.Font, new Point(12, 9), OsUi.Mute);
    };
    search.TextChanged += delegate { typeTimer.Stop(); typeTimer.Start(); };
    search.GotFocus += delegate { searchBox.Invalidate(); };
    search.LostFocus += delegate { searchBox.Invalidate(); };
    search.KeyDown += delegate(object o, KeyEventArgs e) {
      if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; typeTimer.Stop(); Load(search.Text); }
      if (e.KeyCode == Keys.Escape) { e.SuppressKeyPress = true; Visible = false; form.FocusInput(); }
    };
    typeTimer = new System.Windows.Forms.Timer(); typeTimer.Interval = 600;
    typeTimer.Tick += delegate { typeTimer.Stop(); Load(search.Text); };
    grid = new FlowLayoutPanel(); grid.AutoScroll = true; grid.BackColor = OsUi.Bg; grid.WrapContents = true; Controls.Add(grid);
    status = new Label(); status.Font = fSub; status.ForeColor = OsUi.Mute; status.BackColor = OsUi.Bg; status.AutoSize = false; status.TextAlign = ContentAlignment.MiddleCenter; Controls.Add(status);
    powered = new Label(); powered.Text = "Powered by GIPHY"; powered.Font = new Font("Segoe UI", 8f); powered.ForeColor = OsUi.Mute; powered.BackColor = OsUi.Bg; powered.AutoSize = false; powered.TextAlign = ContentAlignment.MiddleRight; Controls.Add(powered);
    // asked once: the free GIPHY key
    keyPanel = new Panel(); keyPanel.BackColor = OsUi.Bg; Controls.Add(keyPanel);
    Label kl = new Label(); kl.Font = fSub; kl.ForeColor = OsUi.Ink; kl.BackColor = OsUi.Bg; kl.AutoSize = false;
    kl.Text = "GIFs need a free GIPHY key (one time).\n1. Click the link below and sign in / sign up (free).\n2. Click \"Create an API Key\", choose \"API\", give any name.\n3. Copy the key, paste it here and click Save.";
    kl.Bounds = new Rectangle(0, 0, 400, 78); kl.Tag = "w"; keyPanel.Controls.Add(kl);
    LinkLabel link = new LinkLabel(); link.Text = "developers.giphy.com/dashboard"; link.Font = fSub; link.LinkColor = OsUi.Blue; link.BackColor = OsUi.Bg; link.AutoSize = true; link.Location = new Point(0, 82);
    link.LinkClicked += delegate { OsUi.OpenLink("https://developers.giphy.com/dashboard/"); };
    keyPanel.Controls.Add(link);
    Panel kb = new Panel(); kb.BackColor = OsUi.Box; kb.Bounds = new Rectangle(0, 108, 260, 34); kb.Tag = "w2"; keyPanel.Controls.Add(kb);
    keyBox = new EditBox(); keyBox.BorderStyle = BorderStyle.None; keyBox.Font = new Font("Segoe UI", 10.5f); keyBox.BackColor = OsUi.Box; keyBox.ForeColor = OsUi.Ink; keyBox.Bounds = new Rectangle(10, 8, 240, 20); kb.Controls.Add(keyBox);
    RoundBtn save = new RoundBtn("Save", OsUi.Blue, Color.White); save.BackColor = OsUi.Bg; save.Bounds = new Rectangle(270, 108, 80, 34); save.Tag = "save"; keyPanel.Controls.Add(save);
    save.Click += delegate {
      string k = keyBox.Text.Trim();
      if (k.Length < 10) { MessageBox.Show(form, "Paste the GIPHY key first.", "Office Signal"); return; }
      form.App.SetGiphyKey(k); ShowKey(false); Load(search.Text);
    };
  }
  void ShowKey(bool on) { keyPanel.Visible = on; searchBox.Visible = !on; grid.Visible = !on; powered.Visible = !on; if (on) SetStatus(""); }
  void SetStatus(string t) { status.Text = t; status.Visible = t != ""; if (t != "") status.BringToFront(); }
  public void Open() {
    Visible = true; BringToFront();
    if (form.App.GiphyKey() == "") { ShowKey(true); keyBox.Focus(); return; }
    ShowKey(false);
    if (grid.Controls.Count == 0) Load(search.Text);
    search.Focus(); search.SelectAll();
  }
  public void ApplyTheme() {
    BackColor = OsUi.Bg; close.BackColor = OsUi.Bg; grid.BackColor = OsUi.Bg; status.BackColor = OsUi.Bg; powered.BackColor = OsUi.Bg; keyPanel.BackColor = OsUi.Bg;
    searchBox.BackColor = OsUi.Box; search.BackColor = OsUi.Box; search.ForeColor = OsUi.Ink;
    foreach (Control c in keyPanel.Controls) { if (c is Label && !(c is LinkLabel)) { c.BackColor = OsUi.Bg; c.ForeColor = OsUi.Ink; } }
    Invalidate(true);
  }
  static string Str(object o, params string[] path) {
    foreach (string k in path) { Dictionary<string, object> d = o as Dictionary<string, object>; if (d == null || !d.TryGetValue(k, out o)) return ""; }
    return o as string ?? "";
  }
  static void ParseGifs(string json, List<string[]> res) {
    Dictionary<string, object> root = new JavaScriptSerializer().DeserializeObject(json) as Dictionary<string, object>;
    object data; object[] arr = null;
    if (root != null && root.TryGetValue("data", out data)) arr = data as object[];
    if (arr != null) foreach (object it in arr) {
      string small = Str(it, "images", "fixed_width_small", "url");
      string send = Str(it, "images", "fixed_width", "url");
      if (small == "") small = send;
      if (send == "") send = small;
      if (send != "") res.Add(new string[] { small, send });
    }
  }
  // when GIPHY refuses the app but not the browser: ask a hidden Chrome / Edge to open the link and read the answer
  static string ChromeFetch(string url) {
    string br = OsApp.FindBrowser(); if (br == null) return null;
    string prof = Path.Combine(Path.GetTempPath(), "OfficeSignalGif");
    System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo(br,
      "--headless=new --disable-gpu --no-first-run --no-default-browser-check --disable-extensions --user-data-dir=\"" + prof + "\" --dump-dom \"" + url + "\"");
    psi.UseShellExecute = false; psi.RedirectStandardOutput = true; psi.RedirectStandardError = true; psi.CreateNoWindow = true;
    psi.StandardOutputEncoding = Encoding.UTF8;
    using (System.Diagnostics.Process p = System.Diagnostics.Process.Start(psi)) {
      System.Threading.Tasks.Task<string> t = p.StandardOutput.ReadToEndAsync();
      p.StandardError.ReadToEndAsync();
      if (!t.Wait(25000)) { try { p.Kill(); } catch { } return null; }
      try { p.WaitForExit(3000); } catch { }
      string html = t.Result ?? "";
      int a = html.IndexOf("<pre"); string inner = html;
      if (a >= 0) { int b = html.IndexOf('>', a); int c = html.IndexOf("</pre>", b + 1); if (b > 0 && c > b) inner = html.Substring(b + 1, c - b - 1); }
      inner = WebUtility.HtmlDecode(inner);
      int s1 = inner.IndexOf('{'), s2 = inner.LastIndexOf('}');
      if (s1 < 0 || s2 <= s1) return null;
      return inner.Substring(s1, s2 - s1 + 1);
    }
  }
  static bool TryChrome(string url, List<string[]> res) {
    try { string j = ChromeFetch(url); if (j == null) return false; ParseGifs(j, res); return true; } catch { return false; }
  }
  // asks GIPHY for trending (empty search) or for the search words
  void Load(string q) {
    string key = form.App.GiphyKey();
    if (key == "") { ShowKey(true); return; }
    q = (q ?? "").Trim();
    int id = ++reqId;
    SetStatus("Loading GIFs...");
    string url = q == ""
      ? "https://api.giphy.com/v1/gifs/trending?api_key=" + Uri.EscapeDataString(key) + "&limit=30&rating=pg-13"
      : "https://api.giphy.com/v1/gifs/search?api_key=" + Uri.EscapeDataString(key) + "&q=" + Uri.EscapeDataString(q) + "&limit=30&rating=pg-13&lang=fr";
    ThreadPool.QueueUserWorkItem(delegate {
      List<string[]> res = new List<string[]>(); string err = null; bool badKey = false;
      try {
        string json;
        using (WebClient wc = new WebClient()) {
          wc.Encoding = Encoding.UTF8;
          wc.Headers[HttpRequestHeader.UserAgent] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36";
          wc.Headers[HttpRequestHeader.Accept] = "application/json";
          json = wc.DownloadString(url);
        }
        ParseGifs(json, res);
      } catch (WebException we) {
        HttpWebResponse hr = we.Response as HttpWebResponse;
        string body = "";
        try { if (hr != null) using (StreamReader sr = new StreamReader(hr.GetResponseStream())) body = sr.ReadToEnd(); } catch { }
        string bl = body.ToLowerInvariant();
        int code = hr != null ? (int)hr.StatusCode : 0;
        // only forget the key when GIPHY itself says the key is wrong
        if (code == 401 || (code == 403 && (bl.Contains("api key") || bl.Contains("api_key") || bl.Contains("invalid")))) badKey = true;
        else if (code == 403 && TryChrome(url, res)) { }
        else if (code == 429) err = "Too many searches this hour. Try again later.";
        else if (code != 0) {
          string why = System.Text.RegularExpressions.Regex.Replace(body, "\\s+", " ").Trim();
          if (why.Length > 160) why = why.Substring(0, 160);
          err = "GIPHY error " + code + (why != "" ? "\n" + why : "") + "\nKey: " + (key.Length > 8 ? key.Substring(0, 8) + "..." : key);
        }
        else err = "Couldn't load GIFs. Check the internet.";
      } catch { err = "Couldn't load GIFs."; }
      try {
        BeginInvoke((MethodInvoker)delegate {
          if (id != reqId) return;
          if (badKey) { form.App.SetGiphyKey(""); ShowKey(true); MessageBox.Show(form, "This GIPHY key doesn't work. Paste it again.", "Office Signal"); return; }
          Fill(res);
          SetStatus(err ?? (res.Count == 0 ? "No GIF found." : ""));
        });
      } catch { }
    });
  }
  void Fill(List<string[]> res) {
    grid.SuspendLayout();
    List<Control> old = new List<Control>(); foreach (Control c in grid.Controls) old.Add(c);
    grid.Controls.Clear();
    foreach (Control c in old) { PictureBox pb = c as PictureBox; if (pb != null) { try { pb.CancelAsync(); } catch { } } c.Dispose(); }
    int cw = CellW();
    foreach (string[] r in res) {
      PictureBox pb = new PictureBox(); pb.SizeMode = PictureBoxSizeMode.Zoom; pb.BackColor = OsUi.Box; pb.Cursor = Cursors.Hand;
      pb.Size = new Size(cw, 110); pb.Margin = new Padding(3);
      string sendUrl = r[1];
      pb.Click += delegate { form.App.Send("", "gif", sendUrl, null); Visible = false; form.FocusInput(); };
      grid.Controls.Add(pb);
      try { pb.LoadAsync(r[0]); } catch { }
    }
    grid.ResumeLayout();
    grid.AutoScrollPosition = new Point(0, 0);
  }
  int CellW() { return Math.Max(80, (grid.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 14) / 2); }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    close.Bounds = new Rectangle(Width - 50, 16, 38, 38);
    searchBox.Bounds = new Rectangle(16, 64, Width - 32, 38);
    search.Bounds = new Rectangle(12, 9, searchBox.Width - 24, 22);
    grid.Bounds = new Rectangle(13, 112, Width - 22, Math.Max(40, Height - 112 - 24));
    status.Bounds = new Rectangle(16, 112, Width - 32, 40);
    powered.Bounds = new Rectangle(16, Height - 22, Width - 32, 18);
    keyPanel.Bounds = new Rectangle(16, 64, Width - 32, 160);
    foreach (Control c in keyPanel.Controls) { if ((c.Tag as string) == "w") c.Width = keyPanel.Width; }
    int cw = CellW();
    foreach (Control c in grid.Controls) c.Width = cw;
  }
  protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left && e.Y < 60) OsNative.Drag(form); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.Clear(BackColor);
    TextRenderer.DrawText(g, "GIFs", fTitle, new Point(16, 10), OsUi.Ink);
    TextRenderer.DrawText(g, "Search, then click a GIF to send it", fSub, new Point(18, 41), OsUi.Mute);
  }
}

public class FxView : Control {
  ChatForm form;
  IconBtn close;
  Panel list;
  Font fTitle = new Font("Segoe UI Semibold", 14f);
  Font fSub = new Font("Segoe UI", 9f);
  Font fHead = new Font("Segoe UI Semibold", 9.5f);
  Font fBtn = new Font("Segoe UI", 10f);
  public FxView(ChatForm f) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    form = f; BackColor = OsUi.Bg;
    close = new IconBtn("close"); Controls.Add(close);
    close.Click += delegate { Visible = false; form.FocusInput(); };
    list = new Panel(); list.AutoScroll = true; list.BackColor = OsUi.Bg; Controls.Add(list);
    editLink = new Label(); editLink.AutoSize = true; editLink.Cursor = Cursors.Hand; editLink.Font = new Font("Segoe UI Semibold", 9.5f);
    editLink.Click += delegate { editing = !editing; Rebuild(); };
    Controls.Add(editLink);
  }
  Label editLink;
  bool editing;
  public void Open() { editing = false; Rebuild(); Visible = true; BringToFront(); list.Focus(); }
  public void ApplyTheme() { BackColor = OsUi.Bg; close.BackColor = OsUi.Bg; list.BackColor = OsUi.Bg; editLink.BackColor = OsUi.Bg; editLink.ForeColor = OsUi.Blue; Rebuild(); Invalidate(true); }
  Label Head(string t, int y, int w) {
    Label l = new Label(); l.Text = t; l.Font = fHead; l.ForeColor = OsUi.Mute; l.BackColor = OsUi.Bg; l.AutoSize = false; l.AutoEllipsis = true;
    l.Bounds = new Rectangle(2, y, w, 22); return l;
  }
  // each sound has an id: "local:<name>" for my sounds, the mp3 address for myinstants ones
  RoundBtn Btn(string title, string url, Color dot, int y, int w) {
    string id = url == null ? "local:" + title : url;
    bool hidden = form.App.FxHidden(id);
    string shown = editing ? (hidden ? title + "   -  hidden, click to show" : title + "   -  click to hide") : title;
    RoundBtn b = new RoundBtn(shown, dot, Color.White); b.Dot = editing && hidden ? OsUi.Mute : dot; b.Font = fBtn; b.BackColor = OsUi.Bg;
    b.Bounds = new Rectangle(0, y, w, 36);
    b.MouseClick += delegate(object o, MouseEventArgs e) {
      if (editing) { form.App.SetFxHidden(id, !hidden); BeginInvoke((MethodInvoker)delegate { Rebuild(); }); return; }
      if (e.Button == MouseButtons.Right) {
        ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
        cm.Items.Add("Hide this sound", null, delegate { form.App.SetFxHidden(id, true); BeginInvoke((MethodInvoker)delegate { Rebuild(); }); });
        cm.Items.Add("Edit the list (show hidden sounds)", null, delegate { editing = true; BeginInvoke((MethodInvoker)delegate { Rebuild(); }); });
        cm.Show(b, e.Location);
        return;
      }
      if (e.Button != MouseButtons.Left) return;
      if (url == null) { form.App.Send(title, "fx"); form.App.PlayFx(title); }
      else { form.App.Send(title, "fx", url, null); form.App.PlayWebFx(url); }
      Visible = false; form.FocusInput();
    };
    return b;
  }
  // the list: my sounds (the myinstants.com list was removed on request)
  public void Rebuild() {
    if (list == null) return;
    if (editLink != null) { editLink.Text = editing ? "Done" : "Edit list"; editLink.ForeColor = OsUi.Blue; editLink.BackColor = OsUi.Bg; editLink.Location = new Point(Width - 60 - editLink.PreferredWidth, 22); }
    Point keep = list.AutoScrollPosition;
    list.SuspendLayout();
    List<Control> old = new List<Control>(); foreach (Control c in list.Controls) old.Add(c);
    list.Controls.Clear(); foreach (Control c in old) c.Dispose();
    int w = list.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 4; if (w < 100) w = 100;
    int y = 0;
    OsApp a = form.App;
    list.Controls.Add(Head("MY SOUNDS", y, w)); y += 26;
    if (editing) { Label tip = Head("Click a sound to hide it or show it again. Click Done when finished.", y, w); tip.Font = fSub; tip.Height = 36; list.Controls.Add(tip); y += 40; }
    for (int i = 0; i < OsUi.FxNames.Length; i++) { if (!editing && a.FxHidden("local:" + OsUi.FxNames[i])) continue; list.Controls.Add(Btn(OsUi.FxNames[i], null, OsUi.Purple, y, w)); y += 42; }
    Label pad = new Label(); pad.Bounds = new Rectangle(0, y, 1, 8); pad.BackColor = OsUi.Bg; list.Controls.Add(pad);
    list.ResumeLayout();
    try { list.AutoScrollPosition = new Point(-keep.X, -keep.Y); } catch { }
  }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    close.Bounds = new Rectangle(Width - 50, 16, 38, 38);
    if (editLink != null) editLink.Location = new Point(Width - 60 - editLink.PreferredWidth, 22);
    if (list != null) { list.Bounds = new Rectangle(16, 74, Width - 20, Height - 84); if (Visible) Rebuild(); }
  }
  protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left && e.Y < 70) OsNative.Drag(form); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.Clear(BackColor);
    TextRenderer.DrawText(g, "Sound effects", fTitle, new Point(16, 10), OsUi.Ink);
    TextRenderer.DrawText(g, "Click one: it plays here and on your colleague's PC", fSub, new Point(18, 41), OsUi.Mute);
  }
}

// a square of the "New creation" page: drop a file on it or click it
public class DropTile : Control {
  public Image Pic;
  public string Head = "", Hint = "", Value = "";
  bool hover;
  Font fHead = new Font("Segoe UI Semibold", 10.5f);
  Font fHint = new Font("Segoe UI", 9f);
  public DropTile(string head, string hint) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    Head = head; Hint = hint; Cursor = Cursors.Hand; BackColor = OsUi.Bg;
  }
  protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
  protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(OsUi.Bg);
    using (GraphicsPath p = OsUi.Round(new RectangleF(1, 1, Width - 3, Height - 3), 16)) {
      using (SolidBrush b = new SolidBrush(hover ? OsUi.Hover() : OsUi.Box)) g.FillPath(b, p);
      if (Pic != null) {
        Region old = g.Clip; g.SetClip(p);
        float k = Math.Min(Width / (float)Pic.Width, Height / (float)Pic.Height);
        int w = (int)(Pic.Width * k), h = (int)(Pic.Height * k);
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.DrawImage(Pic, new Rectangle((Width - w) / 2, (Height - h) / 2, w, h));
        g.Clip = old;
      }
      bool full = Pic != null || Value != "";
      using (Pen pn = new Pen(full ? OsUi.Clay : OsUi.Mute, 1.5f)) { if (!full) pn.DashStyle = DashStyle.Dash; g.DrawPath(pn, p); }
    }
    if (Pic != null) return;
    TextFormatFlags mid = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter;
    TextRenderer.DrawText(g, Head, fHead, new Rectangle(8, Height / 2 - 34, Width - 16, 24), OsUi.Ink, mid);
    TextRenderer.DrawText(g, Value != "" ? Value : Hint, fHint, new Rectangle(10, Height / 2 - 8, Width - 20, 44), Value != "" ? OsUi.Clay : OsUi.Mute, TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis);
  }
}

// the emojis to choose from
public class EmoGrid : Control {
  public string Picked = "";
  public const int Cell = 38;
  int hover = -1;
  public EmoGrid() {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    Cursor = Cursors.Hand; BackColor = OsUi.Bg;
  }
  int Cols() { return Math.Max(1, Width / Cell); }
  public int NeedHeight(int w) { int c = Math.Max(1, w / Cell); return ((OsUi.Emos.Length + c - 1) / c) * Cell; }
  int Hit(Point p) { int c = p.X / Cell; if (p.X < 0 || p.Y < 0 || c >= Cols()) return -1; int i = (p.Y / Cell) * Cols() + c; return i < OsUi.Emos.Length ? i : -1; }
  protected override void OnMouseMove(MouseEventArgs e) { base.OnMouseMove(e); int h = Hit(e.Location); if (h != hover) { hover = h; Invalidate(); } }
  protected override void OnMouseLeave(EventArgs e) { base.OnMouseLeave(e); hover = -1; Invalidate(); }
  protected override void OnMouseClick(MouseEventArgs e) {
    base.OnMouseClick(e);
    int i = Hit(e.Location); if (i < 0) return;
    Picked = Picked == OsUi.Emos[i] ? "" : OsUi.Emos[i];
    Invalidate();
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(OsUi.Bg);
    if (!OsUi.HasEmo(OsUi.Emos[0])) { TextRenderer.DrawText(g, "Emojis are downloading, open this page again in a moment.", Font, new Point(2, 4), OsUi.Mute); return; }
    int cols = Cols();
    for (int i = 0; i < OsUi.Emos.Length; i++) {
      Rectangle r = new Rectangle((i % cols) * Cell, (i / cols) * Cell, Cell, Cell);
      if (!r.IntersectsWith(e.ClipRectangle)) continue;
      bool on = Picked == OsUi.Emos[i];
      if (on || i == hover) using (GraphicsPath p = OsUi.Round(new RectangleF(r.X + 1, r.Y + 1, Cell - 3, Cell - 3), 9)) {
        using (SolidBrush b = new SolidBrush(OsUi.Hover())) g.FillPath(b, p);
        if (on) using (Pen pn = new Pen(OsUi.Clay, 2f)) g.DrawPath(pn, p);
      }
      OsUi.DrawEmo(g, OsUi.Emos[i], new Rectangle(r.X + 6, r.Y + 6, Cell - 12, Cell - 12));
    }
  }
}

// one saved creation in the list: click to send it, the dots to edit or delete it
public class OwnTile : Control {
  public OwnItem Item;
  Image thumb;
  bool hover;
  Font fText = new Font("Segoe UI Semibold", 10.5f);
  Font fSub = new Font("Segoe UI", 8.5f);
  public OwnTile(OwnItem it) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    Item = it; Cursor = Cursors.Hand; BackColor = OsUi.Bg;
    if (it.PicW > 0) { try { using (MemoryStream ms = new MemoryStream(File.ReadAllBytes(it.PicFile))) using (Image im = Image.FromStream(ms)) thumb = new Bitmap(im); } catch { } }
  }
  protected override void Dispose(bool disposing) { if (disposing && thumb != null) { thumb.Dispose(); thumb = null; } base.Dispose(disposing); }
  public bool OnDots(Point p) { return p.X >= Width - 46; }
  protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
  protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias; g.Clear(OsUi.Bg);
    using (GraphicsPath p = OsUi.Round(new RectangleF(0.5f, 0.5f, Width - 2, Height - 2), 14)) {
      using (SolidBrush b = new SolidBrush(hover ? OsUi.Hover() : OsUi.Box)) g.FillPath(b, p);
      using (Pen pn = new Pen(OsUi.Line, 1f)) g.DrawPath(pn, p);
    }
    int x = 12;
    if (thumb != null) {
      Rectangle r = new Rectangle(x, 8, 44, 44);
      using (GraphicsPath p = OsUi.Round(r, 9)) {
        Region old = g.Clip; g.SetClip(p);
        float k = Math.Max(44f / thumb.Width, 44f / thumb.Height);
        float w = thumb.Width * k, h = thumb.Height * k;
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
        g.DrawImage(thumb, new RectangleF(r.X + (44 - w) / 2, r.Y + (44 - h) / 2, w, h));
        g.Clip = old;
      }
      x += 54;
    }
    if (OsUi.HasEmo(Item.Emo)) { OsUi.DrawEmo(g, Item.Emo, new Rectangle(x, 14, 32, 32)); x += 42; }
    List<string> has = new List<string>();
    if (Item.PicW > 0) has.Add("picture");
    if (Item.SndExt != "") has.Add("sound");
    string sub = has.Count > 0 ? "With " + string.Join(" + ", has.ToArray()) : "Message";
    bool one = Item.Say == "";
    int tw = Width - 50 - x;
    if (!one) TextRenderer.DrawText(g, Item.Say, fText, new Rectangle(x, 9, tw, 22), OsUi.Ink, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.SingleLine | TextFormatFlags.NoPrefix);
    TextRenderer.DrawText(g, sub, fSub, new Rectangle(x, one ? 20 : 31, tw, 20), OsUi.Mute, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
    using (SolidBrush db = new SolidBrush(OsUi.Mute)) for (int i = -1; i <= 1; i++) g.FillEllipse(db, Width - 25 + i * 7 - 2, Height / 2f - 2, 4, 4);
  }
}

// "My creations": make a message with your own text, emoji, picture and sound, then send it with one click
public class CreateView : Control {
  ChatForm form;
  IconBtn close;
  Panel list, ed, emoPanel;
  RoundBtn newBtn, saveBtn, sendBtn;
  DropTile picTile, sndTile;
  EmoGrid grid;
  TextBox say;
  Font fTitle = new Font("Segoe UI Semibold", 14f);
  Font fSub = new Font("Segoe UI", 9f);
  Font fHead = new Font("Segoe UI Semibold", 9.5f);
  OwnItem cur;
  Bitmap pic; bool picChanged;
  byte[] snd; string sndExt = "", sndName = ""; bool sndChanged;
  const int MaxSound = 1900000;   // the free server refuses files over 2 MB
  static readonly string[] PicExts = { ".jpg", ".jpeg", ".jfif", ".png", ".bmp", ".gif" };

  public CreateView(ChatForm f) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    form = f; BackColor = OsUi.Bg;
    close = new IconBtn("close"); Controls.Add(close);
    close.Click += delegate { Back(); };
    newBtn = new RoundBtn("+  New creation", OsUi.Clay, Color.White); Controls.Add(newBtn);
    newBtn.Click += delegate { Edit(null); };
    list = new Panel(); list.AutoScroll = true; list.BackColor = OsUi.Bg; Controls.Add(list);
    ed = new Panel(); ed.BackColor = OsUi.Bg; ed.Visible = false; Controls.Add(ed);
    ed.Paint += delegate(object o, PaintEventArgs e) {
      Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
      TextRenderer.DrawText(g, "TEXT", fHead, new Point(14, 162), OsUi.Mute);
      TextRenderer.DrawText(g, "EMOJI", fHead, new Point(14, 236), OsUi.Mute);
      using (GraphicsPath p = OsUi.Round(new RectangleF(16, 184, ed.Width - 33, 40), 14)) {
        using (SolidBrush b = new SolidBrush(OsUi.Box)) g.FillPath(b, p);
        using (Pen pn = new Pen(OsUi.Line, 1f)) g.DrawPath(pn, p);
      }
    };
    picTile = new DropTile("Picture", "Drop it here, paste it or click"); ed.Controls.Add(picTile);
    picTile.Click += delegate { PicClick(); };
    sndTile = new DropTile("Sound", "Drop it here or click (mp3, wav)"); ed.Controls.Add(sndTile);
    sndTile.Click += delegate { SndClick(); };
    say = new TextBox(); say.BorderStyle = BorderStyle.None; say.Font = new Font("Segoe UI", 11f); say.MaxLength = 200;
    say.BackColor = OsUi.Box; say.ForeColor = OsUi.Ink; ed.Controls.Add(say);
    say.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) e.SuppressKeyPress = true; };
    emoPanel = new Panel(); emoPanel.AutoScroll = true; emoPanel.BackColor = OsUi.Bg; ed.Controls.Add(emoPanel);
    grid = new EmoGrid(); grid.Font = fSub; emoPanel.Controls.Add(grid);
    saveBtn = new RoundBtn("Save", OsUi.Clay, Color.White); saveBtn.Dot = OsUi.Clay; ed.Controls.Add(saveBtn);
    saveBtn.Click += delegate { Save(false); };
    sendBtn = new RoundBtn("Save and send", OsUi.Clay, Color.White); ed.Controls.Add(sendBtn);
    sendBtn.Click += delegate { Save(true); };
    // files can be dropped anywhere on the page
    if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA) AllowDrop = true;
  }
  protected override void OnDragEnter(DragEventArgs e) { base.OnDragEnter(e); e.Effect = e.Data.GetDataPresent(DataFormats.FileDrop) || e.Data.GetDataPresent(DataFormats.Bitmap) ? DragDropEffects.Copy : DragDropEffects.None; }
  protected override void OnDragDrop(DragEventArgs e) {
    base.OnDragDrop(e);
    try {
      string[] files = e.Data.GetData(DataFormats.FileDrop) as string[];
      if (files != null) { BeginInvoke((MethodInvoker)delegate { TakeFiles(files); }); return; }
      Image im = e.Data.GetData(DataFormats.Bitmap) as Image;
      if (im != null) TakePic(im);
    } catch { }
  }
  public void Open() {
    if (!OsUi.HasEmo(OsUi.Emos[0])) form.App.FetchSounds();
    ShowList(); Visible = true; BringToFront(); list.Focus();
  }
  // Esc or the X: from the editor to the list, from the list to the messages
  public void Back() {
    if (ed.Visible) { form.App.StopSounds(); ClearDraft(); ShowList(); return; }
    Visible = false; form.FocusInput();
  }
  void ClearDraft() { cur = null; picTile.Pic = null; if (pic != null) pic.Dispose(); pic = null; snd = null; sndExt = ""; sndName = ""; picChanged = false; sndChanged = false; }
  void ShowList() { ed.Visible = false; list.Visible = true; newBtn.Visible = true; Rebuild(); Invalidate(); }
  void Edit(OwnItem it) {
    ClearDraft();
    cur = it;
    say.Text = it == null ? "" : it.Say; grid.Picked = it == null ? "" : it.Emo;
    if (it != null && it.PicW > 0) { try { using (MemoryStream ms = new MemoryStream(File.ReadAllBytes(it.PicFile))) using (Image im = Image.FromStream(ms)) pic = new Bitmap(im); } catch { } }
    if (it != null && it.SndExt != "") { try { snd = File.ReadAllBytes(it.SndFile); sndExt = it.SndExt; sndName = it.SndName; } catch { } }
    ShowTiles();
    list.Visible = false; newBtn.Visible = false; ed.Visible = true; ed.BringToFront();
    LayoutEd(); Invalidate(); grid.Invalidate(); say.Focus();
  }
  void ShowTiles() {
    picTile.Pic = pic; picTile.Invalidate();
    sndTile.Value = snd == null ? "" : (sndName != "" ? sndName : "sound" + sndExt); sndTile.Invalidate();
  }
  static void Tell(Control owner, string t) { MessageBox.Show(owner, t, "Office Signal"); }
  void TakeFiles(string[] files) {
    if (!ed.Visible) Edit(null);
    foreach (string f in files) {
      string x = Path.GetExtension(f).ToLowerInvariant();
      try {
        if (Array.IndexOf(PicExts, x) >= 0) { using (MemoryStream ms = new MemoryStream(File.ReadAllBytes(f))) using (Image im = Image.FromStream(ms)) TakePic(im); }
        else if (Array.IndexOf(OsApp.SndExts, x) >= 0) TakeSound(f, x);
        else Tell(form, "This file cannot be used: " + Path.GetFileName(f) + "\nPictures: jpg, png, bmp, gif. Sounds: mp3, wav, m4a, wma.");
      } catch { Tell(form, "This file could not be opened: " + Path.GetFileName(f)); }
    }
  }
  void TakePic(Image im) {
    if (!ed.Visible) Edit(null);
    Bitmap b = OsApp.FitPicture(im);
    picTile.Pic = null; if (pic != null) pic.Dispose();
    pic = b; picChanged = true; ShowTiles();
  }
  void TakeSound(string f, string x) {
    byte[] d;
    using (FileStream fs = File.OpenRead(f)) {
      bool big = fs.Length > MaxSound;
      if (big && x != ".mp3") { Tell(form, "This sound is too big (2 MB at most). Use an mp3, or cut it shorter."); return; }
      // a long mp3 keeps its beginning (about 2 minutes)
      d = new byte[big ? MaxSound : (int)fs.Length];
      int at = 0, n; while (at < d.Length && (n = fs.Read(d, at, d.Length - at)) > 0) at += n;
      if (big) Tell(form, "This mp3 is long, so only its beginning is kept.");
    }
    if (d.Length == 0) return;
    snd = d; sndExt = x; sndName = Path.GetFileName(f); sndChanged = true; ShowTiles();
  }
  public bool PasteFiles() {
    try {
      if (Clipboard.ContainsFileDropList()) {
        List<string> fl = new List<string>(); foreach (string f in Clipboard.GetFileDropList()) fl.Add(f);
        TakeFiles(fl.ToArray()); return true;
      }
      if (!Clipboard.ContainsText() && Clipboard.ContainsImage()) { using (Image im = Clipboard.GetImage()) if (im != null) { TakePic(im); return true; } }
    } catch { }
    return false;
  }
  void Browse(bool picture) {
    string got = null;
    using (OpenFileDialog d = new OpenFileDialog()) {
      d.Title = picture ? "Choose a picture" : "Choose a sound";
      d.Filter = picture ? "Pictures|*.jpg;*.jpeg;*.jfif;*.png;*.bmp;*.gif" : "Sounds|*.mp3;*.wav;*.m4a;*.wma";
      if (d.ShowDialog(form) == DialogResult.OK) got = d.FileName;
    }
    if (got != null) TakeFiles(new string[] { got });
  }
  void PicClick() {
    if (pic == null) { Browse(true); return; }
    ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
    cm.Items.Add("Change the picture", null, delegate { Browse(true); });
    cm.Items.Add("Remove the picture", null, delegate { picTile.Pic = null; if (pic != null) pic.Dispose(); pic = null; picChanged = true; ShowTiles(); });
    cm.Show(picTile, picTile.PointToClient(Cursor.Position));
  }
  void SndClick() {
    if (snd == null) { Browse(false); return; }
    ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
    cm.Items.Add("Listen (only here)", null, delegate { if (snd != null) form.App.PlayOwnBytes(snd, sndExt); });
    cm.Items.Add("Stop", null, delegate { form.App.StopSounds(); });
    cm.Items.Add("Change the sound", null, delegate { Browse(false); });
    cm.Items.Add("Remove the sound", null, delegate { form.App.StopSounds(); snd = null; sndExt = ""; sndName = ""; sndChanged = true; ShowTiles(); });
    cm.Show(sndTile, sndTile.PointToClient(Cursor.Position));
  }
  void Save(bool send) {
    string t = say.Text.Replace('\r', ' ').Replace('\n', ' ').Trim();
    if (t == "" && grid.Picked == "") { Tell(form, "Write a text or choose an emoji first."); return; }
    OwnItem it = cur ?? new OwnItem();
    if (it.Busy) { Tell(form, "This creation is still being sent. Try again in a moment."); return; }
    if (!form.App.SaveMine(it, t, grid.Picked, picChanged, pic, sndChanged, snd, sndExt, sndName)) return;
    ClearDraft(); ShowList();
    if (send) { Visible = false; form.FocusInput(); form.App.SendMine(it); }
  }
  public void Rebuild() {
    if (list == null) return;
    Point keep = list.AutoScrollPosition;
    list.SuspendLayout();
    List<Control> old = new List<Control>(); foreach (Control c in list.Controls) old.Add(c);
    list.Controls.Clear(); foreach (Control c in old) c.Dispose();
    int w = list.ClientSize.Width - SystemInformation.VerticalScrollBarWidth - 4; if (w < 100) w = 100;
    int y = 0;
    if (form.App.Mine != null) foreach (OwnItem it0 in form.App.Mine) {
      OwnItem it = it0;
      OwnTile tl = new OwnTile(it); tl.Bounds = new Rectangle(0, y, w, 60); y += 68;
      tl.MouseClick += delegate(object o, MouseEventArgs e) {
        if (e.Button == MouseButtons.Left && !tl.OnDots(e.Location)) { Visible = false; form.FocusInput(); form.App.SendMine(it); return; }
        ContextMenuStrip cm = new ContextMenuStrip(); cm.Font = new Font("Segoe UI", 10f);
        cm.Items.Add("Edit", null, delegate { BeginInvoke((MethodInvoker)delegate { Edit(it); }); });
        cm.Items.Add("Delete", null, delegate { BeginInvoke((MethodInvoker)delegate { AskDelete(it); }); });
        cm.Show(tl, e.Location);
      };
      list.Controls.Add(tl);
    }
    if (y == 0) {
      Label l = new Label(); l.Text = "Nothing here yet.\nClick \"New creation\", or drop a picture or a sound on this page."; l.Font = fSub; l.ForeColor = OsUi.Mute; l.BackColor = OsUi.Bg;
      l.TextAlign = ContentAlignment.MiddleCenter; l.Bounds = new Rectangle(0, 30, w, 60); list.Controls.Add(l);
    }
    list.ResumeLayout();
    try { list.AutoScrollPosition = new Point(-keep.X, -keep.Y); } catch { }
  }
  void AskDelete(OwnItem it) {
    if (it.Busy) return;
    using (ConfirmForm c = new ConfirmForm("Delete this creation?", "It is removed from this PC.", "Delete", OsUi.Red)) { if (c.ShowDialog(form) != DialogResult.Yes) return; }
    form.App.DeleteMine(it); Rebuild();
  }
  public void ApplyTheme() {
    foreach (Control c in new Control[] { this, close, list, ed, emoPanel, grid, picTile, sndTile, newBtn, saveBtn, sendBtn }) c.BackColor = OsUi.Bg;
    say.BackColor = OsUi.Box; say.ForeColor = OsUi.Ink;
    Rebuild(); Invalidate(true);
  }
  void LayoutEd() {
    int w = ed.Width, tw = (w - 32 - 12) / 2;
    picTile.Bounds = new Rectangle(16, 0, tw, 150);
    sndTile.Bounds = new Rectangle(16 + tw + 12, 0, tw, 150);
    say.Bounds = new Rectangle(30, 184 + (40 - say.PreferredHeight) / 2, w - 60, say.PreferredHeight);
    emoPanel.Bounds = new Rectangle(14, 260, w - 20, Math.Max(40, ed.Height - 260 - 66));
    int gw = Math.Max(EmoGrid.Cell, emoPanel.Width - SystemInformation.VerticalScrollBarWidth - 2);
    grid.Size = new Size(gw, grid.NeedHeight(gw));
    saveBtn.Bounds = new Rectangle(16, ed.Height - 54, 120, 42);
    sendBtn.Bounds = new Rectangle(146, ed.Height - 54, w - 162, 42);
  }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    if (ed == null || sendBtn == null) return;
    close.Bounds = new Rectangle(Width - 50, 16, 38, 38);
    newBtn.Bounds = new Rectangle(16, 74, Width - 32, 42);
    list.Bounds = new Rectangle(16, 128, Width - 20, Math.Max(40, Height - 138));
    ed.Bounds = new Rectangle(0, 74, Width, Math.Max(40, Height - 74));
    LayoutEd();
    if (Visible && list.Visible) Rebuild();
  }
  protected override void OnMouseDown(MouseEventArgs e) { base.OnMouseDown(e); if (e.Button == MouseButtons.Left && e.Y < 70) OsNative.Drag(form); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.Clear(BackColor);
    bool editing = ed != null && ed.Visible;
    TextRenderer.DrawText(g, !editing ? "My creations" : cur == null ? "New creation" : "Edit creation", fTitle, new Point(16, 10), OsUi.Ink);
    TextRenderer.DrawText(g, editing ? "Add a text or an emoji, then a picture and a sound if you want" : "Click one: it is sent and plays on both PCs", fSub, new Point(18, 41), OsUi.Mute);
  }
}

public class SettingsView : Control {
  ChatForm form;
  IconBtn close;
  TextBox nameBox;
  RoundBtn save;
  Font fTitle = new Font("Segoe UI Semibold", 14f);
  Font fLbl = new Font("Segoe UI", 9f);
  Font fSeg = new Font("Segoe UI Semibold", 10f);
  Rectangle segRect;
  KeyBox[] kb = new KeyBox[OsHotkeys.Count];
  TextBox[] vt = new TextBox[4];
  Label resetKeys, voiceToggle, voiceTest, snowToggle;
  public SettingsView(ChatForm f) {
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    form = f; BackColor = OsUi.Bg; Cursor = Cursors.Default;
    close = new IconBtn("close");
    nameBox = new EditBox(); nameBox.BorderStyle = BorderStyle.None; nameBox.Font = new Font("Segoe UI", 11f); nameBox.MaxLength = 40;
    save = new RoundBtn("Save", OsUi.Blue, Color.White);
    Controls.Add(close); Controls.Add(nameBox); Controls.Add(save);
    close.Click += delegate { Visible = false; form.FocusInput(); };
    save.Click += delegate { form.App.SetName(nameBox.Text); Visible = false; form.FocusInput(); };
    nameBox.KeyDown += delegate(object o, KeyEventArgs e) { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; form.App.SetName(nameBox.Text); Visible = false; form.FocusInput(); } };
    for (int i = 0; i < OsHotkeys.Count; i++) {
      KeyBox k = new KeyBox(); k.Index = i; kb[i] = k; Controls.Add(k);
      k.Changed += delegate(object o, EventArgs e) {
        KeyBox s2 = (KeyBox)o;
        if (form.App.keys == null) return;
        form.App.keys.Set(s2.Index, s2.Mods, s2.Vk);
        if (form.App.keys.Failed.Count > 0) MessageBox.Show(form, OsHotkeys.Label(s2.Mods, s2.Vk) + " is already used by another app. Choose another one.", "Office Signal");
        LoadKeys();
      };
    }
    voiceToggle = new Label(); voiceToggle.AutoSize = true; voiceToggle.Cursor = Cursors.Hand; voiceToggle.Font = new Font("Segoe UI Semibold", 9f);
    voiceToggle.Click += delegate { form.App.VoiceOn = !form.App.VoiceOn; form.App.SaveVoice(); voiceToggle.Text = form.App.VoiceOn ? "Voice: on" : "Voice: off"; };
    Controls.Add(voiceToggle);
    snowToggle = new Label(); snowToggle.AutoSize = false; snowToggle.TextAlign = ContentAlignment.MiddleRight; snowToggle.Cursor = Cursors.Hand; snowToggle.Font = new Font("Segoe UI Semibold", 9f);
    snowToggle.Text = SnowField.On ? "Snow: on" : "Snow: off";
    snowToggle.Click += delegate { SnowField.On = !SnowField.On; SnowField.SaveSetting(); snowToggle.Text = SnowField.On ? "Snow: on" : "Snow: off"; form.View.ApplySnow(); };
    Controls.Add(snowToggle);
    voiceTest = new Label(); voiceTest.Text = "Test voice"; voiceTest.AutoSize = true; voiceTest.Cursor = Cursors.Hand; voiceTest.Font = new Font("Segoe UI", 9f, FontStyle.Underline);
    voiceTest.Click += delegate { form.App.Speak("red", form.App.Other != "" ? form.App.Other : form.App.Name, true); };
    Controls.Add(voiceTest);
    resetKeys = new Label(); resetKeys.Text = "Reset shortcuts"; resetKeys.AutoSize = true; resetKeys.Cursor = Cursors.Hand; resetKeys.Font = new Font("Segoe UI", 9f, FontStyle.Underline);
    resetKeys.Click += delegate { if (form.App.keys != null) { form.App.keys.Reset(); LoadKeys(); } };
    Controls.Add(resetKeys);
    ApplyTheme();
  }
  void LoadKeys() {
    OsHotkeys h = form.App.keys;
    for (int i = 0; i < OsHotkeys.Count; i++) { kb[i].Mods = h != null ? h.Mods[i] : OsHotkeys.DefMods[i]; kb[i].Vk = h != null ? h.Vk[i] : OsHotkeys.DefVk[i]; kb[i].Invalidate(); }
    voiceToggle.Text = form.App.VoiceOn ? "Voice: on" : "Voice: off";
  }
  public void Open() { nameBox.Text = form.App.Name; LoadKeys(); Visible = true; BringToFront(); nameBox.Focus(); nameBox.SelectAll(); }
  public void ApplyTheme() {
    BackColor = OsUi.Bg; close.BackColor = OsUi.Bg; save.BackColor = OsUi.Bg;
    nameBox.BackColor = OsUi.Box; nameBox.ForeColor = OsUi.Ink;
    if (resetKeys != null) { resetKeys.BackColor = OsUi.Bg; resetKeys.ForeColor = OsUi.Blue; }
    if (snowToggle != null) { snowToggle.BackColor = OsUi.Bg; snowToggle.ForeColor = OsUi.Blue; }
    if (voiceToggle != null) { voiceToggle.BackColor = OsUi.Bg; voiceToggle.ForeColor = OsUi.Blue; voiceTest.BackColor = OsUi.Bg; voiceTest.ForeColor = OsUi.Blue; }
    Invalidate(true);
  }
  protected override void OnResize(EventArgs e) {
    base.OnResize(e);
    close.Bounds = new Rectangle(Width - 50, 16, 38, 38);
    segRect = new Rectangle(16, 112, Width - 32, 40);
    nameBox.Bounds = new Rectangle(30, 200 + (44 - nameBox.PreferredHeight) / 2, Width - 60, nameBox.PreferredHeight);
    save.Bounds = new Rectangle(16, 262, Width - 32, 42);
    int kw = 190;
    for (int i = 0; i < OsHotkeys.Count; i++) if (kb[i] != null) kb[i].Bounds = new Rectangle(Width - 16 - kw, 356 + i * 44, kw, 36);
    int ry = 356 + OsHotkeys.Count * 44 + 4;
    if (resetKeys != null) resetKeys.Location = new Point(16, ry);
    if (snowToggle != null) snowToggle.Bounds = new Rectangle(Width - 16 - 100, 82, 100, 26);
    if (voiceToggle != null) { voiceToggle.Location = new Point(Width - 16 - 150, ry); voiceTest.Location = new Point(Width - 16 - 70, ry); }
  }
  protected override void OnMouseDown(MouseEventArgs e) {
    base.OnMouseDown(e);
    if (e.Y < 70 && e.Button == MouseButtons.Left) { OsNative.Drag(form); return; }
    if (segRect.Contains(e.Location)) {
      bool light = e.X > segRect.X + segRect.Width / 2;
      if (light != OsUi.Light) form.App.SetTheme(light);
    }
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(BackColor);
    TextRenderer.DrawText(g, "Settings", fTitle, new Point(16, 18), OsUi.Ink);
    using (Pen p = new Pen(OsUi.Line)) g.DrawLine(p, 0, 69, Width, 69);
    TextRenderer.DrawText(g, "Theme", fLbl, new Point(16, 88), OsUi.Mute);
    using (GraphicsPath p = OsUi.Round(segRect, 20)) using (SolidBrush b = new SolidBrush(OsUi.Box)) g.FillPath(b, p);
    int half = segRect.Width / 2;
    Rectangle left = new Rectangle(segRect.X + 3, segRect.Y + 3, half - 3, segRect.Height - 6);
    Rectangle right = new Rectangle(segRect.X + half, segRect.Y + 3, half - 3, segRect.Height - 6);
    Rectangle on = OsUi.Light ? right : left;
    using (GraphicsPath p = OsUi.Round(on, 17)) using (SolidBrush b = new SolidBrush(OsUi.Blue)) g.FillPath(b, p);
    TextRenderer.DrawText(g, "Night", fSeg, left, OsUi.Light ? OsUi.Ink : Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    TextRenderer.DrawText(g, "Light", fSeg, right, OsUi.Light ? Color.White : OsUi.Ink, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    TextRenderer.DrawText(g, "Your name", fLbl, new Point(16, 176), OsUi.Mute);
    using (GraphicsPath p = OsUi.Round(new RectangleF(16, 200, Width - 32, 44), 10)) using (SolidBrush b = new SolidBrush(OsUi.Box)) g.FillPath(b, p);
    TextRenderer.DrawText(g, "Shortcuts (click a box, then press the keys)", fLbl, new Point(16, 328), OsUi.Mute);
    Color[] dots = { OsUi.Red, OsUi.Yellow, OsUi.Green, OsUi.Blue, OsUi.Purple };
    string[] names = { "Emergency", "Come", "Call off", "Open Messages", "Music pause" };
    for (int i = 0; i < OsHotkeys.Count; i++) {
      int y = 356 + i * 44;
      using (SolidBrush b = new SolidBrush(dots[i])) g.FillEllipse(b, 18, y + 13, 10, 10);
      TextRenderer.DrawText(g, names[i], fSeg, new Rectangle(38, y, Width - 260, 36), OsUi.Ink, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
    }
  }
}

public class ShareBar : Form {
  OsApp app;
  Font f = new Font("Segoe UI Semibold", 10.5f);
  bool on;
  System.Windows.Forms.Timer t;
  public ShareBar(OsApp a) {
    app = a;
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
    FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
    Cursor = Cursors.Hand; Text = "Office Signal sharing";
    int w = 300, h = 40;
    Rectangle wa = Screen.PrimaryScreen.WorkingArea;
    Bounds = new Rectangle(wa.Left + (wa.Width - w) / 2, wa.Top + 10, w, h);
    using (GraphicsPath p = OsUi.Round(new RectangleF(0, 0, w, h), h / 2f)) Region = new Region(p);
    t = new System.Windows.Forms.Timer(); t.Interval = 700; t.Tick += delegate { on = !on; Invalidate(); }; t.Start();
  }
  protected override bool ShowWithoutActivation { get { return true; } }
  protected override CreateParams CreateParams { get { CreateParams cp = base.CreateParams; cp.ExStyle |= 0x00000080 | 0x00000008; return cp; } }
  protected override void OnClick(EventArgs e) { base.OnClick(e); app.StopShare(); }
  protected override void OnFormClosed(FormClosedEventArgs e) { t.Stop(); base.OnFormClosed(e); }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    g.Clear(Color.FromArgb(32, 35, 39));
    using (SolidBrush b = new SolidBrush(on ? Color.FromArgb(122, 0, 0) : OsUi.Red)) g.FillEllipse(b, 16, 14, 12, 12);
    TextRenderer.DrawText(g, "Sharing your screen", f, new Rectangle(36, 0, 170, Height), Color.White, TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine);
    Rectangle stop = new Rectangle(Width - 84, 6, 74, 28);
    using (GraphicsPath p = OsUi.Round(stop, 14)) using (SolidBrush b = new SolidBrush(OsUi.Red)) g.FillPath(b, p);
    TextRenderer.DrawText(g, "Stop", f, stop, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
  }
}

public class LiveViewer : Form {
  OsApp app;
  public string Who;
  Image img;
  long lastTime;
  DateTime lastFrame = DateTime.MinValue;
  string status = "Waiting for the screen...";
  bool stopped;
  volatile bool open = true;
  List<HttpWebRequest> reqs = new List<HttpWebRequest>();
  Font fInfo = new Font("Segoe UI Semibold", 10f);
  Font fBig = new Font("Segoe UI", 12f);
  System.Windows.Forms.Timer tick;
  public LiveViewer(OsApp a, string who, string[] servers) {
    app = a; Who = who;
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    Text = who + "'s screen"; Icon = a.AppIcon; BackColor = Color.Black;
    StartPosition = FormStartPosition.CenterScreen;
    Rectangle wa = Screen.PrimaryScreen.WorkingArea;
    Size = new Size(Math.Min(1280, wa.Width - 80), Math.Min(760, wa.Height - 80));
    tick = new System.Windows.Forms.Timer(); tick.Interval = 1000; tick.Tick += delegate { Invalidate(); }; tick.Start();
    foreach (string s in servers) {
      string srv = s;
      Thread th = new Thread(delegate() { Listen(srv); });
      th.IsBackground = true; th.Start();
    }
  }
  public void SetStopped() { stopped = true; status = Who + " stopped sharing the screen"; Invalidate(); }
  public void SetStarted() { stopped = false; Invalidate(); }
  protected override void OnFormClosed(FormClosedEventArgs e) {
    open = false; tick.Stop();
    lock (reqs) { foreach (HttpWebRequest r in reqs) { try { r.Abort(); } catch { } } }
    base.OnFormClosed(e);
  }
  void Listen(string server) {
    string since = "30s";
    while (open) {
      HttpWebRequest req = null;
      try {
        req = (HttpWebRequest)WebRequest.Create(server + "/" + app.Topic + "-live/json?since=" + since);
        req.Timeout = 30000; req.ReadWriteTimeout = 120000;
        lock (reqs) reqs.Add(req);
        using (WebResponse resp = req.GetResponse())
        using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) {
          string line;
          while (open && (line = sr.ReadLine()) != null) {
            try {
              Dictionary<string, object> ev = new JavaScriptSerializer().DeserializeObject(line) as Dictionary<string, object>;
              if (ev == null) continue;
              object evt; ev.TryGetValue("event", out evt);
              if (Convert.ToString(evt) != "message") continue;
              object idv; if (ev.TryGetValue("id", out idv)) since = Convert.ToString(idv);
              long tm = 0; object tv; if (ev.TryGetValue("time", out tv)) tm = Convert.ToInt64(tv);
              object att; if (!ev.TryGetValue("attachment", out att)) continue;
              Dictionary<string, object> ad = att as Dictionary<string, object>;
              object uv; if (ad == null || !ad.TryGetValue("url", out uv)) continue;
              string url = Convert.ToString(uv);
              if (tm < lastTime) continue;
              byte[] data;
              using (WebClient wc = new WebClient()) data = wc.DownloadData(url);
              Image im = Image.FromStream(new MemoryStream(data));
              long tm2 = tm;
              if (IsHandleCreated) BeginInvoke((MethodInvoker)delegate {
                if (tm2 < lastTime) { im.Dispose(); return; }
                lastTime = tm2;
                Image old = img; img = im; lastFrame = DateTime.Now; stopped = false;
                if (old != null) old.Dispose();
                Invalidate();
              });
            } catch { }
          }
        }
      } catch { }
      lock (reqs) reqs.Remove(req);
      if (open) Thread.Sleep(3000);
    }
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.Clear(Color.Black);
    g.InterpolationMode = InterpolationMode.HighQualityBilinear;
    if (img != null) {
      float sc = Math.Min(ClientSize.Width / (float)img.Width, ClientSize.Height / (float)img.Height);
      int iw = (int)(img.Width * sc), ih = (int)(img.Height * sc);
      g.DrawImage(img, new Rectangle((ClientSize.Width - iw) / 2, (ClientSize.Height - ih) / 2, iw, ih));
    }
    if (img == null || stopped) {
      Rectangle r = new Rectangle(0, ClientSize.Height / 2 - 30, ClientSize.Width, 60);
      using (SolidBrush b = new SolidBrush(Color.FromArgb(180, 0, 0, 0))) g.FillRectangle(b, r);
      TextRenderer.DrawText(g, status, fBig, r, Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    }
    string info = stopped ? "Stopped" : (img == null ? "Connecting..." : "Live - updated " + Math.Max(0, (int)(DateTime.Now - lastFrame).TotalSeconds) + " s ago");
    Size isz = TextRenderer.MeasureText(info, fInfo);
    Rectangle ir = new Rectangle(12, 12, isz.Width + 34, 28);
    g.SmoothingMode = SmoothingMode.AntiAlias;
    using (GraphicsPath p = OsUi.Round(ir, 14)) using (SolidBrush b = new SolidBrush(Color.FromArgb(200, 22, 24, 28))) g.FillPath(b, p);
    using (SolidBrush b = new SolidBrush(stopped ? OsUi.Mute : OsUi.Red)) g.FillEllipse(b, ir.X + 12, ir.Y + 10, 8, 8);
    TextRenderer.DrawText(g, info, fInfo, new Point(ir.X + 26, ir.Y + 5), Color.White);
  }
}

// Music controls drawn the same way in the bar and in the strip above Messages
public static class MusicUi {
  public static void Note(Graphics g, float x, float cy, Color c) {
    using (SolidBrush b = new SolidBrush(c)) using (Pen p = new Pen(c, 2f)) {
      g.FillEllipse(b, x, cy + 3, 7, 6); g.FillEllipse(b, x + 10, cy + 1, 7, 6);
      g.DrawLine(p, x + 6.5f, cy + 6, x + 6.5f, cy - 8); g.DrawLine(p, x + 16.5f, cy + 4, x + 16.5f, cy - 10); g.DrawLine(p, x + 6.5f, cy - 8, x + 16.5f, cy - 10);
    }
  }
  public static void Prev(Graphics g, RectangleF r, Color c) {
    float cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2;
    using (SolidBrush b = new SolidBrush(c)) { g.FillRectangle(b, cx - 6, cy - 6, 2.2f, 12); g.FillPolygon(b, new PointF[] { new PointF(cx + 6, cy - 6), new PointF(cx + 6, cy + 6), new PointF(cx - 3, cy) }); }
  }
  public static void Next(Graphics g, RectangleF r, Color c) {
    float cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2;
    using (SolidBrush b = new SolidBrush(c)) { g.FillRectangle(b, cx + 3.8f, cy - 6, 2.2f, 12); g.FillPolygon(b, new PointF[] { new PointF(cx - 6, cy - 6), new PointF(cx - 6, cy + 6), new PointF(cx + 3, cy) }); }
  }
  public static void Play(Graphics g, RectangleF r, bool paused, Color fill, Color ink) {
    using (SolidBrush b = new SolidBrush(fill)) g.FillEllipse(b, r);
    float cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2;
    using (SolidBrush b = new SolidBrush(ink)) {
      if (paused) g.FillPolygon(b, new PointF[] { new PointF(cx - 3.5f, cy - 6), new PointF(cx - 3.5f, cy + 6), new PointF(cx + 6, cy) });
      else { g.FillRectangle(b, cx - 5, cy - 5.5f, 3.5f, 11); g.FillRectangle(b, cx + 1.5f, cy - 5.5f, 3.5f, 11); }
    }
  }
  public static void Speaker(Graphics g, RectangleF r, int vol, Color c) {
    float cx = r.X + r.Width / 2 - 3, cy = r.Y + r.Height / 2;
    using (SolidBrush b = new SolidBrush(c)) g.FillPolygon(b, new PointF[] { new PointF(cx - 6, cy - 3), new PointF(cx - 2, cy - 3), new PointF(cx + 3, cy - 7), new PointF(cx + 3, cy + 7), new PointF(cx - 2, cy + 3), new PointF(cx - 6, cy + 3) });
    using (Pen p = new Pen(c, 1.6f)) {
      if (vol > 0) g.DrawArc(p, cx + 1, cy - 4, 8, 8, -50, 100);
      if (vol > 50) g.DrawArc(p, cx - 1, cy - 8, 14, 16, -50, 100);
      if (vol == 0) { g.DrawLine(p, cx + 6, cy - 3, cx + 11, cy + 3); g.DrawLine(p, cx + 11, cy - 3, cx + 6, cy + 3); }
    }
  }
  public static void Close(Graphics g, RectangleF r, Color c) {
    float cx = r.X + r.Width / 2, cy = r.Y + r.Height / 2;
    using (Pen p = new Pen(c, 2f)) { g.DrawLine(p, cx - 5, cy - 5, cx + 5, cy + 5); g.DrawLine(p, cx + 5, cy - 5, cx - 5, cy + 5); }
  }
  public static string Status(OsApp a) {
    if (a.MusicRole == "send") return a.MusicState == "wait" ? "Pick the Chrome tab to share" : (a.MusicListeners > 0 ? "Sharing - " + a.MusicListeners + " listening" : "Sharing - waiting for your colleague");
    return a.MusicState == "wait" ? "Connecting..." : "Music - " + (a.MusicFrom != "" ? a.MusicFrom : "your colleague");
  }
}

public class MusicStrip : Form {
  OsApp app;
  Font f = new Font("Segoe UI", 9f);
  RectangleF rPrev, rPlay, rNext, rVol, rBar, rClose, rShare, rListen;
  Font fBtn = new Font("Segoe UI Semibold", 9f);
  ToolTip tip = new ToolTip();
  public MusicStrip(OsApp a) {
    app = a;
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
    FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; StartPosition = FormStartPosition.Manual;
    BackColor = Color.Black; Text = "Office Signal music";
    Owner = a.Chat;
  }
  protected override bool ShowWithoutActivation { get { return true; } }
  public void Follow() {
    Form c = app.Chat;
    bool want = c.Visible && c.WindowState != FormWindowState.Minimized;   // always there above Messages
    if (!want) { if (Visible) Hide(); return; }
    int h = 40, y = c.Top - h - 6;
    if (y < Screen.FromControl(c).WorkingArea.Top) y = c.Bottom + 6;
    Bounds = new Rectangle(c.Left, y, c.Width, h);
    using (GraphicsPath p = OsUi.Round(new RectangleF(0, 0, Width, Height), 12)) Region = new Region(p);
    if (!Visible) Show();
    Invalidate();
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    int w = Width, h = Height; float cy = h / 2f;
    g.Clear(OsUi.PillBg);
    using (GraphicsPath p = OsUi.Round(new RectangleF(0.5f, 0.5f, w - 1, h - 1), 12)) using (Pen pn = new Pen(OsUi.Purple, 1f)) g.DrawPath(pn, p);
    MusicUi.Note(g, 12, cy, Color.FromArgb(167, 139, 250));
    if (app.MusicRole == null) {   // nothing playing: Share and Listen buttons
      rPrev = rPlay = rNext = rVol = rBar = rClose = RectangleF.Empty;
      rShare = new RectangleF(w - 78, cy - 13, 68, 26);
      bool offer = !string.IsNullOrEmpty(app.MusicOffer);
      rListen = new RectangleF(rShare.X - 76, cy - 13, 70, 26);
      string idle = offer ? app.MusicOffer + " is sharing music" : "Music";
      TextRenderer.DrawText(g, idle, f, new Rectangle(38, 0, (int)rListen.X - 44, h), OsUi.PillInk, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
      Color pur = Color.FromArgb(127, 90, 240);
      using (GraphicsPath bp = OsUi.Round(rShare, 13)) using (SolidBrush b = new SolidBrush(pur)) g.FillPath(b, bp);
      TextRenderer.DrawText(g, "Share", fBtn, Rectangle.Round(rShare), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
      using (GraphicsPath bp = OsUi.Round(rListen, 13)) {
        if (offer) using (SolidBrush b = new SolidBrush(Color.FromArgb(0, 186, 124))) g.FillPath(b, bp);
        else using (Pen pn = new Pen(Color.FromArgb(90, 95, 100), 1f)) g.DrawPath(pn, bp);
      }
      TextRenderer.DrawText(g, "Listen", fBtn, Rectangle.Round(rListen), offer ? Color.White : Color.FromArgb(139, 145, 150), TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
      return;
    }
    rShare = rListen = RectangleF.Empty;
    rClose = new RectangleF(w - 34, cy - 12, 24, 24);
    rBar = new RectangleF(w - 100, cy - 2, 56, 4);
    rVol = new RectangleF(w - 126, cy - 12, 24, 24);
    rNext = new RectangleF(w - 156, cy - 12, 24, 24);
    rPlay = new RectangleF(w - 186, cy - 13, 26, 26);
    rPrev = new RectangleF(w - 214, cy - 12, 24, 24);
    TextRenderer.DrawText(g, MusicUi.Status(app), f, new Rectangle(38, 0, (int)rPrev.X - 44, h), OsUi.PillInk, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
    Color ink = OsUi.PillInk;
    MusicUi.Prev(g, rPrev, ink); MusicUi.Play(g, rPlay, app.MusicPaused, Color.FromArgb(167, 139, 250), OsUi.PillBg); MusicUi.Next(g, rNext, ink);
    MusicUi.Speaker(g, rVol, app.MusicVol, Color.FromArgb(139, 145, 150));
    using (SolidBrush b = new SolidBrush(Color.FromArgb(47, 51, 54))) g.FillRectangle(b, rBar);
    using (SolidBrush b = new SolidBrush(Color.FromArgb(167, 139, 250))) g.FillRectangle(b, rBar.X, rBar.Y, rBar.Width * app.MusicVol / 100f, rBar.Height);
    MusicUi.Close(g, rClose, OsUi.Red);
  }
  bool dragVol;
  protected override void OnMouseDown(MouseEventArgs e) {
    base.OnMouseDown(e);
    if (app.MusicRole == null) return;
    RectangleF bar = rBar; bar.Inflate(4, 8);
    if (bar.Contains(e.Location)) { dragVol = true; SetVolAt(e.X); }
  }
  protected override void OnMouseMove(MouseEventArgs e) { base.OnMouseMove(e); if (dragVol) SetVolAt(e.X); }
  void SetVolAt(int x) { app.SetMusicVol((int)Math.Round((x - rBar.X) / rBar.Width * 100)); }
  protected override void OnMouseUp(MouseEventArgs e) {
    base.OnMouseUp(e);
    if (dragVol) { dragVol = false; return; }
    if (rShare.Contains(e.Location)) { app.OpenMusic("send"); return; }
    if (rListen.Contains(e.Location)) { app.OpenMusic("listen"); return; }
    if (app.MusicRole == null) return;
    if (rPrev.Contains(e.Location)) app.MusicCmd("prev");
    else if (rPlay.Contains(e.Location)) app.MusicCmd("playpause");
    else if (rNext.Contains(e.Location)) app.MusicCmd("next");
    else if (rVol.Contains(e.Location)) app.SetMusicVol(app.MusicVol > 0 ? 0 : 80);
    else if (rClose.Contains(e.Location)) app.MusicCmd("stop");
  }
  protected override void OnMouseWheel(MouseEventArgs e) { base.OnMouseWheel(e); if (app.MusicRole != null) app.SetMusicVol(app.MusicVol + (e.Delta > 0 ? 5 : -5)); }
}

public class PillForm : Form {
  OsApp app;
  Font fBig = new Font("Segoe UI Semibold", 13.5f);
  Font fMid = new Font("Segoe UI Semibold", 11f);
  Font fSmall = new Font("Segoe UI Semibold", 8.5f);
  Font fAvatar = new Font("Segoe UI Semibold", 15f, FontStyle.Regular, GraphicsUnit.Pixel);
  public PillForm(OsApp a) {
    app = a;
    SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
    FormBorderStyle = FormBorderStyle.None; ShowInTaskbar = false; TopMost = true; StartPosition = FormStartPosition.Manual;
    BackColor = Color.Black; Cursor = Cursors.Hand; Text = "Office Signal bar";
    int w = 282, h = 58;
    tip = new ToolTip();
    Rectangle wa = Screen.PrimaryScreen.WorkingArea;
    Bounds = new Rectangle(wa.Right - w - 16, wa.Bottom - h - 16, w, h);
    using (GraphicsPath p = new GraphicsPath()) {
      p.AddArc(0, 0, h, h, 90, 180); p.AddArc(w - h, 0, h, h, 270, 180); p.CloseFigure();
      Region = new Region(p);
    }
    LoadPos();
  }
  protected override bool ShowWithoutActivation { get { return true; } }
  protected override CreateParams CreateParams {
    get { CreateParams cp = base.CreateParams; cp.ExStyle |= 0x00000080 | 0x00000008; return cp; }
  }
  ToolTip tip;
  string lastTip = "";
  string[] miniKinds = { "red", "yellow", "green" };
  RectangleF[] miniRects = new RectangleF[3];
  string sentKind; DateTime sentAt;
  // a signal I send: the whole bar blinks in its colour for 10 seconds
  System.Windows.Forms.Timer sentBlink;
  bool sentOn;
  public void ShowSent(string kd) {
    sentKind = kd; sentAt = DateTime.Now; sentOn = false; Invalidate();
    if (sentBlink == null) {
      sentBlink = new System.Windows.Forms.Timer(); sentBlink.Interval = 450;
      sentBlink.Tick += delegate {
        if (sentKind == null || (DateTime.Now - sentAt).TotalSeconds >= 10) { sentBlink.Stop(); sentKind = null; sentOn = false; Invalidate(); return; }
        sentOn = !sentOn; TopMost = true; Invalidate();
      };
    }
    sentBlink.Stop(); sentBlink.Start();
  }
  RectangleF mPrev, mPlay, mNext, mVol;
  bool musicOn, musicOffer;
  RectangleF mListen;
  string MusicHit(Point p) {
    if (musicOffer) { RectangleF rl = mListen; rl.Inflate(3, 6); return rl.Contains(p) ? "listen" : null; }
    if (!musicOn) return null;
    RectangleF r;
    r = mPrev; r.Inflate(3, 6); if (r.Contains(p)) return "prev";
    r = mPlay; r.Inflate(2, 4); if (r.Contains(p)) return "playpause";
    r = mNext; r.Inflate(3, 6); if (r.Contains(p)) return "next";
    r = mVol; r.Inflate(3, 6); if (r.Contains(p)) return "vol";
    return null;
  }
  protected override void OnMouseWheel(MouseEventArgs e) { base.OnMouseWheel(e); if (app.MusicRole != null) app.SetMusicVol(app.MusicVol + (e.Delta > 0 ? 5 : -5)); }
  int MiniHit(Point p) { for (int i = 0; i < 3; i++) { RectangleF r = miniRects[i]; r.Inflate(4, 2); if (r.Contains(p)) return i; } return -1; }
  Point downPt, startLoc;
  bool pressing, moved;
  static string PosFile() { return Path.Combine(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeSignal"), "pill.txt"); }
  void LoadPos() {
    try {
      if (!File.Exists(PosFile())) return;
      string[] p = File.ReadAllText(PosFile()).Trim().Split(',');
      Point pt = new Point(int.Parse(p[0]), int.Parse(p[1]));
      foreach (Screen sc in Screen.AllScreens) {
        if (sc.WorkingArea.Contains(new Rectangle(pt, Size))) { Location = pt; return; }
      }
    } catch { }
  }
  protected override void OnMouseDown(MouseEventArgs e) {
    base.OnMouseDown(e);
    if (e.Button != MouseButtons.Left) return;
    pressing = true; moved = false; downPt = Cursor.Position; startLoc = Location;
  }
  protected override void OnMouseMove(MouseEventArgs e) {
    base.OnMouseMove(e);
    CheckHover(e.Location);
    if (!pressing) return;
    Point c = Cursor.Position;
    int dx = c.X - downPt.X, dy = c.Y - downPt.Y;
    if (!moved && Math.Abs(dx) + Math.Abs(dy) > 5) { moved = true; Cursor = Cursors.SizeAll; }
    if (moved) Location = new Point(startLoc.X + dx, startLoc.Y + dy);
  }
  int lastHov = -2;
  protected override void OnMouseHover(EventArgs e) { base.OnMouseHover(e); Invalidate(); }
  void CheckHover(Point p) { int hv = MiniHit(p); if (hv != lastHov) { lastHov = hv; Invalidate(); } }
  protected override void OnMouseUp(MouseEventArgs e) {
    base.OnMouseUp(e);
    if (!pressing) return;
    pressing = false;
    Cursor = Cursors.Hand;
    if (!moved && e.Button == MouseButtons.Left) {
      string mh = MusicHit(e.Location);
      if (mh == "vol") { app.SetMusicVol(app.MusicVol > 0 ? 0 : 80); return; }
      if (mh == "listen") { app.OpenMusic("listen"); return; }
      if (mh != null) { app.MusicCmd(mh); return; }
      int mi = MiniHit(e.Location);
      if (mi >= 0) {
        string kd = miniKinds[mi];
        app.Send("", kd);
        ShowSent(kd);
        return;
      }
    }
    if (moved) {
      Rectangle wa = Screen.FromPoint(Cursor.Position).WorkingArea;
      int x = Math.Max(wa.Left, Math.Min(Left, wa.Right - Width));
      int y = Math.Max(wa.Top, Math.Min(Top, wa.Bottom - Height));
      Location = new Point(x, y);
      try { Directory.CreateDirectory(Path.GetDirectoryName(PosFile())); File.WriteAllText(PosFile(), x + "," + y); } catch { }
    } else if (e.Button == MouseButtons.Left) {
      app.PillClicked();
    }
  }
  protected override void OnPaint(PaintEventArgs e) {
    Graphics g = e.Graphics; g.SmoothingMode = SmoothingMode.AntiAlias;
    int w = Width, h = Height;
    // the strongest lit signal colours the whole bar
    string top = null;
    foreach (string k in new string[] { "red", "yellow", "green", "live", "music", "msg" }) { if (app.Lit.Contains(k)) { top = k; break; } }
    bool mine = false;
    if (top == null && sentKind != null) { top = sentKind; mine = true; }
    Color bg = OsUi.PillBg;
    bool dark = mine ? sentOn : app.BlinkOn;
    if (top != null) bg = dark ? OsUi.KindDark(top) : OsUi.KindColor(top);
    Color ink = top == null ? OsUi.PillInk : (top == "yellow" && !dark ? OsUi.KindText("yellow") : Color.White);
    g.Clear(bg);
    using (GraphicsPath p = new GraphicsPath()) {
      p.AddArc(0, 0, h - 1, h - 1, 90, 180); p.AddArc(w - h, 0, h - 1, h - 1, 270, 180); p.CloseFigure();
      using (Pen pn = new Pen(top == null ? OsUi.PillLine : Color.FromArgb(90, Color.White), 1.5f)) g.DrawPath(pn, p);
    }
    float cy = h / 2f;
    musicOn = top == null && app.MusicRole != null;
    musicOffer = top == null && app.MusicRole == null && !string.IsNullOrEmpty(app.MusicOffer);
    if (musicOn || musicOffer) MusicUi.Note(g, 18, cy, Color.FromArgb(167, 139, 250));
    else using (Pen pen = new Pen(ink, 2f)) {
      pen.LineJoin = LineJoin.Round;
      g.DrawPolygon(pen, new PointF[] { new PointF(20, cy - 1), new PointF(38, cy - 9), new PointF(30, cy + 9), new PointF(27.5f, cy + 1.5f) });
    }
    if (musicOffer) {   // the colleague is sharing music: one Listen button
      mListen = new RectangleF(w - 86 - 74, cy - 14, 70, 28);
      TextRenderer.DrawText(g, app.MusicOffer + " is sharing music", fSmall, new Rectangle(44, 0, (int)mListen.X - 48, h), OsUi.PillInk, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.WordBreak);
      using (GraphicsPath lp = OsUi.Round(mListen, 14)) using (SolidBrush lb = new SolidBrush(Color.FromArgb(0, 186, 124))) g.FillPath(lb, lp);
      TextRenderer.DrawText(g, "Listen", fSmall, Rectangle.Round(mListen), Color.White, TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
    } else mListen = RectangleF.Empty;
    if (musicOn) {
      if (app.MusicState == "wait") {
        TextRenderer.DrawText(g, MusicUi.Status(app), fSmall, new Rectangle(44, 0, w - 44 - 86, h), OsUi.PillInk, TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.WordBreak);
        mPrev = mPlay = mNext = mVol = RectangleF.Empty;
      } else {
        mPrev = new RectangleF(46, cy - 12, 24, 24); mPlay = new RectangleF(74, cy - 14, 28, 28); mNext = new RectangleF(106, cy - 12, 24, 24); mVol = new RectangleF(136, cy - 12, 26, 24);
        MusicUi.Prev(g, mPrev, OsUi.PillInk); MusicUi.Play(g, mPlay, app.MusicPaused, Color.FromArgb(167, 139, 250), OsUi.PillBg); MusicUi.Next(g, mNext, OsUi.PillInk);
        MusicUi.Speaker(g, mVol, app.MusicVol, Color.FromArgb(139, 145, 150));
        TextRenderer.DrawText(g, app.MusicVol + "%", fSmall, new Point(162, (int)cy - 8), Color.FromArgb(139, 145, 150));
      }
    }
    if (top != null) {
      // the signal name in big letters, and who sent it
      string title = top == "msg" ? "New message" : top == "live" ? "Screen share" : top == "music" ? "Music - click to listen" : OsUi.KindLabel(top);
      RectangleF tr = new RectangleF(48, 6, w - 48 - 80, h / 2f);
      RectangleF fr = new RectangleF(48, h / 2f - 1, w - 48 - 80, h / 2f - 5);
      TextRenderer.DrawText(g, title, fMid, Rectangle.Round(tr), ink, TextFormatFlags.Left | TextFormatFlags.Bottom | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
      string who = mine ? "Sent" : app.AlertFrom;
      if (who != "") TextRenderer.DrawText(g, who, fSmall, Rectangle.Round(fr), Color.FromArgb(220, ink), TextFormatFlags.Left | TextFormatFlags.Top | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
    }
    int ax = w - 46, ay = (h - 32) / 2;
    if (app.Other != "" && top == null) OsUi.DrawAvatar(g, app.Other, new RectangleF(ax, ay, 32, 32), bg, fAvatar);
    float mx = w - 70, msz = 13;
    using (Pen sep = new Pen(top == null ? Color.FromArgb(58, 63, 68) : Color.FromArgb(90, Color.White), 1f)) g.DrawLine(sep, mx - 10, 12, mx - 10, h - 12);
    for (int i = 0; i < 3; i++) {
      RectangleF r = new RectangleF(mx, cy - 21.5f + i * 15, msz, msz);
      miniRects[i] = r;
      Color mc = OsUi.KindColor(miniKinds[i]);
      if (sentKind == miniKinds[i] && top == null) { using (SolidBrush gl = new SolidBrush(Color.FromArgb(110, mc))) g.FillEllipse(gl, r.X - 4, r.Y - 4, r.Width + 8, r.Height + 8); }
      using (SolidBrush b = new SolidBrush(mc)) g.FillEllipse(b, r);
      if (top != null) using (Pen rp = new Pen(Color.FromArgb(200, Color.White), 1.5f)) g.DrawEllipse(rp, r);
    }
    Point mp = PointToClient(Cursor.Position);
    int hov = ClientRectangle.Contains(mp) ? MiniHit(mp) : -1;
    string t = hov >= 0 ? "Send: " + OsUi.KindLabel(miniKinds[hov]) : app.TipText();
    if (t != lastTip) { lastTip = t; tip.SetToolTip(this, t); }
  }
}

public class OsApp : ApplicationContext {
  public string Name, Cid, Topic;
  string[] servers = { "https://ntfy.sh", "https://ntfy.envs.net" };
  public ChatForm Chat;
  public PillForm Pill;
  public Icon AppIcon;
  NotifyIcon tray;
  System.Windows.Forms.Timer watch, blink;
  public OsHotkeys keys;
  HashSet<string> seenKeys = new HashSet<string>();
  Dictionary<string, bool> conn = new Dictionary<string, bool>();
  public string Alert;
  public HashSet<string> Lit = new HashSet<string>();
  Dictionary<string, string> litText = new Dictionary<string, string>();
  Dictionary<string, DateTime> litAt = new Dictionary<string, DateTime>();
  const int LitSeconds = 10;
  public string TipText() {
    if (Lit.Count == 0) return "Messages";
    List<string> parts = new List<string>();
    foreach (string k in new string[] { "red", "yellow", "green", "live", "msg" }) { if (Lit.Contains(k) && litText.ContainsKey(k)) parts.Add(litText[k]); }
    return string.Join("\n", parts.ToArray());
  }
  public string AlertFrom = "";
  public string AlertText = "";
  string cfgDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OfficeSignal");
  public bool BlinkOn;
  public int Unread;
  public string Other = "";
  long lastOtherTime, seenSent;
  volatile bool running = true;
  EventWaitHandle showEvent;
  Random rnd = new Random();

  public OsApp(string name, string cid, string topic) {
    Name = name; Cid = cid; Topic = topic;
    try { ServicePointManager.DefaultConnectionLimit = 64; ServicePointManager.Expect100Continue = false; } catch { }
    try { OsNative.SetCurrentProcessExplicitAppUserModelID("RoboTalent.OfficeSignal"); } catch { }
    try { OsUi.SetTheme(!(File.Exists(Path.Combine(cfgDir, "theme.txt")) && File.ReadAllText(Path.Combine(cfgDir, "theme.txt")).Trim() == "dark")); } catch { OsUi.SetTheme(true); }
    AppIcon = OsUi.MakeIcon(64);
    OsUi.EmoFile = Path.Combine(SoundDir(), "emoji1.png");
    LoadVoice(); FetchSounds(); LoadMine(); SnowField.LoadSetting();
    Chat = new ChatForm(this);
    IntPtr h1 = Chat.Handle;
    Pill = new PillForm(this);
    IntPtr h2 = Pill.Handle;
    Strip = new MusicStrip(this);
    Chat.LocationChanged += delegate { Strip.Follow(); };
    Chat.SizeChanged += delegate { Strip.Follow(); };
    Chat.VisibleChanged += delegate { Strip.Follow(); };
    tray = new NotifyIcon();
    tray.Icon = OsUi.MakeIcon(32); tray.Text = "Office Signal"; tray.Visible = true;
    ContextMenuStrip menu = new ContextMenuStrip();
    menu.Items.Add("Open Messages", null, delegate { ShowChat(); });
    menu.Items.Add("Quit", null, delegate { Shutdown(); });
    tray.ContextMenuStrip = menu;
    tray.DoubleClick += delegate { ShowChat(); };
    try {
      keys = new OsHotkeys(cfgDir);
      keys.Pressed += delegate(int id) {
        if (id == 4) { ShowChat(); return; }
        if (id == 5) { MusicCmd("playpause"); return; }
        string kd = id == 1 ? "red" : id == 2 ? "yellow" : "green";
        Send("", kd); Pill.ShowSent(kd);
        if (!ChatShown()) { if (!Pill.Visible) Pill.Show(); Pill.TopMost = true; }
      };
    } catch { }
    watch = new System.Windows.Forms.Timer(); watch.Interval = 500; watch.Tick += delegate { Watch(); }; watch.Start();
    blink = new System.Windows.Forms.Timer(); blink.Interval = 450;
    blink.Tick += delegate {
      BlinkOn = !BlinkOn;
      List<string> old = new List<string>();
      foreach (KeyValuePair<string, DateTime> kv in litAt) if ((DateTime.Now - kv.Value).TotalSeconds > (kv.Key == "music" ? 60 : LitSeconds)) old.Add(kv.Key);
      foreach (string k in old) ClearKind(k);
      Pill.TopMost = true; Pill.Invalidate();
    };
    bool createdNew;
    showEvent = new EventWaitHandle(false, EventResetMode.AutoReset, "Local\\OfficeSignalShow", out createdNew);
    Thread waiter = new Thread(delegate() {
      while (running) { try { if (showEvent.WaitOne(1000)) Ui(delegate { ShowChat(); }); } catch { Thread.Sleep(1000); } }
    });
    waiter.IsBackground = true; waiter.Start();
    Thread loader = new Thread(LoadAndListen); loader.IsBackground = true; loader.Start();
    ShowChat();
  }

  public void Ui(MethodInvoker a) {
    try { if (Chat != null && Chat.IsHandleCreated && !Chat.IsDisposed) Chat.BeginInvoke(a); } catch { }
  }
  public bool AnyConnected() { lock (conn) { foreach (bool b in conn.Values) if (b) return true; } return false; }
  public string StatusText() {
    if (!AnyConnected()) return "Offline - retrying...";
    return Other != "" ? Other + " - connected" : "Connected";
  }
  void SetConn(string s, bool on) {
    bool changed;
    lock (conn) { bool old; changed = !conn.TryGetValue(s, out old) || old != on; conn[s] = on; }
    if (changed) Ui(delegate { Chat.Head.Invalidate(); });
  }
  public bool ChatActive() {
    return Chat.Visible && Chat.WindowState != FormWindowState.Minimized && Form.ActiveForm == Chat;
  }
  public void ShowChat() {
    ClearAlert();
    Unread = 0;
    if (!Chat.Visible) Chat.Show();
    if (Chat.WindowState == FormWindowState.Minimized) Chat.WindowState = FormWindowState.Normal;
    Chat.Activate(); Chat.BringToFront();
    Chat.FocusInput();
    Pill.Invalidate();
    Watch();
  }
  void ClearAlert() { Alert = null; AlertFrom = ""; AlertText = ""; Lit.Clear(); litText.Clear(); litAt.Clear(); blink.Stop(); Pill.Invalidate(); }
  void ClearKind(string k) {
    Lit.Remove(k); litText.Remove(k); litAt.Remove(k);
    if (Lit.Count == 0) { Alert = null; blink.Stop(); }
    Pill.Invalidate();
  }
  // ---- voice: Windows reads a short text when a signal or message arrives ----
  public bool VoiceOn = true;
  public string[] VoiceText = { "Emergency, {name}", "Come please, {name}", "Call off, {name}", "Message from {name}" };
  System.Speech.Synthesis.SpeechSynthesizer synth;
  string VoiceFile() { return Path.Combine(cfgDir, "voice.txt"); }
  public void LoadVoice() {
    try {
      if (!File.Exists(VoiceFile())) return;
      string[] l = File.ReadAllLines(VoiceFile(), Encoding.UTF8);
      if (l.Length > 0) VoiceOn = l[0].Trim() != "off";
      for (int i = 0; i < 4 && i + 1 < l.Length; i++) VoiceText[i] = l[i + 1];
    } catch { }
  }
  public void SaveVoice() {
    try { Directory.CreateDirectory(cfgDir); List<string> l = new List<string>(); l.Add(VoiceOn ? "on" : "off"); l.AddRange(VoiceText); File.WriteAllLines(VoiceFile(), l.ToArray(), new UTF8Encoding(false)); } catch { }
  }
  public static int VoiceIndex(string kind) { if (kind == "red") return 0; if (kind == "yellow") return 1; if (kind == "green") return 2; if (kind == "msg") return 3; return -1; }
  // recorded voices (sounds\red.mp3, yellow.mp3, green.mp3), downloaded from GitHub once
  // change SoundsVer when the files in sounds/ on GitHub change, so both PCs download them again
  const string SoundsVer = "4";
  string SoundDir() { return Path.Combine(Path.Combine(cfgDir, "sounds"), SoundsVer); }
  public void FetchSounds() {
    ThreadPool.QueueUserWorkItem(delegate {
      foreach (string k0 in new string[] { "red", "yellow", "green", "msg", "joke", "cry", "angry", "cringe", "heart", "india", "food", "danger", "fx1", "fx2", "fx3", "fx4", "fx5", "fx6", "police", "police.vid", "nod", "lick", "emoji1.png" }) {
        string k = k0.IndexOf('.') > 0 ? k0 : k0 + ".wav";
        try {
          string f = Path.Combine(SoundDir(), k);
          if (File.Exists(f) && new FileInfo(f).Length > 1000) continue;
          Directory.CreateDirectory(SoundDir());
          using (WebClient wc = new WebClient()) { wc.DownloadFile("https://raw.githubusercontent.com/redaadlany/office-signal/main/sounds/" + k + "?v=" + SoundsVer, f + ".tmp"); }
          if (new FileInfo(f + ".tmp").Length > 1000) { if (File.Exists(f)) File.Delete(f); File.Move(f + ".tmp", f); } else File.Delete(f + ".tmp");
        } catch { try { File.Delete(Path.Combine(SoundDir(), k + ".tmp")); } catch { } }
      }
    });
  }
  System.Media.SoundPlayer player;
  DateTime wavUntil = DateTime.MinValue;
  bool mp3On;
  // true while a sound effect is playing (used to light the stop button)
  public bool SoundPlaying() {
    if (DateTime.Now < wavUntil) return true;
    if (!mp3On) return false;
    try {
      StringBuilder sb = new StringBuilder(64);
      OsNative.mciSendString("status osfx mode", sb, 64, IntPtr.Zero);
      if (sb.ToString() == "playing") return true;
    } catch { }
    mp3On = false; return false;
  }
  // stops every sound now (mine or the one my colleague sent)
  public void StopSounds() {
    OsUi.ClipKey = "";
    try { if (player != null) player.Stop(); } catch { }
    wavUntil = DateTime.MinValue;
    try { OsNative.mciSendString("stop osfx", null, 0, IntPtr.Zero); OsNative.mciSendString("close osfx", null, 0, IntPtr.Zero); } catch { }
    mp3On = false;
    try { if (synth != null) synth.SpeakAsyncCancelAll(); } catch { }
  }
  static double WavSeconds(string f) {
    try {
      byte[] h = new byte[44];
      using (FileStream fs = File.OpenRead(f)) { fs.Read(h, 0, 44); int rate = BitConverter.ToInt32(h, 28); if (rate > 0) return (fs.Length - 44) / (double)rate; }
    } catch { }
    return 3;
  }
  bool PlayFile(string kind) {
    // no message "ding" on top of the police video; any other sound ends the video
    if (kind == "msg" && VoiceOn && OsUi.ClipPlaying()) return true;
    if (kind != "police") OsUi.ClipKey = "";
    string f = Path.Combine(SoundDir(), kind + ".wav");
    if (!File.Exists(f)) return false;
    try {
      if (player != null) { player.Stop(); player.Dispose(); }
      player = new System.Media.SoundPlayer(f); player.Load(); player.Play();
      wavUntil = DateTime.Now.AddSeconds(WavSeconds(f));
      return true;
    } catch { return false; }
  }
  public void Speak(string kind, string from, bool test) {
    if (!VoiceOn && !test) return;
    int i = VoiceIndex(kind); if (i < 0) return;
    if (PlayFile(kind)) return;
    string t = (VoiceText[i] ?? "").Replace("{name}", from ?? "").Trim().Trim(',').Trim();
    if (t == "") return;
    try {
      if (synth == null) { synth = new System.Speech.Synthesis.SpeechSynthesizer(); synth.Volume = 70; synth.Rate = 0; }
      synth.SpeakAsyncCancelAll(); synth.SpeakAsync(t);
    } catch { }
  }
  // ---- music from Chrome: a small page (music.html) shares a tab's sound with WebRTC ----
  string MusicPage() { return Path.Combine(cfgDir, "music.html"); }
  void FetchMusicPage() {
    try {
      using (WebClient wc = new WebClient()) { wc.Encoding = Encoding.UTF8; string h = wc.DownloadString("https://raw.githubusercontent.com/redaadlany/office-signal/main/music.html?t=" + DateTime.UtcNow.Ticks); if (h.Contains("Office Signal - Music")) File.WriteAllText(MusicPage(), h, new UTF8Encoding(false)); }
    } catch { }
  }
  public static string FindBrowser() {
    string[] c = {
      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Google\Chrome\Application\chrome.exe"),
      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Google\Chrome\Application\chrome.exe"),
      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), @"Google\Chrome\Application\chrome.exe"),
      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), @"Microsoft\Edge\Application\msedge.exe"),
      Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), @"Microsoft\Edge\Application\msedge.exe") };
    foreach (string f in c) if (File.Exists(f)) return f;
    return null;
  }
  // ---- music state (the Chrome page runs hidden; Office Signal shows the controls) ----
  public string MusicRole;            // null, "send" or "listen"
  public string MusicState = "";      // what the page says: wait, on, listening, stopped
  public string MusicFrom = "";
  public int MusicListeners;
  public int MusicVol = 80;
  public bool MusicPaused;
  public string MusicOffer;
  DateTime offerSeen = DateTime.MinValue, lastBeat = DateTime.MinValue;           // name of the colleague sharing music right now (to show Listen)
  public bool MusicActive { get { return MusicRole != null && (MusicState == "on" || MusicState == "listening"); } }
  DateTime duckUntil = DateTime.MinValue, musicSeen = DateTime.MinValue;
  bool musicStop, musicAnnounced;
  int musicPort;
  IntPtr musicWnd = IntPtr.Zero;
  public MusicStrip Strip;
  public void Duck() { duckUntil = DateTime.Now.AddSeconds(5); }
  // tiny local web server: the music page asks it what to do (volume, stop) and says how it is going
  void StartMusicServer() {
    if (musicPort != 0) return;
    for (int port = 47213; port < 47233 && musicPort == 0; port++) {
      try {
        TcpListener l = new TcpListener(IPAddress.Loopback, port); l.Start(); musicPort = port;
        Thread t = new Thread(delegate() {
          while (running) {
            try {
              using (TcpClient c = l.AcceptTcpClient()) {
                c.ReceiveTimeout = 2000;
                NetworkStream ns = c.GetStream();
                byte[] buf = new byte[4096]; int n = ns.Read(buf, 0, buf.Length);
                string req = Encoding.ASCII.GetString(buf, 0, Math.Max(0, n));
                string line = req.Split('\n')[0];
                string path = ""; { string[] ws = line.Split(' '); if (ws.Length > 1) { path = ws[1]; int qq = path.IndexOf('?'); if (qq >= 0) path = path.Substring(0, qq); } }
                if (path == "/music.html") {
                  byte[] hb = File.Exists(MusicPage()) ? File.ReadAllBytes(MusicPage()) : new byte[0];
                  byte[] hh = Encoding.ASCII.GetBytes("HTTP/1.1 200 OK\r\nContent-Type: text/html; charset=utf-8\r\nCache-Control: no-store\r\nContent-Length: " + hb.Length + "\r\nConnection: close\r\n\r\n");
                  ns.Write(hh, 0, hh.Length); ns.Write(hb, 0, hb.Length); continue;
                }
                if (path != "/ctl") { byte[] nf = Encoding.ASCII.GetBytes("HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n"); ns.Write(nf, 0, nf.Length); continue; }
                string q = ""; int qi = line.IndexOf('?'); if (qi >= 0) { int sp = line.IndexOf(' ', qi); q = line.Substring(qi + 1, (sp > qi ? sp : line.Length) - qi - 1); }
                Dictionary<string, string> a2 = new Dictionary<string, string>();
                foreach (string kv in q.Split('&')) { int e = kv.IndexOf('='); if (e > 0) a2[kv.Substring(0, e)] = Uri.UnescapeDataString(kv.Substring(e + 1)); }
                string st; a2.TryGetValue("state", out st);
                string ls; a2.TryGetValue("n", out ls);
                string fr; a2.TryGetValue("from", out fr);
                Ui(delegate { MusicReport(st ?? "", ls, fr); });
                int v = MusicVol; if (DateTime.Now < duckUntil) v = (int)(v * 0.8);
                string body = "{\"vol\":" + v + ",\"stop\":" + (musicStop ? "true" : "false") + "}";
                string resp = "HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nAccess-Control-Allow-Origin: *\r\nAccess-Control-Allow-Private-Network: true\r\nCache-Control: no-store\r\nContent-Length: " + Encoding.ASCII.GetByteCount(body) + "\r\nConnection: close\r\n\r\n" + body;
                byte[] rb = Encoding.ASCII.GetBytes(resp); ns.Write(rb, 0, rb.Length);
              }
            } catch { Thread.Sleep(50); }
          }
        });
        t.IsBackground = true; t.Start();
      } catch { }
    }
  }
  void MusicReport(string st, string listeners, string from) {
    if (MusicRole == null) return;
    musicSeen = DateTime.Now;
    if (listeners != null) { int k; if (int.TryParse(listeners, out k)) MusicListeners = k; }
    if (!string.IsNullOrEmpty(from)) MusicFrom = from;
    string old = MusicState; MusicState = st;
    if (st == "on" || st == "listening") {
      HideMusicWindow();
      if (MusicRole == "send" && !musicAnnounced) { musicAnnounced = true; Send("Sharing music - click the bar to listen", "music"); }
    }
    if (st == "stopped" && MusicRole == "listen") MusicOffer = null;
    if (st == "stopped" && MusicRole != null && old != "stopped") { EndMusic(false); return; }
    if (old != st) RefreshMusicUi();
  }
  // the listener's Chrome window is hidden as soon as it appears
  void HideSoon() {
    int tries = 0;
    System.Windows.Forms.Timer t = new System.Windows.Forms.Timer(); t.Interval = 150;
    t.Tick += delegate { tries++; IntPtr w = OsNative.FindWindow(null, "Office Signal - Music"); if (w != IntPtr.Zero) { musicWnd = w; OsNative.ShowWindow(w, 0); } if ((w != IntPtr.Zero && tries > 20) || tries > 100 || MusicRole != "listen") { t.Stop(); t.Dispose(); } };
    t.Start();
  }
  void HideMusicWindow() {
    if (musicWnd == IntPtr.Zero) musicWnd = OsNative.FindWindow(null, "Office Signal - Music");
    if (musicWnd != IntPtr.Zero) OsNative.ShowWindow(musicWnd, 0);
  }
  public void RefreshMusicUi() {
    if (Strip != null) Strip.Follow();
    Pill.Invalidate();
  }
  public void OpenMusic(string role) {
    if (MusicRole != null) EndMusic(true);
    StartMusicServer();
    ThreadPool.QueueUserWorkItem(delegate {
      FetchMusicPage();   // always the newest page (the old copy stays if the download fails)
      Ui(delegate {
        if (!File.Exists(MusicPage())) { MessageBox.Show(Chat, "The music page could not be downloaded. Check the internet and try again.", "Office Signal"); return; }
        string br = FindBrowser();
        if (br == null) { MessageBox.Show(Chat, "Google Chrome is needed to share music.", "Office Signal"); return; }
        musicSeen = DateTime.Now; MusicRole = role; MusicState = "wait"; MusicPaused = false; musicStop = false; musicAnnounced = false; musicWnd = IntPtr.Zero; MusicListeners = 0;
        string url = (musicPort != 0 ? "http://127.0.0.1:" + musicPort + "/music.html" : "file:///" + MusicPage().Replace('\\', '/').Replace(" ", "%20")) + "#role=" + role + "&topic=" + Uri.EscapeDataString(Topic) + "&name=" + Uri.EscapeDataString(Name) + "&port=" + musicPort + "&auto=1";
        Rectangle wa = Screen.PrimaryScreen.WorkingArea;
        string args = "--app=\"" + url + "\" --window-size=420,320";
        if (role == "send") args += " --window-position=" + (wa.Left + (wa.Width - 420) / 2) + "," + (wa.Top + (wa.Height - 320) / 2);
        // the listener runs in its own small Chrome profile, where music may start without a click
        if (role == "listen") args += " --user-data-dir=\"" + Path.Combine(cfgDir, "chrome") + "\" --autoplay-policy=no-user-gesture-required --no-first-run --no-default-browser-check --disable-background-timer-throttling --disable-renderer-backgrounding --disable-backgrounding-occluded-windows --window-position=-4000,-4000";
        try { System.Diagnostics.Process.Start(br, args); } catch { }
        if (role == "listen") HideSoon();
        RefreshMusicUi();
      });
    });
  }
  public void EndMusic(bool tellPage) {
    if (MusicRole == null) return;
    bool wasSend = MusicRole == "send" && musicAnnounced;
    musicStop = true;
    IntPtr w = musicWnd != IntPtr.Zero ? musicWnd : OsNative.FindWindow(null, "Office Signal - Music");
    System.Windows.Forms.Timer t = new System.Windows.Forms.Timer(); t.Interval = 1500;
    t.Tick += delegate { t.Stop(); t.Dispose(); if (w != IntPtr.Zero) OsNative.PostMessage(w, 0x0010, IntPtr.Zero, IntPtr.Zero); musicStop = false; };
    t.Start();
    MusicRole = null; MusicState = ""; MusicListeners = 0; musicWnd = IntPtr.Zero;
    if (wasSend) Send("stop", "musicctl");
    RefreshMusicUi();
  }
  // play / pause / next / prev: the PC that shares presses the media keys for its Chrome tab
  public void MusicCmd(string c) {
    if (MusicRole == null) return;
    if (c == "stop") { EndMusic(true); return; }
    if (c == "playpause") MusicPaused = !MusicPaused;
    if (MusicRole == "send") PressMedia(c); else Send(c, "musicctl");
    RefreshMusicUi();
  }
  static void PressMedia(string c) {
    if (c == "playpause") OsNative.MediaKey(0xB3);
    else if (c == "next") OsNative.MediaKey(0xB0);
    else if (c == "prev") OsNative.MediaKey(0xB1);
  }
  public void SetMusicVol(int v) { MusicVol = Math.Max(0, Math.Min(100, v)); RefreshMusicUi(); }
  void HandleMusicCtl(string c, string from) {
    if (c == "stop") { MusicOffer = null; if (MusicRole == "listen") EndMusic(true); ClearKind("music"); RefreshMusicUi(); return; }
    if (c == "on") { offerSeen = DateTime.Now; if (MusicOffer != from) { MusicOffer = from; RefreshMusicUi(); } return; }
    if (MusicRole == "send") { if (c == "playpause") MusicPaused = !MusicPaused; PressMedia(c); RefreshMusicUi(); }
  }
  public void PlayJoke() { Duck(); if (VoiceOn) PlayFile("joke"); }
  public void PlayCry() { Duck(); if (VoiceOn) PlayFile("cry"); }
  public void PlayAngry() { Duck(); if (VoiceOn) PlayFile("angry"); }
  public void PlayCringe() { Duck(); if (VoiceOn) PlayFile("cringe"); }
  public void PlayHeart() { Duck(); if (VoiceOn) PlayFile("heart"); }
  public void PlayIndia() { Duck(); if (VoiceOn) PlayFile("india"); }
  public void PlayFood() { Duck(); if (VoiceOn) PlayFile("food"); }
  public void PlayDanger() { Duck(); if (VoiceOn) PlayFile("danger"); }
  public void PlayNod() { Duck(); if (VoiceOn) PlayFile("nod"); }
  public void PlayLick() { Duck(); if (VoiceOn) PlayFile("lick"); }
  // the police video: the picture plays inside the message, the sound from police.wav
  public void PlayPolice(string key) {
    Duck();
    if (!OsUi.LoadClip(Path.Combine(SoundDir(), "police.vid"))) FetchSounds();
    if (VoiceOn) PlayFile("police");
    OsUi.ClipStart = DateTime.Now; OsUi.ClipKey = key;
  }
  // ---- "My creations": the user's own mix of text, emoji, picture and sound (kept in mine\ on this PC) ----
  public List<OwnItem> Mine = new List<OwnItem>();
  public static readonly string[] SndExts = { ".mp3", ".wav", ".m4a", ".wma" };
  string MineDir() { return Path.Combine(cfgDir, "mine"); }
  string OwnCache() { return Path.Combine(cfgDir, "owncache"); }
  void LoadMine() {
    try {
      if (!Directory.Exists(MineDir())) return;
      string[] dirs = Directory.GetDirectories(MineDir()); Array.Sort(dirs, StringComparer.Ordinal);
      foreach (string dir in dirs) {
        try {
          string f = Path.Combine(dir, "info.txt"); if (!File.Exists(f)) continue;
          string[] l = File.ReadAllLines(f, Encoding.UTF8); if (l.Length < 6) continue;
          OwnItem it = new OwnItem(); it.Id = Path.GetFileName(dir); it.Dir = dir;
          it.Say = l[0]; it.Emo = l[1]; it.SndExt = l[2]; it.SndName = l[3];
          int.TryParse(l[4], out it.PicW); int.TryParse(l[5], out it.PicH);
          if (it.SndExt != "" && !File.Exists(it.SndFile)) { it.SndExt = ""; it.SndName = ""; }
          if (!File.Exists(it.PicFile)) { it.PicW = 0; it.PicH = 0; }
          Mine.Add(it);
        } catch { }
      }
    } catch { }
  }
  // picChanged / sndChanged: false keeps the saved file as it is
  public bool SaveMine(OwnItem it, string say, string emo, bool picChanged, Bitmap pic, bool sndChanged, byte[] snd, string sndExt, string sndName) {
    try {
      StopSounds();   // the old sound file may still be open
      bool isNew = it.Id == "";
      if (isNew) { it.Id = DateTime.UtcNow.Ticks.ToString("D20", CultureInfo.InvariantCulture); it.Dir = Path.Combine(MineDir(), it.Id); }
      Directory.CreateDirectory(it.Dir);
      if (picChanged) {
        it.PicUrl = null; it.PicW = 0; it.PicH = 0;
        if (pic != null) {
          byte[] jpg = Jpeg(pic, 900, 88L);
          File.WriteAllBytes(it.PicFile, jpg);
          using (MemoryStream ms = new MemoryStream(jpg)) using (Image im = Image.FromStream(ms)) { it.PicW = im.Width; it.PicH = im.Height; }
        } else if (File.Exists(it.PicFile)) File.Delete(it.PicFile);
      }
      if (sndChanged) {
        it.SndUrl = null;
        if (it.SndExt != "" && File.Exists(it.SndFile)) File.Delete(it.SndFile);
        it.SndExt = ""; it.SndName = "";
        if (snd != null) { it.SndExt = sndExt; it.SndName = sndName; File.WriteAllBytes(it.SndFile, snd); }
      }
      it.Say = say; it.Emo = emo;
      File.WriteAllLines(Path.Combine(it.Dir, "info.txt"), new string[] { it.Say, it.Emo, it.SndExt, it.SndName, it.PicW.ToString(CultureInfo.InvariantCulture), it.PicH.ToString(CultureInfo.InvariantCulture) }, new UTF8Encoding(false));
      if (isNew) Mine.Add(it);
      return true;
    } catch (Exception ex) { MessageBox.Show(Chat, "This could not be saved: " + ex.Message, "Office Signal"); return false; }
  }
  public void DeleteMine(OwnItem it) {
    StopSounds();
    Mine.Remove(it);
    try { if (it.Id != "" && Directory.Exists(it.Dir)) Directory.Delete(it.Dir, true); } catch { }
  }
  string UploadMine(string file, string name) {
    byte[] data = File.ReadAllBytes(file);
    foreach (string s in servers) { string u = PutFile(s + "/" + Topic + "-files", data, name, 60000); if (!string.IsNullOrEmpty(u)) return u; }
    return null;
  }
  public void SendMine(OwnItem it) {
    if (it.Busy) return;
    it.Busy = true;
    Image preview = null;
    if (it.PicW > 0) { try { preview = Image.FromStream(new MemoryStream(File.ReadAllBytes(it.PicFile))); } catch { } }
    if (it.SndExt != "") PlayOwnFile(it.SndFile, false);
    ThreadPool.QueueUserWorkItem(delegate {
      bool ok = true;
      string pu = null, su = "";
      try {
        // the free server keeps a file 3 hours: a link is used again for 90 minutes, then the file is sent again
        if (it.PicW > 0) {
          if (it.PicUrl == null || (DateTime.UtcNow - it.PicAt).TotalMinutes > 90) { it.PicUrl = UploadMine(it.PicFile, "picture.jpg"); it.PicAt = DateTime.UtcNow; }
          pu = it.PicUrl; if (pu == null) ok = false;
        }
        if (ok && it.SndExt != "") {
          if (it.SndUrl == null || (DateTime.UtcNow - it.SndAt).TotalMinutes > 90) { it.SndUrl = UploadMine(it.SndFile, "sound" + it.SndExt); it.SndAt = DateTime.UtcNow; }
          su = it.SndUrl ?? ""; if (su == "") ok = false;
        }
      } catch { ok = false; }
      Ui(delegate {
        it.Busy = false;
        if (!ok) { MessageBox.Show(Chat, "Your creation could not be sent. Check the internet and try again.", "Office Signal"); return; }
        SendMsg(it.FullText, "own", pu, preview, it, su);
      });
    });
  }
  // only files sent through the message servers are opened
  bool OwnUrl(string u) {
    if (string.IsNullOrEmpty(u)) return false;
    foreach (string s in servers) if (u.StartsWith(s + "/file/", StringComparison.OrdinalIgnoreCase)) return true;
    return false;
  }
  // always: true plays it even when the voice is off (the Listen button)
  public void PlayOwnFile(string f, bool always) {
    Duck();
    if (!VoiceOn && !always) return;
    StopSounds(); PlayMp3(f);
  }
  public void PlayOwnBytes(byte[] data, string ext) {
    try {
      StopSounds();
      Directory.CreateDirectory(OwnCache());
      string f = Path.Combine(OwnCache(), "listen" + ext);
      File.WriteAllBytes(f, data); PlayOwnFile(f, true);
    } catch { }
  }
  public void PlayOwn(string url, string ext) {
    if (!OwnUrl(url) || Array.IndexOf(SndExts, ext) < 0) return;
    Duck();
    if (!VoiceOn) return;
    ThreadPool.QueueUserWorkItem(delegate {
      try {
        Directory.CreateDirectory(OwnCache());
        foreach (string old in Directory.GetFiles(OwnCache())) { try { if ((DateTime.UtcNow - File.GetLastWriteTimeUtc(old)).TotalDays > 2) File.Delete(old); } catch { } }
        long hsh = 1469598103934665603L;
        foreach (char ch in url) hsh = unchecked((hsh ^ ch) * 1099511628211L);
        string f = Path.Combine(OwnCache(), hsh.ToString("x16", CultureInfo.InvariantCulture) + ext);
        if (!File.Exists(f)) {
          byte[] data;
          using (WebClient wc = new WebClient()) data = wc.DownloadData(url);
          File.WriteAllBytes(f, data);
        }
        Ui(delegate { PlayOwnFile(f, false); });
      } catch { }
    });
  }
  // ---- sounds from myinstants.com (Morocco page), loaded on the PC and cached ----
  public List<string[]> WebFx = new List<string[]>();
  // GIPHY key for the GIF page (saved on this PC in giphy.txt)
  public string GiphyKey() {
    try { string f = Path.Combine(cfgDir, "giphy.txt"); if (File.Exists(f)) { string k = File.ReadAllText(f).Trim(); if (k != "") return k; } } catch { }
    return OsUi.GiphyKey;
  }
  public void SetGiphyKey(string k) { try { Directory.CreateDirectory(cfgDir); File.WriteAllText(Path.Combine(cfgDir, "giphy.txt"), k ?? ""); } catch { } }
  // sounds hidden from the Sound effects page (saved on this PC in fxhidden.txt)
  List<string> fxHidden;
  public bool FxHidden(string id) {
    if (fxHidden == null) { fxHidden = new List<string>(); try { string f = Path.Combine(cfgDir, "fxhidden.txt"); if (File.Exists(f)) fxHidden.AddRange(File.ReadAllLines(f, Encoding.UTF8)); } catch { } }
    return fxHidden.Contains(id);
  }
  public void SetFxHidden(string id, bool hide) {
    FxHidden(id);
    if (hide) { if (!fxHidden.Contains(id)) fxHidden.Add(id); } else fxHidden.Remove(id);
    try { Directory.CreateDirectory(cfgDir); File.WriteAllLines(Path.Combine(cfgDir, "fxhidden.txt"), fxHidden.ToArray(), Encoding.UTF8); } catch { }
  }
  public string WebFxState = "";
  bool webFxStarted;
  static string WebGet(string u) {
    using (WebClient wc = new WebClient()) {
      wc.Encoding = Encoding.UTF8;
      wc.Headers[HttpRequestHeader.UserAgent] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36";
      return wc.DownloadString(u);
    }
  }
  public void LoadWebFx() {
    if (webFxStarted) return;
    webFxStarted = true;
    string cache = Path.Combine(cfgDir, "myinstants.txt");
    try { if (File.Exists(cache)) foreach (string line in File.ReadAllLines(cache, Encoding.UTF8)) { string[] p = line.Split('\t'); if (p.Length == 2) WebFx.Add(p); } } catch { }
    WebFxState = WebFx.Count > 0 ? "ok" : "loading";
    SynchronizationContext ui = SynchronizationContext.Current;
    ThreadPool.QueueUserWorkItem(delegate {
      List<string[]> got = new List<string[]>();
      List<string> seen = new List<string>();
      for (int pg = 1; pg <= 15; pg++) {
        string html = null;
        try { html = WebGet("https://www.myinstants.com/en/index/ma/" + (pg > 1 ? "?page=" + pg.ToString(CultureInfo.InvariantCulture) : "")); } catch { }
        if (html == null) break;
        int added = 0;
        foreach (System.Text.RegularExpressions.Match mt in System.Text.RegularExpressions.Regex.Matches(html, @"play\('(/media/sounds/[^']+\.mp3)'[\s\S]*?class=""instant-link[^""]*""[^>]*>([^<]*)<")) {
          string path = mt.Groups[1].Value;
          if (seen.Contains(path)) continue;
          seen.Add(path);
          string title = WebUtility.HtmlDecode(mt.Groups[2].Value).Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ').Trim();
          if (title == "") continue;
          got.Add(new string[] { title, "https://www.myinstants.com" + path }); added++;
        }
        if (added == 0) break;
      }
      if (got.Count > 0) {
        try {
          List<string> lines = new List<string>(); foreach (string[] s in got) lines.Add(s[0] + "\t" + s[1]);
          Directory.CreateDirectory(cfgDir); File.WriteAllLines(cache, lines.ToArray(), Encoding.UTF8);
        } catch { }
      }
      SendOrPostCallback done = delegate {
        if (got.Count > 0) { WebFx = got; WebFxState = "ok"; } else if (WebFx.Count == 0) WebFxState = "fail";
        if (got.Count == 0) webFxStarted = false;
        try { Chat.FxChanged(); } catch { }
      };
      if (ui != null) ui.Post(done, null); else done(null);
    });
  }
  // plays a myinstants mp3 (downloaded once into the fxcache folder)
  public void PlayWebFx(string url) {
    if (url == null || !url.StartsWith("https://www.myinstants.com/media/sounds/", StringComparison.OrdinalIgnoreCase) || !url.EndsWith(".mp3", StringComparison.OrdinalIgnoreCase)) return;
    Duck();
    if (!VoiceOn) return;
    string name = Path.GetFileName(new Uri(url).AbsolutePath);
    foreach (char ch in Path.GetInvalidFileNameChars()) name = name.Replace(ch, '_');
    string dir = Path.Combine(cfgDir, "fxcache"), f = Path.Combine(dir, name);
    SynchronizationContext ui = SynchronizationContext.Current;
    if (File.Exists(f) && new FileInfo(f).Length > 500) { PlayMp3(f); return; }
    ThreadPool.QueueUserWorkItem(delegate {
      try {
        Directory.CreateDirectory(dir);
        using (WebClient wc = new WebClient()) {
          wc.Headers[HttpRequestHeader.UserAgent] = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36";
          wc.DownloadFile(url, f + ".tmp");
        }
        if (File.Exists(f)) File.Delete(f);
        File.Move(f + ".tmp", f);
        if (ui != null) ui.Post(delegate { PlayMp3(f); }, null); else PlayMp3(f);
      } catch { try { File.Delete(f + ".tmp"); } catch { } }
    });
  }
  void PlayMp3(string f) {
    try {
      OsNative.mciSendString("close osfx", null, 0, IntPtr.Zero);
      if (OsNative.mciSendString("open \"" + f + "\" type mpegvideo alias osfx", null, 0, IntPtr.Zero) == 0) { OsNative.mciSendString("play osfx", null, 0, IntPtr.Zero); mp3On = true; }
    } catch { }
  }
  public void PlayFx(string name) { int i = OsUi.FxIndex(name); if (i < 0) return; Duck(); if (VoiceOn) PlayFile(OsUi.FxKeys[i]); }
  void StartAlert(string kind, string from, string text) { StartAlert(kind, from, text, true); }
  void StartAlert(string kind, string from, string text, bool speak) {
    if (kind != "music") Duck();
    if (speak) Speak(kind, from, false);
    Alert = kind; AlertFrom = from; AlertText = text ?? ""; BlinkOn = false;
    if (OsUi.IsSignal(kind)) { foreach (string o in new string[] { "red", "yellow", "green" }) { if (o != kind) { Lit.Remove(o); litText.Remove(o); litAt.Remove(o); } } }
    Lit.Add(kind);
    litAt[kind] = DateTime.Now;
    string desc;
    if (kind == "msg") desc = from + ": " + (text ?? "");
    else if (kind == "live") desc = from + " is sharing the screen";
    else desc = OsUi.KindLabel(kind) + " - " + from + ((text ?? "") != "" ? ": " + text : "");
    litText[kind] = desc;
    if (!ChatShown()) { if (!Pill.Visible) Pill.Show(); Pill.TopMost = true; }
    Pill.Invalidate();
    blink.Start();
  }
  // Messages counts as open only when it is really on screen, not hidden behind other windows
  public bool ChatShown() {
    if (Chat == null || !Chat.Visible || Chat.WindowState == FormWindowState.Minimized) return false;
    Rectangle b = Chat.Bounds;
    Point[] pts = { new Point(b.Left + b.Width / 2, b.Top + 40), new Point(b.Left + b.Width / 2, b.Top + b.Height / 2), new Point(b.Left + b.Width / 2, b.Bottom - 40) };
    foreach (Point pt in pts) {
      try { IntPtr w = OsNative.GetAncestor(OsNative.WindowFromPoint(pt), 2); if (w == Chat.Handle) return true; } catch { }
    }
    return false;
  }
  void Watch() {
    if (MusicRole == "send" && musicAnnounced && (DateTime.Now - lastBeat).TotalSeconds > 45) { lastBeat = DateTime.Now; Send("on", "musicctl"); }
    if (MusicOffer != null && MusicRole != "listen" && (DateTime.Now - offerSeen).TotalSeconds > 150) { MusicOffer = null; RefreshMusicUi(); }
    if (MusicRole != null) {
      double quiet = (DateTime.Now - musicSeen).TotalSeconds;
      if (MusicState != "wait" && quiet > 150) EndMusic(false);
      else if (MusicState == "wait" && musicSeen != DateTime.MinValue && quiet > 180) EndMusic(false);
    }
    bool wantPill = !ChatShown();
    if (wantPill && !Pill.Visible) { Pill.Show(); Pill.TopMost = true; }
    else if (!wantPill && Pill.Visible) Pill.Hide();
    if (ChatActive()) {
      if (Lit.Contains("msg")) ClearKind("msg");
      if (Unread != 0) { Unread = 0; Pill.Invalidate(); }
      if (lastOtherTime > seenSent) { seenSent = lastOtherTime; Send("", "seen"); }
    }
  }
  public bool Sharing;
  ShareBar shareBar;
  LiveViewer viewer;
  public static Bitmap CaptureScreen() {
    Bitmap shot = null;
    IntPtr oldCtx = IntPtr.Zero;
    try { oldCtx = OsNative.SetThreadDpiAwarenessContext((IntPtr)(-4)); } catch { }
    try {
      int pw = 0, ph = 0;
      try { IntPtr dc = OsNative.GetDC(IntPtr.Zero); pw = OsNative.GetDeviceCaps(dc, 118); ph = OsNative.GetDeviceCaps(dc, 117); OsNative.ReleaseDC(IntPtr.Zero, dc); } catch { }
      Rectangle b = Screen.PrimaryScreen.Bounds;
      if (pw < b.Width || ph < b.Height) { pw = b.Width; ph = b.Height; }
      shot = new Bitmap(pw, ph);
      using (Graphics g = Graphics.FromImage(shot)) g.CopyFromScreen(0, 0, 0, 0, new Size(pw, ph));
    } catch { }
    try { if (oldCtx != IntPtr.Zero) OsNative.SetThreadDpiAwarenessContext(oldCtx); } catch { }
    return shot;
  }
  public static byte[] Jpeg(Bitmap src, int maxW, long quality) {
    Bitmap small = src;
    if (src.Width > maxW) {
      int h = src.Height * maxW / src.Width;
      small = new Bitmap(maxW, h);
      using (Graphics g = Graphics.FromImage(small)) { g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.DrawImage(src, 0, 0, maxW, h); }
    }
    using (MemoryStream ms = new MemoryStream()) {
      System.Drawing.Imaging.ImageCodecInfo codec = null;
      foreach (System.Drawing.Imaging.ImageCodecInfo ci in System.Drawing.Imaging.ImageCodecInfo.GetImageEncoders()) if (ci.MimeType == "image/jpeg") codec = ci;
      System.Drawing.Imaging.EncoderParameters ep = new System.Drawing.Imaging.EncoderParameters(1);
      ep.Param[0] = new System.Drawing.Imaging.EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
      if (codec != null) small.Save(ms, codec, ep); else small.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
      if (small != src) small.Dispose();
      return ms.ToArray();
    }
  }
  string PutFile(string topicUrl, byte[] data) { return PutFile(topicUrl, data, "screen.jpg", 30000); }
  string PutFile(string topicUrl, byte[] data, string fileName, int ms) {
    try {
      HttpWebRequest req = (HttpWebRequest)WebRequest.Create(topicUrl);
      req.Method = "PUT"; req.Timeout = ms; req.ReadWriteTimeout = ms;
      req.Headers["Filename"] = fileName;
      req.ContentLength = data.Length;
      using (Stream rs = req.GetRequestStream()) rs.Write(data, 0, data.Length);
      using (WebResponse resp = req.GetResponse()) using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) {
        Dictionary<string, object> d = new JavaScriptSerializer().DeserializeObject(sr.ReadToEnd()) as Dictionary<string, object>;
        object att;
        if (d != null && d.TryGetValue("attachment", out att)) { string u = S(att as Dictionary<string, object>, "url"); if (u != "") return u; }
      }
    } catch { }
    return null;
  }
  public void StartShare() {
    if (Sharing) return;
    Sharing = true;
    Send("", "live");
    shareBar = new ShareBar(this); shareBar.Show();
    Thread t = new Thread(ShareLoop); t.IsBackground = true; t.Start();
  }
  public void StopShare() {
    if (!Sharing) return;
    Sharing = false;
    try { if (shareBar != null) shareBar.Close(); } catch { }
    shareBar = null;
    Send("", "livestop");
  }
  void ShareLoop() {
    int idx = 0, fails = 0; long lastHash = 0; DateTime lastSent = DateTime.MinValue;
    while (Sharing && running) {
      DateTime start = DateTime.UtcNow;
      try {
        Bitmap shot = CaptureScreen();
        if (shot != null) {
          byte[] jpg = Jpeg(shot, 1280, 55L);
          shot.Dispose();
          long hsh = 1469598103934665603L;
          for (int i = 0; i < jpg.Length; i += 7) hsh = unchecked((hsh ^ jpg[i]) * 1099511628211L);
          if (hsh != lastHash || (DateTime.UtcNow - lastSent).TotalSeconds > 25) {
            string u = PutFile(servers[idx % servers.Length] + "/" + Topic + "-live", jpg); idx++;
            if (u == null) { u = PutFile(servers[idx % servers.Length] + "/" + Topic + "-live", jpg); idx++; }
            if (u != null) { lastHash = hsh; lastSent = DateTime.UtcNow; fails = 0; } else fails++;
            if (fails >= 6) {
              Ui(delegate { StopShare(); MessageBox.Show(Chat, "Screen sharing stopped: the free server is not accepting more pictures right now. Try again later.", "Office Signal"); });
              break;
            }
          }
        }
      } catch { }
      int wait = 5000 - (int)(DateTime.UtcNow - start).TotalMilliseconds;
      if (wait > 0) Thread.Sleep(wait);
    }
  }
  public void OpenViewer(string who) {
    if (viewer != null && !viewer.IsDisposed) { viewer.SetStarted(); if (viewer.WindowState == FormWindowState.Minimized) viewer.WindowState = FormWindowState.Normal; viewer.Activate(); return; }
    viewer = new LiveViewer(this, who, servers);
    viewer.Show(); viewer.Activate();
  }
  public void PillClicked() {
    if (Lit.Contains("music") && !Lit.Contains("red") && !Lit.Contains("yellow") && !Lit.Contains("green")) { ClearKind("music"); if (MusicRole == null) OpenMusic("listen"); return; }
    if (Lit.Contains("live") && !Lit.Contains("red") && !Lit.Contains("yellow") && !Lit.Contains("green")) {
      string who = litText["live"].Replace(" is sharing the screen", ""); ClearAlert(); OpenViewer(who); return;
    }
    ShowChat();
  }
  public void SetTheme(bool light) {
    OsUi.SetTheme(light);
    try { Directory.CreateDirectory(cfgDir); File.WriteAllText(Path.Combine(cfgDir, "theme.txt"), light ? "light" : "dark"); } catch { }
    Chat.ApplyTheme();
  }
  public void SetName(string n) {
    n = (n ?? "").Trim();
    if (n == "" || n == Name) return;
    Name = n;
    try { Directory.CreateDirectory(cfgDir); File.WriteAllLines(Path.Combine(cfgDir, "me.txt"), new string[] { Name, Cid }, new UTF8Encoding(false)); } catch { }
  }
  public void Shutdown() {
    try { if (keys != null) keys.Dispose(); } catch { }
    try { if (synth != null) synth.Dispose(); } catch { }
    try { EndMusic(true); } catch { }
    try { StopShare(); } catch { }
    running = false;
    try { tray.Visible = false; tray.Dispose(); } catch { }
    try { Pill.Close(); } catch { }
    try { Chat.Quitting = true; Chat.Close(); } catch { }
    ExitThread();
  }

  static string S(Dictionary<string, object> d, string k) {
    object o;
    if (d != null && d.TryGetValue(k, out o) && o != null) return Convert.ToString(o, CultureInfo.InvariantCulture);
    return "";
  }
  static long L(Dictionary<string, object> d, string k) {
    object o;
    if (d != null && d.TryGetValue(k, out o) && o != null) { try { return Convert.ToInt64(o, CultureInfo.InvariantCulture); } catch { } }
    return 0;
  }
  OsMsg Parse(string line, out string id) {
    id = null;
    try {
      JavaScriptSerializer js = new JavaScriptSerializer();
      Dictionary<string, object> ev = js.DeserializeObject(line) as Dictionary<string, object>;
      if (ev == null || S(ev, "event") != "message") return null;
      id = S(ev, "id");
      Dictionary<string, object> inner = js.DeserializeObject(S(ev, "message")) as Dictionary<string, object>;
      if (inner == null) return null;
      OsMsg m = new OsMsg();
      m.Name = S(inner, "name").Trim(); if (m.Name == "") return null;
      m.C = S(inner, "c"); m.Text = S(inner, "text"); m.Type = S(inner, "type");
      m.Key = S(inner, "k"); if (m.Key == "") m.Key = id;
      m.Time = L(ev, "time"); m.SeenT = L(inner, "t"); m.Url = S(inner, "url");
      if (m.Type == "own") {
        m.Say = S(inner, "say"); m.Emo = S(inner, "emo"); m.Snd = S(inner, "snd"); m.SndExt = S(inner, "sx");
        m.PicW = (int)Math.Max(0, Math.Min(4000, L(inner, "w"))); m.PicH = (int)Math.Max(0, Math.Min(4000, L(inner, "h")));
        if (!OwnUrl(m.Url)) m.Url = "";
      }
      m.Mine = m.C != "" ? m.C == Cid : m.Name == Name;
      return m;
    } catch { return null; }
  }

  void LoadAndListen() {
    List<OsMsg> all = new List<OsMsg>();
    Dictionary<string, string> lastIds = new Dictionary<string, string>();
    foreach (string s in servers) {
      try {
        HttpWebRequest req = (HttpWebRequest)WebRequest.Create(s + "/" + Topic + "/json?poll=1&since=12h");
        req.Timeout = 8000; req.ReadWriteTimeout = 8000;
        using (WebResponse resp = req.GetResponse())
        using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) {
          string line;
          while ((line = sr.ReadLine()) != null) {
            string id; OsMsg m = Parse(line, out id);
            if (id != null) lastIds[s] = id;
            if (m != null) all.Add(m);
          }
        }
      } catch { }
    }
    all.Sort(delegate(OsMsg a, OsMsg b) { return a.Time.CompareTo(b.Time); });
    Ui(delegate {
      foreach (OsMsg m in all) Deliver(m, false);
      Chat.View.Loaded = true;
      Chat.View.ScrollToEnd();
    });
    foreach (string s in servers) {
      string srv = s;
      string li = lastIds.ContainsKey(s) ? lastIds[s] : null;
      Thread t = new Thread(delegate() { Listen(srv, li); });
      t.IsBackground = true; t.Start();
    }
  }
  void Listen(string server, string last) {
    while (running) {
      try {
        string u = server + "/" + Topic + "/json" + (last != null ? "?since=" + last : "");
        HttpWebRequest req = (HttpWebRequest)WebRequest.Create(u);
        req.Timeout = 30000; req.ReadWriteTimeout = 120000;
        using (WebResponse resp = req.GetResponse())
        using (StreamReader sr = new StreamReader(resp.GetResponseStream(), Encoding.UTF8)) {
          SetConn(server, true);
          string line;
          while (running && (line = sr.ReadLine()) != null) {
            string id; OsMsg m = Parse(line, out id);
            if (id != null) last = id;
            if (m != null) { OsMsg mm = m; Ui(delegate { Deliver(mm, true); }); }
          }
        }
      } catch { }
      SetConn(server, false);
      Thread.Sleep(3000);
    }
  }

  public void Deliver(OsMsg m, bool live) {
    if (m.Type == "musicctl") { if (seenKeys.Add(m.Key) && live && !m.Mine) HandleMusicCtl(m.Text, m.Name); return; }
    if (!seenKeys.Add(m.Key)) { if (m.Mine) Chat.View.UpdateTime(m.Key, m.Time); return; }
    if (m.Type == "seen") {
      if (!m.Mine && m.SeenT > Chat.View.SeenUpTo) { Chat.View.SeenUpTo = m.SeenT; Chat.View.Invalidate(); }
      return;
    }
    if (!m.Mine) {
      Other = m.Name; Chat.View.Peer = m.Name;
      if (m.Time > lastOtherTime) lastOtherTime = m.Time;
      Chat.Head.Invalidate();
    }
    if ((m.Type == "shot" || m.Type == "gif" || m.HasOwnPic) && m.Img == null && m.Url != "") LoadShot(m);
    Chat.View.Add(m);
    if (live && !m.Mine && m.Type == "live") { StartAlert("live", m.Name, ""); return; }
    if (!m.Mine && m.Type == "livestop") {
      if (viewer != null && !viewer.IsDisposed) viewer.SetStopped();
      if (Lit.Contains("live")) ClearKind("live");
      return;
    }
    if (live && !m.Mine && (m.Type == "shot" || m.Type == "gif")) {
      if (!ChatActive()) { Unread++; StartAlert("msg", m.Name, m.Type == "gif" ? "sent a GIF" : m.Text.StartsWith("pic:") ? "sent a picture" : "sent a screenshot", false); }
      Pill.Invalidate();
    } else if (live && !m.Mine) {
      if (m.Type == "joke") PlayJoke();
      if (m.Type == "cry") PlayCry();
      if (m.Type == "angry") PlayAngry();
      if (m.Type == "cringe") PlayCringe();
      if (m.Type == "heart") PlayHeart();
      if (m.Type == "india") PlayIndia();
      if (m.Type == "food") PlayFood();
      if (m.Type == "danger") PlayDanger();
      if (m.Type == "nod") PlayNod();
      if (m.Type == "lick") PlayLick();
      if (m.Type == "own" && m.Snd != "") PlayOwn(m.Snd, m.SndExt);
      if (m.Type == "police") PlayPolice(m.Key);
      if (m.Type == "fx") { if (m.Url != "") PlayWebFx(m.Url); else PlayFx(m.Text); }
      if (m.Type == "music") { MusicOffer = m.Name; offerSeen = DateTime.Now; if (Strip != null) Strip.Follow(); StartAlert("music", m.Name, "", false); litText["music"] = m.Name + " is sharing music - click to listen"; Pill.Invalidate(); return; }
      if (OsUi.IsSignal(m.Type)) StartAlert(m.Type, m.Name, m.Text);
      else if (!ChatActive()) { Unread++; StartAlert("msg", m.Name, m.Text, !OsUi.IsPic(m.Type) && m.Type != "nod" && m.Type != "lick" && m.Type != "fx" && !(m.Type == "own" && m.Snd != "")); }
      Pill.Invalidate();
    }
  }

  void LoadShot(OsMsg m) {
    if (m.ImgLoading) return;
    m.ImgLoading = true;
    string url = m.Url;
    ThreadPool.QueueUserWorkItem(delegate {
      Image img = null;
      try { using (WebClient wc = new WebClient()) { byte[] data = wc.DownloadData(url); img = Image.FromStream(new MemoryStream(data)); } } catch { }
      Ui(delegate {
        if (img != null) { m.Img = img; try { if (ImageAnimator.CanAnimate(img)) ImageAnimator.Animate(img, ChatView.GifFrame); } catch { } }
        else m.ImgFailed = true;
        Chat.View.Invalidate();
      });
    });
  }
  // a clean copy: turned the right way up, white behind see-through parts, at most 1920 px
  public static Bitmap FitPicture(Image im) {
    try {
      if (Array.IndexOf(im.PropertyIdList, 0x0112) >= 0) {
        int o = BitConverter.ToUInt16(im.GetPropertyItem(0x0112).Value, 0);
        if (o == 3) im.RotateFlip(RotateFlipType.Rotate180FlipNone);
        else if (o == 6) im.RotateFlip(RotateFlipType.Rotate90FlipNone);
        else if (o == 8) im.RotateFlip(RotateFlipType.Rotate270FlipNone);
      }
    } catch { }
    float k = Math.Min(1f, 1920f / Math.Max(im.Width, im.Height));
    int w = Math.Max(1, (int)(im.Width * k)), h = Math.Max(1, (int)(im.Height * k));
    Bitmap b = new Bitmap(w, h);
    using (Graphics g = Graphics.FromImage(b)) { g.Clear(Color.White); g.InterpolationMode = InterpolationMode.HighQualityBicubic; g.DrawImage(im, new Rectangle(0, 0, w, h)); }
    return b;
  }
  public void SendPicture(Bitmap pic) { SendShot(pic, "pic:" + pic.Width + "x" + pic.Height); }
  public void SendShot(Bitmap shot) { SendShot(shot, ""); }
  void SendShot(Bitmap shot, string info) {
    byte[] jpg = Jpeg(shot, 1920, 90L);
    Image preview = new Bitmap(shot);
    ThreadPool.QueueUserWorkItem(delegate {
      string url = null;
      foreach (string s in servers) { url = PutFile(s + "/" + Topic + "-files", jpg); if (url != null) break; }
      string u2 = url;
      Ui(delegate {
        if (string.IsNullOrEmpty(u2)) { MessageBox.Show(Chat, "The picture could not be sent. Check the internet and try again.", "Office Signal"); return; }
        Send(info, "shot", u2, preview);
      });
    });
  }
  public void Send(string text, string type) { Send(text, type, null, null); }
  public void Send(string text, string type, string url, Image img) { SendMsg(text, type, url, img, null, ""); }
  void SendMsg(string text, string type, string url, Image img, OwnItem own, string snd) {
    Dictionary<string, object> d = new Dictionary<string, object>();
    string key = Cid + "-" + DateTime.UtcNow.Ticks.ToString(CultureInfo.InvariantCulture) + "-" + rnd.Next(100000).ToString(CultureInfo.InvariantCulture);
    d["name"] = Name; d["c"] = Cid; d["k"] = key; d["text"] = text ?? "";
    if (type != null) d["type"] = type;
    if (type == "seen") d["t"] = seenSent;
    if (url != null) d["url"] = url;
    if (own != null) { d["say"] = own.Say; d["emo"] = own.Emo; d["snd"] = snd; d["sx"] = own.SndExt; d["w"] = own.PicW; d["h"] = own.PicH; }
    string body = new JavaScriptSerializer().Serialize(d);
    if (type != "seen" && type != "musicctl") {
      OsMsg m = new OsMsg();
      m.Name = Name; m.C = Cid; m.Text = text ?? ""; m.Type = type ?? ""; m.Key = key; m.Time = OsUi.Now(); m.Mine = true;
      m.Url = url ?? ""; m.Img = img;
      if (own != null) { m.Say = own.Say; m.Emo = own.Emo; m.Snd = snd; m.SndExt = own.SndExt; m.PicW = own.PicW; m.PicH = own.PicH; }
      Deliver(m, false);
      Chat.View.ScrollToEnd();
    }
    foreach (string s in servers) {
      string postUrl = s + "/" + Topic;
      ThreadPool.QueueUserWorkItem(delegate {
        try { using (WebClient wc = new WebClient()) { wc.Encoding = Encoding.UTF8; wc.UploadString(postUrl, "POST", body); } } catch { }
      });
    }
  }
}
'@
$goodFile = $global:goodFile
$built = $false
# faster start: the built program is kept in build\os-<version>.dll and reused next time
$bdir = Join-Path $global:dir 'build'
$dll = Join-Path $bdir ('os-' + $global:appVersion + '.dll')
if (Test-Path $dll) { try { Add-Type -Path $dll -ErrorAction Stop; $built = $true } catch {} }
if (-not $built) {
try {
  New-Item -ItemType Directory -Force -Path $bdir | Out-Null
  $tmpDll = Join-Path $bdir ('os-' + $global:appVersion + '-' + [guid]::NewGuid().ToString('N').Substring(0, 6) + '.dll')
  Add-Type -TypeDefinition $cs -ReferencedAssemblies System.Windows.Forms, System.Drawing, System.Web.Extensions, System.Speech -IgnoreWarnings -OutputAssembly $tmpDll -OutputType Library -ErrorAction Stop
  try { Move-Item -LiteralPath $tmpDll -Destination $dll -Force -ErrorAction Stop } catch { $dll = $tmpDll }
  Add-Type -Path $dll -ErrorAction Stop
  $built = $true
  Get-ChildItem -LiteralPath $bdir -Filter 'os-*.dll' | Where-Object { $_.FullName -ne $dll } | Remove-Item -Force -ErrorAction SilentlyContinue
}
catch {
  $det = (@($Error) | Select-Object -First 6 | ForEach-Object { $_.ToString() }) -join "`r`n"
  try { [IO.File]::WriteAllText((Join-Path $bdir 'error.txt'), ($global:appVersion + "`r`n" + $det)); [IO.File]::WriteAllText((Join-Path $global:dir 'failed.txt'), $global:appVersion) } catch {}
  if (-not $global:fallbackTried -and (Test-Path $goodFile)) {
    # this version does not work: run the last version that worked instead
    $global:fallbackTried = $true
    try { $global:mutex.ReleaseMutex() } catch {}
    iex ([IO.File]::ReadAllText($goodFile))
    return
  }
  throw "Build failed:`r`n$det"
}
}
if ($built -and $global:appCache -and (Test-Path $global:appCache)) {
  try {
    $cacheText = [IO.File]::ReadAllText($global:appCache)
    $goodVer = ''; if (Test-Path $goodFile) { $goodVer = Get-TextVer ([IO.File]::ReadAllText($goodFile)) }
    if ((Get-TextVer $cacheText) -eq $global:appVersion -and (Get-VerNum $global:appVersion) -ge (Get-VerNum $goodVer)) { Copy-Item -LiteralPath $global:appCache -Destination $goodFile -Force }
  } catch {}
}

# ---- Os icon file + desktop shortcut ----
$global:icoPath = Join-Path $global:dir 'OfficeSignal.ico'
try {
  $big = [OsUi]::MakeBitmap(256); $ms = New-Object IO.MemoryStream
  $big.Save($ms, [Drawing.Imaging.ImageFormat]::Png); $png = $ms.ToArray()
  $fsI = [IO.File]::Create($global:icoPath); $bw = New-Object IO.BinaryWriter($fsI)
  $bw.Write([UInt16]0); $bw.Write([UInt16]1); $bw.Write([UInt16]1)
  $bw.Write([Byte]0); $bw.Write([Byte]0); $bw.Write([Byte]0); $bw.Write([Byte]0)
  $bw.Write([UInt16]1); $bw.Write([UInt16]32); $bw.Write([UInt32]$png.Length); $bw.Write([UInt32]22)
  $bw.Write($png); $bw.Close()
} catch {}
try {
  $stable = Join-Path $global:dir 'Office Signal.bat'
  $launcherText = @"
@echo off
start "" powershell -NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command "`$f='%~f0'; `$s=[IO.File]::ReadAllText(`$f); `$i=`$s.LastIndexOf('#==PS==#'); iex `$s.Substring(`$i)"
exit /b
#==PS==#
Add-Type -AssemblyName System.Windows.Forms
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
`$global:launcher = `$f
`$global:topic = '$($global:topic)'
`$global:appUrl = 'https://raw.githubusercontent.com/redaadlany/office-signal/main/app.ps1'
`$d = Join-Path `$env:APPDATA 'OfficeSignal'
New-Item -ItemType Directory -Force -Path `$d | Out-Null
`$global:appCache = Join-Path `$d 'app.ps1'
function VerOf([string]`$t) { if (`$t -match "appVersion = '([^']+)'") { try { `$q = `$matches[1].Split('.'); return ([int64](`$q[0].Replace('-','')) * 1000 + [int64]`$q[1]) } catch {} }; return [int64]0 }
try {
  `$url = `$global:appUrl + '?t=' + [DateTime]::UtcNow.Ticks
  try { `$w0 = New-Object Net.WebClient; `$w0.Headers['User-Agent'] = 'OfficeSignal'; `$info = `$w0.DownloadString('https://api.github.com/repos/redaadlany/office-signal/commits/main'); if (`$info -match '"sha":\s*"([0-9a-f]{40})"') { `$url = 'https://raw.githubusercontent.com/redaadlany/office-signal/' + `$matches[1] + '/app.ps1' } } catch {}
  `$wc = New-Object Net.WebClient; `$wc.Encoding = [Text.Encoding]::UTF8
  `$code = `$wc.DownloadString(`$url)
  `$cur = ''; if (Test-Path `$global:appCache) { `$cur = [IO.File]::ReadAllText(`$global:appCache) }
  if (`$code -match '#==APP==#' -and (VerOf `$code) -ge (VerOf `$cur)) { [IO.File]::WriteAllText(`$global:appCache, `$code, (New-Object Text.UTF8Encoding `$false)) }
} catch {}
if (Test-Path `$global:appCache) {
  iex ([IO.File]::ReadAllText(`$global:appCache))
} else {
  [Windows.Forms.MessageBox]::Show("Office Signal needs the internet the first time it starts.``r``nCheck the connection and try again.", 'Office Signal') | Out-Null
}
"@
  try { [IO.File]::WriteAllText($stable, ($launcherText -replace "`r?`n", "`r`n"), [Text.Encoding]::ASCII) } catch {}
  # a real Windows program (Office Signal.exe) starts the app with no black window
  $exe = Join-Path $global:dir 'Office Signal.exe'
  try {
    $psPart = $launcherText.Substring($launcherText.LastIndexOf('#==PS==#') + 8)
    $psPart = $psPart.Replace('$global:launcher = $f', 'if ($global:OsExe) { $global:launcher = $global:OsExe } else { $global:launcher = Join-Path $PSScriptRoot ''Office Signal.exe''; if (-not (Test-Path $global:launcher)) { $global:launcher = Join-Path $PSScriptRoot ''Office Signal.bat'' } }')
    [IO.File]::WriteAllText((Join-Path $global:dir 'launcher.ps1'), ($psPart -replace "`r?`n", "`r`n"), (New-Object Text.UTF8Encoding $false))
    $exeMark = Join-Path $global:dir 'launcher.ver'
    if (-not (Test-Path $exe) -or -not (Test-Path $exeMark) -or ([IO.File]::ReadAllText($exeMark).Trim() -ne '3')) {
      $src = @'
using System; using System.Diagnostics; using System.IO; using System.Threading;
using System.Management.Automation; using System.Management.Automation.Runspaces;
static class OfficeSignalLauncher {
  [STAThread] static void Main() {
    string d = AppDomain.CurrentDomain.BaseDirectory;
    string f = Path.Combine(d, "launcher.ps1");
    string exe = Path.Combine(d, "Office Signal.exe");
    Runspace rs = null;
    try {
      InitialSessionState iss = InitialSessionState.CreateDefault();
      iss.ApartmentState = ApartmentState.STA;
      iss.ThreadOptions = PSThreadOptions.UseCurrentThread;
      rs = RunspaceFactory.CreateRunspace(iss);
      rs.Open();
    } catch { rs = null; }
    if (rs == null) {
      // could not run PowerShell inside this program: start it the old way, hidden
      string ps = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
      ProcessStartInfo si = new ProcessStartInfo(ps, "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + f + "\"");
      si.UseShellExecute = false; si.CreateNoWindow = true; si.WorkingDirectory = d;
      Process.Start(si);
      return;
    }
    DateTime t0 = DateTime.Now;
    bool bad = false;
    try {
      using (PowerShell ps = PowerShell.Create()) {
        ps.Runspace = rs;
        ps.AddScript("$global:OsExe = '" + exe.Replace("'", "''") + "'\r\n" + File.ReadAllText(f));
        ps.Invoke();
        if (ps.HadErrors) bad = true;
      }
    } catch { bad = true; }
    try { rs.Close(); } catch { }
    if (bad && (DateTime.Now - t0).TotalSeconds < 20) {
      string ps2 = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
      ProcessStartInfo s2 = new ProcessStartInfo(ps2, "-NoProfile -STA -ExecutionPolicy Bypass -WindowStyle Hidden -File \"" + f + "\"");
      s2.UseShellExecute = false; s2.CreateNoWindow = true; s2.WorkingDirectory = d;
      Process.Start(s2);
    }
  }
}
'@
      $tmpExe = Join-Path $env:TEMP ('os-launch-' + [Guid]::NewGuid().ToString('N') + '.exe')
      $ok = $false
      foreach ($withIcon in @($true, $false)) {
        if ($ok) { break }
        $prov = New-Object Microsoft.CSharp.CSharpCodeProvider
        $cp = New-Object System.CodeDom.Compiler.CompilerParameters
        $cp.GenerateExecutable = $true; $cp.OutputAssembly = $tmpExe
        [void]$cp.ReferencedAssemblies.Add('System.dll')
        [void]$cp.ReferencedAssemblies.Add('System.Core.dll')
        [void]$cp.ReferencedAssemblies.Add([PSObject].Assembly.Location)
        $cp.CompilerOptions = '/target:winexe /optimize'
        if ($withIcon -and (Test-Path $global:icoPath)) { $cp.CompilerOptions += ' /win32icon:"' + $global:icoPath + '"' }
        $res = $prov.CompileAssemblyFromSource($cp, $src)
        if (-not $res.Errors.HasErrors -and (Test-Path $tmpExe)) { $ok = $true }
      }
      if ($ok) { Copy-Item -LiteralPath $tmpExe -Destination $exe -Force; Remove-Item -LiteralPath $tmpExe -Force -ErrorAction SilentlyContinue; [IO.File]::WriteAllText($exeMark, '3') }
    }
  } catch {}
  if (Test-Path $exe) { $stable = $exe }
  if (Test-Path $stable) {
    $global:launcher = $stable
    $desk = [Environment]::GetFolderPath('Desktop')
    $sh = New-Object -ComObject WScript.Shell
    $lnk = $sh.CreateShortcut((Join-Path $desk 'Office Signal.lnk'))
    $lnk.TargetPath = $stable; $lnk.WorkingDirectory = $global:dir
    $lnk.IconLocation = "$($global:icoPath),0"; $lnk.WindowStyle = 1; $lnk.Description = 'Office Signal'
    $lnk.Save()
    # start automatically when Windows starts (unless nostartup.txt exists)
    $startupLnk = Join-Path ([Environment]::GetFolderPath('Startup')) 'Office Signal.lnk'
    if (Test-Path (Join-Path $global:dir 'nostartup.txt')) {
      if (Test-Path $startupLnk) { Remove-Item -LiteralPath $startupLnk -Force -ErrorAction SilentlyContinue }
    } else {
      $sl = $sh.CreateShortcut($startupLnk)
      $sl.TargetPath = $stable; $sl.WorkingDirectory = $global:dir
      $sl.IconLocation = "$($global:icoPath),0"; $sl.WindowStyle = 1; $sl.Description = 'Office Signal'
      $sl.Save()
    }
    # show it like an installed app: Start menu (and Windows search) + Settings > Apps
    try {
      $sm = Join-Path ([Environment]::GetFolderPath('Programs')) 'Office Signal.lnk'
      $ml = $sh.CreateShortcut($sm)
      $ml.TargetPath = $stable; $ml.WorkingDirectory = $global:dir
      $ml.IconLocation = "$($global:icoPath),0"; $ml.WindowStyle = 1; $ml.Description = 'Office Signal'
      $ml.Save()
      $un = Join-Path $global:dir 'uninstall.ps1'
      $unText = @'
$d = Join-Path $env:APPDATA 'OfficeSignal'
try { ([System.Threading.EventWaitHandle]::OpenExisting('Local\OfficeSignalQuit')).Set() | Out-Null } catch {}
Start-Sleep -Seconds 2
foreach ($l in @((Join-Path ([Environment]::GetFolderPath('Desktop')) 'Office Signal.lnk'), (Join-Path ([Environment]::GetFolderPath('Startup')) 'Office Signal.lnk'), (Join-Path ([Environment]::GetFolderPath('Programs')) 'Office Signal.lnk'))) { Remove-Item -LiteralPath $l -Force -ErrorAction SilentlyContinue }
Remove-Item -LiteralPath 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeSignal' -Recurse -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath $d -Recurse -Force -ErrorAction SilentlyContinue
'@
      [IO.File]::WriteAllText($un, $unText, (New-Object Text.UTF8Encoding $false))
      $rk = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\OfficeSignal'
      New-Item -Path $rk -Force | Out-Null
      Set-ItemProperty -Path $rk -Name DisplayName -Value 'Office Signal'
      Set-ItemProperty -Path $rk -Name DisplayVersion -Value $global:appVersion
      Set-ItemProperty -Path $rk -Name Publisher -Value 'Reda Adlany'
      Set-ItemProperty -Path $rk -Name DisplayIcon -Value $global:icoPath
      Set-ItemProperty -Path $rk -Name InstallLocation -Value $global:dir
      Set-ItemProperty -Path $rk -Name UninstallString -Value ('powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + $un + '"')
      Set-ItemProperty -Path $rk -Name NoModify -Value 1 -Type DWord
      Set-ItemProperty -Path $rk -Name NoRepair -Value 1 -Type DWord
    } catch {}
  }
} catch {}

try {
  Add-Type -Name OsAppId -Namespace OsExtra -MemberDefinition '[DllImport("shell32.dll", CharSet = CharSet.Unicode)] public static extern int SetCurrentProcessExplicitAppUserModelID(string id);' -ErrorAction Stop
  [OsExtra.OsAppId]::SetCurrentProcessExplicitAppUserModelID('RedaAdlany.OfficeSignal') | Out-Null
} catch {}
$global:app = New-Object OsApp($global:myName, $global:myCid, $global:topic)

# ---- automatic updates: check the online copy every 20 minutes ----
function Restart-App {
  try { $global:app.Shutdown() } catch {}
  try { $global:mutex.ReleaseMutex() } catch {}
  if ($global:launcher -and (Test-Path $global:launcher)) { Start-Process -FilePath $global:launcher -WindowStyle Hidden }
  [Environment]::Exit(0)
}
function Get-LatestApp {
  $wc = New-Object Net.WebClient; $wc.Encoding = [Text.Encoding]::UTF8
  $wc.Headers['User-Agent'] = 'OfficeSignal'
  $url = $global:appUrl + '?t=' + [DateTime]::UtcNow.Ticks
  try {
    $info = $wc.DownloadString('https://api.github.com/repos/redaadlany/office-signal/commits/main')
    if ($info -match '"sha":\s*"([0-9a-f]{40})"') { $url = 'https://raw.githubusercontent.com/redaadlany/office-signal/' + $matches[1] + '/app.ps1' }
  } catch {}
  $wc2 = New-Object Net.WebClient; $wc2.Encoding = [Text.Encoding]::UTF8
  $t = $wc2.DownloadString($url)
  if ($t -match '#==APP==#') { return $t } else { return $null }
}
$global:updTimer = New-Object Windows.Forms.Timer
$global:updTimer.Interval = 5 * 60 * 1000
$global:updTimer.Add_Tick({
  try {
    $new = Get-LatestApp
    $failedVer = ''; try { $failedVer = ([IO.File]::ReadAllText((Join-Path $global:dir 'failed.txt'))).Trim() } catch {}
    if ($new -and (Get-VerNum (Get-TextVer $new)) -gt (Get-VerNum $global:appVersion) -and (Get-TextVer $new) -ne $failedVer) {
      [IO.File]::WriteAllText($global:appCache, $new, (New-Object Text.UTF8Encoding $false))
      Restart-App
    }
  } catch {}
})
if ($global:appUrl) { $global:updTimer.Start() }

# another copy with a newer version asks this one to close
$global:quitEvent = New-Object System.Threading.EventWaitHandle($false, [System.Threading.EventResetMode]::AutoReset, 'Local\OfficeSignalQuit')
$global:quitTimer = New-Object Windows.Forms.Timer
$global:quitTimer.Interval = 1000
$global:quitTimer.Add_Tick({
  if ($global:quitEvent.WaitOne(0)) {
    try { $global:app.Shutdown() } catch {}
    try { $global:mutex.ReleaseMutex() } catch {}
    [Environment]::Exit(0)
  }
})
$global:quitTimer.Start()

[Windows.Forms.Application]::Run($global:app)
}
catch {
  [Windows.Forms.MessageBox]::Show("Office Signal could not start:`r`n`r`n$($_.Exception.Message)", 'Office Signal') | Out-Null
}
[Environment]::Exit(0)
