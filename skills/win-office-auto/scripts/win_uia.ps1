<#
.SYNOPSIS
  win_uia.ps1 - Zero-dependency, token-efficient, background-first Windows UI Automation CLI.
  By default, click/type NEVER steal window focus, move the mouse, or touch the clipboard.
  If a control cannot be operated in the background, exits with code 2 and prints [FOREGROUND_REQUIRED].
  Run with Windows PowerShell 5.1:
    powershell.exe -NoProfile -ExecutionPolicy Bypass -File win_uia.ps1 <command> [options]
#>
param(
    [Parameter(Position = 0)]
    [ValidateSet("doctor", "windows", "launch", "focus", "snapshot", "find", "ocr", "screenshot", "scroll", "wait-for", "click", "type", "keys", "wait")]
    [string]$Action = "windows",

    [string]$Title = "",
    [long]$Hwnd = 0,
    [string]$Filter = "",
    [string]$Query = "",
    [string]$ControlType = "",
    [ValidateSet("control", "raw")]
    [string]$View = "control",
    [string]$App = "",
    [string]$Args = "",
    [string]$Ref = "",
    [string]$Text = "",
    [string]$Keys = "",
    [string]$OutPath = "",
    [int]$X = -1,
    [int]$Y = -1,
    [int]$MaxNodes = 120,
    [int]$MaxDepth = 25,
    [int]$Ms = 500,
    [ValidateSet("up", "down", "left", "right")]
    [string]$Direction = "down",
    [int]$Amount = 3,
    [ValidateSet("uia", "ocr")]
    [string]$Mode = "uia",
    [int]$TimeoutMs = 5000,
    [int]$IntervalMs = 500,
    [switch]$InteractiveOnly,
    [switch]$Double,
    [switch]$Right,
    [switch]$Clear,
    [switch]$Enter,
    [switch]$AllowForeground,
    [switch]$IncludeHidden,
    [switch]$Annotate
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Native Win32 helpers: DPI awareness, window enumeration, elevation check, focus, mouse click, background text
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;

public class WinInfo {
    public long Hwnd;
    public int Pid;
    public string Title;
    public string ClassName;
    public bool IsVisible;
    public bool IsIconic;
    public bool IsCloaked;
    public int Left;
    public int Top;
    public int Width;
    public int Height;
    public string Elevation;
}

public static class WinUiaNative {
    [StructLayout(LayoutKind.Sequential)]
    public struct RECT {
        public int Left;
        public int Top;
        public int Right;
        public int Bottom;
    }

    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();

    [DllImport("user32.dll")]
    public static extern IntPtr SetProcessDpiAwarenessContext(IntPtr dpiContext);

    [DllImport("user32.dll")]
    public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool IsIconic(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowTextLength(IntPtr hWnd);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

    [DllImport("dwmapi.dll")]
    public static extern int DwmGetWindowAttribute(IntPtr hwnd, int dwAttribute, out int pvAttribute, int cbAttribute);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, uint dwProcessId);

    [DllImport("kernel32.dll")]
    public static extern IntPtr GetCurrentProcess();

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr hObject);

    [DllImport("advapi32.dll", SetLastError = true)]
    public static extern bool OpenProcessToken(IntPtr ProcessHandle, uint DesiredAccess, out IntPtr TokenHandle);

    [DllImport("advapi32.dll", SetLastError = true)]
    public static extern bool GetTokenInformation(IntPtr TokenHandle, int TokenInformationClass, out int TokenInformation, int TokenInformationLength, out int ReturnLength);

    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool BringWindowToTop(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    public static extern IntPtr GetAncestor(IntPtr hWnd, uint gaFlags);

    [DllImport("user32.dll")]
    public static extern bool AttachThreadInput(uint idAttach, uint idAttachTo, bool fAttach);

    [DllImport("kernel32.dll")]
    public static extern uint GetCurrentThreadId();

    [DllImport("user32.dll")]
    public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

    [DllImport("user32.dll")]
    public static extern bool SetCursorPos(int X, int Y);

    [DllImport("user32.dll")]
    public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, string lParam);

    [DllImport("user32.dll")]
    public static extern bool PrintWindow(IntPtr hwnd, IntPtr hdcBlt, uint nFlags);

    public const uint PW_RENDERFULLCONTENT  = 0x00000002;

    public const uint MOUSEEVENTF_LEFTDOWN  = 0x0002;
    public const uint MOUSEEVENTF_LEFTUP    = 0x0004;
    public const uint MOUSEEVENTF_RIGHTDOWN = 0x0008;
    public const uint MOUSEEVENTF_RIGHTUP   = 0x0010;
    public const uint MOUSEEVENTF_WHEEL     = 0x0800;
    public const uint MOUSEEVENTF_HWHEEL    = 0x01000;
    public const uint WM_SETTEXT            = 0x000C;
    public const int  DWMWA_CLOAKED         = 14;
    public const uint PROCESS_QUERY_LIMITED_INFORMATION = 0x1000;
    public const uint TOKEN_QUERY           = 0x0008;
    public const int  TokenElevation        = 20;
    public const uint GA_ROOT               = 2;
    public const byte VK_MENU               = 0x12;
    public const uint KEYEVENTF_KEYUP       = 0x0002;

    public static string DpiMode = "Unaware";

    public static string EnableDpiAwareness() {
        try {
            // DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = -4
            IntPtr prev = SetProcessDpiAwarenessContext(new IntPtr(-4));
            if (prev != IntPtr.Zero) {
                DpiMode = "PerMonitorV2";
                return DpiMode;
            }
        } catch { }
        try {
            if (SetProcessDPIAware()) {
                DpiMode = "SystemAware";
                return DpiMode;
            }
        } catch { }
        return DpiMode;
    }

    public static bool IsCurrentProcessElevated() {
        IntPtr token = IntPtr.Zero;
        try {
            if (!OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, out token)) return false;
            int elev = 0;
            int retLen = 0;
            if (GetTokenInformation(token, TokenElevation, out elev, sizeof(int), out retLen)) {
                return elev != 0;
            }
        } finally {
            if (token != IntPtr.Zero) CloseHandle(token);
        }
        return false;
    }

    public static string CheckProcessElevation(uint pid) {
        if (pid == 0) return "unknown";
        IntPtr hProc = IntPtr.Zero;
        IntPtr hToken = IntPtr.Zero;
        try {
            hProc = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, false, pid);
            if (hProc == IntPtr.Zero) {
                int err = Marshal.GetLastWin32Error();
                if (err == 5) return "access_denied";
                return "open_err:" + err;
            }
            if (!OpenProcessToken(hProc, TOKEN_QUERY, out hToken)) {
                int err = Marshal.GetLastWin32Error();
                if (err == 5) return "access_denied";
                return "token_err:" + err;
            }
            int elev = 0;
            int retLen = 0;
            if (GetTokenInformation(hToken, TokenElevation, out elev, sizeof(int), out retLen)) {
                return elev != 0 ? "elevated" : "normal";
            }
            return "info_err:" + Marshal.GetLastWin32Error();
        } finally {
            if (hToken != IntPtr.Zero) CloseHandle(hToken);
            if (hProc != IntPtr.Zero) CloseHandle(hProc);
        }
    }

    public static List<WinInfo> EnumerateTopWindows() {
        var result = new List<WinInfo>();
        var elevCache = new Dictionary<uint, string>();

        EnumWindows((hWnd, lParam) => {
            int len = GetWindowTextLength(hWnd);
            string title = "";
            if (len > 0) {
                var sb = new StringBuilder(len + 1);
                GetWindowText(hWnd, sb, sb.Capacity);
                title = sb.ToString();
            }
            var clsSb = new StringBuilder(256);
            GetClassName(hWnd, clsSb, clsSb.Capacity);

            uint pid = 0;
            GetWindowThreadProcessId(hWnd, out pid);

            bool vis = IsWindowVisible(hWnd);
            bool iconic = IsIconic(hWnd);
            int cloakedVal = 0;
            bool cloaked = false;
            try {
                if (DwmGetWindowAttribute(hWnd, DWMWA_CLOAKED, out cloakedVal, sizeof(int)) == 0) {
                    cloaked = cloakedVal != 0;
                }
            } catch { }

            RECT r;
            GetWindowRect(hWnd, out r);

            string elev = "unknown";
            if (pid > 0) {
                if (!elevCache.TryGetValue(pid, out elev)) {
                    elev = CheckProcessElevation(pid);
                    elevCache[pid] = elev;
                }
            }

            result.Add(new WinInfo {
                Hwnd = hWnd.ToInt64(),
                Pid = (int)pid,
                Title = title,
                ClassName = clsSb.ToString(),
                IsVisible = vis,
                IsIconic = iconic,
                IsCloaked = cloaked,
                Left = r.Left,
                Top = r.Top,
                Width = r.Right - r.Left,
                Height = r.Bottom - r.Top,
                Elevation = elev
            });
            return true;
        }, IntPtr.Zero);

        return result;
    }

    public static bool IsTargetForeground(IntPtr target) {
        if (target == IntPtr.Zero) return false;
        IntPtr fg = GetForegroundWindow();
        if (fg == IntPtr.Zero) return false;
        if (fg == target) return true;
        IntPtr rootFg = GetAncestor(fg, GA_ROOT);
        IntPtr rootTarget = GetAncestor(target, GA_ROOT);
        return (rootFg != IntPtr.Zero && (rootFg == target || rootFg == rootTarget));
    }

    public static bool FocusHwnd(long hwndVal) {
        if (hwndVal == 0) return false;
        IntPtr h = new IntPtr(hwndVal);
        if (IsIconic(h)) {
            ShowWindow(h, 9); // SW_RESTORE
            System.Threading.Thread.Sleep(60);
        } else if (!IsWindowVisible(h)) {
            ShowWindow(h, 5); // SW_SHOW
            System.Threading.Thread.Sleep(60);
        }

        SetForegroundWindow(h);
        System.Threading.Thread.Sleep(50);
        if (IsTargetForeground(h)) return true;

        // Strategy 2: AttachThreadInput + BringWindowToTop + SetForegroundWindow
        IntPtr fg = GetForegroundWindow();
        uint curTid = GetCurrentThreadId();
        uint dummyPid = 0;
        uint fgTid = (fg != IntPtr.Zero) ? GetWindowThreadProcessId(fg, out dummyPid) : 0;
        uint targetTid = GetWindowThreadProcessId(h, out dummyPid);

        bool attachedFg = false;
        bool attachedTarget = false;
        try {
            if (fgTid != 0 && fgTid != curTid) {
                attachedFg = AttachThreadInput(curTid, fgTid, true);
            }
            if (targetTid != 0 && targetTid != curTid && targetTid != fgTid) {
                attachedTarget = AttachThreadInput(curTid, targetTid, true);
            }
            BringWindowToTop(h);
            SetForegroundWindow(h);
        } finally {
            if (attachedTarget) AttachThreadInput(curTid, targetTid, false);
            if (attachedFg) AttachThreadInput(curTid, fgTid, false);
        }

        System.Threading.Thread.Sleep(60);
        if (IsTargetForeground(h)) return true;

        // Strategy 3: Harmless virtual Alt tap to unlock foreground lock
        keybd_event(VK_MENU, 0, 0, UIntPtr.Zero);
        System.Threading.Thread.Sleep(15);
        keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        System.Threading.Thread.Sleep(25);
        BringWindowToTop(h);
        SetForegroundWindow(h);
        System.Threading.Thread.Sleep(80);
        return IsTargetForeground(h);
    }

    public static bool SetWindowTextBg(long childHwnd, string text) {
        if (childHwnd <= 0) return false;
        IntPtr res = SendMessage(new IntPtr(childHwnd), WM_SETTEXT, IntPtr.Zero, text);
        return res != IntPtr.Zero;
    }

    public static void ClickAt(int x, int y, bool rightClick, bool doubleClick) {
        SetCursorPos(x, y);
        System.Threading.Thread.Sleep(40);
        if (rightClick) {
            mouse_event(MOUSEEVENTF_RIGHTDOWN, 0, 0, 0, UIntPtr.Zero);
            System.Threading.Thread.Sleep(30);
            mouse_event(MOUSEEVENTF_RIGHTUP, 0, 0, 0, UIntPtr.Zero);
        } else {
            mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
            System.Threading.Thread.Sleep(30);
            mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            if (doubleClick) {
                System.Threading.Thread.Sleep(70);
                mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, UIntPtr.Zero);
                System.Threading.Thread.Sleep(30);
                mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, UIntPtr.Zero);
            }
        }
    }

    public static void ScrollAt(int x, int y, string direction, int amount) {
        SetCursorPos(x, y);
        System.Threading.Thread.Sleep(40);
        int ticks = Math.Max(1, amount);
        uint flag = MOUSEEVENTF_WHEEL;
        int delta = 120;
        switch ((direction ?? "down").ToLowerInvariant()) {
            case "up":    flag = MOUSEEVENTF_WHEEL;  delta = 120;  break;
            case "down":  flag = MOUSEEVENTF_WHEEL;  delta = -120; break;
            case "right": flag = MOUSEEVENTF_HWHEEL; delta = 120;  break;
            case "left":  flag = MOUSEEVENTF_HWHEEL; delta = -120; break;
        }
        for (int i = 0; i < ticks; i++) {
            mouse_event(flag, 0, 0, unchecked((uint)delta), UIntPtr.Zero);
            System.Threading.Thread.Sleep(35);
        }
    }
}
"@

$script:DpiMode = [WinUiaNative]::EnableDpiAwareness()
$script:CurrentIsAdmin = [WinUiaNative]::IsCurrentProcessElevated()

$CachePath = Join-Path $env:TEMP "win_uia_state.json"
$OcrHelperExe = Join-Path $env:TEMP "win_uia_ocr_v2.exe"

function Ensure-OcrHelper {
    if (Test-Path -LiteralPath $OcrHelperExe) { return $OcrHelperExe }
    $csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
    $winmdDir = "C:\Windows\System32\WinMetadata"
    $rtDll = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Runtime.WindowsRuntime.dll"
    if (-not (Test-Path $csc) -or -not (Test-Path (Join-Path $winmdDir "Windows.Media.winmd")) -or -not (Test-Path $rtDll)) {
        return $null
    }
    $csPath = Join-Path $env:TEMP "win_uia_ocr_v2.cs"
    $csCode = @'
using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using Windows.Foundation;
using Windows.Globalization;
using Windows.Graphics.Imaging;
using Windows.Media.Ocr;
using Windows.Storage;

class WinUiaOcrHelper {
    static T Await<T>(IAsyncOperation<T> op) {
        using (var mre = new System.Threading.ManualResetEvent(false)) {
            op.Completed = (info, status) => mre.Set();
            if (op.Status == AsyncStatus.Started) mre.WaitOne();
            if (op.Status == AsyncStatus.Error && op.ErrorCode != null) throw op.ErrorCode;
            return op.GetResults();
        }
    }

    static int Main(string[] args) {
        Console.OutputEncoding = Encoding.UTF8;
        if (args.Length == 0 || args[0] == "langs") {
            foreach (var lang in OcrEngine.AvailableRecognizerLanguages) {
                Console.WriteLine(lang.LanguageTag);
            }
            return 0;
        }
        if (args[0] == "ocr" && args.Length >= 2) {
            return RunOcr(args[1]);
        }
        Console.Error.WriteLine("Usage: win_uia_ocr_v2.exe langs | ocr <imagePath>");
        return 1;
    }

    static OcrEngine CreateEngine() {
        var engine = OcrEngine.TryCreateFromUserProfileLanguages();
        if (engine != null) return engine;
        foreach (var tag in new[] { "zh-Hans-CN", "zh-CN", "en-US" }) {
            try {
                var lang = new Language(tag);
                if (OcrEngine.IsLanguageSupported(lang)) {
                    engine = OcrEngine.TryCreateFromLanguage(lang);
                    if (engine != null) return engine;
                }
            } catch { }
        }
        foreach (var lang in OcrEngine.AvailableRecognizerLanguages) {
            engine = OcrEngine.TryCreateFromLanguage(lang);
            if (engine != null) return engine;
        }
        return null;
    }

    static string CleanCjkSpaces(string text) {
        if (string.IsNullOrEmpty(text)) return "";
        string s = Regex.Replace(text, @"(?<=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])\s+(?=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef])", "");
        s = Regex.Replace(s, @"\s+", " ").Trim();
        return s;
    }

    static string JsonEscape(string s) {
        if (s == null) return "";
        return s.Replace("\\", "\\\\").Replace("\"", "\\\"").Replace("\r", " ").Replace("\n", " ").Replace("\t", " ");
    }

    static int RunOcr(string imgPath) {
        var engine = CreateEngine();
        if (engine == null) {
            Console.WriteLine("[OCR_UNAVAILABLE] No Windows OCR language pack available.");
            return 3;
        }
        var file = Await(StorageFile.GetFileFromPathAsync(imgPath));
        using (var stream = Await(file.OpenAsync(FileAccessMode.Read))) {
            var decoder = Await(BitmapDecoder.CreateAsync(stream));
            var sbmp = Await(decoder.GetSoftwareBitmapAsync());
            var result = Await(engine.RecognizeAsync(sbmp));
            var sb = new StringBuilder();
            sb.Append("[");
            bool first = true;
            foreach (var line in result.Lines) {
                if (line.Words.Count == 0) continue;
                double minX = double.MaxValue, minY = double.MaxValue;
                double maxX = double.MinValue, maxY = double.MinValue;
                foreach (var w in line.Words) {
                    var r = w.BoundingRect;
                    if (r.X < minX) minX = r.X;
                    if (r.Y < minY) minY = r.Y;
                    if (r.X + r.Width > maxX) maxX = r.X + r.Width;
                    if (r.Y + r.Height > maxY) maxY = r.Y + r.Height;
                }
                string clean = CleanCjkSpaces(line.Text);
                if (string.IsNullOrWhiteSpace(clean)) continue;
                if (!first) sb.Append(",");
                first = false;
                int x = (int)Math.Round(minX);
                int y = (int)Math.Round(minY);
                int wPx = (int)Math.Round(maxX - minX);
                int hPx = (int)Math.Round(maxY - minY);
                sb.AppendFormat("{{\"text\":\"{0}\",\"x\":{1},\"y\":{2},\"w\":{3},\"h\":{4}}}",
                    JsonEscape(clean), x, y, wPx, hPx);
            }
            sb.Append("]");
            Console.WriteLine(sb.ToString());
            return 0;
        }
    }
}
'@
    Set-Content -Path $csPath -Value $csCode -Encoding UTF8
    $cscArgs = @(
        "/nologo", "/target:exe", "/optimize+",
        "/out:$OcrHelperExe",
        "/r:$rtDll",
        "/r:C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Runtime.dll",
        "/r:$(Join-Path $winmdDir 'Windows.Foundation.winmd')",
        "/r:$(Join-Path $winmdDir 'Windows.Globalization.winmd')",
        "/r:$(Join-Path $winmdDir 'Windows.Graphics.winmd')",
        "/r:$(Join-Path $winmdDir 'Windows.Media.winmd')",
        "/r:$(Join-Path $winmdDir 'Windows.Storage.winmd')",
        $csPath
    )
    $out = & $csc @cscArgs 2>&1
    Remove-Item -LiteralPath $csPath -Force -ErrorAction SilentlyContinue
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $OcrHelperExe)) {
        return $null
    }
    return $OcrHelperExe
}

function Get-AvailableOcrLanguages {
    # Fast path for Windows PowerShell 5.1 native WinRT
    try {
        [void][Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
        $langs = [Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages
        $tags = @()
        foreach ($l in $langs) { $tags += $l.LanguageTag }
        if ($tags.Count -gt 0) { return $tags }
    } catch { }
    # Universal fallback via built-in .NET Framework 4.x csc.exe + WinMetadata (works on PS 5.1 & PS 7.x)
    try {
        $exe = Ensure-OcrHelper
        if ($exe) {
            $lines = & $exe langs 2>$null
            $tags = @($lines | Where-Object { -not [string]::IsNullOrWhiteSpace($_) } | ForEach-Object { $_.Trim() })
            return $tags
        }
    } catch { }
    return @()
}

function Get-ShortControlType([System.Windows.Automation.AutomationElement]$el) {
    $ct = $el.Current.ControlType.ProgrammaticName
    if ($ct -and $ct.StartsWith("ControlType.")) {
        return $ct.Substring(12)
    }
    return "$ct"
}

function Get-ElementValue([System.Windows.Automation.AutomationElement]$el) {
    $patObj = $null
    if ($el.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$patObj)) {
        try {
            $v = ([System.Windows.Automation.ValuePattern]$patObj).Current.Value
            if ($null -ne $v -and $v.Length -gt 80) { $v = $v.Substring(0, 80) + "..." }
            return $v
        } catch { }
    }
    return $null
}

function Get-TopWindows([string]$filterText, [bool]$includeHidden = $false) {
    $all = [WinUiaNative]::EnumerateTopWindows()
    $procNameCache = @{}
    $visibleList = New-Object System.Collections.Generic.List[object]
    $hiddenList = New-Object System.Collections.Generic.List[object]

    foreach ($w in $all) {
        if ($w.Hwnd -eq 0) { continue }
        if ($w.IsCloaked) { continue }

        $procName = ""
        if ($w.Pid -gt 0) {
            if ($procNameCache.ContainsKey($w.Pid)) {
                $procName = $procNameCache[$w.Pid]
            } else {
                try { $procName = (Get-Process -Id $w.Pid -ErrorAction SilentlyContinue).ProcessName } catch { $procName = "" }
                $procNameCache[$w.Pid] = $procName
            }
        }

        $title = $w.Title
        $matchesFilter = $true
        if (-not [string]::IsNullOrWhiteSpace($filterText)) {
            $matchesFilter = ($title -like "*$filterText*") -or ($procName -like "*$filterText*") -or ($w.ClassName -like "*$filterText*")
        }
        if (-not $matchesFilter) { continue }

        $isElevatedTarget = ($w.Elevation -eq "elevated") -or ($w.Elevation -eq "access_denied")
        $elevMismatch = (-not $script:CurrentIsAdmin) -and $isElevatedTarget

        if ($w.IsVisible) {
            if ([string]::IsNullOrWhiteSpace($title)) { continue }
            if (-not $w.IsIconic -and ($w.Width -lt 40 -or $w.Height -lt 30)) { continue }
            $stateStr = if ($w.IsIconic) { "minimized" } else { "normal" }
            $visibleList.Add([pscustomobject]@{
                Hwnd             = $w.Hwnd
                Pid              = $w.Pid
                Process          = $procName
                Title            = $title
                ClassName        = $w.ClassName
                State            = $stateStr
                Elevated         = $isElevatedTarget
                ElevationMismatch = $elevMismatch
                ElevationDetail  = $w.Elevation
                Bounds           = ("{0},{1},{2}x{3}" -f $w.Left, $w.Top, $w.Width, $w.Height)
            })
        } else {
            # Collect candidate hidden/tray main windows only when requested or as filter fallback
            if (-not [string]::IsNullOrWhiteSpace($title)) {
                $hiddenList.Add([pscustomobject]@{
                    Hwnd             = $w.Hwnd
                    Pid              = $w.Pid
                    Process          = $procName
                    Title            = $title
                    ClassName        = $w.ClassName
                    State            = "hidden/tray"
                    Elevated         = $isElevatedTarget
                    ElevationMismatch = $elevMismatch
                    ElevationDetail  = $w.Elevation
                    Bounds           = ("{0},{1},{2}x{3}" -f $w.Left, $w.Top, $w.Width, $w.Height)
                })
            }
        }
    }

    if ($includeHidden) {
        foreach ($h in $hiddenList) { $visibleList.Add($h) }
    } elseif (-not [string]::IsNullOrWhiteSpace($filterText) -and $visibleList.Count -eq 0 -and $hiddenList.Count -gt 0) {
        foreach ($h in $hiddenList) { $visibleList.Add($h) }
    }

    return $visibleList
}

function Test-WindowElevationMismatch([long]$targetHwnd) {
    if ($script:CurrentIsAdmin -or $targetHwnd -eq 0) { return $false }
    $targetPid = [uint32]0
    [void][WinUiaNative]::GetWindowThreadProcessId([IntPtr]$targetHwnd, [ref]$targetPid)
    if ($targetPid -eq 0) { return $false }
    $elev = [WinUiaNative]::CheckProcessElevation($targetPid)
    return ($elev -eq "elevated" -or $elev -eq "access_denied")
}

function Resolve-TargetWindow([long]$targetHwnd, [string]$targetTitle) {
    if ($targetHwnd -ne 0) {
        if (Test-WindowElevationMismatch $targetHwnd) {
            Write-Output ("[ELEVATION_MISMATCH] Target window (hwnd={0}) runs with elevated/protected privileges while current process is non-admin. UIA/input calls may be blocked by Windows UIPI." -f $targetHwnd)
        }
        return [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$targetHwnd)
    }
    if (-not [string]::IsNullOrWhiteSpace($targetTitle)) {
        $matches = Get-TopWindows -filterText $targetTitle -includeHidden $false
        if ($matches.Count -gt 0) {
            $pick = $matches[0]
            if ($pick.ElevationMismatch) {
                Write-Output ("[ELEVATION_MISMATCH] Target window ""{0}"" (hwnd={1}, proc={2}) runs elevated while current process is non-admin. UIA/input calls may be blocked by UIPI." -f $pick.Title, $pick.Hwnd, $pick.Process)
            }
            if ($pick.State -eq "hidden/tray") {
                Write-Output ("[TRAY_OR_HIDDEN] Matched process '{0}' (hwnd={1}) is running, but its main window is hidden (likely minimized to system tray)." -f $pick.Process, $pick.Hwnd)
            }
            return [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$pick.Hwnd)
        }
        throw "No window matched title/process '$targetTitle'. Run 'doctor' or 'windows -Filter ""$targetTitle"" -IncludeHidden' to diagnose."
    }
    $fg = [WinUiaNative]::GetForegroundWindow()
    if ($fg -ne [IntPtr]::Zero) {
        return [System.Windows.Automation.AutomationElement]::FromHandle($fg)
    }
    throw "No foreground window found. Pass -Title or -Hwnd."
}

function Convert-FriendlyKeys([string]$inputKeys) {
    if ([string]::IsNullOrWhiteSpace($inputKeys)) { return "" }
    $lower = $inputKeys.Trim().ToLower()
    switch ($lower) {
        "enter"     { return "{ENTER}" }
        "esc"       { return "{ESC}" }
        "escape"    { return "{ESC}" }
        "tab"       { return "{TAB}" }
        "backspace" { return "{BACKSPACE}" }
        "delete"    { return "{DELETE}" }
        "del"       { return "{DELETE}" }
        "up"        { return "{UP}" }
        "down"      { return "{DOWN}" }
        "left"      { return "{LEFT}" }
        "right"     { return "{RIGHT}" }
        "home"      { return "{HOME}" }
        "end"       { return "{END}" }
        "pgup"      { return "{PGUP}" }
        "pgdn"      { return "{PGDN}" }
    }
    if ($lower -match "^(ctrl|alt|shift)\+") {
        $parts = $lower -split "\+"
        $prefix = ""
        for ($i = 0; $i -lt $parts.Length - 1; $i++) {
            switch ($parts[$i]) {
                "ctrl"  { $prefix += "^" }
                "alt"   { $prefix += "%" }
                "shift" { $prefix += "+" }
            }
        }
        $last = $parts[$parts.Length - 1]
        $keyToken = switch ($last) {
            "enter"     { "{ENTER}" }
            "esc"       { "{ESC}" }
            "tab"       { "{TAB}" }
            "backspace" { "{BACKSPACE}" }
            "delete"    { "{DELETE}" }
            "f1"        { "{F1}" }
            "f2"        { "{F2}" }
            "f3"        { "{F3}" }
            "f4"        { "{F4}" }
            "f5"        { "{F5}" }
            "f11"       { "{F11}" }
            "f12"       { "{F12}" }
            default     { $last }
        }
        return "$prefix$keyToken"
    }
    return $inputKeys
}

function Load-CacheStore {
    if (-not (Test-Path -LiteralPath $CachePath)) {
        return [pscustomobject]@{ version = 2; lastHwnd = [long]0; windows = @{} }
    }
    try {
        $raw = Get-Content -LiteralPath $CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $winMap = @{}
        if ($raw.version -eq 2 -and $null -ne $raw.windows) {
            foreach ($prop in $raw.windows.PSObject.Properties) {
                $winMap[$prop.Name] = $prop.Value
            }
            return [pscustomobject]@{
                version  = 2
                lastHwnd = [long]$raw.lastHwnd
                windows  = $winMap
            }
        } elseif ($null -ne $raw.hwnd) {
            # Migrate v1 single-window cache seamlessly
            $k = [string]$raw.hwnd
            $winMap[$k] = [pscustomobject]@{
                hwnd        = [long]$raw.hwnd
                title       = [string]$raw.title
                process     = [string]$raw.process
                timestamp   = [string]$raw.timestamp
                winLeft     = 0
                winTop      = 0
                winWidth    = 0
                winHeight   = 0
                uiaElements = @($raw.elements)
                ocrElements = @()
            }
            return [pscustomobject]@{ version = 2; lastHwnd = [long]$raw.hwnd; windows = $winMap }
        }
    } catch { }
    return [pscustomobject]@{ version = 2; lastHwnd = [long]0; windows = @{} }
}

function Save-WindowCache([long]$winHwnd, [string]$winTitle, [string]$winProc, $winRect, [string]$source, [object[]]$items) {
    $store = Load-CacheStore
    $key = [string]$winHwnd
    $existing = if ($store.windows.ContainsKey($key)) { $store.windows[$key] } else { $null }

    $uiaArr = @()
    if ($source -eq "uia") {
        if ($null -ne $items) { $uiaArr = $items }
    } elseif ($existing -and $null -ne $existing.uiaElements) {
        $uiaArr = [object[]]@($existing.uiaElements)
    }

    $ocrArr = @()
    if ($source -eq "ocr") {
        if ($null -ne $items) { $ocrArr = $items }
    } elseif ($existing -and $null -ne $existing.ocrElements) {
        $ocrArr = [object[]]@($existing.ocrElements)
    }

    $store.windows[$key] = [pscustomobject]@{
        hwnd        = $winHwnd
        title       = $winTitle
        process     = $winProc
        timestamp   = (Get-Date).ToString("o")
        winLeft     = [int]$winRect.Left
        winTop      = [int]$winRect.Top
        winWidth    = [int]($winRect.Right - $winRect.Left)
        winHeight   = [int]($winRect.Bottom - $winRect.Top)
        uiaElements = $uiaArr
        ocrElements = $ocrArr
    }
    $store.lastHwnd = $winHwnd
    $store | ConvertTo-Json -Depth 7 | Set-Content -LiteralPath $CachePath -Encoding UTF8
}

function Resolve-CachedRef([string]$refId, [long]$explicitHwnd, [string]$explicitTitle) {
    if (-not (Test-Path -LiteralPath $CachePath)) { throw "No cache found. Run 'snapshot', 'find', or 'ocr' first." }
    $store = Load-CacheStore
    $winEntry = $null
    if ($explicitHwnd -ne 0 -and $store.windows.ContainsKey([string]$explicitHwnd)) {
        $winEntry = $store.windows[[string]$explicitHwnd]
    } elseif (-not [string]::IsNullOrWhiteSpace($explicitTitle)) {
        foreach ($kv in $store.windows.GetEnumerator()) {
            if ($kv.Value.title -like "*$explicitTitle*" -or $kv.Value.process -like "*$explicitTitle*") {
                $winEntry = $kv.Value
                break
            }
        }
    }
    if ($null -eq $winEntry -and $store.lastHwnd -ne 0 -and $store.windows.ContainsKey([string]$store.lastHwnd)) {
        $winEntry = $store.windows[[string]$store.lastHwnd]
    }
    if ($null -eq $winEntry) { throw "No cached window state available. Run 'snapshot', 'find', or 'ocr' first." }

    $pool = if ($refId.StartsWith("@o")) { @($winEntry.ocrElements) } else { @($winEntry.uiaElements) }
    $target = $pool | Where-Object { $_.ref -eq $refId } | Select-Object -First 1
    if ($null -eq $target) {
        # Fallback search in the other pool just in case
        $altPool = if ($refId.StartsWith("@o")) { @($winEntry.uiaElements) } else { @($winEntry.ocrElements) }
        $target = $altPool | Where-Object { $_.ref -eq $refId } | Select-Object -First 1
    }
    if ($null -eq $target) {
        throw ("Ref '{0}' not found in cached state for window ""{1}"" (hwnd={2})." -f $refId, $winEntry.title, $winEntry.hwnd)
    }

    # Recompute live screen coordinates if window moved since cache
    $liveCx = [int]$target.cx
    $liveCy = [int]$target.cy
    if ($null -ne $target.relX -and $null -ne $target.relY -and $winEntry.hwnd -ne 0) {
        $r = New-Object WinUiaNative+RECT
        if ([WinUiaNative]::GetWindowRect([IntPtr][long]$winEntry.hwnd, [ref]$r) -and ($r.Right - $r.Left) -gt 20) {
            $liveCx = $r.Left + [int]$target.relX
            $liveCy = $r.Top + [int]$target.relY
        }
    }

    return [pscustomobject]@{
        State  = $winEntry
        Target = $target
        LiveCx = $liveCx
        LiveCy = $liveCy
    }
}

function ConvertTo-IntArray($rawArr) {
    if ($null -eq $rawArr) { return $null }
    $list = New-Object System.Collections.Generic.List[int]
    foreach ($item in $rawArr) {
        if ($null -ne $item) { $list.Add([int]$item) }
    }
    if ($list.Count -eq 0) { return $null }
    return [int[]]$list.ToArray()
}

function Pick-ClosestElement($candidates, $target) {
    if ($null -eq $candidates -or $candidates.Count -eq 0) { return $null }
    if ($candidates.Count -eq 1) { return $candidates.Item(0) }
    $best = $null
    $bestScore = [double]::MaxValue
    for ($i = 0; $i -lt $candidates.Count; $i++) {
        $cand = $candidates.Item($i)
        try {
            $rect = $cand.Current.BoundingRectangle
            $dx = ($rect.Left + $rect.Width / 2.0) - [double]$target.cx
            $dy = ($rect.Top + $rect.Height / 2.0) - [double]$target.cy
            $dist = [Math]::Sqrt($dx * $dx + $dy * $dy)
            $ct = Get-ShortControlType $cand
            if ($target.type -and $ct -ne $target.type) { $dist += 10000.0 }
            if ($dist -lt $bestScore) {
                $bestScore = $dist
                $best = $cand
            }
        } catch { }
    }
    return $best
}

function Get-ElementToggleState([System.Windows.Automation.AutomationElement]$el) {
    $patObj = $null
    if ($el.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$patObj)) {
        try {
            return ([System.Windows.Automation.TogglePattern]$patObj).Current.ToggleState.ToString()
        } catch { }
    }
    return $null
}

function Find-CachedElement([long]$targetHwnd, $target) {
    if ($targetHwnd -eq 0) { return $null }
    try {
        $win = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$targetHwnd)
        if ($null -eq $win) { return $null }

        # Priority 1: Exact RuntimeId match (safely cast JSON object[] -> int[])
        $rid = ConvertTo-IntArray $target.runtimeId
        if ($null -ne $rid -and $rid.Length -gt 0) {
            try {
                $ridCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::RuntimeIdProperty, $rid)
                $exact = $win.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $ridCond)
                if ($null -ne $exact) { return $exact }
            } catch { }
        }

        # Priority 2: AutomationId + Name
        if (-not [string]::IsNullOrWhiteSpace($target.autoId)) {
            $conds = New-Object System.Collections.Generic.List[System.Windows.Automation.Condition]
            $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, [string]$target.autoId)))
            if (-not [string]::IsNullOrWhiteSpace($target.name)) {
                $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, [string]$target.name)))
            }
            $cond = if ($conds.Count -eq 1) { $conds[0] } else { New-Object System.Windows.Automation.AndCondition($conds.ToArray()) }
            $all = $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)
            $hit = Pick-ClosestElement -candidates $all -target $target
            if ($null -ne $hit) { return $hit }
        }

        # Priority 3: ClassName + Name (or Name only) + closest coordinate
        $conds3 = New-Object System.Collections.Generic.List[System.Windows.Automation.Condition]
        if (-not [string]::IsNullOrWhiteSpace($target.className)) {
            $conds3.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ClassNameProperty, [string]$target.className)))
        }
        if (-not [string]::IsNullOrWhiteSpace($target.name)) {
            $conds3.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, [string]$target.name)))
        }
        if ($conds3.Count -gt 0) {
            $cond3 = if ($conds3.Count -eq 1) { $conds3[0] } else { New-Object System.Windows.Automation.AndCondition($conds3.ToArray()) }
            $all3 = $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond3)
            $hit3 = Pick-ClosestElement -candidates $all3 -target $target
            if ($null -ne $hit3) { return $hit3 }
        }

        # Priority 4: Nameless TogglePattern controls matched by closest coordinate
        if (-not [string]::IsNullOrWhiteSpace($target.toggleState)) {
            $togCond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::IsTogglePatternAvailableProperty, $true)
            $all4 = $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $togCond)
            $hit4 = Pick-ClosestElement -candidates $all4 -target $target
            if ($null -ne $hit4) { return $hit4 }
        }
    } catch { }
    return $null
}

function Invoke-UiaBfsScan {
    param(
        [System.Windows.Automation.AutomationElement]$WinEl,
        [string]$ViewMode = "control",
        [int]$LimitNodes = 120,
        [int]$LimitDepth = 25,
        [int]$LimitVisit = 2400,
        [string]$MatchQuery = "",
        [string]$MatchControlType = "",
        [bool]$OnlyInteractive = $false
    )

    $winHwnd = [long]$WinEl.Current.NativeWindowHandle
    $winTitle = $WinEl.Current.Name
    $winPid = $WinEl.Current.ProcessId
    $winProc = ""
    try { $winProc = (Get-Process -Id $winPid -ErrorAction SilentlyContinue).ProcessName } catch { }

    $winRect = New-Object WinUiaNative+RECT
    [void][WinUiaNative]::GetWindowRect([IntPtr]$winHwnd, [ref]$winRect)
    $winW = [Math]::Max(1, $winRect.Right - $winRect.Left)
    $winH = [Math]::Max(1, $winRect.Bottom - $winRect.Top)
    $winArea = [double]$winW * [double]$winH

    $interactiveTypes = @(
        "Button", "Edit", "Document", "ComboBox", "CheckBox", "RadioButton",
        "MenuItem", "TabItem", "Tab", "ListItem", "TreeItem", "DataItem",
        "Hyperlink", "SplitButton", "Slider"
    )
    $readableTypes = @("Text", "StatusBar")
    $conditionalTypes = @("Custom", "Pane", "Group", "Image", "Table")

    $walker = if ($ViewMode -eq "raw") {
        [System.Windows.Automation.TreeWalker]::RawViewWalker
    } else {
        [System.Windows.Automation.TreeWalker]::ControlViewWalker
    }
    $viewLabel = if ($ViewMode -eq "raw") { "RawView" } else { "ControlView" }

    $elements = New-Object System.Collections.Generic.List[object]
    $visited = 0
    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue([pscustomobject]@{ El = $WinEl; Depth = 0 })

    while ($queue.Count -gt 0 -and $elements.Count -lt $LimitNodes -and $visited -lt $LimitVisit) {
        $item = $queue.Dequeue()
        $el = $item.El
        $depth = $item.Depth
        $visited++

        try {
            if ($depth -gt 0) {
                $ct = Get-ShortControlType $el
                $isInteractive = $interactiveTypes -contains $ct
                $isReadable = (-not $OnlyInteractive) -and ($readableTypes -contains $ct)
                $isConditional = (-not $OnlyInteractive) -and ($conditionalTypes -contains $ct)

                $typeAllowed = $isInteractive -or $isReadable -or $isConditional
                if (-not [string]::IsNullOrWhiteSpace($MatchControlType)) {
                    $typeAllowed = ($ct -like "*$MatchControlType*")
                }

                if ($typeAllowed) {
                    $offscreen = $el.Current.IsOffscreen
                    $enabled = $el.Current.IsEnabled
                    $rect = $el.Current.BoundingRectangle
                    $validRect = (-not [double]::IsInfinity($rect.Width)) -and (-not [double]::IsNaN($rect.Width)) -and ($rect.Width -ge 2) -and ($rect.Height -ge 2)

                    if (-not $offscreen -and $validRect) {
                        $name = ($el.Current.Name -replace "[\r\n]+", " ").Trim()
                        $helpText = ""
                        try { $helpText = ($el.Current.HelpText -replace "[\r\n]+", " ").Trim() } catch { }
                        $autoId = $el.Current.AutomationId
                        $clsName = $el.Current.ClassName
                        $val = Get-ElementValue $el
                        if ($val) { $val = ($val -replace "[\r\n]+", " ").Trim() }

                        $displayName = if (-not [string]::IsNullOrWhiteSpace($name)) { $name } elseif (-not [string]::IsNullOrWhiteSpace($helpText)) { $helpText } else { "" }
                        $hasTextInfo = (-not [string]::IsNullOrWhiteSpace($displayName)) -or (-not [string]::IsNullOrWhiteSpace($val))
                        $toggleState = if ($isInteractive) { Get-ElementToggleState $el } else { $null }

                        $includeNode = $false
                        if ($isConditional -and [string]::IsNullOrWhiteSpace($MatchControlType)) {
                            $nodeArea = [double]$rect.Width * [double]$rect.Height
                            if ($hasTextInfo -and $nodeArea -le ($winArea * 0.85)) {
                                $includeNode = $true
                            }
                        } else {
                            if ($hasTextInfo -or ($isInteractive -and (-not [string]::IsNullOrWhiteSpace($autoId) -or $null -ne $toggleState))) {
                                $includeNode = $true
                            }
                        }

                        if ($includeNode) {
                            $passQuery = $true
                            if (-not [string]::IsNullOrWhiteSpace($MatchQuery)) {
                                $toggleTag = if ($toggleState) { "toggle:$toggleState" } else { "" }
                                $passQuery = ($name -like "*$MatchQuery*") -or ($helpText -like "*$MatchQuery*") -or ($autoId -like "*$MatchQuery*") -or ($val -like "*$MatchQuery*") -or ($clsName -like "*$MatchQuery*") -or ($ct -like "*$MatchQuery*") -or ($toggleTag -like "*$MatchQuery*")
                            }
                            if ($passQuery) {
                                $refId = "@e" + ($elements.Count + 1)
                                $cx = [int]($rect.Left + ($rect.Width / 2.0))
                                $cy = [int]($rect.Top + ($rect.Height / 2.0))
                                $ridArr = @()
                                try {
                                    $rawRid = $el.GetRuntimeId()
                                    if ($null -ne $rawRid) { $ridArr = @($rawRid | ForEach-Object { [int]$_ }) }
                                } catch { }
                                $elements.Add([pscustomobject]@{
                                    ref         = $refId
                                    type        = $ct
                                    name        = $displayName
                                    rawName     = $name
                                    helpText    = $helpText
                                    value       = $val
                                    autoId      = $autoId
                                    className   = $clsName
                                    runtimeId   = $ridArr
                                    toggleState = $toggleState
                                    enabled     = $enabled
                                    cx          = $cx
                                    cy          = $cy
                                    relX        = ($cx - $winRect.Left)
                                    relY        = ($cy - $winRect.Top)
                                    w           = [int]$rect.Width
                                    h           = [int]$rect.Height
                                    bounds      = ("{0},{1},{2}x{3}" -f [int]$rect.Left, [int]$rect.Top, [int]$rect.Width, [int]$rect.Height)
                                    source      = "uia"
                                })
                            }
                        }
                    }
                }
            }

            if ($depth -lt $LimitDepth) {
                $child = $walker.GetFirstChild($el)
                $cCount = 0
                while ($null -ne $child -and $cCount -lt 250) {
                    $queue.Enqueue([pscustomobject]@{ El = $child; Depth = ($depth + 1) })
                    $child = $walker.GetNextSibling($child)
                    $cCount++
                }
            }
        } catch { }
    }

    $truncated = ($queue.Count -gt 0)
    $elArray = $elements.ToArray()
    Save-WindowCache -winHwnd $winHwnd -winTitle $winTitle -winProc $winProc -winRect $winRect -source "uia" -items $elArray

    return [pscustomobject]@{
        Hwnd      = $winHwnd
        Title     = $winTitle
        Process   = $winProc
        Elements  = $elArray
        Visited   = $visited
        MaxNodes  = $LimitNodes
        Truncated = $truncated
        ViewLabel = $viewLabel
    }
}

function Write-UiaScanOutput($scan) {
    Write-Output ("Window: ""{0}"" (hwnd={1}, proc={2}, items={3})" -f $scan.Title, $scan.Hwnd, $scan.Process, $scan.Elements.Count)
    foreach ($e in $scan.Elements) {
        $line = "{0} [{1}]" -f $e.ref, $e.type
        if ($e.name) { $line += (' "' + $e.name + '"') }
        if ($e.value -and $e.value -ne $e.name) { $line += (' val="' + $e.value + '"') }
        if ($e.toggleState) { $line += (" toggle=" + $e.toggleState) }
        if ($e.autoId) { $line += (" id=" + $e.autoId) }
        if (-not $e.enabled) { $line += " (disabled)" }
        Write-Output $line
    }
    Write-Output ("--- Nodes: {0}/{1} | Visited: {2} | Truncated: {3} | View: {4} ---" -f $scan.Elements.Count, $scan.MaxNodes, $scan.Visited, $scan.Truncated.ToString().ToLower(), $scan.ViewLabel)
}

function Test-BitmapUniform([System.Drawing.Bitmap]$bmp) {
    if ($null -eq $bmp -or $bmp.Width -lt 10 -or $bmp.Height -lt 10) { return $true }
    $marginX = [Math]::Min(20, [int]($bmp.Width / 6))
    $marginY = [Math]::Min(20, [int]($bmp.Height / 6))
    $innerW = [Math]::Max(1, $bmp.Width - 2 * $marginX)
    $innerH = [Math]::Max(1, $bmp.Height - 2 * $marginY)
    $firstArgb = $null
    for ($gx = 0; $gx -lt 5; $gx++) {
        for ($gy = 0; $gy -lt 5; $gy++) {
            $px = [Math]::Min($bmp.Width - 1, $marginX + [int]($innerW * $gx / 4.0))
            $py = [Math]::Min($bmp.Height - 1, $marginY + [int]($innerH * $gy / 4.0))
            $argb = $bmp.GetPixel($px, $py).ToArgb()
            if ($null -eq $firstArgb) {
                $firstArgb = $argb
            } elseif ($argb -ne $firstArgb) {
                return $false
            }
        }
    }
    return $true
}

function Capture-WindowBitmap([long]$winHwnd, [string]$winTitle, [bool]$allowFg) {
    $h = [IntPtr]$winHwnd
    if ([WinUiaNative]::IsIconic($h) -or -not [WinUiaNative]::IsWindowVisible($h)) {
        if (-not $allowFg) {
            Exit-ForegroundRequired ("Window ""{0}"" (hwnd={1}) is minimized or hidden and must be restored to foreground before capturing/OCR." -f $winTitle, $winHwnd)
        }
        Assert-WindowFocused -targetHwnd $winHwnd -label $winTitle
        Start-Sleep -Milliseconds 250
    }

    $rect = New-Object WinUiaNative+RECT
    if (-not [WinUiaNative]::GetWindowRect($h, [ref]$rect)) {
        throw "GetWindowRect failed for hwnd=$winHwnd."
    }
    $w = $rect.Right - $rect.Left
    $hPx = $rect.Bottom - $rect.Top
    if ($w -lt 10 -or $hPx -lt 10) {
        throw ("Invalid window bounds ({0}x{1}) for hwnd={2}." -f $w, $hPx, $winHwnd)
    }

    # Attempt 1: Pure background PrintWindow(PW_RENDERFULLCONTENT = 2)
    $bmp = New-Object System.Drawing.Bitmap($w, $hPx, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $pwOk = $false
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $hdc = $g.GetHdc()
        try {
            $pwOk = [WinUiaNative]::PrintWindow($h, $hdc, [WinUiaNative]::PW_RENDERFULLCONTENT)
        } finally {
            $g.ReleaseHdc($hdc)
        }
    } finally {
        $g.Dispose()
    }

    $isBlank = (-not $pwOk) -or (Test-BitmapUniform $bmp)
    if (-not $isBlank) {
        return [pscustomobject]@{ Bitmap = $bmp; Rect = $rect; Method = "PrintWindow" }
    }

    $bmp.Dispose()
    if (-not $allowFg) {
        Exit-ForegroundRequired ("Background PrintWindow returned a blank/black frame for ""{0}"" (hwnd={1}); foreground CopyFromScreen capture is required." -f $winTitle, $winHwnd)
    }

    # Attempt 2: Foreground CopyFromScreen with exact GetWindowRect coordinates
    Assert-WindowFocused -targetHwnd $winHwnd -label $winTitle
    Start-Sleep -Milliseconds 150
    [void][WinUiaNative]::GetWindowRect($h, [ref]$rect)
    $w = $rect.Right - $rect.Left
    $hPx = $rect.Bottom - $rect.Top
    $bmp2 = New-Object System.Drawing.Bitmap($w, $hPx, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g2 = [System.Drawing.Graphics]::FromImage($bmp2)
    try {
        $g2.CopyFromScreen($rect.Left, $rect.Top, 0, 0, $bmp2.Size, [System.Drawing.CopyPixelOperation]::SourceCopy)
    } finally {
        $g2.Dispose()
    }
    return [pscustomobject]@{ Bitmap = $bmp2; Rect = $rect; Method = "CopyFromScreen" }
}

function Invoke-WindowOcr([System.Windows.Automation.AutomationElement]$winEl, [string]$filterText, [bool]$allowFg) {
    $winHwnd = [long]$winEl.Current.NativeWindowHandle
    $winTitle = $winEl.Current.Name
    $winPid = $winEl.Current.ProcessId
    $winProc = ""
    try { $winProc = (Get-Process -Id $winPid -ErrorAction SilentlyContinue).ProcessName } catch { }

    $exe = Ensure-OcrHelper
    if (-not $exe) {
        Write-Output "[OCR_UNAVAILABLE] Windows native OCR engine could not be initialized on this system."
        exit 3
    }

    $cap = Capture-WindowBitmap -winHwnd $winHwnd -winTitle $winTitle -allowFg $allowFg
    $tmpPng = Join-Path $env:TEMP ("win_uia_ocr_tmp_{0}_{1}.png" -f $PID, [DateTime]::UtcNow.Ticks)
    try {
        $cap.Bitmap.Save($tmpPng, [System.Drawing.Imaging.ImageFormat]::Png)
        $rawOut = & $exe ocr $tmpPng 2>&1
        $exitCode = $LASTEXITCODE
        $outText = ($rawOut -join "`n").Trim()
        if ($exitCode -eq 3 -or $outText.Contains("[OCR_UNAVAILABLE]")) {
            Write-Output $outText
            exit 3
        }
        if ($exitCode -ne 0) {
            throw "Windows OCR helper failed (exit $exitCode): $outText"
        }

        $parsed = @()
        if (-not [string]::IsNullOrWhiteSpace($outText) -and $outText -ne "[]") {
            $parsed = @($outText | ConvertFrom-Json)
        }

        $ocrList = New-Object System.Collections.Generic.List[object]
        foreach ($line in $parsed) {
            $txt = [string]$line.text
            if ([string]::IsNullOrWhiteSpace($txt)) { continue }
            if (-not [string]::IsNullOrWhiteSpace($filterText) -and ($txt -notlike "*$filterText*")) {
                continue
            }
            $refId = "@o" + ($ocrList.Count + 1)
            $rx = [int]$line.x
            $ry = [int]$line.y
            $rw = [Math]::Max(1, [int]$line.w)
            $rh = [Math]::Max(1, [int]$line.h)
            $relCx = [int]($rx + ($rw / 2.0))
            $relCy = [int]($ry + ($rh / 2.0))
            $cx = $cap.Rect.Left + $relCx
            $cy = $cap.Rect.Top + $relCy
            $ocrList.Add([pscustomobject]@{
                ref    = $refId
                type   = "OcrText"
                name   = $txt
                cx     = $cx
                cy     = $cy
                relX   = $relCx
                relY   = $relCy
                x      = $rx
                y      = $ry
                w      = $rw
                h      = $rh
                bounds = ("{0},{1},{2}x{3}" -f ($cap.Rect.Left + $rx), ($cap.Rect.Top + $ry), $rw, $rh)
                source = "ocr"
            })
        }

        $ocrArray = $ocrList.ToArray()
        Save-WindowCache -winHwnd $winHwnd -winTitle $winTitle -winProc $winProc -winRect $cap.Rect -source "ocr" -items $ocrArray

        return [pscustomobject]@{
            Hwnd     = $winHwnd
            Title    = $winTitle
            Process  = $winProc
            Method   = $cap.Method
            Elements = $ocrArray
        }
    } finally {
        if ($cap -and $cap.Bitmap) { $cap.Bitmap.Dispose() }
        Remove-Item -LiteralPath $tmpPng -Force -ErrorAction SilentlyContinue
    }
}

function Draw-AnnotatedBitmap([System.Drawing.Bitmap]$bmp, [long]$winHwnd) {
    $store = Load-CacheStore
    $key = [string]$winHwnd
    if (-not $store.windows.ContainsKey($key)) { return 0 }
    $entry = $store.windows[$key]

    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $font = New-Object System.Drawing.Font("Consolas", 9, [System.Drawing.FontStyle]::Bold)
    $penUia = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(220, 0, 120, 215), 2)
    $brushUia = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(215, 0, 120, 215))
    $penOcr = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(230, 220, 38, 38), 2)
    $brushOcr = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(220, 220, 38, 38))
    $brushWhite = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::White)
    $drawn = 0
    try {
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias

        foreach ($e in @($entry.uiaElements)) {
            if ($null -eq $e -or $null -eq $e.w -or $null -eq $e.h) { continue }
            $bx = [int]($e.relX - ($e.w / 2.0))
            $by = [int]($e.relY - ($e.h / 2.0))
            $bw = [Math]::Max(4, [int]$e.w)
            $bh = [Math]::Max(4, [int]$e.h)
            if ($bx + $bw -lt 0 -or $by + $bh -lt 0 -or $bx -ge $bmp.Width -or $by -ge $bmp.Height) { continue }
            $g.DrawRectangle($penUia, $bx, $by, $bw, $bh)
            $lbl = [string]$e.ref
            $sz = $g.MeasureString($lbl, $font)
            $lx = [Math]::Max(0, [Math]::Min($bmp.Width - [int]$sz.Width - 2, $bx))
            $ly = [Math]::Max(0, $by - [int]$sz.Height)
            $g.FillRectangle($brushUia, $lx, $ly, [int]$sz.Width + 2, [int]$sz.Height)
            $g.DrawString($lbl, $font, $brushWhite, $lx + 1, $ly)
            $drawn++
        }

        foreach ($o in @($entry.ocrElements)) {
            if ($null -eq $o -or $null -eq $o.w -or $null -eq $o.h) { continue }
            $bx = if ($null -ne $o.x) { [int]$o.x } else { [int]($o.relX - ($o.w / 2.0)) }
            $by = if ($null -ne $o.y) { [int]$o.y } else { [int]($o.relY - ($o.h / 2.0)) }
            $bw = [Math]::Max(4, [int]$o.w)
            $bh = [Math]::Max(4, [int]$o.h)
            if ($bx + $bw -lt 0 -or $by + $bh -lt 0 -or $bx -ge $bmp.Width -or $by -ge $bmp.Height) { continue }
            $g.DrawRectangle($penOcr, $bx, $by, $bw, $bh)
            $lbl = [string]$o.ref
            $sz = $g.MeasureString($lbl, $font)
            $lx = [Math]::Max(0, [Math]::Min($bmp.Width - [int]$sz.Width - 2, $bx))
            $ly = [Math]::Max(0, $by - [int]$sz.Height)
            $g.FillRectangle($brushOcr, $lx, $ly, [int]$sz.Width + 2, [int]$sz.Height)
            $g.DrawString($lbl, $font, $brushWhite, $lx + 1, $ly)
            $drawn++
        }
    } finally {
        $brushWhite.Dispose(); $brushOcr.Dispose(); $penOcr.Dispose()
        $brushUia.Dispose(); $penUia.Dispose(); $font.Dispose(); $g.Dispose()
    }
    return $drawn
}

function Try-BackgroundInvoke([long]$targetHwnd, $target) {
    $found = Find-CachedElement -targetHwnd $targetHwnd -target $target
    if ($null -eq $found) { return $null }
    try {
        $pat = $null
        if ($found.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.InvokePattern]$pat).Invoke()
            return "InvokePattern"
        }
        if ($found.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.TogglePattern]$pat).Toggle()
            return "TogglePattern"
        }
        if ($found.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.SelectionItemPattern]$pat).Select()
            return "SelectionItemPattern"
        }
        if ($found.TryGetCurrentPattern([System.Windows.Automation.ExpandCollapsePattern]::Pattern, [ref]$pat)) {
            $ec = [System.Windows.Automation.ExpandCollapsePattern]$pat
            if ($ec.Current.ExpandCollapseState -eq [System.Windows.Automation.ExpandCollapseState]::Collapsed) {
                $ec.Expand()
            } else {
                $ec.Collapse()
            }
            return "ExpandCollapsePattern"
        }
    } catch { }
    return $null
}

function Try-BackgroundSetText([long]$targetHwnd, $target, [string]$newText, [bool]$clearFirst) {
    $found = Find-CachedElement -targetHwnd $targetHwnd -target $target
    if ($null -eq $found) { return $null }
    try {
        $pat = $null
        if ($found.TryGetCurrentPattern([System.Windows.Automation.ValuePattern]::Pattern, [ref]$pat)) {
            $vp = [System.Windows.Automation.ValuePattern]$pat
            if (-not $vp.Current.IsReadOnly) {
                $finalText = $newText
                if (-not $clearFirst) {
                    $existing = $vp.Current.Value
                    if ($existing) { $finalText = $existing + $newText }
                }
                $vp.SetValue($finalText)
                return "ValuePattern"
            }
        }
    } catch { }
    try {
        $childHwnd = [long]$found.Current.NativeWindowHandle
        if ($childHwnd -gt 0 -and $clearFirst) {
            if ([WinUiaNative]::SetWindowTextBg($childHwnd, $newText)) {
                return "WM_SETTEXT"
            }
        }
    } catch { }
    return $null
}

function Exit-ForegroundRequired([string]$reason) {
    Write-Output ("[FOREGROUND_REQUIRED] {0}" -f $reason)
    Write-Output "Action aborted without stealing focus, mouse, or clipboard. Ask the user for permission and retry with -AllowForeground."
    exit 2
}

function Assert-StaForClipboard {
    $apt = [System.Threading.Thread]::CurrentThread.GetApartmentState()
    if ($apt -ne [System.Threading.ApartmentState]::STA) {
        throw "Clipboard operations require an STA thread (current: $apt). Run powershell.exe with -STA."
    }
}

function Get-ClipboardTextRetry {
    Assert-StaForClipboard
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            if ([System.Windows.Forms.Clipboard]::ContainsText()) {
                return [pscustomobject]@{ HasText = $true; Text = [System.Windows.Forms.Clipboard]::GetText() }
            }
            return [pscustomobject]@{ HasText = $false; Text = $null }
        } catch {
            if ($attempt -eq 3) {
                return [pscustomobject]@{ HasText = $false; Text = $null }
            }
            Start-Sleep -Milliseconds 80
        }
    }
    return [pscustomobject]@{ HasText = $false; Text = $null }
}

function Set-ClipboardTextRetry([string]$textValue) {
    Assert-StaForClipboard
    $lastErr = $null
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        try {
            [System.Windows.Forms.Clipboard]::SetText($textValue)
            return $true
        } catch {
            $lastErr = $_.Exception.Message
            Start-Sleep -Milliseconds 80
        }
    }
    throw "Failed to write to Windows Clipboard after 3 retries (possibly locked by another clipboard manager): $lastErr"
}

function Assert-WindowFocused([long]$targetHwnd, [string]$label = "") {
    if ($targetHwnd -eq 0) { return }
    $ok = [WinUiaNative]::FocusHwnd($targetHwnd)
    if (-not $ok) {
        $elevNote = ""
        if (Test-WindowElevationMismatch $targetHwnd) {
            $elevNote = " [ELEVATION_MISMATCH] Target window runs elevated while current process is non-admin."
        }
        throw ("Failed to bring target window (hwnd={0}{1}) to foreground. Aborting input to avoid typing into the wrong window.{2}" -f $targetHwnd, $(if ($label) { ", $label" } else { "" }), $elevNote)
    }
}

switch ($Action) {
    "doctor" {
        $curProc = [System.Diagnostics.Process]::GetCurrentProcess()
        $sessionId = $curProc.SessionId
        $aptState = [System.Threading.Thread]::CurrentThread.GetApartmentState().ToString()
        $ocrLangs = Get-AvailableOcrLanguages
        $ocrStr = if ($ocrLangs.Count -gt 0) { $ocrLangs -join ", " } else { "none" }
        Write-Output "=== win_uia doctor ==="
        Write-Output ("SessionId     : {0}" -f $sessionId)
        if ($sessionId -eq 0) {
            Write-Output "[SESSION_ISOLATED] Current powershell.exe is running in Session 0 (non-interactive service session) and cannot access the interactive user desktop."
        }
        Write-Output ("IsAdmin       : {0}" -f $script:CurrentIsAdmin)
        Write-Output ("ApartmentState: {0}" -f $aptState)
        if ($aptState -ne "STA") {
            Write-Output "[WARNING] Thread is not STA; Clipboard APIs require STA (launch powershell.exe with -STA)."
        }
        Write-Output ("DpiAwareness  : {0}" -f $script:DpiMode)
        Write-Output ("OcrAvailable  : {0} ({1})" -f ($ocrLangs.Count -gt 0), $ocrStr)
        Write-Output ("PSVersion     : {0}" -f $PSVersionTable.PSVersion.ToString())
    }

    "windows" {
        $wins = Get-TopWindows -filterText $Filter -includeHidden $IncludeHidden.IsPresent
        if ($wins.Count -eq 0) {
            if (-not [string]::IsNullOrWhiteSpace($Filter)) {
                $runningProcs = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { $_.ProcessName -like "*$Filter*" })
                if ($runningProcs.Count -gt 0) {
                    $pids = ($runningProcs | Select-Object -ExpandProperty Id) -join ","
                    Write-Output ("[hidden/tray] Process '{0}' is running (pids={1}), but no visible top-level window was found (likely minimized to system tray)." -f $runningProcs[0].ProcessName, $pids)
                    exit 0
                }
            }
            Write-Output "No matching windows."
            exit 0
        }
        $idx = 1
        foreach ($w in $wins) {
            $elevTag = if ($w.ElevationMismatch) { " elevated=true [ELEVATION_MISMATCH]" } elseif ($w.Elevated) { " elevated=true" } else { "" }
            $stateTag = if ($w.State -eq "hidden/tray") { " [hidden/tray]" } else { (" state=" + $w.State) }
            Write-Output ("[{0}] hwnd={1} proc={2}{3}{4} title=""{5}"" bounds={6}" -f $idx, $w.Hwnd, $w.Process, $stateTag, $elevTag, $w.Title, $w.Bounds)
            $idx++
        }
        if ($wins | Where-Object { $_.State -eq "hidden/tray" }) {
            Write-Output "Note: [hidden/tray] indicates the process is running, but its main window is currently hidden (likely minimized to system tray)."
        }
    }

    "launch" {
        if ([string]::IsNullOrWhiteSpace($App)) { throw "Missing -App parameter." }
        if ([string]::IsNullOrWhiteSpace($Args)) {
            Start-Process -FilePath $App
        } else {
            Start-Process -FilePath $App -ArgumentList $Args
        }
        Start-Sleep -Milliseconds 800
        Write-Output "Launched: $App"
    }

    "focus" {
        if (-not $AllowForeground.IsPresent) {
            Exit-ForegroundRequired "Bringing a window to the foreground changes your active focus."
        }
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $h = [long]$win.Current.NativeWindowHandle
        Assert-WindowFocused -targetHwnd $h -label $win.Current.Name
        Write-Output ("Focused: hwnd={0} title=""{1}""" -f $h, $win.Current.Name)
    }

    "snapshot" {
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $maxVisit = [Math]::Max($MaxNodes * 16, 2000)
        $scan = Invoke-UiaBfsScan -WinEl $win -ViewMode $View -LimitNodes $MaxNodes -LimitDepth $MaxDepth -LimitVisit $maxVisit -MatchQuery $Filter -MatchControlType $ControlType -OnlyInteractive $InteractiveOnly.IsPresent
        Write-UiaScanOutput $scan
    }

    "find" {
        if ([string]::IsNullOrWhiteSpace($Query)) { throw "Missing -Query parameter for 'find'." }
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $findMaxNodes = if ($PSBoundParameters.ContainsKey("MaxNodes")) { $MaxNodes } else { 40 }
        $findMaxDepth = [Math]::Max($MaxDepth, 40)
        $scan = Invoke-UiaBfsScan -WinEl $win -ViewMode $View -LimitNodes $findMaxNodes -LimitDepth $findMaxDepth -LimitVisit 5000 -MatchQuery $Query -MatchControlType $ControlType -OnlyInteractive $InteractiveOnly.IsPresent
        Write-UiaScanOutput $scan
    }

    "ocr" {
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $res = Invoke-WindowOcr -winEl $win -filterText $Filter -allowFg $AllowForeground.IsPresent
        Write-Output ("Window: ""{0}"" (hwnd={1}, proc={2}, ocr_items={3}, capture={4})" -f $res.Title, $res.Hwnd, $res.Process, $res.Elements.Count, $res.Method)
        foreach ($o in $res.Elements) {
            Write-Output ("{0} [OcrText] ""{1}"" (rel={2},{3} {4}x{5})" -f $o.ref, $o.name, $o.relX, $o.relY, $o.w, $o.h)
        }
    }

    "screenshot" {
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $winHwnd = [long]$win.Current.NativeWindowHandle
        $winTitle = $win.Current.Name
        $cap = Capture-WindowBitmap -winHwnd $winHwnd -winTitle $winTitle -allowFg $AllowForeground.IsPresent
        try {
            $drawn = 0
            if ($Annotate.IsPresent) {
                $drawn = Draw-AnnotatedBitmap -bmp $cap.Bitmap -winHwnd $winHwnd
            }
            $savePath = if ([string]::IsNullOrWhiteSpace($OutPath)) {
                Join-Path $env:TEMP ("win_uia_shot_{0}.png" -f $winHwnd)
            } else {
                $OutPath
            }
            $parentDir = Split-Path -Parent $savePath
            if ($parentDir -and -not (Test-Path -LiteralPath $parentDir)) {
                New-Item -ItemType Directory -Path $parentDir -Force | Out-Null
            }
            $cap.Bitmap.Save($savePath, [System.Drawing.Imaging.ImageFormat]::Png)
            Write-Output ("Saved screenshot: {0} ({1}x{2}, capture={3}, annotated={4})" -f $savePath, $cap.Bitmap.Width, $cap.Bitmap.Height, $cap.Method, $drawn)
        } finally {
            if ($cap -and $cap.Bitmap) { $cap.Bitmap.Dispose() }
        }
    }

    "scroll" {
        $scrollHwnd = [long]0
        $scrollTitle = ""
        $scrollX = -1
        $scrollY = -1

        if (-not [string]::IsNullOrWhiteSpace($Ref)) {
            $resolved = Resolve-CachedRef -refId $Ref -explicitHwnd $Hwnd -explicitTitle $Title
            $state = $resolved.State
            $target = $resolved.Target
            $scrollHwnd = [long]$state.hwnd
            $scrollTitle = $state.title
            $scrollX = $resolved.LiveCx
            $scrollY = $resolved.LiveCy
            $isOcr = ($target.source -eq "ocr") -or $Ref.StartsWith("@o")

            # Attempt pure background ScrollPattern for UIA refs
            if (-not $isOcr) {
                $found = Find-CachedElement -targetHwnd $scrollHwnd -target $target
                if ($null -ne $found) {
                    $pat = $null
                    if ($found.TryGetCurrentPattern([System.Windows.Automation.ScrollPattern]::Pattern, [ref]$pat)) {
                        $sp = [System.Windows.Automation.ScrollPattern]$pat
                        $hAmt = [System.Windows.Automation.ScrollAmount]::NoAmount
                        $vAmt = [System.Windows.Automation.ScrollAmount]::NoAmount
                        switch ($Direction) {
                            "up"    { if ($sp.Current.VerticallyScrollable)   { $vAmt = [System.Windows.Automation.ScrollAmount]::SmallDecrement } }
                            "down"  { if ($sp.Current.VerticallyScrollable)   { $vAmt = [System.Windows.Automation.ScrollAmount]::SmallIncrement } }
                            "left"  { if ($sp.Current.HorizontallyScrollable) { $hAmt = [System.Windows.Automation.ScrollAmount]::SmallDecrement } }
                            "right" { if ($sp.Current.HorizontallyScrollable) { $hAmt = [System.Windows.Automation.ScrollAmount]::SmallIncrement } }
                        }
                        if ($hAmt -ne [System.Windows.Automation.ScrollAmount]::NoAmount -or $vAmt -ne [System.Windows.Automation.ScrollAmount]::NoAmount) {
                            $ticks = [Math]::Max(1, $Amount)
                            for ($i = 0; $i -lt $ticks; $i++) {
                                $sp.Scroll($hAmt, $vAmt)
                            }
                            Write-Output ("Scrolled {0} [{1}] ""{2}"" {3} x{4} in background via ScrollPattern (no focus/mouse stolen)" -f $target.ref, $target.type, $target.name, $Direction, $ticks)
                            exit 0
                        }
                    }
                }
            }
        } else {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            $scrollHwnd = [long]$win.Current.NativeWindowHandle
            $scrollTitle = $win.Current.Name
        }

        if (-not $AllowForeground.IsPresent) {
            Exit-ForegroundRequired ("Scrolling {0} x{1} in ""{2}"" requires foreground mouse wheel simulation." -f $Direction, $Amount, $scrollTitle)
        }

        if ($scrollHwnd -ne 0) {
            Assert-WindowFocused -targetHwnd $scrollHwnd -label $scrollTitle
            if ($scrollX -lt 0 -or $scrollY -lt 0) {
                $r = New-Object WinUiaNative+RECT
                if ([WinUiaNative]::GetWindowRect([IntPtr]$scrollHwnd, [ref]$r)) {
                    $scrollX = [int]($r.Left + ($r.Right - $r.Left) / 2.0)
                    $scrollY = [int]($r.Top + ($r.Bottom - $r.Top) / 2.0)
                }
            }
        }
        if ($scrollX -lt 0 -or $scrollY -lt 0) { throw "Could not determine scroll target coordinates." }
        [WinUiaNative]::ScrollAt($scrollX, $scrollY, $Direction, $Amount)
        Write-Output ("Scrolled {0} x{1} at ({2},{3}) in ""{4}"" [foreground]" -f $Direction, $Amount, $scrollX, $scrollY, $scrollTitle)
    }

    "wait-for" {
        if ([string]::IsNullOrWhiteSpace($Query)) { throw "Missing -Query parameter for 'wait-for'." }
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $deadline = [DateTime]::UtcNow.AddMilliseconds([Math]::Max(100, $TimeoutMs))
        $attempts = 0
        while ($true) {
            $attempts++
            if ($Mode -eq "ocr") {
                $res = Invoke-WindowOcr -winEl $win -filterText $Query -allowFg $AllowForeground.IsPresent
                if ($res.Elements.Count -gt 0) {
                    Write-Output ("Matched ""{0}"" in mode=ocr after {1} attempt(s):" -f $Query, $attempts)
                    foreach ($o in $res.Elements) {
                        Write-Output ("{0} [OcrText] ""{1}"" (rel={2},{3} {4}x{5})" -f $o.ref, $o.name, $o.relX, $o.relY, $o.w, $o.h)
                    }
                    exit 0
                }
            } else {
                $scan = Invoke-UiaBfsScan -WinEl $win -ViewMode $View -LimitNodes 15 -LimitDepth ([Math]::Max($MaxDepth, 35)) -LimitVisit 3000 -MatchQuery $Query -MatchControlType $ControlType -OnlyInteractive $InteractiveOnly.IsPresent
                if ($scan.Elements.Count -gt 0) {
                    Write-Output ("Matched ""{0}"" in mode=uia after {1} attempt(s):" -f $Query, $attempts)
                    Write-UiaScanOutput $scan
                    exit 0
                }
            }
            if ([DateTime]::UtcNow -ge $deadline) {
                Write-Output ("[TIMEOUT] Query ""{0}"" not found in mode={1} within {2}ms ({3} attempt(s))." -f $Query, $Mode, $TimeoutMs, $attempts)
                exit 1
            }
            Start-Sleep -Milliseconds ([Math]::Max(50, $IntervalMs))
        }
    }

    "click" {
        if ($X -ge 0 -and $Y -ge 0) {
            if (-not $AllowForeground.IsPresent) {
                Exit-ForegroundRequired ("Raw coordinate click ({0},{1}) moves your mouse cursor and requires foreground." -f $X, $Y)
            }
            if ($Hwnd -ne 0) { Assert-WindowFocused -targetHwnd $Hwnd }
            [WinUiaNative]::ClickAt($X, $Y, $Right.IsPresent, $Double.IsPresent)
            Write-Output ("Clicked coordinates ({0},{1}) [foreground]" -f $X, $Y)
            exit 0
        }
        if ([string]::IsNullOrWhiteSpace($Ref)) { throw "Pass -Ref @eN / @oN or -X/-Y." }
        $resolved = Resolve-CachedRef -refId $Ref -explicitHwnd $Hwnd -explicitTitle $Title
        $state = $resolved.State
        $target = $resolved.Target
        $clickX = $resolved.LiveCx
        $clickY = $resolved.LiveCy
        $isOcr = ($target.source -eq "ocr") -or $Ref.StartsWith("@o")

        # Step 1: For UIA elements, attempt silent background UIA pattern first (ZERO focus/mouse impact)
        if (-not $isOcr -and -not $Double.IsPresent -and -not $Right.IsPresent) {
            $method = Try-BackgroundInvoke -targetHwnd ([long]$state.hwnd) -target $target
            if ($method) {
                Write-Output ("Invoked {0} [{1}] ""{2}"" in background via {3} (no focus/mouse stolen)" -f $target.ref, $target.type, $target.name, $method)
                exit 0
            }
        }

        # Step 2: Foreground physical mouse click needed -> gate on -AllowForeground
        if (-not $AllowForeground.IsPresent) {
            $kind = if ($Double.IsPresent) { "Double-click" } elseif ($Right.IsPresent) { "Right-click" } else { "Click" }
            $srcHint = if ($isOcr) { "OCR text target" } else { "UIA control (no background pattern)" }
            Exit-ForegroundRequired ("{0} on {1} [{2}] ""{3}"" in ""{4}"" is an {5} and requires foreground mouse simulation." -f $kind, $target.ref, $target.type, $target.name, $state.title, $srcHint)
        }

        if ($state.hwnd -ne 0) {
            Assert-WindowFocused -targetHwnd ([long]$state.hwnd) -label $state.title
            # Recompute live coords right after focus/restore in case window was minimized
            if ($null -ne $target.relX -and $null -ne $target.relY) {
                $r = New-Object WinUiaNative+RECT
                if ([WinUiaNative]::GetWindowRect([IntPtr][long]$state.hwnd, [ref]$r) -and ($r.Right - $r.Left) -gt 20) {
                    $clickX = $r.Left + [int]$target.relX
                    $clickY = $r.Top + [int]$target.relY
                }
            }
        }
        [WinUiaNative]::ClickAt($clickX, $clickY, $Right.IsPresent, $Double.IsPresent)
        Write-Output ("Clicked {0} [{1}] ""{2}"" at ({3},{4}) [foreground]" -f $target.ref, $target.type, $target.name, $clickX, $clickY)
    }

    "type" {
        $state = $null
        $target = $null
        $clickX = 0
        $clickY = 0
        $isOcr = $false
        if (-not [string]::IsNullOrWhiteSpace($Ref)) {
            $resolved = Resolve-CachedRef -refId $Ref -explicitHwnd $Hwnd -explicitTitle $Title
            $state = $resolved.State
            $target = $resolved.Target
            $clickX = $resolved.LiveCx
            $clickY = $resolved.LiveCy
            $isOcr = ($target.source -eq "ocr") -or $Ref.StartsWith("@o")

            # Step 1: For UIA elements, attempt silent background ValuePattern / WM_SETTEXT first
            if (-not $isOcr -and -not $Enter.IsPresent) {
                $bgMethod = Try-BackgroundSetText -targetHwnd ([long]$state.hwnd) -target $target -newText $Text -clearFirst $Clear.IsPresent
                if ($bgMethod) {
                    Write-Output ("Typed {0} chars into {1} [{2}] ""{3}"" in background via {4} (no focus/clipboard stolen)" -f $Text.Length, $target.ref, $target.type, $target.name, $bgMethod)
                    exit 0
                }
            }
        }

        # Step 2: Foreground clipboard+SendKeys needed -> gate on -AllowForeground
        if (-not $AllowForeground.IsPresent) {
            $desc = if ($target) { ("{0} [{1}] ""{2}"" in ""{3}""" -f $target.ref, $target.type, $target.name, $state.title) } else { "active window" }
            $extra = if ($Enter.IsPresent) { " (including pressing Enter)" } else { "" }
            Exit-ForegroundRequired ("Typing into {0}{1} is not supported via background UIA ValuePattern and requires foreground focus + clipboard paste." -f $desc, $extra)
        }

        $targetFocusHwnd = [long]0
        if ($target) {
            if ($state.hwnd -ne 0) {
                $targetFocusHwnd = [long]$state.hwnd
                Assert-WindowFocused -targetHwnd $targetFocusHwnd -label $state.title
                if ($null -ne $target.relX -and $null -ne $target.relY) {
                    $r = New-Object WinUiaNative+RECT
                    if ([WinUiaNative]::GetWindowRect([IntPtr]$targetFocusHwnd, [ref]$r) -and ($r.Right - $r.Left) -gt 20) {
                        $clickX = $r.Left + [int]$target.relX
                        $clickY = $r.Top + [int]$target.relY
                    }
                }
            }
            [WinUiaNative]::ClickAt($clickX, $clickY, $false, $false)
            Start-Sleep -Milliseconds 80
        } elseif ($Hwnd -ne 0 -or -not [string]::IsNullOrWhiteSpace($Title)) {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            $targetFocusHwnd = [long]$win.Current.NativeWindowHandle
            Assert-WindowFocused -targetHwnd $targetFocusHwnd -label $win.Current.Name
        }

        if ($targetFocusHwnd -ne 0 -and -not [WinUiaNative]::IsTargetForeground([IntPtr]$targetFocusHwnd)) {
            throw "Target window (hwnd=$targetFocusHwnd) lost foreground focus before typing. Aborting input."
        }

        if ($Clear.IsPresent) {
            [System.Windows.Forms.SendKeys]::SendWait("^a")
            Start-Sleep -Milliseconds 40
            [System.Windows.Forms.SendKeys]::SendWait("{BACKSPACE}")
            Start-Sleep -Milliseconds 40
        }

        if ($Text.Length -gt 0) {
            $clipBackup = Get-ClipboardTextRetry
            [void](Set-ClipboardTextRetry -textValue $Text)
            Start-Sleep -Milliseconds 40
            if ($targetFocusHwnd -ne 0 -and -not [WinUiaNative]::IsTargetForeground([IntPtr]$targetFocusHwnd)) {
                if ($clipBackup.HasText -and $null -ne $clipBackup.Text) {
                    try { [void](Set-ClipboardTextRetry -textValue $clipBackup.Text) } catch { }
                }
                throw "Target window (hwnd=$targetFocusHwnd) lost foreground focus before Ctrl+V paste. Aborting."
            }
            [System.Windows.Forms.SendKeys]::SendWait("^v")
            Start-Sleep -Milliseconds 80

            if ($clipBackup.HasText -and $null -ne $clipBackup.Text) {
                try { [void](Set-ClipboardTextRetry -textValue $clipBackup.Text) } catch { }
            }
        }

        if ($Enter.IsPresent) {
            Start-Sleep -Milliseconds 50
            [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
        }
        Write-Output ("Typed {0} chars{1} [foreground]" -f $Text.Length, $(if ($Ref) { " into $Ref" } else { "" }))
    }

    "keys" {
        if ([string]::IsNullOrWhiteSpace($Keys)) { throw "Missing -Keys parameter." }
        if (-not $AllowForeground.IsPresent) {
            Exit-ForegroundRequired ("Sending keyboard shortcut '{0}' requires foreground window focus." -f $Keys)
        }
        if ($Hwnd -ne 0 -or -not [string]::IsNullOrWhiteSpace($Title)) {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            Assert-WindowFocused -targetHwnd ([long]$win.Current.NativeWindowHandle) -label $win.Current.Name
        }
        $mapped = Convert-FriendlyKeys $Keys
        [System.Windows.Forms.SendKeys]::SendWait($mapped)
        Write-Output ("Sent keys: {0} (mapped: {1}) [foreground]" -f $Keys, $mapped)
    }

    "wait" {
        Start-Sleep -Milliseconds $Ms
        Write-Output "Waited ${Ms}ms"
    }
}
