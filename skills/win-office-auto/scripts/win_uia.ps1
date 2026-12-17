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
    [ValidateSet("windows", "launch", "focus", "snapshot", "click", "type", "keys", "wait")]
    [string]$Action = "windows",

    [string]$Title = "",
    [long]$Hwnd = 0,
    [string]$Filter = "",
    [string]$App = "",
    [string]$Args = "",
    [string]$Ref = "",
    [string]$Text = "",
    [string]$Keys = "",
    [int]$X = -1,
    [int]$Y = -1,
    [int]$MaxNodes = 120,
    [int]$MaxDepth = 25,
    [int]$Ms = 500,
    [switch]$InteractiveOnly,
    [switch]$Double,
    [switch]$Right,
    [switch]$Clear,
    [switch]$Enter,
    [switch]$AllowForeground
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Native Win32 helpers: DPI awareness, window focus, mouse click, background text message
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;

public static class WinUiaNative {
    [DllImport("user32.dll")]
    public static extern bool SetProcessDPIAware();

    [DllImport("user32.dll")]
    public static extern IntPtr SetProcessDpiAwarenessContext(IntPtr dpiContext);

    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    [DllImport("user32.dll")]
    public static extern bool IsIconic(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();

    [DllImport("user32.dll")]
    public static extern bool SetCursorPos(int X, int Y);

    [DllImport("user32.dll")]
    public static extern void mouse_event(uint dwFlags, uint dx, uint dy, uint dwData, UIntPtr dwExtraInfo);

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, string lParam);

    public const uint MOUSEEVENTF_LEFTDOWN  = 0x0002;
    public const uint MOUSEEVENTF_LEFTUP    = 0x0004;
    public const uint MOUSEEVENTF_RIGHTDOWN = 0x0008;
    public const uint MOUSEEVENTF_RIGHTUP   = 0x0010;
    public const uint WM_SETTEXT            = 0x000C;

    public static void EnableDpiAwareness() {
        try {
            // DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2 = -4
            SetProcessDpiAwarenessContext(new IntPtr(-4));
        } catch {
            try { SetProcessDPIAware(); } catch { }
        }
    }

    public static void FocusHwnd(long hwndVal) {
        IntPtr h = new IntPtr(hwndVal);
        if (IsIconic(h)) {
            ShowWindow(h, 9); // SW_RESTORE
        }
        SetForegroundWindow(h);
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
}
"@

[WinUiaNative]::EnableDpiAwareness()

$CachePath = Join-Path $env:TEMP "win_uia_state.json"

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

function Get-TopWindows([string]$filterText) {
    $root = [System.Windows.Automation.AutomationElement]::RootElement
    $children = $root.FindAll([System.Windows.Automation.TreeScope]::Children, [System.Windows.Automation.Condition]::TrueCondition)
    $list = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $children.Count; $i++) {
        $w = $children.Item($i)
        try {
            $name = $w.Current.Name
            $hwndVal = [long]$w.Current.NativeWindowHandle
            if ([string]::IsNullOrWhiteSpace($name) -or $hwndVal -eq 0) { continue }
            if ($w.Current.IsOffscreen) { continue }
            $rect = $w.Current.BoundingRectangle
            if ([double]::IsInfinity($rect.Width) -or $rect.Width -lt 40 -or $rect.Height -lt 30) { continue }
            $procId = $w.Current.ProcessId
            $procName = ""
            try { $procName = (Get-Process -Id $procId -ErrorAction SilentlyContinue).ProcessName } catch { }
            if ($filterText -and ($name -notlike "*$filterText*") -and ($procName -notlike "*$filterText*")) {
                continue
            }
            $list.Add([pscustomobject]@{
                Element  = $w
                Hwnd     = $hwndVal
                Pid      = $procId
                Process  = $procName
                Title    = $name
                Bounds   = ("{0},{1},{2}x{3}" -f [int]$rect.Left, [int]$rect.Top, [int]$rect.Width, [int]$rect.Height)
            })
        } catch { }
    }
    return $list
}

function Resolve-TargetWindow([long]$targetHwnd, [string]$targetTitle) {
    if ($targetHwnd -gt 0) {
        return [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$targetHwnd)
    }
    if (-not [string]::IsNullOrWhiteSpace($targetTitle)) {
        $matches = Get-TopWindows -filterText $targetTitle
        if ($matches.Count -gt 0) {
            return $matches[0].Element
        }
        throw "No visible window matched title/process '$targetTitle'."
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

function Find-CachedElement([long]$targetHwnd, $target) {
    if ($targetHwnd -le 0) { return $null }
    try {
        $win = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$targetHwnd)
        if ($null -eq $win) { return $null }

        $conds = New-Object System.Collections.Generic.List[System.Windows.Automation.Condition]
        if (-not [string]::IsNullOrWhiteSpace($target.autoId)) {
            $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, [string]$target.autoId)))
        }
        if (-not [string]::IsNullOrWhiteSpace($target.name)) {
            $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, [string]$target.name)))
        }
        if ($conds.Count -eq 0) { return $null }
        $cond = if ($conds.Count -eq 1) { $conds[0] } else { New-Object System.Windows.Automation.AndCondition($conds.ToArray()) }

        $all = $win.FindAll([System.Windows.Automation.TreeScope]::Descendants, $cond)
        if ($null -eq $all -or $all.Count -eq 0) { return $null }
        if ($all.Count -eq 1) { return $all.Item(0) }

        # Pick the match closest to cached center point (cx, cy) and matching control type
        $best = $null
        $bestScore = [double]::MaxValue
        for ($i = 0; $i -lt $all.Count; $i++) {
            $cand = $all.Item($i)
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
    } catch { }
    return $null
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

switch ($Action) {
    "windows" {
        $wins = Get-TopWindows -filterText $Filter
        if ($wins.Count -eq 0) {
            Write-Output "No matching visible windows."
            exit 0
        }
        $idx = 1
        foreach ($w in $wins) {
            Write-Output ("[{0}] hwnd={1} proc={2} title=""{3}"" bounds={4}" -f $idx, $w.Hwnd, $w.Process, $w.Title, $w.Bounds)
            $idx++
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
        [WinUiaNative]::FocusHwnd($h)
        Start-Sleep -Milliseconds 150
        Write-Output ("Focused: hwnd={0} title=""{1}""" -f $h, $win.Current.Name)
    }

    "snapshot" {
        $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
        $winHwnd = [long]$win.Current.NativeWindowHandle
        $winTitle = $win.Current.Name
        $winPid = $win.Current.ProcessId
        $winProc = ""
        try { $winProc = (Get-Process -Id $winPid -ErrorAction SilentlyContinue).ProcessName } catch { }

        $interactiveTypes = @(
            "Button", "Edit", "Document", "ComboBox", "CheckBox", "RadioButton",
            "MenuItem", "TabItem", "ListItem", "TreeItem", "Hyperlink", "SplitButton", "Slider"
        )
        $readableTypes = @("Text", "StatusBar")

        $walker = [System.Windows.Automation.TreeWalker]::ControlViewWalker
        $elements = New-Object System.Collections.Generic.List[object]
        $visited = 0
        $maxVisit = [Math]::Max($MaxNodes * 10, 1200)

        $stack = New-Object System.Collections.Generic.Stack[object]
        $stack.Push([pscustomobject]@{ El = $win; Depth = 0 })

        while ($stack.Count -gt 0 -and $elements.Count -lt $MaxNodes -and $visited -lt $maxVisit) {
            $item = $stack.Pop()
            $el = $item.El
            $depth = $item.Depth
            $visited++

            try {
                if ($depth -gt 0) {
                    $ct = Get-ShortControlType $el
                    $isInteractive = $interactiveTypes -contains $ct
                    $isReadable = (-not $InteractiveOnly) -and ($readableTypes -contains $ct)

                    if ($isInteractive -or $isReadable) {
                        $offscreen = $el.Current.IsOffscreen
                        $enabled = $el.Current.IsEnabled
                        $rect = $el.Current.BoundingRectangle
                        $validRect = (-not [double]::IsInfinity($rect.Width)) -and ($rect.Width -ge 2) -and ($rect.Height -ge 2)

                        if (-not $offscreen -and $validRect) {
                            $name = ($el.Current.Name -replace "[\r\n]+", " ").Trim()
                            $autoId = $el.Current.AutomationId
                            $val = Get-ElementValue $el
                            if ($val) { $val = ($val -replace "[\r\n]+", " ").Trim() }

                            $hasInfo = (-not [string]::IsNullOrWhiteSpace($name)) -or (-not [string]::IsNullOrWhiteSpace($val)) -or ($isInteractive -and -not [string]::IsNullOrWhiteSpace($autoId))
                            if ($hasInfo) {
                                $passFilter = $true
                                if (-not [string]::IsNullOrWhiteSpace($Filter)) {
                                    $passFilter = ($name -like "*$Filter*") -or ($autoId -like "*$Filter*") -or ($val -like "*$Filter*") -or ($ct -like "*$Filter*")
                                }
                                if ($passFilter) {
                                    $refId = "@e" + ($elements.Count + 1)
                                    $cx = [int]($rect.Left + ($rect.Width / 2.0))
                                    $cy = [int]($rect.Top + ($rect.Height / 2.0))
                                    $elements.Add([pscustomobject]@{
                                        ref     = $refId
                                        type    = $ct
                                        name    = $name
                                        value   = $val
                                        autoId  = $autoId
                                        enabled = $enabled
                                        cx      = $cx
                                        cy      = $cy
                                        bounds  = ("{0},{1},{2}x{3}" -f [int]$rect.Left, [int]$rect.Top, [int]$rect.Width, [int]$rect.Height)
                                    })
                                }
                            }
                        }
                    }
                }

                if ($depth -lt $MaxDepth) {
                    $childList = New-Object System.Collections.Generic.List[System.Windows.Automation.AutomationElement]
                    $child = $walker.GetFirstChild($el)
                    $cCount = 0
                    while ($null -ne $child -and $cCount -lt 200) {
                        $childList.Add($child)
                        $child = $walker.GetNextSibling($child)
                        $cCount++
                    }
                    for ($i = $childList.Count - 1; $i -ge 0; $i--) {
                        $stack.Push([pscustomobject]@{ El = $childList[$i]; Depth = ($depth + 1) })
                    }
                }
            } catch { }
        }

        $stateObj = [pscustomobject]@{
            hwnd      = $winHwnd
            title     = $winTitle
            process   = $winProc
            timestamp = (Get-Date).ToString("o")
            elements  = $elements
        }
        $stateObj | ConvertTo-Json -Depth 5 | Set-Content -Path $CachePath -Encoding UTF8

        Write-Output ("Window: ""{0}"" (hwnd={1}, proc={2}, items={3})" -f $winTitle, $winHwnd, $winProc, $elements.Count)
        foreach ($e in $elements) {
            $line = "{0} [{1}]" -f $e.ref, $e.type
            if ($e.name) { $line += (' "' + $e.name + '"') }
            if ($e.value -and $e.value -ne $e.name) { $line += (' val="' + $e.value + '"') }
            if ($e.autoId) { $line += (" id=" + $e.autoId) }
            if (-not $e.enabled) { $line += " (disabled)" }
            Write-Output $line
        }
    }

    "click" {
        if ($X -ge 0 -and $Y -ge 0) {
            if (-not $AllowForeground.IsPresent) {
                Exit-ForegroundRequired ("Raw coordinate click ({0},{1}) moves your mouse cursor and requires foreground." -f $X, $Y)
            }
            if ($Hwnd -gt 0) { [WinUiaNative]::FocusHwnd($Hwnd); Start-Sleep -Milliseconds 100 }
            [WinUiaNative]::ClickAt($X, $Y, $Right.IsPresent, $Double.IsPresent)
            Write-Output ("Clicked coordinates ({0},{1}) [foreground]" -f $X, $Y)
            exit 0
        }
        if ([string]::IsNullOrWhiteSpace($Ref)) { throw "Pass -Ref @eN or -X/-Y." }
        if (-not (Test-Path $CachePath)) { throw "No snapshot cache found. Run 'snapshot' first." }
        $state = Get-Content -Path $CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $target = $state.elements | Where-Object { $_.ref -eq $Ref } | Select-Object -First 1
        if ($null -eq $target) { throw "Ref '$Ref' not found in last snapshot." }

        # Step 1: Always attempt silent background UIA pattern first (ZERO focus/mouse impact)
        if (-not $Double.IsPresent -and -not $Right.IsPresent) {
            $method = Try-BackgroundInvoke -targetHwnd ([long]$state.hwnd) -target $target
            if ($method) {
                Write-Output ("Invoked {0} [{1}] ""{2}"" in background via {3} (no focus/mouse stolen)" -f $target.ref, $target.type, $target.name, $method)
                exit 0
            }
        }

        # Step 2: Foreground physical mouse click needed -> gate on -AllowForeground
        if (-not $AllowForeground.IsPresent) {
            $kind = if ($Double.IsPresent) { "Double-click" } elseif ($Right.IsPresent) { "Right-click" } else { "Click" }
            Exit-ForegroundRequired ("{0} on {1} [{2}] ""{3}"" in ""{4}"" is not supported via background UIA patterns and requires foreground mouse simulation." -f $kind, $target.ref, $target.type, $target.name, $state.title)
        }

        if ($state.hwnd -gt 0) {
            [WinUiaNative]::FocusHwnd([long]$state.hwnd)
            Start-Sleep -Milliseconds 100
        }
        [WinUiaNative]::ClickAt([int]$target.cx, [int]$target.cy, $Right.IsPresent, $Double.IsPresent)
        Write-Output ("Clicked {0} [{1}] ""{2}"" at ({3},{4}) [foreground]" -f $target.ref, $target.type, $target.name, $target.cx, $target.cy)
    }

    "type" {
        $state = $null
        $target = $null
        if (-not [string]::IsNullOrWhiteSpace($Ref)) {
            if (-not (Test-Path $CachePath)) { throw "No snapshot cache found. Run 'snapshot' first." }
            $state = Get-Content -Path $CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            $target = $state.elements | Where-Object { $_.ref -eq $Ref } | Select-Object -First 1
            if ($null -eq $target) { throw "Ref '$Ref' not found in last snapshot." }

            # Step 1: Always attempt silent background ValuePattern / WM_SETTEXT first
            if (-not $Enter.IsPresent) {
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

        if ($target) {
            if ($state.hwnd -gt 0) {
                [WinUiaNative]::FocusHwnd([long]$state.hwnd)
                Start-Sleep -Milliseconds 100
            }
            [WinUiaNative]::ClickAt([int]$target.cx, [int]$target.cy, $false, $false)
            Start-Sleep -Milliseconds 80
        } elseif ($Hwnd -gt 0 -or -not [string]::IsNullOrWhiteSpace($Title)) {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            [WinUiaNative]::FocusHwnd([long]$win.Current.NativeWindowHandle)
            Start-Sleep -Milliseconds 100
        }

        if ($Clear.IsPresent) {
            [System.Windows.Forms.SendKeys]::SendWait("^a")
            Start-Sleep -Milliseconds 40
            [System.Windows.Forms.SendKeys]::SendWait("{BACKSPACE}")
            Start-Sleep -Milliseconds 40
        }

        if ($Text.Length -gt 0) {
            $prevClip = $null
            $hadText = $false
            try {
                if ([System.Windows.Forms.Clipboard]::ContainsText()) {
                    $prevClip = [System.Windows.Forms.Clipboard]::GetText()
                    $hadText = $true
                }
            } catch { }

            [System.Windows.Forms.Clipboard]::SetText($Text)
            Start-Sleep -Milliseconds 40
            [System.Windows.Forms.SendKeys]::SendWait("^v")
            Start-Sleep -Milliseconds 80

            if ($hadText -and $null -ne $prevClip) {
                try { [System.Windows.Forms.Clipboard]::SetText($prevClip) } catch { }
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
        if ($Hwnd -gt 0 -or -not [string]::IsNullOrWhiteSpace($Title)) {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            [WinUiaNative]::FocusHwnd([long]$win.Current.NativeWindowHandle)
            Start-Sleep -Milliseconds 100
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
