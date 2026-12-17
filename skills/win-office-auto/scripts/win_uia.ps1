<#
.SYNOPSIS
  win_uia.ps1 - Zero-dependency, token-efficient Windows UI Automation CLI.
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
    [switch]$Enter
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# Native Win32 helpers: DPI awareness, window focus, mouse click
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

    public const uint MOUSEEVENTF_LEFTDOWN  = 0x0002;
    public const uint MOUSEEVENTF_LEFTUP    = 0x0004;
    public const uint MOUSEEVENTF_RIGHTDOWN = 0x0008;
    public const uint MOUSEEVENTF_RIGHTUP   = 0x0010;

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
    # If already using SendKeys syntax with braces or ^/%/+, pass through if no '+' combo word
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

function Try-NativeInvoke([long]$targetHwnd, [string]$autoId, [string]$elName, [string]$ctrlType) {
    if ($targetHwnd -le 0 -or ([string]::IsNullOrWhiteSpace($autoId) -and [string]::IsNullOrWhiteSpace($elName))) {
        return $false
    }
    try {
        $win = [System.Windows.Automation.AutomationElement]::FromHandle([IntPtr]$targetHwnd)
        if ($null -eq $win) { return $false }
        $conds = New-Object System.Collections.Generic.List[System.Windows.Automation.Condition]
        if (-not [string]::IsNullOrWhiteSpace($autoId)) {
            $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::AutomationIdProperty, $autoId)))
        }
        if (-not [string]::IsNullOrWhiteSpace($elName)) {
            $conds.Add((New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $elName)))
        }
        $cond = if ($conds.Count -eq 1) { $conds[0] } else { New-Object System.Windows.Automation.AndCondition($conds.ToArray()) }
        $found = $win.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $cond)
        if ($null -eq $found) { return $false }

        $pat = $null
        if ($found.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.InvokePattern]$pat).Invoke()
            return $true
        }
        if ($found.TryGetCurrentPattern([System.Windows.Automation.TogglePattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.TogglePattern]$pat).Toggle()
            return $true
        }
        if ($found.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$pat)) {
            ([System.Windows.Automation.SelectionItemPattern]$pat).Select()
            return $true
        }
    } catch { }
    return $false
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

        # Iterative DFS stack to stay fast and safe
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
                    # Push in reverse so DFS visits in natural visual/DOM order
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
            if ($Hwnd -gt 0) { [WinUiaNative]::FocusHwnd($Hwnd); Start-Sleep -Milliseconds 100 }
            [WinUiaNative]::ClickAt($X, $Y, $Right.IsPresent, $Double.IsPresent)
            Write-Output ("Clicked coordinates ({0},{1})" -f $X, $Y)
            exit 0
        }
        if ([string]::IsNullOrWhiteSpace($Ref)) { throw "Pass -Ref @eN or -X/-Y." }
        if (-not (Test-Path $CachePath)) { throw "No snapshot cache found. Run 'snapshot' first." }
        $state = Get-Content -Path $CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
        $target = $state.elements | Where-Object { $_.ref -eq $Ref } | Select-Object -First 1
        if ($null -eq $target) { throw "Ref '$Ref' not found in last snapshot." }

        if ($state.hwnd -gt 0) {
            [WinUiaNative]::FocusHwnd([long]$state.hwnd)
            Start-Sleep -Milliseconds 100
        }

        $invoked = $false
        if (-not $Double.IsPresent -and -not $Right.IsPresent) {
            $invoked = Try-NativeInvoke -targetHwnd ([long]$state.hwnd) -autoId $target.autoId -elName $target.name -ctrlType $target.type
        }
        if ($invoked) {
            Write-Output ("Invoked {0} [{1}] ""{2}"" via UIA pattern" -f $target.ref, $target.type, $target.name)
        } else {
            [WinUiaNative]::ClickAt([int]$target.cx, [int]$target.cy, $Right.IsPresent, $Double.IsPresent)
            Write-Output ("Clicked {0} [{1}] ""{2}"" at ({3},{4})" -f $target.ref, $target.type, $target.name, $target.cx, $target.cy)
        }
    }

    "type" {
        if (-not [string]::IsNullOrWhiteSpace($Ref)) {
            if (-not (Test-Path $CachePath)) { throw "No snapshot cache found. Run 'snapshot' first." }
            $state = Get-Content -Path $CachePath -Raw -Encoding UTF8 | ConvertFrom-Json
            $target = $state.elements | Where-Object { $_.ref -eq $Ref } | Select-Object -First 1
            if ($null -eq $target) { throw "Ref '$Ref' not found in last snapshot." }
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
        Write-Output ("Typed {0} chars{1}" -f $Text.Length, $(if ($Ref) { " into $Ref" } else { "" }))
    }

    "keys" {
        if ([string]::IsNullOrWhiteSpace($Keys)) { throw "Missing -Keys parameter." }
        if ($Hwnd -gt 0 -or -not [string]::IsNullOrWhiteSpace($Title)) {
            $win = Resolve-TargetWindow -targetHwnd $Hwnd -targetTitle $Title
            [WinUiaNative]::FocusHwnd([long]$win.Current.NativeWindowHandle)
            Start-Sleep -Milliseconds 100
        }
        $mapped = Convert-FriendlyKeys $Keys
        [System.Windows.Forms.SendKeys]::SendWait($mapped)
        Write-Output ("Sent keys: {0} (mapped: {1})" -f $Keys, $mapped)
    }

    "wait" {
        Start-Sleep -Milliseconds $Ms
        Write-Output "Waited ${Ms}ms"
    }
}
