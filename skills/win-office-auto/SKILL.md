---
name: win-office-auto
description: >-
  Use this skill on Windows when the user asks to control native Windows system
  or desktop applications (Calculator, Notepad, Explorer, Settings, WeCom/WXWork,
  WeChat, desktop OA/Qt/CEF/Electron clients), handle OS-level dialogs (Save As /
  File Upload), or read, edit, and export Microsoft Office / WPS Office files
  locally. Zero-dependency, token-efficient, and background-first: uses Win32
  EnumWindows, UIA BFS/RawView semantic refs, native WinRT OCR fallback, and
  hidden Office COM APIs without stealing user focus/mouse/keyboard by default.
---

# Windows Office & Desktop Automation (`win-office-auto` v2.0)

Zero-dependency, background-first Windows automation via two native PowerShell scripts in `./scripts/`.

> Always invoke with `powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<script>" ...`.

## 1. Zero-Waste Routing & Tiered Degradation Tree

1. **Web pages / web apps** → Use Antigravity's built-in `browser` subagent. Use `win_uia.ps1` only for OS dialogs (File Open / Save As) or local desktop clients.
2. **Word / Excel / PowerPoint files** → Use [win_office.ps1](./scripts/win_office.ps1) (hidden COM `Visible = $false`, auto-falls back to WPS `KWPS`/`KET`/`KWPP`).
3. **Windows desktop apps** → Use [win_uia.ps1](./scripts/win_uia.ps1) following this exact escalation tree (never give up early, and never take full screenshots unless needed):
   1. **Window missing** → Run `doctor` and `windows -Filter "<name>" -IncludeHidden` to distinguish `[SESSION_ISOLATED]` (Session 0), `[ELEVATION_MISMATCH]` (UIPI), `state=minimized`, or `[hidden/tray]` (running in system tray).
   2. **Standard native apps** → `snapshot` (ControlView BFS) → background `click` / `type`.
   3. **Complex / custom-drawn apps (WeCom/WXWork, WeChat, desktop OA, Qt, CEF, Electron)** → If `snapshot` returns few nodes or `Truncated: true`, escalate in order:
      - `find -Query "<text>"` (deep BFS up to 5000 nodes)
      - `snapshot -View raw` (RawViewWalker penetrates hidden Qt/CEF layers)
      - `ocr` (zero-dep Windows native OCR → outputs `@o1..@oN` refs; zero visual tokens!)
      - `screenshot -Annotate` (Set-of-Mark red/blue boxes; last-resort visual check only)

## 2. Background-First Safety Policy (CRITICAL)

* `doctor`, `windows`, `snapshot`, `find`, `ocr` (via `PrintWindow`), and `wait-for` run **in the background** without stealing focus or mouse.
* By default, `click`, `type`, and `scroll` attempt **background-only UIA patterns** (`Invoke/Toggle/Select/Expand/ValuePattern/WM_SETTEXT/ScrollPattern`).
* Whenever foreground focus, mouse, or clipboard is required (unsupported controls, `@oN` OCR targets, minimized windows needing restore, `-Double`/`-Right`/`-Enter`, `keys`, `focus`, or mouse-wheel `scroll`), the script **aborts safely (exit code 2)** and prints `[FOREGROUND_REQUIRED]`.
* **When you see `[FOREGROUND_REQUIRED]`:** STOP, ask the user before retrying with `-AllowForeground`. Never silently bypass.

## 3. Desktop UI Automation (`win_uia.ps1`)

Let `$UIA` be the resolved path to `./scripts/win_uia.ps1`.

```powershell
# 1. Environment self-check & window discovery (includes minimized; auto-checks tray on -Filter)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" doctor
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows -Filter "WXWork" -IncludeHidden

# 2. Balanced BFS snapshot & deep find (multi-hwnd cache + RuntimeId relocation)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "计算器"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "企业微信" -View raw -MaxNodes 100
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" find -Title "企业微信" -Query "搜索" -View raw
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" find -Title "Clash Verge" -Query "toggle"  # finds nameless TogglePattern switches (e.g. Tauri/Electron)

# 3. Zero-dependency Windows native OCR fallback & annotated screenshot (Set-of-Mark)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" ocr -Title "企业微信"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" ocr -Title "企业微信" -Filter "通讯录"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" screenshot -Title "企业微信" -Annotate

# 4. Background-first actions (@eN UIA refs; @oN OCR refs require -AllowForeground)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" type -Ref "@e2" -Text "会议纪要" -Clear
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" scroll -Title "企业微信" -Ref "@e8" -Direction down -Amount 5

# 5. Wait for UIA element or OCR text (exit 0 on match, exit 1 on timeout)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" wait-for -Title "企业微信" -Query "发送" -Mode ocr -TimeoutMs 5000

# 6. Foreground fallback (ONLY after user confirms [FOREGROUND_REQUIRED])
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@o3" -AllowForeground
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" type -Ref "@o3" -Text "你好" -Clear -Enter -AllowForeground
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" scroll -Title "企业微信" -Direction down -Amount 5 -AllowForeground
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" keys -Title "记事本" -Keys "ctrl+s" -AllowForeground
```

## 4. Office Automation (`win_office.ps1`)

Let `$OFF` be the resolved path to `./scripts/win_office.ps1` (runs hidden via COM; supports MS Office & WPS Office).

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-read -Path "C:\path\doc.docx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-create -Path "C:\path\out.docx" -Title "周报" -Content "正文"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-replace -Path "C:\path\doc.docx" -Find "旧" -Replace "新" -OutPath "C:\path\new.docx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-to-pdf -Path "C:\path\doc.docx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-info -Path "C:\path\data.xlsx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-read -Path "C:\path\data.xlsx" -Sheet "Sheet1" -Range "A1:F20"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-write -Path "C:\path\data.xlsx" -JsonCells '[{"cell":"A2","value":"张三"}]'
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-to-pdf -Path "C:\path\data.xlsx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-read -Path "C:\path\deck.pptx"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-to-pdf -Path "C:\path\deck.pptx"
```

## 5. Safety Guardrails

* Always confirm with the user before irreversible or external actions (deleting files, overwriting originals without `-OutPath`, sending chat/email messages, submitting forms/payments).
