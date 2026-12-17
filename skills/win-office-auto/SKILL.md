---
name: win-office-auto
description: >-
  Use this skill on Windows when the user asks to control native Windows system
  or desktop applications (such as Calculator, Notepad, File Explorer, System
  Settings, or desktop office clients), handle OS-level dialogs (Save As / File
  Upload dialogs), or read, edit, and export Microsoft Word, Excel, or
  PowerPoint files locally. Token-efficient, zero-dependency, and background-first:
  uses Windows UI Automation (UIA) semantic element refs without stealing user
  focus/mouse/keyboard by default, and native hidden Office COM APIs.
---

# Windows Office & Desktop Automation (`win-office-auto`)

This skill gives you fast, accurate, token-efficient, **background-first** control over Windows desktop apps and Microsoft Office using two zero-dependency Windows PowerShell 5.1 scripts located in `./scripts/`.

> **Important:** Always run these scripts with **`powershell.exe`** (Windows PowerShell 5.1, built into every Windows 10/11 PC), NOT `pwsh`, because `.NET Framework` UI Automation assemblies (`UIAutomationClient`, `UIAutomationTypes`) are natively bundled with `powershell.exe`.

## 1. Choose the Right Path First (Background-First & Zero-Waste Routing)

1. **Web pages / web apps** → Use Antigravity's built-in `browser` subagent (runs isolated without stealing the user's desktop mouse/keyboard). Only use `win_uia.ps1` if you must interact with a native Windows OS dialog (File Open / Save As) or an already-open local desktop browser window.
2. **Word / Excel / PowerPoint files** → Use [win_office.ps1](./scripts/win_office.ps1) via hidden COM APIs (`Visible = $false`). Completely invisible and never interrupts the user.
3. **Windows system & desktop apps** (Calculator, Notepad, Explorer, Settings, native clients) → Use [win_uia.ps1](./scripts/win_uia.ps1) via UI Automation semantic refs (`@e1`, `@e2`, ...).

## 2. Non-Intrusive Background-First Policy (CRITICAL)

Users often continue working on their PC while the agent runs. **Never steal window focus, move the mouse cursor, or touch the clipboard without explicit user permission.**

* `windows` and `snapshot` run **purely in the background** (they read covered windows without bringing them to front).
* By default, `click` and `type` run in **strict background-only mode**:
  * `click` uses native UIA `InvokePattern` / `TogglePattern` / `SelectionItemPattern` / `ExpandCollapsePattern` (zero focus/mouse hijack).
  * `type` uses native UIA `ValuePattern.SetValue` / `WM_SETTEXT` (zero focus/clipboard hijack).
* If an action **cannot** be completed in the background (unsupported control, `-Double`, `-Right`, `-Enter`, `keys`, `focus`, or raw `-X -Y` coordinates), `win_uia.ps1` **aborts safely (exit code 2)** and prints:
  ```text
  [FOREGROUND_REQUIRED] ...
  ```
* **Whenever you see `[FOREGROUND_REQUIRED]`:**
  1. **STOP immediately** — do NOT silently retry with `-AllowForeground`.
  2. **Notify the user clearly** what control/app needs temporary foreground mouse/keyboard simulation and ask if it is okay to take over for a few seconds.
  3. **Only after the user confirms**, re-run the command with `-AllowForeground`.

## 3. Desktop UI Automation (`win_uia.ps1`)

Let `$UIA` be the absolute path to `./scripts/win_uia.ps1` (resolve from this `SKILL.md` directory).

### Standard Loop (Ultra Token-Efficient & Background-Safe)

1. **Discover open windows (background, zero focus change):**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows -Filter "计算器"
   ```
   *(Note: launching a new GUI app via `launch -App "calc"` may open a new window on screen.)*
2. **Take a compact semantic snapshot (background, zero focus change):**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "计算器"
   # Narrow complex windows (Edge/Electron) with -InteractiveOnly, -Filter, -MaxNodes, -MaxDepth:
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "Edge" -InteractiveOnly -Filter "repo" -MaxDepth 40 -MaxNodes 60
   ```
3. **Act silently in the background using short refs (`@eN`):**
   ```powershell
   # Background click (uses native UIA Invoke/Toggle/Select/Expand patterns; aborts with [FOREGROUND_REQUIRED] if unsupported):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5"

   # Background text entry (uses ValuePattern / WM_SETTEXT; aborts with [FOREGROUND_REQUIRED] if unsupported):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" type -Ref "@e2" -Text "会议纪要内容" -Clear
   ```
4. **Foreground fallback (ONLY after user approves `[FOREGROUND_REQUIRED]`):**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5" -AllowForeground
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5" -Double -AllowForeground
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" type -Ref "@e2" -Text "会议纪要内容" -Clear -Enter -AllowForeground
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" keys -Title "记事本" -Keys "ctrl+s" -AllowForeground
   ```
5. **Verify result:** Run `snapshot` again (with `-Filter`) in the background to confirm state changed.

## 4. Microsoft Office Automation (`win_office.ps1`)

Let `$OFF` be the absolute path to `./scripts/win_office.ps1`. All commands run invisibly in the background (`Visible = $false`) and cleanly release COM objects.

* **Word:**
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-read -Path "C:\path\doc.docx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-create -Path "C:\path\out.docx" -Title "周报" -Content "第一段`n第二段"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-replace -Path "C:\path\doc.docx" -Find "旧词" -Replace "新词" -OutPath "C:\path\doc_new.docx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-to-pdf -Path "C:\path\doc.docx"
  ```
* **Excel:**
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-info -Path "C:\path\data.xlsx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-read -Path "C:\path\data.xlsx" -Sheet "Sheet1" -Range "A1:F20"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-write -Path "C:\path\data.xlsx" -Sheet "Sheet1" -Cell "B2" -Value "已完成"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-write -Path "C:\path\data.xlsx" -JsonCells '[{"cell":"A2","value":"张三"},{"cell":"B2","value":100}]'
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-to-pdf -Path "C:\path\data.xlsx"
  ```
* **PowerPoint:**
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-read -Path "C:\path\deck.pptx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-to-pdf -Path "C:\path\deck.pptx"
  ```

## 5. Safety Guardrails

* Always ask the user for confirmation before irreversible or external actions (deleting files, overwriting important originals without backup, clicking "Send"/"Submit"/"Pay" in email/chat/payment apps).
* When editing Office documents, prefer writing to `-OutPath` (a new copy) unless the user explicitly asks to overwrite in place.
