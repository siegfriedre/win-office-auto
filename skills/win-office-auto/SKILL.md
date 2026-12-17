---
name: win-office-auto
description: >-
  Use this skill on Windows when the user asks to control native Windows system
  or desktop applications (such as Calculator, Notepad, File Explorer, System
  Settings, or desktop office clients), handle OS-level dialogs (Save As / File
  Upload dialogs), or read, edit, and export Microsoft Word, Excel, or
  PowerPoint files locally. Token-efficient and zero-dependency: uses Windows UI
  Automation (UIA) semantic element refs instead of screenshots, and native
  Office COM APIs instead of clicking menus.
---

# Windows Office & Desktop Automation (`win-office-auto`)

This skill gives you fast, accurate, token-efficient control over Windows desktop apps and Microsoft Office using two zero-dependency Windows PowerShell 5.1 scripts located in `./scripts/`.

> **Important:** Always run these scripts with **`powershell.exe`** (Windows PowerShell 5.1, built into every Windows 10/11 PC), NOT `pwsh`, because `.NET Framework` UI Automation assemblies (`UIAutomationClient`, `UIAutomationTypes`) are natively bundled with `powershell.exe`.

## 1. Choose the Right Path First (Zero-Waste Routing)

1. **Web pages / web apps** → Use Antigravity's built-in `browser` subagent. Only use `win_uia.ps1` if you need to interact with a native Windows OS dialog (e.g., File Open / Save As) or an already-open local desktop browser window outside the built-in browser.
2. **Word / Excel / PowerPoint files** → Use [win_office.ps1](./scripts/win_office.ps1) via COM APIs directly. Do NOT click Office UI buttons when COM can read/edit/export cleanly in one command.
3. **Windows system & desktop apps** (Calculator, Notepad, Explorer, Settings, native clients) → Use [win_uia.ps1](./scripts/win_uia.ps1) via UI Automation semantic refs (`@e1`, `@e2`, ...).

## 2. Desktop UI Automation (`win_uia.ps1`)

Let `$UIA` be the absolute path to `./scripts/win_uia.ps1` (resolve from this `SKILL.md` directory).

### Standard Loop (Ultra Token-Efficient)

1. **Discover or launch the target window:**
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows
   # Optional filter:
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" windows -Filter "计算器"
   # Or launch an app (calc, notepad, explorer, msedge, etc.):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" launch -App "calc"
   ```
2. **Take a compact semantic snapshot** (caches `@e1`, `@e2`... to `%TEMP%\win_uia_state.json`):
   ```powershell
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "计算器"
   # Tip: keep output tiny on complex windows using -InteractiveOnly, -Filter, or -MaxNodes:
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" snapshot -Title "记事本" -InteractiveOnly -MaxNodes 60
   ```
3. **Act using short refs (`@eN`):**
   ```powershell
   # Click / Invoke element (uses native UIA InvokePattern first, falls back to DPI-aware click):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5"
   # Double-click or right-click:
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5" -Double
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" click -Ref "@e5" -Right

   # Type text (uses Clipboard + Ctrl+V internally so Chinese & special chars work 100%):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" type -Ref "@e2" -Text "会议纪要内容" -Clear -Enter

   # Send keyboard shortcuts (supports ctrl+s, ctrl+c, alt+f4, enter, esc, tab, or raw SendKeys):
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$UIA" keys -Title "记事本" -Keys "ctrl+s"
   ```
4. **Verify result:** Run `snapshot` again (with `-Filter` if checking one result label) to confirm state changed as expected.

### UIA Tips
* If a window's UIA tree is large (e.g., Edge/Chrome/Electron), always narrow with `-InteractiveOnly` and `-Filter "<keyword>"` to save tokens.
* `click` uses `InvokePattern` / `TogglePattern` / `SelectionItemPattern` first (no cursor hijack), falling back to DPI-aware mouse clicks.

## 3. Microsoft Office Automation (`win_office.ps1`)

Let `$OFF` be the absolute path to `./scripts/win_office.ps1`. All commands run invisibly and cleanly release COM objects.

* **Word:**
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-read -Path "C:\path\doc.docx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-create -Path "C:\path\out.docx" -Title "周报" -Content "第一段`n第二段"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-replace -Path "C:\path\doc.docx" -Find "旧词" -Replace "新词" -OutPath "C:\path\doc_new.docx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" word-to-pdf -Path "C:\path\doc.docx"
  ```
* **Excel:**
  ```powershell
  # Inspect sheet names, row/col counts, and headers first (very low token):
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-info -Path "C:\path\data.xlsx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-read -Path "C:\path\data.xlsx" -Sheet "Sheet1" -Range "A1:F20"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-write -Path "C:\path\data.xlsx" -Sheet "Sheet1" -Cell "B2" -Value "已完成"
  # Batch write cells:
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-write -Path "C:\path\data.xlsx" -JsonCells '[{"cell":"A2","value":"张三"},{"cell":"B2","value":100}]'
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" excel-to-pdf -Path "C:\path\data.xlsx"
  ```
* **PowerPoint:**
  ```powershell
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-read -Path "C:\path\deck.pptx"
  powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$OFF" ppt-to-pdf -Path "C:\path\deck.pptx"
  ```

## 4. Safety Guardrails

* Always ask the user for confirmation before irreversible or external actions (deleting files, overwriting important originals without backup, clicking "Send"/"Submit"/"Pay" in email/chat/payment apps).
* When editing Office documents, prefer writing to `-OutPath` (a new copy) unless the user explicitly asks to overwrite in place.
