# Windows Office & Desktop Automation (`win-office-auto` v2.0)

一个**零外部依赖、极省 Token、后台静默优先**的 Windows 桌面与办公自动化插件（Antigravity Plugin / 通用 Skill）。

## v2.0 核心特性
1. **后台静默优先，绝不私自抢鼠键**：
   - Office 操作默认完全隐藏窗口（`Visible = $false`）后台执行，并支持 **Microsoft Office + WPS Office（`KWPS`/`KET`/`KWPP`）自动回退**；
   - 桌面 UIA 操作默认走原生后台 Pattern（`Invoke/Toggle/Select/Expand/ValuePattern/WM_SETTEXT/ScrollPattern`），不抢焦点、不动鼠标、不碰剪贴板；
   - 一旦遇到必须前台模拟的场景，脚本自动安全中止（退出码 `2`）并输出 `[FOREGROUND_REQUIRED]`，经你确认后才允许传 `-AllowForeground` 临时接管。
2. **环境自检与精准窗口枚举（`doctor` + Win32 `EnumWindows`）**：
   - `doctor` 一键诊断 `SessionId`（自动识别 `[SESSION_ISOLATED]`）、管理员权限、STA 线程、Per-Monitor V2 DPI 感知及 Windows 原生 OCR 语言包；
   - 改用 Win32 `EnumWindows` + `DWMWA_CLOAKED`，过滤幽灵 UWP 窗口、保留最小化窗口（`state=minimized`）、识别提权窗口（`[ELEVATION_MISMATCH]`）与托盘运行进程（`[hidden/tray]`）。
3. **复杂客户端穿透（BFS + `RawView` + `RuntimeId` + `find`）**：
   - `snapshot` 升级为广度优先遍历（BFS）并输出截断状态，支持 `-View raw` 穿透 Qt / CEF / Electron / 企业微信 / 桌面 OA 隐藏节点，支持 `HelpText` 与 `RuntimeId` 精确重定位；
   - 新增 `find` 全树深搜（最多 5000 节点），按 `hwnd` 分键缓存多窗口状态。
4. **零依赖 Windows 原生 OCR 与 Set-of-Mark 标注图（`ocr` + `screenshot`）**：
   - 优先后台 `PrintWindow(PW_RENDERFULLCONTENT)` 截窗，调用系统内置 `Windows.Media.Ocr.OcrEngine` 识别中文界面（自动清洗中文间多余空格），输出 `@o1..@oN` 语义坐标引用，零外部安装、极省 Token；
   - 支持 `screenshot -Annotate` 将缓存的 `@eN`（蓝框）与 `@oN`（红框）直接标注到图上作为最后视觉兜底。
5. **交互补全与抗干扰加固（`scroll` + `wait-for` + `FocusHwnd`）**：
   - 新增 `scroll`（`ScrollPattern` 后台优先 + 滚轮回退）与 `wait-for`（UIA / OCR 轮询等待）；
   - 加固 `FocusHwnd`（`AttachThreadInput` + 虚拟 Alt 解锁 + 前台校验）与剪贴板 3 次重试，彻底防止误贴到其他窗口。

## 如何共享给别人

只需将本仓库发给同事/朋友，**无需安装 Python、Node.js 或任何第三方包**：

### 1. 接收方使用 Antigravity (AGY)
* **全局安装（所有项目生效）**：
  ```powershell
  git clone https://github.com/siegfriedre/win-office-auto.git "$env:USERPROFILE\.gemini\config\plugins\win-office-auto"
  ```
* **单项目团队共享**：将 `skills\win-office-auto\` 放到项目根目录的 `.agents\skills\win-office-auto\` 提交到 Git 即可。

### 2. 接收方使用其他支持 `SKILL.md` 的 Agent（Claude Code、Cursor、Codex 等）
将 `skills\win-office-auto\` 文件夹直接拷贝到对应工具的 skills 目录即可复用。
