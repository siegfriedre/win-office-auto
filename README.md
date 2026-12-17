# Windows Office & Desktop Automation (`win-office-auto`)

一个**零外部依赖、极省 Token** 的 Windows 桌面与办公自动化插件（Antigravity Plugin / 通用 Skill）。

## 特点
1. **零冗余 Token**：
   - 采用 Skill 按需加载机制，平时不占系统提示词上下文；
   - 桌面操作基于 **Windows UI Automation (UIA)** 语义控件树（输出 `@e1`、`@e2` 短编号），无需反复传整张高清截图；
   - Word / Excel / PPT 直接通过 **Office COM 接口**读写和导出 PDF，精准且不点偏。
2. **零环境依赖，开箱即用**：
   - 完全基于 Windows 10/11 系统自带的 `powershell.exe`（.NET UIAutomation + Office COM），**无需安装 Python、Node.js 或任何第三方包**。
3. **支持中文输入与高分屏**：
   - 内置 DPI 感知，解决 125%/150%/200% 缩放点击偏移问题；
   - 输入文本内部采用剪贴板粘贴并自动还原原剪贴板，中文和标点符号不乱码。

## 如何共享给别人

只需将整个 `win-office-auto` 文件夹打包（ZIP）或推送到 Git 仓库发给同事/朋友即可：

### 1. 接收方使用 Antigravity (AGY)
* **全局安装（所有项目生效）**：直接克隆到插件目录即可：
  ```powershell
  git clone https://github.com/siegfriedre/win-office-auto.git "$env:USERPROFILE\.gemini\config\plugins\win-office-auto"
  ```
* **单项目团队共享**：只需将其中的 `skills\win-office-auto\` 文件夹放到项目根目录的：
  ```text
  .agents\skills\win-office-auto\
  ```
  提交到 Git 后，团队成员拉取代码即可自动生效。

### 2. 接收方使用其他支持 `SKILL.md` 的 Agent（如 Claude Code、Cursor、Codex 等）
只需把本插件里的 `skills\win-office-auto\` 文件夹直接拷贝到对应工具的 skills 目录中即可复用。
