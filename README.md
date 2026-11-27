# PPT WebUI Live — Antigravity Plugin

面向 Windows 的极速原生 PowerPoint 制作、截图重绘、HTML 转原生可编辑 PPT 与模板配色/字体提取插件。

## 核心能力
- **Windows PowerPoint COM 实时联动**：直接画在当前打开的 PPT 页面，支持 `Ctrl+Z` 撤回，0.24 秒原生出图。
- **双视觉风格选项**：
  - **默认 (`webui`)**：清爽现代 Web-UI 卡片风（横幅、左色条卡片、原生表格、时间线、矢量图标）。
  - **可选 (`editorial`)**：ZCode 极简无框高级风（不锁色相、去边框、1px 细线、浅色带、单一视觉焦点）。
- **全页文字默认加粗**：通过字号与颜色深浅拉开层次，符合投影阅读习惯。
- **PPT 模板元素提取器（`<0.6s`）**：传入任意 `.pptx` 模板自动提取画布尺寸、配色、字体、字号层级与版式结构。
- **HTML/Tailwind 转原生可编辑 PPT**：调用系统自带 Edge 提取真实盒模型，还原为可编辑原生形状、表格与 SVG。

## 新电脑（如单位电脑）首次安装

前提：Windows + Python 3.10+ + Microsoft Office PowerPoint + Git。

```powershell
# 1. 克隆插件到 Antigravity 全局插件目录
git clone https://github.com/ZengHao2022/ppt-webui-live.git "$env:USERPROFILE\.gemini\config\plugins\ppt-webui-live"

# 2. 安装 Python 依赖（只需一次）
pip install -r "$env:USERPROFILE\.gemini\config\plugins\ppt-webui-live\skills\ppt-webui-live\requirements.txt"
```

装完后在 Antigravity 新开对话即可直接使用 `/ppt-webui-live`。

## 日常双端同步更新

```powershell
# 家里修改后推送到 GitHub
cd "$env:USERPROFILE\.gemini\config\plugins\ppt-webui-live"
git add .
git commit -m "update ppt skill"
git push

# 单位拉取最新更新
cd "$env:USERPROFILE\.gemini\config\plugins\ppt-webui-live"
git pull
```
