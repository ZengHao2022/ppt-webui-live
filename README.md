# PPT WebUI Live — Antigravity Plugin

面向 Windows 的极速原生 PowerPoint 制作、截图重绘、HTML 转原生可编辑 PPT 与模板配色/字体提取插件。

## 核心能力
- **Windows PowerPoint COM 实时联动**：直接画在当前打开的 PPT 页面，支持 `Ctrl+Z` 撤回，0.24 秒原生出图。
- **模板最高优先级 + 双视觉风格**：
  - **优先严格继承上传的 `.pptx` 模板**（`extract_template_style.py` 0.5s 秒提配色/字体/版式，绝不擅自覆盖模板）；
  - **默认 (`editorial`)**：ZCode 极简无框高级风（不锁色相、去边框、1px 细线、浅色带、单一视觉焦点）；
  - **可选 (`webui`)**：清爽现代 Web-UI 卡片风（顶部横幅、左色条卡片、徽章、时间线）。
- **防溢出画布数学护栏 + 沙箱安全兜底**：内置 `36..924pt` 安全区校验、`add_native_chart` 非负数据自动钉零（`pin_zero=True`），以及 Windows 低权限沙箱下 `AddPicture` 自动降级不崩溃。
- **全页文字默认加粗 + 末尾不加句号**：符合投影阅读与极简高信噪比习惯，通过字号与颜色深浅拉开层次。
- **PowerPoint / WPS 双端精准对齐 + 内紧外松**：编号标题（`add_clean_header`）、单框悬挂缩进要点（`add_bullet_heading`，标题与正文严丝合缝左对齐且组内紧凑）与浅色半透明底框图标标题（`add_icon_badge` / `add_icon_heading`，重心自动居中）。
- **原生可编辑图表 & 学术汇报积木**：内置避坑版 `add_native_chart`（默认 270° 底部透明→顶部实色渐变柱 + 虚线网格）、无白缝学术三线表（`style="three_line"`，1pt 顶底线 / 0.5pt 表头线 / 0.25pt 虚线行分隔）、高权重结论胶囊条（`add_takeaway_pill`，默认 16pt）、渐变箭头 `add_gradient_arrow` 与渐变光束 `add_gradient_beam`。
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
