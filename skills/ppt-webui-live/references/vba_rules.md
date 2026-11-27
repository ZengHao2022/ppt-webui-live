# PowerPoint VBA 自动化与 Web UI 排版规范

当用户明确要求输出 **MS Office PowerPoint VBA 代码** 时，必须严格遵守以下全部规则：

---

## 一、核心架构：CSS 盒子模型 -> PPT 复合形状（Shape & Geometry）

PPT 没有 CSS 的 `border-left` 或单边圆角属性，必须采用“底层色彩胶囊 + 主体白色矩形遮挡”的组合（Group）来实现左侧圆角高亮边框：

1. **胶囊控点拉满（半圆弧度）**：
   - 使用 `msoShapeRoundedRectangle` 绘制左侧色条。
   - 必须通过 `shp.Adjustments.Item(1) = 0.5` 将黄色控点拉满，确保两端呈现 100% 绝对平滑的半圆形。
2. **遮挡比例与露弧控制**：
   - 主体白色卡片使用 `msoShapeRectangle`（直角矩形）。
   - 白色矩形的 X 轴起始位置设为 `cLeft + (lineW / 3)`（即向左遮挡胶囊宽度的 2/3，外露 1/3），展现饱满张力的圆角边框。
3. **图层层级（Z-Order）**：
   - 胶囊创建后必须执行 `shpLine.ZOrder msoSendToBack` 置于底层。
4. **复合形状打组（Group）**：
   - 卡片与色条绘制完成后，使用 `sld.Shapes.Range(Array(shpLine.Name, shpCard.Name)).Group` 打组，方便用户鼠标整体拖动微调。

---

## 二、字体与文本排版死穴（Font & Typography）

1. **中文字体全局生效与全文本默认加粗（核心规范）**：
   - 仅设置 `.Font.Name = "微软雅黑"` 只对英文/数字生效，中文会退回默认的“等线”。
   - **必须同时设置** `.Font.Name`、**`.Font.NameFarEast`**，并默认将所有文字加粗（`.Font.Bold = msoTrue`，通过字号与颜色深浅区分层级，除非用户明确要求不加粗），且短段落/要点末尾**不加句号 `。`**：
     ```vba
     .Font.Name = "微软雅黑"
     .Font.NameFarEast = "微软雅黑" ' 核心：控制中文字体
     .Font.Bold = msoTrue           ' 用户习惯：全页文字默认加粗
     ```
2. **段落格式规范（ParagraphFormat）**：
   - 对齐方式必须通过段落控制：`.ParagraphFormat.Alignment = ppAlignCenter`（禁止直接使用 `.Alignment`）。
   - 倍行距设置：`.ParagraphFormat.SpaceWithin = 1.2`（1.2 倍行距）。
   - 段后间距设置：`.ParagraphFormat.SpaceAfter = 6`（段后距 6 磅）。
3. **彻底解决列表符号乱码（问号 ?）**：
   - 严禁在代码字符串中硬编码 `"•"` 字符（会导致 ANSI 编码乱码变问号）。
   - 必须统一使用 Unicode 编码：`Dim dot As String: dot = ChrW(8226) & "  "`。

---

## 三、在线 SVG 矢量图标无缝导入与动态改色（Icon Integration）

1. **FontAwesome 6 + Iconify API 矢量库**：
   - 使用 `fa6-solid`（FontAwesome 6 实心版）防止线条空心黑边。
   - 在 Iconify URL 末尾拼接 URL 编码的主题色参数 `?color=%23HexColor`（如 `%232B78E4` 代表 `#2B78E4`）。
   - 示例 URL：`https://api.iconify.design/fa6-solid:user.svg?color=%232B78E4`
2. **多图库源与本地缓存兜底（推荐）**：
   - 国内网络中 `api.iconify.design` 偶发返回 `403` 或超时，`cdn.hubblecontent.osi.office.net`（Office 自带图标 CDN，如 `https://cdn.hubblecontent.osi.office.net/icons/publish/icons_truck/truck.svg`）在部分网络下握手较慢；
   - 如需更多免费矢量图标，优先备选 `cdn.jsdelivr.net`（FontAwesome 6 / Lucide / Tabler / Bootstrap Icons）并自动替换 SVG 中的 `currentColor` 或注入 `fill` 颜色；
   - 建议先用 `MSXML2.XMLHTTP` + `ADODB.Stream`（或短超时下载）将 SVG 下载到 `Environ("TEMP")` 本地临时文件，再传本地路径给 `Shapes.AddPicture`。

---

## 四、代码健壮性与参数规范（Robustness）

1. **ByVal 参数传递**：
   - 所有子过程（Sub）接收字符串/颜色/数值参数时，必须显式加上 `ByVal`（如 `ByVal title As String`, `ByVal accentColor As Long`），防止 Variant 数组元素按引用传递触发 `ByRef 参数类型不符` 编译错误。
2. **撤回边界保护**：
   - 主入口过程开始绘图前执行 `Application.StartNewUndoEntry`，确保用户可一键 `Ctrl+Z` 撤回整页生成。
3. **过程结尾控制**：
   - 每个过程必须严格以 `End Sub` 结束。
