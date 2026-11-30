---
name: ppt-live-polish
description: Programmatic PowerPoint (.pptx) slide polishing and real-time visual preview workflow for academic/engineering presentations. Follows a "Hard Frame + Flexible Canvas" design system (locking global header, lead, palette, typography, and safe-zone invariants while leaving the content area open for creative layouts), backed by reusable python-pptx primitives, an automated non-restrictive pre-flight auditor (ideal for low-cost DeepSeek agents), and a zero-flicker live browser preview board via headless PowerPoint COM 1080p rendering.
---

# PPT Live Polish: 「硬骨架 + 软创意区」学术汇报排版与实时渲染工作流

面向学术/工程汇报 PowerPoint（`.pptx`）的程序化制作、模板一致性约束与**边改边看实时预览**工作流。
特别适配 **DeepSeek 等高性价比文本模型 Agent**：通过将不可变的全局模板框架与底线校验下沉到代码，在**不限制单页创意构图**的前提下，保证整套 PPT 翻页连贯、零遮挡、零文件锁。

---

## 1. 核心理念：硬骨架 + 软创意区（Hard Frame + Flexible Canvas）

不要把页面写死成单一固定填空表，也不要让模型自由漂移全局规范。将每页拆分为两层：

### Layer 1：硬骨架不变量（Hard Invariants — 严禁漂移，保证翻页丝滑一致）
完整机器可读参数见 `references/template_invariants.json`（源自 42 页原生课题汇报母版实测）：
- **画布尺寸**：`13.333" × 7.500"`（16:9）。
- **页眉标题（`标题`）**：`pos=(0.42", 0.25")`, `sz=(10.22" × 0.72")`，`微软雅黑` 主标题 `36 pt`（`#0070C0`）+ 副标题 `24 pt`（`#C00000`），行距 `100%`。
- **导语区（`导语`）**：`pos=(0.43", 1.14")`, `width=12.47"`，`微软雅黑 27 pt Bold`（`#0070C0`），行距 **`114%`**，控制在 **1–2 行**（建议 42–60 字）；1–2 个核心词用 `#C00000` 高亮，**中文高亮前后不加多余空格**。
- **卡片标题栏（`卡片标题`）**：`微软雅黑 20 pt Bold` 白字，行距 **`120%`**，高 `0.47"–0.56"`，底色 `#0070C0`。
- **底部结论横幅（`结论`，可选）**：若使用，固定全宽 `pos=(0.00", 6.71")`, `sz=(13.333" × 0.79")`, `28 pt`。
- **内容安全区（Safe Content Zone）**：
  - 左右边界：`x ∈ [0.42", 12.92"]`；
  - 顶边界：单行导语后 `y ≥ 1.85"`，两行导语后 `y ≥ 2.36"`；
  - 底边界：无底部横幅时 **`y ≤ 6.98"`**，有底部横幅时 `y ≤ 6.55"`。
- **常用字体颜色与色块用途总表（严禁随意混色或自创杂色）**：
  | 颜色 | Hex | 字体用途 | 色块 / 线条用途 |
  | :--- | :--- | :--- | :--- |
  | **主蓝（Primary Blue）** | `#0070C0` | 页眉主标题（36pt）、导语正文（27pt）、卡片内小标题、关键词强调 | 顶部通栏推进箭头、常规卡片标题栏、常规标签色块（全页主色保持统一，不混用偏暗的 `#005DA2`） |
  | **深皇家蓝（Royal Navy）** | `#003295` | 极少用作正文 | 原生 `0.75 pt` 卡片外框、层级收束核心块（替代突兀的实心红块） |
  | **语义深红（Crimson）** | `#C00000` | 页眉副标题（24pt）、导语中 1–2 个核心概念高亮、关键数学符号（`H(x)`、`∇H`） | **原则上仅用于文字/符号强调**，避免单独给普通内容块铺大面积实心红底 |
  | **纯黑（Black）** | `#000000` | 所有卡片正文、说明文字、要点列表（一律 `微软雅黑` 全粗体 `Bold = -1`） | 仅用于极简数学方程外框 |
  | **纯白（White）** | `#FFFFFF` | 实心蓝底上的反白标题与标签 | 画布底色、卡片底色、中栏灰柱内的子块底色 |
  | **辅助浅蓝 / 中性灰** | `#E8F3FC` / `#F2F2F2` | 不用作字体颜色 | 浅蓝用于色块正文底或克隆第 40 页原生渐变箭头（`Copy/Paste` 原生对象以保证渐变方向与色标 100% 一致）；`#F2F2F2` 用于三段式中栏枢纽底色 |
- **每页必做截图自检闭环**：通过 `powerpoint-com` 改完任意一页后，**必须立即导出 1920×1080 高清截图并亲自查看**，检查文字居中、箭头比例、折行、配色统一性，确认零瑕疵后再交付用户。
- **字体与线宽铁律（实测对齐第 15/16/17/19 页）**：
  - **全套粗体 `微软雅黑`**：所有中文及常规英文必须同时设置 `Name = NameAscii = NameFarEast = "微软雅黑"`，且**全套正文、说明、标签一律加粗（`Bold = -1`）**——这是原版 PPT 视觉“厚重感”的核心来源；`Cambria Math`（同样 `Bold = -1`）仅用于纯数学表达式。
  - **极细 `0.75 pt` 边框与无框文本框**：原生 `卡片` 外框统一为 **`0.75 pt` `#003295`**，内部结构框统一 **`0.75 pt` `#0070C0` / `#C00000`**（连线 `1.25 pt`），严禁使用 `1.5–2.0 pt` 粗笨边框；普通文本框一律**无边框（`Line.Visible = 0`）**。
  - 卡片内核心陈述建议 `16.5–22 pt`；杜绝单字孤行折行、行首标点折行与拆词折行。

### Layer 1.5：反 AI 感硬禁令与原版高阶视觉语法（实测自第 12/15/16/17/19/36/38/40 页）
对照全本高水平参考页，**严格区分“AI 滥用装饰”与“本套 PPT 原生高级视觉语法”**：
1. **禁止 AI 滥用装饰**：
   - 禁止给普通文字卡片加投影阴影或乱加背景渐变；
   - 禁止在眉题下画短蓝横线、禁止在列表项之间画浅灰分隔线、禁止画无关的 `01–04` 淡色水印数字或胶囊装饰标签；
   - 禁止自创灰蓝/浅灰杂色文字（全套正文一律纯黑 `#000000` + `微软雅黑` 全粗体 `Bold = -1`）。
2. **善用本套 PPT 的 4 套原生渐变箭头标准配方（实测全本 42 页，严禁自创暗蓝三段渐变）**：
   - **通栏水平主推进箭头（第 3/12/16 页）**：`Right Arrow (33)`，`0°`，**`#BDD7EE (0.0) → #0070C0 (1.0)`**（第 3 页起点 `#DEEBF7`）；左侧浅蓝区配深蓝字 `#003295`，右侧深蓝区配白字 `#FFFFFF`；
   - **转折引导渐变箭头（第 36 页）**：`Bent Arrow (41)`，`0°`，**`#F0F8FD (0.06) → #0070C0 (0.47)`**；
   - **纵向演进渐变箭头（第 38 / 34 页）**：`Down Arrow (36)`，`90°`，**`#F0F8FD (0.0) → #46B1E1 (0.78)`**（或 `#FFFFFF (0.0) → #0070C0 (0.73)`）；
   - **浅蓝渐变成果条（第 40 页）**：`Right Arrow (33)`，`0°`，**`#F0F8FD (0.0) → #C1E5F5 (0.96)`**，左侧叠放 `#0070C0` 实心圆角标签块（白字或黄字 `#FFFF00`），右侧排纯黑全粗体 `微软雅黑`（无底部结论条时全页字号下限锁定 `22 pt` 并铺满至 `y ≈ 7.16"`）。
3. **一切从内容出发、服务内容**：多用实心色块与方向性渐变箭头表达逻辑流向，少用纯白底细线框堆砌文字。

### Layer 2：自由创意内容区（Flexible Canvas — 在安全区与 Token 内自由构图）
在遵守 Layer 1 的前提下，Agent 应根据每页的内容逻辑自由选择或组合最具表达力的版式，例如：
- **左右双栏卡片**：等宽或非对称（如 `4:6`、`3:7`），适合“核心结构 + 优势”“方法 + 算例”。
- **三/四栏流程卡片**：配顶部编号节点（`01–04`）与可选底部结论横幅，适合技术路线、阶段演进。
- **上公式/命题带 + 下分栏剖析**：上方居中展示核心方程或总架构，下方拆解性质、物理意义或对比。
- **左图右文 / 左表右结**：左侧放机理图、拓扑图或实验曲线，右侧用键值表或编号列表提炼发现。
- **自定义创意构图**：闭环反馈图、矩阵对照、时间轴、三流耦合网络等——只要落在安全区内并使用统一 Design Tokens 即可。

---

## 2. 端到端实时渲染与质检工作流

```text
原文件.pptx (只读参考，不锁定)
   │
   ▼  python-pptx 克隆相邻参考页母版/卡片骨架 + 自由构建内容区 (scripts/ppt_primitives.py)
工作副本_vN.pptx
   │
   ▼  1. scripts/audit_slide.py (零 Token 成本硬底线体检：导语/越界/重叠/隐藏XML/字号)
   ▼  2. scripts/export_slide.py (后台 PowerPoint COM 无窗 1080p 渲染 + 原子替换)
preview/slide_preview.png + meta.json
   │
   ▼  浏览器实时看板 http://127.0.0.1:8765 (0.8s 轮询 + 预加载无闪烁热刷新)
   │
   ▼  用户确认定稿后，关闭原文件一次性覆盖写回原文件.pptx
```

### 给 DeepSeek / 文本模型 Agent 的标准操作指令
1. **先读规范**：读取 `references/template_invariants.json`，严守 `hard_invariants` 与 `design_tokens`。
2. **清理隐藏 XML**：修改旧页前先调用 `ppt_primitives.remove_alternate_content(slide)`（或确认残留 `<mc:AlternateContent>` OMML 公式框不会与新卡片重叠）。
3. **自由构图 + 积木复用**：调用 `scripts/ppt_primitives.py`（或自定义 `python-pptx` 形状）在安全区内自由设计版式。
4. **必跑硬底线体检**：保存 `_vN.pptx` 后运行 `python scripts/audit_slide.py <pptx> <slide_num>`；若返回非 0 退出码（有 `ERROR`），根据 JSON 报错自动修复后再导出。
5. **推送实时预览**：运行 `python scripts/export_slide.py <pptx> <slide_num> <preview_dir>`，用户浏览器 1 秒内自动热刷新。

---

## 3. 配套文件清单

- `mcp_server/powerpoint_com_mcp.py` & `mcp_server/README.md`：**`powerpoint-com` 本地 COM MCP Server**（直接附着桌面运行中的 PowerPoint 窗口实时修改，支持多色渐变、阴影、柔化边缘、原生 OMML 复制、动画与 `Ctrl+Z` 撤销，无文件锁）。
- `references/template_invariants.json`：机器可读的全本硬骨架参数、语义配色 Token 与构图模式库。
- `scripts/studio_server.py`：**一体化 PPT Live Studio 后端**（支持全部页码自由切换 + 按需 COM 渲染缓存 + 直连 DeepSeek API 侧边栏 + 一键执行 Python 代码 / 自动体检 / 撤销回滚）。
- `assets/studio.html`：双栏 Studio 前端界面（左侧多页高清预览大屏 + 体检详情抽屉；右侧 DeepSeek 直连对话栏，支持 `deepseek-chat` / `deepseek-reasoner` 切换、Token 统计与一键应用修改）。
- `scripts/audit_slide.py`：非限制性硬底线自动体检脚本（不限制创意，只拦截越界、重叠、导语偏移、小字号、隐藏 XML）。
- `scripts/ppt_primitives.py`：可组合排版积木（配色常量、`set_run`、`add_divider`、`add_equation_panel`、`add_kv_grid`、`add_numbered_card_list`、`remove_alternate_content`）。
- `scripts/export_slide.py`：线程安全（`CoInitialize`）后台无窗 PowerPoint COM 1080p 导出。
- `scripts/preview_server.py` & `assets/index.html`：极简只读热刷新预览看板（轻量模式）。
