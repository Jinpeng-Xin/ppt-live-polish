---
name: ppt-live-polish
description: Programmatic PowerPoint (.pptx) slide polishing and real-time visual preview workflow for academic/engineering presentations. Combines native slide-layout cloning (python-pptx), hidden XML/OMML hygiene, a standardized academic blue-crimson dual-card design system (Cambria Math equation panel + structured key-value grid + numbered badge list), and a zero-flicker live browser preview board backed by headless PowerPoint COM 1080p rendering. Use when optimizing, redesigning, or batch-polishing PowerPoint slides with real-time visual feedback and zero file-lock friction.
---

# PPT Live Polish: 学术汇报排版规范与实时渲染工作流

面向学术/工程汇报 PowerPoint（`.pptx`）的程序化精修、原生版式复用与**边改边看实时预览**工作流。解决桌面端 PowerPoint 独占文件锁与 COM 会话隔离问题，实现 100% 原生 PowerPoint 渲染保真度与秒级热刷新迭代。

---

## 1. 核心工作流（边改边看 + 零文件锁）

```text
原文件.pptx (只读参考，不锁定)
   │
   ▼  python-pptx 克隆参考页母版/卡片骨架 + 写入精修版式
工作副本_vN.pptx
   │
   ▼  scripts/export_slide.py (后台 PowerPoint COM 无窗渲染 1920×1080 PNG + 原子替换)
preview/slide_preview.png + meta.json
   │
   ├──▶ 浏览器看板 http://127.0.0.1:8765 (0.8s 轮询 + Image 预加载无闪烁热刷新)
   └──▶ 视觉质检子代理 (对比参考页与目标页，仅返回文本级修改清单)
   │
   ▼  用户确认定稿后，关闭原文件一次性覆盖写回
原文件.pptx
```

### 标准执行步骤
1. **启动实时预览看板**（仅首次）：
   - 将 `assets/index.html` 复制到临时预览目录（如 `<scratch>/ppt_live_preview/`）。
   - 用 `scripts/export_slide.py` 导出目标页和相邻参考页（如 `slide17_ref.png`）。
   - 后台启动本地 HTTP 服务：`python scripts/preview_server.py --dir <preview_dir> --port 8765`（daemon 模式），让用户在浏览器打开 `http://127.0.0.1:8765`。
2. **检查隐藏 XML 对象（必做）**：
   - `python-pptx` 的 `slide.shapes` 会忽略 `<mc:AlternateContent>`（PowerPoint 原生 OMML 公式框常封装于此）。
   - 修改页面前务必检查 `slide.shapes._spTree` 中是否存在残留 `<mc:AlternateContent>`，防止旧公式框压在卡片标题后方导致截断或符号冲突。
3. **复用原生卡片骨架 + 写入精修组件**：
   - 直接从相邻参考页复制 `卡片标题` 与 `卡片` 形状，保证圆角、边框、阴影、母版配色 100% 一致。
   - 清空外层 `卡片` 文本框，将其作为纯白底边框容器；内部排版通过 `scripts/ppt_primitives.py` 构建。
4. **导出渲染 + 视觉闭环质检**：
   - 每次保存 `_vN.pptx` 后立即运行 `export_slide.py` 刷新预览图。
   - 派发只读视觉质检子代理对比 `slide_preview.png` 与 `slide_ref.png`，重点检查：重叠遮挡、单字孤行折行、底部大片留白、公式配色与符号一致性、中英文间距。
   - 根据质检结果完成微调，直到零瑕疵后交由用户确认并写回原文件。

---

## 2. 学术汇报视觉设计规范（蓝红语义双栏体系）

### 2.1 语义配色表
| 语义角色 | 色值 | 应用位置 |
| :--- | :--- | :--- |
| **主蓝（Primary Blue）** | `#0070C0` | 章节主标题、导语正文、卡片标题栏底色、编号圆徽章、结构符号（`J(x)`、`R(x)`、`yᵀu`） |
| **深蓝边框（Navy Border）** | `#004A8F` | 页眉分隔线、卡片外框（1 pt） |
| **语义深红（Semantic Crimson）** | `#C00000` | 章节副标题、导语核心概念高亮、能量/梯度核心符号（`H(x)`、`∇H(x)`、`dH/dt`） |
| **正文墨黑（Ink Dark）** | `#111827` | 卡片正文、公式主体（严禁使用发灰的 `#555`/`#666` 导致投影对比度不足） |
| **公式底色 / 边框** | `#F3F8FD` / `#C8DDF0` | 左侧公式高亮卡片（圆角矩形，1 pt 浅蓝描边） |
| **行间细分隔线** | `#E2EBF5` | 键值表行间、要点列表项间（高度 `0.012"`，无边框纯色矩形） |

### 2.2 字体与排版铁律（严格对齐原生母版页）
- **中文字体**：统一 `微软雅黑`（页眉主/副标题 `36 pt / 24 pt`、行距 `100%`；**导语 `27 pt` Bold 蓝字 + 红字高亮、行距 `114%`**；**卡片标题 `20 pt` Bold 白字、行距 `120%`**；要点小标题 `16 pt` Bold 蓝字；正文 `14–15 pt` 常规墨黑）。
- **数学字体**：统一 `Cambria Math`（展示公式 `19 pt` Bold；键值符号 `16.5 pt` Bold；行内公式 `14.5–15.5 pt` Bold）。
- **零孤字折行**：中文段落与键值说明严禁出现单字掉行（如 `"观"`、`"散"`、`"架。"`），必要时微调列宽或精简 1–2 字。
- **中文高亮无多余空格**：红字高亮中文词组前后**不加**额外空格（如 `是以总能量为核心` 而非 `是以 总能量 为核心`）。
- **英文缩写不断行**：括号内英文缩写（如 `（IDA-PBC）`）应保持在同一行内，避免被连字符截断。
- **不等号间距**：行内数学关系符两侧使用不间断空格 `\u00A0`（如 `dH/dt\u00A0≤\u00A0yᵀu`）。

### 2.3 标准 16:9 双栏卡片几何规范（`13.33" × 7.50"`）
- **标题区**：`left=0.42"`, `top=0.25"`, `width=10.22"`, `height=0.72"`（与全套 PPT 逐页像素级对齐）。
- **导语区**：`left=0.43"`, `top=1.14"`, `width=12.47"`, `height=1.20"`，`27 pt` Bold、`1.14` 倍行距，控制在 **2 行**（与第 16、17、19 页原生导语严格一致）。
- **双栏卡片标题栏**：`top=2.48"`, `height=0.50"`，`20 pt` Bold、`1.20` 倍行距（左栏 `left=0.42", w=6.39"`；右栏 `left=7.03", w=5.89"`）。
- **双栏卡片主体**：`top=2.98"`, `height=4.00"`（底边齐平 `y=6.98"`，与参考页底部对齐）。
- **左栏内部结构（概念/公式 + 要素拆解）**：
  - 上半区：浅蓝底公式框（`y=3.14"–4.26"`）。
  - 下半区：4 行对齐键值表（`y=4.40"–6.84"`，左列符号 `w=1.66"`，右列释义 `w=4.38"`，行间加细分隔线）。
- **右栏内部结构（要点/优势总结）**：
  - 4 行均匀分布（`y=3.10"–6.90"`），每行左侧 `0.32"` 蓝色圆形编号徽章（`1–4`），右侧 `16 pt` 蓝字标题 + `14 pt` 墨黑正文，项间加细分隔线。

---

## 3. 配套脚本目录

- `scripts/export_slide.py`：调用后台 PowerPoint COM（`DispatchEx` + `WithWindow=False`）导出指定页 1080p PNG，并原子写入 `meta.json`。
- `scripts/preview_server.py`：启动本地静态 HTTP 预览服务（默认 `127.0.0.1:8765`）。
- `scripts/ppt_primitives.py`：封装配色常量、`set_run`、`add_divider`、`add_equation_panel`、`add_kv_grid`、`add_numbered_card_list`、`remove_alternate_content` 等可复用构建积木。
- `assets/index.html`：暗色无闪烁自动刷新预览看板。
