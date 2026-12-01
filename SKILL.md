---
name: ppt-live-polish
description: Modular academic & engineering PowerPoint (.pptx) authoring system and live desktop COM workflow (v3.0). Decomposes slide creation into 5 extensible pillars: Visual DNA, Content-Driven Layout Archetypes, Native OMML Math Typography, Diagram & Gradient-Arrow Geometry, and Anti-AI-Slop Screenshot QA. Supports real-time desktop PowerPoint editing via powerpoint-com MCP.
---

# PPT Live Polish（v3.0 — 模块化可扩展架构）

面向严肃学术与重大工程汇报的 PowerPoint 实时精修 Skill。核心设计原则：
**全局视觉基因严格统一，单页构图完全由内容逻辑驱动，相邻页绝不机械套用同一版式，所有公式原生可编辑，每轮修改强制截图复验。**

---

## 一、Skill 五大模块与 PPT 制作流水线

每一页学术/工程 PPT 的制作都可拆解为以下 **5 个正交、可独立扩展的模块**（详细规范按需加载 `references/` 对应文件）：

| 阶段 | 核心模块 | 负责解决的问题 | 规范文件（可独立增量扩展） |
| :--- | :--- | :--- | :--- |
| **1** | **全局视觉基因** | 整本统一骨架、全粗体雅黑、大字号下限、克制 5 色与黄字高亮 | [01_visual_dna.md](references/01_visual_dna.md) |
| **2** | **内容驱动构图** | 按本页科学逻辑选型，彻底去同构、杜绝相邻页撞脸 | [02_layout_archetypes.md](references/02_layout_archetypes.md) |
| **3** | **原生 OMML 公式** | 出版级 Cambria Math 公式/矩阵、极简下标、名称前置合并文本框 | [03_math_omml_spec.md](references/03_math_omml_spec.md) |
| **4** | **图示与渐变箭头** | 纯白虚线分层、等高主蓝黄字节点、统一比例渐变块箭头、流形曲线 | [04_diagram_arrows_spec.md](references/04_diagram_arrows_spec.md) |
| **5** | **反 AI 感与 QA 闭环** | 零 AI 装饰件红线、COM 实时编辑、强制 1920×1080 截图逐项复验 | [05_anti_slop_and_qa.md](references/05_anti_slop_and_qa.md) |

---

## 二、执行总流程（Live COM Standard Operating Procedure）

1. **读上下文**：在动手改任意一页前，先查看前后 2–3 页标题与版式，确保本页在逻辑上承上启下、在版式上与相邻页明确错开。
2. **定构图（高自由度、内容驱动）**：明确“视觉基因锁死、空间结构完全自由”——先围绕**核心命题、对象自身数学/物理拓扑、听众视线动线、相邻页节奏错开**四个锚点设计专属构图（详见 `02_layout_archetypes.md`），**严禁把参考范式当固定模板或照抄上一页骨架**。
3. **写公式与图示**：
   - 全页所有数学符号（含节点名 $\Sigma_i(v_i)$、边标 $e_k$、矩阵、方程）统一走 PowerPoint 原生 OMML（`EquationInsertNew` + `EquationProfessional`），**严禁纯文本手拼上下标或 ASCII 公式**。
   - “中文名称 + 公式”一律**名称在前、公式在后，合并进单个可整体拖动的文本框**；底部 `其中` 行亦合并为单个居中文本框。
   - 箭头优先采用统一几何比例的原生线性渐变块箭头，或按内容需要选用简洁实心箭头，禁用粗陋斜线与细长针状箭头。
4. **实时写入与保存**：通过 `powerpoint-com` MCP（`run_com_script` / `save_presentation`）直接在用户打开的桌面 PowerPoint 中编辑并 `pres.Save()`，随后切换刷新视图（`GotoSlide(n-1); GotoSlide(n)`）。
5. **强制截图复验**：每次保存后必须导出当前页 `1920×1080 PNG` 并亲自目视核查（字号可读性、OMML 上下标/分式/缺失字形、重叠、孤字折行、页码避让、AI 感装饰残留），发现任何问题当场修完并二次复验后再交付。

---

## 三、可扩展维护约定

- **换机构/换模板**：仅修改 `references/01_visual_dna.md` 与 `references/template_invariants.json`，无需改动其他模块。
- **沉淀新版式**：每验证成功一类高水平学术构图，向 `references/02_layout_archetypes.md` 追加一条范式，并可选在 `examples/` 存档黄金脚本。
- **沉淀公式/图形原语**：新发现的 PowerPoint COM 坑点（如 UTF-16 代理对长度、UnicodeMath 空格截断、`Adjustments[2]` 比例）统一沉淀进 `03_math_omml_spec.md`、`04_diagram_arrows_spec.md` 与 `scripts/ppt_primitives.py`。
- **版本管理**：每次原则更新或模块扩展均按语义化版本提交 Git 并打 Tag，同步推送至云端仓库。
