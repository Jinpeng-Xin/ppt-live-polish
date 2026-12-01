# 模块三：原生 OMML 公式与排版规范（Math & OMML Spec）

所有数学内容必须达到学术期刊出版级清晰度，且在 PowerPoint 桌面端可直接双击编辑。

---

## 1. 原生 OMML 生成机制（COM 标准调用）

通过 PowerPoint 内置指令将 UnicodeMath 线性串即时编译为原生 OMML 数学区（`Cambria Math`）：

```python
sub.Select()
ppt.CommandBars.ExecuteMso("EquationInsertNew")
ppt.CommandBars.ExecuteMso("EquationProfessional")
```

- **全覆盖原则**：不仅是独立大方程，**节点内的 $\Sigma_i(v_i), H_i$、边标 $e_k$、端口 $u_e, y_e$、虚线框注记 $(N,\bar{J},\bar{R})$** 也一律使用原生 OMML，严禁纯文本手拼上下标或 ASCII 公式（如 `dx/dt`、`C12^T`）。

---

## 2. 名称前置 + 统一合并文本框原则（极易编辑）

- **禁止碎文本框拼凑**：凡是“中文名称 + 公式”（如 `净流守恒：` $f=-N\varphi$、`通道势差：` $\Delta e=N^\top\nabla H$），必须**中文名称在前、OMML 公式在后，合并放入同一个多行文本框**，便于用户在 PowerPoint 中整体选中、拖动和对齐。
- **底部 `其中` 行统一合并**：`其中` 与后续所有结构条件（如 $\bar{J}=\mathrm{diag}(J_i)+GCG^\top=-\bar{J}^\top,\ C=-C^\top,\ \bar{R}=\mathrm{diag}(R_i)\succcurlyeq 0,\ H=\sum H_i$）必须放在**同一个居中文本框**内，天然共享同一水平基线。
- **中文不进数学区**：括号注释（如 `（端口与结构）`）必须留在 OMML 数学区之外并以 `微软雅黑 Bold` 独立着色，避免触发宋体/细体回退。

---

## 3. 极简下标与符号规范

- **下标尽量单字母**：优先使用 $u_e, y_e, G_e$（外部端口）、$u_\partial, y_\partial$（流形边界）、$f$（净流）、$\bar{J}, \bar{R}$（全局装配算子），避免冗长多字母下标（如 `G_ext`, `J_tot`）导致上下标堆叠臃肿。
- **算子正体**：矩阵算子用双引号强制正体，如 `"diag"(J_i)`。

---

## 4. PowerPoint COM UnicodeMath 高频避坑表

| 坑点 | 错误写法 | 正确写法 | 原因 |
| :--- | :--- | :--- | :--- |
| **上标吞噬后续项** | `N^\u22a4\u2207H` | `N^\u22a4 \u2207H` | `^` 会一直吞并到空格为止 |
| **分式吞噬前项** | `(\U0001D4A5-\u211b)(\u03b4H/\u03b4x)` | `(\U0001D4A5-\u211b) (\u03b4H/\u03b4x)` | `/` 紧贴括号会把前项吸进分子，必须加空格 |
| **下标吞噬后续项** | `H_i(x_i)` / `G_"ext"u_"ext"` | `H_i (x_i)` / `G_e u_e` | 下标后须以空格结束作用域 |
| **缺失花体字符** | `\U0001D4AD` (未分配) | `\u211B` (`ℛ`), `\u2131` (`ℱ`), `\u2110` (`ℐ`) | Letterlike Symbols 块中的特殊花体不在 Math Alphanumeric 连续区 |
| **UTF-16 代理对截断** | `len(expr)` | `len(expr.encode("utf-16-le")) // 2` | `𝒥/𝒮/𝒟/𝒲` 等 BMP 外字符在 PowerPoint COM `Characters(start, len)` 中占 2 个 UTF-16 单元，用 Python `len()` 会截断末尾 `^*` |
| **3×3 / 2×2 矩阵** | 手绘方括号+空格 | `N=[\u25a0(-1&0&-1@+1&-1&0@0&+1&+1)]` | `\u25a0` 自动生成等宽对齐、括号自适应的原生 OMML 矩阵 |
| **黑框方程精确居中** | 仅设 `Alignment = 2` | 编译后读 `eq.Width` 动态赋值 `Left/Top` | `EquationProfessional` 会重算文本框宽度，动态居中绝不溢出黑框 |
