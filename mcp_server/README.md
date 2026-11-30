# `powerpoint-com` MCP Server

基于 Windows COM（`win32com.client.GetActiveObject("PowerPoint.Application")`）的本地实时 PowerPoint MCP Server。
与普通 `python-pptx` MCP 不同，本服务直接附着到您桌面上**正在打开的 Microsoft PowerPoint 窗口**：
- **边改边看、实时生效**，无文件锁报错；
- 支持 **原生多色渐变、透明度、阴影、发光、柔化边缘、贝塞尔自由曲线、原生 OMML 公式无损复制粘贴、动画**；
- 每次修改均支持 PowerPoint 原生 **`Ctrl+Z`** 撤销，并可直接调用 `save_presentation()` 原地保存。

## 接入 Antigravity MCP 配置

将以下配置加入您的 Antigravity MCP 配置文件（`mcp_config.json`）中的 `mcpServers` 节点，然后重启/重载 MCP 即可生效：

```json
"powerpoint-com": {
  "command": "D:\\Software\\Abaqus\\Products\\win_b64\\tools\\SMApy\\python3.10\\python.exe",
  "args": [
    "C:\\Users\\Xin Jinpeng\\.gemini\\config\\skills\\ppt-live-polish\\mcp_server\\powerpoint_com_mcp.py"
  ]
}
```

## 可用工具一览
- `list_presentations`：列出当前桌面 PowerPoint 打开的所有演示文稿及当前页码
- `goto_slide`：将桌面 PowerPoint 窗口跳转到指定页码
- `inspect_slide`：读取指定页全部形状坐标（英寸）、填充色与文本
- `add_shape_with_style`：添加形状/文本框，支持多色标渐变（`gradient_stops`）、阴影、发光、柔化边缘
- `apply_gradient_and_effects`：对已有形状实时施加渐变、透明度、阴影、发光、柔化边缘
- `clone_shape_from_slide`：通过原生 COM 复制粘贴无损克隆母版卡片、矢量组合图或 OMML 公式
- `delete_shape`：删除指定形状
- `run_com_script`：直接执行任意 PowerPoint COM Python 脚本（支持 `FreeformBuilder`、动画等全部高级特性）
- `save_presentation`：原地保存当前演示文稿
