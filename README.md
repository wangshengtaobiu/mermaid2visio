# mermaid2visio

将 Mermaid 流程图代码转换为 **Visio (.vsdx) 可编辑矢量图形**的命令行工具。

## 特性

- 解析 Mermaid `flowchart` 语法，在 Visio 中创建**原生矩形 + 连接线**，完全可编辑
- 自动剥离 Markdown 代码块标记（```` ```mermaid ... ``` ````），可直接使用 .md/.mmd 文件
- 支持节点样式（`fill` / `stroke` / `color`）、连线标签、虚线
- Visio COM 自动化生成，100% 兼容 Visio 365

## 依赖

| 依赖 | 安装 |
|------|------|
| Python 3.7+ | [python.org](https://python.org) |
| pywin32 | `pip install pywin32` |
| Microsoft Visio | 需已安装并注册 COM |

## 用法

```bash
# 从文件转换
python mermaid2visio.py -i flowchart.mmd -o output.vsdx

# 直接输入代码
python mermaid2visio.py -c "flowchart TD; A-->B" -o output.vsdx

# 简写形式
python mermaid2visio.py -i flowchart.txt -o output.vsdx
```

## 支持的 Mermaid 语法

| 语法 | 示例 | 说明 |
|------|------|------|
| 节点定义 | `A["节点文本"]` | 矩形节点 |
| 实线连线 | `A --> B` | 带箭头实线 |
| 带标签连线 | `A -->\|"标签"\| B` | 连线中间显示文字 |
| 虚线连线 | `A -.-> B` | 带箭头虚线 |
| 虚线带标签 | `A -.->\|"标签"\| B` | 虚线 + 标签 |
| 节点样式 | `style A fill:#1a5276,stroke:#154360,color:#fff` | 填充/边框/文字颜色 |

## 输入文件格式

支持两种输入格式，脚本自动处理：

**格式1** — 纯 Mermaid 代码（.mmd）：
```
flowchart TD
    A[开始] --> B[结束]
```

**格式2** — 含 Markdown 代码块（.md 导出）：
````markdown
```mermaid
flowchart TD
    A[开始] --> B[结束]
```
````

## 输出说明

- 生成的 `.vsdx` 文件中，所有矩形和连线均为原生 Visio 形状
- Visio 窗口保持打开，可直接**编辑文本、拖拽位置、调整样式**后 Ctrl+S 保存
- 节点自动按层级布局，反馈边（如 `D -.-> C`）跳过后独立绘制

## 示例

项目附带的 `框架图.mmd` 包含完整的课题框架结构：

```bash
python mermaid2visio.py -i 框架图.mmd -o 框架图.vsdx
```

生成 21 个节点 + 24 条连线，含颜色样式和反馈虚线。
