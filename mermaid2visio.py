#!/usr/bin/env python3
"""
Mermaid → Visio (.vsdx) 转换工具（可编辑矢量版）

解析 Mermaid flowchart 语法，通过 Visio COM 自动化创建原生 Visio 矢量图形
（矩形 + 文字 + 连接线），完全可编辑。自动去除 Markdown 代码块标记。

用法:
    python mermaid2visio.py --input diagram.mmd --output diagram.vsdx
    python mermaid2visio.py --code "flowchart TD; A-->B" --output diagram.vsdx

依赖: pywin32, Visio 需已安装
"""

import argparse
import os
import re
import sys


# ═══════════════════════════════════════════════════════════════════════════
#  Mermaid 流程图解析
# ═══════════════════════════════════════════════════════════════════════════

def strip_markdown_fence(code: str) -> str:
    """去除 Markdown 代码块标记 (```mermaid ... ```)。"""
    code = code.strip()
    # 去掉 ```mermaid 或 ``` 开头
    code = re.sub(r'^```(?:mermaid)?\s*\n?', '', code)
    # 去掉 ``` 结尾
    code = re.sub(r'\n?```\s*$', '', code)
    return code.strip()


def parse_mermaid(code: str):
    """
    解析 Mermaid flowchart 语法。

    返回:
        nodes: {id: {"text": str, "fill": str, "stroke": str, "color": str}}
        edges: [(from_id, to_id, label, is_dotted), ...]
    """
    nodes = {}
    edges = []

    lines = [l.strip() for l in code.strip().split('\n')
             if l.strip() and not l.strip().startswith('%%') and not l.strip().startswith('flowchart')]

    # ── 第一遍：提取所有节点定义（独立行 + 内联在连线中的） ──
    NODE_RE = re.compile(r'(\w+)\s*\["?(.+?)"?\]')

    for line in lines:
        for m in NODE_RE.finditer(line):
            nid, txt = m.group(1), m.group(2).rstrip('"')
            nodes.setdefault(nid, {"text": txt, "fill": "#D9E2F3",
                                   "stroke": "#4472C4", "color": "#000000"})
            nodes[nid]["text"] = txt  # 覆盖默认值

    # ── 第二遍：解析样式 ──
    for line in lines:
        m = re.match(r'style\s+(\w+)\s+(.+)', line)
        if m:
            nid = m.group(1)
            style = {}
            for kv in m.group(2).split(','):
                kv = kv.strip()
                if ':' in kv:
                    k, v = kv.split(':', 1)
                    style[k.strip()] = v.strip()
            nodes.setdefault(nid, {"text": nid, "fill": "#D9E2F3",
                                   "stroke": "#4472C4", "color": "#000000"})
            nodes[nid].update({k: v for k, v in style.items()
                               if k in ("fill", "stroke", "color")})

    # ── 第三遍：解析连线 ──
    for line in lines:
        # 先去掉内联节点定义，便于提取纯 ID
        clean = NODE_RE.sub(r'\1', line)  # A["text"] → A
        m = re.match(r'(\w+)\s*(-\.->|-->)\s*(\|"?(.+?)"?\|)?\s*(\w+)', clean)
        if m:
            a, kind, _, label, b = m.group(1), m.group(2), None, m.group(4) or "", m.group(5)
            is_dotted = (kind == '-.->')
            edges.append((a, b, label, is_dotted))
            for nid in (a, b):
                nodes.setdefault(nid, {"text": nid, "fill": "#D9E2F3",
                                       "stroke": "#4472C4", "color": "#000000"})

    return nodes, edges


# ═══════════════════════════════════════════════════════════════════════════
#  布局计算（树形层级布局）
# ═══════════════════════════════════════════════════════════════════════════

def layout_nodes(nodes: dict, edges: list):
    """
    递归树形布局（自动跳过反馈边，防止循环递归）。

    返回: (positions, back_edges)
        positions: {node_id: (center_x, center_y)} 单位英寸
        back_edges: 因形成环而被跳过的边集合
    """
    # ── 快速检测：若 b 能到达 a，则 a→b 是反馈边 ──
    def _can_reach(src, dst, adj, visited=None):
        if visited is None:
            visited = set()
        if src == dst:
            return True
        visited.add(src)
        for child in adj.get(src, []):
            if child not in visited:
                if _can_reach(child, dst, adj, visited):
                    return True
        return False

    # 逐步构建 DAG，标记反馈边
    dag_adj = {nid: [] for nid in nodes}
    back_edges = set()
    for a, b, label, dotted in edges:
        if _can_reach(b, a, dag_adj):
            back_edges.add((a, b, label, dotted))
        else:
            dag_adj[a].append(b)

    # 建立父子关系
    children = dag_adj
    parents = {nid: [] for nid in nodes}
    for a, bs in children.items():
        for b in bs:
            parents.setdefault(b, []).append(a)

    roots = sorted([nid for nid in nodes if not parents.get(nid)])
    if not roots:
        roots = [list(nodes.keys())[0]]

    positions = {}
    NODE_W, GAP_X, GAP_Y = 1.8, 0.35, 1.1
    x_cursor = [0.0]

    def _layout(nid, y, visited):
        if nid in visited:
            return x_cursor[0]
        visited.add(nid)
        ch = [c for c in children.get(nid, []) if c not in visited]
        if not ch:
            x = x_cursor[0]
            x_cursor[0] += NODE_W + GAP_X
            positions[nid] = (x + NODE_W / 2, y)
            return positions[nid][0]
        cx_list = []
        for c in ch:
            cx_list.append(_layout(c, y - GAP_Y, visited))
        cx = (min(cx_list) + max(cx_list)) / 2 if cx_list else x_cursor[0]
        positions[nid] = (cx, y)
        return cx

    for r in roots:
        _layout(r, 0, set())

    # 未定位的节点放在最后一行
    for nid in nodes:
        if nid not in positions:
            x = x_cursor[0]
            x_cursor[0] += NODE_W + GAP_X
            positions[nid] = (x + NODE_W / 2, 0)

    # 平移至非负
    min_x = min(p[0] for p in positions.values())
    min_y = min(p[1] for p in positions.values())
    ox, oy = 0.3 - min_x, 0.3 - min_y
    return {nid: (x + ox, y + oy) for nid, (x, y) in positions.items()}, back_edges


# ═══════════════════════════════════════════════════════════════════════════
#  Visio COM 生成
# ═══════════════════════════════════════════════════════════════════════════

def hex_to_rgb(hex_color: str) -> str:
    """#1a5276 → 'RGB(26,82,118)'"""
    h = hex_color.lstrip('#')
    if len(h) == 6:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    elif len(h) == 3:
        r, g, b = int(h[0]*2, 16), int(h[1]*2, 16), int(h[2]*2, 16)
    else:
        return "RGB(0,0,0)"
    return f"RGB({r},{g},{b})"


def build_vsdx_shapes(nodes: dict, edges: list, output_path: str):
    """
    使用 Visio COM 创建原生矢量图形 .vsdx。
    """
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        sys.exit("错误: 需要 pywin32。请运行: pip install pywin32")

    positions, back_edges = layout_nodes(nodes, edges)
    if back_edges:
        print(f"  检测到 {len(back_edges)} 条反馈边，将在主连线后绘制")

    pythoncom.CoInitialize()
    visio = win32com.client.Dispatch("Visio.Application")
    visio.Visible = True   # 显示窗口供用户查看和调整

    doc = visio.Documents.Add("")
    page = doc.Pages.Item(1)
    page.Name = "框架图"

    # ── 页面尺寸 ──
    xs = [p[0] for p in positions.values()]
    ys = [p[1] for p in positions.values()]
    pw = max(xs) + 1.0
    ph = max(ys) + 1.0
    page.PageSheet.Cells("PageWidth").Formula = f"{pw:.1f} in"
    page.PageSheet.Cells("PageHeight").Formula = f"{ph:.1f} in"

    # ── 创建节点矩形 ──
    shapes = {}
    NODE_H = 0.5

    for nid, info in nodes.items():
        if nid not in positions:
            continue
        cx, cy = positions[nid]
        text = info.get("text", nid)

        # 根据文本长度估算宽度
        est_w = 1.2 + len(text) * 0.18
        if len(text) > 20:
            # 长文本折行：估算每行18个字符，2行
            lines = max(2, -(-len(text) // 18))  # ceiling division
            est_w = 3.8
            NODE_H_EFF = 0.3 * lines
        else:
            NODE_H_EFF = NODE_H

        x1, y1 = cx - est_w / 2, cy - NODE_H_EFF / 2
        x2, y2 = cx + est_w / 2, cy + NODE_H_EFF / 2

        shape = page.DrawRectangle(x1, y1, x2, y2)
        shape.Text = text
        shape.Name = nid

        fill = info.get("fill", "#D9E2F3")
        stroke = info.get("stroke", "#4472C4")
        color = info.get("color", "#000000")

        shape.Cells("FillForegnd").Formula = hex_to_rgb(fill)
        shape.Cells("LineColor").Formula = hex_to_rgb(stroke)
        shape.Cells("Char.Color").Formula = hex_to_rgb(color)
        shape.Cells("Char.Size").Formula = "10 pt"
        shape.Cells("LineWeight").Formula = "1 pt"
        shape.Cells("Rounding").Formula = "0.05 in"
        # 文本框边距
        shape.Cells("LeftMargin").Formula = "0.08 in"
        shape.Cells("RightMargin").Formula = "0.08 in"
        shape.Cells("TopMargin").Formula = "0.05 in"
        shape.Cells("BottomMargin").Formula = "0.05 in"

        shapes[nid] = shape

    # ── 创建连接线 ──
    for a, b, label, is_dotted in edges:
        if a not in shapes or b not in shapes:
            continue
        try:
            conn = shapes[a].AutoConnect(shapes[b], 0)  # 0 = visAutoConnectDirNone
            if conn:
                if label:
                    conn.Text = label
                    conn.Cells("Char.Size").Formula = "8 pt"
                if is_dotted:
                    conn.Cells("LinePattern").Formula = "2"
                conn.Cells("LineColor").Formula = "RGB(100,100,100)"
                conn.Cells("LineWeight").Formula = "0.75 pt"
        except Exception:
            pass  # AutoConnect 偶尔失败，跳过不影响大局

    # ── 保存 ──
    out_abs = os.path.abspath(output_path)
    doc.SaveAs(out_abs)
    print(f"已保存: {out_abs}")
    print("Visio 窗口保持打开，可直接编辑、调整布局后 Ctrl+S 保存。")


# ═══════════════════════════════════════════════════════════════════════════
#  命令行接口
# ═══════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Mermaid 流程图 → Visio 可编辑矢量图形",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="示例:\n"
               "  python mermaid2visio.py -i flowchart.mmd -o output.vsdx\n"
               "  python mermaid2visio.py -c \"flowchart TD; A-->B\" -o output.vsdx")
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument("-i", "--input", help="Mermaid 源文件（支持含 ```mermaid 代码块的 .md/.mmd）")
    group.add_argument("-c", "--code", help="直接输入 Mermaid 代码")
    parser.add_argument("-o", "--output", required=True, help="输出 .vsdx 文件路径")
    args = parser.parse_args()

    # ── 读取 ──
    if args.input:
        if not os.path.isfile(args.input):
            sys.exit(f"错误: 文件不存在: {args.input}")
        with open(args.input, encoding="utf-8") as f:
            code = f.read()
    else:
        code = args.code

    code = strip_markdown_fence(code)
    if not code:
        sys.exit("错误: 解析后 Mermaid 代码为空")

    # ── 解析 ──
    print("解析 Mermaid 流程图...")
    nodes, edges = parse_mermaid(code)
    print(f"  节点 {len(nodes)} 个, 连线 {len(edges)} 条")

    # ── 输出 ──
    out = args.output if args.output.lower().endswith(".vsdx") else args.output + ".vsdx"
    print("调用 Visio 生成矢量图形...")
    build_vsdx_shapes(nodes, edges, out)
    print("完成!")


if __name__ == "__main__":
    main()
