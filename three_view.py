"""
三视图投影引擎
将 3D 几何数据投影到三个正交平面 → 在 AutoCAD 中绘制

坐标系约定（SketchUp 坐标系）：
  X = 宽度方向 (红色轴)
  Y = 深度方向 (绿色轴)
  Z = 高度方向 (蓝色轴)

三视图投影：
  主视图 (前视图): XZ 平面 → CAD (X, Z)   —— 观察者从 -Y 方向看
  俯视图 (上视图): XY 平面 → CAD (X, Y)   —— 观察者从 +Z 方向看
  右视图 (右侧图): YZ 平面 → CAD (-Y, Z)  —— 观察者从 +X 方向看
"""

import math
from typing import List, Tuple

from autocad_bridge import get_acad, AutoCADBridge


def compute_3d_bounds(edges, face_loops, circles=None, arcs=None):
    """计算所有几何体的3D包围盒"""
    xs, ys, zs = [], [], []
    for e in edges:
        xs.extend([e[0], e[3]])
        ys.extend([e[1], e[4]])
        zs.extend([e[2], e[5]])
    for loop in face_loops:
        for v in loop:
            xs.append(v[0]); ys.append(v[1]); zs.append(v[2])
    for c in (circles or []):
        cx, cy, cz = c['center']; r = c['radius']
        xs.extend([cx - r, cx + r])
        ys.extend([cy - r, cy + r])
        zs.extend([cz - r, cz + r])
    for a in (arcs or []):
        cx, cy, cz = a['center']; r = a['radius']
        xs.extend([cx - r, cx + r])
        ys.extend([cy - r, cy + r])
        zs.extend([cz - r, cz + r])
    if not xs:
        return 0, 100, 0, 100, 0, 100
    return min(xs), max(xs), min(ys), max(ys), min(zs), max(zs)


def _is_normal_along(circle, axis, tolerance=0.001):
    """Check if circle normal is along given axis index (0=X, 1=Y, 2=Z)"""
    n = circle['normal']
    return abs(abs(n[axis]) - 1.0) < tolerance


def project_front_view(edges, face_loops, circles=None, arcs=None):
    """
    主视图投影：XZ 平面 → CAD 2D
    Returns: (lines, polys, front_circles, front_lines_from_circles)
    """
    lines = []
    for e in edges:
        lines.append((e[0], e[2], e[3], e[5]))

    polys = []
    for loop in face_loops:
        pts = [(v[0], v[2]) for v in loop]
        clean = [pts[0]]
        for p in pts[1:]:
            if abs(p[0] - clean[-1][0]) > 0.001 or abs(p[1] - clean[-1][1]) > 0.001:
                clean.append(p)
        if len(clean) >= 3:
            polys.append(clean)

    # Circle projections
    front_circles = []  # true circles: (cx_cad, cy_cad, r)
    circle_lines = []   # edge-on circles: (x1,y1,x2,y2)
    for c in (circles or []):
        cx, cy, cz = c['center']; r = c['radius']
        if _is_normal_along(c, 1):  # normal along Y → circle on XZ plane
            front_circles.append((cx, cz, r))
        else:
            # circle edge-on → line(s)
            if _is_normal_along(c, 2):  # XY plane circle → line along X
                circle_lines.append((cx - r, cz, cx + r, cz))
            elif _is_normal_along(c, 0):  # YZ plane circle → line along Z
                circle_lines.append((cx, cz - r, cx, cz + r))

    return lines, polys, front_circles, circle_lines


def project_top_view(edges, face_loops, circles=None, arcs=None):
    """
    俯视图投影：XY 平面 → CAD 2D
    Returns: (lines, polys, top_circles, circle_lines_from_other)
    """
    lines = []
    for e in edges:
        lines.append((e[0], e[1], e[3], e[4]))

    polys = []
    for loop in face_loops:
        pts = [(v[0], v[1]) for v in loop]
        clean = [pts[0]]
        for p in pts[1:]:
            if abs(p[0] - clean[-1][0]) > 0.001 or abs(p[1] - clean[-1][1]) > 0.001:
                clean.append(p)
        if len(clean) >= 3:
            polys.append(clean)

    top_circles = []
    circle_lines = []
    for c in (circles or []):
        cx, cy, cz = c['center']; r = c['radius']
        if _is_normal_along(c, 2):  # normal along Z → circle on XY plane
            top_circles.append((cx, cy, r))
        else:
            if _is_normal_along(c, 1):  # XZ plane circle → line along X
                circle_lines.append((cx - r, cy, cx + r, cy))
            elif _is_normal_along(c, 0):  # YZ plane circle → line along Y
                circle_lines.append((cx, cy - r, cx, cy + r))

    return lines, polys, top_circles, circle_lines


def project_right_view(edges, face_loops, circles=None, arcs=None):
    """
    右视图投影：YZ 平面 → CAD 2D
    CAD中: X = -Y, Y = Z
    Returns: (lines, polys, right_circles, circle_lines)
    """
    lines = []
    for e in edges:
        lines.append((-e[1], e[2], -e[4], e[5]))

    polys = []
    for loop in face_loops:
        pts = [(-v[1], v[2]) for v in loop]
        clean = [pts[0]]
        for p in pts[1:]:
            if abs(p[0] - clean[-1][0]) > 0.001 or abs(p[1] - clean[-1][1]) > 0.001:
                clean.append(p)
        if len(clean) >= 3:
            polys.append(clean)

    right_circles = []  # (cx_cad, cy_cad, r) where cx = -cy, cy = cz
    circle_lines = []
    for c in (circles or []):
        cx, cy, cz = c['center']; r = c['radius']
        if _is_normal_along(c, 0):  # normal along X → circle on YZ plane
            right_circles.append((-cy, cz, r))
        else:
            if _is_normal_along(c, 2):  # XY plane circle → line along Y
                circle_lines.append((-cy - r, cz, -cy + r, cz))
            elif _is_normal_along(c, 1):  # XZ plane circle → line along Z
                circle_lines.append((-cy, cz - r, -cy, cz + r))

    return lines, polys, right_circles, circle_lines


def translate_lines(lines, dx, dy):
    return [(x1 + dx, y1 + dy, x2 + dx, y2 + dy) for x1, y1, x2, y2 in lines]


def translate_polys(polys, dx, dy):
    return [[(x + dx, y + dy) for x, y in pts] for pts in polys]


def translate_circles(circles, dx, dy):
    """Translate circle data: (cx, cy, r) → (cx+dx, cy+dy, r)"""
    return [(cx + dx, cy + dy, r) for cx, cy, r in circles]


def compute_2d_bounds(lines, polys, circles=None):
    """计算 2D 图形的包围盒（含圆形）"""
    xs, ys = [], []
    for x1, y1, x2, y2 in lines:
        xs.extend([x1, x2]); ys.extend([y1, y2])
    for pts in polys:
        for x, y in pts:
            xs.append(x); ys.append(y)
    for cx, cy, r in (circles or []):
        xs.extend([cx - r, cx + r])
        ys.extend([cy - r, cy + r])
    if not xs:
        return 0, 100, 0, 100
    return min(xs), max(xs), min(ys), max(ys)


def draw_three_views(skp_path: str, output_dwg: str = None):
    """
    主入口：读取 SketchUp 导出 JSON → 投影 → 绘制 AutoCAD 三视图

    Args:
        skp_path: .skp 源文件路径（用于定位 JSON）
        output_dwg: 输出 DWG 路径，默认与 .skp 同目录同名
    """
    import os
    from sketchup_reader import export_geometry, read_geometry

    # Step 1: 导出几何
    json_path = os.path.join(
        os.path.dirname(os.path.abspath(skp_path)),
        f"{os.path.splitext(os.path.basename(skp_path))[0]}_cad_export.json"
    )

    if not os.path.exists(json_path):
        json_path = export_geometry(skp_path)
        if not json_path:
            print("[ERROR] 无法从 SketchUp 导出几何数据")
            return None

    # Step 2: 读取几何
    edges, faces = read_geometry(json_path)

    if not edges and not faces:
        print("[ERROR] 模型中无几何数据")
        return None

    # Step 3: 投影
    f_lines, f_polys = project_front_view(edges, faces)
    t_lines, t_polys = project_top_view(edges, faces)
    r_lines, r_polys = project_right_view(edges, faces)

    # Step 4: 计算各视图尺寸和布局
    f_minx, f_maxx, f_miny, f_maxy = compute_2d_bounds(f_lines, f_polys)
    t_minx, t_maxx, t_miny, t_maxy = compute_2d_bounds(t_lines, t_polys)
    r_minx, r_maxx, r_miny, r_maxy = compute_2d_bounds(r_lines, r_polys)

    f_w = f_maxx - f_minx
    f_h = f_maxy - f_miny
    t_w = t_maxx - t_minx
    t_h = t_maxy - t_miny
    r_w = r_maxx - r_minx
    r_h = r_maxy - r_miny

    spacing = max(50.0, min(f_w, f_h) * 0.3)

    # 布局定位（以主视图原点为基准）
    # 主视图: 原点在 (0, 0)
    f_dx = -f_minx
    f_dy = -f_miny

    # 俯视图: 在主视图下方
    t_dx = -t_minx
    t_dy = -t_miny - f_h - spacing

    # 右视图: 在主视图右侧
    r_dx = -r_minx + f_w + spacing
    r_dy = -r_miny

    # 平移各视图
    f_lines = translate_lines(f_lines, f_dx, f_dy)
    f_polys = translate_polys(f_polys, f_dx, f_dy)
    t_lines = translate_lines(t_lines, t_dx, t_dy)
    t_polys = translate_polys(t_polys, t_dx, t_dy)
    r_lines = translate_lines(r_lines, r_dx, r_dy)
    r_polys = translate_polys(r_polys, r_dx, r_dy)

    # Step 5: 连接 AutoCAD 并绘制
    acad = get_acad()
    if not acad:
        print("[ERROR] 无法连接 AutoCAD")
        return None

    # 创建新图形
    acad.new_drawing("acadiso.dwt")

    # 创建图层
    acad.add_layer("VIEW_Front", color=7)   # 白色
    acad.add_layer("VIEW_Top", color=4)     # 青色
    acad.add_layer("VIEW_Right", color=3)   # 绿色
    acad.add_layer("VIEW_Label", color=2)   # 黄色（标签）
    acad.add_layer("VIEW_Hidden", color=8)  # 灰色（虚线/隐藏线）

    # --- 绘制主视图 ---
    acad.set_layer("VIEW_Front")
    for x1, y1, x2, y2 in f_lines:
        acad.add_line(x1, y1, x2, y2)
    for pts in f_polys:
        if len(pts) >= 2:
            acad.add_polyline(pts)

    acad.set_layer("VIEW_Label")
    label_y = f_dy + f_h + 10
    acad.add_text((f_dx + f_minx + f_maxx) / 2 - f_minx, label_y, "主视图 (Front)", 5.0)

    # --- 绘制俯视图 ---
    acad.set_layer("VIEW_Top")
    for x1, y1, x2, y2 in t_lines:
        acad.add_line(x1, y1, x2, y2)
    for pts in t_polys:
        if len(pts) >= 2:
            acad.add_polyline(pts)

    acad.set_layer("VIEW_Label")
    label_y = t_dy + t_h + 10
    acad.add_text((t_dx + t_minx + t_maxx) / 2 - t_minx, label_y, "俯视图 (Top)", 5.0)

    # --- 绘制右视图 ---
    acad.set_layer("VIEW_Right")
    for x1, y1, x2, y2 in r_lines:
        acad.add_line(x1, y1, x2, y2)
    for pts in r_polys:
        if len(pts) >= 2:
            acad.add_polyline(pts)

    acad.set_layer("VIEW_Label")
    label_y = r_dy + r_h + 10
    acad.add_text((r_dx + r_minx + r_maxx) / 2 - r_minx, label_y, "右视图 (Right)", 5.0)

    # Step 6: 保存 DWG
    if output_dwg is None:
        output_dwg = os.path.join(
            os.path.dirname(os.path.abspath(skp_path)),
            f"{os.path.splitext(os.path.basename(skp_path))[0]}_三视图.dwg"
        )

    # 确保目录存在
    os.makedirs(os.path.dirname(output_dwg), exist_ok=True)

    acad.zoom_extents()
    acad.save(output_dwg)
    print(f"[OK] 三视图已保存到: {output_dwg}")

    return output_dwg


if __name__ == "__main__":
    import sys
    skp_file = sys.argv[1] if len(sys.argv) > 1 else r"D:\02_AI项目\01_First_CC\测试11.skp"
    draw_three_views(skp_file)
