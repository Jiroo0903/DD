# encoding: UTF-8
"""Standalone script: read JSON geometry, draw 3-view in AutoCAD with dimensions
Usage: python run_three_view.py <skp_file_path>
"""
import sys, io, os, json, subprocess

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from three_view import (
    project_front_view, project_top_view, project_right_view,
    translate_lines, translate_polys, translate_circles, compute_2d_bounds
)


def process_skp(skp_path):
    skp_path = os.path.abspath(skp_path)
    base_dir = os.path.dirname(skp_path)
    base_name = os.path.splitext(os.path.basename(skp_path))[0]
    json_path = os.path.join(base_dir, f"{base_name}_cad_export.json")
    output_dwg = os.path.join(base_dir, f"{base_name}_三视图.dwg")

    if not os.path.exists(json_path):
        print(f"[ERROR] JSON not found: {json_path}")
        return None

    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    edges = data.get('edges', [])
    faces = data.get('faces', [])
    circles = data.get('circles', [])
    arcs = data.get('arcs', [])
    unit = data.get('unit', '?')
    print(f"\n=== {base_name} ===")
    print(f"Edges: {len(edges)}, Faces: {len(faces)}, Circles: {len(circles)}, Arcs: {len(arcs)}, unit={unit}")

    if not edges and not faces and not circles:
        print("[ERROR] Empty geometry")
        return None

    # --- Project to three views ---
    f_lines, f_polys, f_circles, f_clines = project_front_view(edges, faces, circles, arcs)
    t_lines, t_polys, t_circles, t_clines = project_top_view(edges, faces, circles, arcs)
    r_lines, r_polys, r_circles, r_clines = project_right_view(edges, faces, circles, arcs)

    # Merge circle lines into regular lines for bounds computation and drawing
    all_f_lines = f_lines + f_clines
    all_t_lines = t_lines + t_clines
    all_r_lines = r_lines + r_clines

    # --- Compute bounds (including circles) ---
    f_minx, f_maxx, f_miny, f_maxy = compute_2d_bounds(all_f_lines, f_polys, f_circles)
    t_minx, t_maxx, t_miny, t_maxy = compute_2d_bounds(all_t_lines, t_polys, t_circles)
    r_minx, r_maxx, r_miny, r_maxy = compute_2d_bounds(all_r_lines, r_polys, r_circles)

    f_w, f_h = f_maxx - f_minx, f_maxy - f_miny
    t_w, t_h = t_maxx - t_minx, t_maxy - t_miny
    r_w, r_h = r_maxx - r_minx, r_maxy - r_miny

    # Fixed spacing
    spacing = max(50.0, max(f_h, t_h, r_h) * 0.15)
    print(f"Front: {f_w:.0f}x{f_h:.0f}, Top: {t_w:.0f}x{t_h:.0f}, Right: {r_w:.0f}x{r_h:.0f}, spacing={spacing:.0f}")

    # --- Layout: prevent overlap ---
    # Front view: align to origin, Y range [0, f_h]
    f_dx, f_dy = -f_minx, -f_miny

    # Top view: place its TOP edge 'spacing' below front view's BOTTOM (Y=0)
    # After translation: t_maxy + t_dy = -spacing → t_dy = -t_maxy - spacing
    t_dx = -t_minx
    t_dy = -t_maxy - spacing

    # Right view: align bottom with front view bottom, placed to the right
    r_dx = -r_minx + f_w + spacing
    r_dy = -r_miny

    # Apply translations
    all_f_lines = translate_lines(all_f_lines, f_dx, f_dy)
    f_polys = translate_polys(f_polys, f_dx, f_dy)
    f_circles = translate_circles(f_circles, f_dx, f_dy)

    all_t_lines = translate_lines(all_t_lines, t_dx, t_dy)
    t_polys = translate_polys(t_polys, t_dx, t_dy)
    t_circles = translate_circles(t_circles, t_dx, t_dy)

    all_r_lines = translate_lines(all_r_lines, r_dx, r_dy)
    r_polys = translate_polys(r_polys, r_dx, r_dy)
    r_circles = translate_circles(r_circles, r_dx, r_dy)

    # --- Connect to AutoCAD ---
    import pythoncom, win32com.client, time
    from win32com.client import VARIANT

    pythoncom.CoInitialize()
    acad = None

    for progid in ["AutoCAD.Application.25", "AutoCAD.Application.25.1"]:
        try:
            acad = win32com.client.GetActiveObject(progid)
            print(f"Connected to AutoCAD ({progid})")
            break
        except:
            continue

    if not acad:
        print("Starting AutoCAD...")
        subprocess.Popen([r"E:\03_软件&安装包\AutoCAD 2026\acad.exe"])
        for i in range(60):
            time.sleep(1)
            for progid in ["AutoCAD.Application.25", "AutoCAD.Application.25.1"]:
                try:
                    acad = win32com.client.GetActiveObject(progid)
                    break
                except:
                    continue
            if acad:
                break

    if not acad:
        print("ERROR: Cannot connect to AutoCAD")
        pythoncom.CoUninitialize()
        return None

    time.sleep(3)
    try:
        acad.Visible = True
    except:
        pass
    time.sleep(2)

    print("Creating new document...")
    doc = acad.Documents.Add("acadiso.dwt")
    time.sleep(1)
    ms = doc.ModelSpace
    print("AutoCAD ready")

    # --- Helpers ---
    def pt(x, y, z=0.0):
        return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x, y, z])

    def ensure_layer(name, color):
        try:
            layer = doc.Layers.Item(name)
        except:
            layer = doc.Layers.Add(name)
        layer.Color = color
        return layer

    ensure_layer("VIEW_Front", 7)    # white
    ensure_layer("VIEW_Top", 4)      # cyan
    ensure_layer("VIEW_Right", 3)    # green
    ensure_layer("VIEW_Circle", 5)   # blue for circles
    ensure_layer("VIEW_Dim", 6)      # magenta for dimensions
    ensure_layer("VIEW_Label", 2)    # yellow for labels

    text_h = max(3.0, max(f_h, t_h, r_h) * 0.025)  # proportional text height
    dim_offset = max(25.0, max(f_h, t_h, r_h) * 0.1)  # dimension line offset

    def draw_lines(lines, layer_name):
        doc.ActiveLayer = doc.Layers.Item(layer_name)
        for x1, y1, x2, y2 in lines:
            ms.AddLine(pt(x1, y1), pt(x2, y2))

    def draw_polys(polys, layer_name):
        doc.ActiveLayer = doc.Layers.Item(layer_name)
        for pts in polys:
            if len(pts) >= 2:
                coords = [c for p in pts for c in p]
                pl = ms.AddLightWeightPolyline(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords))
                pl.Closed = True

    def draw_circles(circles_list, layer_name):
        doc.ActiveLayer = doc.Layers.Item(layer_name)
        for cx, cy, r in circles_list:
            if r > 0.01:
                ms.AddCircle(pt(cx, cy), r)

    def add_dimensions(view_x, view_y, view_w, view_h, label_prefix):
        """Add aligned dimensions aligned to actual view boundaries"""
        doc.ActiveLayer = doc.Layers.Item("VIEW_Dim")
        x1, y1 = view_x, view_y          # bottom-left of view
        x2, y2 = view_x + view_w, view_y + view_h  # top-right

        # Horizontal dimension: measure from left to right edge
        dim_h = ms.AddDimAligned(pt(x1, y1), pt(x2, y1), pt((x1 + x2) / 2, y1 - dim_offset))
        # Vertical dimension: measure from bottom to top edge
        dim_v = ms.AddDimAligned(pt(x2, y1), pt(x2, y2), pt(x2 + dim_offset, (y1 + y2) / 2))

        # Size text below horizontal dim
        sz_text = f"{label_prefix}: {view_w:.0f} x {view_h:.0f} mm"
        ms.AddText(sz_text, pt((x1 + x2) / 2, y1 - dim_offset - text_h * 2), text_h * 0.8)

    def add_label(text, x, y):
        doc.ActiveLayer = doc.Layers.Item("VIEW_Label")
        ms.AddText(text, pt(x, y), text_h)

    # ==================== DRAW ====================

    # --- Front view ---
    draw_lines(all_f_lines, "VIEW_Front")
    draw_polys(f_polys, "VIEW_Front")
    draw_circles(f_circles, "VIEW_Circle")
    add_label(f"{base_name} - Front", f_dx + f_w / 2, f_dy + f_h + text_h * 1.5)
    add_dimensions(f_dx, f_dy, f_w, f_h, "Front")

    # --- Top view ---
    draw_lines(all_t_lines, "VIEW_Top")
    draw_polys(t_polys, "VIEW_Top")
    draw_circles(t_circles, "VIEW_Circle")
    add_label(f"{base_name} - Top", t_dx + t_w / 2, t_dy + t_h + text_h * 1.5)
    add_dimensions(t_dx, t_dy, t_w, t_h, "Top")

    # --- Right view ---
    draw_lines(all_r_lines, "VIEW_Right")
    draw_polys(r_polys, "VIEW_Right")
    draw_circles(r_circles, "VIEW_Circle")
    add_label(f"{base_name} - Right", r_dx + r_w / 2, r_dy + r_h + text_h * 1.5)
    add_dimensions(r_dx, r_dy, r_w, r_h, "Right")

    # --- Save ---
    acad.ZoomExtents()
    doc.SaveAs(output_dwg)
    file_size = os.path.getsize(output_dwg)
    print(f"Saved: {output_dwg} ({file_size} bytes)")
    pythoncom.CoUninitialize()
    return output_dwg


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python run_three_view.py <skp_file_path>")
        sys.exit(1)
    process_skp(sys.argv[1])
