# encoding: UTF-8
"""Analyze reference DWG files to extract standard format specs"""
import sys, io, os, json

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import pythoncom, win32com.client
import time

def analyze_dwg(dwg_path, output_json):
    """Open DWG via AutoCAD COM and extract entity/layer data"""
    pythoncom.CoInitialize()

    # Connect to AutoCAD
    acad = None
    for progid in ["AutoCAD.Application.25", "AutoCAD.Application.25.1"]:
        try:
            acad = win32com.client.GetActiveObject(progid)
            break
        except:
            continue

    if not acad:
        import subprocess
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
        print("Cannot connect to AutoCAD")
        pythoncom.CoUninitialize()
        return

    acad.Visible = True
    time.sleep(2)

    print(f"\n{'='*80}")
    print(f"Analyzing: {os.path.basename(dwg_path)}")
    print(f"{'='*80}")

    # Open the DWG
    doc = acad.Documents.Open(dwg_path)
    time.sleep(1)

    result = {}

    # --- Layers ---
    print("\n--- LAYERS ---")
    layers_info = []
    for i in range(doc.Layers.Count):
        layer = doc.Layers.Item(i)
        info = {
            'name': layer.Name,
            'color': layer.Color,
            'linetype': layer.LineType,
            'lineweight': layer.LineWeight,
            'frozen': layer.Freeze,
            'locked': layer.Lock,
            'on': layer.LayerOn,
        }
        layers_info.append(info)
        print(f"  Layer: {layer.Name} | Color={layer.Color} | LT={layer.LineType} | LW={layer.LineWeight}")
    result['layers'] = layers_info

    # --- Block References (for A4 frame) ---
    print("\n--- BLOCKS ---")
    blocks_info = []
    for i in range(doc.Blocks.Count):
        blk = doc.Blocks.Item(i)
        if not blk.Name.startswith('*'):  # skip anonymous blocks
            blocks_info.append({
                'name': blk.Name,
                'origin': [blk.Origin[0], blk.Origin[1]],
                'count': blk.Count
            })
            print(f"  Block: {blk.Name} | Count={blk.Count} | Origin=({blk.Origin[0]:.1f}, {blk.Origin[1]:.1f})")
    result['blocks'] = blocks_info

    # --- Model space entities ---
    ms = doc.ModelSpace
    total = ms.Count
    print(f"\n--- MODEL SPACE ENTITIES (total: {total}) ---")

    entity_types = {
        'AcDbLine': [], 'AcDbPolyline': [], 'AcDbCircle': [], 'AcDbArc': [],
        'AcDbText': [], 'AcDbMText': [], 'AcDbAlignedDimension': [],
        'AcDbRotatedDimension': [], 'AcDbBlockReference': [], 'AcDbHatch': [],
        'other': []
    }

    # Simple counts
    type_counts = {}
    sample_entities = []

    for i in range(total):
        try:
            ent = ms.Item(i)
            ename = ent.EntityName

            # Count
            type_counts[ename] = type_counts.get(ename, 0) + 1

            # Collect key info based on type
            entry = {'type': ename, 'layer': ent.Layer}

            if ename == 'AcDbLine':
                entry['start'] = [round(ent.StartPoint[0], 1), round(ent.StartPoint[1], 1)]
                entry['end'] = [round(ent.EndPoint[0], 1), round(ent.EndPoint[1], 1)]
            elif ename == 'AcDbCircle':
                entry['center'] = [round(ent.Center[0], 1), round(ent.Center[1], 1)]
                entry['radius'] = round(ent.Radius, 1)
            elif ename == 'AcDbText':
                entry['text'] = ent.TextString
                entry['pos'] = [round(ent.InsertionPoint[0], 1), round(ent.InsertionPoint[1], 1)]
                entry['height'] = round(ent.Height, 1)
            elif ename == 'AcDbMText':
                entry['text'] = ent.TextString
                entry['pos'] = [round(ent.InsertionPoint[0], 1), round(ent.InsertionPoint[1], 1)]
                entry['height'] = round(ent.Height, 1)
            elif ename == 'AcDbAlignedDimension':
                entry['ext1'] = [round(ent.ExtLine1Point[0], 1), round(ent.ExtLine1Point[1], 1)]
                entry['ext2'] = [round(ent.ExtLine2Point[0], 1), round(ent.ExtLine2Point[1], 1)]
                entry['text_pos'] = [round(ent.TextPosition[0], 1), round(ent.TextPosition[1], 1)]
                entry['measurement'] = round(ent.Measurement, 1)
                entry['text'] = ent.TextOverride if ent.TextOverride else str(round(ent.Measurement, 1))
            elif ename == 'AcDbRotatedDimension':
                entry['ext1'] = [round(ent.ExtLine1Point[0], 1), round(ent.ExtLine1Point[1], 1)]
                entry['ext2'] = [round(ent.ExtLine2Point[0], 1), round(ent.ExtLine2Point[1], 1)]
                entry['text_pos'] = [round(ent.TextPosition[0], 1), round(ent.TextPosition[1], 1)]
                entry['measurement'] = round(ent.Measurement, 1)
                entry['text'] = ent.TextOverride if ent.TextOverride else str(round(ent.Measurement, 1))
            elif ename == 'AcDbPolyline':
                coords = []
                for c in range(ent.Coordinates):
                    try:
                        coords.append(round(ent.Coordinate(c), 1))
                    except:
                        pass
                if coords:
                    entry['verts'] = coords
                entry['closed'] = ent.Closed

            if len(sample_entities) < 500:
                sample_entities.append(entry)
        except Exception as e:
            pass

    print("\nEntity type counts:")
    for t, c in sorted(type_counts.items(), key=lambda x: -x[1]):
        print(f"  {t}: {c}")

    result['entity_counts'] = type_counts
    result['entities'] = sample_entities

    # --- Bounding box of all entities ---
    all_xs, all_ys = [], []
    for ent in sample_entities:
        if ent['type'] == 'AcDbLine':
            all_xs.extend([ent['start'][0], ent['end'][0]])
            all_ys.extend([ent['start'][1], ent['end'][1]])
        elif ent['type'] == 'AcDbCircle':
            r = ent['radius']
            all_xs.extend([ent['center'][0] - r, ent['center'][0] + r])
            all_ys.extend([ent['center'][1] - r, ent['center'][1] + r])
        elif ent['type'] in ('AcDbText', 'AcDbMText'):
            all_xs.append(ent['pos'][0])
            all_ys.append(ent['pos'][1])

    if all_xs:
        bbox = {
            'x_min': min(all_xs), 'x_max': max(all_xs),
            'y_min': min(all_ys), 'y_max': max(all_ys),
            'width': max(all_xs) - min(all_xs), 'height': max(all_ys) - min(all_ys),
        }
        result['bbox'] = bbox
        print(f"\nBounding box: X=[{bbox['x_min']:.0f}, {bbox['x_max']:.0f}] Y=[{bbox['y_min']:.0f}, {bbox['y_max']:.0f}]")
        print(f"Size: {bbox['width']:.0f} x {bbox['height']:.0f}")

    # --- Text annotations ---
    print("\n--- TEXT ANNOTATIONS ---")
    texts_by_layer = {}
    for ent in sample_entities:
        if ent['type'] in ('AcDbText', 'AcDbMText'):
            layer = ent['layer']
            if layer not in texts_by_layer:
                texts_by_layer[layer] = []
            texts_by_layer[layer].append({
                'text': ent.get('text', ''),
                'pos': ent.get('pos', [0, 0]),
                'height': ent.get('height', 0)
            })

    for layer, texts in sorted(texts_by_layer.items()):
        print(f"\n  Layer '{layer}':")
        for t in texts:
            print(f"    '{t['text']}' at ({t['pos'][0]:.0f}, {t['pos'][1]:.0f}) h={t['height']:.1f}")

    result['texts_by_layer'] = texts_by_layer

    # --- Dimensions summary ---
    print("\n--- DIMENSIONS ---")
    dims_by_layer = {}
    for ent in sample_entities:
        if ent['type'] in ('AcDbAlignedDimension', 'AcDbRotatedDimension'):
            layer = ent['layer']
            if layer not in dims_by_layer:
                dims_by_layer[layer] = []
            dims_by_layer[layer].append({
                'ext1': ent.get('ext1'), 'ext2': ent.get('ext2'),
                'text_pos': ent.get('text_pos'), 'text': ent.get('text', ''),
                'measurement': ent.get('measurement', 0)
            })

    for layer, dims in sorted(dims_by_layer.items()):
        print(f"\n  Layer '{layer}' ({len(dims)} dims):")
        for d in dims[:10]:  # first 10
            print(f"    {d['text']} | ext1=({d['ext1'][0]:.0f},{d['ext1'][1]:.0f}) ext2=({d['ext2'][0]:.0f},{d['ext2'][1]:.0f}) text=({d['text_pos'][0]:.0f},{d['text_pos'][1]:.0f})")
        if len(dims) > 10:
            print(f"    ... and {len(dims)-10} more")

    result['dimensions_by_layer'] = dims_by_layer

    # --- Circles / Holes ---
    print("\n--- CIRCLES (holes) ---")
    circles_by_layer = {}
    for ent in sample_entities:
        if ent['type'] == 'AcDbCircle':
            layer = ent['layer']
            if layer not in circles_by_layer:
                circles_by_layer[layer] = []
            circles_by_layer[layer].append({
                'center': ent.get('center'), 'radius': ent.get('radius')
            })

    for layer, circs in sorted(circles_by_layer.items()):
        print(f"\n  Layer '{layer}' ({len(circs)} circles):")
        rads = set(c['radius'] for c in circs)
        print(f"    Radii: {sorted(rads)}")
        for c in circs[:5]:
            print(f"    Center=({c['center'][0]:.1f}, {c['center'][1]:.1f}) R={c['radius']:.1f}")
        if len(circs) > 5:
            print(f"    ... and {len(circs)-5} more")

    result['circles_by_layer'] = circles_by_layer

    # Save result
    with open(output_json, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False, indent=2, default=str)
    print(f"\nSaved analysis to: {output_json}")

    doc.Close(False)
    pythoncom.CoUninitialize()
    return result


if __name__ == "__main__":
    # Analyze both reference files
    base = r"D:\02_AI项目\03_模型图生成部件图"

    for name in ["⑳抽左側", "㉔掩門"]:
        dwg_path = os.path.join(base, f"{name}.dwg")
        output_json = os.path.join(base, f"{name}_analysis.json")
        if os.path.exists(dwg_path):
            analyze_dwg(dwg_path, output_json)
        else:
            print(f"File not found: {dwg_path}")
