"""检查 JSON 中圆孔的 3D 法线方向"""
import json

with open(r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側_cad_export.json', 'r', encoding='utf-8') as f:
    data = json.load(f)

comps = data.get('components', {})
for name, geo in comps.items():
    circles = geo.get('circles', [])
    if not circles:
        continue
    print(f'=== {name} ===')
    print(f'  edges={len(geo.get("edges",[]))} circles={len(circles)}')
    for c in circles:
        n = c['normal']
        cx, cy, cz = c['center']
        r = c['radius']
        dia = round(r * 2, 1)
        # 判断面方向
        if abs(n[0]) > 0.9:
            face = "+X" if n[0] > 0 else "-X"
        elif abs(n[1]) > 0.9:
            face = "+Y" if n[1] > 0 else "-Y"
        elif abs(n[2]) > 0.9:
            face = "+Z" if n[2] > 0 else "-Z"
        else:
            face = f"({n[0]:.2f},{n[1]:.2f},{n[2]:.2f})"
        print(f'  D={dia:.0f} at ({cx:.1f},{cy:.1f},{cz:.1f}) normal=({n[0]:.2f},{n[1]:.2f},{n[2]:.2f}) face={face}')
    print()
