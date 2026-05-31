"""检查参考 DWG 中孔位相关的尺寸标注格式"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'
pythoncom.CoInitialize()
try:
    acad = win32com.client.GetActiveObject('AutoCAD.Application.25')
except:
    acad = win32com.client.Dispatch('AutoCAD.Application.25')

doc = None
for d in acad.Documents:
    try:
        if d.Name == os.path.basename(ref): doc = d; break
    except: pass
if not doc: doc = acad.Documents.Open(ref, False); time.sleep(2)

ms = doc.ModelSpace

# 收集圆
circles = {}
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbCircle':
            c = ent.Center
            circles[(round(c[0],0), round(c[1],0))] = ent.Radius * 2
    except: pass

# 检查所有标注
print("=== 所有尺寸标注 (y>100 孔位区域) ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if 'Dim' not in ename:
            continue
        # 尝试获取属性
        try:
            # RotatedDimension
            p1 = ent.ExtensionLine1Point
            p2 = ent.ExtensionLine2Point
            tp = ent.TextPosition
            rt = ent.Rotation
            print(f"{ename}: ({p1[0]:.0f},{p1[1]:.0f})→({p2[0]:.0f},{p2[1]:.0f}) text=({tp[0]:.0f},{tp[1]:.0f}) rot={rt:.3f}")
            # 检查端点是否在圆心附近
            for name, p in [("p1", p1), ("p2", p2)]:
                for (cx, cy), dia in circles.items():
                    if abs(p[0]-cx) < 1 and abs(p[1]-cy) < 1:
                        print(f"  -> {name} 命中圆心 ({cx:.0f},{cy:.0f}) dia={dia:.0f}")
        except:
            try:
                # AlignedDimension
                p1 = ent.ExtLine1Point
                p2 = ent.ExtLine2Point
                tp = ent.TextPosition
                print(f"{ename}: ({p1[0]:.0f},{p1[1]:.0f})→({p2[0]:.0f},{p2[1]:.0f}) text=({tp[0]:.0f},{tp[1]:.0f})")
            except Exception as e:
                print(f"{ename}: 无法读取属性 ({e})")
    except: pass

# 检查 QLEADER
print("\n=== 所有 Leader ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbLeader':
            coords = list(ent.Coordinates)
            pts = [(coords[j], coords[j+1]) for j in range(0, len(coords), 3)]
            arrow = pts[0]; end = pts[-1]
            print(f"Leader type={ent.Type}: {len(pts)}点 箭头({arrow[0]:.0f},{arrow[1]:.0f}) 终点({end[0]:.0f},{end[1]:.0f})")
            try:
                ann = ent.Annotation
                if ann:
                    try: print(f"  Annotation.TextString={ann.TextString[:60]}")
                    except: print(f"  Annotation type={ann.EntityName}")
            except: pass
            for (cx, cy), dia in circles.items():
                if abs(arrow[0]-cx) < 1 and abs(arrow[1]-cy) < 1:
                    print(f"  -> 箭头命中圆心 ({cx:.0f},{cy:.0f}) dia={dia:.0f}")
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
