"""检查每个视图区域是否有不应存在的孔位几何"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

path = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側_部件图\21號抽左板.dwg'
pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject('AutoCAD.Application.25')
doc = None
for d in acad.Documents:
    try:
        if d.FullName == path: doc = d; break
    except: pass
if not doc: doc = acad.Documents.Open(path); time.sleep(2)
ms = doc.ModelSpace

LEFT_X1, LEFT_X2 = 15, 742.5
RIGHT_X1, RIGHT_X2 = 742.5, 1470

view_zones = {
    "底视图": ("left", 90, 562.5),
    "顶视图": ("left", 562.5, 1035),
    "右视图": ("right", 90, 326.2),
    "左视图": ("right", 326.2, 562.5),
    "后视图": ("right", 562.5, 798.8),
    "前视图": ("right", 798.8, 1035),
}

expected = {
    "底视图": {"circles": {10}, "desc": "∅10胶粒孔"},
    "顶视图": {"circles": {12}, "desc": "∅12偏心轮孔"},
    "右视图": {"circles": {8}, "desc": "∅8连接杆孔"},
    "左视图": {"circles": set(), "desc": "无"},
    "后视图": {"circles": set(), "desc": "无"},
    "前视图": {"circles": {5}, "desc": "∅5自攻螺丝引孔"},
}

all_ok = True
for view_name, (col, y1, y2) in view_zones.items():
    x1, x2 = (LEFT_X1, LEFT_X2) if col == "left" else (RIGHT_X1, RIGHT_X2)
    circles = {}
    for i in range(ms.Count):
        try:
            ent = ms.Item(i)
            if str(ent.EntityName) == 'AcDbCircle':
                c = ent.Center
                if x1 <= c[0] <= x2 and y1 <= c[1] <= y2:
                    dia = int(round(ent.Radius * 2))
                    circles[dia] = circles.get(dia, 0) + 1
        except: pass

    exp = expected[view_name]
    found_dias = set(circles.keys())
    extra = found_dias - exp["circles"]
    missing = exp["circles"] - found_dias

    if extra or missing:
        all_ok = False
        print(f"❌ {view_name}: 预期{exp['desc']} | 实际{found_dias}")
        if extra: print(f"   多余: {extra}")
        if missing: print(f"   缺少: {missing}")
    else:
        status = f"∅{list(exp['circles'])}" if exp['circles'] else "无"
        print(f"✅ {view_name}: {status} (正确)")

if all_ok:
    print("\n🎉 所有视图孔位分布完全正确！")
doc.Close(False)
pythoncom.CoUninitialize()
