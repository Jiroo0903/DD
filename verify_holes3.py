"""验证各视图孔位 - 正确的x/y区域检查"""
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

# 图框块参数 (scale=1.0)
LEFT_X1, LEFT_X2 = 15, 742.5    # 左列 x 范围
RIGHT_X1, RIGHT_X2 = 742.5, 1470  # 右列 x 范围

# 视图区域 (y 范围)
view_zones = {
    "底视图":  ("left",  90, 562.5),
    "顶视图":  ("left",  562.5, 1035),
    "右视图":  ("right", 90, 326.2),
    "左视图":  ("right", 326.2, 562.5),
    "后视图":  ("right", 562.5, 798.8),
    "前视图":  ("right", 798.8, 1035),
}

for view_name, (col, y1, y2) in view_zones.items():
    x1, x2 = (LEFT_X1, LEFT_X2) if col == "left" else (RIGHT_X1, RIGHT_X2)
    circles = []
    for i in range(ms.Count):
        try:
            ent = ms.Item(i)
            if str(ent.EntityName) == 'AcDbCircle':
                c = ent.Center
                if x1 <= c[0] <= x2 and y1 <= c[1] <= y2:
                    circles.append((c[0], c[1], round(ent.Radius * 2, 1)))
        except: pass

    if circles:
        by_dia = {}
        for cx, cy, dia in circles:
            by_dia.setdefault(dia, []).append((cx, cy))
        for dia in sorted(by_dia.keys()):
            desc_map = {12: "偏心轮孔", 10: "胶粒孔", 8: "连接杆孔", 5: "自攻螺丝引孔"}
            desc = desc_map.get(int(dia), "?")
            pos_list = by_dia[dia]
            print(f"  {view_name}: Ø{dia:.0f} {desc} ×{len(pos_list)} {pos_list}")
    else:
        print(f"  {view_name}: (无圆孔)")

# 检查MText孔位标注位置
print("\n=== 孔位标注 (按位置) ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbMText':
            ip = ent.InsertionPoint
            if ip[1] >= 90:
                txt = ent.TextString
                # 判断在哪个区域
                col = "左" if LEFT_X1 <= ip[0] <= LEFT_X2 else "右" if RIGHT_X1 <= ip[0] <= RIGHT_X2 else "?"
                print(f"  [{col}列 y={ip[1]:.0f}] {txt[:80]}")
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
