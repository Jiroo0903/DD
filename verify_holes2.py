"""验证各视图的孔位分布"""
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
print(f"总实体: {ms.Count}")

# 获取图框布局参数
BLK_Y_MIN = 15; BLK_MID_Y = 562.5; BLK_Y_MAX = 1035
BLK_X_MIN = 15; BLK_COL_SEP = 742.5; BLK_X_MAX = 1470
bs = 1.0  # block scale

# 视图区域定义 (模型空间y坐标)
# 右列行分隔: row1_bot=90, row12_sep=326.2, row23_sep=562.5, row34_sep=798.8, row4_top=1035
view_zones = {
    "底视图":  (90, 562.5, "left"),
    "顶视图":  (562.5, 1035, "left"),
    "右视图":  (90, 326.2, "right"),
    "左视图":  (326.2, 562.5, "right"),
    "后视图":  (562.5, 798.8, "right"),
    "前视图":  (798.8, 1035, "right"),
}

# 统计每个区域的圆
for view_name, (y1, y2, col) in view_zones.items():
    circles = []
    for i in range(ms.Count):
        try:
            ent = ms.Item(i)
            if str(ent.EntityName) == 'AcDbCircle':
                c = ent.Center
                if y1 <= c[1] <= y2:
                    circles.append((c[0], c[1], ent.Radius))
        except: pass

    if circles:
        by_dia = {}
        for cx, cy, r in circles:
            dia = round(r * 2, 1)
            by_dia.setdefault(dia, []).append(f"({cx:.0f},{cy:.0f})")
        for dia, positions in sorted(by_dia.items()):
            desc_map = {12: "偏心轮孔", 10: "胶粒孔", 8: "连接杆孔", 5: "自攻螺丝引孔"}
            desc = desc_map.get(int(dia), "?")
            print(f"  {view_name}: ∅{dia:.0f} {desc} ×{len(positions)} {positions[:3]}...")
    else:
        print(f"  {view_name}: (无圆孔)")

# 统计所有MText（孔位标注）
print("\n=== 孔位标注 MText ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbMText' and ent.InsertionPoint[1] >= 90:
            txt = ent.TextString
            ip = ent.InsertionPoint
            if '%%C' in txt or '\\P' in txt:
                print(f"  [{ip[1]:.0f}] {txt[:80]}")
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
