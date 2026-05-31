"""验证孔位可见性过滤 — 检查各视图的圆孔"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

path = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側_部件图\21號抽左板_锁件.dwg'
if not os.path.exists(path):
    print(f"文件不存在: {path}")
    sys.exit(1)

pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject('AutoCAD.Application.25')

doc = None
for d in acad.Documents:
    try:
        if d.FullName == path:
            doc = d; break
    except: pass
if not doc:
    doc = acad.Documents.Open(path)
    time.sleep(2)

ms = doc.ModelSpace
print(f"ModelSpace 实体数: {ms.Count}")

# 找图框块位置
block_ip = None
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbBlockReference' and ent.Name == '部件图图框':
            block_ip = ent.InsertionPoint
            print(f"图框块插入点: ({block_ip[0]:.1f}, {block_ip[1]:.1f})")
            break
    except: pass

# 分类统计
circles_by_y = {}
lines = 0
mtexts = []
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbCircle':
            c = ent.Center
            r = ent.Radius
            y_zone = "title" if c[1] < 100 else "views"
            circles_by_y.setdefault(y_zone, []).append((c[0], c[1], r))
        elif ename == 'AcDbLine':
            lines += 1
        elif ename == 'AcDbMText':
            ip = ent.InsertionPoint
            if ip[1] < 100:
                mtexts.append(f"  Title: '{ent.TextString}' at ({ip[0]:.1f},{ip[1]:.1f}) h={ent.Height:.0f}")
    except: pass

print(f"\n线条: {lines}")
print(f"圆孔总数: {sum(len(v) for v in circles_by_y.values())}")
for zone, circles in circles_by_y.items():
    print(f"  {zone}: {len(circles)} 个圆")
    for cx, cy, r in sorted(circles, key=lambda x: x[1]):
        dia = round(r * 2, 1)
        print(f"    ({cx:.1f}, {cy:.1f}) r={r:.1f} ∅{dia:.0f}")

print(f"\n标题栏 MText ({len(mtexts)}):")
for mt in mtexts:
    print(mt)

doc.Close(False)
pythoncom.CoUninitialize()
