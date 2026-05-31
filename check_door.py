"""Check door reference DWG"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\㉔掩門.dwg'
pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject('AutoCAD.Application.25')

doc = None
for d in acad.Documents:
    try:
        if d.Name == os.path.basename(ref):
            doc = d; break
    except: pass
if not doc:
    doc = acad.Documents.Open(ref, False)
    time.sleep(2)

ms = doc.ModelSpace
print("ModelSpace count:", ms.Count)

for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbBlockReference':
            ip = ent.InsertionPoint
            print("BlockRef: name=%s insert=(%.1f,%.1f) scale=(%.4f,%.4f)" % (
                ent.Name, ip[0], ip[1], ent.XScaleFactor, ent.YScaleFactor))
    except:
        pass

print()
for i in range(doc.Blocks.Count):
    blk = doc.Blocks.Item(i)
    name = blk.Name
    if name.startswith('*') or name.startswith('_'):
        continue
    try:
        xs, ys = [], []
        for j in range(blk.Count):
            try:
                e = blk.Item(j)
                if str(e.EntityName) == 'AcDbLine':
                    s = e.StartPoint; e2 = e.EndPoint
                    xs.extend([s[0], e2[0]])
                    ys.extend([s[1], e2[1]])
            except:
                pass
        if xs:
            print("Block '%s': count=%d bbox=(%.0f,%.0f)-(%.0f,%.0f) w=%.0f h=%.0f" % (
                name, blk.Count, min(xs), min(ys), max(xs), max(ys),
                max(xs)-min(xs), max(ys)-min(ys)))
        else:
            print("Block '%s': count=%d (no lines)" % (name, blk.Count))
    except Exception as e:
        print("Block '%s': ERROR %s" % (name, e))

doc.Close(False)
pythoncom.CoUninitialize()
