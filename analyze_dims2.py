"""分析孔位距边标注 — 仅查看前几个尺寸"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'
pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject("AutoCAD.Application.25")

doc = None
for d in acad.Documents:
    try:
        if d.Name == os.path.basename(ref):
            doc = d
            break
    except: pass
if not doc:
    doc = acad.Documents.Open(ref, False)
    time.sleep(2)

ms = doc.ModelSpace
count = ms.Count
print(f"ModelSpace entities: {count}")

# List ALL dimensions with positions
print("\n=== ALL DIMENSIONS ===")
for i in range(count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if 'Dimension' not in ename:
            continue

        layer = ""
        try: layer = str(ent.Layer)
        except: pass

        meas = 0
        try: meas = round(ent.Measurement, 2)
        except: pass

        to = ""
        try: to = str(ent.TextOverride) if ent.TextOverride else ""
        except: pass

        tp = None
        try:
            p = ent.TextPosition
            tp = f"({p[0]:.1f},{p[1]:.1f})"
        except: pass

        ext1 = ext2 = dlp = ""
        if ename == 'AcDbRotatedDimension':
            try:
                e1 = ent.ExtLine1Point
                ext1 = f"({e1[0]:.1f},{e1[1]:.1f})"
            except: pass
            try:
                e2 = ent.ExtLine2Point
                ext2 = f"({e2[0]:.1f},{e2[1]:.1f})"
            except: pass
            try:
                d = ent.DimLinePoint
                dlp = f"({d[0]:.1f},{d[1]:.1f})"
            except: pass

        print(f"[{i}] {ename} layer={layer} meas={meas:.1f} override='{to}'")
        print(f"    text={tp} ext1={ext1} ext2={ext2} dimline={dlp}")
    except Exception as e:
        print(f"[{i}] ERROR: {e}")

doc.Close(False)
pythoncom.CoUninitialize()
