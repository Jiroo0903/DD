"""Analyze title block MText details in reference DWG"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'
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

# Also check the block reference position
print("=== BLOCK REFERENCES ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbBlockReference':
            ip = ent.InsertionPoint
            print("BlockRef '%s': insert=(%.4f, %.4f) scale=(%.4f,%.4f)" % (
                ent.Name, ip[0], ip[1], ent.XScaleFactor, ent.YScaleFactor))
    except: pass

# Title block area in model: y=121.9~196.9 (TITLE_BOTTOM~TITLE_TOP)
print("\n=== MText IN TITLE AREA (y=100~210) ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) != 'AcDbMText':
            continue
        ip = ent.InsertionPoint
        if 100 < ip[1] < 220:
            txt = str(ent.TextString)
            h = ent.Height
            # Get attachment point
            try:
                ap = ent.AttachmentPoint
            except:
                ap = '?'
            # Get column/row info if available
            try:
                col = ent.ColumnType
            except:
                col = '?'
            print("MText: '%s'" % txt[:60])
            print("  Pos=(%.2f,%.2f) H=%.1f AttachPt=%s ColType=%s" % (ip[0], ip[1], h, ap, col))
            # Check layer
            try:
                print("  Layer=%s" % ent.Layer)
            except: pass
            print()
    except Exception as e:
        print("ERROR: %s" % e)

# Check text style and alignment of part name specifically
print("=== PART NAME MText DETAILS ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) != 'AcDbMText':
            continue
        txt = str(ent.TextString)
        if '抽左' in txt or '抽' in txt:
            ip = ent.InsertionPoint
            h = ent.Height
            print("Part name: '%s'" % txt)
            print("  Pos=(%.4f,%.4f) H=%.1f" % (ip[0], ip[1], h))
            try: print("  AttachPt=%s" % ent.AttachmentPoint)
            except: pass
            try: print("  Width=%s" % ent.Width)
            except: pass
            try: print("  StyleName=%s" % ent.StyleName)
            except: pass
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
