"""Check items 20-27 in block '部件图图框'"""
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

blk = doc.Blocks.Item('部件图图框')
print('Block count:', blk.Count)

for j in range(blk.Count):
    try:
        ent = blk.Item(j)
        ename = str(ent.EntityName)
        if ename == 'AcDbText':
            print('[%d] Text: "%s" at (%.1f,%.1f) h=%.1f' % (j, ent.TextString, ent.TextPosition[0], ent.TextPosition[1], ent.Height))
        elif ename == 'AcDbMText':
            print('[%d] MText: "%s" at (%.1f,%.1f) h=%.1f' % (j, ent.TextString, ent.InsertionPoint[0], ent.InsertionPoint[1], ent.Height))
        elif ename == 'AcDbPolyline':
            print('[%d] PLine: verts=%d closed=%s' % (j, ent.NumberOfVertices, ent.Closed))
        elif ename == 'AcDbLine':
            s = ent.StartPoint; e = ent.EndPoint
            print('[%d] Line: (%.1f,%.1f)->(%.1f,%.1f)' % (j, s[0], s[1], e[0], e[1]))
        elif ename == 'AcDbPoint':
            print('[%d] Point' % j)
        elif ename == 'AcDbAttributeDefinition':
            print('[%d] AttrDef: tag="%s" prompt="%s" default="%s"' % (j, ent.TagString, ent.PromptString, ent.TextString))
        else:
            print('[%d] %s' % (j, ename))
    except Exception as e:
        print('[%d] ERROR: %s' % (j, e))

doc.Close(False)
pythoncom.CoUninitialize()
