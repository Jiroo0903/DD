"""验证生成的 DWG 标题栏文本格式"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

path = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側_部件图\21號抽左板.dwg'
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

# 重点检查标题栏区域的 MText
print("\n=== 标题栏区域 MText (y < 100) ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) != 'AcDbMText':
            continue
        ip = ent.InsertionPoint
        if ip[1] < 100:
            txt = ent.TextString
            h = ent.Height
            try: ap = ent.AttachmentPoint
            except: ap = '?'
            try: style = ent.StyleName
            except: style = '?'
            print(f"MText: '{txt}'")
            print(f"  Pos=({ip[0]:.1f},{ip[1]:.1f}) H={h:.1f} AttachPt={ap} Style={style}")
            print()
    except Exception as e:
        print(f"ERROR: {e}")

# 检查 BlockReference（图框块）
print("=== BlockReference ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        if str(ent.EntityName) == 'AcDbBlockReference':
            ip = ent.InsertionPoint
            print(f"BlockRef: '{ent.Name}' insert=({ip[0]:.1f},{ip[1]:.1f}) scale=({ent.XScaleFactor:.2f},{ent.YScaleFactor:.2f})")
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
