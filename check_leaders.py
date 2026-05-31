"""检查参考 DWG 中的 Leader/QLEADER 样式"""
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
print(f"总实体: {ms.Count}")

# 查找 Leader 和相关标注
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbLeader':
            # 检查 leader 属性
            try:
                coords = ent.Coordinates
                print(f"Leader: coords={list(coords)}, type={ent.Type}")
                try: print(f"  ArrowHead={ent.ArrowHeadType}")
                except: pass
                try: print(f"  Annotation={ent.Annotation}")
                except: pass
            except Exception as e:
                print(f"Leader: ERROR {e}")
        elif ename == 'AcDbMLeader':
            print(f"MLeader found!")
            try:
                print(f"  ContentType={ent.ContentType}")
            except: pass
        elif ename == 'AcDbRotatedDimension':
            c = ent.ExtensionLine1Point if False else None
    except: pass

# 也检查 DimAligned 关联的孔位
print("\n=== 孔位相关标注 (模型空间 y=90~1100) ===")
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbRotatedDimension':
            # 检查是否在标题栏上方区域
            try:
                tp = ent.TextPosition
                if tp[1] > 100:
                    p1 = ent.ExtensionLine1Point
                    p2 = ent.ExtensionLine2Point
                    print(f"Dim: ({p1[0]:.0f},{p1[1]:.0f})→({p2[0]:.0f},{p2[1]:.0f}) text=({tp[0]:.0f},{tp[1]:.0f})")
            except: pass
    except: pass

doc.Close(False)
pythoncom.CoUninitialize()
