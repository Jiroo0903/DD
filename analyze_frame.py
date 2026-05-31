"""深度分析参考 DWG 的图框块、插入方式、布局参数、孔位标注"""
import sys, io, os, time, json
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'

pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject("AutoCAD.Application.25")

# Check if already open
doc = None
for d in acad.Documents:
    try:
        if d.FullName == ref or d.Name == os.path.basename(ref):
            doc = d
            print(f"Using already-open: {doc.Name}")
            break
    except:
        pass
if not doc:
    doc = acad.Documents.Open(ref, False)
    time.sleep(2)
    print(f"Opened: {doc.Name}")

ms = doc.ModelSpace

print("\n" + "=" * 60)
print("1. MODEL SPACE BLOCK REFERENCES (插入的块引用)")
print("=" * 60)
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbBlockReference':
            name = ent.Name
            ip = ent.InsertionPoint
            sx, sy, sz = ent.XScaleFactor, ent.YScaleFactor, ent.ZScaleFactor
            rot = ent.Rotation
            print(f"  BlockRef: '{name}' insert=({ip[0]:.1f},{ip[1]:.1f}) "
                  f"scale=({sx:.4f},{sy:.4f},{sz:.4f}) rot={rot:.4f}")
    except Exception as e:
        pass

print("\n" + "=" * 60)
print("2. ALL BLOCK DEFINITIONS (块定义详情)")
print("=" * 60)
for i in range(doc.Blocks.Count):
    blk = doc.Blocks.Item(i)
    name = blk.Name
    if name.startswith('*') or name.startswith('_'):
        continue
    try:
        ox, oy, oz = blk.Origin[0], blk.Origin[1], blk.Origin[2]
        cnt = blk.Count
        print(f"\n  Block: '{name}' count={cnt} origin=({ox:.1f},{oy:.1f},{oz:.1f})")
        # Count entity types
        types = {}
        lines = []
        texts = []
        mtexts = []
        polylines = []
        brefs = []
        for j in range(cnt):
            try:
                ent = blk.Item(j)
                ename = str(ent.EntityName)
                types[ename] = types.get(ename, 0) + 1

                if ename == 'AcDbLine':
                    s = ent.StartPoint; e = ent.EndPoint
                    lines.append((s[0], s[1], e[0], e[1]))
                    print(f"    Line: ({s[0]:.1f},{s[1]:.1f}) → ({e[0]:.1f},{e[1]:.1f})")
                elif ename == 'AcDbText':
                    txt = ent.TextString
                    pos = ent.TextPosition
                    h = ent.Height
                    texts.append((txt, pos[0], pos[1], h))
                    print(f"    Text: '{txt}' at ({pos[0]:.1f},{pos[1]:.1f}) h={h:.1f}")
                elif ename == 'AcDbMText':
                    txt = ent.TextString
                    pos = ent.InsertionPoint
                    h = ent.Height
                    mtexts.append((txt, pos[0], pos[1], h))
                    print(f"    MText: '{txt[:60]}' at ({pos[0]:.1f},{pos[1]:.1f}) h={h:.1f}")
                elif ename == 'AcDbPolyline':
                    pts = []
                    for k in range(ent.NumberOfVertices):
                        try:
                            v = ent.Coordinate(k)
                            pts.append((v[0], v[1]))
                        except:
                            pass
                    polylines.append(pts)
                    print(f"    PLine: {len(pts)} verts, closed={ent.Closed}")
                elif ename == 'AcDbBlockReference':
                    brefs.append((ent.Name, ent.InsertionPoint[0], ent.InsertionPoint[1]))
                    print(f"    BlockRef: '{ent.Name}' at ({ent.InsertionPoint[0]:.1f},{ent.InsertionPoint[1]:.1f})")
                elif ename == 'AcDbAttributeDefinition':
                    print(f"    AttrDef: tag='{ent.TagString}' prompt='{ent.PromptString}' default='{ent.TextString}'")
            except Exception as e:
                print(f"    Item[{j}] ERROR: {e}")

        print(f"  Entity types: {types}")
        # BBox
        if lines or polylines:
            xs, ys = [], []
            for x1,y1,x2,y2 in lines:
                xs.extend([x1,x2]); ys.extend([y1,y2])
            if xs:
                print(f"  BBox: x=[{min(xs):.1f},{max(xs):.1f}] y=[{min(ys):.1f},{max(ys):.1f}] "
                      f"w={max(xs)-min(xs):.1f} h={max(ys)-min(ys):.1f}")
    except Exception as e:
        print(f"  Block '{name}' ERROR: {e}")

print("\n" + "=" * 60)
print("3. HOLE POSITION DIMENSIONS (孔位尺寸标注)")
print("=" * 60)
# Look for RotatedDimensions in model space that reference hole positions
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if 'Dimension' in ename:
            print(f"\n  [{i}] {ename}")
            try:
                print(f"    Layer: {ent.Layer}")
            except: pass
            try:
                print(f"    Measurement: {ent.Measurement:.2f}")
            except: pass
            try:
                print(f"    TextOverride: {ent.TextOverride}")
            except: pass
            try:
                tp = ent.TextPosition
                print(f"    TextPosition: ({tp[0]:.2f},{tp[1]:.2f})")
            except: pass
            if ename == 'AcDbRotatedDimension':
                try:
                    e1 = ent.ExtLine1Point
                    print(f"    ExtLine1: ({e1[0]:.2f},{e1[1]:.2f})")
                except: pass
                try:
                    e2 = ent.ExtLine2Point
                    print(f"    ExtLine2: ({e2[0]:.2f},{e2[1]:.2f})")
                except: pass
                try:
                    dlp = ent.DimLinePoint
                    print(f"    DimLinePoint: ({dlp[0]:.2f},{dlp[1]:.2f})")
                except: pass
                try:
                    print(f"    Rotation: {ent.Rotation:.4f}")
                except: pass
            elif ename == 'AcDbDiametricDimension':
                try:
                    cp = ent.TextPosition
                    print(f"    TextPos: ({cp[0]:.2f},{cp[1]:.2f})")
                except: pass
                try:
                    cp2 = ent.ChordPoint
                    print(f"    ChordPoint: ({cp2[0]:.2f},{cp2[1]:.2f})")
                except: pass
                try:
                    fp = ent.FarChordPoint
                    print(f"    FarChordPoint: ({fp[0]:.2f},{fp[1]:.2f})")
                except: pass
    except Exception as e:
        pass

print("\n" + "=" * 60)
print("4. LEADER DETAILS (引线详情)")
print("=" * 60)
for i in range(ms.Count):
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
        if ename == 'AcDbLeader':
            print(f"\n  [{i}] AcDbLeader")
            try:
                print(f"    Layer: {ent.Layer}")
            except: pass
            try:
                print(f"    Coordinates: {ent.Coordinates}")
            except: pass
            try:
                print(f"    Annotation: {ent.Annotation}")
            except: pass
            try:
                print(f"    Type: {ent.Type}")
            except: pass
    except Exception as e:
        pass

doc.Close(False)
pythoncom.CoUninitialize()
print("\nDone.")
