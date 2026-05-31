"""Extract text styles, dim styles, and frame from reference DWG"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

ref = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'

pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject("AutoCAD.Application.25")
print("Connected to AutoCAD")

# Check if ref file is already open
doc = None
for d in acad.Documents:
    try:
        if d.FullName == ref or d.Name == os.path.basename(ref):
            doc = d
            print(f"Using already-open document: {doc.Name}")
            break
    except:
        pass

if not doc:
    # Wait for document to fully load
    for attempt in range(15):
        try:
            doc = acad.Documents.Open(ref, False)  # ReadOnly=False
            print(f"Opened: {doc.Name}")
            break
        except Exception as e:
            print(f"Open attempt {attempt}: {e}")
            time.sleep(2)

if not doc:
    doc = acad.ActiveDocument
    print("Fallback to ActiveDocument")

print(f"Document: {doc.Name if doc else 'N/A'}")

for attempt in range(15):
    try:
        _ = doc.TextStyles.Count
        print("Document ready!")
        break
    except Exception as e:
        print(f"Waiting for doc... attempt {attempt}: {e}")
        time.sleep(2)

print("=" * 60)
print("TEXT STYLES")
print("=" * 60)
for i in range(doc.TextStyles.Count):
    ts = doc.TextStyles.Item(i)
    try:
        name = ts.Name
        font = ts.FontFile
        height = ts.Height
        width = ts.Width
        oblique = ts.ObliqueAngle
        print(f"  [{i}] name='{name}' font='{font}' height={height} width={width} oblique={oblique}")
    except Exception as e:
        print(f"  [{i}] ERROR: {e}")

print()
print("=" * 60)
print("DIMENSION STYLES")
print("=" * 60)
for i in range(doc.DimStyles.Count):
    ds = doc.DimStyles.Item(i)
    try:
        name = ds.Name
        print(f"  [{i}] name='{name}'")
        # Try to get key properties
        for prop in ['ArrowheadSize','TextHeight','TextStyle','ScaleFactor',
                     'DimScale','ExtensionLineExtend','ExtensionLineOffset',
                     'DimensionLineExtend']:
            try:
                val = getattr(ds, prop, 'N/A')
                print(f"       {prop} = {val}")
            except:
                pass
    except Exception as e:
        print(f"  [{i}] ERROR: {e}")

print()
print("=" * 60)
print("LAYERS with details")
print("=" * 60)
for i in range(doc.Layers.Count):
    layer = doc.Layers.Item(i)
    try:
        print(f"  name='{layer.Name}' color={layer.Color} lw={layer.LineWeight} "
              f"frozen={layer.Freeze} locked={layer.Lock} on={layer.LayerOn} "
              f"lt='{layer.LineType}' plot={layer.Plottable}")
    except Exception as e:
        print(f"  [{i}] ERROR: {e}")

print()
print("=" * 60)
print("LAYOUTS / PAPER SPACE")
print("=" * 60)
for i in range(doc.Layouts.Count):
    layout = doc.Layouts.Item(i)
    try:
        print(f"  [{i}] name='{layout.Name}'")
        try:
            print(f"       CanonicalMediaName='{layout.CanonicalMediaName}'")
        except:
            pass
        try:
            print(f"       PaperUnits={layout.PaperUnits}")
        except:
            pass
        try:
            # Get viewport scale
            for j in range(layout.Block.Count):
                ent = layout.Block.Item(j)
                if str(ent.EntityName) == 'AcDbViewport':
                    try:
                        print(f"       Viewport: CustomScale={ent.CustomScale} StdScale={ent.StandardScale}")
                    except:
                        pass
        except:
            pass
    except Exception as e:
        print(f"  [{i}] ERROR: {e}")

print()
print("=" * 60)
print("BLOCK REFERENCES (title blocks, frames)")
print("=" * 60)
for i in range(doc.Blocks.Count):
    blk = doc.Blocks.Item(i)
    name = blk.Name
    if name.startswith('*'):
        continue
    try:
        print(f"  '{name}' count={blk.Count} origin=({blk.Origin[0]:.1f},{blk.Origin[1]:.1f})")
        # List entities in block
        for j in range(blk.Count):
            ent = blk.Item(j)
            ename = str(ent.EntityName)
            if ename == 'AcDbLine':
                s, e = ent.StartPoint, ent.EndPoint
                print(f"    Line: ({s[0]:.0f},{s[1]:.0f})->({e[0]:.0f},{e[1]:.0f})")
            elif ename in ('AcDbText','AcDbMText'):
                print(f"    Text: '{ent.TextString}'")
    except Exception as e:
        print(f"  '{name}' ERROR: {e}")

# Check active dimstyle
print()
print("=" * 60)
print("ACTIVE DIMSTYLE")
print("=" * 60)
try:
    ads = doc.ActiveDimStyle
    print(f"  Name: {ads.Name}")
except Exception as e:
    print(f"  ERROR: {e}")

doc.Close(False)
pythoncom.CoUninitialize()
print("\nDone.")
