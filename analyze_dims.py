"""Extract ALL dimension details from DWG - careful version"""
import sys, io, os, json
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client, time

dwg_path = sys.argv[1]

pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject("AutoCAD.Application.25")
doc = acad.Documents.Open(dwg_path)
time.sleep(2)
ms = doc.ModelSpace

# Method: enumerate all and try to get properties with individual try/except
dims = []
for i in range(ms.Count):
    ent = None
    try:
        ent = ms.Item(i)
        ename = str(ent.EntityName)
    except:
        continue

    if 'Dimension' not in ename:
        continue

    d = {'type': ename, 'layer': str(ent.Layer), 'index': i}

    try:
        d['measurement'] = round(ent.Measurement, 2)
    except:
        d['measurement'] = 0

    try:
        to = str(ent.TextOverride) if ent.TextOverride else ''
        d['text_override'] = to
    except:
        d['text_override'] = ''

    try:
        tp = ent.TextPosition
        d['text_pos'] = [round(tp[0], 2), round(tp[1], 2)]
    except:
        pass

    if ename == 'AcDbRotatedDimension':
        try:
            d['ext1'] = [round(ent.ExtLine1Point[0], 2), round(ent.ExtLine1Point[1], 2)]
        except:
            pass
        try:
            d['ext2'] = [round(ent.ExtLine2Point[0], 2), round(ent.ExtLine2Point[1], 2)]
        except:
            pass
        try:
            d['rotation'] = round(ent.Rotation, 4)
        except:
            pass
        try:
            dlp = ent.DimLinePoint
            d['dim_line'] = [round(dlp[0], 2), round(dlp[1], 2)]
        except:
            pass

    dims.append(d)

# Group by type
from collections import Counter
type_counts = Counter(d['type'] for d in dims)
print(f"Total dimensions: {len(dims)}")
print(f"Types: {dict(type_counts)}")

# Measurements summary
meas = Counter(d.get('measurement', 0) for d in dims)
print(f"\nMeasurements: {meas.most_common()}")

# Print all rotated dimensions
print("\n=== ROTATED DIMENSIONS ===")
for d in dims:
    if d['type'] == 'AcDbRotatedDimension':
        print(f"  m={d.get('measurement',0):.1f} text='{d.get('text_override','')}' ext1={d.get('ext1')} ext2={d.get('ext2')} txt_pos={d.get('text_pos')} rot={d.get('rotation','?')}")

print("\n=== DIAMETRIC DIMENSIONS ===")
for d in dims:
    if d['type'] == 'AcDbDiametricDimension':
        print(f"  m={d.get('measurement',0):.1f} text='{d.get('text_override','')}' txt_pos={d.get('text_pos')}")

doc.Close(False)
pythoncom.CoUninitialize()
