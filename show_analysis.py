import json, sys

path = sys.argv[1]
with open(path, 'r', encoding='utf-8') as f:
    data = json.load(f)

print("=== POLYLINES ===")
for e in data['entities']:
    if e['type'] == 'AcDbPolyline':
        verts = e.get('verts', [])
        closed = e.get('closed', False)
        print(f"Layer={e['layer']} closed={closed} verts={verts}")

print()
print("=== LINES ===")
for e in data['entities']:
    if e['type'] == 'AcDbLine':
        print(f"Layer={e['layer']} start={e['start']} end={e['end']}")

print()
print("=== DIMENSIONS ===")
for e in data['entities']:
    if 'Dimension' in e['type']:
        print(f"Type={e['type']} Layer={e['layer']} ext1={e.get('ext1')} ext2={e.get('ext2')} text_pos={e.get('text_pos')} text='{e.get('text','')}' measurement={e.get('measurement',0)}")

print()
print("=== CIRCLES ===")
for e in data['entities']:
    if e['type'] == 'AcDbCircle':
        print(f"Layer={e['layer']} center={e['center']} r={e['radius']}")

print()
print("=== ALL TEXT ===")
for e in data['entities']:
    if e['type'] in ('AcDbText', 'AcDbMText'):
        print(f"Layer={e['layer']} pos={e['pos']} h={e['height']} text='{e.get('text','')}'")
