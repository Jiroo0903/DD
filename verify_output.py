"""Verify generated DWG files"""
import sys, io, os, time
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client
from collections import Counter

for label, path in [
    ('Drawer', r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側_部件图\⑳抽左側.dwg'),
    ('Door', r'D:\02_AI项目\03_模型图生成部件图\㉔掩門_部件图\㉔掩門.dwg'),
]:
    if not os.path.exists(path):
        print('%s: FILE NOT FOUND' % label)
        continue
    pythoncom.CoInitialize()
    try:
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
        types = Counter()
        bref_info = []
        mtext_info = []
        for i in range(ms.Count):
            try:
                ent = ms.Item(i)
                ename = str(ent.EntityName)
                types[ename] += 1
                if ename == 'AcDbBlockReference':
                    bref_info.append('%s s=%.2f' % (ent.Name, ent.XScaleFactor))
                if ename == 'AcDbMText':
                    mtext_info.append(str(ent.TextString)[:80])
            except: pass
        print('%s: %d entities' % (label, ms.Count))
        print('  Types: %s' % dict(types))
        print('  Blocks: %s' % bref_info)
        print('  MTexts:')
        for mt in mtext_info:
            print('    ' + mt)
        doc.Close(False)
    finally:
        pythoncom.CoUninitialize()
    print()
