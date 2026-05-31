"""Debug COM document opening"""
import sys, io, os, time, tempfile, shutil
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

REFERENCE_DWG = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'

pythoncom.CoInitialize()
acad = win32com.client.GetActiveObject('AutoCAD.Application.25')
print(f"acad = {acad}")
print(f"acad.Name = {acad.Name}")
print(f"acad.Documents = {acad.Documents}")
print(f"doc count = {acad.Documents.Count}")

# Try opening
tmpdir = os.path.join(tempfile.gettempdir(), "acad_output")
os.makedirs(tmpdir, exist_ok=True)
tmpl = os.path.join(tmpdir, f"debug_tmpl_{int(time.time()*1000)}.dwg")
shutil.copy2(REFERENCE_DWG, tmpl)
print(f"Template: {tmpl}")
print(f"Template exists: {os.path.exists(tmpl)}")

# Try with explicit string conversion
tmpl_str = str(tmpl)
print(f"Opening: {tmpl_str}")

try:
    doc = acad.Documents.Open(tmpl_str, False)
    print(f"doc = {doc}")
    print(f"type(doc) = {type(doc)}")
    print(f"doc.Name = {doc.Name}")
    print(f"doc.ModelSpace = {doc.ModelSpace}")
    ms = doc.ModelSpace
    print(f"ModelSpace count = {ms.Count}")
    doc.Close(False)
    print("SUCCESS")
except Exception as e:
    print(f"ERROR: {e}")
    import traceback
    traceback.print_exc()

pythoncom.CoUninitialize()
