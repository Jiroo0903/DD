"""Minimal COM test mimicking generator flow"""
import sys, io, os, time, tempfile, shutil
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
import pythoncom, win32com.client

REFERENCE_DWG = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'
pythoncom.CoInitialize()

# Step 1: Connect
acad = win32com.client.Dispatch("AutoCAD.Application.25")
print("1. Dispatch done, waiting for AutoCAD...")
# Wait for AutoCAD to be ready
for retry in range(30):
    try:
        name = acad.Name
        print(f"1. acad.Name = {name}")
        break
    except:
        time.sleep(3)
acad.Visible = True
time.sleep(5)

# Step 2: Close all docs
print(f"2. Docs before close: {acad.Documents.Count}")
for i in range(acad.Documents.Count - 1, -1, -1):
    try:
        acad.Documents.Item(i).Close(False)
        print(f"   Closed doc {i}")
    except Exception as e:
        print(f"   Error closing {i}: {e}")
time.sleep(2)

# Step 3: Create template
tmpdir = os.path.join(tempfile.gettempdir(), "acad_output")
os.makedirs(tmpdir, exist_ok=True)
tmpl = os.path.join(tmpdir, f"test_tmpl_{int(time.time()*1000)}.dwg")
shutil.copy2(REFERENCE_DWG, tmpl)
print(f"3. Template: {tmpl}")

# Step 4: Open - fresh dispatch
acad2 = win32com.client.Dispatch("AutoCAD.Application.25")
print(f"4a. acad2.Name = {acad2.Name}")
print(f"4b. acad2.Docs.Count = {acad2.Documents.Count}")
time.sleep(1)

result = acad2.Documents.Open(tmpl, False)
print(f"4c. Open result type: {type(result)}")
print(f"4d. Open result: {result}")
time.sleep(5)

# Step 5: Find document - fresh dispatch
acad3 = win32com.client.Dispatch("AutoCAD.Application.25")
tmpl_name = os.path.basename(tmpl)
print(f"5a. acad3.Docs.Count = {acad3.Documents.Count}")
doc = None
for i in range(acad3.Documents.Count):
    d = acad3.Documents.Item(i)
    try:
        print(f"5b. Doc {i}: {d.Name}")
        if d.Name == tmpl_name:
            doc = d
            break
    except Exception as e:
        print(f"5b. Error: {e}")

if doc:
    print(f"6. Found doc: {doc.Name}")
    print(f"7. ModelSpace count: {doc.ModelSpace.Count}")
    doc.Close(False)
    print("8. SUCCESS")
else:
    print("6. FAILED - doc not found")

pythoncom.CoUninitialize()
