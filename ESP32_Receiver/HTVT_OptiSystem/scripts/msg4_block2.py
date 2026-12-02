import traceback
try:
    import win32com.client
    app = win32com.client.Dispatch("OptiSystem.Application")
    doc = app.GetActiveDocument()
    layout = doc.GetLayoutMgr().GetCurrentLayout()
    print("Kết nối OK")
    # In ra các hàm mà layout thực sự có, để biết đúng tên hàm
    print([m for m in dir(layout) if not m.startswith("_")])
except Exception:
    traceback.print_exc()
input("Nhấn Enter để thoát...")
