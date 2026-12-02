import win32com.client

app = win32com.client.Dispatch("OptiSystem.Application")
doc = app.GetActiveDocument()
layout = doc.GetLayoutMgr().GetCurrentLayout()

n = layout.GetComponentCount()
print("Tổng số component:", n)

for i in range(1, n + 1):          # nếu lỗi thì thử range(0, n)
    c = layout.GetComponentByIndex(i)
    print(i, "|", c.GetName(), "|", c.GetType() if hasattr(c, "GetType") else "")
