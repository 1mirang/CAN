import re
import win32com.client

app = win32com.client.Dispatch("OptiSystem.Application")
doc = app.GetActiveDocument()
layout = doc.GetLayoutMgr().GetCurrentLayout()

# ===== CẤU hình – chỉnh theo kết quả bước 1 =====
MOD_KEYWORD   = "MZ Modulator"   # phần chung trong tên modulator
MUX_NAME      = "WDM Mux"        # tên component Mux
MOD_OUT_PORT  = "Output 1"       # tên port ra của modulator
MUX_IN_FMT    = "Input {}"       # tên port vào của Mux: Input 1..32
N_CH          = 32
# ================================================

mux = layout.GetComponentByName(MUX_NAME)

# Gom các modulator và sắp xếp theo số đuôi _N
mods = {}
for i in range(1, layout.GetComponentCount() + 1):
    c = layout.GetComponentByIndex(i)
    name = c.GetName()
    if MOD_KEYWORD.replace(" ", "") in name.replace(" ", ""):
        m = re.search(r"_(\d+)$", name)
        if m:
            mods[int(m.group(1))] = c

print("Tìm thấy", len(mods), "modulator")

for k, idx in enumerate(sorted(mods.keys())[:N_CH], start=1):
    mod = mods[idx]
    layout.ConnectComponents(mod, MOD_OUT_PORT, mux, MUX_IN_FMT.format(k))
    print(f"{mod.GetName()} -> Mux Input {k}")

print("Xong!")
