# -*- coding: utf-8 -*-
"""v1.7.0 图文使用说明：抓取真实界面截图（原始图，供标注合成）"""
import importlib.util, json, os, sys, time
import tkinter as tk
from tkinter import messagebox
from PIL import ImageGrab

PROJ = r"C:\Users\admin\Doubao\chats\2026-10-07\new-chat - 副本"
SRC = os.path.join(PROJ, "PCBA首检确认工具.py")
IMG = os.path.join(PROJ, "demo_board.png")
COORDS = os.path.join(PROJ, "32.txt")
RAW = os.path.join(PROJ, "tools", "_help_raw")
os.makedirs(RAW, exist_ok=True)

for _n in ("showinfo", "showerror", "showwarning"):
    setattr(messagebox, _n, lambda *a, **k: None)

spec = importlib.util.spec_from_file_location("pcba_mod", SRC)
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)
mod.load_settings = lambda: {}
mod.save_settings = lambda patch: {}

root = tk.Tk()
app = mod.App(root)
root.state("zoomed")
def pump(sec=0.15):
    t0 = time.time()
    while time.time() - t0 < sec:
        root.update(); time.sleep(0.01)
pump(0.7)
app.load_image(IMG); pump(0.25)
app.load_coords(COORDS); pump(0.3)

c = app.canvas
def dbl(x, y):
    for _ in range(2):
        c.event_generate("<ButtonPress-1>", x=x, y=y)
        c.event_generate("<ButtonRelease-1>", x=x, y=y)
        pump(0.03)

# ---------- 对位（弹窗模式） ----------
app._zoom_center(3.0); pump(0.2)
app.begin_align(); pump(0.3)
refs = [app.coords[i]["refdes"] for i in range(3)]
for k, (x, y) in enumerate([(430, 300), (760, 330)]):
    app._pop_entries[k].insert(0, refs[k]); app._pop_confirm_ref(k); pump(0.06); dbl(x, y); pump(0.15)
app._pop_entries[2].insert(0, refs[2]); app._pop_confirm_ref(2); pump(0.06); dbl(700, 560); pump(0.35)
print("aligned:", app.transform is not None, "cur:", app.cur)
tr, ar, ap = app.transform, list(app.align_refs), [list(p) for p in app.align_pts]

# ---------- 造一点检查状态（OK 绿 / NG 红） ----------
for i in (9, 10, 11, 12, 13, 14, 16, 17):
    app.select(i, viewed=True); pump(0.04)
for i in (15, 18):
    app.select(i); app.coords[i]["result"] = "NG"
    app.coords[i]["remark"] = "偏移超标" if i == 15 else "丝印模糊"
    app._update_table_row(i); app._refresh_status()
# 选一个落在板面中部（绿色区域）的点位作为当前点，截图更直观
import math
cand = []
for i, row in enumerate(app.coords):
    px, py = mod.transform_point(app.transform, row["x"], row["y"])
    cand.append((i, px, py))
print("mapped:", [(i, round(px), round(py)) for i, px, py in cand[:24]], flush=True)
pick = next((i for i, px, py in cand if 560 <= px <= 1000 and 260 <= py <= 400), None)
if pick is None:
    pick = 12
print("pick current:", pick, app.coords[pick]["refdes"], flush=True)
app.select(pick, viewed=True)
app.zoom = 2.6
app._center_on_current(); app._refresh_overlays()
app._render(); pump(0.25)

def win_box():
    rx, ry = root.winfo_rootx(), root.winfo_rooty()
    rw, rh = root.winfo_width(), root.winfo_height()
    return rx, ry, rx + rw, ry + rh

def wbox(w):
    return [w.winfo_rootx(), w.winfo_rooty(), w.winfo_rootx() + w.winfo_width(), w.winfo_rooty() + w.winfo_height()]

root.attributes("-topmost", True); root.lift(); root.focus_force(); pump(0.35)
geo = dict(win=win_box(), canvas=wbox(app.canvas), tree=wbox(app.tree),
           minimap=wbox(app.mm_canvas), bottom=wbox(app.bottom),
           f1=wbox(app.bottom.winfo_children()[0]), f2=wbox(app.bottom.winfo_children()[1]),
           f3=wbox(app.bottom.winfo_children()[2]), f4=wbox(app.bottom.winfo_children()[3]),
           spin=wbox(app.sp_label_size))
rx, ry, rx2, ry2 = geo["win"]

# ① 主界面总览（默认显示选项：仅中心十字 + 丝印位号）
app.v_cross.set(True); app.v_box.set(False); app.v_label.set(True)
app.v_rot.set(False); app.v_done.set(False); app.v_all.set(False)
app.v_label_size.set("13"); app._label_size = 13
app._refresh_overlays(); pump(0.3)
ImageGrab.grab(bbox=(rx, ry, rx2, ry2)).save(os.path.join(RAW, "overview.png"))

# ② 显示选项面板（开启已检标记/方框/旋转指示以展示全部标记，再截画布特写）
app.v_box.set(True); app.v_rot.set(True); app.v_done.set(True)
app.v_label_size.set("18"); app._label_size = 18
app._refresh_overlays(); pump(0.2)
ImageGrab.grab(bbox=(rx, ry, rx2, ry2)).save(os.path.join(RAW, "with_markers_full.png"))
app.v_done.set(False); app.v_box.set(False); app.v_rot.set(False)
app.v_label_size.set("13"); app._label_size = 13
app._refresh_overlays(); pump(0.15)

# ③ 显示选项面板特写（原始）
ImageGrab.grab(bbox=tuple(geo["f4"])).save(os.path.join(RAW, "panel_f4.png"))
# ④ 列表特写（原始）
ImageGrab.grab(bbox=(geo["tree"][0] - 12, geo["tree"][1] - 52, geo["tree"][2] + 12, geo["tree"][3] + 16)).save(os.path.join(RAW, "list.png"))

# ⑤ 元件标注特写（放大 + 全标记；绿色 ✓ 为已检合格标记）
app.select(pick, viewed=True)
app.zoom = 8.0; app._center_on_current()
app.v_box.set(True); app.v_rot.set(True); app.v_done.set(True)
app.v_label_size.set("20"); app._label_size = 20
app._render(); app._refresh_overlays(); pump(0.35)
row = app.coords[pick]
ppx, ppy = mod.transform_point(app.transform, row["x"], row["y"])
cx = geo["canvas"][0] + app.ox + ppx * app.zoom
cy = geo["canvas"][1] + app.oy + ppy * app.zoom
geo["feat_center"] = [cx - geo["win"][0], cy - geo["win"][1]]
crop = (int(cx - 470), int(cy - 285), int(cx + 470), int(cy + 285))
ImageGrab.grab(bbox=crop).save(os.path.join(RAW, "feature_close.png"))
# 仅十字 + 丝印位号（大字号）干净特写
app.v_box.set(False); app.v_rot.set(False); app.v_done.set(False)
app.v_label_size.set("24"); app._label_size = 24
app._refresh_overlays(); pump(0.3)
ImageGrab.grab(bbox=crop).save(os.path.join(RAW, "label_close.png"))
# 复原默认显示选项
app.v_label_size.set("13"); app._label_size = 13
app.zoom = 2.6; app._center_on_current(); app._render(); app._refresh_overlays(); pump(0.2)
print("shot 1-4 done; feat center rel window:", geo["feat_center"], flush=True)

# ⑤ 对位弹窗（第 1 点已确认位号，等待双击选点）
app.begin_align(); pump(0.3)
app._pop_entries[0].insert(0, refs[0]); app._pop_confirm_ref(0); pump(0.15)
win = app._pop_win
win.attributes("-topmost", True); win.lift(); pump(0.25)
geo["popup"] = wbox(win)
print("popup geo:", geo["popup"], "canvas:", geo["canvas"], flush=True)
ImageGrab.grab(bbox=(rx, ry, rx2, ry2)).save(os.path.join(RAW, "align_popup_full.png"))
app._pop_cancel(); pump(0.15)
app.transform, app.align_refs, app.align_pts = tr, ar, ap
app._render(); pump(0.15)

# 记录坐标（相对全窗口截图）
geo["rel"] = {k: [v[0] - rx, v[1] - ry, v[2] - rx, v[3] - ry]
              for k, v in geo.items() if k not in ("win", "feat_center") and isinstance(v, list) and len(v) == 4}
with open(os.path.join(RAW, "geo.json"), "w", encoding="utf-8") as f:
    json.dump(geo, f, ensure_ascii=False, indent=1)
root.attributes("-topmost", False)
root.destroy()
print("RAW DONE")