# -*- coding: utf-8 -*-
"""
PCBA 首检确认工具  (PCBA First Article Inspection Tool)
========================================================
Windows 桌面程序，Python 3 + Tkinter + Pillow，无需其他第三方依赖。

功能：
  1. 加载 1 张高清 PCB 图片（支持缩放 / 拖动 / 全景导航）
  2. 导入按顺序排列的元件坐标文件（制表符 / 逗号 / 空格等分隔，自动识别表头）
  3. 三点对位：在图片上点击 3 个元件的位置，自动计算整体镜像 / 旋转 / 偏移 / 比例
  4. 严格按照坐标文件顺序手动逐个确认（合格 / 不合格）
  5. ↑ / ↓ 方向键：上一步 / 下一步（确认当前点位 OK 后切换，到达的点位待确认）
  6. 中心十字标、丝印位号、旋转指示、已检标记等均可独立显示 / 隐藏
  7. 结果一键导出 XLSX（NG 点位自动附局部截图）
  8. 项目导入 / 导出：图片 + 坐标 + 对位参数 + 检查进度打包为 .pba，可再次导入直接使用

快捷键：
  ↑ / ↓           上一步 / 下一步（确认当前点位 OK 后切换）
  Enter            合格（OK）并自动下一步
  空格             不合格（NG）并自动下一步
  Esc              取消对位 / 取消选择
  Ctrl+O           打开图片
  Ctrl+I           导入坐标
  Ctrl+S           导出结果 XLSX

项目文件（.pba）：
  导出项目   把当前 图片 + 坐标 + 三点对位参数 + 已检查进度 打包为单个 .pba 文件
  导入项目   一键恢复图片、坐标、对位参数与检查进度，直接继续检查，无需重新对位
"""

import math
import os
import csv
import json
import io
import time
import zipfile
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import simpledialog
from PIL import Image, ImageTk, ImageOps, ImageEnhance

# 高清大图支持：Pillow 默认只允许 1.79 亿像素（超过就报 decompression bomb），
# 相机/扫描整板图常见 3~5 亿像素（如 21008×16685 = 3.5 亿），这里放宽到 12 亿像素，
# 同时保留一个上限，避免畸形文件把内存吃光（12 亿像素 RGB 约 3.6 GB）。
Image.MAX_IMAGE_PIXELS = 1200 * 1000 * 1000

# ---------------- 高分屏适配（必须在创建窗口前调用） ----------------
try:
    import ctypes
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        ctypes.windll.user32.SetProcessDPIAware()
except Exception:
    pass

# ---------------- 界面常量 ----------------
FONT      = ("Microsoft YaHei UI", 10)
FONT_S    = ("Microsoft YaHei UI", 9)
FONT_MONO = ("Consolas", 10)
FONT_BIG  = ("Microsoft YaHei UI", 22, "bold")

COL_CANVAS = "#20242a"
COL_CUR    = "#ff4d4f"   # 当前元件（红色）
COL_OK     = "#2ecc71"   # 合格（绿色）
COL_NG     = "#ff5757"   # 不合格（红色）

# ---------------- 操作说明文本 ----------------
HELP_TEXT = """==================== PCBA 首检确认工具 操作说明 ====================

【1. 图片加载】
· 点击「打开图片」或按 Ctrl+O，选择一张高清 PCB 图片。
· 支持格式：png / jpg / jpeg / bmp / tiff / webp（自动处理相机方向）。
· 支持超大图：相机 / 扫描的整板图常见 3~5 亿像素（如 21008×16685），
  上限约 12 亿像素；这类大图载入需 1~3 秒，期间鼠标会变成沙漏并提示“正在解码”。
· 鼠标滚轮缩放，左键拖动平移，整板与局部自由切换；整板视野用面积平均快速渲染，
  放大看细节时按原分辨率局部裁剪，不会卡顿也不会吃满内存。

【2. 导入坐标】
· 点击「导入坐标」或按 Ctrl+I，选择元件坐标文件（txt / csv / xlsx 均可）。
· 自动识别表头与分隔符（制表符 / 逗号 / 分号 / 空格均可，gbk 编码也能读）。
· 表头允许出现在前几行（上面有"XY 坐标表"之类标题行也能自动跳过）。
· 表头带单位也认：X(mm) / Y坐标(mm) / 角度(°) / 面别 / 镜像 等常见写法都能识别。
· CAD 导出的说明性表头也认：NO. / 点位 / X转换mm / Y转换mm / Q坐标 / 不装点 / 封装
  （"转换""坐标""值"这类后缀会自动忽略后再判断列角色，点位 = 位号，Q坐标 = 角度）。
· 坐标文件没有序号列时不再报错：自动补一列「序号」，按表格行序填 1、2、3…
· 右侧点位列表按坐标文件原样显示：列标题、单元格文字都跟文件里一模一样
  （文件写 DAINWEI / Q / 备注 就显示 DAINWEI / Q / 备注，不会改成"角度""镜像"）。
· 文件自带序号列（NO. / 序号）时直接沿用原列的编号与列名。

【3. 三点对位】（核心）
· 两种模式：「编辑 → 三点对位使用弹窗模式」勾选（默认）= 弹窗模式；取消勾选 = 旧版模式。
· 旧版模式：点「开始对位」进入对位模式，每个点按下面三步操作：
  1) 在 P1 行输入位号（键盘输入自动补全，或下拉选择），按【回车】确认；
  2) 移动大图到目标区域，单击/双击图片上该元件位置，X/Y 自动录入 P1 行；
  3) 再移动大图到下一区域，P2 行输入位号+回车，选中对应点位；P3 同理。
· 弹窗模式（默认）：点「开始对位」弹出对位小窗（2 列 3 行：选择坐标 | 选择图像点），每点三步：
  1) 在图片窗口移动/缩放画面，找到目标点位；
  2) 在弹窗当前行输入位号，按【回车】确认（右列先显示 x，等待选图像点）；
  3) 在图片上【双击】该元件中心位置，右列变 √，自动跳到下一行；
  依次完成 3 点后自动计算对位并关闭弹窗。
· 弹窗不阻塞主窗口：操作过程中可随时滚轮缩放、左键拖动平移画面。
· 顺序严格：必须“当前行位号回车确认 → 再双击图片”，未按顺序会给出提示，可重做；
  右键可撤销上一点，弹窗「清理」可全部清空重来，「开始对位」检查还差哪一点。
· 取消勾选弹窗模式会立即关闭弹窗并清理对位状态，回退到旧版逻辑。
· 三个点填齐后自动完成对位，程序计算 镜像/旋转/偏移/X-Y 比例。
· 若图片存在拉伸变形（拍照/扫描常见），自动按仿射变换精确拟合，全部点位对准。
· 对位完成后显示：镜像（是/否）、旋转角度、X 比例 × Y 比例、三点误差（px）。
· 「撤销上点」可回退最近一次取点；「清除对位」可重新开始。

【4. 逐个确认】
· 程序自动定位到第 1 个元件，选中点位自动移动到画面正中心。
· 跳点位查看即判合格（v1.6.8）：操作者主动跳到某点位查看——列表点击 / 搜索定位 / 图片单击点选——
  该点位立即记为合格（OK）并写入确认时间，列表该行同步变绿显示 OK（已判 NG 的点位不覆盖，未对位前不误判）。
· 仅程序自动到达（对位完成自动定位第 1 点 / ↑↓ 切换后到达的下一个点 / 导入项目定位）保持“待确认”，
  不自动打勾；按 ↓ / ↑ 切换或 Enter /「合格 OK」确认当前点后记为 OK，空格 /「不合格 NG」记为 NG；
  已检标记开启时，已确认点位在元件旁显示绿 ✓ / 红 ✗。
· 已判定为 NG 的点位不会被方向键自动覆盖。
· 清除已检标记（v1.8.0）：菜单「编辑 → 清除已检标记」，确认后清空全部点位的 结果 / 备注 / 确认时间，
  列表 OK 绿 / NG 红颜色、进度条与画布已检标记回到初始未检查状态；对位参数与当前画面保持不变。
· ↑ 上一步 / ↓ 下一步（在图片区域、空白处均有效；焦点在备注框或表格内时方向键让位）。

【5. 显示开关】（功能设置区）
· 默认开启：中心十字、丝印位号；默认关闭：方框、旋转指示、已检标记、显示全部点位，
  均可按需勾选显示或隐藏，避免遮挡元件目视检查。
· 丝印位号字号：在「丝印位号」选项旁的「字号」数值框输入或点上下增减按钮（6~48），
  调整后画面中的位号文字字号实时变化（自动保存到 pcba_settings.json）。
· 丝印位号位置微调：在图片区域按住 Ctrl + 左键拖动，所有位号文字跟着鼠标整体移动，
  松手自动保存；「窗口 → 重置丝印位号位置」可一键还原默认位置。
· 右侧点位列表与大图区域之间的分隔条可用鼠标左右拖动，自由调整宽度。
· 功能区搜索框：输入位号可直接跳转到对应点位。
· 底部功能区尺寸固定：无论打开图片、开始对位还是提示文字变长，四个区块的
  高度与宽度都不变（文件名/位号过长时自动用“…”省略，不会把区块撑宽）。

【6. 导出结果（XLSX）】
· 点「导出结果 XLSX」或按 Ctrl+S，生成 Excel 检验表。
· 列 = 坐标文件的原始列（原样标题与内容，缺序号列时补「序号」）
  + 结果 / NG局部截图 / 检查备注 / 确认时间。
· 判定为 NG 的点位自动截取该点图片局部区域（约 ±450px 范围），
  并嵌入对应 NG 行，便于复核；OK 行无截图。

【7. 项目导入 / 导出（续检免对位）】
· 「导出项目」：把 图片 + 坐标 + 对位参数 + 检查进度 打包为单个 .pba 文件。
· 「导入项目」：一键恢复全部内容，画面回到导出时位置，无需重新对位即可续检。
· 适合：中途休息/换电脑继续、同板复检、把任务交给同事。

【快捷键一览】
  ↑ / ↓      上一步 / 下一步（确认当前点位 OK 后切换，到达的点位待确认）
  Enter      合格 OK 并自动下一步
  空格        不合格 NG 并自动下一步
  Esc        取消三点对位 / 取消当前选择
  Ctrl+拖动   移动丝印位号文字位置（整体微调）
  Ctrl+O     打开图片
  Ctrl+I     导入坐标
  Ctrl+S     导出结果 XLSX

【联系方式】
软件开发：林奇    日期：2026-12-28
微信：chenlinwx
图文版说明（带标注截图）：菜单「帮助 → 图文使用说明」

⚠️ 本工具仅供个人学习、工厂内部参考，禁止商用！
"""

COL_WAIT   = "#ffd60a"   # 对位提示（黄色）
COL_LABEL  = "#ffffff"   # 丝印文字
COL_PEND   = "#9fb0c3"   # 未检点位


# ============================================================
#  数学部分：2x2 SVD 与 Umeyama 相似变换（支持镜像）
# ============================================================

def svd2x2(a, b, c, d):
    """2x2 矩阵 [[a,b],[c,d]] 的 SVD：A = U·diag(s1,s2)·V^T，s1 >= s2 >= 0。
    返回 (U, s1, s2, V)，U、V 均为正交矩阵。"""
    E = (a + d) / 2.0
    F = (a - d) / 2.0
    G = (c + b) / 2.0
    H = (c - b) / 2.0
    Q = math.hypot(E, H)
    R = math.hypot(F, G)
    s1 = Q + R
    s2 = Q - R
    a1 = math.atan2(G, F)
    a2 = math.atan2(H, E)
    theta = (a1 + a2) / 2.0
    phi   = (a1 - a2) / 2.0
    ct, st = math.cos(theta), math.sin(theta)
    cp, sp = math.cos(phi),   math.sin(phi)
    U = [[ct, -st], [st, ct]]
    V = [[cp, -sp], [sp, cp]]
    if s2 < 0:                      # 奇异值为负时翻转 U 的第二列（保持重建，镜像判定随之成立）
        s2 = -s2
        U = [[U[0][0], -U[0][1]], [U[1][0], -U[1][1]]]
    return U, s1, s2, V


def umeyama(src, dst):
    """由 >=2 组对应点计算相似变换（含镜像）：
       dst = scale * R * src + t
    src / dst：[(x, y), ...] 列表（CAD 坐标 mm -> 图片像素坐标）。
    返回 dict(scale, r00,r01,r10,r11, tx,ty, mirrored, angle_deg, err_px)；
    数据退化时返回 None。"""
    n = len(src)
    msx = sum(p[0] for p in src) / n
    msy = sum(p[1] for p in src) / n
    mdx = sum(p[0] for p in dst) / n
    mdy = sum(p[1] for p in dst) / n
    a = b = c = d = 0.0
    var = 0.0
    for (sx, sy), (dx, dy) in zip(src, dst):
        ex, ey = sx - msx, sy - msy
        fx, fy = dx - mdx, dy - mdy
        a += ex * fx; b += ex * fy
        c += ey * fx; d += ey * fy
        var += ex * ex + ey * ey
    var /= n
    if var < 1e-12:
        return None
    a /= n; b /= n; c /= n; d /= n
    U, s1, s2, V = svd2x2(a, b, c, d)
    # Kabsch 解法：Sigma = U·diag(s1,s2)·V^T，最优旋转/镜像 R = V·U^T
    # （det(V·U^T) 自动取到最优的镜像符号）
    r00 = V[0][0] * U[0][0] + V[0][1] * U[0][1]
    r01 = V[0][0] * U[1][0] + V[0][1] * U[1][1]
    r10 = V[1][0] * U[0][0] + V[1][1] * U[0][1]
    r11 = V[1][0] * U[1][0] + V[1][1] * U[1][1]
    scale = (s1 + s2) / var
    tx = mdx - scale * (r00 * msx + r01 * msy)
    ty = mdy - scale * (r10 * msx + r11 * msy)
    err = 0.0
    for (sx, sy), (dx, dy) in zip(src, dst):
        px = scale * (r00 * sx + r01 * sy) + tx
        py = scale * (r10 * sx + r11 * sy) + ty
        err += (px - dx) ** 2 + (py - dy) ** 2
    err = math.sqrt(err / n)
    mirrored = (r00 * r11 - r01 * r10) < 0
    angle_deg = math.degrees(math.atan2(r10, r00))
    return dict(scale=scale, r00=r00, r01=r01, r10=r10, r11=r11,
                tx=tx, ty=ty, mirrored=mirrored,
                angle_deg=angle_deg, err_px=err)


def affine_from_3pts(src, dst):
    """由 3 组对应点精确求解仿射变换（6 参数，克莱默法则）：
       u = a*x + b*y + c ;  v = d*x + e*y + f
    可纠正图片的拉伸变形（x/y 方向不同比例、剪切、旋转、镜像）。
    src / dst：各 3 个 (x, y)；三点共线时返回 None。"""
    (x1, y1), (x2, y2), (x3, y3) = src
    (u1, v1), (u2, v2), (u3, v3) = dst
    D = x1 * (y2 - y3) + x2 * (y3 - y1) + x3 * (y1 - y2)
    if abs(D) < 1e-9:
        return None
    a = (u1 * (y2 - y3) + u2 * (y3 - y1) + u3 * (y1 - y2)) / D
    b = (u1 * (x3 - x2) + u2 * (x1 - x3) + u3 * (x2 - x1)) / D
    c = (u1 * (x2 * y3 - x3 * y2) + u2 * (x3 * y1 - x1 * y3) + u3 * (x1 * y2 - x2 * y1)) / D
    d = (v1 * (y2 - y3) + v2 * (y3 - y1) + v3 * (y1 - y2)) / D
    e = (v1 * (x3 - x2) + v2 * (x1 - x3) + v3 * (x2 - x1)) / D
    f = (v1 * (x2 * y3 - x3 * y2) + v2 * (x3 * y1 - x1 * y3) + v3 * (x1 * y2 - x2 * y1)) / D
    sx = math.hypot(a, d)              # X 方向缩放（图片 x 轴单位长度映射）
    sy = math.hypot(b, e)              # Y 方向缩放
    det = a * e - b * d
    return dict(a=a, b=b, c=c, d=d, e=e, f=f,
                scale=math.sqrt(abs(det)),        # 几何平均比例（兼容字段）
                angle_deg=math.degrees(math.atan2(d, a)),  # 旋转角（兼容字段）
                mirrored=det < 0,
                err_px=0.0, sx=sx, sy=sy)


def transform_point(t, x, y):
    """把 CAD 坐标 (x,y) 按变换 t 映射到图片像素坐标（仿射/相似通用）。"""
    if "a" in t:                       # 仿射变换
        return (t["a"] * x + t["b"] * y + t["c"],
                t["d"] * x + t["e"] * y + t["f"])
    return (t["scale"] * (t["r00"] * x + t["r01"] * y) + t["tx"],
            t["scale"] * (t["r10"] * x + t["r11"] * y) + t["ty"])


# ============================================================
#  坐标文件解析
# ============================================================

_HEADER_ALIAS = {
    "no":     {"no", "序号", "seq", "num", "number", "id", "编号", "item", "序列号", "项号", "元件编号"},
    "refdes": {"refdes", "ref", "位号", "位置名称", "designator", "name", "元件位号",
               "参考位号", "refdes1", "元件号", "元件名称", "位号名称", "ref1", "点位",
               "元件位号名称", "refdes名称", "dainwei", "danwei", "dw", "元件位号refdes",
               "part", "partnumber", "元件"},
    "x":      {"x", "symx", "xmm", "xcad", "posx", "centerx", "x坐标", "坐标x",
               "x轴坐标", "横坐标", "xposition", "xc", "x转换mm", "x值", "坐标xmm"},
    "y":      {"y", "symy", "ymm", "ycad", "posy", "centery", "y坐标", "坐标y",
               "y轴坐标", "纵坐标", "yposition", "yc", "y转换mm", "y值", "坐标ymm"},
    "rot":    {"rot", "rotate", "rotation", "symrotate", "angle", "角度", "角度度",
               "度", "q", "theta", "deg", "旋转角度", "角度值", "方向", "orientation",
               "orient", "q坐标", "旋转", "角度坐标"},
    "mir":    {"mirror", "mir", "symmirror", "镜像", "side", "layer", "层", "面",
               "面别", "板面", "表面", "face", "surface", "boardface", "正反面",
               "topbottom", "bottomside", "topside"},
}


# 表头里常见的单位后缀（归一化时去掉，保证 "X(mm)" "Y坐标(mm)" "角度(°)" 都能识别）
_UNIT_SUFFIX = ("mm", "毫米", "mil", "µm", "um", "微米", "px", "pixel", "inch", "in", "cm")

# 表头里常见的“说明性后缀”（CAD 导出的 X转换mm / Q坐标 / 角度值 / 坐标位置 等，
# 去掉后剩下的才是角色名）。只去掉"跟在角色名后面"的这些词，不会误伤 不装点 / 封装 这类列名。
_NOISE_SUFFIX = ("转换", "坐标", "位置", "数值", "数据", "值")


def _norm_header(s):
    """表头归一化：小写、去空格/下划线/点/括号/度数符号，再去掉结尾单位与说明性后缀
    （X转换mm → x、Q坐标 → q、角度值 → 角度）。"""
    t = str(s).strip().lower()
    t = t.replace("（", "(").replace("）", ")").replace("［", "[").replace("］", "]")
    t = t.replace("°", "").replace("º", "").replace("℃", "")
    for ch in (" ", "_", ".", ":", ";", ",", "(", ")", "[", "]", "-", "/", "*"):
        t = t.replace(ch, "")
    changed = True
    while changed:
        changed = False
        for u in _UNIT_SUFFIX:
            if t.endswith(u) and len(t) > len(u):
                t = t[: -len(u)]
                changed = True
        for w in _NOISE_SUFFIX:
            if t.endswith(w) and len(t) > len(w):
                t = t[: -len(w)]
                changed = True
    return t


def _header_kind(s):
    """判断单元格是否为已知表头角色（no/refdes/x/y/rot/mir），不是则返回 None。"""
    n = _norm_header(s)
    if not n:
        return None
    for kind, aliases in _HEADER_ALIAS.items():
        if n in aliases:
            return kind
    return None


def _num_of(s):
    """单元格转数字（容忍单位、度数符号、全角符号）；不是数字返回 None。"""
    t = str(s).strip().replace("，", ",")
    if not t:
        return None
    t = t.replace("°", "").replace(" ", "")
    low = t.lower()
    for u in _UNIT_SUFFIX:
        if low.endswith(u) and len(t) > len(u):
            t = t[: -len(u)]
            break
    try:
        return float(t)
    except Exception:
        return None


def _xlsx_to_rows(path):
    """读取 .xlsx → 返回 [[单元格文本/数字, ...], ...]（含表头），用于复用文本解析逻辑。
    多 sheet 时取第一个"有数据的" sheet（避免第一张是空白/封面页导致读不到坐标）。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)

    def _sheet_rows(ws):
        out = []
        for row in ws.iter_rows(values_only=True):
            cells = []
            for v in row:
                if v is None:
                    cells.append("")
                elif isinstance(v, float):
                    cells.append(str(int(v)) if v == int(v)
                                 else ("%.6f" % v).rstrip("0").rstrip("."))
                elif isinstance(v, bool):
                    cells.append("1" if v else "0")
                else:
                    cells.append(str(v).strip())
            if any(c for c in cells):
                out.append(cells)
        return out

    chosen = None
    for ws in wb.worksheets:
        rows = _sheet_rows(ws)
        if len(rows) >= 2:
            chosen = rows
            break
    if chosen is None:
        chosen = _sheet_rows(wb.active)
    wb.close()
    return chosen


def _looks_refdes(s):
    """判断单元格内容是否像元件位号（含字母与数字，如 C210 / R1 / U5 / TP12）。"""
    s = str(s).strip()
    if not s or len(s) > 22 or " " in s:
        return False
    has_a = any(ch.isalpha() for ch in s)
    has_d = any(ch.isdigit() for ch in s)
    return has_a and has_d and all(ch.isalnum() or ch in "-_./#+" for ch in s)


def _guess_refdes_col(data_rows, exclude=()):
    """无表头位号列时，按内容启发式挑选位号列（取像位号最多的列）。"""
    if not data_rows:
        return None
    ncol = max(len(r) for r in data_rows)
    best, best_hit = None, 0
    for c in range(ncol):
        if c in exclude:
            continue
        sample = [r[c] for r in data_rows[:40] if c < len(r)]
        if not sample:
            continue
        hit = sum(1 for v in sample if _looks_refdes(v))
        ratio = hit / float(len(sample))
        if ratio >= 0.6 and hit > best_hit:
            best, best_hit = c, hit
    return best


def _col_numeric_ratio(data_rows, c):
    """某列数字占比（用于无表头文件推断 X/Y 列）。"""
    vals = [r[c] for r in data_rows[:50] if c < len(r) and str(r[c]).strip()]
    if not vals:
        return 0.0
    return sum(1 for v in vals if _num_of(v) is not None) / float(len(vals))


def _is_seq_no_col(data_rows, c):
    """某列是否为递增序号列（1,2,3… 或 0,1,2…）。
    序号列绝不能当成 X/Y：旧版无表头兜底时曾把序号当 X，导致整表列错位。"""
    vals = []
    for r in data_rows[:30]:
        if c >= len(r):
            continue
        v = _num_of(r[c])
        if v is None:
            return False
        vals.append(v)
    if len(vals) < 2:
        return False
    if vals[0] not in (0, 1):
        return False
    return all(vals[i] == vals[0] + i for i in range(len(vals)))


def _detect_header(rows):
    """在前 8 个非空行里找表头行，返回 (行号, 角色列字典)；找不到返回 (-1, {})。
    先按 X/Y 命中判断，这样"标题行 + 表头行"的文件也能定位到真正的表头。"""
    best = (-1, {}, -99.0)
    for i, row in enumerate(rows[:8]):
        cells = [str(c).strip() for c in row]
        kinds = {}
        for j, c in enumerate(cells):
            k = _header_kind(c)
            if k and k not in kinds:
                kinds[k] = j
        numcnt = sum(1 for c in cells if c and _num_of(c) is not None)
        txtcnt = sum(1 for c in cells if c and _num_of(c) is None)
        score = 0.0
        if "x" in kinds and "y" in kinds:
            score += 6
        score += min(len(kinds), 4)
        if numcnt >= 2:
            score -= 3
        if txtcnt < 2:
            score -= 2
        score -= i * 0.5                      # 同等匹配优先靠前的行
        if score > best[2]:
            best = (i, kinds, score)
    if best[2] < 4:
        return -1, {}
    return best[0], best[1]


def _infer_columns(data_rows):
    """无表头文件：按内容推断各角色所在列（不套固定列序）。"""
    idx = {}
    if not data_rows:
        return idx
    ncol = max(len(r) for r in data_rows)
    ref = _guess_refdes_col(data_rows)
    if ref is not None:
        idx["refdes"] = ref
    numcols = [c for c in range(ncol) if c != ref and _col_numeric_ratio(data_rows, c) >= 0.85]
    # 递增序号列一律先占为 no（哪怕不从 1 开始），否则它会被当成 X，整表列错位
    for c in numcols:
        if _is_seq_no_col(data_rows, c):
            idx["no"] = c
            break
    used = set(idx.values())
    xy = [c for c in numcols if c not in used]
    if len(xy) >= 2:
        idx["x"], idx["y"] = xy[0], xy[1]
        used.update((xy[0], xy[1]))
    for c in [c for c in numcols if c not in used]:
        vals = [_num_of(r[c]) for r in data_rows[:40] if c < len(r)]
        vals = [v for v in vals if v is not None]
        if vals and all(v in (0, 90, 180, 270, 360, -90, -180) for v in vals):
            idx["rot"] = c
            used.add(c)
            break
    if "rot" in idx:
        for c in range(idx["rot"] + 1, ncol):
            if c not in used:
                idx["mir"] = c
                break
    return idx


def _synth_headers(idx, ncol):
    """无表头文件：按推断出的角色生成列标题（有原文表头时不会走到这里）。"""
    names = ["列%d" % (i + 1) for i in range(ncol)]
    label = {"no": "序号", "refdes": "位号", "x": "X", "y": "Y", "rot": "角度", "mir": "镜像"}
    for k, i in idx.items():
        if 0 <= i < ncol:
            names[i] = label.get(k, names[i])
    return names


def _dedupe_names(headers):
    """表头去重：重名列依次加 (2)(3)，避免表格/导出列名冲突。文字本身不改。"""
    names, seen = [], {}
    for h in headers:
        nm = str(h).strip() or "列"
        if nm in seen:
            seen[nm] += 1
            nm = "%s(%d)" % (nm, seen[nm])
        else:
            seen[nm] = 1
        names.append(nm)
    return names


def _parse_rows(rows):
    """把二维 rows 解析成 (坐标行列表, 显示用表头文字列表)。

    · 表头行允许出现在前几行（上面有标题行也能识别）；
    · 表头文字与单元格文字一律保留文件原文，界面/导出按原样显示；
    · 文件没有序号列时自动补"序号"列，按行序填 1..N；
    · 文件有序号列但整列为空/非数字时，就地补成 1..N，不重复加列。
    """
    rows = [r for r in rows if any(str(c).strip() for c in r)]
    rows = [r for r in rows
            if not all(ch in "-=~_+| " for ch in "".join(str(c) for c in r))]
    if not rows:
        raise ValueError("坐标文件为空")
    ncol = max(len(r) for r in rows)
    rows = [[str(c).strip() for c in r] + [""] * (ncol - len(r)) for r in rows]

    hdr_i, idx = _detect_header(rows)
    if hdr_i >= 0:
        headers = list(rows[hdr_i])
        data = rows[hdr_i + 1:]
    else:
        headers = []
        data = rows
    if not data:
        raise ValueError("坐标文件里只有表头，没有元件数据")

    if hdr_i < 0:                            # 纯数据文件：按内容推断列
        idx = _infer_columns(data)
        headers = _synth_headers(idx, ncol)
    if "refdes" not in idx:                  # 位号列缺失（如 DAINWEI 之类特殊表头）
        g = _guess_refdes_col(data, exclude=set(idx.values()))
        if g is not None:
            idx["refdes"] = g
    if "x" not in idx or "y" not in idx:     # X/Y 表头缺失 → 用未占用的数字列补
        nums = [c for c in range(len(headers))
                if c not in set(idx.values()) and _col_numeric_ratio(data, c) >= 0.85]
        for k in ("x", "y"):
            if k not in idx and nums:
                idx[k] = nums.pop(0)

    # 序号列：没有就补一列；有但整列不可用就就地补行号
    no_i = idx.get("no")
    no_usable = False
    if no_i is not None and no_i < len(headers):
        no_usable = any(_num_of(r[no_i]) is not None for r in data[:30])
    prepend_no = no_i is None
    if prepend_no:
        headers = ["序号"] + headers

    out = []
    for parts in data:
        if not any(parts):
            continue
        xi, yi = idx.get("x"), idx.get("y")
        x = _num_of(parts[xi]) if xi is not None and xi < len(parts) else None
        y = _num_of(parts[yi]) if yi is not None and yi < len(parts) else None
        if x is None or y is None:
            continue                        # 重名表头行 / 说明行 / 空行 自动跳过

        seq = len(out) + 1
        ri = idx.get("refdes")
        refdes = parts[ri] if ri is not None and ri < len(parts) else ""
        ai = idx.get("rot")
        rot = _num_of(parts[ai]) if ai is not None and ai < len(parts) else 0.0
        rot = 0.0 if rot is None else rot
        mi = idx.get("mir")
        mir = parts[mi] if mi is not None and mi < len(parts) else ""

        no_val = None
        if no_i is not None and no_i < len(parts):
            no_val = _num_of(parts[no_i])
        row_no = int(no_val) if (no_val is not None and no_val == int(no_val)) else seq

        cells = list(parts)
        if prepend_no:                      # 补出来的"序号"列
            cells = [str(row_no)] + cells
        elif not no_usable:                 # 有序号列但整列空 → 就地补行号
            cells[no_i] = str(row_no)
        cells = (cells + [""] * len(headers))[:len(headers)]
        out.append(dict(no=row_no, refdes=refdes or "#%d" % seq,
                        x=x, y=y, rot=rot, mir=mir, raw=cells,
                        result=None, remark="", time=""))
    if not out:
        raise ValueError("未解析到任何元件数据（请检查文件里的 X / Y 列是否存在）")
    # 尾部"表头重名 + 整列为空"的多余列（Excel 合并单元格常见）→ 去掉，免得列表出现 备注/备注(2)
    while len(headers) > 3:
        last = len(headers) - 1
        if (str(headers[last]).strip() == str(headers[last - 1]).strip()
                and all(len(r["raw"]) > last and not r["raw"][last] for r in out)):
            for r in out:
                if len(r["raw"]) > last:
                    r["raw"].pop(last)
            headers.pop()
        else:
            break
    return out, headers


def parse_coord_file(path):
    """解析坐标文件（txt/csv/dat/pos 或 xlsx）。

    返回 (坐标行列表, 表头文字列表)：坐标行含 no/refdes/x/y/rot/mir/raw，
    表头保留文件原始文字（供界面与导出按原样显示）。
    """
    # Excel 走 openpyxl
    low = str(path).lower()
    if low.endswith((".xlsx", ".xlsm")):
        return _parse_rows(_xlsx_to_rows(path))
    if low.endswith(".xls"):
        raise ValueError("不支持旧版 .xls，请先用 Excel 另存为 .xlsx 再导入")

    text = None
    for enc in ("utf-8-sig", "gbk", "utf-8"):
        try:
            with open(path, "r", encoding=enc, newline="") as f:
                text = f.read()
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        with open(path, "r", encoding="utf-8", errors="replace") as f:
            text = f.read()
    lines = [ln.rstrip("\r\n") for ln in text.splitlines()]
    lines = [ln for ln in lines if ln.strip()]
    if not lines:
        raise ValueError("坐标文件为空")

    # 分隔符：按前几行出现次数最多的一种（制表符 / 逗号 / 分号 / 竖线），都没有则按空白切分
    cand = {"\t": 0, ",": 0, ";": 0, "|": 0}
    for ln in lines[:5]:
        for k in cand:
            cand[k] += ln.count(k)
    sep = max(cand, key=cand.get)
    if cand[sep] == 0:
        sep = None

    # 把文本行转成二维 rows，复用 _parse_rows
    rows = []
    for ln in lines:
        parts = ln.split(sep) if sep else ln.split()
        rows.append([p.strip() for p in parts])
    return _parse_rows(rows)


def _disp_units(text):
    """文字的显示宽度（中文/全角算 2 个单位，其余算 1），配合固定宽度标签用。"""
    return sum(2 if ord(c) > 127 else 1 for c in str(text))


def _elide(text, units, tail_units=12):
    """按显示宽度截断文字（中文/全角算 2 个单位），超出部分用中间省略号，
    并保留尾部若干单位（文件名扩展名、括号里的尺寸等不至于被截掉）。
    用于底部功能区里宽度固定的文字标签：内容再长也不会撑宽区块。"""
    s = str(text)
    if _disp_units(s) <= units:
        return s
    tail, used = [], 0
    for ch in reversed(s):
        u = 2 if ord(ch) > 127 else 1
        if used + u > tail_units:
            break
        tail.insert(0, ch)
        used += u
    head, used2 = [], 0
    for ch in s:
        u = 2 if ord(ch) > 127 else 1
        if used2 + u > units - used - 1:
            break
        head.append(ch)
        used2 += u
    return "".join(head) + "…" + "".join(tail)


def _file_label(prefix, name, suffix, units):
    """「图片：/坐标：」这类标签的文字拼接：只省略文件名，
    尺寸 / 元件数等后缀始终完整保留（后缀比文件名更重要，不能被截掉）。"""
    budget = units - _disp_units(prefix) - _disp_units(suffix)
    if budget < 8:
        budget = 8
    return prefix + _elide(name, budget, tail_units=min(max(budget - 2, 4), 14)) + suffix


# ============================================================
#  主程序
# ============================================================

class App:
    current_user = "-"
    current_role = "user"
    _LABEL_SIZE_MIN = 6        # 丝印位号字号范围与默认值
    _LABEL_SIZE_MAX = 48
    _CTRL_MASK = 0x0004        # 鼠标事件 state 的 Ctrl 位

    def __init__(self, root):
        self.root = root
        root.title("PCBA 首检确认工具")
        root.geometry("1560x920")
        root.minsize(1180, 720)

        # 状态
        self.img = None            # PIL 原始图
        self.img_path = None
        self.coords = []           # 坐标行
        self.coord_headers = None  # 原始文件表头（用于按原样显示列）
        self.coord_path = None
        self.transform = None      # umeyama 结果
        self.zoom = None           # 像素/图片像素
        self.ox = 0.0
        self.oy = 0.0
        self._photo = None         # 画布 PhotoImage 引用
        self.cur = -1              # 当前元件下标
        self.align_mode = False
        self.align_refs = []
        self.align_pts = []        # 图片像素坐标
        self.align_confirmed = [False, False, False]   # P1/P2/P3 位号是否已回车确认
        self._pan = None
        self._pan_job = None       # 拖动时的节流重绘任务（after id）
        self._lbl_drag = None      # Ctrl+拖动丝印位号：记录拖动起点与初始偏移
        self._loading_tree = False
        self._tree_prog_sel = None   # select() 程序同步表格选中时记下的 iid，用于忽略它触发的 <<TreeviewSelect>>
        # 三点对位弹窗模式状态
        self._pop_win = None
        self._pop_entries = []
        self._pop_marks = []
        self._pop_hint = None
        self._pop_refs = ["", "", ""]
        self._pop_row = 0
        self._pop_last_click = None
        # 全景图
        self.mm_img = None
        self.mm_photo = None
        self.mm_scale = 1.0
        self.mm_ox = 0.0
        self.mm_oy = 0.0
        # 亮度 / 对比度（-100 ~ 100，0 = 原图）；须在 _build_ui 之前定义
        self.v_bright   = tk.IntVar(value=0)
        self.v_contrast = tk.IntVar(value=0)
        _st = load_settings()
        # 丝印位号：字号（6~48）与整体位置偏移（屏幕像素，Ctrl+左键拖动微调），持久化到 pcba_settings.json
        try:
            _lsz = int(_st.get("label_size", 11))
        except Exception:
            _lsz = 11
        self._label_size = max(self._LABEL_SIZE_MIN, min(self._LABEL_SIZE_MAX, _lsz))
        try:
            self._label_off = [int(_st.get("label_dx", 0)), int(_st.get("label_dy", 0))]
        except Exception:
            self._label_off = [0, 0]
        self.v_label_size = tk.StringVar(value=str(self._label_size))
        # 三点对位弹窗模式（默认开启；可在「编辑」菜单关闭回退旧版）
        self.v_align_popup = tk.BooleanVar(
            value=bool(_st.get("align_popup", True)))

        self._build_menu()
        self._build_ui()
        self._bind()
        self._refresh_status()
        self._set_window_icon()

    # ---------------- 顶部菜单栏 ----------------
    def _build_menu(self):
        root = self.root
        menubar = tk.Menu(root)

        m_sys = tk.Menu(menubar, tearoff=0)
        m_sys.add_command(label="打开图片…", accelerator="Ctrl+O", command=lambda: self.load_image())
        m_sys.add_command(label="导入坐标…", accelerator="Ctrl+I", command=lambda: self.load_coords())
        m_sys.add_separator()
        m_sys.add_command(label="导出结果 XLSX…", accelerator="Ctrl+S", command=lambda: self.export_xlsx())
        m_sys.add_command(label="导出项目…", command=lambda: self.export_project())
        m_sys.add_command(label="导入项目…", command=lambda: self.import_project())
        m_sys.add_separator()
        m_sys.add_command(label="退出", command=root.quit)
        menubar.add_cascade(label="系统(S)", menu=m_sys)

        m_edit = tk.Menu(menubar, tearoff=0)
        m_edit.add_command(label="上一步", accelerator="↑", command=lambda: self.prev())
        m_edit.add_command(label="下一步", accelerator="↓", command=lambda: self.next_())
        m_edit.add_command(label="合格 OK", accelerator="Enter", command=lambda: self.mark(True))
        m_edit.add_command(label="不合格 NG", accelerator="空格", command=lambda: self.mark(False))
        m_edit.add_command(label="清除已检标记", command=lambda: self.clear_marks())
        m_edit.add_command(label="搜索位号…", accelerator="Ctrl+F", command=lambda: self._search_dialog())
        m_edit.add_separator()
        m_edit.add_command(label="开始对位", command=lambda: self.begin_align())
        m_edit.add_command(label="撤销上点", command=lambda: self.undo_align_pt())
        m_edit.add_command(label="清除对位", command=lambda: self.clear_align())
        m_edit.add_separator()
        m_edit.add_checkbutton(label="三点对位使用弹窗模式（取消 = 旧版）",
                               variable=self.v_align_popup,
                               command=self._on_align_popup_toggle)
        menubar.add_cascade(label="编辑(U)", menu=m_edit)

        m_win = tk.Menu(menubar, tearoff=0)
        m_win.add_command(label="复位整板视图", command=lambda: self._fit_view())
        m_win.add_command(label="放大", command=lambda: self._zoom_center(1.25))
        m_win.add_command(label="缩小", command=lambda: self._zoom_center(0.8))
        m_win.add_separator()
        m_win.add_command(label="重置丝印位号位置", command=lambda: self._reset_label_off())
        menubar.add_cascade(label="窗口(W)", menu=m_win)

        m_user = tk.Menu(menubar, tearoff=0)
        m_user.add_command(label="当前用户：%s（%s）" %
                            (getattr(App, "current_user", "-"), getattr(App, "current_role", "-")),
                           state="disabled")
        m_user.add_separator()
        m_user.add_command(label="修改密码…", command=lambda: self._change_pwd_dialog())
        if getattr(App, "current_role", "user") == "admin":
            m_user.add_command(label="用户管理…", command=lambda: self._user_mgmt_dialog())
        m_user.add_separator()
        m_user.add_command(label="注销 / 切换用户", command=lambda: self._relogin())
        menubar.add_cascade(label="我的账户", menu=m_user)

        m_help = tk.Menu(menubar, tearoff=0)
        m_help.add_command(label="图文使用说明", command=lambda: self.show_help_guide())
        m_help.add_command(label="文字版操作说明", command=lambda: self.show_help())
        m_help.add_command(label="关于", command=lambda: self._about_dialog())
        menubar.add_cascade(label="帮助", menu=m_help)

        root.config(menu=menubar)

    def _about_dialog(self):
        win = tk.Toplevel(self.root)
        win.title("About PCBA 首检确认工具 (FAI)")
        win.geometry("460x360")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        # 居中
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry("+%d+%d" % ((sw - 460) // 2, (sh - 360) // 2))

        tk.Label(win, text="PCBA 首检确认工具",
                 font=("Microsoft YaHei UI", 18, "bold"), fg="#e08a00").pack(pady=(28, 2))
        tk.Label(win, text="First Article Inspection (FAI)",
                 font=("Microsoft YaHei UI", 12), fg="#1a6fb5").pack(pady=(0, 22))

        info = [
            ("APP Version:", "  1.8.0 (2026.12.28)"),
            ("DB Version:", "  Local Users JSON"),
            ("Copyright:",     " @ 2026 林奇 / 技研新阳有限公司"),
        ]
        for k, v in info:
            row = tk.Frame(win)
            row.pack(pady=3)
            tk.Label(row, text=k, font=("Consolas", 11, "bold"), width=12, anchor="e").pack(side="left")
            tk.Label(row, text=v, font=("Consolas", 11)).pack(side="left")

        ttk.Button(win, text="OK", command=win.destroy).pack(pady=18)

        tk.Label(win, text="技研新阳有限公司",
                 font=("Microsoft YaHei UI", 12, "bold"), fg="#1a6fb5").pack()
        tk.Label(win, text="SHIN TECH Co., Ltd.",
                 font=("Microsoft YaHei UI", 9), fg="#666").pack(pady=(2, 0))
        tk.Label(win, text="微信：chenlinwx  |  仅供学习与工厂内部参考，禁止商用",
                 font=("Microsoft YaHei UI", 8), fg="#999").pack(side="bottom", pady=6)

    def _relogin(self):
        root = self.root
        root.withdraw()
        if login_dialog(root):
            root.deiconify()
            messagebox.showinfo("提示", "已切换到用户：%s" % getattr(App, "current_user", "-"),
                                parent=root)
            self._build_menu()
        else:
            root.deiconify()

    def _change_pwd_dialog(self):
        users = load_users()
        u = getattr(App, "current_user", None)
        if not u or u not in users:
            return
        win = tk.Toplevel(self.root)
        win.title("修改密码")
        win.geometry("380x260")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry("+%d+%d" % ((sw - 380) // 2, (sh - 260) // 2))
        ttk.Label(win, text="用户：" + u,
                  font=("Microsoft YaHei UI", 11)).pack(pady=(18, 10))
        ttk.Label(win, text="新密码：").pack()
        e1 = ttk.Entry(win, show="*", width=26, font=("Microsoft YaHei UI", 10))
        e1.pack(pady=4)
        ttk.Label(win, text="确认新密码：").pack(pady=(8, 0))
        e2 = ttk.Entry(win, show="*", width=26, font=("Microsoft YaHei UI", 10))
        e2.pack(pady=4)
        def ok():
            p1, p2 = e1.get(), e2.get()
            if not p1:
                messagebox.showinfo("提示", "密码不能为空", parent=win); return
            if p1 != p2:
                messagebox.showinfo("提示", "两次输入不一致", parent=win); return
            users[u]["pwd"] = p1
            save_users(users)
            messagebox.showinfo("成功", "密码已修改", parent=win)
            win.destroy()
        ttk.Button(win, text="确定", command=ok).pack(pady=16)
        e1.focus_set()

    def _user_mgmt_dialog(self):
        if getattr(App, "current_role", "user") != "admin":
            messagebox.showinfo("提示", "仅管理员可进入用户管理")
            return
        users = load_users()
        win = tk.Toplevel(self.root)
        win.title("用户管理（管理员）")
        win.geometry("420x320")
        win.transient(self.root)
        win.grab_set()
        lst = tk.Listbox(win, height=10, font=FONT_MONO)
        lst.pack(fill="both", expand=True, padx=10, pady=10)
        def refresh():
            lst.delete(0, "end")
            for name, info in users.items():
                lst.insert("end", "  %-16s  角色=%s" % (name, info.get("role", "user")))
        refresh()
        btns = tk.Frame(win); btns.pack(pady=6)
        def add():
            u = tk.simpledialog.askstring("新增用户", "用户名：", parent=win)
            if not u: return
            u = u.strip()
            if u in users:
                messagebox.showinfo("提示", "用户已存在", parent=win); return
            p = tk.simpledialog.askstring("新增用户", "初始密码：", parent=win, show="*")
            if not p: return
            users[u] = {"pwd": p, "role": "user"}
            save_users(users); refresh()
        def delete():
            sel = lst.curselection()
            if not sel: return
            name = list(users.keys())[sel[0]]
            if name == "admin":
                messagebox.showinfo("提示", "admin 不能删除", parent=win); return
            if name == getattr(App, "current_user", None):
                messagebox.showinfo("提示", "不能删除当前登录用户", parent=win); return
            if not messagebox.askyesno("确认", "删除用户 %s？" % name, parent=win): return
            del users[name]; save_users(users); refresh()
        ttk.Button(btns, text="新增", command=add).pack(side="left", padx=6)
        ttk.Button(btns, text="删除", command=delete).pack(side="left", padx=6)
        ttk.Button(btns, text="关闭", command=win.destroy).pack(side="left", padx=6)

    def _set_window_icon(self):
        """设置窗口标题栏左上角图标（开发态读脚本目录，打包态读临时目录）。"""
        import sys
        try:
            base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
            png = os.path.join(base, "app_icon.png")
            ico = os.path.join(base, "app_icon.ico")
            if os.path.exists(png):
                self._icon_img = tk.PhotoImage(file=png)
                self.root.iconphoto(True, self._icon_img)
            elif os.path.exists(ico):
                self.root.iconbitmap(default=ico)
        except Exception:
            pass

    # ---------------- 界面构建 ----------------
    def _build_ui(self):
        root = self.root
        root.grid_rowconfigure(0, weight=1)
        root.grid_rowconfigure(1, weight=0)
        root.grid_columnconfigure(0, weight=1)
        root.grid_columnconfigure(1, weight=0)

        # 主区：左 = 图片画布（大面积），右 = 点位坐标列表 + 全景图
        # 中间分隔条可用鼠标左右拖动，自由调整两侧宽度
        self.main = ttk.Panedwindow(root, orient="horizontal")
        self.main.grid(row=0, column=0, sticky="nsew")

        # 左：图片画布
        left = tk.Frame(self.main, bg=COL_CANVAS)
        left.grid_rowconfigure(0, weight=1)
        left.grid_columnconfigure(0, weight=1)
        self.canvas = tk.Canvas(left, bg=COL_CANVAS, highlightthickness=0,
                                cursor="crosshair")
        self.canvas.grid(row=0, column=0, sticky="nsew")

        # 右：上方点位坐标列表，下方全景图
        right = tk.Frame(self.main, width=630)
        right.grid_propagate(False)
        right.grid_rowconfigure(0, weight=1)
        right.grid_columnconfigure(0, weight=1)

        self.main.add(left, weight=3)
        self.main.add(right, weight=0)

        # 右-上：点位坐标列表
        ft = ttk.LabelFrame(right, text=" 点位坐标列表 ", padding=4)
        ft.grid(row=0, column=0, sticky="nsew", padx=8, pady=(8, 4))
        ft.grid_rowconfigure(0, weight=1)
        ft.grid_columnconfigure(0, weight=1)
        cols = ("no", "refdes", "x", "y", "rot", "mir", "result", "remark", "time")
        heads = ("序号", "位号", "X(mm)", "Y(mm)", "角度", "镜像", "结果", "备注", "确认时间")
        widths = (55, 95, 95, 95, 62, 62, 70, 220, 130)
        self.tree = ttk.Treeview(ft, columns=cols, show="headings", height=12)
        self._tcols = cols          # 当前列定义（导入文件后按原始表头重建）
        for c, h, w in zip(cols, heads, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, anchor="w" if c in ("remark", "time") else "center")
        vs = ttk.Scrollbar(ft, orient="vertical", command=self.tree.yview)
        hs = ttk.Scrollbar(ft, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        self.tree.tag_configure("OK", foreground="#1a7f37")
        self.tree.tag_configure("NG", foreground="#d1242f")

        # 右-下：全景图
        f5 = ttk.LabelFrame(right, text=" 全景（点击可跳转） ", padding=6)
        f5.grid(row=1, column=0, sticky="sew", padx=8, pady=(4, 8))
        self.mm_canvas = tk.Canvas(f5, width=200, height=150, bg="#16191d",
                                   highlightthickness=0)
        self.mm_canvas.pack(fill="both", expand=True)
        self.mm_canvas.bind("<Button-1>", self._mm_click)

        # 底部：功能设置区域（横向）
        bottom = ttk.Frame(root)
        bottom.grid(row=1, column=0, columnspan=2, sticky="ew", padx=8, pady=(0, 8))
        bottom.grid_rowconfigure(0, weight=1)      # 子区块整体拉伸，高度由本节锁定
        bottom.grid_columnconfigure(0, weight=5)
        bottom.grid_columnconfigure(1, weight=6)
        bottom.grid_columnconfigure(2, weight=5)
        bottom.grid_columnconfigure(3, weight=4)
        self.bottom = bottom                       # 底部功能区整体（高度锁定，操作时不再上下跳）

        # 1) 文件
        f1 = ttk.LabelFrame(bottom, text=" 文件 ", padding=8)
        f1.grid(row=0, column=0, sticky="nsew", padx=(0, 4))
        f1.grid_columnconfigure(0, weight=1)
        bt = ttk.Frame(f1)
        bt.grid(row=0, column=0, sticky="ew")
        ttk.Button(bt, text="打开图片", command=self.load_image).pack(side="left", expand=True, fill="x", padx=(0, 3))
        ttk.Button(bt, text="导入坐标", command=self.load_coords).pack(side="left", expand=True, fill="x", padx=(0, 3))
        ttk.Button(bt, text="导入项目", command=self.import_project).pack(side="left", expand=True, fill="x", padx=(0, 3))
        ttk.Button(bt, text="导出项目", command=self.export_project).pack(side="left", expand=True, fill="x")
        # 宽度固定（width 为字符单位）：文件名长短不再改变区块宽度
        self.lbl_img = ttk.Label(f1, text="图片：未加载", font=FONT_S, width=48, anchor="w")
        self.lbl_img.grid(row=1, column=0, sticky="w", pady=(4, 0))
        self.lbl_crd = ttk.Label(f1, text="坐标：未导入", font=FONT_S, width=48, anchor="w")
        self.lbl_crd.grid(row=2, column=0, sticky="w")
        sr = ttk.Frame(f1)
        sr.grid(row=3, column=0, sticky="ew", pady=(6, 0))
        ttk.Label(sr, text="搜索位号", font=FONT_S).pack(side="left")
        self.e_search = ttk.Entry(sr, font=FONT_MONO)
        self.e_search.pack(side="left", fill="x", expand=True, padx=4)
        self.e_search.bind("<KeyRelease>", lambda e: self._search_autocomplete())
        self.e_search.bind("<Return>", lambda e: (self.search_jump(), "break")[1])
        ttk.Button(sr, text="定位", width=5, command=self.search_jump).pack(side="left")

        # 亮度 / 对比度调整（作用于整体图片显示，方便目视确认）
        adj = ttk.Frame(f1)
        adj.grid(row=4, column=0, sticky="ew", pady=(6, 0))
        ttk.Label(adj, text="亮度", font=FONT_S).pack(side="left")
        ttk.Scale(adj, from_=-100, to=100, variable=self.v_bright,
                  command=lambda e: self._render()).pack(side="left", fill="x", expand=True, padx=4)
        ttk.Label(adj, text="对比度", font=FONT_S).pack(side="left")
        ttk.Scale(adj, from_=-100, to=100, variable=self.v_contrast,
                  command=lambda e: self._render()).pack(side="left", fill="x", expand=True, padx=4)

        # 2) 三点对位
        f2 = ttk.LabelFrame(bottom, text=" 三点对位（镜像 / 旋转 / 偏移 自动计算） ", padding=8)
        f2.grid(row=0, column=1, sticky="nsew", padx=4)
        f2.grid_columnconfigure(1, weight=1)
        self.cb1 = ttk.Combobox(f2, font=FONT_MONO, width=9)
        self.cb2 = ttk.Combobox(f2, font=FONT_MONO, width=9)
        self.cb3 = ttk.Combobox(f2, font=FONT_MONO, width=9)
        self.e_x1 = ttk.Entry(f2, width=9, font=FONT_MONO)
        self.e_y1 = ttk.Entry(f2, width=9, font=FONT_MONO)
        self.e_x2 = ttk.Entry(f2, width=9, font=FONT_MONO)
        self.e_y2 = ttk.Entry(f2, width=9, font=FONT_MONO)
        self.e_x3 = ttk.Entry(f2, width=9, font=FONT_MONO)
        self.e_y3 = ttk.Entry(f2, width=9, font=FONT_MONO)
        ttk.Label(f2, text="", width=3).grid(row=0, column=0)
        ttk.Label(f2, text="位号", font=FONT_S).grid(row=0, column=1, sticky="w")
        ttk.Label(f2, text="X(px)", font=FONT_S).grid(row=0, column=2, sticky="w", padx=(0, 2))
        ttk.Label(f2, text="Y(px)", font=FONT_S).grid(row=0, column=3, sticky="w")
        for i, (lbl, cb, ex, ey) in enumerate(
                zip(("P1", "P2", "P3"),
                    (self.cb1, self.cb2, self.cb3),
                    (self.e_x1, self.e_x2, self.e_x3),
                    (self.e_y1, self.e_y2, self.e_y3)), start=1):
            ttk.Label(f2, text=lbl, width=3).grid(row=i, column=0, sticky="w")
            cb.grid(row=i, column=1, sticky="ew", padx=(0, 4), pady=1)
            cb.bind("<KeyRelease>", lambda e, c=cb, k=i - 1: self._cb_autocomplete(c, k))
            cb.bind("<Return>", lambda e, k=i - 1: (self._confirm_align_ref(k), "break")[1])
            cb.bind("<<ComboboxSelected>>", lambda e, k=i - 1: self._confirm_align_ref(k))
            ex.grid(row=i, column=2, padx=(0, 2), pady=1)
            ey.grid(row=i, column=3, pady=1)
        bt2 = ttk.Frame(f2)
        bt2.grid(row=4, column=0, columnspan=4, sticky="ew", pady=(4, 0))
        ttk.Button(bt2, text="开始对位", command=self.begin_align).pack(side="left", expand=True, fill="x", padx=(0, 3))
        ttk.Button(bt2, text="撤销上点", command=self.undo_align_pt).pack(side="left", expand=True, fill="x", padx=(0, 3))
        ttk.Button(bt2, text="清除对位", command=self.clear_align).pack(side="left", expand=True, fill="x")
        # 状态/参数文字放在固定高度容器里，避免文字行数变化导致底部区域整体上下跳动
        hold_a = tk.Frame(f2, height=54)
        hold_a.grid(row=5, column=0, columnspan=4, sticky="ew", pady=(4, 0))
        hold_a.grid_propagate(False)
        hold_a.grid_columnconfigure(0, weight=1)
        self.lbl_align = ttk.Label(hold_a, text="① 位号可直接键盘输入（如 C210，自动补全）→ ② 点“开始对位” → ③ 点击图片自动填 X/Y，或直接手输像素坐标",
                                   font=FONT_S, foreground="#555555", justify="left", anchor="nw", wraplength=430)
        self.lbl_align.grid(row=0, column=0, sticky="nsew")
        hold_p = tk.Frame(f2, height=36)
        hold_p.grid(row=6, column=0, columnspan=4, sticky="ew")
        hold_p.grid_propagate(False)
        hold_p.grid_columnconfigure(0, weight=1)
        self.lbl_param = ttk.Label(hold_p, text="", font=FONT_S, foreground="#1a6fb5",
                                   justify="left", anchor="nw", wraplength=430)
        self.lbl_param.grid(row=0, column=0, sticky="nsew")
        # 布局稳定：等窗口第一次真正拿到尺寸后锁定底部功能区（高度 + 四块宽度）
        self._bottom_frozen = False
        root.bind("<Configure>", self._on_layout_first, add="+")

        # 3) 检查确认
        f3 = ttk.LabelFrame(bottom, text=" 检查确认（严格按坐标顺序） ", padding=8)
        f3.grid(row=0, column=2, sticky="nsew", padx=4)
        f3.grid_columnconfigure(0, weight=1)
        self.lbl_cur = ttk.Label(f3, text="--", font=FONT_BIG, foreground=COL_CUR, width=8, anchor="w")
        self.lbl_cur.grid(row=0, column=0, sticky="w")
        self.lbl_info = ttk.Label(f3, text="尚未导入坐标", font=FONT_S, foreground="#444444", width=46, anchor="w")
        self.lbl_info.grid(row=1, column=0, sticky="w", pady=(0, 4))
        bt3 = ttk.Frame(f3)
        bt3.grid(row=2, column=0, sticky="ew")
        self.btn_ok = ttk.Button(bt3, text="合格  OK  (Enter)", command=lambda: self.mark(True))
        self.btn_ok.pack(side="left", expand=True, fill="x", padx=(0, 3))
        self.btn_ng = ttk.Button(bt3, text="不合格 NG  (空格)", command=lambda: self.mark(False))
        self.btn_ng.pack(side="left", expand=True, fill="x")
        rk = ttk.Frame(f3)
        rk.grid(row=3, column=0, sticky="ew", pady=(4, 0))
        ttk.Label(rk, text="备注").pack(side="left")
        self.entry_remark = ttk.Entry(rk)
        self.entry_remark.pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(rk, text="保存", width=5, command=self.save_remark).pack(side="left")
        self.prog = ttk.Progressbar(f3, maximum=100)
        self.prog.grid(row=4, column=0, sticky="ew", pady=(6, 2))
        self.lbl_prog = ttk.Label(f3, text="", font=FONT_S, foreground="#333333", width=42, anchor="w")
        self.lbl_prog.grid(row=5, column=0, sticky="w")

        # 4) 显示选项 + 导出
        f4 = ttk.LabelFrame(bottom, text=" 显示选项 + 导出 ", padding=8)
        f4.grid(row=0, column=3, sticky="nsew", padx=(4, 0))
        self.v_cross = tk.BooleanVar(value=True)
        self.v_box   = tk.BooleanVar(value=False)
        self.v_label = tk.BooleanVar(value=True)
        self.v_rot   = tk.BooleanVar(value=False)
        # v1.6.7：默认只勾「中心十字」+「丝印位号」，其余显示选项默认关闭
        self.v_done  = tk.BooleanVar(value=False)
        self.v_all   = tk.BooleanVar(value=False)
        cb4 = ttk.Frame(f4)
        cb4.grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(cb4, text="中心十字", variable=self.v_cross,
                        command=self._refresh_overlays).grid(row=0, column=0, sticky="w", padx=(0, 4))
        ttk.Checkbutton(cb4, text="方框", variable=self.v_box,
                        command=self._refresh_overlays).grid(row=0, column=1, sticky="w", padx=(0, 4))
        ttk.Checkbutton(cb4, text="丝印位号", variable=self.v_label,
                        command=self._refresh_overlays).grid(row=0, column=2, sticky="w", padx=(0, 2))
        # 丝印位号字号调节：数值输入框 + 上下增减按钮（Spinbox），改动即时重画标注（实时生效）
        sz = ttk.Frame(cb4)
        sz.grid(row=0, column=3, sticky="w", padx=(0, 4))
        ttk.Label(sz, text="字号", font=FONT_S).pack(side="left")
        self.sp_label_size = ttk.Spinbox(sz, from_=self._LABEL_SIZE_MIN, to=self._LABEL_SIZE_MAX,
                                         increment=1, width=3, font=FONT_MONO, justify="center",
                                         textvariable=self.v_label_size,
                                         command=self._apply_label_size)
        self.sp_label_size.pack(side="left", padx=(3, 0))
        self.sp_label_size.bind("<Return>", lambda e: (self._apply_label_size(), "break")[1])
        self.sp_label_size.bind("<FocusOut>", lambda e: self._apply_label_size())
        self.sp_label_size.bind("<KeyRelease>", self._on_label_size_key)
        ttk.Checkbutton(cb4, text="旋转指示", variable=self.v_rot,
                        command=self._refresh_overlays).grid(row=1, column=0, sticky="w", padx=(0, 4), pady=(2, 0))
        ttk.Checkbutton(cb4, text="已检标记(OK绿/NG红)", variable=self.v_done,
                        command=self._refresh_overlays).grid(row=1, column=1, columnspan=2, sticky="w", padx=(0, 4), pady=(2, 0))
        ttk.Checkbutton(cb4, text="显示全部点位", variable=self.v_all,
                        command=self._refresh_overlays).grid(row=1, column=3, sticky="w", pady=(2, 0))
        f6 = ttk.Frame(f4)
        f6.grid(row=1, column=0, sticky="ew", pady=(4, 0))
        f6.grid_columnconfigure(0, weight=1)
        ttk.Button(f6, text="导出结果 XLSX（NG 附截图）", command=self.export_xlsx).grid(row=0, column=0, sticky="ew")
        ttk.Button(f6, text="操作说明", command=self.show_help).grid(row=0, column=1, sticky="ew", padx=(6, 0))
        ttk.Label(f6, text="↑/↓ 切换(确认OK)  跳点位查看即判OK  空格=NG  Enter=OK\n滚轮缩放  左键拖动平移  Ctrl+拖动移动丝印位号    右键撤销对位点",
                  font=FONT_S, foreground="#777777", justify="left").grid(row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))

    def _on_layout_first(self, e=None):
        """第一次拿到真实窗口尺寸后，延迟锁定底部功能区高度。"""
        if getattr(self, "_bottom_frozen", False):
            return
        try:
            w, h = self.root.winfo_width(), self.root.winfo_height()
        except Exception:
            return
        if w < 400 or h < 300:
            return
        self._bottom_frozen = True
        self.root.after(120, self._freeze_bottom)

    def _freeze_bottom(self):
        """锁定底部功能区整体高度：打开图片 / 开始对位 / 状态文字变化时画面不再上下抖动。"""
        b = getattr(self, "bottom", None)
        if b is None:
            return
        self.root.update_idletasks()
        # 1) 提示文字容器按当前真实宽度留够行高（只算一次，之后高度不变）
        for holder, lab, base in ((self.lbl_align.master, self.lbl_align, 56),
                                  (self.lbl_param.master, self.lbl_param, 36)):
            try:
                holder.configure(height=max(base, lab.winfo_reqheight() + 6))
            except Exception:
                pass
        # 2) 用最长状态文字预演一次，取功能区所需的最大高度并锁死
        keep = (self.lbl_img.cget("text"), self.lbl_crd.cget("text"),
                self.lbl_cur.cget("text"), self.lbl_info.cget("text"),
                self.lbl_prog.cget("text"))
        self.lbl_img.config(text="图片：XXXXXXXXXXXXXXXXXXXXXXXX.jpg   (99999×99999)")
        self.lbl_crd.config(text="坐标：XXXXXXXXXXXXXXXXXXXXXXXX.xlsx   （9999 个元件）")
        self.lbl_cur.config(text="C9999")
        self.lbl_info.config(text="第 9999 / 9999 个    X=999999.999  Y=999999.999  角度 999°")
        self.lbl_prog.config(text="已确认 9999 / 9999   （OK 9999 ｜ NG 9999）")
        self.root.update_idletasks()
        h = max(b.winfo_reqheight(), 230)
        b.grid_propagate(False)
        b.configure(height=h)
        self.lbl_img.config(text=keep[0])
        self.lbl_crd.config(text=keep[1])
        self.lbl_cur.config(text=keep[2])
        self.lbl_info.config(text=keep[3])
        self.lbl_prog.config(text=keep[4])
        self.root.update_idletasks()

    def _refresh_overlays(self):
        """只重画标注层（不动底图）：字号 / 位号偏移 / 显示选项切换时即时生效且不卡。"""
        if self.img is None:
            return
        try:
            self.canvas.delete("ovl")
            self._draw_overlays()
        except Exception:
            pass

    def _apply_label_size(self):
        """丝印位号字号：解析输入框数值并限制在 6~48，立即重画标注并保存设置。"""
        raw = str(self.v_label_size.get()).strip()
        try:
            v = int(float(raw))
        except Exception:
            v = self._label_size
        v = max(self._LABEL_SIZE_MIN, min(self._LABEL_SIZE_MAX, v))
        changed = (v != self._label_size) or (raw != str(v))
        self._label_size = v
        if raw != str(v):
            self.v_label_size.set(str(v))
        if changed:
            save_settings({"label_size": v})
            self._refresh_overlays()

    def _on_label_size_key(self, e):
        """字号输入框实时输入：输入合法数字立即生效（不等到回车）；回车/失焦时再兜底校正。"""
        if e is not None and getattr(e, "keysym", "") in ("Up", "Down", "Return"):
            return
        raw = str(self.v_label_size.get()).strip()
        if raw.isdigit():
            v = int(raw)
            if self._LABEL_SIZE_MIN <= v <= self._LABEL_SIZE_MAX and v != self._label_size:
                self._label_size = v
                self._refresh_overlays()

    def _reset_label_off(self):
        """菜单「重置丝印位号位置」：位号文字偏移归零。"""
        self._label_off = [0, 0]
        save_settings({"label_dx": 0, "label_dy": 0})
        self._refresh_overlays()

    def _bind(self):
        root = self.root
        root.bind("<Up>", lambda e: self._key_arrow(-1))
        root.bind("<Down>", lambda e: self._key_arrow(1))
        root.bind("<Return>", self._key_return)
        root.bind("<space>", self._key_space)
        root.bind("<Escape>", self._key_escape)
        root.bind("<Control-o>", lambda e: self.load_image())
        root.bind("<Control-i>", lambda e: self.load_coords())
        root.bind("<Control-s>", lambda e: self.export_xlsx())
        self.entry_remark.bind("<Return>", lambda e: (self.save_remark(), "break")[1])

        c = self.canvas
        c.bind("<ButtonPress-1>", self._on_press)
        c.bind("<B1-Motion>", self._on_drag)
        c.bind("<ButtonRelease-1>", self._on_release)
        c.bind("<MouseWheel>", self._on_wheel)
        c.bind("<Button-3>", self._on_right)
        c.bind("<Motion>", self._on_motion)
        c.bind("<Configure>", lambda e: self._on_configure())
        self.tree.bind("<<TreeviewSelect>>", self._tree_select)

    def _key_arrow(self, delta):
        if not self._key_guard(("entry", "tree")):
            return
        if delta < 0:
            self.prev()
        else:
            self.next_()

    # ---------------- 文件加载 ----------------
    def _open_rgb_image(self, src):
        """打开图片并转 RGB。src 可以是路径或二进制流。
        超大图（3 亿像素级相机图）正常解码；万一内存不足，自动按 1/2~1/8 解码兜底。
        返回 (Image, 相对原图的比例)，比例 1.0 表示原分辨率。"""
        im = Image.open(src)
        try:
            im = ImageOps.exif_transpose(im)        # 处理相机方向
        except Exception:
            pass
        if im.mode != "RGB":
            im = im.convert("RGB")
        return im, 1.0

    def _open_rgb_image_safe(self, src):
        """在 _open_rgb_image 外面套一层：内存不足时用 JPEG 降采样模式重开。"""
        try:
            return self._open_rgb_image(src)
        except MemoryError:
            if not isinstance(src, str):
                raise
            ow, oh = Image.open(src).size
            im = Image.open(src)
            try:
                im.draft("RGB", (max(1, ow // 2), max(1, oh // 2)))
            except Exception:
                pass
            im.load()
            if im.mode != "RGB":
                im = im.convert("RGB")
            return im, im.width / float(ow)

    def load_image(self, path=None):
        if path is None:
            path = filedialog.askopenfilename(
                title="选择 PCB 高清图片",
                filetypes=[("图片文件", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.webp"), ("所有文件", "*.*")])
            if not path:
                return
        try:
            self.root.configure(cursor="watch")
            self.lbl_img.config(text="图片：正在解码（超大图需数秒）…")
            self.root.update_idletasks()
        except Exception:
            pass
        try:
            img, dscale = self._open_rgb_image_safe(path)
        except Exception as ex:
            msg = f"图片打开失败：\n{ex}"
            txt = str(ex).lower()
            if "decompression bomb" in txt or "exceeds limit" in txt:
                msg += ("\n\n该图片像素数超过工具上限（约 12 亿像素）。\n"
                        "请先用 Photoshop / 看图软件把图片另存为较小尺寸，或裁掉不需要的区域后再导入。")
            elif "memory" in txt:
                msg += ("\n\n内存不足：请关闭其它占用内存的程序后重试，"
                        "或用看图软件把图片缩到 1/2 尺寸再导入。")
            messagebox.showerror("错误", msg)
            try:
                self.root.configure(cursor="")
            except Exception:
                pass
            return
        self.img = img
        self.img_path = path
        self._reset_view()
        self._reset_align()
        suffix = f"   ({img.width}×{img.height})"
        if dscale < 1.0:
            suffix += f"  已降采样 {int(dscale * 100)}%"
        self.lbl_img.config(text=_file_label("图片：", os.path.basename(path), suffix, 48))
        self._make_minimap()
        try:
            self.root.configure(cursor="")
        except Exception:
            pass
        self.root.update_idletasks()
        self._fit_view()
        self.canvas.focus_set()
        if dscale < 1.0:
            messagebox.showwarning("提示", "图片像素过多、内存不足，已按 %.0f%% 分辨率载入，"
                                             "细节精度会略低。" % (dscale * 100))

    def load_coords(self, path=None):
        if path is None:
            path = filedialog.askopenfilename(
                title="导入元件坐标文件",
                filetypes=[("坐标文件", "*.txt *.csv *.dat *.pos *.xlsx *.xlsm"),
                           ("Excel 文件", "*.xlsx *.xlsm"),
                           ("所有文件", "*.*")])
            if not path:
                return
        try:
            rows, headers = parse_coord_file(path)
        except Exception as ex:
            messagebox.showerror("错误", f"坐标文件解析失败：\n{ex}")
            return
        self.coords = rows
        self.coord_headers = headers
        self.coord_path = path
        self.cur = -1
        self._reset_align()
        self._fill_combos()
        self._fill_table()
        self.lbl_crd.config(text=_file_label("坐标：", os.path.basename(path),
                                             f"   （{len(rows)} 个元件）", 48))
        self._refresh_status()
        self.canvas.focus_set()

    # ---------------- 对位 ----------------
    def _reset_align(self):
        self._pop_close()                  # 任何对位重置都先关掉弹窗，避免残留
        self.transform = None
        self.align_mode = False
        self.align_refs = []
        self.align_pts = []
        self.align_confirmed = [False, False, False]
        for ex, ey in ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3)):
            ex.delete(0, "end")
            ey.delete(0, "end")
        self.lbl_param.config(text="")
        self._align_status("① 各行输入位号后按回车确认（可键盘输入，自动补全）→ ② 点“开始对位” → ③ 移动大图到目标位置，双击图片对应点位即录入 X/Y（单击也可）", "#555555")
        self._render()

    def _align_status(self, text, color="#555555"):
        self.lbl_align.config(text=text, foreground=color)

    def _read_align_entries(self):
        """从 P1/P2/P3 的 X/Y 输入框读取像素坐标；未填齐或非法返回 None。"""
        vals = []
        for ex, ey in ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3)):
            x = ex.get().strip()
            y = ey.get().strip()
            if not x and not y:
                vals.append(None)
                continue
            try:
                vals.append((float(x), float(y)))
            except ValueError:
                return None
        if any(v is None for v in vals):
            return None
        return vals

    def _read_align_partial(self):
        """读取 P1/P2/P3 的 X/Y：返回三元素列表，未填项为 None（部分填齐也可用）。"""
        vals = []
        for ex, ey in ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3)):
            x = ex.get().strip()
            y = ey.get().strip()
            if not x and not y:
                vals.append(None)
                continue
            try:
                vals.append((float(x), float(y)))
            except ValueError:
                vals.append(None)
        return vals

    def _fill_align_entry(self, i, ix, iy):
        """把图片点击坐标回显到第 i 个 P 的输入框。"""
        ex = (self.e_x1, self.e_x2, self.e_x3)[i]
        ey = (self.e_y1, self.e_y2, self.e_y3)[i]
        for w, v in ((ex, ix), (ey, iy)):
            w.delete(0, "end")
            w.insert(0, "%.1f" % v)

    def _cb_autocomplete(self, cb, k=-1):
        """位号输入框自动补全：输入前缀时自动补全为坐标文件中的完整位号。
        精确匹配优先：若坐标文件中存在与输入完全相同的位号（如 D1），保持原样不补全，
        避免被其他前缀相同但顺序靠前的位号（如 D113）覆盖。补全后需回车确认。"""
        if not self.coords:
            return
        txt = cb.get()
        if not txt:
            return
        up = txt.upper()
        # 第一遍：精确匹配存在 → 保持用户输入
        for r in self.coords:
            if r["refdes"].upper() == up:
                return
        # 第二遍：无精确匹配才做前缀补全（第一个命中）
        for r in self.coords:
            ref = r["refdes"]
            if ref.upper().startswith(up) and len(ref) > len(txt):
                cb.set(ref)
                cb.icursor("end")
                try:
                    cb.selection_range(len(txt), "end")   # 高亮补全部分，继续输入可替换
                except Exception:
                    pass
                if 0 <= k < 3:
                    self.align_confirmed[k] = False       # 文本被改动 → 需重新回车确认
                return

    def _confirm_align_ref(self, i):
        """回车 / 下拉选择后确认 P{i+1} 位号：校验存在后标记已确认，提示下一步双击图片。"""
        cb = (self.cb1, self.cb2, self.cb3)[i]
        ref = cb.get().strip()
        if not ref:
            self._align_status(f"请先在 P{i + 1} 行输入位号（回车确认）", COL_WAIT)
            return False
        if self._find_ref(ref) is None:
            messagebox.showinfo("提示", f"位号 {ref} 不在坐标文件中，请检查输入")
            self.align_confirmed[i] = False
            return False
        self.align_confirmed[i] = True
        if self.align_mode:
            self._align_status(f"P{i + 1} 位号 {ref} 已确认 ✓  请双击图片上对应位置确认坐标（单击也可，右键可撤销）", "#1a6fb5")
        return True

    def _fill_combos(self):
        refs = [r["refdes"] for r in self.coords]
        for cb in (self.cb1, self.cb2, self.cb3):
            cb["values"] = refs
            cb.set("")                     # 位号初始为空，由用户自行选择
        self.align_confirmed = [False, False, False]

    def _find_ref(self, refdes):
        up = refdes.strip().upper()
        for r in self.coords:
            if r["refdes"].upper() == up:
                return r
        return None

    def _search_autocomplete(self):
        """搜索框自动补全：输入前缀时自动补全为完整位号。
        精确匹配优先，避免输入 D1 时被 D113 等前缀位号抢先补全。"""
        if not self.coords:
            return
        txt = self.e_search.get().strip()
        if not txt:
            return
        up = txt.upper()
        for r in self.coords:
            if r["refdes"].upper() == up:
                return                       # 已完整输入，不动
        for r in self.coords:
            ref = r["refdes"]
            if ref.upper().startswith(up) and len(ref) > len(txt):
                self.e_search.delete(0, "end")
                self.e_search.insert(0, ref)
                self.e_search.icursor("end")
                try:
                    self.e_search.selection_range(len(txt), "end")
                except Exception:
                    pass
                return

    def search_jump(self):
        """按位号搜索并跳转到对应点位（画面居中 + 表格选中）。"""
        if not self.coords:
            messagebox.showinfo("提示", "请先导入坐标文件")
            return
        txt = self.e_search.get().strip()
        if not txt:
            messagebox.showinfo("提示", "请输入要搜索的位号，如 C210")
            return
        up = txt.upper()
        idx = None
        for i, r in enumerate(self.coords):
            if r["refdes"].upper() == up:
                idx = i
                break
        if idx is None:                        # 未精确命中 → 前缀匹配第一个
            for i, r in enumerate(self.coords):
                if r["refdes"].upper().startswith(up):
                    idx = i
                    break
        if idx is None:
            messagebox.showinfo("提示", f"未找到位号 {txt}")
            return
        self.select(idx, viewed=True)
        self.canvas.focus_set()

    def _search_dialog(self):
        """菜单「编辑 → 搜索位号…」弹出小窗输入位号并跳转。"""
        if not self.coords:
            messagebox.showinfo("提示", "请先导入坐标文件")
            return
        win = tk.Toplevel(self.root)
        win.title("搜索位号")
        win.geometry("320x130")
        win.resizable(False, False)
        win.transient(self.root)
        win.grab_set()
        win.update_idletasks()
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry("+%d+%d" % ((sw - 320) // 2, (sh - 130) // 2))
        ttk.Label(win, text="输入位号（如 C210、R1、U5）：",
                  font=("Microsoft YaHei UI", 10)).pack(pady=(16, 6))
        e = ttk.Entry(win, font=("Consolas", 12), justify="center")
        e.pack(pady=4, padx=20, fill="x")
        e.focus_set()
        def go():
            txt = e.get().strip()
            if not txt:
                return
            self.e_search.delete(0, "end")
            self.e_search.insert(0, txt)
            win.destroy()
            self.search_jump()
        ttk.Button(win, text="定位", command=go).pack(pady=10)
        e.bind("<Return>", lambda ev: go())

    def begin_align(self):
        if self.img is None:
            messagebox.showinfo("提示", "请先打开 PCB 图片")
            return
        if not self.coords:
            messagebox.showinfo("提示", "请先导入坐标文件")
            return
        if bool(self.v_align_popup.get()):
            # 弹窗模式：弹出对位小窗，从第 1 点开始按序操作
            self._popup_begin_align()
            return
        # 旧版模式：行为与原逻辑保持一致（先确保弹窗已关闭、无残留状态）
        self._pop_close()
        refs = [cb.get().strip() for cb in (self.cb1, self.cb2, self.cb3)]
        self.align_refs = refs
        self.align_pts = []
        self.align_mode = True
        pts = self._read_align_entries()
        if pts is not None:
            # 手输坐标已填齐：直接对位
            self.align_pts = pts
            self.compute_align()
            return
        self.canvas.focus_set()
        self._align_status("在 P1 行输入位号后按回车确认，移动大图到目标位置，双击图片对应点位确认坐标（单击也可，右键可撤销）", COL_WAIT)
        self._render()

    def undo_align_pt(self):
        if not self.align_mode:
            return
        if self._pop_active():
            self._pop_undo()
            return
        # 清空最后一个已填写的 P 输入框
        for ex, ey in reversed(((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3))):
            if ex.get().strip() or ey.get().strip():
                ex.delete(0, "end")
                ey.delete(0, "end")
                break
        self.align_pts = [p for p in self._read_align_partial() if p]
        k = len(self.align_pts)
        if k == 0:
            self._align_status("在 P1 行输入位号后按回车确认，移动大图到目标位置，双击图片对应点位确认坐标（单击也可，右键可撤销）", COL_WAIT)
        elif k < 3:
            self._align_status(f"接着在 P{k + 1} 行输入位号并按回车确认，再双击图片对应点位（右键可撤销）", COL_WAIT)
        self._render()

    def clear_align(self):
        self._pop_close()
        self.align_mode = False
        self._reset_align()

    def compute_align(self):
        # 位号以输入框当前内容为准（可在填点过程中逐个修改）
        refs = [cb.get().strip() for cb in (self.cb1, self.cb2, self.cb3)]
        if any(not r for r in refs) or len(set(refs)) < 3:
            messagebox.showinfo("提示", "请为 P1/P2/P3 填写 3 个不同的位号（可直接键盘输入，如 C210）")
            return False
        for r in refs:
            if self._find_ref(r) is None:
                messagebox.showinfo("提示", f"位号 {r} 不在坐标文件中，请检查输入")
                return False
        self.align_refs = refs
        pts = self._read_align_entries()
        if pts is None:
            messagebox.showinfo("提示", "请为 P1/P2/P3 填齐 X/Y 坐标（双击图片可自动填入）")
            return False
        self.align_pts = pts
        src, dst = [], []
        for ref, (ix, iy) in zip(self.align_refs, self.align_pts):
            row = self._find_ref(ref)
            if row is None:
                return False
            src.append((row["x"], row["y"]))
            dst.append((ix, iy))
        t = affine_from_3pts(src, dst)
        if t is None:
            messagebox.showerror("错误", "三点过于集中或重合，无法计算变换")
            return False
        # 计算三点回投误差（仿射为精确解，误差应≈0；此处仅作展示与校验）
        err = 0.0
        for (rx, ry), (ix, iy) in zip(src, dst):
            px, py = transform_point(t, rx, ry)
            err = max(err, math.hypot(px - ix, py - iy))
        t["err_px"] = err
        self.transform = t
        self.align_mode = False
        self.align_pts = []
        self.cur = -1
        self._pop_close()                  # 对位完成：弹窗自动消失
        mirror = "是（镜像面）" if t["mirrored"] else "否"
        self._align_status("对位完成：镜像 %s ｜ 旋转 %.2f° ｜ X 比例 %.3f × Y 比例 %.3f px/mm ｜ 三点误差 %.2f px"
                           % (mirror, t["angle_deg"], t["sx"], t["sy"], t["err_px"]), "#1a6fb5")
        self.select(0)
        self._render()
        self.canvas.focus_set()
        return True

    # ---------------- 三点对位 · 弹窗模式 ----------------
    def _on_align_popup_toggle(self):
        """设置项切换：关闭弹窗模式时立即清理弹窗与对位状态，回退旧版逻辑。"""
        on = bool(self.v_align_popup.get())
        save_settings({"align_popup": on})
        if not on:
            self.clear_align()
            self._align_status("已关闭弹窗模式（旧版）：在各行输入位号回车 → 点“开始对位” → 单击图片取点", "#555555")
        else:
            self._align_status("已开启弹窗模式：点“开始对位”弹出对位小窗（输入位号回车 → 双击图片取点）", "#1a6fb5")

    def _pop_active(self):
        w = getattr(self, "_pop_win", None)
        try:
            return w is not None and bool(w.winfo_exists())
        except Exception:
            return False

    def _pop_close(self):
        """仅关闭对位弹窗并清掉弹窗内部状态（不改动对位数据）。"""
        w = getattr(self, "_pop_win", None)
        self._pop_win = None
        self._pop_entries = []
        self._pop_marks = []
        self._pop_hint = None
        self._pop_refs = ["", "", ""]
        self._pop_row = 0
        self._pop_last_click = None
        if w is not None:
            try:
                if w.winfo_exists():
                    w.destroy()
            except Exception:
                pass

    def _pop_cancel(self):
        """关闭弹窗（X / Esc）= 取消对位并清空状态，不残留弹窗模式状态。"""
        self.clear_align()

    def _popup_begin_align(self):
        """弹窗模式：清空上次状态 → 弹出对位小窗 → 从第 1 点开始。"""
        self._pop_close()
        for cb in (self.cb1, self.cb2, self.cb3):
            cb.set("")
        for ex, ey in ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3)):
            ex.delete(0, "end")
            ey.delete(0, "end")
        self.align_confirmed = [False, False, False]
        self.align_refs = []
        self.align_pts = []
        self._pop_row = 0
        self.align_mode = True
        self._pop_build()
        self._pop_highlight()
        self._align_status("弹窗模式：① 移动大图到目标点位 → ② 在弹窗输入位号按回车 → ③ 双击图片上该点中心；依次完成 3 点", COL_WAIT)
        self._pop_info("从第 1 点开始：先在弹窗输入位号回车，再双击图片上该点中心")
        self._render()
        self._pop_focus_current()

    def _pop_build(self):
        win = tk.Toplevel(self.root)
        self._pop_win = win
        win.title("三点对位")
        # transient 让弹窗始终浮在主窗口上方；【不 grab_set】，操作时可自由拖动 / 缩放图片
        win.transient(self.root)
        win.resizable(False, False)
        win.configure(bg="#f5f5f5")
        try:
            if getattr(self, "_icon_img", None) is not None:
                win.iconphoto(False, self._icon_img)
        except Exception:
            pass
        win.protocol("WM_DELETE_WINDOW", self._pop_cancel)
        win.bind("<Escape>", lambda e: (self._pop_cancel(), "break")[1])

        # 固定尺寸：外层容器锁定宽高（pack_propagate(False)）+ 显式 geometry，
        # 提示文字长短、位号长短变化都不会把弹窗撑大/缩窄（v1.6.6 修复尺寸跳动）
        POP_W, POP_H = 276, 252
        outer = tk.Frame(win, width=POP_W, height=POP_H, bg="#f5f5f5")
        outer.pack(fill="both", expand=True)
        outer.pack_propagate(False)
        wrap = tk.Frame(outer, bg="#f5f5f5", padx=10, pady=10)
        wrap.pack(fill="both", expand=True)
        wrap.pack_propagate(False)

        # 两列表格：选择坐标 | 选择图像点；表头 + 3 行
        tbl = tk.Frame(wrap, bg="#bdbdbd")
        tbl.pack(fill="x")
        tbl.grid_columnconfigure(0, weight=1, uniform="popcol")
        tbl.grid_columnconfigure(1, weight=1, uniform="popcol")
        for c, txt in enumerate(("选择坐标", "选择图像点")):
            cell = tk.Frame(tbl, bg="#efefef")
            cell.grid(row=0, column=c, sticky="nsew",
                      padx=(0, 1) if c == 0 else 0, pady=(0, 1))
            tk.Label(cell, text=txt, font=FONT_S, bg="#efefef", fg="#222222",
                     pady=4).pack(fill="both", expand=True)

        self._pop_entries = []
        self._pop_marks = []
        for k in range(3):
            cell_l = tk.Frame(tbl, bg="#ffffff")
            cell_l.grid(row=k + 1, column=0, sticky="nsew", padx=(0, 1), pady=(0, 1))
            ent = tk.Entry(cell_l, width=8, justify="center", font=("Consolas", 11),
                           relief="flat", bd=0, highlightthickness=0, bg="#ffffff",
                           readonlybackground="#ffffff", fg="#222222")
            ent.pack(fill="both", expand=True, ipady=5, padx=1, pady=1)
            ent.bind("<Return>", lambda e, i=k: self._pop_confirm_ref(i))
            ent.bind("<KeyRelease>", lambda e, i=k: self._pop_autocomplete(i))
            ent.bind("<Double-Button-1>", lambda e, i=k: self._pop_unlock_ref(i))
            ent.bind("<Button-1>", lambda e, i=k: self._pop_click_row(i))
            self._pop_entries.append(ent)

            cell_r = tk.Frame(tbl, bg="#ffffff")
            cell_r.grid(row=k + 1, column=1, sticky="nsew", pady=(0, 1))
            lab = tk.Label(cell_r, text="x", font=("Consolas", 11, "bold"),
                           bg="#ffffff", fg="#333333", width=8, pady=6)
            lab.pack(fill="both", expand=True)
            self._pop_marks.append(lab)

        # 底部按钮行贴底
        btns = tk.Frame(wrap, bg="#f5f5f5")
        btns.pack(side="bottom", fill="x")
        ttk.Button(btns, text="清理", width=7, command=self._pop_clear).pack(side="left")
        ttk.Button(btns, text="开始对位", width=9, command=self._pop_execute).pack(side="right")

        # 行内提示（不弹模态框打断操作，错误用红色；同时同步到主界面状态栏）
        # 固定 3 行高度 + 固定换行宽度：文字长短只影响内容，不影响弹窗尺寸，也不截断
        self._pop_hint = tk.Label(wrap, text="", font=("Microsoft YaHei UI", 8),
                                  bg="#f5f5f5", fg="#666666", justify="left", anchor="nw",
                                  height=3, wraplength=POP_W - 24)
        self._pop_hint.pack(side="bottom", fill="x", pady=(6, 4))

        # 位置：贴近画布右上角，并限制在屏幕工作区内（不超出可视区）
        win.update_idletasks()
        pw, ph = POP_W, POP_H
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        try:
            cx, cy = self.canvas.winfo_rootx(), self.canvas.winfo_rooty()
            cw = max(self.canvas.winfo_width(), 400)
        except Exception:
            cx, cy, cw = 80, 80, 800
        x = cx + cw - pw - 28
        y = cy + 28
        x = max(0, min(x, sw - pw - 8))
        y = max(0, min(y, sh - ph - 80))
        win.geometry("%dx%d+%d+%d" % (pw, ph, x, y))

    def _pop_sync_align_state(self):
        """把弹窗行状态同步到画布标记/计算所用的 align_refs / align_pts。"""
        self.align_refs = [self._pop_refs[k] if self.align_confirmed[k] else "" for k in range(3)]
        self.align_pts = [p for p in self._read_align_partial() if p]

    def _pop_info(self, text):
        """弹窗行内普通提示（蓝色）+ 主界面状态栏。"""
        self._align_status(text, "#1a6fb5")
        if self._pop_active() and self._pop_hint is not None:
            try:
                self._pop_hint.configure(text=text, fg="#1a6fb5")
            except Exception:
                pass

    def _pop_error(self, text):
        """弹窗行内错误提示（红色 + 提示音）：不阻塞，用户可直接重试。"""
        self._align_status(text, "#c0392b")
        if self._pop_active() and self._pop_hint is not None:
            try:
                self._pop_hint.configure(text=text, fg="#c0392b")
            except Exception:
                pass
        try:
            self.root.bell()
        except Exception:
            pass

    def _pop_highlight(self):
        """刷新弹窗 3 行外观：当前行淡紫高亮；已有图像点显示 √；未开始行只读。"""
        if not self._pop_active():
            return
        cur = self._pop_row
        pts = self._read_align_partial()
        for i in range(3):
            ent = self._pop_entries[i]
            lab = self._pop_marks[i]
            if pts[i] is not None:
                bg = "#f4f4f4"
                ent.configure(state="normal", bg=bg, readonlybackground=bg, fg="#1a7f37")
                ent.delete(0, "end")
                ent.insert(0, self._pop_refs[i])
                ent.configure(state="readonly")
                lab.configure(text="√", fg="#1a9e4b")
            elif i == cur and cur <= 2:
                bg = "#d9d2f2"              # 当前行淡紫（参考图1）
                ent.configure(state="normal", bg=bg, readonlybackground=bg, fg="#222222")
                if self.align_confirmed[i]:
                    ent.delete(0, "end")
                    ent.insert(0, self._pop_refs[i])
                    ent.configure(state="readonly")
                else:
                    ent.configure(state="normal")
                lab.configure(text="x", fg="#333333")
            else:
                bg = "#ffffff"
                ent.configure(state="normal", bg=bg, readonlybackground=bg, fg="#888888")
                ent.delete(0, "end")
                ent.configure(state="readonly")
                lab.configure(text="x", fg="#333333")

    def _pop_focus_current(self):
        """焦点交给当前行位号输入框（已确认则交给画布等待双击）。"""
        if not self._pop_active():
            return
        try:
            self._pop_win.lift()
        except Exception:
            pass
        i = self._pop_row
        if i > 2 or self.align_confirmed[i]:
            self.canvas.focus_set()
            return
        try:
            ent = self._pop_entries[i]
            ent.focus_force()
            ent.icursor("end")
        except Exception:
            pass

    def _pop_click_row(self, i):
        """点击非当前行（只读）时给出顺序提示，不改变任何状态。"""
        if not self._pop_active():
            return
        cur = self._pop_row
        if i == cur:
            if self.align_confirmed[i]:
                self._pop_info(f"P{i+1} 位号 {self._pop_refs[i]} 已确认：请双击图片上该点中心；"
                               "若位号填错可双击此处重新输入")
            return
        if i < cur:
            self._pop_info(f"第 {i+1} 点已完成；如需重做请先右键撤销上点，或点“清理”重新开始")
        else:
            self._pop_info(f"请按顺序操作：先完成第 {cur+1} 点（输入位号回车 → 双击图片对应点位）")

    def _pop_autocomplete(self, i):
        """弹窗位号输入自动补全（精确匹配优先，补全部分高亮，回车确认）。"""
        if not self._pop_active() or not self.coords:
            return
        if i != self._pop_row or self.align_confirmed[i]:
            return
        ent = self._pop_entries[i]
        if str(ent.cget("state")) != "normal":
            return
        txt = ent.get()
        if not txt:
            return
        up = txt.upper()
        for r in self.coords:
            if r["refdes"].upper() == up:
                return
        for r in self.coords:
            ref = r["refdes"]
            if ref.upper().startswith(up) and len(ref) > len(txt):
                ent.delete(0, "end")
                ent.insert(0, ref)
                ent.icursor("end")
                try:
                    ent.selection_range(len(txt), "end")
                except Exception:
                    pass
                return

    def _pop_confirm_ref(self, i):
        """弹窗当前行：回车确认位号 → 校验后等待双击图片取点。"""
        if not self._pop_active():
            return "break"
        if i != self._pop_row:
            cur = self._pop_row
            self._pop_error(f"请按顺序先完成第 {cur+1} 点，再操作第 {i+1} 点")
            return "break"
        if self.align_confirmed[i]:
            self._pop_info(f"P{i+1} 位号 {self._pop_refs[i]} 已确认：请直接双击图片上该点中心位置")
            self.canvas.focus_set()
            return "break"
        ent = self._pop_entries[i]
        txt = ent.get().strip()
        if not txt:
            self._pop_error(f"请先在第 {i+1} 行输入位号（如 D4），再按回车确认")
            return "break"
        row = self._find_ref(txt)
        if row is None:
            self._pop_error(f"位号 “{txt}” 不在坐标文件中，请检查后重新输入")
            try:
                ent.focus_set()
                ent.selection_range(0, "end")
            except Exception:
                pass
            return "break"
        ref = row["refdes"]
        for k in range(3):
            if k != i and self.align_confirmed[k] and self._pop_refs[k].upper() == ref.upper():
                self._pop_error(f"位号 {ref} 已在第 {k+1} 点使用过，请换一个不同的位号")
                try:
                    ent.focus_set()
                    ent.selection_range(0, "end")
                except Exception:
                    pass
                return "break"
        self._pop_refs[i] = ref
        self.align_confirmed[i] = True
        (self.cb1, self.cb2, self.cb3)[i].set(ref)
        self._pop_sync_align_state()
        self._pop_highlight()
        self._pop_last_click = None
        self._align_status(
            f"P{i+1} 位号 {ref} 已确认 ✓  请在图片上【双击】{ref} 的中心位置完成第 {i+1} 点", "#1a6fb5")
        self._pop_info(f"P{i+1} 位号 {ref} 已确认 ✓  请在图片上双击 {ref} 的中心位置")
        self.canvas.focus_set()
        self._render()
        return "break"

    def _pop_unlock_ref(self, i):
        """双击弹窗当前行位号：重新输入（仅当该行还没选图像点时允许）。"""
        if not self._pop_active() or i != self._pop_row:
            return
        if not self.align_confirmed[i]:
            return
        if self._read_align_partial()[i] is not None:
            self._pop_info("该点已完成；如需修改请先右键撤销上点，或点“清理”重新开始")
            return
        self.align_confirmed[i] = False
        self._pop_refs[i] = ""
        (self.cb1, self.cb2, self.cb3)[i].set("")
        self._pop_sync_align_state()
        self._pop_highlight()
        self._pop_info(f"请重新输入第 {i+1} 点位号，按回车确认")
        try:
            ent = self._pop_entries[i]
            ent.focus_set()
            ent.selection_range(0, "end")
        except Exception:
            pass

    def _pop_handle_click(self, e):
        """弹窗模式下的画布单击/双击：只有双击才选点（单击只记录，不影响拖动）。"""
        now = time.time()
        lc = self._pop_last_click
        if (lc is not None and now - lc[0] <= 0.6
                and abs(e.x - lc[1]) <= 10 and abs(e.y - lc[2]) <= 10):
            self._pop_last_click = None
            self._pop_pick_point(e.x, e.y)
        else:
            self._pop_last_click = (now, e.x, e.y)
            cur = self._pop_row
            if cur <= 2 and not self.align_confirmed[cur]:
                self._pop_info(f"请在弹窗第 {cur+1} 行输入位号并按回车确认，再双击图片对应点位")
            elif cur <= 2:
                self._pop_info(f"请【双击】图片上 {self._pop_refs[cur]} 的中心位置完成第 {cur+1} 点")

    def _pop_pick_point(self, cx, cy):
        """双击画布：为当前行录入图像点；严格按 位号确认 → 双击 的顺序。"""
        if not (self.align_mode and self._pop_active()):
            return
        i = self._pop_row
        if i > 2:
            return
        if not self.align_confirmed[i]:
            self._pop_error(f"请先在弹窗第 {i+1} 行输入位号并按回车确认，再双击图片对应点位")
            return
        ix, iy = self._canvas_to_img(cx, cy)
        self._fill_align_entry(i, ix, iy)
        self._pop_sync_align_state()
        if i < 2:
            self._pop_row = i + 1
            self._pop_highlight()
            ref = self._pop_refs[i]
            nxt = i + 2
            self._align_status(
                f"第 {i+1} 点（{ref}）图像点已选 ✓  请在第 {nxt} 行输入 P{nxt} 位号并回车，再双击图片对应点位（右键可撤销上点）",
                "#1a6fb5")
            self._pop_info(f"第 {i+1} 点已完成 ✓  请在下一行输入 P{nxt} 位号并回车，再双击图片对应点位")
            self._pop_focus_current()
            self._render()
        else:
            # 第 3 点完成 → 先校验三个图像点是否过于集中/共线，再自动计算对位；成功则弹窗消失
            pts = self._read_align_partial()
            if any(p is None for p in pts) or self._pts_degenerate(pts):
                self.e_x3.delete(0, "end")
                self.e_y3.delete(0, "end")
                self._pop_sync_align_state()
                self._pop_highlight()
                self._pop_error("三个图像点过于集中或重合（几乎在一条线上），无法计算：请重新双击第 3 点（或右键撤销、点“清理”重来）")
                self._pop_focus_current()
                self._render()
                return
            ok = self.compute_align()
            if ok:
                self._pop_close()
            else:
                # 三点过于集中等（如 CAD 位号本身共线）：撤回本次双击的第 3 点，允许重新双击
                self.e_x3.delete(0, "end")
                self.e_y3.delete(0, "end")
                self._pop_sync_align_state()
                self._pop_highlight()
                self._pop_error("三点过于集中或重合，无法计算：请重新双击第 3 点（或右键撤销、点“清理”重来）")
                self._pop_focus_current()
                self._render()

    @staticmethod
    def _pts_degenerate(pts):
        """三个图像点重合 / 过近 / 共线时，仿射变换无解（返回 True）。"""
        try:
            (x1, y1), (x2, y2), (x3, y3) = pts
        except Exception:
            return True
        area2 = abs((x2 - x1) * (y3 - y1) - (x3 - x1) * (y2 - y1))   # 2×三角形面积
        dmin = min(math.hypot(x2 - x1, y2 - y1),
                   math.hypot(x3 - x2, y3 - y2),
                   math.hypot(x1 - x3, y1 - y3))
        return dmin < 8.0 or area2 < 400.0

    def _pop_undo(self):
        """弹窗模式右键：撤销最近一次图像点（保留该行位号，可重新双击）。"""
        if not self._pop_active():
            return
        pts = self._read_align_partial()
        k = -1
        for i in (2, 1, 0):
            if pts[i] is not None:
                k = i
                break
        if k < 0:
            self._pop_info("当前没有已选图像点可撤销：请先在弹窗输入位号并回车，再双击图片取点")
            return
        ex, ey = ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3))[k]
        ex.delete(0, "end")
        ey.delete(0, "end")
        self._pop_row = k
        self._pop_last_click = None
        self._pop_sync_align_state()
        self._pop_highlight()
        ref = self._pop_refs[k]
        self._align_status(
            f"已撤销第 {k+1} 点的图像点：请在图片上重新双击 {ref} 的中心位置（双击弹窗位号可改位号）", COL_WAIT)
        self._pop_info(f"已撤销第 {k+1} 点的图像点：请重新双击 {ref} 的中心位置")
        self._render()
        self._pop_focus_current()

    def _pop_clear(self):
        """弹窗「清理」：清空 3 行位号与图像点，回到第 1 点重新操作。"""
        if not self._pop_active():
            return
        for k in range(3):
            self._pop_refs[k] = ""
            (self.cb1, self.cb2, self.cb3)[k].set("")
            ex, ey = ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3))[k]
            ex.delete(0, "end")
            ey.delete(0, "end")
            ent = self._pop_entries[k]
            ent.configure(state="normal")
            ent.delete(0, "end")
        self.align_confirmed = [False, False, False]
        self.align_refs = []
        self.align_pts = []
        self._pop_row = 0
        self._pop_last_click = None
        self._pop_highlight()
        self._align_status("已清理：请在弹窗第 1 行输入 P1 位号并按回车确认，再双击图片对应点位", COL_WAIT)
        self._pop_info("已清理：从第 1 点重新开始（输入位号回车 → 双击图片点位）")
        self._render()
        self._pop_focus_current()

    def _pop_execute(self):
        """弹窗「开始对位」：三点齐全则计算；未齐则明确提示还差哪一步。"""
        if not self._pop_active():
            return
        if not self.align_mode:
            self._pop_close()
            return
        i = self._pop_row
        if i > 2:
            if self.compute_align():
                self._pop_close()
            return
        if not self.align_confirmed[i]:
            self._pop_error(f"第 {i+1} 点未完成：请先在弹窗第 {i+1} 行输入位号并按回车确认")
            self._pop_focus_current()
        else:
            self._pop_error(f"第 {i+1} 点未完成：请移动图片后，双击图片上 {self._pop_refs[i]} 的中心位置")
            self.canvas.focus_set()

    # ---------------- 画布事件 ----------------
    def _canvas_to_img(self, x, y):
        return ((x - self.ox) / self.zoom, (y - self.oy) / self.zoom)

    def _on_press(self, e):
        if self.align_mode:
            if self._pop_active():
                # 弹窗模式：按下只准备平移（长按拖动画面），单击/双击在松开时判定
                self._pan = (e.x, e.y, self.ox, self.oy, False)
                return
            now = time.time()
            if (now - getattr(self, "_last_align_ts", 0.0)) < 0.4:
                return                       # 双击的第二次按下：忽略，防止重复填点
            self._last_align_ts = now
            ix, iy = self._canvas_to_img(e.x, e.y)
            k = self._next_align_row()
            if k < 0:                        # 三行 XY 已齐 → 自动对位
                self.compute_align()
                self._render()
                return
            if not self.align_confirmed[k]:
                self._align_status(f"请先在 P{k + 1} 行输入位号并按回车确认，再双击图片对应点位（右键可撤销）", COL_WAIT)
                self._render()
                return
            self._fill_align_entry(k, ix, iy)
            self.align_pts = [p for p in self._read_align_partial() if p]
            if len(self.align_pts) >= 3:
                self.compute_align()
            else:
                self._align_status(f"P{k + 1} 已录入 ✓  接着在 P{k + 2} 行选好位号，双击图片对应点位（右键可撤销）", COL_WAIT)
            self._render()
            return
        # Ctrl + 左键拖动：移动丝印位号文字的整体位置（个性化微调，松手保存）
        if (getattr(e, "state", 0) & self._CTRL_MASK) and self.img is not None:
            self._lbl_drag = (e.x, e.y, self._label_off[0], self._label_off[1])
            return
        self._pan = (e.x, e.y, self.ox, self.oy, False)

    def _next_align_row(self):
        """返回第一个尚未填 X/Y 的 P 行下标（P1→P2→P3 顺序）；全部填齐返回 -1。"""
        for i, p in enumerate(self._read_align_partial()):
            if p is None:
                return i
        return -1

    _CLICK_SLOP = 4        # 按下后位移 ≤ 4px 仍算单击（不算拖动）
    _PAN_RENDER_MS = 16    # 拖动时重绘节流间隔：最多约 60 帧/秒

    def _on_drag(self, e):
        """左键拖动平移：只更新偏移量 + 预约一次节流重绘（跟手：
        事件处理保持 O(1)，不会因渲染慢而积压出一串旧坐标，鼠标停下画面就停）。"""
        if self._lbl_drag is not None:
            x0, y0, bx, by = self._lbl_drag
            self._label_off = [bx + (e.x - x0), by + (e.y - y0)]
            self._refresh_overlays()
            return
        if not self._pan:
            return
        x0, y0, ox0, oy0, moved = self._pan
        dx, dy = e.x - x0, e.y - y0
        if not moved and abs(dx) <= self._CLICK_SLOP and abs(dy) <= self._CLICK_SLOP:
            return
        self.ox = ox0 + dx
        self.oy = oy0 + dy
        self._pan = (x0, y0, ox0, oy0, True)
        if self._pan_job is None:
            self._pan_job = self.root.after(self._PAN_RENDER_MS, self._flush_pan_render)

    def _flush_pan_render(self):
        """节流重绘：始终用当前最新的 ox/oy 画一帧（拖动中快速采样，松手后再出高清帧）。"""
        self._pan_job = None
        if self._pan is None:
            return                           # 已松手：松手后不再改变画面位置
        self._render(fast=True)

    def _cancel_pan_job(self):
        if self._pan_job is not None:
            try:
                self.root.after_cancel(self._pan_job)
            except Exception:
                pass
            self._pan_job = None

    def _on_release(self, e):
        self._cancel_pan_job()
        if self._lbl_drag is not None:
            self._lbl_drag = None
            save_settings({"label_dx": int(self._label_off[0]), "label_dy": int(self._label_off[1])})
            self._refresh_overlays()
            return
        pan = self._pan
        self._pan = None
        if pan is None:
            return
        if pan[4]:
            # 拖动结束：按最终位置补一帧高质量画面（位置之后不再变化）
            self._render()
            return
        if self.align_mode:
            if self._pop_active():
                self._pop_handle_click(e)   # 弹窗模式：单击记录、双击选点
            return
        self._click_select(e)

    def _click_select(self, e):
        if self.transform is None:
            return
        best, bd = None, 1e18
        for i, row in enumerate(self.coords):
            px, py = transform_point(self.transform, row["x"], row["y"])
            sx, sy = self.ox + px * self.zoom, self.oy + py * self.zoom
            d = math.hypot(sx - e.x, sy - e.y)
            if d < bd:
                bd, best = d, i
        if best is not None and bd <= 30:
            self.select(best, viewed=True)

    def _on_wheel(self, e):
        if self.img is None:
            return
        f = 1.0015 ** e.delta          # Windows 滚轮 delta=±120
        nz = max(0.005, min(self.zoom * f, 300.0))
        ix, iy = self._canvas_to_img(e.x, e.y)
        self.zoom = nz
        self.ox = e.x - ix * self.zoom
        self.oy = e.y - iy * self.zoom
        self._render()

    def _on_right(self, e):
        if self.align_mode:
            if self._pop_active():
                self._pop_undo()
            else:
                self.undo_align_pt()

    def _on_motion(self, e):
        if self.align_mode:
            self.canvas.delete("cursor")
            self.canvas.create_line(e.x - 14, e.y, e.x + 14, e.y,
                                    fill=COL_WAIT, tags=("cursor",))
            self.canvas.create_line(e.x, e.y - 14, e.x, e.y + 14,
                                    fill=COL_WAIT, tags=("cursor",))

    def _on_configure(self):
        if self.img is not None and self.zoom is None:
            self._fit_view()

    def _fit_view(self):
        if self.img is None:
            return
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        if cw <= 1 or ch <= 1:
            return
        w, h = self.img.size
        z = min(cw / w, ch / h) * 0.97
        self.zoom = max(z, 0.005)
        self.ox = (cw - w * self.zoom) / 2
        self.oy = (ch - h * self.zoom) / 2
        self._render()

    def _zoom_center(self, factor):
        """以画布中心为锚点缩放。"""
        if self.img is None or self.zoom is None:
            return
        cw = self.canvas.winfo_width() / 2
        ch = self.canvas.winfo_height() / 2
        # 屏幕中心对应的图片坐标
        ix = (cw - self.ox) / self.zoom
        iy = (ch - self.oy) / self.zoom
        self.zoom = max(0.001, self.zoom * factor)
        self.ox = cw - ix * self.zoom
        self.oy = ch - iy * self.zoom
        self._render()

    def _reset_view(self):
        self.zoom = None
        self.ox = self.oy = 0.0

    # ---------------- 导航与确认 ----------------
    def select(self, idx, viewed=False):
        if not self.coords:
            return
        n = len(self.coords)
        idx = max(0, min(idx, n - 1))
        if self.cur != idx:
            self._save_remark_internal()
        self.cur = idx
        row = self.coords[idx]
        # 跳点位查看（v1.6.8）：操作者主动跳转查看该点位（列表点击 / 搜索定位 / 图片单击点选）后，
        # 立即记为合格 OK 并同步刷新列表颜色与进度；已判 NG 等已有结果的点位保持不变；
        # 未对位前（transform / img 缺失）不误判；↑↓ 自动到达的点位不在此判，仍需确认。
        if viewed:
            self._mark_viewed(idx, rerender=False)
        self.entry_remark.delete(0, "end")
        self.entry_remark.insert(0, row["remark"] or "")
        self.lbl_cur.config(text=_elide(row["refdes"], 8))
        self.lbl_info.config(text=_elide("第 %d / %d 个    X=%.3f  Y=%.3f  角度 %.0f°"
                                         % (idx + 1, n, row["x"], row["y"], row["rot"]), 46))
        self._refresh_status()
        self._center_on_current()   # 画面中心移到选中点位（整板视野时自动放大到可辨级别）
        self._render()
        # 表格跟随（防重入：避免 selection_set 与 <<TreeviewSelect>> 互相触发）
        iid = self.tree.get_children()[idx]
        self._loading_tree = True
        self.tree.see(iid)
        cur_sel = self.tree.selection()
        if not cur_sel or cur_sel[0] != iid:
            self._tree_prog_sel = iid    # 这是程序同步选中，不是用户跳点位，忽略其 <<TreeviewSelect>>
            self.tree.selection_set(iid)
        self._loading_tree = False

    def _center_on_current(self):
        """平移视口，使当前选中点位于画面正中心；若仍处于整板视野级别则先放大。"""
        if self.transform is None or self.cur < 0 or self.img is None:
            return
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        if cw <= 1 or ch <= 1:
            return
        if self.zoom is None:
            self._fit_view()
            return
        row = self.coords[self.cur]
        px, py = transform_point(self.transform, row["x"], row["y"])
        fit = min(cw / self.img.width, ch / self.img.height)
        if self.zoom <= fit * 1.15:           # 处于整板视野级别 → 放大 6 倍便于目视
            self.zoom = max(self.zoom, fit * 6.0)
        self.ox = cw / 2 - px * self.zoom
        self.oy = ch / 2 - py * self.zoom

    def _mark_viewed(self, idx, rerender=True):
        """跳点位查看判定（v1.6.8）：把 idx 点位立即记为合格 OK 并刷新列表颜色 / 进度。
        已判定（OK/NG）的点位不覆盖；未对位前不误判；返回是否本次新判了 OK。"""
        if self.transform is None or self.img is None:
            return False
        if not (0 <= idx < len(self.coords)):
            return False
        row = self.coords[idx]
        if row["result"] is not None:
            return False
        row["result"] = "OK"
        row["time"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._update_table_row(idx)
        self._refresh_status()
        if rerender and idx == self.cur:
            self._render()
        return True

    def _auto_ok_if_pending(self):
        """方向键跳转时：当前点位若尚未判定，视为已目视检查过 → 自动判合格（OK）。"""
        if 0 <= self.cur < len(self.coords):
            row = self.coords[self.cur]
            if row["result"] is None:
                row["result"] = "OK"
                row["time"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                self._save_remark_internal()
                self._update_table_row(self.cur)
                self._refresh_status()

    def prev(self):
        if self.coords and self.cur > 0:
            self._auto_ok_if_pending()
            self.select(self.cur - 1)

    def next_(self):
        if self.coords and self.cur < len(self.coords) - 1:
            self._auto_ok_if_pending()
            self.select(self.cur + 1)

    def mark(self, ok):
        if self.transform is None:
            messagebox.showinfo("提示", "请先完成三点对位")
            return
        if self.cur < 0:
            return
        row = self.coords[self.cur]
        row["result"] = "OK" if ok else "NG"
        row["time"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self._save_remark_internal()
        self._update_table_row(self.cur)
        self._refresh_status()
        self._render()
        self.canvas.focus_set()
        if self.cur < len(self.coords) - 1:
            self.select(self.cur + 1)

    def save_remark(self):
        self._save_remark_internal()
        self._update_table_row(self.cur)
        self.canvas.focus_set()

    def clear_marks(self):
        """菜单「编辑 → 清除已检标记」（v1.8.0）：清空全部点位的检查结果 / 备注 / 确认时间，
        列表 OK 绿 / NG 红颜色、进度条与画布已检 ✓ 一并回到初始未检查状态；
        对位参数（transform）与当前画面视野保持不变。"""
        if not self.coords:
            messagebox.showinfo("提示", "尚未导入坐标")
            return
        done = [i for i, r in enumerate(self.coords) if r.get("result")]
        if not done:
            messagebox.showinfo("提示", "当前没有已检标记，无需清除")
            return
        ok = sum(1 for i in done if self.coords[i]["result"] == "OK")
        ng = len(done) - ok
        if not messagebox.askyesno(
                "清除已检标记",
                "将清除全部 %d 个点位的已检标记（OK %d ｜ NG %d），\n"
                "所有点位回到初始未检查状态（结果、备注、确认时间清空）。\n"
                "对位参数与当前画面保持不变，清除后不可撤销。\n\n确定清除吗？" % (len(done), ok, ng)):
            return
        for r in self.coords:
            r["result"] = None
            r["remark"] = ""
            r["time"] = ""
        for i in range(len(self.coords)):
            self._update_table_row(i)
        self.entry_remark.delete(0, "end")   # 当前点位备注输入框同步清空
        self._refresh_status()
        self._refresh_overlays()              # 只重画标注层：画布上的已检 ✓ / ✗ 一并消失
        self.canvas.focus_set()

    def _save_remark_internal(self):
        if 0 <= self.cur < len(self.coords):
            self.coords[self.cur]["remark"] = self.entry_remark.get().strip()

    def _key_return(self, e):
        if not self._key_guard(("entry", "button")):
            return
        self.mark(True)

    def _key_space(self, e):
        if not self._key_guard(("entry", "button")):
            return
        self.mark(False)

    def _key_escape(self, e):
        if self.align_mode:
            self.clear_align()
        elif self.cur >= 0:
            self.cur = -1
            self._render()

    def _key_guard(self, kinds):
        """焦点守卫：焦点在输入控件/按钮/表格时，快捷键让位于控件本身，
        避免空格/回车/方向键被“控件默认行为 + 顶层快捷键”双重触发。"""
        w = self.root.focus_get()
        if w is None:
            return True
        entry = isinstance(w, (tk.Entry, ttk.Entry, ttk.Spinbox))
        button = isinstance(w, (tk.Button, ttk.Button))
        tree = isinstance(w, ttk.Treeview)
        if "entry" in kinds and entry:
            return False
        if "button" in kinds and button:
            return False
        if "tree" in kinds and tree:
            return False
        return True

    def _tree_select(self, e):
        if self._loading_tree:
            return
        sel = self.tree.selection()
        if sel:
            iid = sel[0]
            if iid == self._tree_prog_sel:
                # 程序（select / 上下步 / 对位完成等）同步表格选中触发的虚拟事件：不是操作者点击，不判 OK
                self._tree_prog_sel = None
                return
            idx = int(iid)
            if idx == self.cur:
                # 当前行被操作者再次点击/选中：同样视为“跳点位查看”，未判定则立即判 OK
                self._mark_viewed(idx)
                return
            self.select(idx, viewed=True)

    # ---------------- 渲染 ----------------
    def _render(self, fast=False):
        if self.img is None:
            return
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        if cw <= 1 or ch <= 1:
            return
        if self.zoom is None:
            self._fit_view()
            return
        w, h = self.img.size
        x0 = max(0, int(math.floor(-self.ox / self.zoom)))
        y0 = max(0, int(math.floor(-self.oy / self.zoom)))
        x1 = min(w, int(math.ceil((cw - self.ox) / self.zoom)))
        y1 = min(h, int(math.ceil((ch - self.oy) / self.zoom)))
        if x1 <= x0 or y1 <= y0:
            # 视口完全移出图片范围：清空画面，避免停在旧帧造成“画面滞后”的错觉
            if self._photo is not None or self.canvas.find_all():
                self._photo = None
                self.canvas.delete("all")
            self._update_minimap()
            return
        disp_w = int(round((x1 - x0) * self.zoom))
        disp_h = int(round((y1 - y0) * self.zoom))
        if max(disp_w, disp_h) > 20000:            # 防止超大内存分配
            self.zoom *= 20000 / max(disp_w, disp_h)
            self._render(fast=fast)
            return
        if disp_w <= 0 or disp_h <= 0:
            return
        if x0 == 0 and y0 == 0 and x1 == w and y1 == h:
            crop = self.img                             # 整板视野：不复制整幅图，省一次大内存拷贝
        else:
            crop = self.img.crop((x0, y0, x1, y1))
        ratio = (x1 - x0) / float(disp_w)               # >1 表示缩小
        if ratio >= 3.0:
            # 大倍率缩小（整板视野，3 亿像素级图会缩 10~30 倍）：面积平均 BOX 又快又不糊
            crop = crop.resize((disp_w, disp_h), Image.Resampling.BOX)
        elif ratio > 1.0:
            # 拖动中的中间帧用 BILINEAR 抢帧率；松手后自动补一帧 LANCZOS 高清
            crop = crop.resize((disp_w, disp_h),
                               Image.Resampling.BILINEAR if fast else Image.Resampling.LANCZOS)
        else:                                           # 放大看细节：双线性，够快
            crop = crop.resize((disp_w, disp_h), Image.Resampling.BILINEAR)
        # 亮度 / 对比度调整（仅作用于显示，不改原始图与坐标）
        _b = self.v_bright.get()
        _c = self.v_contrast.get()
        if _c != 0:
            crop = ImageEnhance.Contrast(crop).enhance(1.0 + _c / 100.0 * 0.8)
        if _b != 0:
            crop = ImageEnhance.Brightness(crop).enhance(1.0 + _b / 100.0 * 0.8)
        self._photo = ImageTk.PhotoImage(crop)
        self.canvas.delete("all")
        self.canvas.create_image(self.ox + x0 * self.zoom, self.oy + y0 * self.zoom,
                                 anchor="nw", image=self._photo, tags=("img",))
        self._draw_overlays()
        self._update_minimap()

    def _text_outline(self, cx, cy, text, color, font, tags=("ovl",)):
        for dx, dy in ((-1, 0), (1, 0), (0, -1), (0, 1)):
            self.canvas.create_text(cx + dx, cy + dy, text=text, fill="#000000",
                                    font=font, tags=tags)
        self.canvas.create_text(cx, cy, text=text, fill=color, font=font, tags=tags)

    def _draw_overlays(self):
        t = self.transform
        if t is None:
            self._draw_align_marks()
            return
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        vx0, vy0 = -self.ox / self.zoom, -self.oy / self.zoom
        vx1, vy1 = vx0 + cw / self.zoom, vy0 + ch / self.zoom
        L = min(26.0, max(6.0, self.zoom * 1.6))
        show_cross = self.v_cross.get()
        show_box   = self.v_box.get()
        show_label = self.v_label.get()
        show_rot   = self.v_rot.get()
        show_done  = self.v_done.get()
        show_all   = self.v_all.get()

        order = list(range(len(self.coords)))
        if self.cur >= 0:
            order = [i for i in order if i != self.cur] + [self.cur]   # 当前最后画

        for i in order:
            row = self.coords[i]
            px, py = transform_point(t, row["x"], row["y"])
            if px < vx0 - 100 or px > vx1 + 100 or py < vy0 - 100 or py > vy1 + 100:
                continue
            sx, sy = self.ox + px * self.zoom, self.oy + py * self.zoom
            is_cur = (i == self.cur)
            if not is_cur and not show_all:
                continue
            res = row["result"]
            if not is_cur and res is None:
                # “显示全部点位”模式下，未检元件画小圆点定位标记
                self.canvas.create_oval(sx - 3, sy - 3, sx + 3, sy + 3,
                                        fill=COL_PEND, outline="", tags=("ovl",))
            if (show_cross or show_box) and (is_cur or show_all):
                if is_cur:
                    Lc = L * 5.0
                    thin = 1.2
                    r = max(30.0, L * 1.3 * 3.0)
                    a = r * 0.55
                    wr = 1.2
                    if show_cross:
                        # 长十字线：方框打开时在方框内剪断，否则贯穿中心
                        if show_box:
                            self.canvas.create_line(sx - Lc, sy, sx - r, sy,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                            self.canvas.create_line(sx + r, sy, sx + Lc, sy,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                            self.canvas.create_line(sx, sy - Lc, sx, sy - r,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                            self.canvas.create_line(sx, sy + r, sx, sy + Lc,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                        else:
                            self.canvas.create_line(sx - Lc, sy, sx + Lc, sy,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                            self.canvas.create_line(sx, sy - Lc, sx, sy + Lc,
                                                    fill=COL_CUR, width=thin, tags=("ovl",))
                    if show_box:
                        self.canvas.create_line(sx - r, sy - r + a, sx - r, sy - r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx - r, sy - r, sx - r + a, sy - r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx + r - a, sy - r, sx + r, sy - r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx + r, sy - r, sx + r, sy - r + a,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx - r, sy + r - a, sx - r, sy + r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx - r, sy + r, sx - r + a, sy + r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx + r - a, sy + r, sx + r, sy + r,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                        self.canvas.create_line(sx + r, sy + r, sx + r, sy + r - a,
                                                fill=COL_CUR, width=wr, tags=("ovl",))
                else:
                    if show_cross:
                        self.canvas.create_line(sx - L, sy, sx + L, sy,
                                                fill=COL_PEND, width=1, tags=("ovl",))
                        self.canvas.create_line(sx, sy - L, sx, sy + L,
                                                fill=COL_PEND, width=1, tags=("ovl",))
            if show_rot and (is_cur or show_all):
                rad = math.radians(row["rot"])
                ux, uy = t["a"] * math.cos(rad) + t["b"] * math.sin(rad), \
                         t["d"] * math.cos(rad) + t["e"] * math.sin(rad)
                rl = L + 5
                ex, ey = sx + ux * rl, sy + uy * rl
                self.canvas.create_line(sx, sy, ex, ey, fill="#39c5ff", width=2, tags=("ovl",))
                for d in (0.9, 1.1):
                    ang = math.atan2(ey - sy, ex - sx)
                    hx = ex + 5 * math.cos(ang + d)
                    hy = ey + 5 * math.sin(ang + d)
                    self.canvas.create_line(ex, ey, hx, hy, fill="#39c5ff", width=2, tags=("ovl",))
            if show_label and (is_cur or show_all):
                # 字号可实时调节（v1.6.7），位置可 Ctrl+拖动整体微调（_label_off，屏幕像素）
                lsz = self._label_size
                lox, loy = self._label_off
                self._text_outline(sx + L + 5 + lox, sy - L - 5 + loy, row["refdes"],
                                   COL_CUR if is_cur else COL_LABEL,
                                   ("Microsoft YaHei UI", lsz, "bold" if is_cur else "normal"))
            if show_done and res:
                m = L + 5
                if res == "OK":
                    self.canvas.create_line(sx + m - 6, sy + m, sx + m - 2, sy + m + 5, fill=COL_OK, width=2.5, tags=("ovl",))
                    self.canvas.create_line(sx + m - 2, sy + m + 5, sx + m + 6, sy + m - 5, fill=COL_OK, width=2.5, tags=("ovl",))
                else:
                    self.canvas.create_line(sx + m - 5, sy + m - 5, sx + m + 5, sy + m + 5, fill=COL_NG, width=2.5, tags=("ovl",))
                    self.canvas.create_line(sx + m - 5, sy + m + 5, sx + m + 5, sy + m - 5, fill=COL_NG, width=2.5, tags=("ovl",))
        self._draw_align_marks()

    def _draw_align_marks(self):
        """对位模式下的已选点标记。"""
        for k, (ref, (ix, iy)) in enumerate(zip(self.align_refs, self.align_pts)):
            sx, sy = self.ox + ix * self.zoom, self.oy + iy * self.zoom
            self.canvas.create_oval(sx - 10, sy - 10, sx + 10, sy + 10,
                                    outline=COL_WAIT, width=2, tags=("ovl",))
            self._text_outline(sx + 12, sy - 12, f"P{k + 1} {ref}", COL_WAIT,
                               ("Microsoft YaHei UI", 11, "bold"), ("ovl",))

    # ---------------- 全景图 ----------------
    def _make_minimap(self):
        if self.img is None:
            return
        w, h = self.img.size
        self.mm_scale = min(200.0 / w, 120.0 / h)
        self.mm_ox = (200 - w * self.mm_scale) / 2
        self.mm_oy = (120 - h * self.mm_scale) / 2
        tw, th = max(1, int(w * self.mm_scale)), max(1, int(h * self.mm_scale))
        # 大图缩到 200×120 是几十上百倍的缩小：先 BOX 面积平均，小图仍走 LANCZOS 保清晰
        if w * h > 20 * 1000 * 1000:
            thumb = self.img.resize((tw, th), Image.Resampling.BOX)
        else:
            thumb = self.img.resize((tw, th), Image.Resampling.LANCZOS)
        self.mm_img = thumb
        self.mm_photo = ImageTk.PhotoImage(thumb)

    def _update_minimap(self):
        if self.mm_photo is None:
            return
        self.mm_canvas.delete("all")
        self.mm_canvas.create_image(self.mm_ox, self.mm_oy, anchor="nw",
                                    image=self.mm_photo)
        s = self.mm_scale
        # 当前视口
        vx0, vy0 = -self.ox / self.zoom, -self.oy / self.zoom
        vx1 = vx0 + self.canvas.winfo_width() / self.zoom
        vy1 = vy0 + self.canvas.winfo_height() / self.zoom
        self.mm_canvas.create_rectangle(self.mm_ox + vx0 * s, self.mm_oy + vy0 * s,
                                        self.mm_ox + vx1 * s, self.mm_oy + vy1 * s,
                                        outline="#39c5ff", width=1)
        if self.transform is not None and self.cur >= 0:
            row = self.coords[self.cur]
            px, py = transform_point(self.transform, row["x"], row["y"])
            cx, cy = self.mm_ox + px * s, self.mm_oy + py * s
            self.mm_canvas.create_oval(cx - 4, cy - 4, cx + 4, cy + 4,
                                       fill=COL_CUR, outline="")

    def _mm_click(self, e):
        if self.img is None or self.zoom is None:
            return
        ix = (e.x - self.mm_ox) / self.mm_scale
        iy = (e.y - self.mm_oy) / self.mm_scale
        cw = self.canvas.winfo_width()
        ch = self.canvas.winfo_height()
        self.ox = cw / 2 - ix * self.zoom
        self.oy = ch / 2 - iy * self.zoom
        self._render()

    # ---------------- 表格 / 状态 ----------------
    def _orig_has_no(self):
        """原始表头里是否带序号列（解析阶段已保证缺序号列时自动补"序号"）。"""
        for h in (self.coord_headers or []):
            if _header_kind(h) == "no":
                return True
        return False

    def _table_spec(self):
        """按导入文件的原始表头生成表格列（标题与内容都用文件原文）；
        末尾追加软件用的 结果 / 检查备注 / 确认时间。旧项目无原始数据时回退固定列。"""
        hs = self.coord_headers or []
        has_raw = bool(self.coords) and all("raw" in r for r in self.coords)
        if not hs or not has_raw:
            return (("no", "refdes", "x", "y", "rot", "mir", "result", "remark", "time"),
                    ("序号", "位号", "X(mm)", "Y(mm)", "角度", "镜像", "结果", "备注", "确认时间"),
                    (55, 95, 95, 95, 62, 62, 60, 100, 104))
        names = _dedupe_names(hs)
        rmk = "检查备注" if any(n == "备注" for n in names) else "备注"
        cols = ["c%d" % i for i in range(len(names))] + ["result", "remark", "time"]
        heads = names + ["结果", rmk, "确认时间"]
        widths = []
        for n in names:
            k = _header_kind(n)
            if k == "no":
                widths.append(55)
            elif k in ("rot", "mir"):
                widths.append(62)
            elif k in ("refdes", "x", "y"):
                widths.append(95)
            else:                       # 封装 / 不装点 / 备注 等附加列：留够常见机型名长度
                widths.append(105)
        widths += [60, 100, 104]      # 结果/备注/确认时间：留窄一点，保证前几列和「结果」不用横向拖动
        return tuple(cols), tuple(heads), tuple(widths)

    def _row_values(self, r):
        """按当前列定义取一行显示值（原始列直接显示文件原文）。"""
        vals = []
        for c in self._tcols:
            if c == "no":
                vals.append(r.get("no", ""))
            elif c.startswith("c") and c[1:].isdigit():
                raw = r.get("raw") or []
                i = int(c[1:])
                vals.append(raw[i] if i < len(raw) else "")
            elif c == "refdes":
                vals.append(r["refdes"])
            elif c == "x":
                vals.append("%.3f" % r["x"])
            elif c == "y":
                vals.append("%.3f" % r["y"])
            elif c == "rot":
                vals.append("%.0f" % r["rot"])
            elif c == "mir":
                vals.append(r["mir"])
            elif c == "result":
                vals.append(r["result"] or "")
            elif c == "remark":
                vals.append(r["remark"] or "")
            elif c == "time":
                vals.append(r["time"] or "")
            else:
                vals.append("")
        return tuple(vals)

    def _fill_table(self):
        self._loading_tree = True
        cols, heads, widths = self._table_spec()
        self._tcols = cols
        if tuple(self.tree["columns"]) != tuple(cols):
            self.tree.configure(columns=cols)
        for c, h, w in zip(cols, heads, widths):
            self.tree.heading(c, text=h)
            self.tree.column(c, width=w, minwidth=max(40, int(w * 0.6)),
                             anchor="w" if c in ("remark", "time") else "center",
                             stretch=True)
        for it in self.tree.get_children():
            self.tree.delete(it)
        for i, row in enumerate(self.coords):
            self.tree.insert("", "end", iid=str(i), values=self._row_values(row),
                             tags=(row["result"] or "none",))
        self._loading_tree = False

    def _update_table_row(self, i):
        if i < 0 or i >= len(self.coords):
            return
        row = self.coords[i]
        iid = self.tree.get_children()[i]
        self.tree.item(iid, values=self._row_values(row),
                       tags=(row["result"] or "none",))

    def _refresh_status(self):
        n = len(self.coords)
        ok = sum(1 for r in self.coords if r["result"] == "OK")
        ng = sum(1 for r in self.coords if r["result"] == "NG")
        if n:
            self.lbl_prog.config(text=_elide("已确认 %d / %d   （OK %d ｜ NG %d）" % (ok + ng, n, ok, ng), 42))
            self.prog["value"] = (ok + ng) / n * 100
        else:
            self.lbl_prog.config(text="")
            self.prog["value"] = 0

    # ---------------- 导出 ----------------
    def export_xlsx(self):
        """导出首检结果为 XLSX；判定 NG 的点位自动截取图片局部区域插入对应行。"""
        if not self.coords:
            messagebox.showinfo("提示", "尚未导入坐标")
            return
        base = os.path.splitext(os.path.basename(self.coord_path or "首检结果"))[0]
        path = filedialog.asksaveasfilename(
            title="导出首检结果（XLSX，NG 点位自动附局部截图）",
            defaultextension=".xlsx",
            initialfile=base + "_首检结果.xlsx",
            filetypes=[("Excel 文件", "*.xlsx")])
        if not path:
            return
        try:
            import tempfile as _tf
            from openpyxl import Workbook
            from openpyxl.styles import Font, Alignment, PatternFill
            from openpyxl.drawing.image import Image as XLImage

            wb = Workbook()
            ws = wb.active
            ws.title = "首检结果"
            # 表头按导入文件的原始列（原样文字，解析阶段已补齐"序号"列）+ 结果/截图/备注/时间
            hs = self.coord_headers or []
            has_raw = bool(self.coords) and all("raw" in r for r in self.coords)
            if hs and has_raw:
                names = _dedupe_names(hs)
                rmk_name = "检查备注" if any(n == "备注" for n in names) else "备注"
                headers = names + ["结果", "NG局部截图", rmk_name, "确认时间"]
                widths = [14] * len(names) + [8, 30, 20, 18]
            else:
                headers = ["序号", "位号", "X(mm)", "Y(mm)", "角度(°)", "面别",
                           "结果", "NG局部截图", "备注", "确认时间"]
                widths = [8, 12, 11, 11, 9, 8, 8, 30, 22, 18]
            ws.append(headers)
            hfill = PatternFill("solid", fgColor="D9E1F2")
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=1, column=c)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = hfill
            from openpyxl.utils import get_column_letter
            for i, wdt in enumerate(widths, start=1):
                ws.column_dimensions[get_column_letter(i)].width = wdt

            n_orig = (len(names) if (hs and has_raw) else 6)     # 原始数据列数（含"序号"列）
            col_res = n_orig + 1                                 # 结果列
            col_shot = col_res + 1                               # NG 截图列

            def _cv(s):
                """原始文字转 Excel 值：纯数字转数字，其余保持原文。"""
                t = str(s).strip()
                if not t:
                    return ""
                if len(t) < 12 and (t.count("-") == 0 or t.startswith("-")):
                    try:
                        f = float(t)
                        return int(f) if f == int(f) else f
                    except Exception:
                        return t
                return t

            ng_count = 0
            for i, r in enumerate(self.coords, start=2):
                if hs and has_raw:
                    raw = list(r.get("raw") or [])
                    raw = (raw + [""] * n_orig)[:n_orig]
                    body = [_cv(v) for v in raw]
                else:
                    body = [r.get("no", i - 1), r.get("refdes", ""),
                            round(r.get("x", 0.0), 4), round(r.get("y", 0.0), 4),
                            "%.0f" % r.get("rot", 0.0), r.get("mir", "")]
                ws.append(body + [r["result"] or "", "", r["remark"] or "", r["time"] or ""])
                if r["result"] == "NG":
                    ng_count += 1
                    res_cell = ws.cell(row=i, column=col_res)
                    res_cell.font = Font(bold=True, color="D1242F")
                    # 截取 NG 点位图片局部区域
                    if self.transform is not None and self.img is not None:
                        px, py = transform_point(self.transform, r["x"], r["y"])
                        half = 450   # 截图半径（225×2，再扩大1倍以容纳大器件）
                        x0 = max(0, int(px - half))
                        y0 = max(0, int(py - half))
                        x1 = min(self.img.width, int(px + half))
                        y1 = min(self.img.height, int(py + half))
                        if x1 > x0 and y1 > y0:
                            crop = self.img.crop((x0, y0, x1, y1))
                            wdt = 280   # 显示宽度同步加大，避免大图被缩得太小看不清
                            hgt = max(1, int(crop.height * wdt / crop.width))
                            crop = crop.resize((wdt, hgt), Image.Resampling.LANCZOS)
                            tmp = os.path.join(_tf.gettempdir(), "ng_shot_%d_%s.png"
                                               % (i, str(r["refdes"]).replace("/", "_")))
                            crop.save(tmp, "PNG")
                            xi = XLImage(tmp)
                            xi.width = wdt
                            xi.height = hgt
                            ws.add_image(xi, "%s%d" % (get_column_letter(col_shot), i))
                            ws.row_dimensions[i].height = hgt * 0.78
                    else:
                        ws.cell(row=i, column=col_shot, value="(未对位，无截图)")
            wb.save(path)
        except Exception as ex:
            messagebox.showerror("错误", f"导出失败：\n{ex}")
            return
        msg = "已保存：\n%s" % path
        if ng_count:
            msg += "\n\n共 %d 个 NG 点位，局部截图已插入对应行。" % ng_count
        messagebox.showinfo("导出成功", msg)

    # ---------------- 操作说明 ----------------
    def show_help(self):
        """弹出操作说明窗口（参考案例样式：标题 + 滚动文本区）。"""
        win = tk.Toplevel(self.root)
        win.title("操作说明 - PCBA 首检确认工具")
        win.geometry("780x640")
        txt = tk.Text(win, wrap="word", font=("Microsoft YaHei UI", 11), padx=14, pady=12)
        sb = ttk.Scrollbar(win, command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)
        content = HELP_TEXT
        txt.insert("1.0", content)
        txt.configure(state="disabled")

    # ---------------- 图文使用说明（v1.7.0：帮助 → 图文使用说明） ----------------
    def show_help_guide(self):
        """图文使用说明窗口：读取同源《图文使用说明.md》，内嵌标注截图渲染到滚动页面。
        资源缺失（如未打包 md / 图片）时自动回退到纯文字版操作说明。"""
        import re
        import sys
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        md_path = os.path.join(base, "图文使用说明.md")
        if not os.path.isfile(md_path):
            self.show_help()
            return
        try:
            with open(md_path, "r", encoding="utf-8") as f:
                md = f.read()
        except Exception:
            self.show_help()
            return
        # 单实例：已打开则提到前台
        win = getattr(self, "_guide_win", None)
        if win is not None:
            try:
                if win.winfo_exists():
                    win.deiconify(); win.lift(); win.focus_force()
                    return
            except Exception:
                pass
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        ww = min(1180, max(820, sw - 80))
        wh = min(880, max(560, sh - 100))
        win = tk.Toplevel(self.root)
        self._guide_win = win
        win.title("图文使用说明 - PCBA 首检确认工具")
        win.geometry("%dx%d+%d+%d" % (ww, wh, max(0, (sw - ww) // 2), max(0, (sh - wh) // 2)))
        win.minsize(720, 480)
        win.configure(bg="#ffffff")

        bar = tk.Frame(win, bg="#1f6feb")
        bar.pack(fill="x")
        tk.Label(bar, text="PCBA 首检确认工具 · 图文使用说明", bg="#1f6feb", fg="#ffffff",
                 font=("Microsoft YaHei UI", 13, "bold"), padx=16, pady=9).pack(side="left")
        tk.Label(bar, text="菜单「帮助 → 图文使用说明」可随时打开", bg="#1f6feb", fg="#dbe9ff",
                 font=FONT_S).pack(side="right", padx=14)

        foot = tk.Frame(win, bg="#f5f7fa")
        foot.pack(side="bottom", fill="x")
        tk.Frame(win, bg="#e5e7eb", height=1).pack(side="bottom", fill="x")
        ttk.Button(foot, text="文字版操作说明", command=self.show_help).pack(side="left", padx=12, pady=7)
        ttk.Button(foot, text="关闭", command=win.destroy).pack(side="right", padx=12, pady=7)

        body = tk.Frame(win, bg="#ffffff")
        body.pack(fill="both", expand=True)
        txt = tk.Text(body, wrap="word", bg="#ffffff", fg="#24292f", bd=0,
                      highlightthickness=0, padx=42, pady=16, cursor="arrow",
                      font=("Microsoft YaHei UI", 12))
        sb = ttk.Scrollbar(body, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(side="left", fill="both", expand=True)

        txt.tag_configure("h1", font=("Microsoft YaHei UI", 22, "bold"), foreground="#111827",
                          spacing1=4, spacing3=14)
        txt.tag_configure("h2", font=("Microsoft YaHei UI", 16, "bold"), foreground="#1f6feb",
                          spacing1=22, spacing3=8)
        txt.tag_configure("h3", font=("Microsoft YaHei UI", 13, "bold"), foreground="#24292f",
                          spacing1=12, spacing3=6)
        txt.tag_configure("p", font=("Microsoft YaHei UI", 12), foreground="#24292f",
                          lmargin1=2, lmargin2=2, spacing1=2, spacing3=8)
        txt.tag_configure("li", font=("Microsoft YaHei UI", 12), foreground="#24292f",
                          lmargin1=30, lmargin2=52, spacing3=5)
        txt.tag_configure("img", justify="center", spacing1=10, spacing3=2)
        txt.tag_configure("cap", font=("Microsoft YaHei UI", 10), foreground="#6b7280",
                          justify="center", spacing3=16)
        txt.tag_configure("bold", font=("Microsoft YaHei UI", 12, "bold"))
        txt.tag_configure("code", font=("Consolas", 11), background="#f1f3f5")

        inline_re = re.compile(r"(\*\*[^*]+?\*\*|`[^`]+`)")
        img_re = re.compile(r"^!\[(.*?)\]\((.+?)\)\s*$")
        num_re = re.compile(r"^(\d+)\.\s+(.*)$")
        photos = []
        self._guide_photos = photos
        max_w = max(520, ww - 150)

        def emit_inline(s, tags):
            for part in inline_re.split(s):
                if not part:
                    continue
                if part.startswith("**") and part.endswith("**") and len(part) > 4:
                    txt.insert("end", part[2:-2], tuple(tags) + ("bold",))
                elif part.startswith("`") and part.endswith("`") and len(part) > 2:
                    txt.insert("end", part[1:-1], tuple(tags) + ("code",))
                else:
                    txt.insert("end", part, tuple(tags))

        def emit_heading(s, tag):
            emit_inline(s, (tag,))
            txt.insert("end", "\n", (tag,))

        lines = md.splitlines()
        i = 0
        while i < len(lines):
            s = lines[i].strip()
            i += 1
            if not s:
                continue
            if s.startswith("### "):
                emit_heading(s[4:].strip(), "h3"); continue
            if s.startswith("## "):
                emit_heading(s[3:].strip(), "h2"); continue
            if s.startswith("# "):
                emit_heading(s[2:].strip(), "h1"); continue
            m = img_re.match(s)
            if m:
                alt, rel = m.group(1).strip(), m.group(2).strip().replace("\\", "/")
                p = rel if os.path.isabs(rel) else os.path.join(base, rel)
                shown = False
                try:
                    if os.path.isfile(p):
                        im = Image.open(p)
                        im.load()
                        if im.width > max_w:
                            nh = max(1, int(round(im.height * max_w / im.width)))
                            im = im.resize((max_w, nh), Image.Resampling.LANCZOS)
                        ph = ImageTk.PhotoImage(im)
                        photos.append(ph)
                        st = txt.index("end-1c")
                        txt.image_create("end", image=ph)
                        txt.tag_add("img", st, "end-1c")
                        txt.insert("end", "\n")
                        shown = True
                except Exception:
                    shown = False
                if alt:
                    if shown:
                        emit_inline(alt, ("cap",))
                        txt.insert("end", "\n", ("cap",))
                    else:
                        emit_inline("（图片缺失：%s）" % alt, ("cap",))
                        txt.insert("end", "\n", ("cap",))
                continue
            if s.startswith("- "):
                txt.insert("end", "•  ", ("li",))
                emit_inline(s[2:].strip(), ("li",))
                txt.insert("end", "\n", ("li",))
                continue
            m = num_re.match(s)
            if m:
                txt.insert("end", "%s.  " % m.group(1), ("li",))
                emit_inline(m.group(2).strip(), ("li",))
                txt.insert("end", "\n", ("li",))
                continue
            # 普通段落：合并连续文本行
            buf = [s]
            while i < len(lines):
                t = lines[i].strip()
                if (not t or t.startswith("#") or t.startswith("- ")
                        or img_re.match(t) or num_re.match(t)):
                    break
                buf.append(t)
                i += 1
            emit_inline(" ".join(buf), ("p",))
            txt.insert("end", "\n", ("p",))

        txt.configure(state="disabled")

        def _scroll(delta_units):
            txt.yview_scroll(delta_units, "units")
            return "break"

        def _wheel(e):
            txt.yview_scroll(int(-e.delta / 120) * 3, "units")
            return "break"

        txt.bind("<MouseWheel>", _wheel)
        txt.bind("<Up>", lambda e: _scroll(-2))
        txt.bind("<Down>", lambda e: _scroll(2))
        txt.bind("<Prior>", lambda e: _scroll(-max(3, txt.winfo_height() // 22)))
        txt.bind("<Next>", lambda e: _scroll(max(3, txt.winfo_height() // 22)))
        txt.bind("<Home>", lambda e: (txt.yview_moveto(0.0), "break")[1])
        txt.bind("<End>", lambda e: (txt.yview_moveto(1.0), "break")[1])
        txt.focus_set()
        for w in (txt,):
            w.bind("<Button-1>", lambda e: w.focus_set())

    # ---------------- 项目导入 / 导出（图片+坐标+对位参数+进度） ----------------
    def export_project(self):
        """把图片、坐标、三点对位参数与检查进度打包为单个 .pba 项目文件，
        之后用「导入项目」可一键恢复，无需重新对位。"""
        if self.img is None:
            messagebox.showinfo("提示", "请先打开 PCB 图片")
            return
        if not self.coords:
            messagebox.showinfo("提示", "请先导入坐标文件")
            return
        base = os.path.splitext(os.path.basename(self.coord_path or "首检项目"))[0]
        path = filedialog.asksaveasfilename(
            title="导出首检项目（含图片与对位参数）",
            defaultextension=".pba",
            initialfile=base + "_首检项目.pba",
            filetypes=[("PCBA 首检项目", "*.pba")])
        if not path:
            return
        try:
            payload = dict(
                version=2,
                img_name=os.path.basename(self.img_path or "image.png"),
                coord_name=os.path.basename(self.coord_path or ""),
                cur=self.cur if self.cur >= 0 else 0,
                coords=[dict(r) for r in self.coords],
                headers=list(self.coord_headers or []),
                transform=self.transform,
                align_refs=list(self.align_refs),
                align_pts=[list(p) for p in self.align_pts],
            )
            ext = os.path.splitext(payload["img_name"])[1].lower().lstrip(".")
            fmt_map = {"jpg": "JPEG", "jpeg": "JPEG", "png": "PNG",
                       "webp": "WEBP", "bmp": "PNG", "tif": "PNG",
                       "tiff": "PNG", "": "PNG"}
            fmt = fmt_map.get(ext, "PNG")
            save_ext = "png" if fmt == "PNG" else ext
            buf = io.BytesIO()
            self.img.save(buf, format=fmt)
            data = buf.getvalue()
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("project.json",
                           json.dumps(payload, ensure_ascii=False, default=str))
                z.writestr("image." + save_ext, data)
        except Exception as ex:
            messagebox.showerror("错误", f"导出项目失败：\n{ex}")
            return
        messagebox.showinfo("导出成功",
                            "项目已导出（含图片、坐标、对位参数与检查进度）：\n%s\n\n"
                            "之后用「导入项目」即可直接恢复对位继续检查。" % path)

    def import_project(self):
        """导入 .pba 项目文件：图片、坐标、三点对位参数与检查进度一键恢复。"""
        path = filedialog.askopenfilename(
            title="导入 PCBA 首检项目",
            filetypes=[("PCBA 首检项目", "*.pba"), ("所有文件", "*.*")])
        if not path:
            return
        try:
            with zipfile.ZipFile(path, "r") as z:
                names = set(z.namelist())
                if "project.json" not in names:
                    raise ValueError("项目文件缺少 project.json")
                payload = json.loads(z.read("project.json").decode("utf-8"))
                img_name = payload.get("img_name", "image.png")
                img_bytes = None
                for cand in (img_name, "image.png", "image.jpg", "image.jpeg"):
                    if cand in names:
                        img_bytes = z.read(cand)
                        img_name = cand
                        break
                if img_bytes is None:
                    raise ValueError("项目文件中未找到图片数据")
            img, _dscale = self._open_rgb_image_safe(io.BytesIO(img_bytes))
            rows = [dict(r) for r in payload["coords"]]
            if not rows:
                raise ValueError("项目文件中无坐标数据")
            headers = payload.get("headers") or None
            t = payload.get("transform")
            cur = payload.get("cur", 0)
        except Exception as ex:
            messagebox.showerror("错误", f"导入项目失败：\n{ex}")
            return

        self.img = img
        self.img_path = os.path.join(os.path.dirname(path), img_name)
        self.coords = rows
        self.coord_headers = headers
        self.coord_path = path
        self.transform = t
        self.cur = -1
        self.align_mode = False
        self._pop_close()
        self.align_refs = list(payload.get("align_refs") or [])
        self.align_pts = [tuple(p) for p in (payload.get("align_pts") or [])]
        for ex, ey in ((self.e_x1, self.e_y1), (self.e_x2, self.e_y2), (self.e_x3, self.e_y3)):
            ex.delete(0, "end")
            ey.delete(0, "end")
        self._fill_combos()
        self._fill_table()
        self.lbl_img.config(text=_file_label("图片：", img_name + f"   ({img.width}×{img.height})", "", 48))
        self.lbl_crd.config(text=_file_label("坐标：", os.path.basename(path), "   （%d 个元件）" % len(rows), 48))
        self._make_minimap()
        self._reset_view()
        self._refresh_status()
        if t is not None:
            mirror = "是（镜像面）" if t.get("mirrored") else "否"
            self.lbl_param.config(text="对位参数已恢复：镜像 %s ｜ 旋转 %.2f° ｜ X 比例 %.3f × Y 比例 %.3f px/mm"
                                       % (mirror, t.get("angle_deg", 0), t.get("sx", 0), t.get("sy", 0)))
            self._align_status("项目已导入：图片 + 坐标 + 对位参数 + 检查进度已恢复，可直接开始检查（↑/↓ 或 Enter/空格）", "#1a6fb5")
            self.select(cur if 0 <= cur < len(rows) else 0)
        else:
            self._align_status("项目已导入（未包含对位参数），请重新三点对位", "#555555")
            self._fit_view()
        self.canvas.focus_set()


def main():
    root = tk.Tk()
    # 把根窗口位置/大小对齐登录窗（460x420 居中），让空白"tk"小窗正好被登录窗压住
    root.update_idletasks()
    sw, sh = root.winfo_screenwidth(), root.winfo_screenheight()
    root.geometry("460x340+%d+%d" % ((sw - 460) // 2, (sh - 340) // 2))
    # 启动登录：未登录直接退出
    if not login_dialog(root):
        root.destroy()
        return
    App(root)
    root.state("zoomed")   # 主程序窗口直接最大化
    root.mainloop()


# ---------------- 本机设置（pcba_settings.json，与 exe 同目录） ----------------
def _settings_path():
    import sys
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    return os.path.join(base, "pcba_settings.json")

def load_settings():
    try:
        with open(_settings_path(), "r", encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}

def save_settings(patch):
    try:
        d = load_settings()
        d.update(patch)
        with open(_settings_path(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# ---------------- 用户登录 / 权限 ----------------
DEFAULT_USERS = {
    "admin": {"pwd": "123456", "role": "admin"},
    "guest": {"pwd": "0000",   "role": "user"},
}

def _users_path():
    import sys
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    # 写 exe 同目录（开发态写脚本目录）
    if getattr(sys, "frozen", False):
        base = os.path.dirname(sys.executable)
    return os.path.join(base, "pcba_users.json")

def load_users():
    p = _users_path()
    if not os.path.exists(p):
        return dict(DEFAULT_USERS)
    try:
        with open(p, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return dict(DEFAULT_USERS)

def save_users(users):
    try:
        with open(_users_path(), "w", encoding="utf-8") as f:
            json.dump(users, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

def login_dialog(root):
    """模态登录窗；返回 True 登录成功，False 取消/退出。"""
    import sys
    users = load_users()
    win = tk.Toplevel(root)
    win.title("用户登录")
    win.geometry("460x340")
    win.resizable(False, False)
    win.transient(root)
    win.grab_set()
    # 登录窗图标与主程序一致
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    icon_png = os.path.join(base, "app_icon.png")
    if os.path.exists(icon_png):
        _lg_icon = tk.PhotoImage(file=icon_png)
        win.iconphoto(True, _lg_icon)
    # 居中
    win.update_idletasks()
    sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
    win.geometry("+%d+%d" % ((sw - 460) // 2, (sh - 340) // 2))

    tk.Label(win, text="PCBA 首检确认工具", font=("Microsoft YaHei UI", 16, "bold"),
             fg="#1a6fb5").pack(pady=(24, 4))
    tk.Label(win, text="First Article Inspection (FAI)", font=("Microsoft YaHei UI", 10),
             fg="#888").pack(pady=(0, 14))

    box = tk.Frame(win)
    box.pack(pady=4)
    tk.Label(box, text="用户:", font=FONT).grid(row=0, column=0, padx=6, pady=8, sticky="e")
    cb_user = ttk.Combobox(box, width=22, font=FONT, values=list(users.keys()))
    cb_user.set("admin")
    cb_user.grid(row=0, column=1, padx=6, pady=8)
    tk.Label(box, text="密码:", font=FONT).grid(row=1, column=0, padx=6, pady=8, sticky="e")
    e_pwd = ttk.Entry(box, width=24, font=FONT, show="*")
    e_pwd.grid(row=1, column=1, padx=6, pady=8)

    result = {"ok": False}
    def do_login():
        u = cb_user.get().strip()
        p = e_pwd.get()
        if u in users and users[u].get("pwd") == p:
            result["ok"] = True
            result["user"] = u
            result["role"] = users[u].get("role", "user")
            win.destroy()
        else:
            messagebox.showerror("登录失败", "用户名或密码错误", parent=win)
            e_pwd.delete(0, "end")
            e_pwd.focus_set()
    def do_cancel():
        win.destroy()

    btns = tk.Frame(win)
    btns.pack(pady=24)
    ttk.Button(btns, text="确认(O)", command=do_login).pack(side="left", padx=8)
    ttk.Button(btns, text="取消(C)", command=do_cancel).pack(side="left", padx=8)

    e_pwd.bind("<Return>", lambda e: do_login())
    cb_user.bind("<Return>", lambda e: e_pwd.focus_set())
    cb_user.focus_set()
    root.wait_window(win)
    if result["ok"]:
        App.current_user = result["user"]
        App.current_role = result["role"]
    return result["ok"]


if __name__ == "__main__":
    main()
