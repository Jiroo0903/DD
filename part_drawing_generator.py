# encoding: UTF-8
"""
板式家具部件图自动生成系统
============================
使用参考 DWG 的"部件图图框"块作为图框模板。
图框块内部坐标（块定义 BBox: 15~1470 × 15~1035）：
  · 标题栏: y=15~90, 右半部 x=378.8~1106.2
  · 左列视图区: x=15~742.5, y=90~1035 (上下二等分)
  · 右列视图区: x=742.5~1470, y=90~1035 (上下四等分)
  · 列分隔线: x=742.5, 中间横线: y=562.5

比例自动匹配：1:5/1:8/1:10/1:15/1:20

使用方式：
  python part_drawing_generator.py <skp文件>          # 单个文件
  python part_drawing_generator.py --folder <文件夹>   # 批量处理
"""

import sys, io, os, json, math, time, subprocess, traceback, tempfile, shutil

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import pythoncom

# ============================================================================
# 图框块参数（来自参考 DWG "部件图图框" 块定义）
# ============================================================================
REFERENCE_DWG = r'D:\02_AI项目\03_模型图生成部件图\⑳抽左側.dwg'
FRAME_BLOCK = "部件图图框"

# 块内部坐标 (scale=1.0 时)
BLK_X_MIN = 15.0     # 左边界
BLK_X_MAX = 1470.0   # 右边界 (总宽 1455)
BLK_Y_MIN = 15.0     # 下边界 (标题栏底)
BLK_Y_MAX = 1035.0   # 上边界 (总高 1020)
BLK_TITLE_TOP = 90.0 # 标题栏上沿
BLK_MID_Y = 562.5    # 中间横线
BLK_COL_SEP = 742.5  # 左右列分隔
BLK_LEFT_CX = (15 + 742.5) / 2   # 左列中心 x
BLK_RIGHT_CX = (742.5 + 1470) / 2  # 右列中心 x

# 左列每个视图可用区域
BLK_LEFT_VW = 742.5 - 15      # = 727.5
BLK_LEFT_VH = (1035 - 90) / 2 # = 472.5

# 右列每个视图可用区域
BLK_RIGHT_VW = 1470 - 742.5     # = 727.5
BLK_RIGHT_VH = (1035 - 90) / 4  # = 236.25

# 图框设计比例（1:5），图框缩放因子 = 5 / 目标比例
FRAME_BASE_SCALE = 5

# 可用比例列表
AVAILABLE_SCALES = [5, 8, 10, 15, 20]

# 文本样式名
TEXT_STYLE = "标 注－A"

def dim_style_for_scale(scale):
    """根据比例返回标注样式名"""
    return f"ECOE-{int(scale)}"

# 默认标注样式（1:5 时的后备）
DIM_STYLE = "ECOE-5"

# 六视图投影定义
# 右列自下而上: 右→左→后→前, 左列自下而上: 底→顶
SIX_VIEWS = [
    ("底视图",  "XY", True,  False),   # 左列下
    ("顶视图",  "XY", False, False),   # 左列上
    ("右视图",  "YZ", True,  False),   # 右列第1行
    ("左视图",  "YZ", False, False),   # 右列第2行
    ("后视图",  "XZ", True,  False),   # 右列第3行
    ("前视图",  "XZ", False, False),   # 右列第4行
]


# ============================================================================
# 比例选择
# ============================================================================

def select_scale(pw, pd, ph):
    # 六视图投影尺寸估算：
    # 底/顶视图 (XY投影): w≈pw, h≈pd
    # 前/后视图 (XZ投影): w≈pw, h≈ph
    # 左/右视图 (YZ投影): w≈pd, h≈ph
    left_vw = max(pw, pd)   # 左列视图最大宽度
    left_vh = pd            # 左列视图最大高度 (XY投影高度=深度)
    right_vw = max(pw, pd)  # 右列视图最大宽度
    right_vh = ph           # 右列视图最大高度 = 板厚

    # 余量系数：视图+标注 = 视图 × 1.6
    margin = 1.6

    for ds in AVAILABLE_SCALES:
        bs = ds / FRAME_BASE_SCALE  # block scale: 1:5→1.0, 1:10→2.0
        lvw = BLK_LEFT_VW * bs
        lvh = BLK_LEFT_VH * bs
        rvw = BLK_RIGHT_VW * bs
        rvh = BLK_RIGHT_VH * bs

        if (left_vw * margin <= lvw and left_vh * margin <= lvh and
            right_vw * margin <= rvw and right_vh * margin <= rvh):
            return ds, bs

    # Fallback: 使用最大比例
    ds = 20
    return ds, ds / FRAME_BASE_SCALE


# ============================================================================
# AcadConnection
# ============================================================================

class AcadConnection:
    def __init__(self):
        self.acad = None
        self.doc = None
        self.ms = None
        self._coinit = False

    def connect(self):
        import win32com.client
        pythoncom.CoInitialize()
        self._coinit = True

        # 使用 Dispatch 而非 GetActiveObject，COM 兼容性更好
        try:
            self.acad = win32com.client.Dispatch("AutoCAD.Application.25")
            _ = self.acad.Name
        except:
            # AutoCAD 未运行，启动它
            subprocess.Popen([r"E:\03_软件&安装包\AutoCAD 2026\acad.exe"])
            for i in range(60):
                time.sleep(3)
                try:
                    self.acad = win32com.client.Dispatch("AutoCAD.Application.25")
                    _ = self.acad.Name
                    break
                except:
                    continue

        if not self.acad:
            raise RuntimeError("无法连接 AutoCAD 2026")

        time.sleep(5)
        try:
            self.acad.Visible = True
        except:
            pass
        time.sleep(3)
        return True

    def disconnect(self):
        self.acad = None
        self.doc = None
        self.ms = None
        if self._coinit:
            pythoncom.CoUninitialize()
            self._coinit = False

    def _wait_acad(self, acad, timeout=60):
        """等待 AutoCAD COM 就绪"""
        deadline = time.time() + timeout
        while time.time() < deadline:
            try:
                _ = acad.Documents.Count
                return True
            except:
                time.sleep(3)
        return False

    def new_doc(self):
        """使用参考 DWG 模板，打开后清空 ModelSpace，块定义保留"""
        import win32com.client

        if self.doc:
            try:
                self.doc.Close(False)
            except:
                pass
            self.doc = None
            self.ms = None
        time.sleep(1)

        # 关闭残留文档
        try:
            for i in range(self.acad.Documents.Count - 1, -1, -1):
                try:
                    self.acad.Documents.Item(i).Close(False)
                except:
                    pass
        except:
            pass
        time.sleep(2)

        tmpdir = os.path.join(tempfile.gettempdir(), "acad_output")
        os.makedirs(tmpdir, exist_ok=True)
        self._tmpl_path = os.path.join(tmpdir, f"tmpl_{int(time.time()*1000)}.dwg")
        shutil.copy2(REFERENCE_DWG, self._tmpl_path)
        tmpl_name = os.path.basename(self._tmpl_path)

        # 打开模板 (不依赖返回值，Open 返回的是 <COMObject Open> 而非 Document)
        self.acad.Documents.Open(self._tmpl_path)
        time.sleep(6)

        # 重新 Dispatch 获取全新 COM 引用
        self.acad = win32com.client.Dispatch("AutoCAD.Application.25")
        time.sleep(2)

        # 从集合中查找文档
        self.doc = None
        for i in range(self.acad.Documents.Count):
            d = self.acad.Documents.Item(i)
            try:
                if d.Name == tmpl_name:
                    self.doc = d
                    break
            except:
                pass
        if not self.doc:
            raise RuntimeError(f"无法找到打开的文档: {tmpl_name}")
        self.ms = self.doc.ModelSpace

        # 清空 ModelSpace
        self._clear_ms()

        # 设置样式
        try:
            self.doc.ActiveTextStyle = self.doc.TextStyles.Item(TEXT_STYLE)
        except Exception as e:
            print(f"  [WARN] 文本样式 '{TEXT_STYLE}': {e}")
        try:
            self.doc.ActiveDimStyle = self.doc.DimStyles.Item(DIM_STYLE)
            # 设置 DimScale 匹配比例（在 insert_frame 后调用 set_dim_scale）
        except Exception as e:
            print(f"  [WARN] 标注样式 '{DIM_STYLE}': {e}")

        time.sleep(0.5)

    def _clear_ms(self):
        """删除 ModelSpace 中所有实体"""
        count = self.ms.Count
        for i in range(count - 1, -1, -1):
            try:
                ent = self.ms.Item(i)
                ent.Delete()
            except:
                pass
        remaining = self.ms.Count
        if remaining > 0:
            print(f"  [WARN] ModelSpace 仍有 {remaining} 个实体")
        else:
            print(f"  已清空 {count} 个模板实体")

    def insert_frame(self, block_scale, drawing_scale):
        """插入"部件图图框"块"""
        insert_x = 0.0
        insert_y = 0.0
        ref = self.ms.InsertBlock(
            self.pt(insert_x, insert_y),
            FRAME_BLOCK,
            block_scale, block_scale, block_scale, 0.0
        )
        self._frame_ref = ref
        self._block_scale = block_scale

        # 计算模型空间中的对应坐标
        self._insert_x = insert_x
        self._insert_y = insert_y
        self.left_margin = insert_x + BLK_X_MIN * block_scale
        self.title_bottom = insert_y + BLK_Y_MIN * block_scale
        self.title_top = insert_y + BLK_TITLE_TOP * block_scale
        self.col_sep_x = insert_x + BLK_COL_SEP * block_scale
        self.mid_y = insert_y + BLK_MID_Y * block_scale
        self.view_top = insert_y + BLK_Y_MAX * block_scale
        self.view_right = insert_x + BLK_X_MAX * block_scale
        self.col_w = (BLK_COL_SEP - BLK_X_MIN) * block_scale
        self.left_cx = insert_x + BLK_LEFT_CX * block_scale
        self.right_cx = insert_x + BLK_RIGHT_CX * block_scale

        print(f"  图框已插入: 比例 1:{drawing_scale} (缩放 {block_scale:.4f}x)")
        return insert_x, insert_y

    def set_dim_scale(self, drawing_scale):
        """设置标注全局比例及对应标注样式"""
        self._dim_style = dim_style_for_scale(drawing_scale)
        try:
            self.doc.SetVariable("DIMSCALE", float(drawing_scale))
        except Exception as e:
            print(f"  [WARN] DIMSCALE: {e}")
        try:
            self.doc.ActiveDimStyle = self.doc.DimStyles.Item(self._dim_style)
        except Exception as e:
            print(f"  [WARN] DimStyle '{self._dim_style}': {e}")

    @property
    def VARIANT(self):
        import win32com.client
        return win32com.client.VARIANT

    def pt(self, x, y, z=0.0):
        return self.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x, y, z])

    def use_layer(self, name):
        self.doc.ActiveLayer = self.doc.Layers.Item(name)

    def add_line(self, x1, y1, x2, y2):
        return self.ms.AddLine(self.pt(x1, y1), self.pt(x2, y2))

    def add_leader(self, points, annotation=None, leader_type=0):
        """QLEADER引线: points=[(x1,y1),(x2,y2),...], type: 0=直线带箭头 1=样条带箭头 2=直线无箭头 3=样条无箭头"""
        flat = []
        for x, y in points:
            flat.extend([x, y, 0.0])
        pts_var = self.VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, flat)
        leader = self.ms.AddLeader(pts_var, annotation, leader_type)
        try:
            leader.ArrowheadType = 2  # 实心闭合箭头
        except:
            pass
        return leader

    def add_circle(self, cx, cy, r):
        return self.ms.AddCircle(self.pt(cx, cy), r)

    def add_text(self, x, y, text, height=3.5, rotation=0):
        return self.ms.AddText(text, self.pt(x, y), height)

    def add_dim(self, x1, y1, x2, y2, tx, ty):
        return self.ms.AddDimAligned(
            self.pt(x1, y1), self.pt(x2, y2), self.pt(tx, ty))

    def add_rotated_dim(self, x1, y1, x2, y2, tx, ty):
        """添加线性标注 (DIMLINEAR) — 使用 AddDimAligned 对水平/垂直端点等效"""
        dim = self.ms.AddDimAligned(self.pt(x1, y1), self.pt(x2, y2), self.pt(tx, ty))
        try:
            dim.StyleName = getattr(self, '_dim_style', DIM_STYLE)
        except:
            pass
        return dim

    def zoom_extents(self):
        self.acad.ZoomExtents()

    def save(self, path):
        tmpdir = os.path.join(tempfile.gettempdir(), "acad_output")
        os.makedirs(tmpdir, exist_ok=True)
        tmp = os.path.join(tmpdir, f"tmp_{int(time.time()*1000)}.dwg")
        try:
            self.doc.SaveAs(tmp)
        except:
            self.doc.Save()
            self.doc.SaveAs(tmp)
        self.doc.Close(False)
        self.doc = None
        self.ms = None

        if hasattr(self, '_tmpl_path') and os.path.exists(self._tmpl_path):
            try:
                os.remove(self._tmpl_path)
            except:
                pass

        out_dir = os.path.dirname(path)
        os.makedirs(out_dir, exist_ok=True)
        if os.path.exists(path):
            try:
                os.remove(path)
            except:
                path = os.path.join(out_dir,
                    f"{os.path.splitext(os.path.basename(path))[0]}_{int(time.time())}.dwg")
        try:
            shutil.move(tmp, path)
        except:
            shutil.copy2(tmp, path)
            try:
                os.remove(tmp)
            except:
                pass
        return os.path.getsize(path)


# ============================================================================
# 投影引擎
# ============================================================================

def project(edges, faces, circles, proj_type, flip_x, flip_y):
    """3D -> 2D 投影"""

    if proj_type == "XY":
        axis = 2  # 法线过滤轴: Z (顶/底视图看Z方向)
        def m(x,y,z): return (x, y)
        def mc(c):
            n = c['normal']; cx,cy,cz = c['center']; r = c['radius']
            if abs(n[2]) > 0.99: return ('circle', cx, cy, r)
            elif abs(n[1]) > 0.99: return ('h_line', cx-r, cy, cx+r, cy)
            else: return ('v_line', cx, cy-r, cx, cy+r)
    elif proj_type == "XZ":
        axis = 1  # 法线过滤轴: Y (前/后视图看Y方向)
        def m(x,y,z): return (x, z)
        def mc(c):
            n = c['normal']; cx,cy,cz = c['center']; r = c['radius']
            if abs(n[1]) > 0.99: return ('circle', cx, cz, r)
            elif abs(n[2]) > 0.99: return ('h_line', cx-r, cz, cx+r, cz)
            else: return ('v_line', cx, cz-r, cx, cz+r)
    else:  # YZ
        axis = 0  # 法线过滤轴: X (左/右视图看X方向)
        def m(x,y,z): return (y, z)
        def mc(c):
            n = c['normal']; cx,cy,cz = c['center']; r = c['radius']
            if abs(n[0]) > 0.99: return ('circle', cy, cz, r)
            elif abs(n[2]) > 0.99: return ('h_line', cy-r, cz, cy+r, cz)
            else: return ('v_line', cy, cz-r, cy, cz+r)

    proj_lines = []
    proj_circles = []
    extra_lines = []

    for e in edges:
        x1, y1 = m(e[0], e[1], e[2])
        x2, y2 = m(e[3], e[4], e[5])
        proj_lines.append((x1, y1, x2, y2))

    # 孔位可见性过滤（对照用户验证数据）：
    #   XY投影: 顶(flip_x=F)看 normal.z<0(∅12), 底(flip_x=T)看 normal.z>0(∅10)
    #   XZ投影: 前(flip_x=F)看 normal.y>0(∅5),  后(flip_x=T)看 normal.y<0
    #   YZ投影: 左(flip_x=F)看 normal.x>0,       右(flip_x=T)看 normal.x<0(∅8)
    if proj_type == "XY":
        vis_sign = -1  # XY方向与默认相反
    else:
        vis_sign = 1

    for c in (circles or []):
        n = c['normal']
        vis_axis = n[axis] * vis_sign
        if flip_x:
            if vis_axis > -0.01:
                continue
        else:
            if vis_axis < 0.01:
                continue

        r = mc(c)
        if r[0] == 'circle':
            proj_circles.append((r[1], r[2], r[3]))
        elif r[0] == 'h_line':
            extra_lines.append((r[1], r[2], r[3], r[4]))
        else:
            extra_lines.append((r[1], r[2], r[3], r[4]))

    all_lines = proj_lines + extra_lines

    # 去重圆
    if proj_circles:
        dedup = {}
        for cx, cy, r in proj_circles:
            k = (round(cx, 1), round(cy, 1))
            if k not in dedup or r > dedup[k]:
                dedup[k] = r
        proj_circles = [(cx, cy, r) for (cx, cy), r in dedup.items()]

    # Flip
    if flip_x:
        all_lines = [(-x1, y1, -x2, y2) for x1, y1, x2, y2 in all_lines]
        proj_circles = [(-cx, cy, r) for cx, cy, r in proj_circles]
    if flip_y:
        all_lines = [(x1, -y1, x2, -y2) for x1, y1, x2, y2 in all_lines]
        proj_circles = [(cx, -cy, r) for cx, cy, r in proj_circles]

    return {"lines": all_lines, "circles": proj_circles}


def bbox(geom):
    xs, ys = [], []
    for x1, y1, x2, y2 in geom["lines"]:
        xs.extend([x1, x2]); ys.extend([y1, y2])
    for cx, cy, r in geom["circles"]:
        xs.extend([cx - r, cx + r]); ys.extend([cy - r, cy + r])
    if not xs:
        return 0, 10, 0, 10
    return min(xs), max(xs), min(ys), max(ys)


def translate(geom, dx, dy):
    geom["lines"] = [(x1 + dx, y1 + dy, x2 + dx, y2 + dy)
                     for x1, y1, x2, y2 in geom["lines"]]
    geom["circles"] = [(cx + dx, cy + dy, r) for cx, cy, r in geom["circles"]]


# ============================================================================
# 布局引擎 — 使用图框块内部坐标
# ============================================================================

def layout_six(views_geom, acad):
    """在图框块内布局六视图。块内已按区域分好并带有标签文字。

    块内区域划分 (Y 坐标):
      左列下半: 底视图, y=90~562.5, center=326.25
      左列上半: 顶视图, y=562.5~1035, center=798.75
      右列row1: 右视图, y=90~326.2, center=208.1
      右列row2: 左视图, y=326.2~562.5, center=444.35
      右列row3: 后视图, y=562.5~798.8, center=680.65
      右列row4: 前视图, y=798.8~1035, center=916.9
    列方向: 左列 x=15~742.5, 右列 x=742.5~1470
    """
    sizes = {}
    for name, geom in views_geom.items():
        x1, x2, y1, y2 = bbox(geom)
        translate(geom, -x1, -y1)
        sizes[name] = {"w": x2 - x1, "h": y2 - y1}

    tt = acad.title_top      # = 90 * block_scale
    my = acad.mid_y           # = 562.5 * block_scale
    vt = acad.view_top        # = 1035 * block_scale
    lcx = acad.left_cx        # = (15+742.5)/2 * block_scale
    rcx = acad.right_cx       # = (742.5+1470)/2 * block_scale
    bs = acad._block_scale

    # 右列行分隔线 y 坐标 (块内坐标 × block_scale)
    row1_bot = 90.0 * bs
    row12_sep = 326.2 * bs
    row23_sep = 562.5 * bs  # = my
    row34_sep = 798.8 * bs
    row4_top = 1035.0 * bs

    row_centers = [
        (row1_bot + row12_sep) / 2,   # 右视图
        (row12_sep + row23_sep) / 2,  # 左视图
        (row23_sep + row34_sep) / 2,  # 后视图
        (row34_sep + row4_top) / 2,   # 前视图
    ]

    # 左列两半区中心 y
    left_bot_center = (90.0 * bs + my) / 2    # 底视图
    left_top_center = (my + vt) / 2             # 顶视图

    positions = {}

    # 左列
    bv = sizes["底视图"]
    positions["底视图"] = {"x": lcx - bv["w"]/2, "y": left_bot_center - bv["h"]/2,
                           "w": bv["w"], "h": bv["h"], "col": "left"}
    tv = sizes["顶视图"]
    positions["顶视图"] = {"x": lcx - tv["w"]/2, "y": left_top_center - tv["h"]/2,
                           "w": tv["w"], "h": tv["h"], "col": "left"}

    # 右列
    for idx, name in enumerate(["右视图", "左视图", "后视图", "前视图"]):
        sv = sizes[name]
        positions[name] = {"x": rcx - sv["w"]/2, "y": row_centers[idx] - sv["h"]/2,
                           "w": sv["w"], "h": sv["h"], "col": "right"}

    # 应用平移
    for name, pos in positions.items():
        translate(views_geom[name], pos["x"], pos["y"])

    layout_info = {
        "col_w": acad.col_w,
        "block_scale": bs,
    }

    return positions, layout_info


# ============================================================================
# 绘制函数
# ============================================================================

def draw_views(acad, views_geom):
    """绘制几何图形"""
    acad.use_layer("0")
    for geom in views_geom.values():
        seen = set()
        for x1, y1, x2, y2 in geom["lines"]:
            k = (round(x1, 2), round(y1, 2), round(x2, 2), round(y2, 2))
            rk = (round(x2, 2), round(y2, 2), round(x1, 2), round(y1, 2))
            if k in seen or rk in seen:
                continue
            seen.add(k)
            acad.add_line(x1, y1, x2, y2)
        for cx, cy, r in geom["circles"]:
            if r > 0.01:
                acad.add_circle(cx, cy, r)


# draw_labels 已移除 — 图框块"部件图图框"内已有视图标签（顶视图/底视图/前视图/后视图/左视图/右视图）


def add_dimensions(acad, positions, dim_off):
    """外形尺寸标注"""
    acad.use_layer("0")
    ds = getattr(acad, '_dim_style', DIM_STYLE)
    for name, pos in positions.items():
        vx, vy, vw, vh = pos["x"], pos["y"], pos["w"], pos["h"]
        if vw > 0.5:
            dim_obj = acad.add_dim(vx, vy, vx + vw, vy, vx + vw / 2, vy - dim_off)
            try:
                dim_obj.StyleName = ds
            except:
                pass
        if vh > 0.5:
            dim_obj = acad.add_dim(vx + vw, vy, vx + vw, vy + vh,
                         vx + vw + dim_off, vy + vh / 2)
            try:
                dim_obj.StyleName = ds
            except:
                pass


def add_hole_edge_dims(acad, views_geom, positions, dim_off):
    """孔位中心距部件边的尺寸标注"""
    acad.use_layer("0")
    dim_h = dim_off * 1.2

    for name, geom in views_geom.items():
        pos = positions[name]
        circles_2d = geom["circles"]
        if not circles_2d:
            continue

        # 去重
        seen = {}
        for cx, cy, r in circles_2d:
            key = (round(cx, 1), round(cy, 1))
            if key not in seen or r > seen[key]:
                seen[key] = r
        if not seen:
            continue

        # 视图边界（舍入到整数 mm）
        vx = round(pos["x"]); vy = round(pos["y"])
        vw = round(pos["w"]); vh = round(pos["h"])
        vx2, vy2 = vx + vw, vy + vh

        for (cx_raw, cy_raw), r in seen.items():
            cx, cy = round(cx_raw), round(cy_raw)  # 圆心舍入到整数 mm
            # 找最近的水平边（上/下）和垂直边（左/右）
            dist_to_left = cx - vx
            dist_to_right = vx2 - cx
            dist_to_bottom = cy - vy
            dist_to_top = vy2 - cy

            # 水平方向：标注到最近边
            if dist_to_left <= dist_to_right:
                dim_x1, dim_x2 = vx, cx
                dim_tx = vx - dim_off
            else:
                dim_x1, dim_x2 = cx, vx2
                dim_tx = vx2 + dim_off
            acad.add_rotated_dim(dim_x1, cy, dim_x2, cy, dim_tx, cy - dim_h)

            # 垂直方向：标注到最近边
            if dist_to_bottom <= dist_to_top:
                dim_y1, dim_y2 = vy, cy
                dim_ty = vy - dim_h * 1.5
            else:
                dim_y1, dim_y2 = cy, vy2
                dim_ty = vy2 + dim_h * 1.5
            acad.add_rotated_dim(cx, dim_y1, cx, dim_y2,
                                 cx + dim_off * 0.8, dim_ty)

            dim_h -= dim_off * 0.3


def annotate_holes(acad, views_geom, positions, layout, text_h, dim_off):
    r"""孔位标注 — MText 格式 N-%%Cd*Dmm\P描述"""
    acad.use_layer("03材料说明文字引出线")
    ann_h = text_h * 0.5

    for name, geom in views_geom.items():
        pos = positions[name]
        circles_2d = geom["circles"]
        if not circles_2d:
            continue

        seen = {}
        for cx, cy, r in circles_2d:
            key = (round(cx, 1), round(cy, 1))
            if key not in seen or r > seen[key]:
                seen[key] = r
        if not seen:
            continue

        by_dia = {}
        for (cx, cy), r in seen.items():
            dia = round(r * 2, 1)
            by_dia.setdefault(dia, []).append((cx, cy))

        label_x = pos["x"] + pos["w"] + dim_off * 1.5
        curr_y = pos["y"] + pos["h"]

        for dia in sorted(by_dia.keys()):
            hole_list = by_dia[dia]
            count = len(hole_list)
            desc, depth = get_hole_desc(dia)

            first_cx, first_cy = hole_list[0]
            first_cx = round(first_cx); first_cy = round(first_cy)
            lx = round(label_x)
            acad.add_leader([(first_cx, first_cy), (lx, first_cy), (lx, round(curr_y))])
            curr_y -= ann_h * 1.5

            mtext_str = f"{count}-%%C{dia:.0f}*{depth}mm\\P{desc}"
            acad.use_layer("03材料说明文字引出线")
            mtext_obj = acad.ms.AddMText(acad.pt(0, 0), 0, mtext_str)
            mtext_obj.AttachmentPoint = 4  # 左中对齐（必须先设再设 InsertionPoint）
            mtext_obj.InsertionPoint = acad.pt(label_x + 2, curr_y)
            mtext_obj.Height = ann_h
            try:
                mtext_obj.StyleName = TEXT_STYLE
            except:
                pass
            curr_y -= ann_h * 3


# 标准化孔位描述
HOLE_DESC = {
    35: "铰杯孔", 12: "偏心轮孔", 10: "胶粒孔",
    8: "连接杆孔", 5: "自攻螺丝引孔", 4: "自攻螺丝引孔",
}
HOLE_DEPTH = {
    35: 13, 12: 14, 10: 9.5, 8: 32, 5: 2, 4: 2,
}

def get_hole_desc(diameter):
    d = int(round(diameter))
    desc = HOLE_DESC.get(d)
    depth = HOLE_DEPTH.get(d)
    if desc and depth:
        return desc, depth
    return f"孔", round(diameter * 0.8, 1)


def draw_title_block(acad, part_name, layout, text_h, product_name=None):
    """在标题栏区域绘制动态文本（图框块已提供线条和静态标签）

    使用 MText 正中对齐 (AttachmentPoint=5)。
    文字高度基准 (1:5图框):
      部件名: 30, 产品名: 10, 材料/数量/日期: 15
    所有高度随 block_scale 缩放。
    块内坐标通过 _frame_ref.InsertionPoint 转换到模型空间。
    """
    bs = layout["block_scale"]
    insert_x = acad._insert_x
    insert_y = acad._insert_y

    acad.use_layer("03材料说明文字引出线")

    def add_mtext_centered(block_x, block_y, text, h):
        """在块内坐标(block_x, block_y)处创建正中MText"""
        mx = insert_x + block_x * bs
        my = insert_y + block_y * bs
        mt = acad.ms.AddMText(acad.pt(0, 0), 0, text)
        mt.AttachmentPoint = 5  # acAttachmentPointMiddleCenter — 必须先设对齐
        mt.InsertionPoint = acad.pt(mx, my)  # 再设位置
        mt.Height = h
        try:
            mt.StyleName = TEXT_STYLE
        except:
            pass
        return mt

    from datetime import date
    date_str = date.today().strftime("%Y.%m.%d")

    # 部件名 — 左侧格，h=30 at 1:5
    add_mtext_centered(196.9, 52.5, part_name, 30.0 * bs)

    # 产品名 — 第二列上方，h=10 at 1:5（使用文件夹名）
    add_mtext_centered(610.7, 71.3, (product_name or part_name)[:20], 10.0 * bs)

    # 部件花色 — 第二列下方，h=15 at 1:5
    add_mtext_centered(610.7, 33.8, "LSB", 15.0 * bs)

    # 数量 — 第三列上方，h=15 at 1:5
    add_mtext_centered(974.4, 71.3, "1件", 15.0 * bs)

    # 图纸日期 — 第三列下方，h=15 at 1:5
    add_mtext_centered(974.4, 33.8, date_str, 15.0 * bs)


# ============================================================================
# 主流程
# ============================================================================

def process_one(json_path, part_name, output_path, acad, product_name=None):
    print(f"\n处理: {part_name}")

    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    edges = data.get('edges', [])
    circles = data.get('circles', [])

    print(f"  边线:{len(edges)} 圆:{len(circles)}")

    if not edges and not circles:
        print("  [跳过] 无几何数据")
        return None

    # 3D 尺寸
    xs, ys, zs = [], [], []
    for e in edges:
        xs.extend([e[0], e[3]]); ys.extend([e[1], e[4]]); zs.extend([e[2], e[5]])
    for c in circles:
        cx, cy, cz = c['center']; r = c['radius']
        xs.extend([cx - r, cx + r]); ys.extend([cy - r, cy + r]); zs.extend([cz - r, cz + r])

    pw = round(max(xs) - min(xs), 1)
    pd = round(max(ys) - min(ys), 1)
    ph = round(max(zs) - min(zs), 1)
    print(f"  尺寸: {pw} x {pd} x {ph} mm")

    # 选择比例
    drawing_scale, block_scale = select_scale(pw, pd, ph)
    print(f"  比例: 1:{drawing_scale} (图框缩放: {block_scale:.4f})")

    # 文字高度和尺寸偏移
    text_h = max(3.0, round(max(pw, pd) / 15))
    dim_off = text_h * 2.5

    # 六视图投影
    views_geom = {}
    for view_def in SIX_VIEWS:
        name, proj, fx, fy = view_def
        views_geom[name] = project(edges, [], circles, proj, fx, fy)
        x1, x2, y1, y2 = bbox(views_geom[name])
        print(f"    {name}: {x2-x1:.0f}x{y2-y1:.0f}")

    # 创建新图，插入图框块
    acad.new_doc()
    acad.insert_frame(block_scale, drawing_scale)
    acad.set_dim_scale(drawing_scale)

    # 布局
    positions, layout = layout_six(views_geom, acad)

    # 绘制（标签由图框块提供，无需重复绘制）
    draw_views(acad, views_geom)
    add_dimensions(acad, positions, dim_off)
    add_hole_edge_dims(acad, views_geom, positions, dim_off)
    annotate_holes(acad, views_geom, positions, layout, text_h, dim_off)
    draw_title_block(acad, part_name, layout, text_h, product_name)

    # 保存
    acad.zoom_extents()
    out_dir = os.path.dirname(output_path)
    os.makedirs(out_dir, exist_ok=True)

    try:
        sz = acad.save(output_path)
        print(f"  已保存: {os.path.basename(output_path)} ({sz} bytes)")
        return output_path
    except Exception as e:
        print(f"  保存失败: {e}")
        return None


def find_sketchup_exe():
    """查找 SketchUp 可执行文件"""
    candidates = []
    for ver in [2024, 2025, 2026]:
        for base in [r"C:\Program Files\SketchUp", r"C:\Program Files (x86)\SketchUp"]:
            candidates.append(os.path.join(base, f"SketchUp {ver}", "SketchUp.exe"))
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def export_skp_via_sketchup(skp_path, timeout=120):
    """启动 SketchUp 打开 SKP，等待 Ruby 插件自动导出 JSON"""
    skp_dir = os.path.dirname(skp_path)
    skp_name = os.path.splitext(os.path.basename(skp_path))[0]
    json_path = os.path.join(skp_dir, f"{skp_name}_cad_export.json")

    # JSON 已存在且比 SKP 新 → 跳过
    if os.path.exists(json_path):
        jm = os.path.getmtime(json_path)
        sm = os.path.getmtime(skp_path)
        if jm >= sm:
            print(f"  ✓ JSON 已存在: {os.path.basename(json_path)}")
            return json_path

    sketchup_exe = find_sketchup_exe()
    if not sketchup_exe:
        print(f"  ⚠ 未找到 SketchUp，跳过: {skp_name}")
        return json_path if os.path.exists(json_path) else None

    json_existed = os.path.exists(json_path)
    old_mtime = os.path.getmtime(json_path) if json_existed else 0

    print(f"  启动 SketchUp → {skp_name} ...")
    proc = subprocess.Popen([sketchup_exe, skp_path],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)

    t0 = time.time()
    while time.time() - t0 < timeout:
        time.sleep(2)
        if os.path.exists(json_path):
            try:
                cur_mtime = os.path.getmtime(json_path)
                if not json_existed or cur_mtime > old_mtime + 0.5:
                    time.sleep(1)
                    break
            except:
                pass

    # 关闭 SketchUp
    try:
        proc.terminate()
        try:
            proc.wait(timeout=8)
        except:
            proc.kill()
    except:
        pass
    time.sleep(1)

    if os.path.exists(json_path):
        print(f"  ✓ JSON 已导出: {os.path.basename(json_path)}")
        return json_path
    print(f"  ⚠ 导出超时: {skp_name}")
    return None


def main():
    print("=" * 60)
    print("  板式家具部件图自动生成系统 v4")
    print("  图框: 部件图图框块 | 比例自动匹配 | 孔位边距标注")
    print("=" * 60)

    # 判断模式：--folder / 文件路径 / 交互选择
    folder_mode = False
    skp_path = None
    folder_path = None

    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    if '--folder' in sys.argv:
        folder_mode = True
        folder_path = args[0] if args else None
    elif len(args) == 1 and os.path.isdir(args[0]):
        folder_mode = True
        folder_path = args[0]
    elif len(args) == 1 and os.path.isfile(args[0]):
        skp_path = args[0]
    else:
        # 交互选择
        try:
            import tkinter as tk
            from tkinter import filedialog
            root = tk.Tk(); root.withdraw(); root.attributes('-topmost', True)
            skp_path = filedialog.askopenfilename(
                title="选择 SketchUp 柜体模型（用 --folder 批量处理）",
                filetypes=[("SketchUp", "*.skp"), ("All", "*.*")])
            root.destroy()
        except:
            pass

    # ---- 批处理模式 ----
    if folder_mode:
        if not folder_path:
            print("未选择文件夹")
            return
        folder_path = os.path.abspath(folder_path)
        if not os.path.isdir(folder_path):
            print(f"文件夹不存在: {folder_path}")
            return

        skp_files = sorted([
            os.path.join(folder_path, f)
            for f in os.listdir(folder_path)
            if f.lower().endswith('.skp') and not f.startswith('~$')
        ])
        if not skp_files:
            print(f"文件夹中没有 SKP 文件: {folder_path}")
            return
        print(f"\n找到 {len(skp_files)} 个 SKP 文件")

        # 连接 AutoCAD（全程保持连接）
        print("\n连接 AutoCAD 2026...")
        acad = AcadConnection()
        try:
            acad.connect()
            print("已连接\n")
        except Exception as e:
            print(f"连接失败: {e}")
            return

        total_ok = 0
        total_parts = 0
        for idx, skp_file in enumerate(skp_files, 1):
            skp_name = os.path.splitext(os.path.basename(skp_file))[0]
            print(f"\n{'='*50}")
            print(f"[{idx}/{len(skp_files)}] {skp_name}")
            print(f"{'='*50}")

            # 导出 JSON
            json_path = export_skp_via_sketchup(skp_file)
            if not json_path:
                print(f"  跳过（无 JSON）")
                continue

            # 读取并处理
            try:
                with open(json_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except Exception as e:
                print(f"  读取 JSON 失败: {e}")
                continue

            comp_data = data.get('components', None)
            if comp_data:
                # 合并子组件
                merged = {}
                children = {}
                for cn, cg in comp_data.items():
                    if '/' in cn:
                        children[cn] = cg
                    else:
                        merged[cn] = {
                            'edges': list(cg.get('edges', [])),
                            'circles': list(cg.get('circles', [])),
                            'faces': list(cg.get('faces', [])),
                        }
                for child_name, child_geo in children.items():
                    parent_name = child_name.split('/')[0]
                    if parent_name in merged:
                        merged[parent_name]['circles'].extend(child_geo.get('circles', []))
                comp_data = merged
            else:
                comp_data = {skp_name: data}

            output_dir = os.path.join(folder_path, f"{skp_name}_部件图")

            for comp_name, comp_geo in comp_data.items():
                if not comp_geo.get('edges') and not comp_geo.get('circles'):
                    continue
                safe_name = comp_name.replace('/', '_').replace('\\', '_').replace('#', '_').replace('*', 'x')
                tmp_json = os.path.join(tempfile.gettempdir(),
                                        f"comp_{abs(hash(comp_name + skp_name)) % 1000000}.json")
                with open(tmp_json, 'w', encoding='utf-8') as f:
                    json.dump(comp_geo, f, ensure_ascii=False)

                out_path = os.path.join(output_dir, f"{safe_name}.dwg")
                try:
                    r = process_one(tmp_json, comp_name, out_path, acad,
                                    os.path.basename(folder_path))
                    if r:
                        total_ok += 1
                    total_parts += 1
                except Exception as e:
                    print(f"  错误: {e}")
                    traceback.print_exc()
                finally:
                    try:
                        os.remove(tmp_json)
                    except:
                        pass

        acad.disconnect()
        print(f"\n{'='*60}")
        print(f"批量完成: {total_ok}/{total_parts} 部件 → {folder_path}")
        return

    # ---- 单文件模式 ----
    if not skp_path:
        print("用法: python part_drawing_generator.py [--folder] <路径>")
        return

    skp_path = os.path.abspath(skp_path)
    if not os.path.exists(skp_path):
        print(f"文件不存在: {skp_path}")
        return

    base_dir = os.path.dirname(skp_path)
    base_name = os.path.splitext(os.path.basename(skp_path))[0]
    json_path = os.path.join(base_dir, f"{base_name}_cad_export.json")

    if not os.path.exists(json_path):
        json_path = export_skp_via_sketchup(skp_path)
        if not json_path:
            print("无法获取 JSON，请先在 SketchUp 中打开模型。")
            return

    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    comp_data = data.get('components', None)
    if comp_data:
        print(f"\n检测到 {len(comp_data)} 个组件:")

        merged = {}
        children = {}
        for cn, cg in comp_data.items():
            if '/' in cn:
                children[cn] = cg
            else:
                merged[cn] = {
                    'edges': list(cg.get('edges', [])),
                    'circles': list(cg.get('circles', [])),
                    'faces': list(cg.get('faces', [])),
                }

        for child_name, child_geo in children.items():
            parent_name = child_name.split('/')[0]
            if parent_name in merged:
                merged[parent_name]['circles'].extend(child_geo.get('circles', []))
                print(f"  合并: {child_name} → {parent_name}"
                      f" (+{len(child_geo.get('circles',[]))}c)")

        comp_data = merged

        for cn in comp_data:
            c = comp_data[cn]
            print(f"  {cn}: e={len(c.get('edges',[]))} c={len(c.get('circles',[]))}")
    else:
        comp_data = {base_name: data}
        print(f"\n单部件模式: {base_name}")

    print("\n连接 AutoCAD 2026...")
    acad = AcadConnection()
    try:
        acad.connect()
        print("已连接")
    except Exception as e:
        print(f"连接失败: {e}")
        return

    output_dir = os.path.join(base_dir, f"{base_name}_部件图")
    success = 0

    for comp_name, comp_geo in comp_data.items():
        if not comp_geo.get('edges') and not comp_geo.get('circles'):
            continue
        safe_name = comp_name.replace('/', '_').replace('\\', '_').replace('#', '_').replace('*', 'x')
        tmp_json = os.path.join(tempfile.gettempdir(),
                                f"comp_{abs(hash(comp_name))%1000000}.json")
        with open(tmp_json, 'w', encoding='utf-8') as f:
            json.dump(comp_geo, f, ensure_ascii=False)

        out_path = os.path.join(output_dir, f"{safe_name}.dwg")
        try:
            r = process_one(tmp_json, comp_name, out_path, acad,
                            os.path.basename(base_dir))
            if r:
                success += 1
        except Exception as e:
            print(f"  错误: {e}")
            traceback.print_exc()
        finally:
            try:
                os.remove(tmp_json)
            except:
                pass

    acad.disconnect()
    print(f"\n完成: {success}/{len(comp_data)} 已生成 → {output_dir}")


if __name__ == "__main__":
    main()
