"""
AutoCAD 2026 自动化桥接模块
通过 COM 接口控制 AutoCAD 实现自动化绘图
ProgID: AutoCAD.Application.25 (AutoCAD 2026)
"""

import sys
import os
import io

# 确保中文输出不被编码错误中断
if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import pythoncom
import win32com.client
from win32com.client import Dispatch, VARIANT
import subprocess
import time
from typing import Optional, Tuple, List


class AutoCADBridge:
    """AutoCAD 自动化控制类"""

    def __init__(self):
        self.acad = None
        self.doc = None
        self.model_space = None
        self._connected = False

    # ======================== 连接管理 ========================

    def connect(self, visible: bool = True) -> bool:
        """连接到 AutoCAD，优先连接已运行的实例，否则启动新实例"""
        if self._connected:
            # 验证已有连接是否仍然有效
            if self._check_alive():
                return True
            self._connected = False

        pythoncom.CoInitialize()

        try:
            # 尝试连接已运行的 AutoCAD 实例
            self.acad = win32com.client.GetActiveObject("AutoCAD.Application.25")
        except:
            try:
                # 尝试 25.1 版本
                self.acad = win32com.client.GetActiveObject("AutoCAD.Application.25.1")
            except:
                # 如果没有运行中的实例，启动 AutoCAD
                acad_path = self._find_acad_path()
                if not acad_path:
                    return False
                subprocess.Popen([acad_path])
                # 等待 AutoCAD 启动（最多等 60 秒）
                for i in range(60):
                    time.sleep(1)
                    try:
                        self.acad = win32com.client.GetActiveObject("AutoCAD.Application.25")
                        break
                    except:
                        try:
                            self.acad = win32com.client.GetActiveObject("AutoCAD.Application.25.1")
                            break
                        except:
                            continue
                else:
                    return False

        self.acad.Visible = visible

        # 等待文档加载完成
        for i in range(30):
            time.sleep(1)
            try:
                self.doc = self.acad.ActiveDocument
                if self.doc:
                    break
            except:
                pass
        else:
            # 如果没有活动文档，创建新文档
            try:
                self.doc = self.acad.Documents.Add("acadiso.dwt")
            except:
                return False

        self.model_space = self.doc.ModelSpace
        self._connected = True
        return True

    def _check_alive(self) -> bool:
        """检查 COM 连接是否仍然有效"""
        if self.acad is None or self.doc is None:
            return False
        try:
            _ = self.doc.Name  # 无害的属性访问
            return True
        except:
            return False

    def _find_acad_path(self) -> Optional[str]:
        """查找 AutoCAD 2026 的可执行文件路径"""
        paths = [
            r"E:\03_软件&安装包\AutoCAD 2026\acad.exe",
        ]
        # 也尝试从注册表查找
        try:
            import winreg
            for key_path in [
                r"SOFTWARE\Autodesk\AutoCAD\R25.1\ACAD-7101:804",
            ]:
                try:
                    key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, key_path)
                    loc, _ = winreg.QueryValueEx(key, "AcadLocation")
                    winreg.CloseKey(key)
                    candidate = os.path.join(loc, "acad.exe")
                    if os.path.exists(candidate):
                        paths.append(candidate)
                except:
                    pass
        except:
            pass

        for p in paths:
            if os.path.exists(p):
                return p
        return None

    def disconnect(self):
        """断开与 AutoCAD 的连接"""
        self.acad = None
        self.doc = None
        self.model_space = None
        self._connected = False
        pythoncom.CoUninitialize()

    @property
    def is_connected(self) -> bool:
        return self._connected

    # ======================== 绘图命令 ========================

    def _point(self, x: float, y: float, z: float = 0.0):
        """将坐标转换为 AutoCAD 可用的变体数组"""
        return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [x, y, z])

    def add_line(self, x1: float, y1: float, x2: float, y2: float, z: float = 0.0):
        """画直线：从 (x1,y1) 到 (x2,y2)"""
        self._ensure_connected()
        start = self._point(x1, y1, z)
        end = self._point(x2, y2, z)
        line = self.model_space.AddLine(start, end)
        return line

    def add_circle(self, cx: float, cy: float, radius: float):
        """画圆：圆心 (cx,cy)，半径 radius"""
        self._ensure_connected()
        center = self._point(cx, cy, 0)
        circle = self.model_space.AddCircle(center, radius)
        return circle

    def add_arc(self, cx: float, cy: float, radius: float,
                start_angle: float, end_angle: float):
        """画圆弧：圆心 (cx,cy)，半径 radius，起始角和终止角（度数）"""
        self._ensure_connected()
        import math
        center = self._point(cx, cy, 0)
        start_rad = math.radians(start_angle)
        end_rad = math.radians(end_angle)
        arc = self.model_space.AddArc(center, radius, start_rad, end_rad)
        return arc

    def add_rectangle(self, x1: float, y1: float, x2: float, y2: float):
        """画矩形：对角点 (x1,y1) 和 (x2,y2)"""
        self._ensure_connected()
        # AddLightWeightPolyline 需要扁平化的坐标列表 [x1,y1,x2,y2,...]
        coords = [x1, y1, x2, y1, x2, y2, x1, y2]
        pts = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords)
        pline = self.model_space.AddLightWeightPolyline(pts)
        pline.Closed = True
        return pline

    def add_polyline(self, pts: List[Tuple[float, float]]):
        """画多段线：一系列 (x,y) 坐标点"""
        self._ensure_connected()
        coords = []
        for x, y in pts:
            coords.extend([x, y])
        pts_var = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, coords)
        pline = self.model_space.AddLightWeightPolyline(pts_var)
        return pline

    def add_closed_polyline(self, pts: List[Tuple[float, float]]):
        """画闭合多段线"""
        self._ensure_connected()
        pline = self.add_polyline(pts)
        pline.Closed = True
        return pline

    def add_text(self, x: float, y: float, text: str, height: float = 2.5,
                 rotation: float = 0.0):
        """添加单行文字"""
        self._ensure_connected()
        insert_pt = self._point(x, y, 0)
        txt = self.model_space.AddText(text, insert_pt, height)
        if rotation != 0:
            import math
            txt.Rotation = math.radians(rotation)
        return txt

    def add_mtext(self, x: float, y: float, text: str, height: float = 2.5,
                  width: float = 100.0):
        """添加多行文字"""
        self._ensure_connected()
        insert_pt = self._point(x, y, 0)
        mtext = self.model_space.AddMText(insert_pt, width, text)
        mtext.Height = height
        return mtext

    def add_dimension(self, x1: float, y1: float, x2: float, y2: float,
                      text_pos: Tuple[float, float] = None):
        """添加线性标注"""
        self._ensure_connected()
        p1 = self._point(x1, y1, 0)
        p2 = self._point(x2, y2, 0)
        if text_pos:
            tp = self._point(text_pos[0], text_pos[1], 0)
        else:
            tp = self._point(x1, y1 - 10, 0)
        dim = self.model_space.AddDimAligned(p1, p2, tp)
        return dim

    def add_point(self, x: float, y: float):
        """放置一个点"""
        self._ensure_connected()
        pt = self._point(x, y, 0)
        point = self.model_space.AddPoint(pt)
        return point

    def add_hatch(self, points: List[Tuple[float, float]],
                  pattern_name: str = "ANSI31", scale: float = 1.0):
        """填充闭合区域"""
        self._ensure_connected()
        # 先创建闭合多段线作为边界
        pline = self.add_closed_polyline(points)

        # 创建填充
        hatch = self.model_space.AddHatch(0, pattern_name, True)
        hatch.PatternScale = scale
        # 添加边界
        outer_loop = [pline]
        hatch.AppendOuterLoop(VARIANT(
            pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, outer_loop))
        hatch.Evaluate()
        return hatch

    # ======================== 图层管理 ========================

    def add_layer(self, name: str, color: int = 7, linetype: str = "Continuous"):
        """创建或获取图层"""
        self._ensure_connected()
        try:
            layer = self.doc.Layers.Item(name)
        except:
            layer = self.doc.Layers.Add(name)
        layer.Color = color
        try:
            layer.Linetype = linetype
        except:
            pass
        return layer

    def set_layer(self, name: str):
        """设置当前图层"""
        self._ensure_connected()
        self.doc.ActiveLayer = self.doc.Layers.Item(name)

    # ======================== 实体操作 ========================

    def select_by_window(self, x1: float, y1: float, x2: float, y2: float):
        """窗口选择实体"""
        self._ensure_connected()
        p1 = self._point(x1, y1, 0)
        p2 = self._point(x2, y2, 0)
        ss = self.doc.SelectionSets.Add("TEMP_SEL")
        ss.Select(0, p1, p2)  # acSelectionSetWindow
        entities = list(ss)
        self.doc.SelectionSets.Item("TEMP_SEL").Delete()
        return entities

    def delete_selected(self, x1: float, y1: float, x2: float, y2: float):
        """删除窗口内的实体"""
        self._ensure_connected()
        entities = self.select_by_window(x1, y1, x2, y2)
        for e in entities:
            e.Delete()

    def move_entity(self, entity, dx: float, dy: float):
        """移动实体"""
        entity.Move(self._point(0, 0, 0), self._point(dx, dy, 0))

    def rotate_entity(self, entity, cx: float, cy: float, angle: float):
        """旋转实体（角度制）"""
        import math
        entity.Rotate(self._point(cx, cy, 0), math.radians(angle))

    def scale_entity(self, entity, cx: float, cy: float, scale: float):
        """缩放实体"""
        entity.ScaleEntity(self._point(cx, cy, 0), scale)

    def set_color(self, entity, color: int):
        """设置实体颜色 (1=红, 2=黄, 3=绿, 4=青, 5=蓝, 6=紫, 7=白)"""
        entity.Color = color

    def set_lineweight(self, entity, weight: float):
        """设置线宽"""
        entity.Lineweight = weight

    # ======================== 视图控制 ========================

    def zoom_extents(self):
        """缩放到图形范围"""
        self._ensure_connected()
        self.acad.ZoomExtents()

    def zoom_window(self, x1: float, y1: float, x2: float, y2: float):
        """窗口缩放"""
        self._ensure_connected()
        p1 = self._point(x1, y1, 0)
        p2 = self._point(x2, y2, 0)
        self.acad.ZoomWindow(p1, p2)

    def zoom_center(self, cx: float, cy: float, magnification: float = 100):
        """中心缩放"""
        self._ensure_connected()
        self.acad.ZoomCenter(self._point(cx, cy, 0), magnification)

    def zoom_scale(self, scale: float):
        """比例缩放"""
        self._ensure_connected()
        self.acad.ZoomScaled(scale, 0)

    def regen(self):
        """重生图形"""
        self._ensure_connected()
        self.doc.Regen(0)  # acActiveViewport

    # ======================== 文件和文档 ========================

    def new_drawing(self, template: str = "acadiso.dwt"):
        """创建新图形"""
        self._ensure_connected()
        self.doc = self.acad.Documents.Add(template)
        self.model_space = self.doc.ModelSpace
        return self.doc

    def open_drawing(self, filepath: str):
        """打开已有图形"""
        self._ensure_connected()
        self.doc = self.acad.Documents.Open(filepath)
        self.model_space = self.doc.ModelSpace
        return self.doc

    def save(self, filepath: str = None):
        """保存当前图形"""
        self._ensure_connected()
        if filepath:
            self.doc.SaveAs(filepath)
        else:
            self.doc.Save()

    def close_drawing(self, save: bool = True):
        """关闭当前图形"""
        if self.doc:
            self.doc.Close(save)

    # ======================== 系统变量 ========================

    def set_var(self, name: str, value):
        """设置 AutoCAD 系统变量"""
        self._ensure_connected()
        self.doc.SetVariable(name, value)

    def get_var(self, name: str):
        """获取 AutoCAD 系统变量"""
        self._ensure_connected()
        return self.doc.GetVariable(name)

    # ======================== 发送命令 ========================

    def send_command(self, command: str):
        """直接向 AutoCAD 发送命令字符串（与命令行输入等效）"""
        self._ensure_connected()
        self.doc.SendCommand(command + "\n")

    # ======================== 内部方法 ========================

    def _ensure_connected(self):
        """确保已连接"""
        if not self._connected:
            raise RuntimeError("未连接到 AutoCAD，请先调用 connect()")


# ======================== 便捷函数 ========================

_acad_instance = None


def get_acad(visible: bool = True) -> AutoCADBridge:
    """获取 AutoCAD 桥接实例（单例）"""
    global _acad_instance
    if _acad_instance is None or not _acad_instance.is_connected:
        _acad_instance = AutoCADBridge()
        result = _acad_instance.connect(visible)
        if not result:
            print("[WARN] 无法连接到 AutoCAD 2026，请确认软件已安装。")
            print("  注册的 ProgID：AutoCAD.Application.25")
            return None
        print("[OK] 已连接到 AutoCAD 2026")
    return _acad_instance


def draw_sample():
    """绘制一个示例图形来验证功能"""
    acad = get_acad()
    if not acad:
        return

    # 画矩形
    acad.add_rectangle(0, 0, 100, 60)
    print("  [OK] 矩形 (0,0) → (100,60)")

    # 画圆
    acad.add_circle(50, 30, 20)
    print("  [OK] 圆 圆心(50,30) 半径20")

    # 画中心线
    acad.add_line(50, 0, 50, 60)
    acad.add_line(0, 30, 100, 30)
    print("  [OK] 十字中心线")

    # 添加文字
    acad.add_text(20, 10, "AutoCAD Automation Test", 3.0)
    print("  [OK] 文字标注")

    # 缩放到全部
    acad.zoom_extents()
    print("[OK] 示例图形绘制完成！")


if __name__ == "__main__":
    draw_sample()
