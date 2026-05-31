"""
SketchUp 模型读取模块
通过 Ruby 插件导出 JSON → 解析几何数据
"""

import os
import json
import shutil
import subprocess
import time
from typing import Tuple, List, Optional

# SketchUp 路径
SKETCHUP_EXE = r"E:\03_软件&安装包\SketchUp 2024\SketchUp.exe"
SKETCHUP_PLUGINS_DIR = os.path.join(
    os.environ.get("APPDATA", ""),
    "SketchUp",
    "SketchUp 2024",
    "SketchUp",
    "Plugins"
)


def install_plugin(source_rb: str = None) -> bool:
    """将 Ruby 插件安装到 SketchUp 插件目录（一次性操作）"""
    if source_rb is None:
        source_rb = os.path.join(os.path.dirname(__file__), "sketchup_export.rb")

    if not os.path.exists(source_rb):
        print(f"[WARN] 找不到插件源文件: {source_rb}")
        return False

    os.makedirs(SKETCHUP_PLUGINS_DIR, exist_ok=True)
    dest = os.path.join(SKETCHUP_PLUGINS_DIR, "sketchup_export.rb")
    shutil.copy2(source_rb, dest)
    print(f"[OK] 插件已安装到: {dest}")
    return True


def is_plugin_installed() -> bool:
    """检查插件是否已安装"""
    return os.path.exists(
        os.path.join(SKETCHUP_PLUGINS_DIR, "sketchup_export.rb")
    )


def export_geometry(skp_path: str, timeout: int = 120) -> Optional[str]:
    """
    启动 SketchUp 打开指定模型，等待 Ruby 插件自动导出 JSON

    Args:
        skp_path: .skp 模型文件路径
        timeout: 等待超时（秒）

    Returns:
        JSON 文件路径，失败返回 None
    """
    skp_path = os.path.abspath(skp_path)
    if not os.path.exists(skp_path):
        print(f"[ERROR] 文件不存在: {skp_path}")
        return None

    # 确保插件已安装
    if not is_plugin_installed():
        print("[INFO] 首次使用，正在安装 SketchUp 导出插件...")
        if not install_plugin():
            return None

    # JSON 输出路径（与 .skp 同目录）
    json_path = os.path.join(
        os.path.dirname(skp_path),
        f"{os.path.splitext(os.path.basename(skp_path))[0]}_cad_export.json"
    )

    # 删除旧 JSON 文件（如果有）
    if os.path.exists(json_path):
        os.remove(json_path)

    # 启动 SketchUp 并打开模型
    print(f"[INFO] 启动 SketchUp 并打开模型...")
    subprocess.Popen([SKETCHUP_EXE, skp_path])

    # 轮询等待 JSON 文件出现
    print(f"[INFO] 等待 Ruby 插件导出几何数据 (最多 {timeout} 秒)...")
    for i in range(timeout):
        time.sleep(1)
        if os.path.exists(json_path):
            # 文件存在后再等 0.5 秒确保写入完成
            time.sleep(0.5)
            file_size = os.path.getsize(json_path)
            print(f"[OK] JSON 导出完成 ({file_size} 字节)")
            return json_path

    print(f"[ERROR] 超时：{timeout} 秒内未检测到导出文件")
    return None


def read_geometry(json_path: str) -> Tuple[List, List]:
    """
    读取导出的 JSON 几何数据

    Returns:
        (edges, faces)
        edges: [[x1,y1,z1,x2,y2,z2], ...]
        faces: [[[x,y,z], [x,y,z], ...], ...]
    """
    with open(json_path, 'r', encoding='utf-8') as f:
        data = json.load(f)

    edges = data.get('edges', [])
    faces = data.get('faces', [])
    print(f"[OK] 读取几何数据: {len(edges)} 条边, {len(faces)} 个面")
    return edges, faces
