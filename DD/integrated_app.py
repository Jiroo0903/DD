# encoding: UTF-8
"""
SKP 方案模型 → DWG 部件图 一体化工具
=====================================
阶段1: 拆分 SKP → 组件 SKP（轴向标准化）
阶段2: 组件 SKP → DWG 部件图（六视图+标注+图框）

使用方式:
  python integrated_app.py          # GUI 模式
"""

import sys
import io
import os
import json
import time
import shutil
import tempfile
import subprocess
import threading
import traceback

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ── 路径设置 ────────────────────────────────────────────
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_DIR = os.path.dirname(_SCRIPT_DIR)

sys.path.insert(0, _PROJECT_DIR)

import pythoncom
from part_drawing_generator import AcadConnection, process_one

# 从同目录导入组件拆分的工具函数
from component_splitter_app import (
    JOB_DIR, JOB_FILE, STATUS_FILE,
    PLUGIN_SOURCE, SKETCHUP_EXPORT_SOURCE,
    find_sketchup_exe, find_sketchup_plugins_dir,
    install_plugins, prepare_job, read_status
)

SUPPRESS_FLAG = os.path.join(JOB_DIR, 'suppress_ui')


# ── 工具函数 ────────────────────────────────────────────
def ensure_suppress_ui():
    """确保 suppress_ui 标志存在，防止 sketchup_export.rb 弹窗"""
    os.makedirs(JOB_DIR, exist_ok=True)
    if not os.path.exists(SUPPRESS_FLAG):
        with open(SUPPRESS_FLAG, 'w') as f:
            f.write('1')


def remove_suppress_ui():
    try:
        if os.path.exists(SUPPRESS_FLAG):
            os.remove(SUPPRESS_FLAG)
    except OSError:
        pass


# ── 阶段1: SKP → 组件 SKP ──────────────────────────────
def run_phase1(skp_path, output_dir, log_cb, progress_cb, status_cb, cancel_event):
    """后台线程执行阶段1：组件拆分。通过 job.json/status.json 与 SketchUp Ruby 插件通信。"""
    log_cb('=== 阶段1: 组件拆分 ===')
    log_cb(f'输入: {skp_path}')
    log_cb(f'输出: {output_dir}')

    # 部署插件
    ok, msg, _ = install_plugins()
    if ok:
        log_cb(f'插件已部署: {msg}')
    else:
        log_cb(f'[警告] 插件部署失败: {msg}')

    # 准备任务
    ensure_suppress_ui()
    prepare_job(skp_path, output_dir)

    # 启动 SketchUp
    sketchup = find_sketchup_exe()
    if not sketchup:
        log_cb('[错误] 未找到 SketchUp')
        return {'success': 0, 'failed': 1, 'error': '未找到 SketchUp'}

    log_cb(f'启动 SketchUp: {sketchup}')
    try:
        proc = subprocess.Popen(
            [sketchup, os.path.abspath(skp_path)],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )
    except Exception as e:
        log_cb(f'[错误] 无法启动 SketchUp: {e}')
        return {'success': 0, 'failed': 1, 'error': str(e)}

    log_cb(f'SketchUp PID: {proc.pid}')

    # 轮询状态
    timeout = 600
    last_msg = ''
    t0 = time.time()
    final_status = None

    while time.time() - t0 < timeout:
        if cancel_event.is_set():
            log_cb('用户取消')
            try:
                proc.terminate()
            except:
                pass
            return {'success': 0, 'failed': 0, 'cancelled': True}

        status = read_status()
        if status:
            st = status.get('status', '')
            msg = status.get('message', '')
            if msg and msg != last_msg:
                log_cb(f'  {msg}')
                last_msg = msg

            prog = status.get('progress')
            if prog:
                progress_cb(1, prog.get('current', 0), prog.get('total', 1))

            if st in ('completed', 'error'):
                final_status = status
                break

        if proc.poll() is not None:
            log_cb('SketchUp 已退出')
            final_status = read_status()
            break

        time.sleep(1)

    # 确保进程终止
    try:
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=5)
            except:
                proc.kill()
    except:
        pass

    if final_status:
        results = final_status.get('results', {})
        comps = final_status.get('components', [])
        succ = results.get('success', 0)
        fail = results.get('failed', 0)
        log_cb(f'阶段1 完成: 成功 {succ}/{len(comps)}, 失败 {fail}')
        return {'success': succ, 'failed': fail, 'components': comps}
    else:
        log_cb('[错误] 阶段1 超时或未完成')
        return {'success': 0, 'failed': 1, 'error': '超时'}


# ── 阶段2: 组件 SKP → DWG 部件图 ─────────────────────────
def export_skp_json(skp_path, log_cb, timeout=120):
    """启动 SketchUp 打开单个组件 SKP，等待 sketchup_export.rb 自动导出 JSON。"""
    skp_dir = os.path.dirname(skp_path)
    skp_name = os.path.splitext(os.path.basename(skp_path))[0]
    json_path = os.path.join(skp_dir, f"{skp_name}_cad_export.json")

    if os.path.exists(json_path):
        jm = os.path.getmtime(json_path)
        sm = os.path.getmtime(skp_path)
        if jm >= sm:
            log_cb(f"  JSON 已存在且较新，跳过导出")
            return json_path

    sketchup = find_sketchup_exe()
    if not sketchup:
        log_cb(f"  [警告] 未找到 SketchUp，跳过")
        return json_path if os.path.exists(json_path) else None

    json_existed = os.path.exists(json_path)
    old_mtime = os.path.getmtime(json_path) if json_existed else 0

    log_cb(f"  启动 SketchUp 导出...")
    try:
        proc = subprocess.Popen(
            [sketchup, skp_path],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL
        )
    except Exception as e:
        log_cb(f"  [错误] 无法启动 SketchUp: {e}")
        return json_path if os.path.exists(json_path) else None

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
        log_cb(f"  JSON 导出完成")
        return json_path
    log_cb(f"  [警告] JSON 导出超时")
    return None


def run_phase2(skp_dir, dwg_dir, log_cb, progress_cb, status_cb, cancel_event,
               close_autocad=False, project_name=None):
    """后台线程执行阶段2：组件 SKP → DWG 部件图。"""
    log_cb('')
    log_cb('=== 阶段2: DWG 部件图生成 ===')
    log_cb(f'输入目录: {skp_dir}')
    log_cb(f'输出目录: {dwg_dir}')

    if not os.path.isdir(skp_dir):
        log_cb('[错误] 组件 SKP 目录不存在')
        return {'success': 0, 'failed': 0, 'error': '目录不存在'}

    skp_files = sorted([
        os.path.join(skp_dir, f)
        for f in os.listdir(skp_dir)
        if f.lower().endswith('.skp') and not f.startswith('~$')
    ])

    if not skp_files:
        log_cb('[警告] 没有找到组件 SKP 文件')
        return {'success': 0, 'failed': 0, 'error': '无 SKP 文件'}

    log_cb(f'找到 {len(skp_files)} 个组件 SKP')

    # 确保 suppress_ui 标志存在（阶段1 的插件可能已清理）
    ensure_suppress_ui()

    # 连接 AutoCAD
    log_cb('')
    log_cb('连接 AutoCAD 2026...')
    status_cb('连接 AutoCAD...')

    acad = AcadConnection()
    try:
        acad.connect()
        log_cb('AutoCAD 已连接')
    except Exception as e:
        log_cb(f'[错误] 连接 AutoCAD 失败: {e}')
        return {'success': 0, 'failed': len(skp_files), 'error': str(e)}

    if project_name is None:
        project_name = os.path.basename(os.path.dirname(skp_dir))

    total_ok = 0
    total_fail = 0

    for idx, skp_file in enumerate(skp_files):
        if cancel_event.is_set():
            log_cb('')
            log_cb('用户取消')
            break

        skp_name = os.path.splitext(os.path.basename(skp_file))[0]
        log_cb(f'')
        log_cb(f'[{idx + 1}/{len(skp_files)}] {skp_name}')
        status_cb(f'导出 JSON: {skp_name}')
        progress_cb(2, idx + 1, len(skp_files))

        # Step 1: 导出 JSON
        json_path = export_skp_json(skp_file, log_cb)
        if not json_path or not os.path.exists(json_path):
            log_cb(f'  [跳过] 无法获取 JSON')
            total_fail += 1
            continue

        # Step 2: 读取 JSON
        try:
            with open(json_path, 'r', encoding='utf-8') as f:
                data = json.load(f)
        except Exception as e:
            log_cb(f'  [错误] 读取 JSON 失败: {e}')
            total_fail += 1
            continue

        # Step 3: 处理组件
        comp_data = data.get('components', None)
        if comp_data:
            merged = {}
            children = {}
            for cn, cg in comp_data.items():
                if '/' in cn:
                    children[cn] = cg
                else:
                    merged[cn] = {
                        'edges': list(cg.get('edges', [])),
                        'circles': list(cg.get('circles', [])),
                        'arcs': list(cg.get('arcs', [])),
                        'faces': list(cg.get('faces', [])),
                    }
            for child_name, child_geo in children.items():
                parent_name = child_name.split('/')[0]
                if parent_name in merged:
                    merged[parent_name]['circles'].extend(
                        child_geo.get('circles', []))
                    merged[parent_name]['arcs'].extend(
                        child_geo.get('arcs', []))
            comp_data = merged
        else:
            comp_data = {skp_name: data}

        for comp_name, comp_geo in comp_data.items():
            if cancel_event.is_set():
                break
            if not comp_geo.get('edges') and not comp_geo.get('circles') and not comp_geo.get('arcs'):
                continue

            status_cb(f'生成 DWG: {comp_name}')

            safe_name = comp_name.replace('/', '_').replace('\\', '_')\
                                  .replace('#', '_').replace('*', 'x')
            tmp_json = os.path.join(
                tempfile.gettempdir(),
                f"integrated_{abs(hash(comp_name + skp_name)) % 1000000}.json")
            with open(tmp_json, 'w', encoding='utf-8') as f:
                json.dump(comp_geo, f, ensure_ascii=False)

            out_path = os.path.join(dwg_dir, f"{safe_name}.dwg")
            try:
                r = process_one(tmp_json, comp_name, out_path, acad, project_name)
                if r:
                    total_ok += 1
                    sz = os.path.getsize(r)
                    log_cb(f'  已保存: {safe_name}.dwg ({sz:,} bytes)')
                else:
                    total_fail += 1
                    log_cb(f'  [失败] {safe_name}')
            except Exception as e:
                total_fail += 1
                log_cb(f'  [错误] {safe_name}: {e}')
            finally:
                try:
                    os.remove(tmp_json)
                except:
                    pass

    # 清理
    remove_suppress_ui()
    try:
        if close_autocad:
            acad.acad.Quit()
        else:
            acad.disconnect()
    except:
        pass

    log_cb(f'')
    log_cb(f'阶段2 完成: 成功 {total_ok}/{total_ok + total_fail}')
    return {'success': total_ok, 'failed': total_fail}


# ══════════════════════════════════════════════════════════
# GUI 应用
# ══════════════════════════════════════════════════════════
class IntegratedApp:
    def __init__(self, root):
        self.root = root
        self.root.title('SKP 方案模型 → DWG 部件图 一体化工具')
        self.root.geometry('760x620')
        self.root.minsize(640, 500)

        style = ttk.Style()
        style.theme_use('clam')

        self._cancel_event = threading.Event()
        self._thread = None
        self._phase1_done = False
        self._phase2_done = False

        self._build_ui()

    # ── UI 构建 ────────────────────────────────────────
    def _build_ui(self):
        main = ttk.Frame(self.root, padding=16)
        main.pack(fill='both', expand=True)

        # 标题
        title = ttk.Label(main, text='SKP 方案模型 → DWG 部件图 一体化工具',
                         font=('Microsoft YaHei UI', 13, 'bold'))
        title.pack(anchor='w', pady=(0, 16))

        # ── 输入文件 ──
        row1 = ttk.Frame(main)
        row1.pack(fill='x', pady=4)
        ttk.Label(row1, text='输入 SKP:', width=10).pack(side='left')
        self.input_var = tk.StringVar()
        ttk.Entry(row1, textvariable=self.input_var).pack(
            side='left', fill='x', expand=True, padx=4)
        ttk.Button(row1, text='浏览…', command=self._browse_input, width=8).pack(side='right')

        # ── 工作目录 ──
        row2 = ttk.Frame(main)
        row2.pack(fill='x', pady=4)
        ttk.Label(row2, text='工作目录:', width=10).pack(side='left')
        self.workdir_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.workdir_var).pack(
            side='left', fill='x', expand=True, padx=4)
        ttk.Button(row2, text='浏览…', command=self._browse_workdir, width=8).pack(side='right')

        # ── 选项 ──
        opts = ttk.Labelframe(main, text='处理选项', padding=8)
        opts.pack(fill='x', pady=(8, 4))

        self.phase1_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text='阶段1: 拆分组件 SKP（轴向标准化→最长边=X轴）',
                       variable=self.phase1_var).pack(anchor='w')

        self.phase2_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text='阶段2: 生成 DWG 部件图（六视图+标注+图框）',
                       variable=self.phase2_var).pack(anchor='w', pady=(4, 0))

        self.close_acad_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text='完成后关闭 AutoCAD',
                       variable=self.close_acad_var).pack(anchor='w', pady=(4, 0))

        # ── 控制按钮 ──
        btn_row = ttk.Frame(main)
        btn_row.pack(fill='x', pady=(8, 4))
        self.start_btn = ttk.Button(btn_row, text='▶ 开始处理',
                                    command=self._start)
        self.start_btn.pack(side='left')
        self.stop_btn = ttk.Button(btn_row, text='■ 停止',
                                   command=self._stop, state='disabled')
        self.stop_btn.pack(side='left', padx=8)

        # ── 阶段1 进度条 ──
        p1_frame = ttk.Frame(main)
        p1_frame.pack(fill='x', pady=(8, 0))
        ttk.Label(p1_frame, text='阶段1:', width=7).pack(side='left')
        self.p1_progress = ttk.Progressbar(p1_frame, mode='determinate')
        self.p1_progress.pack(side='left', fill='x', expand=True, padx=4)
        self.p1_label = ttk.Label(p1_frame, text='--', width=10)
        self.p1_label.pack(side='right')

        # ── 阶段2 进度条 ──
        p2_frame = ttk.Frame(main)
        p2_frame.pack(fill='x', pady=(4, 0))
        ttk.Label(p2_frame, text='阶段2:', width=7).pack(side='left')
        self.p2_progress = ttk.Progressbar(p2_frame, mode='determinate')
        self.p2_progress.pack(side='left', fill='x', expand=True, padx=4)
        self.p2_label = ttk.Label(p2_frame, text='--', width=10)
        self.p2_label.pack(side='right')

        # ── 状态栏 ──
        self.status_label = ttk.Label(main, text='就绪', foreground='gray')
        self.status_label.pack(anchor='w', pady=(4, 8))

        # ── 日志 ──
        log_frame = ttk.Labelframe(main, text='处理日志', padding=4)
        log_frame.pack(fill='both', expand=True)

        self.log_text = tk.Text(log_frame, height=10, wrap='word',
                                font=('Consolas', 9),
                                state='disabled', bg='#1e1e1e', fg='#d4d4d4')
        log_scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.pack(side='left', fill='both', expand=True)
        log_scroll.pack(side='right', fill='y')

        # 结果摘要
        self.summary_var = tk.StringVar()
        ttk.Label(main, textvariable=self.summary_var,
                 foreground='#007acc').pack(anchor='w', pady=(6, 0))

    # ── 浏览 ───────────────────────────────────────────
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title='选择 SketchUp 方案模型',
            filetypes=[('SketchUp 文件', '*.skp'), ('所有文件', '*.*')]
        )
        if path:
            self.input_var.set(path)
            base_dir = os.path.dirname(path)
            base_name = os.path.splitext(os.path.basename(path))[0]
            self.workdir_var.set(os.path.join(base_dir, f'{base_name}_部件图输出'))

    def _browse_workdir(self):
        path = filedialog.askdirectory(title='选择工作目录')
        if path:
            self.workdir_var.set(path)

    # ── 日志 (线程安全) ────────────────────────────────
    def _log(self, msg):
        self.root.after(0, lambda: self._log_impl(msg))

    def _log_impl(self, msg):
        self.log_text.configure(state='normal')
        ts = time.strftime('%H:%M:%S')
        self.log_text.insert('end', f'[{ts}] {msg}\n')
        self.log_text.see('end')
        self.log_text.configure(state='disabled')

    def _set_status(self, msg):
        self.root.after(0, lambda: self.status_label.configure(text=msg))

    def _update_progress(self, phase, cur, total):
        self.root.after(0, lambda: self._update_progress_impl(phase, cur, total))

    def _update_progress_impl(self, phase, cur, total):
        if phase == 1:
            self.p1_progress.configure(maximum=total, value=cur)
            self.p1_label.configure(text=f'{cur}/{total}')
        else:
            self.p2_progress.configure(maximum=total, value=cur)
            self.p2_label.configure(text=f'{cur}/{total}')

    # ── 开始 / 停止 ────────────────────────────────────
    def _start(self):
        skp_path = self.input_var.get().strip()
        if not skp_path or not os.path.isfile(skp_path):
            messagebox.showwarning('提示', '请先选择输入 SKP 文件')
            return

        work_dir = self.workdir_var.get().strip()
        if not work_dir:
            messagebox.showwarning('提示', '请指定工作目录')
            return

        do_phase1 = self.phase1_var.get()
        do_phase2 = self.phase2_var.get()

        if not do_phase1 and not do_phase2:
            messagebox.showwarning('提示', '请至少选择一个处理阶段')
            return

        try:
            os.makedirs(work_dir, exist_ok=True)
        except OSError as e:
            messagebox.showerror('错误', f'无法创建工作目录:\n{e}')
            return

        # 子目录
        self._skp_out_dir = os.path.join(work_dir, '组件SKP')
        self._dwg_out_dir = os.path.join(work_dir, '部件图DWG')

        # 重置 UI
        self._cancel_event.clear()
        self._phase1_done = False
        self._phase2_done = False
        self.log_text.configure(state='normal')
        self.log_text.delete('1.0', 'end')
        self.log_text.configure(state='disabled')
        self.summary_var.set('')
        self.p1_progress.configure(value=0)
        self.p1_label.configure(text='--')
        self.p2_progress.configure(value=0)
        self.p2_label.configure(text='--')
        self.status_label.configure(text='准备中…')

        self.start_btn.configure(state='disabled')
        self.stop_btn.configure(state='normal')

        self._log(f'输入: {skp_path}')
        self._log(f'工作目录: {work_dir}')
        self._log(f'阶段1: {"开启" if do_phase1 else "跳过"}')
        self._log(f'阶段2: {"开启" if do_phase2 else "跳过"}')
        self._log('')

        # 启动后台线程
        self._thread = threading.Thread(
            target=self._run_pipeline,
            args=(skp_path, work_dir, do_phase1, do_phase2),
            daemon=True
        )
        self._thread.start()

    def _stop(self):
        if self._thread and self._thread.is_alive():
            self._log('正在停止…')
            self._cancel_event.set()
        self.stop_btn.configure(state='disabled')

    # ── 处理流水线 ──────────────────────────────────────
    def _run_pipeline(self, skp_path, work_dir, do_phase1, do_phase2):
        overall_ok = 0
        overall_total = 0

        # ── 阶段1 ──
        if do_phase1:
            os.makedirs(self._skp_out_dir, exist_ok=True)
            r1 = run_phase1(
                skp_path, self._skp_out_dir,
                self._log,
                self._update_progress,
                self._set_status,
                self._cancel_event
            )
            self._phase1_done = True

            if self._cancel_event.is_set():
                self.root.after(0, self._done)
                return

            if r1.get('error'):
                self._log(f'阶段1 失败: {r1["error"]}')
                self.root.after(0, lambda: self.summary_var.set(
                    f'阶段1 失败: {r1["error"]}'))
                self.root.after(0, self._done)
                return

            overall_ok += r1.get('success', 0)
        else:
            self._phase1_done = True
            self._skp_out_dir = os.path.join(work_dir, '组件SKP')
            # 如果跳过阶段1，阶段2 的输入目录就是已有的组件SKP目录
            if not os.path.isdir(self._skp_out_dir):
                self._skp_out_dir = work_dir

        # ── 阶段2 ──
        if do_phase2:
            if self._cancel_event.is_set():
                self.root.after(0, self._done)
                return

            os.makedirs(self._dwg_out_dir, exist_ok=True)
            project_name = os.path.splitext(os.path.basename(skp_path))[0]

            r2 = run_phase2(
                self._skp_out_dir, self._dwg_out_dir,
                self._log,
                self._update_progress,
                self._set_status,
                self._cancel_event,
                close_autocad=self.close_acad_var.get(),
                project_name=project_name
            )
            self._phase2_done = True

            if r2.get('error') and not r2.get('success'):
                self._log(f'阶段2 失败: {r2["error"]}')
            overall_ok += r2.get('success', 0)
        else:
            self._phase2_done = True

        # 完成
        self._log('')
        self._log('══════════════════════════')
        self._log(f'全部完成 → 工作目录: {work_dir}')
        if do_phase1:
            self._log(f'  组件 SKP: {self._skp_out_dir}')
        if do_phase2:
            self._log(f'  DWG 部件图: {self._dwg_out_dir}')
        self._log('══════════════════════════')

        self.root.after(0, lambda: self.summary_var.set(
            f'处理完成 → {work_dir}'))
        self.root.after(0, self._done)

    def _done(self):
        """恢复 UI 到就绪状态"""
        self.start_btn.configure(state='normal')
        self.stop_btn.configure(state='disabled')
        self._set_status('就绪')
        self._thread = None


# ══════════════════════════════════════════════════════════
# 入口
# ══════════════════════════════════════════════════════════
def main():
    print('SKP 方案模型 → DWG 部件图 一体化工具 v1.0')
    print('=' * 50)

    root = tk.Tk()
    app = IntegratedApp(root)

    def on_close():
        if app._thread and app._thread.is_alive():
            resp = messagebox.askyesno('确认', '处理仍在进行中，确定要退出吗？')
            if not resp:
                return
            app._cancel_event.set()
        root.destroy()

    root.protocol('WM_DELETE_WINDOW', on_close)
    root.mainloop()


if __name__ == '__main__':
    main()
