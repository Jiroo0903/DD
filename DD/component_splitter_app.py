# encoding: UTF-8
"""
SketchUp 组件自动拆分与轴向标准化工具
======================================
功能:
  1. 用户选择 .skp 文件
  2. 自动启动 SketchUp 在后台打开
  3. 提取所有顶级组件/群组
  4. 轴向标准化: 最长边→X, 中边→Y, 最短边→Z
  5. 导出为独立 .skp 文件
  6. 实时显示进度和结果统计
  7. 处理完成后自动关闭 SketchUp

使用方式:
  python component_splitter_app.py          # GUI 模式
  python component_splitter_app.py <skp文件> # 命令行模式
"""

import sys
import io
import os
import json
import shutil
import time
import subprocess
import tempfile
import traceback

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

# ── 作业目录 ────────────────────────────────────────────
JOB_DIR = os.path.join(tempfile.gettempdir(), 'component_splitter')
JOB_FILE = os.path.join(JOB_DIR, 'job.json')
STATUS_FILE = os.path.join(JOB_DIR, 'status.json')

# 当前脚本所在目录 (DD/)
_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# 项目根目录 (上一级)
_PROJECT_DIR = os.path.dirname(_SCRIPT_DIR)

PLUGIN_SOURCE = os.path.join(_SCRIPT_DIR, 'component_splitter_plugin.rb')
SKETCHUP_EXPORT_SOURCE = os.path.join(_PROJECT_DIR, 'sketchup_export.rb')

# ── SketchUp 查找 ───────────────────────────────────────
def _search_sketchup_exe_paths():
    """生成所有可能的 SketchUp.exe 路径"""
    versions = [2026, 2025, 2024]
    drives = ['C:', 'D:', 'E:', 'F:', 'G:']
    base_patterns = [
        '{drive}\\Program Files\\SketchUp\\SketchUp {ver}',
        '{drive}\\Program Files (x86)\\SketchUp\\SketchUp {ver}',
        '{drive}\\03_软件&安装包\\SketchUp {ver}',
        '{drive}\\Software\\SketchUp {ver}',
        '{drive}\\软件\\SketchUp {ver}',
        '{drive}\\Programs\\SketchUp {ver}',
        '{drive}\\Apps\\SketchUp {ver}',
    ]
    for ver in versions:
        for drive in drives:
            for pattern in base_patterns:
                yield os.path.join(pattern.format(drive=drive, ver=ver), 'SketchUp.exe')

    # 最后兜底: 在各盘根目录搜索 SketchUp* 目录
    for drive in drives:
        root = drive + '\\'
        if not os.path.exists(root):
            continue
        try:
            for entry in os.listdir(root):
                full = os.path.join(root, entry)
                if not os.path.isdir(full):
                    continue
                if 'SketchUp' in entry or 'sketchup' in entry.lower():
                    for ver in versions:
                        exe = os.path.join(full, f'SketchUp {ver}', 'SketchUp.exe')
                        if os.path.exists(exe):
                            yield exe
                    # 也可能是直接在子目录里
                    exe = os.path.join(full, 'SketchUp.exe')
                    if os.path.exists(exe):
                        yield exe
        except OSError:
            pass


def find_sketchup_exe():
    """查找 SketchUp 可执行文件（遍历常见路径 + 注册表）"""
    # 1. 遍历已知路径模式
    for path in _search_sketchup_exe_paths():
        if os.path.exists(path):
            return path

    # 2. 尝试 Windows 注册表
    try:
        import winreg
        for root in [winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER]:
            for uninstall in [r'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                              r'SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall']:
                try:
                    with winreg.OpenKey(root, uninstall) as key:
                        i = 0
                        while True:
                            try:
                                subkey_name = winreg.EnumKey(key, i)
                                with winreg.OpenKey(key, subkey_name) as subkey:
                                    try:
                                        name, _ = winreg.QueryValueEx(subkey, 'DisplayName')
                                        if name and 'SketchUp' in name:
                                            try:
                                                loc, _ = winreg.QueryValueEx(subkey, 'InstallLocation')
                                                exe = os.path.join(loc, 'SketchUp.exe')
                                                if os.path.exists(exe):
                                                    return exe
                                            except:
                                                pass
                                    except:
                                        pass
                                i += 1
                            except OSError:
                                break
                except OSError:
                    pass
    except Exception:
        pass

    return None


def find_sketchup_plugins_dir():
    """查找 SketchUp 插件目录"""
    appdata = os.environ.get('APPDATA', '')
    for ver in [2026, 2025, 2024]:
        plugins = os.path.join(appdata, f'SketchUp\\SketchUp {ver}\\SketchUp\\Plugins')
        if os.path.isdir(plugins):
            return plugins
    return None


def install_plugins():
    """将两个 Ruby 插件部署到 SketchUp Plugins 目录"""
    plugins_dir = find_sketchup_plugins_dir()
    if not plugins_dir:
        return False, '未找到 SketchUp 插件目录', None

    results = []
    # 部署主插件
    dest1 = os.path.join(plugins_dir, 'component_splitter_plugin.rb')
    try:
        shutil.copy2(PLUGIN_SOURCE, dest1)
        results.append(dest1)
    except Exception as e:
        return False, f'部署主插件失败: {e}', None

    # 部署更新后的 sketchup_export.rb (带 UI 抑制)
    dest2 = os.path.join(plugins_dir, 'sketchup_export.rb')
    if os.path.exists(SKETCHUP_EXPORT_SOURCE):
        try:
            shutil.copy2(SKETCHUP_EXPORT_SOURCE, dest2)
            results.append(dest2)
        except Exception as e:
            pass  # 此插件非必需

    return True, ', '.join(results), plugins_dir


def prepare_job(skp_path, output_dir):
    """写入 job.json 和 UI 抑制标志"""
    os.makedirs(JOB_DIR, exist_ok=True)

    # 创建抑制标志 — 阻止 sketchup_export.rb 弹窗
    suppress_flag = os.path.join(JOB_DIR, 'suppress_ui')
    with open(suppress_flag, 'w') as f:
        f.write('1')

    # 清理旧状态文件
    for f in [STATUS_FILE, os.path.join(JOB_DIR, 'plugin.log')]:
        try:
            os.remove(f)
        except OSError:
            pass

    job = {
        'input': os.path.abspath(skp_path),
        'output_dir': os.path.abspath(output_dir),
        'job_id': time.strftime('%Y%m%d_%H%M%S'),
    }
    with open(JOB_FILE, 'w', encoding='utf-8') as f:
        json.dump(job, f, ensure_ascii=False, indent=2)
    return True


def read_status():
    """读取 status.json"""
    try:
        if os.path.exists(STATUS_FILE):
            with open(STATUS_FILE, 'r', encoding='utf-8') as f:
                return json.load(f)
    except (json.JSONDecodeError, IOError):
        pass
    return None


# ── 命令行模式 ──────────────────────────────────────────
def run_cli(skp_path, output_dir=None):
    """命令行模式: 直接启动处理并等待完成"""
    if output_dir is None:
        base_dir = os.path.dirname(os.path.abspath(skp_path))
        base_name = os.path.splitext(os.path.basename(skp_path))[0]
        output_dir = os.path.join(base_dir, f'{base_name}_组件拆分')

    print(f'输入文件: {skp_path}')
    print(f'输出目录: {output_dir}')
    print()

    # 安装插件
    ok, msg, _ = install_plugins()
    if ok:
        print(f'插件已部署: {msg}')
    else:
        print(f'插件部署失败: {msg}')
        print('请手动复制 Ruby 插件到 SketchUp Plugins 目录')
        print()
    print()

    # 写入任务
    prepare_job(skp_path, output_dir)

    # 启动 SketchUp
    sketchup = find_sketchup_exe()
    if not sketchup:
        print('错误: 未找到 SketchUp')
        return 1

    print(f'启动 SketchUp: {sketchup}')
    proc = subprocess.Popen(
        [sketchup, os.path.abspath(skp_path)],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL
    )
    print(f'SketchUp PID: {proc.pid}')
    print()

    # 等待处理完成
    timeout = 600  # 10 分钟
    last_msg = ''
    t0 = time.time()

    try:
        while time.time() - t0 < timeout:
            status = read_status()
            if status:
                msg = status.get('message', '')
                if msg != last_msg:
                    print(f'  {msg}')
                    last_msg = msg

                if status.get('status') in ('completed', 'error'):
                    print()
                    results = status.get('results', {})
                    print(f'处理完成')
                    print(f'  成功: {results.get("success", 0)}')
                    print(f'  失败: {results.get("failed", 0)}')

                    # 列出导出的组件
                    components = status.get('components', [])
                    if components:
                        print()
                        print('导出组件:')
                        for c in components:
                            icon = 'V' if c.get('status') == 'done' else 'X'
                            print(f'  [{icon}] {c["name"]} ({c["type"]})')
                    break

            # 检查 SketchUp 是否还在运行
            if proc.poll() is not None:
                print()
                print('SketchUp 已退出')
                break

            time.sleep(1)

    except KeyboardInterrupt:
        print()
        print('用户中断')
        try:
            proc.terminate()
        except:
            pass
        return 1

    return 0


# ── GUI 模式 ────────────────────────────────────────────
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    class App:
        def __init__(self, root):
            self.root = root
            self.root.title('SketchUp 组件拆分与轴向标准化工具')
            self.root.geometry('720x560')
            self.root.minsize(600, 450)

            # 样式
            style = ttk.Style()
            style.theme_use('clam')

            self.proc = None
            self.poll_id = None
            self.completed = False

            self._build_ui()
            self._auto_find_sketchup()

        # ── UI 构建 ──────────────────────────────────────
        def _build_ui(self):
            main = ttk.Frame(self.root, padding=16)
            main.pack(fill='both', expand=True)

            # 标题
            title = ttk.Label(main, text='SketchUp 组件拆分与轴向标准化工具',
                             font=('Microsoft YaHei UI', 13, 'bold'))
            title.pack(anchor='w', pady=(0, 16))

            # ── 输入文件 ──
            row1 = ttk.Frame(main)
            row1.pack(fill='x', pady=4)
            ttk.Label(row1, text='输入文件:', width=10).pack(side='left')
            self.input_var = tk.StringVar()
            ttk.Entry(row1, textvariable=self.input_var).pack(side='left', fill='x', expand=True, padx=4)
            ttk.Button(row1, text='浏览…', command=self.browse_input, width=8).pack(side='right')

            # ── 输出目录 ──
            row2 = ttk.Frame(main)
            row2.pack(fill='x', pady=4)
            ttk.Label(row2, text='输出目录:', width=10).pack(side='left')
            self.output_var = tk.StringVar()
            ttk.Entry(row2, textvariable=self.output_var).pack(side='left', fill='x', expand=True, padx=4)
            ttk.Button(row2, text='浏览…', command=self.browse_output, width=8).pack(side='right')

            # ── SketchUp 路径 ──
            row3 = ttk.Frame(main)
            row3.pack(fill='x', pady=4)
            ttk.Label(row3, text='SketchUp:', width=10).pack(side='left')
            self.su_var = tk.StringVar()
            ttk.Entry(row3, textvariable=self.su_var).pack(
                side='left', fill='x', expand=True, padx=4)
            ttk.Button(row3, text='浏览…', command=self.browse_sketchup, width=8).pack(side='right')

            # ── 分隔 ──
            ttk.Separator(main, orient='horizontal').pack(fill='x', pady=12)

            # ── 控制按钮 ──
            btn_row = ttk.Frame(main)
            btn_row.pack(fill='x', pady=4)
            self.start_btn = ttk.Button(btn_row, text='▶ 开始处理',
                                        command=self.start_processing)
            self.start_btn.pack(side='left')
            self.stop_btn = ttk.Button(btn_row, text='■ 停止',
                                       command=self.stop_processing,
                                       state='disabled')
            self.stop_btn.pack(side='left', padx=8)

            # ── 进度条 ──
            self.progress = ttk.Progressbar(main, mode='determinate', length=400)
            self.progress.pack(fill='x', pady=(12, 4))

            self.status_label = ttk.Label(main, text='就绪', foreground='gray')
            self.status_label.pack(anchor='w')

            # ── 日志区域 ──
            ttk.Separator(main, orient='horizontal').pack(fill='x', pady=8)
            log_frame = ttk.Frame(main)
            log_frame.pack(fill='both', expand=True)
            ttk.Label(log_frame, text='处理日志:').pack(anchor='w')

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

        # ── 文件浏览 ─────────────────────────────────────
        def browse_input(self):
            path = filedialog.askopenfilename(
                title='选择 SketchUp 模型',
                filetypes=[('SketchUp 文件', '*.skp'), ('所有文件', '*.*')]
            )
            if path:
                self.input_var.set(path)
                # 自动设置输出目录
                base_dir = os.path.dirname(path)
                base_name = os.path.splitext(os.path.basename(path))[0]
                self.output_var.set(os.path.join(base_dir, f'{base_name}_组件拆分'))

        def browse_output(self):
            path = filedialog.askdirectory(title='选择输出目录')
            if path:
                self.output_var.set(path)

        # ── SketchUp 检测 ────────────────────────────────
        def _auto_find_sketchup(self):
            exe = find_sketchup_exe()
            if exe:
                self.su_var.set(exe)
            else:
                self.su_var.set('')
                self.log('警告: 未自动检测到 SketchUp，请手动指定路径')

        def browse_sketchup(self):
            path = filedialog.askopenfilename(
                title='定位 SketchUp.exe',
                filetypes=[('SketchUp 程序', 'SketchUp.exe'), ('可执行文件', '*.exe')]
            )
            if path:
                self.su_var.set(path)

        # ── 日志方法 ─────────────────────────────────────
        def log(self, msg):
            self.log_text.configure(state='normal')
            ts = time.strftime('%H:%M:%S')
            self.log_text.insert('end', f'[{ts}] {msg}\n')
            self.log_text.see('end')
            self.log_text.configure(state='disabled')

        def clear_log(self):
            self.log_text.configure(state='normal')
            self.log_text.delete('1.0', 'end')
            self.log_text.configure(state='disabled')

        # ── 开始处理 ─────────────────────────────────────
        def start_processing(self):
            skp_path = self.input_var.get().strip()
            if not skp_path:
                messagebox.showwarning('提示', '请先选择输入 SKP 文件')
                return
            if not os.path.isfile(skp_path):
                messagebox.showerror('错误', f'文件不存在:\n{skp_path}')
                return

            output_dir = self.output_var.get().strip()
            if not output_dir:
                messagebox.showwarning('提示', '请指定输出目录')
                return

            sketchup = self.su_var.get().strip()
            if not sketchup or not os.path.isfile(sketchup):
                # 尝试自动检测
                sketchup = find_sketchup_exe()
            if not sketchup or not os.path.isfile(sketchup):
                messagebox.showerror('错误',
                    '未找到 SketchUp.exe\n\n请通过"浏览…"按钮手动指定 SketchUp.exe 的位置')
                return

            # 安装/更新插件
            ok, msg, _ = install_plugins()
            if not ok:
                resp = messagebox.askyesno('插件部署失败',
                    f'{msg}\n\n是否继续尝试? (插件可能未更新)')
                if not resp:
                    return
            else:
                self.log(f'插件已部署: {msg}')

            # 准备输出目录
            try:
                os.makedirs(output_dir, exist_ok=True)
            except OSError as e:
                messagebox.showerror('错误', f'无法创建输出目录:\n{e}')
                return

            # 写入任务文件
            prepare_job(skp_path, output_dir)

            # 启动 SketchUp
            self.log(f'输入: {skp_path}')
            self.log(f'输出: {output_dir}')
            self.log(f'启动 SketchUp...')

            try:
                self.proc = subprocess.Popen(
                    [sketchup, os.path.abspath(skp_path)],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL
                )
            except Exception as e:
                messagebox.showerror('错误', f'无法启动 SketchUp:\n{e}')
                return

            self.log(f'SketchUp PID: {self.proc.pid}')
            self.completed = False

            # 更新 UI 状态
            self.start_btn.configure(state='disabled')
            self.stop_btn.configure(state='normal')
            self.progress.configure(value=0)
            self.summary_var.set('')

            # 开始轮询
            self._poll_tick = 0
            self._poll_status()

        # ── 停止处理 ─────────────────────────────────────
        def stop_processing(self):
            if self.proc and self.proc.poll() is None:
                try:
                    self.proc.terminate()
                    try:
                        self.proc.wait(timeout=5)
                    except:
                        self.proc.kill()
                except:
                    pass
            self._reset_ui('已停止')

        # ── 状态轮询 ─────────────────────────────────────
        def _poll_status(self):
            if self.completed:
                return

            self._poll_tick += 1

            # 检查进程是否还在
            if self.proc and self.proc.poll() is not None:
                self.log('SketchUp 进程已退出')
                self._final_check()
                return

            status = read_status()
            if status:
                st = status.get('status', '')
                msg = status.get('message', '')

                if msg and msg != getattr(self, '_last_msg', ''):
                    self.log(msg)
                    self._last_msg = msg

                # 更新进度条
                prog = status.get('progress')
                if prog:
                    cur = prog.get('current', 0)
                    tot = prog.get('total', 1)
                    self.progress.configure(maximum=tot, value=cur)
                    self.status_label.configure(text=msg)

                if st == 'completed':
                    self.completed = True
                    results = status.get('results', {})
                    succ = results.get('success', 0)
                    fail = results.get('failed', 0)
                    total = len(status.get('components', []))

                    self.summary_var.set(
                        f'完成: {succ}/{total} 成功, {fail} 失败  →  {self.output_var.get()}'
                    )
                    self.log(f'=== 处理完成: 成功 {succ}, 失败 {fail} ===')
                    self._reset_ui('处理完成')
                    return

                elif st == 'error':
                    self.completed = True
                    err = status.get('error', msg)
                    self.log(f'错误: {err}')
                    self.summary_var.set(f'处理失败: {err}')
                    self._reset_ui('处理失败')
                    return

            # 超时检测 (10 分钟)
            if self._poll_tick > 600:
                self.log('处理超时 (10 分钟)')
                self._reset_ui('处理超时')
                if self.proc:
                    try:
                        self.proc.terminate()
                    except:
                        pass
                return

            self.poll_id = self.root.after(1000, self._poll_status)

        # ── 最终检查 ─────────────────────────────────────
        def _final_check(self):
            """SketchUp 退出后的最后一次状态检查"""
            status = read_status()
            if status and status.get('status') == 'completed':
                results = status.get('results', {})
                succ = results.get('success', 0)
                fail = results.get('failed', 0)
                total = len(status.get('components', []))
                self.summary_var.set(
                    f'完成: {succ}/{total} 成功, {fail} 失败  →  {self.output_var.get()}'
                )
                self.log(f'=== 处理完成: 成功 {succ}, 失败 {fail} ===')
            else:
                self.summary_var.set('SketchUp 已退出，但处理未正常完成')
            self._reset_ui('已结束')

        # ── 重置 UI ──────────────────────────────────────
        def _reset_ui(self, status_text):
            self.start_btn.configure(state='normal')
            self.stop_btn.configure(state='disabled')
            self.status_label.configure(text=status_text)
            self.proc = None
            if self.poll_id:
                self.root.after_cancel(self.poll_id)
                self.poll_id = None

        def on_close(self):
            if self.proc and self.proc.poll() is None:
                resp = messagebox.askyesno('确认',
                    'SketchUp 仍在运行中，确定要退出吗?')
                if not resp:
                    return
                try:
                    self.proc.terminate()
                except:
                    pass
            self.root.destroy()

    root = tk.Tk()
    app = App(root)
    root.protocol('WM_DELETE_WINDOW', app.on_close)
    root.mainloop()


# ── 入口 ─────────────────────────────────────────────────
def main():
    print('SketchUp 组件拆分与轴向标准化工具 v1.0')
    print('=' * 50)

    args = [a for a in sys.argv[1:] if not a.startswith('--')]

    if len(args) >= 1 and os.path.isfile(args[0]):
        # 命令行模式
        output_dir = args[1] if len(args) >= 2 else None
        sys.exit(run_cli(args[0], output_dir))
    else:
        # GUI 模式
        run_gui()


if __name__ == '__main__':
    main()
