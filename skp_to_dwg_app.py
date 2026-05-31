# encoding: UTF-8
"""
SKP → DWG 部件图批量转换工具
============================
选择输入文件夹（含 SKP）和输出文件夹，自动批量转换。
"""
import sys, io, os, json, time, subprocess, traceback, tempfile, threading

if sys.stdout.encoding != 'utf-8':
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

# 导入核心处理模块
from part_drawing_generator import AcadConnection, process_one


def find_sketchup_exe():
    candidates = []
    for ver in [2024, 2025, 2026]:
        for base in [r"C:\Program Files\SketchUp", r"C:\Program Files (x86)\SketchUp"]:
            candidates.append(os.path.join(base, f"SketchUp {ver}", "SketchUp.exe"))
    for path in candidates:
        if os.path.exists(path):
            return path
    return None


def export_skp_via_sketchup(skp_path, log_cb, timeout=120):
    skp_dir = os.path.dirname(skp_path)
    skp_name = os.path.splitext(os.path.basename(skp_path))[0]
    json_path = os.path.join(skp_dir, f"{skp_name}_cad_export.json")

    if os.path.exists(json_path):
        jm = os.path.getmtime(json_path)
        sm = os.path.getmtime(skp_path)
        if jm >= sm:
            log_cb(f"  JSON 已存在: {os.path.basename(json_path)}")
            return json_path

    sketchup_exe = find_sketchup_exe()
    if not sketchup_exe:
        log_cb(f"  ⚠ 未找到 SketchUp，请手动导出 JSON")
        return json_path if os.path.exists(json_path) else None

    json_existed = os.path.exists(json_path)
    old_mtime = os.path.getmtime(json_path) if json_existed else 0

    log_cb(f"  启动 SketchUp 导出...")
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

    try:
        proc.terminate()
        try: proc.wait(timeout=8)
        except: proc.kill()
    except: pass
    time.sleep(1)

    if os.path.exists(json_path):
        log_cb(f"  ✓ 导出完成")
        return json_path
    log_cb(f"  ⚠ 导出超时")
    return None


class SKPtoDWGApp:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("SKP → DWG 部件图批量转换")
        self.root.geometry("680x520")
        self.root.resizable(True, True)
        self.root.minsize(600, 420)

        # 变量
        self.input_dir = tk.StringVar()
        self.output_dir = tk.StringVar()
        self.running = False
        self.acad = None

        self._build_ui()

    def _build_ui(self):
        # 主框架
        main = ttk.Frame(self.root, padding=12)
        main.pack(fill=tk.BOTH, expand=True)

        # ── 输入文件夹 ──
        ttk.Label(main, text="输入文件夹（含 .skp 模型）:", font=("", 10)).pack(anchor=tk.W, pady=(0, 4))
        row1 = ttk.Frame(main)
        row1.pack(fill=tk.X)
        ttk.Entry(row1, textvariable=self.input_dir).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(row1, text="选择...", command=self._select_input, width=8).pack(side=tk.LEFT, padx=(6, 0))

        # ── 输出文件夹 ──
        ttk.Label(main, text="输出文件夹:", font=("", 10)).pack(anchor=tk.W, pady=(12, 4))
        row2 = ttk.Frame(main)
        row2.pack(fill=tk.X)
        ttk.Entry(row2, textvariable=self.output_dir).pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Button(row2, text="选择...", command=self._select_output, width=8).pack(side=tk.LEFT, padx=(6, 0))

        # ── 选项 ──
        opts = ttk.Labelframe(main, text="选项", padding=8)
        opts.pack(fill=tk.X, pady=(12, 8))

        self.auto_export_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(opts, text="自动启动 SketchUp 导出 JSON（需安装 SketchUp 2024+）",
                       variable=self.auto_export_var).pack(anchor=tk.W)

        self.close_autocad_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(opts, text="完成后关闭 AutoCAD",
                       variable=self.close_autocad_var).pack(anchor=tk.W, pady=(4, 0))

        # ── 进度条 ──
        self.progress = ttk.Progressbar(main, mode='determinate')
        self.progress.pack(fill=tk.X, pady=(8, 4))

        self.status_label = ttk.Label(main, text="就绪", foreground="gray")
        self.status_label.pack(anchor=tk.W)

        # ── 日志 ──
        log_frame = ttk.Labelframe(main, text="日志", padding=4)
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(8, 4))

        self.log_text = tk.Text(log_frame, height=10, wrap=tk.WORD,
                                font=("Consolas", 9), bg="#1e1e1e", fg="#d4d4d4",
                                insertbackground="white", relief=tk.FLAT)
        scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.config(yscrollcommand=scroll.set)
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll.pack(side=tk.RIGHT, fill=tk.Y)

        # ── 按钮 ──
        btn_row = ttk.Frame(main)
        btn_row.pack(fill=tk.X, pady=(8, 0))
        self.run_btn = ttk.Button(btn_row, text="开始转换", command=self._start,
                                  style="Accent.TButton", width=16)
        self.run_btn.pack(side=tk.RIGHT)
        self.cancel_btn = ttk.Button(btn_row, text="取消", command=self._cancel, state=tk.DISABLED, width=8)
        self.cancel_btn.pack(side=tk.RIGHT, padx=(0, 8))

        # 设置样式
        style = ttk.Style()
        style.configure("Accent.TButton", font=("", 10, "bold"))

    def _select_input(self):
        d = filedialog.askdirectory(title="选择包含 .skp 文件的文件夹")
        if d:
            self.input_dir.set(os.path.abspath(d))
            # 默认输出 = 输入目录下的 _部件图输出
            if not self.output_dir.get():
                self.output_dir.set(os.path.join(self.input_dir.get(), "_部件图输出"))

    def _select_output(self):
        d = filedialog.askdirectory(title="选择输出文件夹")
        if d:
            self.output_dir.set(os.path.abspath(d))

    def _log(self, msg):
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.root.update_idletasks()

    def _set_status(self, msg, color="black"):
        self.status_label.config(text=msg, foreground=color)
        self.root.update_idletasks()

    def _start(self):
        input_dir = self.input_dir.get().strip()
        output_dir = self.output_dir.get().strip()

        if not input_dir or not os.path.isdir(input_dir):
            messagebox.showerror("错误", "请选择有效的输入文件夹")
            return
        if not output_dir:
            messagebox.showerror("错误", "请选择输出文件夹")
            return

        os.makedirs(output_dir, exist_ok=True)

        # 扫描 SKP
        skp_files = sorted([
            os.path.join(input_dir, f)
            for f in os.listdir(input_dir)
            if f.lower().endswith('.skp') and not f.startswith('~$')
        ])
        if not skp_files:
            messagebox.showinfo("提示", f"输入文件夹中没有 .skp 文件")
            return

        self.running = True
        self.run_btn.config(state=tk.DISABLED)
        self.cancel_btn.config(state=tk.NORMAL)
        self.progress['maximum'] = len(skp_files)
        self.progress['value'] = 0
        self.log_text.delete(1.0, tk.END)

        threading.Thread(target=self._process_all, args=(skp_files, input_dir, output_dir),
                        daemon=True).start()

    def _cancel(self):
        self.running = False
        self._set_status("正在取消...", "orange")

    def _process_all(self, skp_files, input_dir, output_dir):
        total_ok = 0
        total_parts = 0

        self._log(f"输入: {input_dir}")
        self._log(f"输出: {output_dir}")
        self._log(f"找到 {len(skp_files)} 个 SKP 文件\n")

        # 连接 AutoCAD
        self._set_status("连接 AutoCAD 2026...", "blue")
        self._log("连接 AutoCAD 2026...")
        self.acad = AcadConnection()
        try:
            self.acad.connect()
            self._log("已连接\n")
        except Exception as e:
            self._log(f"连接失败: {e}")
            self._set_status("连接失败", "red")
            self.root.after(0, self._done)
            return

        for idx, skp_file in enumerate(skp_files):
            if not self.running:
                self._log("\n已取消")
                break

            skp_name = os.path.splitext(os.path.basename(skp_file))[0]
            self._log(f"[{idx+1}/{len(skp_files)}] {skp_name}")
            self._set_status(f"处理: {skp_name} ({idx+1}/{len(skp_files)})", "blue")

            # Step 1: 导出 JSON
            if self.auto_export_var.get():
                json_path = export_skp_via_sketchup(skp_file, self._log)
            else:
                json_path = os.path.join(os.path.dirname(skp_file),
                                        f"{skp_name}_cad_export.json")
                if not os.path.exists(json_path):
                    self._log(f"  ⚠ JSON 不存在，跳过")
                    continue

            if not json_path or not os.path.exists(json_path):
                self._log(f"  跳过（无 JSON）")
                self.progress['value'] = idx + 1
                continue

            # Step 2: 读取 JSON
            try:
                with open(json_path, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except Exception as e:
                self._log(f"  读取 JSON 失败: {e}")
                self.progress['value'] = idx + 1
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
                            'faces': list(cg.get('faces', [])),
                        }
                for child_name, child_geo in children.items():
                    parent_name = child_name.split('/')[0]
                    if parent_name in merged:
                        merged[parent_name]['circles'].extend(
                            child_geo.get('circles', []))
                comp_data = merged
            else:
                comp_data = {skp_name: data}

            skp_output_dir = os.path.join(output_dir, f"{skp_name}_部件图")

            for comp_name, comp_geo in comp_data.items():
                if not self.running:
                    break
                if not comp_geo.get('edges') and not comp_geo.get('circles'):
                    continue

                safe_name = comp_name.replace('/', '_').replace('\\', '_')\
                                      .replace('#', '_').replace('*', 'x')
                tmp_json = os.path.join(tempfile.gettempdir(),
                                        f"skp2dwg_{abs(hash(comp_name + skp_name)) % 1000000}.json")
                with open(tmp_json, 'w', encoding='utf-8') as f:
                    json.dump(comp_geo, f, ensure_ascii=False)

                out_path = os.path.join(skp_output_dir, f"{safe_name}.dwg")
                try:
                    r = process_one(tmp_json, comp_name, out_path, self.acad,
                                    os.path.basename(input_dir))
                    if r:
                        total_ok += 1
                        sz = os.path.getsize(r)
                        self._log(f"  ✓ {safe_name}.dwg ({sz:,} bytes)")
                    total_parts += 1
                except Exception as e:
                    self._log(f"  ✗ {safe_name}: {e}")
                finally:
                    try: os.remove(tmp_json)
                    except: pass

            self.progress['value'] = idx + 1

        # 清理
        try:
            if self.close_autocad_var.get():
                self.acad.acad.Quit()
            else:
                self.acad.disconnect()
        except:
            pass

        self._log(f"\n{'─'*40}")
        self._log(f"完成: {total_ok}/{total_parts} 个部件图")
        self._log(f"输出: {output_dir}")
        self._set_status(f"完成: {total_ok}/{total_parts}", "green")
        self.root.after(0, self._done)

    def _done(self):
        self.running = False
        self.run_btn.config(state=tk.NORMAL)
        self.cancel_btn.config(state=tk.DISABLED)
        self.progress['value'] = 0

    def run(self):
        self.root.mainloop()


if __name__ == "__main__":
    app = SKPtoDWGApp()
    app.run()
