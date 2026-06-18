"""
GUI 界面模块
基于 Tkinter，极简设计，大按钮 + 大字体
专为工厂工人设计 —— 一看就会操作

使用单线程 AutomationWorker 解决 Playwright 线程亲和性问题
"""

import sys
import os
import json
import queue
import threading
import tkinter as tk
from tkinter import ttk, messagebox, filedialog


sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))


# ============================================================
#  AutomationWorker — 单线程处理所有 Playwright 操作
# ============================================================

class AutomationWorker:
    """
    在独立线程中运行，通过队列接收命令，
    确保所有 Playwright 操作发生在同一个线程中
    """

    def __init__(self, config_path, gui_callback):
        self.config_path = config_path
        self.gui_callback = gui_callback
        self.automation = None
        self.browser_started = False
        self.busy = False
        self.stopped = False       # 停止标记
        self.queue = queue.Queue()
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    def start_browser(self):
        self._enqueue("start_browser")

    def run_workflow(self, workflow_type, data):
        self._enqueue("run_workflow", workflow_type=workflow_type, data=data)

    def run_workflow_batch(self, workflow_type, codes):
        self._enqueue("run_workflow_batch", workflow_type=workflow_type, codes=codes)

    def run_workflow_batch_with_data(self, workflow_type, data_list):
        self._enqueue("run_workflow_batch_data", workflow_type=workflow_type, data_list=data_list)

    def run_sequential(self, workflow1, workflow2, codes):
        """先执行workflow1批量，再执行workflow2批量"""
        self._enqueue("run_sequential", wf1=workflow1, wf2=workflow2, codes=codes)

    def stop(self):
        """停止当前操作"""
        self.stopped = True

    def close(self):
        self._enqueue("close")

    def _enqueue(self, cmd, **kwargs):
        self.queue.put((cmd, kwargs))

    # ---- 主循环（在独立线程中运行） ----

    def _run(self):
        """自动化线程的主循环"""
        while True:
            try:
                cmd, kwargs = self.queue.get(timeout=1)
            except queue.Empty:
                continue

            if cmd == "start_browser":
                self._do_start_browser()
            elif cmd == "run_workflow":
                self._do_run_workflow(
                    kwargs.get("workflow_type"),
                    kwargs.get("data", {}),
                )
            elif cmd == "run_workflow_batch":
                self._do_run_batch(
                    kwargs.get("workflow_type"),
                    kwargs.get("codes", []),
                )
            elif cmd == "run_workflow_batch_data":
                self._do_run_batch_data(
                    kwargs.get("workflow_type"),
                    kwargs.get("data_list", []),
                )
            elif cmd == "run_sequential":
                self._do_run_sequential(
                    kwargs.get("wf1"),
                    kwargs.get("wf2"),
                    kwargs.get("codes", []),
                )
            elif cmd == "close":
                self._do_close()
                break

    # ---- 实际操作 ----

    def _do_start_browser(self):
        """在自动化线程中启动浏览器并登录"""
        self.busy = True
        self._report("status", "正在启动浏览器...")
        self._report("log", "正在启动浏览器，请稍候...")

        try:
            from automation import WebAutomation

            self.automation = WebAutomation(self.config_path)
            ok, msg = self.automation.start_browser()

            if not ok:
                self._report("error", f"浏览器启动失败：{msg}")
                self._report("browser_done", False)
                self.busy = False
                return

            self._report("log", f"{msg}")

            # 登录
            self._report("status", "正在登录系统...")
            self._report("log", "正在登录系统...")
            ok, msg = self.automation.login()

            if not ok:
                self._report("error", f"登录失败：{msg}")
                self._report("browser_done", True)  # 浏览器已启动但登录失败
                self.busy = False
                return

            self.browser_started = True
            self._report("log", f"{msg}")
            self._report("browser_done", True)
            self._report("success", "浏览器已启动并登录成功！\n\n现在可以点击下面的按钮进行操作。")

        except Exception as e:
            self._report("error", f"启动异常：{e}")
            self._report("browser_done", False)
        finally:
            self.busy = False

    def _do_run_workflow(self, workflow_type, data):
        """在自动化线程中执行工作流"""
        if not self.automation or not self.browser_started:
            self._report("error", "浏览器未启动，请先点击启动按钮")
            self._report("workflow_done", False, "")
            return

        self.busy = True
        self._report("progress_clear", "")
        self._report("log_clear", "")
        self._report("log", f"开始执行：{workflow_type}")

        try:
            from workflows import modify_bom, submit_bom, publish_bom, modify_process, publish_process

            workflow_map = {
                "modify_bom": modify_bom,
                "publish_bom": publish_bom,
                "submit_bom": submit_bom,
                "modify_process": modify_process,
                "publish_process": publish_process,
            }

            workflow_func = workflow_map.get(workflow_type)
            if not workflow_func:
                self._report("error", f"未知的操作类型：{workflow_type}")
                self._report("workflow_done", False, "")
                self.busy = False
                return

            # 进度回调
            def progress_callback(current, total, desc):
                percent = (current / total) * 100 if total > 0 else 0
                self._report("progress", percent, f"({current}/{total}) {desc}")
                self._report("log", f"  [{current}/{total}] {desc}")

            ok, msg = workflow_func(self.automation, progress_callback, data)

            if ok:
                self._report("log", f"完成：{msg}")
                self._report("success", f"{workflow_type} 操作成功！\n\n{msg}")
            else:
                self._report("log", f"失败：{msg}")
                self._report("error", f"{workflow_type} 操作失败！\n\n{msg}\n\n请检查日志，如无法解决请联系技术人员。")

            self._report("workflow_done", ok, msg)

        except Exception as e:
            self._report("error", f"执行异常：{e}")
            self._report("workflow_done", False, str(e))
        finally:
            self.busy = False

    def _do_run_batch(self, workflow_type, codes):
        """批量执行：依次对每个 code 调用工作流"""
        if not self.automation or not self.browser_started:
            self._report("error", "浏览器未启动")
            return

        self.busy = True
        self.stopped = False
        self._report("progress_clear", "")
        self._report("log_clear", "")

        from workflows import publish_bom, modify_bom

        workflow_func = {"publish_bom": publish_bom, "modify_bom": modify_bom}.get(workflow_type)
        if not workflow_func:
            self._report("error", f"未知操作: {workflow_type}")
            self.busy = False
            return

        total = len(codes)
        success_count = 0
        for idx, code in enumerate(codes):
            if self.stopped:
                self._report("log", f"用户停止，已完成 {idx}/{total}")
                break

            self._report("log", f"--- [{idx+1}/{total}] 处理: {code} ---")

            def progress_callback(current, step_total, desc):
                if self.stopped:
                    raise InterruptedError("用户停止")
                pct = (current / step_total) * 100 if step_total > 0 else 0
                self._report("progress", pct, f"[{idx+1}/{total}]({current}/{step_total}) {desc}")
                self._report("log", f"  [{current}/{step_total}] {desc}")

            try:
                ok, msg = workflow_func(self.automation, progress_callback, {"material_code": code})
                if ok:
                    success_count += 1
                    self._report("log", f"  OK: {msg}")
                else:
                    self._report("log", f"  FAIL: {msg}")
                    if not self.stopped:
                        # 失败后询问是否继续
                        self._report("batch_item_done", idx, total, code, ok, msg)
                        # 默认继续
            except InterruptedError:
                self._report("log", "用户停止")
                break
            except Exception as e:
                self._report("log", f"  异常: {e}")

        self._report("batch_done", success_count, total)
        self.busy = False

    def _do_run_batch_data(self, workflow_type, data_list):
        """批量执行带完整data的工艺发布"""
        if not self.automation or not self.browser_started:
            self._report("error", "浏览器未启动"); return
        self.busy = True; self.stopped = False
        self._report("progress_clear", ""); self._report("log_clear", "")
        from workflows import publish_process
        total = len(data_list); success_count = 0
        for idx, data in enumerate(data_list):
            if self.stopped:
                self._report("log", f"用户停止，已完成 {idx}/{total}"); break
            code = data.get("process_id", "")
            self._report("log", f"--- [{idx+1}/{total}] 处理: {code} ---")
            def pc(current, step_total, desc):
                if self.stopped: raise InterruptedError("用户停止")
                pct = (current / step_total) * 100 if step_total > 0 else 0
                self._report("progress", pct, f"[{idx+1}/{total}]({current}/{step_total}) {desc}")
                self._report("log", f"  [{current}/{step_total}] {desc}")
            try:
                ok, msg = publish_process(self.automation, pc, data)
                if ok: success_count += 1
                self._report("log", f"  {'OK' if ok else 'FAIL'}: {msg}")
            except InterruptedError: self._report("log", "用户停止"); break
            except Exception as e: self._report("log", f"  异常: {e}")
        self._report("batch_done", success_count, total)
        self.busy = False

    def _do_run_sequential(self, wf1, wf2, codes):
        """先跑wf1批量(BOM), 再跑wf2批量(工艺)"""
        if not self.automation or not self.browser_started:
            self._report("error", "浏览器未启动"); return
        self.busy = True; self.stopped = False
        self._report("progress_clear", ""); self._report("log_clear", "")

        from workflows import publish_bom, publish_process

        total_bom = len(codes)
        total_proc = len(codes)
        grand_total = total_bom + total_proc

        # === Phase 1: 发布BOM ===
        self._report("log", "========== 阶段1: 发布BOM ({0}条) ==========".format(total_bom))
        bom_ok = 0
        for idx, code in enumerate(codes):
            if self.stopped:
                self._report("log", f"用户停止, BOM已完成 {idx}/{total_bom}"); break
            self._report("log", f"--- BOM [{idx+1}/{total_bom}]: {code} ---")
            def pc(current, step_total, desc):
                if self.stopped: raise InterruptedError("用户停止")
                pct = (current / step_total) * 100 / grand_total * total_bom if step_total > 0 else 0
                self._report("progress", pct, f"BOM[{idx+1}/{total_bom}]({current}/{step_total}) {desc}")
                self._report("log", f"  [{current}/{step_total}] {desc}")
            try:
                ok, msg = publish_bom(self.automation, pc, {"material_code": code})
                if ok: bom_ok += 1
                self._report("log", f"  {'OK' if ok else 'FAIL'}: {msg}")
            except InterruptedError: break
            except Exception as e: self._report("log", f"  异常: {e}")
        self._report("log", f"BOM完成: {bom_ok}/{total_bom} 成功")

        if self.stopped:
            self._report("batch_done", bom_ok, total_bom)
            self.busy = False; return

        # === Phase 2: 发布工艺 ===
        self._report("log", "========== 阶段2: 发布工艺 ({0}条) ==========".format(total_proc))
        proc_ok = 0
        for idx, code in enumerate(codes):
            if self.stopped:
                self._report("log", f"用户停止, 工艺已完成 {idx}/{total_proc}"); break
            is_last = (idx == total_proc - 1)
            self._report("log", f"--- 工艺 [{idx+1}/{total_proc}]: {code} (is_last={is_last}) ---")
            def pc2(current, step_total, desc):
                if self.stopped: raise InterruptedError("用户停止")
                base_pct = total_bom / grand_total * 100
                pct = base_pct + (current / step_total) * 100 / grand_total * total_proc if step_total > 0 else base_pct
                self._report("progress", pct, f"工艺[{idx+1}/{total_proc}]({current}/{step_total}) {desc}")
                self._report("log", f"  [{current}/{step_total}] {desc}")
            try:
                ok, msg = publish_process(self.automation, pc2, {"process_id": code, "is_last": is_last})
                if ok: proc_ok += 1
                self._report("log", f"  {'OK' if ok else 'FAIL'}: {msg}")
            except InterruptedError: break
            except Exception as e: self._report("log", f"  异常: {e}")
        self._report("log", f"工艺完成: {proc_ok}/{total_proc} 成功")

        self._report("sequential_done", bom_ok, total_bom, proc_ok, total_proc)
        self.busy = False

    def _do_close(self):
        """关闭浏览器"""
        try:
            if self.automation:
                self.automation.close()
        except Exception:
            pass
        self.browser_started = False

    # ---- 报告结果到 GUI 线程 ----

    def _report(self, event_type, *args):
        """通过 gui_callback 将结果发送到 GUI 主线程"""
        self.gui_callback(event_type, *args)


# ============================================================
#  GUI 主界面
# ============================================================

class WorkerApp:
    """生产操作助手 - 主界面"""

    def __init__(self, root):
        self.root = root
        self.root.title("生产操作助手")
        self.root.geometry("800x680")
        self.root.resizable(True, True)
        self.root.minsize(600, 500)

        self.config_path = "config.json"
        self.browser_started = False
        self.is_running = False

        # 创建自动化工作线程（所有 Playwright 操作都在这个线程中）
        self.worker = AutomationWorker(self.config_path, self._on_worker_event)

        self._center_window()
        self._setup_style()
        self._build_ui()

        self.root.protocol("WM_DELETE_WINDOW", self._on_closing)

    # ==================== Worker 事件回调（在主线程执行） ====================

    def _on_worker_event(self, event_type, *args):
        """来自 AutomationWorker 的回调，在 GUI 主线程中执行"""
        if event_type == "status":
            self._update_status(args[0])

        elif event_type == "log":
            self._log(args[0])

        elif event_type == "log_clear":
            self._clear_log()

        elif event_type == "progress":
            percent, text = args
            self.progress_var.set(percent)
            self.lbl_progress.configure(text=text)

        elif event_type == "progress_clear":
            self.progress_var.set(0)

        elif event_type == "error":
            msg = args[0]
            self._update_status(msg, error=True)
            self._log(f"ERROR: {msg}")
            messagebox.showerror("错误", msg)

        elif event_type == "success":
            messagebox.showinfo("成功", args[0])

        elif event_type == "browser_done":
            ok = args[0]
            self.browser_started = ok
            if ok:
                self.btn_browser.configure(text="已连接", state="disabled")
                self._set_buttons_state("normal")
                self.lbl_browser_status.configure(text="状态：已连接 - 可以开始操作")
                self._update_status("就绪，请选择要执行的操作")
            else:
                self.btn_browser.configure(
                    text="启动浏览器并登录", state="normal"
                )
                self._set_buttons_state("disabled")
                self.lbl_browser_status.configure(text="状态：浏览器未启动")
            self.is_running = False

        elif event_type == "workflow_done":
            ok, msg = args
            self._on_operation_done()

        elif event_type == "batch_done":
            success, total = args
            self._on_operation_done()
            messagebox.showinfo("批量完成", f"批量发布完成：{success}/{total} 成功")

        elif event_type == "sequential_done":
            bom_ok, bom_total, proc_ok, proc_total = args
            self._on_operation_done()
            messagebox.showinfo(
                "全部完成",
                f"Excel导入执行完成：\n\n发布BOM: {bom_ok}/{bom_total} 成功\n发布工艺: {proc_ok}/{proc_total} 成功"
            )

    def _on_operation_done(self):
        self.is_running = False
        self.btn_stop.configure(state="disabled")
        if self.browser_started:
            self._set_buttons_state("normal")

    # ==================== 样式 ====================

    def _setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        self.root.option_add("*Font", ("Microsoft YaHei", 11))

        style.configure("Big.TButton", font=("Microsoft YaHei", 14, "bold"), padding=(20, 15))
        style.configure("Huge.TButton", font=("Microsoft YaHei", 16, "bold"), padding=(30, 20))
        style.configure("Title.TLabel", font=("Microsoft YaHei", 20, "bold"), foreground="#1a5276")
        style.configure("Status.TLabel", font=("Microsoft YaHei", 11), foreground="#555555")

    # ==================== 界面构建 ====================

    def _build_ui(self):
        # 标题
        title_frame = ttk.Frame(self.root, padding=(0, 15, 0, 10))
        title_frame.pack(fill="x")
        ttk.Label(title_frame, text="生产操作助手", style="Title.TLabel").pack()
        ttk.Label(title_frame, text="简单 · 可靠 · 一看就会",
                  font=("Microsoft YaHei", 9), foreground="#888").pack(pady=(3, 0))

        ttk.Separator(self.root, orient="horizontal").pack(fill="x", padx=30)

        # 浏览器按钮
        browser_frame = ttk.Frame(self.root, padding=(30, 15))
        browser_frame.pack(fill="x")

        self.btn_browser = ttk.Button(
            browser_frame, text="启动浏览器并登录",
            style="Huge.TButton", command=self._start_browser,
        )
        self.btn_browser.pack(fill="x", ipady=5)

        self.lbl_browser_status = ttk.Label(
            browser_frame, text="状态：浏览器未启动", style="Status.TLabel"
        )
        self.lbl_browser_status.pack(pady=(8, 0))

        ttk.Separator(self.root, orient="horizontal").pack(fill="x", padx=30, pady=5)

        # Excel 导入大按钮
        excel_frame = ttk.Frame(self.root, padding=(30, 5))
        excel_frame.pack(fill="x")
        self.btn_excel = ttk.Button(
            excel_frame, text="Excel导入并执行\n（先发布BOM → 后发布工艺）",
            style="Huge.TButton", command=self._on_excel_run,
        )
        self.btn_excel.pack(fill="x", ipady=5)

        # 操作按钮
        btn_frame = ttk.Frame(self.root, padding=(30, 10))
        btn_frame.pack(fill="both", expand=False)
        btn_frame.columnconfigure(0, weight=1)
        btn_frame.columnconfigure(1, weight=1)

        self.btn_publish_bom = ttk.Button(
            btn_frame, text="发布 BOM\n（物料清单）",
            style="Big.TButton", command=self._on_publish_bom,
        )
        self.btn_publish_bom.grid(row=0, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")

        self.btn_modify_process = ttk.Button(
            btn_frame, text="修改工艺\n（生产工序）",
            style="Big.TButton", command=self._on_modify_process,
        )
        self.btn_modify_process.grid(row=1, column=0, padx=10, pady=10, sticky="nsew")

        self.btn_publish_process = ttk.Button(
            btn_frame, text="发布工艺\n（生产工序）",
            style="Big.TButton", command=self._on_publish_process,
        )
        self.btn_publish_process.grid(row=1, column=1, padx=10, pady=10, sticky="nsew")

        # 进度条
        progress_frame = ttk.Frame(self.root, padding=(30, 5))
        progress_frame.pack(fill="x")
        self.progress_var = tk.DoubleVar(value=0)
        self.progress_bar = ttk.Progressbar(
            progress_frame, variable=self.progress_var, maximum=100, mode="determinate"
        )
        self.progress_bar.pack(fill="x")
        self.lbl_progress = ttk.Label(progress_frame, text="", style="Status.TLabel")
        self.lbl_progress.pack(pady=(3, 0))

        # 日志
        log_frame = ttk.Frame(self.root, padding=(30, 10))
        log_frame.pack(fill="both", expand=True)
        ttk.Label(log_frame, text="操作日志：", font=("Microsoft YaHei", 10, "bold")).pack(anchor="w")

        log_text_frame = ttk.Frame(log_frame)
        log_text_frame.pack(fill="both", expand=True, pady=(5, 0))

        self.log_text = tk.Text(
            log_text_frame, height=8, font=("Consolas", 10),
            wrap="word", state="disabled", bg="#f8f9fa", fg="#333333",
        )
        self.log_text.pack(side="left", fill="both", expand=True)

        scrollbar = ttk.Scrollbar(log_text_frame, command=self.log_text.yview)
        scrollbar.pack(side="right", fill="y")
        self.log_text.configure(yscrollcommand=scrollbar.set)

        # 底部
        bottom_frame = ttk.Frame(self.root, padding=(30, 10))
        bottom_frame.pack(fill="x")
        ttk.Button(bottom_frame, text="设置", command=self._open_settings).pack(side="left")

        self.btn_stop = ttk.Button(
            bottom_frame, text="停止操作", command=self._on_stop, state="disabled"
        )
        self.btn_stop.pack(side="left", padx=(10, 0))

        ttk.Button(bottom_frame, text="关闭程序", command=self._on_closing).pack(side="right")

        self._set_buttons_state("disabled")

    # ==================== 按钮操作 ====================

    def _set_buttons_state(self, state):
        for btn in [self.btn_excel, self.btn_publish_bom,
                     self.btn_modify_process, self.btn_publish_process]:
            btn.configure(state=state)

    def _start_browser(self):
        if self.is_running:
            return
        self.is_running = True
        self.btn_browser.configure(state="disabled")
        self._set_buttons_state("disabled")
        self.worker.start_browser()  # 发送到自动化线程

    def _on_publish_bom(self):
        if not self._check_ready():
            return
        data = self._show_input_dialog(
            title="发布 BOM — 支持批量（每行一个代码）",
            fields=[
                ("物料代码", "material_code", "多个代码请换行输入，每行一个"),
            ],
            multiline_first=True,
        )
        if data is None:
            return
        code_text = data.get("material_code", "")
        codes = [c.strip() for c in code_text.replace(",", "\n").split("\n") if c.strip()]
        if not codes:
            messagebox.showwarning("提示", "请输入至少一个物料代码")
            return
        if len(codes) == 1:
            self._start_workflow("发布BOM", "publish_bom", {"material_code": codes[0]})
        else:
            self._start_batch("发布BOM(批量)", "publish_bom", codes)

    def _on_modify_process(self):
        if not self._check_ready():
            return
        data = self._show_input_dialog(
            title="修改工艺（生产工序）",
            fields=[
                ("产品编号", "product_code", "请输入产品编号"),
                ("工序名称", "process_name", "要修改的工序名称"),
                ("参数值", "param_value", "请输入新的参数值"),
            ],
        )
        if data is None:
            return
        self._start_workflow("修改工艺", "modify_process", data)

    def _on_publish_process(self):
        if not self._check_ready():
            return
        data = self._show_input_dialog(
            title="发布工艺 — 支持批量（每行一个编号）",
            fields=[
                ("工艺编号", "process_id", "多个编号请换行输入，每行一个"),
            ],
            multiline_first=True,
        )
        if data is None:
            return
        code_text = data.get("process_id", "")
        codes = [c.strip() for c in code_text.replace(",", "\n").split("\n") if c.strip()]
        if not codes:
            messagebox.showwarning("提示", "请输入至少一个工艺编号")
            return
        if len(codes) == 1:
            self._start_workflow("发布工艺", "publish_process", {"process_id": codes[0], "is_last": True})
        else:
            # 批量: 前N-1条 is_last=False, 最后一条 is_last=True
            self._start_batch_process(codes)

    def _start_workflow(self, name, workflow_type, data):
        self.is_running = True
        self._set_buttons_state("disabled")
        self.btn_stop.configure(state="normal")
        self.worker.stopped = False
        self.worker.run_workflow(workflow_type, data)

    def _start_batch_process(self, codes):
        """批量发布工艺：前N-1条 is_last=False, 最后一条 is_last=True"""
        self.is_running = True
        self._set_buttons_state("disabled")
        self.btn_stop.configure(state="normal")
        self.worker.stopped = False
        # 将 codes 转为带 is_last 标记的数据列表
        batch_data = []
        for i, code in enumerate(codes):
            batch_data.append({
                "process_id": code,
                "is_last": (i == len(codes) - 1)
            })
        self.worker.run_workflow_batch_with_data("publish_process", batch_data)

    def _start_batch(self, name, workflow_type, codes):
        self.is_running = True
        self._set_buttons_state("disabled")
        self.btn_stop.configure(state="normal")
        self.worker.stopped = False
        self.worker.run_workflow_batch(workflow_type, codes)

    def _on_excel_run(self):
        if not self._check_ready():
            return
        path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xltx")]
        )
        if not path:
            return
        try:
            from openpyxl import load_workbook
            wb = load_workbook(path, data_only=True, read_only=True)
            ws = wb.active
            codes = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row and row[0] is not None:
                    v = str(row[0]).strip()
                    if v:
                        codes.append(v)
            wb.close()
            if not codes:
                messagebox.showwarning("提示", "Excel未读取到有效代码")
                return
            msg = f"已读取 {len(codes)} 条代码，将依次执行：\n1. 发布BOM\n2. 发布工艺\n\n是否继续？"
            if not messagebox.askyesno("确认执行", msg):
                return
            self._start_sequential(codes)
        except Exception as e:
            messagebox.showerror("导入失败", str(e))

    def _start_sequential(self, codes):
        self.is_running = True
        self._set_buttons_state("disabled")
        self.btn_stop.configure(state="normal")
        self.worker.stopped = False
        self.worker.run_sequential("publish_bom", "publish_process", codes)

    def _on_stop(self):
        if self.is_running:
            self.worker.stop()
            self._log("正在停止...")
            self.btn_stop.configure(state="disabled")

    def _check_ready(self):
        if not self.browser_started:
            messagebox.showwarning("提示", "请先点击上方「启动浏览器并登录」按钮。")
            return False
        if self.is_running:
            messagebox.showwarning("提示", "当前有操作正在执行，请等待完成。")
            return False
        return True

    # ==================== 输入对话框 ====================

    def _show_input_dialog(self, title, fields, multiline_first=False):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        h = 420 if multiline_first else 380
        dialog.geometry(f"460x{h}")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 460) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - h) // 2
        dialog.geometry(f"+{x}+{y}")

        ttk.Label(dialog, text=title, font=("Microsoft YaHei", 14, "bold")).pack(pady=(20, 10))

        entries = {}
        for idx, (label, key, hint) in enumerate(fields):
            frame = ttk.Frame(dialog, padding=(30, 5))
            frame.pack(fill="x")
            ttk.Label(frame, text=f"{label}：", font=("Microsoft YaHei", 11)).pack(anchor="w")

            var = tk.StringVar()
            if multiline_first and idx == 0:
                entry = tk.Text(frame, font=("Microsoft YaHei", 11), width=42, height=5)
                entry.pack(fill="x", pady=(2, 0))
                entries[key] = entry

                def _导入excel(txt_widget=entry):
                    path = filedialog.askopenfilename(
                        title="选择Excel文件",
                        filetypes=[("Excel", "*.xlsx *.xlsm *.xltx")]
                    )
                    if not path:
                        return
                    try:
                        from openpyxl import load_workbook
                        wb = load_workbook(path, data_only=True, read_only=True)
                        ws = wb.active
                        codes = []
                        for row in ws.iter_rows(min_row=2, values_only=True):
                            if row and row[0] is not None:
                                v = str(row[0]).strip()
                                if v:
                                    codes.append(v)
                        wb.close()
                        txt_widget.delete("1.0", "end")
                        txt_widget.insert("1.0", "\n".join(codes))
                        messagebox.showinfo("导入成功", f"已导入 {len(codes)} 条代码", parent=dialog)
                    except Exception as e:
                        messagebox.showerror("导入失败", str(e), parent=dialog)

                ttk.Button(
                    frame, text="从Excel导入",
                    command=_导入excel
                ).pack(anchor="w", pady=(3, 0))
            else:
                entry = ttk.Entry(frame, textvariable=var, font=("Microsoft YaHei", 11), width=40)
                entry.pack(fill="x", pady=(2, 0))
                entries[key] = var

            if hint:
                ttk.Label(frame, text=f"  {hint}",
                          font=("Microsoft YaHei", 8), foreground="#999").pack(anchor="w")

        result = {"data": None}

        def on_confirm():
            data = {}
            for key, val in entries.items():
                if isinstance(val, tk.Text):
                    data[key] = val.get("1.0", "end-1c").strip()
                else:
                    data[key] = val.get().strip()
            first_key = fields[0][1]
            first_val = data.get(first_key, "")
            if not first_val:
                messagebox.showwarning("提示", f"请填写「{fields[0][0]}」", parent=dialog)
                return
            result["data"] = data
            dialog.destroy()

        btn_frame = ttk.Frame(dialog, padding=(30, 15))
        btn_frame.pack(fill="x")
        ttk.Button(btn_frame, text="确认执行", style="Big.TButton",
                   command=on_confirm).pack(side="left", padx=(40, 10))
        ttk.Button(btn_frame, text="取消",
                   command=dialog.destroy).pack(side="right", padx=(10, 40))

        self.root.wait_window(dialog)
        return result["data"]

    # ==================== GUI 辅助方法 ====================

    def _update_progress(self, percent, text):
        self.progress_var.set(percent)
        self.lbl_progress.configure(text=text)

    def _update_status(self, text, error=False):
        if error:
            self.lbl_progress.configure(text=text, foreground="#e74c3c")
        else:
            self.lbl_progress.configure(text=text, foreground="#555555")

    def _log(self, message):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", message + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _clear_log(self):
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def _open_settings(self):
        dialog = tk.Toplevel(self.root)
        dialog.title("设置")
        dialog.geometry("500x350")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 500) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 350) // 2
        dialog.geometry(f"+{x}+{y}")

        ttk.Label(dialog, text="系统设置",
                  font=("Microsoft YaHei", 14, "bold")).pack(pady=(20, 10))
        ttk.Label(dialog, text="修改后需要重新启动浏览器才能生效",
                  font=("Microsoft YaHei", 9), foreground="#888").pack()

        try:
            with open(self.config_path, "r", encoding="utf-8") as f:
                config = json.load(f)
        except Exception:
            config = {}

        settings = config.get("系统设置", {})
        fields = [
            ("系统网址", "system_url", settings.get("system_url", "")),
            ("工号", "username", settings.get("username", "")),
            ("密码", "password", settings.get("password", "")),
        ]

        entries = {}
        for label, key, value in fields:
            frame = ttk.Frame(dialog, padding=(30, 5))
            frame.pack(fill="x")
            ttk.Label(frame, text=f"{label}：", font=("Microsoft YaHei", 11)).pack(anchor="w")
            var = tk.StringVar(value=value)
            show_char = "*" if key == "password" else ""
            entry = ttk.Entry(frame, textvariable=var, font=("Microsoft YaHei", 11),
                              width=50, show=show_char)
            entry.pack(fill="x", pady=(2, 0))
            entries[key] = var

        def save_config():
            config["系统设置"]["system_url"] = entries["system_url"].get().strip()
            config["系统设置"]["username"] = entries["username"].get().strip()
            config["系统设置"]["password"] = entries["password"].get().strip()
            try:
                with open(self.config_path, "w", encoding="utf-8") as f:
                    json.dump(config, f, ensure_ascii=False, indent=4)
                messagebox.showinfo("成功", "配置已保存！\n\n下次启动浏览器时将使用新配置。", parent=dialog)
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("失败", f"保存配置失败：{e}", parent=dialog)

        btn_frame = ttk.Frame(dialog, padding=(30, 15))
        btn_frame.pack(fill="x", side="bottom")
        ttk.Button(btn_frame, text="保存配置", style="Big.TButton",
                   command=save_config).pack(side="left", padx=(60, 10))
        ttk.Button(btn_frame, text="取消",
                   command=dialog.destroy).pack(side="right", padx=(10, 60))

        self.root.wait_window(dialog)

    def _center_window(self):
        self.root.update_idletasks()
        w, h = 800, 680
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _on_closing(self):
        if self.is_running:
            if not messagebox.askyesno("确认", "操作正在进行中，确定要退出吗？"):
                return
        self.worker.close()
        self.root.destroy()
