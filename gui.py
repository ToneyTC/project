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
from tkinter import ttk, messagebox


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
        self.gui_callback = gui_callback  # 用于回传结果到 GUI 线程
        self.automation = None
        self.browser_started = False
        self.busy = False
        self.queue = queue.Queue()
        self.thread = threading.Thread(target=self._run, daemon=True)
        self.thread.start()

    # ---- 对外接口：发送命令到队列 ----

    def start_browser(self):
        """命令：启动浏览器并登录"""
        self._enqueue("start_browser")

    def run_workflow(self, workflow_type, data):
        """命令：执行工作流"""
        self._enqueue("run_workflow", workflow_type=workflow_type, data=data)

    def close(self):
        """命令：关闭浏览器"""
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
            self.is_running = False
            if self.browser_started:
                self._set_buttons_state("normal")
            if ok:
                self._update_status("操作完成")
            else:
                self._update_status("操作失败，请查看日志", error=True)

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

        # 操作按钮 2x2
        btn_frame = ttk.Frame(self.root, padding=(30, 10))
        btn_frame.pack(fill="both", expand=False)
        btn_frame.columnconfigure(0, weight=1)
        btn_frame.columnconfigure(1, weight=1)

        self.btn_modify_bom = ttk.Button(
            btn_frame, text="修改 BOM\n（物料清单）",
            style="Big.TButton", command=self._on_modify_bom,
        )
        self.btn_modify_bom.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")

        self.btn_publish_bom = ttk.Button(
            btn_frame, text="发布 BOM\n（物料清单）",
            style="Big.TButton", command=self._on_publish_bom,
        )
        self.btn_publish_bom.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")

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
        ttk.Button(bottom_frame, text="关闭程序", command=self._on_closing).pack(side="right")

        self._set_buttons_state("disabled")

    # ==================== 按钮操作 ====================

    def _set_buttons_state(self, state):
        for btn in [self.btn_modify_bom, self.btn_publish_bom,
                     self.btn_modify_process, self.btn_publish_process]:
            btn.configure(state=state)

    def _start_browser(self):
        if self.is_running:
            return
        self.is_running = True
        self.btn_browser.configure(state="disabled")
        self._set_buttons_state("disabled")
        self.worker.start_browser()  # 发送到自动化线程

    def _on_modify_bom(self):
        if not self._check_ready():
            return
        data = self._show_input_dialog(
            title="修改 BOM（物料清单）",
            fields=[
                ("物料代码", "material_code", "请输入要修改的物料代码（必填）"),
                ("新物料简称", "new_short_name", "不修改请留空"),
                ("新规格", "new_spec", "不修改请留空"),
                ("新单位", "new_unit", "不修改请留空"),
                ("新单价", "new_price", "不修改请留空"),
                ("新描述", "new_description", "不修改请留空"),
            ],
        )
        if data is None:
            return
        self._start_workflow("修改BOM", "modify_bom", data)

    def _on_publish_bom(self):
        if not self._check_ready():
            return
        data = self._show_input_dialog(
            title="发布 BOM — 待发布物料处理",
            fields=[
                ("物料代码", "material_code", "请输入要发布的产品物料代码（必填）"),
            ],
        )
        if data is None:
            return
        self._start_workflow("发布BOM", "publish_bom", data)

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
            title="发布工艺（生产工序）",
            fields=[
                ("工艺编号", "process_id", "请输入要发布的工艺编号"),
            ],
        )
        if data is None:
            return
        self._start_workflow("发布工艺", "publish_process", data)

    def _start_workflow(self, name, workflow_type, data):
        self.is_running = True
        self._set_buttons_state("disabled")
        self.worker.run_workflow(workflow_type, data)

    def _check_ready(self):
        if not self.browser_started:
            messagebox.showwarning("提示", "请先点击上方「启动浏览器并登录」按钮。")
            return False
        if self.is_running:
            messagebox.showwarning("提示", "当前有操作正在执行，请等待完成。")
            return False
        return True

    # ==================== 输入对话框 ====================

    def _show_input_dialog(self, title, fields):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("460x380")
        dialog.resizable(False, False)
        dialog.transient(self.root)
        dialog.grab_set()

        dialog.update_idletasks()
        x = self.root.winfo_x() + (self.root.winfo_width() - 460) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 380) // 2
        dialog.geometry(f"+{x}+{y}")

        ttk.Label(dialog, text=title, font=("Microsoft YaHei", 14, "bold")).pack(pady=(20, 10))

        entries = {}
        for label, key, hint in fields:
            frame = ttk.Frame(dialog, padding=(30, 5))
            frame.pack(fill="x")
            ttk.Label(frame, text=f"{label}：", font=("Microsoft YaHei", 11)).pack(anchor="w")

            var = tk.StringVar()
            entry = ttk.Entry(frame, textvariable=var, font=("Microsoft YaHei", 11), width=40)
            entry.pack(fill="x", pady=(2, 0))

            if hint:
                ttk.Label(frame, text=f"  {hint}",
                          font=("Microsoft YaHei", 8), foreground="#999").pack(anchor="w")
            entries[key] = var

        result = {"data": None}

        def on_confirm():
            data = {}
            for key, var in entries.items():
                data[key] = var.get().strip()
            first_key = fields[0][1]
            if not data.get(first_key):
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
