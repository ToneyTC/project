"""
浏览器自动化模块
基于 Playwright 封装，提供简单的浏览器操作方法
工人不需要懂技术，所有方法都有中文错误提示
"""

import os
import json
from datetime import datetime
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout


class WebAutomation:
    """网页自动化操作类，封装了所有浏览器操作"""

    def __init__(self, config_path="config.json"):
        """初始化，读取配置文件"""
        self.config_path = config_path
        self.config = self._load_config()
        self.playwright = None
        self.browser = None
        self.page = None
        self.screenshot_dir = "screenshots"

    def _load_config(self):
        """加载配置文件"""
        with open(self.config_path, "r", encoding="utf-8") as f:
            return json.load(f)

    def _ensure_screenshot_dir(self):
        """确保截图目录存在"""
        if not os.path.exists(self.screenshot_dir):
            os.makedirs(self.screenshot_dir)

    # ==================== 浏览器控制 ====================

    def start_browser(self):
        """启动浏览器（工人可以看到浏览器窗口）"""
        try:
            self.playwright = sync_playwright().start()
            self.browser = self.playwright.chromium.launch(
                headless=False,  # 显示浏览器窗口，让工人能看到操作过程
                slow_mo=300,     # 每个操作间隔300毫秒，让工人能看清
            )
            self.page = self.browser.new_page()
            self.page.set_viewport_size({"width": 1366, "height": 768})
            return True, "浏览器启动成功"
        except Exception as e:
            return False, f"浏览器启动失败：{str(e)}\n请确认已安装 Playwright：pip install playwright && playwright install chromium"

    def close(self):
        """关闭浏览器"""
        try:
            if self.browser:
                self.browser.close()
            if self.playwright:
                self.playwright.stop()
            return True, "浏览器已关闭"
        except Exception:
            return True, "浏览器已关闭"

    # ==================== 页面导航 ====================

    def go_to(self, url):
        """跳转到指定网址"""
        try:
            self.page.goto(url, wait_until="networkidle", timeout=30000)
            return True, f"已打开：{url}"
        except PlaywrightTimeout:
            return False, f"页面加载超时（30秒），请检查网址是否正确：{url}"
        except Exception as e:
            return False, f"无法打开页面：{str(e)}"

    def login(self, login_url=None, username=None, password=None):
        """
        自动登录系统（针对 Vue.js + Element UI 优化）
        如果未传参数，则从 config.json 读取
        """
        selectors = self.config.get("页面选择器说明", {}).get("登录页", {})

        # 使用传入的参数或配置文件中的值
        url = login_url or self.config.get("系统设置", {}).get("system_url", "")
        user = username or self.config.get("系统设置", {}).get("username", "")
        pwd = password or self.config.get("系统设置", {}).get("password", "")

        if not url:
            return False, "未配置系统网址，请先修改 config.json"

        if not user:
            return False, "未配置工号，请先在 config.json 中填写 username 或点击设置按钮"

        # 步骤1: 打开登录页（SPA会自动跳转到登录页）
        ok, msg = self.go_to(url)
        if not ok:
            return False, msg

        # 等待 Element UI 渲染完成
        self.page.wait_for_timeout(2000)

        # 检查是否已经在登录页（SPA 路由守卫会自动跳转）
        current_url = self.page.url
        if "login" not in current_url:
            # 已经登录了，直接返回
            return True, "已登录（会话未过期）"

        # 步骤2: 填写用户名
        user_selector = selectors.get("用户名输入框", "input[placeholder*='用户名']")
        ok, msg = self.fill_input(user_selector, user)
        if not ok:
            return False, f"填写用户名失败：{msg}\n请检查选择器配置：{user_selector}"

        # 步骤3: 填写密码
        pwd_selector = selectors.get("密码输入框", "input[placeholder*='密码']")
        ok, msg = self.fill_input(pwd_selector, pwd)
        if not ok:
            return False, f"填写密码失败：{msg}\n请检查选择器配置：{pwd_selector}"

        # 步骤4: 点击登录按钮
        login_btn = selectors.get("登录按钮", "button.submit-button")
        ok, msg = self.click(login_btn)
        if not ok:
            # 备用方案：用文字查找登录按钮
            ok, msg = self.click_text("登录")
            if not ok:
                return False, f"点击登录按钮失败：{msg}\n请检查选择器配置：{login_btn}"

        # 步骤5: 等待登录完成（SPA 页面跳转）
        self.page.wait_for_timeout(3000)

        # 步骤6: 验证登录是否成功（检查是否跳转到了主页）
        current_url = self.page.url
        if "login" in current_url:
            # 还在登录页，可能密码错误
            # 检查是否有错误提示
            error_msgs = self.page.query_selector_all(".el-message--error, .el-message-error, .error-msg, .login-error")
            if error_msgs:
                error_text = ", ".join([el.inner_text() for el in error_msgs if el.inner_text().strip()])
                return False, f"登录失败：{error_text}"
            return False, "登录失败：用户名或密码错误，或账号被锁定"

        return True, "登录成功！已进入系统主页"

    # ==================== 页面操作 ====================

    def fill_input(self, selector, value):
        """填写输入框"""
        try:
            self.page.wait_for_selector(selector, timeout=10000)
            self.page.fill(selector, str(value))
            return True, f"已填写：{selector}"
        except PlaywrightTimeout:
            self._screenshot("找不到输入框")
            return False, f"找不到输入框 [{selector}]，请确认网页已加载完成"
        except Exception as e:
            self._screenshot("填写失败")
            return False, f"填写失败 [{selector}]：{str(e)}"

    def click(self, selector):
        """点击按钮/链接"""
        try:
            self.page.wait_for_selector(selector, timeout=10000)
            self.page.click(selector)
            return True, f"已点击：{selector}"
        except PlaywrightTimeout:
            self._screenshot("找不到按钮")
            return False, f"找不到按钮 [{selector}]，请确认网页已加载完成"
        except Exception as e:
            self._screenshot("点击失败")
            return False, f"点击失败 [{selector}]：{str(e)}"

    def select_option(self, selector, value):
        """选择下拉框选项"""
        try:
            self.page.wait_for_selector(selector, timeout=10000)
            self.page.select_option(selector, value)
            return True, f"已选择：{value}"
        except PlaywrightTimeout:
            return False, f"找不到下拉框 [{selector}]"
        except Exception as e:
            return False, f"选择失败 [{selector}]：{str(e)}"

    def get_text(self, selector):
        """获取页面文字内容"""
        try:
            self.page.wait_for_selector(selector, timeout=5000)
            text = self.page.inner_text(selector)
            return True, text
        except PlaywrightTimeout:
            return False, f"找不到元素 [{selector}]"
        except Exception as e:
            return False, str(e)

    def wait_for(self, selector, timeout=15):
        """等待某个元素出现"""
        try:
            self.page.wait_for_selector(selector, timeout=timeout * 1000)
            return True, f"元素已出现：{selector}"
        except PlaywrightTimeout:
            return False, f"等待超时（{timeout}秒），元素未出现：{selector}"
        except Exception as e:
            return False, str(e)

    def wait_seconds(self, seconds):
        """等待指定秒数"""
        self.page.wait_for_timeout(seconds * 1000)
        return True, f"已等待 {seconds} 秒"

    def check_exists(self, selector):
        """检查某个元素是否存在"""
        try:
            self.page.wait_for_selector(selector, timeout=3000)
            return True
        except Exception:
            return False

    # ==================== Element UI 专用方法 ====================

    def click_text(self, text, tag="button"):
        """
        根据文字内容点击元素（Element UI 按钮常用）
        例如：click_text("保存") 会点击显示文字为"保存"的按钮
        """
        try:
            selector = f"{tag}:has-text('{text}')"
            self.page.wait_for_selector(selector, timeout=10000)
            self.page.click(selector)
            return True, f"已点击：{text}"
        except PlaywrightTimeout:
            return False, f"找不到文字为「{text}」的按钮"
        except Exception as e:
            return False, f"点击「{text}」失败：{str(e)}"

    def el_select(self, form_label, option_text):
        """
        操作 Element UI 的下拉选择框（el-select）

        用法：
            el_select("工序名称", "切割")
            → 找到标签为"工序名称"的下拉框，选择"切割"

        参数:
            form_label: 表单项的标签文字（如"工序名称"）
            option_text: 要选择的选项文字（如"切割"）
        """
        try:
            # Element UI 的 el-select 结构：
            # <div class="el-form-item">
            #   <label>工序名称</label>
            #   <div class="el-select">
            #     <input class="el-input__inner" placeholder="请选择">
            #   </div>
            # </div>

            # 方法1: 通过 form-label 找到表单项，再点开下拉框
            label_selector = f".el-form-item:has-text('{form_label}') .el-select"
            if self.page.query_selector(label_selector):
                self.page.click(label_selector)
                self.page.wait_for_timeout(500)

                # 在下拉菜单中点击选项
                option_selector = f".el-select-dropdown:not(.is-hidden) .el-select-dropdown__item:has-text('{option_text}')"
                self.page.wait_for_selector(option_selector, timeout=5000)
                self.page.click(option_selector)
                self.page.wait_for_timeout(300)
                return True, f"已选择 [{form_label}] → {option_text}"

            # 方法2: 直接用 placeholder 找 el-select
            input_selector = f"input[placeholder*='{form_label}']"
            if self.page.query_selector(input_selector):
                # 点击触发下拉
                parent_select = self.page.query_selector(f"{input_selector} >> xpath=ancestor::div[contains(@class, 'el-select')]")
                if parent_select:
                    parent_select.click()
                else:
                    self.page.click(input_selector)
                self.page.wait_for_timeout(500)

                option_selector = f".el-select-dropdown:not(.is-hidden) .el-select-dropdown__item:has-text('{option_text}')"
                self.page.wait_for_selector(option_selector, timeout=5000)
                self.page.click(option_selector)
                self.page.wait_for_timeout(300)
                return True, f"已选择 [{form_label}] → {option_text}"

            return False, f"找不到表单项「{form_label}」的下拉框"

        except PlaywrightTimeout:
            return False, f"选择「{form_label} → {option_text}」超时，请检查选项是否存在"
        except Exception as e:
            return False, f"选择「{form_label} → {option_text}」失败：{str(e)}"

    def el_dialog_confirm(self):
        """
        确认 Element UI 的弹窗对话框（点击"确定"按钮）
        """
        try:
            # Element UI 对话框通常有 .el-dialog 或 .el-message-box
            dialog = self.page.query_selector(".el-dialog__wrapper:not([style*='display: none']), .el-message-box__wrapper:not([style*='display: none'])")
            if dialog:
                confirm_btn = dialog.query_selector("button:has-text('确定'), button:has-text('确认'), button.el-button--primary")
                if confirm_btn:
                    confirm_btn.click()
                    self.page.wait_for_timeout(500)
                    return True, "已确认弹窗"
            return False, "找不到确认弹窗"
        except Exception as e:
            return False, f"确认弹窗失败：{str(e)}"

    def click_tab(self, tab_name):
        """
        点击 Element UI 的标签页（el-tabs）
        例如：click_tab("待发布") 会点击名为"待发布"的标签

        参数:
            tab_name: 标签页名称
        """
        try:
            # Element UI tabs
            selector = f".el-tabs__item:has-text('{tab_name}')"
            self.page.wait_for_selector(selector, timeout=10000)
            self.page.click(selector)
            self.page.wait_for_timeout(1000)
            return True, f"已切换到「{tab_name}」标签"
        except PlaywrightTimeout:
            return False, f"找不到标签「{tab_name}」"
        except Exception as e:
            return False, f"切换标签失败：{str(e)}"

    def check_checkbox_in_row(self, row):
        """
        勾选表格行中的 Element UI 复选框
        真实结构: td[1] > div > label.el-checkbox > span.el-checkbox__input > span.el-checkbox__inner
        """
        try:
            # 方式1: 点 label 标签（Element UI checkbox 最外层）
            label = row.query_selector("td label.el-checkbox, td .el-checkbox")
            if label:
                label.click()
                self.page.wait_for_timeout(150)
                return True

            # 方式2: 通过 XPath 找到 label 内的 span > span
            inner_span = row.query_selector("td .el-checkbox__inner")
            if inner_span:
                inner_span.click()
                self.page.wait_for_timeout(150)
                return True

            # 方式3: 点第一个 td 里的任何可点击元素
            first_td = row.query_selector("td:first-child")
            if first_td:
                first_td.click()
                self.page.wait_for_timeout(150)
                return True

            return False
        except Exception:
            return False

    def click_checkboxes_in_table(self, skip_semi_finished=True):
        """
        用 JS scrollIntoView + click 逐行勾选，无视视口限制
        """
        try:
            result = self.page.evaluate("""
                (function(skipSemi) {
                    var rows = document.querySelectorAll(
                        'table tbody tr, .el-table__body-wrapper tbody tr'
                    );
                    var checked = 0;
                    var skipped = 0;

                    for (var i = 0; i < rows.length; i++) {
                        var text = rows[i].innerText || '';
                        if (text.trim().length < 5) continue;

                        if (skipSemi && (text.indexOf('半成品') >= 0 || text.indexOf('中间品') >= 0)) {
                            skipped++;
                            continue;
                        }

                        var inner = rows[i].querySelector('.el-checkbox__inner');
                        if (!inner) continue;

                        // 滚动到可见
                        inner.scrollIntoView({block: 'center', behavior: 'instant'});

                        // 原生 click
                        inner.click();

                        // 同时操作 hidden checkbox 确保 Vue 响应
                        var input = rows[i].querySelector('input[type=checkbox]');
                        if (input && !input.checked) {
                            input.click();
                        }

                        checked++;
                    }

                    return {checked: checked, skipped: skipped};
                })
            """, skip_semi_finished)

            checked = result.get("checked", 0)
            skipped = result.get("skipped", 0)

            self.page.wait_for_timeout(1000)

            if checked == 0:
                return False, f"未找到可勾选行(跳过{skipped}个半成品)"
            return True, f"已勾选 {checked} 个物料(跳过{skipped}个半成品)"

        except Exception as e:
            return False, f"勾选失败：{str(e)}"

    def force_click(self, selector):
        """
        强制点击（绕过 disabled 状态），使用 JS 直接触发 click 事件
        """
        try:
            el = self.page.wait_for_selector(selector, timeout=5000)
            # 移除 disabled 属性
            el.evaluate(
                "el => { el.removeAttribute('disabled'); el.classList.remove('is-disabled'); }"
            )
            self.page.wait_for_timeout(200)
            # JS 点击
            el.evaluate("el => el.click()")
            return True, f"已强制点击：{selector}"
        except PlaywrightTimeout:
            return False, f"找不到元素 [{selector}]"
        except Exception as e:
            return False, f"强制点击失败 [{selector}]：{str(e)}"

    def get_el_table_data(self, selector=".el-table"):
        """
        获取 Element UI 表格的数据
        返回所有可见行文本的列表
        """
        try:
            self.page.wait_for_selector(selector, timeout=5000)
            rows = self.page.query_selector_all(f"{selector} .el-table__body-wrapper tbody tr")
            data = []
            for row in rows:
                cells = row.query_selector_all("td")
                row_data = [cell.inner_text().strip() for cell in cells]
                data.append(row_data)
            return True, data
        except PlaywrightTimeout:
            return False, f"找不到表格 [{selector}]"
        except Exception as e:
            return False, str(e)

    # ==================== 截图 ====================

    def _screenshot(self, reason=""):
        """内部截图方法，出错时自动调用"""
        self._ensure_screenshot_dir()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{self.screenshot_dir}/error_{timestamp}_{reason}.png"
        try:
            self.page.screenshot(path=filename, full_page=False)
        except Exception:
            pass

    def take_screenshot(self, name="screenshot"):
        """手动截图"""
        self._ensure_screenshot_dir()
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{self.screenshot_dir}/{name}_{timestamp}.png"
        try:
            self.page.screenshot(path=filename, full_page=False)
            return True, f"截图已保存：{filename}"
        except Exception as e:
            return False, f"截图失败：{str(e)}"

    # ==================== 状态查询 ====================

    @property
    def is_running(self):
        """浏览器是否在运行"""
        return self.browser is not None and self.page is not None

    def get_current_url(self):
        """获取当前页面网址"""
        if self.page:
            return self.page.url
        return "浏览器未启动"
