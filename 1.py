from playwright.sync_api import sync_playwright
import os
import re
import sys
import time

# PyInstaller 打包后设置浏览器路径
if getattr(sys, 'frozen', False):
    _browser_path = os.path.join(sys._MEIPASS, 'ms-playwright')
    os.environ['PLAYWRIGHT_BROWSERS_PATH'] = _browser_path


def _选择excel文件():
    path = input("请输入 Excel 路径（留空则尝试弹窗选择）：").strip().strip('"')
    if path:
        return path
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xltx *.xltm")],
        )
        root.destroy()
        return file_path
    except Exception:
        return ""


def _读取excel预览(file_path, max_rows=10):
    try:
        from openpyxl import load_workbook  # type: ignore
    except Exception as e:
        raise RuntimeError(f"未安装 openpyxl：{e}")

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")

    wb = load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v).strip() for v in row]
            if any(vals):
                rows.append(vals)
            if len(rows) >= max_rows:
                break
        return ws.title, rows
    finally:
        wb.close()


def _读取excel数字代码列表(file_path, code_col=1):
    try:
        from openpyxl import load_workbook  # type: ignore
    except Exception as e:
        raise RuntimeError(f"未安装 openpyxl：{e}")

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")

    wb = load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        codes = []
        idx = max(0, code_col - 1)
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or idx >= len(row):
                continue
            v = row[idx]
            if v is None:
                continue
            s = str(v).strip()
            if s.isdigit():
                codes.append(s)
        # 去重保序
        out = []
        seen = set()
        for c in codes:
            if c in seen:
                continue
            seen.add(c)
            out.append(c)
        return out
    finally:
        wb.close()


def _输入数字代码列表(prompt: str = ""):
    if not prompt:
        prompt = "请输入一个或多个代码（逗号/空格分隔，留空则改用 Excel）："
    raw = input(prompt).strip()
    if not raw:
        return []
    parts = [p.strip() for p in re.split(r"[\s,，;；]+", raw) if p.strip()]
    codes = []
    seen = set()
    for p in parts:
        if p in seen:
            continue
        seen.add(p)
        codes.append(p)
    return codes


def 更新计划(page):
    print("已选择：更新计划")
    print(page.title())

    manual_codes = _输入数字代码列表()
    if manual_codes:
        print(f"已使用手动输入代码：{manual_codes}")
        codes = manual_codes
    else:
        file_path = _选择excel文件()
        if not file_path:
            print("未选择 Excel 文件")
            return

        try:
            sheet_name, rows = _读取excel预览(file_path)
        except Exception as e:
            print(f"识别 Excel 失败：{e}")
            return

        print(f"已选择文件：{file_path}")
        print(f"工作表：{sheet_name}")
        if not rows:
            print("Excel 为空或没有可识别数据")
            return

        print("Excel 预览（前10行）：")
        for i, row in enumerate(rows, start=1):
            print(f"{i}: {row}")

        # 读取完整数字代码列表（默认第1列，第2行开始）
        try:
            codes = _读取excel数字代码列表(file_path, code_col=1)
        except Exception as e:
            print(f"读取 Excel 代码列表失败：{e}")
            return
        if not codes:
            print("⚠️ Excel 未读取到有效数字代码")
            return

    # 识别完成后：点击 生产管理 -> 工艺 -> 产品BOM
    page.click("b.quick-name:text('生产管理')", timeout=8000)
    page.click("span.title:text('工艺')", timeout=8000)
    page.click("div.child-menu-name:text('产品BOM')", timeout=8000)
    print("✅ 已进入：生产管理 -> 工艺 -> 产品BOM")
    # 进入 BOM 后先切换到「待发布」
    page.click("div.el-tabs__item:text('待发布')", timeout=8000)
    time.sleep(0.6)

    # 循环按 Excel 代码逐个查询：仅 1 行时若含半成品则查下一条，否则勾选并编辑
    bom_code_input = page.locator("input.el-input__inner[placeholder='请输入物料代码']").first

    def _行包含半成品或bcp(row):
        try:
            base = row.inner_text()
        except Exception:
            base = ""
        tips = ""
        try:
            tip_loc = row.locator(".tooltip-column-content")
            if tip_loc.count() > 0:
                tips = "\n".join([t.strip() for t in tip_loc.all_inner_texts() if t and t.strip()])
        except Exception:
            tips = ""
        txt = f"{base}\n{tips}"
        low = txt.lower()
        # 仅认物料代码后缀 _bcp 或产品类型「半成品」，避免整行含 bcp 子串误伤
        return ("半成品" in txt) or ("_bcp" in low)

    def _名称含半成品或bcp(name: str) -> bool:
        if not name:
            return False
        low = name.lower()
        return ("半成品" in name) or ("_bcp" in low)

    def _bom选择非半成品目标行(rows_loc):
        """与待发布编辑相同的选行规则，供编辑与发布共用。"""
        row_count = rows_loc.count()
        if row_count == 0:
            return None, None
        if row_count == 1:
            row = _首行row_按xpath() or rows_loc.first
            first_name = _首行物料名称_按xpath()
            if _名称含半成品或bcp(first_name) or _行包含半成品或bcp(row):
                return None, None
            return row, 0
        if row_count == 2:
            first_row = _首行row_按xpath() or rows_loc.nth(0)
            second_row = rows_loc.nth(1)
            first_name = _首行物料名称_按xpath()
            first_is_half = _名称含半成品或bcp(first_name) or _行包含半成品或bcp(first_row)
            row = second_row if first_is_half else first_row
            chosen_row_index = 1 if first_is_half else 0
            if _行包含半成品或bcp(row):
                return None, None
            return row, chosen_row_index
        for i in range(row_count):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                return r, i
        return None, None

    def _工艺管理选首条非半成品行(rows_loc):
        n = rows_loc.count()
        for i in range(n):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                return r, i
        return None, None

    def _首行物料名称_按xpath():
        """
        优先使用你提供的绝对 XPath 读取第1行第5列（物料名称）。
        """
        xp = "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[3]/table/tbody/tr[1]/td[5]/div/div/div"
        loc = page.locator(f"xpath={xp}")
        if loc.count() == 0:
            return ""
        try:
            return loc.first.inner_text().strip()
        except Exception:
            return ""

    def _首行row_按xpath():
        """
        使用你提供的绝对 XPath 定位第一行 tr。
        """
        xp = "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr[1]"
        loc = page.locator(f"xpath={xp}")
        return loc.first if loc.count() > 0 else None

    # 产品 BOM 列表：第 tr 行第 1 列勾选框内核（label/span/span），与 #container 下表格一致
    _BOM列表勾选内核_XPATH = (
        '//*[@id="container"]/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr[{n}]/td[1]/div/label/span/span'
    )

    def _按容器xpath点列表行勾选(n_tr_1based: int) -> bool:
        xp = _BOM列表勾选内核_XPATH.format(n=n_tr_1based)
        loc = page.locator(f"xpath={xp}")
        if loc.count() == 0:
            return False
        el = loc.first
        try:
            el.evaluate(
                "e => { e.scrollIntoView({ block: 'center', inline: 'nearest' }); e.click(); }"
            )
        except Exception:
            try:
                el.click(timeout=5000, force=True)
            except Exception:
                return False
        time.sleep(0.15)
        return True

    def _bom主表数据行():
        """
        仅主滚动表体的 tr。全页 `table.el-table__body tr` 会把左/右固定列各算一遍，1 条常显示为 3。
        """
        loc = page.locator(
            "#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"
        )
        if loc.count() > 0:
            return loc
        return page.locator("#container .el-table__body-wrapper").first.locator("tbody tr")

    def _等待bom主表查询稳定(max_wait_s=2.2):
        """
        点击「查询」后等待 BOM 主表稳定：有行尽快返回；无结果约 0.4~1s 内返回（替代固定 sleep + 35 次轮询）。
        """
        loading = page.locator("#container .el-loading-mask").first
        t0 = time.monotonic()
        saw_loading = False
        while time.monotonic() - t0 < max_wait_s:
            try:
                vis = loading.count() > 0 and loading.is_visible()
            except Exception:
                vis = False
            if vis:
                saw_loading = True
            elif saw_loading or (time.monotonic() - t0) >= 0.28:
                break
            time.sleep(0.05)
        rows_loc = _bom主表数据行()
        empty_streak = 0
        while time.monotonic() - t0 < max_wait_s:
            try:
                n = rows_loc.count()
            except Exception:
                break
            if n > 0:
                return rows_loc
            empty_streak += 1
            if empty_streak >= 2:
                return rows_loc
            time.sleep(0.07)
            rows_loc = _bom主表数据行()
        return rows_loc

    def _表格行滚入可视区(r):
        """el-table 常在 body-wrapper 内滚动，仅 scroll_into_view 易仍判为视口外。"""
        try:
            r.evaluate(
                """el => {
                let p = el;
                for (let i = 0; i < 12 && p; i++, p = p.parentElement) {
                  if (!p || !p.classList) continue;
                  if (p.classList.contains('el-table__body-wrapper')) {
                    const row = el.closest('tr');
                    if (row) {
                      const top = row.offsetTop - Math.max(0, (p.clientHeight - row.offsetHeight) / 2);
                      p.scrollTop = Math.max(0, top);
                    }
                    break;
                  }
                }
                el.scrollIntoView({ block: 'center', inline: 'nearest' });
            }"""
            )
        except Exception:
            try:
                r.scroll_into_view_if_needed(timeout=5000)
            except Exception:
                pass
        time.sleep(0.2)

    def _首列复选视觉上已勾选(first_cell) -> bool:
        """以 label.is-checked 为准；勿仅用原生 input.checked，否则易与 Element Plus 界面不同步却误判成功。"""
        try:
            return first_cell.locator("label.el-checkbox.is-checked").count() > 0
        except Exception:
            return False

    def _勾选表格行首列(row, list_row_index=None, use_bom_row_xpath=True) -> bool:
        """
        仅勾选表格行首列复选框（不点编辑）。
        list_row_index: 从 0 开始的行号；与 use_bom_row_xpath=True 时优先尝试 BOM 列表专用 XPath。
        工艺管理列表请传 use_bom_row_xpath=False，避免 XPath 点到别的表或无效节点。
        """
        _表格行滚入可视区(row)
        first_cell = row.locator("td").first
        selected = False

        if list_row_index is not None and use_bom_row_xpath:
            _按容器xpath点列表行勾选(list_row_index + 1)
            time.sleep(0.2)
            selected = _首列复选视觉上已勾选(first_cell)

        cb_input = first_cell.locator("input.el-checkbox__original").first
        cb_label = first_cell.locator("label.el-checkbox").first

        if not selected and cb_input.count() > 0:
            try:
                cb_input.evaluate(
                    """el => {
                    el.scrollIntoView({ block: 'center', inline: 'nearest' });
                    if (!el.checked) el.click();
                }"""
                )
                time.sleep(0.2)
                selected = _首列复选视觉上已勾选(first_cell)
            except Exception:
                selected = False

        if not selected and cb_label.count() > 0:
            try:
                cb_label.click(timeout=5000, force=True)
                selected = _首列复选视觉上已勾选(first_cell)
            except Exception:
                try:
                    cb_label.evaluate(
                        """el => {
                        el.scrollIntoView({ block: 'center', inline: 'nearest' });
                        el.click();
                    }"""
                    )
                    time.sleep(0.2)
                    selected = _首列复选视觉上已勾选(first_cell)
                except Exception:
                    selected = False

        if not selected:
            cb_inner = first_cell.locator("span.el-checkbox__inner").first
            if cb_inner.count() > 0:
                try:
                    cb_inner.click(timeout=5000, force=True)
                    selected = _首列复选视觉上已勾选(first_cell)
                except Exception:
                    try:
                        cb_inner.evaluate("el => { el.scrollIntoView({block:'center'}); el.click(); }")
                        time.sleep(0.2)
                        selected = _首列复选视觉上已勾选(first_cell)
                    except Exception:
                        pass

        if not selected and cb_input.count() > 0:
            try:
                cb_input.evaluate("el => { if (!el.checked) el.click(); }")
                time.sleep(0.25)
            except Exception:
                pass
            selected = _首列复选视觉上已勾选(first_cell)

        if not _首列复选视觉上已勾选(first_cell):
            for _ in range(15):
                time.sleep(0.12)
                if _首列复选视觉上已勾选(first_cell):
                    break

        if _首列复选视觉上已勾选(first_cell):
            print("✅ 行已勾选")
            return True

        print("⚠️ 勾选失败：未识别到已选中状态（以界面勾选样式为准）")
        return False

    def _勾选并点击编辑(row, list_row_index=None):
        """
        list_row_index: 查询结果表格中从 0 开始的行号；若提供则优先用 #container 下勾选 XPath 点击。
        """
        if not _勾选表格行首列(row, list_row_index):
            return False
        _表格行滚入可视区(row)
        # 点击编辑（行内优先）
        op_cell = row.locator("td").last
        btn = op_cell.locator("button:has-text('编辑'), a:has-text('编辑'), span:has-text('编辑'), [title*='编辑'], [aria-label*='编辑']").first
        if btn.count() > 0:
            try:
                btn.click(timeout=8000, force=True)
                return True
            except Exception:
                try:
                    btn.evaluate("el => { el.scrollIntoView({block:'center'}); el.click(); }")
                    return True
                except Exception:
                    pass
        # 兜底：工具栏编辑
        for tb_sel in (
            "button:has-text('编辑修改')",
            "button:has-text('编辑')",
        ):
            tb = page.locator(tb_sel).first
            if tb.count() > 0:
                try:
                    tb.click(timeout=8000, force=True)
                    return True
                except Exception:
                    try:
                        tb.evaluate("el => el.click()")
                        return True
                    except Exception:
                        pass
        return False

    def _进入编辑后检查投料工位与主料():
        """
        进入 BOM 编辑后：
        - 成品/半成品行将「是否主料」设为「是」
        - 投料工位未选时：点击后于「添加工位」弹窗搜索「机包」并保存
        - 结束后校验成品/半成品是否均为「主料=是」
        """
        time.sleep(1.5)
        rows = page.locator("table.el-table__body tr")
        row_count = rows.count()
        if row_count == 0:
            print("⚠️ 编辑页未找到物料表格行")
            return

        feed_ph = "input[placeholder*='投料工位']"

        def _resolve_feed_cell(r, cells, cell_count):
            feed_td = r.locator(f"td:has({feed_ph})").first
            if feed_td.count() > 0:
                return feed_td
            if cell_count >= 6:
                return cells.nth(cell_count - 3)
            return cells.nth(cell_count - 1)

        def _投料工位弹窗选机包并保存(feed_cell):
            def _wait_dialog_search_input(timeout_ms):
                """不依赖标题文案：弹窗标题可能是「添加工位」「选择工位」等，以搜索框为准。"""
                deadline = time.time() + timeout_ms / 1000.0
                while time.time() < deadline:
                    for ph_sel in (
                        "input[placeholder='请输入工位']",
                        "input[placeholder*='请输入'][placeholder*='工位']",
                        "input[placeholder*='工位']",
                    ):
                        loc = page.locator(f".el-dialog:visible {ph_sel}").first
                        if loc.count() > 0:
                            try:
                                loc.wait_for(state="visible", timeout=800)
                                return True
                            except Exception:
                                pass
                    time.sleep(0.12)
                return False

            opened = False
            click_targets = [
                feed_cell.locator(feed_ph).first,
                feed_cell.locator("input.el-input__inner").first,
                feed_cell.locator(".el-input__suffix .el-input__suffix-inner").first,
                feed_cell.locator(".el-input").first,
                feed_cell,
            ]
            for _round in range(4):
                for target in click_targets:
                    if target.count() == 0:
                        continue
                    try:
                        target.scroll_into_view_if_needed(timeout=4000)
                    except Exception:
                        pass
                    try:
                        target.click(timeout=5000, force=True)
                    except Exception:
                        try:
                            target.evaluate("el => el.click()")
                        except Exception:
                            continue
                    time.sleep(0.35)
                    if _wait_dialog_search_input(2800):
                        opened = True
                        break
                if opened:
                    break
                time.sleep(0.25)

            if not opened:
                print("⚠️ 点击投料工位后未出现工位搜索弹窗（未识别到「请输入工位」等输入框）")
                return False

            dlg = page.locator(".el-dialog:visible").filter(
                has=page.locator("input[placeholder='请输入工位']")
            ).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").filter(
                    has=page.locator("input[placeholder*='工位']")
                ).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").first
            try:
                dlg.wait_for(state="visible", timeout=5000)
            except Exception:
                pass

            q_in = dlg.locator("input[placeholder='请输入工位']").first
            if q_in.count() == 0:
                q_in = dlg.locator("input[placeholder*='工位']").first
            if q_in.count() > 0:
                q_in.fill("机包")
            q_btn = dlg.locator("button:has-text('查询')").first
            if q_btn.count() > 0:
                q_btn.click(timeout=5000)
                time.sleep(0.85)
            data_row = dlg.locator(".el-dialog__body table.el-table__body tbody tr").filter(has_text="机包").first
            if data_row.count() == 0:
                data_row = dlg.locator("table tbody tr").filter(has_text="机包").first
            if data_row.count() == 0:
                print("⚠️ 工位弹窗中未找到含「机包」的行")
                cxl = dlg.locator("button:has-text('取消')").first
                if cxl.count() > 0:
                    cxl.click(timeout=3000)
                time.sleep(0.3)
                return False
            cb = data_row.locator("label.el-checkbox").first
            if cb.count() > 0:
                cb.click(timeout=5000, force=True)
            else:
                data_row.click(timeout=5000)
            sav = dlg.locator(".el-dialog__footer button:has-text('保存')").first
            if sav.count() == 0:
                sav = dlg.locator("button:has-text('保存')").first
            sav.click(timeout=5000)
            try:
                dlg.wait_for(state="hidden", timeout=12000)
            except Exception:
                time.sleep(0.8)
            time.sleep(0.45)
            return True

        def _read_feed_state(feed_cell):
            feed_input = feed_cell.locator(f"{feed_ph}, input.el-input__inner").first
            feed_val = ""
            if feed_input.count() > 0:
                try:
                    feed_val = feed_input.input_value().strip()
                except Exception:
                    feed_val = (feed_input.get_attribute("value") or "").strip()
                if not feed_val:
                    feed_val = (feed_input.get_attribute("value") or "").strip()
                if not feed_val:
                    feed_val = (feed_input.get_attribute("placeholder") or "").strip()
            cell_text = feed_cell.inner_text().strip()
            cell_text = " ".join(cell_text.split())
            return feed_val, cell_text

        def _投料工位仍为空(feed_val, cell_text):
            ph_tokens = ("选择投料工位", "请选择投料工位")
            if feed_val and feed_val not in ("请选择",) + ph_tokens:
                return False
            invalid_text = ("", "请选择", "选择投料工位", "请选择投料工位", "-", "--", "删除")
            if cell_text in invalid_text:
                return True
            if any(t in cell_text for t in ph_tokens):
                return True
            return False

        def _校验成品半成品主料均为是():
            bad = []
            rs = page.locator("table.el-table__body tr")
            for j in range(rs.count()):
                r = rs.nth(j)
                cs = r.locator("td")
                if cs.count() < 5:
                    continue
                mk = cs.nth(3).inner_text().strip()
                if ("成品" not in mk) and ("半成品" not in mk):
                    continue
                major_col = cs.nth(4)
                yes_radio = major_col.locator("label.el-radio").filter(has_text="是").first
                ok = (
                    yes_radio.locator("span.el-radio__input.is-checked").count() > 0
                    if yes_radio.count() > 0
                    else False
                )
                if not ok:
                    bad.append((j + 1, cs.nth(2).inner_text().strip(), mk))
            if bad:
                detail = "，".join([f"第{a}行({b}/{c})" for a, b, c in bad])
                print(f"⚠️ 成品/半成品「是否主料」未选「是」：{detail}")
            else:
                print("✅ 成品/半成品「是否主料」均为「是」")

        missing_feed = 0
        for i in range(row_count):
            row = rows.nth(i)
            cells = row.locator("td")
            cell_count = cells.count()
            if cell_count < 5:
                continue

            manufacture_way = cells.nth(2).inner_text().strip()
            material_kind = cells.nth(3).inner_text().strip()
            major_col = cells.nth(4)
            feed_cell = _resolve_feed_cell(row, cells, cell_count)

            if ("成品" in material_kind) or ("半成品" in material_kind):
                yes_radio = major_col.locator("label.el-radio").filter(has_text="是").first
                yes_checked = (
                    yes_radio.locator("span.el-radio__input.is-checked").count() > 0
                    if yes_radio.count() > 0
                    else False
                )
                if not yes_checked:
                    if yes_radio.count() > 0:
                        yes_radio.click(timeout=5000, force=True)
                    else:
                        major_col.locator("label.el-radio span.el-radio__inner").first.click(timeout=5000, force=True)
                    print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 主料已自动改为“是”")

            feed_val, cell_text = _read_feed_state(feed_cell)
            if not _投料工位仍为空(feed_val, cell_text):
                print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 投料工位显示值：{cell_text or feed_val}")
                continue

            print(f"🔧 第{i + 1}行({manufacture_way}/{material_kind}) 打开添加工位并选择「机包」…")
            if not _投料工位弹窗选机包并保存(feed_cell):
                missing_feed += 1
                print(f"⚠️ 第{i + 1}行({manufacture_way}/{material_kind}) 投料工位未设置成功")
                continue

            feed_val2, cell_text2 = _read_feed_state(feed_cell)
            if _投料工位仍为空(feed_val2, cell_text2):
                missing_feed += 1
                print(f"⚠️ 第{i + 1}行({manufacture_way}/{material_kind}) 保存后投料工位仍为空")
            else:
                print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 已选投料工位：{cell_text2 or feed_val2}")

        if missing_feed == 0:
            print("✅ 投料工位检查通过：全部已选择")
        else:
            print(f"⚠️ 投料工位检查完成：有 {missing_feed} 行未选择")

        _校验成品半成品主料均为是()

    def _编辑页确认并提交():
        """
        编辑页可能加载较慢，或按钮在底部固定栏内；仅 wait_for 单一 locator 易超时。
        """
        try:
            page.locator(
                "button:has-text('添加物料'), button:has-text('+ 添加物料'), button:has-text('确认并提交')"
            ).first.wait_for(state="visible", timeout=18000)
        except Exception:
            pass

        sub = None
        deadline = time.time() + 28
        while time.time() < deadline:
            for loc in (
                page.locator("button.el-button--primary").filter(has_text="确认并提交").first,
                page.locator("button:has-text('确认并提交')").first,
                page.locator(".el-footer button").filter(has_text="确认并提交").first,
                page.locator(".fixed-footer button").filter(has_text="确认并提交").first,
                page.locator("footer button").filter(has_text="确认并提交").first,
            ):
                if loc.count() == 0:
                    continue
                try:
                    if loc.is_visible():
                        sub = loc
                        break
                except Exception:
                    continue
            if sub is not None:
                break
            time.sleep(0.35)

        if sub is None:
            raise RuntimeError(
                "未找到可点击的「确认并提交」：请确认已打开 BOM/加工产品编辑页（含「添加物料」或底部提交按钮），且未被弹窗遮挡。"
            )
        try:
            sub.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            pass
        try:
            sub.click(timeout=8000, force=True)
        except Exception:
            sub.evaluate("el => el.click()")
        time.sleep(0.75)
        for loc in (
            page.locator(".el-message-box__wrapper:visible button.el-button--primary:has-text('确定')").first,
            page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first,
            page.locator(".el-dialog:visible button:has-text('确定')").first,
        ):
            if loc.count() > 0:
                try:
                    if loc.is_visible():
                        loc.click(timeout=4000)
                        time.sleep(0.55)
                except Exception:
                    pass
        try:
            page.wait_for_selector("button:has-text('确认并提交')", state="hidden", timeout=25000)
        except Exception:
            time.sleep(1.2)

    def _待发布勾选首行并发布():
        rows_loc = _bom主表数据行()
        if rows_loc.count() == 0:
            print("⚠️ 待发布列表无数据行，跳过「发布」")
            return
        r, row_idx = _bom选择非半成品目标行(rows_loc)
        if r is None or row_idx is None:
            print("⚠️ 待发布查询结果均为半成品/BCP，跳过「发布」")
            return
        r.scroll_into_view_if_needed(timeout=8000)
        checked = False
        if _按容器xpath点列表行勾选(row_idx + 1):
            inp = r.locator("td").first.locator("input.el-checkbox__original").first
            if inp.count() > 0:
                try:
                    checked = inp.evaluate("el => !!el.checked")
                except Exception:
                    checked = r.locator("label.el-checkbox.is-checked").count() > 0
            else:
                checked = r.locator("label.el-checkbox.is-checked").count() > 0
        if not checked:
            cb = r.locator("label.el-checkbox").first
            if cb.count() > 0:
                try:
                    cb.click(timeout=5000, force=True)
                except Exception:
                    cb.evaluate("el => el.click()")
        time.sleep(0.35)
        pub = page.locator("button:has-text('发布')").first
        if pub.count() == 0:
            print("⚠️ 未找到「发布」按钮")
            return
        try:
            pub.click(timeout=8000)
        except Exception:
            pub.click(timeout=8000, force=True)
        time.sleep(0.55)
        ok_btn = page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
        if ok_btn.count() > 0:
            try:
                if ok_btn.is_visible():
                    ok_btn.click(timeout=5000)
                    time.sleep(0.65)
            except Exception:
                pass

    def _提交编辑后回到列表并发布当前代码(code):
        print("📤 确认并提交…")
        _编辑页确认并提交()
        print("📋 回到待发布并查询当前代码后发布…")
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.55)
        bom_code_input.click(timeout=5000)
        bom_code_input.fill(code)
        page.click("button:has-text('查询')", timeout=5000)
        time.sleep(1.2)
        _待发布勾选首行并发布()
        print("✅ 已尝试发布当前物料")

    def _待审核表格数据行():
        """待审核页 el-table 行：仅用 table.el-table__body tr 在部分页签下 count 恒为 0，改用 body-wrapper / #container。"""
        for sel in (
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
            page.locator(".el-table__body-wrapper:visible tbody tr"),
            page.locator("table.el-table__body tbody tr"),
            page.locator("table.el-table__body tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _待审核列表行():
        r = _bom主表数据行()
        if r.count() > 0:
            return r
        return _待审核表格数据行()

    def _待审核依次审核(excel_codes):
        """进入「待审核」后，按 Excel 从第一条代码起依次填入物料代码查询，再对结果审核（通过 + 备注 1）。"""
        print("📋 进入「待审核」，按 Excel 从第一条代码起查询并依次审核…")
        page.locator("div.el-tabs__item").filter(has_text="待审核").first.click(timeout=8000)
        time.sleep(0.35)

        audited = 0
        for aidx, code in enumerate(excel_codes, start=1):
            bom_code_input.click(timeout=5000)
            bom_code_input.fill(code)
            page.click("button:has-text('查询')", timeout=5000)
            print(f"🔎 待审核查询（{aidx}/{len(excel_codes)}）：{code}")
            rows_loc = _等待bom主表查询稳定(max_wait_s=1.8)

            if rows_loc.count() == 0:
                print(f"ℹ️ 待审核无该代码查询结果，跳过：{code}")
                continue

            row = rows_loc.first
            row.scroll_into_view_if_needed(timeout=8000)
            checked = False
            if _按容器xpath点列表行勾选(1):
                inp = row.locator("td").first.locator("input.el-checkbox__original").first
                if inp.count() > 0:
                    try:
                        checked = inp.evaluate("el => !!el.checked")
                    except Exception:
                        checked = row.locator("label.el-checkbox.is-checked").count() > 0
                else:
                    checked = row.locator("label.el-checkbox.is-checked").count() > 0
            if not checked:
                cb = row.locator("label.el-checkbox").first
                if cb.count() > 0:
                    try:
                        cb.click(timeout=5000, force=True)
                    except Exception:
                        cb.evaluate("el => el.click()")
            time.sleep(0.18)
            audit_btn = page.locator("button:has-text('审核')").first
            if audit_btn.count() == 0:
                print(f"⚠️ 代码 {code}：未找到「审核」按钮，中止待审核流程")
                break
            try:
                audit_btn.click(timeout=8000)
            except Exception as e:
                print(f"⚠️ 代码 {code}：点击「审核」失败：{e}")
                break
            dlg = page.locator(".el-dialog:visible").filter(has_text="处理意见").first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").filter(has_text="BOM审核").first
            dlg.wait_for(state="visible", timeout=8000)
            sel_wrap = dlg.locator(".el-form-item").filter(has_text="处理意见").locator(".el-select").first
            if sel_wrap.count() == 0:
                sel_wrap = dlg.locator(".el-select").first
            sel_wrap.locator(".el-input__inner").first.click(timeout=5000)
            time.sleep(0.18)
            page.locator(".el-select-dropdown:visible .el-select-dropdown__item").filter(has_text="通过").first.click(
                timeout=5000
            )
            time.sleep(0.12)
            remark = dlg.locator(".el-form-item").filter(has_text="备注").locator("textarea").first
            if remark.count() == 0:
                remark = dlg.locator("textarea").first
            remark.fill("1")
            dlg.locator("button:has-text('提交')").first.click(timeout=8000)
            try:
                dlg.wait_for(state="hidden", timeout=10000)
            except Exception:
                time.sleep(0.35)
            time.sleep(0.25)
            audited += 1
            print(f"✅ 待审核已提交（{code}）第 {audited} 条（处理意见：通过，备注：1）")

        if audited == 0:
            tail = _待审核列表行().count()
            print(
                f"ℹ️ 待审核未成功提交任何一条（最后一次查询后表格行数 {tail}）。"
                f"请确认「待审核」页签下物料代码与 Excel 一致。"
            )
        else:
            print(f"✅ 待审核流程结束，共提交 {audited} 条")

    def _工艺管理页表格数据行():
        """工艺管理列表主表体行（与待审核页类似）。"""
        for sel in (
            page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"),
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
            page.locator(".el-table__body-wrapper:visible tbody tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _关闭确认信息弹窗():
        """审核/发布后常弹出 MessageBox，会拦截后续点击。"""
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0:
            return
        for label in ("确定", "确认", "知道了", "关闭"):
            b = box.locator("button").filter(has_text=label).first
            if b.count() > 0:
                try:
                    b.click(timeout=4000)
                    time.sleep(0.4)
                    return
                except Exception:
                    pass
        btns = box.locator(".el-message-box__btns button")
        if btns.count() > 0:
            try:
                btns.first.click(timeout=4000)
                time.sleep(0.4)
            except Exception:
                pass

    def _解析工艺筛选输入框():
        """
        工艺管理「列表」筛选用的工艺编号输入框。
        必须优先匹配占位符含「工艺编号」，否则详情页「工艺编号」「工艺名称」等表单项
        也会含「工艺」，且常为 disabled，会抢走首个匹配导致 fill 永久超时。
        进一步：优先取「含查询按钮」的表单区域内的工艺编号框，避免与详情区同名占位冲突。
        """
        shells = (
            page.locator("#container .el-form").filter(has=page.locator("button:has-text('查询')")),
            page.locator("#container"),
        )
        for shell in shells:
            if shell.count() == 0:
                continue
            loc = shell.first.locator("input.el-input__inner[placeholder*='工艺编号']").first
            if loc.count() > 0:
                return loc
            loc = shell.first.locator("input.el-input__inner[placeholder*='请输入工艺编']").first
            if loc.count() > 0:
                return loc
        items = page.locator("#container .el-form-item").filter(has_text="工艺")
        for i in range(items.count()):
            it = items.nth(i)
            inp = it.locator("input.el-input__inner").first
            if inp.count() == 0:
                continue
            try:
                ph = (inp.get_attribute("placeholder") or "").strip()
            except Exception:
                ph = ""
            if "物料代码" in ph:
                continue
            if "工艺编号" in ph or "请输入工艺" in ph:
                return inp
            if "工艺名称" in ph:
                continue
        for i in range(items.count()):
            it = items.nth(i)
            inp = it.locator("input.el-input__inner").first
            if inp.count() == 0:
                continue
            try:
                ph = inp.get_attribute("placeholder") or ""
            except Exception:
                ph = ""
            if "物料代码" in ph or "工艺名称" in ph:
                continue
            return inp
        alt = page.locator("#container input.el-input__inner[placeholder*='工艺']").first
        if alt.count() > 0:
            return alt
        return None

    def _等待工艺管理页就绪(timeout_ms: int = 20000) -> bool:
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            if _解析工艺筛选输入框() is not None:
                return True
            time.sleep(0.25)
        return False

    def _工艺搜索输入框():
        _关闭确认信息弹窗()
        loc = _解析工艺筛选输入框()
        if loc is not None:
            return loc
        if _等待工艺管理页就绪(3500):
            loc = _解析工艺筛选输入框()
            if loc is not None:
                return loc
        raise RuntimeError(
            "未找到工艺管理页的「工艺」筛选框（可能仍停留在「产品BOM」或存在未关闭的确认弹窗）。"
        )

    def _工艺筛选框点击聚焦(proc_input) -> None:
        """部分页面筛选框需先点击获得焦点后才从 disabled 变为可输入。"""
        try:
            proc_input.scroll_into_view_if_needed(timeout=6000)
        except Exception:
            pass
        try:
            proc_input.click(timeout=5000)
        except Exception:
            try:
                proc_input.click(timeout=5000, force=True)
            except Exception:
                pass
        time.sleep(0.18)

    # pyright: ignore[reportUnusedFunction]
    def _等待工艺搜索输入可编辑(timeout_ms: int = 24000) -> bool:
        """
        等待列表筛选框出现在 DOM 并点击聚焦。
        工艺编号框可能短时仍为 disabled，写入由 _工艺筛选框写入文本（含 evaluate）兜底，此处不强制 is_enabled。
        """
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            try:
                inp = _工艺搜索输入框()
                if inp.count() > 0:
                    _工艺筛选框点击聚焦(inp)
                    return True
            except RuntimeError:
                pass
            time.sleep(0.22)
        return False

    def _工艺筛选框写入文本(proc_input, text: str) -> bool:
        """先点击聚焦再 fill；失败则去掉 disabled 并触发 input（适配 Vue / el-input）。"""
        v = (text or "").strip()
        for _ in range(3):
            _工艺筛选框点击聚焦(proc_input)
            try:
                proc_input.fill(v, timeout=12000)
                return True
            except Exception:
                time.sleep(0.2)
        try:
            proc_input.fill(v, timeout=12000)
            return True
        except Exception:
            pass
        try:
            proc_input.evaluate(
                """(el, val) => {
                    el.removeAttribute('disabled');
                    el.removeAttribute('readonly');
                    el.value = val;
                    el.dispatchEvent(new InputEvent('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                }""",
                v,
            )
            return True
        except Exception:
            return False

    def _工艺管理查询按钮():
        btn = page.locator("#container").locator("button:has-text('查询')").first
        if btn.count() > 0:
            return btn
        return page.locator("button:has-text('查询')").first

    

    def _点击目标行的工艺编号(row, numeric_code: str) -> bool:
        """在已选定的目标行内点击工艺编号，点击后验证页面是否跳转到详情。"""
        _表格行滚入可视区(row)

        def _点击后是否跳转() -> bool:
            for _ in range(20):
                time.sleep(0.15)
                if _取表单项按标签("批记录报表").count() > 0:
                    return True
                if page.locator("text=工艺基本信息").first.count() > 0:
                    return True
            return False

        def _尝试点击(loc) -> bool:
            if loc is None or loc.count() == 0:
                return False
            try:
                loc.first.evaluate(
                    "e => { e.scrollIntoView({ block: 'center', inline: 'nearest' }); e.click(); }"
                )
                return _点击后是否跳转()
            except Exception:
                pass
            try:
                loc.first.click(timeout=3000, force=True)
                return _点击后是否跳转()
            except Exception:
                pass
            return False

        nc = numeric_code.strip()
        tokens = [nc]
        if nc.isdigit():
            tokens.append(f"FL_{nc}")
        elif nc.upper().startswith("FL_"):
            suf = nc.split("_", 1)[-1]
            if suf.isdigit():
                tokens.append(suf)

        # 1) 优先点第2列 td 中的 button 或 a（工艺编号按钮所在列）
        for td_idx in [1, 2]:
            if td_idx < row.locator("td").count():
                td = row.locator("td").nth(td_idx)
                btn = td.locator("button").first
                if btn.count() > 0:
                    if _尝试点击(btn):
                        return True
                link = td.locator("a").first
                if link.count() > 0:
                    if _尝试点击(link):
                        return True

        # 2) 遍历所有 td 找匹配代码的 cell
        td_count = row.locator("td").count()
        scored = []
        for i in range(td_count):
            cell = row.locator("td").nth(i)
            try:
                txt = cell.inner_text().strip().replace("\n", " ")
            except Exception:
                continue
            if not any(t in txt for t in tokens) or "半成品" in txt:
                continue
            pure = "".join(txt.split())
            looks_like_code = bool(pure) and all(
                (ch.isascii() and (ch.isalnum() or ch in "_-.")) for ch in pure
            )
            scored.append((0 if looks_like_code else 1, len(txt), cell))
        scored.sort(key=lambda x: (x[0], x[1]))
        for _, __, best_cell in scored:
            link = best_cell.locator("a").first
            if _尝试点击(link):
                return True
            if _尝试点击(best_cell):
                return True

        # 3) 兜底：行内任意含代码的 a 标签
        for tok in tokens:
            if _尝试点击(row.locator("td a").filter(has_text=tok)):
                return True

        # 4) 最后：用 JS 直接触发行列按钮的点击
        try:
            page.evaluate(f"""
                () => {{
                    const rows = document.querySelectorAll(
                        '#container table tbody tr, .el-table__body-wrapper table tbody tr'
                    );
                    for (const tr of rows) {{
                        if (tr.innerText.includes('{nc}') && !tr.innerText.includes('半成品')) {{
                            const btn = tr.querySelector('td:nth-child(2) button, td:nth-child(2) a, td:nth-child(3) button, td:nth-child(3) a');
                            if (btn) {{ btn.click(); return true; }}
                            const link = tr.querySelector('a');
                            if (link) {{ link.click(); return true; }}
                        }}
                    }}
                    return false;
                }}
            """)
            if _点击后是否跳转():
                return True
        except Exception:
            pass

        return False

    def _展示值匹配期望(实际: str, 期望: str) -> bool:
        """下拉展示可能被截断，允许「期望全文包含于实际」「实际为期望前缀」等宽松匹配。"""
        a = (实际 or "").strip()
        e = (期望 or "").strip()
        if not e:
            return True
        if not a:
            return False
        if a == e:
            return True
        if e in a or a in e:
            return True
        ca, ce = "".join(a.split()), "".join(e.split())
        if not ca:
            return False
        if ce in ca:
            return True
        if len(ce) >= 12 and ca.startswith(ce[:12]):
            return True
        return False

    def _工序记录报表严格匹配期望(实际: str, 期望: str) -> bool:
        """
        「工序记录报表」须与期望全文一致（仅折叠空白），不得使用 _展示值匹配期望 的宽松规则：
        否则 RC-9020-01-10 与 RC-9020-01-11 会因共用前缀 RC-9020-01-1 被误判为通过。
        """
        a = "".join((实际 or "").split())
        e = "".join((期望 or "").split())
        if not e:
            return not bool(a)
        return a == e

    def _取表单项按标签(label: str):
        """
        优先 label 文案；失败时用本地保存页面对照的稳定类名（#/produce/craft/modeling/setMaintain …）。
        例如：batchRecordReportKey / instructReportKey / instructParams（ElementUI el-form-item 附加 class）。
        """
        lb = (label or "").strip()
        vue_field_class = {
            "批记录报表": "batchRecordReportKey",
            "指令报表": "instructReportKey",
            "指令参数记录": "instructParams",
        }.get(lb)
        if vue_field_class:
            by_cls = page.locator(f".el-form-item.{vue_field_class}").first
            if by_cls.count() > 0:
                return by_cls
        loc = page.locator(".el-form-item").filter(
            has=page.locator(".el-form-item__label", has_text=label)
        ).first
        if loc.count() > 0:
            return loc
        loc = page.locator(".el-form-item").filter(has=page.locator(f"label:text('{label}')")).first
        if loc.count() > 0:
            return loc
        return page.locator(".el-form-item").filter(has_text=label).first

    def _读取表单项下拉展示(form_item) -> str:
        if form_item.count() == 0:
            return ""
        sel_in = form_item.locator(".el-select .el-input__inner").first
        if sel_in.count() > 0:
            try:
                v = sel_in.input_value()
                if v and str(v).strip():
                    return str(v).strip()
            except Exception:
                pass
            try:
                return sel_in.inner_text(timeout=3000).strip()
            except Exception:
                pass
        inp = form_item.locator("input.el-input__inner").first
        if inp.count() > 0:
            try:
                v = inp.input_value()
                if v and str(v).strip():
                    return str(v).strip()
            except Exception:
                pass
            try:
                return inp.inner_text(timeout=3000).strip()
            except Exception:
                pass
        return ""

    def _等待工艺详情表单就绪(timeout_ms: int = 15000) -> bool:
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            it = _取表单项按标签("批记录报表")
            if it.count() > 0:
                t = _读取表单项下拉展示(it)
                if t or it.locator(".el-select").count() > 0:
                    return True
            if page.locator("text=工艺基本信息").first.count() > 0:
                try:
                    page.locator("text=工艺基本信息").first.wait_for(state="visible", timeout=800)
                    return True
                except Exception:
                    pass
            time.sleep(0.25)
        return False

    def _工艺详情三项报表期望值():
        return (
            ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
            ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
            ("指令参数记录", "饮片包装批指令-新"),
        )

    def _读取工序列表项文案(li_el):
        """li.working-procedure-item：<b class=\"index\"> 序号 + <div> 工序名。"""
        try:
            idx_n = li_el.locator("b.index").first
            div_n = li_el.locator("div").first
            idx_t = idx_n.inner_text().strip() if idx_n.count() > 0 else ""
            name_t = div_n.inner_text().strip() if div_n.count() > 0 else ""
            if idx_t and name_t:
                return f"{idx_t}、{name_t}"
            raw = li_el.inner_text().strip().replace("\n", " ")
            return raw or name_t or idx_t
        except Exception:
            return ""

    def _报表下拉括号统一(s: str) -> str:
        """选项 DOM 可能为半角括号，期望文案为全角「（」。"""
        return (s or "").replace("(", "（").replace(")", "）")

    def _表单项_el_select_点击选项节点(opt) -> bool:
        """部分页面选项文案在 li > span 内，点 span 更贴近手工操作。"""
        try:
            opt.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            pass
        sp = opt.locator(":scope > span").first
        if sp.count() == 0:
            sp = opt.locator("span").first
        if sp.count() > 0:
            try:
                sp.click(timeout=7000)
                return True
            except Exception:
                try:
                    sp.evaluate("e => e.click()")
                    return True
                except Exception:
                    pass
        try:
            opt.click(timeout=7000)
            return True
        except Exception:
            try:
                opt.evaluate("e => e.click()")
                return True
            except Exception:
                return False

    def _展开表单项_el_select(wrap, label_hint: str = "") -> bool:
        """
        ElementUI el-select 的内层 input 常为 readonly（placeholder 如「请选择批记录报表」），
        不能只依赖普通 click；依次点 input / .el-input 外壳 / .el-select，并 force + evaluate 兜底。
        """
        inner = wrap.locator(".el-input__inner").first
        shell = wrap.locator(".el-input").first
        for target, force in (
            (inner, False),
            (inner, True),
            (shell, False),
            (shell, True),
            (wrap, False),
            (wrap, True),
        ):
            if target.count() == 0:
                continue
            try:
                target.scroll_into_view_if_needed(timeout=6000)
                target.click(timeout=7000, force=force)
                return True
            except Exception:
                continue
        try:
            if inner.count() > 0:
                inner.evaluate(
                    "e => { e.scrollIntoView({ block: 'center' }); e.dispatchEvent(new MouseEvent('click', { bubbles: true })); }"
                )
                return True
        except Exception:
            pass
        if label_hint:
            print(f"⚠️ 下拉「{label_hint}」：展开 el-select（readonly）失败")
        return False

    def _表单项_el_select_选择(label: str, option_text: str) -> bool:
        """工艺基本信息区 ElementUI 下拉：展开后在可见下拉层中选中文案（按 RC 码等关键字匹配）。"""
        _关闭确认信息弹窗()
        item = _取表单项按标签(label)
        if item.count() == 0:
            print(f"⚠️ 下拉「{label}」：未找到表单项")
            return False
        wrap = item.locator(".el-select").first
        if wrap.count() == 0:
            print(f"⚠️ 下拉「{label}」：非 el-select")
            return False
        if not _展开表单项_el_select(wrap, label):
            return False
        time.sleep(0.45)
        dd = page.locator(".el-select-dropdown:visible").last
        try:
            dd.wait_for(state="visible", timeout=12000)
        except Exception:
            print(f"⚠️ 下拉「{label}」：选项面板未在时限内出现")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        ot = _报表下拉括号统一((option_text or "").strip())
        token = ot.split()[0] if ot else ""
        if not token:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        want_modify = "修改" in ot
        items = dd.locator(".el-select-dropdown__item")
        exact_ok = []
        token_ok = []
        for i in range(min(items.count(), 200)):
            o = items.nth(i)
            try:
                if not o.is_visible():
                    continue
            except Exception:
                continue
            try:
                raw_t = o.inner_text().strip().replace("\n", " ")
            except Exception:
                continue
            t = _报表下拉括号统一(raw_t)
            if token not in t and token not in raw_t:
                continue
            if ("修改" in t or "修改" in raw_t) and not want_modify:
                continue
            if _展示值匹配期望(t, ot) or _展示值匹配期望(raw_t, ot):
                exact_ok.append(o)
            else:
                token_ok.append(o)
        pick = exact_ok[0] if exact_ok else (token_ok[0] if token_ok else None)
        if pick is None:
            opts = dd.locator(".el-select-dropdown__item").filter(has_text=token)
            if opts.count() > 0:
                pick = opts.first
        if pick is None:
            print(f"⚠️ 下拉「{label}」：无匹配选项（关键字 {token!r}）")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        if not _表单项_el_select_点击选项节点(pick):
            print(f"⚠️ 下拉「{label}」：点击选项失败")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        time.sleep(0.4)
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        return True

    def _加工顺序确认删除弹窗():
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0:
            return
        for txt in ("确定", "确认", "删除", "是"):
            b = box.locator("button").filter(has_text=txt).first
            if b.count() > 0:
                try:
                    b.click(timeout=5000)
                    time.sleep(0.35)
                    return
                except Exception:
                    pass

    def _加工顺序删至保留包装工序(*, verbose: bool = False) -> bool:
        """删除工序直至仅剩 1 条；如果存在多个包装变体，则优先删除带修饰语的包装项，只保留纯「包装」。"""
        _关闭确认信息弹窗()

        _加工顺序删除按钮_XPATH = (
            "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[2]/div/div[2]/div[1]/div[1]/button[2]"
        )

        def _当前工序条数():
            w = page.locator("#container li.working-procedure-item")
            if w.count() == 0:
                w = page.locator("li.working-procedure-item")
            return w, w.count()

        def _读取工序项名称规范化(row) -> str:
            tx = _读取工序列表项文案(row)
            tx = (tx or "").strip().replace("\n", " ")
            tx = re.sub(r"^\s*\d+\s*[、,，.。\- ]\s*", "", tx)
            tx = re.sub(r"^\s*\d+\s+", "", tx)
            return tx.strip()

        def _规范化工序名(tx: str) -> str:
            s = (tx or "").strip().replace("\n", " ")
            s = re.sub(r"^\s*\d+\s*[、,，.。\- ]\s*", "", s)
            s = re.sub(r"^\s*\d+\s+", "", s)
            s = s.replace("（", "(").replace("）", ")")
            return s.strip()

        def _是否纯包装(tx: str) -> bool:
            s = _规范化工序名(tx)
            return s == "包装"

        def _点击删除按钮(row) -> bool:
            """先点用户提供的固定 XPath，再按行内删除图标/按钮兜底。"""
            xp = page.locator(f"xpath={_加工顺序删除按钮_XPATH}")
            if xp.count() > 0:
                try:
                    xp.first.scroll_into_view_if_needed(timeout=5000)
                    xp.first.click(timeout=6000)
                    return True
                except Exception:
                    try:
                        xp.first.evaluate("e => { e.scrollIntoView({block:'center'}); e.click(); }")
                        return True
                    except Exception:
                        pass
            trash = row.locator(
                ".el-icon-delete, i[class*='el-icon-delete'], span[class*='delete'], "
                "[class*='icon-delete'], button:has-text('删除')"
            ).first
            if trash.count() == 0:
                ib = row.locator("i, svg, button")
                ic = ib.count()
                if ic > 0:
                    trash = ib.nth(ic - 1)
            if trash.count() == 0:
                return False
            try:
                trash.scroll_into_view_if_needed(timeout=5000)
                trash.click(timeout=6000)
                return True
            except Exception:
                try:
                    trash.evaluate("e => e.click()")
                    return True
                except Exception:
                    return False

        _, n0 = _当前工序条数()
        if verbose and n0 > 0:
            print(f"      └─ 加工顺序当前共 {n0} 条")

        for _ in range(24):
            wp = page.locator("#container li.working-procedure-item")
            if wp.count() == 0:
                wp = page.locator("li.working-procedure-item")
            n = wp.count()
            if n <= 1:
                only_tx = _规范化工序名(_读取工序列表项文案(wp.first)) if n == 1 else ""
                if verbose:
                    if n == 1:
                        print(f"      └─ 加工顺序实际只有 1 条：{only_tx!r}，不再删除")
                    else:
                        print("      └─ 加工顺序已无数据，结束删除")
                return True

            pure_rows = []
            non_pure_rows = []
            for i in range(n):
                tx = _规范化工序名(_读取工序列表项文案(wp.nth(i)))
                if _是否纯包装(tx):
                    pure_rows.append((i, tx))
                else:
                    non_pure_rows.append((i, tx))

            if len(pure_rows) == 1 and not non_pure_rows:
                if verbose:
                    print("      └─ 已仅剩 1 条纯「包装」，不再删除")
                return True

            if non_pure_rows:
                del_i, del_tx = non_pure_rows[0]
            else:
                del_i, del_tx = n - 1, _规范化工序名(_读取工序列表项文案(wp.nth(n - 1)))

            del_tx = (del_tx or f"第{del_i + 1}条").strip()
            if verbose:
                print(f"      └─ 删除工序项（保留纯「包装」）：{del_tx!r}")
            row = wp.nth(del_i)
            try:
                row.click(timeout=5000, force=True)
                time.sleep(0.2)
            except Exception:
                try:
                    row.evaluate("e => { e.scrollIntoView({block:'center'}); e.click(); }")
                    time.sleep(0.2)
                except Exception:
                    pass
            if not _点击删除按钮(row):
                print(f"⚠️ 加工顺序：未找到可点击的删除按钮（目标：{del_tx!r}）")
                return False
            time.sleep(0.45)
            _加工顺序确认删除弹窗()
            _关闭确认信息弹窗()
            time.sleep(0.4)
        return page.locator("li.working-procedure-item").count() <= 1

    def _尝试点击保存工艺相关按钮(*, verbose: bool = False) -> bool:
        for name in ("保存工艺信息", "保存工艺", "保存基本信息", "保存工序信息", "保存"):
            btn = page.locator("#container button.el-button").filter(has_text=name).first
            if btn.count() > 0:
                try:
                    if btn.is_visible():
                        btn.scroll_into_view_if_needed(timeout=3000)
                        btn.click(timeout=2500)
                        _关闭确认信息弹窗()
                        if verbose:
                            print(f"      └─ 已点击「{name}」")
                        return True
                except Exception:
                    continue
        if verbose:
            print("      └─ 未找到可见的保存类按钮（保存工艺信息 / 保存工序信息 …）")
        return False

    def _尝试修复工艺详情页(code: str = "") -> bool:
        """若三项报表或加工顺序不符，在详情页改下拉、删多余工序。返回 True 表示所有项均修复成功。"""
        pfx = f"   [{code}] " if code else "   "
        print(f"{pfx}──────── 自动修正过程 ────────")
        print(f"{pfx}① 三项报表下拉（批记录 / 指令报表 / 指令参数记录）")
        all_reports_ok = True
        for lab, exp in _工艺详情三项报表期望值():
            item = _取表单项按标签(lab)
            if item.count() == 0:
                print(f"{pfx}   ⚠️ 「{lab}」：未找到表单项，跳过")
                all_reports_ok = False
                continue
            # 先验证当前值
            cur = _读取表单项下拉展示(item)
            if _展示值匹配期望(cur, exp) and cur.strip():
                print(f"{pfx}   ○ 「{lab}」已是目标值，跳过（当前：{cur!r}）")
                continue

            print(f"{pfx}   ⋯ 「{lab}」当前 {cur!r} → 期望 {exp!r}")
            # 最多重试 2 次
            success = False
            for attempt in range(2):
                ok_sel = _表单项_el_select_选择(lab, exp)
                time.sleep(0.35)
                # 验证是否真的选上了
                cur_after = _读取表单项下拉展示(item)
                if _展示值匹配期望(cur_after, exp) and cur_after.strip():
                    print(f"{pfx}   ✅ 「{lab}」下拉选择完成（第{attempt+1}次，当前：{cur_after!r}）")
                    success = True
                    break
                else:
                    print(f"{pfx}   ⚠️ 「{lab}」下拉选择后验证失败（当前：{cur_after!r}），{'重试…' if attempt < 1 else '跳过'}")
                    if not ok_sel:
                        print(f"{pfx}   ⚠️ 「{lab}」下拉点选本身也失败")
            if not success:
                all_reports_ok = False
            time.sleep(0.2)
        print(f"{pfx}② 加工顺序（删至仅保留含「包装」的一条）")
        ok_del = _加工顺序删至保留包装工序(verbose=True)
        print(f"{pfx}   {'✅' if ok_del else '❌'} 加工顺序精简{'完成' if ok_del else '异常退出'}")
        time.sleep(0.35)
        print(f"{pfx}③ 最终验证三项报表 + 加工顺序")
        ok3b, detail_lines = _校验工艺基本信息三项报表字段()
        for ln in detail_lines:
            print(f"{pfx}   {ln}")
        ok_step, step_lines, _ = _校验加工顺序并点击包装再验工序记录报表()
        for ln in step_lines:
            print(f"{pfx}   {ln}")
        all_ok = all_reports_ok and ok_del and ok3b and ok_step
        
        print(f"{pfx}④ 点击保存工艺信息")
        if _尝试点击保存工艺相关按钮(verbose=True):
            print(f"{pfx}   ✅ 已点击保存工艺信息")
        else:
            print(f"{pfx}   ⚠️ 未找到或无法点击保存工艺信息按钮")
        
        print(f"{pfx}──────── 自动修正{'完成' if all_ok else '仍有不符'} ────────")
        return all_ok

    def _校验工艺基本信息三项报表字段():
        """
        进入工艺详情（工艺基本信息）后校验三个下拉展示是否与期望一致。
        """
        checks = _工艺详情三项报表期望值()
        lines = []
        all_ok = True
        for lab, exp in checks:
            item = _取表单项按标签(lab)
            if item.count() == 0:
                all_ok = False
                lines.append(f"❌ 「{lab}」：未找到表单项")
                continue
            actual = _读取表单项下拉展示(item)
            ok = _展示值匹配期望(actual, exp)
            if not ok:
                all_ok = False
            mark = "✅" if ok else "❌"
            lines.append(f"{mark} 「{lab}」展示：{actual!r} — 期望：{exp!r}")
        return all_ok, lines

    def _侧边点击一级菜单(module_name: str, timeout_ms: int = 15000) -> bool:
        """一级侧边菜单（如 生产管理）：`b.quick-name` 在折叠/滚动后可能失效，做多选择器兜底。"""
        candidates = (
            page.locator("b.quick-name").filter(has_text=module_name).first,
            page.locator(".el-submenu__title").filter(has_text=module_name).first,
            page.locator(".el-menu-item").filter(has_text=module_name).first,
            page.locator(".sidebar-container .el-menu").get_by_text(module_name, exact=True).first,
            page.locator(".sidebar-container").get_by_text(module_name, exact=True).first,
            page.locator("[class*='sidebar']").get_by_text(module_name, exact=True).first,
            page.get_by_role("menuitem", name=module_name).first,
            page.locator(".nest-menu-title, .submenu-title, .menu-title").filter(has_text=module_name).first,
        )
        for loc in candidates:
            try:
                if loc.count() == 0:
                    continue
                loc.scroll_into_view_if_needed(timeout=8000)
                loc.click(timeout=timeout_ms, force=True)
                return True
            except Exception:
                try:
                    loc.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
                    return True
                except Exception:
                    continue
        return False

    def _工艺侧栏展开并点击子菜单(sub_name: str) -> bool:
        """
        侧栏：展开「工艺」分组 → 点击子菜单（标准工序 / 工艺管理 等）。
        子项 DOM 常见为 div.child-menu-item.click-interactive > div.child-menu-name，应点击整行。
        不强制先点「生产管理」：若已在生产模块且工艺已展开，可直接点行。
        优先在固定 XPath 宿主内查找（你提供的侧栏子区）：/html/body/div[3]/div[1]/div[2]/div/div[2]/div[1]
        """
        _关闭确认信息弹窗()
        tmo = 15000
        sub = (sub_name or "").strip()
        if not sub:
            return False

        _SIDEBAR_CHILD_MENU_HOST_XPATH = (
            "/html/body/div[3]/div[1]/div[2]/div/div[2]/div[1]"
        )

        def _侧栏子菜单宿主():
            loc = page.locator(f"xpath={_SIDEBAR_CHILD_MENU_HOST_XPATH}").first
            if loc.count() == 0:
                return None
            return loc

        def _点击_child_menu_item_整行(roots) -> bool:
            """在多个根下查找 child-menu-item 整行（优先 XPath 宿主）。"""
            for root in roots:
                if root is None:
                    continue
                try:
                    if hasattr(root, "count") and root.count() == 0:
                        continue
                except Exception:
                    continue
                row = root.locator("div.child-menu-item.click-interactive").filter(
                    has=page.locator("div.child-menu-name", has_text=re.compile("^" + re.escape(sub) + r"\s*$"))
                ).first
                if row.count() == 0:
                    row = root.locator("div.child-menu-item.click-interactive").filter(
                        has=page.locator("div.child-menu-name", has_text=sub)
                    ).first
                if row.count() == 0:
                    row = root.locator("div.child-menu-item.click-interactive").filter(has_text=sub).first
                if row.count() == 0:
                    continue
                try:
                    row.scroll_into_view_if_needed(timeout=8000)
                    row.click(timeout=tmo, force=True)
                    time.sleep(0.75)
                    _关闭确认信息弹窗()
                    print(f"✅ 侧栏已点击「{sub}」（child-menu-item 整行）")
                    return True
                except Exception:
                    try:
                        row.evaluate(
                            "e => { e.scrollIntoView({block:'center'}); e.dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true})); }"
                        )
                        time.sleep(0.75)
                        _关闭确认信息弹窗()
                        print(f"✅ 侧栏已触达「{sub}」（child-menu-item 脚本点击）")
                        return True
                    except Exception:
                        continue
            return False

        def _展开工艺分组(roots) -> None:
            for root in roots:
                if root is None:
                    continue
                try:
                    if hasattr(root, "count") and root.count() == 0:
                        continue
                except Exception:
                    continue
                try:
                    t = root.locator("span.title:text('工艺')").first
                    if t.count() > 0:
                        t.scroll_into_view_if_needed(timeout=8000)
                        t.click(timeout=tmo, force=True)
                        time.sleep(0.55)
                        return
                except Exception as e:
                    print(f"⚠️ 展开侧栏「工艺」分组失败：{e}")

        host = _侧栏子菜单宿主()
        roots_ordered = []
        if host is not None:
            roots_ordered.append(host)
        roots_ordered.append(page)

        # 1) 优先 XPath 宿主内整行，再全页
        if _点击_child_menu_item_整行(roots_ordered):
            return True
        _展开工艺分组(roots_ordered)
        if _点击_child_menu_item_整行(roots_ordered):
            return True

        # 2) 可选：点一级「生产管理」后再展开工艺（部分布局一级不叫 quick-name）
        if _侧边点击一级菜单("生产管理", timeout_ms=tmo):
            time.sleep(0.35)
        else:
            print("ℹ️ 侧栏未点到「生产管理」（可能已在该模块或一级入口不同），继续尝试工艺子菜单…")
        _展开工艺分组(roots_ordered)
        _关闭确认信息弹窗()
        if _点击_child_menu_item_整行(roots_ordered):
            return True

        # 3) 兜底：仅点 child-menu-name（旧逻辑），仍优先 XPath 宿主
        name_rows = []
        if host is not None:
            name_rows.append(host)
        name_rows.append(page)
        candidates = []
        for base in name_rows:
            candidates.extend(
                (
                    base.locator("div.child-menu-item.click-interactive div.child-menu-name").filter(
                        has_text=re.compile("^" + re.escape(sub) + r"\s*$")
                    ).first,
                    base.locator("div.child-menu-name").filter(has_text=sub).first,
                )
            )
        candidates.extend(
            (
                page.locator(".sidebar-container div.child-menu-name").filter(has_text=sub).first,
                page.locator(".nest-menu .child-menu-name").filter(has_text=sub).first,
                page.locator(".sidebar-container .el-menu-item").filter(has_text=sub).first,
                page.locator(".el-menu-item").filter(has_text=sub).first,
            )
        )
        for child in candidates:
            if child.count() == 0:
                continue
            try:
                child.scroll_into_view_if_needed(timeout=8000)
                child.click(timeout=tmo, force=True)
                time.sleep(0.75)
                _关闭确认信息弹窗()
                print(f"✅ 侧栏已点击「{sub}」")
                return True
            except Exception:
                try:
                    child.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.dispatchEvent(new MouseEvent('click',{bubbles:true})); }"
                    )
                    time.sleep(0.75)
                    _关闭确认信息弹窗()
                    print(f"✅ 侧栏已触达「{sub}」（脚本点击）")
                    return True
                except Exception:
                    continue

        try:
            ok = page.evaluate(
                """(sub, hostXp) => {
                function firstByXPath(xp) {
                    try {
                        const r = document.evaluate(
                            xp, document, null,
                            XPathResult.FIRST_ORDERED_NODE_TYPE, null
                        );
                        return r.singleNodeValue;
                    } catch (e) { return null; }
                }
                const host = hostXp ? firstByXPath(hostXp) : null;
                const scope = (host && host.nodeType === 1) ? host : document.body;
                const rows = scope.querySelectorAll('div.child-menu-item.click-interactive');
                for (const row of rows) {
                    const nm = row.querySelector('div.child-menu-name');
                    const t = (nm ? nm.innerText : row.innerText || '').replace(/\\s+/g, ' ').trim();
                    if (t === sub || t.startsWith(sub)) {
                        row.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
                        return true;
                    }
                }
                const root = document.querySelector('.sidebar-container')
                    || document.querySelector('.el-menu')
                    || document.body;
                const els = root.querySelectorAll('div.child-menu-name, a.el-menu-item, li.el-menu-item');
                for (const el of els) {
                    const t = (el.innerText || '').replace(/\\s+/g, ' ').trim();
                    if (!t) continue;
                    if (t === sub || t.startsWith(sub)) {
                        el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
                        return true;
                    }
                }
                return false;
            }""",
                sub,
                _SIDEBAR_CHILD_MENU_HOST_XPATH,
            )
            if ok:
                time.sleep(0.85)
                _关闭确认信息弹窗()
                print(f"✅ 侧栏「{sub}」已由页面脚本兜底点击（含 XPath 宿主）")
                return True
        except Exception as e:
            print(f"⚠️ 侧栏脚本兜底点击「{sub}」失败：{e}")

        print(f"⚠️ 未在侧栏点到「{sub}」（请核对菜单是否改名或需先展开权限）")
        return False

    def _进入标准工序() -> bool:
        """直接跳转标准工序页面 URL。"""
        print("📂 进入：工艺 -> 标准工序")
        try:
            page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/standard", timeout=15000)
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            time.sleep(1.0)
            _关闭确认信息弹窗()
            print("✅ 已进入「标准工序」(URL 直接跳转)")
            return True
        except Exception as e:
            print(f"⚠️ 进入标准工序失败：{e}")
            return False

    def _标准工序页主表数据行():
        for sel in (
            page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"),
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _标准工序点击左侧树包装() -> bool:
        """标准工序页左侧分类树：展开「非毒性生产」并选中「包装」或其包装变体节点。"""
        tree = None
        for loc in (
            page.locator("#container .el-tree").first,
            page.locator(".el-aside .el-tree").first,
            page.locator(".el-tree").first,
        ):
            try:
                if loc.count() > 0:
                    tree = loc
                    break
            except Exception:
                continue
        if tree is None:
            print("⚠️ 标准工序：未找到左侧 el-tree")
            return False
        parent = tree.locator(".el-tree-node").filter(has_text="非毒性生产").first
        if parent.count() > 0:
            try:
                expanded = parent.evaluate(
                    "el => el.classList.contains('is-expanded') || !!el.querySelector('.is-expanded')"
                )
            except Exception:
                expanded = False
            if not expanded:
                exp = parent.locator(".el-tree-node__expand-icon").first
                if exp.count() > 0:
                    try:
                        exp.click(timeout=5000)
                    except Exception:
                        exp.click(timeout=5000, force=True)
                    time.sleep(0.35)
        candidates = (
            tree.locator(".el-tree-node__content").filter(has_text=re.compile(r"^包装\s*$")).first,
            tree.locator(".el-tree-node__content").filter(has_text=re.compile(r"包装")).first,
            tree.get_by_text("包装", exact=True).first,
            tree.get_by_text(re.compile(r"包装")).first,
        )
        pack = None
        for cand in candidates:
            try:
                if cand.count() > 0:
                    pack = cand
                    break
            except Exception:
                continue
        if pack is None:
            print("⚠️ 标准工序：左侧树未找到「包装」节点")
            return False
        try:
            pack.scroll_into_view_if_needed(timeout=8000)
            pack.click(timeout=8000)
        except Exception:
            pack.click(timeout=8000, force=True)
        time.sleep(0.45)
        print("✅ 标准工序：已点击左侧树「包装」")
        return True

    # 标准工序列表：「包装」行第 11 列操作区第 3 个按钮为「工艺同步」（用户提供 XPath）
    _标准工序包装工艺同步按钮_XPATH = (
        '//*[@id="container"]/div/div[1]/div[2]/div/div[1]/div[1]/div[2]/div/div/div/div[3]/table/tbody/tr[4]/td[11]/div/button[3]'
    )

    def _标准工序点击包装行工艺同步() -> bool:
        """右侧「包装」行点击「工艺同步」：优先用户提供的 XPath，再按行名 + td[11] button[3] 兜底。"""
        _关闭确认信息弹窗()

        def _点击工艺同步按钮(btn) -> bool:
            try:
                btn.scroll_into_view_if_needed(timeout=8000)
                btn.click(timeout=8000)
            except Exception:
                try:
                    btn.click(timeout=8000, force=True)
                except Exception:
                    btn.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
            print("✅ 标准工序：已点击「包装」行的「工艺同步」，等待弹窗…")
            return True

        xp_btn = page.locator(f"xpath={_标准工序包装工艺同步按钮_XPATH}")
        if xp_btn.count() > 0:
            return _点击工艺同步按钮(xp_btn.first)

        rows = _标准工序页主表数据行()
        for i in range(rows.count()):
            row = rows.nth(i)
            name_ok = False
            try:
                for cell in row.locator("td").all():
                    t = (cell.inner_text() or "").strip().replace("\n", " ")
                    if t == "包装":
                        name_ok = True
                        break
            except Exception:
                continue
            if not name_ok:
                continue
            sync = row.locator("td").nth(10).locator("div button").nth(2)
            if sync.count() == 0:
                sync = row.locator("button").filter(has_text="工艺同步").first
            if sync.count() == 0:
                sync = row.locator("button, a, .el-button, span").filter(has_text="工艺同步").first
            if sync.count() == 0:
                continue
            return _点击工艺同步按钮(sync)

        print("⚠️ 标准工序：未找到「包装」行的「工艺同步」按钮（XPath 与按行扫描均失败）")
        return False

    def _等待工艺同步弹窗(max_wait_s=24):
        """
        点击「工艺同步」后等待弹窗就绪。大表（数千行）加载较慢，不用 :visible 过滤 el-dialog。
        以「工艺选择」区或 placeholder 含「物料/物料组」的输入框出现为准。
        """
        t0 = time.monotonic()
        while time.monotonic() - t0 < max_wait_s:
            _关闭确认信息弹窗()
            for loc in (
                page.locator(".el-dialog__wrapper").filter(has_text="工艺选择").last,
                page.locator(".el-dialog__wrapper").filter(has_text="工艺同步").last,
                page.locator(".el-dialog").filter(has_text="工艺选择").last,
                page.get_by_role("dialog").filter(has_text="工艺选择").last,
            ):
                try:
                    if loc.count() > 0 and loc.is_visible():
                        return loc
                except Exception:
                    continue
            for ph in ("请输入物料/物料组", "请输入物料", "物料/物料组", "物料"):
                inp = page.locator(f"input[placeholder*='{ph}']").last
                try:
                    if inp.count() > 0 and inp.is_visible():
                        wrap = page.locator(".el-dialog__wrapper").filter(has=inp).last
                        if wrap.count() > 0:
                            return wrap
                        inner = page.locator(".el-dialog").filter(has=inp).last
                        if inner.count() > 0:
                            return inner
                        return page.locator("body")
                except Exception:
                    continue
            time.sleep(0.12)
        print(f"⚠️ 标准工序：「工艺同步」弹窗未出现（已等待 {max_wait_s}s）")
        return None

    def _工艺同步弹窗物料输入框():
        """工艺同步弹窗内「物料/物料组」筛选框（勿用「工艺名称」框）。"""
        for ph in (
            "请输入物料/物料组",
            "请输入物料",
            "物料/物料组",
        ):
            loc = page.locator(f"input[placeholder*='{ph}']").last
            if loc.count() > 0:
                return loc
        items = page.locator(".el-dialog__wrapper .el-form-item").filter(
            has_text=re.compile(r"物料")
        )
        if items.count() > 0:
            inp = items.last.locator("input.el-input__inner").first
            if inp.count() > 0:
                return inp
        return page.locator(".el-dialog__wrapper input.el-input__inner").last

    def _标准工序弹窗按物料代码查询(dlg, code: str) -> bool:
        code = str(code).strip()
        name_inp = page.locator("input[placeholder*='工艺名称']").last
        if name_inp.count() > 0:
            try:
                name_inp.fill("")
            except Exception:
                pass
        mat_inp = _工艺同步弹窗物料输入框()
        if mat_inp.count() == 0:
            print("⚠️ 标准工序：弹窗内未找到「物料/物料组」输入框")
            return False
        try:
            mat_inp.click(timeout=5000)
            mat_inp.fill(code)
        except Exception:
            mat_inp.click(timeout=5000, force=True)
            mat_inp.fill(code)
        qbtn = None
        if dlg is not None:
            try:
                qbtn = dlg.locator("button:has-text('查询')").first
                if qbtn.count() == 0:
                    qbtn = None
            except Exception:
                qbtn = None
        if qbtn is None or qbtn.count() == 0:
            qbtn = page.locator(".el-dialog__wrapper button:has-text('查询')").last
        if qbtn.count() == 0:
            print("⚠️ 标准工序：弹窗内未找到「查询」按钮")
            return False
        try:
            qbtn.click(timeout=8000)
        except Exception:
            qbtn.click(timeout=8000, force=True)
        print(f"🔎 标准工序工艺同步：已按物料代码查询 {code}")
        loading = page.locator(".el-dialog__wrapper .el-loading-mask").last
        t0 = time.monotonic()
        while time.monotonic() - t0 < 12:
            try:
                if loading.count() == 0 or not loading.is_visible():
                    break
            except Exception:
                break
            time.sleep(0.08)
        time.sleep(0.25)
        return True

    def _工艺同步弹窗选目标行(dlg, code: str):
        """查询后选含当前代码且非 BCP/半成品的行；若无代码匹配则取首条非 BCP。"""
        roots = []
        if dlg is not None:
            roots.append(dlg)
        roots.extend(
            (
                page.locator(".el-dialog__wrapper").filter(has_text="工艺选择").last,
                page.locator(".el-dialog__wrapper").last,
            )
        )
        rows = None
        for root in roots:
            try:
                if root.count() == 0:
                    continue
            except Exception:
                continue
            for sel in (
                root.locator("table.el-table__body tbody tr"),
                root.locator(".el-table__body-wrapper tbody tr"),
            ):
                try:
                    if sel.count() > 0:
                        rows = sel
                        break
                except Exception:
                    continue
            if rows is not None:
                break
        if rows is None or rows.count() == 0:
            return None
        code_s = str(code).strip()
        fallback = None
        for i in range(rows.count()):
            r = rows.nth(i)
            if _行包含半成品或bcp(r):
                continue
            try:
                txt = r.inner_text()
            except Exception:
                txt = ""
            if code_s and code_s in txt:
                return r
            if fallback is None:
                fallback = r
        return fallback

    def _标准工序工艺同步弹窗选行并下一步(code: str) -> bool:
        """工艺同步弹窗：等待打开 → 物料代码查询 → 选非 BCP 行 → 应用工序「包装」→ 下一步。"""
        code = str(code).strip()
        dlg = _等待工艺同步弹窗(max_wait_s=24)
        if dlg is None:
            return False
        print("✅ 标准工序：「工艺同步」弹窗已就绪")
        if not _标准工序弹窗按物料代码查询(dlg, code):
            return False

        target = _工艺同步弹窗选目标行(dlg, code)
        if target is None:
            print(f"⚠️ 代码 {code}：工艺同步弹窗查询后无匹配的非 BCP 行")
            return False
        print(f"✅ 代码 {code}：工艺同步弹窗已选中非 BCP 行")

        sel = target.locator(".el-select").first
        if sel.count() == 0:
            sel = target.locator(".el-input__inner").first
        if sel.count() == 0:
            print(f"⚠️ 代码 {code}：工艺同步行内未找到「应用工序」下拉")
            return False
        try:
            sel.click(timeout=5000)
        except Exception:
            sel.click(timeout=5000, force=True)
        time.sleep(0.8)  # 延长等待下拉展开
        
        # 优先找「包装」
        opt = None
        target_text = "包装"
        for _ in range(12):  # 增加轮询次数
            time.sleep(0.35)
            opt = page.locator(".el-select-dropdown__item").filter(
                has_text=re.compile(r"^包装\s*$")
            ).first
            if opt.count() == 0:
                opt = page.locator(".el-select-dropdown__item").filter(
                    has_text="包装"
                ).first
            if opt.count() > 0:
                try:
                    if opt.is_visible():
                        break
                except Exception:
                    opt = None
            if opt.count() == 0:
                opt = None
        if opt is None:
            # 兜底：选第一个可见选项
            opts = page.locator(".el-select-dropdown__item")
            if opts.count() > 0:
                for i in range(opts.count()):
                    try:
                        candidate = opts.nth(i)
                        if candidate.is_visible():
                            opt = candidate
                            target_text = candidate.text_content().strip() if candidate.text_content() else "未知"
                            break
                    except Exception:
                        continue
        if opt is None or opt.count() == 0:
            print(f"⚠️ 代码 {code}：「应用工序」下拉中未找到任何选项")
            return False
        
        # 多次尝试选择，确保成功
        select_success = False
        for attempt in range(3):
            try:
                opt.scroll_into_view_if_needed(timeout=3000)
                opt.hover()
                time.sleep(0.2)
                opt.click(timeout=5000, force=True)
                time.sleep(0.6)
                
                # 触发 Vue 响应式更新：派发 change 事件
                try:
                    sel.evaluate("""el => {
                        if (el.dispatchEvent) {
                            const event = new Event('change', { bubbles: true });
                            el.dispatchEvent(event);
                        }
                    }""")
                except Exception:
                    pass
                
                # 验证选择结果
                try:
                    selected_val = sel.evaluate("el => el.value")
                    if selected_val and selected_val.strip() and selected_val != "请选择工序":
                        print(f"✅ 代码 {code}：应用工序选择成功 ({selected_val})")
                        select_success = True
                        break
                    else:
                        print(f"⚠️ 代码 {code}：第{attempt+1}次选择后值为空，重试...")
                        # 重新打开下拉
                        sel.click(timeout=3000)
                        time.sleep(0.5)
                except Exception as e:
                    print(f"⚠️ 代码 {code}：验证选择失败 {e}，重试...")
                    sel.click(timeout=3000)
                    time.sleep(0.5)
            except Exception as e:
                print(f"⚠️ 代码 {code}：第{attempt+1}次点击失败 {e}")
                try:
                    opt.evaluate("el => el.click()")
                    time.sleep(0.5)
                except Exception:
                    pass
        
        if not select_success:
            # 最终兜底：直接设置值并触发事件
            print(f"⚠️ 代码 {code}：常规选择失败，尝试直接设置值...")
            try:
                sel.evaluate(f"""el => {{
                    el.value = "{target_text}";
                    if (el.dispatchEvent) {{
                        const event = new Event('input', {{ bubbles: true }});
                        el.dispatchEvent(event);
                        const changeEvent = new Event('change', {{ bubbles: true }});
                        el.dispatchEvent(changeEvent);
                    }}
                }}""")
                time.sleep(0.4)
                selected_val = sel.evaluate("el => el.value")
                if selected_val and selected_val != "请选择工序":
                    print(f"✅ 代码 {code}：应用工序设置成功 ({selected_val})")
                    select_success = True
                else:
                    print(f"❌ 代码 {code}：应用工序选择失败")
                    return False
            except Exception as e:
                print(f"❌ 代码 {code}：应用工序选择失败，错误: {e}")
                return False

        next_btn = dlg.locator("button:has-text('下一步')").first
        if next_btn.count() == 0:
            next_btn = page.locator(".el-dialog__wrapper button:has-text('下一步')").last
        if next_btn.count() == 0:
            print(f"⚠️ 代码 {code}：未找到「下一步」按钮")
            return False
        try:
            next_btn.click(timeout=8000)
        except Exception:
            next_btn.click(timeout=8000, force=True)
        time.sleep(0.55)
        _关闭确认信息弹窗()
        print(f"✅ 代码 {code}：已点击工艺同步「下一步」")
        if not _工艺同步弹窗点击确认(code):
            return False
        return True

    # 工艺同步「工艺确认」步：底部「确认」为 section 内第 2 个 button（用户提供 XPath，非 el-dialog__wrapper）
    _工艺同步工艺确认按钮_XPATH = (
        "/html/body/div[6]/div/div/section/div[2]/div/div/button[2]"
    )

    def _工艺同步弹窗点击确认(code: str, max_wait_s=18) -> bool:
        """「下一步」后的「工艺确认」页：点底部「确认」，并处理可能出现的 MessageBox。"""
        code = str(code).strip()

        def _点确认并收尾(btn, via: str) -> bool:
            try:
                btn.scroll_into_view_if_needed(timeout=6000)
                btn.click(timeout=8000)
            except Exception:
                try:
                    btn.click(timeout=8000, force=True)
                except Exception:
                    btn.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
            time.sleep(0.55)
            _工艺列表工具栏操作后尝试点击确定(14000)
            _关闭确认信息弹窗()
            print(f"✅ 代码 {code}：已点击工艺同步「确认」（{via}）")
            return True

        t0 = time.monotonic()
        while time.monotonic() - t0 < max_wait_s:
            # 勿先关 MessageBox：工艺确认页「确认」在 body/div[6]/section，不在 .el-dialog__wrapper
            xp_btn = page.locator(f"xpath={_工艺同步工艺确认按钮_XPATH}")
            if xp_btn.count() > 0:
                try:
                    if xp_btn.first.is_visible():
                        return _点确认并收尾(xp_btn.first, "XPath")
                except Exception:
                    try:
                        return _点确认并收尾(xp_btn.first, "XPath-force")
                    except Exception:
                        pass

            for loc in (
                page.locator("section").filter(has_text="工艺确认").locator("button").nth(1),
                page.locator("section div button").nth(1),
                page.locator(".el-dialog__wrapper")
                .filter(has_text="工艺确认")
                .locator("button")
                .filter(has_text=re.compile(r"^确认\s*$"))
                .last,
                page.locator(".el-dialog__wrapper")
                .filter(has_text="工艺同步")
                .locator("button")
                .filter(has_text=re.compile(r"^确认\s*$"))
                .last,
                page.locator("button.el-button--primary").filter(
                    has_text=re.compile(r"^确认\s*$")
                ).last,
                page.get_by_role("button", name="确认").last,
            ):
                try:
                    if loc.count() == 0 or not loc.is_visible():
                        continue
                    return _点确认并收尾(loc, "兜底选择器")
                except Exception:
                    continue
            time.sleep(0.12)
        print(f"⚠️ 代码 {code}：工艺同步「工艺确认」页的「确认」按钮未找到")
        return False

    def _标准工序执行包装工艺同步(code: str) -> bool:
        """
        工序记录报表不符并已进入标准工序后：
        左侧树「包装」→「工艺同步」→ 查代码选非 BCP → 下一步 → 确认
        → 工艺管理「待发布」发布非半成品 → 切回「启用中」。
        """
        code = str(code).strip()
        if not code:
            return False
        _关闭确认信息弹窗()
        print(f"🔧 代码 {code}：标准工序 — 包装工艺同步流程…")
        if not _进入标准工序():
            return False
        time.sleep(0.4)
        if not _标准工序点击左侧树包装():
            return False
        if not _标准工序点击包装行工艺同步():
            return False
        if not _标准工序工艺同步弹窗选行并下一步(code):
            return False
        print(f"📂 代码 {code}：工艺同步已确认，进入工艺管理「待发布」发布非半成品…")
        _进入工艺管理()
        return _工艺管理待发布发布非半成品(code)

    def _详情页强制返回工艺管理列表() -> None:
        """不依赖「工艺」筛选框检测：多点几次「返回上一页」类按钮，再面包屑回列表，关遮罩。"""
        _关闭确认信息弹窗()
        rx = re.compile(r"(?:<\s*)?返回\s*上一页|返回上一页")
        backs = page.locator(
            "button, a, .el-button, .el-button--text, span"
        ).filter(has_text=rx)
        for i in range(min(backs.count(), 14)):
            el = backs.nth(i)
            try:
                el.click(timeout=4500, force=True)
                time.sleep(0.5)
            except Exception:
                try:
                    el.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
                    time.sleep(0.5)
                except Exception:
                    continue
        _返回工艺管理列表页()
        time.sleep(0.45)
        _关闭确认信息弹窗()
        try:
            for _ in range(3):
                page.keyboard.press("Escape")
                time.sleep(0.15)
        except Exception:
            pass

    def _校验加工顺序并点击包装再验工序记录报表():
        """
        检查「加工顺序」是否仅一条且为包装（文案形如「1、包装」）；
        符合则点击该「包装」步骤，切到右侧「基本信息」并读取「工序记录报表」是否与期望一致。
        若工序记录报表与期望不符：点击「返回上一页」离开详情，并跳转侧边栏「工艺 → 标准工序」。
        返回 (all_ok, log_lines, navigated_to_standard)；navigated_to_standard 为 True 时表示已离开工艺详情并进入标准工序，
        调用方应跳过偏差修改/工艺升级等仍依赖详情或原列表的步骤。
        """
        expect_report = "RC-9020-01-12 包装生产记录（2026.05.26）"
        lines = []
        all_ok = True
        # 步骤行须「整段」匹配且长度受限；支持「1、包装」「1 包装」「1包装」（序号与名称分列渲染时常见）
        pattern_step_line = re.compile(
            r"^\s*(?:"
            r"\d{1,4}\s*[\u3001、,，.\uFF0E]\s*\S+(?:\s+\S+){0,4}"
            r"|\d{1,4}\s+\S+(?:\s+\S+){0,4}"
            r"|\d{1,4}(?=[^\d\s])\S*(?:\s+\S+){0,4}"
            r")\s*$"
        )
        # 仅用于 Playwright locator 粗筛（后续仍用 pattern_step_line 校验 inner_text）
        pattern_step_hint = re.compile(
            r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*\S|\s+\S+|[^\d\s]\S)"
        )

        def _是加工顺序步骤行文案(tx: str) -> bool:
            tx = (tx or "").strip().replace("\n", " ")
            if len(tx) > 64:
                return False
            return bool(pattern_step_line.match(tx))

        def _是工序项纯名称兜底(tx: str) -> bool:
            """仅用于 li.working-procedure-item：序号在 b.index 未读出时可能只剩「包装」等短名称。"""
            tx = (tx or "").strip().replace("\n", " ")
            if not tx or len(tx) > 16:
                return False
            return bool(re.fullmatch(r"[\u4e00-\u9fff]{1,12}", tx))

        root = page.locator("#container").first
        if root.count() == 0:
            root = page.locator("body")

        # 优先：Vue 工序列表项（用户提供 HTML：li.working-procedure-item + b.index + div）
        step_items_loc = None
        filtered = []
        wp = root.locator("li.working-procedure-item")
        if wp.count() == 0:
            wp = page.locator("li.working-procedure-item")
        if wp.count() > 0:
            texts = []
            for i in range(wp.count()):
                try:
                    tx = _读取工序列表项文案(wp.nth(i)).strip().replace("\n", " ")
                    if _是加工顺序步骤行文案(tx) or _是工序项纯名称兜底(tx):
                        texts.append(tx)
                except Exception:
                    pass
            if texts:
                filtered = texts
                step_items_loc = wp

        # 工艺详情页「加工顺序」列表：用户提供的路径（旧版 ul/span/li）
        if not filtered:
            for xp in (
                "//*[@id='container']/div/div/div/div[2]/div/div[2]/div[1]/div[3]/ul/span/li",
            ):
                loc = page.locator(f"xpath={xp}")
                if loc.count() == 0:
                    continue
                texts = []
                for i in range(loc.count()):
                    try:
                        tx = loc.nth(i).inner_text().strip().replace("\n", " ")
                        if _是加工顺序步骤行文案(tx):
                            texts.append(tx)
                    except Exception:
                        pass
                if texts:
                    filtered = texts
                    step_items_loc = loc
                    break

        def _加工顺序文案_eval():
            """在浏览器内扫文案：步骤列表常在侧栏，未必在 #container 内，故以 body 为主并在「加工顺序」附近兜底。"""
            try:
                return page.evaluate("""() => {
                    const lineRe = /^\\s*(?:\\d{1,4}\\s*[\\u3001、,，.\\uFF0E]\\s*\\S+(?:\\s+\\S+){0,4}|\\d{1,4}\\s+\\S+(?:\\s+\\S+){0,4}|\\d{1,4}(?=[^\\d\\s])\\S*(?:\\s+\\S+){0,4})\\s*$/;
                    const bareRe = /^[\\u4e00-\\u9fff]{1,12}$/;
                    function pushSeen(arr, seen, t) {
                        if (!t || t.length > 64) return;
                        const okNum = lineRe.test(t);
                        const okBare = bareRe.test(t) && t.length <= 16;
                        if (!okNum && !okBare) return;
                        if (seen.has(t)) return;
                        seen.add(t);
                        arr.push({ t, len: t.length });
                    }
                    function collectWorkingProcedure() {
                        const hits = [];
                        const seen = new Set();
                        document.querySelectorAll('li.working-procedure-item').forEach(li => {
                            const idx = li.querySelector('b.index');
                            const div = li.querySelector('div');
                            let t = '';
                            if (idx && div) {
                                const it = (idx.innerText || '').trim();
                                const nt = (div.innerText || '').trim();
                                if (it && nt) t = it + '、' + nt;
                            }
                            if (!t) t = (li.innerText || '').trim().replace(/\\s+/g, ' ');
                            else t = t.replace(/\\s+/g, ' ');
                            pushSeen(hits, seen, t);
                        });
                        return hits;
                    }
                    function scanRoot(rootEl, seen) {
                        const hits = [];
                        rootEl.querySelectorAll(
                            'div, span, li, p, a, button, td, .el-step__title'
                        ).forEach(el => {
                            const t = (el.innerText || '').trim().replace(/\\s+/g, ' ');
                            if (!lineRe.test(t) || t.length > 64) return;
                            if (seen.has(t)) return;
                            seen.add(t);
                            hits.push({ t, len: t.length });
                        });
                        return hits;
                    }
                    let hits = collectWorkingProcedure();
                    const seen = new Set(hits.map(h => h.t));
                    if (hits.length === 0) {
                        hits = scanRoot(document.body, seen);
                    }
                    if (hits.length === 0) {
                        const labels = [...document.body.querySelectorAll('div, span, label')].filter(
                            el => (el.innerText || '').trim() === '加工顺序'
                        );
                        for (const lab of labels) {
                            let p = lab;
                            for (let d = 0; d < 12 && p; d++, p = p.parentElement) {
                                hits = scanRoot(p, seen);
                                if (hits.length) break;
                            }
                            if (hits.length) break;
                        }
                    }
                    hits.sort((a, b) => a.len - b.len);
                    const out = [];
                    const seenOut = new Set();
                    for (const h of hits) {
                        if (seenOut.has(h.t)) continue;
                        seenOut.add(h.t);
                        out.push(h.t);
                    }
                    return out;
                }""")
            except Exception:
                return []

        if not filtered:
            filtered = _加工顺序文案_eval()
        if not filtered:
            broad = (
                "li, .el-menu-item, .el-tree-node__content, .el-timeline-item, "
                ".el-step__title, [role='menuitem'], [role='tab'], "
                "div[class*='step'], div[class*='order'], div[class*='sequence'], "
                "span[class*='title'], .cell"
            )
            raw_items = page.locator(broad).filter(has_text=pattern_step_hint)
            cnt = raw_items.count()
            step_texts = []
            for i in range(cnt):
                try:
                    step_texts.append(raw_items.nth(i).inner_text().strip().replace("\n", " "))
                except Exception:
                    step_texts.append("")
            filtered = [t for t in step_texts if _是加工顺序步骤行文案(t)]

        # 兜底：有些页面能看到的就是单条工序节点，若实际只剩 1 条且不含包装，跳转标准工序处理。
        if len(filtered) == 1 and "包装" not in filtered[0]:
            only = filtered[0]
            lines.append(f"❌ 加工顺序：仅 1 条但不为包装，实际：{only!r}")
            lines.append("🔧 跳转标准工序页面执行更新…")
            return False, lines, False

        if not filtered:
            hdr = page.locator("text=加工顺序").first
            if hdr.count() > 0:
                for xp in (
                    "xpath=ancestor::div[contains(@class,'el-card')][1]",
                    "xpath=ancestor::div[contains(@class,'panel')][1]",
                    "xpath=ancestor::div[contains(@class,'aside')][1]",
                    "xpath=ancestor::div[position()<=14]",
                ):
                    panel = hdr.locator(xp)
                    if panel.count() == 0:
                        continue
                    lis = panel.first.locator("div, span, li").filter(has_text=pattern_step_hint)
                    for i in range(min(lis.count(), 40)):
                        try:
                            tx = lis.nth(i).inner_text().strip().replace("\n", " ")
                            if _是加工顺序步骤行文案(tx):
                                filtered.append(tx)
                        except Exception:
                            pass
                    if filtered:
                        break

        seen = set()
        uniq_texts = []
        for t in filtered:
            key = t[:48]
            if key in seen:
                continue
            seen.add(key)
            uniq_texts.append(t)
        filtered = uniq_texts

        click_pkg_ok = False
        if len(filtered) != 1:
            all_ok = False
            lines.append(f"❌ 加工顺序：期望仅 1 条（序号、名称），实际收集 {len(filtered)} 条：{filtered!r}")
        else:
            only = filtered[0]
            if "包装" not in only:
                all_ok = False
                lines.append(f"❌ 加工顺序：唯一项不为包装，实际：{only!r}")
                lines.append("ℹ️ 此类情况不在启用中阶段跳转标准工序，改在待发布阶段处理")
                return False, lines, False
            else:
                lines.append(f"✅ 加工顺序：仅 1 条且含包装 — {only!r}")
                click_pkg = None
                if step_items_loc is not None:
                    cand = step_items_loc.filter(has_text=only).first
                    if cand.count() > 0:
                        click_pkg = cand
                if click_pkg is None:
                    click_pkg = root.get_by_text(only, exact=True).first
                if click_pkg.count() == 0:
                    click_pkg = root.locator("li.working-procedure-item").filter(has_text="包装").first
                if click_pkg.count() == 0:
                    click_pkg = root.locator("li, .el-menu-item, .el-tree-node__content, div, span").filter(
                        has_text=re.compile(
                            r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*包装|\s+包装|(?=[^\d\s])包装)"
                        )
                    ).first
                if click_pkg.count() == 0:
                    click_pkg = page.get_by_text(
                        re.compile(r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*包装|\s+包装|(?=[^\d\s])包装)")
                    ).first
                if click_pkg.count() > 0:
                    try:
                        click_pkg.scroll_into_view_if_needed(timeout=6000)
                        click_pkg.click(timeout=6000)
                        time.sleep(0.55)
                        click_pkg_ok = True
                    except Exception:
                        try:
                            click_pkg.evaluate(
                                "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                            )
                            time.sleep(0.55)
                            click_pkg_ok = True
                        except Exception as e:
                            all_ok = False
                            lines.append(f"❌ 点击加工顺序「包装」失败：{e}")
                else:
                    all_ok = False
                    lines.append("❌ 未定位到可点击的「包装」加工顺序项")

        if not click_pkg_ok:
            lines.append("ℹ️ 「工序记录报表」：未满足「仅一条包装」或未成功点击包装，跳过该项校验")
            return all_ok, lines, False

        lines.append("ℹ️ 已点击加工顺序「包装」，在「基本信息」中核对「工序记录报表」…")
        tab = page.locator(".el-tabs__item").filter(has_text="基本信息").first
        if tab.count() > 0:
            try:
                tab.click(timeout=5000)
                time.sleep(0.4)
            except Exception:
                pass

        time.sleep(0.35)
        item = _取表单项按标签("工序记录报表")
        if item.count() == 0:
            all_ok = False
            lines.append("❌ 「工序记录报表」：未找到表单项")
            return all_ok, lines, False

        actual = _读取表单项下拉展示(item)
        ok_r = _工序记录报表严格匹配期望(actual, expect_report)
        if not ok_r:
            all_ok = False
        mark = "✅" if ok_r else "❌"
        lines.append(f"{mark} 「工序记录报表」展示：{actual!r} — 期望：{expect_report!r}")
        if not ok_r:
            lines.append(
                "❌ 「工序记录报表」强行校验不通过：须与期望全文一致（已禁用宽松前缀/包含匹配）"
            )
        if ok_r:
            return all_ok, lines, False

        lines.append(
            "🔧 「工序记录报表」与期望不符，标记需执行工艺升级"
        )
        return all_ok, lines, True

    def _详情页尝试点击返回上一页() -> bool:
        """工艺详情顶栏常见「返回上一页」，优先于面包屑 / 浏览器后退。"""
        _关闭确认信息弹窗()
        candidates = (
            page.get_by_role("button", name="返回上一页"),
            page.locator("button").filter(has_text="返回上一页"),
            page.locator("a").filter(has_text="返回上一页"),
            page.locator(".el-button").filter(has_text="返回上一页"),
            page.locator("span").filter(has_text="返回上一页"),
        )
        for loc in candidates:
            try:
                if loc.count() == 0:
                    continue
                el = loc.first
                if not el.is_visible():
                    continue
                el.scroll_into_view_if_needed(timeout=5000)
                try:
                    el.click(timeout=6000)
                except Exception:
                    el.evaluate(
                        "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                    )
                time.sleep(0.55)
                if _等待工艺管理页就绪(12000):
                    return True
            except Exception:
                continue
        return False

    def _进入产品bom待发布页签():
        """从其它模块回到「产品BOM」并切到「待发布」（与流程入口一致）。"""
        _关闭确认信息弹窗()
        page.click("b.quick-name:text('生产管理')", timeout=8000)
        time.sleep(0.35)
        page.click("span.title:text('工艺')", timeout=8000)
        time.sleep(0.35)
        page.click("div.child-menu-name:text('产品BOM')", timeout=8000)
        time.sleep(0.55)
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.6)
        _关闭确认信息弹窗()

    def _bom待发布重头查询所有代码(excel_codes):
        """待发布页下按 Excel 顺序逐条填入物料代码并查询（不编辑）。"""
        for ridx, c in enumerate(excel_codes, start=1):
            _关闭确认信息弹窗()
            try:
                bom_code_input.click(timeout=5000)
            except Exception:
                bom_code_input.click(timeout=5000, force=True)
            bom_code_input.fill(c)
            try:
                page.click("button:has-text('查询')", timeout=5000)
            except Exception:
                page.click("button:has-text('查询')", timeout=5000, force=True)
            print(f"🔎 待发布重头查询（{ridx}/{len(excel_codes)}）：{c}")
            time.sleep(1.0)

    def _返回工艺管理列表页():
        """详情页点击工艺编号后需回到列表，否则下一轮无法填「工艺」查询。"""
        _关闭确认信息弹窗()
        scoped = page.locator(".el-breadcrumb").locator("a").filter(has_text="工艺管理")
        if scoped.count() > 0:
            crumb = scoped.last
        else:
            crumb = page.locator(".el-breadcrumb__item").filter(has_text="工艺管理").locator("a").first
        if crumb.count() > 0:
            try:
                crumb.click(timeout=6000)
                time.sleep(0.75)
                if _等待工艺管理页就绪(12000):
                    return
            except Exception:
                pass
        try:
            page.go_back(timeout=10000)
            time.sleep(0.65)
        except Exception:
            pass
        _等待工艺管理页就绪(12000)

    def _工艺管理点击列表工具栏按钮(
        button_text: str, *, expect_follow_dialog: bool = True
    ) -> bool:
        """工艺管理列表 `#container` 内横向按钮（如 偏差修改、工艺升级、发布）。"""
        _关闭确认信息弹窗()
        scoped = page.locator("#container")
        bt = (button_text or "").strip()
        groups = (
            scoped.get_by_role("button", name=bt),
            scoped.locator("button.el-button").filter(has_text=bt),
            scoped.locator("button").filter(has_text=bt),
            scoped.locator(".el-button").filter(has_text=bt),
            page.get_by_role("button", name=bt),
            page.locator("button.el-button").filter(has_text=bt),
        )

        def _try_click(btn) -> bool:
            try:
                if not btn.is_visible():
                    return False
                try:
                    if not btn.is_enabled():
                        return False
                except Exception:
                    pass
                btn.scroll_into_view_if_needed(timeout=6000)
                btn.click(timeout=8000)
                return True
            except Exception:
                try:
                    btn.evaluate(
                        "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                    )
                    return True
                except Exception:
                    return False

        for grp in groups:
            try:
                n = grp.count()
            except Exception:
                continue
            for i in range(n):
                btn = grp.nth(i)
                if not _try_click(btn):
                    continue
                saw_follow = False
                follow_selectors = (
                    ".el-message-box__wrapper",
                    ".el-dialog__wrapper",
                    ".el-overlay-dialog",
                    ".el-dialog",
                    "[role='dialog']",
                )
                wait_s = 14.0 if expect_follow_dialog else 2.0
                deadline = time.time() + wait_s
                while time.time() < deadline:
                    try:
                        role_dlgs = page.get_by_role("dialog")
                        for j in range(min(role_dlgs.count(), 12)):
                            try:
                                if role_dlgs.nth(j).is_visible():
                                    saw_follow = True
                                    break
                            except Exception:
                                continue
                    except Exception:
                        pass
                    if saw_follow:
                        break
                    for sel in follow_selectors:
                        locs = page.locator(sel)
                        for j in range(min(locs.count(), 12)):
                            try:
                                if locs.nth(j).is_visible():
                                    saw_follow = True
                                    break
                            except Exception:
                                continue
                        if saw_follow:
                            break
                    if saw_follow:
                        break
                    time.sleep(0.12)
                if saw_follow:
                    print(f"✅ 已点击「{bt}」（已出现确认框或对话框）")
                elif expect_follow_dialog:
                    print(
                        f"⚠️ 已派发「{bt}」点击，但在约 {int(wait_s)}s 内仍未检测到可见对话框；"
                        "若界面较慢或样式不同请人工点此按钮并确认"
                    )
                else:
                    print(f"✅ 已点击「{bt}」（无后续确认框，视为发布已提交）")
                return True
        print(f"⚠️ 未找到可点击的「{bt}」按钮（可见且可用）")
        return False

    def _工艺管理点击偏差修改() -> bool:
        return _工艺管理点击列表工具栏按钮("偏差修改")

    def _工艺管理点击工艺升级() -> bool:
        return _工艺管理点击列表工具栏按钮("工艺升级")

    def _工艺列表工具栏操作后尝试点击确定(timeout_ms: int = 14000) -> bool:
        """
        操作后若出现 MessageBox / Dialog 则点「确定」。
        返回是否曾检测到并处理过对话框（无框则快速返回 False，不阻塞）。
        """
        start = time.time()
        deadline = start + timeout_ms / 1000.0
        idle_rounds = 0
        handled = False

        def _任意可见对话框() -> bool:
            try:
                dlgs = page.get_by_role("dialog")
                for i in range(min(dlgs.count(), 14)):
                    try:
                        if dlgs.nth(i).is_visible():
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
            try:
                if page.locator(".el-message-box__wrapper:visible").count() > 0:
                    return True
            except Exception:
                pass
            return False

        while time.time() < deadline:
            had_ui = _任意可见对话框()
            if not had_ui:
                idle_rounds += 1
                if time.time() - start > 1.25 and idle_rounds >= 18:
                    break
            else:
                idle_rounds = 0

            _关闭确认信息弹窗()
            wrappers = page.locator(".el-dialog__wrapper")
            for i in range(min(wrappers.count(), 10)):
                w = wrappers.nth(i)
                try:
                    if not w.is_visible():
                        continue
                except Exception:
                    continue
                btn = w.locator(".el-dialog__footer button.el-button--primary").first
                if btn.count() == 0:
                    btn = w.locator(".el-dialog__footer button").filter(has_text=re.compile("^(确定|确认)$")).first
                if btn.count() > 0:
                    try:
                        btn.click(timeout=5000)
                        time.sleep(0.55)
                        _关闭确认信息弹窗()
                        handled = True
                        return handled
                    except Exception:
                        pass
            time.sleep(0.12)
        return handled

    def _工艺管理切换启用中页签() -> bool:
        """工艺管理子页签「启用中」：标准工序发布完成后切回，便于继续按代码查询检视。"""
        _关闭确认信息弹窗()
        for shell in (page.locator("#container"), page):
            tab = shell.locator("div.el-tabs__item").filter(has_text="启用中").first
            if tab.count() == 0:
                continue
            try:
                if not tab.is_visible():
                    continue
                tab.scroll_into_view_if_needed(timeout=6000)
                tab.click(timeout=6000)
                time.sleep(0.45)
                print("✅ 已切回工艺管理「启用中」页签")
                return True
            except Exception:
                continue
        print("⚠️ 未能切换到工艺管理「启用中」页签")
        return False

    def _启用中页签():
        _工艺管理切换待发布页签()

    def _工艺管理切换待发布页签() -> bool:
        """工艺管理子页签「待发布(…)」：与产品 BOM 的待发布不是同一套页签。"""
        _关闭确认信息弹窗()
        for shell in (page.locator("#container"), page):
            tab = shell.locator("div.el-tabs__item").filter(has_text="待发布").first
            if tab.count() == 0:
                continue
            try:
                if not tab.is_visible():
                    continue
                tab.scroll_into_view_if_needed(timeout=6000)
                tab.click(timeout=6000)
                time.sleep(0.65)
                return True
            except Exception:
                continue
        return False

    def _工艺管理待发布查询并打开编辑(code: str) -> bool:
        """
        偏差修改提交后工艺常落在「待发布」：需先切该页签、用工艺条件查询，再点行内「编辑」进入可改表单。
        """
        if not _工艺管理切换待发布页签():
            print(f"⚠️ 代码 {code}：未找到或未点开工艺管理「待发布」页签")
            return False
        _关闭确认信息弹窗()
        proc_input = _工艺搜索输入框()
        qbtn = _工艺管理查询按钮()
        if not _工艺筛选框写入文本(proc_input, code):
            try:
                proc_input.click(timeout=8000, force=True)
            except Exception:
                pass
            proc_input.fill(code)
        try:
            qbtn.click(timeout=8000)
        except Exception:
            _关闭确认信息弹窗()
            qbtn = _工艺管理查询按钮()
            qbtn.click(timeout=8000, force=True)
        time.sleep(1.0)
        rows_loc = _工艺管理页表格数据行()
        for _ in range(35):
            if rows_loc.count() > 0:
                break
            time.sleep(0.15)
            rows_loc = _工艺管理页表格数据行()
        if rows_loc.count() == 0:
            print(f"⚠️ 代码 {code}：工艺管理「待发布」下查询无结果，无法点编辑")
            return False
        target = None
        tidx = None
        n = rows_loc.count()
        for i in range(n):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                target, tidx = r, i
                break
        if target is None or tidx is None:
            print(f"⚠️ 代码 {code}：待发布查询结果均为半成品/BCP，跳过编辑")
            return False
        if not _勾选并点击编辑(target, tidx):
            print(f"⚠️ 代码 {code}：待发布列表未能勾选并点击「编辑」")
            return False
        print(f"✅ 代码 {code}：已从工艺管理「待发布」进入编辑页")
        time.sleep(0.75)
        return True

    def _工艺管理启用中无非半成品则待发布编辑(code: str) -> bool:
        """
        「启用中」查不到可处理的非半成品时：切「待发布」→ 按代码查询 → 选非 BCP 行点「编辑」
        → 自动修正并发布 → 切回「启用中」。
        """
        code = str(code).strip()
        print(
            f"ℹ️ 代码 {code}：「启用中」未找到非半成品，"
            f"改在「待发布」查询并点「编辑」…"
        )
        if not _工艺管理待发布查询并打开编辑(code):
            print(f"⚠️ 代码 {code}：「待发布」未能打开编辑（无结果或均为 BCP）")
            _工艺管理切换待发布页签()
            return False
        _工艺管理待发布编辑后修正并发布(code)
        return True

    def _工艺管理待发布发布非半成品(code: str) -> bool:
        """工艺管理「待发布」：查询 → 勾选非 BCP 行发布 → 成功后切回「启用中」。"""
        code = str(code).strip()
        if not _工艺管理切换待发布页签():
            print(f"⚠️ 代码 {code}：未能打开工艺管理「待发布」页签")
            return False
        _关闭确认信息弹窗()
        proc_r = _工艺搜索输入框()
        qbtn_r = _工艺管理查询按钮()
        if not _工艺筛选框写入文本(proc_r, code):
            try:
                proc_r.click(timeout=8000, force=True)
            except Exception:
                pass
            proc_r.fill(code)
        try:
            qbtn_r.click(timeout=8000)
        except Exception:
            _关闭确认信息弹窗()
            qbtn_r = _工艺管理查询按钮()
            qbtn_r.click(timeout=8000, force=True)
        print(f"🔎 代码 {code}：工艺管理「待发布」查询…")
        time.sleep(0.85)
        rows_r = _工艺管理页表格数据行()
        for _ in range(25):
            if rows_r.count() > 0:
                break
            time.sleep(0.12)
            rows_r = _工艺管理页表格数据行()
        if rows_r.count() == 0:
            print(f"⚠️ 代码 {code}：「待发布」查询无结果，无法发布")
            return False
        pub_row, pub_idx = _工艺管理选首条非半成品行(rows_r)
        if pub_row is None or pub_idx is None:
            print(f"⚠️ 代码 {code}：「待发布」查询结果均为半成品/BCP，跳过发布")
            return False
        if not _勾选表格行首列(pub_row, pub_idx, use_bom_row_xpath=False):
            print(f"⚠️ 代码 {code}：「待发布」发布前勾选失败")
            return False
        time.sleep(0.35)
        if _工艺管理点击列表工具栏按钮("发布", expect_follow_dialog=False):
            _工艺列表工具栏操作后尝试点击确定(2500)
            _关闭确认信息弹窗()
            time.sleep(0.35)
            print(f"✅ 代码 {code}：已在工艺管理「待发布」完成发布（非半成品行，无确认框亦视为成功）")
            _工艺管理切换待发布页签()
            return True
        print(
            f"⚠️ 代码 {code}：未点到可用的「发布」按钮"
            f"（可能需先保存、未勾选或按钮禁用）"
        )
        return False

    def _进入工艺管理():
        """
        审核结束后可能仍停留在「工艺 > 产品BOM」等页，`b.quick-name:生产管理` 不一定可见。
        顺序：可先关 MessageBox → 点「工艺管理」→ 展开「工艺」→ 兜底「生产管理」。
        以「工艺」筛选框出现为准（排除 BOM 的物料代码框），避免误以为已跳转。
        """
        print("📂 审核完成后进入：工艺 -> 工艺管理（按需展开侧边栏）")
        _关闭确认信息弹窗()
        tmo = 15000
        child = page.locator("div.child-menu-name:text('工艺管理')").first

        def _尝试点击工艺管理() -> bool:
            try:
                if child.count() == 0:
                    return False
                child.scroll_into_view_if_needed(timeout=8000)
                child.click(timeout=tmo, force=True)
                time.sleep(0.65)
                _关闭确认信息弹窗()
                _启用中页签()
                return _等待工艺管理页就绪(15000)
            except Exception:
                return False

        if _尝试点击工艺管理():
            return

        try:
            page.locator("span.title:text('工艺')").first.scroll_into_view_if_needed(timeout=8000)
            page.locator("span.title:text('工艺')").first.click(timeout=tmo)
            time.sleep(0.4)
        except Exception:
            pass

        if _尝试点击工艺管理():
            return

        if _侧边点击一级菜单("生产管理", timeout_ms=tmo):
            time.sleep(0.4)
        try:
            page.locator("span.title:text('工艺')").first.click(timeout=tmo)
            time.sleep(0.4)
        except Exception:
            pass
        _关闭确认信息弹窗()
        try:
            child.scroll_into_view_if_needed(timeout=8000)
            child.click(timeout=tmo, force=True)
        except Exception as e:
            raise RuntimeError("无法点击侧边菜单「工艺管理」") from e
        time.sleep(0.65)
        _关闭确认信息弹窗()
        _启用中页签()
        _等待工艺搜索输入可编辑(1500)
        if _等待工艺管理页就绪(20000):
            return
        print("⚠️ 进入工艺管理未就绪，重试完整路径…")
        _关闭确认信息弹窗()
        _侧边点击一级菜单("生产管理")
        time.sleep(0.45)
        page.locator("span.title:text('工艺')").first.click(timeout=tmo)
        time.sleep(0.45)
        _关闭确认信息弹窗()
        child.scroll_into_view_if_needed(timeout=8000)
        child.click(timeout=tmo, force=True)
        time.sleep(0.65)
        _关闭确认信息弹窗()
        _启用中页签()
        if not _等待工艺管理页就绪(20000):
            raise RuntimeError(
                "未能进入「工艺管理」：关闭确认弹窗后仍未出现「工艺」筛选输入框（已排除「请输入物料代码」）。"
            )

    def _工艺管理详情修正并重验(code: str):
        """
        列表勾选后执行「偏差修改」或「工艺升级」等：等待详情 → 自动修正 → 复检。
        返回 (detail_ok, step_ok)。
        """
        print(
            f"   [{code}] (1/3) 等待工艺详情表单就绪"
            f"（操作后页面通常已在详情，无需再点工艺编号）…"
        )
        time.sleep(0.85)
        if not _等待工艺详情表单就绪(20000):
            print(
                f"⚠️ 代码 {code}：(1/3) 超时：未检测到详情表单；"
                f"若界面仍在列表请先手工进入该工艺详情后再跑本轮"
            )
            return False, False
        print(f"   [{code}]      ✅ 表单已就绪")
        fix_ok = _尝试修复工艺详情页(code)
        return fix_ok, fix_ok

    def _工艺管理待发布编辑后修正并发布(code: str) -> None:
        """
        从工艺管理「待发布」列表进入编辑且表单已打开后：
        检查/修正三项报表与加工顺序；修正通过则回列表发布，不符则跳转标准工序更新。
        """
        print(f"🔧 代码 {code}：待发布编辑页 — 检查、自动修正与保存复检…")
        detail_ok, step_ok = _工艺管理详情修正并重验(code)
        if detail_ok and step_ok:
            print(f"✅ 代码 {code}：待发布编辑页修正后校验通过")
            print(f"📤 代码 {code}：返回工艺管理列表并在「待发布」下尝试发布…")
            if not _详情页尝试点击返回上一页():
                _返回工艺管理列表页()
            else:
                time.sleep(0.35)
                _关闭确认信息弹窗()
                if not _等待工艺管理页就绪(12000):
                    _返回工艺管理列表页()
            time.sleep(0.55)
            _关闭确认信息弹窗()
            _工艺管理待发布发布非半成品(code)
        else:
            print(
                f"⚠️ 代码 {code}：待发布编辑页修正后仍有不符，跳转标准工序更新…"
            )
            _详情页尝试点击返回上一页()
            _进入标准工序()
            if _标准工序执行包装工艺同步(code):
                print(f"✅ 代码 {code}：标准工序工艺同步已完成")
            else:
                print(f"⚠️ 代码 {code}：标准工序工艺同步未完成，请人工核对")

    def _工艺管理待发布依次处理(codes):
        """工艺管理「待发布」：按代码查询，进入编辑后修正保存，最后回列表发布。"""
        _进入工艺管理()
        if not _工艺管理切换待发布页签():
            print("⚠️ 未能切换到工艺管理「待发布」页签")
            return
        for idx, code in enumerate(codes, start=1):
            print(f"🔎 待发布处理（{idx}/{len(codes)}）：{code}")
            try:
                if not _工艺管理待发布查询并打开编辑(code):
                    print(f"⚠️ 代码 {code}：待发布查询或编辑未成功，跳过")
                    continue
                _工艺管理待发布编辑后修正并发布(code)
            except Exception as e:
                print(f"⚠️ 代码 {code}：待发布处理异常，跳过（{e}）")
                try:
                    _返回工艺管理列表页()
                except Exception:
                    pass

    def _工艺管理依次搜索并点击工艺编号(excel_codes):
        """按 Excel 代码依次在「工艺」条件查询：先检视是否存在；不符则优先「偏差修改」修正，不行再「工艺升级」。"""
        _进入工艺管理()
        for gidx, code in enumerate(excel_codes, start=1):
            _关闭确认信息弹窗()
            _工艺管理切换启用中页签()
            if not _等待工艺管理页就绪(6000):
                _进入工艺管理()
                _工艺管理切换启用中页签()
            proc_input = _工艺搜索输入框()
            qbtn = _工艺管理查询按钮()
            try:
                proc_input.click(timeout=2500)
            except Exception:
                try:
                    proc_input.click(timeout=2500, force=True)
                except Exception:
                    pass
            proc_input.fill(code)
            try:
                qbtn.click(timeout=2500)
            except Exception:
                _关闭确认信息弹窗()
                qbtn = _工艺管理查询按钮()
                qbtn.click(timeout=2500, force=True)
            print(f"🔎 工艺管理查询（{gidx}/{len(excel_codes)}）：{code}")
            time.sleep(1.0)
            rows_loc = _工艺管理页表格数据行()
            for _ in range(35):
                if rows_loc.count() > 0:
                    break
                time.sleep(0.15)
                rows_loc = _工艺管理页表格数据行()
            if rows_loc.count() == 0:
                print(f"ℹ️ 代码 {code}：「启用中」无查询结果，跳到下一个代码")
                continue
            print(
                f"✅ 工艺管理「启用中」存在查询结果：共 {rows_loc.count()} 行，继续检视（{code}）"
            )
            target = None
            target_row_index = None
            n = rows_loc.count()
            for i in range(n):
                r = rows_loc.nth(i)
                if not _行包含半成品或bcp(r):
                    target = r
                    target_row_index = i
                    break
            if target is None:
                print(f"ℹ️ 代码 {code}：「启用中」查询结果均为半成品/BCP，跳到下一个代码")
                continue
            if not _点击目标行的工艺编号(target, code):
                print(f"⚠️ 工艺管理：未能点击工艺编号（{code}）")
                continue
            print(f"✅ 已点击工艺编号（{code}，非半成品行）")
            time.sleep(2.0)  # 等待页面跳转
            detail_ok = True
            step_ok = True
            skip_deviation = False
            if not _等待工艺详情表单就绪(18000):
                print(f"⚠️ 代码 {code}：未检测到工艺详情表单，跳过此代码")
                _详情页尝试点击返回上一页()
                continue
            else:
                ok3, detail_lines = _校验工艺基本信息三项报表字段()
                for ln in detail_lines:
                    print(ln)
                detail_ok = ok3
                if ok3:
                    print(f"✅ 代码 {code}：批记录报表 / 指令报表 / 指令参数记录 均与期望一致（含截断宽松匹配）")
                else:
                    print(f"⚠️ 代码 {code}：上述三项与期望不一致或缺少表单项，请人工核对")
                ok_step, step_lines, skip_deviation = _校验加工顺序并点击包装再验工序记录报表()
                for ln in step_lines:
                    print(ln)
                step_ok = ok_step
                if skip_deviation:
                    step_ok = False
                if ok_step and not skip_deviation:
                    print(
                        f"✅ 代码 {code}：加工顺序（单条包装）及工序记录报表校验通过（含截断宽松匹配）"
                    )
                elif skip_deviation:
                    print(
                        f"❌ 代码 {code}：工序记录报表强行校验不通过，需勾选并点击工艺升级"
                    )
                else:
                    print(f"⚠️ 代码 {code}：加工顺序或工序记录报表与期望不符，请人工核对")

            # 加工顺序不为包装：跳转标准工序执行更新
            is_not_pkg = "不为包装" in " ".join(step_lines)
            if is_not_pkg:
                print(f"🔧 代码 {code}：加工顺序不为包装，跳转标准工序执行更新…")
                try:
                    if not _详情页尝试点击返回上一页():
                        _返回工艺管理列表页()
                    time.sleep(0.5)
                    _进入标准工序()
                    if _标准工序执行包装工艺同步(code):
                        print(f"✅ 代码 {code}：标准工序工艺同步已完成")
                    else:
                        print(f"⚠️ 代码 {code}：标准工序工艺同步未完成")
                except Exception as e:
                    print(f"⚠️ 代码 {code}：标准工序跳转异常（{e}）")
                continue

            if skip_deviation or not detail_ok or not step_ok:
                cause = "工序记录报表不符" if skip_deviation else "初检未通过"
                print(
                    f"🔧 代码 {code}：{cause}，返回列表 → 勾选 → 工艺升级 → 等弹窗 → 返回上一页"
                )
                try:
                    if not _详情页尝试点击返回上一页():
                        _返回工艺管理列表页()
                    else:
                        time.sleep(0.35)
                        _关闭确认信息弹窗()
                        if not _等待工艺管理页就绪(12000):
                            _返回工艺管理列表页()
                    time.sleep(0.55)
                    _关闭确认信息弹窗()
                    rows_skip = _工艺管理页表格数据行()
                    for _ in range(15):
                        if rows_skip.count() > 0:
                            break
                        time.sleep(0.2)
                        rows_skip = _工艺管理页表格数据行()
                    if target_row_index is not None and rows_skip.count() > target_row_index:
                        pick_skip = rows_skip.nth(target_row_index)
                        if _勾选表格行首列(pick_skip, target_row_index, use_bom_row_xpath=False):
                            time.sleep(0.35)
                            if _工艺管理点击工艺升级():
                                _工艺列表工具栏操作后尝试点击确定(16000)
                                time.sleep(0.75)
                                _关闭确认信息弹窗()
                                print(f"✅ 代码 {code}：工艺升级已完成")
                                if not _详情页尝试点击返回上一页():
                                    _返回工艺管理列表页()
                                else:
                                    time.sleep(0.35)
                                    _关闭确认信息弹窗()
                                print(f"✅ 代码 {code}：已返回列表，等待后续统一在待发布处理")
                            else:
                                print(f"⚠️ 代码 {code}：未能点击「工艺升级」，跳过")
                        else:
                            print(f"⚠️ 代码 {code}：勾选失败，跳过")
                    else:
                        print(f"⚠️ 代码 {code}：返回列表后无法定位原数据行，跳过")
                except Exception as e:
                    print(f"⚠️ 代码 {code}：处理异常，跳过（{e}）")
                    try:
                        _返回工艺管理列表页()
                    except Exception:
                        pass
            else:
                # 校验全部通过才需要主动返回列表（分支内已自行返回）
                _返回工艺管理列表页()

    print(
        "📋 工艺管理所有代码已查询完毕，统一跳转「待发布」阶段按同一批代码处理…"
    )
    try:
        _工艺管理切换待发布页签()
        _工艺管理待发布依次处理(excel_codes)
    except Exception as e:
        print(f"⚠️ 跳转工艺管理待发布并处理失败：{e}")

    processed_any = False
    for idx, code in enumerate(codes, start=1):
        # 搜索之前切换到「待发布」
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.6)

        bom_code_input.click(timeout=5000)
        bom_code_input.fill(code)
        page.click("button:has-text('查询')", timeout=5000)
        print(f"🔎 查询（{idx}/{len(codes)}）：{code}")
        time.sleep(1.5)

        rows_loc = _bom主表数据行()
        row_count = rows_loc.count()
        if row_count == 0:
            print("无需发布 查询下一条")
            continue
        print(f"📌 查询结果行数：{row_count}（主表体，已排除固定列重复）")

        row, chosen_row_index = _bom选择非半成品目标行(rows_loc)
        if row is None or chosen_row_index is None:
            print("⏭️ 查询结果均为半成品/BCP，查询下一条")
            continue

        ok = _勾选并点击编辑(row, list_row_index=chosen_row_index)
        if not ok:
            raise RuntimeError("未找到可点击的编辑入口")
        print("✅ 已勾选并点击编辑")
        _进入编辑后检查投料工位与主料()
        _提交编辑后回到列表并发布当前代码(code)
        processed_any = True
        continue

    if not processed_any:
        print("⚠️ Excel 代码已遍历完，未找到可编辑的非半成品单行结果")
    else:
        print("✅ Excel 代码本轮编辑并发布流程已跑完")

    print("开始待审核：按 Excel 从第一条代码起查询…")
    _待审核依次审核(codes)

    print("进入工艺管理启用中：按 Excel 依次查询并检查/修正…")
    _工艺管理依次搜索并点击工艺编号(codes)

    print("开始处理工艺管理待发布：按 Excel 依次查询、编辑、保存、再发布…")
    _工艺管理待发布依次处理(codes)

    _记录日志("更新计划", codes)


def 更新boom(page):
    print("已选择：更新boom")
    codes = _输入数字代码列表("请输入一个或多个代码（逗号/空格分隔）：")
    if not codes:
        print("未输入代码，退出")
        return

    print(f"共 {len(codes)} 条代码待处理：{codes}")

    # 直接跳转到产品库存页的待发布，搜索并发布
    print("📂 跳转：产品库存页…")
    page.goto("http://111.10.250.16:9803/#/produce/craft/product/inventory", timeout=15000)
    time.sleep(2.0)
    
    # 点击「待发布」
    page.click("div.el-tabs__item:text('待发布')", timeout=8000)
    print("✅ 已点击「待发布」")
    time.sleep(1.0)
    
    for idx, code in enumerate(codes, start=1):
        print(f"🔎 搜索（{idx}/{len(codes)}）：{code}")
        # 搜索
        search_inp = page.locator("input[placeholder*='请输入'], input[placeholder*='物料'], input[placeholder*='代码']").first
        if search_inp.count() == 0:
            search_inp = page.locator("input.el-input__inner").first
        if search_inp.count() > 0:
            try:
                search_inp.click(timeout=3000)
                search_inp.fill(str(code), timeout=5000)
                page.keyboard.press("Enter")
                time.sleep(1.0)
            except Exception as e:
                print(f"⚠️ 搜索失败: {e}")
                continue
        
        # 查找结果行并勾选发布
        rows = page.locator("tbody tr").all()
        if not rows:
            rows = page.locator(".el-table__body-wrapper tbody tr").all()
        if not rows:
            print(f"⚠️ 代码 {code}：无搜索结果，跳过")
            continue
        
        target_row = None
        for tr in rows:
            try:
                row_text = tr.inner_text()
            except Exception:
                continue
            if not row_text.strip():
                continue
            if "半成品" in row_text or "BCP" in row_text.lower():
                continue
            target_row = tr
            break
        if not target_row:
            target_row = rows[0]
        
        target_row.scroll_into_view_if_needed(timeout=5000)
        # 勾选
        cb = target_row.locator("label.el-checkbox").first
        if cb.count() > 0:
            try:
                cb.click(timeout=5000, force=True)
            except Exception:
                cb.evaluate("el => el.click()")
        time.sleep(0.35)
        print(f"✅ 代码 {code}：已勾选目标行")
        
        # 点击发布
        pub = page.locator("button:has-text('发布')").first
        if pub.count() > 0:
            try:
                pub.scroll_into_view_if_needed(timeout=3000)
                pub.click(timeout=5000, force=True)
                print(f"✅ 代码 {code}：已点击发布")
                time.sleep(0.55)
                # 确认弹窗
                ok_btn = page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
                if ok_btn.count() > 0:
                    try:
                        ok_btn.click(timeout=5000)
                        time.sleep(0.65)
                    except Exception:
                        pass
            except Exception as e:
                print(f"⚠️ 代码 {code}：发布失败: {e}")
        else:
            print(f"⚠️ 代码 {code}：未找到「发布」按钮")
        time.sleep(0.5)
    
    _记录日志("更新boom", codes)


def 更新工艺管理(page):
    print("已选择：更新工艺管理")
    codes = _输入数字代码列表("请输入一个或多个代码（逗号/空格分隔，如需输入品名及批号请按回车）：")
    if not codes:
            品名 = input("请输入品名：").strip()
            if not 品名:
                print("未输入品名，退出")
                return
            批号 = input("请输入批号：").strip()
            if not 批号:
                print("未输入批号，退出")
                return
            codes = [品名, 批号]
    print(f"已输入代码：{codes}")

    # 如果直接输入代码（非品名+批号），直接到工艺管理检查并更新
    if len(codes) != 2:
        print("📂 直接跳转工艺管理维护页…")
        page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/maintain", timeout=15000)
        time.sleep(2.0)
        
        # 点击「待发布」
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        print("✅ 已点击「待发布」")
        time.sleep(1.0)
        
        # 逐代码处理
        for idx, code in enumerate(codes, start=1):
            print(f"🔧 处理代码（{idx}/{len(codes)}）：{code}")
            try:
                # 搜索代码
                search_input = page.locator("input.el-input__inner[placeholder*='编码'], input.el-input__inner[placeholder*='工艺']").first
                if search_input.count() == 0:
                    search_input = page.locator("input.el-input__inner").first
                if search_input.count() > 0:
                    search_input.scroll_into_view_if_needed(timeout=3000)
                    search_input.click(); search_input.fill(""); search_input.fill(code)
                    print(f"✅ 已搜索: {code}")
                    page.keyboard.press("Enter")
                    time.sleep(1.5)
                
                # 查找目标行（选第一行非BCP/半成品）
                rows = page.locator("tbody tr").all()
                if not rows:
                    rows = page.locator(".el-table__body-wrapper tbody tr").all()
                
                matched_row = None
                for tr in rows:
                    try:
                        row_text = tr.inner_text()
                    except Exception:
                        continue
                    if not row_text.strip():
                        continue
                    # 跳过半成品/BCP行
                    if "半成品" in row_text or "BCP" in row_text.lower():
                        continue
                    matched_row = tr
                    break
                
                if not matched_row and rows:
                    matched_row = rows[0]
                
                if not matched_row:
                    print(f"⚠️ 代码 {code}：无结果，跳过")
                    continue
                
                matched_row.scroll_into_view_if_needed(timeout=5000)
                
                # 勾选行
                cb = matched_row.locator("label.el-checkbox").first
                if cb.count() > 0:
                    try:
                        cb.click(timeout=5000, force=True)
                        print("✅ 已勾选目标行")
                    except Exception:
                        cb.evaluate("el => el.click()")
                        print("✅ 已勾选目标行(JS)")
                
                # 点击编辑
                time.sleep(0.5)
                edit_btn = matched_row.locator("td").last.locator("button:has-text('编辑')").first
                if edit_btn.count() == 0:
                    edit_btn = page.locator("button:has-text('编辑修改'), button:has-text('编辑')").first
                if edit_btn.count() > 0:
                    try:
                        edit_btn.scroll_into_view_if_needed(timeout=3000)
                        edit_btn.click(timeout=8000, force=True)
                        print("✅ 已点击编辑")
                    except Exception:
                        edit_btn.evaluate("el => el.click()")
                        print("✅ 已点击编辑(JS)")
                    time.sleep(2.0)
                    
                    # 检查并修正各项目
                    checks = [
                        ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
                        ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
                        ("指令参数记录", "饮片包装批指令-新"),
                        ("工序记录报表", "RC-9020-01-12包装生产记录（2026.05.26）"),
                    ]
                    for label, expected in checks:
                        try:
                            item = page.locator(".el-form-item").filter(has_text=label).first
                            if item.count() == 0:
                                item = page.locator("label").filter(has_text=label).first
                            if item.count() > 0:
                                current_input = item.locator("input, .el-input__inner").first
                                if current_input.count() > 0:
                                    val = current_input.input_value().strip()
                                    if val.strip() != expected:
                                        current_input.evaluate(f"""el => {{
                                            const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
                                            setter.call(el, '{expected}');
                                            el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                                            el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                                            el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                                        }}""")
                                        print(f"✅ 已修正 {label}: {expected}")
                                    else:
                                        print(f"✅ {label} 已正确: {val}")
                                else:
                                    print(f"⚠️ 未找到 {label} 输入框")
                            else:
                                print(f"⚠️ 未找到 {label} 表单项")
                        except Exception as e:
                            print(f"⚠️ 检查 {label} 失败: {e}")
                    
                    # 工序：点击包装
                    try:
                        gongxu_item = page.locator(".el-form-item").filter(has_text="工序").first
                        if gongxu_item.count() > 0:
                            gongxu_input = gongxu_item.locator("input").first
                            if gongxu_input.count() > 0:
                                gongxu_input.click()
                                time.sleep(0.5)
                            baozhuang = page.locator(".el-select-dropdown__item").filter(has_text="包装").first
                            if baozhuang.count() == 0:
                                baozhuang = page.locator("li").filter(has_text="包装").first
                            if baozhuang.count() > 0:
                                try:
                                    baozhuang.evaluate("el => el.click()")
                                    print("✅ 已点击「包装」工序(JS)")
                                except Exception:
                                    baozhuang.click(timeout=5000, force=True)
                                    print("✅ 已点击「包装」工序")
                            else:
                                print("⚠️ 未找到「包装」工序选项")
                        else:
                            print("⚠️ 未找到工序字段")
                    except Exception as e:
                        print(f"⚠️ 处理工序失败: {e}")
                    
                    # 点击保存/提交按钮
                    time.sleep(0.5)
                    save_btn = page.locator("xpath=/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[3]/button").first
                    if save_btn.count() > 0:
                        save_btn.scroll_into_view_if_needed(timeout=5000)
                        save_btn.click(timeout=5000, force=True)
                        print("✅ 已点击保存按钮")
                        time.sleep(1.5)
                    else:
                        print("⚠️ 未找到保存按钮")
                else:
                    print(f"⚠️ 代码 {code}：未找到「编辑」按钮")
                
                # 返回列表处理下一个
                if idx < len(codes):
                    try:
                        page.click("div.el-tabs__item:text('待发布')", timeout=5000)
                        time.sleep(1.0)
                    except Exception:
                        pass
            except Exception as e:
                print(f"⚠️ 代码 {code}：处理异常，跳过（{e}）")
                try:
                    page.click("div.el-tabs__item:text('待发布')", timeout=5000)
                    time.sleep(0.5)
                except Exception:
                    pass
        
        _记录日志("更新工艺管理", codes)
        return

    # --- 以下为品名+批号流程 ---
    # 跳转到工单执行批次页
    print("📂 跳转：工单执行批次页…")
    page.goto("http://111.10.250.16:9803/#/produce/workOrder/execute/batch", timeout=15000)
    page.wait_for_load_state("domcontentloaded", timeout=10000)
    time.sleep(1.5)
    print("✅ 已到达工单执行批次页")

    # 逐代码搜索：如有两个代码则同时填入品名和批号
    if len(codes) == 2:
        print(f"🔎 搜索：品名={codes[0]} 批号={codes[1]}")
        inp1 = page.locator("xpath=/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[1]/div/div/div[2]/form/div[2]/div/div/div/input").first
        inp2 = page.locator("xpath=/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[1]/div/div/div[2]/form/div[4]/div/div/div/input").first
        try:
            inp1.click(timeout=3000, force=True)
            inp1.fill(str(codes[1]), timeout=5000)
        except Exception:
            print(f"⚠️ 填充批号失败")
        try:
            inp2.click(timeout=3000, force=True)
            inp2.fill(str(codes[0]), timeout=5000)
        except Exception:
            print(f"⚠️ 填充品名失败")
        time.sleep(0.5)
        for btn_text in ("查询", "搜索"):
            btn = page.locator(f"button:has-text('{btn_text}')").first
            if btn.count() > 0:
                try:
                    btn.click(timeout=5000)
                    time.sleep(0.8)
                    break
                except Exception:
                    continue
        print("✅ 搜索完成")
    else:
        for idx, code in enumerate(codes, start=1):
            print(f"🔎 搜索（{idx}/{len(codes)}）：{code}")
            for placeholder in ("请输入", "产品", "批号", "物料", "编码", "代码"):
                inp = page.locator(f"input[placeholder*='{placeholder}']").first
                if inp.count() > 0:
                    try:
                        inp.click(timeout=3000)
                        inp.fill(str(code), timeout=5000)
                        break
                    except Exception:
                        continue
            for btn_text in ("查询", "搜索"):
                btn = page.locator(f"button:has-text('{btn_text}')").first
                if btn.count() > 0:
                    try:
                        btn.click(timeout=5000)
                        time.sleep(0.8)
                        break
                    except Exception:
                        continue
            time.sleep(0.5)
        print("✅ 搜索完成")

    # 点击列表中的「生产批次」进入详情，记录工艺编码和版本
    print("📂 查找并点击「生产批次」…")
    time.sleep(0.8)
    batch_clicked = False
    
    # 优先：尝试用户提供的容器内按钮 XPath
    custom_xpaths = [
        "//*[@id=\"container\"]/div/div/div[4]/div/div/div[1]/div[2]/span",
        "//*[@id=\"container\"]/div/div/div[4]/div/div/div[3]/div[2]/span",
        "/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr/td[2]/div/button/span"
    ]
    
    for idx, xpath in enumerate(custom_xpaths, 1):
        if batch_clicked:
            break
        custom_btn = page.locator(f"xpath={xpath}").first
        if custom_btn.count() > 0:
            try:
                custom_btn.scroll_into_view_if_needed(timeout=5000)
                custom_btn.click(timeout=5000, force=True)
                batch_clicked = True
                print(f"✅ 已点击自定义按钮 {idx}")
            except Exception as e:
                print(f"❌ 点击自定义 XPath {idx} 失败: {e}")
    
    # 备选：点击第一行的第一列（生产批次列）
    if not batch_clicked:
        rows = page.locator("tbody tr").all()
        if not rows:
            rows = page.locator(".el-table__body-wrapper tbody tr").all()
        
        if rows:
            first_row = rows[0]
            try:
                # 先尝试点击第一行的第一列单元格（通常是生产批次链接）
                first_cell = first_row.locator("td:first-child").first
                if first_cell.count() > 0:
                    first_cell.scroll_into_view_if_needed(timeout=5000)
                    first_cell.click(timeout=5000, force=True)
                    batch_clicked = True
                    print("✅ 已点击首行第一列")
            except Exception as e:
                print(f"❌ 点击首行失败: {e}")
    
    if not batch_clicked and rows:
        # 尝试点击第一行中包含链接的单元格
        first_row = rows[0]
        try:
            links_in_row = first_row.locator("a").all()
            if links_in_row:
                links_in_row[0].scroll_into_view_if_needed(timeout=5000)
                links_in_row[0].click(timeout=5000, force=True)
                batch_clicked = True
                print("✅ 已点击首行链接")
        except Exception as e:
            print(f"❌ 点击首行链接失败: {e}")
    
    if not batch_clicked:
        # 尝试查找包含批号的链接
        for code in codes:
            batch_link = page.locator("a").filter(has_text=str(code)).first
            if batch_link.count() > 0:
                try:
                    batch_link.scroll_into_view_if_needed(timeout=5000)
                    batch_link.click(timeout=5000, force=True)
                    batch_clicked = True
                    print(f"✅ 已点击批号链接「{code}」")
                    break
                except Exception as e:
                    print(f"❌ 点击批号链接失败: {e}")
    
    if not batch_clicked:
        # 兜底：点击第一行
        first_tr = page.locator("tbody tr").first
        if first_tr.count() > 0:
            try:
                first_tr.scroll_into_view_if_needed(timeout=5000)
                first_tr.click(timeout=5000, force=True)
                batch_clicked = True
                print("✅ 已点击首行")
            except Exception as e:
                print(f"❌ 点击首行失败: {e}")

    if batch_clicked:
        time.sleep(1.5)
        # 记录工艺编码和版本（优先使用用户提供的 XPath）
        工艺编码 = ""
        版本 = ""
        
        # 优先：使用用户提供的 XPath 获取工艺编码
        code_xpath = "//*[@id=\"container\"]/div/div/div[4]/div/div/div[1]/div[2]/span"
        code_loc = page.locator(f"xpath={code_xpath}").first
        if code_loc.count() > 0:
            try:
                工艺编码 = code_loc.inner_text().strip()
                print(f"📌 通过 XPath 获取工艺编码: {工艺编码}")
            except Exception as e:
                print(f"❌ XPath 获取工艺编码失败: {e}")
        
        # 如果 XPath 没获取到，用传统方式查找
        if not 工艺编码:
            for label_text in ("工艺编码", "工艺代码", "编码"):
                item = page.locator(".el-form-item").filter(has_text=label_text).first
                if item.count() == 0:
                    item = page.locator("label").filter(has_text=label_text).first
                if item.count() > 0:
                    try:
                        val = item.locator(".el-form-item__content, .el-input__inner, input").first.input_value()
                        if val and val.strip():
                            工艺编码 = val.strip()
                            break
                    except Exception:
                        pass
                    try:
                        val = item.inner_text().replace(label_text, "").strip()
                        if val:
                            工艺编码 = val
                            break
                    except Exception:
                        pass
        
        # 优先：使用用户提供的 XPath 获取版本
        version_xpath = "//*[@id=\"container\"]/div/div/div[4]/div/div/div[3]/div[2]/span"
        version_loc = page.locator(f"xpath={version_xpath}").first
        if version_loc.count() > 0:
            try:
                版本 = version_loc.inner_text().strip()
                print(f"📌 通过 XPath 获取版本: {版本}")
            except Exception as e:
                print(f"❌ XPath 获取版本失败: {e}")
        
        # 如果 XPath 没获取到，用传统方式查找
        if not 版本:
            for label_text in ("版本", "版本号"):
                item = page.locator(".el-form-item").filter(has_text=label_text).first
                if item.count() == 0:
                    item = page.locator("label").filter(has_text=label_text).first
                if item.count() > 0:
                    try:
                        val = item.locator(".el-form-item__content, .el-input__inner, input").first.input_value()
                        if val and val.strip():
                            版本 = val.strip()
                            break
                    except Exception:
                        pass
                    try:
                        val = item.inner_text().replace(label_text, "").strip()
                        if val:
                            版本 = val
                            break
                    except Exception:
                        pass
        msg = f"工艺编码={工艺编码 or '未找到'}, 版本={版本 or '未找到'}"
        print(f"📋 {msg}")
        # 写入日志
        try:
            with open(os.path.join(os.path.dirname(__file__), "工艺记录.txt"), "a", encoding="utf-8") as f:
                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | 品名={codes[0] if len(codes) > 0 else '?'} | 批号={codes[1] if len(codes) > 1 else '?'} | {msg}\n")
        except Exception:
            pass
        
        # 跳转到接口页面，点击左侧「生产」并执行操作
        if 工艺编码 and 版本:
            print("🔧 跳转到接口页面…")
            try:
                page.goto("http://111.10.250.16:9803/low_ui/?urls.primaryName=user#/main/common_api/interface", timeout=15000)
                time.sleep(2.0)
                
                # 点击左侧「生产」
                shengchan_xp = "/html/body/div/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div[1]/div[2]/div[5]/div[1]/span[2]"
                shengchan = page.locator(f"xpath={shengchan_xp}").first
                if shengchan.count() > 0:
                    shengchan.scroll_into_view_if_needed(timeout=3000)
                    shengchan.click(timeout=5000, force=True)
                    print("✅ 已点击左侧「生产」")
                    time.sleep(1.5)
                else:
                    print("⚠️ 未找到「生产」菜单")
                
                # 点击指定按钮
                btn_xpath = "/html/body/div/div/div[2]/div/div[2]/div/div/div[2]/div/div[1]/div[2]/div/div[3]/table/tbody/tr[5]/td[8]/div/button[1]"
                target_btn = page.locator(f"xpath={btn_xpath}").first
                if target_btn.count() > 0:
                    target_btn.scroll_into_view_if_needed(timeout=5000)
                    target_btn.click(timeout=5000, force=True)
                    print("✅ 已点击目标按钮")
                    time.sleep(1.5)
                    
                    # 点击「测试」
                    test_btn = page.locator("button, a, span").filter(has_text="测试").first
                    if test_btn.count() > 0:
                        test_btn.scroll_into_view_if_needed(timeout=5000)
                        test_btn.click(timeout=5000, force=True)
                        print("✅ 已点击测试")
                        time.sleep(1.5)
                        
                        # 输入工艺编码和版本（精确 XPath）
                        code_input_xp = "//*[@id=\"app\"]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[2]/div/div[1]/div/input"
                        ver_input_xp = "//*[@id=\"app\"]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[2]/div/div[2]/div/input"
                        
                        code_inp = page.locator(f"xpath={code_input_xp}").first
                        if code_inp.count() > 0:
                            code_inp.scroll_into_view_if_needed(timeout=3000)
                            code_inp.click(); code_inp.fill(""); code_inp.fill(工艺编码)
                            print(f"✅ 已输入工艺编码: {工艺编码}")
                        else:
                            print("⚠️ 未找到工艺编码输入框")
                        
                        time.sleep(0.3)
                        ver_inp = page.locator(f"xpath={ver_input_xp}").first
                        if ver_inp.count() > 0:
                            ver_inp.scroll_into_view_if_needed(timeout=3000)
                            ver_inp.click(); ver_inp.fill(""); ver_inp.fill(版本)
                            print(f"✅ 已输入版本: {版本}")
                        else:
                            print("⚠️ 未找到版本输入框")
                        
                        # 点击「确定」（精确 XPath）
                        time.sleep(0.5)
                        confirm_xp = "/html/body/div[1]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[3]/span/button[2]/span"
                        confirm_btn = page.locator(f"xpath={confirm_xp}").first
                        if confirm_btn.count() > 0:
                            confirm_btn.scroll_into_view_if_needed(timeout=5000)
                            confirm_btn.click(timeout=5000, force=True)
                            print("✅ 已点击确定")
                            time.sleep(2.0)
                            
                            # 跳转到工艺建模维护页，选择待发布并搜索工艺
                            print("🔧 跳转到工艺建模维护页…")
                            try:
                                page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/maintain", timeout=15000)
                                time.sleep(2.0)
                                
                                # 点击「待发布」
                                page.click("div.el-tabs__item:text('待发布')", timeout=8000)
                                print("✅ 已点击「待发布」")
                                time.sleep(1.0)
                                
                                # 搜索工艺编码
                                search_input = page.locator("input.el-input__inner[placeholder*='编码'], input.el-input__inner[placeholder*='工艺']").first
                                if search_input.count() == 0:
                                    search_input = page.locator("input.el-input__inner").first
                                if search_input.count() > 0:
                                    search_input.scroll_into_view_if_needed(timeout=3000)
                                    search_input.click()
                                    search_input.fill("")
                                    search_input.fill(工艺编码)
                                    print(f"✅ 已搜索工艺编码: {工艺编码}")
                                    page.keyboard.press("Enter")
                                    time.sleep(1.5)
                                
                                # 查找匹配行：版本号一致且创建时间最新
                                rows = page.locator("tbody tr").all()
                                if not rows:
                                    rows = page.locator(".el-table__body-wrapper tbody tr").all()
                                
                                matched_row = None
                                for tr in rows:
                                    try:
                                        row_text = tr.inner_text()
                                    except Exception:
                                        continue
                                    if not row_text.strip():
                                        continue
                                    if 版本 in row_text:
                                        matched_row = tr
                                        print(f"✅ 找到版本一致的行: {版本}")
                                        break
                                
                                if not matched_row and rows:
                                    # 无版本匹配时选第一行
                                    matched_row = rows[0]
                                    print("⚠️ 无版本匹配行，选首行")
                                
                                if matched_row:
                                    matched_row.scroll_into_view_if_needed(timeout=5000)
                                    # 勾选行
                                    cb = matched_row.locator("label.el-checkbox").first
                                    if cb.count() > 0:
                                        try:
                                            cb.click(timeout=5000, force=True)
                                            print("✅ 已勾选目标行")
                                        except Exception:
                                            cb.evaluate("el => el.click()")
                                            print("✅ 已勾选目标行(JS)")
                                    
                                    # 点击编辑
                                    time.sleep(0.5)
                                    edit_btn = matched_row.locator("td").last.locator("button:has-text('编辑')").first
                                    if edit_btn.count() == 0:
                                        edit_btn = page.locator("button:has-text('编辑修改'), button:has-text('编辑')").first
                                    if edit_btn.count() > 0:
                                        try:
                                            edit_btn.scroll_into_view_if_needed(timeout=3000)
                                            edit_btn.click(timeout=8000, force=True)
                                            print("✅ 已点击编辑")
                                        except Exception:
                                            edit_btn.evaluate("el => el.click()")
                                            print("✅ 已点击编辑(JS)")
                                        time.sleep(2.0)
                                        
                                        # 检查并修正各项目
                                        checks = [
                                            ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
                                            ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
                                            ("指令参数记录", "饮片包装批指令-新"),
                                            ("工序记录报表", "RC-9020-01-12包装生产记录（2026.05.26）"),
                                        ]
                                        for label, expected in checks:
                                            try:
                                                item = page.locator(".el-form-item").filter(has_text=label).first
                                                if item.count() == 0:
                                                    item = page.locator("label").filter(has_text=label).first
                                                if item.count() > 0:
                                                    current = item.locator("input, .el-input__inner").first
                                                    if current.count() > 0:
                                                        val = current.input_value().strip()
                                                        if val.strip() != expected:
                                                            current.evaluate(f"""el => {{
                                                                const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
                                                                setter.call(el, '{expected}');
                                                                el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                                                                el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                                                                el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                                                            }}""")
                                                            print(f"✅ 已修正 {label}: {expected}")
                                                        else:
                                                            print(f"✅ {label} 已正确: {val}")
                                                    else:
                                                        print(f"⚠️ 未找到 {label} 输入框")
                                                else:
                                                    print(f"⚠️ 未找到 {label} 表单项")
                                            except Exception as e:
                                                print(f"⚠️ 检查 {label} 失败: {e}")
                                        
                                        # 检查工序是否只有包装，点击包装
                                        try:
                                            gongxu_item = page.locator(".el-form-item").filter(has_text="工序").first
                                            if gongxu_item.count() > 0:
                                                # 看工序下拉或选项
                                                gongxu_input = gongxu_item.locator("input").first
                                                if gongxu_input.count() > 0:
                                                    gongxu_input.click()
                                                    time.sleep(0.5)
                                                # 点击包装选项（dropdown 可能 teleport 到 body，需 force）
                                                baozhuang = page.locator(".el-select-dropdown__item").filter(has_text="包装").first
                                                if baozhuang.count() == 0:
                                                    baozhuang = page.locator("li").filter(has_text="包装").first
                                                if baozhuang.count() > 0:
                                                    try:
                                                        baozhuang.evaluate("el => el.click()")
                                                        print("✅ 已点击「包装」工序(JS)")
                                                    except Exception:
                                                        baozhuang.click(timeout=5000, force=True)
                                                        print("✅ 已点击「包装」工序")
                                                else:
                                                    print("⚠️ 未找到「包装」工序选项")
                                            else:
                                                print("⚠️ 未找到工序字段")
                                        except Exception as e:
                                            print(f"⚠️ 处理工序失败: {e}")
                                        
                                        # 点击保存/提交按钮
                                        time.sleep(0.5)
                                        save_btn = page.locator("xpath=/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[3]/button").first
                                        if save_btn.count() > 0:
                                            save_btn.scroll_into_view_if_needed(timeout=5000)
                                            save_btn.click(timeout=5000, force=True)
                                            print("✅ 已点击保存按钮")
                                        else:
                                            print("⚠️ 未找到保存按钮")
                                    else:
                                        print("⚠️ 未找到「编辑」按钮")
                                else:
                                    print("⚠️ 未找到任何数据行")
                            except Exception as e:
                                print(f"❌ 工艺建模维护页操作失败: {e}")
                        else:
                            print("⚠️ 未找到「确定」按钮")
                    else:
                        print("⚠️ 未找到「测试」按钮")
                else:
                    print("⚠️ 未找到目标按钮")
            except Exception as e:
                print(f"❌ 接口页面操作失败: {e}")
    else:
        print("⚠️ 未找到「生产批次」，无法记录工艺信息")

    _记录日志("更新工艺管理", codes)


def _记录日志(标题: str, codes):
    """每次任务结束后追加日志到 log.md"""
    from datetime import datetime
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    codes_str = ", ".join(str(c) for c in codes) if codes else "无"
    entry = (
        f"\n## {now}\n\n"
        f"- **操作**：{标题}\n"
        f"- **代码**：{codes_str}\n"
    )
    try:
        with open(os.path.join(os.path.dirname(__file__), "log.md"), "a", encoding="utf-8") as f:
            f.write(entry)
        print(f"📝 日志已记录")
    except Exception as e:
        print(f"⚠️ 日志记录失败：{e}")


def _浏览器全屏后隐藏窗口(page) -> None:
    """先最大化窗口，再最小化到任务栏（隐藏），后台继续跑自动化。"""
    try:
        cdp = page.context.new_cdp_session(page)
        win = cdp.send("Browser.getWindowForTarget")
        wid = win.get("windowId")
        if not wid:
            return
        cdp.send(
            "Browser.setWindowBounds",
            {"windowId": wid, "bounds": {"windowState": "maximized"}},
        )
        time.sleep(0.35)
        cdp.send(
            "Browser.setWindowBounds",
            {"windowId": wid, "bounds": {"windowState": "minimized"}},
        )
        print("✅ 浏览器已全屏启动并隐藏到任务栏（最小化）")
    except Exception as e:
        print(f"ℹ️ 窗口全屏/隐藏未通过 CDP 完成：{e}")


def 操作流程手册():
    """显示操作流程手册"""
    print()
    print("=" * 65)
    print("                    工艺管理系统 - 操作流程手册")
    print("=" * 65)
    print()
    print("【系统概述】")
    print("  本程序用于自动化处理工艺管理发布工作流，主要支持以下功能：")
    print()
    print("┌────────────────────────────────────────────────────────────────┐")
    print("│  1. 更新计划      — 产品BOM的待发布物料编辑与发布              │")
    print("│  2. 更新boom      — 产品BOM待发布物料编辑与发布（不含工艺管理）│")
    print("│  3. 更新工艺管理  — 工艺建模维护页编辑修正与发布               │")
    print("│  4. 操作流程手册                                                │")
    print("└────────────────────────────────────────────────────────────────┘")
    print()
    print("=" * 65)
    print(" 一、更新计划（产品BOM物料编辑与发布）")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   将产品BOM中的待发布物料逐个编辑并发布。")
    print("   支持手动输入代码或从Excel文件读取代码列表。")
    print()
    print("  【操作流程】")
    print("  1. 程序自动登录系统 → 打开产品BOM页面")
    print("  2. 输入物料代码（逗号/空格分隔）或留空从Excel读取")
    print("  3. 自动点击「待发布」标签页")
    print("  4. 逐个搜索物料代码：")
    print("     - 查询物料 → 选择非半成品/非BCP行")
    print("     - 若仅1行且含半成品则跳过，查下一个代码")
    print("     - 若2行则跳过第一行（半成品行），选第二行")
    print("     - 勾选目标行 → 点击编辑")
    print("  5. 编辑页：设置BOM待发量为0")
    print("  6. 保存并发布，处理确认弹窗")
    print()
    print("  【输入方式】")
    print("  - 手动输入：直接输入代码（逗号/空格分隔），如：98469, 98470")
    print("  - Excel 输入：留空后按提示选择 Excel 文件")
    print()
    print()
    print("=" * 65)
    print(" 二、更新boom")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   进入产品BOM，搜索待发布物料并编辑发布，含投料工位检查和待审核。")
    print("   与更新计划流程一致，但不执行工艺管理相关步骤。")
    print()
    print("  【操作流程】")
    print("  1. 输入物料代码（逗号/空格分隔）或留空从Excel读取")
    print("  2. 程序跳转到产品BOM页 → 自动点击「待发布」")
    print("  3. 逐个搜索物料代码：")
    print("     - 选择非半成品行 → 点击编辑")
    print("     - 编辑页：检查投料工位与主料")
    print("     - 确认并提交 → 发布")
    print("  4. 进入待审核，依次审核所有代码")
    print("  5. 所有代码处理完成后记录日志")
    print()
    print()
    print("=" * 65)
    print(" 三、更新工艺管理")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   工艺管理的全面修正与发布。支持两种输入模式：")
    print("   - 模式A：直接输入工艺编码 → 跳转工艺维护页修正")
    print("   - 模式B：输入品名+批号 → 从工单批次查起的完整流程")
    print()
    print("  ┌─ 模式A：直接输入工艺编码 ──────────────────────────────────┐")
    print("  │                                                               │")
    print("  │  输入：一个或多个工艺编码（逗号/空格分隔）                    │")
    print("  │                                                               │")
    print("  │  流程：                                                       │")
    print("  │  1. 跳转工艺建模维护页 → 点击「待发布」                      │")
    print("  │  2. 逐个搜索编码，勾选目标行 → 点击「编辑」                   │")
    print("  │  3. 修正以下四项：                                            │")
    print("  │     • 批记录报表   → RC-9000-05-02 批包装记录                │")
    print("  │     • 指令报表     → RC-9001-15-03 中药饮片批包装指令        │")
    print("  │     • 指令参数记录 → 饮片包装批指令-新                       │")
    print("  │     • 工序记录报表 → RC-9020-01-12包装生产记录                │")
    print("  │  4. 工序下拉选择「包装」                                      │")
    print("  │  5. 点击保存工艺信息                                          │")
    print("  │  6. 返回列表，处理下一个代码                                  │")
    print("  └───────────────────────────────────────────────────────────────┘")
    print()
    print("  ┌─ 模式B：输入品名+批号 ─────────────────────────────────────┐")
    print("  │                                                               │")
    print("  │  输入：按回车 → 输入品名 → 输入批号                          │")
    print("  │  示例：品名=郁金  批号=260402-03                             │")
    print("  │                                                               │")
    print("  │  流程：                                                       │")
    print("  │  1. 跳转工单执行批次页                                       │")
    print("  │  2. 同时填入品名和批号 → 点击查询                            │")
    print("  │  3. 点击列表中的「生产批次」进入详情                          │")
    print("  │  4. 从详情页提取：工艺编码 + 版本号                           │")
    print("  │  5. 跳转接口页面：                                            │")
    print("  │     - 点击左侧「生产」菜单                                    │")
    print("  │     - 点击目标行按钮                                          │")
    print("  │     - 点击「测试」→ 输入工艺编码和版本 → 点击确定           │")
    print("  │  6. 跳转工艺建模维护页：                                      │")
    print("  │     - 点击「待发布」                                          │")
    print("  │     - 搜索工艺编码，匹配版本号                                │")
    print("  │     - 勾选 → 编辑 → 修正四项报表 + 工序为包装                 │")
    print("  │     - 保存工艺信息                                            │")
    print("  │  7. 工艺记录写入「工艺记录.txt」文件                          │")
    print("  └───────────────────────────────────────────────────────────────┘")
    print()
    print()
    print("=" * 65)
    print(" 附：日志与记录")
    print("=" * 65)
    print()
    print("  【log.md】")
    print("   每次操作完成后自动记录，包含：操作时间、操作类型、处理代码列表")
    print()
    print("  【工艺记录.txt】")
    print("   品名+批号模式下生成，记录每次的工艺编码和版本号")
    print()
    print()
    print("=" * 65)
    print(" 附：注意事项")
    print("=" * 65)
    print()
    print("  1. 程序启动时可选择「前台模式」或「后台模式」")
    print("     - 前台模式：浏览器窗口可见，自动最小化到任务栏")
    print("     - 后台模式：浏览器完全无窗口运行，不干扰其他操作")
    print("  2. 程序运行前请确保目标服务器可访问")
    print("  3. 网络延迟可能导致部分操作超时，程序内置重试机制")
    print("  4. 操作过程中请勿手动操作浏览器窗口（前台模式下）")
    print("  5. 如需中断，直接关闭控制台窗口即可")
    print()
    print("=" * 65)
    input("  按回车返回主菜单…")


def main():
    headless = True  # 默认后台运行
    print("🔒 已启用后台模式，浏览器将在完全后台运行")

    with sync_playwright() as p:
        launch_args = ["--start-maximized"]
        if headless:
            # headless 模式下禁用 GPU 以提高稳定性
            launch_args.extend([
                "--disable-gpu",
                "--no-sandbox",
            ])
        browser = p.chromium.launch(
            headless=headless,
            args=launch_args,
        )
        if not headless:
            page = browser.new_page(no_viewport=True)
            _浏览器全屏后隐藏窗口(page)
        else:
            # headless 模式不需要 viewport 全屏，直接用 viewport size
            page = browser.new_page(viewport={"width": 1920, "height": 1080})
        page.goto("http://111.10.250.16:9803", timeout=30000)
        page.wait_for_load_state("networkidle", timeout=15000)
        time.sleep(2)
        print("✅ 已打开登录页面")

        # 自动填写用户名和密码
        print("🔑 正在自动登录…")

        username_xpath = '/html/body/div/div/div[2]/div[2]/form/div[1]/div/div[1]/input'
        password_xpath = '//*[@id="app"]/div/div[2]/div[2]/form/div[2]/div/div/input'

        # 先用 Playwright 定位器点击输入框容器激活焦点
        try:
            page.locator("xpath=//*[@id='app']/div/div[2]/div[2]/form/div[1]").first.click(timeout=5000)
            time.sleep(0.3)
        except Exception:
            pass

        # 用 JS 直接设置值并触发完整事件链
        result = page.evaluate(f"""
            () => {{
                const username = document.evaluate('{username_xpath}', document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
                const password = document.evaluate('{password_xpath}', document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;

                const setValue = (el, val) => {{
                    if (!el) return false;
                    const nativeInputValueSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
                    nativeInputValueSetter.call(el, val);
                    el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('compositionend', {{ bubbles: true }}));
                    // Vue 兼容
                    if (el._vMod) {{ el._vMod = val; }}
                    return true;
                }};

                return {{
                    username: setValue(username, '5894'),
                    password: setValue(password, 'Cq123456')
                }};
            }}
        """)
        print(f"✅ 已填写用户名和密码 (user={result.get('username')}, pwd={result.get('password')})")

        # 点击登录按钮
        login_btn = page.locator("button:has-text('登录')").first
        if login_btn.count() > 0:
            login_btn.click(timeout=5000)
            print("✅ 已点击登录")

        time.sleep(3)  # 等待登录完成

        while True:
            print("\n请选择操作类型：")
            print("1. 更新计划")
            print("2. 更新boom")
            print("3. 更新工艺管理")
            print("4. 操作流程手册")
            print("0. 退出程序")
            choice = input("请输入选项：").strip()

            if choice == "1":
                更新计划(page)
            elif choice == "2":
                更新boom(page)
            elif choice == "3":
                更新工艺管理(page)
            elif choice == "4":
                操作流程手册()
            elif choice == "0":
                break
            else:
                print("无效选项")

        browser.close()


if __name__ == "__main__":
    main()
main()
import os
import re
import sys
import time

# PyInstaller 打包后设置浏览器路径
if getattr(sys, 'frozen', False):
    _browser_path = os.path.join(sys._MEIPASS, 'ms-playwright')
    os.environ['PLAYWRIGHT_BROWSERS_PATH'] = _browser_path


def _选择excel文件():
    path = input("请输入 Excel 路径（留空则尝试弹窗选择）：").strip().strip('"')
    if path:
        return path
    try:
        import tkinter as tk
        from tkinter import filedialog

        root = tk.Tk()
        root.withdraw()
        file_path = filedialog.askopenfilename(
            title="选择 Excel 文件",
            filetypes=[("Excel files", "*.xlsx *.xlsm *.xltx *.xltm")],
        )
        root.destroy()
        return file_path
    except Exception:
        return ""


def _读取excel预览(file_path, max_rows=10):
    try:
        from openpyxl import load_workbook  # type: ignore
    except Exception as e:
        raise RuntimeError(f"未安装 openpyxl：{e}")

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")

    wb = load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows = []
        for row in ws.iter_rows(values_only=True):
            vals = ["" if v is None else str(v).strip() for v in row]
            if any(vals):
                rows.append(vals)
            if len(rows) >= max_rows:
                break
        return ws.title, rows
    finally:
        wb.close()


def _读取excel数字代码列表(file_path, code_col=1):
    try:
        from openpyxl import load_workbook  # type: ignore
    except Exception as e:
        raise RuntimeError(f"未安装 openpyxl：{e}")

    if not os.path.exists(file_path):
        raise FileNotFoundError(f"文件不存在：{file_path}")

    wb = load_workbook(file_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        codes = []
        idx = max(0, code_col - 1)
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or idx >= len(row):
                continue
            v = row[idx]
            if v is None:
                continue
            s = str(v).strip()
            if s.isdigit():
                codes.append(s)
        # 去重保序
        out = []
        seen = set()
        for c in codes:
            if c in seen:
                continue
            seen.add(c)
            out.append(c)
        return out
    finally:
        wb.close()


def _输入数字代码列表(prompt: str = ""):
    if not prompt:
        prompt = "请输入一个或多个代码（逗号/空格分隔，留空则改用 Excel）："
    raw = input(prompt).strip()
    if not raw:
        return []
    parts = [p.strip() for p in re.split(r"[\s,，;；]+", raw) if p.strip()]
    codes = []
    seen = set()
    for p in parts:
        if p in seen:
            continue
        seen.add(p)
        codes.append(p)
    return codes


def 更新计划(page):
    print("已选择：更新计划")
    print(page.title())

    manual_codes = _输入数字代码列表()
    if manual_codes:
        print(f"已使用手动输入代码：{manual_codes}")
        codes = manual_codes
    else:
        file_path = _选择excel文件()
        if not file_path:
            print("未选择 Excel 文件")
            return

        try:
            sheet_name, rows = _读取excel预览(file_path)
        except Exception as e:
            print(f"识别 Excel 失败：{e}")
            return

        print(f"已选择文件：{file_path}")
        print(f"工作表：{sheet_name}")
        if not rows:
            print("Excel 为空或没有可识别数据")
            return

        print("Excel 预览（前10行）：")
        for i, row in enumerate(rows, start=1):
            print(f"{i}: {row}")

        # 读取完整数字代码列表（默认第1列，第2行开始）
        try:
            codes = _读取excel数字代码列表(file_path, code_col=1)
        except Exception as e:
            print(f"读取 Excel 代码列表失败：{e}")
            return
        if not codes:
            print("⚠️ Excel 未读取到有效数字代码")
            return

    # 识别完成后：点击 生产管理 -> 工艺 -> 产品BOM
    page.click("b.quick-name:text('生产管理')", timeout=8000)
    page.click("span.title:text('工艺')", timeout=8000)
    page.click("div.child-menu-name:text('产品BOM')", timeout=8000)
    print("✅ 已进入：生产管理 -> 工艺 -> 产品BOM")
    # 进入 BOM 后先切换到「待发布」
    page.click("div.el-tabs__item:text('待发布')", timeout=8000)
    time.sleep(0.6)

    # 循环按 Excel 代码逐个查询：仅 1 行时若含半成品则查下一条，否则勾选并编辑
    bom_code_input = page.locator("input.el-input__inner[placeholder='请输入物料代码']").first

    def _行包含半成品或bcp(row):
        try:
            base = row.inner_text()
        except Exception:
            base = ""
        tips = ""
        try:
            tip_loc = row.locator(".tooltip-column-content")
            if tip_loc.count() > 0:
                tips = "\n".join([t.strip() for t in tip_loc.all_inner_texts() if t and t.strip()])
        except Exception:
            tips = ""
        txt = f"{base}\n{tips}"
        low = txt.lower()
        # 仅认物料代码后缀 _bcp 或产品类型「半成品」，避免整行含 bcp 子串误伤
        return ("半成品" in txt) or ("_bcp" in low)

    def _名称含半成品或bcp(name: str) -> bool:
        if not name:
            return False
        low = name.lower()
        return ("半成品" in name) or ("_bcp" in low)

    def _bom选择非半成品目标行(rows_loc):
        """与待发布编辑相同的选行规则，供编辑与发布共用。"""
        row_count = rows_loc.count()
        if row_count == 0:
            return None, None
        if row_count == 1:
            row = _首行row_按xpath() or rows_loc.first
            first_name = _首行物料名称_按xpath()
            if _名称含半成品或bcp(first_name) or _行包含半成品或bcp(row):
                return None, None
            return row, 0
        if row_count == 2:
            first_row = _首行row_按xpath() or rows_loc.nth(0)
            second_row = rows_loc.nth(1)
            first_name = _首行物料名称_按xpath()
            first_is_half = _名称含半成品或bcp(first_name) or _行包含半成品或bcp(first_row)
            row = second_row if first_is_half else first_row
            chosen_row_index = 1 if first_is_half else 0
            if _行包含半成品或bcp(row):
                return None, None
            return row, chosen_row_index
        for i in range(row_count):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                return r, i
        return None, None

    def _工艺管理选首条非半成品行(rows_loc):
        n = rows_loc.count()
        for i in range(n):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                return r, i
        return None, None

    def _首行物料名称_按xpath():
        """
        优先使用你提供的绝对 XPath 读取第1行第5列（物料名称）。
        """
        xp = "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[3]/table/tbody/tr[1]/td[5]/div/div/div"
        loc = page.locator(f"xpath={xp}")
        if loc.count() == 0:
            return ""
        try:
            return loc.first.inner_text().strip()
        except Exception:
            return ""

    def _首行row_按xpath():
        """
        使用你提供的绝对 XPath 定位第一行 tr。
        """
        xp = "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr[1]"
        loc = page.locator(f"xpath={xp}")
        return loc.first if loc.count() > 0 else None

    # 产品 BOM 列表：第 tr 行第 1 列勾选框内核（label/span/span），与 #container 下表格一致
    _BOM列表勾选内核_XPATH = (
        '//*[@id="container"]/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr[{n}]/td[1]/div/label/span/span'
    )

    def _按容器xpath点列表行勾选(n_tr_1based: int) -> bool:
        xp = _BOM列表勾选内核_XPATH.format(n=n_tr_1based)
        loc = page.locator(f"xpath={xp}")
        if loc.count() == 0:
            return False
        el = loc.first
        try:
            el.evaluate(
                "e => { e.scrollIntoView({ block: 'center', inline: 'nearest' }); e.click(); }"
            )
        except Exception:
            try:
                el.click(timeout=5000, force=True)
            except Exception:
                return False
        time.sleep(0.15)
        return True

    def _bom主表数据行():
        """
        仅主滚动表体的 tr。全页 `table.el-table__body tr` 会把左/右固定列各算一遍，1 条常显示为 3。
        """
        loc = page.locator(
            "#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"
        )
        if loc.count() > 0:
            return loc
        return page.locator("#container .el-table__body-wrapper").first.locator("tbody tr")

    def _等待bom主表查询稳定(max_wait_s=2.2):
        """
        点击「查询」后等待 BOM 主表稳定：有行尽快返回；无结果约 0.4~1s 内返回（替代固定 sleep + 35 次轮询）。
        """
        loading = page.locator("#container .el-loading-mask").first
        t0 = time.monotonic()
        saw_loading = False
        while time.monotonic() - t0 < max_wait_s:
            try:
                vis = loading.count() > 0 and loading.is_visible()
            except Exception:
                vis = False
            if vis:
                saw_loading = True
            elif saw_loading or (time.monotonic() - t0) >= 0.28:
                break
            time.sleep(0.05)
        rows_loc = _bom主表数据行()
        empty_streak = 0
        while time.monotonic() - t0 < max_wait_s:
            try:
                n = rows_loc.count()
            except Exception:
                break
            if n > 0:
                return rows_loc
            empty_streak += 1
            if empty_streak >= 2:
                return rows_loc
            time.sleep(0.07)
            rows_loc = _bom主表数据行()
        return rows_loc

    def _表格行滚入可视区(r):
        """el-table 常在 body-wrapper 内滚动，仅 scroll_into_view 易仍判为视口外。"""
        try:
            r.evaluate(
                """el => {
                let p = el;
                for (let i = 0; i < 12 && p; i++, p = p.parentElement) {
                  if (!p || !p.classList) continue;
                  if (p.classList.contains('el-table__body-wrapper')) {
                    const row = el.closest('tr');
                    if (row) {
                      const top = row.offsetTop - Math.max(0, (p.clientHeight - row.offsetHeight) / 2);
                      p.scrollTop = Math.max(0, top);
                    }
                    break;
                  }
                }
                el.scrollIntoView({ block: 'center', inline: 'nearest' });
            }"""
            )
        except Exception:
            try:
                r.scroll_into_view_if_needed(timeout=5000)
            except Exception:
                pass
        time.sleep(0.2)

    def _首列复选视觉上已勾选(first_cell) -> bool:
        """以 label.is-checked 为准；勿仅用原生 input.checked，否则易与 Element Plus 界面不同步却误判成功。"""
        try:
            return first_cell.locator("label.el-checkbox.is-checked").count() > 0
        except Exception:
            return False

    def _勾选表格行首列(row, list_row_index=None, use_bom_row_xpath=True) -> bool:
        """
        仅勾选表格行首列复选框（不点编辑）。
        list_row_index: 从 0 开始的行号；与 use_bom_row_xpath=True 时优先尝试 BOM 列表专用 XPath。
        工艺管理列表请传 use_bom_row_xpath=False，避免 XPath 点到别的表或无效节点。
        """
        _表格行滚入可视区(row)
        first_cell = row.locator("td").first
        selected = False

        if list_row_index is not None and use_bom_row_xpath:
            _按容器xpath点列表行勾选(list_row_index + 1)
            time.sleep(0.2)
            selected = _首列复选视觉上已勾选(first_cell)

        cb_input = first_cell.locator("input.el-checkbox__original").first
        cb_label = first_cell.locator("label.el-checkbox").first

        if not selected and cb_input.count() > 0:
            try:
                cb_input.evaluate(
                    """el => {
                    el.scrollIntoView({ block: 'center', inline: 'nearest' });
                    if (!el.checked) el.click();
                }"""
                )
                time.sleep(0.2)
                selected = _首列复选视觉上已勾选(first_cell)
            except Exception:
                selected = False

        if not selected and cb_label.count() > 0:
            try:
                cb_label.click(timeout=5000, force=True)
                selected = _首列复选视觉上已勾选(first_cell)
            except Exception:
                try:
                    cb_label.evaluate(
                        """el => {
                        el.scrollIntoView({ block: 'center', inline: 'nearest' });
                        el.click();
                    }"""
                    )
                    time.sleep(0.2)
                    selected = _首列复选视觉上已勾选(first_cell)
                except Exception:
                    selected = False

        if not selected:
            cb_inner = first_cell.locator("span.el-checkbox__inner").first
            if cb_inner.count() > 0:
                try:
                    cb_inner.click(timeout=5000, force=True)
                    selected = _首列复选视觉上已勾选(first_cell)
                except Exception:
                    try:
                        cb_inner.evaluate("el => { el.scrollIntoView({block:'center'}); el.click(); }")
                        time.sleep(0.2)
                        selected = _首列复选视觉上已勾选(first_cell)
                    except Exception:
                        pass

        if not selected and cb_input.count() > 0:
            try:
                cb_input.evaluate("el => { if (!el.checked) el.click(); }")
                time.sleep(0.25)
            except Exception:
                pass
            selected = _首列复选视觉上已勾选(first_cell)

        if not _首列复选视觉上已勾选(first_cell):
            for _ in range(15):
                time.sleep(0.12)
                if _首列复选视觉上已勾选(first_cell):
                    break

        if _首列复选视觉上已勾选(first_cell):
            print("✅ 行已勾选")
            return True

        print("⚠️ 勾选失败：未识别到已选中状态（以界面勾选样式为准）")
        return False

    def _勾选并点击编辑(row, list_row_index=None):
        """
        list_row_index: 查询结果表格中从 0 开始的行号；若提供则优先用 #container 下勾选 XPath 点击。
        """
        if not _勾选表格行首列(row, list_row_index):
            return False
        _表格行滚入可视区(row)
        # 点击编辑（行内优先）
        op_cell = row.locator("td").last
        btn = op_cell.locator("button:has-text('编辑'), a:has-text('编辑'), span:has-text('编辑'), [title*='编辑'], [aria-label*='编辑']").first
        if btn.count() > 0:
            try:
                btn.click(timeout=8000, force=True)
                return True
            except Exception:
                try:
                    btn.evaluate("el => { el.scrollIntoView({block:'center'}); el.click(); }")
                    return True
                except Exception:
                    pass
        # 兜底：工具栏编辑
        for tb_sel in (
            "button:has-text('编辑修改')",
            "button:has-text('编辑')",
        ):
            tb = page.locator(tb_sel).first
            if tb.count() > 0:
                try:
                    tb.click(timeout=8000, force=True)
                    return True
                except Exception:
                    try:
                        tb.evaluate("el => el.click()")
                        return True
                    except Exception:
                        pass
        return False

    def _进入编辑后检查投料工位与主料():
        """
        进入 BOM 编辑后：
        - 成品/半成品行将「是否主料」设为「是」
        - 投料工位未选时：点击后于「添加工位」弹窗搜索「机包」并保存
        - 结束后校验成品/半成品是否均为「主料=是」
        """
        time.sleep(1.5)
        rows = page.locator("table.el-table__body tr")
        row_count = rows.count()
        if row_count == 0:
            print("⚠️ 编辑页未找到物料表格行")
            return

        feed_ph = "input[placeholder*='投料工位']"

        def _resolve_feed_cell(r, cells, cell_count):
            feed_td = r.locator(f"td:has({feed_ph})").first
            if feed_td.count() > 0:
                return feed_td
            if cell_count >= 6:
                return cells.nth(cell_count - 3)
            return cells.nth(cell_count - 1)

        def _投料工位弹窗选机包并保存(feed_cell):
            def _wait_dialog_search_input(timeout_ms):
                """不依赖标题文案：弹窗标题可能是「添加工位」「选择工位」等，以搜索框为准。"""
                deadline = time.time() + timeout_ms / 1000.0
                while time.time() < deadline:
                    for ph_sel in (
                        "input[placeholder='请输入工位']",
                        "input[placeholder*='请输入'][placeholder*='工位']",
                        "input[placeholder*='工位']",
                    ):
                        loc = page.locator(f".el-dialog:visible {ph_sel}").first
                        if loc.count() > 0:
                            try:
                                loc.wait_for(state="visible", timeout=800)
                                return True
                            except Exception:
                                pass
                    time.sleep(0.12)
                return False

            opened = False
            click_targets = [
                feed_cell.locator(feed_ph).first,
                feed_cell.locator("input.el-input__inner").first,
                feed_cell.locator(".el-input__suffix .el-input__suffix-inner").first,
                feed_cell.locator(".el-input").first,
                feed_cell,
            ]
            for _round in range(4):
                for target in click_targets:
                    if target.count() == 0:
                        continue
                    try:
                        target.scroll_into_view_if_needed(timeout=4000)
                    except Exception:
                        pass
                    try:
                        target.click(timeout=5000, force=True)
                    except Exception:
                        try:
                            target.evaluate("el => el.click()")
                        except Exception:
                            continue
                    time.sleep(0.35)
                    if _wait_dialog_search_input(2800):
                        opened = True
                        break
                if opened:
                    break
                time.sleep(0.25)

            if not opened:
                print("⚠️ 点击投料工位后未出现工位搜索弹窗（未识别到「请输入工位」等输入框）")
                return False

            dlg = page.locator(".el-dialog:visible").filter(
                has=page.locator("input[placeholder='请输入工位']")
            ).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").filter(
                    has=page.locator("input[placeholder*='工位']")
                ).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").first
            try:
                dlg.wait_for(state="visible", timeout=5000)
            except Exception:
                pass

            q_in = dlg.locator("input[placeholder='请输入工位']").first
            if q_in.count() == 0:
                q_in = dlg.locator("input[placeholder*='工位']").first
            if q_in.count() > 0:
                q_in.fill("机包")
            q_btn = dlg.locator("button:has-text('查询')").first
            if q_btn.count() > 0:
                q_btn.click(timeout=5000)
                time.sleep(0.85)
            data_row = dlg.locator(".el-dialog__body table.el-table__body tbody tr").filter(has_text="机包").first
            if data_row.count() == 0:
                data_row = dlg.locator("table tbody tr").filter(has_text="机包").first
            if data_row.count() == 0:
                print("⚠️ 工位弹窗中未找到含「机包」的行")
                cxl = dlg.locator("button:has-text('取消')").first
                if cxl.count() > 0:
                    cxl.click(timeout=3000)
                time.sleep(0.3)
                return False
            cb = data_row.locator("label.el-checkbox").first
            if cb.count() > 0:
                cb.click(timeout=5000, force=True)
            else:
                data_row.click(timeout=5000)
            sav = dlg.locator(".el-dialog__footer button:has-text('保存')").first
            if sav.count() == 0:
                sav = dlg.locator("button:has-text('保存')").first
            sav.click(timeout=5000)
            try:
                dlg.wait_for(state="hidden", timeout=12000)
            except Exception:
                time.sleep(0.8)
            time.sleep(0.45)
            return True

        def _read_feed_state(feed_cell):
            feed_input = feed_cell.locator(f"{feed_ph}, input.el-input__inner").first
            feed_val = ""
            if feed_input.count() > 0:
                try:
                    feed_val = feed_input.input_value().strip()
                except Exception:
                    feed_val = (feed_input.get_attribute("value") or "").strip()
                if not feed_val:
                    feed_val = (feed_input.get_attribute("value") or "").strip()
                if not feed_val:
                    feed_val = (feed_input.get_attribute("placeholder") or "").strip()
            cell_text = feed_cell.inner_text().strip()
            cell_text = " ".join(cell_text.split())
            return feed_val, cell_text

        def _投料工位仍为空(feed_val, cell_text):
            ph_tokens = ("选择投料工位", "请选择投料工位")
            if feed_val and feed_val not in ("请选择",) + ph_tokens:
                return False
            invalid_text = ("", "请选择", "选择投料工位", "请选择投料工位", "-", "--", "删除")
            if cell_text in invalid_text:
                return True
            if any(t in cell_text for t in ph_tokens):
                return True
            return False

        def _校验成品半成品主料均为是():
            bad = []
            rs = page.locator("table.el-table__body tr")
            for j in range(rs.count()):
                r = rs.nth(j)
                cs = r.locator("td")
                if cs.count() < 5:
                    continue
                mk = cs.nth(3).inner_text().strip()
                if ("成品" not in mk) and ("半成品" not in mk):
                    continue
                major_col = cs.nth(4)
                yes_radio = major_col.locator("label.el-radio").filter(has_text="是").first
                ok = (
                    yes_radio.locator("span.el-radio__input.is-checked").count() > 0
                    if yes_radio.count() > 0
                    else False
                )
                if not ok:
                    bad.append((j + 1, cs.nth(2).inner_text().strip(), mk))
            if bad:
                detail = "，".join([f"第{a}行({b}/{c})" for a, b, c in bad])
                print(f"⚠️ 成品/半成品「是否主料」未选「是」：{detail}")
            else:
                print("✅ 成品/半成品「是否主料」均为「是」")

        missing_feed = 0
        for i in range(row_count):
            row = rows.nth(i)
            cells = row.locator("td")
            cell_count = cells.count()
            if cell_count < 5:
                continue

            manufacture_way = cells.nth(2).inner_text().strip()
            material_kind = cells.nth(3).inner_text().strip()
            major_col = cells.nth(4)
            feed_cell = _resolve_feed_cell(row, cells, cell_count)

            if ("成品" in material_kind) or ("半成品" in material_kind):
                yes_radio = major_col.locator("label.el-radio").filter(has_text="是").first
                yes_checked = (
                    yes_radio.locator("span.el-radio__input.is-checked").count() > 0
                    if yes_radio.count() > 0
                    else False
                )
                if not yes_checked:
                    if yes_radio.count() > 0:
                        yes_radio.click(timeout=5000, force=True)
                    else:
                        major_col.locator("label.el-radio span.el-radio__inner").first.click(timeout=5000, force=True)
                    print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 主料已自动改为“是”")

            feed_val, cell_text = _read_feed_state(feed_cell)
            if not _投料工位仍为空(feed_val, cell_text):
                print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 投料工位显示值：{cell_text or feed_val}")
                continue

            print(f"🔧 第{i + 1}行({manufacture_way}/{material_kind}) 打开添加工位并选择「机包」…")
            if not _投料工位弹窗选机包并保存(feed_cell):
                missing_feed += 1
                print(f"⚠️ 第{i + 1}行({manufacture_way}/{material_kind}) 投料工位未设置成功")
                continue

            feed_val2, cell_text2 = _read_feed_state(feed_cell)
            if _投料工位仍为空(feed_val2, cell_text2):
                missing_feed += 1
                print(f"⚠️ 第{i + 1}行({manufacture_way}/{material_kind}) 保存后投料工位仍为空")
            else:
                print(f"✅ 第{i + 1}行({manufacture_way}/{material_kind}) 已选投料工位：{cell_text2 or feed_val2}")

        if missing_feed == 0:
            print("✅ 投料工位检查通过：全部已选择")
        else:
            print(f"⚠️ 投料工位检查完成：有 {missing_feed} 行未选择")

        _校验成品半成品主料均为是()

    def _编辑页确认并提交():
        """
        编辑页可能加载较慢，或按钮在底部固定栏内；仅 wait_for 单一 locator 易超时。
        """
        try:
            page.locator(
                "button:has-text('添加物料'), button:has-text('+ 添加物料'), button:has-text('确认并提交')"
            ).first.wait_for(state="visible", timeout=18000)
        except Exception:
            pass

        sub = None
        deadline = time.time() + 28
        while time.time() < deadline:
            for loc in (
                page.locator("button.el-button--primary").filter(has_text="确认并提交").first,
                page.locator("button:has-text('确认并提交')").first,
                page.locator(".el-footer button").filter(has_text="确认并提交").first,
                page.locator(".fixed-footer button").filter(has_text="确认并提交").first,
                page.locator("footer button").filter(has_text="确认并提交").first,
            ):
                if loc.count() == 0:
                    continue
                try:
                    if loc.is_visible():
                        sub = loc
                        break
                except Exception:
                    continue
            if sub is not None:
                break
            time.sleep(0.35)

        if sub is None:
            raise RuntimeError(
                "未找到可点击的「确认并提交」：请确认已打开 BOM/加工产品编辑页（含「添加物料」或底部提交按钮），且未被弹窗遮挡。"
            )
        try:
            sub.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            pass
        try:
            sub.click(timeout=8000, force=True)
        except Exception:
            sub.evaluate("el => el.click()")
        time.sleep(0.75)
        for loc in (
            page.locator(".el-message-box__wrapper:visible button.el-button--primary:has-text('确定')").first,
            page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first,
            page.locator(".el-dialog:visible button:has-text('确定')").first,
        ):
            if loc.count() > 0:
                try:
                    if loc.is_visible():
                        loc.click(timeout=4000)
                        time.sleep(0.55)
                except Exception:
                    pass
        try:
            page.wait_for_selector("button:has-text('确认并提交')", state="hidden", timeout=25000)
        except Exception:
            time.sleep(1.2)

    def _待发布勾选首行并发布():
        rows_loc = _bom主表数据行()
        if rows_loc.count() == 0:
            print("⚠️ 待发布列表无数据行，跳过「发布」")
            return
        r, row_idx = _bom选择非半成品目标行(rows_loc)
        if r is None or row_idx is None:
            print("⚠️ 待发布查询结果均为半成品/BCP，跳过「发布」")
            return
        r.scroll_into_view_if_needed(timeout=8000)
        checked = False
        if _按容器xpath点列表行勾选(row_idx + 1):
            inp = r.locator("td").first.locator("input.el-checkbox__original").first
            if inp.count() > 0:
                try:
                    checked = inp.evaluate("el => !!el.checked")
                except Exception:
                    checked = r.locator("label.el-checkbox.is-checked").count() > 0
            else:
                checked = r.locator("label.el-checkbox.is-checked").count() > 0
        if not checked:
            cb = r.locator("label.el-checkbox").first
            if cb.count() > 0:
                try:
                    cb.click(timeout=5000, force=True)
                except Exception:
                    cb.evaluate("el => el.click()")
        time.sleep(0.35)
        pub = page.locator("button:has-text('发布')").first
        if pub.count() == 0:
            print("⚠️ 未找到「发布」按钮")
            return
        try:
            pub.click(timeout=8000)
        except Exception:
            pub.click(timeout=8000, force=True)
        time.sleep(0.55)
        ok_btn = page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
        if ok_btn.count() > 0:
            try:
                if ok_btn.is_visible():
                    ok_btn.click(timeout=5000)
                    time.sleep(0.65)
            except Exception:
                pass

    def _提交编辑后回到列表并发布当前代码(code):
        print("📤 确认并提交…")
        _编辑页确认并提交()
        print("📋 回到待发布并查询当前代码后发布…")
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.55)
        bom_code_input.click(timeout=5000)
        bom_code_input.fill(code)
        page.click("button:has-text('查询')", timeout=5000)
        time.sleep(1.2)
        _待发布勾选首行并发布()
        print("✅ 已尝试发布当前物料")

    def _待审核表格数据行():
        """待审核页 el-table 行：仅用 table.el-table__body tr 在部分页签下 count 恒为 0，改用 body-wrapper / #container。"""
        for sel in (
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
            page.locator(".el-table__body-wrapper:visible tbody tr"),
            page.locator("table.el-table__body tbody tr"),
            page.locator("table.el-table__body tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _待审核列表行():
        r = _bom主表数据行()
        if r.count() > 0:
            return r
        return _待审核表格数据行()

    def _待审核依次审核(excel_codes):
        """进入「待审核」后，按 Excel 从第一条代码起依次填入物料代码查询，再对结果审核（通过 + 备注 1）。"""
        print("📋 进入「待审核」，按 Excel 从第一条代码起查询并依次审核…")
        page.locator("div.el-tabs__item").filter(has_text="待审核").first.click(timeout=8000)
        time.sleep(0.35)

        audited = 0
        for aidx, code in enumerate(excel_codes, start=1):
            bom_code_input.click(timeout=5000)
            bom_code_input.fill(code)
            page.click("button:has-text('查询')", timeout=5000)
            print(f"🔎 待审核查询（{aidx}/{len(excel_codes)}）：{code}")
            rows_loc = _等待bom主表查询稳定(max_wait_s=1.8)

            if rows_loc.count() == 0:
                print(f"ℹ️ 待审核无该代码查询结果，跳过：{code}")
                continue

            row = rows_loc.first
            row.scroll_into_view_if_needed(timeout=8000)
            checked = False
            if _按容器xpath点列表行勾选(1):
                inp = row.locator("td").first.locator("input.el-checkbox__original").first
                if inp.count() > 0:
                    try:
                        checked = inp.evaluate("el => !!el.checked")
                    except Exception:
                        checked = row.locator("label.el-checkbox.is-checked").count() > 0
                else:
                    checked = row.locator("label.el-checkbox.is-checked").count() > 0
            if not checked:
                cb = row.locator("label.el-checkbox").first
                if cb.count() > 0:
                    try:
                        cb.click(timeout=5000, force=True)
                    except Exception:
                        cb.evaluate("el => el.click()")
            time.sleep(0.18)
            audit_btn = page.locator("button:has-text('审核')").first
            if audit_btn.count() == 0:
                print(f"⚠️ 代码 {code}：未找到「审核」按钮，中止待审核流程")
                break
            try:
                audit_btn.click(timeout=8000)
            except Exception as e:
                print(f"⚠️ 代码 {code}：点击「审核」失败：{e}")
                break
            dlg = page.locator(".el-dialog:visible").filter(has_text="处理意见").first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").filter(has_text="BOM审核").first
            dlg.wait_for(state="visible", timeout=8000)
            sel_wrap = dlg.locator(".el-form-item").filter(has_text="处理意见").locator(".el-select").first
            if sel_wrap.count() == 0:
                sel_wrap = dlg.locator(".el-select").first
            sel_wrap.locator(".el-input__inner").first.click(timeout=5000)
            time.sleep(0.18)
            page.locator(".el-select-dropdown:visible .el-select-dropdown__item").filter(has_text="通过").first.click(
                timeout=5000
            )
            time.sleep(0.12)
            remark = dlg.locator(".el-form-item").filter(has_text="备注").locator("textarea").first
            if remark.count() == 0:
                remark = dlg.locator("textarea").first
            remark.fill("1")
            dlg.locator("button:has-text('提交')").first.click(timeout=8000)
            try:
                dlg.wait_for(state="hidden", timeout=10000)
            except Exception:
                time.sleep(0.35)
            time.sleep(0.25)
            audited += 1
            print(f"✅ 待审核已提交（{code}）第 {audited} 条（处理意见：通过，备注：1）")

        if audited == 0:
            tail = _待审核列表行().count()
            print(
                f"ℹ️ 待审核未成功提交任何一条（最后一次查询后表格行数 {tail}）。"
                f"请确认「待审核」页签下物料代码与 Excel 一致。"
            )
        else:
            print(f"✅ 待审核流程结束，共提交 {audited} 条")

    def _工艺管理页表格数据行():
        """工艺管理列表主表体行（与待审核页类似）。"""
        for sel in (
            page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"),
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
            page.locator(".el-table__body-wrapper:visible tbody tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _关闭确认信息弹窗():
        """审核/发布后常弹出 MessageBox，会拦截后续点击。"""
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0:
            return
        for label in ("确定", "确认", "知道了", "关闭"):
            b = box.locator("button").filter(has_text=label).first
            if b.count() > 0:
                try:
                    b.click(timeout=4000)
                    time.sleep(0.4)
                    return
                except Exception:
                    pass
        btns = box.locator(".el-message-box__btns button")
        if btns.count() > 0:
            try:
                btns.first.click(timeout=4000)
                time.sleep(0.4)
            except Exception:
                pass

    def _解析工艺筛选输入框():
        """
        工艺管理「列表」筛选用的工艺编号输入框。
        必须优先匹配占位符含「工艺编号」，否则详情页「工艺编号」「工艺名称」等表单项
        也会含「工艺」，且常为 disabled，会抢走首个匹配导致 fill 永久超时。
        进一步：优先取「含查询按钮」的表单区域内的工艺编号框，避免与详情区同名占位冲突。
        """
        shells = (
            page.locator("#container .el-form").filter(has=page.locator("button:has-text('查询')")),
            page.locator("#container"),
        )
        for shell in shells:
            if shell.count() == 0:
                continue
            loc = shell.first.locator("input.el-input__inner[placeholder*='工艺编号']").first
            if loc.count() > 0:
                return loc
            loc = shell.first.locator("input.el-input__inner[placeholder*='请输入工艺编']").first
            if loc.count() > 0:
                return loc
        items = page.locator("#container .el-form-item").filter(has_text="工艺")
        for i in range(items.count()):
            it = items.nth(i)
            inp = it.locator("input.el-input__inner").first
            if inp.count() == 0:
                continue
            try:
                ph = (inp.get_attribute("placeholder") or "").strip()
            except Exception:
                ph = ""
            if "物料代码" in ph:
                continue
            if "工艺编号" in ph or "请输入工艺" in ph:
                return inp
            if "工艺名称" in ph:
                continue
        for i in range(items.count()):
            it = items.nth(i)
            inp = it.locator("input.el-input__inner").first
            if inp.count() == 0:
                continue
            try:
                ph = inp.get_attribute("placeholder") or ""
            except Exception:
                ph = ""
            if "物料代码" in ph or "工艺名称" in ph:
                continue
            return inp
        alt = page.locator("#container input.el-input__inner[placeholder*='工艺']").first
        if alt.count() > 0:
            return alt
        return None

    def _等待工艺管理页就绪(timeout_ms: int = 20000) -> bool:
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            if _解析工艺筛选输入框() is not None:
                return True
            time.sleep(0.25)
        return False

    def _工艺搜索输入框():
        _关闭确认信息弹窗()
        loc = _解析工艺筛选输入框()
        if loc is not None:
            return loc
        if _等待工艺管理页就绪(3500):
            loc = _解析工艺筛选输入框()
            if loc is not None:
                return loc
        raise RuntimeError(
            "未找到工艺管理页的「工艺」筛选框（可能仍停留在「产品BOM」或存在未关闭的确认弹窗）。"
        )

    def _工艺筛选框点击聚焦(proc_input) -> None:
        """部分页面筛选框需先点击获得焦点后才从 disabled 变为可输入。"""
        try:
            proc_input.scroll_into_view_if_needed(timeout=6000)
        except Exception:
            pass
        try:
            proc_input.click(timeout=5000)
        except Exception:
            try:
                proc_input.click(timeout=5000, force=True)
            except Exception:
                pass
        time.sleep(0.18)

    # pyright: ignore[reportUnusedFunction]
    def _等待工艺搜索输入可编辑(timeout_ms: int = 24000) -> bool:
        """
        等待列表筛选框出现在 DOM 并点击聚焦。
        工艺编号框可能短时仍为 disabled，写入由 _工艺筛选框写入文本（含 evaluate）兜底，此处不强制 is_enabled。
        """
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            try:
                inp = _工艺搜索输入框()
                if inp.count() > 0:
                    _工艺筛选框点击聚焦(inp)
                    return True
            except RuntimeError:
                pass
            time.sleep(0.22)
        return False

    def _工艺筛选框写入文本(proc_input, text: str) -> bool:
        """先点击聚焦再 fill；失败则去掉 disabled 并触发 input（适配 Vue / el-input）。"""
        v = (text or "").strip()
        for _ in range(3):
            _工艺筛选框点击聚焦(proc_input)
            try:
                proc_input.fill(v, timeout=12000)
                return True
            except Exception:
                time.sleep(0.2)
        try:
            proc_input.fill(v, timeout=12000)
            return True
        except Exception:
            pass
        try:
            proc_input.evaluate(
                """(el, val) => {
                    el.removeAttribute('disabled');
                    el.removeAttribute('readonly');
                    el.value = val;
                    el.dispatchEvent(new InputEvent('input', { bubbles: true }));
                    el.dispatchEvent(new Event('change', { bubbles: true }));
                }""",
                v,
            )
            return True
        except Exception:
            return False

    def _工艺管理查询按钮():
        btn = page.locator("#container").locator("button:has-text('查询')").first
        if btn.count() > 0:
            return btn
        return page.locator("button:has-text('查询')").first

    

    def _点击目标行的工艺编号(row, numeric_code: str) -> bool:
        """在已选定的目标行内点击工艺编号，点击后验证页面是否跳转到详情。"""
        _表格行滚入可视区(row)

        def _点击后是否跳转() -> bool:
            for _ in range(20):
                time.sleep(0.15)
                if _取表单项按标签("批记录报表").count() > 0:
                    return True
                if page.locator("text=工艺基本信息").first.count() > 0:
                    return True
            return False

        def _尝试点击(loc) -> bool:
            if loc is None or loc.count() == 0:
                return False
            try:
                loc.first.evaluate(
                    "e => { e.scrollIntoView({ block: 'center', inline: 'nearest' }); e.click(); }"
                )
                return _点击后是否跳转()
            except Exception:
                pass
            try:
                loc.first.click(timeout=3000, force=True)
                return _点击后是否跳转()
            except Exception:
                pass
            return False

        nc = numeric_code.strip()
        tokens = [nc]
        if nc.isdigit():
            tokens.append(f"FL_{nc}")
        elif nc.upper().startswith("FL_"):
            suf = nc.split("_", 1)[-1]
            if suf.isdigit():
                tokens.append(suf)

        # 1) 优先点第2列 td 中的 button 或 a（工艺编号按钮所在列）
        for td_idx in [1, 2]:
            if td_idx < row.locator("td").count():
                td = row.locator("td").nth(td_idx)
                btn = td.locator("button").first
                if btn.count() > 0:
                    if _尝试点击(btn):
                        return True
                link = td.locator("a").first
                if link.count() > 0:
                    if _尝试点击(link):
                        return True

        # 2) 遍历所有 td 找匹配代码的 cell
        td_count = row.locator("td").count()
        scored = []
        for i in range(td_count):
            cell = row.locator("td").nth(i)
            try:
                txt = cell.inner_text().strip().replace("\n", " ")
            except Exception:
                continue
            if not any(t in txt for t in tokens) or "半成品" in txt:
                continue
            pure = "".join(txt.split())
            looks_like_code = bool(pure) and all(
                (ch.isascii() and (ch.isalnum() or ch in "_-.")) for ch in pure
            )
            scored.append((0 if looks_like_code else 1, len(txt), cell))
        scored.sort(key=lambda x: (x[0], x[1]))
        for _, __, best_cell in scored:
            link = best_cell.locator("a").first
            if _尝试点击(link):
                return True
            if _尝试点击(best_cell):
                return True

        # 3) 兜底：行内任意含代码的 a 标签
        for tok in tokens:
            if _尝试点击(row.locator("td a").filter(has_text=tok)):
                return True

        # 4) 最后：用 JS 直接触发行列按钮的点击
        try:
            page.evaluate(f"""
                () => {{
                    const rows = document.querySelectorAll(
                        '#container table tbody tr, .el-table__body-wrapper table tbody tr'
                    );
                    for (const tr of rows) {{
                        if (tr.innerText.includes('{nc}') && !tr.innerText.includes('半成品')) {{
                            const btn = tr.querySelector('td:nth-child(2) button, td:nth-child(2) a, td:nth-child(3) button, td:nth-child(3) a');
                            if (btn) {{ btn.click(); return true; }}
                            const link = tr.querySelector('a');
                            if (link) {{ link.click(); return true; }}
                        }}
                    }}
                    return false;
                }}
            """)
            if _点击后是否跳转():
                return True
        except Exception:
            pass

        return False

    def _展示值匹配期望(实际: str, 期望: str) -> bool:
        """下拉展示可能被截断，允许「期望全文包含于实际」「实际为期望前缀」等宽松匹配。"""
        a = (实际 or "").strip()
        e = (期望 or "").strip()
        if not e:
            return True
        if not a:
            return False
        if a == e:
            return True
        if e in a or a in e:
            return True
        ca, ce = "".join(a.split()), "".join(e.split())
        if not ca:
            return False
        if ce in ca:
            return True
        if len(ce) >= 12 and ca.startswith(ce[:12]):
            return True
        return False

    def _工序记录报表严格匹配期望(实际: str, 期望: str) -> bool:
        """
        「工序记录报表」须与期望全文一致（仅折叠空白），不得使用 _展示值匹配期望 的宽松规则：
        否则 RC-9020-01-10 与 RC-9020-01-11 会因共用前缀 RC-9020-01-1 被误判为通过。
        """
        a = "".join((实际 or "").split())
        e = "".join((期望 or "").split())
        if not e:
            return not bool(a)
        return a == e

    def _取表单项按标签(label: str):
        """
        优先 label 文案；失败时用本地保存页面对照的稳定类名（#/produce/craft/modeling/setMaintain …）。
        例如：batchRecordReportKey / instructReportKey / instructParams（ElementUI el-form-item 附加 class）。
        """
        lb = (label or "").strip()
        vue_field_class = {
            "批记录报表": "batchRecordReportKey",
            "指令报表": "instructReportKey",
            "指令参数记录": "instructParams",
        }.get(lb)
        if vue_field_class:
            by_cls = page.locator(f".el-form-item.{vue_field_class}").first
            if by_cls.count() > 0:
                return by_cls
        loc = page.locator(".el-form-item").filter(
            has=page.locator(".el-form-item__label", has_text=label)
        ).first
        if loc.count() > 0:
            return loc
        loc = page.locator(".el-form-item").filter(has=page.locator(f"label:text('{label}')")).first
        if loc.count() > 0:
            return loc
        return page.locator(".el-form-item").filter(has_text=label).first

    def _读取表单项下拉展示(form_item) -> str:
        if form_item.count() == 0:
            return ""
        sel_in = form_item.locator(".el-select .el-input__inner").first
        if sel_in.count() > 0:
            try:
                v = sel_in.input_value()
                if v and str(v).strip():
                    return str(v).strip()
            except Exception:
                pass
            try:
                return sel_in.inner_text(timeout=3000).strip()
            except Exception:
                pass
        inp = form_item.locator("input.el-input__inner").first
        if inp.count() > 0:
            try:
                v = inp.input_value()
                if v and str(v).strip():
                    return str(v).strip()
            except Exception:
                pass
            try:
                return inp.inner_text(timeout=3000).strip()
            except Exception:
                pass
        return ""

    def _等待工艺详情表单就绪(timeout_ms: int = 15000) -> bool:
        deadline = time.time() + timeout_ms / 1000.0
        while time.time() < deadline:
            _关闭确认信息弹窗()
            it = _取表单项按标签("批记录报表")
            if it.count() > 0:
                t = _读取表单项下拉展示(it)
                if t or it.locator(".el-select").count() > 0:
                    return True
            if page.locator("text=工艺基本信息").first.count() > 0:
                try:
                    page.locator("text=工艺基本信息").first.wait_for(state="visible", timeout=800)
                    return True
                except Exception:
                    pass
            time.sleep(0.25)
        return False

    def _工艺详情三项报表期望值():
        return (
            ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
            ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
            ("指令参数记录", "饮片包装批指令-新"),
        )

    def _读取工序列表项文案(li_el):
        """li.working-procedure-item：<b class=\"index\"> 序号 + <div> 工序名。"""
        try:
            idx_n = li_el.locator("b.index").first
            div_n = li_el.locator("div").first
            idx_t = idx_n.inner_text().strip() if idx_n.count() > 0 else ""
            name_t = div_n.inner_text().strip() if div_n.count() > 0 else ""
            if idx_t and name_t:
                return f"{idx_t}、{name_t}"
            raw = li_el.inner_text().strip().replace("\n", " ")
            return raw or name_t or idx_t
        except Exception:
            return ""

    def _报表下拉括号统一(s: str) -> str:
        """选项 DOM 可能为半角括号，期望文案为全角「（」。"""
        return (s or "").replace("(", "（").replace(")", "）")

    def _表单项_el_select_点击选项节点(opt) -> bool:
        """部分页面选项文案在 li > span 内，点 span 更贴近手工操作。"""
        try:
            opt.scroll_into_view_if_needed(timeout=5000)
        except Exception:
            pass
        sp = opt.locator(":scope > span").first
        if sp.count() == 0:
            sp = opt.locator("span").first
        if sp.count() > 0:
            try:
                sp.click(timeout=7000)
                return True
            except Exception:
                try:
                    sp.evaluate("e => e.click()")
                    return True
                except Exception:
                    pass
        try:
            opt.click(timeout=7000)
            return True
        except Exception:
            try:
                opt.evaluate("e => e.click()")
                return True
            except Exception:
                return False

    def _展开表单项_el_select(wrap, label_hint: str = "") -> bool:
        """
        ElementUI el-select 的内层 input 常为 readonly（placeholder 如「请选择批记录报表」），
        不能只依赖普通 click；依次点 input / .el-input 外壳 / .el-select，并 force + evaluate 兜底。
        """
        inner = wrap.locator(".el-input__inner").first
        shell = wrap.locator(".el-input").first
        for target, force in (
            (inner, False),
            (inner, True),
            (shell, False),
            (shell, True),
            (wrap, False),
            (wrap, True),
        ):
            if target.count() == 0:
                continue
            try:
                target.scroll_into_view_if_needed(timeout=6000)
                target.click(timeout=7000, force=force)
                return True
            except Exception:
                continue
        try:
            if inner.count() > 0:
                inner.evaluate(
                    "e => { e.scrollIntoView({ block: 'center' }); e.dispatchEvent(new MouseEvent('click', { bubbles: true })); }"
                )
                return True
        except Exception:
            pass
        if label_hint:
            print(f"⚠️ 下拉「{label_hint}」：展开 el-select（readonly）失败")
        return False

    def _表单项_el_select_选择(label: str, option_text: str) -> bool:
        """工艺基本信息区 ElementUI 下拉：展开后在可见下拉层中选中文案（按 RC 码等关键字匹配）。"""
        _关闭确认信息弹窗()
        item = _取表单项按标签(label)
        if item.count() == 0:
            print(f"⚠️ 下拉「{label}」：未找到表单项")
            return False
        wrap = item.locator(".el-select").first
        if wrap.count() == 0:
            print(f"⚠️ 下拉「{label}」：非 el-select")
            return False
        if not _展开表单项_el_select(wrap, label):
            return False
        time.sleep(0.45)
        dd = page.locator(".el-select-dropdown:visible").last
        try:
            dd.wait_for(state="visible", timeout=12000)
        except Exception:
            print(f"⚠️ 下拉「{label}」：选项面板未在时限内出现")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        ot = _报表下拉括号统一((option_text or "").strip())
        token = ot.split()[0] if ot else ""
        if not token:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        want_modify = "修改" in ot
        items = dd.locator(".el-select-dropdown__item")
        exact_ok = []
        token_ok = []
        for i in range(min(items.count(), 200)):
            o = items.nth(i)
            try:
                if not o.is_visible():
                    continue
            except Exception:
                continue
            try:
                raw_t = o.inner_text().strip().replace("\n", " ")
            except Exception:
                continue
            t = _报表下拉括号统一(raw_t)
            if token not in t and token not in raw_t:
                continue
            if ("修改" in t or "修改" in raw_t) and not want_modify:
                continue
            if _展示值匹配期望(t, ot) or _展示值匹配期望(raw_t, ot):
                exact_ok.append(o)
            else:
                token_ok.append(o)
        pick = exact_ok[0] if exact_ok else (token_ok[0] if token_ok else None)
        if pick is None:
            opts = dd.locator(".el-select-dropdown__item").filter(has_text=token)
            if opts.count() > 0:
                pick = opts.first
        if pick is None:
            print(f"⚠️ 下拉「{label}」：无匹配选项（关键字 {token!r}）")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        if not _表单项_el_select_点击选项节点(pick):
            print(f"⚠️ 下拉「{label}」：点击选项失败")
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return False
        time.sleep(0.4)
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        return True

    def _加工顺序确认删除弹窗():
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0:
            return
        for txt in ("确定", "确认", "删除", "是"):
            b = box.locator("button").filter(has_text=txt).first
            if b.count() > 0:
                try:
                    b.click(timeout=5000)
                    time.sleep(0.35)
                    return
                except Exception:
                    pass

    def _加工顺序删至保留包装工序(*, verbose: bool = False) -> bool:
        """删除工序直至仅剩 1 条；如果存在多个包装变体，则优先删除带修饰语的包装项，只保留纯「包装」。"""
        _关闭确认信息弹窗()

        _加工顺序删除按钮_XPATH = (
            "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[2]/div/div[2]/div[1]/div[1]/button[2]"
        )

        def _当前工序条数():
            w = page.locator("#container li.working-procedure-item")
            if w.count() == 0:
                w = page.locator("li.working-procedure-item")
            return w, w.count()

        def _读取工序项名称规范化(row) -> str:
            tx = _读取工序列表项文案(row)
            tx = (tx or "").strip().replace("\n", " ")
            tx = re.sub(r"^\s*\d+\s*[、,，.。\- ]\s*", "", tx)
            tx = re.sub(r"^\s*\d+\s+", "", tx)
            return tx.strip()

        def _规范化工序名(tx: str) -> str:
            s = (tx or "").strip().replace("\n", " ")
            s = re.sub(r"^\s*\d+\s*[、,，.。\- ]\s*", "", s)
            s = re.sub(r"^\s*\d+\s+", "", s)
            s = s.replace("（", "(").replace("）", ")")
            return s.strip()

        def _是否纯包装(tx: str) -> bool:
            s = _规范化工序名(tx)
            return s == "包装"

        def _点击删除按钮(row) -> bool:
            """先点用户提供的固定 XPath，再按行内删除图标/按钮兜底。"""
            xp = page.locator(f"xpath={_加工顺序删除按钮_XPATH}")
            if xp.count() > 0:
                try:
                    xp.first.scroll_into_view_if_needed(timeout=5000)
                    xp.first.click(timeout=6000)
                    return True
                except Exception:
                    try:
                        xp.first.evaluate("e => { e.scrollIntoView({block:'center'}); e.click(); }")
                        return True
                    except Exception:
                        pass
            trash = row.locator(
                ".el-icon-delete, i[class*='el-icon-delete'], span[class*='delete'], "
                "[class*='icon-delete'], button:has-text('删除')"
            ).first
            if trash.count() == 0:
                ib = row.locator("i, svg, button")
                ic = ib.count()
                if ic > 0:
                    trash = ib.nth(ic - 1)
            if trash.count() == 0:
                return False
            try:
                trash.scroll_into_view_if_needed(timeout=5000)
                trash.click(timeout=6000)
                return True
            except Exception:
                try:
                    trash.evaluate("e => e.click()")
                    return True
                except Exception:
                    return False

        _, n0 = _当前工序条数()
        if verbose and n0 > 0:
            print(f"      └─ 加工顺序当前共 {n0} 条")

        for _ in range(24):
            wp = page.locator("#container li.working-procedure-item")
            if wp.count() == 0:
                wp = page.locator("li.working-procedure-item")
            n = wp.count()
            if n <= 1:
                only_tx = _规范化工序名(_读取工序列表项文案(wp.first)) if n == 1 else ""
                if verbose:
                    if n == 1:
                        print(f"      └─ 加工顺序实际只有 1 条：{only_tx!r}，不再删除")
                    else:
                        print("      └─ 加工顺序已无数据，结束删除")
                return True

            pure_rows = []
            non_pure_rows = []
            for i in range(n):
                tx = _规范化工序名(_读取工序列表项文案(wp.nth(i)))
                if _是否纯包装(tx):
                    pure_rows.append((i, tx))
                else:
                    non_pure_rows.append((i, tx))

            if len(pure_rows) == 1 and not non_pure_rows:
                if verbose:
                    print("      └─ 已仅剩 1 条纯「包装」，不再删除")
                return True

            if non_pure_rows:
                del_i, del_tx = non_pure_rows[0]
            else:
                del_i, del_tx = n - 1, _规范化工序名(_读取工序列表项文案(wp.nth(n - 1)))

            del_tx = (del_tx or f"第{del_i + 1}条").strip()
            if verbose:
                print(f"      └─ 删除工序项（保留纯「包装」）：{del_tx!r}")
            row = wp.nth(del_i)
            try:
                row.click(timeout=5000, force=True)
                time.sleep(0.2)
            except Exception:
                try:
                    row.evaluate("e => { e.scrollIntoView({block:'center'}); e.click(); }")
                    time.sleep(0.2)
                except Exception:
                    pass
            if not _点击删除按钮(row):
                print(f"⚠️ 加工顺序：未找到可点击的删除按钮（目标：{del_tx!r}）")
                return False
            time.sleep(0.45)
            _加工顺序确认删除弹窗()
            _关闭确认信息弹窗()
            time.sleep(0.4)
        return page.locator("li.working-procedure-item").count() <= 1

    def _尝试点击保存工艺相关按钮(*, verbose: bool = False) -> bool:
        for name in ("保存工艺信息", "保存工艺", "保存基本信息", "保存工序信息", "保存"):
            btn = page.locator("#container button.el-button").filter(has_text=name).first
            if btn.count() > 0:
                try:
                    if btn.is_visible():
                        btn.scroll_into_view_if_needed(timeout=3000)
                        btn.click(timeout=2500)
                        _关闭确认信息弹窗()
                        if verbose:
                            print(f"      └─ 已点击「{name}」")
                        return True
                except Exception:
                    continue
        if verbose:
            print("      └─ 未找到可见的保存类按钮（保存工艺信息 / 保存工序信息 …）")
        return False

    def _尝试修复工艺详情页(code: str = "") -> bool:
        """若三项报表或加工顺序不符，在详情页改下拉、删多余工序。返回 True 表示所有项均修复成功。"""
        pfx = f"   [{code}] " if code else "   "
        print(f"{pfx}──────── 自动修正过程 ────────")
        print(f"{pfx}① 三项报表下拉（批记录 / 指令报表 / 指令参数记录）")
        all_reports_ok = True
        for lab, exp in _工艺详情三项报表期望值():
            item = _取表单项按标签(lab)
            if item.count() == 0:
                print(f"{pfx}   ⚠️ 「{lab}」：未找到表单项，跳过")
                all_reports_ok = False
                continue
            # 先验证当前值
            cur = _读取表单项下拉展示(item)
            if _展示值匹配期望(cur, exp) and cur.strip():
                print(f"{pfx}   ○ 「{lab}」已是目标值，跳过（当前：{cur!r}）")
                continue

            print(f"{pfx}   ⋯ 「{lab}」当前 {cur!r} → 期望 {exp!r}")
            # 最多重试 2 次
            success = False
            for attempt in range(2):
                ok_sel = _表单项_el_select_选择(lab, exp)
                time.sleep(0.35)
                # 验证是否真的选上了
                cur_after = _读取表单项下拉展示(item)
                if _展示值匹配期望(cur_after, exp) and cur_after.strip():
                    print(f"{pfx}   ✅ 「{lab}」下拉选择完成（第{attempt+1}次，当前：{cur_after!r}）")
                    success = True
                    break
                else:
                    print(f"{pfx}   ⚠️ 「{lab}」下拉选择后验证失败（当前：{cur_after!r}），{'重试…' if attempt < 1 else '跳过'}")
                    if not ok_sel:
                        print(f"{pfx}   ⚠️ 「{lab}」下拉点选本身也失败")
            if not success:
                all_reports_ok = False
            time.sleep(0.2)
        print(f"{pfx}② 加工顺序（删至仅保留含「包装」的一条）")
        ok_del = _加工顺序删至保留包装工序(verbose=True)
        print(f"{pfx}   {'✅' if ok_del else '❌'} 加工顺序精简{'完成' if ok_del else '异常退出'}")
        time.sleep(0.35)
        print(f"{pfx}③ 最终验证三项报表 + 加工顺序")
        ok3b, detail_lines = _校验工艺基本信息三项报表字段()
        for ln in detail_lines:
            print(f"{pfx}   {ln}")
        ok_step, step_lines, _ = _校验加工顺序并点击包装再验工序记录报表()
        for ln in step_lines:
            print(f"{pfx}   {ln}")
        all_ok = all_reports_ok and ok_del and ok3b and ok_step
        
        print(f"{pfx}④ 点击保存工艺信息")
        if _尝试点击保存工艺相关按钮(verbose=True):
            print(f"{pfx}   ✅ 已点击保存工艺信息")
        else:
            print(f"{pfx}   ⚠️ 未找到或无法点击保存工艺信息按钮")
        
        print(f"{pfx}──────── 自动修正{'完成' if all_ok else '仍有不符'} ────────")
        return all_ok

    def _校验工艺基本信息三项报表字段():
        """
        进入工艺详情（工艺基本信息）后校验三个下拉展示是否与期望一致。
        """
        checks = _工艺详情三项报表期望值()
        lines = []
        all_ok = True
        for lab, exp in checks:
            item = _取表单项按标签(lab)
            if item.count() == 0:
                all_ok = False
                lines.append(f"❌ 「{lab}」：未找到表单项")
                continue
            actual = _读取表单项下拉展示(item)
            ok = _展示值匹配期望(actual, exp)
            if not ok:
                all_ok = False
            mark = "✅" if ok else "❌"
            lines.append(f"{mark} 「{lab}」展示：{actual!r} — 期望：{exp!r}")
        return all_ok, lines

    def _侧边点击一级菜单(module_name: str, timeout_ms: int = 15000) -> bool:
        """一级侧边菜单（如 生产管理）：`b.quick-name` 在折叠/滚动后可能失效，做多选择器兜底。"""
        candidates = (
            page.locator("b.quick-name").filter(has_text=module_name).first,
            page.locator(".el-submenu__title").filter(has_text=module_name).first,
            page.locator(".el-menu-item").filter(has_text=module_name).first,
            page.locator(".sidebar-container .el-menu").get_by_text(module_name, exact=True).first,
            page.locator(".sidebar-container").get_by_text(module_name, exact=True).first,
            page.locator("[class*='sidebar']").get_by_text(module_name, exact=True).first,
            page.get_by_role("menuitem", name=module_name).first,
            page.locator(".nest-menu-title, .submenu-title, .menu-title").filter(has_text=module_name).first,
        )
        for loc in candidates:
            try:
                if loc.count() == 0:
                    continue
                loc.scroll_into_view_if_needed(timeout=8000)
                loc.click(timeout=timeout_ms, force=True)
                return True
            except Exception:
                try:
                    loc.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
                    return True
                except Exception:
                    continue
        return False

    def _工艺侧栏展开并点击子菜单(sub_name: str) -> bool:
        """
        侧栏：展开「工艺」分组 → 点击子菜单（标准工序 / 工艺管理 等）。
        子项 DOM 常见为 div.child-menu-item.click-interactive > div.child-menu-name，应点击整行。
        不强制先点「生产管理」：若已在生产模块且工艺已展开，可直接点行。
        优先在固定 XPath 宿主内查找（你提供的侧栏子区）：/html/body/div[3]/div[1]/div[2]/div/div[2]/div[1]
        """
        _关闭确认信息弹窗()
        tmo = 15000
        sub = (sub_name or "").strip()
        if not sub:
            return False

        _SIDEBAR_CHILD_MENU_HOST_XPATH = (
            "/html/body/div[3]/div[1]/div[2]/div/div[2]/div[1]"
        )

        def _侧栏子菜单宿主():
            loc = page.locator(f"xpath={_SIDEBAR_CHILD_MENU_HOST_XPATH}").first
            if loc.count() == 0:
                return None
            return loc

        def _点击_child_menu_item_整行(roots) -> bool:
            """在多个根下查找 child-menu-item 整行（优先 XPath 宿主）。"""
            for root in roots:
                if root is None:
                    continue
                try:
                    if hasattr(root, "count") and root.count() == 0:
                        continue
                except Exception:
                    continue
                row = root.locator("div.child-menu-item.click-interactive").filter(
                    has=page.locator("div.child-menu-name", has_text=re.compile("^" + re.escape(sub) + r"\s*$"))
                ).first
                if row.count() == 0:
                    row = root.locator("div.child-menu-item.click-interactive").filter(
                        has=page.locator("div.child-menu-name", has_text=sub)
                    ).first
                if row.count() == 0:
                    row = root.locator("div.child-menu-item.click-interactive").filter(has_text=sub).first
                if row.count() == 0:
                    continue
                try:
                    row.scroll_into_view_if_needed(timeout=8000)
                    row.click(timeout=tmo, force=True)
                    time.sleep(0.75)
                    _关闭确认信息弹窗()
                    print(f"✅ 侧栏已点击「{sub}」（child-menu-item 整行）")
                    return True
                except Exception:
                    try:
                        row.evaluate(
                            "e => { e.scrollIntoView({block:'center'}); e.dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true})); }"
                        )
                        time.sleep(0.75)
                        _关闭确认信息弹窗()
                        print(f"✅ 侧栏已触达「{sub}」（child-menu-item 脚本点击）")
                        return True
                    except Exception:
                        continue
            return False

        def _展开工艺分组(roots) -> None:
            for root in roots:
                if root is None:
                    continue
                try:
                    if hasattr(root, "count") and root.count() == 0:
                        continue
                except Exception:
                    continue
                try:
                    t = root.locator("span.title:text('工艺')").first
                    if t.count() > 0:
                        t.scroll_into_view_if_needed(timeout=8000)
                        t.click(timeout=tmo, force=True)
                        time.sleep(0.55)
                        return
                except Exception as e:
                    print(f"⚠️ 展开侧栏「工艺」分组失败：{e}")

        host = _侧栏子菜单宿主()
        roots_ordered = []
        if host is not None:
            roots_ordered.append(host)
        roots_ordered.append(page)

        # 1) 优先 XPath 宿主内整行，再全页
        if _点击_child_menu_item_整行(roots_ordered):
            return True
        _展开工艺分组(roots_ordered)
        if _点击_child_menu_item_整行(roots_ordered):
            return True

        # 2) 可选：点一级「生产管理」后再展开工艺（部分布局一级不叫 quick-name）
        if _侧边点击一级菜单("生产管理", timeout_ms=tmo):
            time.sleep(0.35)
        else:
            print("ℹ️ 侧栏未点到「生产管理」（可能已在该模块或一级入口不同），继续尝试工艺子菜单…")
        _展开工艺分组(roots_ordered)
        _关闭确认信息弹窗()
        if _点击_child_menu_item_整行(roots_ordered):
            return True

        # 3) 兜底：仅点 child-menu-name（旧逻辑），仍优先 XPath 宿主
        name_rows = []
        if host is not None:
            name_rows.append(host)
        name_rows.append(page)
        candidates = []
        for base in name_rows:
            candidates.extend(
                (
                    base.locator("div.child-menu-item.click-interactive div.child-menu-name").filter(
                        has_text=re.compile("^" + re.escape(sub) + r"\s*$")
                    ).first,
                    base.locator("div.child-menu-name").filter(has_text=sub).first,
                )
            )
        candidates.extend(
            (
                page.locator(".sidebar-container div.child-menu-name").filter(has_text=sub).first,
                page.locator(".nest-menu .child-menu-name").filter(has_text=sub).first,
                page.locator(".sidebar-container .el-menu-item").filter(has_text=sub).first,
                page.locator(".el-menu-item").filter(has_text=sub).first,
            )
        )
        for child in candidates:
            if child.count() == 0:
                continue
            try:
                child.scroll_into_view_if_needed(timeout=8000)
                child.click(timeout=tmo, force=True)
                time.sleep(0.75)
                _关闭确认信息弹窗()
                print(f"✅ 侧栏已点击「{sub}」")
                return True
            except Exception:
                try:
                    child.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.dispatchEvent(new MouseEvent('click',{bubbles:true})); }"
                    )
                    time.sleep(0.75)
                    _关闭确认信息弹窗()
                    print(f"✅ 侧栏已触达「{sub}」（脚本点击）")
                    return True
                except Exception:
                    continue

        try:
            ok = page.evaluate(
                """(sub, hostXp) => {
                function firstByXPath(xp) {
                    try {
                        const r = document.evaluate(
                            xp, document, null,
                            XPathResult.FIRST_ORDERED_NODE_TYPE, null
                        );
                        return r.singleNodeValue;
                    } catch (e) { return null; }
                }
                const host = hostXp ? firstByXPath(hostXp) : null;
                const scope = (host && host.nodeType === 1) ? host : document.body;
                const rows = scope.querySelectorAll('div.child-menu-item.click-interactive');
                for (const row of rows) {
                    const nm = row.querySelector('div.child-menu-name');
                    const t = (nm ? nm.innerText : row.innerText || '').replace(/\\s+/g, ' ').trim();
                    if (t === sub || t.startsWith(sub)) {
                        row.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
                        return true;
                    }
                }
                const root = document.querySelector('.sidebar-container')
                    || document.querySelector('.el-menu')
                    || document.body;
                const els = root.querySelectorAll('div.child-menu-name, a.el-menu-item, li.el-menu-item');
                for (const el of els) {
                    const t = (el.innerText || '').replace(/\\s+/g, ' ').trim();
                    if (!t) continue;
                    if (t === sub || t.startsWith(sub)) {
                        el.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
                        return true;
                    }
                }
                return false;
            }""",
                sub,
                _SIDEBAR_CHILD_MENU_HOST_XPATH,
            )
            if ok:
                time.sleep(0.85)
                _关闭确认信息弹窗()
                print(f"✅ 侧栏「{sub}」已由页面脚本兜底点击（含 XPath 宿主）")
                return True
        except Exception as e:
            print(f"⚠️ 侧栏脚本兜底点击「{sub}」失败：{e}")

        print(f"⚠️ 未在侧栏点到「{sub}」（请核对菜单是否改名或需先展开权限）")
        return False

    def _进入标准工序() -> bool:
        """直接跳转标准工序页面 URL。"""
        print("📂 进入：工艺 -> 标准工序")
        try:
            page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/standard", timeout=15000)
            page.wait_for_load_state("domcontentloaded", timeout=10000)
            time.sleep(1.0)
            _关闭确认信息弹窗()
            print("✅ 已进入「标准工序」(URL 直接跳转)")
            return True
        except Exception as e:
            print(f"⚠️ 进入标准工序失败：{e}")
            return False

    def _标准工序页主表数据行():
        for sel in (
            page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"),
            page.locator("#container .el-table__body-wrapper tbody tr"),
            page.locator("#container table.el-table__body tbody tr"),
        ):
            try:
                if sel.count() > 0:
                    return sel
            except Exception:
                continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _标准工序点击左侧树包装() -> bool:
        """标准工序页左侧分类树：展开「非毒性生产」并选中「包装」或其包装变体节点。"""
        tree = None
        for loc in (
            page.locator("#container .el-tree").first,
            page.locator(".el-aside .el-tree").first,
            page.locator(".el-tree").first,
        ):
            try:
                if loc.count() > 0:
                    tree = loc
                    break
            except Exception:
                continue
        if tree is None:
            print("⚠️ 标准工序：未找到左侧 el-tree")
            return False
        parent = tree.locator(".el-tree-node").filter(has_text="非毒性生产").first
        if parent.count() > 0:
            try:
                expanded = parent.evaluate(
                    "el => el.classList.contains('is-expanded') || !!el.querySelector('.is-expanded')"
                )
            except Exception:
                expanded = False
            if not expanded:
                exp = parent.locator(".el-tree-node__expand-icon").first
                if exp.count() > 0:
                    try:
                        exp.click(timeout=5000)
                    except Exception:
                        exp.click(timeout=5000, force=True)
                    time.sleep(0.35)
        candidates = (
            tree.locator(".el-tree-node__content").filter(has_text=re.compile(r"^包装\s*$")).first,
            tree.locator(".el-tree-node__content").filter(has_text=re.compile(r"包装")).first,
            tree.get_by_text("包装", exact=True).first,
            tree.get_by_text(re.compile(r"包装")).first,
        )
        pack = None
        for cand in candidates:
            try:
                if cand.count() > 0:
                    pack = cand
                    break
            except Exception:
                continue
        if pack is None:
            print("⚠️ 标准工序：左侧树未找到「包装」节点")
            return False
        try:
            pack.scroll_into_view_if_needed(timeout=8000)
            pack.click(timeout=8000)
        except Exception:
            pack.click(timeout=8000, force=True)
        time.sleep(0.45)
        print("✅ 标准工序：已点击左侧树「包装」")
        return True

    # 标准工序列表：「包装」行第 11 列操作区第 3 个按钮为「工艺同步」（用户提供 XPath）
    _标准工序包装工艺同步按钮_XPATH = (
        '//*[@id="container"]/div/div[1]/div[2]/div/div[1]/div[1]/div[2]/div/div/div/div[3]/table/tbody/tr[4]/td[11]/div/button[3]'
    )

    def _标准工序点击包装行工艺同步() -> bool:
        """右侧「包装」行点击「工艺同步」：优先用户提供的 XPath，再按行名 + td[11] button[3] 兜底。"""
        _关闭确认信息弹窗()

        def _点击工艺同步按钮(btn) -> bool:
            try:
                btn.scroll_into_view_if_needed(timeout=8000)
                btn.click(timeout=8000)
            except Exception:
                try:
                    btn.click(timeout=8000, force=True)
                except Exception:
                    btn.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
            print("✅ 标准工序：已点击「包装」行的「工艺同步」，等待弹窗…")
            return True

        xp_btn = page.locator(f"xpath={_标准工序包装工艺同步按钮_XPATH}")
        if xp_btn.count() > 0:
            return _点击工艺同步按钮(xp_btn.first)

        rows = _标准工序页主表数据行()
        for i in range(rows.count()):
            row = rows.nth(i)
            name_ok = False
            try:
                for cell in row.locator("td").all():
                    t = (cell.inner_text() or "").strip().replace("\n", " ")
                    if t == "包装":
                        name_ok = True
                        break
            except Exception:
                continue
            if not name_ok:
                continue
            sync = row.locator("td").nth(10).locator("div button").nth(2)
            if sync.count() == 0:
                sync = row.locator("button").filter(has_text="工艺同步").first
            if sync.count() == 0:
                sync = row.locator("button, a, .el-button, span").filter(has_text="工艺同步").first
            if sync.count() == 0:
                continue
            return _点击工艺同步按钮(sync)

        print("⚠️ 标准工序：未找到「包装」行的「工艺同步」按钮（XPath 与按行扫描均失败）")
        return False

    def _等待工艺同步弹窗(max_wait_s=24):
        """
        点击「工艺同步」后等待弹窗就绪。大表（数千行）加载较慢，不用 :visible 过滤 el-dialog。
        以「工艺选择」区或 placeholder 含「物料/物料组」的输入框出现为准。
        """
        t0 = time.monotonic()
        while time.monotonic() - t0 < max_wait_s:
            _关闭确认信息弹窗()
            for loc in (
                page.locator(".el-dialog__wrapper").filter(has_text="工艺选择").last,
                page.locator(".el-dialog__wrapper").filter(has_text="工艺同步").last,
                page.locator(".el-dialog").filter(has_text="工艺选择").last,
                page.get_by_role("dialog").filter(has_text="工艺选择").last,
            ):
                try:
                    if loc.count() > 0 and loc.is_visible():
                        return loc
                except Exception:
                    continue
            for ph in ("请输入物料/物料组", "请输入物料", "物料/物料组", "物料"):
                inp = page.locator(f"input[placeholder*='{ph}']").last
                try:
                    if inp.count() > 0 and inp.is_visible():
                        wrap = page.locator(".el-dialog__wrapper").filter(has=inp).last
                        if wrap.count() > 0:
                            return wrap
                        inner = page.locator(".el-dialog").filter(has=inp).last
                        if inner.count() > 0:
                            return inner
                        return page.locator("body")
                except Exception:
                    continue
            time.sleep(0.12)
        print(f"⚠️ 标准工序：「工艺同步」弹窗未出现（已等待 {max_wait_s}s）")
        return None

    def _工艺同步弹窗物料输入框():
        """工艺同步弹窗内「物料/物料组」筛选框（勿用「工艺名称」框）。"""
        for ph in (
            "请输入物料/物料组",
            "请输入物料",
            "物料/物料组",
        ):
            loc = page.locator(f"input[placeholder*='{ph}']").last
            if loc.count() > 0:
                return loc
        items = page.locator(".el-dialog__wrapper .el-form-item").filter(
            has_text=re.compile(r"物料")
        )
        if items.count() > 0:
            inp = items.last.locator("input.el-input__inner").first
            if inp.count() > 0:
                return inp
        return page.locator(".el-dialog__wrapper input.el-input__inner").last

    def _标准工序弹窗按物料代码查询(dlg, code: str) -> bool:
        code = str(code).strip()
        name_inp = page.locator("input[placeholder*='工艺名称']").last
        if name_inp.count() > 0:
            try:
                name_inp.fill("")
            except Exception:
                pass
        mat_inp = _工艺同步弹窗物料输入框()
        if mat_inp.count() == 0:
            print("⚠️ 标准工序：弹窗内未找到「物料/物料组」输入框")
            return False
        try:
            mat_inp.click(timeout=5000)
            mat_inp.fill(code)
        except Exception:
            mat_inp.click(timeout=5000, force=True)
            mat_inp.fill(code)
        qbtn = None
        if dlg is not None:
            try:
                qbtn = dlg.locator("button:has-text('查询')").first
                if qbtn.count() == 0:
                    qbtn = None
            except Exception:
                qbtn = None
        if qbtn is None or qbtn.count() == 0:
            qbtn = page.locator(".el-dialog__wrapper button:has-text('查询')").last
        if qbtn.count() == 0:
            print("⚠️ 标准工序：弹窗内未找到「查询」按钮")
            return False
        try:
            qbtn.click(timeout=8000)
        except Exception:
            qbtn.click(timeout=8000, force=True)
        print(f"🔎 标准工序工艺同步：已按物料代码查询 {code}")
        loading = page.locator(".el-dialog__wrapper .el-loading-mask").last
        t0 = time.monotonic()
        while time.monotonic() - t0 < 12:
            try:
                if loading.count() == 0 or not loading.is_visible():
                    break
            except Exception:
                break
            time.sleep(0.08)
        time.sleep(0.25)
        return True

    def _工艺同步弹窗选目标行(dlg, code: str):
        """查询后选含当前代码且非 BCP/半成品的行；若无代码匹配则取首条非 BCP。"""
        roots = []
        if dlg is not None:
            roots.append(dlg)
        roots.extend(
            (
                page.locator(".el-dialog__wrapper").filter(has_text="工艺选择").last,
                page.locator(".el-dialog__wrapper").last,
            )
        )
        rows = None
        for root in roots:
            try:
                if root.count() == 0:
                    continue
            except Exception:
                continue
            for sel in (
                root.locator("table.el-table__body tbody tr"),
                root.locator(".el-table__body-wrapper tbody tr"),
            ):
                try:
                    if sel.count() > 0:
                        rows = sel
                        break
                except Exception:
                    continue
            if rows is not None:
                break
        if rows is None or rows.count() == 0:
            return None
        code_s = str(code).strip()
        fallback = None
        for i in range(rows.count()):
            r = rows.nth(i)
            if _行包含半成品或bcp(r):
                continue
            try:
                txt = r.inner_text()
            except Exception:
                txt = ""
            if code_s and code_s in txt:
                return r
            if fallback is None:
                fallback = r
        return fallback

    def _标准工序工艺同步弹窗选行并下一步(code: str) -> bool:
        """工艺同步弹窗：等待打开 → 物料代码查询 → 选非 BCP 行 → 应用工序「包装」→ 下一步。"""
        code = str(code).strip()
        dlg = _等待工艺同步弹窗(max_wait_s=24)
        if dlg is None:
            return False
        print("✅ 标准工序：「工艺同步」弹窗已就绪")
        if not _标准工序弹窗按物料代码查询(dlg, code):
            return False

        target = _工艺同步弹窗选目标行(dlg, code)
        if target is None:
            print(f"⚠️ 代码 {code}：工艺同步弹窗查询后无匹配的非 BCP 行")
            return False
        print(f"✅ 代码 {code}：工艺同步弹窗已选中非 BCP 行")

        sel = target.locator(".el-select").first
        if sel.count() == 0:
            sel = target.locator(".el-input__inner").first
        if sel.count() == 0:
            print(f"⚠️ 代码 {code}：工艺同步行内未找到「应用工序」下拉")
            return False
        try:
            sel.click(timeout=5000)
        except Exception:
            sel.click(timeout=5000, force=True)
        time.sleep(0.8)  # 延长等待下拉展开
        
        # 优先找「包装」
        opt = None
        target_text = "包装"
        for _ in range(12):  # 增加轮询次数
            time.sleep(0.35)
            opt = page.locator(".el-select-dropdown__item").filter(
                has_text=re.compile(r"^包装\s*$")
            ).first
            if opt.count() == 0:
                opt = page.locator(".el-select-dropdown__item").filter(
                    has_text="包装"
                ).first
            if opt.count() > 0:
                try:
                    if opt.is_visible():
                        break
                except Exception:
                    opt = None
            if opt.count() == 0:
                opt = None
        if opt is None:
            # 兜底：选第一个可见选项
            opts = page.locator(".el-select-dropdown__item")
            if opts.count() > 0:
                for i in range(opts.count()):
                    try:
                        candidate = opts.nth(i)
                        if candidate.is_visible():
                            opt = candidate
                            target_text = candidate.text_content().strip() if candidate.text_content() else "未知"
                            break
                    except Exception:
                        continue
        if opt is None or opt.count() == 0:
            print(f"⚠️ 代码 {code}：「应用工序」下拉中未找到任何选项")
            return False
        
        # 多次尝试选择，确保成功
        select_success = False
        for attempt in range(3):
            try:
                opt.scroll_into_view_if_needed(timeout=3000)
                opt.hover()
                time.sleep(0.2)
                opt.click(timeout=5000, force=True)
                time.sleep(0.6)
                
                # 触发 Vue 响应式更新：派发 change 事件
                try:
                    sel.evaluate("""el => {
                        if (el.dispatchEvent) {
                            const event = new Event('change', { bubbles: true });
                            el.dispatchEvent(event);
                        }
                    }""")
                except Exception:
                    pass
                
                # 验证选择结果
                try:
                    selected_val = sel.evaluate("el => el.value")
                    if selected_val and selected_val.strip() and selected_val != "请选择工序":
                        print(f"✅ 代码 {code}：应用工序选择成功 ({selected_val})")
                        select_success = True
                        break
                    else:
                        print(f"⚠️ 代码 {code}：第{attempt+1}次选择后值为空，重试...")
                        # 重新打开下拉
                        sel.click(timeout=3000)
                        time.sleep(0.5)
                except Exception as e:
                    print(f"⚠️ 代码 {code}：验证选择失败 {e}，重试...")
                    sel.click(timeout=3000)
                    time.sleep(0.5)
            except Exception as e:
                print(f"⚠️ 代码 {code}：第{attempt+1}次点击失败 {e}")
                try:
                    opt.evaluate("el => el.click()")
                    time.sleep(0.5)
                except Exception:
                    pass
        
        if not select_success:
            # 最终兜底：直接设置值并触发事件
            print(f"⚠️ 代码 {code}：常规选择失败，尝试直接设置值...")
            try:
                sel.evaluate(f"""el => {{
                    el.value = "{target_text}";
                    if (el.dispatchEvent) {{
                        const event = new Event('input', {{ bubbles: true }});
                        el.dispatchEvent(event);
                        const changeEvent = new Event('change', {{ bubbles: true }});
                        el.dispatchEvent(changeEvent);
                    }}
                }}""")
                time.sleep(0.4)
                selected_val = sel.evaluate("el => el.value")
                if selected_val and selected_val != "请选择工序":
                    print(f"✅ 代码 {code}：应用工序设置成功 ({selected_val})")
                    select_success = True
                else:
                    print(f"❌ 代码 {code}：应用工序选择失败")
                    return False
            except Exception as e:
                print(f"❌ 代码 {code}：应用工序选择失败，错误: {e}")
                return False

        next_btn = dlg.locator("button:has-text('下一步')").first
        if next_btn.count() == 0:
            next_btn = page.locator(".el-dialog__wrapper button:has-text('下一步')").last
        if next_btn.count() == 0:
            print(f"⚠️ 代码 {code}：未找到「下一步」按钮")
            return False
        try:
            next_btn.click(timeout=8000)
        except Exception:
            next_btn.click(timeout=8000, force=True)
        time.sleep(0.55)
        _关闭确认信息弹窗()
        print(f"✅ 代码 {code}：已点击工艺同步「下一步」")
        if not _工艺同步弹窗点击确认(code):
            return False
        return True

    # 工艺同步「工艺确认」步：底部「确认」为 section 内第 2 个 button（用户提供 XPath，非 el-dialog__wrapper）
    _工艺同步工艺确认按钮_XPATH = (
        "/html/body/div[6]/div/div/section/div[2]/div/div/button[2]"
    )

    def _工艺同步弹窗点击确认(code: str, max_wait_s=18) -> bool:
        """「下一步」后的「工艺确认」页：点底部「确认」，并处理可能出现的 MessageBox。"""
        code = str(code).strip()

        def _点确认并收尾(btn, via: str) -> bool:
            try:
                btn.scroll_into_view_if_needed(timeout=6000)
                btn.click(timeout=8000)
            except Exception:
                try:
                    btn.click(timeout=8000, force=True)
                except Exception:
                    btn.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
            time.sleep(0.55)
            _工艺列表工具栏操作后尝试点击确定(14000)
            _关闭确认信息弹窗()
            print(f"✅ 代码 {code}：已点击工艺同步「确认」（{via}）")
            return True

        t0 = time.monotonic()
        while time.monotonic() - t0 < max_wait_s:
            # 勿先关 MessageBox：工艺确认页「确认」在 body/div[6]/section，不在 .el-dialog__wrapper
            xp_btn = page.locator(f"xpath={_工艺同步工艺确认按钮_XPATH}")
            if xp_btn.count() > 0:
                try:
                    if xp_btn.first.is_visible():
                        return _点确认并收尾(xp_btn.first, "XPath")
                except Exception:
                    try:
                        return _点确认并收尾(xp_btn.first, "XPath-force")
                    except Exception:
                        pass

            for loc in (
                page.locator("section").filter(has_text="工艺确认").locator("button").nth(1),
                page.locator("section div button").nth(1),
                page.locator(".el-dialog__wrapper")
                .filter(has_text="工艺确认")
                .locator("button")
                .filter(has_text=re.compile(r"^确认\s*$"))
                .last,
                page.locator(".el-dialog__wrapper")
                .filter(has_text="工艺同步")
                .locator("button")
                .filter(has_text=re.compile(r"^确认\s*$"))
                .last,
                page.locator("button.el-button--primary").filter(
                    has_text=re.compile(r"^确认\s*$")
                ).last,
                page.get_by_role("button", name="确认").last,
            ):
                try:
                    if loc.count() == 0 or not loc.is_visible():
                        continue
                    return _点确认并收尾(loc, "兜底选择器")
                except Exception:
                    continue
            time.sleep(0.12)
        print(f"⚠️ 代码 {code}：工艺同步「工艺确认」页的「确认」按钮未找到")
        return False

    def _标准工序执行包装工艺同步(code: str) -> bool:
        """
        工序记录报表不符并已进入标准工序后：
        左侧树「包装」→「工艺同步」→ 查代码选非 BCP → 下一步 → 确认
        → 工艺管理「待发布」发布非半成品 → 切回「启用中」。
        """
        code = str(code).strip()
        if not code:
            return False
        _关闭确认信息弹窗()
        print(f"🔧 代码 {code}：标准工序 — 包装工艺同步流程…")
        if not _进入标准工序():
            return False
        time.sleep(0.4)
        if not _标准工序点击左侧树包装():
            return False
        if not _标准工序点击包装行工艺同步():
            return False
        if not _标准工序工艺同步弹窗选行并下一步(code):
            return False
        print(f"📂 代码 {code}：工艺同步已确认，进入工艺管理「待发布」发布非半成品…")
        _进入工艺管理()
        return _工艺管理待发布发布非半成品(code)

    def _详情页强制返回工艺管理列表() -> None:
        """不依赖「工艺」筛选框检测：多点几次「返回上一页」类按钮，再面包屑回列表，关遮罩。"""
        _关闭确认信息弹窗()
        rx = re.compile(r"(?:<\s*)?返回\s*上一页|返回上一页")
        backs = page.locator(
            "button, a, .el-button, .el-button--text, span"
        ).filter(has_text=rx)
        for i in range(min(backs.count(), 14)):
            el = backs.nth(i)
            try:
                el.click(timeout=4500, force=True)
                time.sleep(0.5)
            except Exception:
                try:
                    el.evaluate(
                        "e => { e.scrollIntoView({block:'center'}); e.click(); }"
                    )
                    time.sleep(0.5)
                except Exception:
                    continue
        _返回工艺管理列表页()
        time.sleep(0.45)
        _关闭确认信息弹窗()
        try:
            for _ in range(3):
                page.keyboard.press("Escape")
                time.sleep(0.15)
        except Exception:
            pass

    def _校验加工顺序并点击包装再验工序记录报表():
        """
        检查「加工顺序」是否仅一条且为包装（文案形如「1、包装」）；
        符合则点击该「包装」步骤，切到右侧「基本信息」并读取「工序记录报表」是否与期望一致。
        若工序记录报表与期望不符：点击「返回上一页」离开详情，并跳转侧边栏「工艺 → 标准工序」。
        返回 (all_ok, log_lines, navigated_to_standard)；navigated_to_standard 为 True 时表示已离开工艺详情并进入标准工序，
        调用方应跳过偏差修改/工艺升级等仍依赖详情或原列表的步骤。
        """
        expect_report = "RC-9020-01-12 包装生产记录（2026.05.26）"
        lines = []
        all_ok = True
        # 步骤行须「整段」匹配且长度受限；支持「1、包装」「1 包装」「1包装」（序号与名称分列渲染时常见）
        pattern_step_line = re.compile(
            r"^\s*(?:"
            r"\d{1,4}\s*[\u3001、,，.\uFF0E]\s*\S+(?:\s+\S+){0,4}"
            r"|\d{1,4}\s+\S+(?:\s+\S+){0,4}"
            r"|\d{1,4}(?=[^\d\s])\S*(?:\s+\S+){0,4}"
            r")\s*$"
        )
        # 仅用于 Playwright locator 粗筛（后续仍用 pattern_step_line 校验 inner_text）
        pattern_step_hint = re.compile(
            r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*\S|\s+\S+|[^\d\s]\S)"
        )

        def _是加工顺序步骤行文案(tx: str) -> bool:
            tx = (tx or "").strip().replace("\n", " ")
            if len(tx) > 64:
                return False
            return bool(pattern_step_line.match(tx))

        def _是工序项纯名称兜底(tx: str) -> bool:
            """仅用于 li.working-procedure-item：序号在 b.index 未读出时可能只剩「包装」等短名称。"""
            tx = (tx or "").strip().replace("\n", " ")
            if not tx or len(tx) > 16:
                return False
            return bool(re.fullmatch(r"[\u4e00-\u9fff]{1,12}", tx))

        root = page.locator("#container").first
        if root.count() == 0:
            root = page.locator("body")

        # 优先：Vue 工序列表项（用户提供 HTML：li.working-procedure-item + b.index + div）
        step_items_loc = None
        filtered = []
        wp = root.locator("li.working-procedure-item")
        if wp.count() == 0:
            wp = page.locator("li.working-procedure-item")
        if wp.count() > 0:
            texts = []
            for i in range(wp.count()):
                try:
                    tx = _读取工序列表项文案(wp.nth(i)).strip().replace("\n", " ")
                    if _是加工顺序步骤行文案(tx) or _是工序项纯名称兜底(tx):
                        texts.append(tx)
                except Exception:
                    pass
            if texts:
                filtered = texts
                step_items_loc = wp

        # 工艺详情页「加工顺序」列表：用户提供的路径（旧版 ul/span/li）
        if not filtered:
            for xp in (
                "//*[@id='container']/div/div/div/div[2]/div/div[2]/div[1]/div[3]/ul/span/li",
            ):
                loc = page.locator(f"xpath={xp}")
                if loc.count() == 0:
                    continue
                texts = []
                for i in range(loc.count()):
                    try:
                        tx = loc.nth(i).inner_text().strip().replace("\n", " ")
                        if _是加工顺序步骤行文案(tx):
                            texts.append(tx)
                    except Exception:
                        pass
                if texts:
                    filtered = texts
                    step_items_loc = loc
                    break

        def _加工顺序文案_eval():
            """在浏览器内扫文案：步骤列表常在侧栏，未必在 #container 内，故以 body 为主并在「加工顺序」附近兜底。"""
            try:
                return page.evaluate("""() => {
                    const lineRe = /^\\s*(?:\\d{1,4}\\s*[\\u3001、,，.\\uFF0E]\\s*\\S+(?:\\s+\\S+){0,4}|\\d{1,4}\\s+\\S+(?:\\s+\\S+){0,4}|\\d{1,4}(?=[^\\d\\s])\\S*(?:\\s+\\S+){0,4})\\s*$/;
                    const bareRe = /^[\\u4e00-\\u9fff]{1,12}$/;
                    function pushSeen(arr, seen, t) {
                        if (!t || t.length > 64) return;
                        const okNum = lineRe.test(t);
                        const okBare = bareRe.test(t) && t.length <= 16;
                        if (!okNum && !okBare) return;
                        if (seen.has(t)) return;
                        seen.add(t);
                        arr.push({ t, len: t.length });
                    }
                    function collectWorkingProcedure() {
                        const hits = [];
                        const seen = new Set();
                        document.querySelectorAll('li.working-procedure-item').forEach(li => {
                            const idx = li.querySelector('b.index');
                            const div = li.querySelector('div');
                            let t = '';
                            if (idx && div) {
                                const it = (idx.innerText || '').trim();
                                const nt = (div.innerText || '').trim();
                                if (it && nt) t = it + '、' + nt;
                            }
                            if (!t) t = (li.innerText || '').trim().replace(/\\s+/g, ' ');
                            else t = t.replace(/\\s+/g, ' ');
                            pushSeen(hits, seen, t);
                        });
                        return hits;
                    }
                    function scanRoot(rootEl, seen) {
                        const hits = [];
                        rootEl.querySelectorAll(
                            'div, span, li, p, a, button, td, .el-step__title'
                        ).forEach(el => {
                            const t = (el.innerText || '').trim().replace(/\\s+/g, ' ');
                            if (!lineRe.test(t) || t.length > 64) return;
                            if (seen.has(t)) return;
                            seen.add(t);
                            hits.push({ t, len: t.length });
                        });
                        return hits;
                    }
                    let hits = collectWorkingProcedure();
                    const seen = new Set(hits.map(h => h.t));
                    if (hits.length === 0) {
                        hits = scanRoot(document.body, seen);
                    }
                    if (hits.length === 0) {
                        const labels = [...document.body.querySelectorAll('div, span, label')].filter(
                            el => (el.innerText || '').trim() === '加工顺序'
                        );
                        for (const lab of labels) {
                            let p = lab;
                            for (let d = 0; d < 12 && p; d++, p = p.parentElement) {
                                hits = scanRoot(p, seen);
                                if (hits.length) break;
                            }
                            if (hits.length) break;
                        }
                    }
                    hits.sort((a, b) => a.len - b.len);
                    const out = [];
                    const seenOut = new Set();
                    for (const h of hits) {
                        if (seenOut.has(h.t)) continue;
                        seenOut.add(h.t);
                        out.push(h.t);
                    }
                    return out;
                }""")
            except Exception:
                return []

        if not filtered:
            filtered = _加工顺序文案_eval()
        if not filtered:
            broad = (
                "li, .el-menu-item, .el-tree-node__content, .el-timeline-item, "
                ".el-step__title, [role='menuitem'], [role='tab'], "
                "div[class*='step'], div[class*='order'], div[class*='sequence'], "
                "span[class*='title'], .cell"
            )
            raw_items = page.locator(broad).filter(has_text=pattern_step_hint)
            cnt = raw_items.count()
            step_texts = []
            for i in range(cnt):
                try:
                    step_texts.append(raw_items.nth(i).inner_text().strip().replace("\n", " "))
                except Exception:
                    step_texts.append("")
            filtered = [t for t in step_texts if _是加工顺序步骤行文案(t)]

        # 兜底：有些页面能看到的就是单条工序节点，若实际只剩 1 条且不含包装，跳转标准工序处理。
        if len(filtered) == 1 and "包装" not in filtered[0]:
            only = filtered[0]
            lines.append(f"❌ 加工顺序：仅 1 条但不为包装，实际：{only!r}")
            lines.append("🔧 跳转标准工序页面执行更新…")
            return False, lines, False

        if not filtered:
            hdr = page.locator("text=加工顺序").first
            if hdr.count() > 0:
                for xp in (
                    "xpath=ancestor::div[contains(@class,'el-card')][1]",
                    "xpath=ancestor::div[contains(@class,'panel')][1]",
                    "xpath=ancestor::div[contains(@class,'aside')][1]",
                    "xpath=ancestor::div[position()<=14]",
                ):
                    panel = hdr.locator(xp)
                    if panel.count() == 0:
                        continue
                    lis = panel.first.locator("div, span, li").filter(has_text=pattern_step_hint)
                    for i in range(min(lis.count(), 40)):
                        try:
                            tx = lis.nth(i).inner_text().strip().replace("\n", " ")
                            if _是加工顺序步骤行文案(tx):
                                filtered.append(tx)
                        except Exception:
                            pass
                    if filtered:
                        break

        seen = set()
        uniq_texts = []
        for t in filtered:
            key = t[:48]
            if key in seen:
                continue
            seen.add(key)
            uniq_texts.append(t)
        filtered = uniq_texts

        click_pkg_ok = False
        if len(filtered) != 1:
            all_ok = False
            lines.append(f"❌ 加工顺序：期望仅 1 条（序号、名称），实际收集 {len(filtered)} 条：{filtered!r}")
        else:
            only = filtered[0]
            if "包装" not in only:
                all_ok = False
                lines.append(f"❌ 加工顺序：唯一项不为包装，实际：{only!r}")
                lines.append("ℹ️ 此类情况不在启用中阶段跳转标准工序，改在待发布阶段处理")
                return False, lines, False
            else:
                lines.append(f"✅ 加工顺序：仅 1 条且含包装 — {only!r}")
                click_pkg = None
                if step_items_loc is not None:
                    cand = step_items_loc.filter(has_text=only).first
                    if cand.count() > 0:
                        click_pkg = cand
                if click_pkg is None:
                    click_pkg = root.get_by_text(only, exact=True).first
                if click_pkg.count() == 0:
                    click_pkg = root.locator("li.working-procedure-item").filter(has_text="包装").first
                if click_pkg.count() == 0:
                    click_pkg = root.locator("li, .el-menu-item, .el-tree-node__content, div, span").filter(
                        has_text=re.compile(
                            r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*包装|\s+包装|(?=[^\d\s])包装)"
                        )
                    ).first
                if click_pkg.count() == 0:
                    click_pkg = page.get_by_text(
                        re.compile(r"\d{1,4}(?:\s*[\u3001、,，.\uFF0E]\s*包装|\s+包装|(?=[^\d\s])包装)")
                    ).first
                if click_pkg.count() > 0:
                    try:
                        click_pkg.scroll_into_view_if_needed(timeout=6000)
                        click_pkg.click(timeout=6000)
                        time.sleep(0.55)
                        click_pkg_ok = True
                    except Exception:
                        try:
                            click_pkg.evaluate(
                                "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                            )
                            time.sleep(0.55)
                            click_pkg_ok = True
                        except Exception as e:
                            all_ok = False
                            lines.append(f"❌ 点击加工顺序「包装」失败：{e}")
                else:
                    all_ok = False
                    lines.append("❌ 未定位到可点击的「包装」加工顺序项")

        if not click_pkg_ok:
            lines.append("ℹ️ 「工序记录报表」：未满足「仅一条包装」或未成功点击包装，跳过该项校验")
            return all_ok, lines, False

        lines.append("ℹ️ 已点击加工顺序「包装」，在「基本信息」中核对「工序记录报表」…")
        tab = page.locator(".el-tabs__item").filter(has_text="基本信息").first
        if tab.count() > 0:
            try:
                tab.click(timeout=5000)
                time.sleep(0.4)
            except Exception:
                pass

        time.sleep(0.35)
        item = _取表单项按标签("工序记录报表")
        if item.count() == 0:
            all_ok = False
            lines.append("❌ 「工序记录报表」：未找到表单项")
            return all_ok, lines, False

        actual = _读取表单项下拉展示(item)
        ok_r = _工序记录报表严格匹配期望(actual, expect_report)
        if not ok_r:
            all_ok = False
        mark = "✅" if ok_r else "❌"
        lines.append(f"{mark} 「工序记录报表」展示：{actual!r} — 期望：{expect_report!r}")
        if not ok_r:
            lines.append(
                "❌ 「工序记录报表」强行校验不通过：须与期望全文一致（已禁用宽松前缀/包含匹配）"
            )
        if ok_r:
            return all_ok, lines, False

        lines.append(
            "🔧 「工序记录报表」与期望不符，标记需执行工艺升级"
        )
        return all_ok, lines, True

    def _详情页尝试点击返回上一页() -> bool:
        """工艺详情顶栏常见「返回上一页」，优先于面包屑 / 浏览器后退。"""
        _关闭确认信息弹窗()
        candidates = (
            page.get_by_role("button", name="返回上一页"),
            page.locator("button").filter(has_text="返回上一页"),
            page.locator("a").filter(has_text="返回上一页"),
            page.locator(".el-button").filter(has_text="返回上一页"),
            page.locator("span").filter(has_text="返回上一页"),
        )
        for loc in candidates:
            try:
                if loc.count() == 0:
                    continue
                el = loc.first
                if not el.is_visible():
                    continue
                el.scroll_into_view_if_needed(timeout=5000)
                try:
                    el.click(timeout=6000)
                except Exception:
                    el.evaluate(
                        "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                    )
                time.sleep(0.55)
                if _等待工艺管理页就绪(12000):
                    return True
            except Exception:
                continue
        return False

    def _进入产品bom待发布页签():
        """从其它模块回到「产品BOM」并切到「待发布」（与流程入口一致）。"""
        _关闭确认信息弹窗()
        page.click("b.quick-name:text('生产管理')", timeout=8000)
        time.sleep(0.35)
        page.click("span.title:text('工艺')", timeout=8000)
        time.sleep(0.35)
        page.click("div.child-menu-name:text('产品BOM')", timeout=8000)
        time.sleep(0.55)
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.6)
        _关闭确认信息弹窗()

    def _bom待发布重头查询所有代码(excel_codes):
        """待发布页下按 Excel 顺序逐条填入物料代码并查询（不编辑）。"""
        for ridx, c in enumerate(excel_codes, start=1):
            _关闭确认信息弹窗()
            try:
                bom_code_input.click(timeout=5000)
            except Exception:
                bom_code_input.click(timeout=5000, force=True)
            bom_code_input.fill(c)
            try:
                page.click("button:has-text('查询')", timeout=5000)
            except Exception:
                page.click("button:has-text('查询')", timeout=5000, force=True)
            print(f"🔎 待发布重头查询（{ridx}/{len(excel_codes)}）：{c}")
            time.sleep(1.0)

    def _返回工艺管理列表页():
        """详情页点击工艺编号后需回到列表，否则下一轮无法填「工艺」查询。"""
        _关闭确认信息弹窗()
        scoped = page.locator(".el-breadcrumb").locator("a").filter(has_text="工艺管理")
        if scoped.count() > 0:
            crumb = scoped.last
        else:
            crumb = page.locator(".el-breadcrumb__item").filter(has_text="工艺管理").locator("a").first
        if crumb.count() > 0:
            try:
                crumb.click(timeout=6000)
                time.sleep(0.75)
                if _等待工艺管理页就绪(12000):
                    return
            except Exception:
                pass
        try:
            page.go_back(timeout=10000)
            time.sleep(0.65)
        except Exception:
            pass
        _等待工艺管理页就绪(12000)

    def _工艺管理点击列表工具栏按钮(
        button_text: str, *, expect_follow_dialog: bool = True
    ) -> bool:
        """工艺管理列表 `#container` 内横向按钮（如 偏差修改、工艺升级、发布）。"""
        _关闭确认信息弹窗()
        scoped = page.locator("#container")
        bt = (button_text or "").strip()
        groups = (
            scoped.get_by_role("button", name=bt),
            scoped.locator("button.el-button").filter(has_text=bt),
            scoped.locator("button").filter(has_text=bt),
            scoped.locator(".el-button").filter(has_text=bt),
            page.get_by_role("button", name=bt),
            page.locator("button.el-button").filter(has_text=bt),
        )

        def _try_click(btn) -> bool:
            try:
                if not btn.is_visible():
                    return False
                try:
                    if not btn.is_enabled():
                        return False
                except Exception:
                    pass
                btn.scroll_into_view_if_needed(timeout=6000)
                btn.click(timeout=8000)
                return True
            except Exception:
                try:
                    btn.evaluate(
                        "e => { e.scrollIntoView({ block: 'center' }); e.click(); }"
                    )
                    return True
                except Exception:
                    return False

        for grp in groups:
            try:
                n = grp.count()
            except Exception:
                continue
            for i in range(n):
                btn = grp.nth(i)
                if not _try_click(btn):
                    continue
                saw_follow = False
                follow_selectors = (
                    ".el-message-box__wrapper",
                    ".el-dialog__wrapper",
                    ".el-overlay-dialog",
                    ".el-dialog",
                    "[role='dialog']",
                )
                wait_s = 14.0 if expect_follow_dialog else 2.0
                deadline = time.time() + wait_s
                while time.time() < deadline:
                    try:
                        role_dlgs = page.get_by_role("dialog")
                        for j in range(min(role_dlgs.count(), 12)):
                            try:
                                if role_dlgs.nth(j).is_visible():
                                    saw_follow = True
                                    break
                            except Exception:
                                continue
                    except Exception:
                        pass
                    if saw_follow:
                        break
                    for sel in follow_selectors:
                        locs = page.locator(sel)
                        for j in range(min(locs.count(), 12)):
                            try:
                                if locs.nth(j).is_visible():
                                    saw_follow = True
                                    break
                            except Exception:
                                continue
                        if saw_follow:
                            break
                    if saw_follow:
                        break
                    time.sleep(0.12)
                if saw_follow:
                    print(f"✅ 已点击「{bt}」（已出现确认框或对话框）")
                elif expect_follow_dialog:
                    print(
                        f"⚠️ 已派发「{bt}」点击，但在约 {int(wait_s)}s 内仍未检测到可见对话框；"
                        "若界面较慢或样式不同请人工点此按钮并确认"
                    )
                else:
                    print(f"✅ 已点击「{bt}」（无后续确认框，视为发布已提交）")
                return True
        print(f"⚠️ 未找到可点击的「{bt}」按钮（可见且可用）")
        return False

    def _工艺管理点击偏差修改() -> bool:
        return _工艺管理点击列表工具栏按钮("偏差修改")

    def _工艺管理点击工艺升级() -> bool:
        return _工艺管理点击列表工具栏按钮("工艺升级")

    def _工艺列表工具栏操作后尝试点击确定(timeout_ms: int = 14000) -> bool:
        """
        操作后若出现 MessageBox / Dialog 则点「确定」。
        返回是否曾检测到并处理过对话框（无框则快速返回 False，不阻塞）。
        """
        start = time.time()
        deadline = start + timeout_ms / 1000.0
        idle_rounds = 0
        handled = False

        def _任意可见对话框() -> bool:
            try:
                dlgs = page.get_by_role("dialog")
                for i in range(min(dlgs.count(), 14)):
                    try:
                        if dlgs.nth(i).is_visible():
                            return True
                    except Exception:
                        continue
            except Exception:
                pass
            try:
                if page.locator(".el-message-box__wrapper:visible").count() > 0:
                    return True
            except Exception:
                pass
            return False

        while time.time() < deadline:
            had_ui = _任意可见对话框()
            if not had_ui:
                idle_rounds += 1
                if time.time() - start > 1.25 and idle_rounds >= 18:
                    break
            else:
                idle_rounds = 0

            _关闭确认信息弹窗()
            wrappers = page.locator(".el-dialog__wrapper")
            for i in range(min(wrappers.count(), 10)):
                w = wrappers.nth(i)
                try:
                    if not w.is_visible():
                        continue
                except Exception:
                    continue
                btn = w.locator(".el-dialog__footer button.el-button--primary").first
                if btn.count() == 0:
                    btn = w.locator(".el-dialog__footer button").filter(has_text=re.compile("^(确定|确认)$")).first
                if btn.count() > 0:
                    try:
                        btn.click(timeout=5000)
                        time.sleep(0.55)
                        _关闭确认信息弹窗()
                        handled = True
                        return handled
                    except Exception:
                        pass
            time.sleep(0.12)
        return handled

    def _工艺管理切换启用中页签() -> bool:
        """工艺管理子页签「启用中」：标准工序发布完成后切回，便于继续按代码查询检视。"""
        _关闭确认信息弹窗()
        for shell in (page.locator("#container"), page):
            tab = shell.locator("div.el-tabs__item").filter(has_text="启用中").first
            if tab.count() == 0:
                continue
            try:
                if not tab.is_visible():
                    continue
                tab.scroll_into_view_if_needed(timeout=6000)
                tab.click(timeout=6000)
                time.sleep(0.45)
                print("✅ 已切回工艺管理「启用中」页签")
                return True
            except Exception:
                continue
        print("⚠️ 未能切换到工艺管理「启用中」页签")
        return False

    def _启用中页签():
        _工艺管理切换启用中页签()

    def _工艺管理切换待发布页签() -> bool:
        """工艺管理子页签「待发布(…)」：与产品 BOM 的待发布不是同一套页签。"""
        _关闭确认信息弹窗()
        for shell in (page.locator("#container"), page):
            tab = shell.locator("div.el-tabs__item").filter(has_text="待发布").first
            if tab.count() == 0:
                continue
            try:
                if not tab.is_visible():
                    continue
                tab.scroll_into_view_if_needed(timeout=6000)
                tab.click(timeout=6000)
                time.sleep(0.65)
                return True
            except Exception:
                continue
        return False

    def _工艺管理待发布查询并打开编辑(code: str) -> bool:
        """
        偏差修改提交后工艺常落在「待发布」：需先切该页签、用工艺条件查询，再点行内「编辑」进入可改表单。
        """
        if not _工艺管理切换待发布页签():
            print(f"⚠️ 代码 {code}：未找到或未点开工艺管理「待发布」页签")
            return False
        _关闭确认信息弹窗()
        proc_input = _工艺搜索输入框()
        qbtn = _工艺管理查询按钮()
        if not _工艺筛选框写入文本(proc_input, code):
            try:
                proc_input.click(timeout=8000, force=True)
            except Exception:
                pass
            proc_input.fill(code)
        try:
            qbtn.click(timeout=8000)
        except Exception:
            _关闭确认信息弹窗()
            qbtn = _工艺管理查询按钮()
            qbtn.click(timeout=8000, force=True)
        time.sleep(1.0)
        rows_loc = _工艺管理页表格数据行()
        for _ in range(35):
            if rows_loc.count() > 0:
                break
            time.sleep(0.15)
            rows_loc = _工艺管理页表格数据行()
        if rows_loc.count() == 0:
            print(f"⚠️ 代码 {code}：工艺管理「待发布」下查询无结果，无法点编辑")
            return False
        target = None
        tidx = None
        n = rows_loc.count()
        for i in range(n):
            r = rows_loc.nth(i)
            if not _行包含半成品或bcp(r):
                target, tidx = r, i
                break
        if target is None or tidx is None:
            print(f"⚠️ 代码 {code}：待发布查询结果均为半成品/BCP，跳过编辑")
            return False
        if not _勾选并点击编辑(target, tidx):
            print(f"⚠️ 代码 {code}：待发布列表未能勾选并点击「编辑」")
            return False
        print(f"✅ 代码 {code}：已从工艺管理「待发布」进入编辑页")
        time.sleep(0.75)
        return True

    def _工艺管理启用中无非半成品则待发布编辑(code: str) -> bool:
        """
        「启用中」查不到可处理的非半成品时：切「待发布」→ 按代码查询 → 选非 BCP 行点「编辑」
        → 自动修正并发布 → 切回「启用中」。
        """
        code = str(code).strip()
        print(
            f"ℹ️ 代码 {code}：「启用中」未找到非半成品，"
            f"改在「待发布」查询并点「编辑」…"
        )
        if not _工艺管理待发布查询并打开编辑(code):
            print(f"⚠️ 代码 {code}：「待发布」未能打开编辑（无结果或均为 BCP）")
            _工艺管理切换待发布页签()
            return False
        _工艺管理待发布编辑后修正并发布(code)
        return True

    def _工艺管理待发布发布非半成品(code: str) -> bool:
        """工艺管理「待发布」：查询 → 勾选非 BCP 行发布 → 成功后切回「启用中」。"""
        code = str(code).strip()
        if not _工艺管理切换待发布页签():
            print(f"⚠️ 代码 {code}：未能打开工艺管理「待发布」页签")
            return False
        _关闭确认信息弹窗()
        proc_r = _工艺搜索输入框()
        qbtn_r = _工艺管理查询按钮()
        if not _工艺筛选框写入文本(proc_r, code):
            try:
                proc_r.click(timeout=8000, force=True)
            except Exception:
                pass
            proc_r.fill(code)
        try:
            qbtn_r.click(timeout=8000)
        except Exception:
            _关闭确认信息弹窗()
            qbtn_r = _工艺管理查询按钮()
            qbtn_r.click(timeout=8000, force=True)
        print(f"🔎 代码 {code}：工艺管理「待发布」查询…")
        time.sleep(0.85)
        rows_r = _工艺管理页表格数据行()
        for _ in range(25):
            if rows_r.count() > 0:
                break
            time.sleep(0.12)
            rows_r = _工艺管理页表格数据行()
        if rows_r.count() == 0:
            print(f"⚠️ 代码 {code}：「待发布」查询无结果，无法发布")
            return False
        pub_row, pub_idx = _工艺管理选首条非半成品行(rows_r)
        if pub_row is None or pub_idx is None:
            print(f"⚠️ 代码 {code}：「待发布」查询结果均为半成品/BCP，跳过发布")
            return False
        if not _勾选表格行首列(pub_row, pub_idx, use_bom_row_xpath=False):
            print(f"⚠️ 代码 {code}：「待发布」发布前勾选失败")
            return False
        time.sleep(0.35)
        if _工艺管理点击列表工具栏按钮("发布", expect_follow_dialog=False):
            _工艺列表工具栏操作后尝试点击确定(2500)
            _关闭确认信息弹窗()
            time.sleep(0.35)
            print(f"✅ 代码 {code}：已在工艺管理「待发布」完成发布（非半成品行，无确认框亦视为成功）")
            _工艺管理切换待发布页签()
            return True
        print(
            f"⚠️ 代码 {code}：未点到可用的「发布」按钮"
            f"（可能需先保存、未勾选或按钮禁用）"
        )
        return False

    def _进入工艺管理():
        """
        审核结束后可能仍停留在「工艺 > 产品BOM」等页，`b.quick-name:生产管理` 不一定可见。
        顺序：可先关 MessageBox → 点「工艺管理」→ 展开「工艺」→ 兜底「生产管理」。
        以「工艺」筛选框出现为准（排除 BOM 的物料代码框），避免误以为已跳转。
        """
        print("📂 审核完成后进入：工艺 -> 工艺管理（按需展开侧边栏）")
        _关闭确认信息弹窗()
        tmo = 15000
        child = page.locator("div.child-menu-name:text('工艺管理')").first

        def _尝试点击工艺管理() -> bool:
            try:
                if child.count() == 0:
                    return False
                child.scroll_into_view_if_needed(timeout=8000)
                child.click(timeout=tmo, force=True)
                time.sleep(0.65)
                _关闭确认信息弹窗()
                _启用中页签()
                return _等待工艺管理页就绪(15000)
            except Exception:
                return False

        if _尝试点击工艺管理():
            return

        try:
            page.locator("span.title:text('工艺')").first.scroll_into_view_if_needed(timeout=8000)
            page.locator("span.title:text('工艺')").first.click(timeout=tmo)
            time.sleep(0.4)
        except Exception:
            pass

        if _尝试点击工艺管理():
            return

        if _侧边点击一级菜单("生产管理", timeout_ms=tmo):
            time.sleep(0.4)
        try:
            page.locator("span.title:text('工艺')").first.click(timeout=tmo)
            time.sleep(0.4)
        except Exception:
            pass
        _关闭确认信息弹窗()
        try:
            child.scroll_into_view_if_needed(timeout=8000)
            child.click(timeout=tmo, force=True)
        except Exception as e:
            raise RuntimeError("无法点击侧边菜单「工艺管理」") from e
        time.sleep(0.65)
        _关闭确认信息弹窗()
        _启用中页签()
        _等待工艺搜索输入可编辑(1500)
        if _等待工艺管理页就绪(20000):
            return
        print("⚠️ 进入工艺管理未就绪，重试完整路径…")
        _关闭确认信息弹窗()
        _侧边点击一级菜单("生产管理")
        time.sleep(0.45)
        page.locator("span.title:text('工艺')").first.click(timeout=tmo)
        time.sleep(0.45)
        _关闭确认信息弹窗()
        child.scroll_into_view_if_needed(timeout=8000)
        child.click(timeout=tmo, force=True)
        time.sleep(0.65)
        _关闭确认信息弹窗()
        _启用中页签()
        if not _等待工艺管理页就绪(20000):
            raise RuntimeError(
                "未能进入「工艺管理」：关闭确认弹窗后仍未出现「工艺」筛选输入框（已排除「请输入物料代码」）。"
            )

    def _工艺管理详情修正并重验(code: str):
        """
        列表勾选后执行「偏差修改」或「工艺升级」等：等待详情 → 自动修正 → 复检。
        返回 (detail_ok, step_ok)。
        """
        print(
            f"   [{code}] (1/3) 等待工艺详情表单就绪"
            f"（操作后页面通常已在详情，无需再点工艺编号）…"
        )
        time.sleep(0.85)
        if not _等待工艺详情表单就绪(20000):
            print(
                f"⚠️ 代码 {code}：(1/3) 超时：未检测到详情表单；"
                f"若界面仍在列表请先手工进入该工艺详情后再跑本轮"
            )
            return False, False
        print(f"   [{code}]      ✅ 表单已就绪")
        fix_ok = _尝试修复工艺详情页(code)
        return fix_ok, fix_ok

    def _工艺管理待发布编辑后修正并发布(code: str) -> None:
        """
        从工艺管理「待发布」列表进入编辑且表单已打开后：
        检查/修正三项报表与加工顺序；修正通过则回列表发布，不符则跳转标准工序更新。
        """
        print(f"🔧 代码 {code}：待发布编辑页 — 检查、自动修正与保存复检…")
        detail_ok, step_ok = _工艺管理详情修正并重验(code)
        if detail_ok and step_ok:
            print(f"✅ 代码 {code}：待发布编辑页修正后校验通过")
            print(f"📤 代码 {code}：返回工艺管理列表并在「待发布」下尝试发布…")
            if not _详情页尝试点击返回上一页():
                _返回工艺管理列表页()
            else:
                time.sleep(0.35)
                _关闭确认信息弹窗()
                if not _等待工艺管理页就绪(12000):
                    _返回工艺管理列表页()
            time.sleep(0.55)
            _关闭确认信息弹窗()
            _工艺管理待发布发布非半成品(code)
        else:
            print(
                f"⚠️ 代码 {code}：待发布编辑页修正后仍有不符，跳转标准工序更新…"
            )
            _详情页尝试点击返回上一页()
            _进入标准工序()
            if _标准工序执行包装工艺同步(code):
                print(f"✅ 代码 {code}：标准工序工艺同步已完成")
            else:
                print(f"⚠️ 代码 {code}：标准工序工艺同步未完成，请人工核对")

    def _工艺管理待发布依次处理(codes):
        """工艺管理「待发布」：按代码查询，进入编辑后修正保存，最后回列表发布。"""
        _进入工艺管理()
        if not _工艺管理切换待发布页签():
            print("⚠️ 未能切换到工艺管理「待发布」页签")
            return
        for idx, code in enumerate(codes, start=1):
            print(f"🔎 待发布处理（{idx}/{len(codes)}）：{code}")
            try:
                if not _工艺管理待发布查询并打开编辑(code):
                    print(f"⚠️ 代码 {code}：待发布查询或编辑未成功，跳过")
                    continue
                _工艺管理待发布编辑后修正并发布(code)
            except Exception as e:
                print(f"⚠️ 代码 {code}：待发布处理异常，跳过（{e}）")
                try:
                    _返回工艺管理列表页()
                except Exception:
                    pass

    def _工艺管理依次搜索并点击工艺编号(excel_codes):
        """按 Excel 代码依次在「工艺」条件查询：先检视是否存在；不符则优先「偏差修改」修正，不行再「工艺升级」。"""
        _进入工艺管理()
        for gidx, code in enumerate(excel_codes, start=1):
            _关闭确认信息弹窗()
            _工艺管理切换启用中页签()
            if not _等待工艺管理页就绪(6000):
                _进入工艺管理()
                _工艺管理切换启用中页签()
            proc_input = _工艺搜索输入框()
            qbtn = _工艺管理查询按钮()
            try:
                proc_input.click(timeout=2500)
            except Exception:
                try:
                    proc_input.click(timeout=2500, force=True)
                except Exception:
                    pass
            proc_input.fill(code)
            try:
                qbtn.click(timeout=2500)
            except Exception:
                _关闭确认信息弹窗()
                qbtn = _工艺管理查询按钮()
                qbtn.click(timeout=2500, force=True)
            print(f"🔎 工艺管理查询（{gidx}/{len(excel_codes)}）：{code}")
            time.sleep(1.0)
            rows_loc = _工艺管理页表格数据行()
            for _ in range(35):
                if rows_loc.count() > 0:
                    break
                time.sleep(0.15)
                rows_loc = _工艺管理页表格数据行()
            if rows_loc.count() == 0:
                print(f"ℹ️ 代码 {code}：「启用中」无查询结果，跳到下一个代码")
                continue
            print(
                f"✅ 工艺管理「启用中」存在查询结果：共 {rows_loc.count()} 行，继续检视（{code}）"
            )
            target = None
            target_row_index = None
            n = rows_loc.count()
            for i in range(n):
                r = rows_loc.nth(i)
                if not _行包含半成品或bcp(r):
                    target = r
                    target_row_index = i
                    break
            if target is None:
                print(f"ℹ️ 代码 {code}：「启用中」查询结果均为半成品/BCP，跳到下一个代码")
                continue
            if not _点击目标行的工艺编号(target, code):
                print(f"⚠️ 工艺管理：未能点击工艺编号（{code}）")
                continue
            print(f"✅ 已点击工艺编号（{code}，非半成品行）")
            time.sleep(2.0)  # 等待页面跳转
            detail_ok = True
            step_ok = True
            skip_deviation = False
            if not _等待工艺详情表单就绪(18000):
                print(f"⚠️ 代码 {code}：未检测到工艺详情表单，跳过此代码")
                _详情页尝试点击返回上一页()
                continue
            else:
                ok3, detail_lines = _校验工艺基本信息三项报表字段()
                for ln in detail_lines:
                    print(ln)
                detail_ok = ok3
                if ok3:
                    print(f"✅ 代码 {code}：批记录报表 / 指令报表 / 指令参数记录 均与期望一致（含截断宽松匹配）")
                else:
                    print(f"⚠️ 代码 {code}：上述三项与期望不一致或缺少表单项，请人工核对")
                ok_step, step_lines, skip_deviation = _校验加工顺序并点击包装再验工序记录报表()
                for ln in step_lines:
                    print(ln)
                step_ok = ok_step
                if skip_deviation:
                    step_ok = False
                if ok_step and not skip_deviation:
                    print(
                        f"✅ 代码 {code}：加工顺序（单条包装）及工序记录报表校验通过（含截断宽松匹配）"
                    )
                elif skip_deviation:
                    print(
                        f"❌ 代码 {code}：工序记录报表强行校验不通过，需勾选并点击工艺升级"
                    )
                else:
                    print(f"⚠️ 代码 {code}：加工顺序或工序记录报表与期望不符，请人工核对")

            # 加工顺序不为包装：跳转标准工序执行更新
            is_not_pkg = "不为包装" in " ".join(step_lines)
            if is_not_pkg:
                print(f"🔧 代码 {code}：加工顺序不为包装，跳转标准工序执行更新…")
                try:
                    if not _详情页尝试点击返回上一页():
                        _返回工艺管理列表页()
                    time.sleep(0.5)
                    _进入标准工序()
                    if _标准工序执行包装工艺同步(code):
                        print(f"✅ 代码 {code}：标准工序工艺同步已完成")
                    else:
                        print(f"⚠️ 代码 {code}：标准工序工艺同步未完成")
                except Exception as e:
                    print(f"⚠️ 代码 {code}：标准工序跳转异常（{e}）")
                continue

            if skip_deviation or not detail_ok or not step_ok:
                cause = "工序记录报表不符" if skip_deviation else "初检未通过"
                print(
                    f"🔧 代码 {code}：{cause}，返回列表 → 勾选 → 工艺升级 → 等弹窗 → 返回上一页"
                )
                try:
                    if not _详情页尝试点击返回上一页():
                        _返回工艺管理列表页()
                    else:
                        time.sleep(0.35)
                        _关闭确认信息弹窗()
                        if not _等待工艺管理页就绪(12000):
                            _返回工艺管理列表页()
                    time.sleep(0.55)
                    _关闭确认信息弹窗()
                    rows_skip = _工艺管理页表格数据行()
                    for _ in range(15):
                        if rows_skip.count() > 0:
                            break
                        time.sleep(0.2)
                        rows_skip = _工艺管理页表格数据行()
                    if target_row_index is not None and rows_skip.count() > target_row_index:
                        pick_skip = rows_skip.nth(target_row_index)
                        if _勾选表格行首列(pick_skip, target_row_index, use_bom_row_xpath=False):
                            time.sleep(0.35)
                            if _工艺管理点击工艺升级():
                                _工艺列表工具栏操作后尝试点击确定(16000)
                                time.sleep(0.75)
                                _关闭确认信息弹窗()
                                print(f"✅ 代码 {code}：工艺升级已完成")
                                if not _详情页尝试点击返回上一页():
                                    _返回工艺管理列表页()
                                else:
                                    time.sleep(0.35)
                                    _关闭确认信息弹窗()
                                print(f"✅ 代码 {code}：已返回列表，等待后续统一在待发布处理")
                            else:
                                print(f"⚠️ 代码 {code}：未能点击「工艺升级」，跳过")
                        else:
                            print(f"⚠️ 代码 {code}：勾选失败，跳过")
                    else:
                        print(f"⚠️ 代码 {code}：返回列表后无法定位原数据行，跳过")
                except Exception as e:
                    print(f"⚠️ 代码 {code}：处理异常，跳过（{e}）")
                    try:
                        _返回工艺管理列表页()
                    except Exception:
                        pass
            else:
                # 校验全部通过才需要主动返回列表（分支内已自行返回）
                _返回工艺管理列表页()

    print(
        "📋 工艺管理所有代码已查询完毕，统一跳转「待发布」阶段按同一批代码处理…"
    )
    try:
        _工艺管理切换待发布页签()
        _工艺管理待发布依次处理(excel_codes)
    except Exception as e:
        print(f"⚠️ 跳转工艺管理待发布并处理失败：{e}")

    processed_any = False
    for idx, code in enumerate(codes, start=1):
        # 搜索之前切换到「待发布」
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        time.sleep(0.6)

        bom_code_input.click(timeout=5000)
        bom_code_input.fill(code)
        page.click("button:has-text('查询')", timeout=5000)
        print(f"🔎 查询（{idx}/{len(codes)}）：{code}")
        time.sleep(1.5)

        rows_loc = _bom主表数据行()
        row_count = rows_loc.count()
        if row_count == 0:
            print("无需发布 查询下一条")
            continue
        print(f"📌 查询结果行数：{row_count}（主表体，已排除固定列重复）")

        row, chosen_row_index = _bom选择非半成品目标行(rows_loc)
        if row is None or chosen_row_index is None:
            print("⏭️ 查询结果均为半成品/BCP，查询下一条")
            continue

        ok = _勾选并点击编辑(row, list_row_index=chosen_row_index)
        if not ok:
            raise RuntimeError("未找到可点击的编辑入口")
        print("✅ 已勾选并点击编辑")
        _进入编辑后检查投料工位与主料()
        _提交编辑后回到列表并发布当前代码(code)
        processed_any = True
        continue

    if not processed_any:
        print("⚠️ Excel 代码已遍历完，未找到可编辑的非半成品单行结果")
    else:
        print("✅ Excel 代码本轮编辑并发布流程已跑完")

    print("开始待审核：按 Excel 从第一条代码起查询…")
    _待审核依次审核(codes)

    print("进入工艺管理启用中：按 Excel 依次查询并检查/修正…")
    _工艺管理依次搜索并点击工艺编号(codes)

    print("开始处理工艺管理待发布：按 Excel 依次查询、编辑、保存、再发布…")
    _工艺管理待发布依次处理(codes)

    _记录日志("更新计划", codes)


def 更新boom(page):
    print("已选择：更新boom")
    codes = _输入数字代码列表("请输入一个或多个代码（逗号/空格分隔）：")
    if not codes:
        print("未输入代码，退出")
        return

    print(f"共 {len(codes)} 条代码待处理：{codes}")

    # 直接跳转到产品库存页的待发布，搜索并发布
    print("📂 跳转：产品库存页…")
    page.goto("http://111.10.250.16:9803/#/produce/craft/product/inventory", timeout=15000)
    time.sleep(2.0)
    
    # 点击「待发布」
    page.click("div.el-tabs__item:text('待发布')", timeout=8000)
    print("✅ 已点击「待发布」")
    time.sleep(1.0)
    
    for idx, code in enumerate(codes, start=1):
        print(f"🔎 搜索（{idx}/{len(codes)}）：{code}")
        # 搜索
        search_inp = page.locator("input[placeholder*='请输入'], input[placeholder*='物料'], input[placeholder*='代码']").first
        if search_inp.count() == 0:
            search_inp = page.locator("input.el-input__inner").first
        if search_inp.count() > 0:
            try:
                search_inp.click(timeout=3000)
                search_inp.fill(str(code), timeout=5000)
                page.keyboard.press("Enter")
                time.sleep(1.0)
            except Exception as e:
                print(f"⚠️ 搜索失败: {e}")
                continue
        
        # 查找结果行并勾选发布
        rows = page.locator("tbody tr").all()
        if not rows:
            rows = page.locator(".el-table__body-wrapper tbody tr").all()
        if not rows:
            print(f"⚠️ 代码 {code}：无搜索结果，跳过")
            continue
        
        target_row = None
        for tr in rows:
            try:
                row_text = tr.inner_text()
            except Exception:
                continue
            if not row_text.strip():
                continue
            if "半成品" in row_text or "BCP" in row_text.lower():
                continue
            target_row = tr
            break
        if not target_row:
            target_row = rows[0]
        
        target_row.scroll_into_view_if_needed(timeout=5000)
        # 勾选
        cb = target_row.locator("label.el-checkbox").first
        if cb.count() > 0:
            try:
                cb.click(timeout=5000, force=True)
            except Exception:
                cb.evaluate("el => el.click()")
        time.sleep(0.35)
        print(f"✅ 代码 {code}：已勾选目标行")
        
        # 点击发布
        pub = page.locator("button:has-text('发布')").first
        if pub.count() > 0:
            try:
                pub.scroll_into_view_if_needed(timeout=3000)
                pub.click(timeout=5000, force=True)
                print(f"✅ 代码 {code}：已点击发布")
                time.sleep(0.55)
                # 确认弹窗
                ok_btn = page.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
                if ok_btn.count() > 0:
                    try:
                        ok_btn.click(timeout=5000)
                        time.sleep(0.65)
                    except Exception:
                        pass
            except Exception as e:
                print(f"⚠️ 代码 {code}：发布失败: {e}")
        else:
            print(f"⚠️ 代码 {code}：未找到「发布」按钮")
        time.sleep(0.5)
    
    _记录日志("更新boom", codes)


def 更新工艺管理(page):
    print("已选择：更新工艺管理")
    codes = _输入数字代码列表("请输入一个或多个代码（逗号/空格分隔，如需输入品名及批号请按回车）：")
    if not codes:
            品名 = input("请输入品名：").strip()
            if not 品名:
                print("未输入品名，退出")
                return
            批号 = input("请输入批号：").strip()
            if not 批号:
                print("未输入批号，退出")
                return
            codes = [品名, 批号]
    print(f"已输入代码：{codes}")

    # 如果直接输入代码（非品名+批号），直接到工艺管理检查并更新
    if len(codes) != 2:
        print("📂 直接跳转工艺管理维护页…")
        page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/maintain", timeout=15000)
        time.sleep(2.0)
        
        # 点击「待发布」
        page.click("div.el-tabs__item:text('待发布')", timeout=8000)
        print("✅ 已点击「待发布」")
        time.sleep(1.0)
        
        # 逐代码处理
        for idx, code in enumerate(codes, start=1):
            print(f"🔧 处理代码（{idx}/{len(codes)}）：{code}")
            try:
                # 搜索代码
                search_input = page.locator("input.el-input__inner[placeholder*='编码'], input.el-input__inner[placeholder*='工艺']").first
                if search_input.count() == 0:
                    search_input = page.locator("input.el-input__inner").first
                if search_input.count() > 0:
                    search_input.scroll_into_view_if_needed(timeout=3000)
                    search_input.click(); search_input.fill(""); search_input.fill(code)
                    print(f"✅ 已搜索: {code}")
                    page.keyboard.press("Enter")
                    time.sleep(1.5)
                
                # 查找目标行（选第一行非BCP/半成品）
                rows = page.locator("tbody tr").all()
                if not rows:
                    rows = page.locator(".el-table__body-wrapper tbody tr").all()
                
                matched_row = None
                for tr in rows:
                    try:
                        row_text = tr.inner_text()
                    except Exception:
                        continue
                    if not row_text.strip():
                        continue
                    # 跳过半成品/BCP行
                    if "半成品" in row_text or "BCP" in row_text.lower():
                        continue
                    matched_row = tr
                    break
                
                if not matched_row and rows:
                    matched_row = rows[0]
                
                if not matched_row:
                    print(f"⚠️ 代码 {code}：无结果，跳过")
                    continue
                
                matched_row.scroll_into_view_if_needed(timeout=5000)
                
                # 勾选行
                cb = matched_row.locator("label.el-checkbox").first
                if cb.count() > 0:
                    try:
                        cb.click(timeout=5000, force=True)
                        print("✅ 已勾选目标行")
                    except Exception:
                        cb.evaluate("el => el.click()")
                        print("✅ 已勾选目标行(JS)")
                
                # 点击编辑
                time.sleep(0.5)
                edit_btn = matched_row.locator("td").last.locator("button:has-text('编辑')").first
                if edit_btn.count() == 0:
                    edit_btn = page.locator("button:has-text('编辑修改'), button:has-text('编辑')").first
                if edit_btn.count() > 0:
                    try:
                        edit_btn.scroll_into_view_if_needed(timeout=3000)
                        edit_btn.click(timeout=8000, force=True)
                        print("✅ 已点击编辑")
                    except Exception:
                        edit_btn.evaluate("el => el.click()")
                        print("✅ 已点击编辑(JS)")
                    time.sleep(2.0)
                    
                    # 检查并修正各项目
                    checks = [
                        ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
                        ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
                        ("指令参数记录", "饮片包装批指令-新"),
                        ("工序记录报表", "RC-9020-01-12包装生产记录（2026.05.26）"),
                    ]
                    for label, expected in checks:
                        try:
                            item = page.locator(".el-form-item").filter(has_text=label).first
                            if item.count() == 0:
                                item = page.locator("label").filter(has_text=label).first
                            if item.count() > 0:
                                current_input = item.locator("input, .el-input__inner").first
                                if current_input.count() > 0:
                                    val = current_input.input_value().strip()
                                    if val.strip() != expected:
                                        current_input.evaluate(f"""el => {{
                                            const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
                                            setter.call(el, '{expected}');
                                            el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                                            el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                                            el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                                        }}""")
                                        print(f"✅ 已修正 {label}: {expected}")
                                    else:
                                        print(f"✅ {label} 已正确: {val}")
                                else:
                                    print(f"⚠️ 未找到 {label} 输入框")
                            else:
                                print(f"⚠️ 未找到 {label} 表单项")
                        except Exception as e:
                            print(f"⚠️ 检查 {label} 失败: {e}")
                    
                    # 工序：点击包装
                    try:
                        gongxu_item = page.locator(".el-form-item").filter(has_text="工序").first
                        if gongxu_item.count() > 0:
                            gongxu_input = gongxu_item.locator("input").first
                            if gongxu_input.count() > 0:
                                gongxu_input.click()
                                time.sleep(0.5)
                            baozhuang = page.locator(".el-select-dropdown__item").filter(has_text="包装").first
                            if baozhuang.count() == 0:
                                baozhuang = page.locator("li").filter(has_text="包装").first
                            if baozhuang.count() > 0:
                                try:
                                    baozhuang.evaluate("el => el.click()")
                                    print("✅ 已点击「包装」工序(JS)")
                                except Exception:
                                    baozhuang.click(timeout=5000, force=True)
                                    print("✅ 已点击「包装」工序")
                            else:
                                print("⚠️ 未找到「包装」工序选项")
                        else:
                            print("⚠️ 未找到工序字段")
                    except Exception as e:
                        print(f"⚠️ 处理工序失败: {e}")
                    
                    # 点击保存/提交按钮
                    time.sleep(0.5)
                    save_btn = page.locator("xpath=/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[3]/button").first
                    if save_btn.count() > 0:
                        save_btn.scroll_into_view_if_needed(timeout=5000)
                        save_btn.click(timeout=5000, force=True)
                        print("✅ 已点击保存按钮")
                        time.sleep(1.5)
                    else:
                        print("⚠️ 未找到保存按钮")
                else:
                    print(f"⚠️ 代码 {code}：未找到「编辑」按钮")
                
                # 返回列表处理下一个
                if idx < len(codes):
                    try:
                        page.click("div.el-tabs__item:text('待发布')", timeout=5000)
                        time.sleep(1.0)
                    except Exception:
                        pass
            except Exception as e:
                print(f"⚠️ 代码 {code}：处理异常，跳过（{e}）")
                try:
                    page.click("div.el-tabs__item:text('待发布')", timeout=5000)
                    time.sleep(0.5)
                except Exception:
                    pass
        
        _记录日志("更新工艺管理", codes)
        return

    # --- 以下为品名+批号流程 ---
    # 跳转到工单执行批次页
    print("📂 跳转：工单执行批次页…")
    page.goto("http://111.10.250.16:9803/#/produce/workOrder/execute/batch", timeout=15000)
    page.wait_for_load_state("domcontentloaded", timeout=10000)
    time.sleep(1.5)
    print("✅ 已到达工单执行批次页")

    # 逐代码搜索：如有两个代码则同时填入品名和批号
    if len(codes) == 2:
        print(f"🔎 搜索：品名={codes[0]} 批号={codes[1]}")
        inp1 = page.locator("xpath=/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[1]/div/div/div[2]/form/div[2]/div/div/div/input").first
        inp2 = page.locator("xpath=/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[1]/div/div/div[2]/form/div[4]/div/div/div/input").first
        try:
            inp1.click(timeout=3000, force=True)
            inp1.fill(str(codes[1]), timeout=5000)
        except Exception:
            print(f"⚠️ 填充批号失败")
        try:
            inp2.click(timeout=3000, force=True)
            inp2.fill(str(codes[0]), timeout=5000)
        except Exception:
            print(f"⚠️ 填充品名失败")
        time.sleep(0.5)
        for btn_text in ("查询", "搜索"):
            btn = page.locator(f"button:has-text('{btn_text}')").first
            if btn.count() > 0:
                try:
                    btn.click(timeout=5000)
                    time.sleep(0.8)
                    break
                except Exception:
                    continue
        print("✅ 搜索完成")
    else:
        for idx, code in enumerate(codes, start=1):
            print(f"🔎 搜索（{idx}/{len(codes)}）：{code}")
            for placeholder in ("请输入", "产品", "批号", "物料", "编码", "代码"):
                inp = page.locator(f"input[placeholder*='{placeholder}']").first
                if inp.count() > 0:
                    try:
                        inp.click(timeout=3000)
                        inp.fill(str(code), timeout=5000)
                        break
                    except Exception:
                        continue
            for btn_text in ("查询", "搜索"):
                btn = page.locator(f"button:has-text('{btn_text}')").first
                if btn.count() > 0:
                    try:
                        btn.click(timeout=5000)
                        time.sleep(0.8)
                        break
                    except Exception:
                        continue
            time.sleep(0.5)
        print("✅ 搜索完成")

    # 点击列表中的「生产批次」进入详情，记录工艺编码和版本
    print("📂 查找并点击「生产批次」…")
    time.sleep(0.8)
    batch_clicked = False
    
    # 优先：尝试用户提供的容器内按钮 XPath
    custom_xpaths = [
        "//*[@id=\"container\"]/div/div/div[4]/div/div/div[1]/div[2]/span",
        "//*[@id=\"container\"]/div/div/div[4]/div/div/div[3]/div[2]/span",
        "/html/body/div/div/div[2]/div/div[2]/div[2]/div/div/div[1]/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr/td[2]/div/button/span"
    ]
    
    for idx, xpath in enumerate(custom_xpaths, 1):
        if batch_clicked:
            break
        custom_btn = page.locator(f"xpath={xpath}").first
        if custom_btn.count() > 0:
            try:
                custom_btn.scroll_into_view_if_needed(timeout=5000)
                custom_btn.click(timeout=5000, force=True)
                batch_clicked = True
                print(f"✅ 已点击自定义按钮 {idx}")
            except Exception as e:
                print(f"❌ 点击自定义 XPath {idx} 失败: {e}")
    
    # 备选：点击第一行的第一列（生产批次列）
    if not batch_clicked:
        rows = page.locator("tbody tr").all()
        if not rows:
            rows = page.locator(".el-table__body-wrapper tbody tr").all()
        
        if rows:
            first_row = rows[0]
            try:
                # 先尝试点击第一行的第一列单元格（通常是生产批次链接）
                first_cell = first_row.locator("td:first-child").first
                if first_cell.count() > 0:
                    first_cell.scroll_into_view_if_needed(timeout=5000)
                    first_cell.click(timeout=5000, force=True)
                    batch_clicked = True
                    print("✅ 已点击首行第一列")
            except Exception as e:
                print(f"❌ 点击首行失败: {e}")
    
    if not batch_clicked and rows:
        # 尝试点击第一行中包含链接的单元格
        first_row = rows[0]
        try:
            links_in_row = first_row.locator("a").all()
            if links_in_row:
                links_in_row[0].scroll_into_view_if_needed(timeout=5000)
                links_in_row[0].click(timeout=5000, force=True)
                batch_clicked = True
                print("✅ 已点击首行链接")
        except Exception as e:
            print(f"❌ 点击首行链接失败: {e}")
    
    if not batch_clicked:
        # 尝试查找包含批号的链接
        for code in codes:
            batch_link = page.locator("a").filter(has_text=str(code)).first
            if batch_link.count() > 0:
                try:
                    batch_link.scroll_into_view_if_needed(timeout=5000)
                    batch_link.click(timeout=5000, force=True)
                    batch_clicked = True
                    print(f"✅ 已点击批号链接「{code}」")
                    break
                except Exception as e:
                    print(f"❌ 点击批号链接失败: {e}")
    
    if not batch_clicked:
        # 兜底：点击第一行
        first_tr = page.locator("tbody tr").first
        if first_tr.count() > 0:
            try:
                first_tr.scroll_into_view_if_needed(timeout=5000)
                first_tr.click(timeout=5000, force=True)
                batch_clicked = True
                print("✅ 已点击首行")
            except Exception as e:
                print(f"❌ 点击首行失败: {e}")

    if batch_clicked:
        time.sleep(1.5)
        # 记录工艺编码和版本（优先使用用户提供的 XPath）
        工艺编码 = ""
        版本 = ""
        
        # 优先：使用用户提供的 XPath 获取工艺编码
        code_xpath = "//*[@id=\"container\"]/div/div/div[4]/div/div/div[1]/div[2]/span"
        code_loc = page.locator(f"xpath={code_xpath}").first
        if code_loc.count() > 0:
            try:
                工艺编码 = code_loc.inner_text().strip()
                print(f"📌 通过 XPath 获取工艺编码: {工艺编码}")
            except Exception as e:
                print(f"❌ XPath 获取工艺编码失败: {e}")
        
        # 如果 XPath 没获取到，用传统方式查找
        if not 工艺编码:
            for label_text in ("工艺编码", "工艺代码", "编码"):
                item = page.locator(".el-form-item").filter(has_text=label_text).first
                if item.count() == 0:
                    item = page.locator("label").filter(has_text=label_text).first
                if item.count() > 0:
                    try:
                        val = item.locator(".el-form-item__content, .el-input__inner, input").first.input_value()
                        if val and val.strip():
                            工艺编码 = val.strip()
                            break
                    except Exception:
                        pass
                    try:
                        val = item.inner_text().replace(label_text, "").strip()
                        if val:
                            工艺编码 = val
                            break
                    except Exception:
                        pass
        
        # 优先：使用用户提供的 XPath 获取版本
        version_xpath = "//*[@id=\"container\"]/div/div/div[4]/div/div/div[3]/div[2]/span"
        version_loc = page.locator(f"xpath={version_xpath}").first
        if version_loc.count() > 0:
            try:
                版本 = version_loc.inner_text().strip()
                print(f"📌 通过 XPath 获取版本: {版本}")
            except Exception as e:
                print(f"❌ XPath 获取版本失败: {e}")
        
        # 如果 XPath 没获取到，用传统方式查找
        if not 版本:
            for label_text in ("版本", "版本号"):
                item = page.locator(".el-form-item").filter(has_text=label_text).first
                if item.count() == 0:
                    item = page.locator("label").filter(has_text=label_text).first
                if item.count() > 0:
                    try:
                        val = item.locator(".el-form-item__content, .el-input__inner, input").first.input_value()
                        if val and val.strip():
                            版本 = val.strip()
                            break
                    except Exception:
                        pass
                    try:
                        val = item.inner_text().replace(label_text, "").strip()
                        if val:
                            版本 = val
                            break
                    except Exception:
                        pass
        msg = f"工艺编码={工艺编码 or '未找到'}, 版本={版本 or '未找到'}"
        print(f"📋 {msg}")
        # 写入日志
        try:
            with open(os.path.join(os.path.dirname(__file__), "工艺记录.txt"), "a", encoding="utf-8") as f:
                f.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} | 品名={codes[0] if len(codes) > 0 else '?'} | 批号={codes[1] if len(codes) > 1 else '?'} | {msg}\n")
        except Exception:
            pass
        
        # 跳转到接口页面，点击左侧「生产」并执行操作
        if 工艺编码 and 版本:
            print("🔧 跳转到接口页面…")
            try:
                page.goto("http://111.10.250.16:9803/low_ui/?urls.primaryName=user#/main/common_api/interface", timeout=15000)
                time.sleep(2.0)
                
                # 点击左侧「生产」
                shengchan_xp = "/html/body/div/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div[1]/div[2]/div[5]/div[1]/span[2]"
                shengchan = page.locator(f"xpath={shengchan_xp}").first
                if shengchan.count() > 0:
                    shengchan.scroll_into_view_if_needed(timeout=3000)
                    shengchan.click(timeout=5000, force=True)
                    print("✅ 已点击左侧「生产」")
                    time.sleep(1.5)
                else:
                    print("⚠️ 未找到「生产」菜单")
                
                # 点击指定按钮
                btn_xpath = "/html/body/div/div/div[2]/div/div[2]/div/div/div[2]/div/div[1]/div[2]/div/div[3]/table/tbody/tr[5]/td[8]/div/button[1]"
                target_btn = page.locator(f"xpath={btn_xpath}").first
                if target_btn.count() > 0:
                    target_btn.scroll_into_view_if_needed(timeout=5000)
                    target_btn.click(timeout=5000, force=True)
                    print("✅ 已点击目标按钮")
                    time.sleep(1.5)
                    
                    # 点击「测试」
                    test_btn = page.locator("button, a, span").filter(has_text="测试").first
                    if test_btn.count() > 0:
                        test_btn.scroll_into_view_if_needed(timeout=5000)
                        test_btn.click(timeout=5000, force=True)
                        print("✅ 已点击测试")
                        time.sleep(1.5)
                        
                        # 输入工艺编码和版本（精确 XPath）
                        code_input_xp = "//*[@id=\"app\"]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[2]/div/div[1]/div/input"
                        ver_input_xp = "//*[@id=\"app\"]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[2]/div/div[2]/div/input"
                        
                        code_inp = page.locator(f"xpath={code_input_xp}").first
                        if code_inp.count() > 0:
                            code_inp.scroll_into_view_if_needed(timeout=3000)
                            code_inp.click(); code_inp.fill(""); code_inp.fill(工艺编码)
                            print(f"✅ 已输入工艺编码: {工艺编码}")
                        else:
                            print("⚠️ 未找到工艺编码输入框")
                        
                        time.sleep(0.3)
                        ver_inp = page.locator(f"xpath={ver_input_xp}").first
                        if ver_inp.count() > 0:
                            ver_inp.scroll_into_view_if_needed(timeout=3000)
                            ver_inp.click(); ver_inp.fill(""); ver_inp.fill(版本)
                            print(f"✅ 已输入版本: {版本}")
                        else:
                            print("⚠️ 未找到版本输入框")
                        
                        # 点击「确定」（精确 XPath）
                        time.sleep(0.5)
                        confirm_xp = "/html/body/div[1]/div/div[2]/div/div[2]/div/div/div[1]/div[2]/div/div[3]/div/div[3]/span/button[2]/span"
                        confirm_btn = page.locator(f"xpath={confirm_xp}").first
                        if confirm_btn.count() > 0:
                            confirm_btn.scroll_into_view_if_needed(timeout=5000)
                            confirm_btn.click(timeout=5000, force=True)
                            print("✅ 已点击确定")
                            time.sleep(2.0)
                            
                            # 跳转到工艺建模维护页，选择待发布并搜索工艺
                            print("🔧 跳转到工艺建模维护页…")
                            try:
                                page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/maintain", timeout=15000)
                                time.sleep(2.0)
                                
                                # 点击「待发布」
                                page.click("div.el-tabs__item:text('待发布')", timeout=8000)
                                print("✅ 已点击「待发布」")
                                time.sleep(1.0)
                                
                                # 搜索工艺编码
                                search_input = page.locator("input.el-input__inner[placeholder*='编码'], input.el-input__inner[placeholder*='工艺']").first
                                if search_input.count() == 0:
                                    search_input = page.locator("input.el-input__inner").first
                                if search_input.count() > 0:
                                    search_input.scroll_into_view_if_needed(timeout=3000)
                                    search_input.click()
                                    search_input.fill("")
                                    search_input.fill(工艺编码)
                                    print(f"✅ 已搜索工艺编码: {工艺编码}")
                                    page.keyboard.press("Enter")
                                    time.sleep(1.5)
                                
                                # 查找匹配行：版本号一致且创建时间最新
                                rows = page.locator("tbody tr").all()
                                if not rows:
                                    rows = page.locator(".el-table__body-wrapper tbody tr").all()
                                
                                matched_row = None
                                for tr in rows:
                                    try:
                                        row_text = tr.inner_text()
                                    except Exception:
                                        continue
                                    if not row_text.strip():
                                        continue
                                    if 版本 in row_text:
                                        matched_row = tr
                                        print(f"✅ 找到版本一致的行: {版本}")
                                        break
                                
                                if not matched_row and rows:
                                    # 无版本匹配时选第一行
                                    matched_row = rows[0]
                                    print("⚠️ 无版本匹配行，选首行")
                                
                                if matched_row:
                                    matched_row.scroll_into_view_if_needed(timeout=5000)
                                    # 勾选行
                                    cb = matched_row.locator("label.el-checkbox").first
                                    if cb.count() > 0:
                                        try:
                                            cb.click(timeout=5000, force=True)
                                            print("✅ 已勾选目标行")
                                        except Exception:
                                            cb.evaluate("el => el.click()")
                                            print("✅ 已勾选目标行(JS)")
                                    
                                    # 点击编辑
                                    time.sleep(0.5)
                                    edit_btn = matched_row.locator("td").last.locator("button:has-text('编辑')").first
                                    if edit_btn.count() == 0:
                                        edit_btn = page.locator("button:has-text('编辑修改'), button:has-text('编辑')").first
                                    if edit_btn.count() > 0:
                                        try:
                                            edit_btn.scroll_into_view_if_needed(timeout=3000)
                                            edit_btn.click(timeout=8000, force=True)
                                            print("✅ 已点击编辑")
                                        except Exception:
                                            edit_btn.evaluate("el => el.click()")
                                            print("✅ 已点击编辑(JS)")
                                        time.sleep(2.0)
                                        
                                        # 检查并修正各项目
                                        checks = [
                                            ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
                                            ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
                                            ("指令参数记录", "饮片包装批指令-新"),
                                            ("工序记录报表", "RC-9020-01-12包装生产记录（2026.05.26）"),
                                        ]
                                        for label, expected in checks:
                                            try:
                                                item = page.locator(".el-form-item").filter(has_text=label).first
                                                if item.count() == 0:
                                                    item = page.locator("label").filter(has_text=label).first
                                                if item.count() > 0:
                                                    current = item.locator("input, .el-input__inner").first
                                                    if current.count() > 0:
                                                        val = current.input_value().strip()
                                                        if val.strip() != expected:
                                                            current.evaluate(f"""el => {{
                                                                const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set;
                                                                setter.call(el, '{expected}');
                                                                el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                                                                el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                                                                el.dispatchEvent(new Event('blur', {{ bubbles: true }}));
                                                            }}""")
                                                            print(f"✅ 已修正 {label}: {expected}")
                                                        else:
                                                            print(f"✅ {label} 已正确: {val}")
                                                    else:
                                                        print(f"⚠️ 未找到 {label} 输入框")
                                                else:
                                                    print(f"⚠️ 未找到 {label} 表单项")
                                            except Exception as e:
                                                print(f"⚠️ 检查 {label} 失败: {e}")
                                        
                                        # 检查工序是否只有包装，点击包装
                                        try:
                                            gongxu_item = page.locator(".el-form-item").filter(has_text="工序").first
                                            if gongxu_item.count() > 0:
                                                # 看工序下拉或选项
                                                gongxu_input = gongxu_item.locator("input").first
                                                if gongxu_input.count() > 0:
                                                    gongxu_input.click()
                                                    time.sleep(0.5)
                                                # 点击包装选项（dropdown 可能 teleport 到 body，需 force）
                                                baozhuang = page.locator(".el-select-dropdown__item").filter(has_text="包装").first
                                                if baozhuang.count() == 0:
                                                    baozhuang = page.locator("li").filter(has_text="包装").first
                                                if baozhuang.count() > 0:
                                                    try:
                                                        baozhuang.evaluate("el => el.click()")
                                                        print("✅ 已点击「包装」工序(JS)")
                                                    except Exception:
                                                        baozhuang.click(timeout=5000, force=True)
                                                        print("✅ 已点击「包装」工序")
                                                else:
                                                    print("⚠️ 未找到「包装」工序选项")
                                            else:
                                                print("⚠️ 未找到工序字段")
                                        except Exception as e:
                                            print(f"⚠️ 处理工序失败: {e}")
                                        
                                        # 点击保存/提交按钮
                                        time.sleep(0.5)
                                        save_btn = page.locator("xpath=/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[1]/div[3]/button").first
                                        if save_btn.count() > 0:
                                            save_btn.scroll_into_view_if_needed(timeout=5000)
                                            save_btn.click(timeout=5000, force=True)
                                            print("✅ 已点击保存按钮")
                                        else:
                                            print("⚠️ 未找到保存按钮")
                                    else:
                                        print("⚠️ 未找到「编辑」按钮")
                                else:
                                    print("⚠️ 未找到任何数据行")
                            except Exception as e:
                                print(f"❌ 工艺建模维护页操作失败: {e}")
                        else:
                            print("⚠️ 未找到「确定」按钮")
                    else:
                        print("⚠️ 未找到「测试」按钮")
                else:
                    print("⚠️ 未找到目标按钮")
            except Exception as e:
                print(f"❌ 接口页面操作失败: {e}")
    else:
        print("⚠️ 未找到「生产批次」，无法记录工艺信息")

    _记录日志("更新工艺管理", codes)


def _记录日志(标题: str, codes):
    """每次任务结束后追加日志到 log.md"""
    from datetime import datetime
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    codes_str = ", ".join(str(c) for c in codes) if codes else "无"
    entry = (
        f"\n## {now}\n\n"
        f"- **操作**：{标题}\n"
        f"- **代码**：{codes_str}\n"
    )
    try:
        with open(os.path.join(os.path.dirname(__file__), "log.md"), "a", encoding="utf-8") as f:
            f.write(entry)
        print(f"📝 日志已记录")
    except Exception as e:
        print(f"⚠️ 日志记录失败：{e}")


def _浏览器全屏后隐藏窗口(page) -> None:
    """先最大化窗口，再最小化到任务栏（隐藏），后台继续跑自动化。"""
    try:
        cdp = page.context.new_cdp_session(page)
        win = cdp.send("Browser.getWindowForTarget")
        wid = win.get("windowId")
        if not wid:
            return
        cdp.send(
            "Browser.setWindowBounds",
            {"windowId": wid, "bounds": {"windowState": "maximized"}},
        )
        time.sleep(0.35)
        cdp.send(
            "Browser.setWindowBounds",
            {"windowId": wid, "bounds": {"windowState": "minimized"}},
        )
        print("✅ 浏览器已全屏启动并隐藏到任务栏（最小化）")
    except Exception as e:
        print(f"ℹ️ 窗口全屏/隐藏未通过 CDP 完成：{e}")


def 操作流程手册():
    """显示操作流程手册"""
    print()
    print("=" * 65)
    print("                    工艺管理系统 - 操作流程手册")
    print("=" * 65)
    print()
    print("【系统概述】")
    print("  本程序用于自动化处理工艺管理发布工作流，主要支持以下功能：")
    print()
    print("┌────────────────────────────────────────────────────────────────┐")
    print("│  1. 更新计划      — 产品BOM的待发布物料编辑与发布              │")
    print("│  2. 更新boom      — 产品BOM待发布物料编辑与发布（不含工艺管理）│")
    print("│  3. 更新工艺管理  — 工艺建模维护页编辑修正与发布               │")
    print("│  4. 操作流程手册                                                │")
    print("└────────────────────────────────────────────────────────────────┘")
    print()
    print("=" * 65)
    print(" 一、更新计划（产品BOM物料编辑与发布）")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   将产品BOM中的待发布物料逐个编辑并发布。")
    print("   支持手动输入代码或从Excel文件读取代码列表。")
    print()
    print("  【操作流程】")
    print("  1. 程序自动登录系统 → 打开产品BOM页面")
    print("  2. 输入物料代码（逗号/空格分隔）或留空从Excel读取")
    print("  3. 自动点击「待发布」标签页")
    print("  4. 逐个搜索物料代码：")
    print("     - 查询物料 → 选择非半成品/非BCP行")
    print("     - 若仅1行且含半成品则跳过，查下一个代码")
    print("     - 若2行则跳过第一行（半成品行），选第二行")
    print("     - 勾选目标行 → 点击编辑")
    print("  5. 编辑页：设置BOM待发量为0")
    print("  6. 保存并发布，处理确认弹窗")
    print()
    print("  【输入方式】")
    print("  - 手动输入：直接输入代码（逗号/空格分隔），如：98469, 98470")
    print("  - Excel 输入：留空后按提示选择 Excel 文件")
    print()
    print()
    print("=" * 65)
    print(" 二、更新boom")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   进入产品BOM，搜索待发布物料并编辑发布，含投料工位检查和待审核。")
    print("   与更新计划流程一致，但不执行工艺管理相关步骤。")
    print()
    print("  【操作流程】")
    print("  1. 输入物料代码（逗号/空格分隔）或留空从Excel读取")
    print("  2. 程序跳转到产品BOM页 → 自动点击「待发布」")
    print("  3. 逐个搜索物料代码：")
    print("     - 选择非半成品行 → 点击编辑")
    print("     - 编辑页：检查投料工位与主料")
    print("     - 确认并提交 → 发布")
    print("  4. 进入待审核，依次审核所有代码")
    print("  5. 所有代码处理完成后记录日志")
    print()
    print()
    print("=" * 65)
    print(" 三、更新工艺管理")
    print("=" * 65)
    print()
    print("  【功能说明】")
    print("   工艺管理的全面修正与发布。支持两种输入模式：")
    print("   - 模式A：直接输入工艺编码 → 跳转工艺维护页修正")
    print("   - 模式B：输入品名+批号 → 从工单批次查起的完整流程")
    print()
    print("  ┌─ 模式A：直接输入工艺编码 ──────────────────────────────────┐")
    print("  │                                                               │")
    print("  │  输入：一个或多个工艺编码（逗号/空格分隔）                    │")
    print("  │                                                               │")
    print("  │  流程：                                                       │")
    print("  │  1. 跳转工艺建模维护页 → 点击「待发布」                      │")
    print("  │  2. 逐个搜索编码，勾选目标行 → 点击「编辑」                   │")
    print("  │  3. 修正以下四项：                                            │")
    print("  │     • 批记录报表   → RC-9000-05-02 批包装记录                │")
    print("  │     • 指令报表     → RC-9001-15-03 中药饮片批包装指令        │")
    print("  │     • 指令参数记录 → 饮片包装批指令-新                       │")
    print("  │     • 工序记录报表 → RC-9020-01-12包装生产记录                │")
    print("  │  4. 工序下拉选择「包装」                                      │")
    print("  │  5. 点击保存工艺信息                                          │")
    print("  │  6. 返回列表，处理下一个代码                                  │")
    print("  └───────────────────────────────────────────────────────────────┘")
    print()
    print("  ┌─ 模式B：输入品名+批号 ─────────────────────────────────────┐")
    print("  │                                                               │")
    print("  │  输入：按回车 → 输入品名 → 输入批号                          │")
    print("  │  示例：品名=郁金  批号=260402-03                             │")
    print("  │                                                               │")
    print("  │  流程：                                                       │")
    print("  │  1. 跳转工单执行批次页                                       │")
    print("  │  2. 同时填入品名和批号 → 点击查询                            │")
    print("  │  3. 点击列表中的「生产批次」进入详情                          │")
    print("  │  4. 从详情页提取：工艺编码 + 版本号                           │")
    print("  │  5. 跳转接口页面：                                            │")
    print("  │     - 点击左侧「生产」菜单                                    │")
    print("  │     - 点击目标行按钮                                          │")
    print("  │     - 点击「测试」→ 输入工艺编码和版本 → 点击确定           │")
    print("  │  6. 跳转工艺建模维护页：                                      │")
    print("  │     - 点击「待发布」                                          │")
    print("  │     - 搜索工艺编码，匹配版本号                                │")
    print("  │     - 勾选 → 编辑 → 修正四项报表 + 工序为包装                 │")
    print("  │     - 保存工艺信息                                            │")
    print("  │  7. 工艺记录写入「工艺记录.txt」文件                          │")
    print("  └───────────────────────────────────────────────────────────────┘")
    print()
    print()
    print("=" * 65)
    print(" 附：日志与记录")
    print("=" * 65)
    print()
    print("  【log.md】")
    print("   每次操作完成后自动记录，包含：操作时间、操作类型、处理代码列表")
    print()
    print("  【工艺记录.txt】")
    print("   品名+批号模式下生成，记录每次的工艺编码和版本号")
    print()
    print()
    print("=" * 65)
    print(" 附：注意事项")
    print("=" * 65)
    print()
    print("  1. 程序启动时可选择「前台模式」或「后台模式」")
    print("     - 前台模式：浏览器窗口可见，自动最小化到任务栏")
    print("     - 后台模式：浏览器完全无窗口运行，不干扰其他操作")
    print("  2. 程序运行前请确保目标服务器可访问")
    print("  3. 网络延迟可能导致部分操作超时，程序内置重试机制")
    print("  4. 操作过程中请勿手动操作浏览器窗口（前台模式下）")
    print("  5. 如需中断，直接关闭控制台窗口即可")
    print()
    print("=" * 65)
    input("  按回车返回主菜单…")


def main():
    headless = True  # 默认后台运行
    print("🔒 已启用后台模式，浏览器将在完全后台运行")

    with sync_playwright() as p:
        launch_args = ["--start-maximized"]
        if headless:
            # headless 模式下禁用 GPU 以提高稳定性
            launch_args.extend([
                "--disable-gpu",
                "--no-sandbox",
            ])
        browser = p.chromium.launch(
            headless=headless,
            args=launch_args,
        )
        if not headless:
            page = browser.new_page(no_viewport=True)
            _浏览器全屏后隐藏窗口(page)
        else:
            # headless 模式不需要 viewport 全屏，直接用 viewport size
            page = browser.new_page(viewport={"width": 1920, "height": 1080})
        page.goto("http://111.10.250.16:9803", timeout=30000)
        page.wait_for_load_state("networkidle", timeout=15000)
        time.sleep(2)
        print("✅ 已打开登录页面")

        # 自动填写用户名和密码
        print("🔑 正在自动登录…")

        username_xpath = '/html/body/div/div/div[2]/div[2]/form/div[1]/div/div[1]/input'
        password_xpath = '//*[@id="app"]/div/div[2]/div[2]/form/div[2]/div/div/input'

        # 先用 Playwright 定位器点击输入框容器激活焦点
        try:
            page.locator("xpath=//*[@id='app']/div/div[2]/div[2]/form/div[1]").first.click(timeout=5000)
            time.sleep(0.3)
        except Exception:
            pass

        # 用 JS 直接设置值并触发完整事件链
        result = page.evaluate(f"""
            () => {{
                const username = document.evaluate('{username_xpath}', document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;
                const password = document.evaluate('{password_xpath}', document, null, XPathResult.FIRST_ORDERED_NODE_TYPE, null).singleNodeValue;

                const setValue = (el, val) => {{
                    if (!el) return false;
                    const nativeInputValueSetter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
                    nativeInputValueSetter.call(el, val);
                    el.dispatchEvent(new Event('input', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('change', {{ bubbles: true }}));
                    el.dispatchEvent(new Event('compositionend', {{ bubbles: true }}));
                    // Vue 兼容
                    if (el._vMod) {{ el._vMod = val; }}
                    return true;
                }};

                return {{
                    username: setValue(username, '5894'),
                    password: setValue(password, 'Cq123456')
                }};
            }}
        """)
        print(f"✅ 已填写用户名和密码 (user={result.get('username')}, pwd={result.get('password')})")

        # 点击登录按钮
        login_btn = page.locator("button:has-text('登录')").first
        if login_btn.count() > 0:
            login_btn.click(timeout=5000)
            print("✅ 已点击登录")

        time.sleep(3)  # 等待登录完成

        while True:
            print("\n请选择操作类型：")
            print("1. 更新计划")
            print("2. 更新boom")
            print("3. 更新工艺管理")
            print("4. 操作流程手册")
            print("0. 退出程序")
            choice = input("请输入选项：").strip()

            if choice == "1":
                更新计划(page)
            elif choice == "2":
                更新boom(page)
            elif choice == "3":
                更新工艺管理(page)
            elif choice == "4":
                操作流程手册()
            elif choice == "0":
                break
            else:
                print("无效选项")

        browser.close()


if __name__ == "__main__":
    main()
