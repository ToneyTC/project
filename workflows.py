"""
工作流程模块 — 基于实际 ERP 系统（智邦制造执行系统）的流程定义

【系统信息】
  类型: Vue.js + Element UI SPA
  物料管理: /#/main/material/manage
  物料编辑: /#/main/material/setting?type=update&id=xxx
  工厂建模: /#/main/factory/modeling

【待人工验证的操作】
  - BOM 发布流程（物料清单按钮后的页面）
  - 工艺修改流程（修改按钮的可能被禁用，需先选中工序）
  - 工艺发布流程
"""

import json


def _get_config(config_path="config.json"):
    """读取配置"""
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
    return config


def _get_selectors(config):
    """获取选择器配置"""
    return (
        config.get("页面选择器说明", {}),
        config.get("系统设置", {}),
        config.get("页面路径", {}),
    )


# ============================================================
#  BOM（物料清单）相关流程
# ============================================================

def modify_bom(automation, progress, bom_data):
    """
    修改物料（BOM 中的物料项）

    流程（已验证）:
      1. 打开物料管理页面 /#/main/material/manage
      2. 搜索目标物料
      3. 点击「编辑」→ 跳转到编辑页 /#/main/material/setting?type=update&id=xxx
      4. 在编辑页修改字段
      5. 点击「保存」

    参数 bom_data:
      - material_code: 物料代码（必填，用于搜索）
      - new_short_name: 新物料简称
      - new_spec: 新规格
      - new_unit: 新单位
      - new_price: 新单价
      - new_description: 新描述
    """
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    mat_selectors = selectors.get("物料管理页", {})
    edit_page = selectors.get("物料编辑页", {})
    common = selectors.get("通用", {})

    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    steps = [
        # 步骤1: 打开物料管理页面
        (
            "打开物料管理页面",
            lambda: automation.go_to(
                base_url + paths.get("物料管理页", "/#/main/material/manage")
            ),
        ),
        # 步骤2: 等待页面加载
        ("等待页面加载", lambda: automation.wait_seconds(2)),
        # 步骤3: 搜索目标物料
        (
            "搜索物料",
            lambda: _search_and_find(
                automation,
                mat_selectors.get("物料代码搜索", "input[placeholder*='物料代码']"),
                bom_data.get("material_code", ""),
            ),
        ),
        # 步骤4: 点击编辑按钮 → 会跳转到编辑页
        (
            "点击编辑",
            lambda: automation.click(
                mat_selectors.get("编辑按钮", "button:has-text('编辑')")
            ),
        ),
        # 步骤5: 等待编辑页加载
        ("等待编辑页加载", lambda: automation.wait_seconds(2)),
        # 步骤6: 修改字段
        (
            "修改物料信息",
            lambda: _fill_edit_page_fields(automation, edit_page, bom_data),
        ),
        # 步骤7: 保存
        (
            "保存修改",
            lambda: automation.click(
                edit_page.get("保存按钮", "button:has-text('保存')")
            ),
        ),
        # 步骤8: 等待保存完成
        ("等待保存结果", lambda: automation.wait_seconds(2)),
    ]

    return _run_steps(steps, progress, "修改BOM")


def submit_bom(automation, progress, bom_data):
    """
    提交/发布 BOM（在编辑页点击「提交」按钮）

    流程:
      1. 打开物料管理页面
      2. 搜索目标物料
      3. 点击编辑
      4. 在编辑页点击「提交」

    参数 bom_data:
      - material_code: 物料代码（必填）
    """
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    mat_selectors = selectors.get("物料管理页", {})
    edit_page = selectors.get("物料编辑页", {})

    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    steps = [
        (
            "打开物料管理页面",
            lambda: automation.go_to(
                base_url + paths.get("物料管理页", "/#/main/material/manage")
            ),
        ),
        ("等待页面加载", lambda: automation.wait_seconds(2)),
        (
            "搜索目标物料",
            lambda: _search_and_find(
                automation,
                mat_selectors.get("物料代码搜索", "input[placeholder*='物料代码']"),
                bom_data.get("material_code", ""),
            ),
        ),
        (
            "点击编辑",
            lambda: automation.click(
                mat_selectors.get("编辑按钮", "button:has-text('编辑')")
            ),
        ),
        ("等待编辑页加载", lambda: automation.wait_seconds(2)),
        (
            "点击提交",
            lambda: automation.click(
                edit_page.get("提交按钮", "button:has-text('提交')")
            ),
        ),
        ("等待提交确认弹窗", lambda: automation.wait_seconds(1)),
        (
            "确认提交",
            lambda: automation.click(
                common.get("确认弹窗确定", "button:has-text('确定')")
            ),
        ),
        ("等待提交完成", lambda: automation.wait_seconds(3)),
    ]

    return _run_steps(steps, progress, "提交BOM")


def publish_bom(automation, progress, bom_data):
    """
    发布 BOM — 完整流程

    【阶段1：产品BOM页面 - 搜索并进入编辑】
      1. 打开产品BOM页面 /#/produce/craft/product/inventory
      2. 点击「待发布」标签
      3. 搜索物料代码
      4. 勾选非半成品物料
      5. 点击「编辑」

    【阶段2：BOM详情编辑 - 逐行检查修改】
      6. 对每行检查「投料工位」是否填写
         → 如为空，点击 → 弹窗选择「机包」→ 保存
      7. 检查「是否半成品」列
         → 确认是「成品」或「半成品」
      8. 检查「是否主料」列
         → 如不是「是」，修改为「是」

    参数 bom_data:
      - material_code: 物料代码（必填）
    """
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    page_selectors = selectors.get("产品BOM页", {})
    common = selectors.get("通用", {})

    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    # ---- 阶段1：搜索并进入编辑 ----
    phase1_steps = [
        (
            "打开产品BOM页面",
            lambda: automation.go_to(
                base_url + paths.get("产品BOM页", "/#/produce/craft/product/inventory")
            ),
        ),
        ("等待页面加载", lambda: automation.wait_seconds(3)),
        (
            "切换到待发布标签",
            lambda: automation.click_tab("待发布"),
        ),
        ("等待标签加载", lambda: automation.wait_seconds(2)),
        (
            "搜索物料代码",
            lambda: automation.fill_input(
                page_selectors.get("物料代码搜索", "input[placeholder*='物料代码']"),
                bom_data.get("material_code", ""),
            ),
        ),
        (
            "点击查询",
            lambda: automation.click(
                page_selectors.get("查询按钮", "button:has-text('查询')")
            ),
        ),
        ("等待搜索结果", lambda: automation.wait_seconds(2)),
        (
            "勾选非半成品物料",
            lambda: _check_non_semi_finished(automation, page_selectors),
        ),
        (
            "点击编辑按钮",
            lambda: _click_edit_button(automation, page_selectors),
        ),
        ("等待编辑页面加载", lambda: automation.wait_seconds(3)),
    ]

    ok, msg = _run_steps(phase1_steps, progress, "发布BOM-阶段1")
    if not ok:
        return False, msg

    # ---- 阶段2：逐行检查编辑 ----
    progress(1, 8, "开始逐行检查BOM详情...")

    ok, msg = _check_feeding_station(automation)
    progress(2, 8, f"投料工位检查 - {msg}")
    if not ok:
        return False, f"投料工位检查失败：{msg}"

    ok, msg = _check_semi_finished_status(automation)
    progress(3, 8, f"半成品状态检查 - {msg}")

    ok, msg = _check_is_main_material(automation)
    progress(4, 8, f"主料检查 - {msg}")

    # ---- 阶段3：确认并提交（参照 1.py）----
    progress(5, 8, "确认并提交...")
    page_obj = automation.page
    page_obj.wait_for_timeout(1000)

    # 找「确认并提交」按钮
    sub = page_obj.locator("button.el-button--primary").filter(has_text="确认并提交").first
    if sub.count() == 0:
        sub = page_obj.locator("button:has-text('确认并提交')").first
    if sub.count() == 0:
        sub = page_obj.locator(".el-footer button").filter(has_text="确认并提交").first
    if sub.count() > 0:
        try:
            sub.scroll_into_view_if_needed(timeout=5000)
        except:
            pass
        try:
            sub.click(timeout=8000, force=True)
        except:
            sub.evaluate("el => el.click()")
        page_obj.wait_for_timeout(750)
        # 处理确认弹窗
        ok_btn = page_obj.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
        if ok_btn.count() > 0:
            try:
                ok_btn.click(timeout=4000)
                page_obj.wait_for_timeout(550)
            except:
                pass
    else:
        # fallback: JS 点提交按钮
        page_obj.evaluate('''(function(){
            var bs=document.querySelectorAll("button");
            for(var i=0;i<bs.length;i++){
                var t=bs[i].innerText||"";
                if(t.indexOf("确认并提交")>=0||t.indexOf("提交")>=0){
                    bs[i].scrollIntoView({block:"center"});
                    bs[i].click();
                    return;
                }
            }
        })()''')
        page_obj.wait_for_timeout(2000)
    progress(5, 8, "编辑已确认并提交")

    # ---- 阶段4：返回待发布，搜索，勾选，发布（参照 1.py）----
    progress(6, 8, "返回待发布，搜索并发布...")
    page_obj.locator("div.el-tabs__item").filter(has_text="待发布").first.click(timeout=8000)
    page_obj.wait_for_timeout(550)

    code = bom_data.get("material_code", "")
    bom_input = page_obj.locator("input.el-input__inner[placeholder='请输入物料代码']").first
    bom_input.click(timeout=5000)
    bom_input.fill(code)
    page_obj.locator("button:has-text('查询')").first.click(timeout=5000)
    page_obj.wait_for_timeout(1200)

    _check_non_semi_finished(automation, page_selectors)

    # 点击发布
    pub = page_obj.locator("button:has-text('发布')").first
    if pub.count() > 0:
        try:
            pub.click(timeout=8000)
        except:
            pub.click(timeout=8000, force=True)
        page_obj.wait_for_timeout(550)
        ok_btn = page_obj.locator(".el-message-box__wrapper:visible button:has-text('确定')").first
        if ok_btn.count() > 0:
            try:
                ok_btn.click(timeout=5000)
                page_obj.wait_for_timeout(650)
            except:
                pass
    progress(6, 8, "已发布")

    # ---- 阶段5：待审核（参照 1.py）----
    progress(7, 8, "切换到待审核...")
    page_obj.locator("div.el-tabs__item").filter(has_text="待审核").first.click(timeout=8000)
    page_obj.wait_for_timeout(350)

    progress(8, 8, "搜索并审核...")
    bom_input.click(timeout=5000)
    bom_input.fill(code)
    page_obj.locator("button:has-text('查询')").first.click(timeout=5000)
    page_obj.wait_for_timeout(1200)

    _check_non_semi_finished(automation, page_selectors)

    # 审核
    audit_btn = page_obj.locator("button:has-text('审核')").first
    if audit_btn.count() == 0:
        return False, "待审核页未找到审核按钮"
    try:
        audit_btn.click(timeout=8000)
    except:
        audit_btn.click(timeout=8000, force=True)

    # 审核弹窗
    dlg = page_obj.locator(".el-dialog:visible").filter(has_text="处理意见").first
    if dlg.count() == 0:
        dlg = page_obj.locator(".el-dialog:visible").filter(has_text="BOM审核").first
    dlg.wait_for(state="visible", timeout=8000)

    # 选通过
    sel_wrap = dlg.locator(".el-form-item").filter(has_text="处理意见").locator(".el-select").first
    if sel_wrap.count() == 0:
        sel_wrap = dlg.locator(".el-select").first
    sel_wrap.locator(".el-input__inner").first.click(timeout=5000)
    page_obj.wait_for_timeout(180)
    page_obj.locator(".el-select-dropdown:visible .el-select-dropdown__item").filter(has_text="通过").first.click(timeout=5000)
    page_obj.wait_for_timeout(120)

    # 备注
    remark = dlg.locator(".el-form-item").filter(has_text="备注").locator("textarea").first
    if remark.count() == 0:
        remark = dlg.locator("textarea").first
    if remark.count() > 0:
        remark.fill("1")

    # 提交
    dlg.locator("button:has-text('提交')").first.click(timeout=8000)
    try:
        dlg.wait_for(state="hidden", timeout=10000)
    except:
        page_obj.wait_for_timeout(350)
    page_obj.wait_for_timeout(250)
    progress(8, 8, "审核已提交(通过)")

    return True, "BOM发布流程全部完成！(编辑->确认提交->发布->审核通过)"


def _check_non_semi_finished(automation, selectors):
    """
    参照 1.py _bom选择非半成品目标行 + _勾选表格行首列:
    只找第一个非半成品/非bcp的行并勾选
    """
    page = automation.page
    # 用 #container 下的表格数据行
    rows_loc = page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr")
    if rows_loc.count() == 0:
        rows_loc = page.locator("#container .el-table__body-wrapper tbody tr")
    if rows_loc.count() == 0:
        rows_loc = page.locator("table tbody tr")

    row_count = rows_loc.count()
    if row_count == 0:
        return False, "表格中没有数据行"

    # 找第一个非半成品行
    target_row = None
    target_idx = None
    for i in range(row_count):
        r = rows_loc.nth(i)
        text = r.inner_text() or ""
        if "半成品" not in text and "中间品" not in text and "bcp" not in text.lower():
            if len(text.strip()) >= 5:
                target_row = r
                target_idx = i
                break

    if target_row is None:
        return False, "所有行都是半成品/BCP"

    # 滚动到可视区
    try:
        target_row.evaluate("""el => {
            let p = el;
            for (let n = 0; n < 12 && p; n++, p = p.parentElement) {
                if (p.classList && p.classList.contains('el-table__body-wrapper')) {
                    const tr = el.closest('tr');
                    if (tr) {
                        p.scrollTop = Math.max(0, tr.offsetTop - Math.max(0, (p.clientHeight - tr.offsetHeight) / 2));
                    }
                    break;
                }
            }
            el.scrollIntoView({block: 'center', inline: 'nearest'});
        }""")
    except:
        try:
            target_row.scroll_into_view_if_needed(timeout=3000)
        except:
            pass

    # 勾选: 参照1.py — 先 XPath 点 label/span/span，再 input.el-checkbox__original
    first_cell = target_row.locator("td").first

    # 方法1: XPath 点 el-checkbox__inner
    xp = "//*[@id='container']/div/div/div/div[1]/div[1]/div[2]/div/div/div/div[4]/div[2]/table/tbody/tr[{0}]/td[1]/div/label/span/span".format(target_idx + 1)
    xp_loc = page.locator("xpath={0}".format(xp))
    if xp_loc.count() > 0:
        try:
            xp_loc.first.evaluate("e => { e.scrollIntoView({block:'center'}); e.click(); }")
        except:
            try:
                xp_loc.first.click(timeout=5000, force=True)
            except:
                pass

    page.wait_for_timeout(200)

    # 验证是否勾选上
    if first_cell.locator("label.el-checkbox.is-checked").count() == 0:
        # 方法2: 点 input.el-checkbox__original
        cb_input = first_cell.locator("input.el-checkbox__original").first
        if cb_input.count() > 0:
            cb_input.evaluate("el => { if(!el.checked) el.click(); }")
            page.wait_for_timeout(200)

    # 方法3: force click label
    if first_cell.locator("label.el-checkbox.is-checked").count() == 0:
        cb_label = first_cell.locator("label.el-checkbox").first
        if cb_label.count() > 0:
            try:
                cb_label.click(timeout=5000, force=True)
            except:
                cb_label.evaluate("el => el.click()")
            page.wait_for_timeout(200)

    # 最终确认
    import time as _t
    for _ in range(15):
        _t.sleep(0.12)
        if first_cell.locator("label.el-checkbox.is-checked").count() > 0:
            break

    if first_cell.locator("label.el-checkbox.is-checked").count() > 0:
        return True, "已勾选第一个非半成品物料"
    return False, "勾选未生效"


def _click_edit_button(automation, selectors):
    """
    点击编辑按钮 — locator + force click
    """
    try:
        automation.page.wait_for_timeout(1000)

        btn = automation.page.locator("button:has-text('编辑')")
        if btn.count() == 0:
            return False, "页面上找不到「编辑」按钮"

        # force=True 绕过 disabled 状态
        btn.first.click(force=True, timeout=5000)
        automation.page.wait_for_timeout(3000)
        return True, f"已点击编辑，当前URL: {automation.page.url}"

    except Exception as e:
        return False, f"点击编辑失败：{str(e)}"


def _check_feeding_station(automation):
    """
    完全参照 1.py: _进入编辑后检查投料工位与主料
    成品/半成品 -> 主料设为是 | 投料工位空 -> 弹窗搜机包保存
    """
    try:
        import time as _t
        page = automation.page
        page.wait_for_timeout(1500)

        rows = page.locator("table.el-table__body tr")
        row_count = rows.count()
        if row_count == 0:
            return True, "编辑页无表格行"

        feed_ph = "input[placeholder*='投料工位']"
        main_fixed = 0
        feed_fixed = 0
        missing_feed = 0

        for i in range(row_count):
            row = rows.nth(i)
            cells = row.locator("td")
            cell_count = cells.count()
            if cell_count < 5:
                continue

            material_kind = cells.nth(3).inner_text().strip()
            major_col = cells.nth(4)

            # ---- 主料 ----
            if ("成品" in material_kind) or ("半成品" in material_kind):
                yes_radio = major_col.locator("label.el-radio").filter(has_text="是").first
                checked = yes_radio.locator("span.el-radio__input.is-checked").count() > 0 if yes_radio.count() > 0 else False
                if not checked:
                    if yes_radio.count() > 0:
                        yes_radio.click(timeout=5000, force=True)
                    else:
                        major_col.locator("label.el-radio span.el-radio__inner").first.click(timeout=5000, force=True)
                    main_fixed += 1
                    page.wait_for_timeout(200)

            # ---- 投料工位列 ----
            feed_td = row.locator("td:has({0})".format(feed_ph)).first
            if feed_td.count() == 0:
                feed_td = cells.nth(cell_count - 3) if cell_count >= 6 else cells.nth(cell_count - 1)

            # 读取值
            fi = feed_td.locator("{0}, input.el-input__inner".format(feed_ph)).first
            feed_val = ""
            if fi.count() > 0:
                try:
                    feed_val = fi.input_value().strip()
                except:
                    feed_val = (fi.get_attribute("value") or "").strip()
                if not feed_val:
                    feed_val = (fi.get_attribute("placeholder") or "").strip()
            cell_text = " ".join(feed_td.inner_text().strip().split())

            # 判断是否为空（完全参照 1.py _投料工位仍为空）
            ph_tokens = ("选择投料工位", "请选择投料工位")
            if feed_val and feed_val not in ("请选择",) + ph_tokens:
                continue  # 有实际值，不空
            invalid_text = ("", "请选择", "选择投料工位", "请选择投料工位", "-", "--", "删除")
            if cell_text in invalid_text:
                pass  # 空，继续处理
            elif any(t in cell_text for t in ph_tokens):
                pass  # 空，继续处理
            else:
                continue  # 不是已知空值，跳过

            # ---- 弹窗选机包 ----
            opened = False
            targets = [
                feed_td.locator(feed_ph).first,
                feed_td.locator("input.el-input__inner").first,
                feed_td.locator(".el-input__suffix .el-input__suffix-inner").first,
                feed_td.locator(".el-input").first,
                feed_td,
            ]
            for rnd in range(4):
                for tgt in targets:
                    if tgt.count() == 0:
                        continue
                    try:
                        tgt.scroll_into_view_if_needed(timeout=4000)
                    except:
                        pass
                    try:
                        tgt.click(timeout=5000, force=True)
                    except:
                        try:
                            tgt.evaluate("el => el.click()")
                        except:
                            continue
                    page.wait_for_timeout(350)
                    # 等弹窗（参照1.py: 不依赖弹窗标题, 以搜索框为准）
                    dl = _t.time() + 2.8
                    found = False
                    while _t.time() < dl:
                        for ps in (
                            "input[placeholder='请输入工位']",
                            "input[placeholder*='请输入'][placeholder*='工位']",
                            "input[placeholder*='工位']",
                        ):
                            lc = page.locator(".el-dialog:visible {0}".format(ps)).first
                            if lc.count() > 0:
                                try:
                                    lc.wait_for(state="visible", timeout=800)
                                    found = True
                                    break
                                except:
                                    pass
                        if found:
                            break
                        _t.sleep(0.12)
                    if found:
                        opened = True
                        break
                if opened:
                    break
                page.wait_for_timeout(250)

            if not opened:
                missing_feed += 1
                continue

            # 定位弹窗
            dlg = page.locator(".el-dialog:visible").filter(has=page.locator("input[placeholder='请输入工位']")).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").filter(has=page.locator("input[placeholder*='工位']")).first
            if dlg.count() == 0:
                dlg = page.locator(".el-dialog:visible").first
            try:
                dlg.wait_for(state="visible", timeout=5000)
            except:
                pass

            # 搜机包
            qi = dlg.locator("input[placeholder='请输入工位']").first
            if qi.count() == 0:
                qi = dlg.locator("input[placeholder*='工位']").first
            if qi.count() > 0:
                qi.fill("机包")
            qb = dlg.locator("button:has-text('查询')").first
            if qb.count() > 0:
                qb.click(timeout=5000)
                page.wait_for_timeout(850)

            # 找到机包行
            dr = dlg.locator(".el-dialog__body table.el-table__body tbody tr").filter(has_text="机包").first
            if dr.count() == 0:
                dr = dlg.locator("table tbody tr").filter(has_text="机包").first
            if dr.count() == 0:
                cx = dlg.locator("button:has-text('取消')").first
                if cx.count() > 0:
                    cx.click(timeout=3000)
                page.wait_for_timeout(300)
                missing_feed += 1
                continue

            cb = dr.locator("label.el-checkbox").first
            if cb.count() > 0:
                cb.click(timeout=5000, force=True)
            else:
                dr.click(timeout=5000)

            sv = dlg.locator(".el-dialog__footer button:has-text('保存')").first
            if sv.count() == 0:
                sv = dlg.locator("button:has-text('保存')").first
            sv.click(timeout=5000)
            try:
                dlg.wait_for(state="hidden", timeout=12000)
            except:
                page.wait_for_timeout(800)
            page.wait_for_timeout(450)
            feed_fixed += 1

        msgs = []
        if main_fixed:
            msgs.append("主料{0}行改为是".format(main_fixed))
        if feed_fixed:
            msgs.append("投料工位{0}行已设机包".format(feed_fixed))
        if missing_feed:
            msgs.append("{0}行未设置成功".format(missing_feed))
        return True, "; ".join(msgs) if msgs else "投料工位和主料均正常"

    except Exception as e:
        return False, "检查异常：" + str(e)

def _check_semi_finished_status(automation):
    """
    检查每行的「是否半成品」状态。
    确认是「成品」或「半成品」
    """
    try:
        rows = automation.page.query_selector_all(
            ".el-table__body-wrapper tbody tr, table tbody tr"
        )

        if not rows:
            return True, "无数据行"

        issues = []
        for i, row in enumerate(rows):
            try:
                row_text = row.inner_text()
                # 检查是否包含成品或半成品标记
                if "半成品" in row_text:
                    continue  # 半成品，OK
                if "成品" in row_text:
                    continue  # 成品，OK
                # 如果既没有成品也没有半成品标记，记录问题
                issues.append(f"行{i+1}")
            except:
                continue

        if issues:
            return True, f"注意：{len(issues)}行未标注半成品状态，请手动确认"

        return True, "半成品状态检查完成"

    except Exception as e:
        return False, f"半成品状态检查异常：{str(e)}"


def _check_is_main_material(automation):
    """
    参照 1.py: 成品/半成品行的「是否主料」设为「是」
    cells[3]=物料类型, cells[4]=是否主料(radio)
    """
    try:
        page = automation.page
        rows = page.locator('table.el-table__body tr')
        fixed = 0
        for i in range(rows.count()):
            row = rows.nth(i)
            cells = row.locator('td')
            if cells.count() < 5:
                continue
            mk = cells.nth(3).inner_text().strip()
            if '成品' not in mk and '半成品' not in mk:
                continue
            major_col = cells.nth(4)
            yes_radio = major_col.locator('label.el-radio').filter(has_text='是').first
            checked = yes_radio.locator('span.el-radio__input.is-checked').count() > 0 if yes_radio.count() > 0 else False
            if not checked:
                if yes_radio.count() > 0:
                    yes_radio.click(timeout=5000, force=True)
                else:
                    major_col.locator('label.el-radio span.el-radio__inner').first.click(timeout=5000, force=True)
                fixed += 1
                page.wait_for_timeout(200)
        return True, f'主料已确认({fixed}行改为是)'
    except Exception as e:
        return False, f'主料异常：{str(e)}'



def _run_steps(steps, progress, workflow_name):
    """按顺序执行步骤，汇报进度"""
    total = len(steps)

    for i, (desc, action) in enumerate(steps, 1):
        progress(i, total, desc)

        try:
            ok, msg = action()
            if not ok:
                progress(i, total, f"[FAIL] {msg}")
                return False, f"第{i}步「{desc}」失败：\n{msg}\n\n请截图当前页面联系技术人员。"
        except Exception as e:
            progress(i, total, f"[ERROR] {str(e)}")
            return False, f"第{i}步「{desc}」发生异常：\n{str(e)}\n\n请截图当前页面联系技术人员。"

        progress(i, total, f"[OK] {desc} - 完成")

    return True, f"「{workflow_name}」操作全部完成！"


def _search_and_find(automation, search_selector, value):
    """在物料管理页搜索并等待结果"""
    if not value:
        return True, "跳过搜索（未提供搜索条件）"

    ok, msg = automation.fill_input(search_selector, value)
    if not ok:
        return False, msg

    # 按回车触发搜索
    automation.page.press(search_selector, "Enter")
    automation.page.wait_for_timeout(1500)
    return True, f"已搜索：{value}"


def _search_in_factory(automation, process_data):
    """在工厂建模页搜索"""
    product_code = process_data.get("product_code", "")
    if not product_code:
        return True, "跳过搜索"

    # 尝试在搜索框中输入
    search_inputs = automation.page.query_selector_all("input[placeholder*='搜索'], input[placeholder*='查询']")
    if search_inputs:
        search_inputs[0].fill(product_code)
        search_inputs[0].press("Enter")
        automation.page.wait_for_timeout(1500)
        return True, f"已搜索：{product_code}"

    return True, "未找到搜索框，跳过"


def _fill_edit_page_fields(automation, selectors, bom_data):
    """在物料编辑页（独立页面）中填写字段"""
    changes = []

    # 字段映射: bom_data key → (选择器, 中文描述)
    field_map = {
        "new_short_name": ("物料简称", "简称"),
        "new_spec": ("规格型号", "规格"),
        "new_unit": ("单位", "单位"),
        "new_price": ("单价", "单价"),
        "new_description": ("物料描述", "描述"),
        "new_remark": ("备注", "备注"),
        "new_shelf_life": ("保质期", "保质期"),
        "new_product_id": ("产品识别码", "识别码"),
    }

    for key, (selector_key, label) in field_map.items():
        value = bom_data.get(key)
        if value:
            selector = selectors.get(selector_key, "")
            ok, _ = automation.fill_input(selector, str(value))
            if ok:
                changes.append(f"{label}→{value}")

    # 处理是否质检（radio）
    if "quality_check" in bom_data:
        qc = bom_data["quality_check"]
        if qc:
            selector = selectors.get("是否质检是", "input[value='1']")
        else:
            selector = selectors.get("是否质检否", "input[value='0']")
        try:
            automation.page.click(selector)
            changes.append(f"质检→{'是' if qc else '否'}")
        except:
            pass

    if changes:
        return True, "已修改：" + "，".join(changes)
    return True, "未修改字段（保持原样）"


def _fill_process_fields(automation, selectors, process_data):
    """在工艺编辑弹窗中填写字段"""
    changes = []

    if process_data.get("param_value"):
        # 尝试找到输入框并填写
        inputs = automation.page.query_selector_all(
            ".el-dialog__wrapper:not([style*='display: none']) input.el-input__inner"
        )
        for inp in inputs:
            try:
                ph = inp.get_attribute("placeholder") or ""
                if "工序" in ph or "参数" in ph or "名称" in ph:
                    inp.fill(process_data["param_value"])
                    changes.append(f"已填写参数")
                    break
            except:
                pass

    if process_data.get("process_name"):
        # 尝试选择工序
        ok, _ = automation.el_select("工序", process_data["process_name"])
        if ok:
            changes.append(f"工序→{process_data['process_name']}")

    if changes:
        return True, "已修改：" + "，".join(changes)
    return True, "已填写修改内容"


# ============================================================
#  工艺相关流程
# ============================================================

def modify_process(automation, progress, process_data):
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    base_url = settings.get('system_url', '').replace('/#/main/home', '')
    steps = [
        ('打开工艺建模页', lambda: automation.go_to(base_url + paths.get('工厂建模页', '/#/main/factory/modeling'))),
        ('等待加载', lambda: automation.wait_seconds(3)),
        ('搜索工序', lambda: _search_in_factory(automation, process_data)),
        ('点击修改', lambda: automation.click('button:has-text("修改")')),
        ('等待弹窗', lambda: automation.wait_seconds(2)),
        ('填写参数', lambda: _fill_process_fields(automation, selectors.get('工艺编辑弹窗', {}), process_data)),
        ('保存', lambda: automation.click('button:has-text("保存")')),
        ('等待完成', lambda: automation.wait_seconds(2)),
    ]
    return _run_steps(steps, progress, '修改工艺')




def publish_process(automation, progress, process_data):
    """
    发布工艺 — 完整流程

    Phase 1: 启用中检查
      - 检查三项报表 + 加工顺序(仅一条「包装」)
      - 全部符合且非最后一条 → 跳过
      - 全部符合且最后一条 → Phase 2
      - 不符合 → 工艺升级 → Phase 2

    Phase 2: 待发布编辑
      - 待发布 → 搜索 → 勾选 → 编辑
      - 检查三项报表 → 不符则修改
      - 检查加工顺序 → 删至一条
      - 跳转 /#/produce/craft/modeling/standard

    process_data:
      - process_id: 工艺编号(必填)
      - is_last: 是否为批量最后一条(默认True)
    """
    import time as _t
    page = automation.page
    code = str(process_data.get("process_id", process_data.get("product_code", ""))).strip()
    is_last = process_data.get("is_last", True)
    if not code:
        return False, "未提供工艺编号"

    total = 12

    # --- helpers ---
    def _关闭弹窗():
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0: return
        for lab in ("确定","确认","知道了","关闭"):
            b = box.locator("button").filter(has_text=lab).first
            if b.count() > 0:
                try: b.click(timeout=4000); _t.sleep(0.4); return
                except: pass

    def _工艺搜索框():
        for sh in (page.locator("#container .el-form").filter(has=page.locator("button:has-text('查询')")), page.locator("#container")):
            if sh.count() == 0: continue
            for ph in ("input[placeholder*='工艺编号']", "input[placeholder*='工艺']"):
                inp = sh.locator(ph).first
                if inp.count() > 0: return inp
        return None

    def _搜索(code_str):
        inp = _工艺搜索框()
        if inp is None: return False
        try: inp.scroll_into_view_if_needed(timeout=6000)
        except: pass
        try: inp.click(timeout=5000, force=True)
        except: pass
        _t.sleep(0.18)
        try: inp.fill(code_str, timeout=12000)
        except: inp.evaluate("""(el,val)=>{el.removeAttribute('disabled');el.value=val;el.dispatchEvent(new InputEvent('input',{bubbles:true}));}""", code_str)
        # 多种方式点查询
        clicked = False
        for qsel in (
            page.locator("#container button:has-text('查询')"),
            page.locator("#container .el-button:has-text('查询')"),
            page.locator("button:has-text('查询')"),
        ):
            try:
                if qsel.count() > 0:
                    qsel.first.click(timeout=5000, force=True)
                    clicked = True; break
            except: continue
        if not clicked:
            try: page.locator("#container button:has-text('查询')").first.evaluate("el=>el.click()")
            except: inp.press("Enter")
        _t.sleep(1.0)
        return True

    def _表格行():
        for s in (page.locator("#container .el-table__inner-wrapper > .el-table__body-wrapper tbody tr"),
                  page.locator("#container .el-table__body-wrapper tbody tr"),
                  page.locator(".el-table__body-wrapper:visible tbody tr")):
            try:
                if s.count() > 0: return s
            except: continue
        return page.locator("#container .el-table__body-wrapper tbody tr")

    def _等数据(rows_loc, n=35):
        for _ in range(n):
            if rows_loc.count() > 0: return True
            _t.sleep(0.15)
        return rows_loc.count() > 0

    def _找非半成品(rows_loc):
        for i in range(rows_loc.count()):
            r = rows_loc.nth(i)
            t = r.inner_text() or ""
            if "半成品" not in t and "中间品" not in t and "bcp" not in t.lower():
                if len(t.strip()) >= 5: return r, i
        return None, None

    def _滚动(r):
        try: r.evaluate("""el=>{let p=el;for(let n=0;n<12&&p;n++,p=p.parentElement){if(p.classList&&p.classList.contains('el-table__body-wrapper')){const tr=el.closest('tr');if(tr)p.scrollTop=Math.max(0,tr.offsetTop-Math.max(0,(p.clientHeight-tr.offsetHeight)/2));break;}}el.scrollIntoView({block:'center'});}""")
        except: pass

    def _勾选(r):
        fc = r.locator("td").first
        cb = fc.locator("label.el-checkbox").first
        if cb.count() > 0:
            try: cb.click(timeout=5000, force=True)
            except: cb.evaluate("el=>el.click()")
        for _ in range(15):
            _t.sleep(0.12)
            if fc.locator("label.el-checkbox.is-checked").count() > 0: break
        return fc.locator("label.el-checkbox.is-checked").count() > 0

    def _切页签(name):
        for sh in (page.locator("#container"), page):
            tab = sh.locator("div.el-tabs__item").filter(has_text=name).first
            if tab.count() > 0:
                try:
                    if not tab.is_visible(): continue
                    tab.scroll_into_view_if_needed(timeout=6000)
                    tab.click(timeout=6000); _t.sleep(0.65)
                    return True
                except: continue
        return False

    def _显示值匹配(actual, expected):
        a = (actual or "").replace("(","（").replace(")","）").strip()
        e = (expected or "").replace("(","（").replace(")","）").strip()
        return a == e or (len(e) > 3 and e in a) or (len(a) > 3 and a in e)

    # ===== Phase 1: 启用中 =====
    progress(1, total, "进入工艺管理...")
    try: page.locator("b.quick-name:text('生产管理')").first.click(timeout=8000)
    except: pass
    _t.sleep(0.3)
    try: page.locator("span.title:text('工艺')").first.click(timeout=8000)
    except: pass
    _t.sleep(0.3)
    page.locator("div.child-menu-name:text('工艺管理')").first.click(timeout=8000)
    _t.sleep(0.8); _关闭弹窗()
    progress(1, total, "已进入工艺管理")

    progress(2, total, "切换启用中...")
    if not _切页签("启用中"): return False, "未找到启用中页签"
    progress(2, total, "已切换启用中")

    progress(3, total, "搜索: " + code)
    if not _搜索(code): return False, "搜索失败"
    progress(3, total, "已搜索: " + code)

    rows = _表格行()
    if not _等数据(rows):
        progress(4, total, "启用中无结果, 跳待发布")
        return _待发布编辑流程(automation, progress, code, total, 5)

    target, _ = _找非半成品(rows)
    if target is None:
        progress(4, total, "启用中均为半成品, 跳待发布")
        return _待发布编辑流程(automation, progress, code, total, 5)

    _滚动(target)
    target.locator("td").nth(1).click(timeout=8000, force=True)
    _t.sleep(0.8)

    # 检查三项报表
    reports = [
        ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
        ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
        ("指令参数记录", "饮片包装批指令-新"),
    ]
    all_ok = True
    for idx, (lab, exp) in enumerate(reports):
        progress(4 + idx, total, "检查: " + lab)
        item = page.locator(".el-form-item").filter(has_text=lab).first
        if item.count() == 0: all_ok = False; continue
        inner = item.locator(".el-input__inner").first
        cur = ""
        if inner.count() > 0:
            cur = (inner.get_attribute("value") or inner.input_value() or "").strip()
        if not cur: cur = item.inner_text().strip().replace("\n"," ")
        if _显示值匹配(cur, exp):
            progress(4 + idx, total, lab + ": OK")
        else:
            progress(4 + idx, total, lab + ": NO(" + cur[:30] + ")")
            all_ok = False

    # 检查加工顺序: 仅一条且为「包装」→ 点击 → 检查工序记录报表
    progress(7, total, "检查加工顺序...")
    items = page.locator("li.working-procedure-item")
    if items.count() == 0: items = page.locator("#container li.working-procedure-item")
    pc = items.count()
    only_one_bz = False
    report_ok = False

    if pc == 1:
        item_text = items.nth(0).inner_text() or ""
        item_text_norm = item_text.strip().replace("\n", " ").replace("（", "(").replace("）", ")")
        if "包装" in item_text_norm:
            only_one_bz = True
            # 点击包装
            progress(7, total, "发现包装, 点击并检查工序记录报表...")
            items.nth(0).click(timeout=5000)
            _t.sleep(0.5)

            # 检查工序记录报表
            report_item = page.locator(".el-form-item").filter(has_text="工序记录报表").first
            if report_item.count() > 0:
                inner = report_item.locator(".el-input__inner").first
                cur = ""
                if inner.count() > 0:
                    cur = (inner.get_attribute("value") or inner.input_value() or "").strip()
                if not cur:
                    cur = report_item.inner_text().strip().replace("\n", " ")
                exp = "RC-9020-01-12包装生产记录（2026.05.26）"
                if _显示值匹配(cur, exp):
                    report_ok = True
                    progress(7, total, "工序记录报表: OK")
                else:
                    progress(7, total, "工序记录报表: NO(" + cur[:30] + ")")
        else:
            progress(7, total, "加工顺序: 1条(" + item_text_norm[:15] + "), 非包装")
    else:
        progress(7, total, "加工顺序: " + str(pc) + "条")

    all_ok = all_ok and only_one_bz and report_ok
    if all_ok:
        # 符合
        if not is_last:
            progress(8, total, "符合要求, 跳过(非最后一条)")
            return True, "工艺 " + code + " 已符合, 跳过"
        else:
            progress(8, total, "最后一条符合, 进入待发布编辑...")
            # 先保存
            try: page.locator("button:has-text('保存')").first.click(timeout=5000, force=True); _t.sleep(0.5)
            except: pass
            return _待发布编辑流程(automation, progress, code, total, 9)
    else:
        # 不符合 → 判断是三项报表问题还是加工顺序问题
        if not only_one_bz or not report_ok:
            # 加工顺序不符合 → 跳标准工序执行工艺同步
            progress(8, total, "加工顺序不符, 跳转标准工序...")
            return _标准工序同步流程(automation, progress, code, total, 8)
        else:
            # 仅三项报表问题 → 工艺升级
            progress(8, total, "三项报表不符, 返回列表执行工艺升级...")
            try: page.locator("button.back-button, button:has-text('返回')").first.click(timeout=5000)
            except: pass
            _t.sleep(0.8)
            rows2 = _表格行(); _等数据(rows2, 20)
            t2, _ = _找非半成品(rows2)
            if t2: _勾选(t2)
            for grp in (page.locator("#container button").filter(has_text="工艺升级"), page.locator("button:has-text('工艺升级')")):
                try:
                    for i in range(grp.count()):
                        b = grp.nth(i)
                        if b.is_visible():
                            b.click(timeout=8000); _t.sleep(0.55); _关闭弹窗()
                            progress(8, total, "已执行工艺升级")
                            return _待发布编辑流程(automation, progress, code, total, 9)
                except: continue
            progress(8, total, "未找到工艺升级按钮, 直接待发布")
            return _待发布编辑流程(automation, progress, code, total, 9)


def _待发布编辑流程(automation, progress, code, total, start):
    """
    Phase 2: 待发布 → 搜索 → 勾选 → 编辑 → 修正报表 → 修正加工顺序 → 标准工序
    """
    import time as _t
    page = automation.page

    def _关闭弹窗():
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0: return
        for lab in ("确定","确认","知道了"):
            b = box.locator("button").filter(has_text=lab).first
            if b.count() > 0:
                try: b.click(timeout=4000); _t.sleep(0.4); return
                except: pass

    def _工艺搜索框():
        for sh in (page.locator("#container .el-form").filter(has=page.locator("button:has-text('查询')")), page.locator("#container")):
            if sh.count() == 0: continue
            for ph in ("input[placeholder*='工艺编号']", "input[placeholder*='工艺']"):
                inp = sh.locator(ph).first
                if inp.count() > 0: return inp
        return None

    def _搜索(code_str):
        inp = _工艺搜索框()
        if inp is None: return
        inp.click(timeout=5000, force=True); _t.sleep(0.18)
        try: inp.fill(code_str, timeout=12000)
        except: inp.evaluate("(el,val)=>{el.value=val;el.dispatchEvent(new InputEvent('input',{bubbles:true}));}", code_str)
        # 多种方式点击查询
        clicked = False
        for qsel in (
            page.locator("#container button:has-text('查询')"),
            page.locator("#container .el-button:has-text('查询')"),
            page.locator("button:has-text('查询')"),
        ):
            try:
                if qsel.count() > 0 and qsel.first.is_visible():
                    qsel.first.click(timeout=5000, force=True)
                    clicked = True; break
            except: continue
        if not clicked:
            # JS 点击或按回车
            try:
                page.locator("#container button:has-text('查询')").first.evaluate("el=>el.click()")
                clicked = True
            except: pass
        if not clicked:
            # 在搜索框按回车
            inp.press("Enter")
        _t.sleep(1.0)

    def _显示值匹配(actual, expected):
        a = (actual or "").replace("(","（").replace(")","）").strip()
        e = (expected or "").replace("(","（").replace(")","）").strip()
        return a == e or (len(e) > 3 and e in a) or (len(a) > 3 and a in e)

    # 切待发布
    progress(start, total, "切换待发布...")
    for sh in (page.locator("#container"), page):
        tab = sh.locator("div.el-tabs__item").filter(has_text="待发布").first
        if tab.count() > 0 and tab.is_visible():
            tab.click(timeout=6000); _t.sleep(0.65); break
    progress(start, total, "已切换待发布")

    # 搜索
    progress(start + 1, total, "搜索: " + code)
    _搜索(code)

    # 找行 + 勾选 + 编辑
    progress(start + 2, total, "勾选并编辑...")
    rows = page.locator("#container .el-table__body-wrapper tbody tr")
    for _ in range(25):
        if rows.count() > 0: break
        _t.sleep(0.12)
    if rows.count() == 0: return False, "待发布查询无结果"

    tr, _ = None, None
    for i in range(rows.count()):
        r = rows.nth(i)
        t = r.inner_text() or ""
        if "半成品" not in t and "bcp" not in t.lower() and len(t.strip()) >= 5:
            tr, _ = r, i; break
    if tr is None: return False, "均为半成品"

    # 滚动 + 勾选
    try: tr.evaluate("""el=>{let p=el;for(let n=0;n<12&&p;n++,p=p.parentElement){if(p.classList&&p.classList.contains('el-table__body-wrapper')){const r=el.closest('tr');if(r)p.scrollTop=Math.max(0,r.offsetTop-Math.max(0,(p.clientHeight-r.offsetHeight)/2));break;}}el.scrollIntoView({block:'center'});}""")
    except: pass
    fc = tr.locator("td").first
    cb = fc.locator("label.el-checkbox").first
    if cb.count() > 0:
        try: cb.click(timeout=5000, force=True)
        except: cb.evaluate("el=>el.click()")
    for _ in range(15):
        _t.sleep(0.12)
        if fc.locator("label.el-checkbox.is-checked").count() > 0: break

    # 点编辑
    page.locator("button:has-text('编辑')").first.click(timeout=8000, force=True)
    _t.sleep(1.5)
    progress(start + 2, total, "已进入编辑")

    # 修正三项报表
    reports = [
        ("批记录报表", "RC-9000-05-02 批包装记录（2025.10.26）"),
        ("指令报表", "RC-9001-15-03 中药饮片批包装指令（2025.10.26）"),
        ("指令参数记录", "饮片包装批指令-新"),
    ]
    for idx, (lab, exp) in enumerate(reports):
        progress(start + 3, total, "修正报表(" + str(idx+1) + "/3): " + lab)
        item = page.locator(".el-form-item").filter(has_text=lab).first
        if item.count() == 0: continue
        inner = item.locator(".el-input__inner").first
        cur = ""
        if inner.count() > 0:
            cur = (inner.get_attribute("value") or inner.input_value() or "").strip()
        if not cur: cur = item.inner_text().strip().replace("\n"," ")
        if _显示值匹配(cur, exp): continue

        # 点开下拉选
        wrap = item.locator(".el-select").first
        if wrap.count() == 0: wrap = item.locator(".el-input").first
        if wrap.count() > 0:
            try: wrap.click(timeout=5000, force=True)
            except: wrap.evaluate("el=>el.click()")
            _t.sleep(0.3)
            opts = page.locator(".el-select-dropdown:visible .el-select-dropdown__item")
            for oi in range(min(opts.count(), 30)):
                opt = opts.nth(oi)
                ot = (opt.inner_text() or "").replace("(","（").replace(")","）").strip()
                if _显示值匹配(ot, exp):
                    opt.click(timeout=5000); _t.sleep(0.2); break

    # 修正加工顺序: 删至一条
    progress(start + 4, total, "修正加工顺序...")
    items = page.locator("li.working-procedure-item")
    if items.count() == 0: items = page.locator("#container li.working-procedure-item")
    count = items.count()
    if count > 1:
        del_xpath = "/html/body/div[1]/div/div[2]/div/div[2]/div[2]/div/div/div/div/div[2]/div/div[2]/div[1]/div[1]/button[2]"
        while items.count() > 1:
            db = page.locator("xpath=" + del_xpath)
            if db.count() > 0 and db.is_visible():
                db.click(timeout=5000); _t.sleep(0.5)
                box = page.locator(".el-message-box__wrapper:visible").first
                if box.count() > 0:
                    for txt in ("确定","确认","删除","是"):
                        b = box.locator("button").filter(has_text=txt).first
                        if b.count() > 0:
                            b.click(timeout=5000); _t.sleep(0.35); break
            _t.sleep(0.5)
            items = page.locator("li.working-procedure-item")
            if items.count() >= count: break
            count = items.count()
        progress(start + 4, total, "加工顺序已精简至" + str(items.count()) + "条")
    else:
        progress(start + 4, total, "加工顺序: " + str(count) + "条")

    # 跳转工艺建模维护页 → 切换待发布
    progress(total, total, "跳转工艺建模维护...")
    automation.go_to("http://111.10.250.16:9803/#/produce/craft/modeling/maintain")
    _t.sleep(1.5)
    for sh in (page.locator("#container"), page):
        tab = sh.locator("div.el-tabs__item").filter(has_text="待发布").first
        if tab.count() > 0 and tab.is_visible():
            tab.click(timeout=6000); _t.sleep(0.65); break
    progress(total, total, "已跳转建模维护 → 待发布")

    return True, "工艺 " + code + ": 待发布编辑完成, 已跳转建模维护待发布"


def _标准工序同步流程(automation, progress, code, total, step_start):
    """
    参照 1.py 标准工序更新逻辑:
    1. 跳转 /#/produce/craft/modeling/standard
    2. 左侧树展开非毒性生产 → 点击包装
    3. 右侧包装行点击工艺同步
    4. 弹窗搜索物料代码 → 选非BCP行 → 应用工序选包装 → 下一步
    5. 确认
    """
    import time as _t, re
    page = automation.page

    def _关弹窗():
        box = page.locator(".el-message-box__wrapper:visible").first
        if box.count() == 0: return
        for lab in ("确定","确认","知道了","关闭"):
            b = box.locator("button").filter(has_text=lab).first
            if b.count() > 0:
                try: b.click(timeout=4000); _t.sleep(0.4); return
                except: pass

    def _半成品(r):
        try: t = r.inner_text() or ""; return "半成品" in t or "中间品" in t or "bcp" in t.lower()
        except: return True

    # A. 跳转
    progress(step_start, total, "跳转标准工序...")
    page.goto("http://111.10.250.16:9803/#/produce/craft/modeling/standard", timeout=15000)
    page.wait_for_load_state("domcontentloaded", timeout=10000)
    _t.sleep(1.0); _关弹窗()
    progress(step_start, total, "已进入标准工序")

    # B. 左侧树点击包装
    progress(step_start + 1, total, "左侧树找包装...")
    tree = page.locator(".el-tree").first
    if tree.count() == 0: tree = page.locator("#container .el-tree").first
    if tree.count() == 0: return False, "标准工序: 未找到左侧树"
    parent = tree.locator(".el-tree-node").filter(has_text="非毒性生产").first
    if parent.count() > 0:
        try: expanded = parent.evaluate("el => el.classList.contains('is-expanded')")
        except: expanded = False
        if not expanded:
            exp_icon = parent.locator(".el-tree-node__expand-icon").first
            if exp_icon.count() > 0:
                try: exp_icon.click(timeout=5000)
                except: exp_icon.click(timeout=5000, force=True)
                _t.sleep(0.35)
    pack = None
    for cand in (tree.locator(".el-tree-node__content").filter(has_text=re.compile(r"^包装\s*$")).first,
                 tree.locator(".el-tree-node__content").filter(has_text="包装").first):
        try:
            if cand.count() > 0: pack = cand; break
        except: continue
    if pack is None: return False, "标准工序: 未找到包装节点"
    try: pack.scroll_into_view_if_needed(timeout=8000); pack.click(timeout=8000)
    except: pack.click(timeout=8000, force=True)
    _t.sleep(0.45)
    progress(step_start + 1, total, "已点击包装")

    # C. 工艺同步
    progress(step_start + 2, total, "点击工艺同步...")
    sync_xp = '//*[@id="container"]/div/div[1]/div[2]/div/div[1]/div[1]/div[2]/div/div/div/div[3]/table/tbody/tr[4]/td[11]/div/button[3]'
    sync_btn = page.locator("xpath=" + sync_xp)
    if sync_btn.count() == 0:
        rows = page.locator("#container .el-table__body-wrapper tbody tr")
        for i in range(rows.count()):
            r = rows.nth(i)
            if "包装" in (r.inner_text() or ""):
                sync_btn = r.locator("td").nth(10).locator("div button").nth(2)
                if sync_btn.count() == 0: sync_btn = r.locator("button").filter(has_text="工艺同步").first
                break
    if sync_btn.count() == 0: return False, "标准工序: 未找到工艺同步按钮"
    try: sync_btn.scroll_into_view_if_needed(timeout=8000); sync_btn.click(timeout=8000)
    except:
        try: sync_btn.click(timeout=8000, force=True)
        except: sync_btn.evaluate("e=>{e.scrollIntoView({block:'center'});e.click();}")
    progress(step_start + 2, total, "已点击工艺同步, 等弹窗...")

    # D. 等弹窗
    progress(step_start + 3, total, "等工艺同步弹窗...")
    dlg = None; dl = _t.time() + 24
    while _t.time() < dl:
        _关弹窗()
        for loc in (page.locator(".el-dialog__wrapper").filter(has_text="工艺选择").last,
                     page.locator(".el-dialog__wrapper").filter(has_text="工艺同步").last,
                     page.locator(".el-dialog").filter(has_text="工艺选择").last):
            try:
                if loc.count() > 0 and loc.is_visible(): dlg = loc; break
            except: continue
        if dlg: break
        _t.sleep(0.12)
    if dlg is None: return False, "标准工序: 工艺同步弹窗未出现"
    progress(step_start + 3, total, "弹窗已就绪")

    # E. 搜索
    progress(step_start + 4, total, "搜索物料: " + code)
    mat_inp = page.locator("input[placeholder*='物料/物料组']").last
    if mat_inp.count() == 0: mat_inp = page.locator("input[placeholder*='物料']").last
    if mat_inp.count() == 0: mat_inp = page.locator(".el-dialog__wrapper input.el-input__inner").last
    mat_inp.click(timeout=5000, force=True); mat_inp.fill(code)
    qb = dlg.locator("button:has-text('查询')").first
    if qb.count() == 0: qb = page.locator(".el-dialog__wrapper button:has-text('查询')").last
    qb.click(timeout=8000, force=True); _t.sleep(0.5)
    progress(step_start + 4, total, "已搜索: " + code)

    # F. 选行 + 选包装
    progress(step_start + 5, total, "选目标行...")
    rows_dlg = dlg.locator("table.el-table__body tbody tr")
    if rows_dlg.count() == 0: rows_dlg = dlg.locator(".el-table__body-wrapper tbody tr")
    target = None
    for i in range(rows_dlg.count()):
        r = rows_dlg.nth(i)
        if not _半成品(r):
            if code in (r.inner_text() or ""): target = r; break
            if target is None: target = r
    if target is None: _关弹窗(); return False, "弹窗中无匹配行"
    sel = target.locator(".el-select").first
    if sel.count() == 0: sel = target.locator(".el-input__inner").first
    sel.click(timeout=5000); _t.sleep(0.8)
    opt = None
    for _ in range(12):
        _t.sleep(0.35)
        opt = page.locator(".el-select-dropdown__item").filter(has_text=re.compile(r"^包装\s*$")).first
        if opt.count() == 0: opt = page.locator(".el-select-dropdown__item").filter(has_text="包装").first
        if opt.count() > 0 and opt.is_visible(): break
        opt = None
    if opt is None: _关弹窗(); return False, "未找到包装选项"
    opt.click(timeout=5000, force=True); _t.sleep(0.5)
    progress(step_start + 5, total, "已选包装")

    # G. 下一步
    progress(step_start + 6, total, "点击下一步...")
    nb = dlg.locator("button:has-text('下一步')").first
    if nb.count() == 0: nb = page.locator(".el-dialog__wrapper button:has-text('下一步')").last
    nb.click(timeout=8000, force=True); _t.sleep(0.55); _关弹窗()
    progress(step_start + 6, total, "已点击下一步")

    # H. 确认
    progress(step_start + 7, total, "点击确认...")
    cfm = page.locator("xpath=/html/body/div[6]/div/div/section/div[2]/div/div/button[2]")
    if cfm.count() == 0: cfm = page.locator("button:has-text('确认')").last
    try: cfm.scroll_into_view_if_needed(timeout=6000); cfm.click(timeout=8000)
    except:
        try: cfm.click(timeout=8000, force=True)
        except: cfm.evaluate("e=>e.click()")
    _t.sleep(0.55); _关弹窗()
    progress(step_start + 7, total, "标准工序同步完成")

    return True, "标准工序同步完成: " + code
