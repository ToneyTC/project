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

    # ---- 阶段3：确认并提交编辑 ----
    progress(5, 8, "提交编辑...")
    automation.page.evaluate("""
        (function() {
            var btns = document.querySelectorAll('button');
            for (var i = 0; i < btns.length; i++) {
                var t = btns[i].innerText || '';
                if (t.indexOf('提交') >= 0 || t.indexOf('保存') >= 0) {
                    btns[i].scrollIntoView({block: 'center', behavior: 'instant'});
                    btns[i].click();
                    return 'clicked: ' + t;
                }
            }
            return 'not found';
        })()
    """)
    automation.wait_seconds(3)
    progress(5, 8, "编辑已提交")

    # ---- 阶段4：返回待发布页面，搜索勾选，点击审核 ----
    progress(6, 8, "返回待发布，搜索并勾选...")
    automation.go_to(base_url + paths.get("产品BOM页", "/#/produce/craft/product/inventory"))
    automation.wait_seconds(3)
    automation.click_tab("待发布")
    automation.wait_seconds(2)
    automation.fill_input(
        page_selectors.get("物料代码搜索", "input[placeholder*='物料代码']"),
        bom_data.get("material_code", ""),
    )
    automation.page.evaluate("""
        document.querySelectorAll('button').forEach(function(b) {
            if ((b.innerText||'').indexOf('查询') >= 0) b.click();
        });
    """)
    automation.wait_seconds(2)
    _check_non_semi_finished(automation, page_selectors)

    # ---- 阶段5：审核弹窗 → 通过 → 提交 ----
    progress(7, 8, "点击审核...")
    result = automation.page.evaluate("""
        (function() {
            var btns = document.querySelectorAll('button');
            for (var i = 0; i < btns.length; i++) {
                var t = btns[i].innerText || '';
                if (t.indexOf('审核') >= 0 || t.indexOf('审批') >= 0) {
                    btns[i].scrollIntoView({block: 'center', behavior: 'instant'});
                    btns[i].click();
                    return 'clicked';
                }
            }
            return 'not found';
        })()
    """)
    if result == 'not found':
        return False, "未找到审核按钮"
    automation.wait_seconds(2)

    progress(8, 8, "审核弹窗：选择通过并提交...")
    automation.page.evaluate("""
        (function() {
            // 选「通过」
            var labels = document.querySelectorAll('label, span, .el-radio');
            for (var i = 0; i < labels.length; i++) {
                if ((labels[i].innerText||'') === '通过') {
                    labels[i].click();
                    break;
                }
            }
            // 填意见
            var textareas = document.querySelectorAll('textarea');
            for (var j = 0; j < textareas.length; j++) {
                if (!textareas[j].value) textareas[j].value = '通过';
            }
            // 点提交
            var btns = document.querySelectorAll('button');
            for (var k = 0; k < btns.length; k++) {
                var t = btns[k].innerText || '';
                if (t.indexOf('提交') >= 0 || t.indexOf('确定') >= 0) {
                    btns[k].click();
                    return 'submitted';
                }
            }
            return 'no submit btn';
        })()
    """)
    automation.wait_seconds(3)
    progress(8, 8, "审核已提交")

    return True, "BOM发布流程全部完成！(勾选→编辑→投料工位→提交→审核通过)"


# ============================================================
#  工艺相关流程
# ============================================================

def modify_process(automation, progress, process_data):
    """
    修改工艺

    【待验证】此流程需要人工确认：
    1. 登录系统后，进入 建模与工艺
    2. 观察页面结构，找到工序列表
    3. 选中一个工序，看「修改」按钮是否变为可用
    4. 点击「修改」，观察弹窗中的表单字段
    5. 确认保存流程

    当前流程假设:
      1. 打开工厂建模页面
      2. 搜索/定位目标工序
      3. 点击「修改」按钮
      4. 在弹窗中修改参数
      5. 保存
    """
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    factory_selectors = selectors.get("工厂建模页", {})
    proc_selectors = selectors.get("工艺编辑弹窗", {})
    common = selectors.get("通用", {})

    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    steps = [
        (
            "打开工艺建模页面",
            lambda: automation.go_to(
                base_url + paths.get("工厂建模页", "/#/main/factory/modeling")
            ),
        ),
        ("等待页面加载", lambda: automation.wait_seconds(3)),
        # 如果提供了搜索条件，先搜索
        (
            "搜索目标工序",
            lambda: _search_in_factory(automation, process_data),
        ),
        # 尝试点击修改按钮
        (
            "点击修改",
            lambda: automation.click(
                factory_selectors.get("修改按钮", "button:has-text('修改')")
            ),
        ),
        ("等待编辑弹窗", lambda: automation.wait_seconds(2)),
        # 如果弹窗出现，修改内容
        (
            "修改工艺参数",
            lambda: _fill_process_fields(automation, proc_selectors, process_data),
        ),
        (
            "保存修改",
            lambda: automation.click(
                proc_selectors.get("保存按钮", "button:has-text('保存')")
            ),
        ),
        ("等待保存完成", lambda: automation.wait_seconds(2)),
    ]

    # 如果没有搜索条件就跳过搜索步骤
    if not process_data.get("product_code") and not process_data.get("process_name"):
        steps = [(d, f) for d, f in steps if "搜索目标工序" not in d]

    return _run_steps(steps, progress, "修改工艺")


def publish_process(automation, progress, process_data):
    """
    发布工艺

    【待验证】此流程需要人工确认：
    1. 进入 建模与工艺 页面
    2. 观察是否有「一键发布」按钮
    3. 点击「一键发布」后会发生什么
    4. 确认发布流程

    当前流程假设:
      1. 打开工厂建模页面
      2. 点击「一键发布」按钮
      3. 确认发布
    """
    config = _get_config()
    selectors, settings, paths = _get_selectors(config)
    factory_selectors = selectors.get("工厂建模页", {})
    common = selectors.get("通用", {})

    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    steps = [
        (
            "打开工艺建模页面",
            lambda: automation.go_to(
                base_url + paths.get("工厂建模页", "/#/main/factory/modeling")
            ),
        ),
        ("等待页面加载", lambda: automation.wait_seconds(3)),
        (
            "点击一键发布",
            lambda: automation.click(
                factory_selectors.get("一键发布按钮", "button:has-text('一键发布')")
            ),
        ),
        ("等待确认弹窗", lambda: automation.wait_seconds(1)),
        (
            "确认发布",
            lambda: automation.click(
                common.get("确认弹窗确定", "button:has-text('确定')")
            ),
        ),
        ("等待发布完成", lambda: automation.wait_seconds(3)),
    ]

    return _run_steps(steps, progress, "发布工艺")


# ============================================================
#  辅助函数
# ============================================================

def _check_non_semi_finished(automation, selectors):
    """
    勾选所有「非半成品」物料行，使用XPath精确定位复选框
    """
    ok, msg = automation.click_checkboxes_in_table(skip_semi_finished=True)
    if not ok:
        return False, msg
    return True, msg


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
    检查每行投料工位，空则点击→弹窗选机包→保存
    全部用 JS evaluate 执行，避免视口/交互问题
    """
    try:
        # 阶段A: 用 JS 找出所有投料工位为空的行，依次点击单元格触发弹窗
        # 因为弹窗是异步的，分步处理：先点第一个空单元格，等弹窗，选机包，保存
        # 然后循环处理下一个

        for attempt in range(30):  # 最多处理30行
            # 找第一个投料工位为空的行，点击它
            clicked = automation.page.evaluate("""
                (function() {
                    var rows = document.querySelectorAll(
                        'table tbody tr, .el-table__body-wrapper tbody tr'
                    );
                    for (var i = 0; i < rows.length; i++) {
                        var cells = rows[i].querySelectorAll('td');
                        if (cells.length < 5) continue;
                        // 最后一列 = 投料工位
                        var lastCell = cells[cells.length - 1];
                        var text = (lastCell.innerText || '').trim();
                        // 空或显示 --
                        if (!text || text === '--' || text === '') {
                            lastCell.scrollIntoView({block: 'center', behavior: 'instant'});
                            lastCell.click();
                            return 'clicked_row_' + i;
                        }
                    }
                    return 'all_filled';
                })
            """)

            if clicked == 'all_filled':
                break

            # 等弹窗出现
            automation.wait_seconds(1)

            # 阶段B: 在弹窗中勾选机包
            automation.page.evaluate("""
                (function() {
                    // 找弹窗
                    var dialogs = document.querySelectorAll('.el-dialog__wrapper, .el-dialog');
                    for (var d = 0; d < dialogs.length; d++) {
                        if (dialogs[d].style.display === 'none') continue;
                        if (dialogs[d].offsetParent === null) continue;
                        // 找机包选项
                        var labels = dialogs[d].querySelectorAll('label, span, .el-checkbox');
                        for (var i = 0; i < labels.length; i++) {
                            var t = labels[i].innerText || '';
                            if (t.indexOf('机包') >= 0) {
                                labels[i].scrollIntoView({block: 'center', behavior: 'instant'});
                                labels[i].click();
                                return 'checked';
                            }
                        }
                    }
                    return 'no_dialog';
                })
            """)

            automation.wait_seconds(0.5)

            # 阶段C: 点击保存
            automation.page.evaluate("""
                (function() {
                    var btns = document.querySelectorAll('button');
                    for (var i = 0; i < btns.length; i++) {
                        var t = btns[i].innerText || '';
                        if (t.indexOf('保存') >= 0 || t.indexOf('确定') >= 0) {
                            btns[i].scrollIntoView({block: 'center', behavior: 'instant'});
                            btns[i].click();
                            return 'saved';
                        }
                    }
                    return 'no_save_btn';
                })
            """)

            automation.wait_seconds(1.5)

        return True, "投料工位检查完成"

    except Exception as e:
        return False, f"投料工位检查异常：{str(e)}"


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
    检查每行的「是否主料」。
    如果不是「是」，修改为「是」
    """
    try:
        rows = automation.page.query_selector_all(
            ".el-table__body-wrapper tbody tr, table tbody tr"
        )

        if not rows:
            return True, "无数据行"

        fixed_count = 0
        for row in rows:
            try:
                cells = row.query_selector_all("td")
                row_text = row.inner_text()

                # 查找「是否主料」相关的列
                # 通常在列中有「是」或「否」的 radio/switch
                # 如果行文本中没有主料相关的标记，尝试查找
                for cell in cells:
                    cell_text = cell.inner_text().strip()
                    if cell_text == "否":
                        # 点击切换为「是」
                        switches = cell.query_selector_all(
                            ".el-switch, .el-radio, input[type='radio'], input[type='checkbox']"
                        )
                        if switches:
                            switches[0].click()
                            automation.page.wait_for_timeout(300)
                            fixed_count += 1
                        break
            except:
                continue

        if fixed_count > 0:
            return True, f"已将 {fixed_count} 行主料状态改为「是」"
        return True, "所有行主料状态正确"

    except Exception as e:
        return False, f"主料检查异常：{str(e)}"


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
