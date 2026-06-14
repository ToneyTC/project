"""
快速测试 BOM 发布流程
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from automation import WebAutomation
from workflows import publish_bom, _check_non_semi_finished

def progress(current, total, desc):
    print(f"  [{current}/{total}] {desc}")

print("=== 测试 BOM 发布流程 ===")
print()

auto = WebAutomation("config.json")

# 登录
ok, msg = auto.start_browser()
print(f"1. 启动浏览器: {msg}")

ok, msg = auto.login()
print(f"2. 登录: {msg}")

# 直接跳转到产品BOM页面
ok, msg = auto.go_to("http://111.10.250.16:9803/#/produce/craft/product/inventory")
print(f"3. 打开产品BOM页: {msg}")

auto.wait_seconds(3)

# 切换到待发布标签
ok, msg = auto.click_tab("待发布")
print(f"4. 切换待发布标签: {msg}")

auto.wait_seconds(2)

# 搜索物料代码
ok, msg = auto.fill_input("input[placeholder*='物料代码']", "cnx_106143")
print(f"5. 输入物料代码: {msg}")

ok, msg = auto.click("button:has-text('查询')")
print(f"6. 点击查询: {msg}")

auto.wait_seconds(3)

# 检查搜索结果
rows = auto.page.query_selector_all(".el-table__body-wrapper tbody tr")
print(f"7. 搜索结果: {len(rows)} 行")

# 显示每行的关键信息
for i, row in enumerate(rows[:5]):
    text = row.inner_text().strip()[:100]
    print(f"   行{i}: {text}")

# 勾选非半成品
ok, msg = _check_non_semi_finished(auto, auto.config.get("页面选择器说明", {}).get("产品BOM页", {}))
print(f"8. 勾选非半成品: {msg}")

# 检查编辑按钮是否变为可用
edit_btns = auto.page.query_selector_all('button:has-text("编辑")')
for btn in edit_btns:
    disabled = btn.get_attribute('disabled')
    cls = btn.get_attribute('class') or ''
    print(f"9. 编辑按钮状态: disabled={disabled} class={cls[:60]}")

auto.close()
print()
print("=== 测试完成 ===")
