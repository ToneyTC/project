"""诊断脚本 - 逐步检查产品BOM页面"""
import sys, os, json
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from automation import WebAutomation

auto = WebAutomation("config.json")

# 1. 登录
print("1. 启动+登录...")
auto.start_browser()
auto.login()
print(f"   当前URL: {auto.get_current_url()}")

# 2. 打开产品BOM页
print("2. 打开产品BOM页...")
auto.go_to("http://111.10.250.16:9803/#/produce/craft/product/inventory")
auto.wait_seconds(3)

# 3. 切换待发布
print("3. 切换待发布标签...")
auto.click_tab("待发布")
auto.wait_seconds(2)

# 4. 搜索
print("4. 搜索物料...")
auto.fill_input("input[placeholder*='物料代码']", "cnx_106143")
auto.click("button:has-text('查询')")
auto.wait_seconds(4)

# 5. 诊断页面状态
page = auto.page

# 5a. 检查URL
print(f"\n5a. URL: {page.url}")

# 5b. 检查所有 table 元素
tables = page.query_selector_all("table")
print(f"5b. table 元素数量: {len(tables)}")
for i, t in enumerate(tables):
    rows = t.query_selector_all("tbody tr")
    text = t.inner_text()[:200]
    print(f"    table[{i}]: {len(rows)} rows, text preview: {text[:100]}")

# 5c. 检查所有包含 'table' class 的元素
table_divs = page.query_selector_all("[class*='table'], [class*='Table']")
print(f"5c. [class*=table] 元素: {len(table_divs)}")

# 5d. 用 JS 诊断
result = page.evaluate("""
(function() {
    var info = {};

    // 表格行
    var allTrs = document.querySelectorAll('tbody tr');
    info.totalTrs = allTrs.length;

    // 带数据的行
    var dataRows = [];
    allTrs.forEach(function(tr, i) {
        var text = tr.innerText.trim();
        if (text.length > 10) {
            dataRows.push({index: i, text: text.substring(0, 80)});
        }
    });
    info.dataRows = dataRows;

    // checkbox 相关
    var checkboxes = document.querySelectorAll('.el-checkbox, .el-checkbox__inner, .el-checkbox__input, input[type=checkbox]');
    info.totalCheckboxes = checkboxes.length;

    // 检查 checkbox 类型
    var cbTypes = [];
    checkboxes.forEach(function(cb) {
        cbTypes.push({tag: cb.tagName, class: cb.className, id: cb.id});
        if (cbTypes.length >= 10) return;
    });
    info.checkboxTypes = cbTypes.slice(0, 10);

    // el-table 组件
    var elTables = document.querySelectorAll('.el-table, [class*=el-table]');
    info.elTableCount = elTables.length;

    return JSON.stringify(info);
})
""")
print(f"5e. JS诊断: {result}")

# 6. 截图
auto.take_screenshot("diag")
print(f"\n6. 截图已保存到 screenshots/")

auto.close()
print("诊断完成")
