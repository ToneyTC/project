"""
测试脚本 - 在 headless 模式下测试所有工作流
"""
import sys, os, json

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from automation import WebAutomation
from workflows import modify_bom, submit_bom, modify_process, publish_process


def progress_callback(current, total, desc):
    """打印进度"""
    bar = "#" * current + "-" * (total - current)
    status = desc
    # 截断过长的描述
    if len(status) > 60:
        status = status[:57] + "..."
    print(f"  [{bar}] ({current}/{total}) {status}")


def test_login():
    """测试1: 登录"""
    print("\n" + "=" * 60)
    print("测试1: 启动浏览器并登录")
    print("=" * 60)

    auto = WebAutomation("config.json")

    ok, msg = auto.start_browser()
    print(f"  启动浏览器: {'OK' if ok else 'FAIL'} - {msg}")
    if not ok:
        return None

    ok, msg = auto.login()
    print(f"  登录: {'OK' if ok else 'FAIL'} - {msg}")

    if not ok:
        auto.close()
        return None

    print(f"  当前URL: {auto.get_current_url()}")
    return auto


def test_modify_bom(auto):
    """测试2: 修改BOM"""
    print("\n" + "=" * 60)
    print("测试2: 修改BOM（仅查看编辑页，不做实际修改）")
    print("=" * 60)

    # 先搜索一个存在的物料，查看编辑页
    # 使用物料管理中看到的第一个物料代码
    test_data = {
        "material_code": "cnx_106143",  # 从之前探索中看到的物料代码
        # 不修改任何字段，仅测试流程能否走通
    }

    ok, msg = modify_bom(auto, progress_callback, test_data)
    print(f"  结果: {'OK' if ok else 'FAIL'}")
    print(f"  消息: {msg}")
    return ok


def test_submit_bom(auto):
    """测试3: 提交流程（仅执行到编辑页，不实际提交）"""
    print("\n" + "=" * 60)
    print("测试3: 提交BOM流程（会打开编辑页但不点提交）")
    print("=" * 60)

    # 这个测试只验证能否到达编辑页
    config_path = "config.json"
    with open(config_path, "r", encoding="utf-8") as f:
        config = json.load(f)
    settings = config.get("系统设置", {})
    base_url = settings.get("system_url", "").replace("/#/main/home", "")

    from workflows import _search_and_find

    ok, _ = auto.go_to(base_url + "/#/main/material/manage")
    print(f"  打开物料管理页: {'OK' if ok else 'FAIL'}")

    ok, _ = _search_and_find(
        auto,
        "input[placeholder*='物料代码']",
        "cnx_106143",
    )
    print(f"  搜索物料: {'OK' if ok else 'FAIL'}")

    ok, _ = auto.click("button:has-text('编辑')")
    print(f"  点击编辑: {'OK' if ok else 'FAIL'}")

    auto.wait_seconds(2)
    current_url = auto.get_current_url()
    print(f"  编辑页URL: {current_url}")
    print(f"  是否包含setting: {'setting' in current_url}")

    return "setting" in current_url


def test_goto_factory_modeling(auto):
    """测试4: 访问工厂建模页"""
    print("\n" + "=" * 60)
    print("测试4: 访问工厂建模页（工艺相关）")
    print("=" * 60)

    auto.go_to("http://111.10.250.16:9803/#/main/factory/modeling")
    auto.wait_seconds(3)

    url = auto.get_current_url()
    print(f"  当前URL: {url}")

    # 检查页面上的关键按钮
    buttons = auto.page.query_selector_all("button:visible")
    btn_texts = []
    for b in buttons[:10]:
        t = b.inner_text().strip()
        if t:
            btn_texts.append(t)

    print(f"  页面按钮: {btn_texts}")

    has_publish = any("发布" in t for t in btn_texts)
    has_modify = any("修改" in t for t in btn_texts)
    print(f"  有发布按钮: {has_publish}")
    print(f"  有修改按钮: {has_modify}")

    return has_publish or has_modify


def test_gui_import():
    """测试5: GUI 模块能否正常导入和初始化"""
    print("\n" + "=" * 60)
    print("测试5: GUI 模块导入测试")
    print("=" * 60)

    try:
        # 只测试导入和 WorkerApp 类是否存在
        from gui import WorkerApp
        print("  GUI 模块导入: OK")
        print("  WorkerApp 类: OK")
        return True
    except Exception as e:
        print(f"  GUI 模块导入失败: {e}")
        return False


def main():
    print("=" * 60)
    print("  生产操作助手 - 自动化测试")
    print("=" * 60)

    results = {}

    # 测试登录
    auto = test_login()
    results["登录"] = auto is not None

    if auto:
        # 测试修改BOM
        results["修改BOM"] = test_modify_bom(auto)

        # 测试提交BOM流程
        results["提交BOM(导航)"] = test_submit_bom(auto)

        # 测试工厂建模页
        results["工艺页面访问"] = test_goto_factory_modeling(auto)

        # 关闭浏览器
        print("\n" + "=" * 60)
        print("  关闭浏览器")
        print("=" * 60)
        auto.close()
        print("  浏览器已关闭")

    # 测试 GUI 导入
    results["GUI导入"] = test_gui_import()

    # 汇总
    print("\n" + "=" * 60)
    print("  测试结果汇总")
    print("=" * 60)

    all_pass = True
    for name, result in results.items():
        status = "PASS" if result else "FAIL"
        if not result:
            all_pass = False
        print(f"  [{status}] {name}")

    print()
    if all_pass:
        print("  所有测试通过!")
    else:
        print("  部分测试失败，请查看上方的 FAIL 项")

    return all_pass


if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1)
