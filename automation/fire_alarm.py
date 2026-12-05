"""
火灾告警自动化脚本
流程：监测平台 → 物联中台 → 烟感测试网站 → 可燃物测试网站 → 保存Excel
"""
import os
import sys
import time
from datetime import datetime, date, timedelta
from pathlib import Path

# 加载 .env 环境变量（供 config.py 读取敏感配置）
from dotenv import load_dotenv

load_dotenv(Path(__file__).resolve().parent.parent / ".env")

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XlImage
from openpyxl.styles import Alignment
from playwright.sync_api import sync_playwright

import config

# 输出目录（基于仓库根目录）
BASE_DIR = Path(__file__).resolve().parent.parent
BASE_DIR = str(BASE_DIR / "output" / "火灾告警")
SCREENSHOT_DIR = os.path.join(BASE_DIR, "screenshots")
os.makedirs(SCREENSHOT_DIR, exist_ok=True)


def take_screenshot(page, name):
    """截图保存"""
    path = os.path.join(SCREENSHOT_DIR, f"{name}.png")
    page.screenshot(path=path, full_page=False)
    return path


def take_full_screenshot(page, name):
    """全页截图"""
    path = os.path.join(SCREENSHOT_DIR, f"{name}.png")
    page.screenshot(path=path, full_page=True)
    return path


def parse_date_from_time(time_str):
    """从告警时间字符串中提取日期"""
    try:
        time_str = time_str.replace("\n", " ").strip()
        dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        return dt.date()
    except:
        return None


def parse_datetime_from_time(time_str):
    """从告警时间字符串中提取日期时间"""
    try:
        time_str = time_str.replace("\n", " ").strip()
        return datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
    except:
        return None


def calc_time_range(alarm_time_str):
    """计算告警时间前后各1小时的时间范围"""
    dt = parse_datetime_from_time(alarm_time_str)
    if not dt:
        return None, None
    start = dt - timedelta(hours=1)
    end = dt + timedelta(hours=1)
    return start.strftime("%Y-%m-%d %H:%M:%S"), end.strftime("%Y-%m-%d %H:%M:%S")


def main():
    # 交互式获取日期范围
    print("=" * 60)
    print("火灾告警自动化分析")
    print("=" * 60)
    print()
    print("请输入日期范围（格式：YYYY-MM-DD）")
    print("例如：2026-05-19 表示只采集5月19日的告警")
    print("      2026-05-19 2026-05-20 表示采集19日和20日的告警")
    print()

    date_input = input("请输入日期（回车默认今天）: ").strip()

    if not date_input:
        start_date = date.today()
        end_date = date.today()
    else:
        dates = date_input.split()
        if len(dates) == 1:
            try:
                start_date = datetime.strptime(dates[0], "%Y-%m-%d").date()
                end_date = start_date
            except:
                print(f"日期格式错误: {dates[0]}")
                return
        elif len(dates) == 2:
            try:
                start_date = datetime.strptime(dates[0], "%Y-%m-%d").date()
                end_date = datetime.strptime(dates[1], "%Y-%m-%d").date()
            except:
                print("日期格式错误，请使用 YYYY-MM-DD 格式")
                return
        else:
            print("输入格式错误")
            return

    print(f"\n将采集 {start_date} 至 {end_date} 的火灾告警")

    max_count_input = input("请输入最大采集条数（回车默认不限制）: ").strip()
    max_count = int(max_count_input) if max_count_input.isdigit() else 0

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=300)
        context = browser.new_context(
            accept_downloads=True,
            viewport={"width": 1920, "height": 1080},
        )

        # ==================== 步骤1: 监测平台获取火灾告警 ====================
        print("\n" + "=" * 60)
        print("[步骤1] 监测平台 - 获取火灾告警")
        print("=" * 60)

        page1 = context.new_page()
        page1.goto(config.WEBSITE1_URL, wait_until="networkidle")

        # 自动填入账号密码
        print("自动填入账号密码...")
        try:
            page1.wait_for_selector('input[type="password"]', timeout=15000)
            time.sleep(1)
            username_selectors = [
                'input[placeholder*="账号"]',
                'input[placeholder*="用户名"]',
                'input[type="text"]',
            ]
            for sel in username_selectors:
                inputs = page1.locator(sel)
                if inputs.count() > 0:
                    inputs.first.click()
                    inputs.first.fill(config.WEBSITE1_USERNAME)
                    print(f"  用户名已填入: {config.WEBSITE1_USERNAME}")
                    break
            password_input = page1.locator('input[type="password"]')
            if password_input.count() > 0:
                password_input.first.click()
                password_input.first.fill(config.WEBSITE1_PASSWORD)
                print(f"  密码已填入")
        except Exception as e:
            print(f"  自动填入失败: {e}")

        # 等待登录
        print("请手动完成滑块验证并点击登录...")
        for i in range(120):
            time.sleep(1)
            try:
                if page1.locator('text=告警中心').count() > 0:
                    print(f"检测到已登录！({i}秒)")
                    break
            except:
                pass
            if i % 15 == 0 and i > 0:
                print(f"  等待登录中... {i}秒")

        time.sleep(2)

        # 导航到告警管理
        print("\n正在导航到告警管理页面...")
        try:
            page1.click('text=告警中心', timeout=5000)
            time.sleep(1)
            page1.click('text=告警管理', timeout=5000)
            time.sleep(3)
            print("已进入告警管理页面")
        except Exception as e:
            print(f"导航失败: {e}")
            print("请手动进入告警管理页面...")

        # 筛选火灾告警
        print("\n筛选业务类别 = 火灾告警...")
        try:
            page1.click('text=全部类别', timeout=5000)
            time.sleep(1)
            page1.click('text=火灾告警', timeout=5000)
            time.sleep(2)
            print("已选择：火灾告警")
        except Exception as e:
            print(f"自动筛选失败: {e}")
            print("请手动筛选业务类别为'火灾告警'...")

        time.sleep(2)

        # 翻页获取所有火灾告警
        print("\n开始获取火灾告警列表（自动翻页）...")
        alarms = []
        page_num = 1
        stop_processing = False

        while not stop_processing:
            print(f"\n--- 第 {page_num} 页 ---")
            rows = page1.locator('table tbody tr')
            row_count = rows.count()
            print(f"  本页共 {row_count} 条告警")

            if row_count == 0:
                break

            for i in range(row_count):
                try:
                    rows = page1.locator('table tbody tr')
                    row = rows.nth(i)
                    cells = row.locator('td')
                    cell_count = cells.count()

                    if cell_count < 9:
                        continue

                    device_name = cells.nth(1).inner_text().strip()
                    device_group = cells.nth(2).inner_text().strip()
                    business_type = cells.nth(3).inner_text().strip()
                    alarm_category = cells.nth(4).inner_text().strip()
                    alarm_info = cells.nth(5).inner_text().strip()
                    alarm_time = cells.nth(6).inner_text().strip()
                    risk_level = cells.nth(7).inner_text().strip()
                    status = cells.nth(8).inner_text().strip()

                    # 检查日期范围
                    alarm_date = parse_date_from_time(alarm_time)
                    if alarm_date and alarm_date > end_date:
                        continue
                    if alarm_date and alarm_date < start_date:
                        print(f"  [停止] {alarm_date} 早于目标日期")
                        stop_processing = True
                        break

                    print(f"  [{page_num}-{i+1}] {device_name} - {alarm_time}")

                    alarms.append({
                        "device_name": device_name,
                        "device_group": device_group,
                        "business_type": business_type,
                        "alarm_category": alarm_category,
                        "alarm_info": alarm_info,
                        "alarm_time": alarm_time,
                        "risk_level": risk_level,
                        "status": status,
                    })

                except Exception as e:
                    print(f"  [错误] {e}")
                    continue

            if stop_processing:
                break

            # 滚动到底部确保分页按钮可见
            page1.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            time.sleep(1)

            # 翻页
            try:
                current_active = page1.locator('.el-pager .is-active')
                if current_active.count() > 0:
                    current_page_num = int(current_active.inner_text().strip())
                    next_page_num = current_page_num + 1
                    next_page_btn = page1.locator(f'.el-pager li:text-is("{next_page_num}")')
                    if next_page_btn.count() > 0:
                        print(f"\n  翻到第 {next_page_num} 页...")
                        old_first_row = ""
                        try:
                            old_rows = page1.locator("table tbody tr")
                            if old_rows.count() > 0:
                                old_first_row = old_rows.nth(0).inner_text()[:30]
                        except:
                            pass
                        next_page_btn.click()
                        for _ in range(10):
                            time.sleep(1)
                            try:
                                new_rows = page1.locator("table tbody tr")
                                if new_rows.count() > 0:
                                    new_first_row = new_rows.nth(0).inner_text()[:30]
                                    if new_first_row != old_first_row:
                                        break
                            except:
                                pass
                        page_num = next_page_num
                    else:
                        print("\n  已经是最后一页")
                        break
                else:
                    break
            except:
                break

        print(f"\n共获取 {len(alarms)} 条火灾告警")

        if not alarms:
            print("未获取到火灾告警，流程结束")
            browser.close()
            return

        # ==================== 步骤2-4: 逐条处理告警 ====================
        results = []

        for idx, alarm in enumerate(alarms):
            print(f"\n{'=' * 60}")
            print(f"[处理告警 {idx+1}/{len(alarms)}] {alarm['device_name']} - {alarm['alarm_time']}")
            print(f"{'=' * 60}")

            device_name = alarm["device_name"]
            alarm_time = alarm["alarm_time"]
            alarm_dt = parse_datetime_from_time(alarm_time)
            alarm_date = alarm_dt.date() if alarm_dt else start_date

            # 创建日期文件夹
            date_folder = os.path.join(BASE_DIR, str(alarm_date))
            os.makedirs(date_folder, exist_ok=True)

            # ==================== 步骤2: 物联中台导出数据 ====================
            print("\n[步骤2] 物联中台 - 导出数据")
            excel_path = None

            try:
                page2 = context.new_page()
                page2.goto(config.WEBSITE2_URL, wait_until="networkidle")
                time.sleep(2)

                # 自动登录物联中台
                print("自动登录物联中台...")
                login_success = False
                try:
                    # 尝试多种可能的账号输入框选择器
                    account_selectors = [
                        'input[placeholder*="账号"]',
                        'input[placeholder*="用户名"]',
                        'input[placeholder*="username"]',
                        'input[name="username"]',
                        'input[name="account"]',
                        'input[type="text"]:first-of-type',
                    ]
                    account_input = None
                    for sel in account_selectors:
                        loc = page2.locator(sel)
                        if loc.count() > 0:
                            account_input = loc.first
                            print(f"  找到账号输入框: {sel}")
                            break

                    # 尝试多种可能的密码输入框选择器
                    password_selectors = [
                        'input[placeholder*="密码"]',
                        'input[placeholder*="password"]',
                        'input[name="password"]',
                        'input[type="password"]',
                    ]
                    password_input = None
                    for sel in password_selectors:
                        loc = page2.locator(sel)
                        if loc.count() > 0:
                            password_input = loc.first
                            print(f"  找到密码输入框: {sel}")
                            break

                    if account_input and password_input:
                        account_input.click()
                        account_input.fill(config.WEBSITE2_USERNAME)
                        time.sleep(0.3)
                        password_input.click()
                        password_input.fill(config.WEBSITE2_PASSWORD)
                        time.sleep(0.3)

                        # 尝试多种登录按钮
                        login_selectors = [
                            'button:has-text("登录")',
                            'button:has-text("登 录")',
                            'button:has-text("Login")',
                            'button[type="submit"]',
                            '.login-btn',
                            '.el-button--primary',
                        ]
                        for sel in login_selectors:
                            btn = page2.locator(sel)
                            if btn.count() > 0:
                                btn.first.click()
                                print(f"  点击登录按钮: {sel}")
                                break
                        time.sleep(3)
                        login_success = True
                        print("物联中台登录成功")
                    else:
                        print("未检测到登录页面，可能已登录")

                except Exception as e:
                    print(f"自动登录出错: {e}")

                # 等待登录完成，检测页面就绪
                if not login_success:
                    print("等待页面就绪，请稍候...")
                try:
                    page2.wait_for_load_state("networkidle", timeout=15000)
                except:
                    pass

                # 检测是否在主页（有侧边菜单或内容区域）
                main_indicators = [
                    '.ant-layout-sider',
                    '.ant-menu',
                    '.sidebar',
                    'text=设备监控',
                    'text=日志',
                ]
                page_ready = False
                for indicator in main_indicators:
                    try:
                        if page2.locator(indicator).count() > 0:
                            page_ready = True
                            print(f"  页面就绪 (检测到: {indicator})")
                            break
                    except:
                        pass

                if not page_ready:
                    print("  等待手动操作完成（最多120秒）...")
                    for i in range(120):
                        time.sleep(1)
                        for indicator in main_indicators:
                            try:
                                if page2.locator(indicator).count() > 0:
                                    page_ready = True
                                    break
                            except:
                                pass
                        if page_ready:
                            break

                # 直接导航到设备运行日志页面（利用 hash 路由）
                print("导航到设备运行日志...")
                try:
                    # 先尝试直接跳转到设备日志 URL
                    logs_url = config.WEBSITE2_URL.rstrip('/')
                    if '/#/device-logs/hardware' not in logs_url:
                        logs_url = logs_url.rstrip('/') + '/#/device-logs/hardware'
                    page2.goto(logs_url, wait_until="networkidle")
                    time.sleep(2)
                    print("  已直接跳转到设备运行日志页面")
                except Exception as e:
                    print(f"  直接跳转失败: {e}，尝试菜单导航...")
                    try:
                        page2.click('text=设备监控', timeout=8000)
                        time.sleep(1)
                        page2.click('text=设备运行日志', timeout=8000)
                        time.sleep(2)
                        print("  菜单导航成功")
                    except Exception as e2:
                        print(f"  菜单导航也失败: {e2}")

                # 选择产品：烟感识别（页面使用 Ant Design 组件）
                print("选择产品：烟感识别(v2112)...")
                product_selected = False
                try:
                    # 找到产品 ant-select 的倒三角箭头，点击打开下拉
                    product_select = page2.locator('.ant-select').first
                    arrow = product_select.locator('.ant-select-arrow')
                    if arrow.count() > 0:
                        arrow.first.click(force=True)
                    else:
                        product_select.first.click(force=True)
                    time.sleep(1.5)
                    print(f"  产品下拉框已打开")

                    # 等待 Ant Design 下拉列表出现
                    page2.wait_for_selector('.ant-select-dropdown', timeout=5000)
                    time.sleep(0.5)

                    # 在 Ant Design 下拉列表中找选项
                    product_option = page2.locator('.ant-select-item-option:has-text("烟感识别(v2112)")')
                    if product_option.count() > 0:
                        product_option.first.click(force=True)
                        product_selected = True
                        print("  产品已选择: 烟感识别(v2112)")
                    else:
                        product_option = page2.locator('.ant-select-item-option:has-text("烟感识别")')
                        if product_option.count() > 0:
                            product_option.first.click(force=True)
                            product_selected = True
                            print("  产品已选择: 烟感识别")
                except Exception as e:
                    print(f"  产品选择异常: {e}")

                if not product_selected:
                    print("  自动选择产品失败，请手动选择...")
                    time.sleep(10)
                time.sleep(1)

                # 选择设备（页面使用 Ant Design 虚拟列表，需滚动查找）
                print(f"选择设备：{device_name}...")
                device_selected = False
                try:
                    # 找到第二个 ant-select（设备选择框），点击打开下拉
                    selectors = page2.locator('.ant-select-selector')
                    if selectors.count() >= 2:
                        selectors.nth(1).click(force=True)
                        time.sleep(2)
                        print(f"  设备下拉框已打开")

                        # 找到设备下拉的虚拟列表滚动容器（第二个 rc-virtual-list-holder）
                        holders = page2.locator('.rc-virtual-list-holder')
                        if holders.count() >= 2:
                            device_holder = holders.nth(1)

                            # 滚动查找匹配设备名的选项
                            for scrollAttempt in range(80):
                                options = page2.locator('.ant-select-item-option')
                                for i in range(options.count()):
                                    try:
                                        txt = options.nth(i).inner_text().strip()
                                        if device_name in txt:
                                            options.nth(i).evaluate('el => { el.scrollIntoView(); el.click(); }')
                                            time.sleep(1)
                                            device_selected = True
                                            print(f"  设备已选择: {txt}")
                                            break
                                    except:
                                        continue
                                if device_selected:
                                    break

                                # 向下滚动
                                device_holder.evaluate('el => el.scrollTop += 300')
                                time.sleep(0.5)

                                if scrollAttempt % 10 == 0:
                                    opts = page2.locator('.ant-select-item-option')
                                    if opts.count() > 0:
                                        print(f"  滚动#{scrollAttempt}, 首项={opts.first.inner_text().strip()[:40]}")

                            if not device_selected:
                                print("  未找到匹配的设备")
                        else:
                            print("  未找到虚拟列表容器")
                except Exception as e:
                    print(f"  设备选择异常: {e}")

                if not device_selected:
                    print("  自动选择设备失败，请手动选择...")
                    time.sleep(10)
                time.sleep(1)

                # 设置时间范围（Ant Design 日期范围选择器）
                start_time, end_time = calc_time_range(alarm_time)
                if start_time and end_time:
                    print(f"设置时间范围：{start_time} ~ {end_time}...")
                    time_set = False
                    try:
                        # 第一步：设置开始时间
                        start_input = page2.locator('input[placeholder="开始时间"]')
                        if start_input.count() > 0:
                            start_input.first.click()
                            time.sleep(1)

                            # 在弹窗中找到开始时间输入框并填写
                            range_inputs = page2.locator('.ant-picker-input input')
                            if range_inputs.count() >= 1:
                                range_inputs.nth(0).click()
                                range_inputs.nth(0).fill("")
                                range_inputs.nth(0).type(start_time, delay=30)
                                time.sleep(0.5)

                                # 点击确定
                                confirm_btn = page2.locator('.ant-picker-ok button')
                                if confirm_btn.count() > 0:
                                    confirm_btn.first.click()
                                    time.sleep(1)
                                    print(f"  开始时间已确认: {start_time}")

                        # 第二步：设置结束时间
                        end_input = page2.locator('input[placeholder="结束时间"]')
                        if end_input.count() > 0:
                            end_input.first.click()
                            time.sleep(1)

                            range_inputs = page2.locator('.ant-picker-input input')
                            if range_inputs.count() >= 2:
                                range_inputs.nth(1).click()
                                range_inputs.nth(1).fill("")
                                range_inputs.nth(1).type(end_time, delay=30)
                                time.sleep(0.5)

                                # 点击确定
                                confirm_btn = page2.locator('.ant-picker-ok button')
                                if confirm_btn.count() > 0:
                                    confirm_btn.first.click()
                                    time.sleep(1)
                                    print(f"  结束时间已确认: {end_time}")

                        time_set = True
                    except Exception as e:
                        print(f"  设置时间出错: {e}，请手动设置...")

                        if not time_set:
                            print("  自动设置时间失败，请手动设置...")

                # 勾选UTC时间（点击白色复选框）
                print("勾选UTC时间...")
                try:
                    # Ant Design 的 checkbox
                    utc_checkbox = page2.locator('.ant-checkbox-input')
                    if utc_checkbox.count() > 0:
                        if not utc_checkbox.first.is_checked():
                            utc_checkbox.first.click()
                            time.sleep(0.5)
                            print("  UTC时间已勾选")
                    else:
                        # fallback: 找 UTC时间 文字旁边的 checkbox
                        utc_loc = page2.locator('text=UTC时间')
                        if utc_loc.count() > 0:
                            parent = utc_loc.locator('..')
                            checkbox = parent.locator('input[type="checkbox"]')
                            if checkbox.count() > 0 and not checkbox.is_checked():
                                checkbox.click()
                                time.sleep(0.5)
                                print("  UTC时间已勾选")
                except:
                    pass

                # 点击查询
                print("点击查询...")
                query_clicked = False
                query_selectors = [
                    'button:has-text("查询")',
                    'button:has-text("查 询")',
                    'text=查询',
                ]
                for sel in query_selectors:
                    try:
                        btn = page2.locator(sel)
                        if btn.count() > 0:
                            btn.first.click()
                            query_clicked = True
                            print("  查询已点击")
                            break
                    except:
                        continue
                if not query_clicked:
                    print("  点击查询失败，请手动查询...")
                time.sleep(5)

                # 点击导出数据
                print("点击导出数据...")
                export_selectors = [
                    'button:has-text("导出数据")',
                    'button:has-text("导出")',
                    'text=导出数据',
                    'text=导出',
                ]
                exported = False
                for sel in export_selectors:
                    try:
                        btn = page2.locator(sel)
                        if btn.count() > 0:
                            with page2.expect_download(timeout=30000) as download_info:
                                btn.first.click()
                            download = download_info.value

                            # 保存文件
                            safe_device_name = device_name.replace("/", "-").replace("\\", "-")
                            safe_time = alarm_time.replace(":", "-").replace(" ", "_")
                            filename = f"{safe_device_name}_{safe_time}.xlsx"
                            excel_path = os.path.join(date_folder, filename)
                            download.save_as(excel_path)
                            print(f"  数据已导出: {excel_path}")
                            exported = True
                            break
                    except:
                        continue
                if not exported:
                    print(f"  导出失败，请手动导出...")

                page2.close()

            except Exception as e:
                print(f"  物联中台操作失败: {e}")

            # ==================== 步骤3: 烟感测试网站 ====================
            print("\n[步骤3] 烟感测试网站 - 分析")
            smoke_screenshot = ""

            if excel_path and os.path.exists(excel_path):
                try:
                    page3 = context.new_page()
                    page3.goto(config.WEBSITE3_URL, wait_until="networkidle")
                    time.sleep(2)

                    # 上传Excel
                    print("上传Excel...")
                    file_input = page3.locator('input[type="file"]')
                    if file_input.count() > 0:
                        file_input.set_input_files(excel_path)
                        time.sleep(3)

                        # 点击开始分析
                        print("点击开始分析...")
                        page3.click('text=开始分析', timeout=10000)
                        time.sleep(10)  # 等待分析完成

                        # 截图趋势图（全页截图）
                        smoke_screenshot = os.path.join(SCREENSHOT_DIR, f"smoke_{idx+1}_{safe_device_name}.png")
                        page3.screenshot(path=smoke_screenshot, full_page=True)
                        print(f"  烟感截图已保存: {smoke_screenshot}")
                    else:
                        print("  未找到文件上传控件")

                    page3.close()
                except Exception as e:
                    print(f"  烟感测试失败: {e}")

            # ==================== 步骤4: 可燃物测试网站 ====================
            print("\n[步骤4] 可燃物测试网站 - 分析")
            flammable_screenshot = ""

            if excel_path and os.path.exists(excel_path):
                try:
                    page4 = context.new_page()
                    page4.goto(config.WEBSITE4_URL, wait_until="networkidle")
                    time.sleep(2)

                    # 上传Excel
                    print("上传Excel...")
                    file_input = page4.locator('input[type="file"]')
                    if file_input.count() > 0:
                        file_input.set_input_files(excel_path)
                        time.sleep(3)

                        # 点击开始分析
                        print("点击开始分析...")
                        page4.click('text=开始分析', timeout=10000)
                        time.sleep(10)  # 等待分析完成

                        # 截图趋势图（全页截图）
                        flammable_screenshot = os.path.join(SCREENSHOT_DIR, f"flammable_{idx+1}_{safe_device_name}.png")
                        page4.screenshot(path=flammable_screenshot, full_page=True)
                        print(f"  可燃物截图已保存: {flammable_screenshot}")
                    else:
                        print("  未找到文件上传控件")

                    page4.close()
                except Exception as e:
                    print(f"  可燃物测试失败: {e}")

            # 保存结果
            results.append({
                **alarm,
                "smoke_screenshot": smoke_screenshot,
                "flammable_screenshot": flammable_screenshot,
            })

            # 检查是否达到最大条数
            if max_count > 0 and len(results) >= max_count:
                print(f"\n已达到最大采集条数 {max_count}，停止采集")
                break

        # ==================== 步骤5: 保存Excel ====================
        print(f"\n{'=' * 60}")
        print("[步骤5] 保存Excel")
        print(f"{'=' * 60}")

        save_to_excel(results, start_date, end_date)

        print(f"\n{'=' * 60}")
        print(f"完成！共处理 {len(results)} 条火灾告警")
        print(f"日期范围: {start_date} 至 {end_date}")
        print(f"{'=' * 60}")

        input("\n按回车关闭浏览器...")
        browser.close()


def save_to_excel(results, start_date, end_date):
    """保存结果到Excel"""
    wb = Workbook()
    ws = wb.active
    ws.title = "火灾告警分析"

    # 表头
    headers = [
        "设备名称", "设备分组", "业务类别", "告警分类", "告警信息",
        "告警时间", "风险等级", "处置状态", "烟感趋势图", "可燃物趋势图"
    ]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 设置列宽
    widths = [25, 15, 12, 15, 40, 22, 10, 12, 30, 30]
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w

    # 写入数据
    for row_idx, alarm in enumerate(results, 2):
        ws.cell(row=row_idx, column=1, value=alarm["device_name"])
        ws.cell(row=row_idx, column=2, value=alarm["device_group"])
        ws.cell(row=row_idx, column=3, value=alarm["business_type"])
        ws.cell(row=row_idx, column=4, value=alarm["alarm_category"])
        ws.cell(row=row_idx, column=5, value=alarm["alarm_info"])
        ws.cell(row=row_idx, column=6, value=alarm["alarm_time"])
        ws.cell(row=row_idx, column=7, value=alarm.get("risk_level", ""))
        ws.cell(row=row_idx, column=8, value=alarm.get("status", ""))

        # 嵌入烟感截图
        smoke_path = alarm.get("smoke_screenshot", "")
        if smoke_path and os.path.exists(smoke_path):
            try:
                img = XlImage(smoke_path)
                img.width = 200
                img.height = 150
                ws.add_image(img, f"I{row_idx}")
                ws.row_dimensions[row_idx].height = 120
            except Exception as e:
                ws.cell(row=row_idx, column=9, value=f"截图失败: {e}")
        else:
            ws.cell(row=row_idx, column=9, value="无截图")

        # 嵌入可燃物截图
        flammable_path = alarm.get("flammable_screenshot", "")
        if flammable_path and os.path.exists(flammable_path):
            try:
                img = XlImage(flammable_path)
                img.width = 200
                img.height = 150
                ws.add_image(img, f"J{row_idx}")
            except Exception as e:
                ws.cell(row=row_idx, column=10, value=f"截图失败: {e}")
        else:
            ws.cell(row=row_idx, column=10, value="无截图")

    # 生成文件名
    if start_date == end_date:
        date_str = str(start_date)
    else:
        date_str = f"{start_date}_至_{end_date}"

    excel_path = os.path.join(BASE_DIR, f"火灾告警分析_{date_str}.xlsx")
    for attempt in range(10):
        try:
            wb.save(excel_path)
            print(f"  Excel已保存: {excel_path}")
            return
        except PermissionError:
            excel_path = os.path.join(BASE_DIR, f"火灾告警分析_{date_str}_{attempt+2}.xlsx")
    print(f"  保存失败，请关闭已打开的Excel文件后重试")


if __name__ == "__main__":
    main()
