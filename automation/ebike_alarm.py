"""
电瓶车违停告警自动化脚本
流程：监测平台 → 筛选电瓶车违停 → 点击查看详情 → 截图 → 保存Excel（含嵌入图片）
支持按日期筛选，自动翻页
"""
import os
import sys
import time
from datetime import datetime, date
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
OUTPUT_DIR = str(BASE_DIR / "output" / "电瓶车违停告警")
SCREENSHOT_DIR = os.path.join(OUTPUT_DIR, "screenshots")
os.makedirs(SCREENSHOT_DIR, exist_ok=True)


def take_screenshot(page, name):
    """截图保存"""
    path = os.path.join(SCREENSHOT_DIR, f"{name}.png")
    page.screenshot(path=path, full_page=False)
    return path


def parse_date_from_time(time_str):
    """从告警时间字符串中提取日期"""
    try:
        # 格式: "2026-05-19 15:08:10" 或 "2026-05-19\n15:08:10"
        time_str = time_str.replace("\n", " ").strip()
        dt = datetime.strptime(time_str, "%Y-%m-%d %H:%M:%S")
        return dt.date()
    except:
        return None


def main():
    # 交互式获取日期范围
    print("=" * 60)
    print("电瓶车违停告警采集")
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

    print(f"\n将采集 {start_date} 至 {end_date} 的告警")

    max_count_input = input("请输入最大采集条数（回车默认不限制）: ").strip()
    max_count = int(max_count_input) if max_count_input.isdigit() else 0

    print("=" * 60)
    print("电瓶车违停告警采集")
    print(f"日期范围: {start_date} 至 {end_date}")
    print("=" * 60)
    print()

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, slow_mo=100)
        context = browser.new_context(
            accept_downloads=True,
            viewport={"width": 1920, "height": 1080},
        )
        page = context.new_page()

        # 打开监测平台
        page.goto(config.WEBSITE1_URL, wait_until="networkidle")

        # 自动填入账号密码
        print("自动填入账号密码...")
        try:
            # 等待登录页面加载完成
            page.wait_for_selector('input[type="password"]', timeout=15000)
            time.sleep(1)

            # 填入用户名
            username_selectors = [
                'input[placeholder*="账号"]',
                'input[placeholder*="用户名"]',
                'input[type="text"]',
            ]
            for sel in username_selectors:
                inputs = page.locator(sel)
                if inputs.count() > 0:
                    inputs.first.click()
                    inputs.first.fill(config.WEBSITE1_USERNAME)
                    print(f"  用户名已填入: {config.WEBSITE1_USERNAME}")
                    break

            # 填入密码
            password_input = page.locator('input[type="password"]')
            if password_input.count() > 0:
                password_input.first.click()
                password_input.first.fill(config.WEBSITE1_PASSWORD)
                print(f"  密码已填入")
        except Exception as e:
            print(f"  自动填入失败: {e}")

        # 等待用户登录（最多120秒）
        print("请手动完成滑块验证并点击登录...")
        for i in range(120):
            time.sleep(1)
            try:
                sidebar = page.locator('text=告警中心')
                if sidebar.count() > 0:
                    print(f"检测到已登录！({i}秒)")
                    break
            except:
                pass
            if i % 15 == 0 and i > 0:
                print(f"  等待登录中... {i}秒")

        time.sleep(2)

        # 自动导航到告警管理页面
        print("\n正在导航到告警管理页面...")
        try:
            page.click('text=告警中心', timeout=5000)
            time.sleep(1)
            page.click('text=告警管理', timeout=5000)
            time.sleep(3)
            print("已进入告警管理页面")
        except Exception as e:
            print(f"导航失败: {e}")
            print("请手动进入告警管理页面...")
            # 等待用户手动导航
            for i in range(60):
                time.sleep(1)
                if page.locator('table').count() > 0:
                    break

        # 1. 筛选业务类别 = 电瓶车违停
        print("\n[步骤1] 筛选业务类别 = 电瓶车违停...")
        try:
            page.click('text=全部类别', timeout=5000)
            time.sleep(1)
            page.click('text=电瓶车违停', timeout=5000)
            time.sleep(2)
            print("  已选择：电瓶车违停")
        except Exception as e:
            print(f"  [警告] 自动筛选失败: {e}")
            print("  请手动筛选业务类别为'电瓶车违停'...")
            for i in range(60):
                time.sleep(1)
                rows = page.locator('table tbody tr')
                if rows.count() > 0:
                    break

        time.sleep(2)

        # 2. 翻页处理所有告警
        print("\n[步骤2] 开始处理告警（自动翻页）...")
        alarms_data = []
        page_num = 1
        stop_processing = False

        while not stop_processing:
            print(f"\n--- 第 {page_num} 页 ---")

            # 获取当前页的表格行
            rows = page.locator('table tbody tr')
            row_count = rows.count()
            print(f"  本页共 {row_count} 条告警")

            if row_count == 0:
                print("  本页无数据，停止")
                break

            # 逐条处理（从新到旧，遇到更早日期停止）
            for i in range(row_count):
                try:
                    # 重新获取行（页面可能已刷新）
                    rows = page.locator('table tbody tr')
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

                    # 检查日期是否在目标范围内
                    alarm_date = parse_date_from_time(alarm_time)
                    if alarm_date and alarm_date > end_date:
                        # 晚于结束日期，跳过
                        continue
                    if alarm_date and alarm_date < start_date:
                        # 早于开始日期，停止
                        print(f"  {alarm_date} 早于目标日期，停止采集")
                        stop_processing = True
                        break
                        # 不在目标日期范围内，跳过
                        continue

                    # 告警日期在范围内，处理
                    print(f"  [{page_num}-{i+1}] {device_name} - {alarm_time}")

                    # 点击"查看详情"
                    detail_btn = row.locator('text=查看详情')
                    if detail_btn.count() > 0:
                        # 先关闭可能存在的弹窗
                        try:
                            page.keyboard.press("Escape")
                            page.locator('.el-overlay-dialog').wait_for(state='hidden', timeout=300)
                        except:
                            pass

                        # 点击查看详情
                        try:
                            detail_btn.click(timeout=10000)
                        except:
                            detail_btn.evaluate("el => el.click()")
                        time.sleep(1)

                        # 截图详情弹窗
                        screenshot_name = f"alarm_{page_num}_{i+1}_{device_group}_{alarm_time.replace(':', '-').replace(' ', '_')}"
                        screenshot_path = os.path.join(SCREENSHOT_DIR, f"{screenshot_name}.png")
                        try:
                            page.screenshot(path=screenshot_path, full_page=False)
                        except:
                            pass

                        # 关闭弹窗
                        try:
                            page.keyboard.press("Escape")
                            # 等弹窗消失，最多0.5秒
                            page.locator('.el-overlay-dialog').wait_for(state='hidden', timeout=500)
                        except:
                            pass
                    else:
                        screenshot_path = ""

                    # 保存数据
                    alarms_data.append({
                        "device_name": device_name,
                        "device_group": device_group,
                        "business_type": business_type,
                        "alarm_category": alarm_category,
                        "alarm_info": alarm_info,
                        "alarm_time": alarm_time,
                        "risk_level": risk_level,
                        "status": status,
                        "screenshot": screenshot_path,
                    })

                    # 检查是否达到最大条数
                    if max_count > 0 and len(alarms_data) >= max_count:
                        print(f"\n  已达到最大采集条数 {max_count}，停止采集")
                        stop_processing = True
                        break

                except Exception as e:
                    print(f"  [错误] 处理失败: {e}")
                    continue

            if stop_processing:
                break

            # 滚动到底部确保分页按钮可见
            page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            time.sleep(1)

            # 检查是否有下一页
            try:
                next_btn = page.locator('.el-pager li, [class*="pager"] [class*="page"]').last
                current_active = page.locator('.el-pager .is-active, [class*="pager"] [class*="active"]')

                if current_active.count() > 0:
                    current_page_text = current_active.inner_text().strip()
                    try:
                        current_page_num = int(current_page_text)
                    except:
                        current_page_num = page_num

                    # 点击下一页
                    next_page_num = current_page_num + 1
                    next_page_btn = page.locator(f'.el-pager li:text-is("{next_page_num}")')

                    if next_page_btn.count() > 0:
                        print(f"\n  翻到第 {next_page_num} 页...")
                        # 记录当前第一行，用于检测翻页是否生效
                        old_first_row = ""
                        try:
                            old_rows = page.locator("table tbody tr")
                            if old_rows.count() > 0:
                                old_first_row = old_rows.nth(0).inner_text()[:30]
                        except:
                            pass
                        next_page_btn.click()
                        # 等待表格内容变化
                        for _ in range(10):
                            time.sleep(1)
                            try:
                                new_rows = page.locator("table tbody tr")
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
                    print("\n  未找到分页控件")
                    break
            except Exception as e:
                print(f"\n  翻页失败: {e}")
                break

        # 3. 保存到Excel
        print(f"\n[步骤3] 保存到Excel...")
        save_to_excel(alarms_data, start_date, end_date)

        # 生成文件名
        if start_date == end_date:
            date_str = str(start_date)
        else:
            date_str = f"{start_date}_至_{end_date}"

        print(f"\n{'=' * 60}")
        print(f"完成！共处理 {len(alarms_data)} 条告警")
        print(f"日期范围: {start_date} 至 {end_date}")
        print(f"Excel文件: {os.path.join(OUTPUT_DIR, f'电瓶车违停告警_{date_str}.xlsx')}")
        print(f"截图目录: {SCREENSHOT_DIR}")
        print(f"{'=' * 60}")

        input("\n按回车关闭浏览器...")
        browser.close()


def save_to_excel(alarms_data, start_date, end_date):
    """保存告警数据到Excel，图片直接嵌入单元格"""
    wb = Workbook()
    ws = wb.active
    ws.title = "电瓶车违停告警"

    # 表头（去掉风险等级）
    headers = ["设备名称", "设备分组", "业务类别", "告警分类", "告警信息", "告警时间", "处置状态", "截图"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # 设置列宽
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 15
    ws.column_dimensions["C"].width = 15
    ws.column_dimensions["D"].width = 15
    ws.column_dimensions["E"].width = 40
    ws.column_dimensions["F"].width = 22
    ws.column_dimensions["G"].width = 12
    ws.column_dimensions["H"].width = 30

    # 写入数据
    for row_idx, alarm in enumerate(alarms_data, 2):
        ws.cell(row=row_idx, column=1, value=alarm["device_name"])
        ws.cell(row=row_idx, column=2, value=alarm["device_group"])
        ws.cell(row=row_idx, column=3, value=alarm["business_type"])
        ws.cell(row=row_idx, column=4, value=alarm["alarm_category"])
        ws.cell(row=row_idx, column=5, value=alarm["alarm_info"])
        ws.cell(row=row_idx, column=6, value=alarm["alarm_time"])
        ws.cell(row=row_idx, column=7, value=alarm["status"])

        # 嵌入图片
        screenshot_path = alarm.get("screenshot", "")
        if screenshot_path and os.path.exists(screenshot_path):
            try:
                img = XlImage(screenshot_path)
                img.width = 200
                img.height = 150
                cell_ref = f"H{row_idx}"
                ws.add_image(img, cell_ref)
                ws.row_dimensions[row_idx].height = 120
            except Exception as e:
                ws.cell(row=row_idx, column=8, value=f"截图失败: {e}")
        else:
            ws.cell(row=row_idx, column=8, value="无截图")

    # 生成文件名
    if start_date == end_date:
        date_str = str(start_date)
    else:
        date_str = f"{start_date}_至_{end_date}"

    # 保存（文件被占用时自动加序号）
    excel_path = os.path.join(OUTPUT_DIR, f"电瓶车违停告警_{date_str}.xlsx")
    for attempt in range(10):
        try:
            wb.save(excel_path)
            print(f"  Excel已保存: {excel_path}")
            return
        except PermissionError:
            excel_path = os.path.join(OUTPUT_DIR, f"电瓶车违停告警_{date_str}_{attempt+2}.xlsx")
    print(f"  保存失败，请关闭已打开的Excel文件后重试")


if __name__ == "__main__":
    main()
