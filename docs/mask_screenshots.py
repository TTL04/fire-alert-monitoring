# -*- coding: utf-8 -*-
"""
对作品展示截图做脱敏打码（基于人工标定的精确坐标）。
处理对象：
1. 顶部标题栏（平台名 + logo）
2. 左侧导航栏（菜单文字）
3. 弹窗内的真实小区名「XX小区-XX幢XX单元」与楼栋号「XX幢XX单元」
用法：python mask_screenshots.py
"""
import os
from PIL import Image, ImageFilter

SRC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "screenshots")
TARGETS = ["demo_alarm_detail.png", "demo_alarm_list.png"]

# 相对 1920x1080 的模糊矩形 (x0, y0, x1, y1)
BLUR_BOXES = [
    # 顶部标题栏 + 左侧 logo（整条，含平台名称）
    (0, 0, 1920, 66),
    # 左侧导航栏（菜单 + logo）
    (0, 66, 232, 1080),
    # 弹窗视频画面左上角「XX小区-XX幢XX单元」标签
    (480, 145, 660, 185),
    # 弹窗「当前查看告警」区的小区名标题
    (480, 668, 680, 712),
    # 视频画面右下角「XX幢XX单元」水印
    (1120, 528, 1245, 570),
    # 弹窗内视频顶部红色提示条上方区域（可能含楼栋信息，保守覆盖）
    (480, 130, 900, 150),
    # 背景告警列表的「点位名称」列（导航栏右侧、弹窗左侧露出的小区名/楼栋号）
    (232, 66, 445, 1080),
]


def mask(name):
    p = os.path.join(SRC, name)
    if not os.path.exists(p):
        print(f"跳过: {name}")
        return
    img = Image.open(p).convert("RGB")
    for (x0, y0, x1, y1) in BLUR_BOXES:
        region = img.crop((x0, y0, x1, y1)).filter(ImageFilter.GaussianBlur(22))
        img.paste(region, (x0, y0))
    img.save(p)
    print(f"已打码: {name}")


if __name__ == "__main__":
    for t in TARGETS:
        mask(t)
    print("完成。")
