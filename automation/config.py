"""自动化配置文件

敏感信息（网站地址、账号、密码）通过环境变量注入，
请复制 .env.example 为 .env 并填写真实值后再运行。

注意：.env 已被 .gitignore 排除，不会提交到版本库。
"""
import os
from pathlib import Path

# ==================== 网站地址 ====================
# 通过环境变量读取，避免在代码中硬编码内部系统地址
WEBSITE1_URL = os.getenv("WEBSITE1_URL", "http://your-internal-host:port/scentvision/#/alarm-center/alarm-management")
WEBSITE2_URL = os.getenv("WEBSITE2_URL", "http://your-internal-host:port/logsplatform/#/device-logs/hardware")
WEBSITE3_URL = os.getenv("WEBSITE3_URL", "http://your-internal-host:port/smoke-excel-analyzer.html")
WEBSITE4_URL = os.getenv("WEBSITE4_URL", "http://your-internal-host:port/flammable-excel-analyzer.html")

# ==================== 登录信息 ====================
WEBSITE1_USERNAME = os.getenv("WEBSITE1_USERNAME", "")
WEBSITE1_PASSWORD = os.getenv("WEBSITE1_PASSWORD", "")

WEBSITE2_USERNAME = os.getenv("WEBSITE2_USERNAME", "")
WEBSITE2_PASSWORD = os.getenv("WEBSITE2_PASSWORD", "")

# ==================== 路径配置 ====================
BASE_DIR = Path(__file__).resolve().parent
DOWNLOAD_DIR = str(BASE_DIR / "downloads")
SCREENSHOT_DIR = str(BASE_DIR / "screenshots")
RESULT_DIR = str(BASE_DIR / "results")

# ==================== 时间范围配置 ====================
# 告警时间前后各取多少分钟的数据
TIME_RANGE_MINUTES = 30
