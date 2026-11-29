# -*- coding: utf-8 -*-
"""全局常量与路径配置。"""

import os

# 项目根目录（audit/ 的上一级）
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# 默认输入：样本凭证目录 + 底稿模板 xlsx
DEFAULT_SAMPLE_DIR = os.path.join(ROOT, "第一条消息资料包", "样本凭证")
DEFAULT_TEMPLATE_PATH = os.path.join(
    ROOT, "第一条消息资料包", "底稿模板_收入凭证检查_2026年1-6月.xlsx"
)

# 输出与格式档案目录
PROFILES_DIR = os.path.join(ROOT, "profiles")
OUTPUT_DIR = os.path.join(ROOT, "output")

# 业务常量（锁定口径）
DEFAULT_TAX_RATE = 0.13          # 默认增值税税率
ROUND_TOLERANCE = 0.1            # 勾稽舍入尾差容差（元）
ROUND_DIGITS = 2                 # 金额逐项保留小数位

# 支持的单据扩展名
SUPPORTED_EXTS = (".pdf", ".docx")
