# -*- coding: utf-8 -*-
"""勾稽计算、差异分级、补录数据加载（阶段二）。

锁定口径：
  - 收入计算精度：逐项收入 = round(项目数量 × 生效含税单价 ÷ (1+税率), 2)，
    合计 = 逐项相加。÷(1+税率) 只出现在收入公式内，单价不做中间取整。
  - 单价一律人工补录（订单/补充协议均为无文字层扫描件）。
  - 生效单价/数量：补充协议 > 订单；变更前单价保留用于「误用旧单价」检查。
  - 差异分级：绝对差异 |计算收入 − 冻结区金额| ≤ 0.1 元视为舍入尾差；
    装箱数量 < 合同数量 → 疑似分批；> 合同数量 → 超发黄色；
    缺签收单 = 红，缺运单 = 黄。
"""

import json
import os
from datetime import datetime

from . import config


# ---------------------------------------------------------------- 补录加载

def load_manual(path):
    """读取人工补录 JSON（键为订单编号），返回 {orderNo: entry}。"""
    if not path or not os.path.isfile(path):
        return {}
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def effective_projects(entry):
    """从补录条目解析生效项目 + 变更前项目 + 是否有补充协议。

    生效 = 补充协议（如存在）> 订单；变更前单价 = 订单原始单价。
    """
    order = entry.get("order") or {}
    order_projects = order.get("projects") or []
    amend = entry.get("amendment")
    has_amend = bool(amend)
    eff = (amend.get("projects") or order_projects) if has_amend else order_projects
    return {
        "eff_projects": eff,
        "old_projects": order_projects,
        "has_amend": has_amend,
        "amend_style": (amend or {}).get("style"),
        "amend_no": (amend or {}).get("no"),
        "tax_rate": float(entry.get("taxRate", config.DEFAULT_TAX_RATE)),
    }


# ---------------------------------------------------------------- 收入计算

def _basis(proj):
    return (proj.get("basis") or "含税").strip()


def compute_income(eff_projects, ship_by_project, tax_rate):
    """逐项计算收入并合计。

    逐项收入 = round(数量 × 单价 ÷ (1+税率), 2)（含税口径）或
               round(数量 × 单价, 2)（不含税口径）。
    返回 (items, total)。
    """
    items = []
    total = 0.0
    for p in eff_projects:
        project = p.get("project")
        unit = float(p.get("unitPrice") or 0)
        basis = _basis(p)
        qty = ship_by_project.get(project)
        if qty is None:
            qty = 0
        if basis == "不含税":
            income = round(qty * unit, config.ROUND_DIGITS)
        else:
            income = round(qty * unit / (1 + tax_rate), config.ROUND_DIGITS)
        items.append({
            "project": project,
            "qty": qty,
            "unitPrice": unit,
            "basis": basis,
            "income": income,
        })
        total += income
    total = round(total, config.ROUND_DIGITS)
    return items, total


# ---------------------------------------------------------------- 差异分级

def grade(income_total, frozen_amount, ship_qty, contract_qty,
          missing_waybill=False, missing_receipt=False):
    """差异分级，返回 (结论文案, 级别)。

    级别：red（红）/ yellow（黄）/ none（正常提示）。
    """
    diff = round(income_total - frozen_amount, config.ROUND_DIGITS)
    adiff = abs(diff)

    # 单据缺失优先
    if missing_receipt:
        return "缺少签收单（收入确认证据不足）", "red"
    if missing_waybill:
        return "缺少运单", "yellow"

    # 数量差异
    if ship_qty is not None and contract_qty is not None:
        if ship_qty > contract_qty:
            return "超发：装箱 %s > 合同 %s" % (ship_qty, contract_qty), "yellow"
        if ship_qty < contract_qty:
            return "疑似分批出货：装箱 %s < 合同 %s" % (ship_qty, contract_qty), "none"

    # 金额差异
    if adiff == 0:
        return "勾稽一致（差异 0.00）", "none"
    if adiff <= config.ROUND_TOLERANCE + 1e-9:
        return "舍入尾差 %.2f 元，可接受" % adiff, "none"
    return "差异 %.2f 元，需核查" % adiff, "yellow"


LEVEL_LABEL = {
    "red": "🔴 红色",
    "yellow": "⚠️ 黄色",
    "none": "✅ 正常",
}


def check_old_price(has_amend, eff_projects, old_projects):
    """「误用旧单价」检查：存在补充协议却仍用变更前单价时给出提示。"""
    if not has_amend:
        return None
    old_by_pj = {p.get("project"): p for p in old_projects}
    for p in eff_projects:
        old = old_by_pj.get(p.get("project"))
        if old is None:
            continue
        if float(old.get("unitPrice") or 0) != float(p.get("unitPrice") or 0):
            continue
        return "警告：项目 %s 使用了修改前单价，应以补充协议为准" % p.get("project")
    return None


# ---------------------------------------------------------------- 同期判定

def same_period(year, month, date_str):
    """判断 date_str（YYYY-MM-DD，取前 10 位）与 (year, month) 是否同年同月。"""
    if date_str is None:
        return None
    try:
        d = datetime.strptime(str(date_str)[:10], "%Y-%m-%d")
    except (ValueError, TypeError):
        return None
    return d.year == year and d.month == month


def _yn(v):
    return {True: "是", False: "否", None: "不适用"}[v]
