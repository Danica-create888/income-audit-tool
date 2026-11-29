# -*- coding: utf-8 -*-
"""统一业务管线：扫描归组 → 装箱单提取 → 补录归并 → 勾稽计算 → 组装 case。

一个 case = 一个订单，汇总冻结区、文件、装箱单、补录、计算与分级结果，
供命令行报告、底稿导出与 streamlit 界面共用。
"""

from . import config, scanner, extract, template, calc


def _num(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def build_cases(sample_dir, template_path, manual=None):
    """扫描并处理全部订单，返回 case 列表。

    manual：人工补录字典 {orderNo: entry}（可为 None）。
    """
    manual = manual or {}
    tpl = template.read_template(template_path)
    records = {r["orderNo"]: r for r in tpl["records"]}

    items = scanner.scan_dir(sample_dir)
    groups = scanner.group_files(items)

    cases = []
    for g in sorted(groups, key=lambda x: x["orderNo"] or ""):
        order_no = g["orderNo"]
        files = g["files"]
        rec = records.get(order_no)

        # 装箱单提取
        packing = None
        for f in files:
            if f["type"] == "packing":
                try:
                    text, has_text = extract.read_pdf(f["path"])
                    if has_text:
                        packing = extract.parse_packing(text)
                except Exception:
                    packing = None

        # 单据存在性
        types = {f["type"] for f in files}
        presence = {
            "po": "po" in types,
            "amendment": "amendment" in types,
            "packing": "packing" in types,
            "waybill": "waybill" in types,
            "email": "email" in types,
            "receipt": "receipt" in types,
            "salesSlip": "salesSlip" in types,
            "outbound": "outbound" in types,
            "invoice": "invoice" in types,
        }

        case = {
            "orderNo": order_no,
            "files": files,
            "packing": packing,
            "presence": presence,
            "frozen": rec,
            "manual": manual.get(order_no),
            "calc": None,
        }
        _calc(case)
        cases.append(case)
    return cases


def _calc(case):
    """在 case 内完成勾稽计算与分级。"""
    entry = case["manual"]
    packing = case["packing"]
    rec = case["frozen"]
    files = case["files"]

    # 装箱数量按项目号匹配装箱单明细行
    ship_by_project = {}
    if packing and packing.get("items"):
        for it in packing["items"]:
            ship_by_project[it["project"]] = it["qty"]

    total_ship = packing.get("totalQty") if packing else None

    if entry:
        parsed = calc.effective_projects(entry)
        eff = parsed["eff_projects"]
        old = parsed["old_projects"]
        tax_rate = parsed["tax_rate"]
        has_amend = parsed["has_amend"]
        items, total = calc.compute_income(eff, ship_by_project, tax_rate)
        contract_qty = sum(int(p.get("qty") or 0) for p in eff)
    else:
        parsed = None
        eff, old, tax_rate, has_amend = [], [], config.DEFAULT_TAX_RATE, False
        items, total, contract_qty = [], None, None

    frozen_amt = _num(rec.get("amount")) if rec else None
    year = rec.get("year") if rec else None
    month = rec.get("month") if rec else None

    diff = None
    concl, level = None, "none"
    if frozen_amt is not None and entry:
        diff = round(total - frozen_amt, 2)
        concl, level = calc.grade(
            total, frozen_amt, total_ship, contract_qty,
            missing_waybill=not case["presence"]["waybill"],
            missing_receipt=not case["presence"]["receipt"],
        )

    # 同期判定
    period = None
    if year is not None and month is not None:
        wb = (entry or {}).get("waybill") or {}
        rc = (entry or {}).get("receipt") or {}
        period = {
            "pl": calc.same_period(year, month, packing.get("date")) if packing else None,
            "waybill": calc.same_period(year, month, wb.get("signDate")) if wb else None,
            "receipt": calc.same_period(year, month, rc.get("date")) if rc else None,
        }

    old_warn = calc.check_old_price(has_amend, eff, old) if parsed else None

    case["calc"] = {
        "eff_projects": eff,
        "old_projects": old,
        "tax_rate": tax_rate,
        "has_amend": has_amend,
        "amend_style": parsed["amend_style"] if parsed else None,
        "amend_no": parsed["amend_no"] if parsed else None,
        "items": items,
        "income_total": total,
        "contract_qty": contract_qty,
        "ship_qty": total_ship,
        "ship_by_project": ship_by_project,
        "frozen_amount": frozen_amt,
        "diff": diff,
        "conclusion": concl,
        "level": level,
        "period": period,
        "old_price_warn": old_warn,
    }
