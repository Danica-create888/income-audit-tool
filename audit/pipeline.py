# -*- coding: utf-8 -*-
"""统一业务管线：扫描归组 → 装箱单提取 → 补录归并 → 勾稽计算 → 组装 case。

一个 case = 一个订单，汇总冻结区、文件、装箱单、补录、计算与分级结果，
供命令行报告、底稿导出与 streamlit 界面共用。
"""

from . import config, scanner, extract, template, calc, profiles


def _num(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


# ---------------------------------------------------------------- 自动提取（电子版订单/补充协议）

def extract_order_entry(files):
    """对有文字层的订单/补充协议 PDF 尝试自动提取单价，组装成自动补录条目。

    返回形状与人工补录 entry 一致：{taxRate, order, amendment}，或 None。
    只有抽到「项目号 + 单价」才组装；否则返回 None 交人工补录。
    """
    order_projects = None
    order_tax = None
    amendment = None

    for f in files:
        if f["type"] not in ("po", "amendment"):
            continue
        try:
            text, has_text = extract.read_pdf(f["path"])
        except Exception:
            continue
        if not has_text:
            continue
        parsed = extract.parse_order_doc(text)
        if not parsed or not parsed.get("projects"):
            continue
        if f["type"] == "po":
            order_projects = parsed["projects"]
            if parsed.get("taxRate") is not None:
                order_tax = parsed["taxRate"]
        else:  # amendment
            amendment = {
                "style": "text",
                "no": f.get("docNo"),
                "projects": parsed["projects"],
            }

    if not order_projects and not amendment:
        return None
    entry = {}
    if order_projects:
        entry["order"] = {"projects": order_projects}
    if amendment:
        entry["amendment"] = amendment
    if order_tax is not None:
        entry["taxRate"] = order_tax
    return entry or None


# ---------------------------------------------------------------- 合并人工与自动

def _merge_projects(manual_projects, auto_projects):
    """字段级合并项目行：人工填了字段用人工，否则回退自动。"""
    manual_by = {p.get("project"): p for p in manual_projects if p.get("project")}
    auto_by = {p.get("project"): p for p in auto_projects if p.get("project")}
    order = []
    result = []
    for p in list(manual_projects) + list(auto_projects):
        pj = p.get("project")
        if not pj or pj in order:
            continue
        order.append(pj)
        m = manual_by.get(pj) or {}
        a = auto_by.get(pj) or {}
        merged_p = {"project": pj}
        for field in ("qty", "unitPrice", "basis"):
            mv = m.get(field)
            av = a.get(field)
            val = mv if mv not in (None, "") else av
            if val not in (None, ""):
                merged_p[field] = val
        result.append(merged_p)
    return result


def _merge_manual(manual_entry, auto_entry):
    """合并人工与自动补录：人工优先、字段级合并。返回合并后的 entry（可能为空 dict）。

    - 税率：人工优先 → 自动 → 默认。
    - 订单项目：字段级合并（人工单价/数量优先，缺失回退自动）。
    - 补充协议：人工显式写了（含 null 表示「无补充协议」）以人工为准；否则用自动。
    - 运单/邮件/签收单/装箱单地址等纯人工字段：直接保留人工。
    """
    manual = manual_entry or {}
    auto = auto_entry or {}
    merged = {}

    if manual.get("taxRate") not in (None, ""):
        merged["taxRate"] = manual["taxRate"]
    elif auto.get("taxRate") not in (None, ""):
        merged["taxRate"] = auto["taxRate"]

    auto_order = (auto.get("order") or {}).get("projects") or []
    manual_order = (manual.get("order") or {}).get("projects") or []
    order_projects = _merge_projects(manual_order, auto_order)
    if order_projects:
        merged["order"] = {"projects": order_projects}

    if "amendment" in manual:
        merged["amendment"] = manual["amendment"]
    elif "amendment" in auto:
        merged["amendment"] = auto["amendment"]

    for key in ("waybill", "receipt", "mail", "packing"):
        if key in manual and manual[key] is not None:
            merged[key] = manual[key]

    return merged


def has_effective_price(entry):
    """判断 entry 是否拿到生效项目单价（用于决定是否计算收入与分级）。"""
    if not entry:
        return False
    try:
        parsed = calc.effective_projects(entry)
    except Exception:
        return False
    eff = parsed.get("eff_projects") or []
    if not eff:
        return False
    return all(_num(p.get("unitPrice")) is not None for p in eff)


def price_source(manual_entry, auto_entry):
    """单价来源：人工 / 自动 / 待补录。"""
    if has_effective_price(manual_entry):
        return "人工"
    if has_effective_price(auto_entry):
        return "自动"
    return "待补录"


def strip_auto_price(entry, auto_entry):
    """从补录 entry 中移除与自动提取完全一致的单价字段，避免自动值被误存为人工。

    仅处理单价相关字段（taxRate / order.projects / amendment.projects）；
    运单/邮件/签收单/装箱单地址等纯人工字段原样保留。
    """
    if not entry or not auto_entry:
        return entry
    out = dict(entry)

    if "taxRate" in out and "taxRate" in auto_entry:
        try:
            if float(out["taxRate"]) == float(auto_entry["taxRate"]):
                del out["taxRate"]
        except (TypeError, ValueError):
            pass

    for section in ("order", "amendment"):
        if section not in out:
            continue
        section_val = out[section]
        if not isinstance(section_val, dict):
            continue  # amendment=null 显式「无补充协议」，原样保留
        auto_projects = (auto_entry.get(section) or {}).get("projects") or []
        auto_by = {p.get("project"): p for p in auto_projects if p.get("project")}
        kept = []
        for p in section_val.get("projects") or []:
            a = auto_by.get(p.get("project"))
            if a and _proj_eq(p, a):
                continue  # 与自动一致，不落盘
            kept.append(p)
        if kept:
            out[section]["projects"] = kept
        else:
            del out[section]
    return out


def _proj_eq(p, a):
    """项目行是否与自动提取一致（忽略空串与缺失的差异）。"""
    for field in ("qty", "unitPrice", "basis"):
        pv = p.get(field)
        av = a.get(field)
        pv = None if pv in (None, "") else _num(pv) if field != "basis" else str(pv)
        av = None if av in (None, "") else _num(av) if field != "basis" else str(av)
        if pv != av:
            return False
    return True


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

        # 装箱单提取：内置规则优先，抽不全时回退已注册格式档案
        packing = None
        packing_source = ("builtin", None)
        for f in files:
            if f["type"] == "packing":
                try:
                    text, has_text = extract.read_pdf(f["path"])
                    if has_text:
                        packing, packing_source = extract.parse_packing_auto(text)
                except Exception:
                    packing = None
                    packing_source = ("builtin", None)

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

        # 电子版订单/补充协议自动提取 + 人工合并 + 单价来源
        manual_entry = manual.get(order_no)
        auto_entry = extract_order_entry(files)
        entry = _merge_manual(manual_entry, auto_entry) or None
        source = price_source(manual_entry, auto_entry)

        case = {
            "orderNo": order_no,
            "files": files,
            "packing": packing,
            "packing_source": packing_source,
            "presence": presence,
            "frozen": rec,
            "manual": manual_entry,     # 原始人工补录（不含自动）
            "auto": auto_entry,         # 电子版自动提取（无文字层为 None）
            "entry": entry,             # 合并后的生效补录
            "manual_source": source,    # 单价来源：人工 / 自动 / 待补录
            "calc": None,
        }
        _calc(case)

        # 档案提取防错：仅当确实由档案解析且已算出金额差异时记录
        case["profile_expired"] = False
        if packing_source[0] == "profile":
            prov = packing_source[1]
            diff = case["calc"].get("diff")
            if diff is not None:
                expired, _bad = profiles.record_result(
                    prov["company"], prov["docType"],
                    abs(diff) <= config.ROUND_TOLERANCE,
                )
                case["profile_expired"] = expired
        cases.append(case)
    return cases


def _calc(case):
    """在 case 内完成勾稽计算与分级。

    只有拿到生效项目单价（eff 非空）才计算收入与分级，避免只有运单/邮件补录时
    把收入算成 0 产生假差异。
    """
    entry = case["entry"]
    packing = case["packing"]
    rec = case["frozen"]
    files = case["files"]

    # 装箱数量按项目号匹配装箱单明细行
    ship_by_project = {}
    if packing and packing.get("items"):
        for it in packing["items"]:
            ship_by_project[it["project"]] = it["qty"]

    total_ship = packing.get("totalQty") if packing else None

    parsed = None
    eff, old, tax_rate, has_amend = [], [], config.DEFAULT_TAX_RATE, False
    items, total, contract_qty = [], None, None
    if entry and has_effective_price(entry):
        parsed = calc.effective_projects(entry)
        eff = parsed["eff_projects"]
        old = parsed["old_projects"]
        tax_rate = parsed["tax_rate"]
        has_amend = parsed["has_amend"]
        items, total = calc.compute_income(eff, ship_by_project, tax_rate)
        contract_qty = sum(int(p.get("qty") or 0) for p in eff)

    frozen_amt = _num(rec.get("amount")) if rec else None
    year = rec.get("year") if rec else None
    month = rec.get("month") if rec else None

    diff = None
    concl, level = None, "none"
    if frozen_amt is not None and eff:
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
