# -*- coding: utf-8 -*-
"""底稿导出：按模板前 3 行表头列名动态定位，写入待填区 O..BN。

- 冻结区 A..N 只读、不写回。
- 多项目「分号＋换行」并列写同一格；多运单/多邮件同格换行。
- 签收单缺失 → 「是否后附」格填「否」+ 红色填充；运单缺失同理黄色填充。
- 勾稽结论写入「问题」列。
- 冻结窗格 AN4；wb.calculation.fullCalcOnLoad = True；公式保留可点开。
"""

import os
import re

import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string

from . import config

# 字段定义（band, subheader, field_key），顺序与模板列一致
FIELD_DEFS = [
    ("合同", "是否后附该资料", "contract.attached"),
    ("合同", "合同编号", "contract.no"),
    ("合同", "合同对手方", "contract.counterparty"),
    ("补充协议", "是否后附该资料", "amend.attached"),
    ("补充协议", "订单项目", "amend.project"),
    ("补充协议", "订单数量", "amend.qty"),
    ("补充协议", "订单单价", "amend.unitPrice"),
    ("补充协议", "订单总金额", "amend.total"),
    ("补充协议", "备注", "amend.note"),
    ("订单（Purchase Order）", "是否后附该资料", "po.attached"),
    ("订单（Purchase Order）", "订单项目", "po.project"),
    ("订单（Purchase Order）", "订单数量", "po.qty"),
    ("订单（Purchase Order）", "订单单价（不含税）", "po.unitNet"),
    ("订单（Purchase Order）", "订单单价（含税）", "po.unitGross"),
    ("订单（Purchase Order）", "订单总金额（不含税）", "po.totalNet"),
    ("订单（Purchase Order）", "订单总金额（含税）", "po.totalGross"),
    ("订单（Purchase Order）", "备注", "po.note"),
    ("装箱单（Packing List）", "是否后附该资料", "pl.attached"),
    ("装箱单（Packing List）", "装箱单日期与记账日期是否属于同一期间", "pl.periodSame"),
    ("装箱单（Packing List）", "装箱商品数量", "pl.qty"),
    ("装箱单（Packing List）", "按装箱单数量计算的收入金额", "pl.revenue"),
    ("装箱单（Packing List）", "问题", "pl.problem"),
    ("运单详情", "是否后附该资料", "wl.attached"),
    ("运单详情", "签收时间与记账日期是否属于同一期间", "wl.periodSame"),
    ("运单详情", "运单与装箱单收货地址是否一致", "wl.addrSame"),
    ("运单详情", "运单号与装箱单是否一致", "wl.noSame"),
    ("运单详情", "问题", "wl.problem"),
    ("邮件", "是否后附该资料", "mail.attached"),
    ("邮件", "发送邮件/回复邮件", "mail.kind"),
    ("邮件", "发送邮件时间", "mail.sendTime"),
    ("邮件", "收件人", "mail.recipients"),
    ("邮件", "邮件内容的发货订单/上传IP名称是否与凭证后附订单/合同约定交付IP一致", "mail.ipConsistent"),
    ("邮件", "回复邮件时间", "mail.replyTime"),
    ("邮件", "回复邮件发件人", "mail.replySender"),
    ("邮件", "回复内容是否确认已收到", "mail.confirmed"),
    ("邮件", "备注", "mail.note"),
    ("邮件", "是否附物流通知", "mail.logistics"),
    ("IP使用Royalty 结算单", "是否后附该资料", "royalty.attached"),
    ("销货单", "是否后附该资料", "salesSlip.attached"),
    ("销售出库单", "是否后附该资料", "outbound.attached"),
    ("发票", "是否后附该资料", "invoice.attached"),
    ("签收单/验收单", "签收单or验收单", "receipt.type"),
    ("签收单/验收单", "单据是签字/盖章/公章/财务章/合同专用章/部门章/邮件确认", "receipt.stamp"),
    ("签收单/验收单", "签收单/验收单的时间与记账日期是否属于同一期间", "receipt.periodSame"),
    ("签收单/验收单", "验收单/验收单的订单号是否与记账凭证一致", "receipt.orderSame"),
    ("签收单/验收单", "验收单验收IP/项目是否与合同约定一致", "receipt.ipSame"),
    ("签收单/验收单", "签收单/验收单数量", "receipt.qty"),
    ("签收单/验收单", "按签收单/验收单计算的收入金额", "receipt.revenue"),
    ("签收单/验收单", "备注", "receipt.note"),
    ("备注与调整", "备注", "remark.note"),
    ("备注与调整", "是否已提资料清单", "remark.checklist"),
    ("备注与调整", "已提供资料", "remark.provided"),
]

RED_FILL = PatternFill("solid", fgColor="FFC7CE")      # 红（签收单缺失）
YELLOW_FILL = PatternFill("solid", fgColor="FFEB9C")    # 黄（运单缺失）


def _row2_bands(ws):
    """解析第 2 行合并单元格，返回 {col_index: band_text}。"""
    band_by_col = {}
    for mr in ws.merged_cells.ranges:
        if mr.min_row == 2 and mr.max_row == 2:
            v = ws.cell(row=mr.min_row, column=mr.min_col).value
            band = str(v).strip() if v else ""
            for c in range(mr.min_col, mr.max_col + 1):
                band_by_col[c] = band
    return band_by_col


def build_field_map(ws):
    """读取前 3 行表头，返回 {field_key: column_letter}。"""
    band_by_col = _row2_bands(ws)
    start = column_index_from_string("O")
    cols = []
    for c in range(start, ws.max_column + 1):
        letter = get_column_letter(c)
        row1 = ws.cell(row=1, column=c).value
        row3 = ws.cell(row=3, column=c).value
        band = band_by_col.get(c, "")
        sub = str(row3).strip() if row3 else (str(row1).strip() if row1 else "")
        cols.append((letter, band, sub))

    field_map = {}
    used = set()
    for band, sub, fk in FIELD_DEFS:
        for letter, cb, cs in cols:
            if letter in used:
                continue
            if cs == sub and (not band or not cb or cb == band):
                field_map[fk] = letter
                used.add(letter)
                break
    return field_map


def _multi(parts, multi):
    """单项目返回数值，多项目用「分号＋换行」并列写同一格。"""
    parts = [p for p in parts if p not in (None, "")]
    if not parts:
        return None
    if multi:
        return ";\n".join(str(p) for p in parts)
    return parts[0]


def _money(v):
    try:
        return round(float(v), 2)
    except (TypeError, ValueError):
        return None


def _yn(v):
    return {True: "是", False: "否", None: "不适用"}[v]


def _norm_no(s):
    """运单号/承运号归一：去所有空格。"""
    return re.sub(r"\s+", "", str(s or "")).strip()


def _norm_addr(s):
    """地址归一：去空格与国别标识，供比对。"""
    if s is None:
        return ""
    s = re.sub(r"\s+", "", str(s))
    for tok in ("China", "CHINA", "中国"):
        s = s.replace(tok, "")
    return s.strip()


def _cmp_yn(a, b):
    """两边都有值才比对（是/否）；缺一边返回 None（留空待补录）。"""
    if not a or not b:
        return None
    return "是" if a == b else "否"


def _mail_ip_consistent(mail, order_projects):
    """邮件主题里的项目编号 vs 订单/合同项目编号 → 是/否/不适用。"""
    subject = (mail or {}).get("subject") or ""
    projs = re.findall(r"[A-Z]{3}\d{4}", subject or "")
    order_pjs = {str(p.get("project")) for p in order_projects if p.get("project")}
    if not projs:
        return "不适用"
    if order_pjs and all(p in order_pjs for p in projs):
        return "是"
    return "否"


def _problem_text(case):
    """组装「问题」列文案：金额结论; 数量/单据结论。"""
    cal = case["calc"]
    presence = case["presence"]
    parts = []

    # 金额结论
    diff = cal["diff"]
    if diff is not None:
        adiff = abs(diff)
        if adiff == 0:
            parts.append("金额勾稽一致(差异 0.00)")
        elif adiff <= config.ROUND_TOLERANCE + 1e-9:
            parts.append("金额舍入尾差 %.2f 元，可接受" % adiff)
        else:
            parts.append("金额差异 %.2f 元，需核查" % adiff)

    # 单据缺失
    if not presence["receipt"]:
        parts.append("缺少签收单（收入确认证据不足）")
    elif not presence["waybill"]:
        parts.append("缺少运单")

    # 数量差异
    ship = cal["ship_qty"]
    cq = cal["contract_qty"]
    if ship is not None and cq is not None:
        if ship > cq:
            parts.append("超发：装箱 %s > 合同 %s" % (ship, cq))
        elif ship < cq:
            parts.append("疑似分批出货：装箱 %s < 合同 %s" % (ship, cq))

    return ";".join(parts)


def _case_values(case):
    """把一个 case 组装成 {field_key: value}。"""
    presence = case["presence"]
    calc = case["calc"]
    packing = case["packing"]
    entry = case.get("entry") or {}
    tax_rate = calc["tax_rate"]
    div = 1 + tax_rate
    eff = calc["eff_projects"]

    multi = len(eff) > 1
    vals = {}

    # 合同（本期样本均为「订单」形态，无独立委托生产合同）
    vals["contract.attached"] = "否"
    # 合同编号：优先文件名「订单/合同单号」（如 XHW-PO-2026-xxxx）；
    # 取不到再回退装箱单 SALES CONTRACT NO；仍为空留空不猜
    contract_no = None
    for f in case.get("files") or []:
        if f.get("type") == "po" and f.get("docNo"):
            contract_no = f["docNo"]
            break
    if not contract_no:
        contract_no = packing.get("contractNo") if packing else None
    vals["contract.no"] = contract_no or ""
    # 合同对手方：冻结区「客户名称」列同行的值（只读冻结区）
    vals["contract.counterparty"] = (case.get("frozen") or {}).get("customer") or ""

    # 补充协议
    has_amend = presence["amendment"]
    vals["amend.attached"] = _yn(has_amend)
    if has_amend:
        amend_projects = calc["eff_projects"]  # 生效=补充协议
        vals["amend.project"] = _multi([p.get("project") for p in amend_projects], multi)
        vals["amend.qty"] = _multi([p.get("qty") for p in amend_projects], multi)
        vals["amend.unitPrice"] = _multi(
            [float(p.get("unitPrice") or 0) / div for p in amend_projects], multi)
        vals["amend.total"] = _multi(
            [_money(int(p.get("qty") or 0) * float(p.get("unitPrice") or 0) / div)
             for p in amend_projects], multi)
        # 备注注明原文含税
        gross_txt = "; ".join("%s" % p.get("unitPrice") for p in amend_projects)
        vals["amend.note"] = "原文含税单价 %s" % gross_txt

    # 订单
    order_projects = entry.get("order", {}).get("projects") or []
    vals["po.attached"] = _yn(presence["po"])
    vals["po.project"] = _multi([p.get("project") for p in order_projects], multi)
    vals["po.qty"] = _multi([p.get("qty") for p in order_projects], multi)
    vals["po.unitGross"] = _multi([p.get("unitPrice") for p in order_projects], multi)
    vals["po.totalGross"] = _multi(
        [_money(int(p.get("qty") or 0) * float(p.get("unitPrice") or 0))
         for p in order_projects], multi)
    # 多项目：订单不含税单价/总金额直接写折算值（单项目用公式）
    if multi:
        vals["po.unitNet"] = _multi(
            [_money(float(p.get("unitPrice") or 0) / div) for p in order_projects], multi)
        vals["po.totalNet"] = _multi(
            [_money(int(p.get("qty") or 0) * float(p.get("unitPrice") or 0) / div)
             for p in order_projects], multi)

    # 装箱单
    vals["pl.attached"] = _yn(presence["packing"])
    if packing:
        period = (calc["period"] or {}).get("pl")
        vals["pl.periodSame"] = _yn(period)
        vals["pl.qty"] = packing.get("totalQty")
    vals["pl.problem"] = _problem_text(case)

    # 运单
    waybill = entry.get("waybill") or {}
    vals["wl.attached"] = _yn(presence["waybill"])
    if presence["waybill"]:
        period = (calc["period"] or {}).get("waybill")
        vals["wl.periodSame"] = _yn(period)
        # 运单号比对：运单号 vs 装箱单 shipVia（去空格）
        wb_no = _norm_no(waybill.get("no"))
        ship_via = _norm_no(packing.get("shipVia")) if packing else ""
        vals["wl.noSame"] = _cmp_yn(wb_no, ship_via)
        # 地址比对：运单收方地址 vs 装箱单 SHIP TO（无文字层则取人工补录装箱单地址）
        wb_addr = _norm_addr(waybill.get("address"))
        ship_to = _norm_addr((packing or {}).get("shipTo")
                             or (entry.get("packing") or {}).get("address"))
        vals["wl.addrSame"] = _cmp_yn(wb_addr, ship_to)
    else:
        vals["wl.problem"] = "缺少运单"
        vals["wl.addrSame"] = "不适用"
        vals["wl.noSame"] = "不适用"

    # 邮件（截图，人工补录，导出全字段）
    mail = entry.get("mail") or {}
    vals["mail.attached"] = _yn(presence["email"])
    if presence["email"]:
        vals["mail.kind"] = mail.get("kind") or "发送邮件/回复邮件"
        vals["mail.sendTime"] = mail.get("sendTime") or "不适用"
        vals["mail.recipients"] = mail.get("recipients") or "不适用"
        vals["mail.ipConsistent"] = _mail_ip_consistent(mail, order_projects)
        vals["mail.replyTime"] = mail.get("replyTime") or "不适用"
        vals["mail.replySender"] = mail.get("replySender") or "不适用"
        vals["mail.confirmed"] = mail.get("confirmed") or "不适用"
        vals["mail.note"] = mail.get("note") or "不适用"
        vals["mail.logistics"] = mail.get("logistics") or "不适用"
    else:
        for fk in ("mail.kind", "mail.sendTime", "mail.recipients",
                   "mail.ipConsistent", "mail.replyTime", "mail.replySender",
                   "mail.confirmed", "mail.note", "mail.logistics"):
            vals[fk] = "不适用"

    # 其它单据存在性
    vals["royalty.attached"] = "不适用"
    vals["salesSlip.attached"] = _yn(presence["salesSlip"])
    vals["outbound.attached"] = _yn(presence["outbound"])
    vals["invoice.attached"] = _yn(presence["invoice"])

    # 签收单
    if presence["receipt"]:
        vals["receipt.type"] = "签收单"
        period = (calc["period"] or {}).get("receipt")
        vals["receipt.periodSame"] = _yn(period)
        rc = entry.get("receipt") or {}
        vals["receipt.qty"] = rc.get("qty") or (packing.get("totalQty") if packing else "")
    else:
        vals["receipt.type"] = "否"          # 缺失 → 红色填充
        vals["receipt.note"] = "缺少签收单"

    # 备注与调整（跨期留痕 + 误用旧单价）
    notes = []
    if calc["period"]:
        for label, ok in (("装箱单", calc["period"]["pl"]),
                          ("运单", calc["period"]["waybill"]),
                          ("签收单", calc["period"]["receipt"])):
            if ok is False:
                notes.append("%s日期与记账期间不一致" % label)
    if calc.get("old_price_warn"):
        notes.append(calc["old_price_warn"])
    vals["remark.note"] = "；".join(notes)

    return vals


def export_ledger(template_path, cases, out_path):
    """导出底稿。返回 (out_path, field_map, warnings)。"""
    wb = openpyxl.load_workbook(template_path, data_only=False)
    ws = wb[wb.sheetnames[0]]
    field_map = build_field_map(ws)

    # 冻结区订单号列（K），用于把 case 定位到正确行
    order_col = None
    for c in range(1, 15):
        if str(ws.cell(row=1, column=c).value or "").strip() == "订单号（摘要中有）":
            order_col = c
            break
    if order_col is None:
        order_col = 11  # 兜底 K

    # 建立订单号 → 行号
    row_by_order = {}
    for r in range(4, ws.max_row + 1):
        v = ws.cell(row=r, column=order_col).value
        if v:
            row_by_order[str(v).strip()] = r

    warnings = []
    for case in cases:
        order_no = case["orderNo"]
        r = row_by_order.get(order_no)
        if r is None:
            warnings.append("订单 %s 未在冻结区找到对应行" % order_no)
            continue
        vals = _case_values(case)
        multi = len(case["calc"]["eff_projects"]) > 1
        tax_rate = case["calc"]["tax_rate"]

        # 写入文本/数值
        for fk, letter in field_map.items():
            if fk not in vals:
                continue
            cell = ws["%s%d" % (letter, r)]
            v = vals[fk]
            if v is not None and v != "":
                cell.value = v

        # 公式：订单单价（不含税）= 含税 ÷ (1+税率)；仅单项目（多项目为分号换行文本）
        po_net = field_map.get("po.unitNet")
        po_gross = field_map.get("po.unitGross")
        if po_net and po_gross and not multi:
            ws["%s%d" % (po_net, r)] = "=%s%d/%s" % (po_gross, r, _div(tax_rate))
        po_total_net = field_map.get("po.totalNet")
        po_total_gross = field_map.get("po.totalGross")
        if po_total_net and po_total_gross and not multi:
            ws["%s%d" % (po_total_net, r)] = "=%s%d/%s" % (po_total_gross, r, _div(tax_rate))

        # 收入金额 = 装箱数量 × 不含税单价（单项目）；多项目写计算值
        # 单价优先级：补充协议 > 订单 —— 有补充协议时必须用补充协议生效不含税单价，
        # 禁止误用订单旧单价（AA 列）
        pl_rev = field_map.get("pl.revenue")
        pl_qty = field_map.get("pl.qty")
        if pl_rev and pl_qty:
            if multi:
                ws["%s%d" % (pl_rev, r)] = case["calc"]["income_total"]
            else:
                if case["presence"]["amendment"]:
                    price_letter = field_map.get("amend.unitPrice") or po_net
                else:
                    price_letter = po_net
                if price_letter:
                    ws["%s%d" % (pl_rev, r)] = "=%s%d*%s%d" % (pl_qty, r, price_letter, r)

        # 签收单缺失 → 红；运单缺失 → 黄
        if not case["presence"]["receipt"] and field_map.get("receipt.type"):
            ws["%s%d" % (field_map["receipt.type"], r)].fill = RED_FILL
        if not case["presence"]["waybill"] and field_map.get("wl.attached"):
            ws["%s%d" % (field_map["wl.attached"], r)].fill = YELLOW_FILL

    # 金额列数字格式
    for fk in ("amend.unitPrice", "amend.total", "po.unitNet", "po.unitGross",
               "po.totalNet", "po.totalGross", "pl.revenue", "receipt.revenue"):
        letter = field_map.get(fk)
        if not letter:
            continue
        for r in range(4, ws.max_row + 1):
            cell = ws["%s%d" % (letter, r)]
            cell.number_format = "#,##0.00"

    ws.freeze_panes = "AN4"
    try:
        wb.calculation.fullCalcOnLoad = True
    except Exception:
        pass

    os.makedirs(os.path.dirname(out_path) or ".", exist_ok=True)
    wb.save(out_path)
    return out_path, field_map, warnings


def _div(tax_rate):
    """公式里的除数：0.13 → 1.13。"""
    return ("%g" % (1 + tax_rate))
