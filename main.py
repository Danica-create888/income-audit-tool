# -*- coding: utf-8 -*-
"""收入凭证自动勾稽工具 —— 命令行入口。

用法：
    python main.py [样本目录] [底稿模板路径] [人工补录JSON]

无补录 JSON 时执行阶段一（扫描归组 + 装箱单提取）；
提供补录 JSON 时追加阶段二（订单/补充协议归并 + 勾稽计算 + 差异分级）。
"""

import os
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

from audit import config, scanner, extract, template, calc  # noqa: E402


def _num(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def main():
    sample_dir = sys.argv[1] if len(sys.argv) > 1 else config.DEFAULT_SAMPLE_DIR
    tmpl_path = sys.argv[2] if len(sys.argv) > 2 else config.DEFAULT_TEMPLATE_PATH
    manual_path = sys.argv[3] if len(sys.argv) > 3 else None

    lines = []
    def emit(s=""):
        print(s)
        lines.append(s)

    emit("=" * 72)
    emit("收入凭证自动勾稽工具 · 阶段一（扫描归组 + 装箱单提取）"
         + (" + 阶段二（勾稽计算 + 差异分级）" if manual_path else ""))
    emit("=" * 72)

    # 1. 读模板冻结区
    tpl = template.read_template(tmpl_path)
    records = tpl["records"]
    by_order = {r["orderNo"]: r for r in records}
    emit("")
    emit("[模板] %s" % tmpl_path)
    emit("  冻结区记录数：%d 条" % len(records))

    # 2. 扫描归组
    items = scanner.scan_dir(sample_dir)
    groups = scanner.group_files(items)
    emit("")
    emit("[扫描] %s" % sample_dir)
    emit("  共发现文件：%d 个，归组：%d 组" % (len(items), len(groups)))

    # 3. 补录数据（阶段二）
    manual = calc.load_manual(manual_path) if manual_path else {}
    if manual_path:
        emit("")
        emit("[补录] %s　（%d 笔人工补录）" % (manual_path, len(manual)))

    # 4. 逐组处理
    for g in sorted(groups, key=lambda x: x["orderNo"] or ""):
        files = g["files"]
        emit("")
        emit("-" * 72)
        emit("订单编号：%s　（文件 %d 个）" % (g["orderNo"], len(files)))
        for f in sorted(files, key=lambda x: x["file"]):
            emit("  [%-4s] %s" % (f["typeName"], f["file"]))

        rec = by_order.get(g["orderNo"])
        if rec:
            amt = _num(rec.get("amount"))
            emit("  冻结区：客户=%s  记账期间=%s年%s月  账面金额=%s" % (
                rec.get("customer"), rec.get("year"), rec.get("month"),
                ("%.2f" % amt) if amt is not None else "（空）"))
        else:
            emit("  冻结区：未找到匹配记录")

        # 装箱单提取
        pl = _extract_packing(files, emit)

        # 阶段二：有补录数据才计算
        if manual and g["orderNo"] in manual:
            _report_stage2(g["orderNo"], files, rec, pl, manual[g["orderNo"]], emit)

    emit("")
    emit("完成。")

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    report = os.path.join(config.OUTPUT_DIR, "阶段一二_报告.txt")
    with open(report, "w", encoding="utf-8") as fp:
        fp.write("\n".join(lines) + "\n")
    emit("[报告已写入] %s" % report)


def _extract_packing(files, emit):
    """提取装箱单字段，返回 {orderNo, plNo, date, totalQty, shipVia, items}。"""
    pl_files = [f for f in files if f["type"] == "packing"]
    pl = None
    for f in pl_files:
        try:
            text, has_text = extract.read_pdf(f["path"])
            if not has_text:
                emit("  [装箱单] %s：无文字层（需人工补录）" % f["file"])
                continue
            d = extract.parse_packing(text)
            emit("  [装箱单] %s" % f["file"])
            emit("    CTM ORDER NO. = %s" % d["orderNo"])
            emit("    P/L NO. = %s　DATE = %s" % (d["plNo"], d["date"]))
            emit("    TOTAL QUANTITY = %s　SHIP VIA = %s" % (d["totalQty"], d["shipVia"]))
            if d["items"]:
                emit("    明细行（项目号 → 数量）：")
                for it in d["items"]:
                    emit("      - %s → %s 件" % (it["project"], it["qty"]))
            pl = d
        except Exception as e:  # noqa: BLE001
            emit("  [装箱单] %s：提取失败 %s" % (f["file"], e))
    return pl


def _report_stage2(order_no, files, rec, pl, entry, emit):
    """打印阶段二：生效单价及来源、逐项收入、合计、冻结区金额、差异、分级。"""
    parsed = calc.effective_projects(entry)
    eff = parsed["eff_projects"]
    old = parsed["old_projects"]
    tax_rate = parsed["tax_rate"]

    # 装箱数量：按项目号匹配装箱单明细行
    ship_by_project = {}
    if pl and pl.get("items"):
        for it in pl["items"]:
            ship_by_project[it["project"]] = it["qty"]
    total_ship = pl.get("totalQty") if pl else None
    contract_qty = sum(int(p.get("qty") or 0) for p in eff)

    # 冻结区
    frozen_amt = _num(rec.get("amount")) if rec else None
    year = rec.get("year") if rec else None
    month = rec.get("month") if rec else None

    emit("")
    emit("  【阶段二 · 勾稽计算】")

    # 生效单价及来源
    emit("  生效单价及来源（人工补录）：")
    for p in eff:
        src = "补充协议(%s)" % parsed["amend_style"] if parsed["has_amend"] else "订单"
        tail = ""
        if parsed["has_amend"]:
            oldp = next((o for o in old if o.get("project") == p.get("project")), None)
            if oldp:
                tail = "，变更前 %s" % oldp.get("unitPrice")
        emit("    - %s：%s 单价 %s [来源：%s%s]" % (
            p.get("project"), p.get("basis"), p.get("unitPrice"), src, tail))

    # 逐项收入 + 合计
    items, total = calc.compute_income(eff, ship_by_project, tax_rate)
    emit("  逐项计算收入（数量 × 含税单价 ÷ %.2f）：" % (1 + tax_rate))
    for it in items:
        if it["basis"] == "不含税":
            emit("    - %s：%s × %s = %.2f" % (it["project"], it["qty"], it["unitPrice"], it["income"]))
        else:
            emit("    - %s：%s × %s ÷ %.2f = %.2f" % (
                it["project"], it["qty"], it["unitPrice"], 1 + tax_rate, it["income"]))
    emit("  合计收入：%.2f" % total)

    # 冻结区金额 + 差异 + 分级
    if frozen_amt is not None:
        diff = round(total - frozen_amt, 2)
        emit("  冻结区金额：%.2f" % frozen_amt)
        emit("  绝对差异：%.2f" % abs(diff))
    else:
        emit("  冻结区金额：（无）")

    # 单据存在性
    types = {f["type"] for f in files}
    missing_waybill = "waybill" not in types
    missing_receipt = "receipt" not in types

    if frozen_amt is not None:
        concl, level = calc.grade(total, frozen_amt, total_ship, contract_qty,
                                  missing_waybill, missing_receipt)
        emit("  分级结论：%s　→ %s" % (concl, calc.LEVEL_LABEL[level]))
    else:
        emit("  分级结论：（冻结区金额缺失，无法比对）")

    # 误用旧单价检查
    old_warn = calc.check_old_price(parsed["has_amend"], eff, old)
    if old_warn:
        emit("  [误用旧单价] %s" % old_warn)

    # 同期判定（跨期）
    if year is not None and month is not None:
        pl_same = calc.same_period(year, month, pl.get("date")) if pl else None
        wb = entry.get("waybill") or {}
        wb_same = calc.same_period(year, month, wb.get("signDate")) if wb else None
        rc = entry.get("receipt") or {}
        rc_same = calc.same_period(year, month, rc.get("date")) if rc else None
        emit("  同期判定（与记账 %s年%s月）：装箱单=%s　运单=%s　签收单=%s" % (
            year, month, calc._yn(pl_same), calc._yn(wb_same), calc._yn(rc_same)))
        if pl_same is False or wb_same is False or rc_same is False:
            emit("  [跨期提示] 单据日期与记账期间不一致，需人工复核")


if __name__ == "__main__":
    main()
