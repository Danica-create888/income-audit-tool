# -*- coding: utf-8 -*-
"""底稿导出 + 验收自查（阶段三）。

用法：
    python export.py [样本目录] [底稿模板] [补录JSON] [导出xlsx]

导出后自动逐列自查（对照《底稿模板_列结构说明.md》），打印对齐结果。
"""

import os
import sys

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:  # noqa: BLE001
    pass

import openpyxl
from openpyxl.utils import get_column_letter

from audit import config, pipeline, writer, calc


def _num(v):
    try:
        return float(str(v).replace(",", ""))
    except (TypeError, ValueError):
        return None


def main():
    sample_dir = sys.argv[1] if len(sys.argv) > 1 else config.DEFAULT_SAMPLE_DIR
    tmpl_path = sys.argv[2] if len(sys.argv) > 2 else config.DEFAULT_TEMPLATE_PATH
    manual_path = sys.argv[3] if len(sys.argv) > 3 else "补录_阶段二.json"
    out_path = sys.argv[4] if len(sys.argv) > 4 else os.path.join(
        config.OUTPUT_DIR, "底稿_收入凭证检查_2026年1-6月_导出.xlsx")

    manual = calc.load_manual(manual_path)
    cases = pipeline.build_cases(sample_dir, tmpl_path, manual)

    lines = []
    def emit(s=""):
        print(s)
        lines.append(s)

    emit("=" * 74)
    emit("底稿导出 + 验收自查（阶段三）")
    emit("=" * 74)
    emit("样本：%s" % sample_dir)
    emit("补录：%s（%d 笔）" % (manual_path, len(manual)))
    emit("")

    # 勾稽汇总
    emit("【勾稽汇总】")
    for c in cases:
        cal = c["calc"]
        if cal["conclusion"] is None:
            continue
        emit("  %-14s %s  →  %s [%s]" % (
            c["orderNo"], cal["conclusion"], calc.LEVEL_LABEL[cal["level"]],
            "差异 %.2f" % cal["diff"] if cal["diff"] is not None else "无"))
    emit("")

    # 导出
    out, field_map, warnings = writer.export_ledger(tmpl_path, cases, out_path)
    emit("【导出】%s" % out)
    for w in warnings:
        emit("  警告：%s" % w)
    emit("")

    # 自查
    emit("【逐列自查】")
    self_check(out, field_map, cases, emit)

    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    rep = os.path.join(config.OUTPUT_DIR, "阶段三_自查.txt")
    with open(rep, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")
    emit("")
    emit("[自查报告已写入] %s" % rep)


def self_check(out_path, field_map, cases, emit):
    wb = openpyxl.load_workbook(out_path, data_only=False)
    ws = wb[wb.sheetnames[0]]

    # 冻结窗格 + 自动重算
    emit("  冻结窗格 = %s（期望 AN4）" % ws.freeze_panes)
    full = getattr(getattr(wb, "calculation", None), "fullCalcOnLoad", None)
    emit("  fullCalcOnLoad = %s（期望 True）" % full)

    # 字段→列对齐（抽查关键列）
    key_fields = {
        "补充协议单价": "amend.unitPrice",
        "订单单价（不含税）": "po.unitNet",
        "订单单价（含税）": "po.unitGross",
        "装箱商品数量": "pl.qty",
        "按装箱单数量计算的收入金额": "pl.revenue",
        "装箱单问题": "pl.problem",
        "运单是否后附": "wl.attached",
        "签收单类型": "receipt.type",
    }
    emit("  关键列定位：")
    for label, fk in key_fields.items():
        emit("    %-16s → 列 %s" % (label, field_map.get(fk, "（未定位）")))

    # 订单号 → 行
    order_col = 11
    row_by_order = {}
    for r in range(4, ws.max_row + 1):
        v = ws.cell(row=r, column=order_col).value
        if v:
            row_by_order[str(v).strip()] = r

    red = "FFC7CE"
    yellow = "FFEB9C"
    emit("")
    emit("  逐单核验（红=签收单缺失、黄=运单缺失、结论=问题列）：")
    for c in cases:
        order_no = c["orderNo"]
        r = row_by_order.get(order_no)
        if r is None:
            emit("    %s：未找到行" % order_no)
            continue
        pl_prob = ws["%s%d" % (field_map["pl.problem"], r)].value
        rec_cell = ws["%s%d" % (field_map["receipt.type"], r)]
        wl_cell = ws["%s%d" % (field_map["wl.attached"], r)]
        rec_fill = rec_cell.fill.fgColor.rgb or ""
        wl_fill = wl_cell.fill.fgColor.rgb or ""
        tags = []
        if red in str(rec_fill):
            tags.append("🔴签收单红")
        if yellow in str(wl_fill):
            tags.append("⚠️运单黄")
        emit("    %s（行%d）：问题=%s　填充=%s" % (
            order_no, r, pl_prob, "、".join(tags) if tags else "无"))
    wb.close()


if __name__ == "__main__":
    main()
