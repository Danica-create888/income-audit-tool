# -*- coding: utf-8 -*-
"""读取底稿模板：冻结区记录 + 表头列名映射（禁止硬编码列号）。

模板结构（A1:BN203，冻结窗格 AN4）：
  - A..N 冻结区（凭证导入信息，只读，程序的输入起点）
  - O..BN 待填区（程序填写）
  - 表头共 3 行：A..N 与 AA..BN 纵向合并 1..3；O..Z 用第 2 行分组带 +
    第 3 行子表头。因此「子表头」可能落在第 1 行或第 3 行，读取时逐一探测。
"""

import openpyxl
from openpyxl.utils import get_column_letter

# 冻结区字段（第 1 行表头名 → 语义键），按名称定位、不依赖列号
FROZEN_FIELDS = [
    ("seq", "序号"),
    ("entity", "主体"),
    ("year", "年"),
    ("month", "月"),
    ("day", "日"),
    ("voucherNo", "凭证号"),
    ("summary", "摘要"),
    ("ipName", "IP名称"),
    ("amount", "金额"),
    ("customer", "客户名称（摘要中有）"),
    ("orderNo", "订单号（摘要中有）"),
    ("voucherType", "凭证类型（收入/增值税）"),
    ("incomeType", "收入类型"),
    ("supplier", "量产/流片供应商"),
]


def read_template(path):
    """读取模板，返回 {records, frozen_cols, col_meta}。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[wb.sheetnames[0]]

    # 冻结区列定位：A..N 范围内按第 1 行表头名匹配
    frozen_cols = {}
    for c in range(1, 15):
        h = ws.cell(row=1, column=c).value
        if h:
            frozen_cols[str(h).strip()] = c

    # 冻结区记录（第 4 行起）
    records = []
    for r in range(4, ws.max_row + 1):
        rec = {}
        for key, name in FROZEN_FIELDS:
            col = frozen_cols.get(name)
            rec[key] = ws.cell(row=r, column=col).value if col else None
        # 订单号为空的行视为空行，跳过
        if rec.get("orderNo"):
            rec["_row"] = r
            records.append(rec)

    # 表头映射（供后续写入用）：逐列收集 band + subheader
    col_meta = {}
    for c in range(1, ws.max_column + 1):
        letter = get_column_letter(c)
        row1 = ws.cell(row=1, column=c).value
        row2 = ws.cell(row=2, column=c).value
        row3 = ws.cell(row=3, column=c).value
        sub = str(row3).strip() if row3 else (str(row1).strip() if row1 else "")
        col_meta[letter] = {
            "band": str(row2).strip() if row2 else "",
            "sub": sub,
        }

    wb.close()
    return {"records": records, "frozen_cols": frozen_cols, "col_meta": col_meta}
