# -*- coding: utf-8 -*-
"""文件扫描、单据类型识别、按订单编号归组。

归组规则（锁定口径）：只按文件名归组。文件名四段式
``公司缩写_订单编号_客户简写_单据类型[_单号].扩展名``，
订单编号（第 2 段）是唯一归组依据；文件夹允许任意嵌套、递归扫描，
文件夹名仅作展示参考。
"""

import os
import re

from . import config

# 单据类型关键字映射。顺序敏感：``销货单`` 必须先于 ``销售出库单`` 判断。
DOC_TYPE_KEYWORDS = [
    ("po",        ["订单", "合同", "purchase order"]),
    ("amendment", ["补充协议"]),
    ("packing",   ["packing list", "packing"]),
    ("waybill",   ["wl", "发货单"]),
    ("email",     ["邮件"]),
    ("receipt",   ["签收单", "验收单"]),
    ("salesSlip", ["销货单"]),
    ("outbound",  ["销售出库单", "出库"]),
]

DOC_TYPE_NAMES = {
    "po": "订单",
    "amendment": "补充协议",
    "packing": "装箱单",
    "waybill": "运单",
    "email": "邮件",
    "receipt": "签收单",
    "salesSlip": "销货单",
    "outbound": "销售出库单",
    "unknown": "未知",
}

# 订单编号形态：2~8 位大写字母 + 8~14 位数字（如 XHW2026030532）
_ORDER_RE = re.compile(r"(?<![A-Za-z0-9])([A-Z]{2,8}\d{8,14})(?![A-Za-z0-9])")


def classify_type(doc_type_seg):
    """按文件名中的「单据类型」段识别单据类型。"""
    low = (doc_type_seg or "").lower()
    for dtype, keywords in DOC_TYPE_KEYWORDS:
        for kw in keywords:
            if kw in low:
                return dtype
    return "unknown"


def parse_filename(fname):
    """解析文件名 → (订单编号, 客户简写, 单据类型段, 单号)。"""
    stem = os.path.splitext(fname)[0]
    parts = stem.split("_")
    order_no = parts[1] if len(parts) > 1 else None
    customer_short = parts[2] if len(parts) > 2 else None
    doc_type_seg = parts[3] if len(parts) > 3 else ""
    doc_no = parts[4] if len(parts) > 4 else ""

    # 兜底：第 2 段若不是订单编号形态，改用正则在整个文件名中找
    if not order_no or not _ORDER_RE.search(order_no):
        m = _ORDER_RE.search(stem)
        order_no = m.group(1) if m else None

    return order_no, customer_short, doc_type_seg, doc_no


def scan_file(path):
    """扫描单个文件，返回统一结构。"""
    fname = os.path.basename(path)
    order_no, customer_short, seg, doc_no = parse_filename(fname)
    dtype = classify_type(seg)
    return {
        "file": fname,
        "path": path,
        "orderNo": order_no,
        "customerShort": customer_short,
        "type": dtype,
        "typeName": DOC_TYPE_NAMES.get(dtype, dtype),
        "docNo": doc_no,
    }


def scan_dir(dir_path):
    """递归扫描目录下所有 PDF / Word 单据。"""
    items = []
    if not os.path.isdir(dir_path):
        return items
    for root, _dirs, files in os.walk(dir_path):
        for f in sorted(files):
            if f.lower().endswith(config.SUPPORTED_EXTS):
                full = os.path.join(root, f)
                try:
                    items.append(scan_file(full))
                except Exception as e:  # noqa: BLE001
                    items.append({
                        "file": f, "path": full, "orderNo": None,
                        "customerShort": None, "type": "error",
                        "typeName": "错误", "docNo": "", "error": str(e),
                    })
    return items


def group_files(items):
    """按订单编号归组，返回 [{orderNo, files:[...]}]。"""
    groups = {}
    for it in items:
        key = it.get("orderNo") or ("__nofile__" + it.get("file", ""))
        g = groups.setdefault(key, {"orderNo": key, "files": []})
        g["files"].append(it)
    return list(groups.values())
