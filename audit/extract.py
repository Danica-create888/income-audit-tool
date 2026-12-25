# -*- coding: utf-8 -*-
"""PDF 文字层读取与装箱单（Packing List）锚点解析。

装箱单有文字层、可自动提取；其余单据（合同/补充协议/签收单等）为扫描件、
无文字层，交由界面人工补录，本模块只负责装箱单。

装箱单锚点（需求 5.5）：
  - SALES CONTRACT NO. / CTM ORDER NO. / P/L NO. / DATE / TOTAL QUANTITY
  - SHIP VIA（运单号，去空格）
  - 左上角 SHIP TO 地址块（收货地址，多行合并为一段）
  - 明细表逐项：项目号 → 数量（明细行结构：序号 → 项目号 / Material →
    Mat.No → Lot ID → 数量 PC）
"""

import re
import zipfile

import pymupdf


def read_pdf(path):
    """读取 PDF，返回 (全部文本, 是否有文字层)。"""
    doc = pymupdf.open(path)
    parts = [page.get_text("text") for page in doc]
    doc.close()
    text = "\n".join(parts)
    return text, len(text.strip()) >= 30


def _line_value(label, text):
    """定位「标签」后的取值（标签与值可能同行或换行）。"""
    m = re.search(re.escape(label) + r"\s*\n?\s*([^\n]+)", text, re.I)
    return m.group(1).strip() if m else None


def render_preview(path):
    """把单据渲染为 PNG 字节，供界面预览。

    PDF：渲染首页；docx：提取内嵌的最大一张图片。
    返回 (png_bytes, mime) 或 None。
    """
    try:
        if path.lower().endswith(".docx"):
            with zipfile.ZipFile(path) as z:
                media = [n for n in z.namelist() if n.startswith("word/media/")]
                if not media:
                    return None
                best = max(media, key=lambda n: z.getinfo(n).file_size)
                data = z.read(best)
            # 内嵌图片 → 包进 PDF 再渲染（统一走 PyMuPDF）
            doc = pymupdf.open()
            page = doc.new_page(width=595, height=842)
            page.insert_image(page.rect, stream=data)
            pix = page.get_pixmap(dpi=110)
            out = pix.tobytes("png")
            doc.close()
            return out, "image/png"
        doc = pymupdf.open(path)
        if len(doc) == 0:
            doc.close()
            return None
        page = doc[0]
        pix = page.get_pixmap(dpi=110)
        out = pix.tobytes("png")
        doc.close()
        return out, "image/png"
    except Exception:
        return None


def parse_packing(text):
    """解析装箱单文字层，返回字段字典。"""
    out = {
        "contractNo": None,   # SALES CONTRACT NO.
        "orderNo": None,      # CTM ORDER NO.（订单编号）
        "plNo": None,         # P/L NO.
        "date": None,         # DATE（YYYY-MM-DD）
        "totalQty": None,     # TOTAL QUANTITY
        "shipVia": None,      # SHIP VIA（去空格）
        "shipTo": None,       # SHIP TO 收货地址（多行合并一段）
        "items": [],          # [{project, qty}]
    }

    out["contractNo"] = _line_value("SALES CONTRACT NO.", text)
    out["orderNo"] = _line_value("CTM ORDER NO.", text)
    out["plNo"] = _line_value("P/L NO.", text)
    out["shipTo"] = _ship_to(text)

    m = re.search(r"\bDATE\b\s*\n?\s*(\d{4}-\d{2}-\d{2})", text)
    out["date"] = m.group(1) if m else None

    m = re.search(r"\bTOTAL QUANTITY\b\s*\n?\s*([\d,]+)\s*PC", text, re.I)
    if m:
        out["totalQty"] = int(m.group(1).replace(",", ""))

    m = re.search(r"\bSHIP VIA\b\s*\n?\s*([SF\d\s]+)", text, re.I)
    if m:
        out["shipVia"] = re.sub(r"\s+", "", m.group(1))

    out["items"] = _parse_items(text)
    return out


def _ship_to(text):
    """提取左上角 SHIP TO 收货地址块，多行合并为一段（去掉国家标识行）。"""
    m = re.search(r"SHIP TO\s*:?\s*\n(.*?)\n(?:DELIVERY|SHIP VIA|ATTN)", text, re.I | re.S)
    if not m:
        return None
    lines = [ln.strip() for ln in m.group(1).splitlines() if ln.strip()]
    lines = [ln for ln in lines if ln.lower() not in ("china", "中国")]
    return " ".join(lines).strip() or None


def _parse_items(text):
    """从明细表提取「项目号 → 数量」列表（按项目号聚合）。

    项目号形如 XRN5574（3 位大写字母 + 4 位数字），其后紧跟 `` / NxxxxA``。
    数量为该项目行内随后的 ``N PC``。同一项目可能跨多个批次行（Lot），
    逐项计算收入以「项目」为单位，故按项目号累加数量。
    """
    order = []
    totals = {}
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for i, ln in enumerate(lines):
        m = re.match(r"^([A-Z]{3}\d{4})\s*/\s*N\d{4}A?$", ln)
        if not m:
            continue
        project = m.group(1)
        qty = None
        for j in range(i + 1, min(i + 6, len(lines))):
            qm = re.match(r"^(\d+)\s*PC$", lines[j], re.I)
            if qm:
                qty = int(qm.group(1))
                break
        if project not in totals:
            totals[project] = 0
            order.append(project)
        if qty:
            totals[project] += qty
    return [{"project": p, "qty": totals[p]} for p in order]
