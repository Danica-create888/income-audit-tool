# -*- coding: utf-8 -*-
"""PDF 文字层读取与锚点解析。

- 装箱单（Packing List）有文字层、自动提取数量/地址/运单号。
- 订单/补充协议若为电子版（有文字层）自动提取单价；扫描件（无文字层）交由界面补录。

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

from . import config

# 订单/补充协议明细行：项目号 [数量] 单价。保守起见，只认「项目号 + 单价」
# 相邻出现的行；数量可有可无，单价必须有（含逗号千分位）。
_ORDER_ROW_RE = re.compile(
    r"\b(?P<proj>[A-Z]{3}\d{4})\b"
    r"(?:\s+(?P<qty>\d[\d,]{0,6}))?"
    r"\s+(?P<price>\d[\d,]{0,8}\.\d{1,2})"
)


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


def _norm_qty(v):
    """把 '80 PC' / '1,234' / 80 归一化为整数；抽不到返回 None。"""
    if v is None:
        return None
    m = re.search(r"\d[\d,]*", str(v))
    if not m:
        return None
    try:
        return int(m.group(0).replace(",", ""))
    except ValueError:
        return None


def _parse_items_profile(text):
    """档案版式明细行：序号 + 项目号 + 数量PC（如 '1  XRQ4497  80 PC'）。"""
    order, totals = [], {}
    for ln in text.splitlines():
        m = re.match(r"^\s*\d+\s+([A-Z]{3}\d{4})\s+([\d,]+)\s*PC\b", ln, re.I)
        if not m:
            continue
        project, qty = m.group(1), int(m.group(2).replace(",", ""))
        if project not in totals:
            totals[project] = 0
            order.append(project)
        totals[project] += qty
    return [{"project": p, "qty": totals[p]} for p in order]


def parse_packing_auto(text):
    """装箱单解析：内置规则优先，抽不全时回退已注册格式档案。

    返回 (packing_dict, source)：
      - source = ("builtin", None)：内置规则命中（标准格式照旧）；
      - source = ("profile", {"company", "docType"})：档案命中（新版式）。
    packing_dict 结构与 parse_packing 完全一致。
    """
    out = parse_packing(text)
    required = ("orderNo", "date", "totalQty")
    if all(out.get(k) for k in required):
        return out, ("builtin", None)

    from . import profiles
    best, best_score = None, -1
    for prof in profiles.list_profiles():
        if prof.get("docType") != "packing":
            continue
        got = profiles.extract_with_profile(text, prof)
        score = sum(1 for k in required if got.get(k))
        if score > best_score:
            best_score, best = score, (prof, got)
    if best and best_score > 0:
        prof, got = best
        # 只用档案补齐内置没抽到的字段，不覆盖内置已成功的结果
        for key in ("orderNo", "date", "totalQty", "plNo", "contractNo"):
            if not out.get(key) and got.get(key):
                val = _norm_qty(got[key]) if key == "totalQty" else got[key]
                out[key] = val
        if not out.get("items"):
            out["items"] = _parse_items_profile(text)
        return out, ("profile", {"company": prof.get("company"),
                                 "docType": prof.get("docType")})
    return out, ("builtin", None)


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


# ---------------------------------------------------------------- 订单/补充协议单价

def _num(text):
    """数字文本 → float，去掉千分位逗号。"""
    if text is None:
        return None
    try:
        return float(str(text).replace(",", "").strip())
    except (TypeError, ValueError):
        return None


def _detect_tax_rate(text):
    """税率识别：13% / 0.13 → 0.13；否则默认 13%。"""
    if re.search(r"13\s*%", text, re.I):
        return 0.13
    if re.search(r"\b0\.13\b", text):
        return 0.13
    return config.DEFAULT_TAX_RATE


def _detect_untaxed(text):
    """口径识别：不含税/未税/未含税/excl → 不含税；否则默认含税。"""
    return bool(re.search(r"不含税|未含税|未税|excl", text, re.I))


def parse_order_doc(text):
    """从有文字层的订单/补充协议 PDF 文本中提取「项目号 → 数量、含税单价、税率、口径」。

    保守原则：只有明确抽到「项目号 + 单价」才返回；抽不到返回 None，交由界面人工补录，
    绝不猜价、填错价。

    返回：
        {"taxRate": 0.13, "projects": [{"project", "qty", "unitPrice", "basis"}]}
        或 None。
    """
    if not text:
        return None

    tax_rate = _detect_tax_rate(text)
    basis = "不含税" if _detect_untaxed(text) else "含税"

    projects = []
    seen = set()
    for ln in text.splitlines():
        ln = ln.strip()
        if not ln:
            continue
        for m in _ORDER_ROW_RE.finditer(ln):
            project = m.group("proj")
            price = _num(m.group("price"))
            if project in seen or price is None:
                continue
            qty_raw = m.group("qty")
            qty = None
            if qty_raw is not None:
                q = _num(qty_raw)
                if q is not None and float(q).is_integer():
                    qty = int(q)
            seen.add(project)
            projects.append({
                "project": project,
                "qty": qty,
                "unitPrice": price,
                "basis": basis,
            })

    # 只有拿到「项目号 + 单价」才返回结果
    if not projects:
        return None
    return {"taxRate": tax_rate, "projects": projects}
