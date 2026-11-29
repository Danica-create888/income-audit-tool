# -*- coding: utf-8 -*-
"""格式档案（format profiles）与学习模式。

解析优先级：内置规则 → 已注册格式档案 → 学习模式。
档案按「公司 + 单据类型」命名，存于本地 profiles/，JSON 格式。
学习模式：内置规则与已注册档案都无法提取时，界面引导提问登记锚点关键字与取值方式。

防错机制：同一公司 + 同一单据类型最近连续 3 笔提取结果与冻结区金额差异
超过容差（0.1 元）→ 提示「档案可能已过期，请重新登记」。
"""

import json
import os
import re
from datetime import datetime

from . import config

# 各单据类型的必填字段集（提取失败则进入学习模式）
REQUIRED_FIELDS = {
    "packing": ["orderNo", "date", "totalQty"],
    "po": ["orderNo"],
    "amendment": ["orderNo"],
}


def _profile_path(company, doc_type):
    os.makedirs(config.PROFILES_DIR, exist_ok=True)
    safe = "%s_%s" % (company, doc_type)
    return os.path.join(config.PROFILES_DIR, safe + ".json")


def load_profile(company, doc_type):
    p = _profile_path(company, doc_type)
    if not os.path.isfile(p):
        return None
    with open(p, encoding="utf-8") as f:
        return json.load(f)


def save_profile(company, doc_type, anchors):
    """anchors: {field: {anchor, method, pattern}}。"""
    prof = {
        "company": company,
        "docType": doc_type,
        "registeredAt": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "anchors": anchors,
        "history": [],  # 每次提取结果：True=差异在容差内，False=超容差
    }
    with open(_profile_path(company, doc_type), "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=2)
    return prof


def list_profiles():
    os.makedirs(config.PROFILES_DIR, exist_ok=True)
    out = []
    for fn in sorted(os.listdir(config.PROFILES_DIR)):
        if not fn.endswith(".json"):
            continue
        p = os.path.join(config.PROFILES_DIR, fn)
        try:
            with open(p, encoding="utf-8") as f:
                prof = json.load(f)
            prof["_file"] = fn
            out.append(prof)
        except Exception:
            continue
    return out


def delete_profile(company, doc_type):
    p = _profile_path(company, doc_type)
    if os.path.isfile(p):
        os.remove(p)
        return True
    return False


# ---------------------------------------------------------------- 档案提取

def apply_anchor(text, anchor, method="next_line", pattern=None):
    """按锚点关键字定位取值。

    method:
      - "next_line"：标签后一行的整行
      - "same_line"：标签右侧同行的内容
      - "regex"    ：用 pattern 作为完整正则，返回第一个分组
    """
    if not anchor or text is None:
        return None
    if method == "regex":
        m = re.search(pattern, text, re.I) if pattern else None
        return m.group(1) if m else None
    if method == "same_line":
        m = re.search(re.escape(anchor) + r"\s*[:：]?\s*([^\n]+)", text, re.I)
        return m.group(1).strip() if m else None
    # 默认 next_line
    m = re.search(re.escape(anchor) + r"\s*\n\s*([^\n]+)", text, re.I)
    return m.group(1).strip() if m else None


def extract_with_profile(text, prof):
    """用已注册档案的锚点规则提取字段，返回 {field: value}。"""
    out = {}
    for field, spec in (prof.get("anchors") or {}).items():
        out[field] = apply_anchor(
            text,
            spec.get("anchor"),
            spec.get("method", "next_line"),
            spec.get("pattern"),
        )
    return out


# ---------------------------------------------------------------- 防错

def missing_required(doc_type, extracted):
    """返回缺失的必填字段列表。"""
    return [f for f in REQUIRED_FIELDS.get(doc_type, []) if not extracted.get(f)]


def record_result(company, doc_type, within_tolerance):
    """记录一次档案提取结果，返回 (是否过期, 最近连续超容差次数)。"""
    prof = load_profile(company, doc_type)
    if prof is None:
        return False, 0
    hist = prof.get("history") or []
    hist.append(bool(within_tolerance))
    hist = hist[-20:]  # 只保留最近 20 笔
    prof["history"] = hist
    with open(_profile_path(company, doc_type), "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=2)
    # 最近连续超容差次数
    bad = 0
    for ok in reversed(hist):
        if ok:
            break
        bad += 1
    return bad >= 3, bad
