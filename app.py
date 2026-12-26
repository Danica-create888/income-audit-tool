# -*- coding: utf-8 -*-
"""核账 · 收入凭证勾稽助手 —— streamlit 本地网页界面（阶段三）。

六个页面：开始任务 / 业务总览 / 单据详情 / 勾稽结果 / 底稿导出 / 格式档案。
运行：streamlit run app.py
"""

import json
import os

import pandas as pd
import streamlit as st

from audit import config, scanner, template, pipeline, calc, profiles, writer, extract

st.set_page_config(page_title="核账 · 勾稽助手", layout="wide")


# ---------------------------------------------------------------- 工具

def _load_manual_from_text(txt):
    try:
        return json.loads(txt or "{}")
    except Exception:
        return None


# 单价来源徽章
SOURCE_LABEL = {"人工": "✍️ 人工", "自动": "🤖 自动", "待补录": "✍️ 待补录"}


def _source_badge(case):
    return SOURCE_LABEL.get(case.get("manual_source"), "✍️ 待补录")


def _status_of(case):
    """业务总览状态徽章。"""
    if case.get("manual_source") == "待补录":
        return "✍️ 待补录"
    lvl = case["calc"]["level"]
    if lvl == "red":
        return "🔴 红色"
    if lvl == "yellow":
        return "⚠️ 黄色"
    return "✅ 勾稽一致"


def _merged_entry(case):
    """合并后的生效补录（人工 > 自动），用于表单预填与展示。"""
    return case.get("entry") or {}


def _projects_to_df(projects):
    """项目列表 → DataFrame（用于 data_editor 预填）。"""
    rows = []
    for p in projects or []:
        rows.append({
            "项目号": p.get("project") or "",
            "订单数量": p.get("qty"),
            "含税单价": p.get("unitPrice"),
            "口径": p.get("basis") or "含税",
        })
    if not rows:
        rows.append({"项目号": "", "订单数量": None, "含税单价": None, "口径": "含税"})
    return pd.DataFrame(rows)


def _df_to_projects(df):
    """data_editor 的 DataFrame → 项目列表（跳过空项目号行）。"""
    projects = []
    for _, r in df.iterrows():
        proj = r.get("项目号")
        if proj is None:
            continue
        proj = str(proj).strip()
        if not proj or proj.lower() == "nan":
            continue
        p = {"project": proj, "basis": str(r.get("口径") or "含税").strip()}
        qty = r.get("订单数量")
        price = r.get("含税单价")
        if qty is not None and pd.notna(qty):
            p["qty"] = int(float(qty))
        if price is not None and pd.notna(price):
            p["unitPrice"] = float(price)
        projects.append(p)
    return projects


def _project_editor(df, key, qty_label="订单数量"):
    """渲染一个可增删行的项目编辑器。"""
    return st.data_editor(
        df,
        num_rows="dynamic",
        key=key,
        column_config={
            "项目号": st.column_config.TextColumn("项目号", width="small"),
            qty_label: st.column_config.NumberColumn(qty_label, min_value=0, step=1, format="%d"),
            "含税单价": st.column_config.NumberColumn("含税单价", min_value=0.0, format="%.2f"),
            "口径": st.column_config.SelectboxColumn("口径", options=["含税", "不含税"]),
        },
        use_container_width=True,
        hide_index=True,
    )


def _ensure_scanned():
    if not st.session_state.get("cases"):
        st.info("请先在「开始任务」页选择资料并扫描。")
        st.stop()


def _manual_path():
    return os.path.join(config.ROOT, "补录_阶段二.json")


def _save_manual():
    """把 session 中的补录字典写回补录 JSON。"""
    path = _manual_path()
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(st.session_state.get("manual") or {}, f,
                      ensure_ascii=False, indent=2)
        return True, path
    except Exception as e:  # noqa: BLE001
        return False, str(e)


def _opt_index(value):
    """是/否下拉框安全索引。"""
    opts = ["", "是", "否"]
    return opts.index(value) if value in opts else 0


# ---------------------------------------------------------------- 顶部常驻

# 每个 key 独立初始化：旧会话可能已有 cases 但缺新增的 manual_text / manual
if "cases" not in st.session_state:
    st.session_state.cases = None
if "sample_dir" not in st.session_state:
    st.session_state.sample_dir = config.DEFAULT_SAMPLE_DIR
if "template_path" not in st.session_state:
    st.session_state.template_path = config.DEFAULT_TEMPLATE_PATH
if "manual_text" not in st.session_state:
    st.session_state.manual_text = ""
if "manual" not in st.session_state:
    st.session_state.manual = {}

st.sidebar.title("核账 · 勾稽助手")
page = st.sidebar.radio(
    "页面导航",
    ["开始任务", "业务总览", "单据详情", "勾稽结果", "底稿导出", "格式档案"],
)

st.sidebar.markdown("---")
st.sidebar.caption("样本目录：%s" % st.session_state.sample_dir)
if st.session_state.cases:
    done = sum(1 for c in st.session_state.cases if c.get("manual_source") != "待补录")
    st.sidebar.caption("处理进度：%d / %d 组已补录" % (done, len(st.session_state.cases)))

# 侧边栏底部：关闭工具
st.sidebar.markdown("---")
st.sidebar.caption("点击后浏览器将显示连接断开，属正常现象。")
if st.sidebar.button("关闭工具", use_container_width=True):
    import signal
    os.kill(os.getpid(), signal.SIGTERM)

# ---------------------------------------------------------------- 页面 1：开始任务

if page == "开始任务":
    st.title("开始任务")
    st.markdown("人只做第一步：选择资料目录与底稿模板，其余交给程序。")

    sample_dir = st.text_input("样本目录", value=st.session_state.sample_dir)
    tmpl_path = st.text_input("底稿模板 xlsx", value=st.session_state.template_path)

    mp = os.path.join(config.ROOT, "补录_阶段二.json")
    with st.expander("高级：手动编辑补录 JSON（一般无需使用）", expanded=False):
        if not st.session_state.manual_text and os.path.isfile(mp):
            with open(mp, encoding="utf-8") as f:
                st.session_state.manual_text = f.read()
        manual_text = st.text_area(
            "补录 JSON（无文字层扫描件的单价/数量人工录入）",
            key="manual_text",
            height=240,
        )

    if st.button("开始扫描", type="primary"):
        manual = _load_manual_from_text(manual_text)
        if manual is None:
            st.error("补录 JSON 解析失败，请检查格式。")
        else:
            st.session_state.sample_dir = sample_dir
            st.session_state.template_path = tmpl_path
            st.session_state.manual = manual
            st.session_state.cases = pipeline.build_cases(sample_dir, tmpl_path, manual)
            n = len(st.session_state.cases)
            n_auto = sum(1 for c in st.session_state.cases if c.get("manual_source") == "自动")
            n_manual = sum(1 for c in st.session_state.cases if c.get("manual_source") == "人工")
            st.success("扫描完成：%d 组业务（其中电子版自动识别 %d 组、人工补录 %d 组）"
                       % (n, n_auto, n_manual))
            st.info("样本目录 = %s\n底稿模板 = %s" % (sample_dir, tmpl_path))

    if st.session_state.cases:
        st.markdown("### 任务配置摘要")
        st.write("样本目录：", st.session_state.sample_dir)
        st.write("底稿模板：", st.session_state.template_path)
        st.write("业务组数：", len(st.session_state.cases))

# ---------------------------------------------------------------- 页面 2：业务总览

elif page == "业务总览":
    st.title("业务总览")
    _ensure_scanned()
    cases = st.session_state.cases

    statuses = [_status_of(c) for c in cases]
    filt = st.multiselect("按状态筛选", sorted(set(statuses)), default=[])
    rows = []
    for c in cases:
        stt = _status_of(c)
        if filt and stt not in filt:
            continue
        rec = c["frozen"] or {}
        cnts = {t: 0 for t in scanner.DOC_TYPE_NAMES}
        for f in c["files"]:
            cnts[f["type"]] = cnts.get(f["type"], 0) + 1
        detail = " ".join("%s%d" % (scanner.DOC_TYPE_NAMES[t], n)
                          for t, n in cnts.items() if n)
        rows.append({
            "订单号": c["orderNo"],
            "客户": (rec.get("customer") or "").replace("有限公司", ""),
            "单据": detail,
            "单价来源": _source_badge(c),
            "状态": stt,
        })
    st.dataframe(rows, use_container_width=True, hide_index=True)
    st.caption("点击「单据详情」页可查看并补录单个订单。")

# ---------------------------------------------------------------- 页面 3：单据详情

elif page == "单据详情":
    st.title("单据详情")
    _ensure_scanned()
    cases = st.session_state.cases
    order_no = st.selectbox("选择订单", [c["orderNo"] for c in cases])
    case = next(c for c in cases if c["orderNo"] == order_no)
    merged = _merged_entry(case)
    pl = case["packing"]

    colL, colR = st.columns([1, 1])
    with colL:
        st.subheader("原件预览")
        filenames = [f["file"] for f in case["files"]]
        default_idx = 0
        if case.get("manual_source") in ("待补录", "自动"):
            for i, f in enumerate(case["files"]):
                if f["type"] in ("po", "amendment"):
                    default_idx = i
                    break
        fname = st.selectbox("选择文件", filenames, index=default_idx)
        f = next(x for x in case["files"] if x["file"] == fname)
        if case.get("manual_source") == "待补录" and f["type"] in ("po", "amendment"):
            st.caption("该订单/补充协议为扫描件（无文字层），请对照填写右侧单价。")
        png = extract.render_preview(f["path"])
        if png:
            st.image(png[0], caption=f["file"], use_container_width=True)
        else:
            st.warning("无法预览该文件（扫描件请人工对照原件）。")

    with colR:
        st.subheader("字段卡（来源徽章：🤖自动 / 📁档案 / ✍️人工）")
        if pl:
            psrc = case.get("packing_source") or ("builtin", None)
            if psrc[0] == "profile":
                prov = psrc[1] or {}
                badge = "📁 档案（%s_%s）" % (prov.get("company"), prov.get("docType"))
            else:
                badge = "🤖 内置规则"
            st.caption("装箱单解析来源：%s" % badge)
            if case.get("profile_expired"):
                st.warning("⚠️ 该档案最近连续 3 笔差异超容差，可能已过期，请重新登记锚点。")
            for label, key in (("订单编号", "orderNo"), ("P/L 号", "plNo"),
                               ("日期", "date"), ("总数量", "totalQty"),
                               ("运单号", "shipVia")):
                st.markdown("%s %s：**%s**" % ("📁" if psrc[0] == "profile" else "🤖",
                                              label, pl.get(key)))
            if pl.get("shipTo"):
                st.markdown("%s SHIP TO 收货地址：**%s**" % (
                    "📁" if psrc[0] == "profile" else "🤖", pl["shipTo"]))
            if pl.get("items"):
                st.markdown("%s 明细行（项目号→数量）：" % (
                    "📁" if psrc[0] == "profile" else "🤖"))
                for it in pl["items"]:
                    st.markdown("- %s → %s 件" % (it["project"], it["qty"]))
        else:
            st.info("📁 装箱单无文字层，可进入「格式档案」学习模式登记锚点。")

        # 单价来源 + 生效单价
        st.markdown("**单价来源**：%s" % _source_badge(case))
        order_projs = (merged.get("order") or {}).get("projects") or []
        amend = merged.get("amendment")
        eff_projs = (amend.get("projects") or order_projs) if amend else order_projs
        if eff_projs:
            st.markdown("生效单价（%s）：" % ("补充协议" if amend else "订单"))
            for p in eff_projs:
                st.markdown("- %s：%s 单价 %s（数量 %s）" % (
                    p.get("project"), p.get("basis"), p.get("unitPrice"), p.get("qty")))
        else:
            st.warning("✍️ 本单尚无生效单价，请在下方表单补录。")

        cal = case["calc"]
        if cal["conclusion"]:
            st.markdown("**勾稽结论**：%s（%s）" % (
                cal["conclusion"], calc.LEVEL_LABEL[cal["level"]]))

        # ---------- 补录表单 ----------
        st.markdown("---")
        st.subheader("✍️ 补录（对照左侧原件填写，保存后写回补录 JSON）")
        manual = st.session_state.get("manual") or {}
        entry = manual.get(order_no)
        if entry is None:
            entry = {}
            manual[order_no] = entry
            st.session_state.manual = manual

        # 订单与补充协议单价
        st.markdown("### 订单与补充协议单价")
        tax_rate = st.number_input(
            "税率（如 0.13 表示 13%）", min_value=0.0, max_value=1.0,
            value=float(merged.get("taxRate", config.DEFAULT_TAX_RATE)),
            step=0.01, format="%.2f", key="tax_rate_%s" % order_no)

        st.markdown("**订单项目**（项目号 / 订单数量 / 含税单价 / 口径，可增删行）")
        order_projects_pre = (merged.get("order") or {}).get("projects") or []
        order_df = _project_editor(_projects_to_df(order_projects_pre),
                                   key="order_editor_%s" % order_no)

        amend_projects_edit = None
        has_amend_price = False
        if case["presence"]["amendment"]:
            has_amend_price = st.checkbox(
                "补充协议调整了单价（需填生效价）",
                value=bool(merged.get("amendment")),
                key="amend_toggle_%s" % order_no)
            if has_amend_price:
                st.markdown("**补充协议生效单价**")
                amend_pre = (merged.get("amendment") or {}).get("projects") or []
                amend_df = _project_editor(_projects_to_df(amend_pre),
                                           key="amend_editor_%s" % order_no)
                amend_projects_edit = _df_to_projects(amend_df)

        # 运单字段卡
        if case["presence"]["waybill"]:
            waybill = entry.setdefault("waybill", {})
            st.markdown("**运单字段卡**（Word 内嵌截图，对照左侧填写）")
            wb_no = st.text_input("运单号", value=waybill.get("no", ""),
                                  key="wb_no_%s" % order_no)
            wb_addr = st.text_area("运单收方地址", value=waybill.get("address", ""),
                                   key="wb_addr_%s" % order_no, height=68)
            wb_sign = st.text_input("签收时间", value=waybill.get("signDate", ""),
                                    key="wb_sign_%s" % order_no)
            waybill_edit = (wb_no, wb_addr, wb_sign)
        else:
            st.caption("本单无运单（无 WL 发货单文件）。")
            waybill_edit = None

        # 装箱单地址（仅装箱单无文字层时人工补录）
        if not (pl and pl.get("shipTo")):
            pck = entry.setdefault("packing", {})
            pck_addr = st.text_area("装箱单左上 SHIP TO 地址（人工补录）",
                                    value=pck.get("address", ""),
                                    key="pck_addr_%s" % order_no, height=68)
            packing_edit = pck_addr
        else:
            packing_edit = None

        # 邮件字段卡
        if case["presence"]["email"]:
            mail = entry.setdefault("mail", {})
            st.markdown("**邮件字段卡**（截图，对照左侧填写）")
            mail_kind = st.text_input("发送邮件/回复邮件",
                                      value=mail.get("kind", "发送邮件/回复邮件"),
                                      key="mail_kind_%s" % order_no)
            mail_send = st.text_input("发送邮件时间", value=mail.get("sendTime", ""),
                                      key="mail_send_%s" % order_no)
            mail_rcpt = st.text_input("收件人", value=mail.get("recipients", ""),
                                      key="mail_rcpt_%s" % order_no)
            mail_subj = st.text_area("主题原文", value=mail.get("subject", ""),
                                     key="mail_subj_%s" % order_no, height=68)
            mail_reply_t = st.text_input("回复邮件时间", value=mail.get("replyTime", ""),
                                         key="mail_reply_t_%s" % order_no)
            mail_reply_s = st.text_input("回复邮件发件人", value=mail.get("replySender", ""),
                                         key="mail_reply_s_%s" % order_no)
            mail_conf = st.selectbox("回复内容是否确认已收到",
                                     ["", "是", "否"],
                                     index=_opt_index(mail.get("confirmed")),
                                     key="mail_conf_%s" % order_no)
            mail_note = st.text_input("备注", value=mail.get("note", ""),
                                      key="mail_note_%s" % order_no)
            mail_logi = st.selectbox("是否附物流通知", ["", "是", "否"],
                                     index=_opt_index(mail.get("logistics")),
                                     key="mail_logi_%s" % order_no)
            mail_edit = (mail_kind, mail_send, mail_rcpt, mail_subj, mail_reply_t,
                         mail_reply_s, mail_conf, mail_note, mail_logi)
        else:
            st.caption("本单无邮件。")
            mail_edit = None

        if st.button("保存本单补录", type="primary"):
            # 单价区
            entry["taxRate"] = float(tax_rate)
            entry["order"] = {"projects": _df_to_projects(order_df)}
            if case["presence"]["amendment"]:
                if has_amend_price:
                    entry["amendment"] = {
                        "style": (merged.get("amendment") or {}).get("style", "text"),
                        "no": (merged.get("amendment") or {}).get("no"),
                        "projects": amend_projects_edit or [],
                    }
                else:
                    entry["amendment"] = None
            else:
                entry.pop("amendment", None)

            # 运单
            if waybill_edit is not None:
                wb = entry.setdefault("waybill", {})
                wb["no"] = waybill_edit[0].strip()
                wb["address"] = waybill_edit[1].strip()
                wb["signDate"] = waybill_edit[2].strip()
            # 装箱单地址
            if packing_edit is not None:
                entry.setdefault("packing", {})["address"] = packing_edit.strip()
            # 邮件
            if mail_edit is not None:
                ml = entry.setdefault("mail", {})
                (ml["kind"], ml["sendTime"], ml["recipients"], ml["subject"],
                 ml["replyTime"], ml["replySender"], ml["confirmed"],
                 ml["note"], ml["logistics"]) = mail_edit

            # 去除与自动一致的单价字段，避免自动值误存为人工
            entry = pipeline.strip_auto_price(entry, case.get("auto"))
            st.session_state.manual[order_no] = entry
            # 同步开始任务页的补录文本框
            st.session_state.manual_text = json.dumps(
                st.session_state.manual, ensure_ascii=False, indent=2)
            ok, info = _save_manual()
            if ok:
                # 重新计算（签收时间可能影响同期判定）
                st.session_state.cases = pipeline.build_cases(
                    st.session_state.sample_dir, st.session_state.template_path,
                    st.session_state.manual)
                st.success("已保存到 %s" % info)
            else:
                st.error("保存失败：%s" % info)

# ---------------------------------------------------------------- 页面 4：勾稽结果

elif page == "勾稽结果":
    st.title("勾稽结果")
    _ensure_scanned()
    cases = st.session_state.cases
    rows = []
    for c in cases:
        cal = c["calc"]
        rec = c["frozen"] or {}
        if c.get("manual_source") == "待补录":
            rows.append({"订单号": c["orderNo"], "单价来源": "✍️ 待补录", "状态": "待补录"})
            continue
        src = "补充协议(%s)" % cal["amend_style"] if cal["has_amend"] else "订单"
        unit = "；".join("%s" % p.get("unitPrice") for p in cal["eff_projects"])
        rows.append({
            "订单号": c["orderNo"],
            "单价来源": _source_badge(c),
            "装箱数量": cal["ship_qty"],
            "生效单价(%s)" % src: unit,
            "税率": "%g" % cal["tax_rate"],
            "计算收入": cal["income_total"],
            "冻结区金额": cal["frozen_amount"],
            "差异": cal["diff"],
            "分级结论": cal["conclusion"],
        })
    st.dataframe(rows, use_container_width=True, hide_index=True)

    csv_lines = ["订单号,装箱数量,生效单价,税率,计算收入,冻结区金额,差异,分级结论"]
    for r in rows:
        if "计算收入" in r:
            csv_lines.append(",".join(str(r.get(k, "")) for k in
                ("订单号", "装箱数量", "生效单价", "税率", "计算收入", "冻结区金额", "差异", "分级结论")))
    st.download_button("导出异常清单 CSV", "\n".join(csv_lines).encode("utf-8-sig"),
                       "勾稽结果.csv", "text/csv")

# ---------------------------------------------------------------- 页面 5：底稿导出

elif page == "底稿导出":
    st.title("底稿导出")
    _ensure_scanned()
    cases = st.session_state.cases
    tmpl = st.session_state.template_path

    warnings_pre = []
    for c in cases:
        if c["calc"]["conclusion"]:
            warnings_pre.append("%s → %s [%s]" % (
                c["orderNo"], c["calc"]["conclusion"],
                calc.LEVEL_LABEL[c["calc"]["level"]]))
    st.markdown("### 导出前警告清单")
    st.write("\n".join(warnings_pre) if warnings_pre else "（无警告）")

    if st.button("生成并下载底稿", type="primary"):
        out = os.path.join(config.OUTPUT_DIR, "底稿_导出.xlsx")
        with st.spinner("正在导出底稿…"):
            path, _fm, warns = writer.export_ledger(tmpl, cases, out)
        st.success("已导出：%s" % path)
        for w in warns:
            st.warning(w)
        with open(path, "rb") as f:
            st.download_button("下载 xlsx", f.read(),
                               os.path.basename(path),
                               "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

# ---------------------------------------------------------------- 页面 6：格式档案

elif page == "格式档案":
    st.title("格式档案 / 学习模式")
    st.caption("解析优先级：内置规则 → 已注册档案 → 学习模式。档案按「公司＋单据类型」命名。")

    profs = profiles.list_profiles()
    if profs:
        st.subheader("已注册档案")
        for p in profs:
            c1, c2 = st.columns([3, 1])
            with c1:
                st.write("- **%s_%s**（登记于 %s）" % (
                    p.get("company"), p.get("docType"), p.get("registeredAt")))
            with c2:
                if st.button("删除", key="del_%s_%s" % (p.get("company"), p.get("docType"))):
                    profiles.delete_profile(p.get("company"), p.get("docType"))
                    st.success("已删除 %s_%s" % (p.get("company"), p.get("docType")))
                    st.rerun()
    else:
        st.info("暂无档案。对内置规则无法提取的单据，可在下方进入学习模式登记。")

    st.markdown("---")
    st.subheader("学习模式（引导登记锚点）")
    company = st.text_input("公司", value="芯泓微")
    doc_type = st.selectbox("单据类型", list(profiles.REQUIRED_FIELDS.keys()))
    st.caption("必填字段：%s" % "、".join(profiles.REQUIRED_FIELDS[doc_type]))

    anchors = {}
    for fld in profiles.REQUIRED_FIELDS[doc_type]:
        col1, col2 = st.columns([3, 1])
        with col1:
            anchors[fld] = {"anchor": st.text_input("%s 锚点关键字" % fld,
                                                    key="anchor_%s" % fld)}
        with col2:
            anchors[fld]["method"] = st.selectbox(
                "取值", ["next_line", "same_line", "regex"], key="method_%s" % fld)

    if st.button("保存档案"):
        profiles.save_profile(company, doc_type, anchors)
        st.success("已保存 profiles/%s_%s.json" % (company, doc_type))
