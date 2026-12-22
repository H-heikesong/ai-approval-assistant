import streamlit as st
import pandas as pd
import re, io, unicodedata
from datetime import date

st.set_page_config(page_title="AI智能审批助手", page_icon="📑", layout="wide")

# -------------------- 页面样式 --------------------
st.markdown("""
<style>
.block-container{padding-top:1.5rem;padding-bottom:2rem;max-width:1450px}
[data-testid="stSidebar"]{border-right:1px solid #e8edf3}
.hero{padding:1.25rem 1.5rem;border-radius:14px;background:linear-gradient(120deg,#edf5ff 0%,#f7faff 65%,#eef8f7 100%);border:1px solid #dce9f7;margin-bottom:1rem}
.hero h2{margin:0;color:#163b65;font-size:1.65rem}.hero p{margin:.45rem 0 0;color:#536579}
.section-title{font-size:1.12rem;font-weight:700;color:#243b53;margin:.6rem 0 .25rem}
.small-note{font-size:.85rem;color:#66788a}
div[data-testid="stMetric"]{background:#fff;border:1px solid #e7edf4;padding:12px 16px;border-radius:12px}
div.stButton>button[kind="primary"]{border-radius:8px;font-weight:650}
[data-testid="stDataFrame"]{border:1px solid #e7edf4;border-radius:10px;overflow:hidden}
</style>
""", unsafe_allow_html=True)

# -------------------- 文件读取 --------------------
def docx_text(b):
    from docx import Document
    d = Document(io.BytesIO(b))
    x = [p.text for p in d.paragraphs if p.text.strip()]
    for t in d.tables:
        x += [" | ".join(c.text.strip() for c in r.cells) for r in t.rows]
    for section in d.sections:
        for p in section.header.paragraphs:
            if p.text.strip():
                x.append(p.text)
        for p in section.footer.paragraphs:
            if p.text.strip():
                x.append(p.text)
    return "\n".join(x)

def xlsx_text(b):
    from openpyxl import load_workbook
    w = load_workbook(io.BytesIO(b), data_only=True)
    x = []
    for s in w:
        x.append("[工作表:" + s.title + "]")
        for r in s.iter_rows(values_only=True):
            v = [str(c).strip() for c in r if c is not None and str(c).strip()]
            if v:
                x.append(" | ".join(v))
    return "\n".join(x)

def pdf_text(b):
    import fitz
    d = fitz.open(stream=b, filetype="pdf")
    out = []
    for i, p in enumerate(d):
        t = p.get_text().strip()
        if t:
            out.append(f"[第{i+1}页]\n" + t)
        else:
            try:
                import pytesseract
                from PIL import Image
                pix = p.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                t = pytesseract.image_to_string(
                    Image.open(io.BytesIO(pix.tobytes("png"))),
                    lang="chi_sim+eng"
                )
                out.append(t or "[OCR未识别到文字]")
            except Exception:
                out.append("[扫描PDF需安装Tesseract OCR及chi_sim中文语言包]")
    return "\n".join(out)

def parse(f):
    b = f.getvalue()
    n = f.name.lower()
    if n.endswith(".pdf"):
        return pdf_text(b)
    if n.endswith(".docx"):
        return docx_text(b)
    if n.endswith(".xlsx"):
        return xlsx_text(b)
    if n.endswith((".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp")):
        from PIL import Image
        try:
            import pytesseract
            return pytesseract.image_to_string(Image.open(io.BytesIO(b)), lang="chi_sim+eng")
        except Exception:
            raise ValueError("图片OCR需安装Tesseract及chi_sim中文语言包，详见README。")
    if n.endswith(".txt"):
        return b.decode("utf-8", errors="ignore")
    raise ValueError("支持PDF/DOCX/XLSX/图片/TXT；旧版DOC/XLS请另存为新格式。")

# -------------------- 通用字段提取（Invoice/PO等）--------------------
def get(patterns, t):
    for x in patterns:
        m = re.search(x, t, re.I | re.M)
        if m:
            return re.sub(r"\s+", " ", m.group(1)).strip(" ：:|")
    return ""

def fields(t):
    t = t.replace("：", ":").replace("，", ",")
    return {
        "合同名称": get([r"(?:合同名称|项目名称)\s*[:|]?\s*([^\n|,，]{2,60})"], t),
        "甲方/采购方": get([r"(?:采购方|甲方|买方)\s*[:|]?\s*([^\n|,，]{2,50})"], t),
        "供应商/乙方": get([r"(?:供应商名称|供应商|乙方|卖方)\s*[:|]?\s*([^\n|,，]{2,50})"], t),
        "单据编号": get([r"(?:发票号码|Invoice\s*(?:No\.?|Number)|PO编号|订单编号|单据编号)\s*[:|]?\s*([A-Za-z0-9\-_/]{4,45})"], t),
        "金额（元）": get([r"(?:价税合计|含税总金额|合同金额|发票金额|总金额|金额)\s*[:|]?\s*(?:人民币|RMB|CNY|¥)?\s*([0-9][0-9,]*(?:\.\d{1,2})?)"], t).replace(",", ""),
        "数量": get([r"(?:采购数量|数量|Qty)\s*[:|]?\s*([0-9]+(?:\.[0-9]+)?)"], t),
        "签署/单据日期": get([r"(?:签署日期|签订日期|合同日期|开票日期|发票日期|订单日期|PO日期|单据日期)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"], t),
        "交付日期": get([r"(?:要求交付日期|交付日期|交货日期|交付时间)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"], t),
        "质保期限": get([r"(?:质保期限|质保期|保修期)\s*[:|]?\s*([^\n|,，。]{1,60})"], t),
        "付款条件": get([r"(?:付款条件|付款方式|支付条件)\s*[:|]?\s*([^\n|。]{2,160})"], t),
        "商品/服务名称": get([r"(?:商品名称|货物名称|产品名称|服务名称|Item)\s*[:|]?\s*([^\n|,，]{2,60})"], t),
    }

# -------------------- 合同条款提取及归一化比对 --------------------
CONTRACT_SPECS = [
    ("合同名称", ["合同名称", "项目名称"]),
    ("甲方/采购方", ["甲方/采购方", "甲方", "采购方", "买方"]),
    ("乙方/供应商", ["乙方/供应商", "乙方", "供应商名称", "供应商", "卖方"]),
    ("合同金额", ["合同总价", "合同金额", "总金额", "价税合计"]),
    ("合同数量", ["采购数量", "合同数量", "数量"]),
    ("交付周期", ["交付周期", "交货周期", "交付期限", "交货期限"]),
    ("交付时间", ["要求交付日期", "交付日期", "交货日期", "交付时间"]),
    ("交付条件", ["交付条件", "交货条件", "交付要求"]),
    ("付款条件", ["付款条件", "付款方式", "支付条件", "付款安排"]),
    ("质保期限", ["质保期限", "质保期", "保修期", "质量保证期"]),
    ("违约责任", ["违约责任", "违约条款", "违约金"]),
    ("争议解决方式", ["争议解决方式", "争议解决", "纠纷解决", "争议处理"]),
    ("管辖法院", ["管辖法院", "有管辖权的人民法院", "诉讼管辖"]),
]

def _clean_clause(v):
    v = re.sub(r"\s+", " ", str(v)).strip(" ：:|；;，,。")
    return v[:600]

def _extract_line_value(text, labels, max_len=160):
    """按行提取显式标签值，避免跨行串入下一字段。"""
    lines = [re.sub(r"\s+", " ", x).strip() for x in text.replace("：", ":").splitlines()]
    for line in lines:
        if not line:
            continue
        for lab in sorted(labels, key=len, reverse=True):
            m = re.match(r"^\s*" + re.escape(lab) + r"\s*[:：|]\s*(.+)$", line, re.I)
            if m:
                val = m.group(1).strip()
                if val:
                    return _clean_clause(val[:max_len])
    return ""

def contract_fields(text):
    out = {k: "" for k, _ in CONTRACT_SPECS}
    raw = text.replace("\r\n", "\n").replace("\r", "\n")

    # 标题兜底：第一段/前几行中的“XX合同”
    if not out["合同名称"]:
        for line in raw.splitlines()[:10]:
            s = re.sub(r"\s+", " ", line).strip()
            if re.search(r"(合同|协议)$", s) and len(s) <= 40 and not re.search(r"编号|日期|甲方|乙方", s):
                out["合同名称"] = s
                break
    if not out["合同名称"]:
        out["合同名称"] = _extract_line_value(raw, ["合同名称", "项目名称"], 80)

    # 甲方：支持 甲方/采购方、甲方（采购方）、甲方
    out["甲方/采购方"] = _extract_line_value(raw, ["甲方/采购方", "甲方（采购方）", "甲方(采购方)", "甲方", "采购方", "买方"], 80)
    # 乙方
    out["乙方/供应商"] = _extract_line_value(raw, ["乙方/供应商", "乙方（供应商）", "乙方(供应商)", "乙方", "供应商名称", "供应商", "卖方"], 80)

    # 合同金额
    out["合同金额"] = _extract_line_value(raw, ["合同金额", "合同总价", "总金额", "价税合计"], 60)
    if not out["合同金额"]:
        m = re.search(r"(?:人民币|¥|￥)\s*([0-9][0-9,]*(?:\.\d{1,2})?)\s*元", raw)
        if m:
            out["合同金额"] = m.group(1).replace(",", "")
    if out["合同金额"]:
        m = re.search(r"([0-9][0-9,]*(?:\.\d{1,2})?)", out["合同金额"])
        if m:
            out["合同金额"] = m.group(1).replace(",", "")

    # 合同数量
    out["合同数量"] = _extract_line_value(raw, ["采购数量", "合同数量", "数量"], 30)

    # 交付周期
    out["交付周期"] = _extract_line_value(raw, ["交付周期", "交货周期", "交付期限", "交货期限"], 120)

    # 交付时间
    out["交付时间"] = _extract_line_value(raw, ["交付日期", "交付时间", "要求交付日期", "交货日期", "交货时间"], 60)

    # 交付条件：严格单行，不串下一字段
    out["交付条件"] = _extract_line_value(raw, ["交付条件", "交货条件", "交付要求"], 160)

    # 付款条件
    out["付款条件"] = _extract_line_value(raw, ["付款条件", "付款方式", "支付条件", "付款安排"], 240)

    # 质保期限
    out["质保期限"] = _extract_line_value(raw, ["质保期限", "质保期", "保修期", "质量保证期"], 80)

    # 违约责任
    out["违约责任"] = _extract_line_value(raw, ["违约责任", "违约条款", "违约金"], 300)

    # 争议解决方式
    out["争议解决方式"] = _extract_line_value(raw, ["争议解决方式", "争议解决", "纠纷解决", "争议处理"], 300)

    # 管辖法院
    out["管辖法院"] = _extract_line_value(raw, ["管辖法院", "诉讼管辖"], 80)
    if not out["管辖法院"]:
        m = re.search(r"向\s*([^\n。；]{2,30}?)\s*有管辖权的人民法院", raw)
        if m:
            out["管辖法院"] = _clean_clause(m.group(1) + "有管辖权的人民法院")

    return out

def normalize_for_compare(value, field=""):
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value)).casefold()
    s = re.sub(r"\s+", "", s)
    if field == "合同金额":
        s = re.sub(r"(人民币|rmb|cny|¥|￥|元|,)", "", s)
        try:
            return f"{float(s):.2f}"
        except Exception:
            return s
    if field == "合同数量":
        s = s.replace(",", "")
        try:
            return f"{float(s):g}"
        except Exception:
            return s
    s = re.sub(r"[，,。；;：:、．.（）()【】\[\]{}“”\"'‘’%％]", "", s)
    return s

def compare_contracts(a, b):
    rows = []
    for label, _ in CONTRACT_SPECS:
        x = a.get(label, "")
        y = b.get(label, "")
        nx = normalize_for_compare(x, label)
        ny = normalize_for_compare(y, label)
        if not x and not y:
            status = "待人工确认（两版均未提取）"
        elif not x or not y:
            status = "待人工确认（单侧未提取）"
        elif nx == ny and x != y:
            status = "一致（仅格式差异）"
        elif nx == ny:
            status = "一致"
        else:
            status = "不一致"
        rows.append({
            "核验字段": label,
            "评审定稿版": x or "未识别",
            "用印版": y or "未识别",
            "核验结果": status
        })
    return pd.DataFrame(rows)

def show(f):
    st.dataframe(
        pd.DataFrame([{"字段": k, "识别结果": v or "未识别"} for k, v in f.items()]),
        use_container_width=True, hide_index=True
    )

def cmp(a, b, keys):
    rows = []
    for label, k in keys:
        x, y = a.get(k, ""), b.get(k, "")
        s = (
            "双方均未识别" if not x and not y
            else "信息缺失" if not x or not y
            else "一致" if normalize_for_compare(x, label) == normalize_for_compare(y, label)
            else "不一致"
        )
        rows.append([label, x or "未识别", y or "未识别", s])
    return pd.DataFrame(rows, columns=["字段", "文件A", "文件B/表单", "结果"])

# -------------------- 页面框架 --------------------
st.markdown(
    '<div class="hero"><h2>📑 AI智能审批助手</h2>'
    '<p>合同与业务单据智能核验平台｜文件识别 · 关键条款提取 · 跨文件比对 · 履约预警</p></div>',
    unsafe_allow_html=True
)
st.caption("当前为本地规则解析演示版，不调用外部大模型API；识别结果用于辅助审核，最终以业务人员核对原文为准。")

page = st.sidebar.radio(
    "功能导航",
    ["工作台总览", "合同字段提取", "合同版本比对", "Invoice/PO识别", "审批信息核验", "合同执行台账", "使用说明"]
)

if page == "工作台总览":
    a, b, c, d = st.columns(4)
    a.metric("核心业务模块", "6项")
    b.metric("文件解析", "本地处理")
    c.metric("外部API费用", "0")
    d.metric("金蝶接口", "待集成")
    st.subheader("业务处理闭环")
    st.markdown("**文件上传**　→　**内容解析**　→　**字段提取**　→　**规则核验**　→　**异常提示**　→　**人工确认**")
    st.info("本次优化重点：合同关键条款提取、格式差异归一化、双版本逐项核验及结果状态优化。")
    st.write("支持可搜索文本PDF、DOCX、XLSX、TXT；图片和扫描PDF需配置Tesseract OCR。")

elif page == "合同字段提取":
    st.subheader("合同关键字段识别")
    f = st.file_uploader("上传合同文件", type=["pdf", "docx", "txt"])
    if f and st.button("解析合同并提取关键条款", type="primary"):
        try:
            t = parse(f)
            st.session_state.contract_extract = contract_fields(t)
            st.session_state.contract_raw = t
            st.success(f"已读取文件：{f.name}，解析文本 {len(t)} 字符。")
        except Exception as e:
            st.error(str(e))
    if "contract_extract" in st.session_state:
        d = st.session_state.contract_extract
        c1, c2, c3 = st.columns(3)
        c1.metric("已提取字段", sum(bool(v) for v in d.values()))
        c2.metric("待确认字段", sum(not bool(v) for v in d.values()))
        c3.metric("覆盖字段", len(d))
        st.dataframe(
            pd.DataFrame([{"合同要素": k, "识别内容": v or "待人工补充/确认"} for k, v in d.items()]),
            use_container_width=True, hide_index=True
        )
        with st.expander("查看原始解析文本"):
            st.text(st.session_state.contract_raw[:20000])
        st.download_button(
            "下载字段识别结果CSV",
            pd.DataFrame([d]).to_csv(index=False).encode("utf-8-sig"),
            "合同关键字段.csv"
        )

elif page == "合同版本比对":
    st.subheader("合同评审定稿版与用印版核验")
    st.caption("系统先对空格、换行、全半角及常见标点进行归一化，再比较关键条款；实质内容变化仍会提示不一致。")
    a, b = st.columns(2)
    with a:
        f1 = st.file_uploader("① 上传评审定稿版本", type=["pdf", "docx", "txt"], key="r")
    with b:
        f2 = st.file_uploader("② 上传用印版本", type=["pdf", "docx", "txt"], key="s")
    if f1 and f2 and st.button("开始解析与条款核验", type="primary", use_container_width=True):
        try:
            tx, ty = parse(f1), parse(f2)
            st.session_state.contract_diff = compare_contracts(contract_fields(tx), contract_fields(ty))
            st.session_state.contract_raw_pair = (tx, ty)
            st.success("两份合同解析完成，已完成关键条款归一化比对。")
        except Exception as e:
            st.error(str(e))
    if "contract_diff" in st.session_state:
        df = st.session_state.contract_diff
        bad = int((df["核验结果"] == "不一致").sum())
        fmt = int((df["核验结果"] == "一致（仅格式差异）").sum())
        pending = int(df["核验结果"].str.startswith("待人工确认").sum())
        good = int(df["核验结果"].isin(["一致", "一致（仅格式差异）"]).sum())
        x1, x2, x3, x4 = st.columns(4)
        x1.metric("核验一致", good)
        x2.metric("实质差异", bad)
        x3.metric("格式差异", fmt)
        x4.metric("待人工确认", pending)
        st.markdown('<div class="section-title">关键条款核验明细</div>', unsafe_allow_html=True)
        st.dataframe(
            df, use_container_width=True, hide_index=True,
            column_config={
                "核验字段": st.column_config.TextColumn(width="medium"),
                "评审定稿版": st.column_config.TextColumn(width="large"),
                "用印版": st.column_config.TextColumn(width="large"),
                "核验结果": st.column_config.TextColumn(width="medium")
            }
        )
        if bad:
            st.error(f"发现 {bad} 项实质内容差异，请重点复核后再进入用印流程。")
        elif pending:
            st.warning(f"未发现已提取字段的实质差异，但有 {pending} 项未能可靠提取，需人工核对原文。")
        else:
            st.success("已提取的关键条款均一致。若存在格式差异，系统已按非实质差异处理；仍建议审批人员完成最终确认。")
        st.download_button(
            "下载合同核验报告CSV",
            df.to_csv(index=False).encode("utf-8-sig"),
            "合同版本核验报告.csv"
        )
        with st.expander("查看两份合同的原始解析文本"):
            l, r = st.columns(2)
            with l:
                st.markdown("**评审定稿版**")
                st.text(st.session_state.contract_raw_pair[0][:16000])
            with r:
                st.markdown("**用印版**")
                st.text(st.session_state.contract_raw_pair[1][:16000])

elif page == "Invoice/PO识别":
    st.subheader("Invoice / PO附件识别")
    a, b = st.columns(2)
    with a:
        inv = st.file_uploader("上传Invoice", type=["pdf", "docx", "xlsx", "png", "jpg", "jpeg", "txt"], key="inv")
    with b:
        po = st.file_uploader("上传PO", type=["pdf", "docx", "xlsx", "png", "jpg", "jpeg", "txt"], key="po")
    if st.button("识别上传文件", type="primary") and (inv or po):
        try:
            if inv:
                st.session_state.invf = fields(parse(inv))
            if po:
                st.session_state.pof = fields(parse(po))
            st.success("已根据实际上传文件内容完成解析和规则提取。")
        except Exception as e:
            st.error(str(e))
    a, b = st.columns(2)
    if "invf" in st.session_state:
        with a:
            st.markdown("**Invoice识别结果**")
            show(st.session_state.invf)
    if "pof" in st.session_state:
        with b:
            st.markdown("**PO识别结果**")
            show(st.session_state.pof)
    if "invf" in st.session_state and "pof" in st.session_state:
        st.markdown('<div class="section-title">Invoice与PO交叉核验</div>', unsafe_allow_html=True)
        st.dataframe(
            cmp(st.session_state.invf, st.session_state.pof, [("供应商", "供应商/乙方"), ("金额", "金额（元）"), ("数量", "数量")]),
            use_container_width=True, hide_index=True
        )

elif page == "审批信息核验":
    inv = st.session_state.get("invf", {})
    po = st.session_state.get("pof", {})
    st.subheader("附件信息与审批表单核验")
    st.write("请先在Invoice/PO识别页上传并识别文件。")
    if inv or po:
        src = inv or po
        with st.form("approval"):
            supplier = st.text_input("审批表单-供应商", value=src.get("供应商/乙方", ""))
            amount = st.text_input("审批表单-金额（元）", value=src.get("金额（元）", ""))
            qty = st.text_input("审批表单-数量", value=po.get("数量", inv.get("数量", "")))
            go = st.form_submit_button("执行自动核验", type="primary")
        if go:
            rows = []
            for label, k, v in [("供应商", "供应商/乙方", supplier), ("金额", "金额（元）", amount), ("数量", "数量", qty)]:
                actual = src.get(k, "")
                if not actual or not v:
                    s = "信息缺失"
                elif k == "金额（元）":
                    try:
                        s = "一致" if abs(float(actual.replace(",", "")) - float(v.replace(",", ""))) < .01 else "不一致"
                    except Exception:
                        s = "需人工确认"
                else:
                    s = "一致" if normalize_for_compare(actual, label) == normalize_for_compare(v, label) else "不一致"
                rows.append([label, actual or "未识别", v or "未填写", s])
            st.session_state.chk = pd.DataFrame(rows, columns=["字段", "附件识别值", "审批表单值", "结果"])
        if "chk" in st.session_state:
            st.dataframe(st.session_state.chk, use_container_width=True, hide_index=True)
            n = (st.session_state.chk["结果"] != "一致").sum()
            if n:
                st.warning(f"{n}项需人工复核")
            else:
                st.success("覆盖字段核验一致，请审批人最终确认")
            st.download_button(
                "下载核验结果",
                st.session_state.chk.to_csv(index=False).encode("utf-8-sig"),
                "核验结果.csv"
            )
    else:
        st.info("暂无附件识别结果。")

elif page == "合同执行台账":
    st.subheader("合同执行节点台账")
    if "milestones" not in st.session_state:
        st.session_state.milestones = []
    with st.form("milestone"):
        name = st.text_input("合同名称", "办公设备采购合同")
        party = st.text_input("签约方", "华东办公设备有限公司")
        delivery = st.date_input("交付日期", date.today())
        payment = st.date_input("付款日期", date.today())
        warranty = st.date_input("质保到期日", date.today())
        add = st.form_submit_button("加入台账")
    if add:
        st.session_state.milestones.append([name, party, delivery.isoformat(), payment.isoformat(), warranty.isoformat()])
    if st.session_state.milestones:
        df = pd.DataFrame(
            st.session_state.milestones,
            columns=["合同名称", "签约方", "交付日期", "付款日期", "质保到期日"]
        )
        st.dataframe(df, use_container_width=True, hide_index=True)
        alerts = []
        for r in st.session_state.milestones:
            for label, ds in [("交付", r[2]), ("付款", r[3]), ("质保", r[4])]:
                delta = (date.fromisoformat(ds) - date.today()).days
                if delta < 0 or delta <= 7:
                    alerts.append([r[0], label, ds, "逾期" if delta < 0 else f"{delta}天内到期"])
        if alerts:
            st.warning("节点预警")
            st.dataframe(pd.DataFrame(alerts, columns=["合同", "节点", "日期", "状态"]), hide_index=True)
    else:
        st.info("暂无台账。")

else:
    st.subheader("使用说明与能力边界")
    st.markdown("""
**当前已实现：** 实际读取可搜索文本PDF、DOCX、XLSX、TXT；合同关键字段提取；合同评审版与用印版关键条款比对；空格、换行、全半角和常见标点归一化；Invoice/PO字段识别及表单核验；合同节点临期/逾期提示。

**合同比对规则：** 对排版空格、换行、全半角和常见标点差异进行归一化；数字、金额、期限、否定词及条款内容仍参与比较。两侧无法提取的字段显示“待人工确认”，不会直接当作内容不一致。

**当前限制：** 当前使用本地关键词/正则规则，不调用大模型API；条款表达方式不符合已配置标签时可能漏提；合同条款可能跨段落或复杂表格，需人工确认；当前比对的是已提取字段，不等同于全文逐字比对或法律审查；未对接金蝶、用印系统或消息通知；扫描件OCR需安装Tesseract及中文语言包。

**初赛演示：** 上传两份合同样例做版本核验；观察“质保期限”字段是否一致；再观察“付款条件”如有实质差异是否提示不一致。可另将用印版质保期限改为“验收合格之日起18个月”，验证系统能够识别期限变化。
""")

st.divider()
st.caption("AI智能审批助手 v2.1｜本地文件解析与规则核验｜识别结果仅作辅助审核，最终以原始合同及人工审查为准")