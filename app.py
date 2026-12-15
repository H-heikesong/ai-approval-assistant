import streamlit as st
import pandas as pd
from datetime import date, timedelta
from difflib import unified_diff

st.set_page_config(page_title="AI智能审批助手", page_icon="📑", layout="wide")

# ---------- Demo data (simulated; no real AI/OCR is called) ----------
CONTRACT_FIELDS = {
    "合同名称": "办公设备采购合同",
    "甲方/采购方": "示例科技有限公司",
    "乙方/供应商": "华东办公设备有限公司",
    "合同金额（元）": 128000.00,
    "采购数量": 40,
    "签署日期": "2026-12-01",
    "交付日期": "2027-01-15",
    "交付条件": "送货至甲方指定地点，现场验收",
    "质保期限": "验收合格之日起12个月",
    "付款条件": "验收合格后30日内支付合同金额的100%"
}
INVOICE_FIELDS = {
    "供应商": "华东办公设备有限公司",
    "发票号码": "INV-DEMO-20261208",
    "发票日期": "2026-12-08",
    "金额（元）": 128000.00,
    "税额（元）": 14796.46,
    "价税合计（元）": 128000.00,
    "币种": "CNY"
}
PO_FIELDS = {
    "采购方": "示例科技有限公司",
    "供应商": "华东办公设备有限公司",
    "PO编号": "PO-DEMO-20261128",
    "商品名称": "商用显示器",
    "数量": 40,
    "含税总金额（元）": 128000.00,
    "要求交付日期": "2027-01-15"
}
FORM_FIELDS = {
    "供应商": "华东办公设备有限公司",
    "发票号码": "INV-DEMO-20261208",
    "PO编号": "PO-DEMO-20261128",
    "金额（元）": 128000.00,
    "数量": 40,
    "交付日期": "2027-01-15"
}

def money(v):
    try:
        return f"¥{float(v):,.2f}"
    except Exception:
        return str(v)

def header():
    st.title("📑 AI智能审批助手")
    st.caption("合同管理 · 单据识别 · 自动核验 · 风险预警  |  企业审批辅助Demo")
    st.info("演示环境：当前使用预置模拟数据与规则模拟识别结果，不调用真实AI/OCR，也未连接金蝶。请勿上传真实合同、发票或个人/商业敏感信息。")

def sidebar():
    st.sidebar.title("工作台")
    st.sidebar.caption("AI智能审批助手 · Demo v1.0")
    page = st.sidebar.radio("功能导航", [
        "工作台总览", "合同智能审核", "Invoice智能识别", "PO智能识别",
        "自动核验中心", "合同执行监控", "使用说明"
    ])
    st.sidebar.divider()
    st.sidebar.metric("待处理核验", "03")
    st.sidebar.metric("本月合同", "12")
    st.sidebar.metric("风险提醒", "02")
    st.sidebar.caption("当前版本：本地模拟演示")
    return page

def show_upload(label, key, types=("pdf","docx","doc","xlsx","xls","csv","txt")):
    f = st.file_uploader(label, type=list(types), key=key)
    if f:
        st.success(f"已选择文件：{f.name}（{f.size:,} bytes）")
    return f

def render_dict(data, title):
    st.subheader(title)
    df = pd.DataFrame([{"字段": k, "识别结果": v} for k,v in data.items()])
    st.dataframe(df, use_container_width=True, hide_index=True)

def dashboard():
    st.subheader("工作台总览")
    c1,c2,c3,c4 = st.columns(4)
    c1.metric("待审批事项", "08", "+2")
    c2.metric("待核验单据", "03", "模拟数据")
    c3.metric("合同执行中", "12")
    c4.metric("待处理预警", "02", delta="-1")
    st.subheader("近期审批任务")
    tasks = pd.DataFrame([
        ["合同评审", "办公设备采购合同", "商务部", "待核验", "中"],
        ["Invoice核验", "INV-DEMO-20261208", "财务部", "存在差异待确认", "高"],
        ["PO信息核验", "PO-DEMO-20261128", "采购部", "核验通过", "低"],
        ["合同履约", "软件服务采购合同", "商务部", "临近交付", "中"],
    ], columns=["任务类型","业务单据","发起部门","当前状态","风险等级"])
    st.dataframe(tasks, use_container_width=True, hide_index=True)
    st.subheader("业务处理流程")
    st.markdown("**上传文件** → **AI字段识别（模拟）** → **审批信息核对** → **异常提示** → **人工确认并处理**")

def contract_review():
    st.subheader("合同智能审核")
    st.write("支持展示合同核心字段提取，以及评审定稿版本与用印版本的差异比对。")
    c1,c2 = st.columns(2)
    with c1:
        f1 = show_upload("上传合同评审定稿版本", "contract_final")
    with c2:
        f2 = show_upload("上传合同用印版本", "contract_seal")
    if st.button("开始合同识别与版本比对", type="primary"):
        st.session_state["contract_ran"] = True
        st.session_state["contract_files"] = (f1.name if f1 else "示例合同_评审定稿版.pdf", f2.name if f2 else "示例合同_用印版.pdf")
    if st.session_state.get("contract_ran"):
        st.success("演示识别完成：以下为预置样例结果，并非根据上传文件真实解析。")
        render_dict(CONTRACT_FIELDS, "合同核心字段提取结果")
        st.subheader("版本差异比对")
        diff = pd.DataFrame([
            ["合同金额", "128,000元", "128,000元", "一致", "通过"],
            ["交付日期", "2027-01-15", "2027-01-15", "一致", "通过"],
            ["质保期限", "12个月", "12个月", "一致", "通过"],
            ["付款条件", "验收后30日内付款", "验收后15日内付款", "存在差异", "需人工复核"],
        ], columns=["比对字段","评审定稿版本","用印版本","比对结果","建议"])
        st.dataframe(diff, use_container_width=True, hide_index=True)
        st.warning("发现1处条款差异：付款期限由30日变更为15日。建议暂停自动流转，提交法务/商务人员确认。")
        st.caption("演示说明：实际版本比对需接入文档解析/OCR能力，并对文本进行段落级差异分析。")

def invoice_page():
    st.subheader("Invoice智能识别")
    f = show_upload("上传Invoice文件", "invoice_file")
    if st.button("识别Invoice信息", type="primary"):
        st.session_state["invoice_ran"] = True
    if st.session_state.get("invoice_ran"):
        st.success("演示识别完成：展示预置模拟字段。")
        render_dict(INVOICE_FIELDS, "Invoice关键信息")
        st.caption("实际接入后，将从上传文件中提取供应商、发票号码、日期、金额、税额及币种等字段。")

def po_page():
    st.subheader("PO智能识别")
    f = show_upload("上传PO文件", "po_file")
    if st.button("识别PO信息", type="primary"):
        st.session_state["po_ran"] = True
    if st.session_state.get("po_ran"):
        st.success("演示识别完成：展示预置模拟字段。")
        render_dict(PO_FIELDS, "PO关键信息")
        st.caption("实际接入后，将从上传文件中提取采购方、供应商、PO编号、商品、数量、金额及交付日期等字段。")

def reconciliation():
    st.subheader("自动核验中心")
    st.write("模拟将Invoice、PO附件识别结果与审批表单字段进行交叉核对。")
    st.markdown("**当前演示样例：** 供应商、发票号码、PO编号、金额、数量、交付日期。")
    if "form_amount" not in st.session_state:
        st.session_state.form_amount = 128000.0
    if "form_qty" not in st.session_state:
        st.session_state.form_qty = 40
    if "form_supplier" not in st.session_state:
        st.session_state.form_supplier = FORM_FIELDS["供应商"]
    if "form_date" not in st.session_state:
        st.session_state.form_date = date(2027,1,15)
    with st.form("approval_form"):
        st.text_input("审批表单-供应商", key="form_supplier")
        st.number_input("审批表单-金额（元）", min_value=0.0, step=1000.0, key="form_amount")
        st.number_input("审批表单-数量", min_value=0, step=1, key="form_qty")
        st.date_input("审批表单-交付日期", key="form_date")
        run = st.form_submit_button("执行自动核验", type="primary")
    if run:
        checks = [
            ["供应商", INVOICE_FIELDS["供应商"], st.session_state.form_supplier, INVOICE_FIELDS["供应商"] == st.session_state.form_supplier],
            ["金额", money(INVOICE_FIELDS["金额（元）"]), money(st.session_state.form_amount), abs(INVOICE_FIELDS["金额（元）"]-st.session_state.form_amount)<0.01],
            ["数量", str(PO_FIELDS["数量"]), str(st.session_state.form_qty), PO_FIELDS["数量"] == st.session_state.form_qty],
            ["交付日期", PO_FIELDS["要求交付日期"], st.session_state.form_date.isoformat(), PO_FIELDS["要求交付日期"] == st.session_state.form_date.isoformat()],
        ]
        df = pd.DataFrame([[a,b,c,"一致" if d else "不一致","通过" if d else "需人工复核"] for a,b,c,d in checks],
                          columns=["核验字段","附件识别值","审批表单值","核验结果","处理建议"])
        st.session_state["recon_df"] = df
    if "recon_df" in st.session_state:
        df = st.session_state["recon_df"]
        st.dataframe(df, use_container_width=True, hide_index=True)
        bad = int((df["核验结果"]=="不一致").sum())
        if bad:
            st.error(f"发现 {bad} 项不一致，请人工复核后再提交审批。")
        else:
            st.success("所有演示核验字段均一致。建议仍由审批人完成最终确认。")
        st.download_button("下载核验结果CSV", df.to_csv(index=False).encode("utf-8-sig"),
                           file_name="AI智能审批核验结果.csv", mime="text/csv")

def monitoring():
    st.subheader("合同执行监控")
    st.write("通过合同关键日期模拟合同交付、付款及质保节点提醒。")
    rows = [
        ["办公设备采购合同","华东办公设备有限公司","交付验收","2027-01-15","待执行","正常"],
        ["软件服务采购合同","示例云服务有限公司","付款节点","2026-12-20","待付款","临近到期"],
        ["设备维保合同","示例运维有限公司","质保到期","2026-12-18","质保中","即将到期"],
        ["咨询服务合同","示例咨询有限公司","项目交付","2026-12-10","待确认","逾期待处理"],
    ]
    df = pd.DataFrame(rows, columns=["合同名称","签约方","关键节点","计划日期","执行状态","预警状态"])
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.subheader("预警规则（演示）")
    st.markdown("- 距离节点日期 **7天以内**：临近到期提醒。  \n- 超过计划日期且未完成：逾期预警。  \n- 关键字段缺失：提示补充合同台账。")
    st.caption("当前预警为预置样例，不会实际发送邮件、短信或飞书通知。")

def instructions():
    st.subheader("使用说明与部署信息")
    st.markdown("""
### Demo使用方式
1. 从左侧菜单进入对应功能。
2. 可上传任意测试文件以展示上传交互；当前版本不会读取文件内容。
3. 点击识别/比对按钮，查看预置样例结果。
4. 进入“自动核验中心”，修改审批表单金额、数量或供应商，再点击“执行自动核验”，观察异常提示。
5. 进入“合同执行监控”查看交付、付款和质保节点样例。

### 当前版本边界
- 当前为**交互式模拟Demo**，不调用真实AI模型或OCR。
- 上传文件仅用于展示上传流程，识别结果来自代码内置的模拟数据。
- 未连接金蝶，不会读取或写入金蝶审批单据。
- 未实现真实合同法律审查、自动用印、真实消息通知。
- 结果仅用于产品演示，不构成合同、财务或法律审核结论。

### 后续接入真实AI的建议
1. 接入OCR/文档解析服务，读取PDF、图片、Word、Excel内容。
2. 使用大模型按固定JSON Schema抽取字段，并保留原文页码/段落定位。
3. 建立确定性核验规则：金额、数量、日期、编号等优先用程序比对；语义条款差异由AI辅助解释。
4. 接入金蝶开放平台/API，按最小权限获取审批表单和附件；先只读，验证稳定后再考虑回写。
5. 配置人工复核、日志留痕、权限控制、数据脱敏及密钥管理。
""")

header()
page = sidebar()
if page == "工作台总览":
    dashboard()
elif page == "合同智能审核":
    contract_review()
elif page == "Invoice智能识别":
    invoice_page()
elif page == "PO智能识别":
    po_page()
elif page == "自动核验中心":
    reconciliation()
elif page == "合同执行监控":
    monitoring()
else:
    instructions()

st.divider()
st.caption("AI智能审批助手 Demo v1.0 · 仅供功能演示 · 人工审核为最终依据")
