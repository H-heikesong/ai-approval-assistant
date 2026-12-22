import streamlit as st, pandas as pd, re, io
from datetime import date
st.set_page_config(page_title="AI智能审批助手",page_icon="📑",layout="wide")
def docx_text(b):
 from docx import Document
 d=Document(io.BytesIO(b)); x=[p.text for p in d.paragraphs if p.text.strip()]
 for t in d.tables:
  x += [" | ".join(c.text for c in r.cells) for r in t.rows]
 return "\n".join(x)
def xlsx_text(b):
 from openpyxl import load_workbook
 w=load_workbook(io.BytesIO(b),data_only=True); x=[]
 for s in w:
  x.append("[工作表:"+s.title+"]")
  for r in s.iter_rows(values_only=True):
   v=[str(c).strip() for c in r if c is not None and str(c).strip()]
   if v:x.append(" | ".join(v))
 return "\n".join(x)
def pdf_text(b):
 import fitz
 d=fitz.open(stream=b,filetype="pdf"); out=[]
 for i,p in enumerate(d):
  t=p.get_text().strip()
  if t:out.append(f"[第{i+1}页]\n"+t)
  else:
   try:
    import pytesseract
    from PIL import Image
    pix=p.get_pixmap(matrix=fitz.Matrix(2,2),alpha=False)
    t=pytesseract.image_to_string(Image.open(io.BytesIO(pix.tobytes("png"))),lang="chi_sim+eng")
    out.append(t or "[OCR未识别到文字]")
   except:out.append("[扫描PDF需安装Tesseract OCR及chi_sim中文语言包]")
 return "\n".join(out)
def parse(f):
 b=f.getvalue(); n=f.name.lower()
 if n.endswith(".pdf"):return pdf_text(b)
 if n.endswith(".docx"):return docx_text(b)
 if n.endswith(".xlsx"):return xlsx_text(b)
 if n.endswith((".png",".jpg",".jpeg",".tif",".tiff",".bmp")):
  from PIL import Image
  try:
   import pytesseract
   return pytesseract.image_to_string(Image.open(io.BytesIO(b)),lang="chi_sim+eng")
  except:raise ValueError("图片OCR需安装Tesseract及chi_sim中文语言包，详见README。")
 if n.endswith(".txt"):return b.decode("utf-8",errors="ignore")
 raise ValueError("支持PDF/DOCX/XLSX/图片/TXT；旧版DOC/XLS请另存为新格式。")
def get(p,t):
 for x in p:
  m=re.search(x,t,re.I)
  if m:return re.sub(r"\s+"," ",m.group(1)).strip()
 return ""
def fields(t):
 t=t.replace("：",":").replace("，",",")
 return {
 "合同名称":get([r"(?:合同名称|项目名称)\s*[:|]?\s*([^\n|,，]{2,60})"],t),
 "甲方/采购方":get([r"(?:采购方|甲方|买方)\s*[:|]?\s*([^\n|,，]{2,50})"],t),
 "供应商/乙方":get([r"(?:供应商名称|供应商|乙方|卖方)\s*[:|]?\s*([^\n|,，]{2,50})"],t),
 "单据编号":get([r"(?:发票号码|Invoice\s*(?:No\.?|Number)|PO编号|订单编号|单据编号)\s*[:|]?\s*([A-Za-z0-9\-_/]{4,45})"],t),
 "金额（元）":get([r"(?:价税合计|含税总金额|合同金额|发票金额|总金额|金额)\s*[:|]?\s*(?:人民币|RMB|CNY|¥)?\s*([0-9][0-9,]*(?:\.\d{1,2})?)"],t).replace(",",""),
 "数量":get([r"(?:采购数量|数量|Qty)\s*[:|]?\s*([0-9]+(?:\.[0-9]+)?)"],t),
 "签署/单据日期":get([r"(?:签署日期|签订日期|开票日期|发票日期|日期)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"],t),
 "交付日期":get([r"(?:要求交付日期|交付日期|交货日期|交付时间)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"],t),
 "质保期限":get([r"(?:质保期限|质保期|保修期)\s*[:|]?\s*([^\n|,，。]{1,30})"],t),
 "付款条件":get([r"(?:付款条件|付款方式|支付条件)\s*[:|]?\s*([^\n|。]{2,100})"],t),
 "商品/服务名称":get([r"(?:商品名称|货物名称|产品名称|服务名称|Item)\s*[:|]?\s*([^\n|,，]{2,60})"],t)
 }
def show(f):
 st.dataframe(pd.DataFrame([{"字段":k,"识别结果":v or "未识别"} for k,v in f.items()]),use_container_width=True,hide_index=True)
def cmp(a,b,keys):
 rows=[]
 for label,k in keys:
  x,y=a.get(k,""),b.get(k,"")
  s="双方均未识别" if not x and not y else "信息缺失" if not x or not y else "一致" if str(x).strip().lower()==str(y).strip().lower() else "不一致"
  rows.append([label,x or "未识别",y or "未识别",s])
 return pd.DataFrame(rows,columns=["字段","文件A","文件B/表单","结果"])
st.title("📑 AI智能审批助手")
st.caption("企业审批辅助平台 | 真实文件解析 · 关键字段提取 · 规则核验")
st.warning("本版本不调用外部大模型API。使用本地文档解析和关键词/正则规则提取；图片/扫描PDF需额外安装OCR。请仅使用虚构或脱敏文件。")
page=st.sidebar.radio("功能导航",["工作台总览","合同字段提取","合同版本比对","Invoice/PO识别","审批信息核验","合同执行台账","使用说明"])
if page=="工作台总览":
 a,b,c,d=st.columns(4);a.metric("业务模块","6");b.metric("文件解析","本地");c.metric("外部API费用","0");d.metric("金蝶接口","未连接")
 st.subheader("业务流程");st.markdown("**上传文件 → 本地解析 → 字段提取 → 规则核验 → 异常提示 → 人工确认**")
 st.info("推荐演示：上传Invoice与PO，查看真实提取结果；将审批金额修改为130000，展示自动发现差异。")
 st.write("支持：可搜索文本PDF、DOCX、XLSX、TXT；图片和扫描PDF需配置Tesseract OCR。")
elif page=="合同字段提取":
 f=st.file_uploader("上传合同",type=["pdf","docx","xlsx","txt"])
 if f and st.button("解析合同并提取字段",type="primary"):
  try:
   t=parse(f); st.session_state.cf=fields(t);st.session_state.ct=t;st.success(f"实际读取文件 {f.name}，提取文本 {len(t)} 字符")
  except Exception as e:st.error(str(e))
 if "cf" in st.session_state:
  show(st.session_state.cf)
  with st.expander("查看原始解析文本"):st.text(st.session_state.ct[:20000])
  st.download_button("下载CSV",pd.DataFrame([st.session_state.cf]).to_csv(index=False).encode("utf-8-sig"),"合同字段.csv")
elif page=="合同版本比对":
 a,b=st.columns(2)
 with a:f1=st.file_uploader("评审定稿版本",type=["pdf","docx","txt"],key="r")
 with b:f2=st.file_uploader("用印版本",type=["pdf","docx","txt"],key="s")
 if f1 and f2 and st.button("解析并比对",type="primary"):
  try:
   x,y=fields(parse(f1)),fields(parse(f2))
   st.session_state.diff=cmp(x,y,[(k,k) for k in ["合同名称","甲方/采购方","供应商/乙方","金额（元）","交付日期","质保期限","付款条件"]])
  except Exception as e:st.error(str(e))
 if "diff" in st.session_state:
  st.dataframe(st.session_state.diff,use_container_width=True,hide_index=True)
  if (st.session_state.diff["结果"]=="不一致").any():st.error("发现字段差异，请人工复核。")
  else:st.info("未发现已覆盖字段差异，不代表全文法律条款完全一致。")
elif page=="Invoice/PO识别":
 a,b=st.columns(2)
 with a:inv=st.file_uploader("上传Invoice",type=["pdf","docx","xlsx","png","jpg","jpeg","txt"],key="inv")
 with b:po=st.file_uploader("上传PO",type=["pdf","docx","xlsx","png","jpg","jpeg","txt"],key="po")
 if st.button("识别上传文件",type="primary") and (inv or po):
  try:
   if inv:st.session_state.invf=fields(parse(inv))
   if po:st.session_state.pof=fields(parse(po))
   st.success("已根据实际上传文件内容完成解析和规则提取。")
  except Exception as e:st.error(str(e))
 a,b=st.columns(2)
 if "invf" in st.session_state:
  with a:st.markdown("#### Invoice");show(st.session_state.invf)
 if "pof" in st.session_state:
  with b:st.markdown("#### PO");show(st.session_state.pof)
 if "invf" in st.session_state and "pof" in st.session_state:
  st.subheader("Invoice与PO交叉核验")
  st.dataframe(cmp(st.session_state.invf,st.session_state.pof,[("供应商","供应商/乙方"),("金额","金额（元）"),("数量","数量")]),use_container_width=True,hide_index=True)
elif page=="审批信息核验":
 inv=st.session_state.get("invf",{});po=st.session_state.get("pof",{})
 st.write("先在Invoice/PO识别页上传并识别文件。")
 if inv or po:
  src=inv or po
  with st.form("approval"):
   supplier=st.text_input("审批表单-供应商",value=src.get("供应商/乙方",""))
   amount=st.text_input("审批表单-金额（元）",value=src.get("金额（元）",""))
   qty=st.text_input("审批表单-数量",value=po.get("数量",inv.get("数量","")))
   go=st.form_submit_button("执行自动核验",type="primary")
  if go:
   rows=[]
   for label,k,v in [("供应商","供应商/乙方",supplier),("金额","金额（元）",amount),("数量","数量",qty)]:
    actual=src.get(k,"")
    if not actual or not v:s="信息缺失"
    elif k=="金额（元）":
     try:s="一致" if abs(float(actual.replace(",",""))-float(v.replace(",","")))<.01 else "不一致"
     except:s="需人工确认"
    else:s="一致" if actual.strip().lower()==v.strip().lower() else "不一致"
    rows.append([label,actual or "未识别",v or "未填写",s])
   st.session_state.chk=pd.DataFrame(rows,columns=["字段","附件识别值","审批表单值","结果"])
  if "chk" in st.session_state:
   st.dataframe(st.session_state.chk,use_container_width=True,hide_index=True)
   n=(st.session_state.chk["结果"]!="一致").sum()
   if n:st.error(f"{n}项需人工复核")
   else:st.success("覆盖字段核验一致，请审批人最终确认")
   st.download_button("下载核验结果",st.session_state.chk.to_csv(index=False).encode("utf-8-sig"),"核验结果.csv")
 else:st.info("暂无附件识别结果。")
elif page=="合同执行台账":
 if "milestones" not in st.session_state:st.session_state.milestones=[]
 with st.form("milestone"):
  name=st.text_input("合同名称","办公设备采购合同");party=st.text_input("签约方","华东办公设备有限公司")
  delivery=st.date_input("交付日期",date.today());payment=st.date_input("付款日期",date.today());warranty=st.date_input("质保到期日",date.today())
  add=st.form_submit_button("加入台账")
 if add:st.session_state.milestones.append([name,party,delivery.isoformat(),payment.isoformat(),warranty.isoformat()])
 if st.session_state.milestones:
  df=pd.DataFrame(st.session_state.milestones,columns=["合同名称","签约方","交付日期","付款日期","质保到期日"]);st.dataframe(df,use_container_width=True,hide_index=True)
  alerts=[]
  for r in st.session_state.milestones:
   for label,ds in [("交付",r[2]),("付款",r[3]),("质保",r[4])]:
    delta=(date.fromisoformat(ds)-date.today()).days
    if delta<0 or delta<=7:alerts.append([r[0],label,ds,"逾期" if delta<0 else f"{delta}天内到期"])
  if alerts:st.warning("节点预警");st.dataframe(pd.DataFrame(alerts,columns=["合同","节点","日期","状态"]),hide_index=True)
 else:st.info("暂无台账。")
else:
 st.subheader("能力边界与说明")
 st.markdown("""
**真实实现：** 实际读取可搜索文本PDF、DOCX、XLSX、TXT；基于文件实际文本提取预设字段；对上传文件覆盖字段进行比较；附件值与审批表单值规则核验；合同节点台账与临期/逾期提示。

**当前限制：** 不调用大模型API，字段提取基于关键词/正则规则，不具备复杂语义理解；图片和扫描PDF需安装Tesseract OCR及中文语言包；不支持旧版DOC/XLS；字段别名或版式变化可能漏提；合同比对不是全文法律审查；未对接金蝶、用印或消息通知。最终结果需人工复核。

**初赛演示：** 先上传samples中的Invoice与PO；再把审批金额改成130000，执行核验；上传两份合同版本查看付款条件差异；最后添加合同节点看预警。
""")
st.divider();st.caption("AI智能审批助手 v2.0 | 本地文件解析与规则核验 | 人工审核为最终依据")
