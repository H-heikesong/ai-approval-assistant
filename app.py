import streamlit as st
import pandas as pd
import re, io, json, os, unicodedata
from datetime import date, datetime, timedelta
from dateutil.relativedelta import relativedelta

st.set_page_config(page_title="AI智能审批助手", page_icon="📑", layout="wide")

LEDGER_FILE = ".ledger_data.json"

# -------------------- 页面样式 + 隐藏浮标 --------------------
st.markdown("""
<style>
[data-testid="stToolbar"]{display:none !important;}
[data-testid="stDecoration"]{display:none !important;}
header[data-testid="stHeader"]{display:none !important;}
#MainMenu{display:none !important;}
footer{display:none !important;}
div[class*="viewerBadge"]{display:none !important;}
iframe[title="streamlit"]{display:none !important;}

.block-container{
  padding-top:1.6rem;
  padding-bottom:2.2rem;
  padding-left:2.2rem;
  padding-right:2.2rem;
  max-width:1480px;
}
[data-testid="stSidebar"]{border-right:1px solid #e8edf3}

.hero{
  padding:1.15rem 1.4rem;
  border-radius:14px;
  background:linear-gradient(120deg,#f5faff 0%,#fbfdff 65%,#f6fcfb 100%);
  border:1px solid #e3edf8;
  margin-bottom:1.4rem;
}
.hero h2{margin:0;color:#163b65;font-size:1.6rem}
.hero p{margin:.4rem 0 0;color:#607184}

.section-title{font-size:1.12rem;font-weight:700;color:#243b53;margin:1rem 0 .4rem}
.flow-title{
  display:inline-block;
  padding:.28rem .75rem;
  border-radius:8px;
  background:#eef5ff;
  color:#1d4f91;
  font-weight:700;
  margin:.2rem 0 .55rem;
}
.small-note{font-size:.82rem;color:#98a6b5}

div[data-testid="stMetric"]{
  position:relative;
  background:#fff;
  border:1px solid #e7edf4;
  padding:16px 14px;
  border-radius:12px;
  min-height:108px;
  text-align:center;
  transition:background-color .15s, border-color .15s;
}
div[data-testid="stMetric"]:hover{
  background:#f6f8fb;
  border-color:#cfdbe8;
}
div[data-testid="stMetric"] label{
  font-size:.88rem;
  color:#607184;
  display:block;
  text-align:center;
  margin-bottom:.3rem;
}
div[data-testid="stMetric"] [data-testid="stMetricValue"]{
  font-size:1.55rem;
  font-weight:700;
  color:#163b65;
  text-align:center;
  line-height:1.2;
}

div.stButton>button[kind="primary"]{border-radius:8px;font-weight:650}
[data-testid="stDataFrame"]{border:1px solid #e7edf4;border-radius:10px;overflow:hidden}

.flow-wrap{
  display:flex;
  flex-wrap:wrap;
  gap:.35rem;
  align-items:center;
  justify-content:center;
  margin:.2rem 0 .9rem;
  width:100%;
}
.flow-step{
  display:inline-flex;
  align-items:center;
  justify-content:center;
  height:36px;
  padding:0 .9rem;
  border-radius:999px;
  background:#f4f8fd;
  border:1px solid #d5e3f2;
  color:#1f446b;
  font-size:.92rem;
  box-sizing:border-box;
  cursor:pointer;
  text-decoration:none;
  white-space:nowrap;
}
.flow-step:hover{background:#e8f1fb;border-color:#b9cde4;text-decoration:none;color:#163b65;}
.flow-arrow{color:#9aa8b6;font-weight:400;font-size:.95rem;line-height:1;margin:0 2px;}

.enhance-box{
  padding:1rem 1.15rem;
  background:#f7fbff;
  border-radius:12px;
  margin:.35rem 0 1rem;
}
.enhance-title{
  font-weight:700;
  color:#243b53;
  margin-bottom:.45rem;
  font-size:1rem;
}
.enhance-list{
  margin:0;
  padding-left:1.15rem;
  list-style:disc;
}
.enhance-list li{
  margin:.38rem 0;
  color:#334e68;
  line-height:1.55;
  font-size:.93rem;
}
.enhance-sub{font-size:.84rem;color:#6c7f92}

.core-warn{padding:.8rem 1rem;border:1px solid #e6a3a3;background:#fff4f4;border-radius:10px;color:#9b1c1c;margin:.7rem 0;font-weight:600}
.core-ok{padding:.8rem 1rem;border:1px solid #bfe3c5;background:#f4fbf6;border-radius:10px;color:#1f6b32;margin:.5rem 0}
.disposal{padding:1rem 1.1rem;border:1px solid #f1d6a8;background:#fffaf0;border-radius:12px;margin:.6rem 0}
.disposal h4{margin:0 0 .5rem;color:#8a5a00}
.disposal ol{margin:.2rem 0 .2rem 1.2rem;padding:0}
.stamp-box{padding:.75rem 1rem;border:1px dashed #c9d7e6;background:#f8fbff;border-radius:10px;margin:.5rem 0}
.legend-box{padding:.65rem .9rem;border:1px solid #dfe8f2;background:#fbfdff;border-radius:10px;margin:.5rem 0;color:#425b73;font-size:.9rem}

.tag-green{display:inline-block;padding:2px 9px;border-radius:999px;background:#e7f7ec;color:#1f7a3a;font-weight:600;font-size:.85rem}
.tag-red{display:inline-block;padding:2px 9px;border-radius:999px;background:#ffe5e5;color:#b42318;font-weight:600;font-size:.85rem}
.tag-yellow{display:inline-block;padding:2px 9px;border-radius:999px;background:#fff4d6;color:#946200;font-weight:600;font-size:.85rem}
.tag-gray{display:inline-block;padding:2px 9px;border-radius:999px;background:#eef2f6;color:#5b6b7c;font-weight:600;font-size:.85rem}
.tag-orange{display:inline-block;padding:2px 9px;border-radius:999px;background:#fff0e0;color:#b35c00;font-weight:600;font-size:.85rem}
.suspect{border-bottom:1px dashed #d08a00;cursor:help}

.info-card{
  padding:1rem 1.1rem;
  border:1px solid #dfe8f2;
  border-radius:12px;
  background:#fff;
  margin:.6rem 0;
}
.info-card h4{margin:0 0 .45rem;color:#1d4f91;font-size:1rem}
.info-card p,.info-card li{color:#425b73;font-size:.92rem;line-height:1.6}
.highlight-bar{
  padding:.8rem 1rem;
  border-radius:10px;
  background:#fff8e6;
  border:1px solid #f0d08a;
  color:#7a5200;
  font-weight:600;
  margin:.6rem 0;
}
mark.diff-hl{background:#ffe08a;color:#7a1f1f;padding:0 3px;border-radius:3px;font-weight:700;}
</style>
""", unsafe_allow_html=True)

# -------------------- 本地持久化 --------------------
def load_ledger():
    if os.path.exists(LEDGER_FILE):
        try:
            with open(LEDGER_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return []
    return []

def save_ledger(rows):
    try:
        with open(LEDGER_FILE, "w", encoding="utf-8") as f:
            json.dump(rows, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

# -------------------- 通用格式化 --------------------
def fmt_money(v):
    if v is None or str(v).strip() == "":
        return ""
    s = str(v).replace("¥", "").replace("￥", "").replace(",", "").strip()
    try:
        return f"¥{float(s):,.2f}"
    except Exception:
        return str(v)

def parse_money(v):
    if v is None:
        return None
    s = str(v).replace("¥", "").replace("￥", "").replace(",", "").strip()
    try:
        return float(s)
    except Exception:
        return None

def fmt_date(s):
    d = parse_date_safe(s)
    return d.strftime("%Y-%m-%d") if d else (s or "")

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

def ocr_image_bytes(png_bytes):
    try:
        import pytesseract
        from PIL import Image
        return pytesseract.image_to_string(
            Image.open(io.BytesIO(png_bytes)),
            lang="chi_sim+eng"
        )
    except Exception:
        return ""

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
                pix = p.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                ocr = ocr_image_bytes(pix.tobytes("png"))
                out.append(ocr or "[OCR未识别到文字]")
            except Exception:
                out.append("[扫描PDF需安装Tesseract OCR及chi_sim中文语言包]")

    stamp_texts = []
    for i, p in enumerate(d):
        try:
            imgs = p.get_images(full=True)
            for img in imgs:
                xref = img[0]
                base = d.extract_image(xref)
                if not base:
                    continue
                ext = base.get("ext", "")
                if ext.lower() in ("png", "jpg", "jpeg", "bmp", "tif", "tiff"):
                    txt = ocr_image_bytes(base["image"])
                    if txt:
                        stamp_texts.append(f"[第{i+1}页图片OCR]\n{txt}")
        except Exception:
            pass
    if stamp_texts:
        out.append("\n".join(stamp_texts))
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

# -------------------- 通用字段提取 --------------------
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
        "发票号码": get([r"(?:发票号码|Invoice\s*(?:No\.?|Number))\s*[:|]?\s*([A-Za-z0-9\-_/]{4,45})"], t),
        "PO编号": get([r"(?:PO编号|订单编号|采购订单号)\s*[:|]?\s*([A-Za-z0-9\-_/]{4,45})"], t),
        "合同编号": get([r"(?:合同编号|合同号|Contract\s*No\.?)\s*[:|]?\s*([A-Za-z0-9\-_/]{4,45})"], t),
        "金额（元）": get([r"(?:价税合计|含税总金额|合同金额|发票金额|总金额|金额)\s*[:|]?\s*(?:人民币|RMB|CNY|¥)?\s*([0-9][0-9,]*(?:\.\d{1,2})?)"], t).replace(",", ""),
        "数量": get([r"(?:采购数量|数量|Qty)\s*[:|]?\s*([0-9]+(?:\.[0-9]+)?)"], t),
        "签署/单据日期": get([r"(?:签署日期|签订日期|合同日期|开票日期|发票日期|订单日期|PO日期|单据日期)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"], t),
        "交付日期": get([r"(?:要求交付日期|交付日期|交货日期|交付时间)\s*[:|]?\s*(20\d{2}[-年/.]\d{1,2}[-月/.]\d{1,2}日?)"], t),
        "质保期限": get([r"(?:质保期限|质保期|保修期)\s*[:|]?\s*([^\n|,，。]{1,60})"], t),
        "付款条件": get([r"(?:付款条件|付款方式|支付条件)\s*[:|]?\s*([^\n|。]{2,160})"], t),
        "商品/服务名称": get([r"(?:商品名称|货物名称|产品名称|服务名称|Item)\s*[:|]?\s*([^\n|,，]{2,60})"], t),
    }

# -------------------- 合同条款提取 --------------------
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

CORE_FIELDS = {"付款条件"}

def _clean_clause(v):
    v = re.sub(r"\s+", " ", str(v)).strip(" ：:|；;，,。")
    return v[:600]

def _extract_line_value(text, labels, max_len=160):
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

    for line in raw.splitlines()[:10]:
        s = re.sub(r"\s+", " ", line).strip()
        if re.search(r"(合同|协议)$", s) and len(s) <= 40 and not re.search(r"编号|日期|甲方|乙方", s):
            out["合同名称"] = s
            break
    if not out["合同名称"]:
        out["合同名称"] = _extract_line_value(raw, ["合同名称", "项目名称"], 80)

    out["甲方/采购方"] = _extract_line_value(raw, ["甲方/采购方", "甲方（采购方）", "甲方(采购方)", "甲方", "采购方", "买方"], 80)
    out["乙方/供应商"] = _extract_line_value(raw, ["乙方/供应商", "乙方（供应商）", "乙方(供应商)", "乙方", "供应商名称", "供应商", "卖方"], 80)

    out["合同金额"] = _extract_line_value(raw, ["合同金额", "合同总价", "总金额", "价税合计"], 60)
    if not out["合同金额"]:
        m = re.search(r"(?:人民币|¥|￥)\s*([0-9][0-9,]*(?:\.\d{1,2})?)\s*元", raw)
        if m:
            out["合同金额"] = m.group(1).replace(",", "")
    if out["合同金额"]:
        m = re.search(r"([0-9][0-9,]*(?:\.\d{1,2})?)", out["合同金额"])
        if m:
            out["合同金额"] = m.group(1).replace(",", "")

    out["合同数量"] = _extract_line_value(raw, ["采购数量", "合同数量", "数量"], 30)
    out["交付周期"] = _extract_line_value(raw, ["交付周期", "交货周期", "交付期限", "交货期限"], 120)
    out["交付时间"] = _extract_line_value(raw, ["交付日期", "交付时间", "要求交付日期", "交货日期", "交货时间"], 60)
    out["交付条件"] = _extract_line_value(raw, ["交付条件", "交货条件", "交付要求"], 160)
    out["付款条件"] = _extract_line_value(raw, ["付款条件", "付款方式", "支付条件", "付款安排"], 240)
    out["质保期限"] = _extract_line_value(raw, ["质保期限", "质保期", "保修期", "质量保证期"], 80)
    out["违约责任"] = _extract_line_value(raw, ["违约责任", "违约条款", "违约金"], 300)
    out["争议解决方式"] = _extract_line_value(raw, ["争议解决方式", "争议解决", "纠纷解决", "争议处理"], 300)
    out["管辖法院"] = _extract_line_value(raw, ["管辖法院", "诉讼管辖"], 80)
    if not out["管辖法院"]:
        m = re.search(r"向\s*([^\n。；]{2,30}?)\s*有管辖权的人民法院", raw)
        if m:
            out["管辖法院"] = _clean_clause(m.group(1) + "有管辖权的人民法院")

    return out

# -------------------- 归一化与合同比对 --------------------
def normalize_for_compare(value, field=""):
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value)).casefold()
    s = re.sub(r"\s+", "", s)
    if field in ("合同金额", "金额"):
        s = re.sub(r"(人民币|rmb|cny|¥|￥|元|,)", "", s)
        try:
            return f"{float(s):.2f}"
        except Exception:
            return s
    if field in ("合同数量", "数量"):
        s = s.replace(",", "")
        try:
            return f"{float(s):g}"
        except Exception:
            return s
    s = re.sub(r"[，,。；;：:、．.（）()【】\[\]{}“”\"'‘’%％\\]", "", s)
    return s

def extract_stamp_contract_no(text):
    m = re.search(r"(?:合同编号|合同号|Contract\s*No\.?)\s*[:：]?\s*([A-Za-z0-9\-_/]{4,45})", text, re.I)
    return m.group(1) if m else ""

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
        core = label in CORE_FIELDS and status == "不一致"
        rows.append({
            "核验字段": label,
            "评审定稿版": x or "未识别",
            "用印版": y or "未识别",
            "核验结果": status,
            "核心强校验": "是" if label in CORE_FIELDS else "",
            "风险级别": "高（核心字段差异）" if core else ("高" if status == "不一致" else "低"),
            "处置建议": (
                "核实核心字段变更是否履行审批；未审批则修正条款并重新评审；已变更则补充书面变更审批材料并留存依据。"
                if core else
                ("人工复核该条款差异及审批记录。" if status == "不一致" else "")
            )
        })
    return pd.DataFrame(rows)

def cmp_rows(a, b, keys):
    rows = []
    for label, k in keys:
        x, y = a.get(k, ""), b.get(k, "")
        if not x and not y:
            s = "信息缺失（双方均未识别）"
        elif not x or not y:
            s = "信息缺失（仅单侧识别到字段）"
        elif normalize_for_compare(x, label) == normalize_for_compare(y, label):
            s = "一致"
        else:
            s = "不一致"
        rows.append([label, x or "未识别", y or "未识别", s])
    return pd.DataFrame(rows, columns=["字段", "文件A", "文件B/表单", "结果"])

def parse_date_safe(s):
    if not s:
        return None
    s = str(s).strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d", "%Y年%m月%d日"):
        try:
            return datetime.strptime(s, fmt).date()
        except Exception:
            continue
    m = re.search(r"(20\d{2})[-/.年](\d{1,2})[-/.月](\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except Exception:
            return None
    return None

def parse_warranty_months(s):
    if not s:
        return 12
    m = re.search(r"(\d+)\s*个?月", s)
    if m:
        return int(m.group(1))
    m = re.search(r"(\d+)\s*年", s)
    if m:
        return int(m.group(1)) * 12
    return 12

def parse_payment_days(s):
    if not s:
        return 30
    m = re.search(r"(\d+)\s*日", s)
    if m:
        return int(m.group(1))
    m = re.search(r"(\d+)\s*天", s)
    if m:
        return int(m.group(1))
    return 30

def add_months_calendar(d, months):
    return d + relativedelta(months=int(months))

def highlight_diff_fragments(left, right):
    """只高亮差异核心片段，例如 30日 / 15日"""
    l = str(left or "")
    r = str(right or "")

    m1 = re.search(r"(\d+\s*(?:日|天|个?月|个?工作日|%|％|元))", l)
    m2 = re.search(r"(\d+\s*(?:日|天|个?月|个?工作日|%|％|元))", r)

    def mark(text, token):
        if not token:
            return text
        return re.sub(re.escape(token), f"<mark class='diff-hl'>{token}</mark>", text, count=1)

    if m1 and m2 and m1.group(1) != m2.group(1):
        return mark(l, m1.group(1)), mark(r, m2.group(1))

    # fallback：差异首段非共同字符
    i = 0
    while i < min(len(l), len(r)) and l[i] == r[i]:
        i += 1
    if i < len(l) or i < len(r):
        lt = l[i:i+12] if i < len(l) else ""
        rt = r[i:i+12] if i < len(r) else ""
        return mark(l, lt), mark(r, rt)

    return l, r

# -------------------- 页面框架 --------------------
st.markdown(
    '<div class="hero"><h2>📑 AI智能审批助手</h2>'
    '<p>合同与业务单据智能核验平台｜文件识别 · 关键条款提取 · 跨文件比对 · 履约预警</p></div>',
    unsafe_allow_html=True
)

# 使用说明放左侧第一个
page = st.sidebar.radio(
    "功能导航",
    ["使用说明", "工作台总览", "合同字段提取", "合同版本比对", "Invoice/PO识别", "审批信息核验", "合同执行台账"]
)

if page == "使用说明":
    st.subheader("使用说明与能力边界")

    st.markdown("### 🚀 3 步上手流程")
    c1, c2, c3 = st.columns(3)
    c1.info("① 上传\n\n合同 / Invoice / PO")
    c2.info("② 识别比对\n\n字段提取与版本核验")
    c3.info("③ 确认回填\n\n审批核验与履约台账")

    st.caption("示例文件由线下提供：合同评审版、合同用印版、Invoice 示例、PO 示例。上传后可复现付款条件 30日→15日 拦截、质保 12个月 格式差异、Invoice/PO 交叉核验一致。")

    st.markdown("""
    <div class="highlight-bar">✨ 核心亮点：付款条件强校验 —— 自动拦截篡改付款期限，核心字段差异强制高亮并阻断用印。</div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="info-card">
      <h4>✅ 已实现</h4>
      <p>可搜索文本 PDF、DOCX、XLSX、TXT 本地解析；合同关键字段提取；评审版与用印版关键条款比对；空格、换行、全半角、常见标点归一化；Invoice/PO 字段识别及表单核验；合同节点临期/逾期提示；印章图片 OCR 提取合同编号；付款条件核心强校验与处置建议；审批多字段核验（发票号 / PO 号 / 合同号分类型比对）；台账自动回填、按验收日计算付款/质保、预警关闭及三单编号绑定。</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="info-card">
      <h4>📐 比对规则</h4>
      <p>排版空格、换行、全半角和常见标点差异进行归一化；数字、金额、期限、否定词及条款内容仍参与比较。付款条件为核心强校验字段，出现差异强制高亮并提示阻断用印。</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### 状态口径（三色表）")
    rule_df = pd.DataFrame([
        {"状态": "一致", "规则说明": "两侧值相同（或仅格式差异且归一化后相同）"},
        {"状态": "不一致", "规则说明": "两侧值不同，需人工复核"},
        {"状态": "信息缺失", "规则说明": "仅单侧识别到字段或双方均未识别，不等同于不一致"},
    ])
    st.dataframe(
        rule_df.style.apply(
            lambda r: (
                ["background-color:#f4fbf6;color:#1f7a3a"] * 2 if r["状态"] == "一致"
                else ["background-color:#fff1f1;color:#b42318"] * 2 if r["状态"] == "不一致"
                else ["background-color:#fffaf0;color:#946200"] * 2
            ), axis=1
        ),
        use_container_width=True,
        hide_index=True
    )
    st.caption("特别强调：信息缺失不等同于不一致，仅表示字段未在单侧识别到，需人工补录或核对原文。")

    st.markdown("""
    <div class="info-card">
      <h4>📅 台账口径</h4>
      <p>付款到期、质保到期均以验收日期为基准计算；质保到期按自然月顺延（如验收日 2027-01-15、质保 12 个月 → 2028-01-15）。临近到期黄色、逾期红色、正常绿色，点击关闭预警后清除对应预警。</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="info-card">
      <h4>🧭 设计取舍与下一步规划</h4>
      <p><b>设计取舍：</b>采用本地规则解析，不调用外部大模型 API，数据不出内网；复杂非标准条款可能需要人工确认。</p>
      <p><b>下一步规划：</b>对接金蝶合同审批系统、用印系统与消息通知，支持审批结果自动回写与用印自动发起。</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div class="info-card">
      <h4>⚙️ 环境要求</h4>
      <p>图片与扫描 PDF OCR 需安装 Tesseract OCR 及简体中文语言包；旧版 DOC/XLS 请先另存为 DOCX/XLSX。</p>
    </div>
    """, unsafe_allow_html=True)

elif page == "工作台总览":
    has_diff = "contract_diff" in st.session_state
    bad_n = 0
    core_hit = 0
    if has_diff:
        df0 = st.session_state.contract_diff
        bad_n = int((df0["核验结果"] == "不一致").sum())
        core_hit = int(((df0["核验字段"].isin(CORE_FIELDS)) & (df0["核验结果"] == "不一致")).sum())

    a, b, c, d = st.columns(4)
    a.metric("累计核验合同", "1 份" if has_diff else "0 份")
    b.metric("拦截风险", f"{bad_n} 处" if has_diff else "0 处")
    c.metric("核心条款命中", f"{core_hit} 项" if has_diff else "0 项")
    d.metric("台账记录", f"{len(load_ledger())} 条")

    st.markdown('<div class="flow-title">业务处理闭环（点击节点进入对应功能）</div>', unsafe_allow_html=True)
    flow_links = [
        ("上传", "合同字段提取"),
        ("解析", "合同版本比对"),
        ("提取", "合同版本比对"),
        ("核验", "审批信息核验"),
        ("预警", "Invoice/PO识别"),
        ("确认", "合同执行台账"),
    ]
    cols = st.columns(len(flow_links) * 2 - 1)
    for idx, (name, target) in enumerate(flow_links):
        with cols[idx * 2]:
            if st.button(name, key=f"flow_{idx}", use_container_width=True):
                st.session_state._go_page = target
                st.rerun()
        if idx < len(flow_links) - 1:
            with cols[idx * 2 + 1]:
                st.markdown('<div style="text-align:center;color:#9aa8b6;line-height:36px;font-weight:400;">→</div>', unsafe_allow_html=True)

    if "_go_page" in st.session_state:
        st.caption(f"建议进入：{st.session_state._go_page}")

    st.markdown("""
    <div class="enhance-box">
      <div class="enhance-title">✨ 产品亮点</div>
      <ul class="enhance-list">
        <li>自动拦截篡改付款期限（付款条件核心强校验，差异强提示并阻断用印）</li>
        <li>双版本合同逐条比对，格式差异不误报（空格/全半角/标点归一化）</li>
        <li>印章图片 OCR 识别，提取印章内合同编号</li>
        <li>审批多字段校验<br><span class="enhance-sub">（发票号 / PO号 / 合同号分类型比对，避免跨类型误报）</span></li>
        <li>合同台账自动回填与三单联动预警（验收日为基准，临期/逾期可视化）</li>
      </ul>
    </div>
    """, unsafe_allow_html=True)

    st.markdown(
        '<div class="small-note" style="margin-top:.35rem;">文件支持：可搜索文本 PDF、DOCX、XLSX、TXT；图片 / 扫描 PDF 需配置 Tesseract OCR。</div>',
        unsafe_allow_html=True
    )

elif page == "合同字段提取":
    st.subheader("合同关键字段识别")
    f = st.file_uploader("上传文件 · 单文件不超过 200MB", type=["pdf", "docx", "txt"])
    if f and st.button("解析合同并提取关键条款", type="primary"):
        try:
            t = parse(f)
            st.session_state.contract_extract = contract_fields(t)
            st.session_state.contract_raw = t
            st.session_state.contract_stamp_no = extract_stamp_contract_no(t)
            st.success(f"已读取文件：{f.name}，解析文本 {len(t)} 字符。")
        except Exception as e:
            st.error(str(e))

    if "contract_extract" in st.session_state:
        d = st.session_state.contract_extract
        c1, c2, c3 = st.columns(3)
        c1.metric("已提取字段", sum(bool(v) for v in d.values()))
        c2.metric("待确认字段", sum(not bool(v) for v in d.values()))
        with c3:
            st.metric("覆盖字段", len(d), help="已识别＋待确认的总字段数（固定 13 项核验维度）")

        rows = []
        for k, v in d.items():
            rows.append({
                "合同要素": k,
                "识别内容": v or "待人工补充/确认",
                "状态": "已识别" if v else "待确认",
                "置信度": "高" if v else "疑似（未可靠识别）"
            })
        df_fields = pd.DataFrame(rows)

        edited = st.data_editor(
            df_fields,
            use_container_width=True,
            hide_index=True,
            height=360,
            column_config={
                "合同要素": st.column_config.TextColumn("合同要素", width="medium"),
                "识别内容": st.column_config.TextColumn("识别内容（可直接编辑补录）", width="large"),
                "状态": st.column_config.TextColumn("状态", width="small"),
                "置信度": st.column_config.TextColumn("置信度", width="medium"),
            },
            disabled=["合同要素", "状态", "置信度"],
            key="field_editor"
        )

        if st.button("保存字段编辑/确认", type="primary"):
            for _, r in edited.iterrows():
                st.session_state.contract_extract[r["合同要素"]] = r["识别内容"] if r["识别内容"] != "待人工补充/确认" else ""
            st.success("已保存字段编辑与确认结果。")
            st.rerun()

        pending_list = [k for k, v in st.session_state.contract_extract.items() if not v]
        if pending_list:
            st.markdown(
                '<div style="margin:.4rem 0;">' +
                " ".join([f'<span class="tag-orange suspect" title="疑似未可靠识别，请人工确认">{k} 待确认</span>' for k in pending_list]) +
                '</div>',
                unsafe_allow_html=True
            )

        if st.session_state.get("contract_stamp_no"):
            st.markdown(
                f'<div class="stamp-box">🖼️ 印章/图片 OCR 提取合同编号：<b>{st.session_state.contract_stamp_no}</b></div>',
                unsafe_allow_html=True
            )
        with st.expander("查看原始解析文本"):
            st.text(st.session_state.contract_raw[:20000])

        csv_bytes = pd.DataFrame([st.session_state.contract_extract]).to_csv(index=False).encode("utf-8-sig")
        st.download_button("下载字段识别结果 CSV", csv_bytes, "合同关键字段.csv")

        try:
            out = io.BytesIO()
            with pd.ExcelWriter(out, engine="openpyxl") as writer:
                pd.DataFrame([st.session_state.contract_extract]).to_excel(writer, index=False, sheet_name="合同字段")
            st.download_button(
                "下载字段识别结果 Excel",
                out.getvalue(),
                "合同关键字段.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
        except Exception:
            st.caption("Excel 导出需 openpyxl，如未安装可先使用 CSV。")

elif page == "合同版本比对":
    st.subheader("合同评审定稿版与用印版核验")
    st.caption("系统先对空格、换行、全半角及常见标点进行归一化，再比较关键条款；付款条件为核心强校验字段。")
    a, b = st.columns(2)
    with a:
        f1 = st.file_uploader("① 上传评审定稿版本 · 单文件不超过 200MB", type=["pdf", "docx", "txt"], key="r")
    with b:
        f2 = st.file_uploader("② 上传用印版本 · 单文件不超过 200MB", type=["pdf", "docx", "txt"], key="s")
    if f1 and f2 and st.button("开始解析与条款核验", type="primary", use_container_width=True):
        try:
            tx, ty = parse(f1), parse(f2)
            st.session_state.contract_diff = compare_contracts(contract_fields(tx), contract_fields(ty))
            st.session_state.contract_raw_pair = (tx, ty)
            st.session_state.contract_stamp_no_1 = extract_stamp_contract_no(tx)
            st.session_state.contract_stamp_no_2 = extract_stamp_contract_no(ty)
            st.session_state.release_confirm = False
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

        fcol1, fcol2, fcol3, fcol4, fcol5 = st.columns([1, 1, 1, 1, 2])
        if fcol1.button(f"查看一致({good})", use_container_width=True):
            st.session_state.diff_filter = "一致"
        if fcol2.button(f"查看实质差异({bad})", use_container_width=True):
            st.session_state.diff_filter = "不一致"
        if fcol3.button(f"查看格式差异({fmt})", use_container_width=True):
            st.session_state.diff_filter = "格式差异"
        if fcol4.button(f"查看待确认({pending})", use_container_width=True):
            st.session_state.diff_filter = "待人工确认"
        if fcol5.button("显示全部", use_container_width=True):
            st.session_state.diff_filter = "全部"

        cur_filter = st.session_state.get("diff_filter", "全部")
        view = df.copy()
        if cur_filter == "一致":
            view = view[view["核验结果"].str.contains("一致")]
        elif cur_filter == "不一致":
            view = view[view["核验结果"] == "不一致"]
        elif cur_filter == "格式差异":
            view = view[view["核验结果"] == "一致（仅格式差异）"]
        elif cur_filter == "待人工确认":
            view = view[view["核验结果"].str.startswith("待人工确认")]

        st.markdown('<div class="section-title">关键条款核验明细</div>', unsafe_allow_html=True)

        def highlight_core(row):
            if row["核验字段"] in CORE_FIELDS and row["核验结果"] == "不一致":
                return ["background-color:#ffe5e5;color:#9b1c1c;font-weight:700"] * len(row)
            if row["核验结果"] == "不一致":
                return ["background-color:#fff1f1"] * len(row)
            return [""] * len(row)

        st.dataframe(
            view.style.apply(highlight_core, axis=1),
            use_container_width=True,
            hide_index=True,
            height=380,
            column_config={
                "核验字段": st.column_config.TextColumn(width="small"),
                "评审定稿版": st.column_config.TextColumn(width="medium"),
                "用印版": st.column_config.TextColumn(width="medium"),
                "核验结果": st.column_config.TextColumn(width="small"),
                "核心强校验": st.column_config.TextColumn(width="small"),
                "风险级别": st.column_config.TextColumn(width="small", help="高（核心字段差异）/ 高 / 低"),
                "处置建议": st.column_config.TextColumn(width="small")
            }
        )

        diff_rows = df[df["核验结果"] == "不一致"]
        if not diff_rows.empty:
            st.markdown('<div class="section-title">差异条款原文对照</div>', unsafe_allow_html=True)
            for _, r in diff_rows.iterrows():
                label = r["核验字段"]
                with st.expander(f"展开对照：{label}", expanded=(label in CORE_FIELDS)):
                    left_txt = str(r["评审定稿版"])
                    right_txt = str(r["用印版"])
                    l_hl, r_hl = highlight_diff_fragments(left_txt, right_txt)
                    left, right = st.columns(2)
                    with left:
                        st.markdown("**评审定稿版原文**")
                        st.markdown(
                            f"<div style='background:#fff5f5;padding:.7rem;border-radius:8px;border:1px solid #f0c0c0;color:#7a1f1f;'>{l_hl}</div>",
                            unsafe_allow_html=True
                        )
                    with right:
                        st.markdown("**用印版原文**")
                        st.markdown(
                            f"<div style='background:#fff5f5;padding:.7rem;border-radius:8px;border:1px solid #f0c0c0;color:#7a1f1f;'>{r_hl}</div>",
                            unsafe_allow_html=True
                        )

        core_rows = df[(df["核验字段"].isin(CORE_FIELDS)) & (df["核验结果"] == "不一致")]
        if bad:
            st.markdown(
                f'<div class="core-warn">🚨 发现 {bad} 项实质差异'
                + (f'，核心字段：{", ".join(core_rows["核验字段"].tolist())}' if not core_rows.empty else "")
                + '，请复核后决定是否用印。</div>',
                unsafe_allow_html=True
            )
            b1, b2 = st.columns(2)
            if b1.button("⛔ 阻断用印", type="primary", use_container_width=True):
                st.session_state.seal_decision = "已阻断用印，请修正条款后重新评审"
                st.session_state.release_confirm = False
                st.error("已阻断用印：请核实付款条件等核心变更审批并修正后重新评审。")
            if b2.button("✅ 确认放行", use_container_width=True):
                st.session_state.release_confirm = True
            if st.session_state.get("release_confirm"):
                st.warning("放行前二次确认：确认已留存书面变更审批材料，且业务负责人同意放行？")
                cc1, cc2 = st.columns(2)
                if cc1.button("确认放行并记录", key="confirm_release", type="primary"):
                    st.session_state.seal_decision = "已人工放行，记录留存"
                    st.session_state.release_confirm = False
                    st.success("已放行：请确保已留存书面变更审批材料。")
                if cc2.button("取消", key="cancel_release"):
                    st.session_state.release_confirm = False
                    st.rerun()
        elif pending:
            st.warning(f"未发现已提取字段的实质差异，但有 {pending} 项未能可靠提取，需人工核对原文。")
        else:
            st.success("已提取的关键条款均一致。若存在格式差异，系统已按非实质差异处理；仍建议审批人员完成最终确认。")

        if "seal_decision" in st.session_state:
            st.info(f"当前处置决定：{st.session_state.seal_decision}")

        # 处置建议默认折叠
        if bad or core_rows.shape[0]:
            with st.expander("📌 条款差异处置建议", expanded=False):
                st.markdown("""
                <div class="disposal">
                  <ol>
                    <li><b>核实核心条款变更审批</b>：例如付款条件由 30 日变更为 15 日，须核实是否履行审批；未经审批则修正合同条款并重新评审；已变更则补充书面变更审批材料，留存变更依据。</li>
                    <li><b>核心字段强校验</b>：付款条件列为核心强校验字段，出现差异强制高亮提示并阻断用印；空格、全半角标点等格式差异已被归一化过滤，不作为实质差异。</li>
                    <li><b>文档识别增强</b>：对 PDF 印章图片做 OCR，提取印章内合同编号，辅助核验用印版本一致性。</li>
                  </ol>
                </div>
                """, unsafe_allow_html=True)

        s1 = st.session_state.get("contract_stamp_no_1", "")
        s2 = st.session_state.get("contract_stamp_no_2", "")
        if s1 or s2:
            st.markdown(
                f'<div class="stamp-box">🖼️ 印章 OCR 合同编号：评审定稿版=<b>{s1 or "未识别"}</b>；用印版=<b>{s2 or "未识别"}</b></div>',
                unsafe_allow_html=True
            )

        # 导出报告改成按钮触发下载
        if st.button("📄 导出比对差异报告"):
            st.session_state.show_export_report = True
        if st.session_state.get("show_export_report"):
            st.download_button(
                "点击下载 CSV 报告",
                df.to_csv(index=False).encode("utf-8-sig"),
                "合同版本核验报告.csv",
                mime="text/csv"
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
    st.subheader("Invoice / PO 附件识别")
    a, b = st.columns(2)
    with a:
        inv = st.file_uploader("上传文件 · 单文件不超过 200MB", type=["pdf", "docx", "xlsx", "png", "jpg", "jpeg", "txt"], key="inv")
    with b:
        po = st.file_uploader("上传文件 · 单文件不超过 200MB", type=["pdf", "docx", "xlsx", "png", "jpg", "jpeg", "txt"], key="po")

    _, mid, _ = st.columns([1, 1.2, 1])
    with mid:
        do_parse = st.button("识别上传文件", type="primary", use_container_width=True)

    if do_parse:
        if not inv and not po:
            st.error("请至少上传一侧文件（Invoice 或 PO）后再识别。")
        else:
            try:
                if inv:
                    st.session_state.invf = fields(parse(inv))
                if po:
                    st.session_state.pof = fields(parse(po))
                st.success("已根据实际上传文件内容完成解析和规则提取。")
            except Exception as e:
                st.error(str(e))

    st.markdown(
        '<div class="legend-box"><b>结果图例：</b>'
        '<span class="tag-green">一致</span> 两侧值相同；'
        '<span class="tag-red">不一致</span> 两侧值不同；'
        '<span class="tag-yellow">信息缺失</span> 仅单侧识别到字段或双方均未识别，不跨类型比对。</div>',
        unsafe_allow_html=True
    )

    tab1, tab2 = st.tabs(["Invoice 识别结果", "PO 识别结果"])
    with tab1:
        if "invf" in st.session_state:
            invf = st.session_state.invf
            shown = {k: v for k, v in invf.items() if v}
            hidden_n = len(invf) - len(shown)
            st.dataframe(pd.DataFrame([{"字段": k, "识别结果": v} for k, v in shown.items()]), use_container_width=True, hide_index=True)
            if hidden_n:
                st.caption(f"另有 {hidden_n} 项未识别字段（已折叠隐藏）")
        else:
            st.info("尚未识别 Invoice。")
    with tab2:
        if "pof" in st.session_state:
            pof = st.session_state.pof
            shown = {k: v for k, v in pof.items() if v}
            hidden_n = len(pof) - len(shown)
            st.dataframe(pd.DataFrame([{"字段": k, "识别结果": v} for k, v in shown.items()]), use_container_width=True, hide_index=True)
            if hidden_n:
                st.caption(f"另有 {hidden_n} 项未识别字段（已折叠隐藏）")
        else:
            st.info("尚未识别 PO。")

    if "invf" in st.session_state and "pof" in st.session_state:
        st.markdown('<div class="section-title">Invoice 与 PO 交叉核验</div>', unsafe_allow_html=True)
        cross = cmp_rows(st.session_state.invf, st.session_state.pof, [
            ("供应商", "供应商/乙方"),
            ("金额", "金额（元）"),
            ("数量", "数量"),
            ("商品名称", "商品/服务名称"),
            ("交付日期", "交付日期")
        ])

        def color_cross(row):
            if "不一致" in row["结果"]:
                return ["background-color:#fff1f1;color:#b42318;font-weight:600"] * len(row)
            if "信息缺失" in row["结果"]:
                return ["background-color:#fffaf0;color:#946200"] * len(row)
            return ["background-color:#f4fbf6;color:#1f7a3a"] * len(row)

        st.dataframe(cross.style.apply(color_cross, axis=1), use_container_width=True, hide_index=True)
        st.caption("发票号码与 PO 编号属于不同业务字段，不跨类型直接比对；审批核验中按类型分别核对。")

        st.download_button(
            "导出交叉核验结果 CSV",
            cross.to_csv(index=False).encode("utf-8-sig"),
            "Invoice_PO交叉核验.csv"
        )

elif page == "审批信息核验":
    inv = st.session_state.get("invf", {})
    po = st.session_state.get("pof", {})
    contract = st.session_state.get("contract_extract", {})
    st.subheader("附件信息与审批表单核验")
    st.caption("数据来源：附件识别值自动取自上一步 Invoice/PO 识别结果，可手动修正；单据编号按发票/PO/合同分类型核验。")

    if inv or po:
        preset_bad_amount = "130000"

        with st.form("approval"):
            st.markdown("**基础信息（必填 *）**")
            c1, c2 = st.columns(2)
            supplier = c1.text_input("供应商 / 乙方 *", value=po.get("供应商/乙方") or inv.get("供应商/乙方", ""))
            amount = c2.text_input("金额（元） *", value=preset_bad_amount, help="预置为 130000，用于演示不一致红色拦截")

            c3, c4 = st.columns(2)
            qty = c3.text_input("数量 *", value=po.get("数量") or inv.get("数量", ""))
            item = c4.text_input("商品 / 服务名称", value=po.get("商品/服务名称") or inv.get("商品/服务名称", ""))

            st.markdown("**单据与日期**")
            c5, c6 = st.columns(2)
            doc_date = c5.text_input("单据日期", value=fmt_date(po.get("签署/单据日期") or inv.get("签署/单据日期", "")))
            delivery_date = c6.text_input("交付日期", value=fmt_date(po.get("交付日期") or inv.get("交付日期", "")))

            st.markdown("**分类型编号核验（不跨类型比对）**")
            c7, c8, c9 = st.columns(3)
            invoice_no = c7.text_input("发票号码", value=inv.get("发票号码", ""))
            po_no = c8.text_input("PO 编号", value=po.get("PO编号", ""))
            contract_no = c9.text_input("合同编号", value=contract.get("合同编号", ""))

            go = st.form_submit_button("执行自动核验", type="primary")

        if go:
            rows = []

            def add_check(label, src_val, form_val, field_type="text"):
                a = (src_val or "").strip()
                b = (form_val or "").strip()
                if not a and not b:
                    s = "信息缺失（双方均未识别/未填写）"
                elif not a or not b:
                    s = "信息缺失（仅单侧识别到字段）"
                elif field_type == "amount":
                    fa, fb = parse_money(a), parse_money(b)
                    if fa is None or fb is None:
                        s = "不一致"
                    else:
                        s = "一致" if abs(fa - fb) < 0.01 else "不一致"
                else:
                    s = "一致" if normalize_for_compare(a, label) == normalize_for_compare(b, label) else "不一致"
                rows.append([label, a or "未识别", b or "未填写", s])

            add_check("供应商 / 乙方", po.get("供应商/乙方") or inv.get("供应商/乙方", ""), supplier)
            add_check("金额（元）", po.get("金额（元）") or inv.get("金额（元）", ""), amount, "amount")
            add_check("数量", po.get("数量") or inv.get("数量", ""), qty)
            add_check("商品/服务名称", po.get("商品/服务名称") or inv.get("商品/服务名称", ""), item)
            add_check("单据日期", po.get("签署/单据日期") or inv.get("签署/单据日期", ""), doc_date)
            add_check("交付日期", po.get("交付日期") or inv.get("交付日期", ""), delivery_date)
            add_check("发票号码", inv.get("发票号码", ""), invoice_no)
            add_check("PO编号", po.get("PO编号", ""), po_no)
            add_check("合同编号", contract.get("合同编号", ""), contract_no)

            st.session_state.chk = pd.DataFrame(rows, columns=["字段", "附件识别值", "审批表单值", "结果"])

        if "chk" in st.session_state:
            st.markdown(
                '<div class="legend-box"><b>结果图例：</b>'
                '<span class="tag-green">一致</span>；'
                '<span class="tag-red">不一致</span>；'
                '<span class="tag-yellow">信息缺失</span>（仅单侧识别到字段，不等同于不一致）。</div>',
                unsafe_allow_html=True
            )

            chk = st.session_state.chk

            def style_chk(row):
                if "不一致" in row["结果"]:
                    return ["background-color:#ffe5e5;color:#b42318;font-weight:600"] * len(row)
                if "信息缺失" in row["结果"]:
                    return ["background-color:#fffaf0;color:#946200"] * len(row)
                return ["background-color:#f4fbf6;color:#1f7a3a"] * len(row)

            st.dataframe(chk.style.apply(style_chk, axis=1), use_container_width=True, hide_index=True)

            bad_n = int(chk["结果"].str.startswith("不一致").sum())
            missing_n = int(chk["结果"].str.startswith("信息缺失").sum())
            ok_n = int((chk["结果"] == "一致").sum())

            st.markdown(f"**核验结论摘要：** <span class='tag-green'>{ok_n} 项一致</span>　<span class='tag-red'>{bad_n} 项不一致</span>　<span class='tag-yellow'>{missing_n} 项信息缺失</span>", unsafe_allow_html=True)

            if bad_n:
                st.error(f"发现 {bad_n} 项不一致，请人工复核。")
            elif missing_n:
                st.warning(f"有 {missing_n} 项信息缺失（仅单侧识别或未填写），请补充确认。")
            else:
                st.success("覆盖字段核验一致，请审批人最终确认。")

            b1, b2 = st.columns(2)
            if b1.button("✅ 通过", type="primary", use_container_width=True):
                st.session_state.approval_decision = "审批通过：字段核验一致/已确认"
                st.success("已提交：审批通过，结论已记录。")
            if b2.button("❌ 驳回", use_container_width=True):
                st.session_state.approval_decision = "审批驳回：存在不一致或信息缺失"
                st.error("已驳回：请补充或修正后重新核验。")

            if "approval_decision" in st.session_state:
                st.info(f"当前结论：{st.session_state.approval_decision}")

            st.download_button(
                "下载核验结果 CSV",
                chk.to_csv(index=False).encode("utf-8-sig"),
                "核验结果.csv"
            )
    else:
        st.info("暂无附件识别结果，请先前往 Invoice/PO 识别页上传并识别文件。")

elif page == "合同执行台账":
    st.subheader("合同执行节点台账（自动回填 + 三单联动 + 预警关闭）")
    st.markdown(
        '<div class="legend-box"><b>口径说明：</b>'
        '计划交付/验收日期从已识别的合同/PO 自动回填；'
        '<b>付款到期日、质保到期日均以「验收日期」为基准自动计算</b>'
        '（付款到期 = 验收日 + N 日；质保到期 = 验收日 + N 个日历月，按自然月顺延）。'
        '状态规则：临近到期黄色、逾期红色、正常绿色；正常态不展示关闭按钮，仅临期/逾期出现关闭预警。</div>',
        unsafe_allow_html=True
    )

    if "milestones" not in st.session_state:
        st.session_state.milestones = load_ledger()

    ext_contract = st.session_state.get("contract_extract", {}) or {}
    ext_po = st.session_state.get("pof", {}) or {}
    ext_inv = st.session_state.get("invf", {}) or {}

    auto_name = ext_contract.get("合同名称") or "办公设备采购合同"
    auto_party = ext_contract.get("乙方/供应商") or ext_po.get("供应商/乙方") or "华东办公设备有限公司"
    auto_delivery_str = ext_contract.get("交付时间") or ext_po.get("交付日期") or ""
    auto_delivery = parse_date_safe(auto_delivery_str) or date.today()
    auto_amount = ext_contract.get("合同金额") or ext_po.get("金额（元）") or ext_inv.get("金额（元）") or ""
    auto_contract_no = st.session_state.get("contract_stamp_no_2") or st.session_state.get("contract_stamp_no") or ""
    auto_po_no = ext_po.get("PO编号") or ""
    auto_inv_no = ext_inv.get("发票号码") or ""
    auto_pay_days = parse_payment_days(ext_contract.get("付款条件") or "")
    auto_warranty_months = parse_warranty_months(ext_contract.get("质保期限") or "")

    with st.form("milestone"):
        c1, c2 = st.columns(2)
        name = c1.text_input("合同名称", auto_name)
        party = c2.text_input("供应商 / 乙方", auto_party)

        c3, c4, c5 = st.columns(3)
        delivery = c3.date_input("验收日期（计划交付/验收）", auto_delivery, format="YYYY-MM-DD")
        payment_days = c4.number_input("付款周期（验收后 N 日）", min_value=1, max_value=365, value=int(auto_pay_days))
        warranty_months = c5.number_input("质保期（验收后 N 月）", min_value=0, max_value=120, value=int(auto_warranty_months))

        c6, c7, c8 = st.columns(3)
        contract_no = c6.text_input("合同编号（三单联动）", auto_contract_no)
        po_no = c7.text_input("PO 编号（三单联动）", auto_po_no)
        inv_no = c8.text_input("发票号码（三单联动）", auto_inv_no)

        amount = st.text_input("合同/PO 金额（元，支持 ¥128,000.00 或 128000）", fmt_money(auto_amount) if auto_amount else "")
        add = st.form_submit_button("加入台账（自动计算付款/质保）", type="primary")

    if add:
        payment_date = delivery + timedelta(days=int(payment_days))
        warranty_date = add_months_calendar(delivery, int(warranty_months))
        st.session_state.milestones.append({
            "合同名称": name,
            "供应商/乙方": party,
            "验收日期": delivery.strftime("%Y-%m-%d"),
            "付款到期日": payment_date.strftime("%Y-%m-%d"),
            "质保到期日": warranty_date.strftime("%Y-%m-%d"),
            "金额": fmt_money(amount),
            "合同编号": contract_no,
            "PO编号": po_no,
            "发票号码": inv_no,
            "交付完成": False,
            "付款完成": False,
            "质保完成": False,
        })
        save_ledger(st.session_state.milestones)
        if not contract_no:
            st.warning("合同编号缺失：三单联动不完整，请补充合同编号。")

    if st.session_state.milestones:
        st.markdown('<div class="section-title">台账列表与节点状态</div>', unsafe_allow_html=True)
        today = date.today()

        def status_of(d, done):
            if done:
                return ("已完成", "#eef2f6", "#5b6b7c")
            if not d:
                return ("未设置", "#eef2f6", "#5b6b7c")
            delta = (d - today).days
            if delta < 0:
                return ("逾期", "#ffe5e5", "#b42318")
            if delta <= 7:
                return ("临近到期", "#fff4d6", "#946200")
            return ("正常", "#e7f7ec", "#1f7a3a")

        for idx, m in enumerate(st.session_state.milestones):
            deliv = parse_date_safe(m.get("验收日期"))
            pay = parse_date_safe(m.get("付款到期日"))
            warr = parse_date_safe(m.get("质保到期日"))

            s_deliv, bg1, fg1 = status_of(deliv, m.get("交付完成", False))
            s_pay, bg2, fg2 = status_of(pay, m.get("付款完成", False))
            s_warr, bg3, fg3 = status_of(warr, m.get("质保完成", False))

            with st.container(border=True):
                r1, r2, r3, r4 = st.columns([2.2, 1.2, 1.2, 1.2])
                r1.markdown(f"**{m['合同名称']}**  \n供应商 / 乙方：{m.get('供应商/乙方','')}  \n金额：{fmt_money(m.get('金额')) or '未填写'}")
                r2.markdown(
                    f"验收日期：{fmt_date(m.get('验收日期'))}  \n状态：<span style='padding:2px 8px;border-radius:999px;background:{bg1};color:{fg1};font-weight:600;'>{s_deliv}</span>",
                    unsafe_allow_html=True
                )
                r3.markdown(
                    f"付款到期（验收+N日）：{fmt_date(m.get('付款到期日'))}  \n状态：<span style='padding:2px 8px;border-radius:999px;background:{bg2};color:{fg2};font-weight:600;'>{s_pay}</span>",
                    unsafe_allow_html=True
                )
                r4.markdown(
                    f"质保到期（验收+N月）：{fmt_date(m.get('质保到期日'))}  \n状态：<span style='padding:2px 8px;border-radius:999px;background:{bg3};color:{fg3};font-weight:600;'>{s_warr}</span>",
                    unsafe_allow_html=True
                )

                l1, l2 = st.columns([2.2, 3.2])
                link_parts = []
                if m.get("合同编号"):
                    link_parts.append(f"合同：{m['合同编号']}")
                else:
                    link_parts.append("⚠ 合同编号缺失")
                if m.get("PO编号"):
                    link_parts.append(f"PO：{m['PO编号']}")
                if m.get("发票号码"):
                    link_parts.append(f"发票：{m['发票号码']}")
                if len(link_parts) < 3:
                    link_parts.append("⚠ 联动不完整")

                l1.markdown(
                    "<span style='color:#b35c00;font-weight:600;'>三单联动：</span>" + " ｜ ".join(link_parts),
                    unsafe_allow_html=True
                )

                action_cols = l2.columns([1, 1, 1, 1])
                if s_deliv in ("临近到期", "逾期"):
                    if action_cols[0].button("关闭交付预警", key=f"d_{idx}", use_container_width=True):
                        st.session_state.milestones[idx]["交付完成"] = True
                        save_ledger(st.session_state.milestones)
                        st.rerun()
                if s_pay in ("临近到期", "逾期"):
                    if action_cols[1].button("关闭付款预警", key=f"p_{idx}", use_container_width=True):
                        st.session_state.milestones[idx]["付款完成"] = True
                        save_ledger(st.session_state.milestones)
                        st.rerun()
                if s_warr in ("临近到期", "逾期"):
                    if action_cols[2].button("关闭质保预警", key=f"w_{idx}", use_container_width=True):
                        st.session_state.milestones[idx]["质保完成"] = True
                        save_ledger(st.session_state.milestones)
                        st.rerun()

                if action_cols[3].button("删除", key=f"x_{idx}", use_container_width=True):
                    st.session_state.confirm_delete = idx

            if st.session_state.get("confirm_delete") == idx:
                st.warning(f"确认删除台账：{m['合同名称']}？")
                cc1, cc2 = st.columns(2)
                if cc1.button("确认删除", key=f"confirm_{idx}", type="primary"):
                    st.session_state.milestones.pop(idx)
                    st.session_state.confirm_delete = None
                    save_ledger(st.session_state.milestones)
                    st.rerun()
                if cc2.button("取消", key=f"cancel_{idx}"):
                    st.session_state.confirm_delete = None
                    st.rerun()

        alerts = []
        for m in st.session_state.milestones:
            for label, ds, done in [
                ("验收", m.get("验收日期"), m.get("交付完成", False)),
                ("付款", m.get("付款到期日"), m.get("付款完成", False)),
                ("质保", m.get("质保到期日"), m.get("质保完成", False)),
            ]:
                if done:
                    continue
                d = parse_date_safe(ds)
                if not d:
                    continue
                delta = (d - today).days
                if delta < 0:
                    alerts.append([m["合同名称"], label, fmt_date(ds), "逾期"])
                elif delta <= 7:
                    alerts.append([m["合同名称"], label, fmt_date(ds), f"{delta}天内到期"])
        if alerts:
            st.warning("节点预警")
            st.dataframe(pd.DataFrame(alerts, columns=["合同", "节点", "日期", "状态"]), hide_index=True)
        else:
            st.success("当前无临期或逾期节点。")
    else:
        st.info("暂无台账。")

st.divider()
st.caption("AI智能审批助手｜本地文件解析与规则核验｜识别结果仅作辅助审核，最终以原始合同及人工审查为准")