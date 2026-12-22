# AI智能审批助手 v2.0（真实文件解析版）

## 定位
无需大模型API。真实读取可搜索文本PDF、DOCX、XLSX、TXT，按关键词/正则规则提取字段并执行程序核验。**这不是大模型语义理解或法律审查。** 图片和扫描PDF需另装Tesseract OCR与中文语言包。请仅用虚构或脱敏资料。

## 本地运行（Windows）
建议Python 3.10–3.12。解压后在项目目录地址栏输入cmd，执行：
```bash
python -m venv .venv
.venv\\Scripts\\activate
pip install -r requirements.txt
streamlit run app.py
```
浏览器打开终端显示的网址，通常为 http://localhost:8501 。

## 图片/扫描PDF OCR（可选）
1. 安装Tesseract OCR及chi_sim（简体中文）、eng（英文）语言包。
2. 确认 `tesseract --list-langs` 能看到 chi_sim、eng。
3. 激活虚拟环境后执行 `pip install pytesseract`。
4. 确保Tesseract程序目录已加入PATH。OCR效果受清晰度、旋转和表格布局影响。

## 在线部署
1. 创建GitHub仓库，上传app.py、requirements.txt及samples目录。
2. 登录 https://share.streamlit.io/ ，选择仓库、分支、app.py并Deploy。
3. 生成在线地址后填入比赛材料。公开部署不得上传真实合同、财务或供应商敏感数据；先确认公司数据安全要求。

## 初赛体验流程
1. Invoice/PO识别：上传 `samples/Invoice_示例.xlsx` 和 `samples/PO_示例.xlsx`，点击识别。
2. 审批信息核验：将金额改为130000，点击执行核验，观察金额不一致提示。
3. 合同版本比对：上传 `samples/合同评审版.docx` 和 `samples/合同用印版.docx`，查看付款条件差异。
4. 合同字段提取：上传 `samples/合同_示例.pdf`。
5. 合同执行台账：添加交付、付款、质保日期，查看预警。

## 限制
- 无大模型API；字段提取依赖字段标签/正则，文档格式不同时可能漏提。
- 不支持旧版.doc/.xls，请另存为.docx/.xlsx。
- PDF基础解析适用于有文本层的PDF；扫描件/图片需OCR。
- 合同版本比对仅覆盖配置字段，不等于全文逐字比对或法律风险审查。
- 未连接金蝶，无真实审批、用印、消息推送；结果需人工复核。

## 后续升级
可接入公司批准的大模型API，使用结构化JSON抽取、原文定位、语义条款比对；金蝶开放平台需另行申请权限，建议先只读联调。
