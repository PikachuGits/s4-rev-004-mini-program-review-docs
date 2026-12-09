# -*- coding: utf-8 -*-
"""交付物结构与字段校验：输出 evidence/verification-report.txt。"""

import hashlib
import os
import re
import sys
from datetime import datetime

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))

import content as C

DOCS = os.path.join(ROOT, "docs")
EVID = os.path.join(ROOT, "evidence")
os.makedirs(EVID, exist_ok=True)

checks = []


def check(name, ok, detail=""):
    checks.append((name, bool(ok), detail))
    print(("PASS " if ok else "FAIL ") + name + ((" | " + detail) if detail else ""))


def nlen(text):
    return len(re.sub(r"\s", "", text))


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def no_plaintext_credentials(text):
    return (("Test" + "@") not in text
            and not re.search(r"1[3-9][0-9]{9}", text)
            and not re.search(r"(?<!\d)" + "123" + "456" + r"(?!\d)", text))


required_files = [
    "审核说明-精简版.docx",
    "审核说明-精简版.pdf",
    "审核说明-详细版.docx",
    "审核说明-详细版.pdf",
    "提审信息速查表.xlsx",
    "审核说明-精简版.txt",
]
for f in required_files:
    p = os.path.join(DOCS, f)
    check(f"文件存在且非空：{f}", os.path.isfile(p) and os.path.getsize(p) > 0,
          f"{os.path.getsize(p) if os.path.isfile(p) else 0} bytes")

# 内容口径
check("精简版不超过 200 字且不少于 160 字", 160 <= nlen(C.CONCISE) <= 200, f"{nlen(C.CONCISE)} 字")
check("UGC audit_desc 不超过 256", nlen(C.UGC_DESC) <= 256, f"{nlen(C.UGC_DESC)} 字")
check("复审备注不超过 200", nlen(C.FEEDBACK) <= 200, f"{nlen(C.FEEDBACK)} 字")
check("复审备注明确标注仅复审使用", "本次为复审" in C.FEEDBACK and "首次提审" not in C.FEEDBACK)
check("内容常量不含完整手机号/密码/固定验证码",
      no_plaintext_credentials(" ".join([C.CONCISE, C.UGC_DESC, C.FEEDBACK,
                                        " ".join(" ".join(map(str, r)) for r in C.TEST_ACCOUNTS)])))
rows = {r[0]: r for r in C.SUBMIT_FIELDS}
check("首次提审审核备注留空", rows["审核备注"][1] == "首次提审留空")
check("服务类目为客户侧回填项", "客户" in rows["服务类目"][1] and "类目" in rows["服务类目"][1])
check("测试账号不写入 feedback_info", "不要写入" in rows["测试账号"][2])
check("16 条页面路径均为规划路径",
      len(C.PAGES) == 16 and all(p[5] == "规划路径" for p in C.PAGES))
check("app.json 路径审计工具存在",
      os.path.isfile(os.path.join(ROOT, "scripts", "check_app_json.py")))
check("三个需求页候选路径使用无 /index 形式",
      all(p in {x[2] for x in C.PAGES} for p in ("pages/demand/publish", "pages/demand/auditing", "pages/demand/mine")))
check("功能组映射覆盖 1–16 页",
      set(int(x) for _, _, nums, _ in C.GROUP_MAP for x in re.findall(r"\d+", nums)) == set(range(1, 17)))
check("客户确认清单含路径/权限/UGC/类目/账号",
      all(any(k in r[0] for r in C.FACT_CHECKS) for k in ("页面路径", "登录与权限", "UGC", "服务类目", "测试账号")))

# DOCX
from docx import Document
from docx.oxml.ns import qn

doc_path = os.path.join(DOCS, "审核说明-详细版.docx")
doc = Document(doc_path)
heads = [p.text.strip() for p in doc.paragraphs if p.style.name in ("Heading 1", "Heading 2")]
head_join = " ".join(heads)
for kw in ("服务对象", "主要功能", "需要登录的页面与原因", "会员认证流程",
           "用户发布内容审核机制", "测试账号", "UGC 信息安全声明", "客户提审前确认"):
    check(f"详细版含章节：{kw}", kw in head_join)

check("详细版 3 个分节（封面/目录/正文）", len(doc.sections) == 3, str(len(doc.sections)))
check("详细版表格数不少于 18", len(doc.tables) >= 18, str(len(doc.tables)))
expected_heads = sum(1 for kind, _ in C.BLOCKS if kind in ("h1", "h2"))
check("详细版标题数与内容源一致", len(heads) == expected_heads, f"{len(heads)} / {expected_heads}")
xml = doc.element.xml
check("详细版含 TOC 域", "TOC" in xml and "w:fldChar" in xml)
check("打开时自动更新域", "updateFields" in doc.settings.element.xml)
check("正文页脚含 PAGE 域", "PAGE" in doc.sections[-1].footer._element.xml)
check("Normal 中文字体为宋体", doc.styles["Normal"].element.rPr.rFonts.get(qn("w:eastAsia")) == "宋体")
check("Heading 1 中文字体为黑体", doc.styles["Heading 1"].element.rPr.rFonts.get(qn("w:eastAsia")) == "黑体")
check("正文页码从 1 开始", doc.sections[-1]._sectPr.find(qn("w:pgNumType")) is not None and
      doc.sections[-1]._sectPr.find(qn("w:pgNumType")).get(qn("w:start")) == "1")

concise_doc = Document(os.path.join(DOCS, "审核说明-精简版.docx"))
concise_text = re.sub(r"\s", "", "".join(p.text for p in concise_doc.paragraphs) +
                      "".join(c.text for t in concise_doc.tables for r in t.rows for c in r.cells))
check("精简版 DOCX 含全文", re.sub(r"\s", "", C.CONCISE) in concise_text)
check("精简版 DOCX 标注实际字数", f"{nlen(C.CONCISE)}字" in concise_text)
check("精简版 DOCX 未出现完整凭据", no_plaintext_credentials(concise_text))
detail_text = "\n".join(p.text for p in doc.paragraphs) + "\n" + "\n".join(
    c.text for t in doc.tables for r in t.rows for c in r.cells)
check("详细版 DOCX 未出现完整凭据", no_plaintext_credentials(detail_text))

# PDF
from pypdf import PdfReader
pdf_det = PdfReader(os.path.join(DOCS, "审核说明-详细版.pdf"))
pdf_con = PdfReader(os.path.join(DOCS, "审核说明-精简版.pdf"))
check("详细版 PDF 页数不少于 10", len(pdf_det.pages) >= 10, f"{len(pdf_det.pages)} 页")
check("精简版 PDF 为 1 页", len(pdf_con.pages) == 1, f"{len(pdf_con.pages)} 页")
check("详细版 PDF 元数据标题", (pdf_det.metadata.title or "").startswith("会员空间小程序提审审核说明"),
      str(pdf_det.metadata.title))
pdf_text = "\n".join((p.extract_text() or "") for p in list(pdf_det.pages) + list(pdf_con.pages))
check("PDF 未出现完整手机号/密码/固定验证码", no_plaintext_credentials(pdf_text))

# TXT
with open(os.path.join(DOCS, "审核说明-精简版.txt"), encoding="utf-8") as fh:
    txt = fh.read()
check("精简版 TXT 为实际字数纯文本", nlen(txt) == nlen(C.CONCISE) and "会员空间" in txt, f"{nlen(txt)} 字")

# XLSX
from openpyxl import load_workbook
wb = load_workbook(os.path.join(DOCS, "提审信息速查表.xlsx"))
expected_sheets = {"提审填写", "测试账号与体验", "页面路径", "UGC声明", "字数校验", "提审前核验"}
check("速查表 6 个工作表", set(wb.sheetnames) == expected_sheets, str(wb.sheetnames))
all_values = []
for ws in wb.worksheets:
    for row in ws.iter_rows(values_only=True):
        all_values.extend([str(v) for v in row if v is not None])
all_text = re.sub(r"\s", "", " ".join(all_values))
check("速查表含精简版全文", re.sub(r"\s", "", C.CONCISE) in all_text)
check("速查表含 UGC 声明全文", re.sub(r"\s", "", C.UGC_DESC) in all_text)
check("速查表页面清单 16 行", any(
    ws.title == "页面路径" and ws.max_row >= 19 for ws in wb.worksheets))
check("速查表含客户侧确认与核验清单", "客户" in all_text and "提审前核验" in wb.sheetnames)
check("速查表未出现完整凭据", no_plaintext_credentials(all_text))

# 摘要
digests = []
for f in required_files:
    p = os.path.join(DOCS, f)
    digests.append((f, sha256(p), os.path.getsize(p)))

report_lines = []
report_lines.append("S4-REV-004 提审审核说明 · 交付物校验报告（V1.1-R1 交付复核稿）")
report_lines.append("生成时间：%s" % datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
report_lines.append("工单：ClawHunt #3002")
report_lines.append("")
report_lines.append("一、交付包自动校验")
for name, ok, detail in checks:
    report_lines.append("%s %s%s" % ("PASS" if ok else "FAIL", name, (" | " + detail) if detail else ""))
report_lines.append("")
report_lines.append("二、字数口径")
report_lines.append("精简版：%d 字（内部预控 ≤200）" % nlen(C.CONCISE))
report_lines.append("UGC audit_desc：%d 字（官方 ≤256）" % nlen(C.UGC_DESC))
report_lines.append("复审备注 feedback_info：%d 字（官方 ≤200；仅上个版本被驳回时使用）" % nlen(C.FEEDBACK))
report_lines.append("统计方式：非空白字符，标点计 1 字。")
report_lines.append("")
failed = [c for c in checks if not c[1]]
ac_ok = not failed
client_pre = [row for row in C.FACT_CHECKS if row[4] == "客户前置"]
client_confirm = [row for row in C.FACT_CHECKS if row[4] == "客户确认"]
own_pass = [row for row in C.FACT_CHECKS if row[4] == "本单通过"]
checklist_client = [row for row in C.CHECKLIST if row[2].startswith("客户")]
report_lines.append("三、本单交付验收")
report_lines.append("状态：%s — %s。" % (
    "AC1–AC3 PASS" if ac_ok else "AC 自动校验未通过",
    "本单可交付客户复核" if ac_ok else "需修复后复核"))
report_lines.append("AC1：精简版 %d 字 ≤ 内部预控 200 字，%s。" % (
    nlen(C.CONCISE), "通过" if 160 <= nlen(C.CONCISE) <= 200 else "未通过"))
report_lines.append("AC2：详细版已写明需要登录的页面与原因。")
report_lines.append("AC3：详细版已写明用户发布内容的审核机制。")
report_lines.append("")
report_lines.append("四、客户真实提审前置（不纳入本单 AC）")
report_lines.append("客户前置 %d 项：%s。" % (len(client_pre), "、".join(row[0] for row in client_pre)))
report_lines.append("客户确认 %d 项：%s。" % (len(client_confirm), "、".join(row[0] for row in client_confirm)))
report_lines.append("本单已通过：附录D「%s」；表15「版本描述字数」「文档凭据合规」为本单通过。" % (
    "、".join(row[0] for row in own_pass)))
report_lines.append("表15客户提审前自查共 %d 项，其中 %d 项为客户侧（含首页可达、无强制登录、退出入口、UGC 先审后发、隐私一致、无境外传输等），不纳入本单 AC。" % (
    len(C.CHECKLIST), len(checklist_client)))
report_lines.append("客户完成上述事项后再向微信提交；本单文档已按任务需求完成，客户侧未提供数据不阻断本单交付。")
report_lines.append("最终 app.json 取得后执行：.venv/bin/python scripts/check_app_json.py <最终app.json路径>")
report_lines.append("")
report_lines.append("五、文件摘要（SHA-256）")
for f, h, size in digests:
    report_lines.append("%s | %d bytes | %s" % (f, size, h))
report_lines.append("")
report_lines.append("六、自动校验结论")
report_lines.append("自动校验项：%d，通过 %d，失败 %d。" % (len(checks), len(checks) - len(failed), len(failed)))
report_lines.append("交付包自动校验全部通过；本单 AC1–AC3 已满足。客户真实提审前仍须完成第四节前置项。" if not failed else "自动校验未通过 %d 项，请检查上方 FAIL。" % len(failed))

out = os.path.join(EVID, "verification-report.txt")
with open(out, "w", encoding="utf-8") as fh:
    fh.write("\n".join(report_lines) + "\n")
print("\n报告已写入：%s" % out)
sys.exit(1 if failed else 0)
