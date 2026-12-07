#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""造一个演示项目，用于自测 bidstate.py。"""
import csv, io, os, sys, zipfile
from pathlib import Path

ROOT = Path(os.environ.get("DEMO_ROOT") or (Path(__file__).resolve().parent / "demo")).resolve()
BD = ROOT / "投标编制"
(BD / "04-框架").mkdir(parents=True, exist_ok=True)
(BD / "21-第一册").mkdir(parents=True, exist_ok=True)


def write_csv(path, rows, header):
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(header)
    w.writerows(rows)
    path.write_text("\ufeff" + buf.getvalue(), encoding="utf-8")


HEADER = ["ID", "表别", "条目", "原文摘录", "来源定位", "影响", "档位", "佐证要求", "我方判定", "审核", "备注"]

write_csv(BD / "要点审核表.csv", [
    ["T-01", "要点", "投标有效期≥90日", "投标有效期为自投标截止之日起90日历天",
     "第二章/前附表/第12项", "⚪提示", "—", "无须", "按90日响应", "Y", ""],
    ["T-02", "要点", "报价超限价即无效", "投标报价超过最高限价的，按无效投标处理",
     "第三章/第二节/表7/R3C2", "🔴无效标", "—", "无须", "总价不得超限价", "", ""],
    ["S-01", "★条款", "关键部件材质", "★××单元：指定结构、指定材质的关键部件",
     "第五章/技术参数/表11/R8C2", "🔴无效标", "★实质性", "检测报告", "须附证明", "?", "转澄清"],
], HEADER)

(BD / "上传单元判定表.md").write_text("# 上传单元判定表\n\n| 单元 | 原文依据 |\n|---|---|\n| 资格文件 | 第七章第1条 |\n", encoding="utf-8")
(BD / "疑问澄清清单.md").write_text("# 疑问澄清清单\n\n1. 材质证明形式待澄清\n", encoding="utf-8")
(BD / "双基线复验报告.md").write_text(
    "# 双基线复验报告\n\n文字基线 差异 = 0\n结构基线 差异 = 0\n格式白名单 12 处\n结论：通过\n", encoding="utf-8")
(BD / "版式符合性复核报告.md").write_text("# 版式符合性复核报告\n\n超版心 0，下划线 0，孤页 0\n", encoding="utf-8")
(BD / "符合性自检表.md").write_text("# 符合性自检表\n\n| 项 | 结果 |\n|---|---|\n| 内容基线 | ✅ |\n", encoding="utf-8")


def make_docx(path, texts):
    xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
           + "".join(f"<w:p><w:r><w:t>{t}</w:t></w:r></w:p>" for t in texts)
           + "</w:body></w:document>")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml",
                   '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("word/document.xml", xml)


make_docx(BD / "04-框架" / "空白框架-第一册.docx",
          ["第一章 投标函", "投标人：【待填：投标人全称】", "投标报价：【待填：报价】"])
make_docx(BD / "21-第一册" / "第一册-资格文件.docx",
          ["第一章 投标函", "投标人：【待填：投标人全称】"])

print("demo 已生成：", ROOT, file=sys.stderr)
