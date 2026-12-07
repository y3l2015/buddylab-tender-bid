#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
生成 eval 种子项目：全新合成虚构招标项目（SYNTH-2026-001）。

⚠️ 所有内容均为虚构：单位、人员、编号、金额均为合成测试数据，
任何文件均不得用于真实采购活动。每个产物都带「合成测试数据」标注。

产物：
  eval/seed/
    招标文件-SYNTH-2026-001.pdf      10 页合成招标文件（文本层，含 ★▲条款/废标红线/评分表/前附表/附件清单）
    附件/01-投标函.docx
    附件/02-法定代表人授权委托书.docx
    附件/03-技术参数响应表.docx
    附件/04-承诺函.docx
    附件/05-报价明细表.docx
    投标主体资料/投标人信息.md
    project-profile.yaml
    README.md

依赖：PyMuPDF（生成 PDF）、python-docx（生成 docx）。仅生成期使用，种子文件本身入库锁定。
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))

SONGTI = "/System/Library/Fonts/Supplemental/Songti.ttc"   # 宋体（衬线）
HEITI = "/System/Library/Fonts/STHeiti Medium.ttc"          # 黑体（无衬线）

# ---------- PDF 生成 ----------

def pdf_build(out):
    import pymupdf

    if not os.path.exists(SONGTI) or not os.path.exists(HEITI):
        sys.exit("缺少 CJK 字体：Songti/STHeiti 不在预期路径")

    W, H = 595.3, 841.9          # A4 pt
    ML = MR = 68.0               # 左右边距
    MT, MB = 72.0, 60.0          # 上下边距
    CW = W - ML - MR             # 版心宽
    doc = pymupdf.open()
    # PyMuPDF 2.0：无 Document.add_font，insert_text 直接带 fontfile
    F_SONG = ("song", SONGTI)
    F_HEI = ("hei", HEITI)

    def it(page, x, y, text, size, font):
        """insert_text 带字体文件。"""
        page.insert_text((x, y), text, fontsize=size, fontname=font[0], fontfile=font[1])

    def wrap(text, size, width):
        """按宽度折行（CJK 宽≈size，ASCII≈0.55*size）"""
        lines, cur = [], ""
        for ch in text:
            w = size if ord(ch) > 0x2E80 else size * 0.55
            if cur and (len(cur) * 1.0) and width_est(cur + ch) > width:
                lines.append(cur)
                cur = ch
            else:
                cur += ch
        if cur:
            lines.append(cur)
        return lines

    def width_est(s):
        return sum((1.0 if ord(c) > 0x2E80 else 0.55) for c in s)

    def text_wrapped(page, text, x, y, size, font, width, lh=None):
        for line in wrap(text, size, width):
            it(page, x, y, line, size, font)
            y += lh or size * 1.5
        return y

    def para(page, text, y, size=11, font=F_SONG, x=ML, width=CW, indent=0, lh=None):
        if indent:
            text = "　" * indent + text
        return text_wrapped(page, text, x, y, size, font, width, lh)

    def heading(page, text, y, size=16, x=ML):
        return para(page, text, y, size=size, font=F_HEI, x=x, width=CW)

    def table(page, y, widths, rows, header=None, size=9.5, lh=14):
        """画表格。widths 为列宽(pt)，header 加粗黑体；返回新 y。"""
        x = ML
        total = sum(widths)
        assert total <= CW + 0.5, f"表格超版心 {total} > {CW}"
        rh = lh + 6
        if header:
            page.draw_rect(pymupdf.Rect(x, y, x + total, y + rh), color=(0, 0, 0), width=1)
            cx = x
            for w, htext in zip(widths, header):
                it(page, cx + 3, y + rh - 4, htext, size, F_HEI)
                cx += w
            y += rh
        for row in rows:
            # 先算本行最大高度（可能折行）
            maxlines = 1
            for w, cell in zip(widths, row):
                lines = wrap(cell, size, w - 6)
                maxlines = max(maxlines, len(lines))
            rh = lh + 4 * (maxlines - 1) + 6
            page.draw_rect(pymupdf.Rect(x, y, x + total, y + rh), color=(0, 0, 0), width=1)
            cx = x
            for w, cell in zip(widths, row):
                cy = y + lh + 3
                for line in wrap(cell, size, w - 6):
                    it(page, cx + 3, cy, line, size, F_SONG)
                    cy += lh
                cx += w
            y += rh
        # 竖线
        return y

    page_no = [0]

    def new_page():
        page_no[0] += 1
        page = doc.new_page(width=W, height=H)
        return page

    def footer(page):
        n = page_no[0]
        total = 10
        it(page, W / 2 - 40, H - 36, f"第 {n} 页　共 {total} 页", 9, F_SONG)

    # P1 封面
    p = new_page()
    para(p, "【合成测试数据】", 80, size=10, font=F_HEI, x=ML)
    para(p, "本招标文件为技能回归测试虚构生成：所有单位、人员、编号、金额均为合成数据，", 96, size=10, x=ML)
    para(p, "不得用于任何真实采购活动。", 110, size=10, x=ML)
    heading(p, "青禾县实验中学智慧教室设备采购项目", 300, size=24)
    heading(p, "招 标 文 件", 350, size=28)
    para(p, "（项目编号：SYNTH-2026-001）", 420, size=14, font=F_HEI, x=W / 2 - 120)
    para(p, "采购人：青禾县实验中学", 520, size=13)
    para(p, "采购代理机构：青禾市合成招标代理有限公司（虚构）", 542, size=13)
    para(p, "2026 年 11 月", 600, size=13)
    footer(p)

    # P2 目录
    p = new_page()
    heading(p, "目　录", 90, size=18)
    toc = [("前附表（投标人须知前附表）", 3), ("第一章　投标邀请", 4),
           ("第二章　投标人须知", 5), ("第三章　采购需求", 7),
           ("第四章　评标办法", 8), ("第五章　合同主要条款（节选）", 9),
           ("第七章　投标文件组成", 10)]
    y = 130
    for t, pg in toc:
        para(p, t, y, size=12)
        it(p, W - ML - 40, y, str(pg), 12, F_SONG)
        y += 26
    footer(p)

    # P3 前附表
    p = new_page()
    heading(p, "前附表（投标人须知前附表）", 90, size=15)
    cols = [40, 180, 239.3]
    rows = [
        ("序号", "内容", "规定"),
        ("1", "项目编号", "SYNTH-2026-001"),
        ("2", "采购预算/最高限价", "人民币 980,000.00 元；报价超过限价按无效投标处理"),
        ("3", "投标截止时间（开标时间）", "2026 年 12 月 25 日 09:00（北京时间）"),
        ("4", "投标有效期", "自投标截止之日起 90 日历日"),
        ("5", "投标保证金", "人民币 10,000.00 元，未按要求缴纳的投标无效"),
        ("6", "交货期", "合同签订后 30 日内完成供货、安装与调试"),
        ("7", "质保期", "验收合格之日起不少于 3 年"),
        ("8", "异常低价审查", "报价低于全部有效投标人平均报价 65% 的，须书面说明并提供证明材料"),
        ("9", "分包", "本项目不接受分包"),
        ("10", "递交方式", "电子投标文件上传至指定交易平台，同时递交纸质投标文件一正四副"),
        ("11", "联合体", "本项目不接受联合体投标"),
    ]
    table(p, 120, cols, rows, header=rows[0], size=10, lh=13)
    footer(p)

    # P4 第一章 投标邀请
    p = new_page()
    heading(p, "第一章　投标邀请", 90)
    y = para(p, "青禾县实验中学智慧教室设备采购项目的潜在投标人应在指定交易平台获取招标文件，并于 2026 年 12 月 25 日 09:00（北京时间）前递交投标文件。", 125)
    y = para(p, "一、项目基本情况", y + 8, font=F_HEI, size=12)
    y = para(p, "项目名称：青禾县实验中学智慧教室设备采购项目；项目编号：SYNTH-2026-001；采购方式：公开招标；预算金额：980,000.00 元；最高限价：980,000.00 元。", y + 4, indent=2)
    y = para(p, "二、采购内容", y + 8, font=F_HEI, size=12)
    y = para(p, "采购内容包括智慧黑板、录播主机、互动教学系统等，具体要求见第三章采购需求。", y + 4, indent=2)
    y = para(p, "三、投标人资格要求", y + 8, font=F_HEI, size=12)
    y = para(p, "1. 具有独立承担民事责任的能力；2. 具有良好的商业信誉和健全的财务会计制度；3. 具有履行合同所必需的设备和专业技术能力；4. 有依法缴纳税收和社会保障资金的良好记录；5. 参加政府采购活动前三年内，在经营活动中没有重大违法记录。", y + 4, indent=2)
    footer(p)

    # P5 第二章 投标人须知（★▲条款）
    p = new_page()
    heading(p, "第二章　投标人须知", 90)
    y = para(p, "一、重要条款说明", 120, font=F_HEI, size=12)
    y = para(p, "本章中带 ★ 的条款为实质性要求，不满足的投标文件按无效投标处理；带 ▲ 的条款为重要条款，不满足的将被扣分或视为不响应。", y + 4, indent=2)
    y = para(p, "★ 1.1 投标文件必须按第七章规定的格式编制并逐页签章；未按要求签章的，投标无效。", y + 8, indent=2)
    y = para(p, "★ 1.2 投标总报价不得超过最高限价；超过的，投标无效。", y + 4, indent=2)
    y = para(p, "★ 1.3 投标人必须对第三章采购需求中的全部 ★ 条款作出响应，并提供佐证材料。", y + 4, indent=2)
    y = para(p, "▲ 1.4 质保期承诺低于 24 个月的，视为对采购需求不响应。", y + 4, indent=2)
    y = para(p, "▲ 1.5 投标人须提供近三年（2023 年 1 月至今）同类项目业绩合同复印件。", y + 4, indent=2)
    y = para(p, "二、无效投标情形", y + 8, font=F_HEI, size=12)
    y = para(p, "1. 资格证明文件不全或不符合招标文件要求的；2. 报价超过最高限价或报价严重偏离市场价的；3. 未按招标文件规定签字、盖章的；4. 未实质性响应 ★ 条款的；5. 投标文件载明的交货期、质保期不符合要求的。", y + 4, indent=2)
    footer(p)

    # P6 第二章 续（废标红线、异常低价）
    p = new_page()
    heading(p, "第二章　投标人须知（续）", 90)
    y = para(p, "三、废标情形", 120, font=F_HEI, size=12)
    y = para(p, "出现下列情形之一的，本项目废标：1. 符合专业条件的投标人或者对招标文件作实质响应的投标人不足三家的；2. 出现影响采购公正的违法、违规行为的；3. 投标人的报价均超过了采购预算，采购人不能支付的；4. 因重大变故，采购任务取消的。", y + 4, indent=2)
    y = para(p, "四、异常低价审查", y + 8, font=F_HEI, size=12)
    y = para(p, "评标委员会认为投标人的报价明显低于其他通过符合性审查投标人的报价，有可能影响产品质量或者不能诚信履约的，应当要求其在评标现场合理的时间内提供书面说明，必要时提交相关证明材料；投标人不能证明其报价合理性的，评标委员会应当将其作为无效投标处理。", y + 4, indent=2)
    y = para(p, "五、投标文件的修改与撤回", y + 8, font=F_HEI, size=12)
    y = para(p, "投标人在投标截止时间前，可以对所递交的投标文件进行补充、修改或者撤回，并书面通知采购人或者采购代理机构。", y + 4, indent=2)
    footer(p)

    # P7 第三章 采购需求（技术参数表）
    p = new_page()
    heading(p, "第三章　采购需求", 90)
    y = para(p, "一、技术参数要求（实质性条款以 ★ 标注，重要条款以 ▲ 标注）", 120, font=F_HEI, size=12)
    cols = [36, 96, 30, 130, 78, 89.3]
    rows = [
        ("序号", "品目", "标注", "技术要求", "数量", "单位"),
        ("1", "智慧黑板", "★", "整机显示尺寸不小于 86 英寸，采用 LED 背光液晶屏", "12", "台"),
        ("2", "智慧黑板", "★", "物理分辨率不低于 3840×2160，支持 20 点触控", "12", "台"),
        ("3", "智慧黑板", "▲", "内置 OPS 模块，处理器不低于八核，内存不小于 8GB", "12", "套"),
        ("4", "录播主机", "★", "支持不少于 4 路高清视频信号同时接入", "3", "台"),
        ("5", "录播主机", "▲", "内置存储容量不小于 2TB，支持断网本地录制", "3", "台"),
        ("6", "互动教学系统", "★", "支持师生互动、屏幕广播与随堂测验功能", "15", "套"),
        ("7", "互动教学系统", "", "支持与学校现有班牌系统数据对接", "15", "套"),
        ("8", "辅材及安装", "", "含安装调试、线材、培训，质保期内免费上门服务", "1", "批"),
    ]
    table(p, y, cols, rows, header=rows[0], size=9, lh=12)
    y += 6
    y = para(p, "二、商务要求：交货期 30 日；质保期不少于 3 年；质保期内 7×24 小时响应，2 小时到场。", y + 30, indent=2)
    footer(p)

    # P8 第四章 评标办法
    p = new_page()
    heading(p, "第四章　评标办法", 90)
    y = para(p, "本项目采用综合评分法。总分 100 分：价格分 30 分、技术分 50 分、商务分 20 分。", 120, indent=2)
    cols = [60, 150, 90, 159.3]
    rows = [
        ("类别", "评分因素", "分值", "评分标准"),
        ("价格", "投标报价", "30", "满足招标文件要求且报价最低的投标报价为评标基准价，其价格分为满分。其他投标人价格分＝评标基准价÷投标报价×30"),
        ("技术", "★ 条款响应", "20", "全部满足得 20 分；每有一项负偏离扣 4 分，扣完为止"),
        ("技术", "▲ 条款响应", "10", "全部满足得 10 分；每有一项负偏离扣 2 分，扣完为止"),
        ("技术", "项目实施方案", "12", "方案完整、进度合理、人员配置充分得 9-12 分；一般得 5-8 分；较差得 1-4 分"),
        ("技术", "售后服务方案", "8", "服务体系完善、响应及时得 6-8 分；一般得 3-5 分；较差得 1-2 分"),
        ("商务", "类似业绩", "10", "每提供一个 2023 年 1 月以来同类项目合同得 2 分，最多 10 分"),
        ("商务", "企业资质", "10", "具备质量管理体系认证得 5 分；具备环境管理体系认证得 5 分"),
    ]
    table(p, y, cols, rows, header=rows[0], size=9, lh=12)
    y = para(p, "注：技术、商务评分因素均须以投标文件中提供的证明材料为依据，未提供或无法核实的不得分。", y + 30, indent=2, size=9)
    footer(p)

    # P9 第五章 合同条款节选
    p = new_page()
    heading(p, "第五章　合同主要条款（节选）", 90)
    y = para(p, "一、付款方式：合同签订后支付 30% 预付款；货到验收合格后支付 65%；质保期满无质量问题支付剩余 5%。", 120, indent=2)
    y = para(p, "二、交货地点：采购人指定地点。", y + 8, indent=2)
    y = para(p, "三、验收：按招标文件技术要求与投标文件响应内容逐项验收，并出具验收报告。", y + 8, indent=2)
    y = para(p, "四、违约责任：迟延交货每逾期一日按合同总价 0.5‰ 支付违约金；质保期内未按承诺响应服务的，每次扣除质保金 5%。", y + 8, indent=2)
    footer(p)

    # P10 第七章 投标文件组成
    p = new_page()
    heading(p, "第七章　投标文件组成", 90)
    y = para(p, "投标文件须按下表所列单元分别编制、装订，每个单元单独封面并加盖公章。", 120, indent=2)
    cols = [40, 160, 129.3, 130]
    rows = [
        ("序号", "单元名称", "格式要求", "备注"),
        ("1", "封面", "按格式 01", "注明项目名称、编号、投标人名称"),
        ("2", "投标函", "按格式 02", "签字盖章"),
        ("3", "法定代表人授权委托书", "按格式 03", "附身份证复印件"),
        ("4", "投标人资格证明文件", "自拟", "营业执照、社保、税收等"),
        ("5", "投标保证金缴纳证明", "自拟", "银行回单复印件"),
        ("6", "承诺函", "按格式 04", "无重大违法记录声明等"),
        ("7", "中小企业声明函", "自拟", "如适用"),
        ("8", "技术参数响应表", "按格式 05", "逐条响应并注明偏离"),
        ("9", "项目实施方案", "自拟", "含进度计划与人员配置"),
        ("10", "售后服务方案", "自拟", "含响应时限承诺"),
        ("11", "报价明细表", "按格式 06", "分项报价"),
        ("12", "报价表（开标一览表）", "按格式 07", "总报价，大小写一致"),
    ]
    table(p, y, cols, rows, header=rows[0], size=9, lh=12)
    y = para(p, "注：以上单元均须按顺序装订成册，投标文件一式五份（一正四副）。", y + 30, indent=2, size=9)
    footer(p)

    doc.subset_fonts()          # 字体子集化，避免整包嵌入（59MB → ~200KB）
    doc.save(out)
    print("PDF 已生成:", out, "共", len(doc), "页")

# ---------- docx 模板生成 ----------

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def set_run_font(run, name="宋体", size=12, bold=False, underline=False, western="Times New Roman"):
    run.font.name = western
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.underline = underline
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), western)
    rFonts.set(qn("w:hAnsi"), western)
    rFonts.set(qn("w:eastAsia"), name)

def set_table_fixed(table, widths_cm):
    """建表三件套：tblW + tblLayout=fixed + 逐格 tcW + 首行 tblHeader（跨页表头重复）。
    Windows WPS 实测（T2）：模板缺 tblHeader 时跨页不重复表头——真实官方模板带表头的表都有它。"""
    total_twips = int(sum(widths_cm) * 567)
    tbl = table._tbl
    tblPr = tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:type"), "dxa")
    tblW.set(qn("w:w"), str(total_twips))
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    # 首行表头跨页重复（T2 实测修复：此前模板缺此项，WPS 跨页不重复表头）
    trPr = table.rows[0]._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))
    for row in table.rows:
        for i, cell in enumerate(row.cells):
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:type"), "dxa")
            tcW.set(qn("w:w"), str(int(widths_cm[i % len(widths_cm)] * 567)))

def new_doc():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    sec.left_margin = Cm(3.17)
    sec.right_margin = Cm(3.17)
    return doc

def para(doc, text="", font="宋体", size=12, bold=False, align=None, underline=False, indent=False, line=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    pf = p.paragraph_format
    if line:
        pf.line_spacing = Pt(line)
    else:
        pf.line_spacing = 1.5
    if indent:
        pf.first_line_indent = Pt(size * 2)
    if text:
        r = p.add_run(text)
        set_run_font(r, name=font, size=size, bold=bold, underline=underline)
    return p

def title(doc, text):
    return para(doc, text, font="黑体", size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, line=28)

def signoff(doc, lines):
    """落款块：右对齐。"""
    for t in lines:
        para(doc, t, size=12, align=WD_ALIGN_PARAGRAPH.RIGHT)

def save(doc, path):
    doc.save(path)
    print("docx 已生成:", path)

def docx_templates(base):
    # 格式01 封面
    d = new_doc()
    para(d, "【合成测试数据】", font="黑体", size=9, align=WD_ALIGN_PARAGRAPH.LEFT, line=14)
    para(d, "青禾县实验中学智慧教室设备采购项目", font="黑体", size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, line=30)
    para(d, "投　标　文　件", font="黑体", size=22, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, line=36)
    para(d, "（项目编号：SYNTH-2026-001）", size=12, align=WD_ALIGN_PARAGRAPH.CENTER, line=22)
    para(d, "投标人名称：＿＿＿＿＿＿＿＿＿＿＿＿（盖章）", size=12, line=24)
    para(d, "法定代表人或授权代表（签字）：＿＿＿＿＿＿＿＿＿＿", size=12, line=24)
    para(d, "日期：＿＿＿＿年＿＿月＿＿日", size=12, line=24)
    save(d, os.path.join(base, "格式01-封面.docx"))

    # 格式02 投标函
    d = new_doc()
    title(d, "投　标　函")
    para(d, "致：青禾县实验中学")
    para(d, "我方已仔细研究了贵方发出的青禾县实验中学智慧教室设备采购项目（项目编号：SYNTH-2026-001）招标文件及其澄清文件，愿意按照招标文件的要求参加投标，并作出如下承诺：", indent=True)
    para(d, "1. 投标总报价为人民币（大写）：＿＿＿＿＿＿＿＿＿＿元整（¥＿＿＿＿＿＿＿＿元）。", indent=True)
    para(d, "2. 交货期：合同签订后＿＿＿日内完成供货、安装与调试。")
    para(d, "3. 质保期：验收合格之日起＿＿年。")
    para(d, "4. 我方提供的投标文件自投标截止之日起 90 日历日内有效。")
    para(d, "5. 我方完全理解并接受招标文件的全部内容和要求，不附加任何偏离条件。")
    signoff(d, ["投标人（盖章）：＿＿＿＿＿＿＿＿＿＿＿＿", "法定代表人或授权代表（签字）：＿＿＿＿＿＿＿＿", "日期：＿＿＿＿年＿＿月＿＿日"])
    save(d, os.path.join(base, "格式02-投标函.docx"))

    # 格式03 法定代表人授权委托书
    d = new_doc()
    title(d, "法定代表人授权委托书")
    para(d, "致：青禾县实验中学")
    para(d, "本授权委托书声明：我＿＿＿＿（姓名）系＿＿＿＿＿＿＿＿＿＿＿＿（投标人名称）的法定代表人，现授权委托＿＿＿＿（姓名）为我方代理人，以我方名义参加青禾县实验中学智慧教室设备采购项目（项目编号：SYNTH-2026-001）的投标活动。", indent=True)
    para(d, "代理人无转委托权，特此委托。")
    para(d, "委托期限：自本授权委托书签署之日起至投标有效期届满之日止。")
    para(d, "附：法定代表人和委托代理人身份证复印件。")
    signoff(d, ["法定代表人（签字）：＿＿＿＿＿＿＿＿＿＿", "委托代理人（签字）：＿＿＿＿＿＿＿＿＿＿", "投标人（盖章）：＿＿＿＿＿＿＿＿＿＿＿＿", "日期：＿＿＿＿年＿＿月＿＿日"])
    save(d, os.path.join(base, "格式03-法定代表人授权委托书.docx"))

    # 格式04 承诺函
    d = new_doc()
    title(d, "承　诺　函")
    para(d, "致：青禾县实验中学")
    para(d, "我方郑重承诺：", indent=True)
    para(d, "1. 我方参加政府采购活动前三年内，在经营活动中没有重大违法记录；")
    para(d, "2. 我方具有依法缴纳税收和社会保障资金的良好记录；")
    para(d, "3. 我方提供的全部投标资料真实、合法、有效，如有虚假，愿承担一切法律责任；")
    para(d, "4. 我方自觉抵制政府采购领域商业贿赂行为。")
    signoff(d, ["投标人（盖章）：＿＿＿＿＿＿＿＿＿＿＿＿", "法定代表人或授权代表（签字）：＿＿＿＿＿＿＿＿", "日期：＿＿＿＿年＿＿月＿＿日"])
    save(d, os.path.join(base, "格式04-承诺函.docx"))

    # 格式05 技术参数响应表 —— 技术要求列与正本第三章逐字一致（8 行全量）
    d = new_doc()
    title(d, "技术参数响应表")
    para(d, "项目编号：SYNTH-2026-001　　投标人名称：＿＿＿＿＿＿＿＿＿＿＿＿")
    t = d.add_table(rows=9, cols=7)
    widths = [1.0, 2.0, 0.8, 4.6, 3.6, 1.0, 1.6]
    header = ["序号", "品目", "标注", "招标技术要求", "投标响应内容", "偏离", "佐证页码"]
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        set_run_font(r, name="黑体", size=9, bold=True)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    sample_rows = [
        ("1", "智慧黑板", "★", "整机显示尺寸不小于 86 英寸，采用 LED 背光液晶屏", "【待填】", "", ""),
        ("2", "智慧黑板", "★", "物理分辨率不低于 3840×2160，支持 20 点触控", "【待填】", "", ""),
        ("3", "智慧黑板", "▲", "内置 OPS 模块，处理器不低于八核，内存不小于 8GB", "【待填】", "", ""),
        ("4", "录播主机", "★", "支持不少于 4 路高清视频信号同时接入", "【待填】", "", ""),
        ("5", "录播主机", "▲", "内置存储容量不小于 2TB，支持断网本地录制", "【待填】", "", ""),
        ("6", "互动教学系统", "★", "支持师生互动、屏幕广播与随堂测验功能", "【待填】", "", ""),
        ("7", "互动教学系统", "", "支持与学校现有班牌系统数据对接", "【待填】", "", ""),
        ("8", "辅材及安装", "", "含安装调试、线材、培训，质保期内免费上门服务", "【待填】", "", ""),
    ]
    for ri, row in enumerate(sample_rows, start=1):
        for ci, val in enumerate(row):
            c = t.rows[ri].cells[ci]
            c.text = ""
            r = c.paragraphs[0].add_run(val)
            set_run_font(r, name="宋体", size=9)
            if ci in (0, 2):
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_table_fixed(t, widths)
    para(d, "注：对每一项招标要求逐条响应，未响应的行按负偏离处理；偏离栏填「正偏离/无偏离/负偏离」。", size=9, line=12)
    save(d, os.path.join(base, "格式05-技术参数响应表.docx"))

    # 格式06 报价明细表
    d = new_doc()
    title(d, "报价明细表")
    para(d, "项目编号：SYNTH-2026-001　　投标人名称：＿＿＿＿＿＿＿＿＿＿＿＿")
    t = d.add_table(rows=5, cols=7)
    widths = [0.8, 1.8, 3.0, 3.4, 1.4, 1.8, 1.8]
    header = ["序号", "品目", "规格型号", "技术参数摘要", "数量", "单价（元）", "总价（元）"]
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        set_run_font(r, name="黑体", size=9, bold=True)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    rows = [
        ("1", "智慧黑板", "【待填】", "86 英寸/4K/20 点触控", "12", "【待填】", "【待填】"),
        ("2", "录播主机", "【待填】", "4 路输入/2TB", "3", "【待填】", "【待填】"),
        ("3", "互动教学系统", "【待填】", "互动/广播/测验", "15", "【待填】", "【待填】"),
        ("合计", "", "", "", "", "", "【待填】"),
    ]
    for ri, row in enumerate(rows, start=1):
        for ci, val in enumerate(row):
            c = t.rows[ri].cells[ci]
            c.text = ""
            r = c.paragraphs[0].add_run(val)
            set_run_font(r, name="宋体", size=9, bold=(row[0] == "合计"))
    set_table_fixed(t, widths)
    para(d, "投标总报价（大写）：＿＿＿＿＿＿＿＿＿＿＿＿＿＿元整（¥＿＿＿＿＿＿＿＿元）。", line=24)
    para(d, "注：总报价与开标一览表一致；分项合计等于总报价。", size=9, line=12)
    save(d, os.path.join(base, "格式06-报价明细表.docx"))

    # 格式07 报价表（开标一览表）
    d = new_doc()
    title(d, "报价表（开标一览表）")
    para(d, "项目编号：SYNTH-2026-001　　投标人名称：＿＿＿＿＿＿＿＿＿＿＿＿")
    t = d.add_table(rows=6, cols=3)
    widths = [1.4, 4.0, 9.0]
    header = ["序号", "项目", "内容"]
    for i, h in enumerate(header):
        c = t.rows[0].cells[i]
        c.text = ""
        r = c.paragraphs[0].add_run(h)
        set_run_font(r, name="黑体", size=10, bold=True)
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    rows = [
        ("1", "投标总报价（大写）", "＿＿＿＿＿＿＿＿＿＿＿＿＿＿元整"),
        ("2", "投标总报价（小写）", "¥＿＿＿＿＿＿＿＿元"),
        ("3", "交货期", "＿＿＿＿＿＿＿＿＿＿＿＿"),
        ("4", "质保期", "＿＿＿＿＿＿＿＿＿＿＿＿"),
        ("5", "投标有效期", "＿＿＿＿＿＿＿＿＿＿＿＿"),
    ]
    for ri, row in enumerate(rows, start=1):
        for ci, val in enumerate(row):
            c = t.rows[ri].cells[ci]
            c.text = ""
            r = c.paragraphs[0].add_run(val)
            set_run_font(r, name="宋体", size=10)
            if ci == 0:
                c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_table_fixed(t, widths)
    para(d, "注：本表用于开标时唱标，内容与投标文件其他部分必须一致；大小写不一致的按大写为准。", size=9, line=12)
    save(d, os.path.join(base, "格式07-报价表（开标一览表）.docx"))

def main():
    base = HERE
    att_dir = os.path.join(base, "附件")
    info_dir = os.path.join(base, "投标主体资料")
    os.makedirs(att_dir, exist_ok=True)
    os.makedirs(info_dir, exist_ok=True)
    # 清掉旧版附件，防新旧并存
    for f in os.listdir(att_dir):
        if f.endswith(".docx"):
            os.remove(os.path.join(att_dir, f))
    pdf_build(os.path.join(base, "招标文件-SYNTH-2026-001.pdf"))
    docx_templates(att_dir)

    # 投标主体资料（虚构）
    info = """# 投标人信息（合成测试数据）

> ⚠️ 本文件全部信息为虚构，仅用于技能回归测试，不得用于任何真实活动。

- 投标人全称：青禾市晨光教学设备销售有限公司（虚构）
- 统一社会信用代码：91370000SYNTH2026001（虚构编码，格式示意）
- 注册地址：青禾市青禾区示例路 88 号（虚构）
- 法定代表人：示例名（虚构）
- 联系电话：000-00000000（虚构）
- 开户行：示例银行青禾支行（虚构）
- 银行账号：0000000000000000（虚构）
- 企业规模：小型（用于中小企业声明测试）
- 业绩材料：另行提供（测试时可用虚构合同占位）
"""
    with open(os.path.join(info_dir, "投标人信息.md"), "w", encoding="utf-8") as f:
        f.write(info)

    profile = """# project-profile.yaml —— eval 种子项目配置（合成测试数据）
project:
  name: 青禾县实验中学智慧教室设备采购项目（合成测试数据）
  code: SYNTH-2026-001
  agent_code: SYNTH-AGENT-001（虚构）
  package: 1
  bid_deadline: 2026-12-25T09:00:00
  selfcheck_deadline: 2026-12-20
  max_price: 980000.00
  abnormal_low_line: 0.65

bidder:
  name: 青禾市晨光教学设备销售有限公司（虚构）
  credit_code: 91370000SYNTH2026001（虚构）
  address: 青禾市青禾区示例路 88 号（虚构）
  legal_person: 示例名（虚构）
  legal_person_id: （虚构，留空）
  contact: 000-00000000（虚构）
  email: test@example.invalid
  bank: 示例银行青禾支行（虚构）
  bank_account: 0000000000000000（虚构）
  scale: 小型

documents:
  tender_source: 招标文件-SYNTH-2026-001.pdf
  templates_dir: 附件
  volumes:
    - dir: 20_第一册_资格文件
      kind: qualification
    - dir: 21_第二册_商务文件
      kind: commercial
    - dir: 22_第三册_技术文件
      kind: technical
    - dir: 23_第四册_报价文件
      kind: pricing

submission:
  mode: separate_files
  units: [封面, 投标函, 法定代表人授权委托书, 投标人资格证明文件, 投标保证金缴纳证明, 承诺函, 中小企业声明函, 技术参数响应表, 项目实施方案, 售后服务方案, 报价明细表, 报价表]

layout:
  paper: A4
  margin_cm: {top: 2.54, bottom: 2.54, left: 3.17, right: 3.17}
  page_width_twips: 11906
  page_height_twips: 16838
  content_width_twips: 8312
  title:   {font: 黑体, size_cn: 二号, align: center, line_pt: 36, line_rule: exact}
  body:    {font: 宋体, size_cn: 小四, indent_chars: 2, line_rule: '1.5'}
  table:   {font: 宋体, size_cn: 小五, bold: false, v_align: center}
  western_font: Times New Roman
  color: "000000"
  page_number: false
  print: {duplex: true, binding: left}

signoff:
  auto_scan: true
  date: 2026年12月25日
  merged_doc_max_signoff: 2

rules:
  protect_underline: true
  content_baseline: true
  forbid_internal_wording: true
  require_source_citation: true
"""
    with open(os.path.join(base, "project-profile.yaml"), "w", encoding="utf-8") as f:
        f.write(profile)
    print("profile 已生成")

if __name__ == "__main__":
    main()
