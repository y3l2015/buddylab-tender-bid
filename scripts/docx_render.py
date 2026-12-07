#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_render —— 通用版式渲染器（v4.0.2）

收编项目实测确认的三份脚本能力（unify_layout / signature_fix / multilevel），
参数全部来自排版参数文件，**模型零裁量**：

  unify    统一呈现层：A4/边距、正文宋体小四 1.5、标题黑体、表格宋体 9pt 单倍、
           删空段（封面除外）、删空图占位、w:trPr 顺序修复
  signoff  落款归一化：右对齐顶格、签字/签章项右缩 4 字符、段前 24pt、清高亮、
           双日期修复、空字段按项目配置补齐
  number   方案类文件多级编号：1/1.1/1.1.1（手写文本编号，非 Word 自动列表）
  all      三合一（顺序：number → unify → signoff）

依赖：python-docx + pyyaml（T1，由 scripts/bootstrap.py 按 requirements.lock 安装）。

用法：
  macOS:    python3 scripts/docx_render.py --root <dir> [--mode all] [--dry-run]
  Windows:  py -3 scripts\\docx_render.py --root <dir> [--mode all] [--dry-run]
  --profile <yaml>   排版参数（默认 assets/layout-profile.default.yaml）
  --project <yaml>   project-profile.yaml（落款补齐用 bidder.name/contact、signoff.date）
  --cover <关键词>   封面文件名关键词（默认「封面」，封面跳过空段删除、标题 36pt）
  [files...]         指定文件；缺省为 root 下全部 docx（跳过 存档/备份/.state）
"""
import argparse
import os
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
import yaml

SKILL = Path(__file__).resolve().parent.parent
DEFAULT_PROFILE = SKILL / "assets" / "layout-profile.default.yaml"

SKIP_DIR_PARTS = {".state", ".git", ".workbuddy", "node_modules", "__pycache__", "存档", "备份"}
SIGNOFF_KEYS = ("盖章", "签章", "签字", "公章", "被授权人", "日期", "日 期",
                "投标人全称", "企业名称", "单位名称", "法定代表人")


def deep_merge(base, extra):
    out = dict(base)
    for k, v in (extra or {}).items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def load_profile(args):
    with open(args.profile, encoding="utf-8") as f:
        prof = yaml.safe_load(f)
    if args.project and Path(args.project).exists():
        with open(args.project, encoding="utf-8") as f:
            proj = yaml.safe_load(f) or {}
        if proj.get("layout"):
            prof = deep_merge(prof, {"body": proj["layout"].get("body", {}),
                                     "page": proj["layout"].get("page", {})})
        args._project_data = proj
    else:
        args._project_data = {}
    return prof


def set_font(run, name, size_pt=None, bold=None, western="Times New Roman"):
    rpr = run._r.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.append(rf)
    rf.set(qn("w:ascii"), western)
    rf.set(qn("w:hAnsi"), western)
    rf.set(qn("w:eastAsia"), name)
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold


def jc_of(p):
    pPr = p._p.pPr
    if pPr is None:
        return None
    jc = pPr.find(qn("w:jc"))
    return jc.get(qn("w:val")) if jc is not None else None


def shade_cell(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), hexcolor)
    tcPr.append(shd)


def set_header_repeat(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
              "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"]


def fix_trpr_order(doc):
    for tr in doc.element.body.iter(qn("w:tr")):
        trPr = tr.find(qn("w:trPr"))
        if trPr is None:
            continue
        kids = list(trPr)
        kids.sort(key=lambda e: TRPR_ORDER.index(e.tag.split("}")[1])
                  if e.tag.split("}")[1] in TRPR_ORDER else 99)
        for k in kids:
            trPr.remove(k)
        for k in kids:
            trPr.append(k)


def is_cover(path, cover_kw):
    return cover_kw in os.path.basename(path)


# ── 三个模式 ──────────────────────────────────────────────────────────────
def _apply_level_style(p, s, prof):
    """按层级配置统一样式（字体/字号/加粗/对齐/缩进/段前后/行距/keep_with_next）。"""
    for r in p.runs:
        if r.text.strip():
            set_font(r, s["font"], s["size_pt"], s["bold"])
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf.first_line_indent = Cm(s.get("first_line_indent_cm", 0))
    pf.left_indent = Cm(s.get("indent_cm", 0))
    pf.space_before = Pt(s.get("before_pt", 0))
    pf.space_after = Pt(s.get("after_pt", 0))
    pf.line_spacing = s.get("line_spacing", 1.5)
    pf.keep_with_next = prof["headings"]["keep_with_next"]


def mode_number(doc, prof, path, cover_kw, changed):
    """方案类文件多级编号。

    number_mode=renumber（default）：一、/（一）/1./（1）重编为 1/1.1/1.1.1/1.1.1.1；
    number_mode=restyle（common）：七级编号原样保留，只按检测级别统一样式。
    """
    name = os.path.basename(path)
    if not any(k in name for k in prof["headings"]["number_files_keywords"]):
        return changed
    heads = prof["headings"]
    patterns = heads["number_patterns"]
    lv = heads["levels"]
    sep = heads["separator"]
    res = {k: re.compile(v) for k, v in patterns.items()}

    if heads.get("number_mode") == "restyle":
        for p in doc.paragraphs:
            t = p.text.strip()
            if not t:
                continue
            for lvl in sorted(res, key=lambda k: int(k[1:])):
                if res[lvl].match(t):
                    _apply_level_style(p, lv[f"L{int(lvl[1:])}"], prof)
                    changed += 1
                    break
        return changed

    c = [0, 0, 0, 0]
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        m = res["L1"].match(t)
        if m:
            c[0] += 1; c[1] = c[2] = c[3] = 0
            new, level = f"{c[0]}{sep}{res['L1'].sub('', t).strip()}", 1
        else:
            m = res["L2"].match(t)
            if m:
                c[1] += 1; c[2] = c[3] = 0
                new, level = f"{c[0]}.{c[1]}{sep}{res['L2'].sub('', t).strip()}", 2
            else:
                is_head = bool(p.runs and (p.runs[0].bold or
                                           (p.runs[0].font.size and p.runs[0].font.size.pt >= 14)))
                m = res["L3"].match(t) if is_head else None
                if m:
                    c[2] += 1; c[3] = 0
                    new, level = f"{c[0]}.{c[1]}.{c[2]}{sep}{res['L3'].sub('', t).strip()}", 3
                else:
                    m = res["L4"].match(t)
                    if m:
                        c[3] += 1
                        new, level = f"{c[0]}.{c[1]}.{c[2]}.{c[3]}{sep}{res['L4'].sub('', t).strip()}", 4
                    else:
                        continue
        if p.runs:
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ""
        else:
            p.add_run(new)
        s = lv[f"L{level}"]
        _apply_level_style(p, s, prof)
        changed += 1
    return changed


def mode_unify(doc, prof, path, cover_kw, changed):
    page, body, table = prof["page"], prof["body"], prof["table"]
    for sec in doc.sections:
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        m = page["margin_cm"]
        sec.top_margin, sec.bottom_margin = Cm(m["top"]), Cm(m["bottom"])
        sec.left_margin, sec.right_margin = Cm(m["left"]), Cm(m["right"])

    cover = is_cover(path, cover_kw)
    if prof["rules"]["remove_empty_paragraphs"] and not cover:
        for p in list(doc.paragraphs):
            if p.text.strip():
                continue
            if p._p.findall(".//" + qn("w:drawing")) or p._p.findall(".//" + qn("w:br")):
                continue
            p._p.getparent().remove(p._p)
            changed += 1

    body_ps = [p for p in doc.paragraphs]
    first_done = False

    def title_like(q):
        t = q.text.strip()
        return bool(t) and len(t) <= 25 and bool(q.runs and q.runs[0].bold) \
            and not re.search(r"[。，；：、]", t)

    for p in body_ps:
        txt = p.text.strip()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = body["line_spacing"]
        if not txt:
            continue
        if cover and not first_done and len(txt) <= 40 and \
                (p.alignment == WD_ALIGN_PARAGRAPH.CENTER or
                 (p.runs and p.runs[0].font.size and p.runs[0].font.size.pt >= 20)):
            first_done = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            # 两套 profile 兼容：default 的 cover 是平面键；common 的 cover 按部位分键
            cspec = prof["cover"].get("doc_title") or prof["cover"].get("project_name") or {}
            cf = cspec.get("font", prof["cover"].get("font", "黑体"))
            cs = cspec.get("size_pt", prof["cover"].get("size_pt", 22))
            for r in p.runs:
                if r.text.strip():
                    set_font(r, cf, cs, True)
            changed += 1
            continue
        is_title = (not first_done) and len(txt) <= 40 and (
            p.alignment == WD_ALIGN_PARAGRAPH.CENTER or
            (p.runs and p.runs[0].font.size and p.runs[0].font.size.pt >= 15))
        if is_title:
            first_done = True
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            nxt = next((q for q in body_ps[body_ps.index(p) + 1:] if q.text.strip()), None)
            p.paragraph_format.space_after = Pt(2 if (nxt is not None and title_like(nxt))
                                                else prof["title"]["space_after_pt"])
            p.paragraph_format.line_spacing = prof["title"]["line_spacing"]
            for r in p.runs:
                if r.text.strip():
                    set_font(r, prof["title"]["font"], prof["title"]["size_pt"], True)
            changed += 1
            continue
        _sz = p.runs[0].font.size.pt if (p.runs and p.runs[0].font.size) else 0
        is_h1 = bool(re.match(r"^[一二三四五六七八九十]+、", txt)) and bool(p.runs and p.runs[0].bold)
        is_head = bool(p.runs and p.runs[0].bold) or \
            (bool(re.match(r"^[一二三四五六七八九十]+、", txt)) and _sz >= 14)
        is_label = (len(txt) <= 30 and (txt.endswith("：") or txt.endswith(":"))) or \
            txt.startswith(("投标人名称", "日期", "日 期", "法定代表人", "企业名称",
                            "单位名称", "被授权人", "致：", "致:"))
        pPr = p._p.get_or_add_pPr()
        old = pPr.find(qn("w:ind"))
        if old is not None:
            pPr.remove(old)
        if is_head or is_label or jc_of(p) == "center":
            pass
        else:
            p.paragraph_format.first_line_indent = Cm(body["first_line_indent_cm"])
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if p.runs and p.runs[0].font.size and p.runs[0].font.size.pt >= 16:
            p.paragraph_format.line_spacing = 1.2
        for r in p.runs:
            if not r.text.strip():
                continue
            if r.bold:
                sz = r.font.size.pt if r.font.size else body["size_pt"]
                set_font(r, "黑体", max(12, min(16, sz)), True)
            else:
                set_font(r, body["font"], body["size_pt"])
        changed += 1

    for t in doc.tables:
        for ri, row in enumerate(t.rows):
            if ri == 0 and table.get("header_repeat", False):
                set_header_repeat(row)
            for cell in row.cells:
                if ri == 0 and table.get("header_shading"):
                    shade_cell(cell, table["header_shading"])
                hdr_font = table.get("header_font", table["font"])
                hdr_size = table.get("header_size_pt", table["size_pt"])
                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = table["line_spacing"]
                    if table.get("cell_align") == "center":
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif ri == 0 and table.get("header_align") == "center":
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for r in p.runs:
                        if not r.text.strip():
                            continue
                        if ri == 0 and table.get("header_bold", True):
                            set_font(r, hdr_font, hdr_size, True)
                        else:
                            set_font(r, table["font"], table["size_pt"], None)

    if prof["rules"]["remove_empty_graphics"]:
        for dr in list(doc.element.body.iter(qn("w:drawing"))):
            if dr.find(".//" + qn("a:blip")) is None:
                dr.getparent().remove(dr)
                changed += 1

    if prof["rules"]["fix_trpr_order"]:
        fix_trpr_order(doc)
    return changed


def mode_signoff(doc, prof, path, cover_kw, changed):
    proj = getattr(prof, "_project", {})
    company = (proj.get("bidder") or {}).get("name") or ""
    phone = (proj.get("bidder") or {}).get("contact") or ""
    so = prof["signoff"]
    seen = False
    for p in doc.paragraphs:
        t = p.text
        if not t.strip() or not any(k in t for k in SIGNOFF_KEYS):
            continue
        nt = t
        nt = nt.replace("日期：日期：", "日期：").replace("日期: 日期:", "日期：")
        nt = re.sub(r"日期[：:]\s+(\d{4}年)", r"日期：\1", nt)
        nt = re.sub(r"日\s*期[：:]\s+(\d{4}年)", r"日 期：\1", nt)
        if so["fix_double_date"] and company:
            nt = re.sub(r"(投标人全称（公章）：)\s*$", r"\1" + company, nt)
            nt = re.sub(r"(单位名称（单位电子签章）：)\s*$", r"\1" + company, nt)
        if company and phone:
            nt = re.sub(r"(被授权人：\(签字或盖章\)\s+联系电话：)\s*$", r"\1" + phone, nt)
        if nt != t:
            if p.runs:
                p.runs[0].text = nt
                for r in p.runs[1:]:
                    r.text = ""
            else:
                p.add_run(nt)
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.right_indent = \
            Cm(so["sign_item_right_indent_cm"] if ("签字" in nt or "签章" in nt)
               else so["right_indent_cm"])
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(so["space_before_pt"] if not seen else 0)
        p.paragraph_format.space_after = Pt(so["space_after_pt"])
        p.paragraph_format.line_spacing = so["line_spacing"]
        seen = True
        for r in p.runs:
            if not r.text.strip():
                continue
            if so["clear_highlight"]:
                r.font.highlight_color = None
            set_font(r, so["font"], so["size_pt"], so["bold"])
        changed += 1
    return changed


MODES = {"number": mode_number, "unify": mode_unify, "signoff": mode_signoff}


def iter_files(args):
    if args.files:
        return [Path(f) for f in args.files]
    out = []
    for dirpath, dirnames, filenames in os.walk(args.root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIR_PARTS]
        for fn in sorted(filenames):
            if fn.lower().endswith(".docx") and not fn.startswith("~$"):
                out.append(Path(dirpath) / fn)
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description="通用版式渲染器（模型零裁量）")
    ap.add_argument("--root", default=".")
    ap.add_argument("--profile", default=str(DEFAULT_PROFILE))
    ap.add_argument("--project", default=None, help="project-profile.yaml（落款补齐）")
    ap.add_argument("--mode", default="all", choices=["all", "unify", "signoff", "number"])
    ap.add_argument("--cover", default="封面", help="封面文件名关键词")
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("files", nargs="*")
    args = ap.parse_args(argv)

    if not Path(args.profile).exists():
        raise SystemExit(f"[E_USAGE] 排版参数文件不存在：{args.profile}")
    prof = load_profile(args)
    prof["_project"] = args._project_data

    modes = list(MODES) if args.mode == "all" else [args.mode]
    for path in iter_files(args):
        d = Document(str(path))
        changed = 0
        for m in modes:
            changed = MODES[m](d, prof, str(path), args.cover, changed)
        if args.dry_run:
            print(f"[dry-run] {path} 将改 {changed} 处（{'+'.join(modes)}）")
            continue
        if changed:
            d.save(str(path))
        print(f"✅ {path} 已处理 {changed} 处（{'+'.join(modes)}）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
