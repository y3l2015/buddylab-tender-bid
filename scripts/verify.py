#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
verify —— 标书 docx 通用复验（零依赖，v0.1）

把 04 踩坑库里「能写成 if」的那些固化成断言，取代每个项目现场重写 verify_all.py。

设计原则（与 SKILL.md 一致）：

- **致命项与白名单分开**（踩坑 #29）。致命项计入结论；白名单项（`【待填】`、
  "第 __ 页"这类已知占位）只统计、不拉红，否则永远"不通过"。
- 只读。不改任何文件。
- 零第三方依赖：直接解 zip 读 word/document.xml。
- 每条检查标注对应的踩坑编号，方便回溯为什么有这条。

检查项（v0.1，11 条）：

| code        | 检查                        | 踩坑 |
|-------------|-----------------------------|------|
| a4          | 纸张必须 A4（11906×16838）  | #4   |
| table_wide  | 表格列宽合计 ≤ 版心         | #7   |
| table_props | 建表三件套 tblW/tblLayout/tcW | #51 |
| underline   | 整段几乎全下划线（旧残留）  | #1   |
| lang        | 策略性表述 / 内部工作语言   | 铁律5 |
| placeholder | `【待填】` 占位（白名单统计）| 铁律5 |
| md_residue  | `**` 等 Markdown 残留       | 清单 |
| ascii_art   | ASCII 框线图示残留          | #22  |
| img_wide    | 图片超出限宽（15cm）        | #62  |
| img_placeholder | graphicData 无 blip（占位图）| 05九 |
| page_size_mixed | 同一文件多个 sectPr 纸张不一致 | #4 |
| trpr        | w:trPr 子元素顺序 / 表头行重复 | #2 #3 |

用法：
    python scripts/verify.py --root .
    python scripts/verify.py --root . --json
    python scripts/verify.py --root . --only a4,underline
    python scripts/verify.py --root . --strict      # 白名单项也计为失败

退出码：0 全部通过 / 2 有致命项 / 3 参数错误
"""

import argparse
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS = {"w": W, "wp": WP, "a": A}

A4_W, A4_H = 11906, 16838          # twips
EMU_PER_CM = 360000
IMG_MAX_CM = 15                     # 版心 15cm 限宽（03 号文档）
TWIPS_PER_CM = 567

# 策略性表述 / 内部工作语言（05 第六节，逐条来自真实泄漏）
LANG_FATAL = [
    # 只收「暴露打分算计」的组合式表达；裸「评委」在招标原文里很常见（评委会），不能判红
    "评委看", "评委认为", "评委关注", "评审看", "评委评分时",
    "招标文件未要求提供", "故不附", "故只填", "不减分", "拿满分",
    "评分规则原文", "某总", "待你确认", "建议分工", "状态：框架稿",
    "【内部", "脚本内",
]
LANG_WARN = ["待与", "本册", "本文件", "视情况", "暂定", "TODO", "XXX"]

PLACEHOLDER_RE = re.compile(r"[【\[［]\s*待填")
MD_RESIDUE_RE = re.compile(r"\*\*|^#{1,6}\s|`{1,3}[^`]")
ASCII_ART_RE = re.compile(r"[│─┌┐└┘├┤┬┴┼╔╗╚╝║═]{3,}")

# 注意：不要把 90_工作稿 整目录跳过——上传包/最终成果常放在它下面，
# 整目录跳过会造成「0 份扫描→假通过」。是否验件由下面的 delivery_only 判定。
SKIP_DIR_PARTS = {".state", ".git", ".workbuddy", "node_modules", "__pycache__",
                  "assets", "存档", "备份"}
SKIP_NAME_CONTAINS = ("example", "_回溯", "改前", "改后")
# W1_/W2_ 是项目约定的内部工作文档（分镜脚本、厂家交办单），不随标书提交，
# 里面出现「招标文件未要求提供」这类话是正常的内部说明，不能按交付件判红。
SKIP_NAME_PREFIXES = ("~$", "W1_", "W2_")


def should_skip(p: Path, root: Path) -> bool:
    try:
        rel = p.relative_to(root)
    except ValueError:
        return True
    if any(part in SKIP_DIR_PARTS for part in rel.parts[:-1]):
        return True
    name = p.name
    if name.startswith(SKIP_NAME_PREFIXES):
        return True
    low = name.lower()
    return any(k in low for k in SKIP_NAME_CONTAINS)


# 只验交付件：四册 / 最终成果 / 上传包 / 成品 / 交付 / output / upload。
# 根目录的说明类 docx（需求清单、澄清函草案）不受交付标准约束，不该被拉红。
# 修 F2（v4.0.2，补成品/交付）+ Windows 实测（v4.0.3，补 upload：英文目录名同样假通过）。
# 教训：目录名匹配本身脆弱——任何新目录命名都要先过本正则，别让「扫描 0 份假通过」第三次复发。
DELIVERY_DIR_RE = re.compile(r"(册|最终成果|上传|上传包|成品|交付|output|upload)")


def iter_docx(root: Path, delivery_only=True):
    for p in sorted(root.rglob("*.docx")):
        if not p.is_file() or should_skip(p, root):
            continue
        if delivery_only and not DELIVERY_DIR_RE.search(str(p.relative_to(root))):
            continue
        yield p


def load(path: Path):
    """返回 (document xml 根, {part_name: bytes}) 或 (None, None)。"""
    try:
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            xml = z.read("word/document.xml")
            extras = {n: z.read(n) for n in names if n.startswith("word/") and n.endswith(".xml")}
        return ET.fromstring(xml), extras
    except (KeyError, zipfile.BadZipFile, ET.ParseError, OSError):
        return None, None


def twips(el, attr):
    v = el.get("{%s}%s" % (W, attr))
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


# ── 各检查：返回 [(file, detail, fatal)] ──────────────────────────────────
def check_a4(path, doc, extras):
    out = []
    sizes = set()
    for sect in doc.iter("{%s}sectPr" % W):
        pg = sect.find("w:pgSz", NS)
        if pg is None:
            continue
        w, h = twips(pg, "w"), twips(pg, "h")
        sizes.add((w, h))
        if (w, h) != (A4_W, A4_H):
            out.append((path, f"纸张 {w}×{h}（非 A4 {A4_W}×{A4_H}）", True))
    if len(sizes) > 1:
        out.append((path, f"同一文件 {len(sizes)} 种纸张：{sorted(sizes)}", True))
    return out


def _content_width(doc):
    content_w = 8312
    sect = doc.find(".//{%s}sectPr" % W)
    if sect is not None:
        pg = sect.find("w:pgSz", NS)
        mar = sect.find("w:pgMar", NS)
        if pg is not None:
            pw = twips(pg, "w") or A4_W
            left = twips(mar, "left") if mar is not None else 0
            right = twips(mar, "right") if mar is not None else 0
            content_w = pw - (left or 0) - (right or 0)
    return content_w


def check_table_wide(path, doc, extras):
    """表格列宽合计超版心 → 打印被裁。致命。"""
    out = []
    content_w = _content_width(doc)
    for ti, tbl in enumerate(doc.iter("{%s}tbl" % W)):
        grid = tbl.find("w:tblGrid", NS)
        cols = []
        if grid is not None:
            for gc in grid.findall("w:gridCol", NS):
                v = twips(gc, "w")
                if v:
                    cols.append(v)
        if cols:
            total = sum(cols)
            if total > content_w:
                cm = (total - content_w) / TWIPS_PER_CM
                # 容差：<0.1cm 的溢出（如 1 twip 舍入差）不可感知，不算致命（#29 误判代价）
                if cm > 0.1:
                    out.append((path, f"表{ti} 列宽 {total} 超版心 {content_w}（溢出 {cm:.2f}cm）", True))
    return out


def check_table_props(path, doc, extras):
    """建表三件套 tblW/tblLayout=fixed/tcW。

    提醒级：模板照抄来的表可能本来就没有 tblLayout=fixed 且显示正常，
    只有在本项目脚本新建的表上才是一定要有的（踩坑 #51）。
    """
    out = []
    for ti, tbl in enumerate(doc.iter("{%s}tbl" % W)):
        tblPr = tbl.find("w:tblPr", NS)
        if tblPr is None:
            continue
        has_tblw = tblPr.find("w:tblW", NS) is not None
        layout = tblPr.find("w:tblLayout", NS)
        is_fixed = layout is not None and layout.get("{%s}type" % W) == "fixed"
        cells_without_w = 0
        for tc in tbl.iter("{%s}tc" % W):
            tcPr = tc.find("w:tcPr", NS)
            if tcPr is None or tcPr.find("w:tcW", NS) is None:
                cells_without_w += 1
        if not has_tblw or not is_fixed or cells_without_w:
            miss = []
            if not has_tblw:
                miss.append("tblW")
            if not is_fixed:
                miss.append("tblLayout=fixed")
            if cells_without_w:
                miss.append(f"tcW×{cells_without_w}")
            out.append((path, f"表{ti} 建表三件套缺：{'、'.join(miss)}（预览可能压成竖条）", False))
    return out


def check_underline(path, doc, extras):
    out = []
    bad = 0
    for p in doc.iter("{%s}p" % W):
        text = "".join(t.text or "" for t in p.iter("{%s}t" % W))
        if len(text) < 20:
            continue
        u_len = 0
        for r in p.findall("w:r", NS):
            rpr = r.find("w:rPr", NS)
            if rpr is None:
                continue
            u = rpr.find("w:u", NS)
            if u is None or u.get("{%s}val" % W) in (None, "none"):
                continue
            rt = "".join(t.text or "" for t in r.iter("{%s}t" % W))
            if rt.strip():
                u_len += len(rt)
        if u_len >= 0.9 * len(text):
            bad += 1
            if bad <= 3:
                out.append((path, f"整段几乎全下划线：{text[:40]!r}（{u_len}/{len(text)}）", True))
    if bad > 3:
        out.append((path, f"整段下划线共 {bad} 段（只列前 3）", True))
    return out


def _paras(doc):
    out = []
    for p in doc.iter("{%s}p" % W):
        t = "".join(x.text or "" for x in p.iter("{%s}t" % W))
        if t.strip():
            out.append(t)
    return out


def check_lang(path, doc, extras):
    out = []
    paras = _paras(doc)
    blob = "\n".join(paras)
    for kw in LANG_FATAL:
        if kw in blob:
            hit = next((p for p in paras if kw in p), "")
            out.append((path, f"策略性表述命中「{kw}」：{hit[:60]!r}", True))
    for kw in LANG_WARN:
        if kw in blob:
            hit = next((p for p in paras if kw in p), "")
            out.append((path, f"内部语言命中「{kw}」：{hit[:60]!r}", False))
    return out


def check_placeholder(path, doc, extras):
    n = len(PLACEHOLDER_RE.findall("\n".join(_paras(doc))))
    # 白名单项：只统计，不拉红（踩坑 #29）
    return [(path, f"【待填】占位 {n} 处（白名单项）", False)] if n else []


def check_md_residue(path, doc, extras):
    paras = _paras(doc)
    for t in paras:
        m = MD_RESIDUE_RE.search(t)
        if m:
            seg = t[max(0, m.start() - 15):m.end() + 15]
            return [(path, f"Markdown 残留：{seg!r}", True)]
    return []


def check_ascii_art(path, doc, extras):
    paras = _paras(doc)
    for t in paras:
        m = ASCII_ART_RE.search(t)
        if m:
            seg = t[max(0, m.start() - 10):m.end() + 10]
            return [(path, f"ASCII 图示残留：{seg!r}", True)]
    return []


def check_images(path, doc, extras):
    out = []
    max_emu = IMG_MAX_CM * EMU_PER_CM
    wide = 0
    for ext in doc.iter("{%s}extent" % WP):
        cx = ext.get("cx")
        try:
            cx = int(cx)
        except (TypeError, ValueError):
            continue
        if cx > max_emu:
            wide += 1
    if wide:
        out.append((path, f"{wide} 张图宽度超 {IMG_MAX_CM}cm", True))

    # 占位图：graphicData 存在但内部无 a:blip
    n_gd, n_blip = 0, 0
    for gd in doc.iter("{%s}graphicData" % A):
        n_gd += 1
    for blip in doc.iter("{%s}blip" % A):
        n_blip += 1
    if n_gd > n_blip:
        out.append((path, f"graphicData {n_gd} 个，blip {n_blip} 个 → 疑似占位空图", True))
    return out


# 踩坑 #3：w:trPr 子元素顺序强校验，错序整块静默失效
TRPR_ORDER = ["cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden"]


def check_trpr(path, doc, extras):
    """行属性顺序 / 表头重复（#2 #3）——这两条此前的脚本没覆盖。"""
    out = []
    bad_order, extra_header = 0, 0
    for tbl in doc.iter("{%s}tbl" % W):
        rows = tbl.findall("w:tr", NS)
        for ri, tr in enumerate(rows):
            trPr = tr.find("w:trPr", NS)
            if trPr is None:
                continue
            tags = [c.tag.split("}")[-1] for c in trPr]
            idxs = [TRPR_ORDER.index(t) for t in tags if t in TRPR_ORDER]
            if idxs != sorted(idxs):
                bad_order += 1
            if "tblHeader" in tags and ri != 0:
                extra_header += 1
    if bad_order:
        out.append((path, f"{bad_order} 个 w:trPr 子元素顺序错（Word 会静默忽略整块设置）", False))
    if extra_header > 2:
        out.append((path, f"{extra_header} 个非首行带 tblHeader（踩坑 #2：可能整表变表头）", False))
    return out


# ── v4.0.2 排版断言（收编 eval R1–R4）─────────────────────────────────────

def _iter_table_runs(doc):
    for tbl in doc.iter("{%s}tbl" % W):
        sizes = []
        for tc in tbl.iter("{%s}tc" % W):
            for p in tc.iter("{%s}p" % W):
                for r in p.findall("w:r", NS):
                    rt = "".join(t.text or "" for t in r.iter("{%s}t" % W))
                    if not rt.strip():
                        continue
                    rpr = r.find("w:rPr", NS)
                    sz = None
                    if rpr is not None:
                        e = rpr.find("w:sz", NS)
                        if e is not None:
                            try:
                                sz = int(e.get("{%s}val" % W)) / 2
                            except (TypeError, ValueError):
                                sz = None
                    sizes.append(sz)
        yield tbl, [s for s in sizes if s is not None]


def check_table_fonts(path, doc, extras):
    """R1 表格字号混用：表内主字号占比 <95% → 预览里肉眼可见的大小不一。致命。"""
    out = []
    for ti, (tbl, sizes) in enumerate(_iter_table_runs(doc)):
        if len(sizes) < 4:
            continue
        dominant = max(set(sizes), key=sizes.count)
        ratio = sizes.count(dominant) / len(sizes)
        if ratio < 0.95:
            from collections import Counter
            dist = Counter(sizes).most_common(4)
            out.append((path, f"表{ti} 字号混用：主字号 {dominant}pt 仅占 {ratio:.0%}，分布 {dist}", True))
    return out


def check_style_residue(path, doc, extras):
    """R2 模板残留样式名：pStyle 为 Style14/15 或纯数字——跨平台打开易被误挂样式。致命。"""
    bad = set()
    for ps in doc.iter("{%s}pStyle" % W):
        v = ps.get("{%s}val" % W) or ""
        if re.match(r"^(Style\d+|\d+)$", v):
            bad.add(v)
    if bad:
        out = [(path, f"模板残留样式名：{sorted(bad)[:6]}", True)]
    else:
        out = []
    return out


def check_font_missing(path, doc, extras):
    """R3 字体名缺失：有文字的 run 缺 eastAsia 字体——打开时按宿主默认字体渲染。致命。"""
    n = 0
    for p in doc.iter("{%s}p" % W):
        for r in p.findall("w:r", NS):
            rt = "".join(t.text or "" for t in r.iter("{%s}t" % W))
            if not rt.strip():
                continue
            rpr = r.find("w:rPr", NS)
            if rpr is None:
                n += 1
                continue
            rf = rpr.find("w:rFonts", NS)
            if rf is None or not rf.get("{%s}eastAsia" % W):
                n += 1
    return [(path, f"{n} 个 run 缺 eastAsia 字体（宿主默认字体渲染，跨平台易漂移）", True)] if n else []


def check_signoff_mixed(path, doc, extras):
    """R4 落款对齐混用：文末 5 个非空段同时出现右对齐+居中。提醒级（模板原生居中也常见）。"""
    body = []
    for p in doc.iter("{%s}p" % W):
        t = "".join(x.text or "" for x in p.iter("{%s}t" % W))
        if not t.strip():
            continue
        jc = None
        pPr = p.find("w:pPr", NS)
        if pPr is not None:
            e = pPr.find("w:jc", NS)
            if e is not None:
                jc = e.get("{%s}val" % W)
        body.append(jc)
    tail = {a for a in body[-5:] if a}
    if {"right", "center"}.issubset(tail):
        return [(path, "落款对齐混用：文末 5 段内同时出现右对齐与居中（排版规范：落款右对齐顶格）", False)]
    return []


# ── F3 报价一致性（大小写一致、无重复单位）────────────────────────────────

CN_DIGITS = {"零": 0, "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8, "玖": 9}
CN_UNITS = {"拾": 10, "佰": 100, "仟": 1000}
CN_BIG = {"万": 10000, "亿": 100000000}


def cn2num(s):
    """中文大写金额 → int。不支持则返回 None（如非法字符、错序）。"""
    total = seg = num = 0
    for ch in s:
        if ch in CN_DIGITS:
            num = CN_DIGITS[ch]
        elif ch in CN_UNITS:
            seg += (num or 1) * CN_UNITS[ch]
            num = 0
        elif ch in CN_BIG:
            seg = (seg + num) * CN_BIG[ch]
            total += seg
            seg = num = 0
        else:
            return None
    return total + seg + num


def check_price_consistent(path, doc, extras):
    """F3 报价三一致（大写↔小写数字、单位不重复）。只检有大小写成对出现的文件。"""
    blob = "\n".join(_paras(doc))
    out = []
    # 重复单位（golden 实测：「玖拾陆万捌仟元整元整」）
    if re.search(r"元整\s*元整|整\s*整元", blob):
        out.append((path, "大写金额单位重复（如「元整元整」）", True))
    # 成对检查：同一自然段内 大写…元整 与 ¥数字
    for para in blob.splitlines():
        caps = re.findall(r"[零壹贰叁肆伍陆柒捌玖拾佰仟万亿]+元整", para)
        smalls = re.findall(r"[¥￥]\s*([\d,]+(?:\.\d+)?)\s*元", para)
        for cap in caps:
            n = cn2num(cap.replace("元整", ""))
            if n is None:
                out.append((path, f"大写金额无法解析：{cap!r}", True))
                continue
            for s in smalls:
                sn = float(s.replace(",", ""))
                if abs(n - sn) > 0.01:
                    out.append((path, f"报价大小写不一致：{cap}（{n}）vs ¥{s}（{sn:g}）", True))
    return out


CHECKS = {
    "a4": check_a4,
    "table_wide": check_table_wide,
    "table_props": check_table_props,
    "underline": check_underline,
    "lang": check_lang,
    "placeholder": check_placeholder,
    "md_residue": check_md_residue,
    "ascii_art": check_ascii_art,
    "img": check_images,
    "trpr": check_trpr,
    "table_fonts": check_table_fonts,
    "style_residue": check_style_residue,
    "font_missing": check_font_missing,
    "signoff_mixed": check_signoff_mixed,
    "price": check_price_consistent,
}


def main(argv=None):
    ap = argparse.ArgumentParser(prog="verify", description="标书 docx 通用复验（零依赖）")
    ap.add_argument("--root", default=".", help="项目根目录")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--strict", action="store_true", help="白名单项也计为失败")
    ap.add_argument("--only", default="", help="只跑指定检查，逗号分隔：" + ",".join(CHECKS))
    ap.add_argument("--all", action="store_true", help="连根目录说明类 docx 一起验（默认只验四册/上传包）")
    args = ap.parse_args(argv)
    root = Path(args.root).expanduser().resolve()
    if not root.is_dir():
        raise SystemExit(f"[E_USAGE] 目录不存在：{root}")

    only = {s.strip() for s in args.only.split(",") if s.strip()} or None
    files = list(iter_docx(root, delivery_only=not args.all))

    issues, unreadable, scanned = [], [], 0
    for p in files:
        doc, extras = load(p)
        if doc is None:
            unreadable.append(str(p.relative_to(root)))
            continue
        scanned += 1
        seen = set()
        for code, fn in CHECKS.items():
            if only and code not in only:
                continue
            if fn.__name__ in seen:      # 同一函数被多个 code 共用，只跑一次
                continue
            seen.add(fn.__name__)
            for f, detail, fatal in fn(p, doc, extras):
                issues.append({"code": code, "file": str(f.relative_to(root)),
                               "detail": detail, "fatal": fatal})

    fatal = [i for i in issues if i["fatal"]]
    warn = [i for i in issues if not i["fatal"]]
    failed = fatal + (warn if args.strict else [])

    if args.json:
        print(json.dumps({"root": str(root), "scanned": scanned, "files": len(files),
                          "unreadable": unreadable, "fatal": fatal, "warn": warn,
                          "pass": not failed}, ensure_ascii=False, indent=2))
    else:
        print(f"复验：{len(files)} 份 docx（成功解析 {scanned}，不可读 {len(unreadable)}）")
        if unreadable:
            print(f"  ⚠️ 不可读 {len(unreadable)} 份：{', '.join(unreadable[:5])}")
        if fatal:
            print(f"\n❌ 致命项 {len(fatal)} 条：")
            for i in fatal[:40]:
                print(f"  [{i['code']}] {i['file']}\n      {i['detail']}")
            if len(fatal) > 40:
                print(f"  …… 另有 {len(fatal) - 40} 条")
        else:
            print("\n✅ 致命项 0 条")
        if warn:
            print(f"\n⚠️  提醒项 {len(warn)} 条（白名单/非致命）：")
            for i in warn[:20]:
                print(f"  [{i['code']}] {i['file']}\n      {i['detail']}")
            if len(warn) > 20:
                print(f"  …… 另有 {len(warn) - 20} 条")
        print(f"\n结论：{'通过' if not failed else '不通过'}"
              + ("（--strict：白名单项也计入）" if args.strict and warn else "")
              + "（白名单项不计入结论）" if not args.strict and warn else "")

    return 0 if not failed else 2


if __name__ == "__main__":
    sys.exit(main())
