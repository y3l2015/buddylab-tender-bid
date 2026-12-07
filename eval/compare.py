#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
eval/compare.py —— 零依赖判定器：任意一次运行产物 vs golden 的对比判定。

检查维度：
  1. verify.py 集成：调用技能自带复验（13 条），致命项必须为 0
  2. 格式审计（每份 docx）：字号/字体/对齐/行距分布（信息级）
  3. DSH 回归断言（硬失败）：
     R1 表格字号混用：表格内主字号占比 < 95%
     R2 模板残留样式名：pStyle 为 Style 数字 或纯数字
     R3 字体名缺失：有文字的 run 缺 eastAsia 字体
     R4 落款对齐混用：文末落款块同时出现右对齐+居中
  4. 模板文字基线（--templates 时，硬失败）：官方模板原文的固定文字（占位符被替换后剩余的
     片段）必须保留在产物中——铁律 1「只改格式、绝不动文字」的机器判定。
     golden 精确行对比（--golden 时）为信息输出，不判失败（不同填报方式属合法差异）。
  5. R5 表格结构重复（硬失败）：同一 docx 内出现两张文本签名相同的表＝结构级重复
     （DSH 复跑实测：响应表整表出现两次）。

用法：
  python3 compare.py --run <本次运行产物目录> [--templates <种子附件目录>] [--golden <golden目录>] [--json]
  退出码：0=全部通过，1=有失败
"""
import argparse
import json
import os
import re
import subprocess
import sys
import zipfile
from collections import Counter
import xml.etree.ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def docx_paths(root):
    out = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if not any(
            k in d for k in ("存档", "备份", "_src", ".git"))]
        for fn in filenames:
            if fn.lower().endswith(".docx") and not fn.startswith("~$"):
                out.append(os.path.join(dirpath, fn))
    return sorted(out)


def parse_docx(path):
    """返回 (paras, tables)：paras=[(text,align,style)]（不含表格内段落），tables=[{rows, runs:[(text,size,font)]}]"""
    paras, tables = [], []
    with zipfile.ZipFile(path) as z:
        names = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
        for name in names:
            if not (name == "word/document.xml" or name.startswith("word/header")
                    or name.startswith("word/footer")):
                continue
            try:
                root = ET.fromstring(z.read(name))
            except Exception:
                continue
            parent_map = {c: p for p in root.iter() for c in p}
            for p in root.iter(W + "p"):
                # 跳过表格单元格内的段落（单元格文本由 tables 提取，防重复计数）
                anc = parent_map.get(p)
                in_table = False
                while anc is not None:
                    if anc.tag == W + "tc":
                        in_table = True
                        break
                    anc = parent_map.get(anc)
                if in_table:
                    continue
                texts, ppr = [], p.find(W + "pPr")
                align = style = None
                if ppr is not None:
                    jc = ppr.find(W + "jc")
                    if jc is not None:
                        align = jc.get(W + "val")
                    ps = ppr.find(W + "pStyle")
                    if ps is not None:
                        style = ps.get(W + "val")
                for t in p.iter(W + "t"):
                    if t.text:
                        texts.append(t.text)
                if texts:
                    paras.append(("".join(texts), align, style))
            for tbl in root.iter(W + "tbl"):
                row_objs = list(tbl.iter(W + "tr"))
                trows = []
                for tr in row_objs:
                    cells = []
                    for tc in tr.iter(W + "tc"):
                        cell_text, cell_runs = [], []
                        for p in tc.iter(W + "p"):
                            for t in p.iter(W + "t"):
                                if t.text:
                                    cell_text.append(t.text)
                            for r in p.iter(W + "r"):
                                rt = "".join(t.text or "" for t in r.iter(W + "t"))
                                if not rt.strip():
                                    continue
                                size = font = None
                                rpr = r.find(W + "rPr")
                                if rpr is not None:
                                    sz = rpr.find(W + "sz")
                                    if sz is not None:
                                        size = int(sz.get(W + "val")) / 2
                                    rf = rpr.find(W + "rFonts")
                                    if rf is not None:
                                        font = rf.get(W + "eastAsia") or rf.get(W + "ascii")
                                cell_runs.append((rt, size, font))
                        cells.append(("".join(cell_text), cell_runs))
                    trows.append(cells)
                tables.append(trows)
    return paras, tables


def check_format(path):
    """格式审计 + DSH 回归断言。返回 (fails, info)"""
    fails, info = [], {}
    paras, tables = parse_docx(path)

    # 分布统计
    fonts, sizes, aligns, styles = Counter(), Counter(), Counter(), Counter()
    for text, align, style in paras:
        if align:
            aligns[align] += 1
        if style:
            styles[style] += 1
    table_sizes = Counter()
    for trows in tables:
        for cells in trows:
            for _, runs in cells:
                for _, size, font in runs:
                    if font:
                        fonts[font] += 1
                    if size:
                        sizes[size] += 1
                        table_sizes[size] += 1
    info["paras"] = len(paras)
    info["tables"] = len(tables)
    info["sizes"] = dict(sizes.most_common(6))
    info["fonts"] = dict(fonts.most_common(6))
    info["aligns"] = dict(aligns.most_common(6))

    # R2 模板残留样式名（DSH：Style14/Style15、纯数字样式）
    bad_styles = [s for s in styles if re.match(r"^(Style\d+|\d+)$", s)]
    if bad_styles:
        fails.append(f"R2 模板残留样式名: {bad_styles[:5]}")

    # R3 字体名缺失（DSH：U07 有 19 个 run 无 eastAsia 字体）
    missing_font = 0
    for trows in tables:
        for cells in trows:
            for _, runs in cells:
                missing_font += sum(1 for _, _, f in runs if not f)
    if missing_font:
        fails.append(f"R3 字体名缺失 run 数: {missing_font}")

    # R1 表格字号混用（DSH：8.5pt×113 混 9pt×644）
    if table_sizes:
        total = sum(table_sizes.values())
        dominant = table_sizes.most_common(1)[0][1]
        if dominant / total < 0.95:
            fails.append(f"R1 表格字号混用: {dict(table_sizes.most_common(4))} 主字号占比 {dominant/total:.1%}")

    # R4 落款对齐混用（DSH：落款三套写法并存）
    non_empty = [(t, a) for t, a, s in paras if t.strip()]
    if non_empty:
        tail = [a for _, a in non_empty[-5:]]
        tail_set = {a for a in tail if a}
        if {"right", "center"}.issubset(tail_set):
            fails.append(f"R4 落款对齐混用: 文末 5 段内同时出现右对齐与居中 {tail}")

    # R5 表格结构重复（DSH：响应表整表出现两次）
    sigs = []
    for trows in tables:
        sig = [tuple(ct.strip() for ct, _ in row) for row in trows]
        sigs.append(sig)
    for i in range(len(sigs)):
        for j in range(i + 1, len(sigs)):
            if sigs[i] == sigs[j] and len(sigs[i]) >= 3:
                fails.append(f"R5 表格结构重复: 第 {i + 1} 张表与第 {j + 1} 张表内容相同（{len(sigs[i])} 行）")

    return fails, info


def docx_text_lines(path):
    paras, tables = parse_docx(path)
    lines = [t.strip() for t, a, s in paras if t.strip()]
    for trows in tables:
        for cells in trows:
            for ct, _ in cells:
                if ct.strip():
                    lines.append(ct.strip())
    return lines


def run_verify(run_dir, json_out=False):
    vp = os.path.join(REPO, "scripts", "verify.py")
    if not os.path.exists(vp):
        return None, "verify.py 不存在（scripts/ 未改名或路径变动）"
    try:
        r = subprocess.run([sys.executable, vp, "--root", run_dir, "--json"],
                           capture_output=True, text=True, timeout=300)
    except Exception as e:
        return None, f"verify 执行失败: {e}"
    # verify 有致命项时退出码为 2 但 stdout 仍是合法 JSON，优先解析 stdout
    try:
        data = json.loads(r.stdout)
        return data, None
    except Exception:
        pass
    if r.returncode != 0:
        return None, f"verify 退出码 {r.returncode}: {r.stderr[:300]}"
    return None, "verify 输出非 JSON"


UNIT_TO_TEMPLATE = {
    "单元01": "格式01", "单元02": "格式02", "单元03": "格式03",
    "单元06": "格式04", "单元08": "格式05", "单元11": "格式06", "单元12": "格式07",
    # 04/05/07/09/10 为自拟单元，无官方模板，跳过
}
PLACEHOLDER_RE = re.compile(r"[＿_]{2,}|【待填[^】]*】")


def template_fragments(path):
    """模板 docx 的固定文字片段：按占位符切开，留长度≥4 的非空白片段。"""
    frags = []
    for line in docx_text_lines(path):
        for part in PLACEHOLDER_RE.split(line):
            part = part.strip()
            if len(part) >= 4:
                frags.append(part)
    return frags


def check_template_baseline(run_dir, templates_dir):
    """模板原文固定片段必须保留在产物中。返回 {文件: 缺失片段列表}"""
    missing_all = {}
    for dirpath, dirnames, filenames in os.walk(run_dir):
        dirnames[:] = [d for d in dirnames if not any(
            k in d for k in ("存档", "备份", "_src", ".git"))]
        for fn in sorted(filenames):
            if not fn.lower().endswith(".docx") or fn.startswith("~$"):
                continue
            unit = None
            for u in UNIT_TO_TEMPLATE:
                if fn.startswith(u):
                    unit = u
                    break
            if not unit:
                continue
            tmpl = None
            for tfn in os.listdir(templates_dir):
                if tfn.startswith(UNIT_TO_TEMPLATE[unit]) and tfn.endswith(".docx"):
                    tmpl = os.path.join(templates_dir, tfn)
                    break
            if not tmpl:
                continue
            full = "".join(docx_text_lines(os.path.join(dirpath, fn)))
            miss = [f for f in template_fragments(tmpl) if f not in full]
            if miss:
                missing_all[os.path.join(os.path.relpath(dirpath, run_dir), fn)] = miss
    return missing_all


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--run", required=True, help="本次运行产物目录")
    ap.add_argument("--templates", default=None, help="官方模板目录（种子附件）；缺省用 eval/seed/附件")
    ap.add_argument("--golden", default=None, help="golden 产物目录（可选；精确行对比仅作信息输出）")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()

    results, all_fails = {}, 0
    vdata, verr = run_verify(args.run)
    if verr:
        results["verify"] = {"status": "ERROR", "detail": verr}
        all_fails += 1
    else:
        fatal = vdata.get("fatal") or []
        scanned = vdata.get("scanned", 0)
        if scanned == 0:
            # F2：verify.py 的 delivery_only 正则不含「成品/交付」，交付件放这些目录会被整批跳过（假通过）。
            # v4.0.2 修 verify.py 前，verify 集成状态为 SKIP，不参与成败判定；格式断言照常兜底。
            results["verify"] = {"status": "SKIP",
                                 "detail": "扫描 0 份：verify.py DELIVERY_DIR_RE 不含「成品/交付」（F2），修复后生效"}
        else:
            ok = vdata.get("pass") is True and not fatal
            detail = f"扫描 {scanned} 份，致命 {len(fatal)} 条" + (f"，示例: {fatal[:2]}" if fatal else "")
            results["verify"] = {"status": "PASS" if ok else "FAIL", "detail": detail}
            if not ok:
                all_fails += 1

    run_files = docx_paths(args.run)
    results["docx_count"] = len(run_files)
    for path in run_files:
        rel = os.path.relpath(path, args.run)
        fails, info = check_format(path)
        results[rel] = {"format_fails": fails, "info": info}
        if fails:
            all_fails += 1

    templates_dir = args.templates or os.path.join(REPO, "eval", "seed", "附件")
    if not os.path.isdir(templates_dir):
        results["template_baseline"] = {"status": "ERROR", "detail": f"模板目录不存在: {templates_dir}"}
        all_fails += 1
    else:
        tmiss = check_template_baseline(args.run, templates_dir)
        results["template_baseline"] = {
            "status": "PASS" if not tmiss else "FAIL", "missing": tmiss}
        if tmiss:
            all_fails += 1

    if args.golden:
        gfiles = {os.path.basename(p): p for p in docx_paths(args.golden)}
        diff_all = {}
        for path in run_files:
            bn = os.path.basename(path)
            if bn not in gfiles:
                continue
            g_lines = set(docx_text_lines(gfiles[bn]))
            r_lines = set(docx_text_lines(path))
            miss = sorted(g_lines - r_lines)
            if miss:
                diff_all[bn] = miss
        results["golden_diff_info"] = {"missing": diff_all}

    if args.json:
        print(json.dumps(results, ensure_ascii=False, indent=2))
    else:
        print(f"判定：{len(run_files)} 份 docx ｜ 失败项 {all_fails}")
        for k, v in results.items():
            if k in ("verify", "template_baseline", "golden_diff_info", "docx_count"):
                continue
            fails = v["format_fails"]
            mark = "✅" if not fails else "❌"
            print(f"  {mark} {k}: {'; '.join(fails) if fails else '格式断言通过'}")
        print(f"  verify: {results.get('verify', {}).get('status', '?')} {results.get('verify', {}).get('detail', '')}")
        tb = results.get("template_baseline", {})
        print(f"  模板基线: {tb.get('status')} {tb.get('detail', '')}")
        for fn, miss in (tb.get("missing") or {}).items():
            print(f"    {fn} 缺失片段 {len(miss)} 个，示例: {miss[:3]}")
        if args.golden:
            gd = results.get("golden_diff_info", {}).get("missing") or {}
            print(f"  golden 差异（信息级）: {sum(len(v) for v in gd.values())} 行")
    sys.exit(1 if all_fails else 0)


if __name__ == "__main__":
    main()
