#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
docx_ops —— 标书 docx 批量操作（零依赖，v0.1）

只做三件事，但每件都要守住铁律：

1. scan    扫描 docx 里的文本（日期 / 占位 / 任意模式），报告位置
2. date    按日期改日期（自动适配 2026年11月17日 / 2026 年 11 月 17 日 / 2026.11.17 / 2026-11-17）
3. replace 任意文本替换

设计约束（来自 SKILL.md 与 03/05 号文档）：

- **绝不跨 run 合并文字**。铁律 2：`w:u` 挂在 run 上，合并即丢线。
  实现上只改「单个 `<w:t>` 内部」的文本；跨 run 的情况**不改、只报告**，交人工。
- **默认 dry-run**。加 --apply 才写盘，写盘走 .tmp + os.replace。
- **不动备份与存档**。`备份_*`、`00_存档`、`.state`、`.previous` 等一律跳过，
  那些是当时的记录，改了就没法回溯。
- 零第三方依赖：直接读写 docx 的 zip 内 word/*.xml。

已知边界：
- 跨 run 的文本无法自动替换（会报告）。日期这种短文本通常整段在一个 run 里。
- 不处理页眉页脚/脚注（本版只扫 word/document.xml）。
- 不校验替换后语义，改完请跑项目的 verify 脚本 + 更新内容基线。

用法：
    python docx_ops.py scan  --root . --pattern "2026"
    python docx_ops.py date  --root . --old 2026-11-17 --new 2026-12-15
    python docx_ops.py date  --root . --old 2026-11-17 --new 2026-12-15 --apply
    python docx_ops.py replace --root . --old "某某" --new "某某某" --apply

退出码：0 正常 / 2 有跨 run 未处理项 / 3 参数或文件错误
"""

import argparse
import json
import os
import re
import sys
import zipfile
from datetime import datetime
from pathlib import Path

SKIP_DIR_PARTS = {
    ".state", ".git", ".workbuddy", "node_modules", "__pycache__", "assets",
    "00_存档", "00_存档_旧", "备份", "90_工作稿",  # 备份/存档/工作稿一律不改
}
SKIP_NAME_PREFIXES = ("~$",)
SKIP_NAME_CONTAINS = ("example", ".bak", ".tmp", "备份", "改前", "改后", "_回溯")

WT_RE = re.compile(r"(<w:t[^>]*>)([^<]*)(</w:t>)", re.S)
P_RE = re.compile(r"(<w:p\b[^>]*>)(.*?)(</w:p>)", re.S)

# 日期的四种常见写法（年-月-日，允许中间夹空格）
DATE_STYLES = [
    # (正则模板, 输出模板) —— %Y %m %d 用 str 拼接，不用 strftime 避免补零差异
    (r"{y}\s*年\s*{m}\s*月\s*{d}\s*日", "{y} 年 {m} 月 {d} 日"),
    (r"{y}年{m}月{d}日", "{y}年{m}月{d}日"),
    (r"{y}\.{m}\.{d}", "{y}.{m}.{d}"),
    (r"{y}-{m:02d}-{d:02d}", "{y}-{m:02d}-{d:02d}"),
    (r"{y}/{m}/{d}", "{y}/{m}/{d}"),
]


def xml_escape(s: str) -> str:
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def xml_unescape(s: str) -> str:
    return s.replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")


def parse_iso(s: str):
    """接受 2026-11-17 / 2026.11.17 / 2026年11月17日。"""
    m = re.match(r"^\s*(\d{4})\s*[-年./]\s*(\d{1,2})\s*[-月./]\s*(\d{1,2})\s*日?\s*$", s)
    if not m:
        raise SystemExit(f"[E_USAGE] 日期无法解析：{s}（用 2026-11-17 这种写法）")
    return int(m.group(1)), int(m.group(2)), int(m.group(3))


def date_variants(old_iso: str, new_iso: str, pad_month=False):
    """返回 [(正则, 替换函数), ...]，覆盖四种写法。"""
    oy, om, od = parse_iso(old_iso)
    ny, nm, nd = parse_iso(new_iso)
    out = []
    # 带空格的中文式：2026 年 11 月 17 日
    out.append((
        re.compile(rf"{oy}\s*年\s*{om}\s*月\s*{od}\s*日"),
        lambda m, ny=ny, nm=nm, nd=nd: f"{ny} 年 {nm} 月 {nd} 日",
    ))
    # 紧凑中文式：2026年11月17日
    out.append((
        re.compile(rf"(?<![\d]){oy}年{om}月{od}日"),
        lambda m, ny=ny, nm=nm, nd=nd: f"{ny}年{nm}月{nd}日",
    ))
    # 点分：2026.11.17
    out.append((
        re.compile(rf"(?<![\d]){oy}\.{om}\.{od}(?![\d])"),
        lambda m, ny=ny, nm=nm, nd=nd: f"{ny}.{nm}.{nd}",
    ))
    # 短横：2026-11-17（保留原补零风格）
    out.append((
        re.compile(rf"(?<![\d]){oy}-{om:02d}-{od:02d}(?![\d])"),
        lambda m, ny=ny, nm=nm, nd=nd: f"{ny}-{nm:02d}-{nd:02d}",
    ))
    # 斜杠：2026/11/17
    out.append((
        re.compile(rf"(?<![\d]){oy}/{om}/{od}(?![\d])"),
        lambda m, ny=ny, nm=nm, nd=nd: f"{ny}/{nm}/{nd}",
    ))
    return out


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
    if any(k in low for k in SKIP_NAME_CONTAINS):
        return True
    return False


def iter_docx(root: Path):
    for p in root.rglob("*.docx"):
        if p.is_file() and not should_skip(p, root):
            yield p


def read_doc_xml(path: Path):
    try:
        with zipfile.ZipFile(path) as z:
            return z.read("word/document.xml").decode("utf-8")
    except (KeyError, zipfile.BadZipFile, OSError):
        return None


def paragraph_texts(xml: str):
    """返回 [(段落序号, 段落纯文本, 段落内 w:t 数量)]，用于检测跨 run。"""
    out = []
    for i, m in enumerate(P_RE.finditer(xml)):
        body = m.group(2)
        texts = [xml_unescape(t.group(2)) for t in WT_RE.finditer(body)]
        out.append((i, "".join(texts), len(texts)))
    return out


def apply_replacer(xml: str, replacers):
    """只在单个 <w:t> 内替换。返回 (新xml, 命中数, 跨run段落列表)。"""
    hits = 0

    def sub_t(m):
        nonlocal hits
        text = xml_unescape(m.group(2))
        new = text
        for rx, fn in replacers:
            new2 = rx.sub(fn, new)
            if new2 != new:
                hits += 1
                new = new2
        return m.group(1) + xml_escape(new) + m.group(3)

    new_xml = WT_RE.sub(sub_t, xml)

    # 跨 run 检测：段落整体命中，但该段落内没有任何单个 w:t 命中 → 无法安全替换
    cross = []
    for idx, m in enumerate(P_RE.finditer(xml)):
        texts = [xml_unescape(t.group(2)) for t in WT_RE.finditer(m.group(2))]
        if len(texts) < 2:
            continue
        full = "".join(texts)
        if not any(rx.search(full) for rx, _ in replacers):
            continue
        if not any(rx.search(t) for rx, _ in replacers for t in texts):
            cross.append((idx, full.strip()[:60], len(texts)))
    return new_xml, hits, cross


def write_doc_xml(path: Path, new_xml: str):
    tmp = path.with_suffix(path.suffix + ".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = new_xml.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)


def cmd_scan(args, root):
    pat = re.compile(args.pattern)
    rows = []
    total = 0
    for p in iter_docx(root):
        xml = read_doc_xml(p)
        if xml is None:
            continue
        n = 0
        samples = []
        for _, full, _ in paragraph_texts(xml):
            for m in pat.finditer(full):
                n += 1
                if len(samples) < 2:
                    samples.append(full.strip()[:60])
        if n:
            rows.append({"file": str(p.relative_to(root)), "hits": n, "samples": samples})
            total += n
    if args.json:
        print(json.dumps({"pattern": args.pattern, "files": len(rows), "hits": total, "rows": rows},
                         ensure_ascii=False, indent=2))
    else:
        print(f"模式 {args.pattern!r}：{len(rows)} 份 docx，共 {total} 处")
        for r in sorted(rows, key=lambda x: -x["hits"]):
            print(f"  {r['hits']:>2} 处  {r['file']}")
            for s in r["samples"][:1]:
                print(f"        …{s}")
    return 0


def do_replace(args, root, replacers, label):
    changed, skipped_cross, total_hits = [], [], 0
    files = list(iter_docx(root))
    for p in files:
        xml = read_doc_xml(p)
        if xml is None:
            continue
        new_xml, hits, cross = apply_replacer(xml, replacers)
        if hits == 0 and not cross:
            continue
        if hits:
            total_hits += hits
            changed.append({"file": str(p.relative_to(root)), "hits": hits})
            if args.apply:
                write_doc_xml(p, new_xml)
        for c in cross:
            skipped_cross.append({"file": str(p.relative_to(root)), "para": c[0],
                                  "text": c[1], "runs": c[2]})

    mode = "已写入" if args.apply else "dry-run，未写入（加 --apply 执行）"
    if args.json:
        print(json.dumps({"mode": mode, "label": label, "files": len(files),
                          "changed": changed, "hitEdits": total_hits,
                          "crossRun": skipped_cross}, ensure_ascii=False, indent=2))
    else:
        print(f"{label}：扫描 {len(files)} 份 docx，命中 {len(changed)} 份 / {total_hits} 处")
        for c in changed:
            print(f"  ✅ {c['hits']:>2} 处  {c['file']}")
        if skipped_cross:
            print(f"\n⚠️  {len(skipped_cross)} 处跨多个 run，未自动改（铁律 2：不跨 run 合并）：")
            for c in skipped_cross[:10]:
                print(f"  - {c['file']}  段落#{c['para']}（{c['runs']} 个 run）：{c['text']}")
            print("  → 这些需在 Word 里手改，或先拆成单 run 再替换。")
        print(f"\n{mode}")
        if changed:
            print("\n改完必须做两件（铁律 7）：")
            print("  1) 重跑项目复验脚本（verify_all / check_underline / fix_paper_a4）")
            print("  2) 重跑内容基线快照并留档——旧文本从基线里「消失」会被判为内容丢失，")
            print("     属于 05 号第六节第①类「我方主动改文字」，需更新基线而不是排查")
    return 2 if skipped_cross else 0


def cmd_date(args, root):
    replacers = date_variants(args.old, args.new)
    return do_replace(args, root, replacers, f"日期 {args.old} → {args.new}")


def cmd_replace(args, root):
    if not args.old:
        raise SystemExit("[E_USAGE] --old 不能为空")
    replacers = [(re.compile(re.escape(args.old)), lambda m, n=args.new: n)]
    return do_replace(args, root, replacers, f"文本 {args.old!r} → {args.new!r}")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="docx_ops", description="标书 docx 扫描与批量替换（零依赖）")
    ap.add_argument("--root", default=".", help="项目根目录")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("scan", help="扫描文本")
    p.add_argument("--pattern", required=True, help="正则")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_scan)

    p = sub.add_parser("date", help="按日期替换（四种写法全覆盖）")
    p.add_argument("--old", required=True, help="原日期，如 2026-11-17")
    p.add_argument("--new", required=True, help="新日期，如 2026-12-15")
    p.add_argument("--apply", action="store_true")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_date)

    p = sub.add_parser("replace", help="任意文本替换（仅单 run 内）")
    p.add_argument("--old", required=True)
    p.add_argument("--new", required=True)
    p.add_argument("--apply", action="store_true")
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_replace)

    args = ap.parse_args(argv)
    root = Path(args.root).expanduser().resolve()
    if not root.is_dir():
        raise SystemExit(f"[E_USAGE] 目录不存在：{root}")
    return args.func(args, root) or 0


if __name__ == "__main__":
    sys.exit(main())
