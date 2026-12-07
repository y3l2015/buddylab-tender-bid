#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
audit_sensitive —— 脱敏审计（零依赖，v4.0.4）

扫描技能仓库（或任意目录）的文本文件，检出疑似敏感数据模式，
把「项目敏感数据不进 skill 本体」从自觉变成机器检查（铁律 12 配套）。

检查模式（致命）：
  credit_code  统一社会信用代码（18 位 [0-9A-HJ-NPQRTUWXY]，含字母）
  id_card      身份证号（17 位数字 + 校验位）
  mobile       手机号（1[3-9] + 9 位）
  email        邮箱（排除 example/noreply 类占位）
提醒（不计致命）：
  landline     固话 0xx-xxxxxxx
  bank_account 16–19 位连续数字（可能误报，人工复核）
  quote_number 报价类关键词 + 金额数字（可能误报，人工复核）

用法：
  python3 scripts/audit_sensitive.py                  # 审计技能仓库
  python3 scripts/audit_sensitive.py --root <目录>     # 审计任意目录
  python3 scripts/audit_sensitive.py --keywords <file> # 追加关键词清单（一行一个，命中即致命）
  python3 scripts/audit_sensitive.py --json            # 机器可读输出（CI 用）
退出码：0 干净 / 2 有致命 / 1 用法错误
"""
import argparse
import json
import re
import sys
from pathlib import Path

SKILL = Path(__file__).resolve().parent.parent

# 与 verify.py 同口径的跳过目录；eval/ 是合成测试数据（自带「合成测试数据」标注），不参与审计
SKIP_DIRS = {".git", ".venv", ".venv-eval", "__pycache__", "node_modules", ".state",
             "eval", "存档", "dist", "output"}
TEXT_SUFFIXES = {".md", ".py", ".yaml", ".yml", ".json", ".txt", ".csv", ".sh", ".toml", ".ini"}
# 测试夹具（test_*.py）里的敏感样本是合成坏样本、按设计存在，仓库级审计默认跳过；
# 如需审计测试目录本身，用 --root scripts 之外的定向方式单独处理。
SKIP_TEST_FIXTURES = True

FATAL_PATTERNS = {
    "credit_code": re.compile(r"(?<![0-9A-Za-z])(?=[0-9A-HJ-NPQRTUWXY]{18}(?![0-9A-Za-z]))"
                              r"[0-9]{2}[0-9A-HJ-NPQRTUWXY]*[A-HJ-NPQRTUWXY][0-9A-HJ-NPQRTUWXY]*"),
    "id_card": re.compile(r"(?<!\d)\d{17}[\dXx](?!\d)"),
    "mobile": re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)"),
    # @ 后接数字的是版本号（如 python@3.12），不是邮箱
    "email": re.compile(r"\b[\w.+-]+@(?!\d)(?!example\.|invalid\b|noreply)[\w-]+\.[\w.]+\b"),
}
WARN_PATTERNS = {
    "landline": re.compile(r"(?<!\d)0\d{2,3}-\d{7,8}(?!\d)"),
    "bank_account": re.compile(r"(?<!\d)\d{16,19}(?!\d)"),
    "quote_number": re.compile(r"(报价|限价|预算)[^\n]{0,24}[¥￥]?\s?\d[\d,]{3,}(?:\.\d+)?\s*(?:元|万)"),
}


def iter_text_files(root: Path):
    for dirpath, dirnames, filenames in root.walk():
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        for fn in filenames:
            if SKIP_TEST_FIXTURES and fn.startswith("test_") and fn.endswith(".py"):
                continue
            p = dirpath / fn
            if p.suffix.lower() in TEXT_SUFFIXES:
                yield p


def scan(root: Path, keywords=()):
    fatal, warn = [], []
    for p in iter_text_files(root):
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except OSError:
            continue
        rel = str(p.relative_to(root))
        for code, pat in FATAL_PATTERNS.items():
            for m in pat.finditer(text):
                line = text.count("\n", 0, m.start()) + 1
                fatal.append({"code": code, "file": rel, "line": line,
                              "match": m.group(0)})
        for kw in keywords:
            if kw and kw in text:
                line = text.count("\n", 0, text.find(kw)) + 1
                fatal.append({"code": "keyword", "file": rel, "line": line, "match": kw})
        for code, pat in WARN_PATTERNS.items():
            for m in pat.finditer(text):
                line = text.count("\n", 0, m.start()) + 1
                warn.append({"code": code, "file": rel, "line": line,
                             "match": m.group(0)})
    return fatal, warn


def main(argv=None):
    ap = argparse.ArgumentParser(description="脱敏审计（零依赖）")
    ap.add_argument("--root", default=str(SKILL), help="审计目录（默认技能仓库根）")
    ap.add_argument("--keywords", default=None, help="关键词清单文件，一行一个，命中即致命")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)

    root = Path(args.root).expanduser().resolve()
    if not root.is_dir():
        raise SystemExit(f"[E_USAGE] 目录不存在：{root}")

    keywords = []
    if args.keywords:
        try:
            keywords = [l.strip() for l in Path(args.keywords).read_text(encoding="utf-8").splitlines()
                        if l.strip() and not l.startswith("#")]
        except OSError as e:
            raise SystemExit(f"[E_USAGE] 关键词文件不可读：{e}")

    fatal, warn = scan(root, keywords)

    if args.json:
        print(json.dumps({"root": str(root), "fatal": fatal, "warn": warn,
                          "pass": not fatal}, ensure_ascii=False, indent=2))
    else:
        print(f"脱敏审计：{root}")
        if fatal:
            print(f"\n❌ 疑似敏感数据 {len(fatal)} 处：")
            for i in fatal[:30]:
                print(f"  [{i['code']}] {i['file']}:{i['line']}  {i['match']}")
            if len(fatal) > 30:
                print(f"  …… 另有 {len(fatal) - 30} 处")
        else:
            print("\n✅ 未发现敏感数据模式")
        if warn:
            print(f"\n⚠️  提醒 {len(warn)} 处（人工复核）：")
            for i in warn[:15]:
                print(f"  [{i['code']}] {i['file']}:{i['line']}  {i['match']}")
        print(f"\n结论：{'通过' if not fatal else '不通过'}")
    return 0 if not fatal else 2


if __name__ == "__main__":
    sys.exit(main())
