#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""audit_sensitive.py 回归测试：合成坏样本自证，零依赖、不依赖 pytest。"""
import importlib.util
import json
import shutil
import subprocess
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE / "t_audit"
CLI = [sys.executable, str(HERE / "audit_sensitive.py")]
fails = []


def ok(cond, msg):
    if not cond:
        fails.append(msg)


def run(*args):
    r = subprocess.run(CLI + list(args), capture_output=True, text=True)
    return r, json.loads(r.stdout) if r.stdout.strip() else {}


def main():
    if ROOT.exists():
        shutil.rmtree(ROOT)
    ROOT.mkdir()

    # 1. 干净文件
    (ROOT / "clean.md").write_text("这里是正常文档，无敏感数据。\n", encoding="utf-8")
    # 2. 各模式各一
    (ROOT / "bad.md").write_text(
        "信用代码 91370100MA3C4H5J6K\n"
        "身份证 110101199003077758\n"
        "手机 13812345678\n"
        "邮箱 someone@realcorp.com\n"
        "固话 0531-1234567\n"
        "账号 6222021234567890\n"
        "报价 980,000.00 元\n",
        encoding="utf-8")
    # 3. 占位邮箱不应报（example.com）；版本号 @3.12 不是邮箱
    (ROOT / "placeholder.md").write_text(
        "联系 test@example.com\n安装 brew install python@3.12\n", encoding="utf-8")
    # 4. eval/ 合成数据目录应被跳过
    (ROOT / "eval").mkdir()
    (ROOT / "eval" / "seed-note.md").write_text("合成数据 91370100MA3C4H5J6K\n", encoding="utf-8")
    # 5. 关键词清单
    (ROOT / "kw.txt").write_text("# 关键词\n绝密公司名\n", encoding="utf-8")
    (ROOT / "kw-hit.md").write_text("合作方：绝密公司名\n", encoding="utf-8")

    r, data = run("--root", str(ROOT), "--json")
    ok(r.returncode == 2, f"有致命应退出 2，实际 {r.returncode}")
    codes = {i["code"] for i in data["fatal"]}
    ok({"credit_code", "id_card", "mobile", "email"}.issubset(codes),
       f"四类致命未全命中：{codes}")
    ok(not any(i["file"].startswith("eval") for i in data["fatal"] + data["warn"]),
       "eval/ 目录未被跳过")
    ok(all("example.com" not in str(i) for i in data["fatal"]), "占位邮箱误报")
    warn_codes = {i["code"] for i in data["warn"]}
    ok({"landline", "bank_account", "quote_number"}.issubset(warn_codes),
       f"三类提醒未全命中：{warn_codes}")

    r, data = run("--root", str(ROOT), "--keywords", str(ROOT / "kw.txt"), "--json")
    ok(any(i["code"] == "keyword" and "绝密公司名" == i["match"] for i in data["fatal"]),
       "关键词清单未生效")

    # 6. 干净目录应通过
    (ROOT / "bad.md").unlink()
    (ROOT / "kw-hit.md").unlink()
    r, data = run("--root", str(ROOT), "--json")
    ok(r.returncode == 0 and data.get("pass") is True, "干净目录未通过")

    shutil.rmtree(ROOT, ignore_errors=True)
    print("\n" + "=" * 60)
    if fails:
        print(f"❌ {len(fails)} 项失败：")
        for f in fails:
            print("  -", f)
        sys.exit(1)
    print("✅ 全部 6 组断言通过")


if __name__ == "__main__":
    main()
