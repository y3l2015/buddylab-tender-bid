#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bootstrap —— 零依赖环境引导（v4.0.1）

在项目目录内建 .venv 并安装 T1/T2 依赖（python-docx / PyMuPDF，版本锁定）。
对应踩坑库 #49（托管环境 pip 损坏→重建 venv）：一切装进项目 .venv，不碰系统环境。
幂等：重复运行安全。

用法：
  macOS/Linux:  python3 scripts/bootstrap.py --root <项目根>
  Windows:      py -3 scripts\\bootstrap.py --root <项目根>
  Python 不在 PATH：先装 Python 3.10+（macOS：brew install python；Windows：python.org 安装时勾选 Add to PATH）

  --check  只体检不安装
  --requirements <file>  指定依赖清单（默认 skill 的 assets/requirements.lock）
"""
import argparse
import os
import platform as _platform
import shutil
import subprocess
import sys
from pathlib import Path

SKILL = Path(__file__).resolve().parent.parent
DEFAULT_REQ = SKILL / "assets" / "requirements.lock"


def find_python():
    """探测可用 Python：python3 → py -3 → python。"""
    is_win = _platform.system() == "Windows"
    if is_win:
        for cmd in (["py", "-3"], ["python"]):
            try:
                r = subprocess.run(cmd + ["--version"], capture_output=True, text=True, timeout=15)
                if r.returncode == 0:
                    return cmd + ["-3"] if cmd[0] == "py" else cmd
            except (OSError, subprocess.TimeoutExpired):
                continue
    else:
        for exe in ("python3", "python"):
            try:
                r = subprocess.run([exe, "--version"], capture_output=True, text=True, timeout=15)
                if r.returncode == 0:
                    return [exe]
            except (OSError, subprocess.TimeoutExpired):
                continue
    return None


def venv_python(root):
    is_win = _platform.system() == "Windows"
    if is_win:
        return root / ".venv" / "Scripts" / "python.exe"
    return root / ".venv" / "bin" / "python"


def main(argv=None):
    ap = argparse.ArgumentParser(description="项目 venv 引导（零依赖）")
    ap.add_argument("--root", default=".", help="项目根目录（.venv 建在这里）")
    ap.add_argument("--requirements", default=str(DEFAULT_REQ),
                    help=f"依赖清单（默认 {DEFAULT_REQ}）")
    ap.add_argument("--check", action="store_true", help="只体检不安装")
    args = ap.parse_args(argv)

    root = Path(args.root).resolve()
    req = Path(args.requirements)
    is_win = _platform.system() == "Windows"
    py = find_python()

    print(f"项目根：{root}")
    print(f"系统：{_platform.system()} {_platform.release()}")

    if py is None:
        print("❌ 未找到可用 Python（3.10+）。")
        if is_win:
            print("   安装：https://www.python.org/downloads/（安装时勾选 Add python.exe to PATH），装完重跑。")
        else:
            print("   安装：brew install python@3.12（或系统包管理器），装完重跑。")
        return 1

    vp = venv_python(root)
    if vp.exists():
        print(f"✅ 项目 venv 已存在：{vp}")
    else:
        if args.check:
            print(f"ℹ️  将创建：{vp}")
            print(f"   将安装：{req}（{req.stat().st_size if req.exists() else '不存在'} 字节）")
            return 0
        print("创建项目 venv …")
        r = subprocess.run(py + ["-m", "venv", str(root / ".venv")],
                           capture_output=True, text=True, timeout=300)
        if r.returncode != 0:
            print(f"❌ venv 创建失败：{r.stderr[-300:]}")
            return 1
        print("✅ venv 创建完成")

    if not req.exists():
        print(f"❌ 依赖清单不存在：{req}")
        return 1

    if args.check:
        print("ℹ️  跳过安装（--check）。")
        return 0

    print(f"安装依赖（锁定版本）：{req}")
    r = subprocess.run([str(vp), "-m", "pip", "install", "--disable-pip-version-check",
                        "--retries", "3", "-r", str(req)],
                       capture_output=True, text=True, timeout=1800)
    if r.returncode != 0:
        print(f"❌ pip 安装失败：{r.stderr[-500:]}")
        print("   排查顺序：① 网络/代理/大 wheel 下载被中断——重跑本脚本（已带重试）")
        print("   ② 重建 venv（踩坑 #49）：删 .venv 后重跑本脚本")
        print("   ③ 换镜像源（⚠️ Windows 实测：清华源可能缺锁定版本，报 No matching distribution；")
        print("     换源前先确认源已同步对应版本，否则用默认源等待重试）：")
        print(f"     {vp} -m pip install -r {req} -i https://pypi.tuna.tsinghua.edu.cn/simple")
        return 1

    print("✅ 依赖安装完成。后续命令：")
    if is_win:
        print(f"   {root / '.venv' / 'Scripts' / 'python.exe'} scripts\\bidstate.py status")
        print(f"   或先激活：{root / '.venv' / 'Scripts' / 'activate'}")
    else:
        print(f"   {vp} scripts/bidstate.py status")
        print(f"   或先激活：source {root / '.venv' / 'bin' / 'activate'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
