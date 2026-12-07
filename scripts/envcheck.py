#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
envcheck —— 零依赖环境与能力体检（v4.0.1）

检测：OS / Python / 依赖库（T1 python-docx、T2 PyMuPDF）/ 出片渲染器
（WPS 主口径、Word、LibreOffice 备选）/ CJK 字体（宋体、黑体映射）。
输出：终端摘要 + 落盘 `<root>/.state/env-report.json`（供事后归因，不再反解会话日志）。

用法：
  macOS:   python3 scripts/envcheck.py --root <项目根> [--platform workbuddy] [--model deepseek-flash]
  Windows: py -3 scripts\\envcheck.py --root <项目根> [--platform dsh] [--model deepseek-flash]

  --platform / --model 由调用方（agent 平台）传入留痕；传不了就留 unknown。
  --json      只输出 JSON 到 stdout
  --no-write  不落盘，只打印

模式建议（与 SKILL.md 三层运行模式对应）：
  A 自由裁量（claude-opus/sonnet、gpt-5 级）／ B 脚本优先（默认）／ C 纯填报（flash/lite 级）
"""
import argparse
import json
import os
import platform as _platform
import shutil
import sys
import sysconfig
from datetime import datetime, timezone
from pathlib import Path

SCHEMA = "buddylab-tender-bid/env-report@1"
SKILL = Path(__file__).resolve().parent.parent


def _skill_version():
    try:
        text = (SKILL / "SKILL.md").read_text(encoding="utf-8")
    except OSError:
        return None
    head = text.split("---", 2)
    if len(head) < 3:
        return None
    for line in head[1].splitlines():
        if line.startswith("version:"):
            return line.split(":", 1)[1].strip()
    return None


def _os_info():
    sysname = _platform.system()
    info = {
        "system": sysname, "release": _platform.release(),
        "machine": _platform.machine(),
        "python": sys.version.split()[0], "python_exe": sys.executable,
    }
    return info


def _libs():
    out = {}
    for name in ("docx",):
        try:
            mod = __import__(name)
            out[name] = {"ok": True, "version": getattr(mod, "__version__", "?")}
        except Exception as e:
            out[name] = {"ok": False, "error": str(e)[:120]}
    # pymupdf：优先新名；旧名 fitz 会打 FutureWarning，只在无新名时兜底
    for name in ("pymupdf", "fitz"):
        try:
            mod = __import__(name)
            out["pymupdf"] = {"ok": True,
                              "version": getattr(mod, "__version__", "?"),
                              "imported_as": name}
            break
        except Exception:
            continue
    else:
        out["pymupdf"] = {"ok": False, "error": "import 失败"}
    return out


def _renderers():
    """探测出片渲染器。主口径 WPS，Word/LibreOffice 为备选。"""
    found = {}
    sysname = _platform.system()
    cands = {}
    if sysname == "Darwin":
        apps = Path("/Applications")
        cands = {
            "wps": [apps / "wpsoffice.app", apps / "WPS Office.app"],
            "word": [apps / "Microsoft Word.app"],
            "libreoffice": [apps / "LibreOffice.app"],
        }
    elif sysname == "Windows":
        pf = Path(os.environ.get("ProgramFiles", r"C:\Program Files"))
        pf86 = Path(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"))
        cands = {
            "wps": [pf / "Kingsoft" / "WPS Office", pf86 / "Kingsoft" / "WPS Office",
                    Path(os.environ.get("LOCALAPPDATA", "")) / "Kingsoft" / "WPS Office"],
            "word": [pf / "Microsoft Office", pf86 / "Microsoft Office"],
            "libreoffice": [pf / "LibreOffice"],
        }
    else:
        for name, exe in (("wps", "wps"), ("libreoffice", "soffice"), ("word", "libreoffice")):
            found[name] = {"ok": shutil.which(exe) is not None, "paths": [shutil.which(exe) or ""]}
        return found
    for name, paths in cands.items():
        ok_paths = [str(p) for p in paths if p.exists()]
        found[name] = {"ok": bool(ok_paths), "paths": ok_paths}
    return found


def _fonts():
    """宋体/黑体可用性：Windows 用系统字体目录，macOS 用系统字体路径。"""
    out = {}
    sysname = _platform.system()
    if sysname == "Darwin":
        cands = {
            "songti": ["/System/Library/Fonts/Supplemental/Songti.ttc"],
            "heiti": ["/System/Library/Fonts/STHeiti Medium.ttc",
                      "/System/Library/Fonts/STHeiti Light.ttc"],
        }
    elif sysname == "Windows":
        fdir = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
        cands = {
            "simsun": [fdir / "simsun.ttc", fdir / "simsun.ttf"],
            "simhei": [fdir / "simhei.ttf"],
            "fangsong": [fdir / "simfang.ttf"],
            "kaiti": [fdir / "simkai.ttf"],
        }
    else:
        return {"note": "非 mac/Windows，字体请人工确认"}
    for name, paths in cands.items():
        ok_paths = [str(p) for p in paths if Path(p).exists()]
        out[name] = {"ok": bool(ok_paths), "paths": ok_paths}
    return out


def _suggest_mode(model):
    """按模型名建议运行模式：A 自由裁量 / B 脚本优先（默认）/ C 纯填报。"""
    m = (model or "").lower()
    if any(k in m for k in ("flash", "lite", "mini", "turbo-")):
        return "C"
    if any(k in m for k in ("claude", "gpt-5", "opus", "sonnet", "deepseek-v3",
                            "deepseek-r1", "kimi", "doubao", "qwen-max", "glm-4")):
        if any(k in m for k in ("claude", "gpt-5", "opus")):
            return "A"
        return "B"
    return "B"  # 未知模型默认 B：零裁量、脚本优先


def main(argv=None):
    ap = argparse.ArgumentParser(description="零依赖环境与能力体检")
    ap.add_argument("--root", default=".", help="项目根目录（落盘 .state/env-report.json）")
    ap.add_argument("--platform", default=os.environ.get("AGENT_PLATFORM", "unknown"),
                    help="agent 平台名（workbuddy/dsh/claude-code/kimi/trae/doubao-work/chatgpt）")
    ap.add_argument("--model", default=None, help="当前会话模型名（留痕与模式建议）")
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--no-write", action="store_true", help="不落盘只打印")
    args = ap.parse_args(argv)

    report = {
        "schema": SCHEMA,
        "sampledAt": datetime.now(timezone.utc).isoformat(),
        "skillVersion": _skill_version() or "unknown",
        "platform": args.platform,
        "model": args.model or "unknown",
        "os": _os_info(),
        "libs": _libs(),
        "renderers": _renderers(),
        "fonts": _fonts(),
        "suggestedMode": _suggest_mode(args.model),
    }

    root = Path(args.root).resolve()
    write_path = None
    if not args.no_write:
        state_dir = root / ".state"
        try:
            state_dir.mkdir(parents=True, exist_ok=True)
            write_path = state_dir / "env-report.json"
            write_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                                  encoding="utf-8")
        except OSError as e:
            print(f"⚠️ 落盘失败（{e}），仅打印。", file=sys.stderr)

    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
        return 0

    osi, libs = report["os"], report["libs"]
    print("环境体检（零依赖）：")
    print(f"  OS：{osi['system']} {osi['release']} ｜ Python {osi['python']}（{osi['python_exe']}）")
    print(f"  技能版本：v{report['skillVersion']} ｜ 平台：{report['platform']} ｜ 模型：{report['model']}")
    for name, v in libs.items():
        mark = "✅" if v["ok"] else "❌"
        extra = f"（{v.get('version')}）" if v.get("ok") else f"（{v.get('error')}）"
        print(f"  {mark} 依赖 {name} {extra}")
    for name, v in report["renderers"].items():
        mark = "✅" if v["ok"] else "❌"
        print(f"  {mark} 渲染器 {name} {'；'.join(v['paths']) if v.get('paths') else ''}")
    fkeys = [k for k, v in report["fonts"].items() if isinstance(v, dict)]
    for name in fkeys:
        v = report["fonts"][name]
        mark = "✅" if v["ok"] else "❌"
        print(f"  {mark} 字体 {name} {'；'.join(v['paths']) if v.get('paths') else ''}")
    print(f"  建议运行模式：{report['suggestedMode']}（A 自由裁量 / B 脚本优先 / C 纯填报）")
    if write_path:
        print(f"  报告已落盘：{write_path}")
    print("  依赖缺失时先跑：python3 scripts/bootstrap.py --root <项目根>（Windows：py -3 scripts\\bootstrap.py）")
    return 0


if __name__ == "__main__":
    sys.exit(main())
