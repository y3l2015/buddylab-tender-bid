#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""bidstate.py 回归测试：驱动 CLI，断言关键行为。不依赖 pytest。"""
import csv, io, json, os, shutil, subprocess, sys, time, zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE / "t_demo"
CLI = [sys.executable, str(HERE / "bidstate.py")]
fails = []


def run(*args, expect=None):
    r = subprocess.run(CLI + ["--root", str(ROOT)] + list(args),
                       capture_output=True, text=True)
    out = r.stdout + r.stderr
    if expect is not None and r.returncode != expect:
        fails.append(f"退出码 {r.returncode} != {expect}｜{' '.join(args)}\n{out}")
    return out


def ok(cond, msg):
    if not cond:
        fails.append(msg)


def sign_all():
    p = ROOT / "投标编制" / "要点审核表.csv"
    rows = list(csv.DictReader(io.StringIO(p.read_text(encoding="utf-8-sig"))))
    for r in rows:
        r["审核"] = "Y"
    buf = io.StringIO()
    w = csv.DictWriter(buf, fieldnames=rows[0].keys()); w.writeheader(); w.writerows(rows)
    p.write_text("\ufeff" + buf.getvalue(), encoding="utf-8")


def clear_placeholders():
    p = ROOT / "投标编制" / "21-第一册" / "第一册-资格文件.docx"
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')
        z.writestr("word/document.xml", '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>投标人：某某科技有限公司</w:t></w:r></w:p></w:body></w:document>')


def main():
    os.environ["BIDSTATE_LOCK_TIMEOUT"] = "1"  # 测试里锁等待最多 1 秒
    STATE = ROOT / ".state" / "bid-state.json"
    if ROOT.exists():
        shutil.rmtree(ROOT)
    subprocess.run([sys.executable, str(HERE / "make_demo.py")], check=True,
                   capture_output=True, env={**__import__("os").environ, "DEMO_ROOT": str(ROOT)})

    # 0. 未初始化
    out = run("status", expect=1)

    # 1. 初始化
    out = run("init", "--name", "测试项目", expect=0)
    ok("已初始化" in out, "init 未输出成功")

    # 2. 阶段 1 闸门：🔴 未回签应阻塞
    out = run("check", "--to", "2", expect=2)
    ok("🔴 行审核列无空值" in out and "未回签 1 行" in out, "未正确检出未回签的 🔴 行")

    # 3. 回签后通过
    sign_all()
    out = run("check", "--to", "2", expect=0)
    ok("结论：通过" in out, "回签后仍未通过")
    out = run("advance", "--to", "2", "--by", "华哥", expect=0)
    ok("新开任务会话" in out and "新会话开场话术" in out,
       "advance 未输出会话分割提示（F1/F9 脚本级通道）")

    # 4. 阶段 3 闸门：缺 submission.mode
    out = run("check", "--to", "3", expect=2)
    ok("submission.mode" in out, "未检出提交模式缺失")
    (ROOT / "投标编制" / "需求确认单.md").write_text("# 需求确认单\n\n- 模式：separate_files\n", encoding="utf-8")
    run("record", "--key", "submission.mode", "--value", "separate_files",
        "--by", "华哥", "--evidence", "需求确认单 2", expect=0)
    run("advance", "--to", "3", expect=0)
    run("advance", "--to", "4", expect=0)

    # 5. 阶段 5 闸门：缺大纲确认
    out = run("check", "--to", "5", expect=2)
    ok("大纲与框架版式已获确认" in out, "未检出大纲确认缺失")
    run("record", "--key", "outline.confirmed", "--value", "true", "--by", "华哥", expect=0)
    run("advance", "--to", "5", expect=0)

    # 6. 阶段 6 闸门：待填未清零
    out = run("check", "--to", "6", expect=2)
    ok("【待填】占位清零" in out and "命中 1 处" in out, "未检出待填占位")
    clear_placeholders()
    out = run("check", "--to", "6", expect=0)
    ok("命中 0 处" in out, "清理后仍报占位")
    run("advance", "--to", "6", expect=0)

    # 7. 一路到 8
    run("advance", "--to", "7", expect=0)
    out = run("advance", "--to", "8", expect=0)
    ok("新开任务会话" not in out, "7→8 例外不应输出会话分割提示")
    st = json.loads(STATE.read_text(encoding="utf-8"))
    ok(st["stage"] == 8, f"最终阶段应为 8，实际 {st['stage']}")

    # 8. 回退 → 裁定 stale
    out = run("revert", "--to", "4", "--reason", "模板换版", expect=0)
    ok("outline.confirmed" in out, "回退未标记 stale")
    st = json.loads(STATE.read_text(encoding="utf-8"))
    ok(st["facts"]["outline.confirmed"]["stale"] is True, "outline.confirmed 未置 stale")
    ok(st["facts"]["submission.mode"]["stale"] is False, "submission.mode 不应 stale")

    # 9. stale 裁定应拦住门禁
    out = run("check", "--to", "5", expect=2)
    ok("已失效" in out, "stale 裁定未在门禁中标注")

    # 10. 跳步被拒
    out = run("advance", "--to", "7", expect=2)
    ok("只能逐阶段前进" in out, "跳步未被拒绝")

    # 11. 强制跳步 → 留痕
    run("advance", "--to", "6", "--force", "--note", "客户催初稿", "--by", "华哥", expect=0)
    st = json.loads(STATE.read_text(encoding="utf-8"))
    ok(len(st.get("forced", [])) == 1, f"强制记录应为 1 条，实际 {len(st.get('forced', []))}")
    ok(st["forced"][0]["skippedStages"] == [5], f"应记录跳过阶段 5，实际 {st['forced'][0].get('skippedStages')}")

    # 12. force 缺 note 应报错
    out = run("advance", "--to", "8", "--force", expect=1)
    ok("必须配 --note" in out, "force 缺 note 未报错")

    # 13. doctor 正常
    out = run("doctor", expect=0)
    ok("状态结构正常" in out, "doctor 未报正常")

    # 16. 技能版本锁定：init 记录 SKILL.md frontmatter 版本
    st = json.loads(STATE.read_text(encoding="utf-8"))
    ok(st.get("skill", {}).get("version") == "4.1.1", f"未记录技能版本：{st.get('skill')}")

    # 17. 状态锁：他进程持有（新鲜锁 + 假 pid）→ 写命令 E_LOCK
    lockp = STATE.parent / "bid-state.lock"
    lockp.write_text("999999 2026-12-03T00:00:00+08:00", encoding="utf-8")
    out = run("advance", "--to", "8", expect=1)
    ok("E_LOCK" in out, "他进程持锁未报 E_LOCK")
    lockp.unlink()

    # 18. 残留锁接管：过期锁不阻塞；命令结束后锁释放
    lockp.write_text("888888 stale", encoding="utf-8")
    os.utime(lockp, (time.time() - 120, time.time() - 120))
    out = run("advance", "--to", "8", expect=2)   # 阶段 6→8 属跳步被拒＝锁已放行
    ok("只能逐阶段前进" in out, "过期锁未被接管")
    ok(not lockp.exists(), "锁未在命令结束后释放")

    # 19. envcheck：JSON 输出 + 报告落盘
    r = subprocess.run([sys.executable, str(HERE / "envcheck.py"), "--root", str(ROOT), "--json"],
                       capture_output=True, text=True)
    rep = json.loads(r.stdout)
    ok(r.returncode == 0 and rep.get("skillVersion") == "4.1.1", "envcheck 未报技能版本 4.1.1")
    ok((ROOT / ".state" / "env-report.json").exists(), "envcheck 未落盘报告")

    # 14. 状态文件损坏
    STATE.write_text("{坏 json", encoding="utf-8")
    out = run("status", expect=1)
    ok("E_STATE_CORRUPT" in out, "损坏未报 E_STATE_CORRUPT")

    # 15. 接管既有项目：--stage 指定起始阶段
    alt = HERE / "t_adopt"
    if alt.exists():
        shutil.rmtree(alt)
    alt.mkdir()
    r = subprocess.run(CLI + ["--root", str(alt), "init", "--stage", "4", "--name", "接管测试"],
                       capture_output=True, text=True)
    ok(r.returncode == 0, f"init --stage 失败：{r.stderr}")
    ok("起始阶段由人工指定" in r.stdout, "init 未提示起始阶段由人工指定")
    r = subprocess.run(CLI + ["--root", str(alt), "status"], capture_output=True, text=True)
    ok("当前阶段：4/8" in r.stdout, f"接管后阶段不对：{r.stdout[:200]}")
    shutil.rmtree(alt)

    print("\n" + "=" * 60)
    if fails:
        print(f"❌ {len(fails)} 项失败：")
        for f in fails:
            print("  -", f.replace("\n", "\n    "))
        sys.exit(1)
    print("✅ 全部 19 组断言通过")


if __name__ == "__main__":
    main()
