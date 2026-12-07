#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
buddylab-tender-bid 状态机与阶段闸门（v0.1）

设计原则（与 SKILL.md 的铁律一一对应）：

1. 状态只由本脚本写。模型只读 `status`，不在对话里维护"现在到哪一步"。
2. 闸门分两级：**阻塞项（blocking）** 与 **提醒项（warning）**。
   只有"确定性极高、误判代价低"的检查才设为阻塞——否则会出现永远不通过，
   这正是踩坑 #29「致命项与白名单必须分开」要防的事。
3. 断言只证明"留痕在"，不证明"人真的看过了"。回签类闸门检查的是
   回签记录字段齐全，人的判断仍由人负责（SKILL.md 第 7 节）。
4. 前进只能 +1；跳过需 --force 并留下理由，status 会一直标红显示。
5. 回退不删产物，只把产自后续阶段的裁定标记为 stale，提示重新确认。

用法：
    python bidstate.py init --name "××项目" --code "GPC-2026-001"
    python bidstate.py status
    python bidstate.py check --to 5
    python bidstate.py advance --to 5 --by 华哥
    python bidstate.py record --key submission.mode --value separate_files \
        --by 华哥 --evidence "需求确认单 第2节"
    python bidstate.py revert --to 4 --reason "代理模板换版，框架需重建"
    python bidstate.py doctor

退出码：0 通过 / 2 闸门未过 / 3 状态异常 / 4 用法错误
"""

import argparse
import csv
import html
import json
import os
import re
import sys
import time
import zipfile
from datetime import datetime, timezone, timedelta
from pathlib import Path

SCHEMA = "buddylab-tender-bid/state@1"
TZ = timezone(timedelta(hours=8))

# ── 八阶段（与 SKILL.md 第 1 节、references/01 同源）──────────────────────
STAGES = {
    1: {"name": "解析", "out": "要点审核表 / ★▲条款清点表 / Q表 / 上传单元判定表"},
    2: {"name": "需求确认", "out": "需求确认单 / 材料与信息需求清单"},
    3: {"name": "疑问澄清", "out": "疑问澄清清单 / 澄清函草案"},
    4: {"name": "大纲＋空白框架", "out": "落点矩阵 / 框架文件 / 双基线复验报告"},
    5: {"name": "框架填报与写作", "out": "各册/各上传单元 docx"},
    6: {"name": "版式保持与复核", "out": "版式符合性复核报告"},
    7: {"name": "复验", "out": "符合性自检表"},
    8: {"name": "交付", "out": "交付说明 / 装订上传对照表"},
}

# 产物默认关键字（文件名包含即算存在）。可用 state.artifacts 覆盖。
DEFAULT_ARTIFACTS = {
    1: ["要点审核表", "条款清点", "资格性材料", "上传单元判定"],
    2: ["需求确认单", "材料与信息需求清单"],
    3: ["疑问澄清清单", "澄清函"],
    4: ["落点矩阵", "双基线复验报告", "插图提示词"],
    5: [],
    6: ["版式符合性复核报告", "版式符合性", "排版与字体标准", "排版标准"],
    7: ["符合性自检表", "符合性自检"],
    8: ["交付说明", "装订", "上传对照"],
}

# 「交付件」路径特征。占位清零只对交付件有意义——说明文档里写「缺失时我留【待填】占位」
# 是文档在说明自己的规则，不是漏填（工学院项目就踩过这一条）。
DELIVERY_DIR_RE = re.compile(r"(册|最终成果|上传|上传包|成品|交付|output)")

EXCLUDE_DIRS = {
    ".state", ".git", ".workbuddy", "node_modules", "__pycache__",
    "附件模板", "模板", "07-原材料归档", "原材料归档",
    # assets 是 skill 自带的示例/资源目录；真实项目里常把 skill 副本拷进工作区，
    # 不排除就会把 *example.csv 当成本项目的审核表（工学院项目实测踩到）。
    "assets",
}

# ── 基础工具 ──────────────────────────────────────────────────────────────
def now_iso():
    return datetime.now(TZ).replace(microsecond=0).isoformat()


def parse_dt(val: str):
    """接受 2026-12-15 / 2026-12-15T09:00:00，返回带时区的 datetime。"""
    try:
        dt = datetime.fromisoformat(val.strip().replace("Z", "+00:00"))
    except ValueError:
        raise SystemExit(f"[E_USAGE] 日期格式无法解析：{val}（用 2026-12-15 或 2026-12-15T09:00:00）")
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=TZ)
    return dt


def deadline_brief(st: dict):
    """返回 (文本, 是否已过期)。按日历天算，不按 24 小时。"""
    dl = (st.get("project") or {}).get("deadline")
    if not dl or not dl.get("date"):
        return None, False
    dt = parse_dt(dl["date"])
    delta = (dt.date() - datetime.now(TZ).date()).days
    stamp = dt.strftime("%Y-%m-%d %H:%M") if (dt.hour or dt.minute) else dt.strftime("%Y-%m-%d")
    if delta > 0:
        return f"距投标截止 {delta} 天（{stamp}）", False
    if delta == 0:
        return f"⚠️  今天就是投标截止日（{stamp}）", False
    return f"⚠️  投标截止已过 {-delta} 天（{stamp}）", True


def state_path(root: Path) -> Path:
    """状态文件位置：优先沿用旧的 投标编制/.state/，否则放 <root>/.state/。

    真实项目两种布局都存在（有的在根目录直接铺产物，有的收在 投标编制/ 里），
    写死任一种都会让另一种接不上。
    """
    legacy = root / "投标编制" / ".state" / "bid-state.json"
    if legacy.exists():
        return legacy
    return root / ".state" / "bid-state.json"


def atomic_write_json(path: Path, data):
    """原子写：.tmp + os.replace（对应踩坑库文件安全条）。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(path.suffix + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    os.replace(tmp, path)


# ── 状态文件锁（v4.0.1：多 agent 并行场景的写互斥）────────────────────────
_LOCK_DEPTH = 0          # 进程内重入计数
_LOCK_PATH = None
_LOCK_STALE_SEC = 60     # 超过视为残留锁，允许接管


def _read_lock_owner(lock_path: Path):
    try:
        return lock_path.read_text(encoding="utf-8").strip().split()[0]
    except OSError:
        return None


def _acquire_lock(lock_path: Path, timeout: float):
    deadline = time.time() + timeout
    while True:
        try:
            fd = os.open(lock_path, os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(fd, f"{os.getpid()} {now_iso()}".encode("utf-8"))
            os.close(fd)
            return
        except FileExistsError:
            owner = _read_lock_owner(lock_path)
            if owner == str(os.getpid()):
                return  # 本进程已持有 → 重入，不释放权
            try:
                stale = time.time() - lock_path.stat().st_mtime > _LOCK_STALE_SEC
            except OSError:
                stale = True
            if stale:
                try:
                    lock_path.unlink()
                except OSError:
                    pass
                continue
            if time.time() > deadline:
                raise SystemExit(
                    f"[E_LOCK] 状态文件被其他进程锁定（owner pid={owner or '?'}，"
                    f"锁：{lock_path}）。\n  请确认没有另一个会话正在操作本项目；"
                    f"确认是残留锁可手动删除该文件后重试。")
            time.sleep(0.2)


def _release_lock(lock_path: Path):
    try:
        if _read_lock_owner(lock_path) == str(os.getpid()):
            lock_path.unlink()
    except OSError:
        pass


class state_lock:
    """上下文管理器：锁 <root>/.state/bid-state.lock。进程内可重入。"""

    def __init__(self, root: Path, timeout: float = None):
        self.root = root
        self.timeout = (timeout if timeout is not None
                        else float(os.environ.get("BIDSTATE_LOCK_TIMEOUT", "15")))

    def __enter__(self):
        global _LOCK_DEPTH, _LOCK_PATH
        if _LOCK_DEPTH == 0:
            sp = state_path(self.root)
            lock_path = sp.parent / "bid-state.lock"
            lock_path.parent.mkdir(parents=True, exist_ok=True)
            _acquire_lock(lock_path, self.timeout)
            _LOCK_PATH = lock_path
        _LOCK_DEPTH += 1
        return self

    def __exit__(self, *exc):
        global _LOCK_DEPTH, _LOCK_PATH
        _LOCK_DEPTH -= 1
        if _LOCK_DEPTH == 0:
            _release_lock(_LOCK_PATH)
            _LOCK_PATH = None
        return False


def load_state(root: Path):
    p = state_path(root)
    if not p.exists():
        return None
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except json.JSONDecodeError as e:
        raise SystemExit(f"[E_STATE_CORRUPT] 状态文件无法解析：{p}\n  {e}\n  先跑 doctor，或从备份恢复。")


def save_state(root: Path, st):
    st["updatedAt"] = now_iso()
    with state_lock(root):          # 写互斥；若外层已持锁则重入，由外层统一释放
        atomic_write_json(state_path(root), st)


def docx_text(path: Path) -> str:
    """零依赖抽取 docx 正文文字（去标签，够做存在性判断与关键词扫描）。"""
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml")
    except (KeyError, zipfile.BadZipFile, OSError):
        return ""
    txt = re.sub(rb"<[^>]+>", b" ", xml).decode("utf-8", "ignore")
    return html.unescape(txt)


def read_text_any(path: Path):
    if path.suffix.lower() == ".docx":
        return docx_text(path)
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            return path.read_text(encoding=enc)
        except (UnicodeDecodeError, OSError):
            continue
    return ""


def is_excluded(p: Path, root: Path) -> bool:
    try:
        rel = p.relative_to(root)
    except ValueError:
        return True
    parts = set(rel.parts[:-1])
    if parts & EXCLUDE_DIRS:
        return True
    name = p.name
    if name.startswith("~$") or name.endswith((".tmp", ".bak")):
        return True
    # 示例文件不是产物；skill 副本目录（skill_v2.5 / skill_v2.7 / tender-bid-composer）
    # 是工具不是项目内容，两者都必须排除，否则会出现「假阴性」——门禁被示例数据喂通过。
    low = name.lower()
    if "example" in low or ".sample." in low:
        return True
    if any(part.lower().startswith("skill") or part == "tender-bid-composer"
           for part in rel.parts[:-1]):
        return True
    return False


class Index:
    """一次遍历，供所有断言复用。"""

    def __init__(self, root: Path, max_depth=6):
        self.root = root
        self.files = []
        root_depth = len(root.parts)
        for dirpath, dirnames, filenames in os.walk(root):
            dp = Path(dirpath)
            depth = len(dp.parts) - root_depth
            dirnames[:] = [d for d in dirnames if d not in EXCLUDE_DIRS and not d.startswith(".")]
            if depth >= max_depth:
                dirnames[:] = []
            for fn in filenames:
                p = dp / fn
                if not is_excluded(p, root):
                    self.files.append(p)

    def by_keyword(self, kw, suffix=None):
        out = []
        for p in self.files:
            if kw not in p.name:
                continue
            if suffix and p.suffix.lower() != suffix.lower():
                continue
            out.append(p)
        return out

    def docx(self, exclude_framework=False, delivery_only=False):
        out = []
        for p in self.files:
            if p.suffix.lower() != ".docx":
                continue
            if exclude_framework and ("框架" in p.name or "空白" in p.name):
                continue
            if delivery_only and not DELIVERY_DIR_RE.search(str(p.relative_to(self.root))):
                continue
            out.append(p)
        return out

    def text_report(self, kw, allow_docx=False):
        """按关键词找文本型报告。docx 默认不参与（表格类结论需 md/csv 解析），
        仅"存在即可"的闸门可 allow_docx=True。"""
        for p in self.by_keyword(kw):
            if p.suffix.lower() in (".md", ".txt", ".csv"):
                return p
        if allow_docx:
            for p in self.by_keyword(kw):
                if p.suffix.lower() == ".docx":
                    return p
        return None


# ── 具体检查器 ────────────────────────────────────────────────────────────
MARKER_PLACEHOLDER = re.compile(r"[【\[［]\s*待填")


def count_placeholders(docx_path: Path):
    """统计 docx 正文中的【待填 占位（含表格单元格）。零依赖：直接读 zip 里的 xml。"""
    try:
        with zipfile.ZipFile(docx_path) as z:
            parts = [n for n in z.namelist() if n.startswith("word/") and n.endswith(".xml")]
            total = 0
            for n in parts:
                xml = z.read(n).decode("utf-8", "ignore")
                total += len(MARKER_PLACEHOLDER.findall(xml))
            return total
    except (zipfile.BadZipFile, KeyError, OSError):
        return None


def inspect_review_csv(csv_path: Path):
    """解析《要点审核表》：返回 🔴 行数、审核列空行数、异常原因。"""
    raw = read_text_any(csv_path)
    if not raw.strip():
        return {"ok": False, "reason": "文件为空"}
    rows = list(csv.DictReader(raw.splitlines()))
    if not rows:
        return {"ok": False, "reason": "表内无数据行（或表头未识别）"}
    headers = rows[0].keys()

    def pick(*keys):
        for k in headers:
            for want in keys:
                if want in k:
                    return k
        return None

    col_impact = pick("影响", "级别", "等级")
    col_review = pick("审核", "回签")
    if not col_impact or not col_review:
        return {"ok": False, "reason": f"缺列：影响={col_impact} 审核={col_review}"}

    red = [r for r in rows if "🔴" in (r.get(col_impact) or "") or "无效标" in (r.get(col_impact) or "")]
    empty_red = [r for r in red if not (r.get(col_review) or "").strip()]
    all_empty = sum(1 for r in rows if not (r.get(col_review) or "").strip())
    return {
        "ok": len(empty_red) == 0,
        "total": len(rows),
        "red": len(red),
        "redEmpty": len(empty_red),
        "redEmptyIds": [r.get("ID", "?") for r in empty_red][:10],
        "allEmpty": all_empty,
    }


def report_has_failure(path: Path):
    """粗略判定报告里有没有失败标记。只用于 warning，不做阻塞。"""
    t = read_text_any(path)
    return bool(re.search(r"❌|不通过|未通过|NG\b|差异\s*[=:]\s*[1-9]", t))


def inspect_selfcheck(path: Path):
    """解析《符合性自检表》的结论列。返回 pass/fail/pending/empty 计数。

    不能对全文 grep「不通过」——自检表里必然有「填 √ 通过／× 不通过」这种用法说明，
    也有「□ 通过 / □ 不通过」这种未勾选的模板选项，全文匹配会把它们全算成失败。
    只能看结论列每一个单元格的实际取值。
    """
    lines = read_text_any(path).splitlines()
    total = {"pass": 0, "fail": 0, "pending": 0, "empty": 0}
    blocks = 0
    verdict_unset = False
    sep = re.compile(r"^\|[\s\-:|]+\|$")

    def pick_col(hdr):
        """按精确度依次找结论列：自检结论 > 结论 > 结果 > 判定。

        不能取第一个匹配——「判定值 / 动作」这种列也会命中「判定」。
        """
        for pat in (r"自检结论", r"结论", r"结果", r"判定"):
            for j, c in enumerate(hdr):
                if re.search(pat, c):
                    return j
        return None

    i = 0
    while i < len(lines):
        l = lines[i]
        # 表头只能是「分隔行上面那一行」，否则「| 自检结论 | □… |」这种数据行会被当成表头
        is_header = (l.startswith("|") and i + 1 < len(lines) and bool(sep.match(lines[i + 1].strip())))
        if is_header:
            hdr = [c.strip() for c in l.strip("|").split("|")]
            col = pick_col(hdr)
            if col is not None:
                j = i + 2  # 跳过 |---| 分隔行
                got = 0
                while j < len(lines) and lines[j].startswith("|"):
                    cells = [c.strip() for c in lines[j].strip("|").split("|")]
                    if len(cells) > col:
                        v = cells[col]
                        got += 1
                        if not v:
                            total["empty"] += 1
                        elif re.search(r"[×✗❌]|不通过|未通过", v):
                            total["fail"] += 1
                        elif re.search(r"[√✓✅]|通过", v):
                            total["pass"] += 1
                        else:
                            total["pending"] += 1
                    j += 1
                if got:
                    blocks += 1
                i = j
                continue
        # 单行总结论，如「| **自检结论** | □ 通过…… □ 不通过…… |」
        if "自检结论" in l and l.startswith("|"):
            cells = l.strip("|").split("|")
            val = " ".join(cells[1:])
            if val.count("□") >= 2 and not re.search(r"[√✓✅☑]", val):
                verdict_unset = True
        i += 1
    return {"blocks": blocks, "total": total, "verdictUnset": verdict_unset}


# ── 闸门定义 ──────────────────────────────────────────────────────────────
def check_gate(target: int, root: Path, idx: Index, st: dict):
    """返回进入 target 阶段前的检查结果列表。
    每项：{name, ok, blocking, detail, fix}
    """
    checks = []
    facts = st.get("facts", {})

    def add(name, ok, blocking=True, detail="", fix=""):
        checks.append({"name": name, "ok": bool(ok), "blocking": blocking, "detail": detail, "fix": fix})

    if target == 2:  # 阶段 1 出口：解析表回签
        csvs = idx.by_keyword("要点审核表", ".csv") or idx.by_keyword("要点审核", ".csv")
        if not csvs:
            add("要点审核表.csv 存在", False, detail="未找到 *要点审核表*.csv",
                fix="按 assets/要点审核表.example.csv 出表（UTF-8 带 BOM）")
        else:
            info = inspect_review_csv(csvs[0])
            add("要点审核表.csv 存在", True, detail=str(csvs[0].relative_to(root)))
            if "reason" in info:
                add("审核表可解析", False, detail=info["reason"],
                    fix="核对列名：需含「影响」与「审核」两列")
            else:
                add("🔴 行审核列无空值", info["ok"],
                    detail=f"🔴 {info['red']} 行，其中未回签 {info['redEmpty']} 行"
                           + (f"：{', '.join(info['redEmptyIds'])}" if info["redEmpty"] else ""),
                    fix="让用户在 Excel 里批量回填，或逐行确认后回传")
                add("整体回签覆盖率 ≥ 60%", info["allEmpty"] <= info["total"] * 0.4,
                    blocking=False,
                    detail=f"未回签 {info['allEmpty']}/{info['total']} 行")

    elif target == 3:  # 阶段 2 出口：需求确认单 + 提交模式回签
        doc = idx.text_report("需求确认单", allow_docx=True)
        add("《需求确认单》存在", bool(doc), detail=str(doc.relative_to(root)) if doc else "未找到")
        mode = facts.get("submission.mode")
        if mode:
            _d = f"{mode.get('value')}（{mode.get('by')} {mode.get('at')}）"
            _d += "（已失效，需重新回签）" if mode.get("stale") else ""
        else:
            _d = "未记录"
        add("提交模式已回签（submission.mode）", bool(mode and not mode.get("stale")), detail=_d,
            fix='bidstate.py record --key submission.mode --value single_volume|separate_files '
                '--by "华哥" --evidence "需求确认单 第2节"')

    elif target == 4:  # 阶段 3 出口：澄清清单，或明确"无疑问"
        doc = idx.text_report("疑问澄清", allow_docx=True)
        none_flag = facts.get("clarify.none")
        ok = bool(doc) or bool(none_flag and none_flag.get("value"))
        add("澄清环节已闭环", ok,
            detail=(f"{doc.relative_to(root)}" if doc else ("已裁定无疑问" if none_flag else "两者都没有")),
            fix='出《疑问澄清清单》，或 record --key clarify.none --value true')

    elif target == 5:  # 阶段 4 出口：框架 + 双基线 + 大纲确认
        frames = [p for p in idx.docx() if ("框架" in p.name or "空白" in p.name)]
        add("空白框架文件已生成", bool(frames),
            detail=f"{len(frames)} 份：" + "、".join(p.name for p in frames[:3]) if frames else "未找到含「框架/空白」的 docx")
        rep = idx.text_report("双基线", allow_docx=True)
        add("《双基线复验报告》存在", bool(rep), detail=str(rep.relative_to(root)) if rep else "未找到")
        if rep:
            add("双基线报告无失败标记", not report_has_failure(rep), blocking=False,
                detail="报告里出现 ❌/不通过 字样" if report_has_failure(rep) else "未见失败字样",
                fix="建议在报告末尾追加机器可读行：双基线: text=0 struct=0")
        conf = facts.get("outline.confirmed")
        if conf:
            _d = f"{conf.get('by')} {conf.get('at')}"
            _d += "（已失效，需重新确认）" if conf.get("stale") else ""
        else:
            _d = "未记录"
        add("大纲与框架版式已获确认", bool(conf and conf.get("value") and not conf.get("stale")), detail=_d,
            fix='bidstate.py record --key outline.confirmed --value true --by "华哥" '
                '--evidence "确认大纲/框架版式/逐字等价"')

    elif target == 6:  # 阶段 5 出口：填报完成，【待填】清零
        docs = idx.docx(exclude_framework=True, delivery_only=True)
        if not docs:
            add("存在可检查的成品 docx", False, detail="未找到 docx（已排除框架源件）")
        else:
            scanned, bad, unreadable = 0, [], []
            total_hits = 0
            for p in docs:
                n = count_placeholders(p)
                if n is None:
                    unreadable.append(p.name)
                    continue
                scanned += 1
                total_hits += n
                if n > 0:
                    bad.append(f"{p.name}({n})")
            add("成品 docx 可读", not unreadable, blocking=False, detail="、".join(unreadable[:5]))
            add("【待填】占位清零", total_hits == 0,
                detail=f"扫描 {scanned} 份，命中 {total_hits} 处" + (f"：{'，'.join(bad[:5])}" if bad else ""),
                fix="在框架内补齐待填位，或对确实无法提供的写「不适用」后清零")
        add("响应表逐条对账完成", bool(facts.get("response.reconciled")), blocking=False,
            detail="建议记录：record --key response.reconciled --value true",
            fix='bidstate.py record --key response.reconciled --value true --by "华哥"')

    elif target == 7:  # 阶段 6 出口：版式复核
        rep = None
        for kw in DEFAULT_ARTIFACTS.get(6, []):   # 用同一份别名表，避免两处各写一套
            rep = idx.text_report(kw, allow_docx=True)
            if rep:
                break
        add("《版式符合性复核报告》存在", bool(rep), detail=str(rep.relative_to(root)) if rep else "未找到")
        if rep:
            add("复核无异常标记", not report_has_failure(rep), blocking=False,
                detail="报告含失败字样，确认是否已闭环")

    elif target == 8:  # 阶段 7 出口：自检全绿
        rep = idx.text_report("符合性自检") or idx.text_report("自检表")
        add("《符合性自检表》存在", bool(rep), detail=str(rep.relative_to(root)) if rep else "未找到")
        if rep:
            sc = inspect_selfcheck(rep)
            t = sc["total"]
            n = t["pass"] + t["fail"] + t["empty"] + t["pending"]
            if sc["blocks"] == 0 and not sc["verdictUnset"]:
                add("自检结论可解析", False, blocking=False,
                    detail="未找到「结论/结果」列，需人工确认这张表是不是自检表")
            else:
                detail = (f"结论列 {n} 行：通过 {t['pass']}／不通过 {t['fail']}／"
                          f"待核 {t['pending']}／空白 {t['empty']}")
                if sc["verdictUnset"]:
                    detail += "；总结论未勾选"
                add("自检结论全绿", t["fail"] == 0 and t["empty"] == 0 and t["pending"] == 0
                    and t["pass"] > 0 and not sc["verdictUnset"], detail=detail,
                    fix="逐行填「√/×/△」（表格须为 md/csv，docx 表格无法逐行解析）；第七节勾选总结论后重跑")

    return checks


# ── 命令实现 ──────────────────────────────────────────────────────────────
def _cmd_init(args, root):
    p = state_path(root)
    if p.exists() and not args.force:
        raise SystemExit(f"[E_EXISTS] 已有状态文件：{p}\n  加 --force 才覆盖。")
    start = args.stage
    st = {
        "schema": SCHEMA,
        "createdAt": now_iso(),
        "updatedAt": now_iso(),
        "skill": {"version": skill_version() or "unknown"},
        "project": {"name": args.name or "", "code": args.code or "",
                    **({"deadline": {"date": args.deadline, "by": args.by or "init",
                                     "at": now_iso(), "basis": "", "previous": None}}
                       if args.deadline else {})},
        "stage": start,
        "history": [{
            "stage": start, "at": now_iso(), "by": args.by or "init",
            "note": (f"接管既有项目，人工指定起始阶段 {start}（{STAGES[start]['name']}）"
                     if start > 1 else "项目初始化"),
        }],
        "facts": {},
        "forced": [],
        "artifacts": {},
    }
    save_state(root, st)
    if args.scaffold:
        # 只建「与阶段无关」的通用目录。册别结构等到阶段 4 按第七章「投标文件组成」定，
        # 现在建了反而会先入为主（有的项目三册、有的五册、有的按 25 个上传单元）。
        dirs = ["00_招标文件/正本", "00_招标文件/附件模板",
                "10_工作底稿", "90_工作稿", "00_存档"]
        for d in dirs:
            (root / d).mkdir(parents=True, exist_ok=True)
        print(f"✅ 已建目录：{'、'.join(dirs)}")

        # SKILL.md 与 references 里的命令都写作 `python scripts/xxx.py`。
        # 项目里没有 scripts/ 就会扑空，所以建一个指向 skill 工具目录的软链，
        # 既让命令可用，又随 skill 更新自动同步（不复制、不产生版本漂移）。
        skill_tools = Path(__file__).resolve().parent
        proj_tools = root / "scripts"
        if (skill_tools / "bidstate.py").exists() and skill_tools != root:
            if proj_tools.exists() or proj_tools.is_symlink():
                print(f"ℹ️  scripts/ 已存在，跳过链接")
            else:
                try:
                    proj_tools.symlink_to(skill_tools, target_is_directory=True)
                    print(f"✅ 已链接 scripts/ → {skill_tools}（随 skill 更新）")
                except OSError as e:
                    print(f"⚠️  scripts 软链失败（{e}）。手动执行：")
                    print(f"    ln -s {skill_tools} {proj_tools}")

    print(f"✅ 已初始化：{p}")
    print(f"   项目：{st['project']['name'] or '(未命名)'}  当前阶段：{start} {STAGES[start]['name']}")
    if start > 1:
        print(f"   ⚠️ 起始阶段由人工指定。建议马上跑 status，核对本阶段产物与实际是否相符。")
    print(f"   下一步：python bidstate.py status")


def cmd_status(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 当前目录没有状态文件。先跑：python bidstate.py init")
    idx = Index(root)
    stage = st["stage"]
    meta = STAGES[stage]
    nxt = stage + 1

    out = []
    out.append(f"项目：{st['project'].get('name') or '(未命名)'}  编号：{st['project'].get('code') or '-'}")
    dl_text, _ = deadline_brief(st)
    if dl_text:
        out.append(dl_text)
    out.append(f"当前阶段：{stage}/8 {meta['name']}    本阶段应产出：{meta['out']}")
    ver = st.get("skill", {}).get("version", "?")
    ver_note = ("（项目锁定，升级技能不影响本项目）" if ver != "?"
                else "（旧状态未记录版本，不确定时先按当前 SKILL.md 版本核对）")
    out.append(f"技能版本：v{ver}{ver_note}")
    entered = [h for h in st["history"] if h["stage"] == stage]
    if entered:
        h = entered[-1]
        out.append(f"进入时间：{h['at']}  操作人：{h.get('by') or '-'}")

    stale = [k for k, v in st.get("facts", {}).items() if v.get("stale")]
    if stale:
        out.append(f"⚠️  失效裁定（回退导致，需重新确认）：{', '.join(stale)}")
    if st.get("forced"):
        out.append(f"⚠️  存在强制跳步记录 {len(st['forced'])} 条：")
        for f in st["forced"][-3:]:
            skip = f.get("skippedStages") or []
            out.append(f"     {f['from']}→{f['to']}" + (f"（跳过 {','.join(map(str, skip))}）" if skip else "")
                       + f"  {f['at']}  {f.get('reason') or ''}")

    # 产物齐备度（提醒，不拦）
    kws = st.get("artifacts", {}).get(str(stage)) or DEFAULT_ARTIFACTS.get(stage, [])
    if kws:
        found = [k for k in kws if idx.by_keyword(k)]
        out.append(f"本阶段产物：{len(found)}/{len(kws)} 已找到" +
                   ("" if len(found) == len(kws) else f"（缺：{'、'.join(set(kws) - set(found))}）"))

    if nxt <= 8:
        checks = check_gate(nxt, root, idx, st)
        blocking = [c for c in checks if c["blocking"] and not c["ok"]]
        out.append("")
        out.append(f"进入阶段 {nxt}（{STAGES[nxt]['name']}）的门禁：{len(checks)} 条，阻塞 {len(blocking)} 条")
        for c in checks:
            mark = "✅" if c["ok"] else ("❌" if c["blocking"] else "⚠️ ")
            out.append(f"  {mark} {c['name']}" + (f"  — {c['detail']}" if c["detail"] else ""))
        out.append("")
        if blocking:
            out.append(f"结论：未通过。先解决 {len(blocking)} 条阻塞项。")
            for c in blocking:
                if c["fix"]:
                    out.append(f"  修复：{c['fix']}")
        else:
            out.append(f"结论：可通过 → python bidstate.py advance --to {nxt} --by 你的名字")
    else:
        out.append("")
        out.append("已是最后阶段。交付验收后不再前进。")

    print("\n".join(out))


def cmd_check(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 先跑：python bidstate.py init")
    target = args.to
    if not (2 <= target <= 8):
        raise SystemExit("[E_USAGE] --to 取值 2..8（表示要进入的阶段）")
    idx = Index(root)
    checks = check_gate(target, root, idx, st)
    blocking = [c for c in checks if c["blocking"] and not c["ok"]]

    if args.json:
        print(json.dumps({
            "target": target,
            "currentStage": st["stage"],
            "pass": len(blocking) == 0,
            "blockingCount": len(blocking),
            "checks": checks,
        }, ensure_ascii=False, indent=2))
    else:
        print(f"进入阶段 {target}（{STAGES[target]['name']}）门禁：")
        for c in checks:
            mark = "✅" if c["ok"] else ("❌" if c["blocking"] else "⚠️ ")
            print(f"  {mark} [{'阻塞' if c['blocking'] else '提醒'}] {c['name']}" +
                  (f"  — {c['detail']}" if c["detail"] else ""))
        print("")
        print(f"结论：{'通过' if not blocking else f'未通过（{len(blocking)} 项阻塞）'}")
        if blocking:
            for c in blocking:
                if c["fix"]:
                    print(f"  修复：{c['fix']}")
    sys.exit(0 if not blocking else 2)


def _cmd_advance(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 先跑：python bidstate.py init")
    target = args.to
    cur = st["stage"]
    if not (1 <= target <= 8):
        raise SystemExit("[E_USAGE] --to 取值 1..8")
    if target == cur:
        print(f"已在阶段 {cur}，无需前进。")
        return
    if target < cur:
        raise SystemExit(f"[E_USAGE] 不能前进到 {target}（当前 {cur}）。回退用：revert --to {target} --reason ...")

    idx = Index(root)
    checks = check_gate(target, root, idx, st)
    blocking = [c for c in checks if c["blocking"] and not c["ok"]]

    if blocking and not args.force:
        print(f"❌ 门禁未过，拒绝进入阶段 {target}：")
        for c in blocking:
            print(f"  ❌ {c['name']}" + (f"  — {c['detail']}" if c["detail"] else ""))
            if c["fix"]:
                print(f"     修复：{c['fix']}")
        print("\n如确需跳过，加 --force --note \"理由\"（会永久记录并在 status 中标红）。")
        sys.exit(2)

    skipping = target > cur + 1
    if skipping and not args.force:
        print(f"❌ 只能逐阶段前进（当前 {cur} → 最多 {cur + 1}）。跳步需 --force --note \"理由\"。")
        sys.exit(2)

    forced = args.force and (bool(blocking) or skipping)
    if forced:
        reason = (args.note or "").strip()
        if not reason:
            raise SystemExit("[E_USAGE] --force 必须配 --note 说明理由。")
        st.setdefault("forced", []).append({
            "from": cur, "to": target, "at": now_iso(),
            "by": args.by or os.environ.get("USER", "?"), "reason": reason,
            "skippedStages": list(range(cur + 1, target)) if skipping else [],
            "failedChecks": [c["name"] for c in blocking],
        })

    st["stage"] = target
    st["history"].append({
        "stage": target, "at": now_iso(),
        "by": args.by or os.environ.get("USER", "?"),
        "note": args.note or "",
        "forced": forced,
    })
    save_state(root, st)
    print(f"✅ 已进入阶段 {target}：{STAGES[target]['name']}")
    print(f"   本阶段应产出：{STAGES[target]['out']}")
    if forced:
        bits = []
        if skipping:
            bits.append(f"跳过阶段 {', '.join(map(str, range(cur + 1, target)))}")
        if blocking:
            bits.append(f"{len(blocking)} 项门禁未过")
        print(f"   ⚠️ 强制前进已留痕：{'；'.join(bits)}。status 会一直显示。")
    if cur < 7:
        # 会话分割提示（F1/F9）：脚本级确定性通道，不靠模型记忆（Kimi K3 实证「铁律一句话」不触发）。
        # 阶段 7→8 例外不提示（复验与交付衔接紧密，见 references/14 第八节）。
        print(f"   💡 阶段 {cur} 已完成：建议新开任务会话进入下一阶段。")
        print("   新会话开场话术：「读《00_项目入口.md》→ python3 scripts/bidstate.py status → 按当前阶段续跑」")


def _cmd_record(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 先跑：python bidstate.py init")
    val = args.value
    low = val.strip().lower()
    if low in ("true", "yes", "y", "1"):
        val_parsed = True
    elif low in ("false", "no", "n", "0"):
        val_parsed = False
    elif re.fullmatch(r"-?\d+", val.strip()):
        val_parsed = int(val.strip())
    else:
        val_parsed = val

    st.setdefault("facts", {})[args.key] = {
        "value": val_parsed,
        "by": args.by or os.environ.get("USER", "?"),
        "at": now_iso(),
        "evidence": args.evidence or "",
        "stage": st["stage"],
        "stale": False,
    }
    save_state(root, st)
    print(f"✅ 已记录 {args.key} = {val_parsed!r}（阶段 {st['stage']}，{st['facts'][args.key]['by']}）")
    if args.evidence:
        print(f"   依据：{args.evidence}")


def detect_dirs(root: Path):
    """探测项目布局：册目录 / 上传包 / 工作稿 / 存档。"""
    vols, upload, work, archive = [], None, None, None
    try:
        entries = sorted(root.iterdir())
    except OSError:
        return vols, upload, work, archive
    for p in entries:
        if not p.is_dir() or p.name.startswith("."):
            continue
        n = p.name
        if re.match(r"^\d+_第.{1,3}册", n) or re.match(r"^\d+_第[一二三四五六]册", n):
            vols.append(n)
        elif "最终成果" in n or "上传" in n:
            upload = n
        elif "工作稿" in n or "生成脚本" in n:
            work = n
        elif "存档" in n:
            archive = n
    return vols, upload, work, archive


def cmd_brief(args, root):
    """生成项目入口（Markdown）。内容来自 .state 与目录探测，所以永不过期。"""
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 先跑：python bidstate.py init")
    idx = Index(root)
    stage = st["stage"]
    meta = STAGES[stage]
    proj = st.get("project", {})
    dl_text, expired = deadline_brief(st)
    vols, upload, work, archive = detect_dirs(root)

    nxt = stage + 1
    checks, blocking = [], []
    if nxt <= 8:
        checks = check_gate(nxt, root, idx, st)
        blocking = [c for c in checks if c["blocking"] and not c["ok"]]

    L = []
    L.append(f"# 项目入口 · {proj.get('name') or '(未命名)'}")
    L.append("")
    L.append(f"> 本文件由 `bidstate.py brief --write` 生成（{now_iso()[:19].replace('T', ' ')}），"
             "**不要手改**——手改的部分下次生成会被覆盖。要改状态请用 `record` / `advance` / `deadline`。")
    L.append("> 新会话读这一份即可接上，不必重新交代项目背景。")
    L.append("")
    L.append("## 一、当前状态")
    L.append("")
    L.append("| 项 | 值 |")
    L.append("|---|---|")
    L.append(f"| 项目 | {proj.get('name') or '—'} |")
    L.append(f"| 编号 | {proj.get('code') or '—'} |")
    dl_raw = (proj.get("deadline") or {}).get("date")
    if dl_raw:
        _dt = parse_dt(dl_raw)
        _dd = (_dt.date() - datetime.now(TZ).date()).days
        _stamp = _dt.strftime("%Y-%m-%d %H:%M") if (_dt.hour or _dt.minute) else _dt.strftime("%Y-%m-%d")
        dl_line = f"{_stamp}（剩余 {_dd} 天）" if _dd > 0 else (
            f"{_stamp}（就是今天）" if _dd == 0 else f"{_stamp}（**已过 {-_dd} 天**）")
    else:
        dl_line = "未设置"
    L.append(f"| 投标截止 | {dl_line} |")
    L.append(f"| 当前阶段 | **{stage}/8 {meta['name']}** |")
    L.append(f"| 本阶段应产出 | {meta['out']} |")
    if nxt <= 8:
        L.append(f"| 进入阶段 {nxt} | {'✅ 可通过' if not blocking else f'❌ 阻塞 {len(blocking)} 项'} |")
    else:
        L.append("| 交付 | 已是最后阶段，验收后结束 |")
    stale = [k for k, v in st.get("facts", {}).items() if v.get("stale")]
    if stale:
        L.append(f"| ⚠️ 失效裁定 | {', '.join(stale)}（回退导致，需重新确认） |")
    L.append("")

    if blocking:
        L.append("### 待解决（阻塞前进）")
        L.append("")
        for c in blocking:
            L.append(f"- **{c['name']}** — {c['detail']}")
            if c["fix"]:
                L.append(f"  - 修复：`{c['fix']}`")
        L.append("")

    L.append("## 二、目录地图")
    L.append("")
    L.append("| 目录 | 是什么 | 能不能改 |")
    L.append("|---|---|---|")
    if vols:
        L.append(f"| `{vols[0]}` 等 {len(vols)} 个册目录 | 交付件正本 | ✅ 交付件，改走脚本 |")
    if upload:
        L.append(f"| `{upload}` | 最终上传包（按制作工具附件编号） | ⚠️ 由册重新生成，不手改 |")
    if work:
        L.append(f"| `{work}` | 生成/复验脚本、备份、内容基线 | ✅ 工作区，但**不是交付件** |")
    if archive:
        L.append(f"| `{archive}` | 历史版本 | ❌ **一律不改**（改了没法回溯） |")
    L.append("| `.state/` | 状态机（阶段、裁定、留痕） | 由 `bidstate.py` 写，不手改 |")
    L.append("| `project-profile.yaml` | 项目参数（日期、限价、版式、提交模式） | ✅ 唯一配置源 |")
    L.append("")

    L.append("## 三、常用命令（skill 的 `scripts/` 下）")
    L.append("")
    L.append("```bash")
    L.append("python scripts/bidstate.py status              # 我在哪、下一步要过什么")
    L.append("python scripts/bidstate.py check --to 8        # 只看门禁，不迁移")
    L.append("python scripts/verify.py --root .              # 交付前复验（13 条）")
    L.append("python scripts/docx_ops.py --root . date --old 2026-11-17 --new 2026-12-15   # 改日期")
    L.append("```")
    L.append("")
    L.append("> 若项目内没有 `scripts/`，用 skill 仓库里的那份："
             "`python <skill>/scripts/bidstate.py --root <项目> status`")
    L.append("")

    L.append("## 四、开始干活前先记住四条")
    L.append("")
    L.append("1. **docx 只能有一个写方**：脚本改或人改，不能同时。人在 Word 里改过 → 走 `09` 的回抽六步。")
    L.append("2. **改完必更新内容基线**：基线是「允许多出、不许少」，主动改文字会让旧文本"
             "「消失」被误判为丢失（`05` 第六节第①类），更新基线而不是排查。")
    L.append("3. **状态不靠记忆**：`status` 说什么就是什么；闸门没过不得 `advance`。")
    L.append("4. **别动备份与存档**：`00_存档`、`备份_*`、`*改前*` 是当时的记录。")
    L.append("")

    if st.get("forced"):
        L.append("## ⚠️ 强制跳步记录")
        L.append("")
        for f in st["forced"]:
            skip = f.get("skippedStages") or []
            L.append(f"- {f['from']}→{f['to']}" + (f"（跳过 {skip}）" if skip else "")
                     + f" {f['at']}：{f.get('reason')}")
        L.append("")

    text = "\n".join(L) + "\n"
    if args.write:
        out = root / "00_项目入口.md"
        out.write_text(text, encoding="utf-8")
        print(f"✅ 已写入：{out}")
        print(f"   阶段 {stage}/8 {meta['name']}｜{dl_text or '未设置截止日'}"
              + (f"｜阻塞 {len(blocking)} 项" if blocking else ""))
    else:
        print(text)
    return 0


def cmd_deadline(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE] 先跑：python bidstate.py init")
    proj = st.setdefault("project", {})
    if not args.set:
        dl = proj.get("deadline")
        if not dl:
            print("未设置投标截止日期。")
            print("  设置：bidstate.py deadline --set 2026-12-15T09:00:00 --basis \"公告链接/函件号\"")
            return
        txt, _ = deadline_brief(st)
        print(f"投标截止：{dl['date']}")
        print(f"  {txt}")
        print(f"  记录：{dl.get('by')} {dl.get('at')}")
        if dl.get("basis"):
            print(f"  依据：{dl['basis']}")
        if dl.get("previous"):
            print(f"  原值：{dl['previous']}")
        if not dl.get("basis"):
            print("  ⚠️ 变更依据为空——若来自招标公告/澄清函，请补上（本 skill 不允许静默改期）")
        return

    dt = parse_dt(args.set)          # 先校验
    prev = (proj.get("deadline") or {}).get("date")

    # 日期没变、只是补依据：不动 previous，只补 basis（常见于「先设日期、后补依据」）
    if prev == args.set and args.basis:
        dl = proj["deadline"]
        dl["basis"] = args.basis
        dl["basisAt"] = now_iso()
        dl["basisBy"] = args.by or os.environ.get("USER", "?")
        save_state(root, st)
        print(f"✅ 已补录变更依据（日期未变）：{args.set}")
        print(f"   依据：{args.basis}")
        return

    proj["deadline"] = {
        "date": args.set, "by": args.by or os.environ.get("USER", "?"),
        "at": now_iso(), "basis": args.basis or "", "previous": prev,
    }
    st["history"].append({
        "stage": st["stage"], "at": now_iso(), "by": proj["deadline"]["by"],
        "note": f"投标截止 {prev or '—'} → {args.set}" + (f"（依据：{args.basis}）" if args.basis else ""),
    })
    save_state(root, st)
    txt, _ = deadline_brief(st)
    print(f"✅ 投标截止已更新：{prev or '—'} → {args.set}")
    print(f"   {txt}")
    if not args.basis:
        print("   ⚠️ 未填 --basis。改期必须有依据，否则下次续跑会被问同一句话。")


def _cmd_revert(args, root):
    st = load_state(root)
    if not st:
        raise SystemExit("[E_NO_STATE]")
    target = args.to
    cur = st["stage"]
    if target >= cur:
        raise SystemExit(f"[E_USAGE] revert 只能回退（当前 {cur}，目标 {target}）。")
    invalidated = []
    for k, v in st.get("facts", {}).items():
        # >= ：裁定属于"被重做的那一阶段"时也要失效（如回退到 4，框架确认须重签）
        if v.get("stage", 0) >= target and not v.get("stale"):
            v["stale"] = True
            invalidated.append(k)
    st["stage"] = target
    st["history"].append({
        "stage": target, "at": now_iso(),
        "by": args.by or os.environ.get("USER", "?"),
        "note": f"回退：{args.reason}", "revert": True,
    })
    save_state(root, st)
    print(f"↩️  已回退到阶段 {target}：{STAGES[target]['name']}")
    print(f"   理由：{args.reason}")
    print("   产物未删除。")
    if invalidated:
        print(f"   ⚠️ 以下裁定已标为 stale，需重新确认：{', '.join(invalidated)}")


def _cmd_doctor(args, root):
    st = load_state(root)
    if not st:
        print("[E_NO_STATE] 没有状态文件。")
        sys.exit(3)
    issues, hints = [], []
    if st.get("schema") != SCHEMA:
        issues.append(f"schema 不匹配：{st.get('schema')} != {SCHEMA}")
    stage = st.get("stage")
    if stage not in STAGES:
        issues.append(f"stage 非法：{stage}")
    hist = st.get("history", [])
    if not hist:
        issues.append("history 为空")
    else:
        stages = [h["stage"] for h in hist]
        if stages[-1] != stage:
            issues.append(f"history 末条({stages[-1]}) 与 stage({stage}) 不一致")
    p = state_path(root)
    print(f"状态文件：{p}（存在，{p.stat().st_size} 字节）")
    print(f"阶段：{stage}  历史记录：{len(hist)} 条  裁定：{len(st.get('facts', {}))} 条")

    stale = [k for k, v in st.get("facts", {}).items() if v.get("stale")]
    if stale:
        hints.append(f"失效裁定需重确认：{', '.join(stale)}")
    idx = Index(root)
    kws = DEFAULT_ARTIFACTS.get(stage, [])
    missing = [k for k in kws if not idx.by_keyword(k)]
    if missing:
        hints.append(f"阶段 {stage} 常规产物缺失：{'、'.join(missing)}")

    if issues:
        print("\n❌ 异常：")
        for i in issues:
            print(f"  - {i}")
    else:
        print("\n✅ 状态结构正常")
    if hints:
        print("\n提示：")
        for h in hints:
            print(f"  - {h}")
    if st.get("forced"):
        print(f"\n⚠️  强制跳步 {len(st['forced'])} 条（这些阶段的门禁是被绕过的）")
        for f in st["forced"]:
            print(f"  - {f['from']}→{f['to']} {f['at']} {f.get('reason')}")
    sys.exit(3 if issues else 0)


# ── CLI ───────────────────────────────────────────────────────────────────
def skill_version():
    """从 SKILL.md frontmatter 读版本号（项目技能版本锁定的依据）。"""
    p = Path(__file__).resolve().parent.parent / "SKILL.md"
    try:
        text = p.read_text(encoding="utf-8")
    except OSError:
        return None
    m = re.match(r"^---\n(.*?)\n---", text, re.S)
    if not m:
        return None
    for line in m.group(1).splitlines():
        if line.startswith("version:"):
            return line.split(":", 1)[1].strip()
    return None


def _lockwrap(fn):
    """写命令统一加状态锁：load→变更→save 全程互斥（多 agent 并行场景）。"""
    def wrapped(args, root):
        with state_lock(root):
            return fn(args, root)
    return wrapped


cmd_init = _lockwrap(_cmd_init)
cmd_advance = _lockwrap(_cmd_advance)
cmd_record = _lockwrap(_cmd_record)
cmd_revert = _lockwrap(_cmd_revert)
cmd_doctor = _lockwrap(_cmd_doctor)


def main(argv=None):
    ap = argparse.ArgumentParser(prog="bidstate", description="标书编制状态机与阶段闸门")
    ap.add_argument("--root", default=".", help="项目根目录（默认当前目录）")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p = sub.add_parser("init", help="初始化状态文件")
    p.add_argument("--name", default="")
    p.add_argument("--code", default="")
    p.add_argument("--by", default="")
    p.add_argument("--stage", type=int, default=1, choices=range(1, 9),
                   help="接管既有项目时指定当前实际阶段（默认 1）")
    p.add_argument("--deadline", default="", help="投标截止时间，如 2026-12-15T09:00:00")
    p.add_argument("--scaffold", action="store_true", help="同时建标准目录（招标文件/工作底稿/工作稿/存档）")
    p.add_argument("--force", action="store_true")
    p.set_defaults(func=cmd_init)

    p = sub.add_parser("status", help="查看当前阶段与门禁")
    p.set_defaults(func=cmd_status)

    p = sub.add_parser("check", help="只跑门禁，不做迁移")
    p.add_argument("--to", type=int, required=True)
    p.add_argument("--json", action="store_true")
    p.set_defaults(func=cmd_check)

    p = sub.add_parser("advance", help="通过门禁后前进到下一阶段")
    p.add_argument("--to", type=int, required=True)
    p.add_argument("--by", default="")
    p.add_argument("--note", default="")
    p.add_argument("--force", action="store_true")
    p.set_defaults(func=cmd_advance)

    p = sub.add_parser("record", help="记录裁定/回签留痕")
    p.add_argument("--key", required=True)
    p.add_argument("--value", required=True)
    p.add_argument("--by", default="")
    p.add_argument("--evidence", default="")
    p.set_defaults(func=cmd_record)

    p = sub.add_parser("brief", help="生成项目入口（新会话用它接上）")
    p.add_argument("--write", action="store_true", help="写入 00_项目入口.md")
    p.set_defaults(func=cmd_brief)

    p = sub.add_parser("deadline", help="查看/更新投标截止日期（带变更留痕）")
    p.add_argument("--set", default="", help="新截止时间；不填则只查看")
    p.add_argument("--basis", default="", help="变更依据：公告链接或澄清函编号")
    p.add_argument("--by", default="")
    p.set_defaults(func=cmd_deadline)

    p = sub.add_parser("revert", help="回退阶段（保留产物，裁定标 stale）")
    p.add_argument("--to", type=int, required=True)
    p.add_argument("--reason", required=True)
    p.add_argument("--by", default="")
    p.set_defaults(func=cmd_revert)

    p = sub.add_parser("doctor", help="诊断状态文件")
    p.set_defaults(func=cmd_doctor)

    args = ap.parse_args(argv)
    root = Path(args.root).expanduser().resolve()
    if not root.is_dir():
        # init --scaffold 允许目标目录尚不存在（新项目就是这个场景）
        if args.cmd == "init" and getattr(args, "scaffold", False):
            root.mkdir(parents=True, exist_ok=True)
        else:
            raise SystemExit(f"[E_USAGE] 目录不存在：{root}")
    return args.func(args, root) or 0


if __name__ == "__main__":
    sys.exit(main())
