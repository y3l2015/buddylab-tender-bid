# 参与贡献（CONTRIBUTING）

欢迎反馈与改进。本仓库是「单一正本」，所有改动从这里流向各平台导出包。

## 反馈（最省事、最欢迎）

- **使用问题/技能行为异常**：提 Issue，附上平台、模型、技能版本（`python3 scripts/bidstate.py status` 有显示）、现象与产物截图。
- **踩坑案例**：真实投标中遇到的格式/流程坑，按「现象 → 根因 → 处置 → 复验方式」四段写进 Issue；采纳后进 `references/04-踩坑库.md`。
- **eval 实测成绩**：任意平台跑完 `eval/README.md` 固定话术后，把 compare.py 输出贴进 Issue，我们归档进验收矩阵。

## 改代码（PR 要求）

1. **先看设计文档**：[docs/跨平台跨模型适配设计方案.md](docs/跨平台跨模型适配设计方案.md) 记录了已确认的设计决定（WPS 主口径、三层模式、脚本确定性通道等）。违背已确认决定的大改先开 Issue 讨论。
2. **全量回归必绿**（本地即可跑，全部零依赖）：
   ```bash
   python3 scripts/test_bidstate.py        # 19 组
   python3 scripts/test_verify.py          # 8 组
   python3 scripts/test_audit_sensitive.py # 6 组
   python3 -m py_compile scripts/*.py
   python3 scripts/audit_sensitive.py --json   # 仓库本体脱敏审计
   ```
   改 `eval/compare.py` 或种子生成器时，重建种子并重跑一次完整 eval（见 `eval/README.md`）。
3. **技能行为变更的配套**：SKILL.md 升版本号＋变更记录行；`SKILL.min.md` 同步；涉及闸门/状态的改 `scripts/test_bidstate.py` 加断言；`references/` 相应更新。
4. **绝不提交**：真实项目数据（`project-profile.yaml`、招标文件、投标主体资料、成品 docx/pdf）、`eval/golden/` 与 `eval/outputs/`（已入 .gitignore，基线哈希见 `eval/golden-manifest.json`）、venv/缓存。

## 版本规则

主版本（流程重设计）· 次版本（功能）· 修订号（修复）。历史见 [CHANGELOG.md](CHANGELOG.md)。
