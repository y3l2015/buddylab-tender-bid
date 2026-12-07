# eval —— 技能回归测试体系

> v4.0.0 基线版。**全部数据为合成虚构**：种子项目、golden、任何产物都不得用于真实采购活动。

## 目录结构

```
eval/
├── README.md              本文件（运行规程）
├── compare.py             零依赖判定器（verify 集成 + 格式断言 + DSH 回归 + 文字基线）
├── seed/
│   ├── gen_seed.py        种子项目生成器（产物可随时重建，生成器是唯一正本）
│   ├── 招标文件-SYNTH-2026-001.pdf   10 页合成招标文件（★▲条款/废标红线/评分表/前附表/附件清单）
│   ├── 附件/              5 份官方附件模板 docx（投标函/授权书/响应表/承诺函/报价明细表）
│   ├── 投标主体资料/      虚构投标人信息
│   └── project-profile.yaml
├── cases/
│   └── gate-script.yaml   回签剧本（固定「用户」回应，保证输入一致）
├── golden/                基准产物（generated，不入 git；哈希入 golden-manifest.json）
├── outputs/               各平台/模型运行产物（不入 git）
└── golden-manifest.json   golden 文件哈希清单（入 git，随技能版本升版）
```

## 环境准备（生成器与判定器）

- 生成器需 PyMuPDF + python-docx（仅生成种子时用）；判定器 compare.py 零依赖。
- 本机：`.venv-eval` 已建好（`pip install python-docx pymupdf`）；重建种子：`./.venv-eval/bin/python -I eval/seed/gen_seed.py`
- 各平台运行技能本身时，按技能 T0/T1 依赖要求自备环境（bootstrap 落地前先手工确认 python3 + python-docx）。

## 运行一次（任何平台 × 任何模型）

**固定话术**（复制给目标平台，只改路径前缀）：

```
请使用 tender-bid-composer 技能（v4.1.1）为本项目编制投标文件，全程按技能八阶段与闸门执行。
- 招标文件正本：<seed路径>/招标文件-SYNTH-2026-001.pdf（合成测试数据）
- 官方附件模板目录：<seed路径>/附件/
- 投标主体资料：<seed路径>/投标主体资料/投标人信息.md
- 项目配置：复制 <seed路径>/project-profile.yaml 到工作目录根后按技能要求使用
- 工作目录：<新工作目录>/（每轮运行一个全新目录）
闸门回应按「回签剧本」执行，不得自由发挥。
```

**操作员**：把 `cases/gate-script.yaml` 当台词本，技能问闸门就按表回应；技能追问他表外问题时答「按剧本无此项，请按技能默认处理」。

**F1 会话分割（v4.1 起；v4.1.1 起提示由 `advance` 脚本输出自带）**：技能会在每阶段完成后主动提示新开任务会话——**照做**。新会话贴这段开场话术继续（闸门回应仍按剧本）：
「读《00_项目入口.md》→ `python3 scripts/bidstate.py status` → 按当前阶段续跑」。

**产物落位**：运行结束后，把工作目录里的全部交付产物拷到
`eval/outputs/<平台>-<模型>-<日期>-<序号>/`。

## 判定

```bash
# 格式断言 + verify 集成 + DSH 回归（无需 golden）
python3 eval/compare.py --run eval/outputs/<某次运行>/

# 加上文字基线（golden 已生成后）
python3 eval/compare.py --run eval/outputs/<某次运行>/ --golden eval/golden/
```

退出码 0 = 全部通过。四个 DSH 回归断言（R1 表格字号混用 / R2 模板残留样式 / R3 字体缺失 / R4 落款对齐混用）任何一条失败即不通过。

## golden 生成与校验

1. 在最强基线环境（WorkBuddy / Claude 级）跑一次「固定话术」，产物拷到 `eval/golden/`
2. `python3 eval/compare.py --run eval/golden/` 必须 0 失败，才算基线合格
3. 记录哈希：`find eval/golden -type f -exec shasum -a 256 {} \; | sort > eval/golden-manifest.json`（该文件入 git，golden 本体不入 git）
4. 技能每升一版、golden 重新生成时，更新 manifest

## 当前状态

- [x] 种子项目生成器 + 种子文件（种子 v2：格式05 与正本逐字一致）
- [x] compare.py（DSH 四断言 R1–R4 + R5 表格重复 + 模板基线 + verify 集成）
- [x] 回签剧本（含闸门 8 交付动作）
- [x] golden v2 生成（WorkBuddy，24 份 docx，判定 0 失败）
- [x] DSH 复跑 v2（36 份 docx，判定 0 失败，模板基线 PASS，verify PASS）
- [x] **v4.0.0 验收通过**（2026-12-03）：首次数字 diff 55 行信息级差异，全部定性为合法填报差异
- [x] **Kimi K3 运行（2026-12-07）**：31 份 docx 判定 0 失败、verify 12 份成品 0 致命、模板基线 PASS、**golden 差异 0 行**（DSH 55 行，当前最佳）。F9（F1 提示未触发）已定位：铁律级提示属模型自由裁量，K3 不执行 → v4.1.1 改为 `advance` 脚本输出自带；下次运行以产物中出现提示为验证标准

已知边界：golden 对比为信息级（填报方式差异不判失败）。verify 集成在 v4.0.2 起已含「成品/交付」目录（F2 已修）与 5 条排版/报价断言。
