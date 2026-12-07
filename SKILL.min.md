# tender-bid-composer 精简版（SKILL.min，弱模型 / C 模式入口）

> 本文件 <8KB，是 C 模式（flash/lite 级模型）与上下文紧张场景的唯一入口：
> **只读本文件**，按「资源指针」按需读其余材料，不要全量加载 SKILL.md。
> 完整规则见 SKILL.md（A/B 模式读全）。

## 0. 触发确认

编制政府采购投标文件（标书）任务：解读招标文件、生成空白框架文件、填报响应表与方案、保持版式、回填页码目录、资格性材料核查、交付前复验。触发词：编制标书、投标文件编制、招标文件解读、空白框架、响应表填写、标书排版、标书复验。

## 1. 前置三件（缺任一件先列清单向用户索取，不得补位）

1. 招标文件**正本**（docx/doc/PDF 均可，PDF 为正本时按「PDF 正本规则」处理）
2. 官方附件模板目录（第七章「投标文件组成」列出的全部格式文件，一份不能少）
3. 投标主体资料（营业执照、法人信息等，用户提供，**不得臆造**）

## 2. 开工第一步（必做，顺序不可换）

```bash
python3 scripts/envcheck.py --root <项目根> --model <当前模型名>   # 环境体检+模式建议，报告落盘 .state
python3 scripts/bootstrap.py --root <项目根>                        # 建 venv 装锁定依赖（缺依赖时）
python3 scripts/bidstate.py init --name <项目名> --code <编号> --scaffold
python3 scripts/bidstate.py status                                   # 每次续跑先跑它
```

## 3. 八阶段极简表（每阶段过闸才前进；每阶段完成后提示用户新开会话）

| # | 阶段 | 核心动作 | 闸门 |
|---|---|---|---|
| 1 | 解析 | 从正本抽 ★▲条款/废标红线/评分结构/技术要求/上传单元，出解析表（每行带原文摘录+来源定位） | 用户逐行回签 |
| 2 | 需求确认 | 出《需求确认单》；提交模式与排版口径由用户回签 | 回签后才动笔 |
| 3 | 疑问澄清 | 矛盾/缺失条款列清单 | 用户确认发出 |
| 4 | 大纲＋空白框架 | 以官方模板为蓝本**新建**空白框架：文字/表格结构逐字照抄，待填位留 `【待填】` | 用户确认框架；双基线差异=0 |
| 5 | 框架填报 | **只在框架上填报**（框架=唯一底稿），逐条对照采购需求 | 逐条对账完成 |
| 6 | 版式保持 | 核对填报过程版式未被破坏，新增内容沿用框架样式 | 格式复验异常 0 |
| 7 | 复验 | 内容基线零丢失→下划线→版心→语言扫描→页码目录 | 全绿 |
| 8 | 交付 | 交付说明+装订对照表+打印装订封装清单+存档四件事 | 用户验收 |

> 续跑开场话术：读《00_项目入口.md》→ `python3 scripts/bidstate.py status` → 按当前阶段续跑。

## 4. 五条命脉铁律（其余规则按需读 SKILL.md）

1. **只改格式、绝不动文字**：框架=官方模板逐字照抄；任何含可见文字的 run 一律不碰；改动后跑内容零丢失校验。
2. **下划线保留**：严禁跨 run 合并文字（下划线挂在 run 上，合并即丢线）。
3. **表格三件套**：`tblW`(dxa)＋`tblLayout=fixed`＋逐格 `tcW`，缺一列宽会塌缩；插图限宽+限高。
4. **不推测**：写进标书的每句话能指回招标文件原文；找不到出处先问用户。
5. **交付件无内部语言**：不得有「待填」「本册」等残留；待补字段统一 `【待填：xxx】`；交付前跑 `scripts/verify.py --root .` 且致命 0。

## 5. C 模式专属约束（flash/lite 级）

- **禁止写任何排版/渲染脚本**；版式只由 `scripts/docx_render.py --profile <选定profile>` 承担。
- 排版参数零裁量：`assets/layout-profile.default.yaml`（国标版心/五级编号）或 `assets/layout-profile.common.yaml`（常规版心/七级编号），阶段 2 由用户选定，写进 project-profile.yaml 的 `layout.profile`。
- 只做三件事：填【待填】位、写方案文案、跑验证命令。发现版式问题 → 报告用户，不自行重排。
- 每阶段完成后主动提示新开会话（铁律 11）；提示文本由 `bidstate.py advance` 输出自带，照转达即可（阶段 7→8 例外不提示）。

## 6. 资源指针（按需读，每份一次）

| 需要 | 读 |
|---|---|
| 阶段 1/2/4 流程细节 | references/01-流程与产出物.md |
| 解析表列定义/回签 | references/02-招标文件解析与废标红线.md 第七节 |
| 排版铁律细节 | references/03-OOXML排版铁律.md 第九节 |
| 诡异 bug | references/04-踩坑库.md（先查再修） |
| 复验口径 | references/05-内容保护与复验.md 第十一节 |
| 落款口径 | references/06-落款与签章口径.md |
| 大纲与框架 | references/10-大纲与篇幅规划.md 第七节 |
| 外部信息溯源 | references/11-溯源与参考资料说明.md |
| 业绩/佐证材料 | references/12-佐证材料与业绩填报口径.md |
| 资格件核查 | references/13-资格性材料齐备与有效期核查.md |
| 状态机与闸门 | references/14-状态机与闸门.md |
| 出片（WPS 主口径） | references/17-WPS兼容与出片.md |
| 纯对话驱动（无脚本环境） | references/08-即用提示词.md |

## 7. 命令速查

```bash
python3 scripts/bidstate.py status|check --to N|advance --to N --by 名字|record --key k --value v --by 名字|brief --write|doctor
python3 scripts/docx_render.py --root <dir> --mode all --profile assets/layout-profile.<default|common>.yaml [--dry-run]
python3 scripts/verify.py --root . [--json]
python3 scripts/docx_ops.py scan|date|replace ...
python3 scripts/audit_sensitive.py          # 外发前脱敏审计
```
