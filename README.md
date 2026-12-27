# TradeFlow

**v0.1.0 — Initial Public Release**

An open-source Agent Skill for bulk trade and freight operations.
面向大宗商品贸易、煤炭贸易与公路运输企业的业务助理：运输清单整理、运费结算对账、合同初稿要素提取。

> TradeFlow 不是某一行业专用的提示词合集，而是一套可配置的贸易业务自动化能力包；
> 煤炭运输是第一个落地场景，规则、模板与费率均可按企业实际配置。

## 解决什么问题

大宗商品贸易与公路运输业务里，大量时间花在重复整理和对账上：零散运输记录要逐车核对车牌、日期、装卸地、数量和运费；月底要按合同费率算应付、核对已付与已开票；合同初稿要来回誊抄甲乙方和要素。手工核对容易漏车、错算金额，事后又难以追溯。

TradeFlow 把这些环节拆成「大模型理解语言、提取要素」和「确定性脚本读取、清洗、去重、计算、填模板」两部分：

- 运输清单：读取多 sheet、多表头的 Excel，自动映射字段，校验缺失、重复、异常数量、数量×单价与运费是否相符、跨文件记录是否冲突，输出正式清单和异常报告；台账同时有「对外单价」与「运费单价（内部付司机）」时分别识别为 `external_unit_price` 与 `unit_price`，里程、进厂数量均可直读；
- 运费结算：按合同费率计算应付，已付/已开票金额缺失时保持待核对状态，不按 0 处理，输出结算单和差异报告；
- 合同初稿：从要素 JSON 提取合同要素，填充 Word 模板，待确认条款单独标记；由口述到要素的抽取由代理完成，尚未在仓库内验证。

脚本保留原始数据、清洗中间数据和正式输出三层留痕，每笔汇总都能回溯到原始记录；关键字段不全时不生成正式文件，缺失值不编造、不当作 0。

## 能力与优先级

| 优先级 | 模块 | 状态 | 说明 |
| --- | --- | --- | --- |
| P0 | 运输清单助手 | 已实现 | 读取记录、字段映射、缺失/重复/异常/金额校验、导出清单与异常报告；识别对外单价与内部运费单价、里程、进厂数量 |
| P1 | 运输结算助手 | 已实现 | 合同费率匹配、应付计算、已付/已开票核对、差异报告 |
| P2 | 合同初稿助手 | 模板填充已实现；口述→要素抽取未验证 | 要素 JSON 必填校验、Word 模板填充、待确认条款标记 |
| P3 | 合作方核查 | 未实现（规划中） | 仅占位；无脚本、无数据源，规划方向为主体公开风险线索整理（需合规评估） |
| P4 | 发票材料助手 | 未实现（规划中） | 仅规划材料清单与缺失项提示；不含复印、递交、额度测算、审批跟进，不代替税务申报 |

## 设计原则

- **职责分离**：大模型负责理解语言与提取要素；确定性 Python 脚本负责读取、清洗、去重、计算、填模板。
- **可追溯**：原始数据、清洗中间数据、正式输出分层留存，每笔汇总可回溯到原始记录。
- **不编造**：缺失字段停止生成正式文件；无法解析的值保持空值，不按 0 或免费处理。
- **人工审核**：所有正式文件须经人工确认；Skill 不签署、不盖章、不提交税务申请。

## 快速开始

### 环境要求

- Python 3.10 或更高版本（命令行可调用 `python3` / `py -3`）
- 依赖：`openpyxl`、`python-docx`（见 `requirements.txt`），不依赖 pandas
- 操作系统：macOS、Windows 均可运行脚本；路径在下面命令中按实际情况替换

### macOS 安装

```bash
# 克隆仓库（未配置 SSH 时用 https://github.com/xuxiangyi53-sketch/tradeflow.git）
git clone git@github.com:xuxiangyi53-sketch/tradeflow.git
cd tradeflow

# 安装依赖
python3 -m pip install -r requirements.txt

# 首次克隆后生成输出模板（合同模板为运行时加载；两个 XLSX 为结构参考）
python3 scripts/build_templates.py
```

### Windows 安装（PowerShell）

```powershell
git clone https://github.com/xuxiangyi53-sketch/tradeflow.git
cd tradeflow

# 安装依赖；若 py -3 不可用，改用 python -m pip install -r requirements.txt
py -3 -m pip install -r requirements.txt

# 生成输出模板
py -3 scripts/build_templates.py
```

> Windows 下脚本行为与 macOS 一致；命令中 `python3` 对应 `py -3`，输出目录用反斜杠或正斜杠均可。

### 跑通演示流程

macOS：

```bash
# 生成虚构脱敏 fixtures
python3 tests/fixtures/build_fixtures.py

# 运输清单
python3 scripts/generate_manifest.py \
  --input tests/fixtures/raw_records.xlsx --outdir output/demo

# 结算对账
python3 scripts/generate_settlement.py \
  --records tests/fixtures/raw_records.xlsx \
  --rates tests/fixtures/rates.json \
  --statement tests/fixtures/statement.json --outdir output/demo

# 合同初稿
python3 scripts/generate_contract.py \
  --brief tests/fixtures/contract_brief.json \
  --template templates/contract.docx --outdir output/demo
```

Windows 把上面的 `python3` 换成 `py -3`，换行符 `\` 换成 PowerShell 的反引号 `` ` ``，或写成单行命令即可。

### 用自己的业务文件运行

**1. 运输清单整理与校验**

```bash
python3 scripts/generate_manifest.py \
  --input 你的运输清单.xlsx \
  --other 原始台账.xlsx \
  --period-start 2026-11-01 --period-end 2026-11-30 \
  --outdir output/11月清单
```

- `--other`：可选，第二份记录文件，用于跨文件数量冲突核对；
- `--period-start / --period-end`：可选，结算周期起止（ISO 日期，含端点）；
- 输出：正式运输清单、异常核对报告、原始数据与清洗中间数据的追溯副本。

**2. 运费结算对账**

```bash
python3 scripts/generate_settlement.py \
  --records 你的运输清单.xlsx \
  --rates 费率.json \
  --statement 对账.json \
  --outdir output/11月结算
```

输入 JSON 说明：

- `rates.json`：按合同编号给费率，形如 `{"HT-001": {"commodity": "煤炭", "unit_price": 80}}`；
- `statement.json`：周期与已付/已开票金额，形如 `{"period_start": "2026-11-01", "period_end": "2026-11-30", "paid_amount": 50000, "invoiced_amount": 50000}`；金额缺失时留空，引擎标为待核对，不按 0 处理。

**3. 合同初稿**

```bash
python3 scripts/generate_contract.py \
  --brief 合同要素.json \
  --template templates/contract.docx \
  --outdir output/合同初稿
```

`brief` 为要素 JSON，字段见 `tests/fixtures/contract_brief.json`；模板需使用 `{{占位符}}` 形式。

### 在 Agent 平台内作为 Skill 使用

除命令行直接运行外，遵循 Agent Skills 规范的平台可把整个仓库文件夹放入其 Skills 目录，由代理读取根 `SKILL.md` 完成任务路由、读取 `references/` 业务规则后调用 `scripts/` 脚本。各平台接入差异见 `adapters/`；能否访问本地文件、能否执行脚本取决于客户端能力，不能假设导入 Skill 即获得权限。

### 运行测试

```bash
python3 -m unittest discover -s tests -v
```

## 仓库结构

```
tradeflow/
├── SKILL.md                  # 主入口：路由、原则、流程
├── skills/                   # 子能力说明
│   ├── transport-manifest/
│   ├── freight-settlement/
│   └── contract-drafting/
├── scripts/                  # 确定性处理脚本
├── references/               # 业务规则与字段字典
├── templates/                # 合同初稿 Word 模板；两个 XLSX 为输出结构参考模板（不参与运行时加载）
├── schemas/                  # 输入数据结构
├── adapters/                 # 各平台接入说明
├── docs/                     # 架构与接入文档
└── tests/                    # 虚构 fixtures 与单元测试
```

## 兼容性说明

- **指令兼容**：兼容 Agent Skills 规范的代理可读取 `SKILL.md` 流程。
- **工具兼容**：需代理具备本地文件读写与 Python 脚本执行能力。
- 不同平台的安装与调用方式不同；详见 `adapters/`。
- 各能力的已实现 / 半成品 / 空白边界与代码依据，见 `docs/coverage-boundary.md`。

## 评测口径（MVP 目标）

- 确定性计算结果须与人工核对完全一致；金额计算为硬性指标，不接受整体高分掩盖金额错误。
- 关键字段不完整时不输出正式清单。
- 测试覆盖：正常数据、重复/缺失/异常数量、结算匹配、合同字段、跨月与同车多趟等边界。

## 合规与隐私

仓库内测试数据完全虚构，不含真实企业、个人、车牌或交易信息。
业务使用时须取得企业授权，敏感数据不得上传至未经批准的外部服务。
详见 `references/safety-and-compliance.md`。

## 路线图

- M1 运输清单处理（已完成基础版）
- M2 运输结算与对账（已完成基础版）
- M3a 合同模板填充（已完成：JSON 要素校验、Word 填充、待确认条款标记）
- M3b 口述→合同要素抽取验证（未开始：脱敏口语样本、抽取准确率与失败兜底）
- M4 多平台兼容性测试与适配（本地文件夹模式已验证，上传模式/会话内触发待复测，见 `docs/m4-doubao-compat.md`）
- 核查前置最小闭环（待合规评估：公开线索聚合与风险提示，不作结论性判定；本轮未实现）
- M5 文档完善、真实脱敏数据验证与评测报告

## 许可

[Apache License 2.0](LICENSE)
