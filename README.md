# TradeFlow

**v0.1.0 — Initial Public Release**

An open-source Agent Skill for bulk trade and freight operations.
面向大宗商品贸易、煤炭贸易与公路运输企业的业务助理：运输清单整理、运费结算对账、合同初稿要素提取。

> TradeFlow 不是某一行业专用的提示词合集，而是一套可配置的贸易业务自动化能力包；
> 煤炭运输是第一个落地场景，规则、模板与费率均可按企业实际配置。

## 能力与优先级

| 优先级 | 模块 | 状态 | 说明 |
| --- | --- | --- | --- |
| P0 | 运输清单助手 | 已实现 | 读取记录、字段映射、缺失/重复/异常/金额校验、导出清单与异常报告 |
| P1 | 运输结算助手 | 已实现 | 合同费率匹配、应付计算、已付/已开票核对、差异报告 |
| P2 | 合同初稿助手 | 脚手架 | 要素提取校验、Word 模板填充、待确认条款标记 |
| P3 | 合作方核查 | 规划中 | 主体与公开风险线索整理（需合规数据源） |
| P4 | 发票材料助手 | 规划中 | 材料清单与缺失项提示，不代替税务申报 |

## 设计原则

- **职责分离**：大模型负责理解语言与提取要素；确定性 Python 脚本负责读取、清洗、去重、计算、填模板。
- **可追溯**：原始数据、清洗中间数据、正式输出分层留存，每笔汇总可回溯到原始记录。
- **不编造**：缺失字段停止生成正式文件；无法解析的值保持空值，不按 0 或免费处理。
- **人工审核**：所有正式文件须经人工确认；Skill 不签署、不盖章、不提交税务申请。

## 快速开始

### 1. 安装依赖

```bash
python3 -m pip install -r requirements.txt
```

### 2. 生成演示模板（首次克隆后执行）

```bash
python3 scripts/build_templates.py
```

`templates/contract.docx` 为合同初稿生成时实际加载的 Word 模板；`settlement.xlsx` 与 `transport_manifest.xlsx` 仅作为清单/结算输出结构的参考模板，当前版本运行时不加载。

### 3. 跑通演示流程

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

### 4. 运行测试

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

## 评测口径（MVP 目标）

- 确定性计算结果须与人工核对完全一致；金额计算为硬性指标，不接受整体高分掩盖金额错误。
- 关键字段不完整时不输出正式清单。
- 测试覆盖：正常数据、重复/缺失/异常数量、结算匹配、合同字段、跨月与同车多趟等边界。

## 合规与隐私

仓库内测试数据完全虚构，不含真实企业、个人、车牌或交易信息。
业务使用时须取得企业授权，敏感数据不得上传至未经批准的外部服务。
详见 `references/safety-and-compliance.md`。

## 路线图

- M1 运输清单双模式处理（已完成基础版）
- M2 运输结算与对账（已完成基础版）
- M3 合同信息提取与模板生成（脚手架）
- M4 多平台兼容性测试与适配（本地文件夹模式已验证，上传模式/会话内触发待复测，见 `docs/m4-doubao-compat.md`）
- M5 文档完善、真实脱敏数据验证与评测报告

## 许可

[Apache License 2.0](LICENSE)
