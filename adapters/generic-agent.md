# 通用 Agent 接入说明

本仓库遵循 Agent Skills 开放结构：一个文件夹包含 `SKILL.md`、脚本、参考规则、模板与测试。

## 接入要求

1. **读取指令**：代理能加载根 `SKILL.md` 与按需引用 `references/`、`skills/` 下文档。
2. **文件能力**：能读取用户提供的业务文件，并把结果写入指定输出目录。
3. **脚本执行**：能在具备 Python 3.10+ 与依赖的环境中运行 `scripts/`。
4. **规则遵守**：按 `references/business-rules.md` 与 `safety-and-compliance.md` 保持职责边界。

## 目录约定

| 路径 | 用途 |
| --- | --- |
| `SKILL.md` | 主入口：路由、原则、流程 |
| `skills/` | 各业务子能力说明 |
| `scripts/` | 确定性处理脚本（读取、清洗、校验、计算、生成） |
| `references/` | 业务规则与字段字典 |
| `templates/` | Excel/Word 模板 |
| `schemas/` | 输入数据结构定义 |
| `tests/` | 虚构 fixtures 与单元测试 |

## 降级方案

代理无法执行脚本时，可仅按 `SKILL.md` 流程整理要素，金额与汇总交回人工或外部程序完成；
不得让模型直接求和或改写原始数据。
