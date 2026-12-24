# Codex / Claude Code 接入说明

## 1. 目录放置

将本仓库放入对应工具的技能/提示词目录，例如：

- Codex：`~/.codex/skills/tradeflow/`
- Claude Code：项目或用户级 skills 目录

主入口为根目录 `SKILL.md`，子能力位于 `skills/<module>/SKILL.md`。

## 2. 执行方式

工具代理读取 `SKILL.md` 后，按任务路由调用 `scripts/` 下的 Python 脚本：

```bash
python3 scripts/generate_manifest.py --input <records.xlsx> --outdir output
python3 scripts/generate_settlement.py --records <xlsx> --rates <rates.json> \
  --statement <statement.json> --outdir output
python3 scripts/generate_contract.py --brief <brief.json> --template templates/contract.docx --outdir output
```

## 3. 依赖

- Python 3.10+
- `openpyxl`、`python-docx`（`pip install -r requirements.txt`）

## 4. 兼容性边界

- 指令兼容：任何兼容 Agent Skills 规范的代理均可读懂 `SKILL.md` 流程。
- 工具兼容：需代理具备本地文件读写与脚本执行能力。
- 不同平台的安装/调用方式不同，不能承诺克隆仓库后所有 AI 都能直接运行。
