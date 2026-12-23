# AGENTS.md — 给智能体的仓库说明

**shuqi**：书契 shuqi 复刻 theWDY/office-editor-mcp（MIT）的核心支柱，回到 OOXML 本质——zip + xml，用 zipfile + xml.etree 做最小读写。

## 仓库结构

- `shuqi.py（单文件主体：OOXML 最小读写＋MCP stdio）`
- `test_shuqi.py（23 项红蓝自攻，含双向真实演算）`
- `pyproject.toml`

## 常用命令

```bash
pip install shuqi                    # 或直接 python shuqi.py
python shuqi.py serve                 # stdio MCP 服务
python shuqi.py demo /tmp/sh          # 生成演示文档
```

## 自检

```bash
python test_shuqi.py
```

## 约定

- 修改代码后先跑自检再提交；自检命令见上。
- 只注入缺失项，已有内容只增不改不删。
- 公开仓不含凭据、内部标识与数据目录；push 前核对 `git status`。

## 归属与上游

复刻自 theWDY/office-editor-mcp（MIT）；上游重库依赖不收，回到 OOXML 本质。

## 给智能体的提示

- 本仓定位与用法以 README 为准；接入步骤见 `docs/agent-setup.md`；声称与对账见 `docs/EVIDENCE.md`。
