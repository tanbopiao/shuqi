---
name: shuqi
description: Office 文档（OOXML）纯标准库最小读写 MCP 工具箱：Word/Excel 最小创建与读取、PPT 读取，单文件零第三方依赖。需要让助手在对话环境里创建或读取 docx/xlsx/pptx 时使用。
---

# shuqi

书契 shuqi 复刻 theWDY/office-editor-mcp（MIT）的核心支柱，回到 OOXML 本质——zip + xml，用 zipfile + xml.etree 做最小读写。

## 何时使用

- 需要在不装 python-docx/openpyxl/python-pptx 的环境里创建或读取 Word/Excel 文档
- 需要读取 PPT 每页文本
- 需要给智能体接一个文档读写 MCP 服务

## 最小用法

```bash
pip install shuqi                    # 或直接 python shuqi.py
python shuqi.py serve                 # stdio MCP 服务
python shuqi.py demo /tmp/sh          # 生成演示文档
```

## 自检

```bash
python test_shuqi.py
```
