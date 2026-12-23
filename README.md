# 书契 shuqi

Office 文档（OOXML）纯标准库最小读写 MCP 工具箱。单文件、零第三方依赖。

复刻自 [theWDY/office-editor-mcp](https://github.com/theWDY/office-editor-mcp)（MIT）的核心支柱：把 Word/Excel/PPT 文档处理搬进 MCP，让助手不离开对话环境就能创建与读取文档。

## 上游取舍

上游依赖 python-docx / openpyxl / python-pptx 三个重库，拆成四个 server。本工程回到 OOXML 的本质——**zip + xml**，用 `zipfile` + `xml.etree` 做最小读写：

| 能力 | 上游 | 书契 |
| --- | --- | --- |
| Word 创建/读取 | ✅ 全量（样式/表格/图片/替换） | ✅ 最小（标题/小标题/段落 → 读取正文） |
| Excel 创建/读取 | ✅ 全量（公式/排序/行列操作） | ✅ 最小（多工作表，字符串/数字/布尔） |
| PPT 读取 | ✅ | ✅ 每页文本 |
| PPT 创建 | ✅ | ❌ 不收（需母版/版式/主题三件套，纯标准库做最小合法包的复杂度远超收益） |
| OCR/翻译/加密/对比 | ✅ | ❌ 不收（依赖外部服务或 COM） |

## 三步上手

```bash
python shuqi.py serve                    # stdio MCP 服务
python shuqi.py demo /tmp/shuqi-demo     # 造一套样例文档并读回
python shuqi.py read 报告.docx           # 命令行直读 docx/xlsx/pptx
```

## Agent 一键接入

```bash
pip install shuqi                    # 或直接 python shuqi.py
```

- 自装手册：[docs/agent-setup.md](docs/agent-setup.md)
- 技能卡：[SKILL.md](SKILL.md)

## MCP 工具

- `shuqi_docx_create`：创建最简 Word（标题＋小标题/段落），不覆盖已有文件
- `shuqi_docx_read`：读取 Word 正文，按段落返回
- `shuqi_xlsx_create`：创建最简 Excel 工作簿（多工作表）
- `shuqi_xlsx_read`：读取单元格值（支持 sharedStrings / inlineStr / 数字 / 布尔）
- `shuqi_pptx_read`：读取 PowerPoint 每页文本（只读）

MCP 客户端配置示例（stdio）：

```json
{"mcpServers": {"shuqi": {"command": "python", "args": ["/path/to/shuqi.py", "serve"]}}}
```

## 验证

`test_shuqi.py` 23 项红蓝自攻全绿，含双向真实演算：书契生成的 docx/xlsx 能被 python-docx / openpyxl 正常打开；python-pptx 生成的真实 pptx 能被书契正确读取。

## License

MIT。上游 [theWDY/office-editor-mcp](https://github.com/theWDY/office-editor-mcp) 同为 MIT，致谢其支柱设计。
