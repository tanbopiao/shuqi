# EVIDENCE · 声称即对账

## 声称即对账表

| 产品声称 | 证据类型 | 如何复现 | 预期结果 |
| --- | --- | --- | --- |
| Word 最小创建/读取（标题/小标题/段落）、Excel 最小创建/读取（多工作表）、PPT 每页文本读取 | 功能实测 | python shuqi.py demo /tmp/sh 后用生成产物走一遍读取 | 生成的 docx/xlsx 可被 python-docx/openpyxl 打开，pptx 可被正确读取 |
| 零第三方依赖（zipfile + xml.etree） | 环境实测 | 干净环境 pip install shuqi 后直接运行 | 无额外依赖安装 |
| 23 项红蓝自攻全绿，含双向真实演算 | 自测脚本 | python test_shuqi.py | 全部用例通过，退出码 0 |

> 性能与规模数字以本机重跑为准；本表不承诺跨机一致的具体数值。

## 一键复现

```bash
pip install shuqi                    # 或直接 python shuqi.py
python test_shuqi.py
```

## 回链

维护者站点与成果总册：[huodouai.com](https://huodouai.com)