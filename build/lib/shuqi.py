#!/usr/bin/env python3
"""书契 shuqi：Office 文档（OOXML）纯标准库最小读写 MCP 工具箱。

复刻自 theWDY/office-editor-mcp（MIT）的核心支柱：把 Word/Excel/PPT 文档
处理搬进 MCP，让助手不离开对话环境就能创建与读取文档。上游依赖
python-docx/openpyxl/python-pptx 三个重库、拆四个 server；本工程回到
OOXML 的本质（zip + xml），用 zipfile + xml.etree 做最小读写：
  - docx：创建（标题/小标题/段落）＋读取正文
  - xlsx：创建（多工作表、字符串/数字/布尔）＋读取单元格
  - pptx：读取每页文本（创建涉及母版/版式/主题三件套，不收）

三步上手：
  python shuqi.py serve                    # stdio MCP 服务
  python shuqi.py demo /tmp/shuqi-demo     # 造一套样例文档并读回
  python shuqi.py read 报告.docx           # 命令行直读 docx/xlsx/pptx

MCP 工具：shuqi_docx_create / shuqi_docx_read / shuqi_xlsx_create /
shuqi_xlsx_read / shuqi_pptx_read。
"""

import argparse
import json
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

VERSION = "0.1.0"

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
X_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'


def _ct(overrides):
    parts = "".join('<Override PartName="{}" ContentType="{}"/>'.format(*o) for o in overrides)
    return XML_DECL + '<Types xmlns="{}">{}</Types>'.format(CT_NS, parts)


def _rels(pairs):
    body = "".join('<Relationship Id="{}" Type="{}" Target="{}"/>'.format(*p) for p in pairs)
    return XML_DECL + '<Relationships xmlns="{}">{}</Relationships>'.format(PKG_RELS_NS, body)


def _wtext(text, bold=False, size=None, center=False):
    rpr = ""
    if bold or size:
        rpr = "<w:rPr>{}{}</w:rPr>".format("<w:b/>" if bold else "",
                                           '<w:sz w:val="{}"/>'.format(size) if size else "")
    ppr = '<w:pPr><w:jc w:val="center"/></w:pPr>' if center else ""
    return "<w:p>{}<w:r>{}<w:t xml:space=\"preserve\">{}</w:t></w:r></w:p>".format(
        ppr, rpr, escape(str(text)))


# ---------------------------------------------------------------- docx

def docx_create(path, title, blocks):
    """创建最简 docx：title 居中加粗，blocks 为 {type: heading|paragraph, text, level?} 列表。"""
    if not isinstance(path, str) or not path.endswith(".docx"):
        raise ValueError("path 必须是以 .docx 结尾的字符串")
    if os.path.exists(path):
        raise ValueError("文件已存在，不覆盖：{}".format(path))
    if not isinstance(blocks, list):
        raise ValueError("blocks 必须是列表")
    paragraphs = [_wtext(title, bold=True, size=40, center=True)] if title else []
    for i, block in enumerate(blocks):
        if not isinstance(block, dict) or "text" not in block:
            raise ValueError("blocks[{}] 必须是含 text 的对象".format(i))
        kind, text = block.get("type", "paragraph"), block["text"]
        if kind == "heading":
            level = block.get("level", 1)
            if not isinstance(level, int) or not 1 <= level <= 3:
                raise ValueError("blocks[{}] heading level 须为 1-3".format(i))
            paragraphs.append(_wtext(text, bold=True, size=32 - 8 * (level - 1)))
        elif kind == "paragraph":
            paragraphs.append(_wtext(text))
        else:
            raise ValueError("blocks[{}] type 只支持 heading|paragraph".format(i))
    body = "".join(paragraphs) + '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>'
    document = (XML_DECL + '<w:document xmlns:w="{}"><w:body>{}</w:body></w:document>').format(W_NS, body)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _ct([
            ("/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")]))
        z.writestr("_rels/.rels", _rels([("rId1", R_NS + "/officeDocument", "word/document.xml")]))
        z.writestr("word/document.xml", document)
    return {"path": path, "paragraph_count": len(paragraphs)}


def docx_read(path):
    """读取 docx 正文：按段落返回文本。"""
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
    paragraphs = []
    for p in root.iter("{%s}p" % W_NS):
        text = "".join(t.text or "" for t in p.iter("{%s}t" % W_NS))
        paragraphs.append(text)
    return {"path": path, "paragraph_count": len(paragraphs), "paragraphs": paragraphs}


# ---------------------------------------------------------------- xlsx

def _col_letter(idx):
    letters = ""
    while idx >= 0:
        letters = chr(65 + idx % 26) + letters
        idx = idx // 26 - 1
    return letters


def _cell_xml(ref, value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return '<c r="{}" t="b"><v>{}</v></c>'.format(ref, 1 if value else 0)
    if isinstance(value, (int, float)):
        return '<c r="{}"><v>{}</v></c>'.format(ref, value)
    return '<c r="{}" t="inlineStr"><is><t xml:space="preserve">{}</t></is></c>'.format(ref, escape(str(value)))


def xlsx_create(path, sheets):
    """创建最简 xlsx：sheets 为 [{name, rows: [[单元格...]]}]，支持 str/int/float/bool/None。"""
    if not isinstance(path, str) or not path.endswith(".xlsx"):
        raise ValueError("path 必须是以 .xlsx 结尾的字符串")
    if os.path.exists(path):
        raise ValueError("文件已存在，不覆盖：{}".format(path))
    if not isinstance(sheets, list) or not sheets:
        raise ValueError("sheets 必须是非空列表")
    sheet_parts, overrides, rels, summary = [], [], [], {}
    for i, sheet in enumerate(sheets, 1):
        if not isinstance(sheet, dict) or not sheet.get("name") or not isinstance(sheet.get("rows"), list):
            raise ValueError("sheets[{}] 须为含 name 与 rows 的对象".format(i - 1))
        rows_xml = []
        for r, row in enumerate(sheet["rows"], 1):
            if not isinstance(row, list):
                raise ValueError("sheets[{}].rows[{}] 必须是列表".format(i - 1, r - 1))
            cells = "".join(_cell_xml("{}{}".format(_col_letter(c), r), v) for c, v in enumerate(row))
            rows_xml.append('<x:row r="{}">{}</x:row>'.format(r, cells))
        sheet_xml = (XML_DECL + '<x:worksheet xmlns:x="{}" xmlns="{}"><x:sheetData>{}</x:sheetData></x:worksheet>').format(
            X_NS, X_NS, "".join(rows_xml))
        part = "xl/worksheets/sheet{}.xml".format(i)
        sheet_parts.append((part, sheet_xml))
        overrides.append((part, "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"))
        rels.append(("rId{}".format(i), R_NS + "/worksheet", "worksheets/sheet{}.xml".format(i)))
        summary[sheet["name"]] = {"rows": len(sheet["rows"]),
                                  "cols": max((len(r) for r in sheet["rows"]), default=0)}
    workbook = (XML_DECL + '<x:workbook xmlns:x="{}" xmlns:r="{}"><x:sheets>{}</x:sheets></x:workbook>').format(
        X_NS, R_NS, "".join('<x:sheet name="{}" sheetId="{}" r:id="rId{}"/>'.format(
            escape(s["name"]), i, i) for i, s in enumerate(sheets, 1)))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", _ct([
            ("/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")] + overrides))
        z.writestr("_rels/.rels", _rels([("rId1", R_NS + "/officeDocument", "xl/workbook.xml")]))
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", _rels(rels))
        for part, xml in sheet_parts:
            z.writestr(part, xml)
    return {"path": path, "sheets": summary}


def _num(text):
    value = float(text)
    return int(value) if value.is_integer() else value


def xlsx_read(path, sheet=None):
    """读取 xlsx 单元格值；sheet 缺省读全部，返回 {工作表名: [[值...]]}。"""
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rel_map = {rel.get("Id"): rel.get("Target")
                   for rel in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter("{%s}si" % X_NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % X_NS)))
        wanted = [sheet] if sheet else None
        result = {}
        for node in wb.iter("{%s}sheet" % X_NS):
            name = node.get("name")
            if wanted and name not in wanted:
                continue
            target = rel_map.get(node.get("{%s}id" % R_NS), "")
            if target.startswith("/"):
                target = target[1:]
            elif not target.startswith("xl/"):
                target = "xl/" + target
            grid = {}
            for c in ET.fromstring(z.read(target)).iter("{%s}c" % X_NS):
                v = c.find("{%s}v" % X_NS)
                kind = c.get("t", "n")
                if kind == "inlineStr":
                    value = "".join(t.text or "" for t in c.iter("{%s}t" % X_NS))
                elif v is None or v.text is None:
                    continue
                elif kind == "s":
                    value = shared[int(v.text)]
                elif kind == "b":
                    value = v.text == "1"
                else:
                    value = _num(v.text)
                grid[c.get("r")] = value
            rows = []
            for r in sorted({int(re.match(r"[A-Z]+(\d+)", ref).group(1)) for ref in grid}):
                cols = [ref for ref in grid if ref.endswith(str(r))]
                cols.sort(key=lambda ref: (len(ref), ref))
                rows.append([grid[ref] for ref in cols])
            result[name] = rows
        if wanted and not result:
            raise ValueError("未找到工作表：{}".format(sheet))
        return {"path": path, "sheets": result}


# ---------------------------------------------------------------- pptx（只读）

def pptx_read(path):
    """读取 pptx 每页文本：按页返回段落列表（创建不收，见 README 上游取舍）。"""
    with zipfile.ZipFile(path) as z:
        slide_names = sorted((n for n in z.namelist()
                              if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                             key=lambda n: int(re.search(r"(\d+)", n).group(1)))
        slides = []
        for name in slide_names:
            paragraphs = []
            for p in ET.fromstring(z.read(name)).iter("{%s}p" % A_NS):
                text = "".join(t.text or "" for t in p.iter("{%s}t" % A_NS))
                if text:
                    paragraphs.append(text)
            slides.append({"slide": len(slides) + 1, "paragraphs": paragraphs})
    return {"path": path, "slide_count": len(slides), "slides": slides}


# ---------------------------------------------------------------- MCP 工具面

def call_tool(name, args):
    """业务入口：成功返回值，失败回 error dict；未知工具返回 None。"""
    if not name.startswith("shuqi_"):
        return None
    op = name[len("shuqi_"):]
    args = args or {}
    try:
        if op == "docx_create":
            return docx_create(args.get("path"), args.get("title", ""), args.get("blocks", []))
        if op == "docx_read":
            if not isinstance(args.get("path"), str) or not args["path"]:
                return {"error": "path 必须是非空字符串"}
            return docx_read(args["path"])
        if op == "xlsx_create":
            return xlsx_create(args.get("path"), args.get("sheets"))
        if op == "xlsx_read":
            if not isinstance(args.get("path"), str) or not args["path"]:
                return {"error": "path 必须是非空字符串"}
            return xlsx_read(args["path"], args.get("sheet"))
        if op == "pptx_read":
            if not isinstance(args.get("path"), str) or not args["path"]:
                return {"error": "path 必须是非空字符串"}
            return pptx_read(args["path"])
        return None
    except (ValueError, TypeError, KeyError, zipfile.BadZipFile, ET.ParseError) as exc:
        return {"error": str(exc)}


def _tool(name, desc, schema):
    return {"name": "shuqi_" + name, "description": desc, "inputSchema": schema}


TOOLS = [
    _tool("docx_create", "创建最简 Word 文档（标题＋小标题/段落）",
          {"type": "object", "properties": {
              "path": {"type": "string", "description": "目标 .docx 路径（不覆盖已有文件）"},
              "title": {"type": "string", "description": "文档标题，可空"},
              "blocks": {"type": "array", "description": "[{type: heading|paragraph, text, level?: 1-3}]"}},
           "required": ["path"]}),
    _tool("docx_read", "读取 Word 文档正文，按段落返回",
          {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"]}),
    _tool("xlsx_create", "创建最简 Excel 工作簿（多工作表，字符串/数字/布尔）",
          {"type": "object", "properties": {
              "path": {"type": "string", "description": "目标 .xlsx 路径（不覆盖已有文件）"},
              "sheets": {"type": "array", "description": "[{name, rows: [[单元格...]]}]"}},
           "required": ["path", "sheets"]}),
    _tool("xlsx_read", "读取 Excel 单元格值，可指定单个工作表",
          {"type": "object", "properties": {"path": {"type": "string"}, "sheet": {"type": "string"}},
           "required": ["path"]}),
    _tool("pptx_read", "读取 PowerPoint 每页文本（只读；创建不在轻量版范围）",
          {"type": "object", "properties": {"path": {"type": "string"}}, "required": ["path"]}),
]


# ---------------------------------------------------------------- MCP stdio

def mcp_result(req_id, value, is_error=False):
    out = {"jsonrpc": "2.0", "id": req_id,
           "result": {"content": [{"type": "text", "text": json.dumps(value, ensure_ascii=False)}]}}
    if is_error:
        out["result"]["isError"] = True
    return out


def mcp_error(req_id, code, message):
    return {"jsonrpc": "2.0", "id": req_id, "error": {"code": code, "message": message}}


def serve():
    for line in sys.stdin:
        line = line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except ValueError:
            sys.stdout.write(json.dumps(mcp_error(None, -32700, "Parse error")) + "\n")
            sys.stdout.flush()
            continue
        if not isinstance(req, dict) or req.get("method") is None:
            continue
        req_id = req.get("id")
        method = req["method"]
        params = req.get("params") or {}
        if method == "initialize":
            result = {
                "protocolVersion": params.get("protocolVersion", "2024-11-05"),
                "capabilities": {"tools": {}},
                "serverInfo": {"name": "shuqi", "version": VERSION},
            }
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": req_id, "result": result}) + "\n")
        elif method == "tools/list":
            sys.stdout.write(json.dumps({"jsonrpc": "2.0", "id": req_id, "result": {"tools": TOOLS}}) + "\n")
        elif method == "tools/call":
            name = params.get("name", "")
            value = call_tool(name, params.get("arguments"))
            if value is None:
                sys.stdout.write(json.dumps(mcp_error(req_id, -32603, "Unknown tool: {}".format(name))) + "\n")
            else:
                is_err = isinstance(value, dict) and "error" in value
                sys.stdout.write(json.dumps(mcp_result(req_id, value, is_error=is_err)) + "\n")
        else:
            if req_id is not None:
                sys.stdout.write(json.dumps(mcp_error(req_id, -32601, "Method not found: {}".format(method))) + "\n")
        sys.stdout.flush()
    return 0


# ---------------------------------------------------------------- CLI

def _read_any(path):
    if path.endswith(".docx"):
        return docx_read(path)
    if path.endswith(".xlsx"):
        return xlsx_read(path)
    if path.endswith(".pptx"):
        return pptx_read(path)
    raise ValueError("仅支持 .docx/.xlsx/.pptx")


def cmd_demo(args):
    base = args[0] if args else "/tmp/shuqi-demo"
    os.makedirs(base, exist_ok=True)
    docx_path = os.path.join(base, "样例.docx")
    xlsx_path = os.path.join(base, "样例.xlsx")
    out = {
        "docx_create": docx_create(docx_path, "书契样例", [
            {"type": "heading", "text": "一、缘起", "level": 1},
            {"type": "paragraph", "text": "上古结绳而治，后世圣人易之以书契。"},
            {"type": "heading", "text": "二、用法", "level": 2},
            {"type": "paragraph", "text": "本文件由纯标准库 zip+xml 生成。"},
        ]),
        "docx_read": docx_read(docx_path),
        "xlsx_create": xlsx_create(xlsx_path, [
            {"name": "存货", "rows": [["品名", "数量", "单价"], ["简牍", 12, 3.5], ["帛书", 8, True]]},
        ]),
        "xlsx_read": xlsx_read(xlsx_path),
    }
    print(json.dumps(out, ensure_ascii=False, indent=1))
    return 0


def cmd_read(args):
    if not args:
        raise SystemExit("用法：shuqi read <docx|xlsx|pptx 文件>")
    print(json.dumps(_read_any(args[0]), ensure_ascii=False, indent=1))
    return 0


def main(argv=None):
    parser = argparse.ArgumentParser(prog="shuqi", description="书契：Office 文档纯标准库最小读写 MCP 工具箱（office-editor-mcp 轻量化复刻）")
    parser.add_argument("--version", action="version", version="shuqi " + VERSION)
    sub = parser.add_subparsers(dest="command")
    sub.add_parser("serve", help="启动 stdio MCP 服务")
    p_demo = sub.add_parser("demo", help="在目录里造一套样例文档并读回")
    p_demo.add_argument("base", nargs="?", default="/tmp/shuqi-demo", help="输出目录，默认 /tmp/shuqi-demo")
    p_read = sub.add_parser("read", help="命令行直读 docx/xlsx/pptx")
    p_read.add_argument("path")
    sub.add_parser("list", help="列出全部 MCP 工具")
    args = parser.parse_args(argv)
    if args.command == "serve":
        return serve()
    if args.command == "demo":
        return cmd_demo([args.base])
    if args.command == "read":
        return cmd_read([args.path])
    if args.command == "list":
        for t in TOOLS:
            print(t["name"])
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    sys.exit(main())
