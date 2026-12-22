#!/usr/bin/env python3
"""书契 shuqi 红蓝自攻：MCP 子进程往返＋CLI 冒烟＋业务边界＋真实演算。"""

import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
SHUQI = os.path.join(HERE, "shuqi.py")
sys.path.insert(0, HERE)
import shuqi  # noqa: E402

PASS = []


def ok(name, cond):
    PASS.append((name, bool(cond)))
    print("  {} {}".format("PASS" if cond else "FAIL", name))


def mcp_roundtrip():
    print("[MCP 子进程往返]")
    tmp = tempfile.mkdtemp(prefix="shuqi-test-")
    proc = subprocess.Popen([sys.executable, SHUQI, "serve"], stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)

    def send(obj):
        proc.stdin.write(json.dumps(obj) + "\n")
        proc.stdin.flush()
        return json.loads(proc.stdout.readline())

    init = send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
                 "params": {"protocolVersion": "2024-11-05"}})
    ok("initialize 返回 serverInfo=shuqi", init["result"]["serverInfo"]["name"] == "shuqi")
    tools = send({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    names = [t["name"] for t in tools["result"]["tools"]]
    ok("tools/list 五工具齐备", names == ["shuqi_docx_create", "shuqi_docx_read",
                                          "shuqi_xlsx_create", "shuqi_xlsx_read", "shuqi_pptx_read"])

    docx_path = os.path.join(tmp, "往返.docx")
    made = send({"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {
        "name": "shuqi_docx_create", "arguments": {
            "path": docx_path, "title": "测试",
            "blocks": [{"type": "heading", "text": "甲", "level": 1}, {"type": "paragraph", "text": "乙"}]}}})
    body = json.loads(made["result"]["content"][0]["text"])
    ok("tools/call docx_create 成功且不包 isError", body.get("paragraph_count") == 3 and not made["result"].get("isError"))

    read = send({"jsonrpc": "2.0", "id": 4, "method": "tools/call", "params": {
        "name": "shuqi_docx_read", "arguments": {"path": docx_path}}})
    body = json.loads(read["result"]["content"][0]["text"])
    ok("docx_read 往返文本一致", body["paragraphs"] == ["测试", "甲", "乙"])

    bad = send({"jsonrpc": "2.0", "id": 5, "method": "tools/call", "params": {
        "name": "shuqi_docx_create", "arguments": {"path": docx_path}}})
    body = json.loads(bad["result"]["content"][0]["text"])
    ok("业务错误走 isError", body.get("error") and bad["result"].get("isError") is True)

    unk = send({"jsonrpc": "2.0", "id": 6, "method": "tools/call", "params": {"name": "shuqi_nope"}})
    ok("未知工具 -32603", unk["error"]["code"] == -32603)
    proc.stdin.write("这不是JSON{\n")
    proc.stdin.flush()
    parse_err = json.loads(proc.stdout.readline())
    ok("非法 JSON 原样透传 -32700", parse_err["error"]["code"] == -32700)
    proc.stdin.close()
    proc.wait(timeout=10)


def business_edges():
    print("[业务边界]")
    tmp = tempfile.mkdtemp(prefix="shuqi-edge-")
    r = shuqi.call_tool("shuqi_docx_create", {"path": "x.txt", "title": "", "blocks": []})
    ok("docx 后缀校验", isinstance(r, dict) and "error" in r)
    path = os.path.join(tmp, "a.docx")
    shuqi.docx_create(path, "t", [])
    r = shuqi.call_tool("shuqi_docx_create", {"path": path, "title": "", "blocks": []})
    ok("已存在文件不覆盖", isinstance(r, dict) and "error" in r)
    r = shuqi.call_tool("shuqi_docx_create", {"path": os.path.join(tmp, "b.docx"), "title": "",
                                              "blocks": [{"type": "heading", "text": "x", "level": 9}]})
    ok("heading level 越界报错", isinstance(r, dict) and "error" in r)
    r = shuqi.call_tool("shuqi_xlsx_create", {"path": os.path.join(tmp, "c.xlsx"), "sheets": []})
    ok("空 sheets 报错", isinstance(r, dict) and "error" in r)
    xlsx = os.path.join(tmp, "d.xlsx")
    shuqi.xlsx_create(xlsx, [{"name": "表一", "rows": [[1, None, "三"]]}])
    r = shuqi.call_tool("shuqi_xlsx_read", {"path": xlsx, "sheet": "不存在"})
    ok("缺工作表报错", isinstance(r, dict) and "error" in r)
    r = shuqi.call_tool("shuqi_read", {"path": xlsx})
    ok("未知工具仍 None", r is None)
    with open(os.path.join(tmp, "fake.docx"), "w") as f:
        f.write("not a zip")
    r = shuqi.call_tool("shuqi_docx_read", {"path": os.path.join(tmp, "fake.docx")})
    ok("伪 zip 报错不崩", isinstance(r, dict) and "error" in r)


def cli_smoke():
    print("[CLI 冒烟]")
    base = tempfile.mkdtemp(prefix="shuqi-cli-")
    out = subprocess.run([sys.executable, SHUQI, "demo", base], capture_output=True, text=True)
    ok("demo 退出码 0", out.returncode == 0)
    data = json.loads(out.stdout)
    ok("demo 造并读回 docx", data["docx_read"]["paragraphs"][0] == "书契样例")
    ok("demo xlsx 布尔与浮点", data["xlsx_read"]["sheets"]["存货"][2] == ["帛书", 8, True])
    out = subprocess.run([sys.executable, SHUQI, "read", os.path.join(base, "样例.docx")],
                         capture_output=True, text=True)
    ok("read 子命令", out.returncode == 0 and "书契样例" in out.stdout)
    out = subprocess.run([sys.executable, SHUQI, "list"], capture_output=True, text=True)
    ok("list 五行", out.returncode == 0 and len(out.stdout.strip().splitlines()) == 5)


def real_world():
    print("[真实演算：三方库交叉验证]")
    try:
        import docx as pydocx
        import openpyxl
        from pptx import Presentation
    except ImportError as exc:
        ok("三方库不可用，跳过（{}）".format(exc), True)
        return
    tmp = tempfile.mkdtemp(prefix="shuqi-real-")
    docx_path = os.path.join(tmp, "真演.docx")
    shuqi.docx_create(docx_path, "书契验证", [
        {"type": "heading", "text": "壹", "level": 1},
        {"type": "paragraph", "text": "贰叁"}])
    d = pydocx.Document(docx_path)
    texts = [p.text for p in d.paragraphs]
    ok("python-docx 打开书契 docx 并读全文", texts == ["书契验证", "壹", "贰叁"])

    xlsx_path = os.path.join(tmp, "真演.xlsx")
    shuqi.xlsx_create(xlsx_path, [{"name": "甲", "rows": [["名", "量"], ["简", 12]], "level": None}][:1])
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb["甲"]
    ok("openpyxl 打开书契 xlsx", ws["A1"].value == "名" and ws["B2"].value == 12)

    pptx_path = os.path.join(tmp, "真演.pptx")
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = "书契读我"
    slide.placeholders[1].text = "第一页正文"
    prs.save(pptx_path)
    r = shuqi.pptx_read(pptx_path)
    ok("书契读 python-pptx 真文件", r["slide_count"] == 1 and r["slides"][0]["paragraphs"] == ["书契读我", "第一页正文"])

    other = os.path.join(tmp, "对方.xlsx")
    wb2 = openpyxl.Workbook()
    ws2 = wb2.active
    ws2.title = "乙"
    ws2["A1"] = "共享字符串"
    ws2["B1"] = 3.25
    wb2.save(other)
    r = shuqi.xlsx_read(other)
    ok("书契读 openpyxl 真文件（sharedStrings 路径）",
       r["sheets"]["乙"] == [["共享字符串", 3.25]])


if __name__ == "__main__":
    mcp_roundtrip()
    business_edges()
    cli_smoke()
    real_world()
    failed = [n for n, c in PASS if not c]
    print("\n{} {}/{}".format("全绿" if not failed else "有败", len(PASS) - len(failed), len(PASS)))
    sys.exit(1 if failed else 0)
