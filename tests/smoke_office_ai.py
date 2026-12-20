"""Optional Windows desktop smoke test. Uses only synthetic fixtures and a loopback responder."""

import argparse
import io
import json
import os
import posixpath
import re
import shutil
import subprocess
import tempfile
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
# Title bar at 1920 x 1182, 150% DPI, without collaboration peers.
PDF_CLICK = "click 1485 75\n"


def chart_preview_matches(source, pdf):
    """Verify the chart image against the physical inline drawing, including the raster budget."""
    with zipfile.ZipFile(source) as archive:
        root = ET.fromstring(archive.read('word/document.xml'))
    inline, = [node for node in root.iterfind('.//{*}inline') if node.find('.//{*}chart') is not None]
    extent = inline.find('{*}extent')
    cx, cy = (int(extent.get(k)) for k in ('cx', 'cy'))
    unit = max(6350, cx / 1536, cy / 1536)
    images = re.findall(rb'/Subtype\s*/Image\s*/Width\s+(\d+)\s*/Height\s+(\d+)', pdf)
    return any(abs(int(w) - cx / unit) <= .51 and abs(int(h) - cy / unit) <= .51 for w, h in images)


CASES = {
    "xlsx": ("xlsx/xlsx_semantic_v1/src.xlsx", "表格选区"),
    "docx": ("docx/com_synth_v1/src.docx", "当前段落"),
    "pptx": ("pptx/ppt_synth_v1/src.pptx", "当前幻灯片"),
    "bitable": (None, "多维表格"),
    "workflow": (None, "画布"),
    "review": (None, "输入文本\nsynthetic-record"),
    "rows": (None, "输出列名（按顺序）\n任务,负责人,进度"),
}


class Responder(BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def do_POST(self):
        payload = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        self.server.requests.append((self.path, payload))
        reply = "local test reply"
        if self.server.case.startswith("field-"):
            ids = re.findall(r"^(R[0-9]+) [|]", payload["messages"][1]["content"], re.M)
            value = "低" if self.server.case == "field-changed" else "高"
            result = {"rows": [{"id": row, "value": value} for row in ids]}
            if self.server.case.startswith("field-queue-"):
                # Record the actual command order. Under load the first HTTP request can reach
                # the responder late in the pause interval, making wall-clock deltas unreliable.
                if self.server.case == "field-queue-retry" and len(self.server.requests) == 2:
                    trace = self.server.queue_trace.read_text(encoding="utf-8", errors="replace")
                    self.server.resumed_before_second = trace.count("click 1400 940") == 2
                if self.server.case == "field-queue-retry" and len(self.server.requests) == 1:
                    # Hold the first reply until the driver actually clicks Pause. A fixed
                    # delay can finish before that click when the desktop is under load.
                    deadline = time.monotonic() + 12
                    while time.monotonic() < deadline:
                        trace = self.server.queue_trace.read_text(encoding="utf-8", errors="replace")
                        if "click 510 940" in trace:
                            self.server.paused_before_reply = trace.count("click 1400 940") == 1
                            break
                        time.sleep(0.03)
                elif len(self.server.requests) == 1:
                    time.sleep(1)
                elif self.server.case == "field-queue-retry" and len(self.server.requests) == 2:
                    result = {"rows": []}  # Retry the second batch without re-sending the first one.
            if self.server.case in ("field-new", "field-custom"):
                result.update(name="风险等级", type="select")
            reply = json.dumps(result, ensure_ascii=False)
        if self.server.case == "risk-extract":
            reply = json.dumps({"rows": [{"任务": "修复导入格式", "进度": "受阻"}]}, ensure_ascii=False)
        if self.server.case == "rows":
            reply = json.dumps({"rows": [{"负责人": "小林", "进度": "已完成", "任务": "整理清单"}]}, ensure_ascii=False)
        if self.server.case == "branch-plan" and len(self.server.requests) == 1:
            reply = json.dumps({"steps": ["bitable_read"], "branches": [
                {"steps": ["ai_text", "docx_template"], "prompt": "总结风险", "inputColumns": "任务,说明"},
                {"steps": ["ai_rows", "write_csv"], "prompt": "提取行动项", "inputColumns": "任务,进度", "columns": "任务,建议"},
            ]}, ensure_ascii=False)
        if self.server.case in ("branch-partial", "branch-conflict", "branch-run"):
            reply = "周末前复测导入格式"
            if len(self.server.requests) == 2:
                reply = json.dumps({"rows": [{"建议": "安排复测", "任务": "修复导入格式"}]}, ensure_ascii=False)
        if self.server.case.startswith("brief-") and len(self.server.requests) == 1:
            reply = json.dumps({"title": "交付复盘与验收安排", "sections": [
                {"heading": "导入问题仍需复测", "points": ["核对客户的文件样本，记录触发条件。", "修复导入格式后，再用原始样本复测。"],
                 "notes": "请会后核对时间。"},
                {"heading": "下一步安排", "points": ["更新验收清单", "向客户确认会议时间"]},
            ]}, ensure_ascii=False)
            if self.server.case == "brief-invalid":
                reply = '{"title":"bad","sections":[]}'
        response = {"choices": [{"message": {"role": "assistant", "content": reply}}]}
        data = json.dumps(response).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def make_review_flow(directory):
    graph = {
        "version": 1,
        "name": "review",
        "nodes": [
            {"id": "ai", "kind": "office_ai_text", "title": "test", "category": "ai",
             "x": 20, "y": 80, "inputs": [], "outputs": [{"id": "text", "dataType": "text"}],
             "params": {"prompt": "summarize", "source": "synthetic-record"}},
            {"id": "report", "kind": "office_docx_template", "category": "action", "title": "docx",
             "x": 380, "y": 80, "inputs": [{"id": "text", "dataType": "text"}], "outputs": [],
             "params": {"templateText": "{{input}}", "outPath": (directory / "unapproved.docx").as_posix()}},
        ],
        "edges": [{"id": "edge", "fromNode": "ai", "fromPort": "text", "toNode": "report",
                   "toPort": "text", "dataType": "text"}],
        "groups": [],
    }
    path = directory / "review.zanflow.json"
    path.write_text(json.dumps(graph), encoding="utf-8")
    return path


def launch(exe, args, server, kind, directory, script, *, cwd=ROOT):
    env = dict(os.environ, ZAN_OFFICE_DATA_DIR=str(directory / "data"),
               ZAN_UI_SCRIPT=str(script), ZAN_UI_OUT=str(directory),
               ZAN_OFFICE_AI_URL=f"http://127.0.0.1:{server.server_port}/v1",
               ZAN_OFFICE_AI_MODEL="office-local-test", ZAN_OFFICE_AI_KEY="")
    startup = subprocess.STARTUPINFO()
    startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW
    startup.wShowWindow = subprocess.SW_HIDE
    server.case = kind
    server.requests.clear()
    subprocess.run([exe, *args], cwd=cwd, env=env, startupinfo=startup, timeout=45, check=True)


def run_case(exe, server, kind, directory):
    directory.mkdir()
    fixture, prefix = CASES[kind]
    args = ["--new", kind]
    if fixture:
        source = ROOT / "tests/baseline" / fixture
        args = [shutil.copyfile(source, directory / source.name)]
    # F5 prepares the input, Esc discards the answer. Running again must still require approval.
    run_key = ""
    if kind in ("review", "rows"):
        if kind == "review":
            args = [make_review_flow(directory)]
        else:
            graph = json.loads((ROOT / "examples/AI-rows.zanflow.json").read_text(encoding="utf-8"))
            graph["nodes"][1]["params"]["outPath"] = (directory / "unapproved.csv").as_posix()
            source = directory / "rows.zanflow.json"
            source.write_text(json.dumps(graph), encoding="utf-8")
            args = [source]
        run_key = "keydown 116 0\nkeyup 116 0\nwait 500\n"
    script = directory / "ui.txt"
    script.write_text(f"wait 500\n{run_key}keydown 74 3\nkeyup 74 3\nwait 350\n"
                      f"keydown 13 1\nkeyup 13 1\nwait 1300\nkeydown 27 0\nwait 150\n{run_key}quit\n",
                      encoding="ascii")
    launch(exe, args, server, kind, directory, script)
    if any(directory.glob("unapproved.*")):
        raise AssertionError("review: closing the panel allowed unapproved output")
    if len(server.requests) != 1:
        raise AssertionError(f"{kind}: expected one local request, got {len(server.requests)}")
    path, body = server.requests[0]
    if path != "/v1/chat/completions" or body["model"] != "office-local-test":
        raise AssertionError(f"{kind}: unexpected route or model")
    messages = body["messages"]
    if [msg["role"] for msg in messages] != ["system", "user"]:
        raise AssertionError(f"{kind}: invalid message roles")
    sample = messages[1]["content"].partition("以下为数据摘录\n")[2]
    if not sample.startswith(prefix) or len(sample.encode()) > 10000 or str(directory) in sample:
        raise AssertionError(f"{kind}: invalid excerpt")
    if kind == "rows" and ('"rows"' not in messages[0]["content"] or "北辰项目会议纪要" not in sample):
        raise AssertionError("rows: missing structured response instructions or node input")
    if kind in ("workflow", "review", "rows") and any(v in sample for v in ("outPath", "templatePath", ".xlsx", ".docx", ".csv")):
        raise AssertionError("workflow: unexpected parameter data")
    print(f"{kind}: PASS")


def run_risk_review(exe, server, directory, source):
    graph = json.loads((ROOT / "examples/AI-risk-review.zanflow.json").read_text(encoding="utf-8"))
    doc = json.loads(source.read_bytes())
    table = doc["tables"][0]
    table["fields"].append({"id": "fld_5", "name": "内部备注", "kind": 0, "hidden": True})
    table["fields"].append({"id": "fld_6", "name": "stage", "kind": 0})
    for index, row in enumerate(table["records"]):
        row["cells"]["fld_6"] = f"phase-{index}"
        row["cells"]["fld_5"] = "仅限本机" * 900
    extended = directory / "with-hidden.zbit"
    extended.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    graph["nodes"][0]["params"]["path"] = extended.as_posix()
    script = directory / "risk.txt"
    script.write_text("wait 600\nkeydown 116 0\nkeyup 116 0\nwait 500\nkeydown 74 3\nkeyup 74 3\n"
                      "wait 350\nkeydown 13 1\nkeyup 13 1\nwait 1300\nkeydown 27 0\nwait 200\nquit\n", encoding="ascii")
    before = extended.read_bytes()
    for case in ("risk-review", "risk-extract"):
        if case == "risk-extract":
            node = graph["nodes"][2]
            node.update(kind="office_ai_rows", outputs=[{"id": "rows", "label": "结果", "dataType": "json"}])
            node["params"].update(prompt="提取任务和进度", inputColumns="进度， 任务", columns="任务,进度")
        canvas = directory / f"{case}.zanflow.json"
        canvas.write_text(json.dumps(graph, ensure_ascii=False), encoding="utf-8")
        launch(exe, [canvas], server, case, directory, script)
        if len(server.requests) != 1 or extended.read_bytes() != before:
            raise AssertionError(f"{case}: expected a single request without modifying the source")
        messages = server.requests[0][1]["messages"]
        content = messages[1]["content"]
        records = json.loads(content.partition("输入记录\n")[2])
        expected = ["任务", "进度", "说明"] if case == "risk-review" else ["进度", "任务"]
        if [r["任务"] for r in records] != ["修复导入格式", "整理验收清单", "补齐使用说明"] or any(list(r) != expected for r in records):
            raise AssertionError(f"{case}: unexpected records or column order")
        if "输入列（按顺序）\n" + ",".join(expected) not in content:
            raise AssertionError(f"{case}: wrong preview schema")
        if case == "risk-extract" and ("输出列名（按顺序）\n任务,进度" not in content or "验收在明天" in content):
            raise AssertionError("input and output selections should be independent")
        payload = json.dumps(messages, ensure_ascii=False)
        if any(item in payload for item in (extended.as_posix(), "人工判断", "联系客户", "aiRule", "aiStamps",
                                            "按进度和说明判断", "_recordId", "rec_1", "内部备注", "仅限本机")):
            raise AssertionError(f"{case}: unrelated data or metadata in request")
        print(f"{case}: PASS (3 rows, {len(expected)} selected columns, hidden data excluded)")

    # Change the actual inspector value, save the graph, then reopen with the new scope.
    canvas = directory / "risk-review.zanflow.json"
    edit = directory / "edit-columns.txt"
    edit.write_text("wait 650\nkeydown 116 0\nkeyup 116 0\nwait 550\nclick 1674 552\nwait 250\n"
                    "keydown 65 1\nkeyup 65 1\ntype stage\nwait 250\nkeydown 13 0\nkeyup 13 0\nwait 300\n"
                    "keydown 83 1\nkeyup 83 1\nwait 600\nquit\n", encoding="ascii")
    launch(exe, [canvas], server, "risk-edit", directory, edit)
    saved = json.loads(canvas.read_bytes())
    params = next(n["params"] for n in saved["nodes"] if n["id"] == "plan")
    if server.requests or params.get("inputColumns") != "stage" or "仅限本机" in canvas.read_text(encoding="utf-8"):
        raise AssertionError(f"inspector edit did not persist locally: {params}")
    launch(exe, [canvas], server, "risk-edit", directory, script)
    if len(server.requests) != 1 or extended.read_bytes() != before:
        raise AssertionError("reopened workflow must use one request and leave source intact")
    content = server.requests[0][1]["messages"][1]["content"]
    if json.loads(content.partition("输入记录\n")[2]) != [{"stage": f"phase-{i}"} for i in range(3)]:
        raise AssertionError("reopened workflow ignored edited column selection")
    print("risk-edit: PASS (inspector, save without request, reopen with one column)")


def run_fields(exe, server, directory):
    # Button coordinates are specific to the Windows 1920 x 1182 client at 150% scaling.
    directory.mkdir()
    original = ROOT / "examples/AI-fields.zbit"
    source = directory / original.name
    shutil.copyfile(original, source)
    stages = (("first", 3), ("unchanged", 0), ("changed", 1), ("new", 4), ("switch", 3), ("hidden", 0))
    for stage, count in stages:
        kind = "field-" + stage
        if stage == "changed":
            doc = json.loads(source.read_text(encoding="utf-8"))
            records = doc["tables"][0]["records"]
            records[0]["cells"]["fld_1"] = "已修复导入格式"
            # Keep the stale digest to exercise protection against edits outside the app.
            records[1]["cells"].update(fld_4="人工调整", fld_1="保密变化")
            source.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
        elif stage == "new":
            shutil.copyfile(original, source)
        elif stage == "hidden":
            doc = json.loads(original.read_text(encoding="utf-8"))
            doc["tables"][0]["fields"][1]["hidden"] = True
            source.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
        before = source.read_bytes()
        script = directory / f"{kind}.txt"
        x = 660 if stage == "new" else 940
        # The inserted field is first. Switch to the original rule after its empty preview.
        select = f"click {x} 406\nwait 300\n"
        if stage == "switch":
            # The next-column button moves when the previous-column button appears.
            # Wait for that layout and click its center, away from the first click.
            select = "click 940 406\nwait 650\nclick 1110 406\nwait 450\n"
        finish = "click 1400 940\nwait 450\nkeydown 83 1\nkeyup 83 1" if count else "keydown 27 0"
        script.write_text(f"wait 600\nkeydown 74 3\nkeyup 74 3\nwait 350\nclick 920 342\nwait 300\n"
                          f"{select}keydown 13 1\nkeyup 13 1\nwait 1400\n{finish}\nwait 500\nquit\n",
                          encoding="ascii")
        launch(exe, [source], server, kind, directory, script)
        if len(server.requests) != int(count > 0):
            raise AssertionError(f"{kind}: unexpected request count {len(server.requests)}")
        if not count:
            if before != source.read_bytes():
                raise AssertionError(f"{kind}: refresh rewrote document")
        else:
            messages = server.requests[0][1]["messages"]
            sample = messages[1]["content"].partition("以下为数据摘录\n")[2]
            ids = re.findall(r"^(R[0-9]+) [|]", sample, re.M)
            if ids != [f"R{i+1}" for i in range(count)] or any(v in sample for v in ("rec_", "fld_", "人工判断", "保密变化")):
                raise AssertionError(f"{kind}: wrong rows or unexpected data")
            table = json.loads(source.read_text(encoding="utf-8"))["tables"][0]
            rows = table["records"]
            target = table["fields"][1] if stage == "new" else next(f for f in table["fields"] if f["id"] == "fld_4")
            if stage == "switch" and ("更新「风险」" not in sample or "风险等级" in sample):
                raise AssertionError("second rule used the wrong scope")
            if target["aiRule"]["sourceIds"] != ["fld_1", "fld_2", "fld_3"] or not target["aiRule"]["prompt"]:
                raise AssertionError(f"{kind}: invalid rule")
            if any(not re.fullmatch("[a-f0-9]{128}", r["aiStamps"][target["id"]]) for r in rows[:count]):
                raise AssertionError(f"{kind}: missing generation stamp")
            if stage == "new":
                if target["name"] != "风险等级" or any(r["cells"][target["id"]] != "高" for r in rows):
                    raise AssertionError("new field was not created")
            else:
                expected = ["低", "人工调整"] if stage == "changed" else ["高", "高"]
                if [r["cells"]["fld_4"] for r in rows] != expected + ["高", "人工判断"]:
                    raise AssertionError(f"{kind}: manual or unchanged values overwritten")
                if stage == "changed" and "已修复导入格式" not in sample:
                    raise AssertionError("changed source missing from excerpt")
        print(f"{kind}: PASS (rows={count}, requests={len(server.requests)})")
        if stage == "first":
            run_risk_review(exe, server, directory, source)


def run_rule_editor(exe, server, directory):
    directory.mkdir()
    fixture = ROOT / "examples/AI-fields.zbit"
    source = directory / "rules.zbit"
    shutil.copyfile(fixture, source)
    start = "wait 600\nkeydown 74 3\nkeyup 74 3\nwait 350\nclick 920 342\nwait 250\n"
    edit = "click 940 406\nwait 200\nclick 1400 406\nwait 250\n"
    send = "keydown 13 1\nkeyup 13 1\nwait 1200\n"
    confirm = "click 1400 940\nwait 350\n"
    save = "keydown 83 1\nkeyup 83 1\nwait 500\n"

    def run(stage, actions, expected):
        script = directory / f"{stage}.txt"
        script.write_text(start + actions + "quit\n", encoding="ascii")
        launch(exe, [source], server, "field-" + stage, directory, script)
        if len(server.requests) != expected:
            raise AssertionError(f"{stage}: got {len(server.requests)} requests, expected {expected}")
        return json.loads(source.read_text(encoding="utf-8"))["tables"][0]

    # Ctrl+Enter inside the rule editor must never contact the model, even with a nonempty selection.
    select = "click 550 518\nwait 200\n"
    prompt = "click 600 394\nkeydown 65 1\nkeyup 65 1\ntype Classify risk\nwait 200\n"
    close = "keydown 27 0\nkeyup 27 0\nwait 250\n"
    table = run("edit", edit + select + prompt + send + confirm + close + save, 0)
    rule = table["fields"][3]["aiRule"]
    if rule != {"prompt": "Classify risk", "sourceIds": ["fld_2", "fld_3"]}:
        raise AssertionError(f"unexpected saved rule {rule}")
    if any("fld_4" in r["cells"] for r in table["records"][:3]):
        raise AssertionError("editing a rule changed cell values")
    print("field-edit: PASS (local only)")

    # Cancel a temporary extra selection, reopen the saved scope, then confirm one real batch.
    table = run("cancel", edit + select + "click 1235 940\nwait 300\n" + send + confirm + save, 1)
    content = server.requests[0][1]["messages"][1]["content"]
    if "Classify risk" not in content or "行号 | 进度 | 说明" not in content or "修复导入格式" in content:
        raise AssertionError("cancel did not restore the saved scope")
    if table["records"][0]["cells"].get("fld_4") != "高" or table["fields"][3]["aiRule"] != rule:
        raise AssertionError("unexpected update after cancel")
    print("field-cancel: PASS (excluded column absent from request)")

    # A new rule can use just a field beyond the initial 12. Empty selection cannot restore defaults.
    doc = json.loads(fixture.read_text(encoding="utf-8"))
    table = doc["tables"][0]
    for n in range(5, 16):
        table["fields"].append({"id": f"fld_{n}", "name": f"来源{n}", "kind": 0, "widthPx": 100})
    table["nextFieldSeq"] = 16
    table["records"][0]["cells"]["fld_14"] = "仅发送这列"
    source.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    choose = "click 660 406\nwait 200\nclick 1400 406\nwait 220\nclick 1420 457\nwait 200\n"
    page = "click 1290 457\nwait 200\nclick 560 574\nwait 200\n"
    table = run("custom", choose + confirm + page + confirm + send + confirm + save, 1)
    content = server.requests[0][1]["messages"][1]["content"]
    if "仅发送这列" not in content or "修复导入格式" in content or "行号 | 来源14\n" not in content:
        raise AssertionError(f"wrong custom scope {content}")
    if table["fields"][1]["aiRule"]["sourceIds"] != ["fld_14"]:
        raise AssertionError("custom selection changed on save")
    print("field-custom: PASS (second page, empty selection guard, custom binding)")


def run_update_queue(exe, server, directory):
    directory.mkdir(exist_ok=True)
    source = directory / "queue.zbit"
    shutil.copyfile(ROOT / "examples/AI-batches.zbit", source)
    table = json.loads(source.read_bytes())["tables"][0]
    start = ("wait 650\nkeydown 74 3\nkeyup 74 3\nwait 350\nclick 920 342\nwait 300\nclick 940 406\nwait 300\n"
             "click 700 940\nwait 300\n")
    send = "click 1400 940\n"
    save = "keydown 83 1\nkeyup 83 1\nwait 550\nquit\n"

    def run(stage, actions):
        script = directory / f"{stage}.txt"
        script.write_text(start + actions + save, encoding="ascii")
        server.resumed_before_second = False
        server.queue_trace = directory / "results.log"
        server.paused_before_reply = False
        launch(exe, [source], server, "field-queue-" + stage, directory, script)
        pages = []
        for _, body in server.requests:
            content = body["messages"][1]["content"]
            if any(item in content for item in ("rec_", "人工判断", "T21 ", "fld_")):
                raise AssertionError("unexpected record or metadata in queue request")
            pages.append(re.findall(r"T\d{2}(?= )", content))
        return pages, json.loads(source.read_bytes())["tables"][0]["records"]

    expected = [f"T{i+1:02}" for i in range(44) if i != 20]
    cancel = "click 1200 940\nwait 1650\nkeydown 27 0\nkeyup 27 0\nwait 300\n"
    before = [r["cells"] for r in table["records"]]
    for stage, actions, requests in (
        ("preview", "keydown 13 1\nkeyup 13 1\nwait 300\n", []),
        ("cancel", send + "wait 300\n", [expected[:20]]),
        ("discard", send + "wait 3300\n", [expected[:20], expected[20:40], expected[40:]]),
    ):
        pages, rows = run(stage, actions + cancel)
        if pages != requests or [r["cells"] for r in rows] != before or any(r.get("aiStamps") for r in rows):
            raise AssertionError(f"{stage}: unexpected pages or unconfirmed writes: {pages}")
        print(f"queue-{stage}: PASS ({len(pages)} requests, no writes)")
    pages, rows = run("retry", "click 620 940\nwait 250\nclick 500 940\nwait 250\n" + send +
                      "wait 300\nclick 510 940\nwait 3200\n" + send + "wait 1200\n" + send +
                      "wait 2200\nclick 620 940\nwait 300\n" + send + "wait 500\n")
    if pages != [expected[:20], expected[20:40], expected[20:40], expected[40:]]:
        raise AssertionError(f"pause or retry skipped or repeated pages: {pages}")
    if not server.paused_before_reply or not server.resumed_before_second:
        raise AssertionError(f"wrong pause order: paused before reply={server.paused_before_reply}, "
                             f"resumed before second request={server.resumed_before_second}")
    for i, row in enumerate(rows):
        if row["cells"].get("fld_4") != ("人工判断" if i == 20 else "高"):
            raise AssertionError(f"wrong queued value at {i}")
        stamp = row.get("aiStamps", {}).get("fld_4", "")
        if bool(re.fullmatch("[a-f0-9]{128}", stamp)) != (i != 20):
            raise AssertionError(f"wrong queued stamp at {i}")
    print("queue-retry: PASS (pause, resume, retry only failed page, confirm 43 rows)")


def run_branches(exe, server, directory):
    directory.mkdir(exist_ok=True)
    source = directory / "tasks.zbit"
    shutil.copyfile(ROOT / "examples/AI-fields.zbit", source)
    before = source.read_bytes()
    script = directory / "branches.txt"
    assistant = "keydown 74 3\nkeyup 74 3\nwait 400\n"
    send = "keydown 13 1\nkeyup 13 1\nwait 1350\n"
    confirm = "click 1400 940\nwait 650\n"
    run = "keydown 116 0\nkeyup 116 0\nwait 550\n"
    # Inspect the generated canvas through the assistant's topology excerpt.
    script.write_text("wait 700\n" + assistant + "click 640 342\nwait 350\n" + send + confirm +
                      assistant + send + "keydown 27 0\nwait 250\nquit\n", encoding="ascii")
    launch(exe, ["--new", "workflow"], server, "branch-plan", directory, script)
    if len(server.requests) != 2 or '"branches"' not in server.requests[0][1]["messages"][0]["content"]:
        raise AssertionError("missing branch instructions or canvas review")
    topology = server.requests[1][1]["messages"][1]["content"]
    if any(item not in topology for item in ("5 个节点 / 4 条连线", "分支 1", "分支 2", "N1 → N2", "N1 → N4", "N2 → N3", "N4 → N5")):
        raise AssertionError(f"wrong generated canvas: {topology}")
    print("branch-plan: PASS (generated and inspected five nodes and four links)")

    graph = json.loads((ROOT / "examples/AI-branches.zanflow.json").read_bytes())
    graph["nodes"][0]["params"]["path"] = source.as_posix()
    canvas = directory / "delivery.zanflow.json"
    for case in ("branch-partial", "branch-conflict", "branch-run"):
        docx = directory / f"{case}.docx"
        csv = directory / f"{case}.csv"
        graph["nodes"][2]["params"]["outPath"] = docx.as_posix()
        graph["nodes"][4]["params"]["outPath"] = (docx if case == "branch-conflict" else csv).as_posix()
        canvas.write_text(json.dumps(graph, ensure_ascii=False), encoding="utf-8")
        second = "keydown 27 0\nkeyup 27 0\nwait 350\n" if case == "branch-partial" else confirm
        script.write_text("wait 700\n" + run + assistant + send + confirm + run + assistant + send + second +
                          run + "wait 750\nquit\n", encoding="ascii")
        launch(exe, [canvas], server, case, directory, script)
        if len(server.requests) != 2 or source.read_bytes() != before:
            raise AssertionError(f"{case}: wrong request count or modified input")
        for idx, (_, body) in enumerate(server.requests):
            content = body["messages"][1]["content"]
            rows = json.loads(content.partition("输入记录\n")[2])
            expected = ["任务", "说明" if idx == 0 else "进度"]
            if len(rows) != 4 or any(list(row) != expected for row in rows) or any(
                    token in content for token in ("人工判断", "_recordId", "rec_", "周末前复测", directory.as_posix())):
                raise AssertionError(f"{case}: branch {idx + 1} input leaked unrelated data")
        if case == "branch-run":
            with zipfile.ZipFile(docx) as report:
                if "周末前复测导入格式" not in report.read("word/document.xml").decode():
                    raise AssertionError("wrong branch report")
            if csv.read_text(encoding="utf-8-sig") != "任务,建议\n修复导入格式,安排复测\n":
                raise AssertionError("wrong branch actions")
        elif docx.exists() or csv.exists():
            raise AssertionError(f"{case}: unexpected partial output")
        print(f"{case}: PASS (two independently scoped requests, source unchanged)")


def run_briefings(exe, server, directory):
    directory.mkdir(exist_ok=True)
    assistant = "keydown 74 3\nkeyup 74 3\nwait 450\n"
    send = "keydown 13 1\nkeyup 13 1\nwait 1400\n"
    close = "keydown 27 0\nkeyup 27 0\nwait 400\n"
    for kind, origin, expected in (("brief-deck", "docx", "当前幻灯片"), ("brief-report", "pptx", "当前段落"),
                                   ("brief-invalid", "docx", "当前段落"), ("local-deck", "docx", "当前幻灯片"),
                                   ("local-report", "pptx", "当前段落"), ("local-tables", "docx", "当前幻灯片"),
                                   ("local-notes", "pptx", "当前段落"), ("local-private", "pptx", "当前段落")):
        review = kind in ("local-tables", "local-notes", "local-private")
        path = ROOT / f"examples/Office-review.{origin}" if review else ROOT / "tests/baseline" / CASES[origin][0]
        copy = directory / f"{kind}.{origin}"
        shutil.copyfile(path, copy)
        local = kind.startswith("local-")
        x = 1070 if local else 925
        choose = 1200 if kind == "brief-report" else 1390
        # Ctrl+Enter in the local preview must never send. Only the final inspection uses the mock.
        toggle = "click 565 940\nwait 450\n"
        toggles = {"local-notes": 1, "local-private": 2}.get(kind, 0)
        action = f"click {x} 342\nwait 450\n" + toggle * toggles + send + f"click {choose} 940\nwait 950\n"
        if kind == "brief-invalid":
            action += close
        script = directory / f"{kind}.txt"
        script.write_text("wait 850\n" + assistant + action + assistant + send + close + "quit\n", encoding="ascii")
        launch(exe, [copy], server, kind, directory, script)
        if path.read_bytes() != copy.read_bytes() or len(server.requests) != (1 if local else 2):
            raise AssertionError(f"{kind}: unexpected write or request count {len(server.requests)}")
        messages = server.requests[-1][1]["messages"]
        sample = messages[1]["content"].partition("以下为数据摘录\n")[2]
        if not sample.startswith(expected):
            raise AssertionError(f"{kind}: wrong active editor {sample[:100]}")
        if not local:
            instructions = server.requests[0][1]["messages"][0]["content"]
            if '"sections"' not in instructions or ('交付复盘与验收安排' in sample) != (kind != "brief-invalid"):
                raise AssertionError(f"{kind}: unexpected outline or title {sample[:100]}")
        if kind == "local-tables" and ("交付评审与验收安排" not in sample or "3 张内容页" not in sample):
            raise AssertionError(f"{kind}: missing table pages {sample[:100]}")
        if toggles and sample.splitlines()[-1] != ("演示讲义（含讲稿）" if toggles == 1 else "演示讲义"):
            raise AssertionError(f"{kind}: unexpected handout mode {sample[:100]}")
        if "请会后核对时间" in sample or "内部提示" in sample:
            raise AssertionError("speaker notes leaked into current-slide excerpt")
        print(f"{kind}: PASS (new editor or invalid reply blocked, original unchanged)")


def run_picture_conversion(exe, server, directory):
    # Save As defaults to the working directory. Contain even an erroneous untitled.* save.
    directory.mkdir()
    for origin, target in (("docx", "pptx"), ("pptx", "docx")):
        kind = f"pictures-{origin}"
        source = ROOT / f"examples/Office-figures.{origin}"
        copy = directory / source.name
        shutil.copyfile(source, copy)
        result = directory / f"converted.{target}"
        name = result.name
        confirm = "click 1175 885" if target == "docx" else "keydown 13 0\nkeyup 13 0"
        script = directory / f"{kind}.txt"
        script.write_text("wait 950\nkeydown 74 3\nkeyup 74 3\nwait 450\nclick 1070 342\nwait 650\n"
                          "click 1390 940\nwait 1100\nkeydown 83 3\nkeyup 83 3\nwait 700\n"
                          f"keydown 65 1\nkeyup 65 1\ntype {name}\nwait 350\n"
                          f"{confirm}\nwait 1400\nquit\n", encoding="ascii")
        launch(exe, [copy], server, kind, directory, script, cwd=directory)
        if server.requests or source.read_bytes() != copy.read_bytes():
            raise AssertionError(f"{kind}: unexpected request or changed source")
        if not result.is_file() or (directory / f"untitled.{target}").exists():
            raise AssertionError(f"{kind}: converted file missing")
        with zipfile.ZipFile(source) as original, zipfile.ZipFile(result) as saved:
            images = sorted(original.read(k) for k in original.namelist() if "/media/" in k)
            converted = sorted(saved.read(k) for k in saved.namelist() if "/media/" in k)
            if len(images) != 2 or converted != images or saved.testzip() is not None:
                raise AssertionError(f"{kind}: missing or changed image data")
            parts = ["word/document.xml"] if target == "docx" else ["ppt/slides/slide2.xml", "ppt/slides/slide3.xml"]
            roots = [ET.fromstring(saved.read(k)) for k in parts]
            # Resolve each relationship in its owning document/slide. Media files alone can be orphaned.
            linked = []
            for part, root in zip(parts, roots):
                folder, filename = posixpath.split(part)
                rels = ET.fromstring(saved.read(f"{folder}/_rels/{filename}.rels"))
                targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels
                           if rel.attrib["Type"].endswith("/image") and rel.get("TargetMode") != "External"}
                for blip in root.findall(".//{*}blip"):
                    key = blip.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed"]
                    linked.append(saved.read(posixpath.normpath(posixpath.join(folder, targets[key])).lstrip("/")))
            if sorted(linked) != images:
                raise AssertionError(f"{kind}: wrong picture relationships")
            texts = [node.text or "" for root in roots for node in root.findall(".//{*}t")]
            if not all(any(text.startswith(f"图 {i}　") for text in texts) for i in (1, 2)):
                raise AssertionError(f"{kind}: missing picture shapes or captions")
        print(f"{kind}: PASS (saved {target}, PNG and JPEG unchanged, two captions, no requests)")


def run_chart_conversion(exe, server, directory, output=None):
    directory.mkdir()
    source = ROOT / "examples/Office-charts.docx"
    original = directory / source.name
    shutil.copyfile(source, original)

    def convert(kind, src, result, clicks):
        before = src.read_bytes()
        script = directory / f"{kind}.txt"
        switch = "click 565 940\nwait 450\n" * clicks
        script.write_text("wait 950\nkeydown 74 3\nkeyup 74 3\nwait 450\nclick 1070 342\nwait 650\n"
                          + switch + "click 1390 940\nwait 1100\nkeydown 83 3\nkeyup 83 3\nwait 700\n"
                          f"keydown 65 1\nkeyup 65 1\ntype {result.name}\nwait 350\n"
                          "keydown 13 0\nkeyup 13 0\nwait 1400\nquit\n", encoding="ascii")
        launch(exe, [src], server, kind, directory, script, cwd=directory)
        if server.requests or src.read_bytes() != before or not result.is_file():
            raise AssertionError(f"{kind}: unexpected request, source changed or conversion missing")

    deck = directory / "trend.pptx"
    convert("chart-docx", original, deck, 2)
    with zipfile.ZipFile(deck) as z:
        slide = ET.fromstring(z.read("ppt/slides/slide3.xml"))
        chart = slide.find(".//{*}chart")
        rid = chart.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        rels = ET.fromstring(z.read("ppt/slides/_rels/slide3.xml.rels"))
        rel = next(r for r in rels if r.get("Id") == rid and r.get("Type").endswith("/chart"))
        part = posixpath.normpath(posixpath.join("ppt/slides", rel.get("Target"))).lstrip("/")
        data = ET.fromstring(z.read(part))
        series = data.findall(".//{*}lineChart/{*}ser")
        if [item.findtext("{*}tx/{*}strRef/{*}strCache/{*}pt/{*}v") for item in series] != ["受理", "办结"]:
            raise AssertionError("chart-docx: wrong series names")
        values = [[float(v.text) for v in ser.findall("{*}val/{*}numRef/{*}numCache/{*}pt/{*}v")] for ser in series]
        if values != [[128, 142, 135, 168, 179, 204], [120, 139, 140, 159, 182, 196]]:
            raise AssertionError(f"chart-docx: wrong chart values {values}")
        if ET.fromstring(z.read("ppt/slides/slide2.xml")).find(".//{*}tbl") is None:
            raise AssertionError("chart-docx: original table missing")
        for col, ser in zip("BC", series):
            refs = [f.text for f in ser.findall(".//{*}f")]
            expected = [f"Sheet1!${col}$1", "Sheet1!$A$2:$A$7", f"Sheet1!${col}$2:${col}$7"]
            if refs != expected:
                raise AssertionError(f"chart-docx: wrong formula addresses {refs}")
        external = data.find("{*}externalData")
        book_id = external.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        chart_rels = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
        links = ET.fromstring(z.read(chart_rels))
        book_rel = next(r for r in links if r.get("Id") == book_id and r.get("Type").endswith("/package"))
        book_path = posixpath.normpath(posixpath.join(posixpath.dirname(part), book_rel.get("Target"))).lstrip("/")
        types = ET.fromstring(z.read("[Content_Types].xml"))
        if (book_rel.get("TargetMode", "Internal") != "Internal" or not book_path.startswith("ppt/embeddings/")
                or not any(n.get("PartName") == "/" + book_path and n.get("ContentType").endswith(".spreadsheetml.sheet") for n in types)):
            raise AssertionError("chart-docx: expected internal xlsx relationship and content type")
        with zipfile.ZipFile(io.BytesIO(z.read(book_path))) as wb:
            wb_xml = ET.fromstring(wb.read("xl/workbook.xml"))
            if wb.testzip() or wb_xml.find(".//{*}sheet").get("name") != "Sheet1":
                raise AssertionError("chart-docx: invalid chart workbook")
            strings = []
            if "xl/sharedStrings.xml" in wb.namelist():
                strings = ["".join(si.itertext()) for si in ET.fromstring(wb.read("xl/sharedStrings.xml"))]
            cells = {}
            xml = ET.fromstring(wb.read("xl/worksheets/sheet1.xml"))
            for cell in xml.findall(".//{*}c"):
                value = cell.findtext("{*}v")
                if cell.get("t") == "s":
                    value = strings[int(value)]
                elif cell.get("t") == "inlineStr":
                    value = "".join(cell.find("{*}is").itertext())
                elif value is not None:
                    value = float(value)
                cells[cell.get("r")] = value
            expected = {"B1": "受理", "C1": "办结"}
            for i in range(6):
                expected.update({f"A{i+2}": f"{i+1}月", f"B{i+2}": values[0][i], f"C{i+2}": values[1][i]})
            if any(cells.get(k) != v for k, v in expected.items()) or xml.find(".//{*}f") is not None:
                raise AssertionError(f"chart-docx: unexpected worksheet contents {cells}")
        print("chart-docx: PASS (native line chart, linked workbook and original table)")
        # Exercise sparse numeric caches. Remove one point, keep a genuine zero next to it.
        sparse = directory / "sparse.pptx"
        nums = series[1].find("{*}val/{*}numRef/{*}numCache")
        nums.remove(nums.findall("{*}pt")[1])
        nums.findall("{*}pt")[1].find("{*}v").text = "0"
        with zipfile.ZipFile(sparse, "w", compression=zipfile.ZIP_DEFLATED) as out:
            for name in z.namelist():
                out.writestr(name, ET.tostring(data, encoding="utf-8") if name == part else z.read(name))
    result = directory / "handout.docx"
    convert("chart-pptx", sparse, result, 0)
    with zipfile.ZipFile(result) as z:
        doc = ET.fromstring(z.read("word/document.xml"))
        tables = doc.findall(".//{*}tbl")
        if len(tables) != 2 or not any("折线图数据" in (t.text or "") for t in doc.findall(".//{*}t")):
            raise AssertionError("chart-pptx: missing caption or table")
        rows = [["".join(t.text or "" for t in c.findall(".//{*}t")) for c in r.findall("{*}tc")]
                for r in tables[1].findall("{*}tr")]
        if (len(rows) != 7 or rows[0] != ["分类", "受理", "办结"] or rows[2] != ["2月", "142", ""]
                or rows[3] != ["3月", "135", "0"] or rows[6] != ["6月", "204", "196"]):
            raise AssertionError(f"chart-pptx: empty vs zero or alignment mismatch {rows}")

        def resolve(owner, ref, tail):
            rid = ref.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            path = posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")
            rels = ET.fromstring(z.read(path))
            link, = [r for r in rels if r.get("Id") == rid and r.get("Type").endswith("/" + tail)]
            if link.get("TargetMode", "Internal") != "Internal":
                raise AssertionError("chart-pptx: external data reference")
            return posixpath.normpath(posixpath.join(posixpath.dirname(owner), link.get("Target"))).lstrip("/")

        heading = next(p for p in doc.findall("{*}body/{*}p") if "第 3 页" in "".join(p.itertext()))
        if heading.find("{*}pPr/{*}pageBreakBefore") is None:
            raise AssertionError("chart-pptx: chart heading should start a new page after the long table")
        ref, = doc.findall(".//{*}inline/{*}graphic/{*}graphicData/{*}chart")
        chart_part = resolve("word/document.xml", ref, "chart")
        native = ET.fromstring(z.read(chart_part))
        book = resolve(chart_part, native.find("{*}externalData"), "package")
        types = {t.get("PartName"): t.get("ContentType") for t in ET.fromstring(z.read("[Content_Types].xml"))}
        if (not types["/" + chart_part].endswith(".drawingml.chart+xml")
                or not types["/" + book].endswith(".spreadsheetml.sheet")
                or any("/media/" in k for k in z.namelist()) or z.testzip()):
            raise AssertionError("chart-pptx: invalid chart content type or serialized preview")
        line = native.find(".//{*}lineChart")
        if (native.find("{*}chart/{*}dispBlanksAs").get("val") != "gap" or line.find("{*}smooth").get("val") != "0"
                or any(ser.find("{*}smooth").get("val") != "0" for ser in line.findall("{*}ser"))):
            raise AssertionError("chart-pptx: Word must leave gaps and use straight segments")
        _, second = line.findall("{*}ser")
        vals = second.find("{*}val/{*}numRef")
        points = {int(pt.get("idx")): float(pt.findtext("{*}v")) for pt in vals.findall("{*}numCache/{*}pt")}
        if (points != {0: 120, 2: 0, 3: 159, 4: 182, 5: 196} or vals.findtext("{*}f") != "Sheet1!$C$2:$C$7"
                or vals.find("{*}numCache/{*}ptCount").get("val") != "6"):
            raise AssertionError(f"chart-pptx: shifted chart points {points}")
        with zipfile.ZipFile(io.BytesIO(z.read(book))) as wb:
            sheet = ET.fromstring(wb.read("xl/worksheets/sheet1.xml"))
            cells = {cell.get("r"): cell.findtext("{*}v") for cell in sheet.findall(".//{*}c")}
            if (cells.get("C3") is not None or float(cells["C4"]) != 0 or float(cells["C7"]) != 196
                    or float(cells["B7"]) != 204 or sheet.find(".//{*}f") is not None or wb.testzip()):
                raise AssertionError(f"chart-pptx: shifted embedded worksheet {cells}")
        print("chart-pptx: PASS (native chart, workbook and editable table agree on blank and zero)")
    before = result.read_bytes()
    script = directory / "chart-pdf.txt"
    script.write_text(f"wait 1200\n{PDF_CLICK}wait 650\nkeydown 13 0\nkeyup 13 0\nwait 1600\nquit\n", encoding="ascii")
    launch(exe, [result], server, "chart-pdf", directory, script, cwd=directory)
    pdf = result.with_suffix(".pdf").read_bytes()
    if (server.requests or result.read_bytes() != before or not chart_preview_matches(result, pdf)
            or not pdf.rstrip().endswith(b"%%EOF")):
        raise AssertionError("chart-pdf: missing preview, changed source or unexpected request")
    if output:
        shutil.copyfile(result.with_suffix(".pdf"), output / "chart-handout.pdf")
    print("chart-pdf: PASS (reopened native drawing rendered in PDF, no requests)")


def run_word_selection(exe, server, directory, output=None):
    directory.mkdir()
    source = directory / "source.docx"
    shutil.copyfile(ROOT / "examples/Office-chart-handout.docx", source)
    original = source.read_bytes()

    def apply(name, events):
        script = directory / (name + ".txt")
        script.write_text("wait 1150\n" + events + "wait 400\nkeydown 83 3\nkeyup 83 3\nwait 650\n"
                          "keydown 65 1\nkeyup 65 1\n" + f"type {name}.docx\nwait 350\n"
                          "keydown 13 0\nkeyup 13 0\nwait 1300\nquit\n", encoding="ascii")
        launch(exe, [source], server, name, directory, script, cwd=directory)
        saved = directory / (name + ".docx")
        if source.read_bytes() != original or server.requests:
            raise AssertionError(f"{name}: source changed or model contacted")
        with zipfile.ZipFile(source) as before, zipfile.ZipFile(saved) as after:
            xml = ET.fromstring(after.read("word/document.xml"))
            old = ET.fromstring(before.read("word/document.xml"))
            def texts(doc):
                return ["".join(t.text or "" for t in p.findall(".//{*}t")) for p in doc.findall(".//{*}p")]
            if (texts(xml) != texts(old) or after.testzip() or any(before.read(n) != after.read(n)
                    for n in before.namelist() if n.startswith(("word/charts/", "word/embeddings/")))):
                raise AssertionError(f"{name}: formatting altered text, chart or workbook")
        if output:
            shutil.copyfile(saved, output / saved.name)
        return xml

    def runs(para, prop):
        return [r.findtext("{*}t") for r in para.findall("{*}r") if r.find("{*}rPr/{*}" + prop) is not None]

    # UiDriver event kinds 2/3 are pointer down/up. Apply italic via the floating bar,
    # undo and redo, double-click a CJK phrase, triple-click a paragraph, then drag backwards in a cell.
    doc = apply("selected", "move 447 547\nev 2 447 547 0 0 0\nmove 479 547\nmove 542 547\nev 3 542 547 0 0 0\n"
                "wait 350\nclick 442 485\nwait 350\nmove 610 578\nkeydown 90 1\nkeyup 90 1\nwait 300\n"
                "keydown 89 1\nkeyup 89 1\nwait 350\nclick 523 653\nwait 75\nclick 523 653\nwait 350\n"
                "keydown 85 1\nkeyup 85 1\nwait 400\nclick 523 746\nclick 523 746\nclick 523 746\nwait 350\n"
                "keydown 73 1\nkeyup 73 1\nwait 400\nmove 705 911\nev 2 705 911 0 0 0\nmove 680 911\n"
                "move 650 911\nev 3 650 911 0 0 0\nwait 300\nclick 595 849\n")
    paras = doc.findall("{*}body/{*}p")
    cells = doc.findall(".//{*}tbl/{*}tr/{*}tc/{*}p")
    # The dictionary separates 客户服务 from 月报. The second word must remain unformatted.
    if (runs(paras[0], "i") != ["讲义"] or runs(paras[1], "u") != ["客户服务"]
            or runs(paras[2], "i") != ["第 2 页　上半年工单处理量（件）"]
            or [v for p in cells for v in runs(p, "u")] != ["128"]):
        raise AssertionError("word-selection: unexpected run boundaries or lost selection")
    print("word-selection: PASS (partial title, double and triple click, reverse cell drag, undo/redo)")

    # Hold still at the bottom edge. A single pointer move must keep scrolling until page two.
    # Scrolling progresses per rendered frame. Allow a slow software-rendered
    # desktop to reach page two without injecting a second move or a wheel event.
    doc = apply("cross-page", "move 360 548\nev 2 360 548 0 0 0\nmove 1000 1178\nwait 7800\n"
                "ev 3 1000 1178 0 0 0\nwait 350\nkeydown 85 1\nkeyup 85 1\n")
    paras = doc.findall("{*}body/{*}p")
    if not runs(paras[0], "u") or not runs(paras[3], "u") or doc.findall(".//{*}tbl//{*}rPr/{*}u"):
        raise AssertionError("word-cross-page: selection did not span both pages or changed a table")
    print("word-cross-page: PASS (stationary pointer autoscroll, both pages formatted, tables untouched)")

    # The 80 px row includes 180 twips of vertical padding. At 150%, a 40 px drag
    # sets the minimum content height to (80 + 40) * 10 - 180 = 1020 twips.
    # First resize the pair, then the row. Undo the row, cancel an unrelated drag and
    # click a divider without moving. Neither action may consume the pending redo.
    doc = apply("resized", "move 638 911\nev 2 638 911 0 0 0\nmove 660 911\nmove 698 911\nev 3 698 911 0 0 0\n"
                "wait 350\nmove 760 963\nev 2 760 963 0 0 0\nmove 760 1003\nev 3 760 1003 0 0 0\n"
                "wait 350\nkeydown 90 1\nkeyup 90 1\nwait 350\nmove 916 911\nev 2 916 911 0 0 0\n"
                "move 850 911\nwait 200\nkeydown 27 0\nkeyup 27 0\nev 3 850 911 0 0 0\nwait 250\n"
                "click 698 911\nwait 250\nkeydown 89 1\nkeyup 89 1\n")
    ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    tables = doc.findall("{*}body/{*}tbl")
    if len(tables) != 2:
        raise AssertionError("word-resize: table count changed")
    for index, table in enumerate(tables):
        grid = [int(n.get(ns + "w")) for n in table.findall("{*}tblGrid/{*}gridCol")]
        expected = [3369, 2168, 2769] if index == 0 else [2769, 2768, 2769]
        rows = table.findall("{*}tr")
        if grid != expected or not rows or rows[0].find("{*}trPr/{*}tblHeader") is None:
            raise AssertionError(f"word-resize: unexpected grid or missing header {index} {grid}")
        for r, row in enumerate(rows):
            widths = [int(n.get(ns + "w")) for n in row.findall("{*}tc/{*}tcPr/{*}tcW")]
            height = row.find("{*}trPr/{*}trHeight")
            actual = None if height is None else (height.get(ns + "val"), height.get(ns + "hRule"))
            if widths != grid or actual != (("1020", "atLeast") if index == 0 and r == 1 else None):
                raise AssertionError(f"word-resize: cell widths or row height changed {index} {r} {widths} {actual}")
    print("word-resize: PASS (pair, height, cancel, no-op, undo/redo, header and independent table)")

    # Reopen the saved file in a fresh editor. Both handles have moved. Shrink the
    # row and reverse the column edit, then undo only the column gesture.
    source = directory / "resized.docx"
    original = source.read_bytes()
    doc = apply("resized-again", "move 760 1003\nev 2 760 1003 0 0 0\nmove 760 983\nev 3 760 983 0 0 0\n"
                "wait 350\nmove 698 911\nev 2 698 911 0 0 0\nmove 638 911\nev 3 638 911 0 0 0\n"
                "wait 350\nkeydown 90 1\nkeyup 90 1\n")
    table = doc.find("{*}body/{*}tbl")
    grid = [int(n.get(ns + "w")) for n in table.findall("{*}tblGrid/{*}gridCol")]
    heights = [int(n.get(ns + "val")) for n in table.findall("{*}tr/{*}trPr/{*}trHeight")]
    if grid != [3369, 2168, 2769] or heights != [820]:
        raise AssertionError(f"word-resize-reopen: unexpected {grid} {heights}")
    print("word-resize-reopen: PASS (new boundary positions, shrink, one undo per gesture)")

    def check_size(doc, expected, height):
        tables = doc.findall("{*}body/{*}tbl")
        if len(tables) != 2:
            raise AssertionError("Expected two independent tables")
        for i, table in enumerate(tables):
            grid = [int(n.get(ns + "w")) for n in table.findall("{*}tblGrid/{*}gridCol")]
            if grid != (expected if i == 0 else [2769, 2768, 2769]):
                raise AssertionError(f"unexpected table {i} grid {grid}")
            for j, row in enumerate(table.findall("{*}tr")):
                sizes = [int(n.get(ns + "w")) for n in row.findall("{*}tc/{*}tcPr/{*}tcW")]
                h = row.find("{*}trPr/{*}trHeight")
                actual = None if h is None else (h.get(ns + "val"), h.get(ns + "hRule"))
                want = (str(height), "atLeast") if height and i == 0 and j == 1 else None
                if sizes != grid or actual != want:
                    raise AssertionError(f"table {i} row {j} got {sizes} {actual}, expected {grid} {want}")

    # Invalid width must select the original input without discarding the pending height.
    source = directory / "source.docx"
    original = source.read_bytes()
    dialog = "keydown 84 3\nkeyup 84 3\nwait 650\nredraw full\n"
    enter = "keydown 13 0\nkeyup 13 0\nwait 350\n"
    undo = "keydown 90 1\nkeyup 90 1\nwait 350\n"
    redo = "keydown 89 1\nkeyup 89 1\nwait 350\n"
    doc = apply("precise", "click 466 915\nwait 350\n" + dialog + "type 99\nkeydown 9 0\nkeyup 9 0\nwait 200\n"
                "type 2.54\nwait 250\n" + enter + "type 6.35\nwait 200\n" + enter + undo + dialog +
                "type 4.2\nkeydown 27 0\nkeyup 27 0\nwait 300\n" + redo)
    check_size(doc, [3600, 1937, 2769], 1440)
    print("word-precise: PASS (keyboard, invalid width recovery, height retained, cancel, undo/redo)")
    source = directory / "precise.docx"
    original = source.read_bytes()
    doc = apply("balanced", "click 466 915\nwait 350\nclick 1815 572\nwait 350\n" + undo + redo +
                "click 1647 572\nwait 400\nclick 807 675\nwait 350\nclick 913 675\nwait 350\n")
    check_size(doc, [2769, 2768, 2769], None)
    print("word-distribute: PASS (sidebar, equal widths, reset automatic height, original total width)")


    # No extra click in the document before typing, undoing or saving. This also
    # checks that changing cells preserves the manually selected design tab.
    source = directory / "source.docx"
    original = source.read_bytes()
    doc = apply("ribbon", "click 466 915\nwait 350\nclick 64 206\nwait 500\ntype 6.35\nwait 250\n" + enter +
                "click 780 915\nwait 350\nclick 1480 208\nwait 300\nclick 642 130\nwait 300\n"
                "click 336 206\nwait 300\nkeydown 27 0\nkeyup 27 0\nwait 250\nclick 336 206\nwait 300\n"
                "click 422 365\nwait 350\nclick 1015 915\nwait 300\nclick 704 195\nwait 300\n"
                "click 429 202\nwait 250\n" + undo + "click 1062 206\nwait 300\n" + undo + redo)
    check_size(doc, [3600, 1937, 2769], None)
    first, second = doc.findall("{*}body/{*}tbl")
    props = first.findall("{*}tr")[1].findall("{*}tc/{*}tcPr")
    if (first.find("{*}tr/{*}trPr/{*}tblHeader") is not None
            or second.find("{*}tr/{*}trPr/{*}tblHeader") is None
            or props[1].find("{*}vAlign").get(ns + "val") != "bottom"
            or [p.find("{*}shd").get(ns + "fill") for p in props[1:]] != ["FFE699", "E6F6EE"]):
        raise AssertionError("word-ribbon: incorrect cell formatting or header flag")
    print("word-ribbon: PASS (dialog focus, alignment, Esc, palette, quick color, clear, undo/redo, header)")

    doc = apply("headers", "click 466 915\nwait 450\nclick 267 208\nwait 500\nclick 642 130\nwait 350\n"
                "click 1173 206\nwait 450\n" + undo + redo)
    first, second = doc.findall("{*}body/{*}tbl")
    rows = first.findall("{*}tr")
    assert [i for i, r in enumerate(rows) if r.find("{*}trPr/{*}tblHeader") is not None] == [0, 1]
    heights = [r.find("{*}trPr/{*}trHeight") for r in rows]
    assert all(h is not None and h.get(ns + "hRule") == "atLeast" for h in heights)
    assert len({h.get(ns + "val") for h in heights}) == 1
    assert second.find(".//{*}trHeight") is None
    print("word-headers: PASS (two repeating rows, equal minimum heights, undo/redo and independent second table)")


def run_word_edits(exe, server, directory, output=None):
    directory.mkdir()
    original = ROOT / "examples/Office-chart-handout.docx"
    source = Path(shutil.copyfile(original, directory / "source.docx"))
    def run(kind, src, steps):
        before = src.read_bytes()
        script = directory / f"{kind}.txt"
        script.write_text("wait 1100\n" + steps + "wait 1300\nquit\n", encoding="ascii")
        launch(exe, [src], server, kind, directory, script, cwd=directory)
        if src.read_bytes() != before or server.requests:
            raise AssertionError(f"{kind}: original changed or model contacted")

    def save(name):
        return ("keydown 83 3\nkeyup 83 3\nwait 650\nkeydown 65 1\nkeyup 65 1\n"
                f"type {name}\nwait 350\nkeydown 13 0\nkeyup 13 0\n")

    open_chart = "click 216 130\nwait 350\nclick 605 203\nwait 600\n"
    cell = "click 890 829\nkeydown 65 1\nkeyup 65 1\n"
    enter = "keydown 13 0\nkeyup 13 0\nwait 650\n"
    undo_redo = "keydown 90 1\nkeyup 90 1\nwait 400\nkeydown 89 1\nkeyup 89 1\nwait 450\n"
    run("word-edit", source, open_chart + cell + "type 231.75\nwait 350\n" + enter + undo_redo
        + "click 810 681\nwait 450\n" + cell + "type 999\nkeydown 27 0\nkeyup 27 0\nwait 400\n" + save("edited.docx"))
    edited = directory / "edited.docx"
    chart = "word/charts/chart1.xml"
    book = "word/embeddings/ZanChartData1.xlsx"
    with zipfile.ZipFile(edited) as doc, zipfile.ZipFile(source) as orig:
        rows = ET.fromstring(doc.read("word/document.xml")).findall(".//{*}tbl")
        tables = [t.findall("{*}tr")[6].findall("{*}tc")[1].findtext(".//{*}t") for t in rows]
        points = ET.fromstring(doc.read(chart)).findall(".//{*}lineChart/{*}ser/{*}val/{*}numRef/{*}numCache/{*}pt")
        if (tables != ["204", "204"] or [float(pt.findtext("{*}v")) for pt in points] !=
                [128, 142, 135, 168, 179, 231.75, 120, 139, 140, 159, 182, 196] or doc.testzip()):
            raise AssertionError("word-edit: wrong series, cancel or document tables")
        for name in ("word/styles.xml", "word/footer1.xml", "word/charts/_rels/chart1.xml.rels"):
            if doc.read(name) != orig.read(name):
                raise AssertionError(f"word-edit: unexpected changes in {name}")
        with zipfile.ZipFile(io.BytesIO(doc.read(book))) as wb:
            sheet = ET.fromstring(wb.read("xl/worksheets/sheet1.xml"))
            if float(sheet.findtext(".//{*}c[@r='B7']/{*}v")) != 231.75 or wb.testzip():
                raise AssertionError("word-edit: chart and workbook disagree")
    print("word-edit: PASS (B7=231.75, undo/redo, cancel, two tables unchanged)")
    run("word-insert", edited, "click 216 130\nwait 350\nclick 507 203\nwait 600\n"
        "click 1245 830\nwait 650\n" + undo_redo + save("inserted.docx"))
    inserted = directory / "inserted.docx"
    with zipfile.ZipFile(edited) as before, zipfile.ZipFile(inserted) as after:
        xml = ET.fromstring(after.read("word/document.xml"))
        ids = [node.get("id") for node in xml.findall(".//{*}docPr")]
        if (len(ids) != 2 or len(set(ids)) != 2 or len(xml.findall(".//{*}chart")) != 2
                or after.read(chart) != before.read(chart) or after.read(book) != before.read(book)
                or len([n for n in after.namelist() if n.endswith(".xlsx")]) != 2 or after.testzip()):
            raise AssertionError("word-insert: missing native drawing, duplicate ID or damaged sibling")
    print("word-insert: PASS (second native drawing, original chart and worksheet byte-identical)")
    run("word-edit-pdf", edited, PDF_CLICK + "wait 700\n" + enter)
    pdf = edited.with_suffix(".pdf")
    if not chart_preview_matches(edited, pdf.read_bytes()):
        raise AssertionError("word-edit-pdf: missing chart")
    if output:
        for path in (edited, inserted, pdf):
            shutil.copyfile(path, output / path.name)
    print("word-edit-pdf: PASS (reopened desktop export)")

    # Guard against rebuilding an externally edited or shared workbook from cached values.
    def replace_part(data, part, transform):
        output_zip = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(output_zip, "w") as dest:
            before = src.read(part)
            after = transform(before)
            if before == after:
                raise AssertionError(f"test fixture not modified: {part}")
            for name in src.namelist():
                dest.writestr(name, after if name == part else src.read(name))
        return output_zip.getvalue()

    def with_formula(data):
        return replace_part(data, "xl/worksheets/sheet1.xml", lambda xml: xml.replace(
            b'<c r="B7"><v>204', b'<c r="B7"><f>200+4</f><v>204'))

    def shared(data):
        link = (b'<Relationship Id="rIdShared" Type="http://schemas.openxmlformats.org/'
                b'officeDocument/2006/relationships/package" Target="embeddings/ZanChartData1.xlsx"/>')
        return data.replace(b"</Relationships>", link + b"</Relationships>")

    for key, part, transform in (("formula", book, with_formula), ("shared", "word/_rels/document.xml.rels", shared)):
        protected = directory / f"{key}.docx"
        protected.write_bytes(replace_part(source.read_bytes(), part, transform))
        saved = directory / f"{key}-saved.docx"
        # Try changing the chart title, then focus the document for Save As even if the panel was refused.
        run(f"word-{key}", protected, open_chart + "click 830 487\ntype TitleChange\n" + enter
            + "click 498 557\nwait 350\n" + save(saved.name))
        with zipfile.ZipFile(protected) as before, zipfile.ZipFile(saved) as after:
            if any(before.read(name) != after.read(name) for name in (book, chart)) or after.testzip():
                raise AssertionError(f"word-{key}: protected chart or workbook changed")
            if key == "shared" and b'rIdShared' not in after.read(part):
                raise AssertionError("word-shared: lost extra workbook reference")
        print(f"word-{key}: PASS (chart and workbook preserved)")


def run_pdf_exports(exe, server, directory, output=None):
    # Start a fresh editor for each action. A dismissed dialog is not evidence of a successful export.
    directory.mkdir(exist_ok=True)
    for name, pages in (("Office-speaker.docx", 2), ("Office-review.pptx", 4)):
        for mode, action in (("click", "click 1175 885"), ("enter", "keydown 13 0\nkeyup 13 0")):
            kind = f"pdf-{Path(name).suffix[1:]}-{mode}"
            case = directory / kind
            case.mkdir()
            source = ROOT / "examples" / name
            copy = case / name
            shutil.copyfile(source, copy)
            script = case / "export.txt"
            script.write_text(f"wait 950\n{PDF_CLICK}wait 650\n{action}\nwait 1400\nquit\n", encoding="ascii")
            launch(exe, [copy], server, kind, case, script)
            if server.requests or copy.read_bytes() != source.read_bytes():
                raise AssertionError(f"{kind}: unexpected request or changed source")
            target = copy.with_suffix(".pdf")
            if not target.is_file():
                raise AssertionError(f"{kind}: export did not create {target.name}")
            data = target.read_bytes()
            if (not data.startswith(b"%PDF-") or not data.rstrip().endswith(b"%%EOF")
                    or len(re.findall(rb"/Type\s*/Page\b", data)) != pages):
                raise AssertionError(f"{kind}: expected a complete {pages}-page PDF")
            if output:
                shutil.copyfile(target, output / f"{kind}.pdf")
            print(f"{kind}: PASS ({pages} pages, original unchanged, no requests)")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("exe", type=Path)
    suite = parser.add_mutually_exclusive_group()
    suite.add_argument("--pdf-only", action="store_true", help="only exercise the four desktop PDF exports")
    suite.add_argument("--fields", action="store_true", help="also exercise field buttons at 1920x1182, 150%% DPI")
    parser.add_argument("--pdf-output", type=Path, help="save desktop exports in a new directory for verify_doc_pdf.py")
    args = parser.parse_args()
    if args.pdf_output:
        if not (args.fields or args.pdf_only):
            parser.error("--pdf-output requires --fields or --pdf-only")
        args.pdf_output.mkdir(parents=True)
    with ThreadingHTTPServer(("127.0.0.1", 0), Responder) as server, tempfile.TemporaryDirectory() as tmp:
        server.requests = []
        worker = threading.Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            if not args.pdf_only:
                for kind in CASES:
                    run_case(args.exe.resolve(), server, kind, Path(tmp) / kind)
            if args.fields:
                run_fields(args.exe.resolve(), server, Path(tmp) / "fields")
                run_rule_editor(args.exe.resolve(), server, Path(tmp) / "rules")
                run_update_queue(args.exe.resolve(), server, Path(tmp) / "queue")
                run_branches(args.exe.resolve(), server, Path(tmp) / "branches")
                run_briefings(args.exe.resolve(), server, Path(tmp) / "briefings")
                run_picture_conversion(args.exe.resolve(), server, Path(tmp) / "pictures")
                run_chart_conversion(args.exe.resolve(), server, Path(tmp) / "charts", args.pdf_output)
                run_word_selection(args.exe.resolve(), server, Path(tmp) / "word-selection", args.pdf_output)
                run_word_edits(args.exe.resolve(), server, Path(tmp) / "word-edits", args.pdf_output)
            if args.fields or args.pdf_only:
                run_pdf_exports(args.exe.resolve(), server, Path(tmp) / "exports", args.pdf_output)
        finally:
            server.shutdown()
            worker.join()


if __name__ == "__main__":
    main()
