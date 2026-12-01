from __future__ import annotations

import json
import importlib.util
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


class MCPProcess:
    def __init__(self) -> None:
        env = os.environ.copy()
        env["PYTHONPATH"] = str(ROOT / "src")
        self.process = subprocess.Popen(
            [sys.executable, "-m", "doc_analysis_mcp"],
            cwd=ROOT,
            env=env,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
        )

    def request(self, request_id: int, method: str, params=None):
        assert self.process.stdin is not None
        assert self.process.stdout is not None
        payload = {
            "jsonrpc": "2.0",
            "id": request_id,
            "method": method,
            "params": params or {},
        }
        self.process.stdin.write(json.dumps(payload, ensure_ascii=False) + "\n")
        self.process.stdin.flush()
        line = self.process.stdout.readline()
        if not line:
            stderr = self.process.stderr.read() if self.process.stderr else ""
            raise AssertionError(f"MCP server exited without a response: {stderr}")
        return json.loads(line)

    def close(self) -> None:
        if self.process.stdin:
            self.process.stdin.close()
        try:
            self.process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            self.process.kill()
            self.process.wait(timeout=5)
        finally:
            if self.process.stdout:
                self.process.stdout.close()
            if self.process.stderr:
                self.process.stderr.close()


class MCPServerTests(unittest.TestCase):
    def setUp(self) -> None:
        self.server = MCPProcess()
        response = self.server.request(
            1,
            "initialize",
            {
                "protocolVersion": "2025-11-25",
                "capabilities": {},
                "clientInfo": {"name": "test", "version": "1"},
            },
        )
        self.assertEqual(response["result"]["serverInfo"]["name"], "doc-analysis-mcp")
        assert self.server.process.stdin is not None
        self.server.process.stdin.write(
            json.dumps({"jsonrpc": "2.0", "method": "notifications/initialized"}) + "\n"
        )
        self.server.process.stdin.flush()

    def tearDown(self) -> None:
        self.server.close()

    def tool_call(self, request_id: int, name: str, arguments):
        response = self.server.request(
            request_id,
            "tools/call",
            {"name": name, "arguments": arguments},
        )
        self.assertIn("result", response)
        return response["result"]

    def test_tools_resources_and_prompts(self) -> None:
        tools = self.server.request(2, "tools/list")["result"]["tools"]
        names = {tool["name"] for tool in tools}
        self.assertEqual(
            names,
            {"doc_prepare", "doc_map", "doc_extract", "doc_guide", "doc_health"},
        )

        resources = self.server.request(3, "resources/list")["result"]["resources"]
        self.assertIn("doc-analysis://skill", {item["uri"] for item in resources})

        prompts = self.server.request(4, "prompts/list")["result"]["prompts"]
        self.assertEqual(prompts[0]["name"], "doc_analysis")

    def test_health(self) -> None:
        result = self.tool_call(5, "doc_health", {})
        self.assertFalse(result["isError"])
        health = json.loads(result["content"][0]["text"])
        self.assertEqual(health["server"], "doc-analysis-mcp")
        self.assertTrue(health["assets"]["skill"])

    def test_markdown_map_and_extract(self) -> None:
        content = """# 第一部分

这是第一段正文。

## 结论

样本量为 128。
"""
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sample.md"
            path.write_text(content, encoding="utf-8")
            mapped = self.tool_call(
                6,
                "doc_map",
                {"path": str(path), "format": "json"},
            )
            self.assertFalse(mapped["isError"])
            data = json.loads(mapped["content"][0]["text"])
            self.assertEqual(data["kind"], "text")
            self.assertGreaterEqual(len(data["sections"]), 2)

            extracted = self.tool_call(
                7,
                "doc_extract",
                {"path": str(path), "find": "128", "context": 1},
            )
            self.assertFalse(extracted["isError"])
            self.assertIn("样本量为 128", extracted["content"][0]["text"])

    @unittest.skipUnless(
        all(
            importlib.util.find_spec(module) is not None
            for module in ("docx", "pptx", "openpyxl")
        ),
        "Office parser dependencies are not installed",
    )
    def test_office_formats(self) -> None:
        from docx import Document
        from openpyxl import Workbook
        from pptx import Presentation

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)

            docx_path = root / "sample.docx"
            document = Document()
            document.add_heading("研究结论", level=1)
            document.add_paragraph("样本量为 128，数据来自内部系统。")
            table = document.add_table(rows=2, cols=2)
            table.cell(0, 0).text = "指标"
            table.cell(0, 1).text = "数值"
            table.cell(1, 0).text = "样本量"
            table.cell(1, 1).text = "128"
            document.save(docx_path)

            pptx_path = root / "sample.pptx"
            presentation = Presentation()
            slide = presentation.slides.add_slide(presentation.slide_layouts[1])
            slide.shapes.title.text = "项目进展"
            slide.placeholders[1].text = "完成第一阶段验证。"
            presentation.save(pptx_path)

            xlsx_path = root / "sample.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "指标"
            sheet.append(["指标", "数值"])
            sheet.append(["样本量", 128])
            workbook.save(xlsx_path)

            for request_id, path, kind in (
                (8, docx_path, "docx"),
                (9, pptx_path, "pptx"),
                (10, xlsx_path, "xlsx"),
            ):
                result = self.tool_call(
                    request_id,
                    "doc_map",
                    {"path": str(path), "format": "json"},
                )
                self.assertFalse(result["isError"], result["content"][0]["text"])
                data = json.loads(result["content"][0]["text"])
                self.assertEqual(data["kind"], kind)

            extracted = self.tool_call(
                11,
                "doc_extract",
                {"path": str(docx_path), "search": "128"},
            )
            self.assertFalse(extracted["isError"])
            self.assertIn("命中", extracted["content"][0]["text"])


if __name__ == "__main__":
    unittest.main()
