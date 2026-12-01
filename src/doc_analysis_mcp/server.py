#!/usr/bin/env python3
"""A dependency-free MCP stdio server for structured document analysis."""

from __future__ import annotations

import argparse
import importlib.metadata
import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Any, BinaryIO

from . import __version__


SERVER_NAME = "doc-analysis-mcp"
PROTOCOL_VERSION = "2025-11-25"
ASSET_DIR = Path(__file__).resolve().parent / "assets"
SCRIPT_DIR = ASSET_DIR / "scripts"
SKILL_PATH = ASSET_DIR / "SKILL.md"
REFERENCE_DIR = ASSET_DIR / "references"

MAP_EXTENSIONS = {".docx", ".pptx", ".xlsx", ".md", ".markdown", ".txt"}
EXTRACT_EXTENSIONS = {".docx", ".pptx", ".md", ".markdown", ".txt"}


class ToolError(RuntimeError):
    """An expected failure that should be reported to the calling agent."""


def _resource(uri: str, name: str, description: str, path: Path) -> dict[str, Any]:
    return {
        "uri": uri,
        "name": name,
        "description": description,
        "mimeType": "text/markdown",
        "path": path,
    }


RESOURCES = [
    _resource(
        "doc-analysis://skill",
        "doc-analysis skill",
        "Complete document-analysis workflow and anti-patterns.",
        SKILL_PATH,
    ),
    _resource(
        "doc-analysis://references/analysis-lenses",
        "Analysis lenses",
        "What to inspect for papers, policy documents, technical reports, contracts, and presentations.",
        REFERENCE_DIR / "analysis-lenses.md",
    ),
    _resource(
        "doc-analysis://references/extraction",
        "Evidence extraction",
        "How to quote, locate, and grade evidence.",
        REFERENCE_DIR / "extraction.md",
    ),
    _resource(
        "doc-analysis://references/output-templates",
        "Output templates",
        "Templates for memos, reviews, reading reports, comparisons, and evidence tables.",
        REFERENCE_DIR / "output-templates.md",
    ),
]


TOOLS = [
    {
        "name": "doc_prepare",
        "title": "Prepare a document for analysis",
        "description": (
            "Build a structural map and return the required evidence-first workflow. "
            "Use this first for any document analysis task."
        ),
        "inputSchema": {
            "type": "object",
            "additionalProperties": False,
            "required": ["path"],
            "properties": {
                "path": {
                    "type": "string",
                    "description": "Absolute path, or a path relative to the MCP server process.",
                },
                "maxHeadings": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 500,
                    "default": 80,
                    "description": "Maximum headings/sections shown in the map.",
                },
            },
        },
    },
    {
        "name": "doc_map",
        "title": "Build a document structure map",
        "description": (
            "Map headings, paragraph ranges, character counts, tables, images, and structural warnings. "
            "Supports .docx, .pptx, .xlsx, .md, .markdown, and .txt."
        ),
        "inputSchema": {
            "type": "object",
            "additionalProperties": False,
            "required": ["path"],
            "properties": {
                "path": {"type": "string"},
                "maxHeadings": {
                    "type": "integer",
                    "minimum": 1,
                    "maximum": 500,
                    "default": 80,
                },
                "format": {
                    "type": "string",
                    "enum": ["markdown", "json"],
                    "default": "markdown",
                },
            },
        },
    },
    {
        "name": "doc_extract",
        "title": "Extract source text and tables",
        "description": (
            "Extract exact source text by paragraph/page range or keyword, or dump tables. "
            "Supports .docx, .pptx, .md, .markdown, and .txt. Paragraph numbers match doc_map."
        ),
        "inputSchema": {
            "type": "object",
            "additionalProperties": False,
            "required": ["path"],
            "properties": {
                "path": {"type": "string"},
                "start": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "Start paragraph/page, inclusive.",
                },
                "end": {
                    "type": "integer",
                    "minimum": 0,
                    "description": "End paragraph/page, inclusive.",
                },
                "find": {
                    "type": "string",
                    "description": "Return matching blocks plus surrounding context.",
                },
                "search": {
                    "type": "string",
                    "description": "Return only matching paragraph/page numbers.",
                },
                "context": {
                    "type": "integer",
                    "minimum": 0,
                    "maximum": 20,
                    "default": 1,
                    "description": "Context blocks around keyword matches.",
                },
                "tables": {
                    "type": "boolean",
                    "default": False,
                    "description": "Dump all tables for supported formats.",
                },
            },
        },
    },
    {
        "name": "doc_guide",
        "title": "Read the document-analysis guide",
        "description": (
            "Return the bundled Skill guide or a specific reference for agents that do not "
            "support MCP resources or prompts."
        ),
        "inputSchema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {
                "section": {
                    "type": "string",
                    "enum": ["skill", "lenses", "extraction", "templates"],
                    "default": "skill",
                },
            },
        },
    },
    {
        "name": "doc_health",
        "title": "Check document-analysis runtime",
        "description": (
            "Report Python, parser dependencies, bundled scripts, and supported formats. "
            "Run this when a document tool fails."
        ),
        "inputSchema": {
            "type": "object",
            "additionalProperties": False,
            "properties": {},
        },
    },
]


def _content(text: str, *, error: bool = False) -> dict[str, Any]:
    return {
        "content": [{"type": "text", "text": text}],
        "isError": error,
    }


def _json_content(value: Any) -> dict[str, Any]:
    return _content(json.dumps(value, ensure_ascii=False, indent=2))


def _path_arg(value: Any) -> Path:
    if not isinstance(value, str) or not value.strip():
        raise ToolError("path must be a non-empty string")
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = Path.cwd() / path
    path = path.resolve()
    if not path.exists():
        raise ToolError(f"File not found: {path}")
    if not path.is_file():
        raise ToolError(f"Not a file: {path}")
    return path


def _require_extension(path: Path, supported: set[str]) -> None:
    extension = path.suffix.lower()
    if extension == ".pdf":
        raise ToolError(
            "PDF text extraction is intentionally not bundled. Render target pages to images "
            "with an Office/PDF tool, then cite page numbers and note image-based reading."
        )
    if extension not in supported:
        raise ToolError(
            f"Unsupported format {extension or '(none)'}; supported: {', '.join(sorted(supported))}"
        )


def _run_script(script: Path, args: list[str], timeout: int = 120) -> str:
    if not script.is_file():
        raise ToolError(f"Bundled script is missing: {script}")
    try:
        completed = subprocess.run(
            [sys.executable, str(script), *args],
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=timeout,
            check=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ToolError(f"Document parser timed out after {timeout}s") from exc
    stdout = completed.stdout.decode("utf-8", errors="replace").strip()
    stderr = completed.stderr.decode("utf-8", errors="replace").strip()
    if completed.returncode != 0:
        detail = stdout or stderr or f"exit code {completed.returncode}"
        raise ToolError(detail)
    return stdout


def _read_asset(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8")
    except OSError as exc:
        raise ToolError(f"Cannot read bundled resource {path.name}: {exc}") from exc


def tool_doc_map(args: dict[str, Any]) -> dict[str, Any]:
    path = _path_arg(args.get("path"))
    _require_extension(path, MAP_EXTENSIONS)
    max_headings = args.get("maxHeadings", 80)
    if not isinstance(max_headings, int) or not 1 <= max_headings <= 500:
        raise ToolError("maxHeadings must be an integer from 1 to 500")
    output_format = args.get("format", "markdown")
    if output_format not in {"markdown", "json"}:
        raise ToolError("format must be 'markdown' or 'json'")
    cli = [str(path), "--max-headings", str(max_headings)]
    if output_format == "json":
        cli.append("--json")
    return _content(_run_script(SCRIPT_DIR / "doc_map.py", cli))


def tool_doc_extract(args: dict[str, Any]) -> dict[str, Any]:
    path = _path_arg(args.get("path"))
    _require_extension(path, EXTRACT_EXTENSIONS)
    cli = [str(path)]
    modes = 0

    start = args.get("start")
    end = args.get("end")
    if start is not None or end is not None:
        modes += 1
        if start is None:
            raise ToolError("start is required when end is provided")
        if not isinstance(start, int) or start < 0:
            raise ToolError("start must be a non-negative integer")
        if end is not None and (not isinstance(end, int) or end < start):
            raise ToolError("end must be an integer greater than or equal to start")
        cli.extend(["--from", str(start)])
        if end is not None:
            cli.extend(["--to", str(end)])

    if args.get("find") is not None:
        modes += 1
        find = args["find"]
        if not isinstance(find, str) or not find.strip():
            raise ToolError("find must be a non-empty string")
        context = args.get("context", 1)
        if not isinstance(context, int) or not 0 <= context <= 20:
            raise ToolError("context must be an integer from 0 to 20")
        cli.extend(["--find", find, "--context", str(context)])

    if args.get("search") is not None:
        modes += 1
        search = args["search"]
        if not isinstance(search, str) or not search.strip():
            raise ToolError("search must be a non-empty string")
        cli.extend(["--search", search])

    if args.get("tables") is True:
        modes += 1
        cli.append("--tables")

    if modes != 1:
        raise ToolError(
            "Choose exactly one extraction mode: start/end, find, search, or tables=true"
        )
    return _content(_run_script(SCRIPT_DIR / "doc_extract.py", cli))


def tool_doc_prepare(args: dict[str, Any]) -> dict[str, Any]:
    mapped = tool_doc_map(
        {
            "path": args.get("path"),
            "maxHeadings": args.get("maxHeadings", 80),
            "format": "markdown",
        }
    )
    map_text = mapped["content"][0]["text"]
    next_steps = """

## Required evidence-first workflow

1. Choose L1 quick read, L2 structural analysis (default), or L3 critical review.
2. Read the relevant analysis lens and state the chosen mode.
3. Use `doc_extract` with paragraph/page ranges or keywords before making claims.
4. For L2/L3, build an internal table: claim / quoted evidence (<=30 chars) / location / strength.
5. Output a conclusion first. Distinguish `author claims`, `source shows`, and `my inference`.
6. Grade uncertainty as certain / credible / unresolved, and state what evidence is missing.
7. Never invent content for sections that were not read.
""".strip()
    return _content(map_text.rstrip() + "\n\n" + next_steps)


def tool_doc_guide(args: dict[str, Any]) -> dict[str, Any]:
    section = args.get("section", "skill")
    mapping = {
        "skill": SKILL_PATH,
        "lenses": REFERENCE_DIR / "analysis-lenses.md",
        "extraction": REFERENCE_DIR / "extraction.md",
        "templates": REFERENCE_DIR / "output-templates.md",
    }
    if section not in mapping:
        raise ToolError("section must be skill, lenses, extraction, or templates")
    return _content(_read_asset(mapping[section]))


def tool_doc_health(_args: dict[str, Any]) -> dict[str, Any]:
    modules = {}
    for module_name, package_name in (
        ("docx", "python-docx"),
        ("pptx", "python-pptx"),
        ("openpyxl", "openpyxl"),
    ):
        available = importlib.util.find_spec(module_name) is not None
        try:
            package_version = importlib.metadata.version(package_name) if available else None
        except importlib.metadata.PackageNotFoundError:
            package_version = None
        modules[module_name] = {
            "available": available,
            "package": package_name,
            "version": package_version,
        }
    health = {
        "server": SERVER_NAME,
        "version": __version__,
        "protocolVersion": PROTOCOL_VERSION,
        "python": sys.version.split()[0],
        "executable": sys.executable,
        "assets": {
            "skill": SKILL_PATH.is_file(),
            "references": all(item["path"].is_file() for item in RESOURCES[1:]),
            "scripts": {
                "doc_map.py": (SCRIPT_DIR / "doc_map.py").is_file(),
                "doc_extract.py": (SCRIPT_DIR / "doc_extract.py").is_file(),
            },
        },
        "parsers": modules,
        "supported": {
            "doc_map": sorted(MAP_EXTENSIONS),
            "doc_extract": sorted(EXTRACT_EXTENSIONS),
            "pdf": "render pages to images before analysis",
        },
    }
    return _json_content(health)


TOOL_HANDLERS = {
    "doc_prepare": tool_doc_prepare,
    "doc_map": tool_doc_map,
    "doc_extract": tool_doc_extract,
    "doc_guide": tool_doc_guide,
    "doc_health": tool_doc_health,
}


def _tool_result(handler, args: dict[str, Any]) -> dict[str, Any]:
    try:
        return handler(args)
    except ToolError as exc:
        return _content(str(exc), error=True)
    except Exception as exc:  # Keep the MCP session alive; expose a debuggable result.
        return _content(f"{type(exc).__name__}: {exc}", error=True)


def _success(request_id: Any, result: Any) -> dict[str, Any]:
    return {"jsonrpc": "2.0", "id": request_id, "result": result}


def _error(request_id: Any, code: int, message: str, data: Any = None) -> dict[str, Any]:
    error: dict[str, Any] = {"code": code, "message": message}
    if data is not None:
        error["data"] = data
    return {"jsonrpc": "2.0", "id": request_id, "error": error}


def _prompt_messages(args: dict[str, Any]) -> list[dict[str, Any]]:
    path = args.get("path", "<DOCUMENT_PATH>")
    mode = args.get("mode", "L2")
    focus = args.get("focus", "")
    focus_line = f"\nFocus: {focus}" if focus else ""
    return [
        {
            "role": "user",
            "content": {
                "type": "text",
                "text": (
                    f"Analyze the document at `{path}` using the doc-analysis workflow in mode {mode}."
                    f"{focus_line}\n\n"
                    "Call doc_prepare first, then extract exact evidence with doc_extract. "
                    "Do not rely on memory or summarize unread sections."
                ),
            },
        },
        {
            "role": "user",
            "content": {"type": "text", "text": _read_asset(SKILL_PATH)},
        },
    ]


def handle_request(
    request: dict[str, Any],
    *,
    initialized: bool,
) -> tuple[dict[str, Any] | None, bool]:
    if not isinstance(request, dict) or request.get("jsonrpc") != "2.0":
        return _error(None, -32600, "Invalid JSON-RPC request"), initialized

    method = request.get("method")
    request_id = request.get("id")
    params = request.get("params") or {}
    is_notification = "id" not in request

    if method == "initialize":
        advertised = params.get("protocolVersion")
        protocol = advertised if isinstance(advertised, str) and advertised else PROTOCOL_VERSION
        result = {
            "protocolVersion": protocol,
            "capabilities": {
                "tools": {"listChanged": False},
                "resources": {"subscribe": False, "listChanged": False},
                "prompts": {"listChanged": False},
                "logging": {},
            },
            "serverInfo": {"name": SERVER_NAME, "version": __version__},
            "instructions": (
                "Use doc_prepare before analyzing a document, then doc_extract for exact evidence. "
                "Read doc_guide when the host does not expose resources or prompts."
            ),
        }
        return _success(request_id, result), True

    if is_notification:
        return None, initialized

    if not initialized and method not in {"ping"}:
        return _error(request_id, -32002, "Server has not been initialized"), initialized

    if method == "ping":
        return _success(request_id, {}), initialized
    if method == "tools/list":
        return _success(request_id, {"tools": TOOLS}), initialized
    if method == "tools/call":
        name = params.get("name")
        arguments = params.get("arguments") or {}
        handler = TOOL_HANDLERS.get(name)
        if handler is None:
            return _error(request_id, -32602, f"Unknown tool: {name}"), initialized
        if not isinstance(arguments, dict):
            return _error(request_id, -32602, "arguments must be an object"), initialized
        return _success(request_id, _tool_result(handler, arguments)), initialized

    if method == "resources/list":
        resources = [
            {key: value for key, value in resource.items() if key != "path"}
            for resource in RESOURCES
        ]
        return _success(request_id, {"resources": resources}), initialized
    if method == "resources/read":
        uri = params.get("uri")
        resource = next((item for item in RESOURCES if item["uri"] == uri), None)
        if resource is None:
            return _error(request_id, -32602, f"Unknown resource: {uri}"), initialized
        return _success(
            request_id,
            {
                "contents": [
                    {
                        "uri": uri,
                        "mimeType": "text/markdown",
                        "text": _read_asset(resource["path"]),
                    }
                ]
            },
        ), initialized

    if method == "prompts/list":
        return _success(
            request_id,
            {
                "prompts": [
                    {
                        "name": "doc_analysis",
                        "title": "Analyze a document with traceable evidence",
                        "description": "Start the evidence-first document analysis workflow.",
                        "arguments": [
                            {"name": "path", "description": "Document path", "required": True},
                            {
                                "name": "mode",
                                "description": "L1, L2, or L3",
                                "required": False,
                            },
                            {
                                "name": "focus",
                                "description": "Optional question or focus",
                                "required": False,
                            },
                        ],
                    }
                ]
            },
        ), initialized
    if method == "prompts/get":
        if params.get("name") != "doc_analysis":
            return _error(request_id, -32602, f"Unknown prompt: {params.get('name')}"), initialized
        prompt_args = params.get("arguments") or {}
        if not isinstance(prompt_args, dict):
            return _error(request_id, -32602, "arguments must be an object"), initialized
        return _success(
            request_id,
            {
                "description": "Traceable document-analysis workflow",
                "messages": _prompt_messages(prompt_args),
            },
        ), initialized

    if method == "logging/setLevel":
        return _success(request_id, {}), initialized
    return _error(request_id, -32601, f"Method not found: {method}"), initialized


def _read_message(stream: BinaryIO) -> dict[str, Any] | None:
    """Read JSONL MCP messages and tolerate Content-Length framing."""
    while True:
        line = stream.readline()
        if not line:
            return None
        if not line.strip():
            continue
        if line.lower().startswith(b"content-length:"):
            length = int(line.split(b":", 1)[1].strip())
            while True:
                header = stream.readline()
                if header in (b"\r\n", b"\n", b""):
                    break
            payload = stream.read(length)
        else:
            payload = line
        try:
            message = json.loads(payload.decode("utf-8"))
        except (UnicodeDecodeError, json.JSONDecodeError) as exc:
            raise ValueError(f"Invalid JSON-RPC payload: {exc}") from exc
        if isinstance(message, dict):
            return message
        raise ValueError("JSON-RPC message must be an object")


def _write_message(message: dict[str, Any]) -> None:
    encoded = json.dumps(message, ensure_ascii=False, separators=(",", ":"))
    sys.stdout.write(encoded + "\n")
    sys.stdout.flush()


def serve() -> int:
    initialized = False
    while True:
        try:
            request = _read_message(sys.stdin.buffer)
        except ValueError as exc:
            _write_message(_error(None, -32700, "Parse error", str(exc)))
            continue
        if request is None:
            return 0
        try:
            response, initialized = handle_request(request, initialized=initialized)
        except Exception as exc:
            response = _error(
                request.get("id"),
                -32603,
                "Internal error",
                {"type": type(exc).__name__, "message": str(exc)},
            )
        if response is not None:
            _write_message(response)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="MCP server for traceable document analysis")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    parser.add_argument(
        "--check",
        action="store_true",
        help="Print runtime diagnostics as JSON instead of starting MCP stdio.",
    )
    args = parser.parse_args(argv)
    if args.check:
        result = tool_doc_health({})
        sys.stdout.write(result["content"][0]["text"] + "\n")
        return 0
    if os.name == "nt":
        try:
            sys.stdin.reconfigure(encoding="utf-8", errors="replace")
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    return serve()


if __name__ == "__main__":
    raise SystemExit(main())
