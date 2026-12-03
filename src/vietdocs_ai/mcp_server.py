"""Pure-Python stdio MCP Server for VietDocs AI (Claude Desktop / Antigravity / Cursor)."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from vietdocs_ai import __version__
from vietdocs_ai.draft_bridge import apply_draft_to_docx, build_web_prompt_pack, save_draft
from vietdocs_ai.lfm3_agent import TOOLS_SCHEMA, execute_tool, resolve_safe_path

_EXTRA_MCP_TOOLS: list[dict[str, Any]] = [
    {
        "name": "prepare_web_prompt",
        "description": "Tạo prompt chuẩn để gửi sang Claude/ChatGPT/Gemini Web kèm tự động nhận diện placeholder từ tệp mẫu .docx.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "goal": {"type": "string"},
                "template_path": {"type": "string"},
                "target_provider": {"type": "string", "enum": ["claude", "chatgpt", "gemini"]},
            },
            "required": ["goal"],
        },
    },
    {
        "name": "store_draft",
        "description": "Lưu văn bản dài do AI viết vào bộ đệm @draft_id để áp dụng an toàn vào mẫu .docx.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "raw_text": {"type": "string"},
                "title": {"type": "string"},
                "source": {"type": "string"},
            },
            "required": ["raw_text"],
        },
    },
    {
        "name": "apply_draft",
        "description": "Đổ nội dung từ @draft_id vào tệp .docx mới (NĐ30) hoặc tệp mẫu giữ nguyên khung.",
        "inputSchema": {
            "type": "object",
            "properties": {
                "draft_id": {"type": "string"},
                "out_path": {"type": "string"},
                "template_path": {"type": "string"},
                "title_override": {"type": "string"},
            },
            "required": ["draft_id", "out_path"],
        },
    },
]


def list_mcp_tools() -> list[dict[str, Any]]:
    tools: list[dict[str, Any]] = []
    for item in TOOLS_SCHEMA:
        fn = item["function"]
        tools.append(
            {
                "name": fn["name"],
                "description": fn["description"],
                "inputSchema": fn["parameters"],
            }
        )
    tools.extend(_EXTRA_MCP_TOOLS)
    return tools


def handle_mcp_request(req: dict[str, Any], *, work_dir: Path) -> dict[str, Any] | None:
    """Handle one JSON-RPC 2.0 MCP request; return None for notifications."""
    req_id = req.get("id")
    method = str(req.get("method", ""))
    params = req.get("params") or {}

    if method == "notifications/initialized" or (req_id is None and method.startswith("notifications/")):
        return None

    try:
        if method == "initialize":
            client_ver = str(params.get("protocolVersion") or "2024-11-05")
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "protocolVersion": client_ver,
                    "capabilities": {"tools": {"listChanged": False}},
                    "serverInfo": {
                        "name": "vietdocs-mcp",
                        "title": "VietDocs AI OOXML & Vietnamese Word Assistant",
                        "version": __version__,
                    },
                },
            }

        if method == "ping":
            return {"jsonrpc": "2.0", "id": req_id, "result": {}}

        if method == "tools/list":
            return {"jsonrpc": "2.0", "id": req_id, "result": {"tools": list_mcp_tools()}}

        if method == "tools/call":
            name = str(params.get("name", ""))
            args = dict(params.get("arguments") or {})
            res_obj = _dispatch_mcp_tool(name, args, work_dir=work_dir)
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {
                    "content": [{"type": "text", "text": json.dumps(res_obj, ensure_ascii=False, indent=2)}],
                    "isError": res_obj.get("status") == "ERROR",
                },
            }

        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32601, "message": f"Method not found: {method}"},
        }
    except Exception as exc:
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "error": {"code": -32000, "message": f"{type(exc).__name__}: {exc}"},
        }


def _dispatch_mcp_tool(name: str, args: dict[str, Any], *, work_dir: Path) -> dict[str, Any]:
    if name == "prepare_web_prompt":
        tmpl = resolve_safe_path(str(args["template_path"]), work_dir) if args.get("template_path") else None
        return build_web_prompt_pack(
            str(args["goal"]),
            template_path=tmpl,
            target_provider=str(args.get("target_provider", "claude")),
            copy_to_clipboard=False,
        )
    if name == "store_draft":
        return save_draft(
            work_dir,
            raw_text=str(args["raw_text"]),
            title=str(args.get("title", "")),
            source=str(args.get("source", "mcp")),
        )
    if name == "apply_draft":
        out = resolve_safe_path(str(args["out_path"]), work_dir)
        tmpl = resolve_safe_path(str(args["template_path"]), work_dir) if args.get("template_path") else None
        return apply_draft_to_docx(
            work_dir,
            draft_id=str(args["draft_id"]),
            out_path=out,
            template_path=tmpl,
            title_override=args.get("title_override"),
        )
    return execute_tool(name, args, work_dir=work_dir)


def serve_stdio(*, work_dir: Path) -> int:
    work_dir.mkdir(parents=True, exist_ok=True)
    for raw_line in sys.stdin:
        line = raw_line.strip()
        if not line:
            continue
        try:
            req = json.loads(line)
        except json.JSONDecodeError as exc:
            err = {"jsonrpc": "2.0", "id": None, "error": {"code": -32700, "message": f"Parse error: {exc}"}}
            sys.stdout.write(json.dumps(err, ensure_ascii=False) + "\n")
            sys.stdout.flush()
            continue
        resp = handle_mcp_request(req, work_dir=work_dir)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
            sys.stdout.flush()
    return 0
