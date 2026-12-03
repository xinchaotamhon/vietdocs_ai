"""LFM3 / OpenAI-compatible Vietnamese document tool-calling agent."""

from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Callable

from vietdocs_ai.draft_bridge import (
    apply_draft_to_docx,
    build_web_prompt_pack,
    call_official_cloud_api,
    save_draft,
)
from vietdocs_ai.ooxml_qa import (
    create_vn_docx,
    extract_table_signatures,
    patch_docx,
    read_document_xml,
    read_docx_text,
    verify_docx,
)
from vietdocs_ai.skills_loader import build_system_prompt, route_skills_and_examples

_SECRET_SEG_RX = re.compile(
    r"(?:.*\.env(?:\.|$)|^.*(?:credential|secret|token|password|passwd|service[-_]?account).*$|"
    r"^auth\.json$|^accounts_ledger\.json$|^.*\.(?:pem|pfx|p12|keystore|jks|key)$|"
    r"^id_(?:rsa|ed25519|ecdsa|dsa).*$|^(?:.*(?:^|[._-]))?key(?:[._-].*|$)$)",
    re.I,
)

TOOLS_SCHEMA: list[dict[str, Any]] = [
    {
        "type": "function",
        "function": {
            "name": "inspect_docx",
            "description": "Kiem tra cau truc bang, so cot luoi tblGrid, va o gop cua tep .docx truoc khi sua.",
            "parameters": {
                "type": "object",
                "properties": {
                    "docx_path": {"type": "string", "description": "Duong dan tep .docx can kiem tra."}
                },
                "required": ["docx_path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_doc_text",
            "description": "Doc noi dung van ban va bang tu tep .docx.",
            "parameters": {
                "type": "object",
                "properties": {
                    "docx_path": {"type": "string", "description": "Duong dan tep .docx can doc."},
                    "max_chars": {"type": "integer", "description": "Gioi han ky tu doc ve."},
                },
                "required": ["docx_path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "create_vn_document",
            "description": "Tao moi tai lieu Word A4 chuan Nghi dinh 30/2020/ND-CP (Times New Roman, Quoc hieu/Tieu ngu tuy chon, bang bieu).",
            "parameters": {
                "type": "object",
                "properties": {
                    "out_path": {"type": "string", "description": "Ten hoac duong dan tep .docx dau ra."},
                    "title": {"type": "string", "description": "Tieu de chinh cua tai lieu."},
                    "paragraphs": {
                        "type": "array",
                        "items": {"type": "string"},
                        "description": "Cac doan van ban tieng Viet.",
                    },
                    "official_header": {"type": "boolean", "description": "Co chen Quoc hieu Tieu ngu hay khong."},
                    "table_rows": {
                        "type": "array",
                        "items": {"type": "array", "items": {"type": "string"}},
                        "description": "Mang 2D cac dong cua bang (hang 0 la tieu de cot).",
                    },
                    "landscape": {"type": "boolean", "description": "Dat true neu bang rong can kho ngang."},
                },
                "required": ["out_path", "title", "paragraphs"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "replace_placeholders",
            "description": "Thay the cac the giu cho hoac cum tu trong tep .docx mau ma giu nguyen 100% khung va dinh dang.",
            "parameters": {
                "type": "object",
                "properties": {
                    "template_path": {"type": "string", "description": "Tep .docx mau goc."},
                    "out_path": {"type": "string", "description": "Tep .docx dau ra."},
                    "replacements": {"type": "object", "description": "Map {tu_cu_hoac_placeholder: gia_tri_moi}."},
                    "forbidden_terms": {
                        "type": "array",
                        "items": {"type": "string"},
                        "description": "Tu khoa cu cam con sot trong tai lieu dau ra.",
                    },
                },
                "required": ["template_path", "out_path", "replacements"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "fill_template_cells",
            "description": "Cap nhat noi dung cac o bang theo toa do (table, row, col) trong tep .docx mau ma giu nguyen 100% khung va mau goc.",
            "parameters": {
                "type": "object",
                "properties": {
                    "template_path": {"type": "string", "description": "Tep .docx mau goc."},
                    "out_path": {"type": "string", "description": "Tep .docx dau ra."},
                    "cells": {
                        "type": "array",
                        "items": {
                            "type": "object",
                            "properties": {
                                "table": {"type": "integer"},
                                "row": {"type": "integer"},
                                "col": {"type": "integer"},
                                "lines": {"type": "array", "items": {"type": "string"}},
                            },
                            "required": ["table", "row", "col", "lines"],
                        },
                    },
                    "forbidden_terms": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["template_path", "out_path", "cells"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "export_and_verify_pdf",
            "description": "Xuat PDF va kiem dinh bo cuc, giu luoi bang va phat hien trang trang.",
            "parameters": {
                "type": "object",
                "properties": {
                    "docx_path": {"type": "string", "description": "Tep .docx can kiem dinh & xuat PDF."},
                    "pdf_out": {"type": "string", "description": "Duong dan tep .pdf dau ra."},
                    "baseline_path": {"type": "string", "description": "Tep .docx mau goc de doi chieu (neu co)."},
                    "pages": {"type": "string", "description": "Cac trang render kiem tra, mac dinh '1'."},
                },
                "required": ["docx_path"],
            },
        },
    },
]

HYBRID_CLOUD_TOOLS: list[dict[str, Any]] = [
    {
        "type": "function",
        "function": {
            "name": "ask_cloud_draft",
            "description": "Gui yeu cau viet noi dung dai len AI Cloud va luu thanh ma @draft_id ngan gon.",
            "parameters": {
                "type": "object",
                "properties": {
                    "goal": {"type": "string", "description": "Mo ta chi tiet noi dung can Cloud viet."},
                    "template_path": {"type": "string", "description": "Tep .docx mau (neu co) de tach the [SLOT:...]."},
                    "provider": {"type": "string", "description": "Mac dinh 'auto' (API chinh thuc hoac tao prompt web)."},
                },
                "required": ["goal"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "apply_draft",
            "description": "Do noi dung tu ma draft_id vao tep .docx moi hoac va vao tep mau ma khong can chep lai van ban.",
            "parameters": {
                "type": "object",
                "properties": {
                    "draft_id": {"type": "string", "description": "Ma nhap da luu, vi du 'draft_a1b2c3d4'."},
                    "out_path": {"type": "string", "description": "Duong dan tep .docx dau ra."},
                    "template_path": {"type": "string", "description": "Tep .docx mau can giu khung (tuy chon)."},
                    "title_override": {"type": "string", "description": "Tieu de neu tao moi."},
                    "forbidden_terms": {"type": "array", "items": {"type": "string"}},
                },
                "required": ["draft_id", "out_path"],
            },
        },
    },
]


def _check_not_secret(path: Path) -> None:
    for part in path.parts:
        clean = part.rstrip(". ")
        if _SECRET_SEG_RX.match(clean):
            raise PermissionError(f"Blocked secret-shaped path segment: {part}")


def resolve_safe_path(raw_path: str, work_dir: Path, *, allow_external_read: Path | None = None) -> Path:
    """Resolve user/model file paths strictly inside work_dir (or optional explicit read path)."""
    candidate = Path(raw_path)
    resolved = candidate.resolve() if candidate.is_absolute() else (work_dir / candidate).resolve()
    _check_not_secret(resolved)
    root = work_dir.resolve()
    if resolved == root or root in resolved.parents:
        return resolved
    if allow_external_read is not None and resolved == allow_external_read.resolve():
        return resolved
    raise PermissionError(f"Path escapes working directory ({root}): {raw_path}")


def execute_tool(
    name: str,
    args: dict[str, Any],
    *,
    work_dir: Path,
    read_file_allow: Path | None = None,
    cloud_callback: Callable[[str, Path | None], str] | None = None,
) -> dict[str, Any]:
    """Execute one constrained document tool safely inside work_dir."""
    if name == "ask_cloud_draft":
        tmpl = (
            resolve_safe_path(str(args["template_path"]), work_dir, allow_external_read=read_file_allow)
            if args.get("template_path")
            else None
        )
        pack = build_web_prompt_pack(
            str(args["goal"]),
            template_path=tmpl,
            target_provider=str(args.get("provider", "claude")),
            copy_to_clipboard=False,
        )
        if cloud_callback is not None:
            raw_reply = cloud_callback(pack["prompt_text"], tmpl)
            return save_draft(work_dir, raw_text=raw_reply, source="cloud_callback")
        if os.environ.get("VIETDOCS_CLOUD_API_KEY", "").strip():
            prov = os.environ.get("VIETDOCS_CLOUD_PROVIDER", "openai_compat")
            raw_reply = call_official_cloud_api(
                pack["prompt_text"],
                provider=prov,
                base_url=os.environ.get("VIETDOCS_CLOUD_BASE_URL"),
                model=os.environ.get("VIETDOCS_CLOUD_MODEL"),
            )
            return save_draft(work_dir, raw_text=raw_reply, source=f"cloud_api:{prov}")
        return {
            "status": "PROMPT_READY",
            "note": "Chua bat VIETDOCS_CLOUD_API_KEY; hay copy prompt_text sang Claude/ChatGPT/Gemini Web roi nap lai qua draft-ingest.",
            "provider_url": pack["provider_url"],
            "discovered_placeholders": pack["discovered_placeholders"],
            "prompt_text": pack["prompt_text"],
        }

    if name == "apply_draft":
        out = resolve_safe_path(str(args["out_path"]), work_dir)
        tmpl = (
            resolve_safe_path(str(args["template_path"]), work_dir, allow_external_read=read_file_allow)
            if args.get("template_path")
            else None
        )
        return apply_draft_to_docx(
            work_dir,
            draft_id=str(args["draft_id"]),
            out_path=out,
            template_path=tmpl,
            title_override=args.get("title_override"),
            forbidden_terms=[str(x) for x in args.get("forbidden_terms", [])],
        )

    if name == "inspect_docx":
        p = resolve_safe_path(str(args["docx_path"]), work_dir, allow_external_read=read_file_allow)
        sigs = extract_table_signatures(read_document_xml(p))
        return {
            "status": "PASS",
            "docx": str(p),
            "tables": [
                {
                    "table": t["table_index"],
                    "rows": t["rows"],
                    "grid_cols": t["grid_cols"],
                    "grid_pct": t["grid_pct"],
                    "vmerge_cells": t["vmerge_cells"],
                    "bad_span_rows": t["bad_span_rows"],
                }
                for t in sigs
            ],
        }

    if name == "read_doc_text":
        p = resolve_safe_path(str(args["docx_path"]), work_dir, allow_external_read=read_file_allow)
        return {"status": "PASS", **read_docx_text(p, max_chars=int(args.get("max_chars", 4000)))}

    if name == "create_vn_document":
        out = resolve_safe_path(str(args["out_path"]), work_dir)
        return create_vn_docx(
            out,
            title=str(args.get("title", "")),
            paragraphs=[str(x) for x in args.get("paragraphs", [])],
            official_header=bool(args.get("official_header", True)),
            table_rows=args.get("table_rows"),
            landscape=bool(args.get("landscape", False)),
        )

    if name == "replace_placeholders":
        tmpl = resolve_safe_path(str(args["template_path"]), work_dir, allow_external_read=read_file_allow)
        out = resolve_safe_path(str(args["out_path"]), work_dir)
        spec = {
            "cells": [],
            "replacements": args.get("replacements", {}),
            "forbidden_terms": args.get("forbidden_terms", []),
        }
        return patch_docx(tmpl, spec, out)

    if name == "fill_template_cells":
        tmpl = resolve_safe_path(str(args["template_path"]), work_dir, allow_external_read=read_file_allow)
        out = resolve_safe_path(str(args["out_path"]), work_dir)
        spec = {
            "cells": args.get("cells", []),
            "replacements": {},
            "forbidden_terms": args.get("forbidden_terms", []),
        }
        return patch_docx(tmpl, spec, out)

    if name == "export_and_verify_pdf":
        p = resolve_safe_path(str(args["docx_path"]), work_dir, allow_external_read=read_file_allow)
        pdf_out_raw = args.get("pdf_out") or str(p.with_suffix(".pdf").name)
        pdf_out = resolve_safe_path(str(pdf_out_raw), work_dir)
        base_raw = args.get("baseline_path")
        base_p = resolve_safe_path(str(base_raw), work_dir, allow_external_read=read_file_allow) if base_raw else None
        return verify_docx(p, baseline_path=base_p, pdf_out=pdf_out, png_dir=None, pages_arg=str(args.get("pages", "1")), use_word="auto")

    raise ValueError(f"Unknown tool: {name}")


def _post_chat_completion(base_url: str, payload: dict[str, Any], api_key: str | None = None, timeout: int = 120) -> dict[str, Any]:
    url = base_url.rstrip("/") + "/chat/completions"
    headers = {"Content-Type": "application/json"}
    if api_key:
        headers["Authorization"] = f"Bearer {api_key}"
    req = urllib.request.Request(url, data=json.dumps(payload).encode("utf-8"), headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"LLM HTTP {exc.code}: {body[:400]}") from exc


def _strip_think(text: str) -> str:
    return re.sub(r"<think>.*?</think>", "", text, flags=re.S).strip()


def run_agent_turn(
    user_query: str,
    *,
    work_dir: Path,
    base_url: str = "http://127.0.0.1:8080/v1",
    model: str = "LFM3-1.7B",
    input_file: Path | None = None,
    skills_dir: Path | None = None,
    max_steps: int = 4,
    use_skills: bool = True,
    use_cloud_tools: bool = False,
    cloud_callback: Callable[[str, Path | None], str] | None = None,
    dry_run: bool = False,
) -> dict[str, Any]:
    """Run one multi-step Vietnamese user request against local LFM3 / OpenAI-compatible runtime."""
    work_dir.mkdir(parents=True, exist_ok=True)
    has_cloud = bool(use_cloud_tools or cloud_callback is not None)
    if use_skills:
        routed_skills, routed_ex = route_skills_and_examples(
            user_query, has_input_file=(input_file is not None), has_cloud_tools=has_cloud, skills_dir=skills_dir
        )
        sys_prompt = build_system_prompt(
            user_query, has_input_file=(input_file is not None), has_cloud_tools=has_cloud, skills_dir=skills_dir
        )
    else:
        routed_skills, routed_ex = ([], [])
        sys_prompt = "Bạn là trợ lý soạn thảo Word. Hãy chọn tool phù hợp nếu cần."

    user_msg = user_query
    if input_file is not None:
        user_msg = f"[Tệp đính kèm: {input_file.name}]\n{user_query}"

    messages: list[dict[str, Any]] = [
        {"role": "system", "content": sys_prompt},
        {"role": "user", "content": user_msg},
    ]

    tools = list(TOOLS_SCHEMA) + (list(HYBRID_CLOUD_TOOLS) if (use_cloud_tools or cloud_callback is not None) else [])

    if dry_run:
        return {
            "dry_run": True,
            "model": model,
            "base_url": base_url,
            "routed_skills": [s.name for s in routed_skills],
            "routed_examples": [e["id"] for e in routed_ex],
            "system_prompt_chars": len(sys_prompt),
            "tool_count": len(tools),
        }

    api_key = os.environ.get("VIETDOCS_API_KEY")
    tool_trace: list[dict[str, Any]] = []
    final_answer = ""

    for _step in range(max_steps):
        payload = {
            "model": model,
            "messages": messages,
            "tools": tools,
            "tool_choice": "auto",
            "temperature": 0.1,
            "max_tokens": 1024,
            "chat_template_kwargs": {"enable_thinking": False},
        }
        resp = _post_chat_completion(base_url, payload, api_key=api_key)
        msg = resp["choices"][0]["message"]
        tool_calls = msg.get("tool_calls") or []
        if not tool_calls:
            final_answer = _strip_think(msg.get("content") or "")
            break

        messages.append({"role": "assistant", "content": msg.get("content") or "", "tool_calls": tool_calls})
        for tc in tool_calls:
            fn = tc.get("function", {})
            fname = str(fn.get("name", ""))
            raw_args = fn.get("arguments", "{}")
            try:
                parsed = json.loads(raw_args) if isinstance(raw_args, str) else dict(raw_args)
                result = execute_tool(
                    fname,
                    parsed,
                    work_dir=work_dir,
                    read_file_allow=input_file,
                    cloud_callback=cloud_callback,
                )
            except Exception as exc:
                parsed = {"_raw": raw_args}
                result = {"status": "ERROR", "error": f"{type(exc).__name__}: {exc}"}
            tool_trace.append({"tool": fname, "args": parsed, "result": result})
            messages.append(
                {
                    "role": "tool",
                    "tool_call_id": tc.get("id", "call_0"),
                    "name": fname,
                    "content": json.dumps(result, ensure_ascii=False),
                }
            )
    else:
        final_answer = "Đã đạt giới hạn bước gọi công cụ; vui lòng kiểm tra chi tiết ở tool_trace."

    return {
        "answer": final_answer,
        "routed_skills": [s.name for s in routed_skills],
        "tool_trace": tool_trace,
    }
