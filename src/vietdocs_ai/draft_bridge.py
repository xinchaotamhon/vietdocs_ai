"""Hybrid Local-Cloud DraftBuffer & 1-Click Web-Chat / API Escalation for VietDocs AI."""

from __future__ import annotations

import json
import os
import re
import subprocess
import urllib.error
import urllib.parse
import urllib.request
import uuid
from pathlib import Path
from typing import Any

from vietdocs_ai.ooxml_qa import (
    create_vn_docx,
    extract_table_signatures,
    patch_docx,
    read_document_xml,
    read_docx_text,
)

_SLOT_HDR_RX = re.compile(r"^\[SLOT:([^\]]+)\]\s*$")
_PLACEHOLDER_RX = re.compile(r"\{\{([A-Za-z0-9_.-]+)\}\}")


def _drafts_dir(work_dir: Path) -> Path:
    d = work_dir / ".vietdocs_drafts"
    d.mkdir(parents=True, exist_ok=True)
    return d


def save_draft(
    work_dir: Path,
    *,
    raw_text: str,
    source: str = "manual",
    title: str = "",
    slots: dict[str, str] | None = None,
    cells: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Store large generated text on disk and return a tiny @draft_id handle for small local models."""
    parsed = parse_structured_reply(raw_text)
    merged_slots = dict(parsed.get("slots", {}))
    if slots:
        merged_slots.update({str(k): str(v) for k, v in slots.items()})
    merged_cells = list(cells) if cells is not None else list(parsed.get("cells", []))
    paragraphs = list(parsed.get("paragraphs", []))

    draft_id = "draft_" + uuid.uuid4().hex[:8]
    record = {
        "draft_id": draft_id,
        "source": source,
        "title": title or parsed.get("title") or "TÀI LIỆU MỚI",
        "slots": merged_slots,
        "cells": merged_cells,
        "paragraphs": paragraphs,
        "raw_chars": len(raw_text),
        "raw_text": raw_text,
    }
    path = _drafts_dir(work_dir) / f"{draft_id}.json"
    path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "status": "PASS",
        "draft_id": draft_id,
        "source": source,
        "title": record["title"],
        "raw_chars": len(raw_text),
        "paragraph_count": len(paragraphs),
        "slot_keys": list(merged_slots.keys()),
        "cell_count": len(merged_cells),
        "preview": raw_text[:140].replace("\n", " "),
    }


def load_draft(work_dir: Path, draft_id: str) -> dict[str, Any]:
    clean_id = draft_id.lstrip("@").strip()
    if not re.fullmatch(r"draft_[a-f0-9]{8}", clean_id):
        raise ValueError(f"Invalid draft_id format: {draft_id!r}")
    path = _drafts_dir(work_dir) / f"{clean_id}.json"
    if not path.is_file():
        raise FileNotFoundError(f"Draft not found: {clean_id}")
    return json.loads(path.read_text(encoding="utf-8"))


def parse_structured_reply(raw_text: str) -> dict[str, Any]:
    """Parse either JSON ({title, slots, cells, paragraphs}), [SLOT:k] blocks, or plain paragraphs."""
    stripped = raw_text.strip()
    if stripped.startswith("```"):
        lines = stripped.splitlines()
        if lines and lines[0].startswith("```"):
            lines = lines[1:]
        if lines and lines[-1].strip() == "```":
            lines = lines[:-1]
        stripped = "\n".join(lines).strip()

    if stripped.startswith("{"):
        try:
            obj = json.loads(stripped)
            if isinstance(obj, dict):
                return {
                    "title": str(obj.get("title", "")).strip(),
                    "slots": {str(k): str(v) for k, v in (obj.get("slots") or {}).items()},
                    "cells": list(obj.get("cells") or []),
                    "paragraphs": [str(p) for p in (obj.get("paragraphs") or []) if str(p).strip()],
                }
        except json.JSONDecodeError:
            pass

    slots: dict[str, str] = {}
    current_slot: str | None = None
    buf: list[str] = []
    paragraphs: list[str] = []

    for line in raw_text.splitlines():
        m = _SLOT_HDR_RX.match(line.strip())
        if m:
            if current_slot is not None:
                slots[current_slot] = "\n".join(buf).strip()
            current_slot = m.group(1).strip()
            buf = []
        elif current_slot is not None:
            buf.append(line)
        elif line.strip():
            paragraphs.append(line.strip())

    if current_slot is not None:
        slots[current_slot] = "\n".join(buf).strip()

    return {"title": "", "slots": slots, "cells": [], "paragraphs": paragraphs}


def apply_draft_to_docx(
    work_dir: Path,
    *,
    draft_id: str,
    out_path: Path,
    template_path: Path | None = None,
    title_override: str | None = None,
    official_header: bool = True,
    forbidden_terms: list[str] | None = None,
) -> dict[str, Any]:
    """Write a stored @draft_id into a fresh NĐ30 .docx or patch an existing template cleanly."""
    draft = load_draft(work_dir, draft_id)
    if template_path is not None:
        slots = dict(draft.get("slots", {}))
        replacements: dict[str, str] = {}
        for k, v in slots.items():
            key = k if k.startswith("{{") else f"{{{{{k}}}}}"
            replacements[key] = v
            if k != key:
                replacements[k] = v
        cells = list(draft.get("cells", []))
        if not replacements and not cells and draft.get("raw_text"):
            raise ValueError(
                f"Draft {draft['draft_id']} has no [SLOT:...] keys or cells to patch {template_path.name}; "
                "re-run prompt with [SLOT:...] markers or omit template_path to create a new document."
            )
        spec = {
            "cells": cells,
            "replacements": replacements,
            "forbidden_terms": list(forbidden_terms or []),
        }
        res = patch_docx(template_path, spec, out_path)
        res["draft_id"] = draft["draft_id"]
        return res

    paragraphs = list(draft.get("paragraphs", []))
    if not paragraphs:
        paragraphs = [line.strip() for line in str(draft.get("raw_text", "")).splitlines() if line.strip()]
    title = title_override or str(draft.get("title") or "TÀI LIỆU MỚI")
    res = create_vn_docx(
        out_path,
        title=title,
        paragraphs=paragraphs,
        official_header=official_header,
    )
    res["draft_id"] = draft["draft_id"]
    return res


def build_web_prompt_pack(
    goal: str,
    *,
    template_path: Path | None = None,
    target_provider: str = "claude",
    copy_to_clipboard: bool = False,
) -> dict[str, Any]:
    """Build a crisp Vietnamese prompt for Claude/ChatGPT/Gemini Web or Desktop (zero ToS automation)."""
    template_note = ""
    discovered_placeholders: list[str] = []
    if template_path is not None and template_path.is_file():
        root = read_document_xml(template_path)
        sigs = extract_table_signatures(root)
        txt = read_docx_text(template_path, max_chars=2500)["text"]
        discovered_placeholders = sorted(set(_PLACEHOLDER_RX.findall(txt)))
        tbl_desc = ", ".join(f"Bảng {t['table_index']} ({t['rows']}x{t['grid_cols']})" for t in sigs) or "không có bảng"
        if discovered_placeholders:
            slot_block = "\n".join(f"[SLOT:{ph}]\n<nội dung thay cho {{{{{ph}}}}}>" for ph in discovered_placeholders)
            template_note = (
                f"\nTệp mẫu: {template_path.name} ({tbl_desc}).\n"
                f"Hãy trả lời ĐÚNG các thẻ sau để công cụ điền tự động vào file Word:\n{slot_block}\n"
            )
        else:
            template_note = (
                f"\nTệp mẫu: {template_path.name} ({tbl_desc}).\n"
                "Hãy trả lời dạng JSON với danh sách cells ([{\"table\": 0, \"row\": 1, \"col\": 1, \"lines\": [...]}]) "
                "hoặc từng đoạn rõ ràng bằng tiếng Việt.\n"
            )

    prompt = (
        "Bạn là chuyên gia soạn thảo văn bản tiếng Việt chuẩn mực.\n"
        f"Yêu cầu: {goal.strip()}\n"
        f"{template_note}"
        "Viết trực tiếp nội dung hoàn chỉnh bằng tiếng Việt rõ ràng, không cần giải thích dài dòng."
    ).strip()

    provider_urls = {
        "claude": f"https://claude.ai/new?q={urllib.parse.quote(prompt[:1800])}",
        "chatgpt": f"https://chatgpt.com/?q={urllib.parse.quote(prompt[:1800])}",
        "gemini": "https://gemini.google.com/app",
    }
    copied = False
    if copy_to_clipboard:
        copied = try_copy_clipboard(prompt)

    return {
        "status": "PASS",
        "provider": target_provider,
        "provider_url": provider_urls.get(target_provider.lower(), provider_urls["claude"]),
        "discovered_placeholders": discovered_placeholders,
        "clipboard_copied": copied,
        "prompt_chars": len(prompt),
        "prompt_text": prompt,
    }


def try_copy_clipboard(text: str) -> bool:
    """Copy text to Windows clipboard using clip.exe when available."""
    try:
        proc = subprocess.run(
            ["clip"],
            input=text.encode("utf-16-le"),
            capture_output=True,
            timeout=5,
            check=False,
        )
        return proc.returncode == 0
    except Exception:
        return False


def call_official_cloud_api(
    prompt: str,
    *,
    provider: str = "openai_compat",
    base_url: str | None = None,
    model: str | None = None,
    api_key_env: str = "VIETDOCS_CLOUD_API_KEY",
    timeout: int = 120,
) -> str:
    """Call an official user-configured OpenAI-compatible or Gemini API endpoint (H2: reads key only from env)."""
    api_key = os.environ.get(api_key_env, "").strip()
    if not api_key:
        raise RuntimeError(f"Missing official API key env var: {api_key_env}")

    prov = provider.lower().strip()
    if prov == "gemini":
        mdl = model or "gemini-2.5-flash"
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{urllib.parse.quote(mdl)}:generateContent?key={urllib.parse.quote(api_key)}"
        payload = {"contents": [{"parts": [{"text": prompt}]}]}
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        parts = data["candidates"][0]["content"]["parts"]
        return "\n".join(str(p.get("text", "")) for p in parts).strip()

    endpoint = (base_url or "https://api.openai.com/v1").rstrip("/") + "/chat/completions"
    mdl = model or "gpt-4o-mini"
    payload = {
        "model": mdl,
        "messages": [{"role": "user", "content": prompt}],
        "temperature": 0.3,
    }
    req = urllib.request.Request(
        endpoint,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "Authorization": f"Bearer {api_key}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = json.loads(resp.read().decode("utf-8"))
    return str(data["choices"][0]["message"]["content"]).strip()
