"""Vietnamese skill loader & compact prompt compiler optimized for small local models (LFM3-1.7B)."""

from __future__ import annotations

import json
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Any


def normalize_vi(text: str) -> str:
    """Fold Vietnamese diacritics cleanly for accent-insensitive trigger matching."""
    text = text.replace("đ", "d").replace("Đ", "D")
    nfkd = unicodedata.normalize("NFKD", text)
    ascii_str = "".join(ch for ch in nfkd if not unicodedata.combining(ch))
    return " ".join(ascii_str.lower().split())


@dataclass(frozen=True)
class SkillDoc:
    name: str
    triggers: tuple[str, ...]
    body: str


def default_skills_dir() -> Path:
    return Path(__file__).resolve().parents[2] / "skills"


def load_skills(skills_dir: Path | None = None) -> tuple[list[SkillDoc], list[dict[str, Any]]]:
    sdir = skills_dir or default_skills_dir()
    docs: list[SkillDoc] = []
    for md in sorted(sdir.glob("*.md")):
        raw = md.read_text(encoding="utf-8")
        triggers: list[str] = []
        body_lines: list[str] = []
        for line in raw.splitlines():
            if line.lower().startswith("triggers:"):
                triggers = [normalize_vi(t) for t in line.split(":", 1)[1].split(",") if t.strip()]
            else:
                body_lines.append(line)
        docs.append(SkillDoc(name=md.stem, triggers=tuple(triggers), body="\n".join(body_lines).strip()))

    ex_path = sdir / "lfm3_tool_examples.json"
    examples: list[dict[str, Any]] = json.loads(ex_path.read_text(encoding="utf-8")) if ex_path.exists() else []
    return docs, examples


def route_skills_and_examples(
    user_query: str,
    *,
    has_input_file: bool = False,
    has_cloud_tools: bool = False,
    skills_dir: Path | None = None,
    max_skills: int = 2,
    max_examples: int = 2,
) -> tuple[list[SkillDoc], list[dict[str, Any]]]:
    """Pick only the highest-signal 1-2 micro-skills & few-shots so 1.7B context stays clean."""
    docs, examples = load_skills(skills_dir)
    q = normalize_vi(user_query)

    scored_docs: list[tuple[int, int, SkillDoc]] = []
    for idx, doc in enumerate(docs):
        hits = sum(1 for kw in doc.triggers if kw and kw in q)
        if has_cloud_tools and "ket_noi_cloud" in doc.name:
            hits += 4
        if has_input_file and "giu_khung" in doc.name:
            hits += 2
        if not has_input_file and "tao_van_ban" in doc.name and hits == 0:
            hits += 1
        scored_docs.append((hits, -idx, doc))
    scored_docs.sort(reverse=True)
    chosen_docs = [d for hits, _, d in scored_docs if hits > 0][:max_skills] or docs[:1]

    scored_ex: list[tuple[int, int, dict[str, Any]]] = []
    for idx, ex in enumerate(examples):
        tags = [normalize_vi(t) for t in ex.get("tags", [])]
        hits = sum(1 for t in tags if t and t in q)
        if has_cloud_tools and any(t in ("claude", "gemini", "chatgpt", "cloud", "draft") for t in tags):
            hits += 3
        if has_input_file and any(t in ("mau", "giu khung", "thay the", "sua o") for t in tags):
            hits += 1
        scored_ex.append((hits, -idx, ex))
    scored_ex.sort(reverse=True)
    chosen_ex = [ex for hits, _, ex in scored_ex if hits > 0][:max_examples] or examples[:max_examples]
    return chosen_docs, chosen_ex


def build_system_prompt(
    user_query: str,
    *,
    has_input_file: bool = False,
    has_cloud_tools: bool = False,
    skills_dir: Path | None = None,
) -> str:
    """Compile a concise Vietnamese system prompt + matched micro-skills + few-shot tool calls."""
    chosen_docs, chosen_ex = route_skills_and_examples(
        user_query, has_input_file=has_input_file, has_cloud_tools=has_cloud_tools, skills_dir=skills_dir
    )
    parts = [
        "Bạn là VietDocs AI — trợ lý soạn thảo và chỉnh sửa tài liệu Word (.docx/.pdf) tiếng Việt.",
        "Nguyên tắc bắt buộc:",
        "- Luôn trả lời ngắn gọn, rõ ràng bằng tiếng Việt có dấu.",
        "- Khi tác vụ cần thao tác file (.docx/.pdf), GỌI TOOL JSON chính xác; KHÔNG tự bịa nội dung kết quả.",
        "- Nếu sửa file .docx mẫu có sẵn khung bảng: gọi `inspect_docx` trước rồi dùng `fill_template_cells` hoặc `replace_placeholders` để giữ 100% khung gốc.",
        "- Chỉ báo thành công khi tool trả về status PASS và nêu rõ đường dẫn file thực tế.",
        "",
        "## Kỹ năng áp dụng cho yêu cầu này:",
    ]
    for doc in chosen_docs:
        parts.append(doc.body)
        parts.append("")
    if chosen_ex:
        parts.append("## Ví dụ gọi tool mẫu (tham khảo cấu trúc đối số):")
        for ex in chosen_ex:
            parts.append(f"- Người dùng: {ex['user']}")
            parts.append(f"  Tool gọi: {json.dumps(ex['assistant_tool_call'], ensure_ascii=False)}")
    return "\n".join(parts).strip()
