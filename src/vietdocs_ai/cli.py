"""Command-line entrypoint for VietDocs AI."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from vietdocs_ai import __version__
from vietdocs_ai.draft_bridge import (
    apply_draft_to_docx,
    build_web_prompt_pack,
    call_official_cloud_api,
    save_draft,
)
from vietdocs_ai.lfm3_agent import run_agent_turn
from vietdocs_ai.mcp_server import serve_stdio
from vietdocs_ai.ooxml_qa import (
    compare_table_structures,
    create_vn_docx,
    extract_table_signatures,
    patch_docx,
    read_document_xml,
    run_selftest,
    verify_docx,
)
from vietdocs_ai.skills_loader import load_skills


def _cmd_chat(args: argparse.Namespace) -> int:
    work_dir = Path(args.work_dir).resolve()
    print(f"=== VietDocs AI v{__version__} (LFM3 Local Document Agent) ===")
    print(f"Thu muc lam viec: {work_dir}")
    print(f"Server AI: {args.base_url} (model={args.model})")
    print("Go yeu cau tieng Viet roi Enter (go 'exit' hoac Ctrl+C de thoat).\n")
    while True:
        try:
            q = input("Ban> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            return 0
        if not q:
            continue
        if q.lower() in ("exit", "quit", "/exit", "thoat"):
            return 0
        try:
            res = run_agent_turn(
                q,
                work_dir=work_dir,
                base_url=args.base_url,
                model=args.model,
                input_file=Path(args.file) if args.file else None,
            )
            print(f"\nVietDocs AI> {res['answer']}\n")
            if res["tool_trace"]:
                for t in res["tool_trace"]:
                    st = t["result"].get("status", "?")
                    print(f"  [tool: {t['tool']} -> {st}]")
                print()
        except Exception as exc:
            print(f"\n[Loi ket noi/xu ly]: {exc}\n", file=sys.stderr)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="vietdocs-ai", description="VietDocs AI - Vietnamese Word/OOXML + LFM3 local agent.")
    parser.add_argument("--version", action="version", version=f"vietdocs-ai {__version__}")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_run = sub.add_parser("run", help="Run one Vietnamese document instruction via LFM3/OpenAI tool-calling.")
    p_run.add_argument("query", help="Vietnamese prompt.")
    p_run.add_argument("--file", default=None, help="Optional input template .docx path.")
    p_run.add_argument("--work-dir", default=".", help="Working directory for document reads/writes.")
    p_run.add_argument("--base-url", default="http://127.0.0.1:8080/v1")
    p_run.add_argument("--model", default="LFM3-1.7B")
    p_run.add_argument("--no-skills", action="store_true", help="Disable skill routing (baseline comparison).")
    p_run.add_argument("--cloud-tools", action="store_true", help="Enable ask_cloud_draft / apply_draft hybrid tools.")
    p_run.add_argument("--dry-run", action="store_true")
    p_run.add_argument("--json", action="store_true")

    p_chat = sub.add_parser("chat", help="Interactive Vietnamese CLI chat.")
    p_chat.add_argument("--work-dir", default=".")
    p_chat.add_argument("--file", default=None)
    p_chat.add_argument("--base-url", default="http://127.0.0.1:8080/v1")
    p_chat.add_argument("--model", default="LFM3-1.7B")

    p_mcp = sub.add_parser("mcp-serve", help="Run VietDocs AI stdio JSON-RPC 2.0 MCP server (Claude Desktop / Antigravity).")
    p_mcp.add_argument("--work-dir", default=".", help="Confined workspace folder for .docx/.pdf read & write.")

    p_prm = sub.add_parser("prompt", help="Build 1-click Vietnamese prompt pack for Claude/ChatGPT/Gemini Web.")
    p_prm.add_argument("goal")
    p_prm.add_argument("--template", type=Path, default=None)
    p_prm.add_argument("--provider", choices=("claude", "chatgpt", "gemini"), default="claude")
    p_prm.add_argument("--copy", action="store_true")

    p_di = sub.add_parser("draft-ingest", help="Store raw Cloud text as a @draft_id handle for local patching.")
    p_di.add_argument("--work-dir", default=".")
    p_di.add_argument("--file", type=Path, default=None)
    p_di.add_argument("--text", default=None)
    p_di.add_argument("--title", default="")

    p_da = sub.add_parser("draft-apply", help="Apply a stored @draft_id into a fresh NĐ30 .docx or existing template.")
    p_da.add_argument("draft_id")
    p_da.add_argument("out", type=Path)
    p_da.add_argument("--work-dir", default=".")
    p_da.add_argument("--template", type=Path, default=None)
    p_da.add_argument("--title", default=None)

    p_cd = sub.add_parser("cloud-draft", help="Draft via official API (VIETDOCS_CLOUD_API_KEY), store @draft_id, optionally build .docx.")
    p_cd.add_argument("goal")
    p_cd.add_argument("--work-dir", default=".")
    p_cd.add_argument("--template", type=Path, default=None)
    p_cd.add_argument("--provider", choices=("openai_compat", "gemini"), default="openai_compat")
    p_cd.add_argument("--base-url", default=None)
    p_cd.add_argument("--model", default=None)
    p_cd.add_argument("--out", type=Path, default=None)

    p_ins = sub.add_parser("inspect", help="Inspect OOXML table grid & merge invariants.")
    p_ins.add_argument("docx", type=Path)

    p_pat = sub.add_parser("patch", help="Patch .docx cells/placeholders from JSON spec.")
    p_pat.add_argument("template", type=Path)
    p_pat.add_argument("spec", type=Path)
    p_pat.add_argument("out", type=Path)

    p_ver = sub.add_parser("verify", help="Verify OOXML invariants, export PDF, and check rendered PNGs.")
    p_ver.add_argument("docx", type=Path)
    p_ver.add_argument("--baseline", type=Path, default=None)
    p_ver.add_argument("--pdf-out", type=Path, default=None)
    p_ver.add_argument("--png-dir", type=Path, default=None)
    p_ver.add_argument("--pages", default="1")
    p_ver.add_argument("--use-word", choices=("auto", "off", "require"), default="auto")

    p_cr = sub.add_parser("create", help="Create a standalone A4 Nghi dinh 30 .docx.")
    p_cr.add_argument("out", type=Path)
    p_cr.add_argument("--title", required=True)
    p_cr.add_argument("--para", action="append", default=[])
    p_cr.add_argument("--no-header", action="store_true")

    p_self = sub.add_parser("selftest", help="Run self-test suite.")
    p_self.add_argument("--fast", action="store_true")

    sub.add_parser("skills-check", help="Validate loaded Vietnamese skill packs and examples.")

    args = parser.parse_args(argv)
    if args.cmd == "run":
        res = run_agent_turn(
            args.query,
            work_dir=Path(args.work_dir).resolve(),
            base_url=args.base_url,
            model=args.model,
            input_file=Path(args.file) if args.file else None,
            use_skills=not args.no_skills,
            use_cloud_tools=args.cloud_tools,
            dry_run=args.dry_run,
        )
        if args.json or args.dry_run:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        else:
            print(res["answer"])
        return 0
    if args.cmd == "mcp-serve":
        return serve_stdio(work_dir=Path(args.work_dir).resolve())
    if args.cmd == "prompt":
        pack = build_web_prompt_pack(
            args.goal,
            template_path=args.template.resolve() if args.template else None,
            target_provider=args.provider,
            copy_to_clipboard=args.copy,
        )
        print(json.dumps(pack, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "draft-ingest":
        raw = args.file.read_text(encoding="utf-8") if args.file else (args.text if args.text is not None else sys.stdin.read())
        res = save_draft(Path(args.work_dir).resolve(), raw_text=raw, title=args.title, source="cli_ingest")
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "draft-apply":
        res = apply_draft_to_docx(
            Path(args.work_dir).resolve(),
            draft_id=args.draft_id,
            out_path=args.out.resolve(),
            template_path=args.template.resolve() if args.template else None,
            title_override=args.title,
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "cloud-draft":
        wdir = Path(args.work_dir).resolve()
        pack = build_web_prompt_pack(
            args.goal,
            template_path=args.template.resolve() if args.template else None,
            target_provider="claude",
        )
        reply = call_official_cloud_api(
            pack["prompt_text"],
            provider=args.provider,
            base_url=args.base_url,
            model=args.model,
        )
        saved = save_draft(wdir, raw_text=reply, source=f"cloud_api:{args.provider}")
        out_res: dict[str, object] = {"draft": saved}
        if args.out is not None:
            out_res["docx"] = apply_draft_to_docx(
                wdir,
                draft_id=saved["draft_id"],
                out_path=args.out.resolve(),
                template_path=args.template.resolve() if args.template else None,
            )
        print(json.dumps(out_res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "chat":
        return _cmd_chat(args)
    if args.cmd == "inspect":
        sigs = extract_table_signatures(read_document_xml(args.docx))
        out = [{"table": t["table_index"], "rows": t["rows"], "grid_cols": t["grid_cols"], "grid_pct": t["grid_pct"], "bad_span_rows": t["bad_span_rows"]} for t in sigs]
        print(json.dumps({"docx": str(args.docx), "tables": out}, ensure_ascii=False, indent=2))
        return 0 if not any(t["bad_span_rows"] for t in out) else 1
    if args.cmd == "patch":
        res = patch_docx(args.template, json.loads(args.spec.read_text(encoding="utf-8")), args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["status"] == "PASS" else 1
    if args.cmd == "verify":
        res = verify_docx(args.docx, args.baseline, args.pdf_out, args.png_dir, args.pages, args.use_word)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["status"] in ("PASS", "WARN") else 1
    if args.cmd == "create":
        res = create_vn_docx(args.out, title=args.title, paragraphs=args.para, official_header=not args.no_header)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    if args.cmd == "selftest":
        res = run_selftest(skip_pdf=args.fast)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["selftest"] == "PASS" else 1
    if args.cmd == "skills-check":
        docs, ex = load_skills()
        print(json.dumps({"skills": [d.name for d in docs], "examples": len(ex)}, ensure_ascii=False, indent=2))
        return 0 if docs and ex else 1
    return 2


if __name__ == "__main__":
    raise SystemExit(main())
