"""Command-line entrypoint for VietDocs AI."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from vietdocs_ai import __version__
from vietdocs_ai.lfm3_agent import run_agent_turn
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
    p_run.add_argument("--dry-run", action="store_true")
    p_run.add_argument("--json", action="store_true")

    p_chat = sub.add_parser("chat", help="Interactive Vietnamese CLI chat.")
    p_chat.add_argument("--work-dir", default=".")
    p_chat.add_argument("--file", default=None)
    p_chat.add_argument("--base-url", default="http://127.0.0.1:8080/v1")
    p_chat.add_argument("--model", default="LFM3-1.7B")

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
            dry_run=args.dry_run,
        )
        if args.json or args.dry_run:
            print(json.dumps(res, ensure_ascii=False, indent=2))
        else:
            print(res["answer"])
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
