"""Unit and integration tests for VietDocs AI OOXML engine, skills router, and LFM3 agent."""

from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

from vietdocs_ai import lfm3_agent, ooxml_qa, skills_loader  # noqa: E402


class TestVietDocsAI(unittest.TestCase):
    def test_ooxml_fast_selftest(self) -> None:
        res = ooxml_qa.run_selftest(skip_pdf=True)
        self.assertEqual(res["selftest"], "PASS")
        self.assertTrue(res["color_EE0000_preserved"])
        self.assertTrue(res["split_run_replaced"])
        self.assertEqual(res["patch"]["grid_diffs"], 0)

    def test_create_read_and_forbidden_leak(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tdir = Path(td)
            doc = tdir / "don.docx"
            out = tdir / "don_patched.docx"
            res = ooxml_qa.create_vn_docx(
                doc,
                title="ĐƠN XIN NGHỈ PHÉP",
                paragraphs=["Kính gửi Ban Giám đốc.", "Tên tôi là {{HO_TEN}}."],
                table_rows=[["STT", "Ghi chú"], ["1", "MẪU CŨ"]],
            )
            self.assertEqual(res["status"], "PASS")
            txt = ooxml_qa.read_docx_text(doc)
            self.assertIn("ĐƠN XIN NGHỈ PHÉP", txt["text"])

            fail_patch = ooxml_qa.patch_docx(
                doc,
                {"cells": [], "replacements": {"{{HO_TEN}}": "Nguyễn An"}, "forbidden_terms": ["MẪU CŨ"]},
                out,
            )
            self.assertEqual(fail_patch["status"], "FAIL")
            self.assertEqual(fail_patch["stale_leaks"], ["MẪU CŨ"])

    def test_skill_router_compactness(self) -> None:
        docs, ex = skills_loader.route_skills_and_examples(
            "Điền họ tên vào file mẫu giữ nguyên khung bảng giúp tôi",
            has_input_file=True,
        )
        self.assertTrue(any("giu_khung" in d.name for d in docs))
        self.assertGreaterEqual(len(ex), 1)
        prompt = skills_loader.build_system_prompt(
            "Tạo đơn xin nghỉ phép chuẩn A4", has_input_file=False
        )
        self.assertLess(len(prompt), 4000)

    def test_path_confinement_and_secret_blocking(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            with self.assertRaises(PermissionError):
                lfm3_agent.resolve_safe_path("../outside.docx", root)
            with self.assertRaises(PermissionError):
                lfm3_agent.resolve_safe_path(".env", root)
            with self.assertRaises(PermissionError):
                lfm3_agent.resolve_safe_path("secrets/api_key.json", root)
            safe = lfm3_agent.resolve_safe_path("ok.docx", root)
            self.assertEqual(safe, (root / "ok.docx").resolve())

    def test_agent_dry_run_and_mocked_tool_loop(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            dry = lfm3_agent.run_agent_turn(
                "Tạo đơn nghỉ phép A4", work_dir=root, dry_run=True
            )
            self.assertTrue(dry["dry_run"])
            self.assertEqual(dry["tool_count"], len(lfm3_agent.TOOLS_SCHEMA))

            responses = [
                {
                    "choices": [
                        {
                            "message": {
                                "role": "assistant",
                                "content": "",
                                "tool_calls": [
                                    {
                                        "id": "call_1",
                                        "type": "function",
                                        "function": {
                                            "name": "create_vn_document",
                                            "arguments": json.dumps(
                                                {
                                                    "out_path": "thong_bao.docx",
                                                    "title": "THÔNG BÁO",
                                                    "paragraphs": ["Nội dung thông báo mẫu."],
                                                },
                                                ensure_ascii=False,
                                            ),
                                        },
                                    }
                                ],
                            }
                        }
                    ]
                },
                {
                    "choices": [
                        {
                            "message": {
                                "role": "assistant",
                                "content": "Đã tạo xong tệp thong_bao.docx chuẩn A4.",
                            }
                        }
                    ]
                },
            ]
            with mock.patch.object(lfm3_agent, "_post_chat_completion", side_effect=responses):
                res = lfm3_agent.run_agent_turn("Tạo thông báo A4 tên thong_bao.docx", work_dir=root)
            self.assertTrue((root / "thong_bao.docx").exists())
            self.assertIn("thong_bao.docx", res["answer"])
            self.assertEqual(res["tool_trace"][0]["result"]["status"], "PASS")


if __name__ == "__main__":
    unittest.main()
