from __future__ import annotations

import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

from docx import Document
from docx.shared import RGBColor


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "word_redline.py"


class FineRedlineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory(prefix="fine-redline-tests-")
        self.root = Path(self.temp_dir.name)
        self.profile_path = self.root / "profile.json"
        self.profile_path.write_text(
            json.dumps(
                {
                    "default_author": "测试修订人",
                    "preferences": "无",
                },
                ensure_ascii=False,
            ),
            encoding="utf-8",
        )
        self.env = {
            **os.environ,
            "CONTRACT_REDLINE_PROFILE_PATH": str(self.profile_path),
        }

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def make_docx(
        self,
        name: str,
        text: str,
        *,
        creator: str = "原作者",
        color: RGBColor | None = None,
    ) -> Path:
        path = self.root / name
        document = Document()
        document.core_properties.author = creator
        paragraph = document.add_paragraph()
        run = paragraph.add_run(text)
        if color is not None:
            run.font.color.rgb = color
        document.save(path)
        return path

    def run_plan(
        self,
        command: str,
        plan: dict,
    ) -> subprocess.CompletedProcess[str]:
        normalized = dict(plan)
        normalized.setdefault("document_kind", "non_contract")
        return subprocess.run(
            ["python3", str(SCRIPT), command],
            input=json.dumps(normalized, ensure_ascii=False),
            capture_output=True,
            text=True,
            check=False,
            env=self.env,
        )

    def read_part(self, path: Path, part: str) -> str:
        with ZipFile(path) as archive:
            return archive.read(part).decode("utf-8")

    def test_document_profile_defaults_to_atomic_transactional_mode(self) -> None:
        source = self.make_docx("通知.docx", "本通知自发布之日起执行。")
        result = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "发布",
                        "new_text": "印发",
                    }
                ],
            },
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["profile"], "document")
        self.assertEqual(payload["document_kind"], "non_contract")
        self.assertEqual(payload["review_policy"], "auto_minimal")
        self.assertNotIn("review_level", payload)
        self.assertEqual(payload["mode"], "in_place")
        self.assertTrue(payload["verify"]["has_revisions"])
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["通知.docx"],
        )

    def test_default_rejects_paragraph_and_non_atomic_rewrites(self) -> None:
        source = self.make_docx("制度.docx", "员工应遵守本制度。")

        paragraph_result = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_paragraph",
                        "locator": {"paragraph_index": 1},
                        "new_text": "全体员工均应严格遵守本制度。",
                    }
                ],
            },
        )
        self.assertNotEqual(paragraph_result.returncode, 0)
        self.assertIn("禁止整段替换", paragraph_result.stdout)

        non_atomic_result = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "员工应遵守",
                        "new_text": "全体员工均应严格遵守",
                        "allow_non_atomic": True,
                        "atomic_reason": "整体润色",
                    }
                ],
            },
        )
        self.assertNotEqual(non_atomic_result.returncode, 0)
        self.assertIn("必须落实原子化修订", non_atomic_result.stdout)

    def test_default_reports_high_coverage_without_rejection(self) -> None:
        source = self.make_docx("制度说明.docx", "员工承担材料提交审核义务")
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "员工承担材料提交审核义务",
                        "new_text": "申请事项完成后统一归档",
                    }
                ],
            },
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["text_preview"][0]["final_text"], "申请事项完成后统一归档")
        self.assertGreaterEqual(payload["minimality_budget"]["paragraph_changes"][0]["original_coverage"], 0.7)

    def test_default_allows_short_and_split_high_coverage_changes(self) -> None:
        short_source = self.make_docx("短句说明.docx", "应付款。")
        short_result = self.run_plan(
            "preflight",
            {
                "source": str(short_source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应付款。",
                        "new_text": "须履约。",
                    }
                ],
            },
        )
        self.assertEqual(short_result.returncode, 0, short_result.stdout + short_result.stderr)
        self.assertEqual(json.loads(short_result.stdout)["text_preview"][0]["final_text"], "须履约。")

        split_source = self.make_docx(
            "拆分说明.docx",
            "申请人应提交全部审核材料。",
        )
        split_result = self.run_plan(
            "preflight",
            {
                "source": str(split_source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "申请人应提交",
                        "new_text": "审核人仅接收",
                    },
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "全部审核材料",
                        "new_text": "归档后的结果",
                    },
                ],
            },
        )
        self.assertEqual(split_result.returncode, 0, split_result.stdout + split_result.stderr)
        self.assertEqual(json.loads(split_result.stdout)["text_preview"][0]["final_text"], "审核人仅接收归档后的结果。")

    def test_interactive_rewrite_requires_user_authorization(self) -> None:
        source = self.make_docx("说明.docx", "现将有关情况说明如下。")
        base_plan = {
            "source": str(source),
            "review_policy": "interactive",
            "operations": [
                {
                    "type": "replace_paragraph",
                    "locator": {"paragraph_index": 1},
                    "new_text": "现就有关情况说明如下。",
                }
            ],
        }

        rejected = self.run_plan("apply", base_plan)
        self.assertNotEqual(rejected.returncode, 0)
        self.assertIn("缺少用户明确授权", rejected.stdout)

        accepted = self.run_plan(
            "apply",
            {
                **base_plan,
                "user_authorized_non_atomic": True,
                "non_atomic_authorization_note": "用户明确要求重写该段",
            },
        )
        self.assertEqual(accepted.returncode, 0, accepted.stdout + accepted.stderr)

    def test_interactive_rejects_atomic_diff_marked_allow_non_atomic(self) -> None:
        source = self.make_docx("伪重写说明.docx", "申请人应提交材料。")
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "review_policy": "interactive",
                "user_authorized_non_atomic": True,
                "non_atomic_authorization_note": "用户明确要求重写该处",
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                        "allow_non_atomic": True,
                        "atomic_reason": "用户要求整体处理该处",
                    }
                ],
            },
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("实际只有一个连续差异", result.stdout)

    def test_failed_operation_rolls_back_source(self) -> None:
        source = self.make_docx("函件.docx", "贵方应于三日内回复。")
        original_bytes = source.read_bytes()
        result = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "三日",
                        "new_text": "五日",
                    },
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "不存在的文字",
                        "new_text": "其他文字",
                    },
                ],
            },
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(source.read_bytes(), original_bytes)
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["函件.docx"],
        )

    def test_contract_named_file_is_rejected_by_fine_redline_entry(self) -> None:
        source = self.make_docx("服务合同.docx", "甲方应付款。")
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                    }
                ],
            },
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("请使用合同修订", result.stdout)
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["服务合同.docx"],
        )

    def test_contract_named_file_cannot_self_declare_as_attachment(self) -> None:
        source = self.make_docx("服务合同.docx", "甲方应于三日内付款。")
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "document_kind": "contract_attachment",
                "user_confirmed_document_kind": True,
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "三日",
                        "new_text": "五日",
                    }
                ],
            },
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("不能仅凭 document_kind", result.stdout)

    def test_contract_body_cannot_self_declare_as_attachment(self) -> None:
        source = self.make_docx(
            "正文.docx",
            "甲方与乙方订立本合同。违约责任及争议解决按本合同约定执行。",
        )
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "document_kind": "contract_attachment",
                "user_confirmed_document_kind": True,
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "执行",
                        "new_text": "履行",
                    }
                ],
            },
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("正文特征疑似合同正文", result.stdout)

    def test_preflight_leaves_source_unchanged(self) -> None:
        source = self.make_docx("报告.docx", "项目已经完成。")
        original_bytes = source.read_bytes()
        result = self.run_plan(
            "preflight",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "已经",
                        "new_text": "已",
                    }
                ],
            },
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertTrue(payload["preflight"])
        self.assertEqual(payload["profile"], "document")
        self.assertEqual(source.read_bytes(), original_bytes)

    def test_preserves_creator_and_run_format(self) -> None:
        source = self.make_docx(
            "红色函件.docx",
            "请及时回复。",
            creator="原作者",
            color=RGBColor(255, 0, 0),
        )
        result = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "及时",
                        "new_text": "尽快",
                    }
                ],
            },
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        document_xml = self.read_part(source, "word/document.xml")
        core_xml = self.read_part(source, "docProps/core.xml")
        self.assertIn('w:val="FF0000"', document_xml)
        self.assertIn("<dc:creator>原作者</dc:creator>", core_xml)
        self.assertIn("<cp:lastModifiedBy>测试修订人</cp:lastModifiedBy>", core_xml)

    def test_uninitialized_profile_blocks_apply_without_explicit_author(self) -> None:
        source = self.make_docx("未初始化通知.docx", "请及时回复。")
        missing_profile = self.root / "missing-profile.json"
        env = {
            **os.environ,
            "CONTRACT_REDLINE_PROFILE_PATH": str(missing_profile),
        }
        result = subprocess.run(
            ["python3", str(SCRIPT), "apply"],
            input=json.dumps(
                {
                    "source": str(source),
                    "document_kind": "non_contract",
                    "operations": [
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "及时",
                            "new_text": "尽快",
                        }
                    ],
                },
                ensure_ascii=False,
            ),
            capture_output=True,
            text=True,
            check=False,
            env=env,
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("尚未初始化", result.stdout)

    def test_comment_cannot_target_text_inside_existing_revision(self) -> None:
        source = self.make_docx("已有修订.docx", "请及时回复。")
        first = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "及时",
                        "new_text": "尽快",
                    }
                ],
            },
        )
        self.assertEqual(first.returncode, 0, first.stdout + first.stderr)
        original_bytes = source.read_bytes()

        commented = self.run_plan(
            "apply",
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": 1},
                        "target_text": "尽快",
                        "comment_text": "请明确期限。",
                    }
                ],
            },
        )
        self.assertNotEqual(commented.returncode, 0)
        self.assertIn("已有修订", commented.stdout)
        self.assertEqual(source.read_bytes(), original_bytes)


if __name__ == "__main__":
    unittest.main()
