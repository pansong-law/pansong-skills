from __future__ import annotations

import json
import os
import re
import subprocess
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document
from docx.shared import RGBColor


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "word_redline.py"
SKILL_ROOT = Path(__file__).resolve().parents[1]
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class WordRedlineTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory(prefix="word-redline-tests-")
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

    def make_multi_paragraph_docx(self, name: str, count: int) -> Path:
        path = self.root / name
        document = Document()
        for index in range(1, count + 1):
            document.add_paragraph(f"第{index}条：甲方应付款。")
        document.save(path)
        return path

    def wrap_first_paragraph_with_bookmark(self, path: Path) -> None:
        with ZipFile(path) as archive:
            entries = {
                info.filename: archive.read(info.filename)
                for info in archive.infolist()
            }
        ET.register_namespace("w", W_NS)
        root = ET.fromstring(entries["word/document.xml"])
        paragraph = root.find(f".//{{{W_NS}}}body/{{{W_NS}}}p")
        self.assertIsNotNone(paragraph)
        start = ET.Element(
            f"{{{W_NS}}}bookmarkStart",
            {
                f"{{{W_NS}}}id": "99",
                f"{{{W_NS}}}name": "test_bookmark",
            },
        )
        end = ET.Element(
            f"{{{W_NS}}}bookmarkEnd",
            {f"{{{W_NS}}}id": "99"},
        )
        insert_at = 1 if len(paragraph) and paragraph[0].tag.endswith("pPr") else 0
        paragraph.insert(insert_at, start)
        paragraph.append(end)
        entries["word/document.xml"] = ET.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True,
        )
        staged = path.with_suffix(".bookmark.docx")
        with ZipFile(staged, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        staged.replace(path)

    def wrap_first_paragraph_with_move_from(self, path: Path, revision_id: int) -> None:
        with ZipFile(path) as archive:
            entries = {
                info.filename: archive.read(info.filename)
                for info in archive.infolist()
            }
        ET.register_namespace("w", W_NS)
        root = ET.fromstring(entries["word/document.xml"])
        paragraph = root.find(f".//{{{W_NS}}}body/{{{W_NS}}}p")
        self.assertIsNotNone(paragraph)
        run = paragraph.find(f"{{{W_NS}}}r")
        self.assertIsNotNone(run)
        move_from = ET.Element(
            f"{{{W_NS}}}moveFrom",
            {
                f"{{{W_NS}}}id": str(revision_id),
                f"{{{W_NS}}}author": "原修订人",
                f"{{{W_NS}}}date": "2026-08-01T09:00:00+08:00",
            },
        )
        paragraph.remove(run)
        move_from.append(run)
        paragraph.append(move_from)
        entries["word/document.xml"] = ET.tostring(
            root,
            encoding="utf-8",
            xml_declaration=True,
        )
        staged = path.with_suffix(".move.docx")
        with ZipFile(staged, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)
        staged.replace(path)

    def apply_raw(self, plan: dict) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            ["python3", str(SCRIPT), "apply"],
            input=json.dumps(plan, ensure_ascii=False),
            capture_output=True,
            text=True,
            check=False,
            env=self.env,
        )

    def apply(self, plan: dict) -> subprocess.CompletedProcess[str]:
        normalized = json.loads(json.dumps(plan, ensure_ascii=False))
        for index, operation in enumerate(normalized.get("operations", []), start=1):
            operation.setdefault("risk_id", f"TEST-{index}")
            operation.setdefault("risk_category", "other_core")
            operation.setdefault(
                "necessity",
                "测试该操作的定位、写入或文档结构处理是否正确",
            )
        return self.apply_raw(normalized)

    def command(self, *args: str) -> dict:
        result = subprocess.run(
            ["python3", str(SCRIPT), *args],
            capture_output=True,
            text=True,
            check=True,
            env=self.env,
        )
        return json.loads(result.stdout)

    def command_text(self, *args: str) -> str:
        result = subprocess.run(
            ["python3", str(SCRIPT), *args],
            capture_output=True,
            text=True,
            check=True,
            env=self.env,
        )
        return result.stdout

    def read_part(self, path: Path, part: str) -> str:
        with ZipFile(path) as archive:
            return archive.read(part).decode("utf-8")

    def controlled(self, operation: dict, risk_id: str, category: str = "payment") -> dict:
        return {
            **operation,
            "risk_id": risk_id,
            "risk_category": category,
            "necessity": "不修改会造成核心履约条件或责任边界不明确",
        }

    def test_default_is_transactional_in_place_without_extra_docx(self) -> None:
        source = self.make_docx("合同.docx", "甲方应付款。")

        result = self.apply(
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
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["mode"], "in_place")
        self.assertEqual(payload["output"], str(source))
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["合同.docx"],
        )
        self.assertTrue(payload["verify"]["has_revisions"])

    def test_default_author_requires_initialized_profile(self) -> None:
        source = self.make_docx("未初始化合同.docx", "甲方应付款。")
        self.profile_path.unlink()

        result = self.apply(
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
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("尚未初始化", result.stdout)

    def test_default_policy_is_auto_minimal_and_fails_closed(self) -> None:
        source = self.make_docx("默认策略合同.docx", "甲方应付款。")

        missing_controls = self.apply_raw(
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
            }
        )
        self.assertNotEqual(missing_controls.returncode, 0)
        self.assertIn("risk_id", missing_controls.stdout)

        accepted = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "应",
                            "new_text": "应当",
                        },
                        "R1",
                    )
                ],
            }
        )
        self.assertEqual(accepted.returncode, 0, accepted.stdout + accepted.stderr)
        payload = json.loads(accepted.stdout)
        self.assertEqual(payload["review_policy"], "auto_minimal")

    def test_interactive_non_atomic_requires_explicit_user_authorization(self) -> None:
        source = self.make_docx("授权合同.docx", "乙方应履行服务。")
        operation = {
            "type": "replace_paragraph",
            "locator": {"paragraph_index": 1},
            "new_text": "乙方应按照合同约定完整履行服务。",
        }

        rejected = self.apply(
            {
                "source": str(source),
                "review_policy": "interactive",
                "operations": [operation],
            }
        )
        self.assertNotEqual(rejected.returncode, 0)
        self.assertIn("缺少用户明确授权", rejected.stdout)

        accepted = self.apply(
            {
                "source": str(source),
                "review_policy": "interactive",
                "user_authorized_non_atomic": True,
                "non_atomic_authorization_note": "用户明确要求重写第一款",
                "operations": [operation],
            }
        )
        self.assertEqual(accepted.returncode, 0, accepted.stdout + accepted.stderr)

    def test_auto_minimal_allows_short_contiguous_phrase_substitution(self) -> None:
        source = self.make_docx("短语合同.docx", "合同自发布之日起生效。")
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "发布",
                            "new_text": "印发",
                        },
                        "R1",
                        "other_core",
                    )
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def test_auto_minimal_rejects_two_distant_changes_in_one_replace(self) -> None:
        source = self.make_docx(
            "多差异合同.docx",
            "甲方应按照合同约定付款。",
        )
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "甲方应按照合同约定",
                            "new_text": "乙方应按照协议约定",
                        },
                        "R1",
                        "payment",
                    )
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("不连续变化", result.stdout)

    def test_auto_minimal_reports_high_coverage_without_rejection(self) -> None:
        source = self.make_docx(
            "等价整段合同.docx",
            "乙方承担拍摄制作交付义务",
        )
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "乙方承担拍摄制作交付义务",
                            "new_text": "项目成果验收合格后结算",
                        },
                        "R1",
                        "service_scope",
                    )
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        changes = payload["minimality_budget"]["paragraph_changes"]
        self.assertGreaterEqual(changes[0]["original_coverage"], 0.7)
        document_xml = ET.fromstring(self.read_part(source, "word/document.xml"))
        visible = "".join(node.text or "" for node in document_xml.iter(f"{{{W_NS}}}t"))
        self.assertEqual(visible, '项目成果验收合格后结算')

    def test_auto_minimal_allows_short_high_coverage_substitution(self) -> None:
        source = self.make_docx("短段重写合同.docx", "应付款。")
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "应付款。",
                            "new_text": "须履约。",
                        },
                        "R1",
                        "payment",
                    )
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        changes = payload["minimality_budget"]["paragraph_changes"]
        self.assertGreaterEqual(changes[0]["original_coverage"], 0.7)
        document_xml = ET.fromstring(self.read_part(source, "word/document.xml"))
        visible = "".join(node.text or "" for node in document_xml.iter(f"{{{W_NS}}}t"))
        self.assertEqual(visible, '须履约。')

    def test_auto_minimal_allows_native_insert_delete_without_ratio_rejection(self) -> None:
        source = self.make_docx(
            "组合整段合同.docx",
            "乙方应按照甲方要求完成全部拍摄、制作及交付工作。",
        )
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "insert_before",
                            "locator": {"paragraph_index": 1},
                            "anchor_text": "乙方应按照甲方要求",
                            "text": "项目成果经甲方验收合格后，乙方方可申请结算。",
                        },
                        "R1",
                        "service_scope",
                    ),
                    self.controlled(
                        {
                            "type": "delete_text",
                            "locator": {"paragraph_index": 1},
                            "target_text": "乙方应按照甲方要求完成全部拍摄、制作及交付工作。",
                        },
                        "R1",
                        "service_scope",
                    ),
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        changes = payload["minimality_budget"]["paragraph_changes"]
        self.assertGreaterEqual(changes[0]["original_coverage"], 0.7)
        document_xml = ET.fromstring(self.read_part(source, "word/document.xml"))
        visible = "".join(node.text or "" for node in document_xml.iter(f"{{{W_NS}}}t"))
        self.assertEqual(visible, '项目成果经甲方验收合格后，乙方方可申请结算。')

    def test_auto_minimal_allows_short_native_insert_delete(self) -> None:
        source = self.make_docx("短段组合重写合同.docx", "应付款。")
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "insert_before",
                            "locator": {"paragraph_index": 1},
                            "anchor_text": "应付款。",
                            "text": "须履约。",
                        },
                        "R1",
                        "payment",
                    ),
                    self.controlled(
                        {
                            "type": "delete_text",
                            "locator": {"paragraph_index": 1},
                            "target_text": "应付款。",
                        },
                        "R1",
                        "payment",
                    ),
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        changes = payload["minimality_budget"]["paragraph_changes"]
        self.assertGreaterEqual(changes[0]["original_coverage"], 0.7)
        document_xml = ET.fromstring(self.read_part(source, "word/document.xml"))
        visible = "".join(node.text or "" for node in document_xml.iter(f"{{{W_NS}}}t"))
        self.assertEqual(visible, '须履约。')

    def test_auto_minimal_allows_large_aggregate_atomic_changes(self) -> None:
        source = self.make_docx(
            "拆分整段合同.docx",
            "甲方应履行全部合同义务。",
        )
        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "甲方应履行",
                            "new_text": "乙方仅承担",
                        },
                        "R1",
                        "service_scope",
                    ),
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "全部合同义务",
                            "new_text": "验收后的付款责任",
                        },
                        "R1",
                        "service_scope",
                    ),
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        changes = payload["minimality_budget"]["paragraph_changes"]
        self.assertGreaterEqual(changes[0]["original_coverage"], 0.7)
        document_xml = ET.fromstring(self.read_part(source, "word/document.xml"))
        visible = "".join(node.text or "" for node in document_xml.iter(f"{{{W_NS}}}t"))
        self.assertEqual(visible, '乙方仅承担验收后的付款责任。')

    def test_interactive_cannot_be_used_for_atomic_plan(self) -> None:
        source = self.make_docx("错误降级合同.docx", "甲方应付款。")
        result = self.apply_raw(
            {
                "source": str(source),
                "review_policy": "interactive",
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                    }
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("原子计划必须使用默认 auto_minimal", result.stdout)

    def test_interactive_rejects_atomic_diff_marked_allow_non_atomic(self) -> None:
        source = self.make_docx("伪非原子合同.docx", "甲方应付款。")
        result = self.apply_raw(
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
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("实际只有一个连续差异", result.stdout)

    def test_interactive_rejects_silent_paragraph_relocation(self) -> None:
        source = self.root / "互动定位合同.docx"
        document = Document()
        document.add_paragraph("第一条：甲方付款。")
        document.add_paragraph("第二条：甲方应按照合同约定付款。")
        document.save(source)
        result = self.apply_raw(
            {
                "source": str(source),
                "review_policy": "interactive",
                "user_authorized_non_atomic": True,
                "non_atomic_authorization_note": "用户明确要求重写第二条",
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "甲方应按照合同约定",
                        "new_text": "乙方应按照协议约定",
                        "allow_non_atomic": True,
                        "atomic_reason": "用户要求整体调整主体和依据",
                    }
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("实际定位不一致", result.stdout)

    def test_preflight_does_not_modify_source(self) -> None:
        source = self.make_docx("预检合同.docx", "甲方应付款。")
        original_bytes = source.read_bytes()
        plan = {
            "source": str(source),
            "operations": [
                self.controlled(
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                    },
                    "R1",
                )
            ],
        }

        result = subprocess.run(
            ["python3", str(SCRIPT), "preflight"],
            input=json.dumps(plan, ensure_ascii=False),
            capture_output=True,
            text=True,
            check=False,
            env=self.env,
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertTrue(payload["preflight"])
        self.assertTrue(payload["source_unchanged"])
        self.assertEqual(
            payload["text_preview"],
            [
                {
                    "paragraph_index": 1,
                    "operation_indices": [1],
                    "original_text": "甲方应付款。",
                    "final_text": "甲方应当付款。",
                }
            ],
        )
        self.assertEqual(source.read_bytes(), original_bytes)
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["预检合同.docx"],
        )

    def test_missing_copy_output_directory_is_not_created(self) -> None:
        source = self.make_docx("另存合同.docx", "甲方应付款。")
        output = self.root / "不存在" / "子目录" / "修订稿.docx"
        plan = {
            "source": str(source),
            "output": str(output),
            "in_place": False,
            "operations": [
                self.controlled(
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                    },
                    "R1",
                )
            ],
        }
        result = self.apply_raw(plan)
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("输出目录不存在", result.stdout)
        self.assertFalse((self.root / "不存在").exists())

    def test_failed_plan_does_not_modify_source_or_leave_temp_docx(self) -> None:
        source = self.make_docx("合同.docx", "甲方应付款。")
        original_bytes = source.read_bytes()

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "应当",
                    },
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "不存在",
                        "new_text": "其他",
                    },
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(source.read_bytes(), original_bytes)
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["合同.docx"],
        )

    def test_timestamps_use_natural_intervals_from_execution_time(self) -> None:
        source = self.make_docx("合同.docx", "甲方付款并在完成验收后开具合法有效的发票。")

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "insert_after",
                        "locator": {"paragraph_index": 1},
                        "anchor_text": "甲方",
                        "text": "应当",
                    },
                    {
                        "type": "insert_after",
                        "locator": {"paragraph_index": 1},
                        "anchor_text": "付款",
                        "text": "并提供付款凭证",
                    },
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": 1},
                        "target_text": "合法有效的发票",
                        "comment_text": "请结合税务要求确认发票类型及开具期限。",
                    },
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        timestamps = [
            datetime.fromisoformat(value)
            for value in payload["verify"]["timestamp_samples"]
        ]
        self.assertEqual(len(timestamps), 3)
        self.assertEqual(timestamps, sorted(timestamps))
        gaps = [
            (timestamps[index] - timestamps[index - 1]).total_seconds()
            for index in range(1, len(timestamps))
        ]
        self.assertTrue(all(gap >= 30 for gap in gaps))
        self.assertEqual(payload["revision_start_time"], timestamps[0].isoformat())
        self.assertEqual(payload["revision_end_time"], timestamps[-1].isoformat())
        self.assertEqual(payload["timing_mode"], "natural_interval")
        self.assertEqual(payload["verify"]["new_future_timestamp_count"], 2)

    def test_user_can_specify_revision_start_time_and_interval(self) -> None:
        source = self.make_docx("指定时间合同.docx", "甲方付款。")

        result = self.apply(
            {
                "source": str(source),
                "start_time": "2026-08-01T09:30:00+08:00",
                "time_step_seconds": 120,
                "operations": [
                    {
                        "type": "insert_after",
                        "locator": {"paragraph_index": 1},
                        "anchor_text": "甲方",
                        "text": "应当",
                    },
                    {
                        "type": "insert_after",
                        "locator": {"paragraph_index": 1},
                        "anchor_text": "付款",
                        "text": "并留存凭证",
                    },
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        timestamps = [
            datetime.fromisoformat(value)
            for value in payload["verify"]["timestamp_samples"]
        ]
        self.assertEqual(len(timestamps), 2)
        self.assertEqual(
            timestamps[0],
            datetime.fromisoformat("2026-08-01T09:30:00+08:00"),
        )
        self.assertEqual((timestamps[1] - timestamps[0]).total_seconds(), 96)
        self.assertEqual(payload["time_interval_seconds"], 120)

    def rewrite_test_dates(self, path: Path, dates: list[str]) -> None:
        with ZipFile(path) as archive:
            entries = {info.filename: archive.read(info.filename) for info in archive.infolist()}
        root = ET.fromstring(entries["word/document.xml"])
        nodes = root.findall(f".//{{{W_NS}}}ins") + root.findall(f".//{{{W_NS}}}del")
        self.assertEqual(len(nodes), len(dates))
        for node, date in zip(nodes, dates):
            node.set(f"{{{W_NS}}}date", date)
        entries["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with ZipFile(path, "w") as archive:
            for name, content in entries.items():
                archive.writestr(name, content)

    def two_timestamp_plan(self, source: Path) -> dict:
        return {
            "source": str(source),
            "operations": [
                {"type": "insert_after", "locator": {"paragraph_index": 1}, "anchor_text": "甲方", "text": "应当"},
                {"type": "insert_after", "locator": {"paragraph_index": 1}, "anchor_text": "付款", "text": "并留存凭证"},
            ],
        }

    def test_strict_timestamp_check_rejects_microsecond_only_differences(self) -> None:
        source = self.make_docx("压缩时间合同.docx", "甲方付款。")
        baseline = self.root / "baseline.docx"
        baseline.write_bytes(source.read_bytes())
        result = self.apply(self.two_timestamp_plan(source))
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.rewrite_test_dates(source, ["2026-10-15T21:00:00.100000+08:00", "2026-10-15T21:00:00.900000+08:00"])
        checked = self.command("verify", "--source", str(source), "--baseline", str(baseline))
        self.assertEqual(checked["timestamp_scope"], "new_records")
        self.assertEqual(checked["timestamp_second_collision_count"], 1)
        self.assertFalse(checked["timestamp_spacing_ok"])
        strict = subprocess.run(["python3", str(SCRIPT), "verify", "--source", str(source), "--baseline", str(baseline), "--require-natural-interval"], capture_output=True, text=True, env=self.env)
        self.assertNotEqual(strict.returncode, 0, strict.stdout)
        self.assertIn("自然间隔", strict.stdout)

    def test_strict_timestamp_check_rejects_unique_but_compressed_seconds(self) -> None:
        source = self.make_docx("间隔不足合同.docx", "甲方付款。")
        result = self.apply(self.two_timestamp_plan(source))
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.rewrite_test_dates(source, ["2026-10-15T21:00:00+08:00", "2026-10-15T21:00:01+08:00"])
        checked = self.command("verify", "--source", str(source), "--author", "测试修订人")
        self.assertEqual(checked["timestamp_second_collision_count"], 0)
        self.assertEqual(checked["timestamp_min_gap_seconds"], 1)
        self.assertFalse(checked["timestamp_spacing_ok"])

    def test_timestamp_baseline_preserves_legacy_duplicates_and_timezone(self) -> None:
        source = self.make_docx("既有时间合同.docx", "甲方付款。")
        document = Document(source)
        document.add_paragraph("双方核对结算单。")
        document.save(source)
        result = self.apply(self.two_timestamp_plan(source))
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.rewrite_test_dates(source, ["2026-08-01T09:00:00Z"] * 2)
        baseline = self.root / "baseline.docx"
        baseline.write_bytes(source.read_bytes())
        result = self.apply({"source": str(source), "operations": [
            {"type": "insert_after", "locator": {"paragraph_index": 2}, "anchor_text": "双方", "text": "应当"},
            {"type": "add_comment", "locator": {"paragraph_index": 2}, "target_text": "结算单", "comment_text": "请确认实际结算条件。"},
        ]})
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        checked = self.command("verify", "--source", str(source), "--baseline", str(baseline), "--require-natural-interval")
        self.assertEqual(checked["timestamp_scope_records"], 2)
        self.assertTrue(checked["timestamp_spacing_ok"])
        self.assertTrue(checked["existing_timestamp_metadata_unchanged"])
        self.assertFalse(checked["timezone_ok"])

    def test_timestamp_baseline_detects_rewriting_existing_dates(self) -> None:
        source = self.make_docx("旧记录保护合同.docx", "甲方付款。")
        result = self.apply(self.two_timestamp_plan(source))
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        baseline = self.root / "baseline.docx"
        baseline.write_bytes(source.read_bytes())
        self.rewrite_test_dates(source, ["2026-08-01T09:00:00+08:00", "2026-08-01T09:01:00+08:00"])
        checked = self.command("verify", "--source", str(source), "--baseline", str(baseline))
        self.assertEqual(checked["timestamp_scope_records"], 0)
        self.assertFalse(checked["existing_timestamp_metadata_unchanged"])

    def test_default_review_durations_are_reduced_by_25_percent(self) -> None:
        code = (
            "import json,sys;"
            f"sys.path.insert(0,{str(SCRIPT.parent)!r});"
            "import word_redline as w;"
            "print(json.dumps(["
            "w.target_review_duration_seconds(80),"
            "w.target_review_duration_seconds(200),"
            "w.target_review_duration_seconds(400),"
            "w.target_review_duration_seconds(401)"
            "]))"
        )
        result = subprocess.run(
            [os.sys.executable, "-c", code],
            capture_output=True,
            text=True,
            check=False,
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertEqual(
            json.loads(result.stdout),
            [1350, 2025, 2700, 3375],
        )

    def test_comment_package_parts_keep_default_namespaces(self) -> None:
        source = self.make_docx("批注合同.docx", "双方应友好协商解决争议。")

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": 1},
                        "target_text": "友好协商",
                        "comment_text": "请确认协商期限。",
                    }
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        relationships_xml = self.read_part(source, "word/_rels/document.xml.rels")
        content_types_xml = self.read_part(source, "[Content_Types].xml")
        self.assertIn(
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
            relationships_xml,
        )
        self.assertNotIn("<pr:Relationships", relationships_xml)
        self.assertIn(
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            content_types_xml,
        )
        self.assertNotIn("<ct:Types", content_types_xml)
        verified = self.command("verify", "--source", str(source))
        self.assertTrue(verified["package_default_namespaces_ok"])

    def test_locator_accepts_occurrence_and_paragraph_hint(self) -> None:
        source = self.make_docx("重复锚点合同.docx", "甲方付款，甲方验收。")

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "insert_after",
                        "locator": {
                            "paragraph_index": 1,
                            "paragraph_hint": "甲方验收",
                            "occurrence": 2,
                        },
                        "anchor_text": "甲方",
                        "text": "组织",
                    }
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        accepted = subprocess.run(
            ["pandoc", "--track-changes=accept", "-t", "plain", str(source)],
            capture_output=True,
            text=True,
            check=True,
        ).stdout
        self.assertIn("甲方付款，甲方组织验收。", accepted)

    def test_leading_spaces_do_not_shift_insert_anchor(self) -> None:
        source = self.make_docx("合同.docx", "  甲方付款。")

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "insert_after",
                        "locator": {"paragraph_index": 1},
                        "anchor_text": "甲方",
                        "text": "应当",
                    }
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        inspected = self.command(
            "inspect",
            "--source",
            str(source),
            "--start",
            "1",
            "--limit",
            "1",
        )
        self.assertEqual(inspected["paragraphs"][0]["text"], "  甲方应当付款。")

    def test_compact_inspect_preserves_indices_spaces_and_structure_traits(self) -> None:
        source = self.root / "紧凑读取合同.docx"
        document = Document()
        document.add_paragraph("  第一条：服务内容")
        document.add_paragraph("")
        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "验收标准"
        document.save(source)

        detailed = self.command(
            "inspect",
            "--source",
            str(source),
            "--start",
            "1",
            "--limit",
            "0",
        )
        compact = self.command_text(
            "inspect",
            "--source",
            str(source),
            "--start",
            "1",
            "--limit",
            "0",
            "--format",
            "compact",
        )

        self.assertIn(
            f"paragraphs={detailed['paragraph_count']} window=1-{detailed['paragraph_count']}",
            compact,
        )
        self.assertIn("<!-- p:1 body safe heading -->  第一条：服务内容", compact)
        self.assertIn("<!-- p:2 body safe -->\n", compact)
        table_paragraph = next(
            paragraph
            for paragraph in detailed["paragraphs"]
            if paragraph["container"] == "table"
        )
        self.assertIn(
            f"<!-- p:{table_paragraph['index']} table safe -->验收标准",
            compact,
        )
        compact_indices = [
            int(match)
            for match in re.findall(r"<!-- p:(\d+) ", compact)
        ]
        self.assertEqual(
            compact_indices,
            [paragraph["index"] for paragraph in detailed["paragraphs"]],
        )

    def test_existing_revisions_can_be_preserved_while_editing_plain_text(self) -> None:
        source = self.make_docx("合同.docx", "甲方应付款。")
        first = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "应",
                        "new_text": "须",
                    }
                ],
            }
        )
        self.assertEqual(first.returncode, 0, first.stdout + first.stderr)

        second = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "付款",
                        "new_text": "结算",
                    }
                ],
            }
        )
        self.assertEqual(second.returncode, 0, second.stdout + second.stderr)
        payload = json.loads(second.stdout)
        self.assertEqual(payload["verify"]["new_revisions"], 2)
        self.assertEqual(payload["verify"]["total_revisions"], 4)
        self.assertTrue(payload["verify"]["revision_ids_unique"])
        self.assertEqual(
            sorted(path.name for path in self.root.glob("*.docx")),
            ["合同.docx"],
        )

    def test_new_revision_ids_follow_existing_move_revision_ids(self) -> None:
        source = self.root / "移动修订合同.docx"
        document = Document()
        document.add_paragraph("第一条：原有移动修订。")
        document.add_paragraph("第二条：甲方应付款。")
        document.save(source)
        self.wrap_first_paragraph_with_move_from(source, 50)

        result = self.apply_raw(
            {
                "source": str(source),
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 2},
                            "old_text": "应",
                            "new_text": "应当",
                        },
                        "R1",
                    )
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        verified = self.command("verify", "--source", str(source))
        self.assertTrue(verified["revision_ids_unique"])
        document_xml = self.read_part(source, "word/document.xml")
        generated_ids = [
            int(value)
            for value in re.findall(r'<w:(?:ins|del)\b[^>]*w:id="(\d+)"', document_xml)
        ]
        self.assertTrue(generated_ids)
        self.assertGreater(min(generated_ids), 50)

    def test_creator_and_font_color_are_preserved(self) -> None:
        source = self.make_docx(
            "合同.docx",
            "红色条款",
            creator="原作者",
            color=RGBColor(255, 0, 0),
        )

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "replace_text",
                        "locator": {"paragraph_index": 1},
                        "old_text": "条款",
                        "new_text": "约定",
                    }
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        document_xml = self.read_part(source, "word/document.xml")
        core_xml = self.read_part(source, "docProps/core.xml")
        self.assertIn('w:val="FF0000"', document_xml)
        self.assertIn("<dc:creator>原作者</dc:creator>", core_xml)
        self.assertIn("<cp:lastModifiedBy>测试修订人</cp:lastModifiedBy>", core_xml)

    def test_inspect_and_verify_report_structural_risks(self) -> None:
        source = self.root / "表格合同.docx"
        document = Document()
        document.add_paragraph("服务内容")
        table = document.add_table(rows=1, cols=1)
        table.cell(0, 0).text = "验收标准"
        document.save(source)

        inspected = self.command(
            "inspect",
            "--source",
            str(source),
            "--start",
            "1",
            "--limit",
            "0",
        )
        self.assertEqual(inspected["structure"]["table_count"], 1)
        table_paragraphs = [
            paragraph
            for paragraph in inspected["paragraphs"]
            if paragraph["container"] == "table"
        ]
        self.assertTrue(table_paragraphs)

        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": table_paragraphs[0]["index"]},
                        "target_text": "验收标准",
                        "comment_text": "请确认验收标准是否完整。",
                    }
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        verified = self.command("verify", "--source", str(source))
        self.assertTrue(verified["comment_links_ok"])
        self.assertTrue(verified["zip_integrity_ok"])
        self.assertTrue(verified["xml_integrity_ok"])

    def test_verify_accepts_existing_point_comment(self) -> None:
        source = self.make_docx("点批注.docx", "甲方应付款。")
        result = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": 1},
                        "target_text": "付款",
                        "comment_text": "核对付款条件。",
                    }
                ],
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

        with ZipFile(source) as archive:
            entries = {name: archive.read(name) for name in archive.namelist()}
        root = ET.fromstring(entries["word/document.xml"])
        for tag in ("commentRangeStart", "commentRangeEnd"):
            for node in root.findall(f".//{{{W_NS}}}{tag}"):
                for parent in root.iter():
                    if node in parent:
                        parent.remove(node)
                        break
        entries["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with ZipFile(source, "w") as archive:
            for name, data in entries.items():
                archive.writestr(name, data)

        verified = self.command("verify", "--source", str(source))
        self.assertEqual(verified["comments"], 1)
        self.assertTrue(verified["comment_links_ok"])

    def test_light_review_records_density_without_mechanical_rejection(self) -> None:
        source = self.make_multi_paragraph_docx("轻量合同.docx", 10)
        operations = [
            self.controlled(
                {
                    "type": "replace_text",
                    "locator": {"paragraph_index": index},
                    "old_text": "应",
                    "new_text": "应当",
                },
                f"R{index}",
            )
            for index in range(1, 7)
        ]

        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": operations,
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        assessment = payload["minimality_budget"]
        self.assertEqual(assessment["risk_count"], 6)
        self.assertEqual(assessment["affected_paragraph_count"], 6)
        self.assertIn("不作为停止条件", assessment["decision_basis"])

    def test_auto_minimal_counts_risks_not_atomic_operations(self) -> None:
        source = self.make_multi_paragraph_docx("风险分组合同.docx", 6)
        operations = [
            self.controlled(
                {
                    "type": "replace_text",
                    "locator": {"paragraph_index": index},
                    "old_text": "应",
                    "new_text": "应当",
                },
                f"R{((index - 1) // 2) + 1}",
            )
            for index in range(1, 7)
        ]
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": operations,
            }
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["minimality_budget"]["risk_count"], 3)
        self.assertEqual(payload["minimality_budget"]["body_operation_count"], 6)

    def test_auto_minimal_rejects_silent_paragraph_relocation(self) -> None:
        source = self.root / "定位合同.docx"
        document = Document()
        document.add_paragraph("第一条：甲方付款。")
        document.add_paragraph("第二条：乙方交付。")
        document.save(source)
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "交付",
                            "new_text": "完成交付",
                        },
                        "R1",
                        "delivery_acceptance",
                    )
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("实际定位不一致", result.stdout)

    def test_auto_minimal_rejects_unconfirmed_business_term(self) -> None:
        source = self.make_docx("商业条件合同.docx", "乙方应履行合同。")
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "insert_after",
                            "locator": {"paragraph_index": 1},
                            "anchor_text": "履行合同",
                            "text": "并支付10万元履约保证金",
                        },
                        "R1",
                        "payment",
                    )
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("未经原文或用户确认的商业参数", result.stdout)

    def test_auto_minimal_accepts_deterministic_payment_calculation_correction(self) -> None:
        source = self.root / "付款计算合同.docx"
        document = Document()
        document.add_paragraph("合同总价为88750元。")
        document.add_paragraph(
            "甲方支付合同总额的70%作为预付款，即65125元。"
        )
        document.save(source)

        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 2},
                            "old_text": "65125元",
                            "new_text": "62125元",
                            "paragraph_hint": "合同总额的70%",
                        },
                        "R1",
                        "payment",
                    )
                ],
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(
            payload["minimality_budget"]["derived_business_terms"],
            ["62125元"],
        )

    def test_auto_minimal_rejects_unverifiable_amount_correction(self) -> None:
        source = self.root / "不可验证金额合同.docx"
        document = Document()
        document.add_paragraph("合同总价为88750元。")
        document.add_paragraph(
            "甲方支付合同总额的70%作为预付款，即65125元。"
        )
        document.save(source)

        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 2},
                            "old_text": "65125元",
                            "new_text": "62000元",
                            "paragraph_hint": "合同总额的70%",
                        },
                        "R1",
                        "payment",
                    )
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("未经原文或用户确认的商业参数", result.stdout)

    def test_auto_minimal_rejects_allow_non_atomic(self) -> None:
        source = self.make_docx(
            "非原子合同.docx",
            "乙方应按照合同约定及甲方要求履行服务。",
        )
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 1},
                            "old_text": "合同约定及甲方要求",
                            "new_text": "本合同约定及甲方合理的书面要求",
                            "allow_non_atomic": True,
                            "atomic_reason": "整体修改",
                        },
                        "R1",
                        "service_scope",
                    )
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("必须落实原子化修订", result.stdout)

    def test_auto_minimal_applies_atomic_edits_inside_bookmark(self) -> None:
        source = self.make_docx(
            "书签原子合同.docx",
            "（一）对委托服务范围内的具体执行工作有安排权，同时应严格按照合同约定及甲方要求履行服务义务。",
        )
        self.wrap_first_paragraph_with_bookmark(source)
        operations = [
            self.controlled(
                {
                    "type": "insert_before",
                    "locator": {"paragraph_index": 1},
                    "anchor_text": "合同约定",
                    "text": "本",
                    "paragraph_hint": "严格按照合同约定",
                },
                "R1",
                "service_scope",
            ),
            self.controlled(
                {
                    "type": "replace_text",
                    "locator": {"paragraph_index": 1},
                    "old_text": "甲方要求",
                    "new_text": "甲方合理、明确的书面要求",
                    "paragraph_hint": "甲方要求履行服务义务",
                },
                "R1",
                "service_scope",
            ),
            self.controlled(
                {
                    "type": "insert_after",
                    "locator": {"paragraph_index": 1},
                    "anchor_text": "履行服务义务。",
                    "text": "超出范围的要求应另行书面确认。",
                    "paragraph_hint": "履行服务义务。",
                },
                "R1",
                "service_scope",
            ),
        ]

        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": operations,
            }
        )

        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        payload = json.loads(result.stdout)
        self.assertEqual(payload["minimality_budget"]["non_atomic_rewrite_count"], 0)
        self.assertEqual(payload["minimality_budget"]["paragraph_rewrite_count"], 0)
        inspected = self.command("inspect", "--source", str(source), "--start", "1", "--limit", "1")
        self.assertIn("本合同约定", inspected["paragraphs"][0]["text"])
        self.assertIn("甲方合理、明确的书面要求", inspected["paragraphs"][0]["text"])
        self.assertIn("超出范围的要求应另行书面确认", inspected["paragraphs"][0]["text"])

    def test_auto_minimal_rejects_replace_paragraph(self) -> None:
        source = self.make_docx("整段替换合同.docx", "乙方应履行服务。")
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_paragraph",
                            "locator": {"paragraph_index": 1},
                            "new_text": "乙方应按照本合同约定履行服务。",
                        },
                        "R1",
                        "service_scope",
                    )
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("禁止整段替换", result.stdout)

    def test_auto_minimal_rejects_low_value_force_majeure_comment(self) -> None:
        source = self.make_docx(
            "不可抗力合同.docx",
            "不可抗力发生后【3】日内通知对方。",
        )
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "add_comment",
                            "locator": {"paragraph_index": 1},
                            "target_text": "【3】",
                            "comment_text": "请确认通知期限。",
                        },
                        "R1",
                        "commercial_confirmation",
                    )
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("不提示低价值填空事项", result.stdout)

    def test_auto_minimal_rejects_verbose_comment(self) -> None:
        source = self.make_docx("冗长批注合同.docx", "尾款以验收合格为条件。")
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "add_comment",
                            "locator": {"paragraph_index": 1},
                            "target_text": "验收合格",
                            "comment_text": "建议进一步明确甲方逾期不组织验收时尾款付款期限如何起算以及乙方可以采取何种救济措施。",
                        },
                        "R1",
                        "commercial_confirmation",
                    )
                ],
            }
        )

        self.assertNotEqual(result.returncode, 0)
        self.assertIn("批注应一句话说清", result.stdout)

    def test_auto_minimal_preserves_existing_revisions_and_edits_safe_paragraph(self) -> None:
        source = self.root / "已有修订合同.docx"
        document = Document()
        document.add_paragraph("甲方应付款。")
        document.add_paragraph("乙方应交付。")
        document.save(source)
        first = self.apply(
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
            }
        )
        self.assertEqual(first.returncode, 0, first.stdout + first.stderr)

        second = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 2},
                            "old_text": "交付",
                            "new_text": "完成交付",
                        },
                        "R1",
                        "delivery_acceptance",
                    )
                ],
            }
        )
        self.assertEqual(second.returncode, 0, second.stdout + second.stderr)
        verified = self.command("verify", "--source", str(source))
        self.assertEqual(verified["total_revisions"], 2)

    def test_auto_minimal_preserves_existing_comments_and_continues(self) -> None:
        source = self.root / "已有批注合同.docx"
        document = Document()
        document.add_paragraph("甲方付款。")
        document.add_paragraph("乙方应交付。")
        document.save(source)
        commented = self.apply(
            {
                "source": str(source),
                "operations": [
                    {
                        "type": "add_comment",
                        "locator": {"paragraph_index": 1},
                        "target_text": "甲方付款",
                        "comment_text": "请确认付款安排。",
                    }
                ],
            }
        )
        self.assertEqual(commented.returncode, 0, commented.stdout + commented.stderr)

        revised = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "replace_text",
                            "locator": {"paragraph_index": 2},
                            "old_text": "应",
                            "new_text": "应当",
                        },
                        "R1",
                        "delivery_acceptance",
                    )
                ],
            }
        )
        self.assertEqual(revised.returncode, 0, revised.stdout + revised.stderr)
        verified = self.command("verify", "--source", str(source))
        self.assertEqual(verified["comments"], 1)
        self.assertEqual(verified["total_revisions"], 1)

    def test_auto_minimal_requires_occurrence_for_repeated_anchor(self) -> None:
        source = self.make_docx("重复锚点合同.docx", "甲方付款，乙方付款。")
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "insert_after",
                            "locator": {"paragraph_index": 1},
                            "anchor_text": "付款",
                            "text": "后开票",
                        },
                        "R1",
                    )
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("必须显式填写 occurrence", result.stdout)

    def test_auto_minimal_rejects_occurrence_outside_hint(self) -> None:
        source = self.make_docx("重复目标合同.docx", "本合同生效，双方签合同署书面文件。")
        result = self.apply(
            {
                "source": str(source),
                "review_policy": "auto_minimal",
                "operations": [
                    self.controlled(
                        {
                            "type": "delete_text",
                            "locator": {"paragraph_index": 1},
                            "target_text": "合同",
                            "occurrence": 1,
                            "paragraph_hint": "签合同署书面文件",
                        },
                        "R1",
                    )
                ],
            }
        )
        self.assertNotEqual(result.returncode, 0)
        self.assertIn("不在 paragraph_hint 范围内", result.stdout)

    def test_review_framework_requires_equivalent_clause_scan(self) -> None:
        framework = (SKILL_ROOT / "references" / "review-framework.md").read_text(
            encoding="utf-8"
        )
        skill = (SKILL_ROOT / "SKILL.md").read_text(encoding="utf-8")

        self.assertIn("总则、服务范围、具体义务、责任条款和附件", framework)
        self.assertIn("上位和同义表述", framework)
        self.assertIn("反向吞没修改的关联条款", skill)

    def test_review_scale_precedence_is_explicit(self) -> None:
        scale = (SKILL_ROOT / "references" / "review-scale.md").read_text(
            encoding="utf-8"
        )

        self.assertIn("本次指令明确指定强势、平等或弱势尺度", scale)
        self.assertIn("先询问用户并等待答复", scale)
        self.assertIn("政府部门、事业单位或明显强势的大型机构", scale)
        self.assertIn("不得因为用户代表甲方、乙方或其他一方，就推定尺度", scale)

    def test_review_level_sediment_is_removed(self) -> None:
        checked_paths = [
            SKILL_ROOT / "SKILL.md",
            SKILL_ROOT / "references" / "plan-schema.md",
            SKILL_ROOT / "scripts" / "word_redline.py",
        ]

        for path in checked_paths:
            text = path.read_text(encoding="utf-8")
            self.assertNotIn("review_level", text)
            self.assertNotIn("standard_review_triggers", text)


if __name__ == "__main__":
    unittest.main()
