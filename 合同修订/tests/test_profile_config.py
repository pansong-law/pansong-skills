from __future__ import annotations

import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "profile_config.py"


class ProfileConfigTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory(prefix="contract-profile-tests-")
        self.root = Path(self.temp_dir.name)
        self.profile_path = self.root / "profile.json"
        self.env = {
            **os.environ,
            "CONTRACT_REDLINE_PROFILE_PATH": str(self.profile_path),
        }

    def tearDown(self) -> None:
        self.temp_dir.cleanup()

    def command(self, *args: str, check: bool = True) -> subprocess.CompletedProcess[str]:
        return subprocess.run(
            ["python3", str(SCRIPT), *args],
            capture_output=True,
            text=True,
            check=check,
            env=self.env,
        )

    def test_status_prompts_for_first_use_initialization(self) -> None:
        payload = json.loads(self.command("status").stdout)

        self.assertFalse(payload["initialized"])
        self.assertEqual(len(payload["questions"]), 2)
        self.assertIn("默认修订人", payload["questions"][0])
        self.assertIn("个性化需求", payload["questions"][1])

    def test_init_persists_author_and_preferences(self) -> None:
        initialized = json.loads(
            self.command(
                "init",
                "--author",
                "示例律师",
                "--preferences",
                "默认保留原版式",
            ).stdout
        )
        status = json.loads(self.command("status").stdout)

        self.assertTrue(initialized["initialized"])
        self.assertEqual(status["default_author"], "示例律师")
        self.assertEqual(status["preferences"], "默认保留原版式")
        self.assertEqual(self.profile_path.stat().st_mode & 0o777, 0o600)

    def test_existing_profile_requires_force_to_update(self) -> None:
        self.command("init", "--author", "示例律师")

        rejected = self.command(
            "init",
            "--author",
            "示例律师",
            check=False,
        )
        self.assertNotEqual(rejected.returncode, 0)
        self.assertIn("--force", rejected.stdout)

        updated = json.loads(
            self.command(
                "init",
                "--author",
                "示例律师",
                "--preferences",
                "无",
                "--force",
            ).stdout
        )
        self.assertEqual(updated["default_author"], "示例律师")


if __name__ == "__main__":
    unittest.main()
