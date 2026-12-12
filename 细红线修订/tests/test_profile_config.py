from __future__ import annotations

import json
import os
import subprocess
import tempfile
import unittest
from pathlib import Path


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "profile_config.py"


class FineRedlineProfileConfigTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp_dir = tempfile.TemporaryDirectory(prefix="fine-profile-tests-")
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

    def test_status_and_init_work_through_fine_redline_entrypoint(self) -> None:
        before = json.loads(self.command("status").stdout)
        self.assertFalse(before["initialized"])
        self.assertEqual(len(before["questions"]), 2)

        initialized = json.loads(
            self.command(
                "init",
                "--author",
                "王律师",
                "--preferences",
                "保持原格式",
            ).stdout
        )
        self.assertTrue(initialized["initialized"])
        self.assertEqual(initialized["default_author"], "王律师")

        after = json.loads(self.command("status").stdout)
        self.assertTrue(after["initialized"])
        self.assertEqual(after["default_author"], "王律师")
        self.assertEqual(after["preferences"], "保持原格式")


if __name__ == "__main__":
    unittest.main()
