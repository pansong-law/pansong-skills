#!/usr/bin/env python3
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


PROFILE_MODULE_PATH = (
    Path(__file__).resolve().parents[2]
    / "合同修订"
    / "scripts"
    / "profile_config.py"
)


def load_profile_module():
    if not PROFILE_MODULE_PATH.is_file():
        raise SystemExit(
            '{"ok": false, "error": "缺少共享用户配置模块：合同修订/scripts/profile_config.py"}'
        )
    module_directory = str(PROFILE_MODULE_PATH.parent)
    if module_directory not in sys.path:
        sys.path.insert(0, module_directory)
    spec = importlib.util.spec_from_file_location(
        "shared_redline_profile_config",
        PROFILE_MODULE_PATH,
    )
    if spec is None or spec.loader is None:
        raise SystemExit(
            '{"ok": false, "error": "无法加载共享用户配置模块。"}'
        )
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


if __name__ == "__main__":
    load_profile_module().main()
