#!/usr/bin/env python3
from __future__ import annotations

import importlib.util
import sys
from pathlib import Path


ENGINE_PATH = (
    Path(__file__).resolve().parents[2]
    / "合同修订"
    / "scripts"
    / "word_redline.py"
)


def load_engine():
    if not ENGINE_PATH.is_file():
        raise SystemExit(
            '{"ok": false, "error": "缺少共享红线执行引擎：合同修订/scripts/word_redline.py"}'
        )
    engine_directory = str(ENGINE_PATH.parent)
    if engine_directory not in sys.path:
        sys.path.insert(0, engine_directory)
    spec = importlib.util.spec_from_file_location(
        "shared_word_redline_engine",
        ENGINE_PATH,
    )
    if spec is None or spec.loader is None:
        raise SystemExit(
            '{"ok": false, "error": "无法加载共享红线执行引擎。"}'
        )
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


if __name__ == "__main__":
    load_engine().main(profile="document")
