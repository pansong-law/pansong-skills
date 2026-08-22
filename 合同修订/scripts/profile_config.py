#!/usr/bin/env python3
from __future__ import annotations

import argparse
import json
import os
import tempfile
from pathlib import Path
from typing import Any


PROFILE_ENV = "CONTRACT_REDLINE_PROFILE_PATH"
PROFILE_DIR_NAME = "contract-redline"
PROFILE_FILE_NAME = "profile.json"


class ProfileError(ValueError):
    pass


def profile_path() -> Path:
    explicit_path = os.environ.get(PROFILE_ENV)
    if explicit_path:
        return Path(explicit_path).expanduser()

    xdg_config_home = os.environ.get("XDG_CONFIG_HOME")
    config_home = (
        Path(xdg_config_home).expanduser()
        if xdg_config_home
        else Path.home() / ".config"
    )
    return config_home / PROFILE_DIR_NAME / PROFILE_FILE_NAME


def normalize_profile(payload: Any) -> dict[str, str]:
    if not isinstance(payload, dict):
        raise ProfileError("用户配置必须是 JSON 对象。")

    author = payload.get("default_author")
    if not isinstance(author, str) or not author.strip():
        raise ProfileError("用户配置缺少非空的 default_author。")

    preferences = payload.get("preferences", "")
    if not isinstance(preferences, str):
        raise ProfileError("用户配置中的 preferences 必须是字符串。")

    return {
        "default_author": author.strip(),
        "preferences": preferences.strip(),
    }


def load_profile(*, required: bool = True) -> dict[str, str] | None:
    path = profile_path()
    if not path.exists():
        if required:
            raise ProfileError(
                "合同修订 Skill 尚未初始化。请先运行 profile_config.py init。"
            )
        return None

    try:
        payload = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ProfileError(f"用户配置 JSON 无法解析：{exc}") from exc
    except OSError as exc:
        raise ProfileError(f"无法读取用户配置：{exc}") from exc

    return normalize_profile(payload)


def write_profile(*, author: str, preferences: str, force: bool) -> dict[str, str]:
    normalized_author = author.strip()
    if not normalized_author:
        raise ProfileError("默认修订人不能为空。")

    path = profile_path()
    if path.exists() and not force:
        raise ProfileError("用户配置已经存在；如需更新，请增加 --force。")

    payload = {
        "default_author": normalized_author,
        "preferences": preferences.strip(),
    }
    path.parent.mkdir(parents=True, exist_ok=True)

    temp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            prefix=".profile-",
            suffix=".json",
            dir=path.parent,
            delete=False,
        ) as temp_file:
            temp_path = Path(temp_file.name)
            json.dump(payload, temp_file, ensure_ascii=False, indent=2)
            temp_file.write("\n")
        os.chmod(temp_path, 0o600)
        temp_path.replace(path)
    finally:
        if temp_path is not None and temp_path.exists():
            temp_path.unlink()

    return payload


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="合同修订 Skill 用户配置")
    subparsers = parser.add_subparsers(dest="command", required=True)

    subparsers.add_parser("status", help="查看是否已经完成首次初始化")

    init_parser = subparsers.add_parser("init", help="初始化或更新用户配置")
    init_parser.add_argument("--author", required=True, help="默认修订人名称")
    init_parser.add_argument(
        "--preferences",
        default="",
        help="其他个性化需求；没有时可留空或填写“无”",
    )
    init_parser.add_argument(
        "--force",
        action="store_true",
        help="覆盖已经存在的用户配置",
    )
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    path = profile_path()

    try:
        if args.command == "status":
            profile = load_profile(required=False)
            payload: dict[str, Any] = {
                "ok": True,
                "initialized": profile is not None,
                "profile_path": str(path),
            }
            if profile is not None:
                payload.update(profile)
            else:
                payload["questions"] = [
                    "默认修订人显示什么名称？",
                    "还有无其他个性化需求？没有可答“无”。",
                ]
        elif args.command == "init":
            profile = write_profile(
                author=args.author,
                preferences=args.preferences,
                force=args.force,
            )
            payload = {
                "ok": True,
                "initialized": True,
                "profile_path": str(path),
                **profile,
            }
        else:
            parser.error(f"未知命令：{args.command}")
            return
    except ProfileError as exc:
        payload = {
            "ok": False,
            "initialized": False,
            "profile_path": str(path),
            "error": str(exc),
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        raise SystemExit(1)

    print(json.dumps(payload, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
