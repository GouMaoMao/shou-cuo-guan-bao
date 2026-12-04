import argparse
from pathlib import Path

import pytest

from scripts.release import (
    build_commit_message,
    build_executable_path,
    build_gh_release_command,
    parse_commit_summary,
)


def test_parse_commit_summary_trims_surrounding_whitespace() -> None:
    assert parse_commit_summary("  feat: add allocation preview  ") == (
        "feat: add allocation preview"
    )


@pytest.mark.parametrize("summary", ["", "   ", "feat: first line\nfix: second line"])
def test_parse_commit_summary_rejects_empty_or_multiline_values(summary: str) -> None:
    with pytest.raises(argparse.ArgumentTypeError):
        parse_commit_summary(summary)


def test_build_commit_message_includes_version_and_summary() -> None:
    assert build_commit_message("0.2.0", "feat: add allocation preview") == (
        "release v0.2.0: feat: add allocation preview"
    )


def test_build_executable_path_includes_version_suffix(tmp_path: Path) -> None:
    assert build_executable_path("0.2.0", root=tmp_path) == (
        tmp_path / "dist" / "shou-cuo-guan-bao-v0.2.0.exe"
    )


def test_build_gh_release_command_creates_tagged_release_with_exe(tmp_path: Path) -> None:
    executable = build_executable_path("0.2.0", root=tmp_path)
    assert build_gh_release_command(
        "0.2.0",
        "feat: 增加版本更新提示",
        "abc1234567890",
        executable,
    ) == [
        "gh",
        "release",
        "create",
        "v0.2.0",
        str(executable),
        "--target",
        "abc1234567890",
        "--title",
        "v0.2.0",
        "--notes",
        "feat: 增加版本更新提示",
    ]
