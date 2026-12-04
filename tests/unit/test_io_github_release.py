from __future__ import annotations

import io
import json
import urllib.error
import urllib.request
from dataclasses import FrozenInstanceError
from email.message import Message

import pytest

from shou_cuo_guan_bao.utils import io_github_release
from shou_cuo_guan_bao.utils.io_github_release import UpdateInfo, extract_update_info, parse_semver

RELEASE_URL = "https://example.org/another-project/releases"


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("0.0.0", (0, 0, 0)),
        ("v0.2.0", (0, 2, 0)),
        ("V1.12.3", (1, 12, 3)),
        ("  v2.0.1  ", (2, 0, 1)),
        ("999.100.10", (999, 100, 10)),
    ],
)
def test_parse_semver_accepts_valid_versions(raw: str, expected: tuple[int, int, int]) -> None:
    assert parse_semver(raw) == expected


@pytest.mark.parametrize(
    "raw",
    [
        "",
        "development",
        "0.2",
        "1.2.3.4",
        "01.2.3",
        "1.02.3",
        "1.2.03",
        "v0.2.0-beta.1",
        "1.2.3+build",
        "-1.2.3",
        "v 1.2.3",
    ],
)
def test_parse_semver_rejects_invalid_versions(raw: str) -> None:
    assert parse_semver(raw) is None


@pytest.mark.parametrize(
    ("payload", "current"),
    [
        ({}, "1.0.0"),
        ({"tag_name": None}, "1.0.0"),
        ({"tag_name": 2}, "1.0.0"),
        ({"tag_name": "v1.0.0"}, "1.0.0"),
        ({"tag_name": "v0.9.9"}, "1.0.0"),
        ({"tag_name": "2.0.0-beta"}, "1.0.0"),
        ({"tag_name": "2.0.0", "draft": True}, "1.0.0"),
        ({"tag_name": "2.0.0", "prerelease": True}, "1.0.0"),
        ({"tag_name": "2.0.0"}, "dev"),
    ],
)
def test_extract_ignores_non_actionable_release(payload: dict[str, object], current: str) -> None:
    assert extract_update_info(payload, current, release_page_url=RELEASE_URL) is None


@pytest.mark.parametrize(
    ("current", "latest"), [("1.9.9", "V1.10.0"), ("0.99.99", "1.0.0"), ("1.0.9", "1.0.10")]
)
def test_extract_compares_numeric_versions(current: str, latest: str) -> None:
    result = extract_update_info({"tag_name": latest}, current, release_page_url=RELEASE_URL)
    assert result == UpdateInfo(latest.lstrip("vV"), RELEASE_URL, RELEASE_URL)


@pytest.mark.parametrize(
    ("suffix", "expected"),
    [(None, "checksums.txt"), (".exe", "first.EXE"), (".zip", "checksums.txt")],
)
def test_asset_preference_is_optional(suffix: str | None, expected: str) -> None:
    assets = [
        None,
        {"name": "bad.exe", "browser_download_url": "file:///bad.exe"},
        *[
            {"name": name, "browser_download_url": f"https://example.org/{name}"}
            for name in ["checksums.txt", "first.EXE", "second.exe"]
        ],
    ]
    result = extract_update_info(
        {"tag_name": "v2.0.0", "assets": assets},
        "1.0.0",
        release_page_url=RELEASE_URL,
        preferred_asset_suffix=suffix,
    )
    assert result == UpdateInfo("2.0.0", f"https://example.org/{expected}", RELEASE_URL)


@pytest.mark.parametrize(
    "assets",
    [
        None,
        {},
        "invalid",
        [],
        [None, {}, {"browser_download_url": 123}],
        [{"browser_download_url": "javascript:alert(1)"}],
        [{"browser_download_url": "https:///missing-host"}],
    ],
)
def test_extract_falls_back_to_release_page_for_invalid_assets(assets: object) -> None:
    page = "http://example.org/tag/v2.0.0"
    assert extract_update_info(
        {"tag_name": "2.0.0", "assets": assets, "html_url": page},
        "1.0.0",
        release_page_url=RELEASE_URL,
    ) == UpdateInfo("2.0.0", page, page)


@pytest.mark.parametrize(
    "page",
    [
        None,
        123,
        "",
        "/relative",
        "https:///missing-host",
        "file:///tmp/release",
        "javascript:alert(1)",
    ],
)
def test_extract_uses_explicit_page_fallback(page: object) -> None:
    assert extract_update_info(
        {"tag_name": "2.0.0", "html_url": page},
        "1.0.0",
        release_page_url=RELEASE_URL,
    ) == UpdateInfo("2.0.0", RELEASE_URL, RELEASE_URL)


def test_asset_without_name_uses_url_for_preference() -> None:
    url = "http://downloads.example.org/app.EXE"
    assert extract_update_info(
        {
            "tag_name": "2.0.0",
            "assets": [
                {"browser_download_url": "https://example.org/first"},
                {"browser_download_url": url},
            ],
        },
        "1.0.0",
        release_page_url=RELEASE_URL,
        preferred_asset_suffix=".exe",
    ) == UpdateInfo("2.0.0", url, RELEASE_URL)


def test_update_info_is_immutable() -> None:
    info = UpdateInfo("2.0.0", RELEASE_URL, RELEASE_URL)
    with pytest.raises(FrozenInstanceError):
        setattr(info, "latest_version", "3.0.0")  # noqa: B010 - exercise frozen DTO at runtime


@pytest.mark.parametrize("repository", ["another/project", "third/tool"])
@pytest.mark.parametrize("suffix", [None, ".exe"])
def test_check_uses_caller_request_policy(
    monkeypatch: pytest.MonkeyPatch, repository: str, suffix: str | None
) -> None:
    api = f"https://api.github.com/repos/{repository}/releases/latest"
    page = f"https://github.com/{repository}/releases"
    responses: list[io.BytesIO] = []

    def open_response(request: urllib.request.Request, timeout: float) -> io.BytesIO:
        assert request.full_url == api
        assert request.get_method() == "GET"
        assert request.get_header("User-agent") == "other-client/1.0.0"
        assert request.get_header("Accept") == "application/vnd.github+json"
        assert timeout == 1.25
        response = io.BytesIO(
            json.dumps(
                {
                    "tag_name": "2.0.0",
                    "assets": [
                        {"name": name, "browser_download_url": f"https://example.org/{name}"}
                        for name in ["archive.zip", "app.exe"]
                    ],
                }
            ).encode()
        )
        responses.append(response)
        return response

    monkeypatch.setattr(io_github_release.urllib.request, "urlopen", open_response)
    result = io_github_release.check_latest_release(
        "1.0.0",
        api_url=api,
        release_page_url=page,
        user_agent="other-client/1.0.0",
        timeout=1.25,
        preferred_asset_suffix=suffix,
    )
    name = "app.exe" if suffix else "archive.zip"
    assert result == UpdateInfo("2.0.0", f"https://example.org/{name}", page)
    assert len(responses) == 1
    assert responses[0].closed


@pytest.mark.parametrize("body", [b"\xff", b"not-json", b"[]", b"null", b'"text"', b"42", b"{}"])
def test_check_returns_none_for_invalid_response(
    monkeypatch: pytest.MonkeyPatch, body: bytes
) -> None:
    monkeypatch.setattr(
        io_github_release.urllib.request, "urlopen", lambda request, timeout: io.BytesIO(body)
    )
    assert (
        io_github_release.check_latest_release(
            "1.0.0",
            api_url="https://example.org/api",
            release_page_url=RELEASE_URL,
            user_agent="test",
        )
        is None
    )


@pytest.mark.parametrize(
    "error",
    [
        urllib.error.URLError("offline"),
        TimeoutError("timeout"),
        OSError("connection reset"),
        urllib.error.HTTPError("https://example.org/api", 403, "rate limited", Message(), None),
    ],
)
def test_check_returns_none_without_retry_on_network_failure(
    monkeypatch: pytest.MonkeyPatch, error: Exception
) -> None:
    calls: list[float] = []

    def fail(request: object, timeout: float) -> io.BytesIO:
        calls.append(timeout)
        raise error

    monkeypatch.setattr(io_github_release.urllib.request, "urlopen", fail)
    assert (
        io_github_release.check_latest_release(
            "1.0.0",
            api_url="https://example.org/api",
            release_page_url=RELEASE_URL,
            user_agent="test",
        )
        is None
    )
    assert calls == [5.0]


@pytest.mark.parametrize(
    ("current", "api"),
    [
        ("dev", "https://example.org/api"),
        ("1.0.0", "file:///api"),
        ("1.0.0", "https:///api"),
        ("1.0.0", ""),
    ],
)
def test_check_rejects_invalid_input_before_network(
    monkeypatch: pytest.MonkeyPatch, current: str, api: str
) -> None:
    monkeypatch.setattr(
        io_github_release.urllib.request,
        "urlopen",
        lambda *args, **kwargs: pytest.fail("unexpected network request"),
    )
    assert (
        io_github_release.check_latest_release(
            current,
            api_url=api,
            release_page_url=RELEASE_URL,
            user_agent="test",
        )
        is None
    )
