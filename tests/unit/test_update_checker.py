from __future__ import annotations

import pytest

from shou_cuo_guan_bao import update_checker
from shou_cuo_guan_bao.utils import io_github_release
from shou_cuo_guan_bao.utils.io_github_release import UpdateInfo


@pytest.mark.parametrize(
    "result",
    [None, UpdateInfo("1.2.3", "https://example.org/app.exe", "https://example.org/releases")],
)
@pytest.mark.parametrize("overrides", [{}, {"api_url": "https://example.org/api", "timeout": 1.5}])
def test_check_latest_release_delegates_application_policy(
    monkeypatch: pytest.MonkeyPatch,
    result: UpdateInfo | None,
    overrides: dict[str, object],
) -> None:
    calls: list[tuple[str, dict[str, object]]] = []

    def check(current_version: str, **kwargs: object) -> UpdateInfo | None:
        calls.append((current_version, kwargs))
        return result

    monkeypatch.setattr(io_github_release, "check_latest_release", check)
    api_url = str(overrides.get("api_url", update_checker.LATEST_RELEASE_API_URL))
    timeout = float(str(overrides.get("timeout", 5.0)))
    actual = (
        update_checker.check_latest_release("v1.0.0", api_url=api_url, timeout=timeout)
        if overrides
        else update_checker.check_latest_release("v1.0.0")
    )

    assert actual is result
    assert calls == [
        (
            "v1.0.0",
            {
                "api_url": api_url,
                "release_page_url": update_checker.DEFAULT_RELEASE_PAGE_URL,
                "user_agent": "fin-config-calc/v1.0.0",
                "timeout": timeout,
                "preferred_asset_suffix": ".exe",
            },
        )
    ]


def test_application_release_urls_identify_project() -> None:
    assert update_checker.GITHUB_REPO == "GouMaoMao/shou-cuo-guan-bao"
    assert update_checker.LATEST_RELEASE_API_URL == (
        f"https://api.github.com/repos/{update_checker.GITHUB_REPO}/releases/latest"
    )
    assert update_checker.DEFAULT_RELEASE_PAGE_URL == (
        f"https://github.com/{update_checker.GITHUB_REPO}/releases"
    )
