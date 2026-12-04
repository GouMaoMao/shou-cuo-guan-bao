"""Application release-checking policy shared by all frontends."""

from shou_cuo_guan_bao.utils import io_github_release
from shou_cuo_guan_bao.utils.io_github_release import UpdateInfo

GITHUB_REPO = "GouMaoMao/shou-cuo-guan-bao"
LATEST_RELEASE_API_URL = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
DEFAULT_RELEASE_PAGE_URL = f"https://github.com/{GITHUB_REPO}/releases"


def check_latest_release(
    current_version: str,
    *,
    api_url: str = LATEST_RELEASE_API_URL,
    timeout: float = 5.0,
) -> UpdateInfo | None:
    """Check for a newer application release, preferring Windows executables.

    Input: current version, optional API URL and request timeout in seconds.
    Output: available update information, or None for no update or request failure.
    Performs a read-only network request; does not open a browser or install files.
    """
    return io_github_release.check_latest_release(
        current_version,
        api_url=api_url,
        release_page_url=DEFAULT_RELEASE_PAGE_URL,
        user_agent=f"fin-config-calc/{current_version}",
        timeout=timeout,
        preferred_asset_suffix=".exe",
    )
