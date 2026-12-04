"""GitHub Release 新版本检测工具。"""

from __future__ import annotations

import json
import re
import urllib.error
import urllib.request
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Any
from urllib.parse import urlparse

_VERSION_PATTERN = re.compile(r"^[vV]?(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$")
_REQUEST_TIMEOUT_SECONDS = 5.0


@dataclass(frozen=True)
class UpdateInfo:
    """GitHub Release 可用更新信息。

    功能：保存检测到的最新正式版本号及对应的下载与页面链接。
    输入数据：最新版本号字符串、优先下载链接、Release 详情页链接。
    输出结果：不可变的更新信息对象。
    """

    latest_version: str
    download_url: str
    release_url: str


def parse_semver(value: str) -> tuple[int, int, int] | None:
    """解析语义化版本号字符串。

    功能：支持带或不带 ``v``/``V`` 前缀的 ``X.Y.Z`` 版本号解析。
    输入数据：待解析的版本字符串，例如 ``"0.2.0"`` 或 ``"v0.2.0"``。
    输出结果：``(major, minor, patch)`` 整数元组；格式不匹配时返回 ``None``。
    """
    match = _VERSION_PATTERN.fullmatch(value.strip())
    if match is None:
        return None
    major, minor, patch = match.groups()
    return int(major), int(minor), int(patch)


def extract_update_info(
    payload: Mapping[str, Any],
    current_version: str,
    *,
    release_page_url: str,
    preferred_asset_suffix: str | None = None,
) -> UpdateInfo | None:
    """从 GitHub Release API 响应字典中提取可用更新信息。

    功能：校验响应是否为高于当前版本的正式版 Release，并挑选最佳下载链接。
    输入数据：Release JSON、当前版本、后备页面 URL 和可选的优先资产后缀。
    输出结果：存在新版本时返回 ``UpdateInfo``，否则返回 ``None``。
    """
    current_tuple = parse_semver(current_version)
    if current_tuple is None:
        return None

    if bool(payload.get("draft")) or bool(payload.get("prerelease")):
        return None

    raw_tag = payload.get("tag_name")
    if not isinstance(raw_tag, str):
        return None

    latest_tuple = parse_semver(raw_tag)
    if latest_tuple is None or latest_tuple <= current_tuple:
        return None

    latest_version = f"{latest_tuple[0]}.{latest_tuple[1]}.{latest_tuple[2]}"
    raw_html_url = payload.get("html_url")
    release_url = (
        raw_html_url
        if isinstance(raw_html_url, str) and _is_safe_http_url(raw_html_url)
        else release_page_url
    )
    download_url = (
        _select_asset_download_url(payload.get("assets"), preferred_asset_suffix) or release_url
    )
    return UpdateInfo(
        latest_version=latest_version,
        download_url=download_url,
        release_url=release_url,
    )


def check_latest_release(
    current_version: str,
    *,
    api_url: str,
    release_page_url: str,
    user_agent: str,
    timeout: float = _REQUEST_TIMEOUT_SECONDS,
    preferred_asset_suffix: str | None = None,
) -> UpdateInfo | None:
    """检查 GitHub 最新正式 Release 是否有高于当前版本的更新。

    功能：向 GitHub Releases API 发起只读请求并对比当前版本；断网、超时、仓库未公开或限流时静默返回 ``None``。
    输入数据：当前版本、API 和后备页面 URL、请求标识、超时及可选优先资产后缀。
    输出结果：存在新版本时返回 ``UpdateInfo``，无更新或请求异常时返回 ``None``。
    """
    if parse_semver(current_version) is None:
        return None
    if not _is_safe_http_url(api_url):
        return None

    request = urllib.request.Request(
        api_url,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": user_agent,
        },
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            raw_body = response.read().decode("utf-8")
        payload = json.loads(raw_body)
    except (OSError, urllib.error.URLError, UnicodeDecodeError, json.JSONDecodeError):
        return None

    if not isinstance(payload, dict):
        return None
    return extract_update_info(
        payload,
        current_version,
        release_page_url=release_page_url,
        preferred_asset_suffix=preferred_asset_suffix,
    )


def _select_asset_download_url(assets: object, preferred_asset_suffix: str | None) -> str | None:
    if not isinstance(assets, list):
        return None

    fallback_url: str | None = None
    for asset in assets:
        if not isinstance(asset, Mapping):
            continue
        raw_url = asset.get("browser_download_url")
        if not isinstance(raw_url, str) or not _is_safe_http_url(raw_url):
            continue
        raw_name = asset.get("name")
        name = raw_name.lower() if isinstance(raw_name, str) else raw_url.lower()
        if preferred_asset_suffix and name.endswith(preferred_asset_suffix.lower()):
            return raw_url
        if fallback_url is None:
            fallback_url = raw_url
    return fallback_url


def _is_safe_http_url(url: str) -> bool:
    parsed = urlparse(url)
    return parsed.scheme in {"https", "http"} and bool(parsed.netloc)
