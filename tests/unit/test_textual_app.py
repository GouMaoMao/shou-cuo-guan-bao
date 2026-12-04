from __future__ import annotations

import asyncio
import json
import re
import subprocess
import sys
from pathlib import Path

import pytest
from loguru import logger
from rich.cells import cell_len
from rich.console import Console
from textual.containers import Vertical
from textual.renderables.bar import Bar
from textual.widgets import Button, DataTable, Input, OptionList, ProgressBar, RichLog, Static

from shou_cuo_guan_bao.ui.textual.textual_app import (
    _APP_VERSION,
    APP_THEME_NAME,
    AboutScreen,
    ScheduleApp,
    _format_error_details,
    _relaunch_in_windows_terminal,
)
from shou_cuo_guan_bao.utils import ExecutionProgress, FunctionPreview
from shou_cuo_guan_bao.utils.io_github_release import UpdateInfo


@pytest.fixture(autouse=True)
def use_temporary_settings(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.SETTINGS_PATH",
        tmp_path / "ui-settings.json",
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.TERMINAL_FRAGMENT_PATH",
        tmp_path / "terminal" / "profile.json",
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.check_latest_release",
        lambda *args, **kwargs: None,
    )


def test_schedule_app_executes_selected_schedule(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    schedule_path = tmp_path / "schedule.xlsx"
    schedule = object()
    calls: list[object] = []

    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.read_excel",
        lambda path, sheet_name: calls.append((path, sheet_name)) or schedule,
    )

    def execute_with_progress(dataframe: object, on_progress: object) -> list[str]:
        calls.append(dataframe)
        assert callable(on_progress)
        on_progress(ExecutionProgress(1, 2, "service.first", "started", comments="第一步说明"))
        on_progress(
            ExecutionProgress(1, 2, "service.first", "completed", "first.xlsx", "第一步说明")
        )
        on_progress(ExecutionProgress(2, 2, "service.second_with_longer_name", "started"))
        on_progress(
            ExecutionProgress(
                2,
                2,
                "service.second_with_longer_name",
                "completed",
                "second.parquet",
            )
        )
        return ["first.xlsx", "second.parquet"]

    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.execute_functions", execute_with_progress
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            title = app.query_one("#title", Static)
            assert str(title.content) == f"任务调度控制台  v{_APP_VERSION}"
            assert title.region.height > 0
            app.query_one("#schedule-path", Input).value = str(schedule_path)
            await pilot.click("#run")
            await app.workers.wait_for_complete()

            assert str(app.query_one("#status", Static).content) == "执行完成"
            progress = app.query_one("#progress", ProgressBar)
            assert progress.total == 2
            assert progress.progress == 2
            assert not app.query_one("#run", Button).disabled
            log_text = "\n".join(app._log_entries)
            assert re.search(r"\d{2}:\d{2}:\d{2}  START     \[01/02\] service\.first", log_text)
            start_line = next(line for line in app._log_entries if "  START     [01/02]" in line)
            done_line = next(line for line in app._log_entries if "  DONE      [01/02]" in line)
            assert start_line.index("第一步说明") == done_line.index("耗时")
            assert re.search(
                r"\d{2}:\d{2}:\d{2}  DONE      \[01/02\] service\.first\s+"
                r"耗时 \d+\.\d{2} 秒  输出 first\.xlsx",
                log_text,
            )
            assert re.search(r"\d{2}:\d{2}:\d{2}  INFO      调度任务", log_text)
            assert "SESSION" not in log_text
            assert "SUMMARY" not in log_text
            done_lines = [line for line in app._log_entries if "  DONE      " in line]
            assert len(done_lines) == 2
            assert len({line.index("耗时") for line in done_lines}) == 1

    asyncio.run(run_app())

    assert calls == [(schedule_path, "调度"), schedule]


@pytest.mark.parametrize("terminal_size", [(80, 24), (180, 50)])
def test_schedule_app_content_adapts_to_terminal_size(terminal_size: tuple[int, int]) -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test(size=terminal_size):
            content = app.query_one("#content", Vertical)
            output = app.query_one("#output", RichLog)
            progress = app.query_one("#progress", ProgressBar)

            assert content.region.width == terminal_size[0]
            assert content.region.height == terminal_size[1]
            assert output.region.width == terminal_size[0] - 4
            assert output.region.height > 0
            assert progress.region.width == output.region.width
            assert app.query_one("#bar").region.width == progress.region.width
            assert output.region.bottom <= terminal_size[1]
            assert {button.id for button in app.query(Button)} == {
                "run",
                "preview",
                "copy-log",
                "more-menu",
            }
            for button in app.query(Button):
                assert button.region.height == 1
                assert button.content_region.width >= cell_len(str(button.label))
                assert button.styles.border_top[0] == ""
            assert app.query_one("#more-menu", Button).region.width == 5
            assert app.query_one("#more-menu", Button).tooltip is None
            assert not app.query("#more-options")

    asyncio.run(run_app())


def test_packaged_app_relaunches_in_windows_terminal(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    launches: list[tuple[list[str], dict[str, str], int]] = []
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", r"D:\Apps\手搓管报.exe")
    monkeypatch.delenv("WT_SESSION", raising=False)
    monkeypatch.delenv("FIN_CONFIG_CALC_TERMINAL_RELAUNCHED", raising=False)
    monkeypatch.setenv("_MEIPASS2", r"C:\Temp\_MEI12345")
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.shutil.which", lambda name: r"C:\wt.exe"
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.subprocess.Popen",
        lambda command, env, creationflags: launches.append((command, env, creationflags)),
    )

    assert _relaunch_in_windows_terminal()
    assert launches[0][0] == [
        r"C:\wt.exe",
        "--window",
        "new",
        "new-tab",
        "--profile",
        "手搓管报",
        "--title",
        "手搓管报",
        r"D:\Apps\手搓管报.exe",
    ]
    assert launches[0][1]["FIN_CONFIG_CALC_TERMINAL_RELAUNCHED"] == "1"
    assert launches[0][1]["PYINSTALLER_RESET_ENVIRONMENT"] == "1"
    assert "_MEIPASS2" not in launches[0][1]
    assert launches[0][2] == getattr(subprocess, "CREATE_NO_WINDOW", 0)
    fragment = json.loads((tmp_path / "terminal" / "profile.json").read_text(encoding="utf-8"))
    profile = fragment["profiles"][0]
    assert profile["commandline"] == r"D:\Apps\手搓管报.exe"
    assert profile["font"]["face"] == "Cascadia Mono"
    assert fragment["schemes"][0]["name"] == profile["colorScheme"]


def test_app_does_not_relaunch_from_windows_terminal(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setenv("WT_SESSION", "session-id")

    assert not _relaunch_in_windows_terminal()


def test_schedule_app_previews_steps_without_execution(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    schedule_path = tmp_path / "schedule.xlsx"
    schedule = object()
    calls: list[object] = []

    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.read_excel",
        lambda path, sheet_name: calls.append((path, sheet_name)) or schedule,
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.preview_functions",
        lambda dataframe: (
            calls.append(dataframe) or [FunctionPreview(1, "service.unpivot.unpivot", "转换月份列")]
        ),
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.execute_functions",
        lambda *args, **kwargs: pytest.fail("预览不应执行任务"),
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            app.query_one("#schedule-path", Input).value = str(schedule_path)
            await pilot.click("#preview")
            await app.workers.wait_for_complete()

            assert str(app.query_one("#status", Static).content) == "预览完成，共 1 步"
            preview_table = app.query_one("#preview-table", DataTable)
            assert preview_table.display
            assert preview_table.row_count == 1
            assert preview_table.get_row_at(0) == [
                1,
                "service.unpivot.unpivot",
                "转换月份列",
            ]
            assert not app.query_one("#output", RichLog).display
            assert not app.query_one("#preview", Button).disabled
            assert not app.query_one("#run", Button).disabled

    asyncio.run(run_app())

    assert calls == [(schedule_path, "调度"), schedule]


def test_schedule_app_requires_schedule_path() -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            await pilot.click("#run")

            assert str(app.query_one("#status", Static).content) == "执行失败"

    asyncio.run(run_app())


def test_schedule_app_opens_user_guide(monkeypatch: pytest.MonkeyPatch) -> None:
    opened_urls: list[str] = []
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.webbrowser.open",
        lambda url: opened_urls.append(url) or True,
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            for _ in range(2):
                await pilot.click("#more-menu")
                options = app.screen.query_one("#more-options", OptionList)
                assert [
                    str(options.get_option_at_index(i).prompt) for i in range(options.option_count)
                ] == ["使用说明", "关于"]
                assert options.region.width <= 14
                await pilot.press("home", "enter")
                await pilot.pause()
                assert not app.query("#more-options")
                assert str(app.query_one("#more-menu", Button).label) == "..."

    asyncio.run(run_app())

    assert (
        opened_urls
        == ["https://github.com/GouMaoMao/shou-cuo-guan-bao/blob/main/docs/user-guide.md"] * 2
    )


def test_schedule_app_opens_about_from_menu() -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test(size=(80, 24)) as pilot:
            await pilot.click("#more-menu")
            await pilot.press("end", "enter")
            assert isinstance(app.screen, AboutScreen)
            for button in app.screen.query(Button):
                assert button.region.height == 1
                assert button.styles.border_top[0] == ""
            await pilot.click("#close-about")
            assert not isinstance(app.screen, AboutScreen)
            await pilot.click("#more-menu")
            await pilot.press("escape")
            assert not app.query("#more-options")

    asyncio.run(run_app())


@pytest.mark.parametrize("terminal_size", [(80, 24), (180, 50)])
def test_schedule_app_menu_does_not_shift_rendered_content(
    terminal_size: tuple[int, int],
) -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test(size=terminal_size) as pilot:
            before = app.screen._compositor.render_strips()
            await pilot.click("#more-menu")
            menu = app.screen.query_one("#more-options", OptionList).region
            after = app.screen._compositor.render_strips()
            assert len(before) == len(after)
            for y, (expected, actual) in enumerate(zip(before, after, strict=True)):
                if menu.y <= y < menu.bottom:
                    assert actual.crop(0, menu.x).text == expected.crop(0, menu.x).text
                    assert actual.crop(menu.right).text == expected.crop(menu.right).text
                else:
                    assert actual.text == expected.text
            await pilot.press("escape")
            assert [strip.text for strip in app.screen._compositor.render_strips()] == [
                strip.text for strip in before
            ]

    asyncio.run(run_app())


def test_schedule_app_menu_dismisses_on_outside_click() -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            await pilot.click("#more-menu")
            await pilot.click(offset=(1, 10))
            assert not app.query("#more-options")
            assert str(app.query_one("#more-menu", Button).label) == "..."
            await pilot.pause(0.3)
            await pilot.click("#more-menu")
            await pilot.click("#more-options", offset=(2, 2))
            assert isinstance(app.screen, AboutScreen)

    asyncio.run(run_app())


@pytest.mark.parametrize("progress_value", [0, 0.5, 1])
def test_schedule_app_renders_block_progress(progress_value: float) -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            progress = app.query_one("#progress", ProgressBar)
            progress.update(total=1, progress=progress_value)
            await pilot.pause()
            console = Console(width=76, color_system=None)
            renderable = app.query_one("#bar").render()
            assert isinstance(renderable, Bar)
            with console.capture() as capture:
                console.print(renderable)
            rendered = capture.get()
            assert "━" not in rendered
            assert "█" in rendered
            segments = list(console.render(renderable))
            colors = {segment.style.color for segment in segments if segment.style}
            assert len(colors) == (2 if progress_value == 0.5 else 1)
            assert progress.progress == progress_value
            assert progress.region.height == 1

    asyncio.run(run_app())


def test_schedule_app_copies_plain_text_log(monkeypatch: pytest.MonkeyPatch) -> None:
    copied: list[str] = []
    monkeypatch.setattr(
        ScheduleApp,
        "copy_to_clipboard",
        lambda self, text: copied.append(text),
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            await pilot.click("#run")
            copy_button = app.query_one("#copy-log", Button)
            assert not copy_button.disabled

            await pilot.click("#copy-log")

    asyncio.run(run_app())

    assert len(copied) == 1
    assert re.fullmatch(
        r"\d{2}:\d{2}:\d{2}  ERROR     调度任务执行失败\n"
        r"                    执行失败：ValueError: 请输入调度表路径",
        copied[0],
    )


def test_schedule_app_shows_read_error(monkeypatch: pytest.MonkeyPatch) -> None:
    def raise_read_error(path: Path, sheet_name: str) -> object:
        raise FileNotFoundError(path)

    monkeypatch.setattr("shou_cuo_guan_bao.ui.textual.textual_app.read_excel", raise_read_error)

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            app.query_one("#schedule-path", Input).value = "missing.xlsx"
            await pilot.click("#run")
            await app.workers.wait_for_complete()

            assert str(app.query_one("#status", Static).content) == "执行失败"
            assert not app.query_one("#run", Button).disabled

    asyncio.run(run_app())


def test_schedule_app_displays_info_and_higher_loguru_messages(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.read_excel", lambda *args, **kwargs: []
    )

    def execute_with_logs(*args: object, **kwargs: object) -> list[object]:
        logger.debug("不应显示")
        logger.info("读取完成")
        logger.warning("数据需要检查")
        logger.error("第一行\n第二行")
        return []

    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.execute_functions", execute_with_logs
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            app.query_one("#schedule-path", Input).value = "schedule.xlsx"
            await pilot.click("#run")
            await app.workers.wait_for_complete()
            await pilot.pause()

            log_text = "\n".join(app._log_entries)
            assert "不应显示" not in log_text
            assert re.search(r"\d{2}:\d{2}:\d{2}  INFO      读取完成", log_text)
            assert "INFO      test_textual_app:execute_with_logs:" not in log_text
            assert "WARNING   test_textual_app:execute_with_logs:" in log_text
            assert "ERROR     test_textual_app:execute_with_logs:" in log_text
            assert "数据需要检查" in log_text
            assert "第一行\n                    第二行" in log_text

    asyncio.run(run_app())

    assert "读取完成" not in capsys.readouterr().err


def test_format_error_details_includes_source_location_and_traceback() -> None:
    def raise_nested_error() -> None:
        raise RuntimeError("测试错误")

    with pytest.raises(RuntimeError) as error:
        raise_nested_error()
    details = _format_error_details(error.value)

    assert "执行失败：RuntimeError: 测试错误" in details
    assert f"{__file__}:" in details
    assert "（函数 raise_nested_error）" in details
    assert '错误代码：raise RuntimeError("测试错误")' in details
    assert "完整调用栈：\nTraceback (most recent call last):" in details


def test_schedule_app_restores_and_saves_inputs(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    settings_path = tmp_path / "ui-settings.json"
    settings_path.write_text(
        json.dumps({"schedule_path": "previous.xlsx", "sheet_name": "上次调度"}),
        encoding="utf-8",
    )
    monkeypatch.setattr("shou_cuo_guan_bao.ui.textual.textual_app.SETTINGS_PATH", settings_path)
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.read_excel", lambda *args, **kwargs: []
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.preview_functions", lambda dataframe: []
    )

    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test() as pilot:
            assert app.query_one("#schedule-path", Input).value == "previous.xlsx"
            assert app.query_one("#sheet-name", Input).value == "上次调度"

            app.query_one("#schedule-path", Input).value = "next.xlsx"
            app.query_one("#sheet-name", Input).value = "新调度"
            await pilot.click("#preview")
            await app.workers.wait_for_complete()

    asyncio.run(run_app())

    assert json.loads(settings_path.read_text(encoding="utf-8")) == {
        "schedule_path": "next.xlsx",
        "sheet_name": "新调度",
    }


def test_schedule_app_uses_bright_light_theme_by_default() -> None:
    async def run_app() -> None:
        app = ScheduleApp()
        async with app.run_test():
            await app.workers.wait_for_complete()
            assert app.theme == APP_THEME_NAME
            assert not app.current_theme.dark
            assert str(app.query_one("#more-menu", Button).label) == "..."

    asyncio.run(run_app())


def test_schedule_app_shows_update_prompt_and_downloads_latest(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    opened_urls: list[str] = []
    update_info = UpdateInfo(
        latest_version="0.9.0",
        download_url="https://github.com/GouMaoMao/shou-cuo-guan-bao/releases/download/v0.9.0/app.exe",
        release_url="https://github.com/GouMaoMao/shou-cuo-guan-bao/releases/tag/v0.9.0",
    )
    monkeypatch.setattr(
        "shou_cuo_guan_bao.ui.textual.textual_app.webbrowser.open",
        lambda url: opened_urls.append(url) or True,
    )

    async def run_app() -> None:
        app = ScheduleApp(update_checker=lambda current: update_info)
        async with app.run_test() as pilot:
            await app.workers.wait_for_complete()
            await pilot.pause()

            menu = app.query_one("#more-menu", Button)
            assert menu.has_class("has-update")
            assert "v0.9.0" in str(menu.tooltip)
            assert str(menu.label) == "..."
            assert menu.region.width == 5
            await pilot.click("#more-menu")
            options = app.screen.query_one("#more-options", OptionList)
            assert options.option_count == 3
            assert str(options.get_option_at_index(2).prompt) == "下载新版 v0.9.0"
            await pilot.press("end", "enter")
            await pilot.pause()
            assert not app.query("#more-options")
            assert str(menu.label) == "..."

    asyncio.run(run_app())

    assert opened_urls == [update_info.download_url]


def test_schedule_app_ignores_update_check_errors_silently() -> None:
    def failing_checker(current: str) -> UpdateInfo | None:
        raise RuntimeError("network unavailable")

    async def run_app() -> None:
        app = ScheduleApp(update_checker=failing_checker)
        async with app.run_test() as pilot:
            await app.workers.wait_for_complete()
            await pilot.pause()

            assert not app.query_one("#more-menu", Button).has_class("has-update")
            assert str(app.query_one("#status", Static).content) == "等待执行"
            assert app._log_entries == []

    asyncio.run(run_app())
