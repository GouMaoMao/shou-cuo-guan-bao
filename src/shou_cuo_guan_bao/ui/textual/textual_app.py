from __future__ import annotations

import json
import os
import shutil
import subprocess
import sys
import threading
import time
import traceback
import webbrowser
from collections.abc import Callable, Mapping
from datetime import datetime
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from typing import Any, ClassVar

from loguru import logger
from rich.text import Text
from textual import work
from textual.app import App, ComposeResult
from textual.binding import BindingType
from textual.containers import Horizontal, Vertical, VerticalScroll
from textual.events import Click
from textual.renderables.bar import Bar
from textual.screen import ModalScreen
from textual.theme import Theme
from textual.widgets import (
    Button,
    DataTable,
    Input,
    Label,
    OptionList,
    ProgressBar,
    RichLog,
    Static,
)
from textual.widgets.option_list import Option
from textual.worker import Worker, WorkerState

from shou_cuo_guan_bao import __version__
from shou_cuo_guan_bao.update_checker import GITHUB_REPO, check_latest_release
from shou_cuo_guan_bao.utils import (
    ExecutionProgress,
    FunctionPreview,
    execute_functions,
    preview_functions,
)
from shou_cuo_guan_bao.utils.io_dataframe_excel import read_excel
from shou_cuo_guan_bao.utils.io_github_release import UpdateInfo

SETTINGS_PATH = Path(os.getenv("LOCALAPPDATA", Path.home())) / "手搓管报" / "ui-settings.json"
USER_GUIDE_URL = f"https://github.com/{GITHUB_REPO}/blob/main/docs/user-guide.md"
APP_THEME_NAME = "paper"
APP_THEME = Theme(
    name=APP_THEME_NAME,
    primary="#5E6E7A",
    secondary="#7D8A93",
    accent="#5E6E7A",
    foreground="#34383C",
    background="#F3F3F0",
    surface="#FBFBF9",
    panel="#E8E8E4",
    success="#5F7F62",
    warning="#9A7B4F",
    error="#A35A55",
    dark=False,
    variables={"border": "#B9BDBA", "border-blurred": "#DCDDD8"},
)
TERMINAL_PROFILE_NAME = "手搓管报"
TERMINAL_FRAGMENT_PATH = (
    Path(os.getenv("LOCALAPPDATA", Path.home()))
    / "Microsoft"
    / "Windows Terminal"
    / "Fragments"
    / "手搓管报"
    / "profile.json"
)

_LOG_LEVEL_STYLES = {
    "INFO": "#34383C",
    "WARNING": "#9A7B4F",
    "ERROR": "#A35A55",
    "CRITICAL": "bold #A35A55",
}
_LOG_MUTED_STYLE = "#8A9096"
_LOG_START_STYLE = "#5E6E7A"
_LOG_DONE_STYLE = "#5F7F62"
_LOG_DETAIL_INDENT = " " * 20
_PROGRESS_FUNCTION_WIDTH = 36
_MENU_OPTIONS = [("使用说明", "help"), ("关于", "about")]

try:
    _APP_VERSION = version("fin-config-calc")
except PackageNotFoundError:
    _APP_VERSION = __version__ or "开发版"


class _BlockBar(Bar):
    BAR = "█"
    HALF_BAR_LEFT = "▐"
    HALF_BAR_RIGHT = "▌"


class _ThickProgressBar(ProgressBar):
    BAR_RENDERABLE = _BlockBar


class _MenuScreen(ModalScreen[str]):
    BINDINGS: ClassVar[list[BindingType]] = [("escape", "dismiss", "关闭菜单")]
    DEFAULT_CSS = """
    _MenuScreen {
        align: right top;
        background: transparent;
    }

    #more-options {
        width: auto;
        max-width: 100%;
        height: auto;
        padding: 0;
        margin: 2 2 0 0;
        border: round $border-blurred;
    }
    """

    def __init__(self, options: list[tuple[str, str]]) -> None:
        super().__init__()
        self._options = options

    def compose(self) -> ComposeResult:
        yield OptionList(
            *(Option(label, id=action) for label, action in self._options),
            id="more-options",
        )

    def on_option_list_option_selected(self, event: OptionList.OptionSelected) -> None:
        event.stop()
        self.dismiss(event.option.id)

    def on_click(self, event: Click) -> None:
        if not self.query_one(OptionList).region.contains(event.screen_x, event.screen_y):
            event.stop()
            self.dismiss()


class AboutScreen(ModalScreen[None]):
    """展示应用信息的关于页。

    输入数据：应用当前版本号和开源仓库地址。
    输出结果：显示应用信息，可打开仓库或关闭页面返回调度界面。
    """

    BINDINGS: ClassVar[list[BindingType]] = [("escape", "dismiss", "返回")]
    DEFAULT_CSS = """
    AboutScreen {
        align: center middle;
    }

    #about-content {
        width: 72;
        max-width: 100%;
        height: auto;
        max-height: 100%;
        padding: 1 2;
        background: $surface;
        border: round $border;
    }

    #about-title {
        text-style: bold;
        margin-bottom: 1;
    }

    #about-actions {
        height: auto;
        margin-top: 1;
    }

    #about-actions Button {
        margin-right: 2;
    }
    """

    def compose(self) -> ComposeResult:
        """创建版本信息、仓库链接和页面操作控件。"""
        with VerticalScroll(id="about-content"):
            yield Static("关于手搓管报", id="about-title")
            yield Static(f"版本信息：v{_APP_VERSION}", id="about-version")
            yield Static("开源仓库链接：")
            yield Static(f"https://github.com/{GITHUB_REPO}", id="about-repository")
            with Horizontal(id="about-actions"):
                yield Button("打开开源仓库", id="open-repository", variant="primary", compact=True)
                yield Button("返回", id="close-about", compact=True)

    def on_button_pressed(self, event: Button.Pressed) -> None:
        """处理仓库打开及返回操作，浏览器不可用时显示错误提示。"""
        event.stop()
        if event.button.id == "close-about":
            self.dismiss()
        elif event.button.id == "open-repository":
            try:
                opened = webbrowser.open(f"https://github.com/{GITHUB_REPO}")
            except webbrowser.Error:
                opened = False
            if not opened:
                self.notify("无法使用默认浏览器打开开源仓库", severity="error")


class ScheduleApp(App[None]):
    """运行 Excel 调度表的终端用户界面。

    功能：允许用户输入调度表路径和工作表名称，在后台执行调度任务，展示执行日志，并检测新版本。
    输入数据：``.xlsx`` 或 ``.xlsm`` 调度表路径，以及可选的工作表名称。
    输出结果：界面中显示执行状态、每一步返回值、异常信息及可选的新版本下载入口。
    """

    TITLE = "手搓管报"
    SUB_TITLE = "任务调度控制台"
    CSS = """
    #content {
        padding: 1 2;
    }

    #header-bar, #fields, .field-group, #actions {
        height: auto;
    }

    #title {
        width: 1fr;
        text-style: bold;
    }

    #more-menu {
        min-width: 5;
        width: 5;
    }

    #more-menu.has-update {
        color: $success;
    }

    #fields {
        margin-top: 1;
    }

    #path-group {
        width: 3fr;
        margin-right: 2;
    }

    #sheet-group {
        width: 1fr;
    }

    .field-label, #status {
        color: $text-muted;
    }

    #actions {
        margin: 1 0;
    }

    #actions Button {
        margin-right: 2;
    }

    #progress, #progress > #bar {
        width: 1fr;
    }

    #output, #preview-table {
        height: 1fr;
        margin-top: 1;
        background: $background;
        border: round $border-blurred;
        scrollbar-size-vertical: 1;
    }

    #output {
        padding: 0 1;
    }

    #preview-table {
        display: none;
    }
    """

    def __init__(
        self,
        *,
        update_checker: Callable[[str], UpdateInfo | None] | None = None,
    ) -> None:
        super().__init__()
        self._update_checker = update_checker
        self._update_info: UpdateInfo | None = None
        self.register_theme(APP_THEME)
        self.theme = APP_THEME_NAME

    def compose(self) -> ComposeResult:
        """创建调度路径、工作表、执行按钮和结果日志控件。"""
        with Vertical(id="content"):
            with Horizontal(id="header-bar"):
                yield Static(f"任务调度控制台  v{_APP_VERSION}", id="title")
                yield Button("...", id="more-menu", compact=True)
            with Horizontal(id="fields"):
                with Vertical(classes="field-group", id="path-group"):
                    yield Label("调度表路径", classes="field-label")
                    yield Input(
                        placeholder=r"D:\Data\损益管报参数.xlsx",
                        id="schedule-path",
                        compact=True,
                    )
                with Vertical(classes="field-group", id="sheet-group"):
                    yield Label("调度表名称", classes="field-label")
                    yield Input(value="调度", id="sheet-name", compact=True)
            with Horizontal(id="actions"):
                yield Button("执行调度", id="run", variant="primary", compact=True)
                yield Button("预览步骤", id="preview", compact=True)
                yield Button("复制日志", id="copy-log", disabled=True, compact=True)
            yield Static("等待执行", id="status")
            yield _ThickProgressBar(
                total=1,
                show_percentage=False,
                show_eta=False,
                id="progress",
            )
            yield RichLog(id="output", markup=True, wrap=True)
            yield DataTable(id="preview-table", cursor_type="none", zebra_stripes=True)

    def on_mount(self) -> None:
        """初始化任务预览表格列、恢复配置并异步检查新版本。"""
        self._log_entries: list[str] = []
        self._step_started_at: dict[int, float] = {}
        self._app_thread_id = threading.get_ident()
        try:
            logger.remove(0)
        except ValueError:
            pass
        self._loguru_sink_id = logger.add(
            self._receive_loguru_message,
            level="INFO",
            format="{message}",
        )
        self.query_one("#preview-table", DataTable).add_columns("order", "function", "comments")
        settings = _load_settings()
        self.query_one("#schedule-path", Input).value = settings.get("schedule_path", "")
        self.query_one("#sheet-name", Input).value = settings.get("sheet_name", "调度")
        self._check_for_updates()

    def on_unmount(self) -> None:
        """移除当前界面的 Loguru sink，避免日志发往已关闭的控件。"""
        logger.remove(self._loguru_sink_id)

    def _handle_menu_action(self, action: str | None) -> None:
        if action == "help":
            self._open_user_guide()
        elif action == "about":
            self.push_screen(AboutScreen())
        elif action == "download-update":
            self._open_update_download()

    def on_button_pressed(self, event: Button.Pressed) -> None:
        """响应辅助菜单、执行、预览及复制日志操作。"""
        if event.button.id == "more-menu":
            options = [*_MENU_OPTIONS]
            if self._update_info is not None:
                options.append((f"下载新版 v{self._update_info.latest_version}", "download-update"))
            self.push_screen(_MenuScreen(options), self._handle_menu_action)
            return
        if event.button.id == "copy-log":
            self.copy_to_clipboard("\n".join(self._log_entries))
            self.notify("日志已复制")
            return
        if event.button.id not in {"preview", "run"}:
            return

        schedule_path = self.query_one("#schedule-path", Input).value.strip()
        if not schedule_path:
            self._show_error(ValueError("请输入调度表路径"))
            return

        sheet_name = self.query_one("#sheet-name", Input).value.strip() or "调度"
        _save_settings(schedule_path, sheet_name)
        self._set_actions_disabled(True)
        is_preview = event.button.id == "preview"
        self.query_one("#status", Static).update(
            "正在读取任务步骤" if is_preview else "正在读取调度表"
        )
        self.query_one("#progress", ProgressBar).update(total=1, progress=0)
        output = self.query_one("#output", RichLog)
        output.clear()
        self._log_entries.clear()
        self._step_started_at.clear()
        self.query_one("#copy-log", Button).disabled = True
        path = Path(schedule_path).expanduser()
        if is_preview:
            preview_table = self.query_one("#preview-table", DataTable)
            preview_table.clear()
            preview_table.display = True
            output.display = False
            self._preview_schedule(path, sheet_name)
        else:
            self.query_one("#preview-table", DataTable).display = False
            output.display = True
            self._write_log(
                _format_ui_log(
                    "INFO",
                    "调度任务",
                    f"调度表：{schedule_path}\n工作表：{sheet_name}",
                )
            )
            self._execute_schedule(path, sheet_name)

    @work(thread=True, exclusive=True, group="update-check", exit_on_error=False)
    def _check_for_updates(self) -> None:
        checker = self._update_checker or check_latest_release
        update_info = checker(_APP_VERSION)
        if update_info is None:
            return
        try:
            self.call_from_thread(self._show_update_available, update_info)
        except RuntimeError:
            pass

    def _show_update_available(self, update_info: UpdateInfo) -> None:
        self._update_info = update_info
        menu = self.query_one("#more-menu", Button)
        menu.add_class("has-update")
        menu.tooltip = f"发现新版 v{update_info.latest_version}，点击展开下载入口"

    def _open_update_download(self) -> None:
        if self._update_info is None:
            return
        candidate_urls = [self._update_info.download_url]
        if self._update_info.release_url not in candidate_urls:
            candidate_urls.append(self._update_info.release_url)

        opened = False
        for url in candidate_urls:
            try:
                if webbrowser.open(url):
                    opened = True
                    break
            except webbrowser.Error:
                continue

        if opened:
            self.notify(f"已在浏览器中打开 v{self._update_info.latest_version} 下载链接")
        else:
            self.notify("无法使用默认浏览器打开下载链接", severity="error")

    @work(thread=True, exclusive=True, group="schedule", exit_on_error=False)
    def _preview_schedule(self, schedule_path: Path, sheet_name: str) -> None:
        schedule = read_excel(schedule_path, sheet_name=sheet_name)
        previews = preview_functions(schedule)
        self.call_from_thread(self._show_previews, previews)

    @work(thread=True, exclusive=True, group="schedule", exit_on_error=False)
    def _execute_schedule(self, schedule_path: Path, sheet_name: str) -> None:
        schedule = read_excel(schedule_path, sheet_name=sheet_name)
        execute_functions(schedule, on_progress=self._report_progress)
        self.call_from_thread(self._show_results)

    def _report_progress(self, progress: ExecutionProgress) -> None:
        self.call_from_thread(self._show_progress, progress)

    def _show_progress(self, progress: ExecutionProgress) -> None:
        status = self.query_one("#status", Static)
        progress_bar = self.query_one("#progress", ProgressBar)
        progress_bar.update(total=max(progress.total, 1))
        if progress.state == "started":
            status.update(f"第 {progress.current}/{progress.total} 步：{progress.function}")
            progress_bar.update(progress=progress.current - 1)
            self._step_started_at[progress.current] = time.perf_counter()
            step = f"[{progress.current:02d}/{progress.total:02d}]"
            function = f"{progress.function:<{_PROGRESS_FUNCTION_WIDTH}}"
            comments = f"  {progress.comments}" if progress.comments else ""
            self._write_log(
                _format_ui_log(
                    "START",
                    f"{step} {function}{comments}",
                    style=_LOG_START_STYLE,
                )
            )
            return

        progress_bar.update(progress=progress.current)
        started_at = self._step_started_at.pop(progress.current, None)
        elapsed = time.perf_counter() - started_at if started_at is not None else None
        elapsed_text = f"  耗时 {elapsed:.2f} 秒" if elapsed is not None else ""
        step = f"[{progress.current:02d}/{progress.total:02d}]"
        function = f"{progress.function:<{_PROGRESS_FUNCTION_WIDTH}}"
        self._write_log(
            _format_ui_log(
                "DONE",
                f"{step} {function}{elapsed_text}  输出 {progress.result!s}",
                style=_LOG_DONE_STYLE,
            )
        )

    def on_worker_state_changed(self, event: Worker.StateChanged) -> None:
        if event.worker.group == "update-check":
            return
        if event.state is WorkerState.ERROR:
            error = event.worker.error
            if error is not None:
                self._show_error(error)

    def _show_previews(self, previews: list[FunctionPreview]) -> None:
        preview_table = self.query_one("#preview-table", DataTable)
        for preview in previews:
            preview_table.add_row(preview.order, preview.function, preview.comments)
        self.query_one("#status", Static).update(f"预览完成，共 {len(previews)} 步")
        progress = self.query_one("#progress", ProgressBar)
        progress.update(total=max(len(previews), 1), progress=len(previews))
        self._set_actions_disabled(False)

    def _show_results(self) -> None:
        self.query_one("#status", Static).update("执行完成")
        progress = self.query_one("#progress", ProgressBar)
        progress.update(progress=progress.total or 1)
        self._set_actions_disabled(False)

    def _show_error(self, error: BaseException) -> None:
        self.query_one("#preview-table", DataTable).display = False
        output = self.query_one("#output", RichLog)
        output.display = True
        self._write_log(
            _format_ui_log(
                "ERROR",
                "调度任务执行失败",
                _format_error_details(error),
                _LOG_LEVEL_STYLES["ERROR"],
            )
        )
        self.query_one("#status", Static).update("执行失败")
        self._set_actions_disabled(False)

    def _write_log(self, message: str | Text) -> None:
        text = Text.from_markup(message) if isinstance(message, str) else message
        self.query_one("#output", RichLog).write(text)
        self._log_entries.append(text.plain)
        self.query_one("#copy-log", Button).disabled = False

    def _receive_loguru_message(self, message: Any) -> None:
        text = _format_loguru_record(message.record)
        if threading.get_ident() == self._app_thread_id:
            self.call_later(self._write_log, text)
            return
        try:
            self.call_from_thread(self._write_log, text)
        except RuntimeError:
            pass

    def _set_actions_disabled(self, disabled: bool) -> None:
        self.query_one("#preview", Button).disabled = disabled
        self.query_one("#run", Button).disabled = disabled

    def _open_user_guide(self) -> None:
        try:
            opened = webbrowser.open(USER_GUIDE_URL)
        except webbrowser.Error:
            opened = False
        if not opened:
            self.notify("无法使用默认浏览器打开使用说明", severity="error")


def main() -> None:
    """启动手搓管报 Textual 用户界面。"""
    if _relaunch_in_windows_terminal():
        return
    ScheduleApp().run()


def _relaunch_in_windows_terminal() -> bool:
    """将 Windows 打包版交给 Windows Terminal，以获得更好的字体渲染。"""
    if (
        sys.platform != "win32"
        or not getattr(sys, "frozen", False)
        or os.getenv("WT_SESSION")
        or os.getenv("FIN_CONFIG_CALC_TERMINAL_RELAUNCHED")
    ):
        return False

    terminal = shutil.which("wt.exe")
    if terminal is None:
        return False

    environment = os.environ.copy()
    environment["FIN_CONFIG_CALC_TERMINAL_RELAUNCHED"] = "1"
    environment["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    environment.pop("_MEIPASS2", None)
    profile_args = ["--profile", TERMINAL_PROFILE_NAME] if _write_terminal_profile() else []
    try:
        subprocess.Popen(
            [
                terminal,
                "--window",
                "new",
                "new-tab",
                *profile_args,
                "--title",
                "手搓管报",
                sys.executable,
            ],
            env=environment,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except OSError:
        return False
    return True


def _write_terminal_profile() -> bool:
    """写入 Windows Terminal 配置片段：浅色背景与系统自带的 Cascadia Mono Light 字体。"""
    palette = {
        "black": "#34383C",
        "red": "#A35A55",
        "green": "#5F7F62",
        "yellow": "#9A7B4F",
        "blue": "#5E6E7A",
        "purple": "#7E6F86",
        "cyan": "#5D7F80",
        "white": "#D6D6D1",
    }
    scheme = {"name": TERMINAL_PROFILE_NAME}
    for color, value in palette.items():
        scheme[color] = value
        scheme[f"bright{color.capitalize()}"] = value
    scheme.update(
        background="#F3F3F0",
        foreground="#34383C",
        cursorColor="#5E6E7A",
        selectionBackground="#DCDDD8",
    )
    fragment = {
        "profiles": [
            {
                "name": TERMINAL_PROFILE_NAME,
                "commandline": sys.executable,
                "colorScheme": TERMINAL_PROFILE_NAME,
                "font": {"face": "Cascadia Mono", "weight": "light", "size": 11},
                "padding": "8",
            }
        ],
        "schemes": [scheme],
    }
    try:
        TERMINAL_FRAGMENT_PATH.parent.mkdir(parents=True, exist_ok=True)
        TERMINAL_FRAGMENT_PATH.write_text(
            json.dumps(fragment, ensure_ascii=False, indent=2), encoding="utf-8"
        )
    except OSError:
        return False
    return True


def _format_error_details(error: BaseException) -> str:
    error_summary = f"{type(error).__name__}: {error}"
    if error.__traceback__ is None:
        return f"执行失败：{error_summary}"

    frames = traceback.extract_tb(error.__traceback__)
    origin = frames[-1]
    location = f"{origin.filename}:{origin.lineno}（函数 {origin.name}）"
    source = f"\n错误代码：{origin.line}" if origin.line else ""
    call_stack = "".join(traceback.format_exception(error)).rstrip()
    return f"执行失败：{error_summary}\n错误位置：{location}{source}\n\n完整调用栈：\n{call_stack}"


def _format_loguru_record(record: Mapping[str, Any]) -> Text:
    """将 Loguru record 转换为具有级别和来源层次的 Rich 文本。"""
    timestamp = record.get("time")
    level_name = str(getattr(record.get("level"), "name", "INFO")).upper()
    message = str(record.get("message", ""))
    style = _LOG_LEVEL_STYLES.get(level_name, _LOG_LEVEL_STYLES["ERROR"])
    if level_name == "INFO":
        return _format_ui_log(level_name, message, style=style, timestamp=timestamp)

    source = (
        f"{record.get('name', '<unknown>')}:"
        f"{record.get('function', '<unknown>')}:"
        f"{record.get('line', '?')}"
    )
    return _format_ui_log(
        level_name,
        source,
        message,
        style,
        timestamp,
    )


def _format_ui_log(
    category: str,
    source: str,
    detail: str | None = None,
    style: str = "",
    timestamp: datetime | None = None,
) -> Text:
    """按统一的时间、类型、来源和详情结构生成界面日志。"""
    time_text = (timestamp or datetime.now().astimezone()).strftime("%H:%M:%S")

    text = Text()
    text.append(time_text, style=_LOG_MUTED_STYLE)
    text.append("  ")
    text.append(f"{category:<8}  {source}", style=style)
    if detail is None:
        return text

    detail_lines = str(detail).splitlines() or [""]
    for line in detail_lines:
        text.append("\n")
        text.append(_LOG_DETAIL_INDENT, style=_LOG_MUTED_STYLE)
        text.append(line, style=style)
    return text


def _load_settings() -> dict[str, str]:
    try:
        data = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError):
        return {}
    if not isinstance(data, dict):
        return {}
    return {
        key: value for key, value in data.items() if isinstance(key, str) and isinstance(value, str)
    }


def _save_settings(schedule_path: str, sheet_name: str) -> None:
    try:
        SETTINGS_PATH.parent.mkdir(parents=True, exist_ok=True)
        SETTINGS_PATH.write_text(
            json.dumps(
                {"schedule_path": schedule_path, "sheet_name": sheet_name},
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
    except OSError:
        pass
