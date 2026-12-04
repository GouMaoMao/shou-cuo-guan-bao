# 开发与发布

本文面向开发者，说明源码运行、技术框架、本地开发和 Windows 程序构建发布。使用说明见
[README](../README.md) 和[使用手册](user-guide.md)，开发约定和质量检查命令见[编码规范](coding-standards.md)。

## 源码运行

当前项目按 Windows 环境维护，源码运行需要：

| 项目 | 要求 |
| --- | --- |
| 操作系统 | Windows 10 或 Windows 11 |
| Python | 最低要求 3.12；开发与静态检查以 3.12 为基线，建议使用该版本 |
| 环境管理 | Miniconda 或 Anaconda |
| 网络 | 首次安装依赖时需要，运行管报任务时不需要联网 |

包元数据允许安装在更高 Python 版本上，但不代表这些版本均已验证。

### 1. 获取代码

使用 Git 克隆仓库：

```powershell
git clone https://github.com/GouMaoMao/shou-cuo-guan-bao.git
Set-Location .\shou-cuo-guan-bao
```

也可以下载源码压缩包并解压，然后在 PowerShell 中进入包含 `pyproject.toml` 的项目根目录。

### 2. 创建项目环境

在项目根目录创建 Python 3.12 环境。`--prefix .venv` 会将环境放在当前项目内，避免与其他
Python 项目相互影响：

```powershell
conda create --prefix .venv python=3.12 pip -y
```

如果命令提示找不到 `conda`，请先安装 Miniconda 或 Anaconda，再重新打开 PowerShell。仓库中
已经存在可用的 `.venv` 时，可以跳过此步骤。

### 3. 安装项目

始终使用项目环境中的 Python 安装依赖：

```powershell
.\.venv\python.exe -m pip install --upgrade pip
.\.venv\python.exe -m pip install -e .
```

### 4. 验证环境

```powershell
.\.venv\python.exe --version
.\.venv\python.exe -c "import shou_cuo_guan_bao, polars, textual; print('环境安装成功')"
```

第一条命令应显示 Python 3.12，第二条命令应输出“环境安装成功”。

### 5. 启动工具

通过 Python 模块启动与 EXE 版本相同的调度界面：

```powershell
.\.venv\python.exe -m shou_cuo_guan_bao.ui.textual
```

源码方式和 EXE 方式使用相同的调度表、功能参数和执行流程。本项目的解释器位于
`.venv\python.exe`；不要使用 `.venv\Scripts\python.exe`、系统 Python 或全局安装的工具。

## 技术框架

手搓管报使用 Python 3.12 开发，核心组件如下：

| 组件 | 用途 |
| --- | --- |
| Polars | 内存中的表格数据清洗、关联、汇总、转换和计算 |
| openpyxl | 读取和生成 Excel 工作簿及差异报表 |
| Textual / Rich | 提供本地终端界面、进度和日志展示 |
| Loguru | 记录各处理步骤的运行信息 |
| PyInstaller | 构建带版本后缀的独立单文件 Windows 程序 |
| pytest / Ruff / Pyright | 测试、代码检查和类型检查 |

项目采用 `src` 布局：

- `src/shou_cuo_guan_bao/ui`：多前端容器，不隐式加载具体界面；当前 Textual 调度界面及模块入口位于 `ui/textual`，“... → 使用说明”菜单项打开 GitHub 上的[使用手册](user-guide.md)；
- `src/shou_cuo_guan_bao/update_checker.py`：本项目的 GitHub 仓库、请求标识和 Windows 下载资产优先策略；
- `src/shou_cuo_guan_bao/service`：面向财务场景的处理步骤；
- `src/shou_cuo_guan_bao/utils`：通用 DataFrame、文件读写、GitHub Release 检查和调度执行工具。

分层约束与运行时调度的区别见[编码规范](coding-standards.md#2-目录职责)。

## 本地开发

完成上述源码环境安装后，如需运行测试和代码检查，再安装开发依赖：

```powershell
.\.venv\python.exe -m pip install -e ".[dev]"
```

开发时遵守[编码规范](coding-standards.md)，完整验证命令集中维护在[质量门禁](coding-standards.md#10-质量门禁)。该节同时说明测试的版本控制现状；本地额外测试不一定随仓库分发。

## 构建 Windows 程序

### 自动发布（推荐）

每次迭代完成后，使用一个命令更新版本、执行质量检查、提交并推送当前分支，构建单文件
Windows 程序并自动发布 GitHub Release：

```powershell
.\.venv\python.exe scripts\release.py 0.2.0 --summary "feat: 用中文描述本次改动"
```

版本号使用 `X.Y.Z`，正常发布应高于工作区当前版本。若上次发布只更新了工作区版本、尚未提交，可使用相同目标版本继续；此时目标版本必须高于 HEAD 中的版本，且版本文件相对 HEAD 有改动。脚本按以下顺序执行，任一步失败都会立即停止：

1. 检查 Git 仓库、当前分支、GitHub CLI（`gh`）登录状态、目标标签 `v<版本号>` 是否未占用、当前版本与目标版本关系以及合并冲突；
2. 更新 `src\shou_cuo_guan_bao\__init__.py` 中的 `__version__`；
3. 安装项目、开发检查及打包依赖；
4. 存在测试文件时运行 pytest，然后运行 Ruff 和 Pyright；
5. 暂存当前迭代的全部变更，以 `release v<版本号>: <摘要>` 提交并推送当前分支；
6. 使用 PyInstaller 构建单文件程序并确认 `dist\shou-cuo-guan-bao-v<版本号>.exe` 已生成；
7. 调用 `gh release create` 创建 `v<版本号>` 标签与 GitHub Release，并上传该 EXE 安装包。

`--summary` 必填。项目的人工发布约定是使用英文小写类型前缀，例如 `feat`、`fix`、`style`，冒号后的改动摘要使用中文；脚本本身只校验摘要非空且为单行，不强制校验语言或类型前缀。手动运行时应自行确认摘要。

脚本会暂存全部已跟踪和未跟踪文件，执行前请先用 `git status --short` 确认工作区只包含
本次迭代应发布的内容。构建成功后生成的 `dist\shou-cuo-guan-bao-v<版本号>.exe` 为独立单文件程序，可直接分发给用户。

在 Copilot 中也可以调用项目技能 [release-fin-config-calc](../.github/skills/release-fin-config-calc/SKILL.md)。AI 发布交互步骤由该技能维护；技能会检查待提交文件、补齐版本号并确认提交摘要，再调用同一发布脚本。

### 手工构建

安装项目及打包依赖：

```powershell
.\.venv\python.exe -m pip install -e ".[build-exe]"
```

从仓库根目录构建：

```powershell
.\.venv\python.exe -m PyInstaller --clean --noconfirm fin-config-calc.spec
```

构建结果按版本号输出为独立单文件 EXE，例如 0.2.0 版位于：

```text
dist\shou-cuo-guan-bao-v0.2.0.exe
```

版本号唯一来源是 `src\shou_cuo_guan_bao\__init__.py` 中的 `__version__`；修改后需先重新执行
`pip install -e .`，刷新本地安装元数据，再打包。
不同版本的单文件 EXE 互不覆盖，可在 `dist` 中并存。

Textual 运行在终端中，因此不能使用 PyInstaller 的 `--windowed` 模式。单文件 EXE 已内置所需依赖，可直接单独分发运行。
