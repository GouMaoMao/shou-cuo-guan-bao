![手搓管报](docs/images/banner.png)

# 手搓管报

管理报表的加工通常分三段：从财务、业务、预算等系统**导出 Excel 明细** → **加工成口径统一的管报明细表**
→ 用 BI 或 Excel **汇总呈现**。

手搓管报负责中间这一段。过去要靠 `VLOOKUP` 映射科目和部门、用透视表汇总、用 `SUMIFS` 勾稽比对、
用比例公式分摊公共费用、反复合并和整理多个文件——现在把这些规则写进一张 Excel 参数表，工具就会按顺序
自动执行，输出一张可直接用于分析的明细底表。规则验证通过后，下个月只需替换源数据即可重复运行。

工具在本机离线运行，数据无需上传。它只负责执行规则，业务口径和最终结果仍需财务人员确认。

## 快速上手

### 1. 下载程序

从 [GitHub Releases](https://github.com/GouMaoMao/shou-cuo-guan-bao/releases/latest) 下载最新的
`手搓管报-v<版本号>.exe`。它是一个独立文件，无需安装、无需解压，双击即可打开。


### 2. 准备调度表

调度表是一个 Excel 文件（默认工作表名称为“调度”），每一行代表一个处理步骤：

| 列名 | 是否必填 | 作用 |
| --- | --- | --- |
| `order` | 是 | 唯一数值，决定执行顺序，例如 `10`、`20`、`30` |
| `function` | 是 | 要执行的处理功能，例如 `service.standardize_columns` |
| `params` | 是 | JSON 格式参数，填写输入文件、规则文件、输出文件等 |
| `enabled` | 是 | `Y` 表示执行，`N` 或空值表示跳过 |
| `comments` | 否 | 用业务语言说明步骤目的，会显示在界面和日志中 |

示例：

```text
order:    10
function: service.filter_by_conditions
params:   {"input_file_path":"D:/finance/detail.xlsx","input_sheet_name":"明细","conditions":{"period":"202601"},"output_file_path":"D:/finance/output/filtered.parquet"}
enabled:  Y
comments: 筛选 2026 年 1 月实际明细
```

在 `params` 中填写 Windows 路径时建议使用 `/`，例如 `D:/finance/detail.xlsx`。

全部功能及其参数见[用户手册](src/shou_cuo_guan_bao/ui/user_guide.html)，也可以在程序界面点击“使用说明”直接打开。

### 3. 预览并执行

1. 在“调度表路径”中填写 Excel 文件路径，确认“调度表名称”。
2. 点击“预览任务步骤”，检查启用的步骤、顺序和备注。
3. 关闭正在打开的同名输出 Excel，点击“执行调度”。
4. 查看每一步的状态、处理行数和输出路径；执行完成后复核关键汇总数和最终结果。

输入支持 `.xlsx`、`.xlsm`、`.parquet`，输出支持 `.xlsx`、`.parquet`。

## Demo

第一次使用，建议先跑通 [Demo：一家项目制公司的 8 月损益管报](Demo/README.md)。它用 4 份来自不同系统的
原始数据和 1 张参数表，完整演示映射、手工补录、校验和中后台费用分摊，并提供几个可动手修改的小实验。


## 其他文档

- [用户手册](src/shou_cuo_guan_bao/ui/user_guide.html)：全部功能的参数、示例和常见问题。
- [开发与发布](docs/development.md)：源码运行、技术框架、构建与发布，面向开发者。
