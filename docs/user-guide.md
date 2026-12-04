# 手搓管报使用手册

本手册面向使用手搓管报加工管理报表的财务人员，帮助你**系统地学会使用这个工具**：读懂调度表、写对参数、为每个处理步骤选择合适的功能，并把多个步骤组合成完整的月度管报流程。

不需要懂编程，也不需要了解程序内部原理。每个功能都配有“处理前 → 处理后”示意图，图中数据由程序实际运行生成，与真实效果一致。

## 怎样学习

| 阶段 | 做什么 | 对应章节 |
| --- | --- | --- |
| 1. 跑通一次 | 跟着 Demo 运行一遍，直观感受工具能做什么 | [Demo：一家项目制公司的 8 月损益管报](../Demo/README.md) |
| 2. 建立概念 | 理解调度表、步骤、Service、参数和中间文件 | [1. 整体认识](#1-整体认识)、[2. 界面操作](#2-界面操作) |
| 3. 会写调度表 | 能独立新增、调整、停用一个步骤 | [3. 调度表](#3-调度表)、[4. 通用规则](#4-通用规则) |
| 4. 按需查功能 | 遇到具体加工需求时，查找对应 Service | [5. 功能速查](#5-功能速查)、[6. 功能详解](#6-功能详解) |
| 5. 搭建流程 | 把多个步骤组合成可每月复用的流程 | [7. 组合成完整流程](#7-组合成完整流程) |

遇到报错时，查看 [8. 日志与常见问题](#8-日志与常见问题)。

## 目录

- [1. 整体认识](#1-整体认识)
- [2. 界面操作](#2-界面操作)
- [3. 调度表](#3-调度表)
- [4. 通用规则](#4-通用规则)
- [5. 功能速查](#5-功能速查)
- [6. 功能详解](#6-功能详解)
  - [6.1 整理结构](#61-整理结构)：[unpivot](#unpivot宽表转长表)、[standardize_columns](#standardize_columns统一字段名和类型)、[assign_columns](#assign_columns添加或覆盖固定列)、[concat](#concat多个文件上下拼接)
  - [6.2 转换与补充](#62-转换与补充)：[mapping_1t](#mapping_1t按规则表映射)、[merge_dims_attribute](#merge_dims_attribute补充维度名称等属性)
  - [6.3 筛选与汇总](#63-筛选与汇总)：[filter_by_conditions](#filter_by_conditions按条件筛选)、[filter_group_sum_to_excel](#filter_group_sum_to_excel筛选汇总并导出-excel)、[query_sql](#query_sql用-sql-查询-parquet)
  - [6.4 校验与对比](#64-校验与对比)：[check_metadata](#check_metadata维度成员合法性校验)、[diff_by_row](#diff_by_row逐行找差异)、[diff_by_row_to_excel](#diff_by_row_to_excel生成增删改差异报表)、[diff_by_group](#diff_by_group分组汇总对账)
  - [6.5 分摊](#65-分摊)：[allocation](#allocation按因子分摊)
  - [6.6 入库](#66-入库)：[append_with_overwrite](#append_with_overwrite按分区覆盖并追加)
- [7. 组合成完整流程](#7-组合成完整流程)
- [8. 日志与常见问题](#8-日志与常见问题)
- [9. 反馈问题](#9-反馈问题)

## 1. 整体认识

手搓管报把管报加工中常用的动作（行列转置、统一列名、映射、合并、筛选、校验、分摊、导出……）做成一个个独立的**功能（Service）**。你在 Excel 中写一张**调度表**，每一行指定“用哪个功能、处理哪个文件、输出到哪里”，工具按顺序依次执行。

```mermaid
flowchart LR
	A["原始数据<br/>各系统导出的 Excel"] --> B["调度表<br/>第 1 步、第 2 步……"]
	P["参数表<br/>映射规则、维度主数据等"] --> B
	B --> C["中间文件<br/>每一步的输出"]
	C --> B
	B --> D["管报明细底表<br/>Parquet / Excel"]
```

| 概念 | 含义 |
| --- | --- |
| 调度表 | Excel 中的一个工作表，每行是一个步骤，是工具的执行入口 |
| 步骤 | 调度表中的一行：调用一个功能，读取输入文件，写出输出文件 |
| 功能（Service） | 一种具体的处理动作，例如 `service.unpivot` 逆透视、`service.mapping_1t` 映射 |
| 参数（params） | 告诉功能“处理哪个文件、怎么处理、输出到哪里”，用 JSON 格式填写 |
| 参数表 | 存放调度表和各类规则（映射规则、字段对齐规则、维度主数据等）的 Excel 文件，通常一个流程一份 |
| 中间文件 | 某一步的输出，作为后续步骤的输入；保留下来便于逐步核对 |

可以把它理解为：**每个功能是一个“加工工位”，调度表是“流水线排班表”，中间文件是工位之间传递的“半成品”。**

## 2. 界面操作

![手搓管报界面](../Demo/images/06_界面_填写参数.png)

| 界面元素 | 作用 |
| --- | --- |
| 调度表路径 | 参数表文件路径，支持 `.xlsx`、`.xlsm`。可填绝对路径，也可填相对于程序所在目录的相对路径 |
| 调度表名称 | 调度表所在的工作表名称，默认为“调度” |
| 执行调度 | 按 `order` 依次执行 `enabled=Y` 的步骤，界面显示每一步的状态、耗时和输出文件 |
| 预览步骤 | 只检查调度表并列出将要执行的步骤，**不处理任何数据**。修改调度表后建议先预览 |
| 复制日志 | 复制本次执行的全部日志文本，便于排查或反馈问题 |
| ... → 使用说明 | 在浏览器中打开本手册 |
| ... → 关于 | 查看版本号和开源仓库地址 |
| ... → 下载新版 | 自动检查发现新版后，菜单入口变绿，悬停显示版本提示，展开后可打开下载页面 |

程序会记住上次填写的调度表路径和名称，下次打开自动填入。
退出时可关闭终端窗口，或按 `Ctrl+Q`。

**推荐操作顺序**：关闭将被写入的 Excel 文件 → 点击“预览步骤”确认步骤和顺序 → 点击“执行调度” → 检查每一步的 `DONE` 日志和输出文件。

## 3. 调度表

### 3.1 调度表的列

| 列名 | 必填 | 填写规则 | 示例 |
| --- | --- | --- | --- |
| `order` | 是 | 数字，决定执行顺序，从小到大执行；不能重复，可以不连续 | `100`、`200`、`201` |
| `function` | 是 | 要调用的功能，固定写作 `service.功能名` | `service.unpivot` |
| `params` | 是 | 参数，JSON 对象格式；没有参数时可留空或填 `{}` | 见下文 |
| `enabled` | 是 | `Y` 执行；`N` 或留空表示跳过。不区分大小写 | `Y` |
| `comments` | 否 | 步骤说明，会显示在预览列表和执行日志中 | 收入成本明细：逆透视 |

调度表示例：

| order | function | params | enabled | comments |
| --- | --- | --- | --- | --- |
| 100 | service.unpivot | `{"input_file_path": "input/收入成本明细.xlsx", ...}` | Y | 收入、成本两列转为两行 |
| 200 | service.standardize_columns | `{"input_file_path": "output/01_upv.parquet", ...}` | Y | 统一字段名 |
| 300 | service.mapping_1t | `{"input_file_path": "output/02_std.parquet", ...}` | N | 暂不执行 |

> **小技巧**
> - `order` 按 100、200、300 编号，中间留出空位，以后插入新步骤不必重新编号。
> - 暂时不需要的步骤把 `enabled` 改成 `N` 即可，不必删除。
> - `params` 较长时，可在 Excel 单元格中按 `Alt + Enter` 换行，让每个参数单独一行，便于阅读。

### 3.2 执行过程

```mermaid
flowchart LR
	A["读取调度表"] --> B["检查格式<br/>必填列、order、enabled、params"]
	B --> C["挑出 enabled=Y 的行<br/>按 order 从小到大排序"]
	C --> D["依次执行每一步"]
	D -->|"全部成功"| E["提示执行完成"]
	D -->|"某一步出错"| F["立即停止<br/>后续步骤不再执行"]
```

- 执行前会先检查整张调度表：缺少必填列、`order` 重复或不是数字、`enabled` 不是 Y/N/空、`params` 不是合法 JSON，都会直接报错，一步也不执行。
- 任何一步出错，调度立即停止。**已经生成的文件不会被撤销**，修正问题后重新执行即可（每一步都会覆盖自己的输出文件）。

### 3.3 params 怎么写

`params` 是一个 JSON 对象：用 `{}` 包起来，里面是若干 `"参数名": 值`，用英文逗号分隔。

```json
{
  "input_file_path": "202608_ACT/input/数据源2_收入成本明细.xlsx",
  "input_sheet_name": "Sheet1",
  "unpivot_columns": ["收入/报价", "成本"],
  "variable_column": "科目_列转行",
  "value_column": "金额_列转行",
  "output_file_path": "202608_ACT/output/01_数据源2_收入成本明细_upv.parquet"
}
```

| 值的类型 | 写法 | 示例 |
| --- | --- | --- |
| 文本 | 英文双引号 | `"ACT"`、`"202608"` |
| 数字 | 直接写 | `100`、`0.5` |
| 是/否 | `true` / `false` | `true` |
| 空值 | `null` | `null` |
| 列表 | 方括号 | `["收入", "成本"]` |
| 对象 | 花括号 | `{"d_period": "202608"}` |

常见错误：

- 使用了中文引号 `“”` 或单引号 `'`，必须使用英文双引号 `"`；
- 最后一个参数后面多了逗号，例如 `{"a": 1,}`；
- Windows 路径中的反斜杠 `\` 需要写成 `\\`，**建议直接改用正斜杠** `/`，例如 `D:/管报/input/凭证.xlsx`；
- 参数名拼错。参数名必须与本手册中的完全一致，区分大小写。

## 4. 通用规则

以下规则适用于所有功能，后文不再重复。

### 4.1 文件格式

| 用途 | 支持格式 | 说明 |
| --- | --- | --- |
| 输入 | `.xlsx`、`.xlsm`、`.parquet` | 根据扩展名自动识别 |
| 输出 | `.xlsx`、`.parquet` | 根据扩展名决定输出格式 |

- **Parquet** 是一种高效的数据文件格式，读写比 Excel 快得多，且不会丢失数据类型。**中间文件建议一律使用 `.parquet`**，只在需要人工查看时输出 `.xlsx`。Parquet 文件可用 Power BI、DBeaver、Python 等工具打开。
- 参数中凡是 `*_file_path` 表示文件路径，对应的 `*_sheet_name` 表示该 Excel 文件中的工作表名称。

### 4.2 Excel 读取规则

- **第一行必须是表头**，表头不能有空单元格，也不能重名。数据从第二行开始。
- 工作簿只有一个工作表时，可以不填 `*_sheet_name`；有多个工作表时**必须填写**。
- 读取 Parquet 文件时**不要**填写 `*_sheet_name`。
- 表格右侧的空列会自动忽略；公式单元格读取的是 Excel 上次保存时的计算结果。
- 数据类型由 Excel 单元格决定：数字单元格读为数字，文本单元格读为文本。同一个“202608”，存为数字和存为文本时，在筛选、比较中**不相等**。建议用 [standardize_columns](#standardize_columns统一字段名和类型) 的 `dtype` 统一字段类型。

### 4.3 路径与输出

- 路径可以是绝对路径（如 `D:/管报/202608_ACT/input/凭证.xlsx`），也可以是相对路径（如 `202608_ACT/input/凭证.xlsx`）。相对路径以程序所在目录为基准，因此使用相对路径时，请把程序放在项目根目录下运行。
- 输出文件所在的文件夹不存在时会自动创建；**同名文件会被直接覆盖**。
- 输出为 Excel 时，请先关闭该文件，否则会因文件被占用而写入失败。

### 4.4 推荐的字段命名

字段名可以随意命名。如果你在搭建新流程，可以参考 Demo 中的约定，后续合并、映射、入库都会更清晰：

| 前缀 | 类型 | 示例 |
| --- | --- | --- |
| `d_` | 维度 | `d_period` 期间、`d_dept` 部门、`d_account` 科目 |
| `m_` | 金额等度量 | `m_value` |
| `s_` | 来源系统原始字段，便于追溯 | `s_account`、`s_voucher_no` |
| `map_trc_` | 映射线索（由 mapping_1t 自动生成） | `map_trc_d_account` |

## 5. 功能速查

| 我想要…… | 使用 |
| --- | --- |
| 把“一月、二月、三月”或“收入、成本”等多列转成多行 | [unpivot](#unpivot宽表转长表) |
| 把不同系统的列名统一成标准字段名，并统一数据类型 | [standardize_columns](#standardize_columns统一字段名和类型) |
| 给整张表加上或改写固定值列，如场景、版本 | [assign_columns](#assign_columns添加或覆盖固定列) |
| 把多个文件上下合并成一个，并标记来源 | [concat](#concat多个文件上下拼接) |
| 按规则把原始科目、部门等翻译成管报口径（替代 VLOOKUP、IF） | [mapping_1t](#mapping_1t按规则表映射) |
| 根据编码补充名称、上级等属性列 | [merge_dims_attribute](#merge_dims_attribute补充维度名称等属性) |
| 按条件筛出部分数据 | [filter_by_conditions](#filter_by_conditions按条件筛选) |
| 筛选、汇总后导出带中文表头说明的 Excel | [filter_group_sum_to_excel](#filter_group_sum_to_excel筛选汇总并导出-excel) |
| 用 SQL 做复杂查询、汇总，例如生成分摊因子 | [query_sql](#query_sql用-sql-查询-parquet) |
| 检查数据中的维度成员是否都已在主数据中定义 | [check_metadata](#check_metadata维度成员合法性校验) |
| 找出两个文件中不一样的行 | [diff_by_row](#diff_by_row逐行找差异) |
| 生成新旧版本“增、删、改”对比报表 | [diff_by_row_to_excel](#diff_by_row_to_excel生成增删改差异报表) |
| 两个来源按维度汇总后对账 | [diff_by_group](#diff_by_group分组汇总对账) |
| 把中后台费用按比例分摊到前台部门或项目 | [allocation](#allocation按因子分摊) |
| 把本月结果写入历史总表，重跑时替换本月旧数据 | [append_with_overwrite](#append_with_overwrite按分区覆盖并追加) |

## 6. 功能详解

每个功能按以下结构说明：作用和适用场景 → 示意图 → 参数 → 示例 → 注意事项。参数表中“必填”为“否”的参数可以不写，此时使用“默认值”。

示意图中的颜色含义见每张图下方的图例：绿色通常表示新增或写入的数据，红色删除线表示被删除或剔除的行，黄色表示被修改的值，蓝色表示参与匹配的数据，灰色表示不进入结果的数据。

### 6.1 整理结构

#### unpivot：宽表转长表

把多个数值列“折叠”成两列：一列记录原来的列名，一列记录原来的值。常用于把“收入、成本两列”“1 月至 12 月十二列”转成多行，便于后续统一映射和汇总。

![unpivot 示意图](images/user-guide/unpivot.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `unpivot_columns` | 是 | 要转成行的列名列表 |
| `variable_column` | 是 | 新列名，用于保存原来的列名 |
| `value_column` | 是 | 新列名，用于保存原来的值 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "input_file_path": "202608_ACT/input/数据源2_收入成本明细.xlsx",
  "input_sheet_name": "Sheet1",
  "unpivot_columns": ["收入/报价", "成本"],
  "variable_column": "科目_列转行",
  "value_column": "金额_列转行",
  "output_file_path": "202608_ACT/output/01_数据源2_收入成本明细_upv.parquet"
}
```

- 结果行数 = 原行数 × `unpivot_columns` 的列数。没有列入 `unpivot_columns` 的列会原样保留在每一行。
- `unpivot_columns` 中的列名必须与表头完全一致，包括全角/半角符号和空格。

#### standardize_columns：统一字段名和类型

按一张“字段对齐规则表”，把原始列名改成标准字段名，按标准顺序排列，补齐缺少的字段，并可统一数据类型。不同来源的数据经过这一步后结构完全一致，才能顺利合并。

![standardize_columns 示意图](images/user-guide/standardize_columns.svg)

规则表的结构：

| 列 | 说明 |
| --- | --- |
| `standard` | 标准字段名，**不能重复**。输出结果的列和列顺序与这一列完全一致 |
| 来源列（列名自定） | 填写“该来源中这个字段叫什么”，留空表示该来源没有此字段。由参数 `field_name` 指定使用哪一列 |
| `dtype` | 可选。`string` 文本，或 `float` 数值；留空则保持原类型 |

一张规则表可以有多个来源列，同时服务多个数据源，例如 Demo「列名对齐」表中的“数据源1_金蝶损益凭证”“数据源2_收入成本明细”等列。

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `config_file_path` | 是 | 规则表所在文件 |
| `config_sheet_name` | 否 | 规则表所在工作表 |
| `field_name` | 是 | 规则表中本次使用的来源列名 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "input_file_path": "202608_ACT/input/数据源3_回款明细台账.xlsx",
  "config_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "config_sheet_name": "列名对齐",
  "field_name": "数据源3_回款明细台账",
  "output_file_path": "202608_ACT/output/01_数据源3_回款明细台账_std.parquet"
}
```

- 规则表中没有写到的原始列**不会进入结果**；来源列为空的标准字段会新建为空列。
- 来源列中填写的列名必须真实存在于输入数据中，否则报错。
- `dtype=float` 时，文本数字（如 `"1200"`）会转为数值，空单元格保持为空；遇到无法转换的内容（如 `"1,200"`、`"N/A"`）会报错并列出这些值。

#### assign_columns：添加或覆盖固定列

为每一行写入相同的值。适合补充场景、版本、数据来源、批次等字段。

![assign_columns 示意图](images/user-guide/assign_columns.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `column_values` | 是 | `{"列名": 值}`，可同时写多列 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "input_file_path": "output/预算明细.parquet",
  "column_values": {"d_scenario": "BGT", "version": 2},
  "output_file_path": "output/预算明细_标记.parquet"
}
```

- 同名列已存在时**整列覆盖**；不存在时新增在最后。

#### concat：多个文件上下拼接

把多个文件依次上下合并成一个文件，可同时新增一列标记每行数据来自哪个文件。

![concat 示意图](images/user-guide/concat.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_paths` | 是 | 输入文件列表 |
| `input_sheet_names` | 否 | 工作表名列表，与 `input_file_paths` 一一对应；Parquet 文件对应位置填 `null` |
| `source_column` | 否 | 来源标记列名 |
| `source_values` | 否 | 每个文件对应的来源值，与 `input_file_paths` 一一对应 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "input_file_paths": [
    "202608_ACT/output/01_数据源2_收入成本明细_upv_std.parquet",
    "202608_ACT/output/01_数据源3_回款明细台账_std.parquet",
    "202608_ACT/output/01_数据源1_金蝶损益凭证_std.parquet"
  ],
  "source_column": "s_source",
  "source_values": ["数据源2_收入成本明细", "数据源3_回款明细台账", "数据源1_金蝶损益凭证"],
  "output_file_path": "202608_ACT/output/02_origin.parquet"
}
```

- 按**列名**对齐：同名列合并为一列，某文件缺少的列补空值。列名不一致时（如“金额”和“金额 ”）会变成两列，建议先用 standardize_columns 统一。
- `source_column` 和 `source_values` 必须同时填写或同时不填；列表长度必须与文件数一致。
- 只有一个文件时也可使用，相当于“读取 Excel 并另存为 Parquet，同时加上来源列”。

### 6.2 转换与补充

#### mapping_1t：按规则表映射

把原始字段按规则“翻译”成管报口径，例如：财务科目 → 管报科目、人事部门 → 业务部门、拼接期间、计算金额、剔除不需要的数据。相当于把一大堆 `VLOOKUP` 和 `IF` 公式写成一张规则表。这是最常用也最灵活的功能。

![mapping_1t 示意图](images/user-guide/mapping_1t.svg)

**规则表的结构**：每一行是一条规则，含义是“当 `source_field_n` 的值满足 `source_code_n` 时，把 `output_field_n` 赋值为 `output_code_n`”。

| 列 | 必填 | 说明 |
| --- | --- | --- |
| `order_execution` | 是 | 映射轮次（数字）。从小到大逐轮执行，通常一轮负责一个维度 |
| `priority` | 是 | 同一轮内的优先级（数字）。一行数据命中多条规则时，**数字大的规则生效** |
| `mapping_code` | 是 | 规则编码，全表唯一，会写入映射线索 |
| `keep_row` | 是 | 命中后是否保留该行：`是` 保留，`否` 剔除 |
| `source_field_1`、`source_code_1` | 否 | 第 1 个匹配条件：字段名、匹配值 |
| `source_field_2`、`source_code_2`…… | 否 | 更多匹配条件，序号可继续增加，多个条件需**同时满足** |
| `output_field_1`、`output_code_1` | 否 | 第 1 个赋值：目标字段名、赋值内容 |
| `output_field_2`、`output_code_2`…… | 否 | 更多赋值，一条规则可同时给多个字段赋值 |

**执行逻辑**：

```mermaid
flowchart TD
	A["输入数据"] --> B["第 1 轮 order_execution<br/>逐行查找命中的规则"]
	B --> C{"每一行都<br/>命中规则了吗？"}
	C -->|"否"| X["写出 文件名_未命中.xlsx<br/>步骤报错，调度停止"]
	C -->|"是"| D["同一行命中多条时<br/>priority 大的规则生效"]
	D --> E["keep_row=否 的行被剔除"]
	E --> F["下一轮<br/>可使用上一轮赋值的字段"]
	F --> G["输出结果<br/>原始列 + 赋值列 + map_trc_* 线索列"]
```

- **规则必须全覆盖**：任何一轮中只要有一行数据没有命中任何规则，就不会生成结果文件，而是在输出文件旁生成 `<输出文件名>_未命中.xlsx`，其中 `miss_order_execution` 列标明未命中的轮次，然后报错停止。补齐规则后重新执行即可。这样可以避免新科目、新部门被悄悄漏掉。
- **兜底 + 特例**：同一轮内先写一条范围宽的兜底规则（priority 小），再写特例规则（priority 大）覆盖它。例如先把所有部门映射为“缺省部门”，再按部门编码覆盖为具体部门。
- **不填 `source_field` 的规则**对本轮所有行生效，适合设置默认值，例如所有行的场景都写为 `ACT`。
- 每轮结束后，后续轮次可以把本轮赋值的字段作为匹配条件。
- 输出中会包含 `keep_row` 列，以及每个赋值字段对应的 `map_trc_<字段名>` 列，记录该行依次命中的规则编码（如 `R01->R02`），便于追溯。

**匹配值与赋值的写法**：

| 写法 | 用在哪里 | 含义 | 示例 |
| --- | --- | --- | --- |
| 普通文本 | 匹配值、赋值 | 完全相等才命中；赋值为固定值 | `6601.02` → `ACC05.01` |
| `reg{正则}` | 匹配值 | 正则匹配，只要**包含**匹配内容即命中 | `reg{^6601}` 以 6601 开头；`reg{\S+}` 非空 |
| `var{字段}` | 赋值 | 取当前行另一个字段的值 | `var{s_amount}` |
| `var{字段}->reg{正则}` | 赋值 | 从另一个字段中提取正则第一个括号内的内容 | `var{s_dept}->reg{^(\w+)-}` |
| `exp{表达式}` | 赋值 | 用表达式计算，字段名直接作为变量 | `exp{s_cr_amount - s_dr_amount}`；`exp{s_year + str(int(s_month)).zfill(2)}` |

关于 `exp{}`：

- 表达式中的字段值为空时按 `0` 参与计算；
- 可使用 `len`、`sum`、`str`、`int`、`float`、`abs`、`max`、`min`、`round` 以及文本方法（如 `.zfill(2)`、`.replace()`）；
- 表示空值请写 `exp{None}`，不要写 `NA`、`nan`；
- `exp{__UUID__}` 生成一个随机唯一编码，可用作行 ID。

**规则表的约束**（违反时报错并列出问题）：

- `order_execution`、`priority` 必须是数字且不能为空；`mapping_code` 不能为空且不能重复；
- 同一轮次中，所有规则的 `output_field_n` 组合必须相同；
- 同一轮次、同一 `priority` 下，规则的 `source_field_n` 组合必须相同，`source_code_n` 组合不能重复；
- 同一轮次中，`source_field_n` 组合不同的规则不能使用相同的 `priority`。

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `config_file_path` | 是 | 规则表所在文件 |
| `config_sheet_name` | 否 | 规则表所在工作表 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "input_file_path": "202608_ACT/output/02_origin.parquet",
  "config_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "config_sheet_name": "映射1",
  "output_file_path": "202608_ACT/output/02_origin_mp1.parquet"
}
```

> 第一次编写规则时，建议先用少量样本数据运行，检查 `map_trc_*` 列确认每行命中的规则符合预期，再用于完整数据。Demo 的「映射1」工作表是一个完整范例，可以对照 [Demo 5.4 节](../Demo/README.md#54-转换规则把原始字段映射成管报维度) 学习。

#### merge_dims_attribute：补充维度名称等属性

根据数据中的成员编码，到维度元数据中查找对应成员，把名称、上级等属性追加为新列。可一次处理多个维度。

![merge_dims_attribute 示意图](images/user-guide/merge_dims_attribute.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `metadata_file_path` | 是 | 维度元数据所在文件，至少包含 `dimension`、`element_code` 列 |
| `metadata_sheet_name` | 否 | 维度元数据所在工作表 |
| `relations` | 是 | 关联配置，见下文 |
| `output_file_path` | 是 | 输出文件 |

`relations` 的读法：

```json
{
  "d_account": {
    "dimension": "d_account",
    "attributes": {"element_name": "d_account_name", "parent": "d_account_parent"}
  }
}
```

- 最外层的键（`d_account`）是**输入数据中的编码列**；
- `dimension` 是元数据 `dimension` 列中的维度名；
- `attributes` 中，键是**元数据中的属性列**，值是**输出的新列名**。

完整示例（Demo 步骤 801，为 6 个维度补充名称）：

```json
{
  "input_file_path": "202608_ACT/output/06_total.parquet",
  "metadata_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "metadata_sheet_name": "维度元数据",
  "relations": {
    "d_dept": {"dimension": "d_dept", "attributes": {"element_name": "d_dept_name"}},
    "d_account": {"dimension": "d_account", "attributes": {"element_name": "d_account_name"}}
  },
  "output_file_path": "202608_ACT/output/06_total_full.parquet"
}
```

- 行数保持不变；找不到对应成员的行，新列为空。
- 同一维度内的 `element_code` 不能重复。输出列名已存在时会被覆盖。

### 6.3 筛选与汇总

#### filter_by_conditions：按条件筛选

只保留**同时满足全部条件**的行。

![filter_by_conditions 示意图](images/user-guide/filter_by_conditions.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 输入文件 |
| `input_sheet_name` | 否 | 输入 Excel 的工作表 |
| `conditions` | 是 | 筛选条件，见下文 |
| `output_file_path` | 是 | 输出文件 |

`conditions` 的写法：`{"字段名": 条件}`。直接写一个值表示“等于”；写成 `{"操作符": 值}` 可使用其他比较方式。同一个字段可以写多个操作符，所有条件之间都是“并且”关系。

| 操作符 | 含义 | 示例 |
| --- | --- | --- |
| （直接写值） | 等于 | `{"d_period": "202608"}` |
| `eq` / `ne` | 等于 / 不等于 | `{"d_scenario": {"ne": "BGT"}}` |
| `gt` / `ge` / `lt` / `le` | 大于 / 大于等于 / 小于 / 小于等于 | `{"m_value": {"ge": 100, "lt": 1000}}` |
| `in` / `not_in` | 属于 / 不属于列表中的值 | `{"d_dept": {"in": ["DEPT01", "DEPT02"]}}` |
| `contains` | 包含某段文本 | `{"摘要": {"contains": "调整"}}` |
| `starts_with` / `ends_with` | 以某段文本开头 / 结尾 | `{"s_account": {"starts_with": "6601"}}` |
| `is_null` / `is_not_null` | 为空 / 不为空，值写 `true` | `{"d_project": {"is_null": true}}` |

```json
{
  "input_file_path": "202608_ACT/output/04_total.parquet",
  "conditions": {"d_period": "202608", "d_scenario": "ACT"},
  "output_file_path": "202608_ACT/output/04_total_ft.parquet"
}
```

- 条件值的类型要与数据一致：数据中是文本 `"202608"`，条件就写 `"202608"`；数据中是数字，条件就写 `202608`。
- 多个值请用 `in`：`{"d_dept": {"in": ["A", "B"]}}`。不要直接写 `{"d_dept": ["A", "B"]}`，它表示“等于这个列表”，得不到预期结果。
- `conditions` 写 `{}` 时保留全部数据，可用来把 Excel 直接转存为 Parquet。

#### filter_group_sum_to_excel：筛选、汇总并导出 Excel

把“筛选 → 分组汇总 → 导出 Excel”合并成一步，并可在英文表头下方增加一行中文说明，方便业务人员阅读。常用于流程最后导出给 Excel 用户的结果表。

![filter_group_sum_to_excel 示意图](images/user-guide/filter_group_sum_to_excel.svg)

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `input_file_path` | 是 | | 输入文件 |
| `input_sheet_name` | 否 | | 输入 Excel 的工作表 |
| `conditions` | 否 | 不筛选 | 写法同 [filter_by_conditions](#filter_by_conditions按条件筛选) |
| `group_sum_params` | 否 | 不汇总 | 汇总设置，见下文 |
| `field_mapping_file_path` | 否 | 无说明行 | 字段说明表文件，须包含 `standard`（字段名）和 `comments`（中文说明）两列 |
| `field_mapping_sheet_name` | 否 | | 字段说明表所在工作表 |
| `output_file_path` | 是 | | 输出文件，必须是 `.xlsx` |
| `output_sheet_name` | 否 | `Sheet1` | 输出工作表名称 |

`group_sum_params` 支持：

| 键 | 说明 |
| --- | --- |
| `sum_by` | 要求和的金额列列表 |
| `group_by` | 分组字段列表，结果中只保留这些字段和金额列 |
| `group_by_exclude` | 不想参与分组的字段列表，其余非金额字段都作为分组字段；与 `group_by` 二选一 |
| `abs_delta` | 汇总前后金额合计允许的误差，默认 `0.2`，超出时报错 |

```json
{
  "input_file_path": "管报明细_所有期间.parquet",
  "conditions": {"d_scenario": "ACT"},
  "group_sum_params": {"group_by": ["d_period", "d_dept", "d_account"], "sum_by": ["m_value"]},
  "field_mapping_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "field_mapping_sheet_name": "列名对齐",
  "output_file_path": "管报汇总.xlsx",
  "output_sheet_name": "汇总"
}
```

- 金额列中的空值按 0 汇总；遇到无法转为数字的内容会报错。
- 字段说明表中没有说明的列，说明行显示英文列名。
- Excel 单个工作表最多约 104 万行，数据量很大时请输出 Parquet 或先汇总。

#### query_sql：用 SQL 查询 Parquet

用一条 SQL 语句查询一个或多个 Parquet 文件，结果写入文件。适合筛选、汇总、关联等功能无法直接完成的复杂计算，例如根据收入占比生成分摊因子。

![query_sql 示意图](images/user-guide/query_sql.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `sql` | 是 | SQL 语句，用 `read_parquet('文件路径')` 引用 Parquet 文件 |
| `output_file_path` | 是 | 输出文件 |

```json
{
  "sql": "SELECT d_project, SUM(m_value) AS rate FROM read_parquet('202608_ACT/output/04_total_ft.parquet') WHERE d_account = 'ACC01.01' GROUP BY d_project",
  "output_file_path": "202608_ACT/param/分摊因子.xlsx"
}
```

- 只能查询 Parquet 文件。要查询 Excel 数据，先用其他功能（如 `filter_by_conditions` 配合空条件 `{}`）转存为 Parquet。
- JSON 中文本用双引号，因此 SQL 中的文本请使用**单引号**，如 `'ACC01.01'`。
- SQL 可以分多行书写（在单元格中按 `Alt + Enter` 换行）。Demo 步骤 700 是一个生成分摊因子的完整范例。
- 支持常用的 `SELECT`、`WHERE`、`GROUP BY`、`JOIN`、`UNION`、`CASE WHEN` 等语法。

### 6.4 校验与对比

#### check_metadata：维度成员合法性校验

检查数据中各维度列的值是否都是维度元数据中定义过的**末级成员**。它是流程中的“质量关卡”：一旦发现问题就写出错误明细并停止调度，防止错误数据继续向下加工。

![check_metadata 示意图](images/user-guide/check_metadata.svg)

维度元数据的结构（必须包含以下列）：

| 列 | 说明 |
| --- | --- |
| `dimension` | 维度名，**必须与数据中的列名一致**，如 `d_dept` |
| `element_code` | 成员编码，同一维度内不能重复 |
| `element_name` | 成员名称，不能为空 |
| `is_base` | `Y` 末级成员（明细数据只能使用末级成员）；`N` 汇总成员 |
| `parent` | 上级成员编码，可为空；不为空时必须是同一维度中 `is_base=N` 的成员 |

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `input_file_path` | 是 | 待检测数据 |
| `input_sheet_name` | 否 | 待检测 Excel 的工作表 |
| `metadata_file_path` | 是 | 维度元数据所在文件 |
| `metadata_sheet_name` | 否 | 维度元数据所在工作表 |
| `output_file_path` | 是 | 错误明细文件 |

```json
{
  "input_file_path": "202608_ACT/output/04_total.parquet",
  "metadata_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "metadata_sheet_name": "维度元数据",
  "output_file_path": "202608_ACT/output/04_total_维度元数据合法性校验_error.xlsx"
}
```

检查分两步：

1. **先检查元数据本身**：成员重复、名称为空、`is_base` 不是 Y/N、`parent` 不存在或不是汇总成员等。元数据有误时直接报错，不生成错误明细文件。
2. **再检查数据**：元数据中出现的每个维度，数据中都必须有同名列；列中的值不能为空，且必须是该维度的末级成员。

结果判断：

- 错误明细文件**只有表头** → 校验通过，继续执行后续步骤；
- 错误明细文件**有数据** → 校验不通过，调度停止。每条错误保留原始行的全部字段，并在后面追加 `CHECK_DIMENSION`（哪个维度）、`CHECK_ELEMENT_CODE`（哪个值）、`REASON`（原因）。

#### diff_by_row：逐行找差异

逐行比较两个文件，输出只在其中一个文件出现的行。完全相同的行不输出。

![diff_by_row 示意图](images/user-guide/diff_by_row.svg)

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `first_file_path` | 是 | | 第一个文件（通常是旧版） |
| `first_sheet_name` | 否 | | 第一个文件的工作表 |
| `second_file_path` | 是 | | 第二个文件（通常是新版） |
| `second_sheet_name` | 否 | | 第二个文件的工作表 |
| `check_columns` | 否 | 第一个文件的全部列 | 只用这些列判断两行是否相同 |
| `exclude_columns` | 否 | | 比较时忽略的列，如更新时间 |
| `column_map` | 否 | | 两个文件列名不同时，把第一个文件的列名改成第二个文件的：`{"第一个文件列名": "第二个文件列名"}` |
| `output_file_path` | 是 | | 输出文件 |
| `output_sheet_name` | 否 | `Sheet1` | 输出工作表名称 |
| `diff_source_col` | 否 | `_tmp_diff_src` | 标记来源的列名，值为 `df_1`（第一个文件）或 `df_2`（第二个文件） |

```json
{
  "first_file_path": "202607_ACT/output/07_管报明细_本期.parquet",
  "second_file_path": "202608_ACT/output/07_管报明细_本期.parquet",
  "exclude_columns": ["pid", "updatetime"],
  "output_file_path": "202608_ACT/output/diff_明细.xlsx"
}
```

- 所有值都按文本比较，空值与空文本视为相同。因此输出结果中的数值也以文本形式显示。
- 只想看“哪些记录被修改”，用下面的 diff_by_row_to_excel 更直观。

#### diff_by_row_to_excel：生成增删改差异报表

在 diff_by_row 的基础上，按关键字段把新旧记录配对，生成一张“差异类型 + 旧值 + 新值”的 Excel 报表，修改过的单元格以黄色标出。适合核对参数表（映射规则、维度主数据）在两个月之间改了什么。

![diff_by_row_to_excel 示意图](images/user-guide/diff_by_row_to_excel.svg)

参数与 [diff_by_row](#diff_by_row逐行找差异) 相同，另有：

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `join_keys` | 是 | | 用于识别“同一条记录”的字段列表，如凭证号、规则编码 |
| `output_file_path` | 是 | | 输出文件，必须是 `.xlsx`；实际文件名会自动附加增删改数量 |
| `output_sheet_name` | 否 | `差异明细` | 输出工作表名称 |

```json
{
  "first_file_path": "202607_ACT/param/损益管报参数.xlsx",
  "first_sheet_name": "映射1",
  "second_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "second_sheet_name": "映射1",
  "join_keys": ["mapping_code"],
  "output_file_path": "202608_ACT/param/diff/diff_映射1.xlsx"
}
```

- 差异类型：两个文件都有 = **改**；只在第二个文件有 = **增**；只在第一个文件有 = **删**。
- `join_keys` 应能唯一确定一条记录。同一关键字段在同一文件中有多行时，只取第一行对比。

#### diff_by_group：分组汇总对账

两个来源分别按维度汇总金额后逐组对比，只输出差额达到阈值的分组。适合管报与总账、系统 A 与系统 B 之间的对账。

![diff_by_group 示意图](images/user-guide/diff_by_group.svg)

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `left_file_path` | 是 | | 左侧文件 |
| `left_sheet_name` | 否 | | 左侧文件的工作表 |
| `left_groupby` | 是 | | 左侧分组字段列表 |
| `left_sum` | 是 | | 左侧求和字段列表 |
| `right_file_path` | 是 | | 右侧文件 |
| `right_sheet_name` | 否 | | 右侧文件的工作表 |
| `right_groupby` | 否 | 同 `left_groupby` | 右侧分组字段，与左侧**按位置一一对应** |
| `right_sum` | 否 | 同 `left_sum` | 右侧求和字段，与左侧按位置一一对应 |
| `keep_groupby` | 否 | `left` | 结果中的分组列名使用 `left` 还是 `right` 一侧 |
| `abs_delta` | 否 | `0.5` | 差额绝对值大于等于此值的分组才输出 |
| `output_file_path` | 是 | | 输出文件 |
| `output_sheet_name` | 否 | `Sheet1` | 输出工作表名称 |

```json
{
  "left_file_path": "202608_ACT/output/07_管报明细_本期.parquet",
  "left_groupby": ["d_period", "d_dept"],
  "left_sum": ["m_value"],
  "right_file_path": "202608_ACT/input/总账余额.xlsx",
  "right_groupby": ["期间", "部门"],
  "right_sum": ["金额"],
  "output_file_path": "202608_ACT/output/对账差异.xlsx"
}
```

- 结果列：分组字段、`<左侧金额列>_left`、`<右侧金额列>_right`、`<金额列>_diff`（左减右）。只在一侧存在的分组，另一侧按 0 计算。
- 输出为空表示两侧在允许误差内一致。

### 6.5 分摊

#### allocation：按因子分摊

把“分出范围”内的金额，按因子表中的权重分配到“分入对象”，例如把中后台部门的费用按各前台项目的收入占比分摊到项目。每个科目分别分摊，科目不变，只改变部门、项目等维度。

![allocation 示意图](images/user-guide/allocation.svg)

**分摊因子表**是这个功能的核心，每行描述“从哪里分出 → 分到哪里 → 权重多少”：

| 列 | 说明 |
| --- | --- |
| `out_<列名>` | 分出范围。`<列名>` 是待摊数据中的列，如 `out_d_dept` 匹配待摊数据的 `d_dept` 列。可以有多个 `out_` 列，非空的 `out_` 列需同时匹配 |
| `in_<列名>` | 分入对象。分入行的 `<列名>` 改为此值，如 `in_d_project` 把分入行的项目改为该值 |
| `rate` | 权重。可以直接填金额、人数等原始数值，程序会在同一分出范围内自动换算成比例 |
| 其他列 | 可自由添加，如说明、版本，可配合 `factor_query` 筛选 |

**分摊结果**：每条被分摊的数据生成 1 条冲减行（原维度，金额取负）和 N 条分入行（`in_` 维度被替换），合计为 0。不在任何分出范围内的数据**不出现在结果中**，所以分摊结果通常再用 [concat](#concat多个文件上下拼接) 与分摊前数据合并，得到分摊后的完整数据。

**汇总成员自动展开**：`out_` 列中可以填写汇总成员（`is_base=N`），程序会根据维度元数据自动展开为它下面的全部末级成员；也可以写 `reg{正则}` 批量指定成员，例如 `reg{(DEPT0004)|(DEPT0005)}`。

![allocation 因子展开示意图](images/user-guide/allocation_expand.svg)

| 参数 | 必填 | 默认值 | 说明 |
| --- | --- | --- | --- |
| `input_file_path` | 是 | | 待摊数据 |
| `input_sheet_name` | 否 | | 待摊数据的工作表 |
| `factor_file_path` | 是 | | 分摊因子表 |
| `factor_sheet_name` | 否 | | 因子表的工作表 |
| `metadata_file_path` | 是 | | 维度元数据，用于展开汇总成员 |
| `metadata_sheet_name` | 否 | | 维度元数据的工作表 |
| `value_columns` | 是 | | 要分摊的金额列，可写一个列名或列名列表 |
| `output_file_path` | 是 | | 分摊结果文件 |
| `output_sheet_name` | 否 | `Sheet1` | 输出为 Excel 时的工作表名称 |
| `factor_query` | 否 | | 先按条件筛选因子表再分摊，写法同 [filter_by_conditions](#filter_by_conditions按条件筛选) |
| `assign_result` | 否 | | 给分摊结果写入固定列，如 `{"d_process": "ALC01"}`，写法同 [assign_columns](#assign_columns添加或覆盖固定列) |
| `factor_output_file_path` | 否 | | 把筛选、展开后的因子表另存一份，便于审计分摊口径 |
| `factor_output_sheet_name` | 否 | `Sheet1` | 上述文件为 Excel 时的工作表名称 |
| `group_by` | 否 | | 分摊前先按这些字段汇总待摊数据，可减少结果行数 |
| `group_by_exclude` | 否 | | 分摊前汇总时排除的字段，其余字段都参与分组；与 `group_by` 二选一 |
| `abs_delta` | 否 | `5` | 冲减与分入合计允许的误差，超出时报错 |
| `keep_label` | 否 | `false` | 为 `true` 时保留 `dim_alclabel`（`out` 冲减 / `in` 分入）和分摊线索列 |
| `rate_column` | 否 | `rate` | 因子表中权重列的列名 |
| `out_prefix` / `in_prefix` | 否 | `out_` / `in_` | 因子表中分出、分入列的前缀 |
| `dimension_column`、`element_column`、`base_flag_column`、`parent_column` | 否 | `dimension`、`element_code`、`is_base`、`parent` | 维度元数据的列名 |
| `base_flag_value` | 否 | `Y` | 维度元数据中表示末级成员的值 |

```json
{
  "input_file_path": "202608_ACT/output/04_total_ft.parquet",
  "factor_file_path": "202608_ACT/param/分摊因子_ALC01.xlsx",
  "factor_sheet_name": "Sheet1",
  "metadata_file_path": "202608_ACT/param/损益管报参数.xlsx",
  "metadata_sheet_name": "维度元数据",
  "value_columns": "m_value",
  "factor_query": {"in_d_process": "ALC01"},
  "assign_result": {"d_process": "ALC01"},
  "output_file_path": "202608_ACT/output/05_alc01.parquet",
  "factor_output_file_path": "202608_ACT/output/05_alc01_分摊因子扩充.xlsx"
}
```

注意事项：

- 因子表按“哪些 `out_` 列有值”分成若干组，**每组都对全部待摊数据独立执行**。如果两组的分出范围有重叠，同一笔数据会被分摊两次，请确保各组范围互不重叠。
- 同一组内，每个 `in_` 列要么全部有值、要么全部为空；每组至少要有一个 `in_` 列有值。
- 同一分出范围内的 `rate` 合计不能为 0。
- 建议设置 `assign_result` 给分摊结果打上过程标记（如 `d_process = ALC01`），便于在最终报表中区分分摊前后的数据。
- 完整范例见 Demo 步骤 700（用 SQL 生成因子）和 701（执行分摊），以及 [Demo 5.5 节](../Demo/README.md#55-合并与分摊形成完整的项目损益)。

### 6.6 入库

#### append_with_overwrite：按分区覆盖并追加

把本次结果写入一个长期保存的总表（存量文件）：先删除总表中满足条件的旧数据，再追加本次数据。同一个月重复执行时，总表中该月数据会被替换而不会重复。

![append_with_overwrite 示意图](images/user-guide/append_with_overwrite.svg)

| 参数 | 必填 | 说明 |
| --- | --- | --- |
| `database_file_path` | 是 | 存量总表文件，同时也是输出文件（原位更新）。文件不存在时自动新建 |
| `database_sheet_name` | 否 | 存量 Excel 的工作表 |
| `upload_file_path` | 是 | 本次要写入的数据 |
| `upload_sheet_name` | 否 | 上传 Excel 的工作表 |
| `overwrite_conditions` | 是 | 要替换的数据范围，写法同 [filter_by_conditions](#filter_by_conditions按条件筛选)，不能为空 |

```json
{
  "database_file_path": "管报明细_所有期间.parquet",
  "upload_file_path": "202608_ACT/output/07_管报明细_本期.parquet",
  "overwrite_conditions": {"d_period": "202608", "d_scenario": "ACT"}
}
```

- 上传数据**每一行都必须满足** `overwrite_conditions`，否则拒绝写入，防止误删其他月份的数据。上传文件也不能为空。
- 存量文件会被直接改写，建议定期备份。总表建议使用 Parquet 格式，再用 [filter_group_sum_to_excel](#filter_group_sum_to_excel筛选汇总并导出-excel) 导出 Excel 版本。

## 7. 组合成完整流程

单个功能只完成一个动作，组合起来才能完成管报加工。下面是一条典型的月度损益管报流程，也是 Demo 采用的结构：

```mermaid
flowchart LR
	A["1 导入整理<br/>unpivot<br/>standardize_columns"] --> B["2 合并<br/>concat"]
	B --> C["3 映射<br/>mapping_1t"]
	C --> D["4 校验<br/>check_metadata"]
	D --> E["5 分摊<br/>query_sql 生成因子<br/>allocation"]
	E --> F["6 汇总补充<br/>concat<br/>merge_dims_attribute"]
	F --> G["7 入库导出<br/>append_with_overwrite<br/>filter_group_sum_to_excel"]
```

| 阶段 | 目的 | 常用功能 |
| --- | --- | --- |
| 1 导入整理 | 各来源数据转为长表、统一字段名和类型 | unpivot、standardize_columns、assign_columns |
| 2 合并 | 多个来源上下合并为一个文件，并标记来源 | concat |
| 3 映射 | 原始字段翻译为管报维度，剔除不需要的数据 | mapping_1t |
| 4 校验 | 确认维度成员都已定义，不合法则停止 | check_metadata、diff_by_group |
| 5 分摊 | 生成分摊因子并执行分摊 | query_sql、allocation |
| 6 汇总补充 | 合并分摊前后数据，补充维度名称，统一最终字段 | concat、merge_dims_attribute、standardize_columns |
| 7 入库导出 | 写入历史总表，导出 Excel | append_with_overwrite、filter_group_sum_to_excel |

各阶段的具体参数，可对照 Demo 参数表的「调度_ACT」工作表逐行阅读。

**每月复用**：

1. 复制上月目录（如 `202607_ACT`）为本月目录（如 `202608_ACT`），替换 `input` 中的原始数据；
2. 在调度表中把路径和期间条件改为本月（可用 Excel 的“查找和替换”批量修改）；
3. 如果本月修改了映射规则、维度主数据等参数，用 [diff_by_row_to_excel](#diff_by_row_to_excel生成增删改差异报表) 与上月参数表对比，留存修改记录；
4. 预览、执行，检查结果。

**搭建流程的建议**：

- 每一步都输出独立的中间文件，并按阶段编号命名（如 `01_xxx_std.parquet`、`02_origin.parquet`），出问题时可以逐步打开核对。
- 先用少量数据把流程跑通，再换成完整数据。
- 在关键位置加入校验步骤（check_metadata、diff_by_group），让问题尽早暴露。

## 8. 日志与常见问题

### 8.1 日志

| 标记 | 含义 |
| --- | --- |
| `START` | 某一步开始执行，显示步骤序号、功能名和 comments |
| `DONE` | 某一步执行成功，显示耗时和输出文件 |
| `INFO` | 处理过程信息，如读取、写入了多少行 |
| `WARNING` | 可以继续执行，但需要留意的情况 |
| `ERROR` | 执行失败，显示出错原因。调度在此停止 |

排查问题时，先找到**第一条 `ERROR`**，结合其上方最近的 `START` 确定是哪一步出错。

### 8.2 常见问题

| 现象 | 常见原因 | 处理方法 |
| --- | --- | --- |
| 文件不存在 | 路径拼写错误；使用相对路径但程序不在项目根目录 | 检查路径；或改用完整的绝对路径 |
| Excel 文件包含多个工作表，请指定 sheet_name | 多工作表文件没有填写 `*_sheet_name` | 填写对应的工作表名称 |
| 工作表不存在 | 工作表名称与 Excel 标签不一致 | 检查空格、全角/半角字符 |
| Parquet 文件不支持 sheet_name | 给 Parquet 文件填写了工作表名 | 删除对应的 `*_sheet_name` |
| 工作表表头不能为空 / 不能重复 | 第一行表头有空单元格或重名 | 补全或修改表头；确认第一行就是表头 |
| params 必须是 JSON 对象字符串 | JSON 格式错误 | 检查引号、逗号、反斜杠，见 [3.3](#33-params-怎么写) |
| 调度表 order 列存在重复值 | 两行 `order` 相同 | 修改为不同的数字 |
| 无法写入 / PermissionError | 输出的 Excel 正在打开 | 关闭该文件后重新执行 |
| 筛选字段不存在 | 条件中的字段名与数据列名不一致 | 核对列名，注意大小写 |
| 筛选结果为空 | 条件值类型不一致，如数据是数字、条件写了文本 | 统一类型，见 [4.2](#42-excel-读取规则) |
| 单表映射存在 N 行未命中规则 | 有数据没有命中某一轮的任何规则 | 打开 `_未命中.xlsx`，按 `miss_order_execution` 补充对应轮次的规则 |
| 待检测数据元数据合法性校验失败 | 数据中有未定义或非末级的维度成员 | 打开错误明细文件，修正数据或补充维度元数据 |
| 分摊结果中，分入金额 + 分出金额必须等于 0 | 金额不守恒，通常是因子异常 | 检查因子表 `rate`；必要时调大 `abs_delta` |
| 结果中出现意外的空列 | 拼接文件的列名不一致；规则表中有无来源的标准字段 | 用 standardize_columns 统一列名 |
| 后续步骤没有执行 | 前面某一步出错，调度已停止 | 修复第一个 ERROR 后重新执行 |

## 9. 反馈问题

遇到问题或有改进建议，可以在 [GitHub Issues](https://github.com/GouMaoMao/shou-cuo-guan-bao/issues) 中提交，请尽量提供：

- 程序版本号（界面标题栏或“关于”中可见）；
- 出错步骤在调度表中的 `function`、`params`；
- 通过“复制日志”获取的完整日志；
- 相关文件的列名和少量样本数据；
- 期望结果与实际结果的差别。

> **注意数据安全**：提交前请删除或替换客户名称、员工信息、金额等敏感数据，不要上传真实业务文件。
