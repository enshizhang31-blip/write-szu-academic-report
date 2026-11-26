# 学术三线表

## 来源和选定配置

主线宽、表内字体及单倍行距参考[中南大学研究生学位论文撰写规范](https://stte.csu.edu.cn/info/1229/7550.htm)：顶线、底线1.5磅，栏目线0.75磅，五号宋体／Times New Roman。表题五号宋体／Times New Roman、段前段后6磅参考[太原理工大学研究生学位论文写作规范](https://math.tyut.edu.cn/info/1089/3612.htm)。查阅日期2026-11-26。这是课程报告选定配置，不等同于深圳大学毕业论文统一要求，也不是完整照搬任一高校模板。

- 可编辑的原生Word表格。全表白底黑字；表题、表头及数据默认均不加粗，不自动强调最大值。
- 顶底线1.5磅（OOXML sz=12）；完整表头下0.75磅（sz=6）；无左右边线、竖线和普通数据行间线。仅在显式指定的数据行后允许0.75磅辅助横线。
- 表内10.5磅、单倍行距，段前段后0、首行缩进0。表头、数字和短字段居中；说明文字列按显式配置左对齐；全部垂直居中。颜色、不加粗和说明列左对齐是本技能选定约定。
- 上下内边距3磅、左右5磅；自适应行高；整表居中。保留合理列宽比例，超出当前版心时等比缩至可用宽度，不缩小字号；换行是否合理仍须渲染检查。嵌套表需扣除外层单元格边距。
- 表题上方居中，10.5磅，不加粗、段前段后6磅，与完整表头及首条数据同页；表注在表下左对齐、9磅；图题仍9磅。
- 长表重复完整表头，短行尽量不拆开，超过900字的长行允许跨页。该字数仅用于分页提示，不能代替实际高度检查。重复表头及每页实际顶底线需要在两款软件逐页核对；不声称工具自动添加“续表”题名。
- 表头应明确指标和单位；不编造单位、不修改数值或精度、不自动补零。缺失单位和说明列入语义审查。
- 代码框、教师表单、页外框、正文布局表格不属于普通数据表；必须先确认用途。合并表头明确指定行数，跨越表头和数据区的纵向合并拒绝自动转换。

## 新表与已有报告

新文档调用 `format` 时，普通数据表默认一行表头、各列居中。写入文字之后再格式化。需要说明列左对齐或多行表头时使用以下接口；配置随表格存储，重复格式化保留列对齐：

```python
from report_tables import format_data_table
format_data_table(table, {"header_rows": 1,
    "column_alignments": ["center", "left"], "column_widths_pt": [110, 300]})
```

已有报告先 `prepare`，再 `profile` 获取工作副本哈希、表格ID及题注段落ID。计划示例：

```json
{"source_sha256":"工作副本SHA256", "tables":[{
  "table_id":"SZU_T_实际标识", "authorize_protected":true,
  "header_rows":1, "column_alignments":["center","left"],
  "column_widths_pt":[110,300], "auxiliary_after_rows":[],
  "caption":{"paragraph_id":"实际段落ID", "expected_text":"表1运行环境",
             "authorize_protected":true}
}]}
```

`column_widths_pt`、`auxiliary_after_rows`和`caption`可省略。索引从0开始；表格也可用`table_index`定位。单列且用途不明的表必须审查后显式传`confirm_data_table:true`。题注必须已在表格正上方；需要移动或新建时先使用`captions`，再生成新哈希计划。嵌套表逐表授权，外表授权不等于授权修改内部表格。

```powershell
python scripts/report_tools.py tables work/report.docx --manifest work/regions.json --plan work/tables.json --output work/three-line.docx --manifest-out work/three-line-regions.json --json work/tables-result.json
python scripts/report_tools.py audit work/three-line.docx --manifest work/three-line-regions.json --json work/audit.json
python scripts/report_tools.py render work/three-line.docx --backend wps --output-dir work/wps --roundtrip
python scripts/report_tools.py render work/three-line.docx --backend word --output-dir work/word --roundtrip
```

所有输出为新副本，保留原保护清单和逐表变更前后记录。禁止用`--generated-all`绕过已有报告保护；该选项仅用于全新匿名样稿。成功退出0；审计错误1；参数、依赖或转换阻塞2；verify审查未完成3。各命令提供`--help`和JSON结果。

## 检查与验收

生成和审计共用三线表配置。检查旧表及新增表的实际边框、表头末行栏目线、白底、字号、加粗、字体、颜色、列对齐、固定行高及表宽；允许必要的栏目线覆盖，拒绝残余网格线。视觉审查使用 `table_rules_by_role` 与 `three_line_and_box_borders`，分别判断三线表、代码框与表单。没有竖线不是断线。

WPS为主、Word兼容。实际渲染、逐页审查记录绑定源文件和对应软件的哈希；修改后旧记录失效。图像检测只提示风险，不能证明文字完整或自动填写通过。原报告和个人信息不得包含在公共测试包中。

保存重开兼容：允许WPS补写仅包含默认边距的中性表格样式，以及与表级边框完全等效的行级边框副本；不同线型、线宽、颜色或额外竖线仍报错。Word省略默认左对齐时按段落样式、文档默认值及文字方向解析，不能简单将缺少标记视为错误。`verify`对含数据表的文档要求实际保存重开副本，核对哈希、文字、配置和有效表格格式；未生成该副本不能验收通过。
