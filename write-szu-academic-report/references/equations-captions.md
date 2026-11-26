# 原生公式与表题位置

## 规范范围

深圳大学《本科生毕业论文（设计）撰写规范及要求（修订）》（2023年10月）规定图表题目、名称、说明文字使用小五宋体。官方[附件发布页](https://med.szu.edu.cn/ggwsxy/bksjy/tzgg/content_12192)提供原文。图题及表注9磅按此采用；表题根据用户本次选定的三线表配置调整为10.5磅，详见[tables.md](tables.md)；三级数字标题、正文10.5磅继续按用户已确认的报告配置。不要声称校级规范要求UnicodeMath或LaTeX，或把某学院要求当作全校规定。

表题在上居中、表注在下、Word UnicodeMath／WPS LaTeX、独立公式居中及按需右侧编号，是本技能的用户配置。图题仍在图下。

## 转换机制

- Word：将UnicodeMath片段放入临时DOCX，独立Word实例调用[OMaths.Add及BuildUp](https://learn.microsoft.com/en-us/office/vba/api/word.omaths.add)，提取生成的原生OMML。参考[微软线性公式说明](https://support.microsoft.com/en-gb/word/linear-format-equations-using-unicodemath-and-latex-in-word)。不改用户的全局公式输入偏好。
- WPS：将LaTeX数学片段交给[Pandoc DOCX数学转换](https://pandoc.org/MANUAL.html#math)，只提取OMML并插回原文档，再由实际WPS打开、导出、保存重开验证。绝不将整份报告往返Markdown。WPS支持的输入能力随版本而变；注册存在或Pandoc成功不等于WPS显示已验收。
- `doctor --pandoc <exe>`输出Pandoc路径与版本；`--probe --output-dir <新目录>`另测Word UnicodeMath转换、LaTeX转换及双软件原生公式保存重开。缺少依赖、软件隔离失败、不支持的表达式均返回阻塞。不要使用图片或普通字符串兜底。
- 数学字体Cambria Math、10.5磅基准；上下标由数学引擎排版，不能把所有子符号手工设为相同视觉大小。中文说明尽量放正文，单位按语义使用正体；逐式检查变量斜体、运算符、括号和单位。

## 显式公式计划

先`profile`获取当前`sha256`及段落索引／标识。JSON示例（反斜线必须JSON转义）：

```json
{
  "source_sha256": "当前DOCX的SHA256",
  "equations": [
    {"paragraph_index": 10, "expected_text": "公式占位", "id": "grid", "syntax": "latex", "source": "n=2^q,\\quad N=n^2=4^q", "mode": "display", "referenced": true},
    {"paragraph_index": 11, "expected_text": "间隔为 PLACEHOLDER。", "id": "delta", "syntax": "latex", "source": "\\Delta=\\frac{L}{n-1}", "mode": "inline", "start": 4, "end": 15}
  ],
  "references": [{"paragraph_index": 12, "expected_text": "依据式 REF 计算。", "equation_id": "grid", "start": 4, "end": 7}]
}
```

`start/end`是Python字符串字符索引、左闭右开；调用前按原文核对，不照搬示例索引。独立公式必须覆盖整个占位段落。Word将`syntax`改为`unicodemath`，例如`n=2^q, N=n^2=4^q`与`Δ=L/(n-1)`，并选`--editor word`。不自动猜测或改写数学含义。

`paragraph_id`可以替代索引；`expected_text`仍必填。已有模板目标需逐项`authorize_protected: true`（仅在用户已授权该变更时设置），并传原清单及新的`--manifest-out`。工具保留原保护项和变更前后记录，教师区域不允许作为目标。完全新建样稿使用`--generated-all`，不得用它绕过模板保护。

未引用的新公式不编号；`referenced:true`生成SEQ、书签与REF引用。已有编号用`number`显式保留，目前支持递增正整数；章节式编号和复合标号需人工制定方案，不能静默改号。每个公式ID唯一；同计划一段一次替换。含已有公式、图片、超链接、域或复杂标记的目标不自动拆分，须先准备明确的普通文本占位段落；多个行内公式应使用专门受审的编辑方案。无完整转换支持时报告阻塞。

```powershell
python scripts/report_tools.py equations work/draft.docx --plan work/math.json --editor wps --pandoc C:/tools/pandoc.exe --manifest work/regions.json --manifest-out work/math-regions.json --output work/math.docx --json work/math-result.json
python scripts/report_tools.py equations work/draft.docx --plan work/unicode.json --editor word --generated-all --output work/word-math.docx
```

## 表题与注释计划

```json
{"source_sha256":"当前DOCX的SHA256","captions":[
  {"paragraph_index":20,"expected_text":"表1运行环境","kind":"table","table_index":0,
   "notes":[{"paragraph_index":21,"expected_text":"注：单位为毫秒。"}]}
]}
```

索引包含嵌套表中的段落，均以profile输出为准。`table_id`可以替代表索引。表题保持原文字，移动至真实数据表之前并以实际表宽居中，五号10.5磅、段前段后6磅；注释移至表后且左对齐，小五9磅，均不加粗。图题用`kind:figure`，仍小五9磅，必须已紧随图片段落，仅格式化不移到图上。禁止将表注自动识别为表题；复杂浮动表、跨容器移动、超宽表和教师表阻塞待审。

```powershell
python scripts/report_tools.py format work/math.docx --caption-plan work/captions.json --manifest work/math-regions.json --manifest-out work/final-regions.json --output work/final.docx --json work/caption-result.json
# 仅移动和格式化题注，可直接用 captions 子命令，参数相同但使用 --plan。
```

先做标题重组，再生成新的题注计划；不能同时传`--plan`和`--caption-plan`。不依赖字体大小或数字推断标题和表题。旧`SZUCaption`作为兼容样式保留，不可用于新题注，必须显式关联到图或表后迁移。

## 验收

`audit`检查原生公式对象、转换结构、编号书签及引用、题注位置和角色对应字号（表题10.5磅；图题及表注9磅）、模板保护和新增区域。保留线性源码与生成结构摘要，二者不同不等于数学语义已验证。

`render --backend wps/word --roundtrip`分别导出PDF、200 DPI页图、实际OMath数量和编号域结果，保存重开副本并比较结构。`verify`对含公式的文档自动要求roundtrip；旧无公式对象记录或无重开记录不能算通过。渲染哈希覆盖公式清单和重开记录，重开文件也逐次核对SHA256。

逐页检查上下标、分式、根号、求和、矩阵、多行对齐、括号、式号右对齐及引用正确；表题在表上且不与首行分离，表注在表下，图题随图。审查须包含`equation_semantics`、`equation_layout_and_numbers`；含题注则还需`table_captions_above`、`table_notes_below`。这四项按内容由verify列入review-template的required_checks，不能由自动检测勾选。校验通过不代表正文实验事实成立。

