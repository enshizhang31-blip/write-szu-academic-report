# Word 与 WPS 分别排版

只处理授权的报告正文。学术格式、原始证据和保护要求共用同一套规则。先问主要软件，已有回答则沿用。未指定时优先 WPS。用户希望两版对比时，在标题、公式、题注、三线表和正文都完成后，从同一份 DOCX 与清单各生成一份，禁止把第一版的排版叠加给第二版。

| 项目 | Microsoft Word | WPS 文字 |
|---|---|---|
| 普通正文 | 使用 SimSun 与 Times New Roman，保留原段落的网格设置和有效行距 | 使用宋体与 Times New Roman，明确写入 1.25 倍行距、段前 0、段后 6 磅，关闭该段的网格对齐 |
| 短表估计 | 最多 12 个估算行 | 最多 10 个估算行，给换行留出余量 |
| 新公式 | UnicodeMath 经 Word BuildUp | LaTeX 经 Pandoc 转换片段 |
| 重开核查 | 读取整表实际行距，核对省略的单倍行距 | 核对默认表样式和等效行边框，复查文字换行和公式位置 |

这两组行数阈值是分页经验值，不能替代实际页图。只规范等价宋体名称，保留特殊字形、主题字体、公式和代码。自定义正文间距、未配对的图片记入 `deferred`，需另行审查。标题与后文同页，图片跟随紧邻的图题，表题跟随表头及第一条数据。短表尽量同页，长表及含合并、固定高度、嵌套或公式的表不强制整表同页，复核跨页表头。不要用空格、空行或缩小字号对齐页数。

## 操作

先运行 `python scripts/report_tools.py profile base.docx --json profile.json`。将输出的 sha256 填入计划，使用 paragraphs 和 tables 中的 index，均从 0 起，含嵌套内容。以下仅为形状示例。为两个软件各建一份计划，第二份将 editor 改为 wps。

```json
{"editor":"word","source_sha256":"替换为本次副本的哈希","paragraphs":[41,42,43],"tables":[0],"authorize_protected":false}
```

只列出确认允许调整的顶层 SZUBody 正文、SZUHeading 标题、独立图片段及紧随的 SZUFigureCaption。表格索引会同时选中紧邻的上方 SZUTableCaption 及单元格段落，只支持已由 tables 管理的顶层数据表。跳过封面、固定栏目、教师栏、代码框及实验要求。只有明确获准调整名单内受保护对象的排版时才将 authorize_protected 改为 true。任何变更后重新提取索引及哈希。保留每版的新清单与变更历史。

```powershell
$tool = 'scripts/report_tools.py'
foreach ($ed in 'word','wps') {
  python $tool layout base.docx --editor $ed --manifest base.json --plan "$ed-plan.json" --output "$ed.docx" --manifest-out "$ed-regions.json" --json "$ed-layout.json"
  if ($LASTEXITCODE) { throw "layout $ed" }
  python $tool verify "$ed.docx" --manifest "$ed-regions.json" --primary-editor $ed --compat-editor none --output-dir "check-$ed" --json "$ed-check.json"
  if ($LASTEXITCODE -notin 0,3) { throw "verify $ed" }
}
python $tool compare base.docx --word check-word/word --wps check-wps/wps --primary-editor wps --json comparison.json
```

verify 会调用目标软件生成 PDF 和默认 200 DPI 页图，对含表格或公式的文档保存重开。退出码 0 为该命令成功，1 为审计错误，2 为阻塞，3 为待审。compare 的成功仅表示对比完成。文件哈希、正文顺序、媒体及标题编号必须匹配。查阅 heading_page_changes、caption_pages、table_review_hints、pdf_fonts 和 text_difference_pages。PDF 字体清单不同可能仅涉及符号。表题定位和单元格文本搜索可能因换行、重复或提取编码而误判，须回看页图。

分别逐页核对折行、图片、三线表、标题与教师栏。按相同内容配对页码，优先交付 primary_pdf。对比两套独立副本不能证明同一文件在两款软件均通过。需要验证同一文件时用 `verify --primary-editor word --compat-editor wps` 或交换两个参数，复核每份审查记录。单份核查禁止借用另一份的记录。未能安全启动目标软件时说明阻塞，禁止替换成其他渲染器。

## 行距误报

仅当 Word 保存重开后的原生表格数和行数与文档匹配、无嵌套表格、整表 LineSpacingRule 为单倍、有效 XML 也没有冲突时，才接受省略的默认值。无原生证据时仍严格检查。多倍行距、行数不符或其他冲突仍报错。
