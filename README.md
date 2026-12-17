# write-szu-academic-report

生成、重构和检查深圳大学中文实验报告。默认优先使用 WPS，也可指定 Microsoft Word。课程或学院另有要求时，以指定模板为准。

## 功能

- 把任务书与评分标准整理为分节写作提示词，标出缺失材料。
- 按评分权重安排重点，从教师视角检查遗漏，定位重复语句与缺乏依据的结论。覆盖权重不代表实际得分。
- 使用本地数据绘制折线图、分组柱状图和散点图，导出 300 DPI PNG 或 SVG。
- 按正文逻辑组织三级数字标题（1、1.1、1.1.1），使用原生编号与标题导航。
- 保护模板原文、封面、教师栏、图片和实验事实，保留代码框。
- 将数据表排成学术三线表，顶底线 1.5 磅、表头线 0.75 磅。表题上方居中，五号表文，表头与数值居中，长说明左对齐。
- 将 Word 的 UnicodeMath 或 WPS 的 LaTeX 输入转换成可编辑的 Office 公式，支持编号与引用。
- 从同一稿件生成两份 DOCX。Word 保留原行网格设置，WPS 对标准正文显式设置 1.25 倍行距并关闭段落网格对齐。
- 分别用目标软件导出 PDF 和页图，比较字体、标题编号、图表页码及短表跨页风险，供逐页复核。

## 安装

```sh
npx skills add enshizhang31-blip/write-szu-academic-report --skill write-szu-academic-report
```

## 使用

将报告和实验材料交给支持技能的助手，输入以下请求。

```text
$write-szu-academic-report 请先按任务书规划各节并核查证据，保留原文和图片，将数据表改为三线表。分别为 Word 和 WPS 排版，用各自软件导出 DOCX 和 PDF，按相同内容对比重点页面。
```

直接运行工具时，在仓库根目录执行以下命令。

```sh
python -m pip install -r requirements.txt
python write-szu-academic-report/scripts/report_tools.py --help
python write-szu-academic-report/scripts/report_tools.py tables --help
python write-szu-academic-report/scripts/report_tools.py layout --help
python write-szu-academic-report/scripts/report_tools.py compare --help
```

[写作提示词](write-szu-academic-report/references/report-prompt.md)使用 `prompt`。[评分、审阅与绘图](write-szu-academic-report/references/studio.md)使用 `rubric`、`language`、`review` 和 `charts`。直接运行这些工具无需网页服务。

先用 `prepare` 和 `profile` 获取工作副本、保护清单及索引。按[三线表用法](write-szu-academic-report/references/tables.md)处理数据表，再按[双软件排版示例](write-szu-academic-report/references/editor-layout.md)分别运行 `layout`、`verify` 和 `compare`。

需要 Python 3.10+。生成页图需要 Poppler，LaTeX 转换需要 Pandoc。原生渲染需要 Windows 和对应软件的 COM 自动化能力。自动检查仅提示风险，仍需逐页复核。

[格式规范](write-szu-academic-report/references/format-standard.md) · [工具说明](write-szu-academic-report/references/tools.md) · [测试结果](TESTING.md) · [skills.sh](https://skills.sh/enshizhang31-blip/write-szu-academic-report/write-szu-academic-report) · [MIT 许可](LICENSE)
