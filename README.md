# write-szu-academic-report

用于生成、补全、重构和审查深圳大学中文学术报告与实验报告的 Codex Skill。默认 **WPS 为主、Microsoft Word 兼容**，正文按学术逻辑组织，模板原文和实验事实受到保护。

## 主要能力

- 按正文内容建立三级数字标题，使用真实多级编号和 Word 大纲级别，下级随上级重启。
- 在授权区域填写或转换布局表，保留保护清单、原文、图片、代码和教师表单；正文不再由每段一行的大表格承载。
- 数据表使用0.5磅黑色单实线、白色表头及白／浅灰交替正文行；代码采用独立9磅代码框。
- Word UnicodeMath与WPS LaTeX输入经实际工具生成可编辑原生公式；独立公式居中，引用式号位于右侧，支持SEQ/REF域并核验保存重开。
- 表题移至数据表上方居中，表下注释在下方左对齐，图题仍在图下；题注与表注均小五9磅，使用显式授权计划并保留保护历史。
- 探测两款软件的实际导出能力，分别生成200 DPI页图，核验实际编号及保存重开稳定性。
- 结构审计、渲染风险提示与逐页审查共同验收；审查绑定当前文档和渲染哈希，文件修改后失效。

| 标题级别 | 编号示例 | 字体字号 | 对齐 | 段前／段后 |
|---|---|---|---|---|
| 一级 | `1` | 小三15磅，黑体加粗 | 顶格 | 12／6磅 |
| 二级 | `1.1` | 四号14磅，黑体加粗 | 顶格 | 9／6磅 |
| 三级 | `1.1.1` | 小四12磅，黑体加粗 | 顶格 | 6／6磅 |

编号末尾无点、无顿号，编号后一个汉字间隙；各级首行无额外缩进，长标题续行顶格。标题与下段同页，下级随父级变化重启。正文保持五号宋体／Times New Roman。遇到更深的旧标题先审查、重组，不自动降级；操作步骤、列举和题注不自动升级为标题。

字体梯度参考深圳大学本科毕业论文规范，数字编号参考GB/T 7713.2—2022；默认三级和段前12／9／6磅是课程报告配置，不冒充学校全部课程或国家标准的统一强制要求。详见[规范来源及适用范围](write-szu-academic-report/references/heading-sources.md)。

## 安装与调用

通过 Skills CLI 安装（支持 Codex、Claude Code 等代理）：

```powershell
npx skills add enshizhang31-blip/write-szu-academic-report --skill write-szu-academic-report
```

只查看仓库中的技能而不安装：

```powershell
npx skills add enshizhang31-blip/write-szu-academic-report --list
```

`find-skills` 使用 Skills CLI 搜索。可用以下精确关键词查询目录：

```powershell
npx skills find write-szu-academic-report
npx skills find szu
```

[Skills目录页面](https://skills.sh/enshizhang31-blip/write-szu-academic-report/write-szu-academic-report)由平台维护。根据[官方收录说明](https://skills.sh/docs/faq)，技能通过真实CLI安装产生的匿名遥测被收录；仓库公开不代表搜索索引已即时更新。若暂时搜不到，可使用上面的仓库地址直接安装。

适用搜索主题：深圳大学／深大学术报告、实验报告、Shenzhen University / SZU academic report、lab report、DOCX、WPS、Microsoft Word。

将仓库中的 `write-szu-academic-report` 子目录复制到 Codex 技能目录。更新已有安装前先备份。

```powershell
Copy-Item -Recurse .\write-szu-academic-report "$HOME\.codex\skills\write-szu-academic-report"
```

在 Codex 中调用：

```text
$write-szu-academic-report 请根据实验要求和真实材料重构这份报告，使用WPS为主、Word兼容，保留模板原文并完成逐页检查。
```

首次任务确认主要软件，同一任务已回答则沿用。未提供的个人信息、实验结果和教师签名不会猜填。

## 工具与依赖

统一入口为 `write-szu-academic-report/scripts/report_tools.py`。所有子命令提供 `--help` 和JSON结果。

| 命令 | 用途 |
|---|---|
| `doctor` | 探测Word／WPS注册、版本和实际自动化导出能力 |
| `profile` | 提取格式与布局特征，旧标题仅供诊断 |
| `prepare` | 创建工作副本、保护清单和授权填写区域 |
| `reflow` | 受控展开明确授权的正文布局表 |
| `outline` | 提取正文、建立并检查语义标题树 |
| `headings` | 显式授权迁移既有标题，保留保护清单及前后历史 |
| `format` | 在允许区域应用标题、正文、表格和代码格式 |
| `equations` | UnicodeMath经Word或LaTeX片段经Pandoc生成可编辑OMML |
| `captions` | 按显式计划移动、关联并格式化表题、图题与表注 |
| `audit` | 检查内容保护、样式、编号和结构风险 |
| `render` | 使用指定软件生成PDF、页图、编号及哈希 |
| `verify` | 汇总结构、双软件渲染和逐页审查结果 |

Python 3.10+；Python依赖见 [requirements.txt](requirements.txt)。渲染还需要Poppler（`pdftoppm`和`pdfinfo`可执行文件位于PATH中）。Windows的WPS／Word渲染依赖已安装、可用的COM自动化；其他环境可显式指定捆绑LibreOffice，但其结果不能替代WPS／Word验收。字体需在渲染机器可用。

WPS LaTeX转换还需要[Pandoc](https://pandoc.org/)可执行文件，使用`--pandoc`或`SZU_PANDOC`指定；只转换公式片段，不重建整份报告。Word UnicodeMath需要实际可用的Word COM。两种结果均须在目标软件渲染后逐式审查。调用计划和规范来源见[公式与题注](write-szu-academic-report/references/equations-captions.md)。

```powershell
python -m pip install -r requirements.txt
python write-szu-academic-report/scripts/report_tools.py --help
python write-szu-academic-report/scripts/report_tools.py doctor --probe --output-dir work/probe --json work/doctor.json
python write-szu-academic-report/scripts/report_tools.py render report.docx --backend wps --dpi 200 --roundtrip --output-dir work/render/wps
python write-szu-academic-report/scripts/report_tools.py render report.docx --backend word --dpi 200 --roundtrip --output-dir work/render/word
```

渲染目录须为空。完整的授权区域、布局转换、提纲、审查记录和验收示例见 [工具说明](write-szu-academic-report/references/tools.md)，排版要求见 [格式规范](write-szu-academic-report/references/format-standard.md)。

退出码：0为当前命令完成；1为结构错误；2为依赖、输入或运行阻塞；3为审查未完成。仅 `verify` 的 `delivery_ready=true` 表示相应检查完成；实验材料缺项仍需披露。缺少必需软件实际检查时不能宣称双软件通过。

## 既有报告迁移与验证

先执行`prepare`建立保护清单，使用`profile`／`outline`提取哈希、段落ID与索引。为全部标题建立显式三级计划，核对父级与正文主题；计划结构见[工具说明](write-szu-academic-report/references/tools.md)。已有保护清单可直接沿用，不能为消除错误重新建立宽松基线。

```powershell
python write-szu-academic-report/scripts/report_tools.py headings work/report.docx --manifest work/regions.json --plan work/headings.json --output work/new-headings.docx --manifest-out work/new-regions.json --json work/heading-result.json
python write-szu-academic-report/scripts/report_tools.py audit work/new-headings.docx --manifest work/new-regions.json --json work/audit.json
python -m unittest discover -s write-szu-academic-report/scripts -p "test_*.py" -v
python write-szu-academic-report/scripts/build_heading_sample.py work/heading-sample.docx
```

2026-11-18：62项回归测试通过，技能校验器通过。真实报告在WPS和Word中各31页，28个标题保存重开后编号稳定，正文及28个媒体文件完整保留。另用不含个人信息的单页样例验证三级编号重启、长标题换行与两软件保存重开。版本、检查方法和未解决项见[测试结果](TESTING.md)。

真实报告原有两幅截图下部不完整，验证器维持`delivery_ready=false`，没有将成功导出误报为全部视觉验收通过。新渲染的风险需要逐项记录，旧审查记录不能直接套用。公式、表上题注与细线表格能力保留；本次没有重新运行公式转换的双软件实机样例，公式相关单元回归已运行。

## 公开内容与许可证

公开版本只包含技能、工具、测试和通用DOCX模板，不包含个人实验报告、截图、保护清单或本机渲染产物。通用模板未填写真实姓名、学号或个人作者元数据。

[MIT](LICENSE)
