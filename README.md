# write-szu-academic-report

深圳大学中文学术与实验报告技能，默认 WPS 为主、Microsoft Word 兼容。

## 功能

- 根据正文逻辑生成、补全和重构报告，保护模板原文与实验事实。
- 使用三级数字标题（1、1.1、1.1.1）、真实多级编号和标题导航。
- 生成学术三线表：顶底线1.5磅、表头线0.75磅，白底黑字、五号字；表头与数值居中，长说明列左对齐，表题上方居中。
- 将 Word UnicodeMath／WPS LaTeX 输入转换为可编辑原生公式，支持公式编号与引用。
- 保留独立代码框、图片和教师表单，受控转换正文布局表格。
- 导出 Word／PDF，进行结构审计、WPS／Word实际渲染与逐页检查。

默认格式是课程报告配置；有学院或课程模板时以明确要求为准。

## 安装

```sh
npx skills add enshizhang31-blip/write-szu-academic-report --skill write-szu-academic-report
```

## 使用

安装后向支持技能的助手提供报告及实验材料，例如：

```text
$write-szu-academic-report 请修改这份报告：按正文逻辑组织三级标题，将数据表改为三线表，保留原文与图片，使用WPS并检查Word，交付DOCX和PDF。
```

直接运行工具时，在仓库根目录执行：

```sh
python -m pip install -r requirements.txt
python write-szu-academic-report/scripts/report_tools.py --help
python write-szu-academic-report/scripts/report_tools.py tables --help
```

三线表迁移需工作副本、保护清单和显式计划，具体参数见[三线表用法](write-szu-academic-report/references/tables.md)。

环境：Python 3.10+；PDF页图需要Poppler。WPS／Word实机检查需要Windows及对应软件的COM自动化；LaTeX公式转换另需Pandoc。缺少目标软件或逐页审查时，不会视为完整验收通过。

[格式规范](write-szu-academic-report/references/format-standard.md) · [工具说明](write-szu-academic-report/references/tools.md) · [测试结果](TESTING.md) · [skills.sh](https://skills.sh/enshizhang31-blip/write-szu-academic-report/write-szu-academic-report) · [MIT许可](LICENSE)
