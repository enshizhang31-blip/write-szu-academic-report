# 标题方案更新测试结果

日期：2026-11-18。公开记录仅保留方法、统计和软件版本，不包含真实报告正文、姓名、学号、图片、标题清单、文件路径或保护记录。

## 自动回归

- 62项测试通过，运行时间16.975秒。
- 覆盖三级字号／字体／加粗／缩进／段距、分级编号和上级变化后的重启、缺失父级和超深层级拒绝、受保护标题逐项授权、过期计划拒绝、共享样式遗漏目标拒绝、正文保护和迁移历史保留。
- 同时运行表题、原生公式结构、表格边框、模板保护、审查哈希失效、缺少软件及未解决问题阻止完整验收等既有测试。
- 技能校验器：通过。

复现：

```powershell
python -m unittest discover -s write-szu-academic-report/scripts -p "test_*.py" -v
python write-szu-academic-report/scripts/build_heading_sample.py work/heading-sample.docx
python write-szu-academic-report/scripts/report_tools.py render work/heading-sample.docx --backend wps --dpi 200 --roundtrip --output-dir work/sample/wps
python write-szu-academic-report/scripts/report_tools.py render work/heading-sample.docx --backend word --dpi 200 --roundtrip --output-dir work/sample/word
```

## 实际软件检查

| 项目 | WPS | Microsoft Word |
|---|---|---|
| 文件版本 | 12.1.0.24034 | 16.0.20527.20192 |
| 真实报告页数 | 31 | 31 |
| 真实报告自动标题数 | 28 | 28 |
| 实际编号核验 | 无错误 | 无错误 |
| 保存重开编号 | 稳定 | 稳定 |
| 匿名三级样例 | 1页，9个标题 | 1页，9个标题 |
| 样例换行／重启／保存重开 | 已检查 | 已检查 |
| 真实报告新查看的变化页 | 23页 | 20页 |
| 与此前已审查页图SHA256完全相同 | 8页 | 11页 |

渲染均为独立实例、200 DPI；只处理副本，不关闭用户文档或更改全局设置。所有变化页重新查看，未变页通过当前页图与已审查页图SHA256一致性复核，并将依据写入本地的新审查记录。新审查绑定当前DOCX及对应软件的PDF、页图和渲染哈希，旧审查记录不直接用于新文档。

真实报告的完整段落文字及顺序保持一致，14个表格保留，28个媒体文件逐字节相同。保护审计和格式审计均为0错误。1项连续空段落警告保留：这些段落为已有保护标识，已压缩布局高度，不因标题更新删除原记录。

WPS产生149项图像启发式提示，Word产生129项，已结合页面和对应区域逐项记录；图中坐标轴、检测框及外框会触发误报。每款软件2项页底留白提示接受为保留下一页整幅图可读尺寸的分页例外。

**未解决项：**真实报告原有两幅截图下部缺失，需要完整原图，格式工具不能恢复。`verify`返回3，`delivery_ready=false`、`dual_editor_verified=false`；标题专项测试通过不等于整份实验材料全部视觉合格。

这些结论只针对本次样本和上述版本。未重新实测其他版本、LibreOffice、公式转换双软件样例或旧DOC兼容模式升级；本次真实报告在已转换、已审查的DOCX副本上迁移标题。实验事实未重新验证。

## 发布边界

只发布代码、技能说明、上述匿名统计、测试代码和两个未填写个人信息的通用模板。实际报告、PDF、页面截图、转换计划、保护清单和详细渲染日志均留在本地。发布前检查普通文本及DOCX包内XML和元数据；不将私人参考样例打包。
